
"""
Invoice PDF Engine

Generates one consolidated invoice per payer, with multiple revenue-head
line items. Converts Word templates to PDF, merges individual PDFs,
creates a ZIP archive, and stores invoice files in the dedicated
Invoice Management Google Drive folder.
"""

import os
"""
Invoice PDF Engine

Generates one consolidated invoice per payer, with multiple revenue-head
line items. Converts Word templates to PDF, merges individual PDFs,
creates a ZIP archive, and stores invoice files in the dedicated
Invoice Management Google Drive folder.
"""

import os
import re
import copy
import shutil
import zipfile
import subprocess

from pathlib import Path
from decimal import Decimal
from datetime import date, datetime
from zoneinfo import ZoneInfo

from docx import Document
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

from pypdf import PdfReader, PdfWriter

from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload


# ---------------------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------------------

BASE_DIR = Path("/tmp/invoice_management")
TEMPLATE_DIR = BASE_DIR / "templates"
OUTPUT_DIR = BASE_DIR / "output"
BATCH_DIR = BASE_DIR / "batches"

for directory in (TEMPLATE_DIR, OUTPUT_DIR, BATCH_DIR):
    directory.mkdir(parents=True, exist_ok=True)

DRIVE_SCOPE = ["https://www.googleapis.com/auth/drive"]


# ---------------------------------------------------------------------
# GENERAL HELPERS
# ---------------------------------------------------------------------

def get_value(obj, field, default=""):
    """Read a value from either a dictionary or an object."""
    if isinstance(obj, dict):
        return obj.get(field, default)

    return getattr(obj, field, default)


def format_amount(value):
    """Format monetary values to two decimal places."""
    if value is None or value == "":
        value = 0

    return f"{Decimal(str(value)):,.2f}"


def format_date(value):
    """Format dates consistently for invoices."""
    if not value:
        return ""

    if isinstance(value, datetime):
        return value.strftime("%d %B %Y")

    if isinstance(value, date):
        return value.strftime("%d %B %Y")

    return str(value)


def safe_filename(value):
    """Remove characters that are unsuitable for filenames."""
    value = str(value or "invoice")
    value = re.sub(r'[<>:"/\\|?*]', "_", value)
    value = re.sub(r"\s+", "_", value.strip())

    return value[:120]


# ---------------------------------------------------------------------
# GOOGLE DRIVE
# ---------------------------------------------------------------------

def get_invoice_drive_client():
    """
    Connect to Google Drive using the existing OAuth credentials.

    Invoice files are stored only in INVOICE_GOOGLE_DRIVE_FOLDER_ID.
    This does not use the Tenement Rate archive folder.
    """

    refresh_token = os.getenv("GOOGLE_REFRESH_TOKEN")
    client_id = os.getenv("GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_CLIENT_SECRET")

    folder_id = os.getenv("INVOICE_GOOGLE_DRIVE_FOLDER_ID")

    if not all([refresh_token, client_id, client_secret]):
        raise RuntimeError(
            "Google Drive OAuth environment variables are missing."
        )

    if not folder_id:
        raise RuntimeError(
            "INVOICE_GOOGLE_DRIVE_FOLDER_ID is not configured."
        )

    credentials = Credentials(
        token=None,
        refresh_token=refresh_token,
        token_uri="https://oauth2.googleapis.com/token",
        client_id=client_id,
        client_secret=client_secret,
        scopes=DRIVE_SCOPE,
    )

    service = build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False,
    )

    return service, folder_id


def extract_drive_file_id(file_path):
    """Extract the Google Drive ID from google-drive:<file_id>."""
    if not file_path:
        raise ValueError("Invoice template file path is missing.")

    file_path = str(file_path)

    if file_path.startswith("google-drive:"):
        return file_path.split(":", 1)[1]

    return None


def download_invoice_template(file_path):
    """Download a Word template from Google Drive or use a local file."""

    drive_file_id = extract_drive_file_id(file_path)

    if not drive_file_id:
        local_path = Path(file_path)

        if not local_path.exists():
            raise FileNotFoundError(
                f"Invoice template not found: {file_path}"
            )

        return local_path

    service, _ = get_invoice_drive_client()

    destination = TEMPLATE_DIR / f"{safe_filename(drive_file_id)}.docx"

    request = service.files().get_media(fileId=drive_file_id)

    from googleapiclient.http import MediaIoBaseDownload
    import io

    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)

    done = False

    while not done:
        _, done = downloader.next_chunk()

    destination.write_bytes(buffer.getvalue())

    return destination


def _find_or_create_drive_folder(service, name, parent_id):
    """Find a named child folder or create it beneath parent_id."""
    escaped_name = str(name).replace("\\", "\\\\").replace("'", "\\'")
    query = (
        f"name = '{escaped_name}' and "
        "mimeType = 'application/vnd.google-apps.folder' and "
        f"'{parent_id}' in parents and trashed = false"
    )
    result = service.files().list(
        q=query,
        spaces="drive",
        pageSize=100,
        fields="files(id,name)",
    ).execute()
    folders = result.get("files", [])
    if folders:
        return folders[0]["id"]

    created = service.files().create(
        body={
            "name": str(name),
            "mimeType": "application/vnd.google-apps.folder",
            "parents": [parent_id],
        },
        fields="id,name",
    ).execute()
    return created["id"]


def create_invoice_batch_drive_folder(batch_name, batch_id=None, generated_at=None):
    """Create INVOICE STORAGE/YYYY/MM/DD/Batch, using Lagos local date."""
    service, root_id = get_invoice_drive_client()
    local_now = generated_at or datetime.now(ZoneInfo("Africa/Lagos"))
    if isinstance(local_now, date) and not isinstance(local_now, datetime):
        local_now = datetime.combine(local_now, datetime.min.time(), tzinfo=ZoneInfo("Africa/Lagos"))
    elif local_now.tzinfo is None:
        local_now = local_now.replace(tzinfo=ZoneInfo("Africa/Lagos"))
    else:
        local_now = local_now.astimezone(ZoneInfo("Africa/Lagos"))

    year_id = _find_or_create_drive_folder(service, local_now.strftime("%Y"), root_id)
    month_id = _find_or_create_drive_folder(service, local_now.strftime("%m"), year_id)
    day_id = _find_or_create_drive_folder(service, local_now.strftime("%d"), month_id)
    batch_label = safe_filename(batch_name)
    if batch_id is not None:
        batch_label = f"{batch_label}_Batch_{batch_id}"
    batch_folder_id = _find_or_create_drive_folder(service, batch_label, day_id)
    return service, root_id, batch_folder_id


def _is_invoice_folder_descendant(service, folder_id, root_id):
    """Verify that folder_id is the Invoice Management root or its child."""
    current_id = folder_id
    visited = set()
    while current_id and current_id not in visited:
        if current_id == root_id:
            return True
        visited.add(current_id)
        metadata = service.files().get(
            fileId=current_id,
            fields="id,parents,mimeType",
        ).execute()
        parents = metadata.get("parents", [])
        current_id = parents[0] if parents else None
    return False


def upload_invoice_file(file_path, folder_id, mime_type):
    """Upload a file only into the configured Invoice Management folder tree."""
    service, configured_folder_id = get_invoice_drive_client()
    if not _is_invoice_folder_descendant(service, folder_id, configured_folder_id):
        raise ValueError(
            "Invoice upload folder is outside the configured Invoice Management folder."
        )

    file_path = Path(file_path)
    if not file_path.exists():
        raise FileNotFoundError(f"File to upload does not exist: {file_path}")

    metadata = {"name": file_path.name, "parents": [folder_id]}
    media = MediaFileUpload(str(file_path), mimetype=mime_type, resumable=True)
    return service.files().create(
        body=metadata,
        media_body=media,
        fields="id,name,webViewLink",
    ).execute()


# ---------------------------------------------------------------------
# WORD PLACEHOLDER REPLACEMENT
# ---------------------------------------------------------------------

def replace_paragraph_text(paragraph, replacements):
    """
    Replace placeholders even when Word has split a placeholder
    across multiple text runs.
    """

    original_text = paragraph.text

    if not original_text:
        return

    updated_text = original_text

    for placeholder, value in replacements.items():
        updated_text = updated_text.replace(
            placeholder,
            str(value if value is not None else ""),
        )

    if updated_text != original_text:
        paragraph.text = updated_text


def replace_in_table(table, replacements):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_paragraph_text(paragraph, replacements)

            for nested_table in cell.tables:
                replace_in_table(nested_table, replacements)


def replace_document_placeholders(document, replacements):
    """Replace placeholders throughout the document."""

    for paragraph in document.paragraphs:
        replace_paragraph_text(paragraph, replacements)

    for table in document.tables:
        replace_in_table(table, replacements)

    for section in document.sections:
        for paragraph in section.header.paragraphs:
            replace_paragraph_text(paragraph, replacements)

        for table in section.header.tables:
            replace_in_table(table, replacements)

        for paragraph in section.footer.paragraphs:
            replace_paragraph_text(paragraph, replacements)

        for table in section.footer.tables:
            replace_in_table(table, replacements)


# ---------------------------------------------------------------------
# REPEATABLE REVENUE-HEAD TABLE
# ---------------------------------------------------------------------

def populate_row(row, replacements):
    """Replace placeholders inside every cell of a table row."""

    for cell in row.cells:
        for paragraph in cell.paragraphs:
            replace_paragraph_text(paragraph, replacements)

        for nested_table in cell.tables:
            replace_in_table(nested_table, replacements)


def expand_revenue_head_rows(document, lines):
    """Expand the consolidated invoice detail row and fill every field."""

    source_table = None
    source_row = None

    # Find the repeatable row by its required revenue-head placeholder.
    for table in document.tables:
        for row in table.rows:
            row_text = " ".join(cell.text for cell in row.cells)
            if "{{REVENUE_HEAD}}" in row_text:
                source_table = table
                source_row = row
                break
        if source_row is not None:
            break

    if source_row is None:
        raise ValueError(
            "The consolidated Word template must contain a table row "
            "with the {{REVENUE_HEAD}} placeholder."
        )

    source_xml = source_row._tr
    parent = source_xml.getparent()

    if not lines:
        raise ValueError("Cannot expand an invoice without revenue-head lines.")

    # Insert one populated copy for each revenue-head line.
    for line_number, line in enumerate(lines, start=1):
        new_xml = copy.deepcopy(source_xml)
        source_xml.addprevious(new_xml)

        from docx.table import _Row
        new_row = _Row(new_xml, source_table)

        current_amount = Decimal(
            str(get_value(line, "current_amount", 0) or 0)
        )
        arrears_amount = Decimal(
            str(get_value(line, "arrears_amount", 0) or 0)
        )
        line_total = current_amount + arrears_amount

        replacements = {
            "{{LINE_NUMBER}}": str(line_number),
            "{{REVENUE_HEAD}}": get_value(line, "revenue_head", ""),
            "{{DESCRIPTION}}": get_value(line, "description", ""),
            "{{CURRENT_AMOUNT}}": format_amount(current_amount),
            "{{ARREARS_AMOUNT}}": format_amount(arrears_amount),
            "{{LINE_TOTAL}}": format_amount(line_total),
        }

        populate_row(new_row, replacements)

    # Remove the untouched placeholder row so it cannot appear in the PDF.
    parent.remove(source_xml)


# ---------------------------------------------------------------------
# INVOICE DATA
# ---------------------------------------------------------------------

def prepare_invoice_values(invoice):
    """Prepare consolidated invoice-level placeholders."""

    lines = get_value(invoice, "lines", []) or []

    current_total = sum(
        (
            Decimal(str(get_value(line, "current_amount", 0) or 0))
            for line in lines
        ),
        Decimal("0.00"),
    )

    arrears_total = sum(
        (
            Decimal(str(get_value(line, "arrears_amount", 0) or 0))
            for line in lines
        ),
        Decimal("0.00"),
    )

    grand_total = current_total + arrears_total

    invoice_number = get_value(invoice, "invoice_number")

    if not invoice_number:
        invoice_number = f"INV-{get_value(invoice, 'id', 'NEW')}"

    return {
        "{{ORGANISATION_NAME}}": get_value(
            invoice, "organisation_name"
        ),
        "{{ORGANISATION_ADDRESS}}": get_value(
            invoice, "organisation_address"
        ),
        "{{PHONE}}": get_value(invoice, "phone"),
        "{{EMAIL}}": get_value(invoice, "email"),

        "{{PAYER_NAME}}": get_value(invoice, "payer_name"),
        "{{PAYER_REFERENCE}}": get_value(invoice, "payer_reference"),
        "{{PAYER_ADDRESS}}": get_value(invoice, "payer_address"),

        "{{INVOICE_NUMBER}}": invoice_number,
        "{{INVOICE_DATE}}": format_date(
            get_value(invoice, "invoice_date")
        ),
        "{{DUE_DATE}}": format_date(
            get_value(invoice, "due_date")
        ),

        "{{TOTAL_CURRENT_AMOUNT}}": format_amount(current_total),
        "{{TOTAL_ARREARS_AMOUNT}}": format_amount(arrears_total),
        "{{GRAND_TOTAL}}": format_amount(grand_total),

        "{{CURRENCY}}": get_value(invoice, "currency", "NGN"),
        "{{NOTES}}": get_value(invoice, "notes"),
        "{{PAYMENT_DETAILS}}": get_value(
            invoice, "payment_details"
        ),
    }


# ---------------------------------------------------------------------
# WORD DOCUMENT GENERATION
# ---------------------------------------------------------------------

def generate_invoice_docx(invoice, template_file_path, output_path):
    """Generate one consolidated Word invoice for one payer."""

    template_path = download_invoice_template(template_file_path)

    document = Document(str(template_path))

    lines = get_value(invoice, "lines", []) or []

    if not lines:
        raise ValueError(
            "Cannot generate an invoice without revenue-head lines."
        )

    # First expand the repeatable revenue-head row.
    expand_revenue_head_rows(document, lines)

    # Then replace invoice-level placeholders.
    replacements = prepare_invoice_values(invoice)

    replace_document_placeholders(document, replacements)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    document.save(str(output_path))

    return output_path


# ---------------------------------------------------------------------
# WORD TO PDF CONVERSION
# ---------------------------------------------------------------------

def convert_word_to_pdf(docx_path, output_directory=None):
    """Convert a generated Word invoice into PDF using LibreOffice."""

    docx_path = Path(docx_path)

    if not docx_path.exists():
        raise FileNotFoundError(
            f"Word invoice does not exist: {docx_path}"
        )

    output_directory = Path(output_directory or docx_path.parent)
    output_directory.mkdir(parents=True, exist_ok=True)

    command = [
        "libreoffice",
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_directory),
        str(docx_path),
    ]

    result = subprocess.run(
        command,
        capture_output=True,
        text=True,
        timeout=180,
    )

    pdf_path = output_directory / f"{docx_path.stem}.pdf"

    if result.returncode != 0 or not pdf_path.exists():
        raise RuntimeError(
            "LibreOffice PDF conversion failed. "
            f"Output: {result.stdout} "
            f"Error: {result.stderr}"
        )

    return pdf_path


def generate_invoice_pdf(
    invoice=None,
    template_file_path=None,
    output_directory=None,
    invoice_data=None,
):
    """Generate one payer's consolidated invoice PDF.

    Accepts both invoice and invoice_data for router compatibility.
    """
    if invoice is None:
        invoice = invoice_data
    if invoice is None:
        raise ValueError("Invoice data was not supplied.")
    if not template_file_path:
        raise ValueError("A Word template file path was not supplied.")

    output_directory = Path(output_directory or OUTPUT_DIR)
    output_directory.mkdir(parents=True, exist_ok=True)

    invoice_number = get_value(invoice, "invoice_number")

    if not invoice_number:
        invoice_number = f"INV-{get_value(invoice, 'id', 'NEW')}"

    payer_name = get_value(invoice, "payer_name", "payer")

    filename = (
        f"{safe_filename(invoice_number)}_"
        f"{safe_filename(payer_name)}"
    )

    docx_path = output_directory / f"{filename}.docx"

    generate_invoice_docx(
        invoice=invoice,
        template_file_path=template_file_path,
        output_path=docx_path,
    )

    pdf_path = convert_word_to_pdf(
        docx_path,
        output_directory,
    )

    return pdf_path


# ---------------------------------------------------------------------
# MERGED PDF
# ---------------------------------------------------------------------

def merge_invoice_pdfs(pdf_paths, output_path):
    """Merge all individual payer invoices into one PDF."""

    writer = PdfWriter()

    valid_files = 0

    for pdf_path in pdf_paths:
        pdf_path = Path(pdf_path)

        if not pdf_path.exists():
            raise FileNotFoundError(
                f"Cannot merge missing invoice PDF: {pdf_path}"
            )

        reader = PdfReader(str(pdf_path))

        for page in reader.pages:
            writer.add_page(page)

        valid_files += 1

    if valid_files == 0:
        raise ValueError("There are no invoice PDFs to merge.")

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with open(output_path, "wb") as output_file:
        writer.write(output_file)

    return output_path


# ---------------------------------------------------------------------
# ZIP ARCHIVE
# ---------------------------------------------------------------------

def create_invoice_zip(pdf_paths, output_path):
    """Create a ZIP archive containing individual payer invoices."""

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(
        output_path,
        "w",
        compression=zipfile.ZIP_DEFLATED,
    ) as archive:

        for pdf_path in pdf_paths:
            pdf_path = Path(pdf_path)

            if not pdf_path.exists():
                raise FileNotFoundError(
                    f"Cannot archive missing invoice PDF: {pdf_path}"
                )

            archive.write(
                pdf_path,
                arcname=pdf_path.name,
            )

    return output_path


# ---------------------------------------------------------------------
# FINALISE AND UPLOAD INVOICE BATCH
# ---------------------------------------------------------------------

def finalize_invoice_batch(
    batch_name,
    pdf_paths,
    output_directory=None,
    output_format="both",
    batch_id=None,
    generated_at=None,
):
    """Store payer PDFs and create only the selected batch deliverables.

    output_format: individual (ZIP of payer PDFs), merged (one merged PDF),
    or both. Individual payer PDFs are always retained for invoice lookup.
    """
    pdf_paths = [Path(path) for path in pdf_paths]
    if not pdf_paths:
        raise ValueError("No individual invoice PDFs were supplied.")

    aliases = {
        "individual": "individual",
        "individual_pdfs": "individual",
        "zip": "individual",
        "merged": "merged",
        "merged_pdf": "merged",
        "both": "both",
    }
    selected_format = aliases.get(str(output_format or "both").strip().lower())
    if selected_format is None:
        raise ValueError("output_format must be individual, merged, or both.")

    output_directory = Path(output_directory or BATCH_DIR)
    output_directory.mkdir(parents=True, exist_ok=True)
    batch_filename = safe_filename(batch_name)
    merged_path = output_directory / f"{batch_filename}_MERGED.pdf"
    zip_path = output_directory / f"{batch_filename}_INDIVIDUAL_INVOICES.zip"

    service, root_folder_id, batch_folder_id = create_invoice_batch_drive_folder(
        batch_name=batch_name,
        batch_id=batch_id,
        generated_at=generated_at,
    )

    individual_pdfs = []
    for pdf_path in pdf_paths:
        uploaded = upload_invoice_file(
            file_path=pdf_path,
            folder_id=batch_folder_id,
            mime_type="application/pdf",
        )
        individual_pdfs.append({
            "file_name": pdf_path.name,
            "file_id": uploaded["id"],
            "web_view_link": uploaded.get("webViewLink"),
            "drive_path": f"google-drive:{uploaded['id']}",
        })

    merged_pdf = None
    zip_file = None

    if selected_format in ("merged", "both"):
        merge_invoice_pdfs(pdf_paths=pdf_paths, output_path=merged_path)
        merged_upload = upload_invoice_file(
            file_path=merged_path,
            folder_id=batch_folder_id,
            mime_type="application/pdf",
        )
        merged_pdf = {
            "file_id": merged_upload["id"],
            "file_name": merged_path.name,
            "web_view_link": merged_upload.get("webViewLink"),
            "drive_path": f"google-drive:{merged_upload['id']}",
        }

    if selected_format in ("individual", "both"):
        create_invoice_zip(pdf_paths=pdf_paths, output_path=zip_path)
        zip_upload = upload_invoice_file(
            file_path=zip_path,
            folder_id=batch_folder_id,
            mime_type="application/zip",
        )
        zip_file = {
            "file_id": zip_upload["id"],
            "file_name": zip_path.name,
            "web_view_link": zip_upload.get("webViewLink"),
            "drive_path": f"google-drive:{zip_upload['id']}",
        }

    return {
        "batch_name": batch_name,
        "batch_id": batch_id,
        "output_format": selected_format,
        "total_invoices": len(individual_pdfs),
        "individual_pdfs": individual_pdfs,
        "merged_pdf": merged_pdf,
        "zip_file": zip_file,
        "merged_pdf_path": merged_pdf["drive_path"] if merged_pdf else None,
        "zip_path": zip_file["drive_path"] if zip_file else None,
        "storage_folder_id": batch_folder_id,
        "storage_root_folder_id": root_folder_id,
        "status": "Completed",
    }

import re
import copy
import shutil
import zipfile
import subprocess

from pathlib import Path
from decimal import Decimal
from datetime import date, datetime
from zoneinfo import ZoneInfo

from docx import Document
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

from pypdf import PdfReader, PdfWriter

from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload


# ---------------------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------------------

BASE_DIR = Path("/tmp/invoice_management")
TEMPLATE_DIR = BASE_DIR / "templates"
OUTPUT_DIR = BASE_DIR / "output"
BATCH_DIR = BASE_DIR / "batches"

for directory in (TEMPLATE_DIR, OUTPUT_DIR, BATCH_DIR):
    directory.mkdir(parents=True, exist_ok=True)

DRIVE_SCOPE = ["https://www.googleapis.com/auth/drive"]


# ---------------------------------------------------------------------
# GENERAL HELPERS
# ---------------------------------------------------------------------

def get_value(obj, field, default=""):
    """Read a value from either a dictionary or an object."""
    if isinstance(obj, dict):
        return obj.get(field, default)

    return getattr(obj, field, default)


def format_amount(value):
    """Format monetary values to two decimal places."""
    if value is None or value == "":
        value = 0

    return f"{Decimal(str(value)):,.2f}"


def format_date(value):
    """Format dates consistently for invoices."""
    if not value:
        return ""

    if isinstance(value, datetime):
        return value.strftime("%d %B %Y")

    if isinstance(value, date):
        return value.strftime("%d %B %Y")

    return str(value)


def safe_filename(value):
    """Remove characters that are unsuitable for filenames."""
    value = str(value or "invoice")
    value = re.sub(r'[<>:"/\\|?*]', "_", value)
    value = re.sub(r"\s+", "_", value.strip())

    return value[:120]


# ---------------------------------------------------------------------
# GOOGLE DRIVE
# ---------------------------------------------------------------------

def get_invoice_drive_client():
    """
    Connect to Google Drive using the existing OAuth credentials.

    Invoice files are stored only in INVOICE_GOOGLE_DRIVE_FOLDER_ID.
    This does not use the Tenement Rate archive folder.
    """

    refresh_token = os.getenv("GOOGLE_REFRESH_TOKEN")
    client_id = os.getenv("GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_CLIENT_SECRET")

    folder_id = os.getenv("INVOICE_GOOGLE_DRIVE_FOLDER_ID")

    if not all([refresh_token, client_id, client_secret]):
        raise RuntimeError(
            "Google Drive OAuth environment variables are missing."
        )

    if not folder_id:
        raise RuntimeError(
            "INVOICE_GOOGLE_DRIVE_FOLDER_ID is not configured."
        )

    credentials = Credentials(
        token=None,
        refresh_token=refresh_token,
        token_uri="https://oauth2.googleapis.com/token",
        client_id=client_id,
        client_secret=client_secret,
        scopes=DRIVE_SCOPE,
    )

    service = build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False,
    )

    return service, folder_id


def extract_drive_file_id(file_path):
    """Extract the Google Drive ID from google-drive:<file_id>."""
    if not file_path:
        raise ValueError("Invoice template file path is missing.")

    file_path = str(file_path)

    if file_path.startswith("google-drive:"):
        return file_path.split(":", 1)[1]

    return None


def download_invoice_template(file_path):
    """Download a Word template from Google Drive or use a local file."""

    drive_file_id = extract_drive_file_id(file_path)

    if not drive_file_id:
        local_path = Path(file_path)

        if not local_path.exists():
            raise FileNotFoundError(
                f"Invoice template not found: {file_path}"
            )

        return local_path

    service, _ = get_invoice_drive_client()

    destination = TEMPLATE_DIR / f"{safe_filename(drive_file_id)}.docx"

    request = service.files().get_media(fileId=drive_file_id)

    from googleapiclient.http import MediaIoBaseDownload
    import io

    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)

    done = False

    while not done:
        _, done = downloader.next_chunk()

    destination.write_bytes(buffer.getvalue())

    return destination


def _find_or_create_drive_folder(service, name, parent_id):
    """Find a named child folder or create it beneath parent_id."""
    escaped_name = str(name).replace("\\", "\\\\").replace("'", "\\'")
    query = (
        f"name = '{escaped_name}' and "
        "mimeType = 'application/vnd.google-apps.folder' and "
        f"'{parent_id}' in parents and trashed = false"
    )
    result = service.files().list(
        q=query,
        spaces="drive",
        pageSize=100,
        fields="files(id,name)",
    ).execute()
    folders = result.get("files", [])
    if folders:
        return folders[0]["id"]

    created = service.files().create(
        body={
            "name": str(name),
            "mimeType": "application/vnd.google-apps.folder",
            "parents": [parent_id],
        },
        fields="id,name",
    ).execute()
    return created["id"]


def create_invoice_batch_drive_folder(batch_name, batch_id=None, generated_at=None):
    """Create INVOICE STORAGE/YYYY/MM/DD/Batch, using Lagos local date."""
    service, root_id = get_invoice_drive_client()
    local_now = generated_at or datetime.now(ZoneInfo("Africa/Lagos"))
    if isinstance(local_now, date) and not isinstance(local_now, datetime):
        local_now = datetime.combine(local_now, datetime.min.time(), tzinfo=ZoneInfo("Africa/Lagos"))
    elif local_now.tzinfo is None:
        local_now = local_now.replace(tzinfo=ZoneInfo("Africa/Lagos"))
    else:
        local_now = local_now.astimezone(ZoneInfo("Africa/Lagos"))

    year_id = _find_or_create_drive_folder(service, local_now.strftime("%Y"), root_id)
    month_id = _find_or_create_drive_folder(service, local_now.strftime("%m"), year_id)
    day_id = _find_or_create_drive_folder(service, local_now.strftime("%d"), month_id)
    batch_label = safe_filename(batch_name)
    if batch_id is not None:
        batch_label = f"{batch_label}_Batch_{batch_id}"
    batch_folder_id = _find_or_create_drive_folder(service, batch_label, day_id)
    return service, root_id, batch_folder_id


def _is_invoice_folder_descendant(service, folder_id, root_id):
    """Verify that folder_id is the Invoice Management root or its child."""
    current_id = folder_id
    visited = set()
    while current_id and current_id not in visited:
        if current_id == root_id:
            return True
        visited.add(current_id)
        metadata = service.files().get(
            fileId=current_id,
            fields="id,parents,mimeType",
        ).execute()
        parents = metadata.get("parents", [])
        current_id = parents[0] if parents else None
    return False


def upload_invoice_file(file_path, folder_id, mime_type):
    """Upload a file only into the configured Invoice Management folder tree."""
    service, configured_folder_id = get_invoice_drive_client()
    if not _is_invoice_folder_descendant(service, folder_id, configured_folder_id):
        raise ValueError(
            "Invoice upload folder is outside the configured Invoice Management folder."
        )

    file_path = Path(file_path)
    if not file_path.exists():
        raise FileNotFoundError(f"File to upload does not exist: {file_path}")

    metadata = {"name": file_path.name, "parents": [folder_id]}
    media = MediaFileUpload(str(file_path), mimetype=mime_type, resumable=True)
    return service.files().create(
        body=metadata,
        media_body=media,
        fields="id,name,webViewLink",
    ).execute()


# ---------------------------------------------------------------------
# WORD PLACEHOLDER REPLACEMENT
# ---------------------------------------------------------------------

def replace_paragraph_text(paragraph, replacements):
    """
    Replace placeholders even when Word has split a placeholder
    across multiple text runs.
    """

    original_text = paragraph.text

    if not original_text:
        return

    updated_text = original_text

    for placeholder, value in replacements.items():
        updated_text = updated_text.replace(
            placeholder,
            str(value if value is not None else ""),
        )

    if updated_text != original_text:
        paragraph.text = updated_text


def replace_in_table(table, replacements):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_paragraph_text(paragraph, replacements)

            for nested_table in cell.tables:
                replace_in_table(nested_table, replacements)


def replace_document_placeholders(document, replacements):
    """Replace placeholders throughout the document."""

    for paragraph in document.paragraphs:
        replace_paragraph_text(paragraph, replacements)

    for table in document.tables:
        replace_in_table(table, replacements)

    for section in document.sections:
        for paragraph in section.header.paragraphs:
            replace_paragraph_text(paragraph, replacements)

        for table in section.header.tables:
            replace_in_table(table, replacements)

        for paragraph in section.footer.paragraphs:
            replace_paragraph_text(paragraph, replacements)

        for table in section.footer.tables:
            replace_in_table(table, replacements)


# ---------------------------------------------------------------------
# REPEATABLE REVENUE-HEAD TABLE
# ---------------------------------------------------------------------

def populate_row(row, replacements):
    """Replace placeholders inside every cell of a table row."""

    for cell in row.cells:
        for paragraph in cell.paragraphs:
            replace_paragraph_text(paragraph, replacements)

        for nested_table in cell.tables:
            replace_in_table(nested_table, replacements)


def expand_revenue_head_rows(document, lines):
    """Expand the consolidated invoice detail row and fill every field."""

    source_table = None
    source_row = None

    # Find the repeatable row by its required revenue-head placeholder.
    for table in document.tables:
        for row in table.rows:
            row_text = " ".join(cell.text for cell in row.cells)
            if "{{REVENUE_HEAD}}" in row_text:
                source_table = table
                source_row = row
                break
        if source_row is not None:
            break

    if source_row is None:
        raise ValueError(
            "The consolidated Word template must contain a table row "
            "with the {{REVENUE_HEAD}} placeholder."
        )

    source_xml = source_row._tr
    parent = source_xml.getparent()

    if not lines:
        raise ValueError("Cannot expand an invoice without revenue-head lines.")

    # Insert one populated copy for each revenue-head line.
    for line_number, line in enumerate(lines, start=1):
        new_xml = copy.deepcopy(source_xml)
        source_xml.addprevious(new_xml)

        from docx.table import _Row
        new_row = _Row(new_xml, source_table)

        current_amount = Decimal(
            str(get_value(line, "current_amount", 0) or 0)
        )
        arrears_amount = Decimal(
            str(get_value(line, "arrears_amount", 0) or 0)
        )
        line_total = current_amount + arrears_amount

        replacements = {
            "{{LINE_NUMBER}}": str(line_number),
            "{{REVENUE_HEAD}}": get_value(line, "revenue_head", ""),
            "{{DESCRIPTION}}": get_value(line, "description", ""),
            "{{CURRENT_AMOUNT}}": format_amount(current_amount),
            "{{ARREARS_AMOUNT}}": format_amount(arrears_amount),
            "{{LINE_TOTAL}}": format_amount(line_total),
        }

        populate_row(new_row, replacements)

    # Remove the untouched placeholder row so it cannot appear in the PDF.
    parent.remove(source_xml)


# ---------------------------------------------------------------------
# INVOICE DATA
# ---------------------------------------------------------------------

def prepare_invoice_values(invoice):
    """Prepare consolidated invoice-level placeholders."""

    lines = get_value(invoice, "lines", []) or []

    current_total = sum(
        (
            Decimal(str(get_value(line, "current_amount", 0) or 0))
            for line in lines
        ),
        Decimal("0.00"),
    )

    arrears_total = sum(
        (
            Decimal(str(get_value(line, "arrears_amount", 0) or 0))
            for line in lines
        ),
        Decimal("0.00"),
    )

    grand_total = current_total + arrears_total

    invoice_number = get_value(invoice, "invoice_number")

    if not invoice_number:
        invoice_number = f"INV-{get_value(invoice, 'id', 'NEW')}"

    return {
        "{{ORGANISATION_NAME}}": get_value(
            invoice, "organisation_name"
        ),
        "{{ORGANISATION_ADDRESS}}": get_value(
            invoice, "organisation_address"
        ),
        "{{PHONE}}": get_value(invoice, "phone"),
        "{{EMAIL}}": get_value(invoice, "email"),

        "{{PAYER_NAME}}": get_value(invoice, "payer_name"),
        "{{PAYER_REFERENCE}}": get_value(invoice, "payer_reference"),
        "{{PAYER_ADDRESS}}": get_value(invoice, "payer_address"),

        "{{INVOICE_NUMBER}}": invoice_number,
        "{{INVOICE_DATE}}": format_date(
            get_value(invoice, "invoice_date")
        ),
        "{{DUE_DATE}}": format_date(
            get_value(invoice, "due_date")
        ),

        "{{TOTAL_CURRENT_AMOUNT}}": format_amount(current_total),
        "{{TOTAL_ARREARS_AMOUNT}}": format_amount(arrears_total),
        "{{GRAND_TOTAL}}": format_amount(grand_total),

        "{{CURRENCY}}": get_value(invoice, "currency", "NGN"),
        "{{NOTES}}": get_value(invoice, "notes"),
        "{{PAYMENT_DETAILS}}": get_value(
            invoice, "payment_details"
        ),
    }


# ---------------------------------------------------------------------
# WORD DOCUMENT GENERATION
# ---------------------------------------------------------------------

def generate_invoice_docx(invoice, template_file_path, output_path):
    """Generate one consolidated Word invoice for one payer."""

    template_path = download_invoice_template(template_file_path)

    document = Document(str(template_path))

    lines = get_value(invoice, "lines", []) or []

    if not lines:
        raise ValueError(
            "Cannot generate an invoice without revenue-head lines."
        )

    # First expand the repeatable revenue-head row.
    expand_revenue_head_rows(document, lines)

    # Then replace invoice-level placeholders.
    replacements = prepare_invoice_values(invoice)

    replace_document_placeholders(document, replacements)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    document.save(str(output_path))

    return output_path


# ---------------------------------------------------------------------
# WORD TO PDF CONVERSION
# ---------------------------------------------------------------------

def convert_word_to_pdf(docx_path, output_directory=None):
    """Convert a generated Word invoice into PDF using LibreOffice."""

    docx_path = Path(docx_path)

    if not docx_path.exists():
        raise FileNotFoundError(
            f"Word invoice does not exist: {docx_path}"
        )

    output_directory = Path(output_directory or docx_path.parent)
    output_directory.mkdir(parents=True, exist_ok=True)

    command = [
        "libreoffice",
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_directory),
        str(docx_path),
    ]

    result = subprocess.run(
        command,
        capture_output=True,
        text=True,
        timeout=180,
    )

    pdf_path = output_directory / f"{docx_path.stem}.pdf"

    if result.returncode != 0 or not pdf_path.exists():
        raise RuntimeError(
            "LibreOffice PDF conversion failed. "
            f"Output: {result.stdout} "
            f"Error: {result.stderr}"
        )

    return pdf_path


def generate_invoice_pdf(
    invoice=None,
    template_file_path=None,
    output_directory=None,
    invoice_data=None,
):
    """Generate one payer's consolidated invoice PDF.

    Accepts both invoice and invoice_data for router compatibility.
    """
    if invoice is None:
        invoice = invoice_data
    if invoice is None:
        raise ValueError("Invoice data was not supplied.")
    if not template_file_path:
        raise ValueError("A Word template file path was not supplied.")

    output_directory = Path(output_directory or OUTPUT_DIR)
    output_directory.mkdir(parents=True, exist_ok=True)

    invoice_number = get_value(invoice, "invoice_number")

    if not invoice_number:
        invoice_number = f"INV-{get_value(invoice, 'id', 'NEW')}"

    payer_name = get_value(invoice, "payer_name", "payer")

    filename = (
        f"{safe_filename(invoice_number)}_"
        f"{safe_filename(payer_name)}"
    )

    docx_path = output_directory / f"{filename}.docx"

    generate_invoice_docx(
        invoice=invoice,
        template_file_path=template_file_path,
        output_path=docx_path,
    )

    pdf_path = convert_word_to_pdf(
        docx_path,
        output_directory,
    )

    return pdf_path


# ---------------------------------------------------------------------
# MERGED PDF
# ---------------------------------------------------------------------

def merge_invoice_pdfs(pdf_paths, output_path):
    """Merge all individual payer invoices into one PDF."""

    writer = PdfWriter()

    valid_files = 0

    for pdf_path in pdf_paths:
        pdf_path = Path(pdf_path)

        if not pdf_path.exists():
            raise FileNotFoundError(
                f"Cannot merge missing invoice PDF: {pdf_path}"
            )

        reader = PdfReader(str(pdf_path))

        for page in reader.pages:
            writer.add_page(page)

        valid_files += 1

    if valid_files == 0:
        raise ValueError("There are no invoice PDFs to merge.")

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with open(output_path, "wb") as output_file:
        writer.write(output_file)

    return output_path


# ---------------------------------------------------------------------
# ZIP ARCHIVE
# ---------------------------------------------------------------------

def create_invoice_zip(pdf_paths, output_path):
    """Create a ZIP archive containing individual payer invoices."""

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(
        output_path,
        "w",
        compression=zipfile.ZIP_DEFLATED,
    ) as archive:

        for pdf_path in pdf_paths:
            pdf_path = Path(pdf_path)

            if not pdf_path.exists():
                raise FileNotFoundError(
                    f"Cannot archive missing invoice PDF: {pdf_path}"
                )

            archive.write(
                pdf_path,
                arcname=pdf_path.name,
            )

    return output_path


# ---------------------------------------------------------------------
# FINALISE AND UPLOAD INVOICE BATCH
# ---------------------------------------------------------------------

def finalize_invoice_batch(
    batch_name,
    pdf_paths,
    output_directory=None,
    output_format="both",
    batch_id=None,
    generated_at=None,
):
    """Store payer PDFs and create only the selected batch deliverables.

    output_format: individual (ZIP of payer PDFs), merged (one merged PDF),
    or both. Individual payer PDFs are always retained for invoice lookup.
    """
    pdf_paths = [Path(path) for path in pdf_paths]
    if not pdf_paths:
        raise ValueError("No individual invoice PDFs were supplied.")

    aliases = {
        "individual": "individual",
        "individual_pdfs": "individual",
        "zip": "individual",
        "merged": "merged",
        "merged_pdf": "merged",
        "both": "both",
    }
    selected_format = aliases.get(str(output_format or "both").strip().lower())
    if selected_format is None:
        raise ValueError("output_format must be individual, merged, or both.")

    output_directory = Path(output_directory or BATCH_DIR)
    output_directory.mkdir(parents=True, exist_ok=True)
    batch_filename = safe_filename(batch_name)
    merged_path = output_directory / f"{batch_filename}_MERGED.pdf"
    zip_path = output_directory / f"{batch_filename}_INDIVIDUAL_INVOICES.zip"

    service, root_folder_id, batch_folder_id = create_invoice_batch_drive_folder(
        batch_name=batch_name,
        batch_id=batch_id,
        generated_at=generated_at,
    )

    individual_pdfs = []
    for pdf_path in pdf_paths:
        uploaded = upload_invoice_file(
            file_path=pdf_path,
            folder_id=batch_folder_id,
            mime_type="application/pdf",
        )
        individual_pdfs.append({
            "file_name": pdf_path.name,
            "file_id": uploaded["id"],
            "web_view_link": uploaded.get("webViewLink"),
            "drive_path": f"google-drive:{uploaded['id']}",
        })

    merged_pdf = None
    zip_file = None

    if selected_format in ("merged", "both"):
        merge_invoice_pdfs(pdf_paths=pdf_paths, output_path=merged_path)
        merged_upload = upload_invoice_file(
            file_path=merged_path,
            folder_id=batch_folder_id,
            mime_type="application/pdf",
        )
        merged_pdf = {
            "file_id": merged_upload["id"],
            "file_name": merged_path.name,
            "web_view_link": merged_upload.get("webViewLink"),
            "drive_path": f"google-drive:{merged_upload['id']}",
        }

    if selected_format in ("individual", "both"):
        create_invoice_zip(pdf_paths=pdf_paths, output_path=zip_path)
        zip_upload = upload_invoice_file(
            file_path=zip_path,
            folder_id=batch_folder_id,
            mime_type="application/zip",
        )
        zip_file = {
            "file_id": zip_upload["id"],
            "file_name": zip_path.name,
            "web_view_link": zip_upload.get("webViewLink"),
            "drive_path": f"google-drive:{zip_upload['id']}",
        }

    return {
        "batch_name": batch_name,
        "batch_id": batch_id,
        "output_format": selected_format,
        "total_invoices": len(individual_pdfs),
        "individual_pdfs": individual_pdfs,
        "merged_pdf": merged_pdf,
        "zip_file": zip_file,
        "merged_pdf_path": merged_pdf["drive_path"] if merged_pdf else None,
        "zip_path": zip_file["drive_path"] if zip_file else None,
        "storage_folder_id": batch_folder_id,
        "storage_root_folder_id": root_folder_id,
        "status": "Completed",
    }
