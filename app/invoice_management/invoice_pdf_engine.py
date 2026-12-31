
"""
Invoice PDF Engine

Generates one consolidated invoice per payer, with multiple revenue-head
line items. Converts Word templates to PDF, merges individual PDFs,
creates a ZIP archive, and stores invoice files in the dedicated
Invoice Management Google Drive folder.
"""
"""Invoice PDF Engine.

Generates one consolidated invoice per payer, converts Word templates to PDF,
merges PDFs, creates ZIP archives and stores outputs in the dedicated Invoice
Management Google Drive folder using Year/Month/Day/Batch subfolders.
"""

import os
import re
import copy
import io
import zipfile
import subprocess
from pathlib import Path
from decimal import Decimal
from datetime import date, datetime, timezone
from zoneinfo import ZoneInfo

from docx import Document
from docx.table import _Row
from pypdf import PdfReader, PdfWriter
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseDownload

BASE_DIR = Path('/tmp/invoice_management')
TEMPLATE_DIR = BASE_DIR / 'templates'
OUTPUT_DIR = BASE_DIR / 'output'
BATCH_DIR = BASE_DIR / 'batches'
for directory in (TEMPLATE_DIR, OUTPUT_DIR, BATCH_DIR):
    directory.mkdir(parents=True, exist_ok=True)

DRIVE_SCOPE = ['https://www.googleapis.com/auth/drive']
LAGOS = ZoneInfo('Africa/Lagos')
FOLDER_MIME = 'application/vnd.google-apps.folder'


def get_value(obj, field, default=''):
    if isinstance(obj, dict):
        return obj.get(field, default)
    return getattr(obj, field, default)


def format_amount(value):
    if value is None or value == '':
        value = 0
    return f"{Decimal(str(value)):,.2f}"


def format_date(value):
    if not value:
        return ''
    if isinstance(value, (datetime, date)):
        return value.strftime('%d %B %Y')
    return str(value)


def safe_filename(value):
    value = str(value or 'invoice')
    value = re.sub(r'[<>:"/\\|?*]', '_', value)
    value = re.sub(r'\s+', '_', value.strip())
    return value[:120]


def iter_table_rows(table):
    for row in table.rows:
        yield row
        for cell in row.cells:
            for nested in cell.tables:
                yield from iter_table_rows(nested)


def iter_document_tables(tables):
    for table in tables:
        yield table
        for row in table.rows:
            for cell in row.cells:
                yield from iter_document_tables(cell.tables)


# ----------------------------- GOOGLE DRIVE -----------------------------

def get_invoice_drive_client():
    """Connect using the dedicated Invoice Management Drive root."""
    refresh_token = os.getenv('GOOGLE_REFRESH_TOKEN')
    client_id = os.getenv('GOOGLE_CLIENT_ID')
    client_secret = os.getenv('GOOGLE_CLIENT_SECRET')
    folder_id = os.getenv('INVOICE_GOOGLE_DRIVE_FOLDER_ID')
    if not all((refresh_token, client_id, client_secret)):
        raise RuntimeError('Google Drive OAuth environment variables are missing.')
    if not folder_id:
        raise RuntimeError('INVOICE_GOOGLE_DRIVE_FOLDER_ID is not configured.')
    credentials = Credentials(
        token=None, refresh_token=refresh_token,
        token_uri='https://oauth2.googleapis.com/token',
        client_id=client_id, client_secret=client_secret,
        scopes=DRIVE_SCOPE,
    )
    service = build('drive', 'v3', credentials=credentials, cache_discovery=False)
    return service, folder_id


def extract_drive_file_id(file_path):
    if not file_path:
        raise ValueError('Invoice file path is missing.')
    value = str(file_path)
    if value.startswith('google-drive:'):
        file_id = value.split(':', 1)[1].strip()
        if not file_id:
            raise ValueError('Google Drive file ID is missing.')
        return file_id
    return None


def _drive_escape(value):
    return str(value).replace('\\', '\\\\').replace("'", "\\'")


def _find_or_create_drive_folder(service, parent_id, folder_name):
    name = _drive_escape(folder_name)
    query = (
        f"'{parent_id}' in parents and name = '{name}' and "
        f"mimeType = '{FOLDER_MIME}' and trashed = false"
    )
    response = service.files().list(
        q=query, spaces='drive', pageSize=100,
        fields='files(id,name)',
    ).execute()
    matches = response.get('files', [])
    if matches:
        return matches[0]['id']
    created = service.files().create(
        body={'name': str(folder_name), 'mimeType': FOLDER_MIME,
              'parents': [parent_id]},
        fields='id,name',
    ).execute()
    return created['id']


def _as_lagos_datetime(value=None):
    if value is None:
        return datetime.now(LAGOS)
    if isinstance(value, str):
        value = datetime.fromisoformat(value.replace('Z', '+00:00'))
    if not isinstance(value, datetime):
        raise TypeError('generated_at must be a datetime, ISO datetime string, or None.')
    if value.tzinfo is None:
        # Naive timestamps supplied by this application represent Lagos time.
        return value.replace(tzinfo=LAGOS)
    return value.astimezone(LAGOS)


def create_invoice_batch_drive_folder(batch_name, generated_at=None, batch_id=None):
    """Create/reuse INVOICE ROOT/YYYY/MM/DD/Batch Name and return its Drive ID."""
    service, root_id = get_invoice_drive_client()
    stamp = _as_lagos_datetime(generated_at)
    year_id = _find_or_create_drive_folder(service, root_id, stamp.strftime('%Y'))
    month_id = _find_or_create_drive_folder(service, year_id, stamp.strftime('%m'))
    day_id = _find_or_create_drive_folder(service, month_id, stamp.strftime('%d'))
    name = safe_filename(batch_name or 'Invoice_Batch')
    if batch_id is not None:
        name = f'{name}_{safe_filename(batch_id)}'
    return _find_or_create_drive_folder(service, day_id, name)


def download_invoice_template(file_path):
    drive_id = extract_drive_file_id(file_path)
    if not drive_id:
        path = Path(file_path)
        if not path.is_file():
            raise FileNotFoundError(f'Invoice template not found: {file_path}')
        return path
    service, _ = get_invoice_drive_client()
    destination = TEMPLATE_DIR / f'{safe_filename(drive_id)}.docx'
    request = service.files().get_media(fileId=drive_id)
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    destination.write_bytes(buffer.getvalue())
    if not destination.is_file() or destination.stat().st_size == 0:
        raise RuntimeError('The Word template downloaded from Google Drive is empty.')
    return destination


def download_invoice_file(file_path):
    """Return local or Google Drive file contents as bytes."""
    if not file_path:
        raise ValueError('Invoice file path is missing.')
    drive_id = extract_drive_file_id(file_path)
    if not drive_id:
        path = Path(file_path)
        if not path.is_file():
            raise FileNotFoundError(f'Invoice file not found: {file_path}')
        return path.read_bytes()
    service, _ = get_invoice_drive_client()
    request = service.files().get_media(fileId=drive_id)
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    contents = buffer.getvalue()
    if not contents:
        raise RuntimeError('The downloaded invoice file is empty.')
    return contents


def upload_invoice_file(file_path, folder_id, mime_type):
    """Upload a local file to the supplied folder within the configured Drive."""
    if not folder_id:
        raise ValueError('Invoice upload folder ID is missing.')
    file_path = Path(file_path)
    if not file_path.is_file():
        raise FileNotFoundError(f'File to upload does not exist: {file_path}')
    service, _ = get_invoice_drive_client()
    metadata = {'name': file_path.name, 'parents': [folder_id]}
    media = MediaFileUpload(str(file_path), mimetype=mime_type, resumable=True)
    return service.files().create(
        body=metadata, media_body=media,
        fields='id,name,webViewLink',
    ).execute()


# ------------------------- WORD PLACEHOLDER ENGINE ------------------------

def replace_paragraph_text(paragraph, replacements):
    runs = paragraph.runs
    if not runs:
        original = paragraph.text
        updated = original
        for key, value in replacements.items():
            updated = updated.replace(key, str(value if value is not None else ''))
        if updated != original:
            paragraph.text = updated
        return
    original = ''.join(run.text for run in runs)
    if not original:
        return
    updated = original
    for key, value in replacements.items():
        updated = updated.replace(key, str(value if value is not None else ''))
    if updated == original:
        return
    runs[0].text = updated
    for run in runs[1:]:
        run.text = ''


def replace_in_table(table, replacements):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_paragraph_text(paragraph, replacements)
            for nested in cell.tables:
                replace_in_table(nested, replacements)


def replace_document_placeholders(document, replacements):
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


def populate_row(row, replacements):
    for cell in row.cells:
        for paragraph in cell.paragraphs:
            replace_paragraph_text(paragraph, replacements)
        for nested in cell.tables:
            replace_in_table(nested, replacements)


def expand_revenue_head_rows(document, lines):
    if not lines:
        raise ValueError('Cannot expand an invoice without revenue-head lines.')
    source_table = source_row = None
    for table in iter_document_tables(document.tables):
        for row in table.rows:
            if '{{REVENUE_HEAD}}' in ' '.join(cell.text for cell in row.cells):
                source_table, source_row = table, row
                break
        if source_row is not None:
            break
    if source_row is None:
        raise ValueError('The consolidated Word template must contain a table row with {{REVENUE_HEAD}}.')
    source_xml = source_row._tr
    parent = source_xml.getparent()
    if parent is None:
        raise ValueError('The revenue-head template row has no valid parent.')
    for number, line in enumerate(lines, start=1):
        new_xml = copy.deepcopy(source_xml)
        source_xml.addprevious(new_xml)
        new_row = _Row(new_xml, source_table)
        current = Decimal(str(get_value(line, 'current_amount', 0) or 0))
        arrears = Decimal(str(get_value(line, 'arrears_amount', 0) or 0))
        populate_row(new_row, {
            '{{LINE_NUMBER}}': str(number),
            '{{REVENUE_HEAD}}': get_value(line, 'revenue_head', ''),
            '{{DESCRIPTION}}': get_value(line, 'description', ''),
            '{{CURRENT_AMOUNT}}': format_amount(current),
            '{{ARREARS_AMOUNT}}': format_amount(arrears),
            '{{LINE_TOTAL}}': format_amount(current + arrears),
        })
    parent.remove(source_xml)


def prepare_invoice_values(invoice):
    lines = get_value(invoice, 'lines', []) or []
    current_total = sum((Decimal(str(get_value(x, 'current_amount', 0) or 0)) for x in lines), Decimal('0.00'))
    arrears_total = sum((Decimal(str(get_value(x, 'arrears_amount', 0) or 0)) for x in lines), Decimal('0.00'))
    invoice_number = get_value(invoice, 'invoice_number') or f"INV-{get_value(invoice, 'id', 'NEW')}"
    return {
        '{{ORGANISATION_NAME}}': get_value(invoice, 'organisation_name'),
        '{{ORGANISATION_ADDRESS}}': get_value(invoice, 'organisation_address'),
        '{{PHONE}}': get_value(invoice, 'phone'),
        '{{EMAIL}}': get_value(invoice, 'email'),
        '{{PAYER_NAME}}': get_value(invoice, 'payer_name'),
        '{{PAYER_REFERENCE}}': get_value(invoice, 'payer_reference'),
        '{{PAYER_ADDRESS}}': get_value(invoice, 'payer_address'),
        '{{INVOICE_NUMBER}}': invoice_number,
        '{{INVOICE_DATE}}': format_date(get_value(invoice, 'invoice_date')),
        '{{DUE_DATE}}': format_date(get_value(invoice, 'due_date')),
        '{{TOTAL_CURRENT_AMOUNT}}': format_amount(current_total),
        '{{TOTAL_ARREARS_AMOUNT}}': format_amount(arrears_total),
        '{{GRAND_TOTAL}}': format_amount(current_total + arrears_total),
        '{{CURRENCY}}': get_value(invoice, 'currency', 'NGN'),
        '{{NOTES}}': get_value(invoice, 'notes'),
        '{{PAYMENT_DETAILS}}': get_value(invoice, 'payment_details'),
    }


def generate_invoice_docx(invoice, template_file_path, output_path):
    template = download_invoice_template(template_file_path)
    document = Document(str(template))
    lines = get_value(invoice, 'lines', []) or []
    if not lines:
        raise ValueError('Cannot generate an invoice without revenue-head lines.')
    expand_revenue_head_rows(document, lines)
    replace_document_placeholders(document, prepare_invoice_values(invoice))
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(output_path))
    return output_path


def convert_word_to_pdf(docx_path, output_directory=None):
    docx_path = Path(docx_path)
    if not docx_path.is_file():
        raise FileNotFoundError(f'Word invoice does not exist: {docx_path}')
    output_directory = Path(output_directory or docx_path.parent)
    output_directory.mkdir(parents=True, exist_ok=True)
    result = subprocess.run(
        ['libreoffice', '--headless', '--convert-to', 'pdf',
         '--outdir', str(output_directory), str(docx_path)],
        capture_output=True, text=True, timeout=180,
    )
    pdf_path = output_directory / f'{docx_path.stem}.pdf'
    if result.returncode != 0 or not pdf_path.is_file():
        raise RuntimeError(f'LibreOffice PDF conversion failed. Output: {result.stdout} Error: {result.stderr}')
    return pdf_path


def generate_invoice_pdf(invoice=None, template_file_path=None, output_directory=None, invoice_data=None):
    if invoice is None:
        invoice = invoice_data
    if invoice is None:
        raise ValueError('Invoice data was not supplied.')
    if not template_file_path:
        raise ValueError('A Word template file path was not supplied.')
    output_directory = Path(output_directory or OUTPUT_DIR)
    output_directory.mkdir(parents=True, exist_ok=True)
    invoice_number = get_value(invoice, 'invoice_number') or f"INV-{get_value(invoice, 'id', 'NEW')}"
    payer_name = get_value(invoice, 'payer_name', 'payer')
    filename = f'{safe_filename(invoice_number)}_{safe_filename(payer_name)}'
    docx_path = output_directory / f'{filename}.docx'
    generate_invoice_docx(invoice, template_file_path, docx_path)
    return convert_word_to_pdf(docx_path, output_directory)


# ------------------------------ PDF OUTPUTS -------------------------------

def merge_invoice_pdfs(pdf_paths, output_path):
    writer = PdfWriter()
    count = 0
    for item in pdf_paths:
        path = Path(item)
        if not path.is_file():
            raise FileNotFoundError(f'Cannot merge missing invoice PDF: {path}')
        reader = PdfReader(str(path))
        for page in reader.pages:
            writer.add_page(page)
        count += 1
    if count == 0:
        raise ValueError('There are no invoice PDFs to merge.')
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open('wb') as stream:
        writer.write(stream)
    return output_path


def create_invoice_zip(pdf_paths, output_path):
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_path, 'w', compression=zipfile.ZIP_DEFLATED) as archive:
        for item in pdf_paths:
            path = Path(item)
            if not path.is_file():
                raise FileNotFoundError(f'Cannot archive missing invoice PDF: {path}')
            archive.write(path, arcname=path.name)
    return output_path


def finalize_invoice_batch(
    batch_name, pdf_paths, output_directory=None,
    batch_id=None, output_format='both', generated_at=None,
):
    """Create/upload requested outputs; accepts legacy three-argument calls.

    individual = individual PDFs plus ZIP; merged = merged PDF only;
    both = individual PDFs, ZIP and merged PDF.
    """
    paths = [Path(p) for p in (pdf_paths or [])]
    if not paths:
        raise ValueError('No individual invoice PDFs were supplied.')
    output_format = str(output_format or 'both').strip().lower()
    if output_format not in {'individual', 'merged', 'both'}:
        raise ValueError('output_format must be individual, merged, or both.')
    output_dir = Path(output_directory or BATCH_DIR)
    output_dir.mkdir(parents=True, exist_ok=True)
    stem = safe_filename(batch_name)
    include_individual = output_format in {'individual', 'both'}
    include_merged = output_format in {'merged', 'both'}
    merged_path = output_dir / f'{stem}_MERGED.pdf'
    zip_path = output_dir / f'{stem}_INDIVIDUAL_INVOICES.zip'
    if include_merged:
        merge_invoice_pdfs(paths, merged_path)
    if include_individual:
        create_invoice_zip(paths, zip_path)
    folder_id = create_invoice_batch_drive_folder(batch_name, generated_at, batch_id)
    individual = []
    if include_individual:
        for path in paths:
            uploaded = upload_invoice_file(path, folder_id, 'application/pdf')
            individual.append({
                'file_name': path.name, 'file_id': uploaded['id'],
                'web_view_link': uploaded.get('webViewLink'),
                'drive_path': f"google-drive:{uploaded['id']}",
            })
    merged = None
    if include_merged:
        uploaded = upload_invoice_file(merged_path, folder_id, 'application/pdf')
        merged = {
            'file_id': uploaded['id'], 'file_name': merged_path.name,
            'web_view_link': uploaded.get('webViewLink'),
            'drive_path': f"google-drive:{uploaded['id']}",
        }
    zip_file = None
    if include_individual:
        uploaded = upload_invoice_file(zip_path, folder_id, 'application/zip')
        zip_file = {
            'file_id': uploaded['id'], 'file_name': zip_path.name,
            'web_view_link': uploaded.get('webViewLink'),
            'drive_path': f"google-drive:{uploaded['id']}",
        }
    return {
        'batch_name': batch_name, 'total_invoices': len(individual) if include_individual else len(paths),
        'individual_pdfs': individual, 'merged_pdf': merged, 'zip_file': zip_file,
        'merged_pdf_path': merged['drive_path'] if merged else None,
        'zip_path': zip_file['drive_path'] if zip_file else None,
        'storage_folder_id': folder_id, 'output_format': output_format,
        'status': 'Completed',
    }

import os
import re
import copy
import io
import zipfile
import subprocess

from pathlib import Path
from decimal import Decimal
from datetime import date, datetime

from docx import Document
from docx.table import _Row

from pypdf import PdfReader, PdfWriter

from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseDownload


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
    """Remove characters unsuitable for filenames."""
    value = str(value or "invoice")
    value = re.sub(r'[<>:"/\\|?*]', "_", value)
    value = re.sub(r"\s+", "_", value.strip())

    return value[:120]


def iter_table_rows(table):
    """
    Yield rows from a table and recursively from nested tables.
    """
    for row in table.rows:
        yield row

        for cell in row.cells:
            for nested_table in cell.tables:
                yield from iter_table_rows(nested_table)


def iter_document_tables(tables):
    """
    Yield document tables, including nested tables.
    """
    for table in tables:
        yield table

        for row in table.rows:
            for cell in row.cells:
                yield from iter_document_tables(cell.tables)


# ---------------------------------------------------------------------
# GOOGLE DRIVE
# ---------------------------------------------------------------------

def get_invoice_drive_client():
    """
    Connect to Google Drive using existing OAuth credentials.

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
        file_id = file_path.split(":", 1)[1].strip()

        if not file_id:
            raise ValueError("Google Drive template ID is missing.")

        return file_id

    return None


def download_invoice_template(file_path):
    """Download a Word template from Drive or use a local file."""

    drive_file_id = extract_drive_file_id(file_path)

    if not drive_file_id:
        local_path = Path(file_path)

        if not local_path.is_file():
            raise FileNotFoundError(
                f"Invoice template not found: {file_path}"
            )

        return local_path

    service, _ = get_invoice_drive_client()

    destination = (
        TEMPLATE_DIR /
        f"{safe_filename(drive_file_id)}.docx"
    )

    request = service.files().get_media(fileId=drive_file_id)

    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)

    done = False

    while not done:
        _, done = downloader.next_chunk()

    destination.write_bytes(buffer.getvalue())

    if not destination.is_file() or destination.stat().st_size == 0:
        raise RuntimeError(
            "The Word template downloaded from Google Drive is empty."
        )

    return destination

def download_invoice_file(file_path):
    """
    Retrieve an individual invoice PDF from Google Drive
    or from a local file.

    Returns the file contents as bytes.
    """

    if not file_path:
        raise ValueError("Invoice PDF file path is missing.")

    file_path = str(file_path)

    # Support local files if a record contains a local path.
    drive_file_id = extract_drive_file_id(file_path)

    if not drive_file_id:
        local_path = Path(file_path)

        if not local_path.is_file():
            raise FileNotFoundError(
                f"Invoice PDF not found: {file_path}"
            )

        return local_path.read_bytes()

    # Retrieve the PDF using the existing Invoice Management
    # Google Drive OAuth connection.
    service, _ = get_invoice_drive_client()

    request = service.files().get_media(
        fileId=drive_file_id
    )

    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)

    done = False

    while not done:
        _, done = downloader.next_chunk()

    contents = buffer.getvalue()

    if not contents:
        raise RuntimeError(
            "The invoice PDF downloaded from Google Drive is empty."
        )

    return contents


def upload_invoice_file(file_path, folder_id, mime_type):
    """Upload a generated invoice file into the dedicated Drive folder."""

    service, configured_folder_id = get_invoice_drive_client()

    if folder_id != configured_folder_id:
        raise ValueError(
            "Invoice upload folder does not match the configured "
            "Invoice Management folder."
        )

    file_path = Path(file_path)

    if not file_path.is_file():
        raise FileNotFoundError(
            f"File to upload does not exist: {file_path}"
        )

    metadata = {
        "name": file_path.name,
        "parents": [folder_id],
    }

    media = MediaFileUpload(
        str(file_path),
        mimetype=mime_type,
        resumable=True,
    )

    uploaded = service.files().create(
        body=metadata,
        media_body=media,
        fields="id,name,webViewLink",
    ).execute()

    return uploaded


# ---------------------------------------------------------------------
# WORD PLACEHOLDER REPLACEMENT
# ---------------------------------------------------------------------

def replace_paragraph_text(paragraph, replacements):
    """
    Replace placeholders even when Word has split them across runs.

    The replacement is written into the first run, retaining that run's
    formatting instead of resetting the entire paragraph's formatting.
    """

    runs = paragraph.runs

    if not runs:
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

        return

    original_text = "".join(run.text for run in runs)

    if not original_text:
        return

    updated_text = original_text

    for placeholder, value in replacements.items():
        updated_text = updated_text.replace(
            placeholder,
            str(value if value is not None else ""),
        )

    if updated_text == original_text:
        return

    # Preserve the first run's formatting.
    runs[0].text = updated_text

    # Remove the remaining text runs after consolidating the paragraph.
    for run in runs[1:]:
        run.text = ""


def replace_in_table(table, replacements):
    """Replace placeholders in a table and its nested tables."""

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
    """
    Find the Word table row containing {{REVENUE_HEAD}}.

    Duplicate that row for every revenue-head line belonging to the
    payer. The original placeholder row is removed afterwards.

    Nested tables are also searched.
    """

    if not lines:
        raise ValueError(
            "Cannot expand an invoice without revenue-head lines."
        )

    source_table = None
    source_row = None

    # Search top-level and nested Word tables.
    for table in iter_document_tables(document.tables):
        for row in table.rows:
            row_text = " ".join(
                cell.text for cell in row.cells
            )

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

    if parent is None:
        raise ValueError(
            "The revenue-head template row has no valid parent."
        )

    # Insert one populated copy for each revenue-head line.
    for line_number, line in enumerate(lines, start=1):

        new_xml = copy.deepcopy(source_xml)
        source_xml.addprevious(new_xml)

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
            "{{REVENUE_HEAD}}": get_value(
                line, "revenue_head", ""
            ),
            "{{DESCRIPTION}}": get_value(
                line, "description", ""
            ),
            "{{CURRENT_AMOUNT}}": format_amount(current_amount),
            "{{ARREARS_AMOUNT}}": format_amount(arrears_amount),
            "{{LINE_TOTAL}}": format_amount(line_total),
        }

        populate_row(new_row, replacements)

    # Remove the untouched placeholder row.
    parent.remove(source_xml)


# ---------------------------------------------------------------------
# INVOICE DATA
# ---------------------------------------------------------------------

def prepare_invoice_values(invoice):
    """Prepare consolidated invoice-level placeholders."""

    lines = get_value(invoice, "lines", []) or []

    current_total = sum(
        (
            Decimal(
                str(get_value(line, "current_amount", 0) or 0)
            )
            for line in lines
        ),
        Decimal("0.00"),
    )

    arrears_total = sum(
        (
            Decimal(
                str(get_value(line, "arrears_amount", 0) or 0)
            )
            for line in lines
        ),
        Decimal("0.00"),
    )

    grand_total = current_total + arrears_total

    invoice_number = get_value(invoice, "invoice_number")

    if not invoice_number:
        invoice_number = (
            f"INV-{get_value(invoice, 'id', 'NEW')}"
        )

    return {
        "{{ORGANISATION_NAME}}": get_value(
            invoice, "organisation_name"
        ),
        "{{ORGANISATION_ADDRESS}}": get_value(
            invoice, "organisation_address"
        ),
        "{{PHONE}}": get_value(invoice, "phone"),
        "{{EMAIL}}": get_value(invoice, "email"),

        "{{PAYER_NAME}}": get_value(
            invoice, "payer_name"
        ),
        "{{PAYER_REFERENCE}}": get_value(
            invoice, "payer_reference"
        ),
        "{{PAYER_ADDRESS}}": get_value(
            invoice, "payer_address"
        ),

        "{{INVOICE_NUMBER}}": invoice_number,
        "{{INVOICE_DATE}}": format_date(
            get_value(invoice, "invoice_date")
        ),
        "{{DUE_DATE}}": format_date(
            get_value(invoice, "due_date")
        ),

        "{{TOTAL_CURRENT_AMOUNT}}": format_amount(
            current_total
        ),
        "{{TOTAL_ARREARS_AMOUNT}}": format_amount(
            arrears_total
        ),
        "{{GRAND_TOTAL}}": format_amount(
            grand_total
        ),

        "{{CURRENCY}}": get_value(
            invoice, "currency", "NGN"
        ),
        "{{NOTES}}": get_value(invoice, "notes"),
        "{{PAYMENT_DETAILS}}": get_value(
            invoice, "payment_details"
        ),
    }


# ---------------------------------------------------------------------
# WORD DOCUMENT GENERATION
# ---------------------------------------------------------------------

def generate_invoice_docx(
    invoice,
    template_file_path,
    output_path,
):
    """Generate one consolidated Word invoice for one payer."""

    template_path = download_invoice_template(
        template_file_path
    )

    document = Document(str(template_path))

    lines = get_value(invoice, "lines", []) or []

    if not lines:
        raise ValueError(
            "Cannot generate an invoice without revenue-head lines."
        )

    # Expand the repeatable revenue-head row first.
    expand_revenue_head_rows(document, lines)

    # Replace invoice-level placeholders afterwards.
    replacements = prepare_invoice_values(invoice)

    replace_document_placeholders(
        document,
        replacements,
    )

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    document.save(str(output_path))

    return output_path


# ---------------------------------------------------------------------
# WORD TO PDF CONVERSION
# ---------------------------------------------------------------------

def convert_word_to_pdf(
    docx_path,
    output_directory=None,
):
    """Convert a generated Word invoice into PDF using LibreOffice."""

    docx_path = Path(docx_path)

    if not docx_path.is_file():
        raise FileNotFoundError(
            f"Word invoice does not exist: {docx_path}"
        )

    output_directory = Path(
        output_directory or docx_path.parent
    )

    output_directory.mkdir(
        parents=True,
        exist_ok=True,
    )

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

    pdf_path = (
        output_directory /
        f"{docx_path.stem}.pdf"
    )

    if result.returncode != 0 or not pdf_path.is_file():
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
    """
    Generate one payer's consolidated invoice PDF.

    Accepts both invoice and invoice_data for router compatibility.
    """

    if invoice is None:
        invoice = invoice_data

    if invoice is None:
        raise ValueError(
            "Invoice data was not supplied."
        )

    if not template_file_path:
        raise ValueError(
            "A Word template file path was not supplied."
        )

    output_directory = Path(
        output_directory or OUTPUT_DIR
    )

    output_directory.mkdir(
        parents=True,
        exist_ok=True,
    )

    invoice_number = get_value(
        invoice, "invoice_number"
    )

    if not invoice_number:
        invoice_number = (
            f"INV-{get_value(invoice, 'id', 'NEW')}"
        )

    payer_name = get_value(
        invoice, "payer_name", "payer"
    )

    filename = (
        f"{safe_filename(invoice_number)}_"
        f"{safe_filename(payer_name)}"
    )

    docx_path = (
        output_directory /
        f"{filename}.docx"
    )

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

        if not pdf_path.is_file():
            raise FileNotFoundError(
                f"Cannot merge missing invoice PDF: {pdf_path}"
            )

        reader = PdfReader(str(pdf_path))

        for page in reader.pages:
            writer.add_page(page)

        valid_files += 1

    if valid_files == 0:
        raise ValueError(
            "There are no invoice PDFs to merge."
        )

    output_path = Path(output_path)

    output_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    with open(output_path, "wb") as output_file:
        writer.write(output_file)

    return output_path


# ---------------------------------------------------------------------
# ZIP ARCHIVE
# ---------------------------------------------------------------------

def create_invoice_zip(pdf_paths, output_path):
    """Create a ZIP archive containing individual payer invoices."""

    output_path = Path(output_path)

    output_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    with zipfile.ZipFile(
        output_path,
        "w",
        compression=zipfile.ZIP_DEFLATED,
    ) as archive:

        for pdf_path in pdf_paths:
            pdf_path = Path(pdf_path)

            if not pdf_path.is_file():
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
):
    """
    Finalise a batch by creating:

      1. Individual payer PDFs.
      2. One merged PDF.
      3. One ZIP archive.
      4. Google Drive copies of all generated files.

    Returns individual Drive file IDs and paths, together with the
    merged PDF and ZIP Drive paths.
    """

    pdf_paths = [
        Path(path) for path in pdf_paths
    ]

    if not pdf_paths:
        raise ValueError(
            "No individual invoice PDFs were supplied."
        )

    output_directory = Path(
        output_directory or BATCH_DIR
    )

    output_directory.mkdir(
        parents=True,
        exist_ok=True,
    )

    batch_filename = safe_filename(batch_name)

    merged_path = (
        output_directory /
        f"{batch_filename}_MERGED.pdf"
    )

    zip_path = (
        output_directory /
        f"{batch_filename}_INDIVIDUAL_INVOICES.zip"
    )

    # Create merged PDF.
    merge_invoice_pdfs(
        pdf_paths=pdf_paths,
        output_path=merged_path,
    )

    # Create ZIP of individual PDFs.
    create_invoice_zip(
        pdf_paths=pdf_paths,
        output_path=zip_path,
    )

    # Get the dedicated Invoice Management Drive folder.
    _, folder_id = get_invoice_drive_client()

    # Upload individual PDFs.
    individual_pdfs = []

    for pdf_path in pdf_paths:
        uploaded = upload_invoice_file(
            file_path=pdf_path,
            folder_id=folder_id,
            mime_type="application/pdf",
        )

        individual_pdfs.append({
            "file_name": pdf_path.name,
            "file_id": uploaded["id"],
            "web_view_link": uploaded.get("webViewLink"),
            "drive_path": (
                f"google-drive:{uploaded['id']}"
            ),
        })

    # Upload merged PDF.
    merged_upload = upload_invoice_file(
        file_path=merged_path,
        folder_id=folder_id,
        mime_type="application/pdf",
    )

    # Upload ZIP archive.
    zip_upload = upload_invoice_file(
        file_path=zip_path,
        folder_id=folder_id,
        mime_type="application/zip",
    )

    merged_pdf = {
        "file_id": merged_upload["id"],
        "file_name": merged_path.name,
        "web_view_link": merged_upload.get("webViewLink"),
        "drive_path": (
            f"google-drive:{merged_upload['id']}"
        ),
    }

    zip_file = {
        "file_id": zip_upload["id"],
        "file_name": zip_path.name,
        "web_view_link": zip_upload.get("webViewLink"),
        "drive_path": (
            f"google-drive:{zip_upload['id']}"
        ),
    }

    return {
        "batch_name": batch_name,
        "total_invoices": len(individual_pdfs),
        "individual_pdfs": individual_pdfs,
        "merged_pdf": merged_pdf,
        "zip_file": zip_file,

        # Backward-compatible keys consumed by the batch router.
        "merged_pdf_path": merged_pdf["drive_path"],
        "zip_path": zip_file["drive_path"],

        "storage_folder_id": folder_id,
        "status": "Completed",
    }
