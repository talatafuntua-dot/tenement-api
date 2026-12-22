
import os
import re
import shutil
import subprocess
import zipfile

from pathlib import Path
from decimal import Decimal
from datetime import date, datetime
from uuid import uuid4

from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from docx.table import Table

from pypdf import PdfMerger

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseDownload


# --------------------------------------------------
# CONFIGURATION
# --------------------------------------------------

OUTPUT_DIR = Path("invoice_output")

DRIVE_SCOPES = [
    "https://www.googleapis.com/auth/drive"
]

TEMPLATE_PREFIX = "google-drive:"


# --------------------------------------------------
# GOOGLE DRIVE CONNECTION
# --------------------------------------------------

def get_invoice_drive_client():

    refresh_token = os.getenv("GOOGLE_REFRESH_TOKEN")
    client_id = os.getenv("GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_CLIENT_SECRET")
    folder_id = os.getenv("INVOICE_GOOGLE_DRIVE_FOLDER_ID")

    if not all([
        refresh_token,
        client_id,
        client_secret,
        folder_id,
    ]):
        raise RuntimeError(
            "Invoice Google Drive is not configured. "
            "Check GOOGLE_REFRESH_TOKEN, GOOGLE_CLIENT_ID, "
            "GOOGLE_CLIENT_SECRET and "
            "INVOICE_GOOGLE_DRIVE_FOLDER_ID."
        )

    credentials = Credentials(
        token=None,
        refresh_token=refresh_token,
        token_uri="https://oauth2.googleapis.com/token",
        client_id=client_id,
        client_secret=client_secret,
        scopes=DRIVE_SCOPES,
    )

    credentials.refresh(Request())

    drive = build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False,
    )

    return drive, folder_id


# --------------------------------------------------
# TEMPLATE DOWNLOAD
# --------------------------------------------------

def extract_drive_file_id(file_path):

    value = str(file_path or "").strip()

    if value.startswith(TEMPLATE_PREFIX):
        value = value[len(TEMPLATE_PREFIX):]

    if not value:
        raise ValueError("Invoice template file ID is missing.")

    return value


def download_invoice_template(file_path, destination):

    drive, _ = get_invoice_drive_client()

    file_id = extract_drive_file_id(file_path)

    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)

    request = drive.files().get_media(fileId=file_id)

    with open(destination, "wb") as output:

        downloader = MediaIoBaseDownload(
            output,
            request,
        )

        done = False

        while not done:
            _, done = downloader.next_chunk()

    if not destination.is_file() or destination.stat().st_size == 0:
        raise RuntimeError("The Word invoice template could not be downloaded.")

    return destination


# --------------------------------------------------
# VALUE FORMATTING
# --------------------------------------------------

def format_date(value):

    if value is None or value == "":
        return ""

    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")

    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")

    return str(value)


def format_money(value):

    amount = Decimal(str(value or 0))

    return f"{amount:,.2f}"


def replace_placeholders(text, values):

    result = text

    for key, value in values.items():

        placeholder = "{{" + key + "}}"

        result = result.replace(
            placeholder,
            str(value if value is not None else ""),
        )

    return result


# --------------------------------------------------
# WORD PARAGRAPH REPLACEMENT
# --------------------------------------------------

def replace_paragraph_text(paragraph, values):

    original = paragraph.text

    if not original:
        return

    updated = replace_placeholders(
        original,
        values,
    )

    if updated == original:
        return

    # Preserve the first run's formatting.
    if paragraph.runs:

        paragraph.runs[0].text = updated

        for run in paragraph.runs[1:]:
            run.text = ""

    else:
        paragraph.add_run(updated)


def replace_table_text(table, values):

    for row in table.rows:

        for cell in row.cells:

            for paragraph in cell.paragraphs:
                replace_paragraph_text(
                    paragraph,
                    values,
                )

            for nested_table in cell.tables:
                replace_table_text(
                    nested_table,
                    values,
                )


def replace_document_text(document, values):

    for paragraph in document.paragraphs:
        replace_paragraph_text(
            paragraph,
            values,
        )

    for table in document.tables:
        replace_table_text(
            table,
            values,
        )

    for section in document.sections:

        for paragraph in section.header.paragraphs:
            replace_paragraph_text(
                paragraph,
                values,
            )

        for table in section.header.tables:
            replace_table_text(
                table,
                values,
            )

        for paragraph in section.footer.paragraphs:
            replace_paragraph_text(
                paragraph,
                values,
            )

        for table in section.footer.tables:
            replace_table_text(
                table,
                values,
            )


# --------------------------------------------------
# REPEATABLE REVENUE-HEAD ROW
# --------------------------------------------------

def row_contains_placeholder(row, placeholder):

    for cell in row.cells:

        if placeholder in cell.text:
            return True

    return False


def find_repeatable_row(table):

    for row in table.rows:

        if row_contains_placeholder(
            row,
            "{{REVENUE_HEAD}}",
        ):
            return row

    return None


def clone_table_row(table, source_row):

    new_row = OxmlElement("w:tr")

    for child in source_row._tr:
        new_row.append(child.clone())

    source_row._tr.addnext(new_row)

    return new_row


def populate_row(row_element, values):

    row = None

    # Row cells are populated using Word's XML-backed cell objects.
    for cell_element in row_element.findall(
        ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tc"
    ):

        for paragraph_element in cell_element.findall(
            ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p"
        ):

            paragraph = Paragraph(
                paragraph_element,
                None,
            )

            replace_paragraph_text(
                paragraph,
                values,
            )


def expand_revenue_head_rows(document, lines):

    target_table = None
    target_row = None

    for table in document.tables:

        row = find_repeatable_row(table)

        if row is not None:
            target_table = table
            target_row = row
            break

    if target_table is None or target_row is None:
        raise ValueError(
            "The Word template must contain a table row "
            "with the {{REVENUE_HEAD}} placeholder."
        )

    source_row = target_row._tr

    # Remove the original template row before creating
    # the actual revenue-head rows.
    source_row.getparent().remove(source_row)

    for line in lines:

        values = {
            "REVENUE_HEAD": line.get("revenue_head", ""),
            "DESCRIPTION": line.get("description", ""),
            "CURRENT_AMOUNT": format_money(
                line.get("current_amount", 0)
            ),
            "ARREARS_AMOUNT": format_money(
                line.get("arrears_amount", 0)
            ),
            "LINE_TOTAL": format_money(
                line.get("total_amount", 0)
            ),
        }

        new_row = clone_table_row(
            target_table,
            source_row,
        )

        populate_row(
            new_row,
            values,
        )


# --------------------------------------------------
# INVOICE DATA PREPARATION
# --------------------------------------------------

def prepare_invoice_values(invoice):

    return {
        "ORGANISATION_NAME": invoice.get(
            "organisation_name", "YOUR ORGANISATION NAME"
        ),
        "ORGANISATION_ADDRESS": invoice.get(
            "organisation_address", ""
        ),
        "PHONE": invoice.get("phone", ""),
        "EMAIL": invoice.get("email", ""),

        "PAYER_NAME": invoice.get("payer_name", ""),
        "PAYER_REFERENCE": invoice.get("payer_reference", ""),
        "PAYER_ADDRESS": invoice.get("payer_address", ""),

        "INVOICE_NUMBER": invoice.get("invoice_number", ""),
        "INVOICE_DATE": format_date(
            invoice.get("invoice_date")
        ),
        "DUE_DATE": format_date(
            invoice.get("due_date")
        ),

        "TOTAL_CURRENT_AMOUNT": format_money(
            invoice.get("current_amount", 0)
        ),
        "TOTAL_ARREARS_AMOUNT": format_money(
            invoice.get("arrears_amount", 0)
        ),
        "GRAND_TOTAL": format_money(
            invoice.get("total_amount", 0)
        ),

        "CURRENCY": invoice.get("currency", "₦"),
        "NOTES": invoice.get("notes", ""),
        "PAYMENT_DETAILS": invoice.get(
            "payment_details", ""
        ),
    }


# --------------------------------------------------
# WORD DOCUMENT GENERATION
# --------------------------------------------------

def generate_invoice_docx(
    invoice,
    template_file_path,
    output_path,
):

    lines = invoice.get("lines", [])

    if not lines:
        raise ValueError(
            "Cannot generate an invoice without revenue-head lines."
        )

    output_path = Path(output_path)
    output_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    template_path = output_path.parent / (
        f"template_{uuid4().hex}.docx"
    )

    download_invoice_template(
        template_file_path,
        template_path,
    )

    document = Document(str(template_path))

    expand_revenue_head_rows(
        document,
        lines,
    )

    values = prepare_invoice_values(invoice)

    replace_document_text(
        document,
        values,
    )

    document.save(str(output_path))

    if not output_path.is_file():
        raise RuntimeError(
            "The consolidated Word invoice was not created."
        )

    return output_path


# --------------------------------------------------
# WORD TO PDF CONVERSION
# --------------------------------------------------

def convert_word_to_pdf(docx_path, output_directory):

    docx_path = Path(docx_path)
    output_directory = Path(output_directory)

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

    pdf_path = output_directory / (
        docx_path.stem + ".pdf"
    )

    if result.returncode != 0 or not pdf_path.is_file():

        raise RuntimeError(
            "Word-to-PDF conversion failed: "
            + (result.stderr or result.stdout)
        )

    return pdf_path


# --------------------------------------------------
# ONE CONSOLIDATED PDF PER PAYER
# --------------------------------------------------

def generate_invoice_pdf(
    invoice_data,
    template_file_path,
    output_directory=None,
):

    output_directory = Path(
        output_directory or OUTPUT_DIR
    )

    invoice_number = str(
        invoice_data.get("invoice_number", "invoice")
    )

    safe_number = re.sub(
        r"[^A-Za-z0-9_-]",
        "_",
        invoice_number,
    )

    payer_directory = (
        output_directory / safe_number
    )

    payer_directory.mkdir(
        parents=True,
        exist_ok=True,
    )

    docx_path = payer_directory / (
        safe_number + ".docx"
    )

    generate_invoice_docx(
        invoice_data,
        template_file_path,
        docx_path,
    )

    pdf_path = convert_word_to_pdf(
        docx_path,
        payer_directory,
    )

    return pdf_path


# --------------------------------------------------
# MERGE ALL PAYER PDFS
# --------------------------------------------------

def merge_invoice_pdfs(
    pdf_paths,
    output_path,
):

    pdf_paths = [
        Path(path)
        for path in pdf_paths
        if path
    ]

    if not pdf_paths:
        raise ValueError(
            "There are no invoice PDFs to merge."
        )

    merger = PdfMerger()

    try:

        for pdf_path in pdf_paths:

            if not pdf_path.is_file():
                raise FileNotFoundError(
                    f"Invoice PDF not found: {pdf_path}"
                )

            merger.append(str(pdf_path))

        output_path = Path(output_path)

        output_path.parent.mkdir(
            parents=True,
            exist_ok=True,
        )

        with open(output_path, "wb") as output:
            merger.write(output)

    finally:
        merger.close()

    return output_path


# --------------------------------------------------
# CREATE ZIP OF INDIVIDUAL PAYER PDFS
# --------------------------------------------------

def create_invoice_zip(
    pdf_paths,
    output_path,
):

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
                continue

            archive.write(
                pdf_path,
                arcname=pdf_path.name,
            )

    return output_path


# --------------------------------------------------
# GOOGLE DRIVE OUTPUT UPLOAD
# --------------------------------------------------

def upload_invoice_file(file_path, folder_id):

    file_path = Path(file_path)

    if not file_path.is_file():
        raise FileNotFoundError(
            f"File not found for upload: {file_path}"
        )

    drive, _ = get_invoice_drive_client()

    extension = file_path.suffix.lower()

    mime_types = {
        ".pdf": "application/pdf",
        ".zip": "application/zip",
        ".docx": (
            "application/vnd.openxmlformats-officedocument."
            "wordprocessingml.document"
        ),
    }

    media = MediaFileUpload(
        str(file_path),
        mimetype=mime_types.get(
            extension,
            "application/octet-stream",
        ),
        resumable=True,
    )

    result = drive.files().create(
        body={
            "name": file_path.name,
            "parents": [folder_id],
        },
        media_body=media,
        fields="id,name,webViewLink",
    ).execute()

    return {
        "file_id": result.get("id"),
        "file_name": result.get("name"),
        "web_view_link": result.get("webViewLink"),
    }


# --------------------------------------------------
# COMPLETE BATCH FILE OUTPUTS
# --------------------------------------------------

def finalize_invoice_batch(
    pdf_paths,
    batch_name,
    output_directory=None,
):

    output_directory = Path(
        output_directory or OUTPUT_DIR
    )

    output_directory.mkdir(
        parents=True,
        exist_ok=True,
    )

    safe_batch_name = re.sub(
        r"[^A-Za-z0-9_-]",
        "_",
        batch_name,
    )

    merged_path = output_directory / (
        safe_batch_name + "_MERGED.pdf"
    )

    zip_path = output_directory / (
        safe_batch_name + "_INDIVIDUAL_INVOICES.zip"
    )

    merge_invoice_pdfs(
        pdf_paths,
        merged_path,
    )

    create_invoice_zip(
        pdf_paths,
        zip_path,
    )

    _, folder_id = get_invoice_drive_client()

    individual_uploads = []

    for pdf_path in pdf_paths:

        individual_uploads.append(
            upload_invoice_file(
                pdf_path,
                folder_id,
            )
        )

    merged_upload = upload_invoice_file(
        merged_path,
        folder_id,
    )

    zip_upload = upload_invoice_file(
        zip_path,
        folder_id,
    )

    return {
        "individual_pdfs": individual_uploads,
        "merged_pdf": merged_upload,
        "zip_file": zip_upload,
        "merged_pdf_path": (
            "google-drive:" + merged_upload["file_id"]
        ),
        "zip_path": (
            "google-drive:" + zip_upload["file_id"]
        ),
    }
