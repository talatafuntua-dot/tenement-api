
import os
import re
import io
import shutil
import zipfile
import subprocess
from pathlib import Path
from datetime import datetime
from decimal import Decimal

from docx import Document
from google.auth.transport.requests import Request as GoogleAuthRequest
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload, MediaIoBaseDownload


BASE_DIR = Path("invoice_storage")
OUTPUT_DIR = BASE_DIR / "batches"

SCOPES = ["https://www.googleapis.com/auth/drive"]

DOCX_MIME_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "wordprocessingml.document"
)

PDF_MIME_TYPE = "application/pdf"
ZIP_MIME_TYPE = "application/zip"


def get_invoice_drive_client():
    refresh_token = os.getenv("GOOGLE_REFRESH_TOKEN")
    client_id = os.getenv("GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_CLIENT_SECRET")
    folder_id = os.getenv("INVOICE_GOOGLE_DRIVE_FOLDER_ID")

    if not all([refresh_token, client_id, client_secret, folder_id]):
        raise RuntimeError(
            "Invoice Management Google Drive settings are incomplete."
        )

    credentials = Credentials(
        token=None,
        refresh_token=refresh_token,
        token_uri="https://oauth2.googleapis.com/token",
        client_id=client_id,
        client_secret=client_secret,
        scopes=SCOPES,
    )

    credentials.refresh(GoogleAuthRequest())

    drive = build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False,
    )

    return drive, folder_id


def download_drive_file(file_id, destination):
    drive, _ = get_invoice_drive_client()

    request = drive.files().get_media(fileId=file_id)

    with open(destination, "wb") as file_handle:
        downloader = MediaIoBaseDownload(
            file_handle,
            request,
        )

        done = False

        while not done:
            _, done = downloader.next_chunk()

    return destination


def upload_invoice_file(file_path, mime_type, folder_id):
    drive, _ = get_invoice_drive_client()

    file_path = Path(file_path)

    with open(file_path, "rb") as file_handle:
        media = MediaIoBaseUpload(
            file_handle,
            mimetype=mime_type,
            resumable=True,
        )

        uploaded = drive.files().create(
            body={
                "name": file_path.name,
                "parents": [folder_id],
            },
            media_body=media,
            fields="id,name",
        ).execute()

    return uploaded["id"]


def format_amount(value):
    amount = Decimal(str(value or 0))
    return f"{amount:,.2f}"


def prepare_invoice_fields(invoice):
    invoice_date = invoice.get("invoice_date")
    due_date = invoice.get("due_date")

    fields = {
        "invoice_number": invoice.get("invoice_number", ""),
        "payer_name": invoice.get("payer_name", ""),
        "payer_reference": invoice.get("payer_reference", ""),
        "revenue_head": invoice.get("revenue_head", ""),
        "description": invoice.get("description", ""),
        "invoice_date": invoice_date or "",
        "due_date": due_date or "",
        "current_amount": format_amount(
            invoice.get("current_amount", 0)
        ),
        "arrears_amount": format_amount(
            invoice.get("arrears_amount", 0)
        ),
        "total_amount": format_amount(
            invoice.get("total_amount", 0)
        ),
    }

    return {
        key: str(value)
        for key, value in fields.items()
    }


def replace_paragraph_placeholders(paragraph, replacements):
    original_text = paragraph.text

    if not original_text:
        return

    updated_text = original_text

    for key, value in replacements.items():
        updated_text = updated_text.replace(
            "{{" + key + "}}",
            value,
        )

    if updated_text != original_text:
        if paragraph.runs:
            paragraph.runs[0].text = updated_text

            for run in paragraph.runs[1:]:
                run.text = ""
        else:
            paragraph.add_run(updated_text)


def replace_document_placeholders(document, replacements):
    for paragraph in document.paragraphs:
        replace_paragraph_placeholders(
            paragraph,
            replacements,
        )

    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_paragraph_placeholders(
                        paragraph,
                        replacements,
                    )

                for nested_table in cell.tables:
                    for nested_row in nested_table.rows:
                        for nested_cell in nested_row.cells:
                            for paragraph in nested_cell.paragraphs:
                                replace_paragraph_placeholders(
                                    paragraph,
                                    replacements,
                                )

    for section in document.sections:
        for part in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
        ):
            for paragraph in part.paragraphs:
                replace_paragraph_placeholders(
                    paragraph,
                    replacements,
                )

            for table in part.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            replace_paragraph_placeholders(
                                paragraph,
                                replacements,
                            )


def safe_filename(value):
    value = re.sub(
        r'[<>:"/\\|?*]',
        "_",
        str(value or ""),
    )

    value = re.sub(r"\s+", "_", value.strip())

    return value[:100] or "invoice"


def convert_docx_to_pdf(docx_path, output_directory):
    output_directory = Path(output_directory)
    output_directory.mkdir(parents=True, exist_ok=True)

    libreoffice = shutil.which("libreoffice") or shutil.which("soffice")

    if not libreoffice:
        raise RuntimeError(
            "LibreOffice is not installed on the server."
        )

    result = subprocess.run(
        [
            libreoffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_directory),
            str(docx_path),
        ],
        capture_output=True,
        text=True,
        timeout=180,
    )

    pdf_path = output_directory / (
        Path(docx_path).stem + ".pdf"
    )

    if result.returncode != 0 or not pdf_path.exists():
        raise RuntimeError(
            f"PDF conversion failed: {result.stderr or result.stdout}"
        )

    return pdf_path


def merge_pdf_files(pdf_paths, output_path):
    try:
        from pypdf import PdfWriter
    except ImportError:
        try:
            from PyPDF2 import PdfMerger
        except ImportError:
            raise RuntimeError(
                "Install pypdf to merge invoice PDFs."
            )

        merger = PdfMerger()

        for pdf_path in pdf_paths:
            merger.append(str(pdf_path))

        with open(output_path, "wb") as output_file:
            merger.write(output_file)

        merger.close()
        return output_path

    writer = PdfWriter()

    for pdf_path in pdf_paths:
        writer.append(str(pdf_path))

    with open(output_path, "wb") as output_file:
        writer.write(output_file)

    return output_path


def create_invoice_pdf_batch(
    template_drive_id,
    invoices,
    batch_id,
):
    if not invoices:
        raise ValueError("There are no invoices to generate.")

    batch_directory = OUTPUT_DIR / str(batch_id)
    batch_directory.mkdir(parents=True, exist_ok=True)

    template_path = batch_directory / "invoice_template.docx"

    download_drive_file(
        template_drive_id,
        template_path,
    )

    generated_pdfs = []
    failures = []

    for index, invoice in enumerate(invoices, start=1):
        invoice_number = invoice.get(
            "invoice_number",
            f"INV-{batch_id}-{index:04d}",
        )

        invoice_name = safe_filename(invoice_number)

        try:
            document = Document(template_path)

            replacements = prepare_invoice_fields(invoice)

            replace_document_placeholders(
                document,
                replacements,
            )

            docx_path = batch_directory / (
                f"{invoice_name}.docx"
            )

            document.save(docx_path)

            pdf_path = convert_docx_to_pdf(
                docx_path,
                batch_directory,
            )

            generated_pdfs.append(pdf_path)

            docx_path.unlink(missing_ok=True)

        except Exception as exc:
            failures.append({
                "invoice_number": invoice_number,
                "error": str(exc),
            })

    if not generated_pdfs:
        raise RuntimeError(
            f"No invoices could be generated. Failures: {failures}"
        )

    merged_pdf_path = batch_directory / (
        f"invoice_batch_{batch_id}.pdf"
    )

    merge_pdf_files(
        generated_pdfs,
        merged_pdf_path,
    )

    zip_path = batch_directory / (
        f"invoice_batch_{batch_id}.zip"
    )

    with zipfile.ZipFile(
        zip_path,
        "w",
        compression=zipfile.ZIP_DEFLATED,
    ) as archive:
        for pdf_path in generated_pdfs:
            archive.write(
                pdf_path,
                arcname=pdf_path.name,
            )

    _, folder_id = get_invoice_drive_client()

    uploaded_files = []

    for pdf_path in generated_pdfs:
        drive_id = upload_invoice_file(
            pdf_path,
            PDF_MIME_TYPE,
            folder_id,
        )

        uploaded_files.append({
            "filename": pdf_path.name,
            "drive_file_id": drive_id,
        })

    merged_drive_id = upload_invoice_file(
        merged_pdf_path,
        PDF_MIME_TYPE,
        folder_id,
    )

    zip_drive_id = upload_invoice_file(
        zip_path,
        ZIP_MIME_TYPE,
        folder_id,
    )

    return {
        "batch_id": batch_id,
        "total_invoices": len(invoices),
        "successful_invoices": len(generated_pdfs),
        "failed_invoices": len(failures),
        "failures": failures,
        "individual_pdfs": uploaded_files,
        "merged_pdf_drive_id": merged_drive_id,
        "zip_drive_id": zip_drive_id,
        "status": (
            "Completed"
            if not failures
            else "Partially Completed"
        ),
    }
