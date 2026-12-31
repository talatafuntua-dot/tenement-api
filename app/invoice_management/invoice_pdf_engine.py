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
