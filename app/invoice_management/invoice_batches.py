
"""
Invoice Management - Batch Processing, Invoice Search and PDF Retrieval

Supports:
- Excel batch generation
- One consolidated invoice per payer
- Multiple revenue-head lines per invoice
- Individual PDFs, merged PDF and ZIP archive
- Google Drive storage
- Ordinary-user invoice search
- Individual invoice PDF retrieval
- Admin batch-wide search and filters
- Batch processing time measurement
"""

import re
import uuid
import json
import time

from decimal import Decimal
from datetime import date, datetime
from pathlib import Path
from io import BytesIO

import pandas as pd

from fastapi import (
    APIRouter,
    BackgroundTasks,
    Depends,
    File,
    Form,
    HTTPException,
    Query,
    UploadFile,
)
from fastapi.responses import Response
from sqlalchemy.orm import Session, joinedload

from app.database import get_db, SessionLocal

from app.invoice_management.models import (
    InvoiceTemplate,
    InvoiceBatch,
    InvoiceRecord,
    InvoiceLine,
)

from app.invoice_management.invoice_excel import (
    parse_invoice_rows,
)

from app.invoice_management.invoice_pdf_engine import (
    generate_invoice_pdf,
    finalize_invoice_batch,
    safe_filename,
    download_invoice_template,
    get_invoice_drive_client,
    extract_drive_file_id,
)


router = APIRouter(
    prefix="/invoice-management/batches",
    tags=["Invoice Management - Batches"],
)


def download_invoice_file(file_path):
    """Retrieve an invoice PDF from local storage or the Invoice Drive."""

    if not file_path:
        raise ValueError("Invoice PDF path is missing.")

    drive_file_id = extract_drive_file_id(file_path)

    if not drive_file_id:
        local_path = Path(file_path)

        if not local_path.is_file():
            raise FileNotFoundError(
                f"Invoice file not found: {file_path}"
            )

        return local_path.read_bytes()

    service, _ = get_invoice_drive_client()

    from googleapiclient.http import MediaIoBaseDownload

    buffer = BytesIO()

    downloader = MediaIoBaseDownload(
        buffer,
        service.files().get_media(fileId=drive_file_id),
    )

    done = False

    while not done:
        _, done = downloader.next_chunk()

    return buffer.getvalue()


# ---------------------------------------------------------------------
# GENERAL HELPERS
# ---------------------------------------------------------------------

def normalize(value):
    """Normalize text for comparisons."""

    return re.sub(
        r"\s+",
        " ",
        str(value or "").strip()
    )


def money(value):
    """Convert monetary values safely to Decimal."""

    if value is None or value == "":
        return Decimal("0.00")

    return Decimal(str(value)).quantize(
        Decimal("0.01")
    )


def make_invoice_number(batch_id, sequence):
    """Generate a unique invoice number."""

    timestamp = datetime.utcnow().strftime("%Y%m%d")
    suffix = uuid.uuid4().hex[:6].upper()

    return (
        f"INV-{timestamp}-{batch_id}-"
        f"{sequence:04d}-{suffix}"
    )


def invoice_filename(invoice):
    """Reconstruct the individual PDF filename."""

    return (
        f"{safe_filename(invoice.invoice_number)}_"
        f"{safe_filename(invoice.payer_name)}.pdf"
    )


def get_selected_template(db, template_id):
    """
    Retrieve and validate the selected active Word template.

    Download the template once. Its local path is passed to the
    background task to avoid downloading it a second time.
    """

    template = (
        db.query(InvoiceTemplate)
        .filter(
            InvoiceTemplate.id == template_id,
            InvoiceTemplate.is_active.is_(True),
        )
        .first()
    )

    if not template:
        raise HTTPException(
            status_code=404,
            detail="The selected active invoice template was not found.",
        )

    template_name = normalize(template.template_name).lower()
    revenue_head = normalize(template.revenue_head).lower()

    is_consolidated = (
        "consolidated" in template_name
        or revenue_head in ("multiple", "all")
    )

    if not is_consolidated:
        raise HTTPException(
            status_code=400,
            detail=(
                "Select the consolidated revenue invoice template "
                "for multi-revenue-head batch generation."
            ),
        )

    try:
        local_template_path = download_invoice_template(
            template.file_path
        )

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=(
                "Unable to retrieve the selected Word template: "
                f"{str(exc)}"
            ),
        )

    return template, local_template_path


def build_invoice_payload(
    payer,
    invoice_number,
    invoice_date,
    due_date=None,
):
    """Build the invoice data passed to the PDF engine."""

    lines = []

    for line_number, source_line in enumerate(
        payer.get("lines", []),
        start=1,
    ):
        current_amount = money(
            source_line.get("current_amount", 0)
        )

        arrears_amount = money(
            source_line.get("arrears_amount", 0)
        )

        lines.append({
            "line_number": line_number,
            "revenue_head": source_line.get("revenue_head", ""),
            "description": source_line.get("description", ""),
            "current_amount": current_amount,
            "arrears_amount": arrears_amount,
            "total_amount": current_amount + arrears_amount,
        })

    current_total = sum(
        (line["current_amount"] for line in lines),
        Decimal("0.00"),
    )

    arrears_total = sum(
        (line["arrears_amount"] for line in lines),
        Decimal("0.00"),
    )

    return {
        "invoice_number": invoice_number,
        "payer_name": payer.get("payer_name", ""),
        "payer_reference": payer.get("payer_reference", ""),
        "invoice_date": invoice_date,
        "due_date": due_date,
        "lines": lines,
        "current_amount": current_total,
        "arrears_amount": arrears_total,
        "total_amount": current_total + arrears_total,
        "currency": "NGN",
    }


def invoice_search_result(invoice):
    """Return safe invoice search information without exposing Drive IDs."""

    batch = invoice.batch

    return {
        "invoice_id": invoice.id,
        "invoice_number": invoice.invoice_number,
        "payer_name": invoice.payer_name,
        "payer_reference": invoice.payer_reference,
        "revenue_head": invoice.revenue_head,
        "invoice_date": (
            invoice.invoice_date.isoformat()
            if invoice.invoice_date else None
        ),
        "due_date": (
            invoice.due_date.isoformat()
            if invoice.due_date else None
        ),
        "total_amount": str(invoice.total_amount),
        "status": invoice.status,
        "pdf_filename": invoice_filename(invoice),
        "batch_id": invoice.batch_id,
        "batch_name": batch.batch_name if batch else None,
        "download_url": (
            f"/invoice-management/batches/invoices/{invoice.id}/pdf"
        ),
    }


# ---------------------------------------------------------------------
# BATCH MANIFEST HELPERS
# ---------------------------------------------------------------------

def _batch_output_directory(batch_id):
    return Path("/tmp/invoice_management/batches") / f"batch_{batch_id}"


def _read_batch_manifest(batch_id):
    manifest = _batch_output_directory(batch_id) / "batch_info.json"

    if not manifest.is_file():
        return {}

    try:
        return json.loads(
            manifest.read_text(encoding="utf-8")
        )

    except (OSError, ValueError):
        return {}


def _write_batch_manifest(batch_id, output_format):
    """Persist the selected output format alongside this batch's files."""

    directory = _batch_output_directory(batch_id)
    directory.mkdir(parents=True, exist_ok=True)

    manifest = directory / "batch_info.json"
    data = _read_batch_manifest(batch_id)

    data["output_format"] = output_format
    data.setdefault("failures", [])

    manifest.write_text(
        json.dumps(data),
        encoding="utf-8",
    )


def _append_batch_failure(batch_id, failure):
    data = _read_batch_manifest(batch_id)

    data.setdefault("failures", []).append(failure)

    manifest = _batch_output_directory(batch_id) / "batch_info.json"
    manifest.parent.mkdir(parents=True, exist_ok=True)

    manifest.write_text(
        json.dumps(data),
        encoding="utf-8",
    )


# ---------------------------------------------------------------------
# BACKGROUND BATCH PROCESSING
# ---------------------------------------------------------------------

def process_invoice_batch_background(
    batch_id,
    payers,
    local_template_path,
    output_format,
):
    """
    Generate invoices outside the upload request.

    Records:
    - Total background processing duration
    - Combined PDF generation duration
    - Finalization duration

    The Word template has already been downloaded and validated
    by the upload endpoint.
    """

    db = SessionLocal()

    generated_pdfs = []
    successful_count = 0
    failed_count = 0

    output_directory = _batch_output_directory(batch_id)
    output_directory.mkdir(parents=True, exist_ok=True)

    batch_start = time.perf_counter()

    pdf_seconds = 0.0
    finalization_seconds = 0.0

    try:
        batch = db.query(InvoiceBatch).filter(
            InvoiceBatch.id == batch_id
        ).first()

        if not batch:
            return

        batch.started_at = datetime.utcnow()
        batch.completed_at = None

        batch.total_duration_seconds = None
        batch.pdf_generation_seconds = 0.0
        batch.finalization_seconds = 0.0

        batch.status = "Processing"
        db.commit()

        # -------------------------------------------------------------
        # INDIVIDUAL INVOICE GENERATION
        # -------------------------------------------------------------

        for sequence, payer in enumerate(payers, start=1):

            invoice_number = make_invoice_number(
                batch_id,
                sequence,
            )

            try:
                invoice_date = (
                    payer.get("invoice_date") or date.today()
                )

                due_date = payer.get("due_date")

                payload = build_invoice_payload(
                    payer=payer,
                    invoice_number=invoice_number,
                    invoice_date=invoice_date,
                    due_date=due_date,
                )

                revenue_head_names = [
                    normalize(line.get("revenue_head"))
                    for line in payload["lines"]
                ]

                invoice_record = InvoiceRecord(
                    batch_id=batch_id,
                    invoice_number=invoice_number,
                    payer_name=payer.get("payer_name", ""),
                    payer_reference=payer.get("payer_reference", ""),
                    revenue_head=", ".join(revenue_head_names),
                    description="Consolidated revenue invoice",
                    invoice_date=invoice_date,
                    due_date=due_date,
                    current_amount=payload["current_amount"],
                    arrears_amount=payload["arrears_amount"],
                    total_amount=payload["total_amount"],
                    status="Processing",
                )

                db.add(invoice_record)
                db.flush()

                for line in payload["lines"]:
                    db.add(
                        InvoiceLine(
                            invoice_id=invoice_record.id,
                            line_number=line["line_number"],
                            revenue_head=line["revenue_head"],
                            description=line["description"],
                            current_amount=line["current_amount"],
                            arrears_amount=line["arrears_amount"],
                            total_amount=line["total_amount"],
                        )
                    )

                # Measure PDF generation, including failed attempts.
                stage_start = time.perf_counter()

                try:
                    pdf_path = generate_invoice_pdf(
                        invoice_data=payload,
                        template_file_path=local_template_path,
                        output_directory=output_directory,
                    )

                finally:
                    pdf_seconds += (
                        time.perf_counter() - stage_start
                    )

                pdf_path = Path(pdf_path)

                if not pdf_path.is_file():
                    raise FileNotFoundError(
                        "The invoice PDF was not created."
                    )

                invoice_record.status = "Generated"

                generated_pdfs.append(pdf_path)
                successful_count += 1

                # Commit this successful invoice and its lines.
                db.commit()

            except Exception as exc:

                failure = {
                    "payer_name": payer.get("payer_name", ""),
                    "payer_reference": payer.get("payer_reference", ""),
                    "invoice_number": invoice_number,
                    "error": str(exc),
                }

                # Roll back the failed invoice transaction.
                # This also removes any uncommitted invoice lines.
                db.rollback()

                # Recreate a failed invoice record after rollback.
                try:
                    failed_revenue_heads = [
                        normalize(line.get("revenue_head"))
                        for line in payer.get("lines", [])
                        if normalize(line.get("revenue_head"))
                    ]

                    failed_invoice = InvoiceRecord(
                        batch_id=batch_id,
                        invoice_number=invoice_number,
                        payer_name=payer.get("payer_name", ""),
                        payer_reference=payer.get("payer_reference", ""),
                        revenue_head=", ".join(failed_revenue_heads),
                        description="Consolidated revenue invoice",
                        invoice_date=payer.get("invoice_date") or date.today(),
                        due_date=payer.get("due_date"),
                        current_amount=Decimal("0.00"),
                        arrears_amount=Decimal("0.00"),
                        total_amount=Decimal("0.00"),
                        status="Failed",
                    )

                    db.add(failed_invoice)
                    db.commit()

                except Exception as record_error:
                    db.rollback()
                    failure["record_save_error"] = str(record_error)

                # Preserve failure details in the batch manifest.
                try:
                    _append_batch_failure(batch_id, failure)
                except Exception:
                    pass

                failed_count += 1

            # ---------------------------------------------------------
            # SAVE PROGRESS AND PDF TIMING AFTER EACH PAYER
            # ---------------------------------------------------------

            batch = db.query(InvoiceBatch).filter(
                InvoiceBatch.id == batch_id
            ).first()

            if not batch:
                raise RuntimeError(
                    "Invoice batch disappeared during processing."
                )

            batch.total_invoices = len(payers)
            batch.successful_invoices = successful_count
            batch.failed_invoices = failed_count

            batch.pdf_generation_seconds = pdf_seconds
            batch.status = "Processing"

            db.commit()

        # -------------------------------------------------------------
        # FINALIZE BATCH
        # -------------------------------------------------------------

        batch = db.query(InvoiceBatch).filter(
            InvoiceBatch.id == batch_id
        ).first()

        if not batch:
            return

        if not generated_pdfs:
            batch.status = "Failed"
            batch.pdf_generation_seconds = pdf_seconds
            db.commit()
            return

        batch.status = "Finalizing"
        batch.pdf_generation_seconds = pdf_seconds

        db.commit()

        # Measure PDF merging, ZIP creation and Google Drive storage.
        stage_start = time.perf_counter()

        try:
            final_files = finalize_invoice_batch(
                pdf_paths=generated_pdfs,
                batch_name=batch.batch_name,
                batch_id=batch_id,
                output_directory=output_directory,
                output_format=output_format,
            )

        finally:
            finalization_seconds += (
                time.perf_counter() - stage_start
            )

        uploaded_by_name = {
            item["file_name"]: item
            for item in final_files.get("individual_pdfs", [])
        }

        invoice_records = (
            db.query(InvoiceRecord)
            .filter(
                InvoiceRecord.batch_id == batch_id,
                InvoiceRecord.status == "Generated",
            )
            .all()
        )

        for invoice in invoice_records:
            uploaded = uploaded_by_name.get(
                invoice_filename(invoice)
            )

            if uploaded:
                invoice.pdf_path = uploaded["drive_path"]

        batch.merged_pdf_path = final_files.get("merged_pdf_path")
        batch.zip_path = final_files.get("zip_path")

        batch.pdf_generation_seconds = pdf_seconds
        batch.finalization_seconds = finalization_seconds

        batch.status = (
            "Completed"
            if failed_count == 0
            else "Partial"
        )

        db.commit()

    except Exception:
        db.rollback()

        batch = db.query(InvoiceBatch).filter(
            InvoiceBatch.id == batch_id
        ).first()

        if batch:
            batch.status = (
                "Finalization Failed"
                if successful_count > 0
                else "Failed"
            )

            batch.pdf_generation_seconds = pdf_seconds
            batch.finalization_seconds = finalization_seconds

            db.commit()

    finally:
        # -------------------------------------------------------------
        # SAVE FINAL TIMING EVEN IF THE BATCH FAILS
        # -------------------------------------------------------------

        total_seconds = (
            time.perf_counter() - batch_start
        )

        try:
            batch = db.query(InvoiceBatch).filter(
                InvoiceBatch.id == batch_id
            ).first()

            if batch:
                batch.completed_at = datetime.utcnow()

                batch.total_duration_seconds = total_seconds
                batch.pdf_generation_seconds = pdf_seconds
                batch.finalization_seconds = finalization_seconds

                db.commit()

        except Exception:
            db.rollback()

        db.close()


# ---------------------------------------------------------------------
# GENERATE CONSOLIDATED INVOICE BATCH
# ---------------------------------------------------------------------

@router.post("/generate")
async def generate_invoice_batch(
    background_tasks: BackgroundTasks,
    batch_name: str = Form(...),
    template_id: int = Form(...),
    file: UploadFile = File(...),
    output_format: str = Form("both"),
    db: Session = Depends(get_db),
):
    """
    Validate the workbook and queue generation.

    The response returns the batch ID immediately. The client then polls
    /{batch_id}/progress for completed-record counts and final downloads.
    """

    if not file.filename:
        raise HTTPException(
            status_code=400,
            detail="Please select an Excel file.",
        )

    extension = Path(file.filename).suffix.lower()

    if extension not in (".xlsx", ".xls"):
        raise HTTPException(
            status_code=400,
            detail="Only .xlsx and .xls Excel files are supported.",
        )

    selected_format = normalize(output_format).lower()

    format_aliases = {
        "individual": "individual",
        "individual_pdfs": "individual",
        "zip": "individual",
        "merged": "merged",
        "merged_pdf": "merged",
        "both": "both",
    }

    if selected_format not in format_aliases:
        raise HTTPException(
            status_code=400,
            detail="Output format must be individual, merged, or both.",
        )

    selected_format = format_aliases[selected_format]

    # Retrieve and download the selected template only once.
    template, local_template_path = get_selected_template(
        db=db,
        template_id=template_id,
    )

    try:
        contents = await file.read()

        if not contents:
            raise HTTPException(
                status_code=400,
                detail="The uploaded Excel file is empty.",
            )

        dataframe = pd.read_excel(
            BytesIO(contents)
        )

        payers, parse_errors = parse_invoice_rows(dataframe)

        if parse_errors:
            raise HTTPException(
                status_code=400,
                detail={
                    "message": (
                        "Excel validation failed. No batch was created."
                    ),
                    "errors": parse_errors,
                },
            )

        if not payers:
            raise HTTPException(
                status_code=400,
                detail="No valid payer records were found in the Excel file.",
            )

    except HTTPException:
        raise

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=(
                "Unable to read or validate the Excel file: "
                f"{str(exc)}"
            ),
        )

    batch = InvoiceBatch(
        batch_name=normalize(batch_name) or "Invoice Batch",
        revenue_head="Multiple",
        total_invoices=len(payers),
        successful_invoices=0,
        failed_invoices=0,
        status="Processing",
    )

    db.add(batch)
    db.commit()
    db.refresh(batch)

    batch_id = batch.id

    _write_batch_manifest(
        batch_id,
        selected_format,
    )

    background_tasks.add_task(
        process_invoice_batch_background,
        batch_id,
        payers,
        local_template_path,
        selected_format,
    )

    return {
        "message": "Invoice batch accepted. Generation is starting.",
        "batch_id": batch_id,
        "batch_name": batch.batch_name,
        "selected_template_id": template.id,
        "selected_template_name": template.template_name,
        "total_payers": len(payers),
        "successful_invoices": 0,
        "failed_invoices": 0,
        "processed_records": 0,
        "current_record": 1,
        "progress_percent": 0,
        "output_format": selected_format,
        "status": "Processing",
        "progress_url": (
            f"/invoice-management/batches/{batch_id}/progress"
        ),
    }


# ---------------------------------------------------------------------
# BATCH PROGRESS AND TIMING
# ---------------------------------------------------------------------

@router.get("/{batch_id}/progress")
def get_invoice_batch_progress(
    batch_id: int,
    db: Session = Depends(get_db),
):
    """Return persisted progress, timing and final outputs."""

    batch = db.query(InvoiceBatch).filter(
        InvoiceBatch.id == batch_id
    ).first()

    if not batch:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    total = int(batch.total_invoices or 0)
    successful = int(batch.successful_invoices or 0)
    failed = int(batch.failed_invoices or 0)

    processed = min(successful + failed, total)

    percent = (
        round((processed / total) * 100, 1)
        if total else 0
    )

    current_record = (
        min(processed + 1, total)
        if batch.status == "Processing" and processed < total
        else None
    )

    manifest_path = (
        _batch_output_directory(batch_id) / "batch_info.json"
    )

    output_format = None

    if manifest_path.is_file():
        try:
            output_format = json.loads(
                manifest_path.read_text(encoding="utf-8")
            ).get("output_format")

        except (OSError, ValueError):
            output_format = None

    invoices = (
        db.query(InvoiceRecord)
        .options(joinedload(InvoiceRecord.batch))
        .filter(InvoiceRecord.batch_id == batch_id)
        .order_by(InvoiceRecord.id.asc())
        .all()
    )

    manifest_data = _read_batch_manifest(batch_id)
    failures = manifest_data.get("failures", [])

    # Calculate live elapsed time while processing.
    if batch.completed_at:
        elapsed_seconds = batch.total_duration_seconds

    elif batch.started_at:
        elapsed_seconds = (
            datetime.utcnow() - batch.started_at
        ).total_seconds()

    else:
        elapsed_seconds = None

    return {
        "batch_id": batch.id,
        "batch_name": batch.batch_name,
        "status": batch.status,
        "total_records": total,
        "processed_records": processed,
        "current_record": current_record,
        "successful_records": successful,
        "failed_records": failed,
        "progress_percent": percent,
        "progress_text": (
            f"Processing record {current_record} of {total}"
            if current_record is not None
            else (
                f"{processed} of {total} records processed"
                if total else "No records"
            )
        ),
        "output_format": output_format,
        "individual_invoices": [
            invoice_search_result(invoice)
            for invoice in invoices
            if invoice.status == "Generated"
        ],
        "failures": failures,
        "merged_pdf": batch.merged_pdf_path,
        "zip_file": batch.zip_path,
        "downloads_ready": batch.status in (
            "Completed",
            "Partial",
        ),
        "timing": {
            "started_at": (
                batch.started_at.isoformat()
                if batch.started_at else None
            ),
            "completed_at": (
                batch.completed_at.isoformat()
                if batch.completed_at else None
            ),
            "elapsed_seconds": (
                round(elapsed_seconds, 3)
                if elapsed_seconds is not None else None
            ),
            "total_duration_seconds": (
                batch.total_duration_seconds
            ),
            "pdf_generation_seconds": (
                batch.pdf_generation_seconds
            ),
            "finalization_seconds": (
                batch.finalization_seconds
            ),
        },
    }


# ---------------------------------------------------------------------
# ORDINARY USER: SEARCH INDIVIDUAL INVOICES
# ---------------------------------------------------------------------

@router.get("/search")
def search_invoices(
    query: str = Query(..., min_length=1, max_length=150),
    limit: int = Query(50, ge=1, le=100),
    db: Session = Depends(get_db),
):
    """
    Search invoices by invoice number, payer name or payer reference.

    This endpoint returns matching individual invoices, not batch
    archives or unrestricted batch records.
    """

    search_term = normalize(query)

    if not search_term:
        raise HTTPException(
            status_code=400,
            detail=(
                "Enter an invoice number, payer name or payer reference."
            ),
        )

    pattern = f"%{search_term}%"

    invoices = (
        db.query(InvoiceRecord)
        .options(joinedload(InvoiceRecord.batch))
        .filter(
            (
                InvoiceRecord.invoice_number.ilike(pattern)
                | InvoiceRecord.payer_name.ilike(pattern)
                | InvoiceRecord.payer_reference.ilike(pattern)
            ),
            InvoiceRecord.status == "Generated",
        )
        .order_by(InvoiceRecord.created_at.desc())
        .limit(limit)
        .all()
    )

    return {
        "query": search_term,
        "total_results": len(invoices),
        "results": [
            invoice_search_result(invoice)
            for invoice in invoices
        ],
    }


# ---------------------------------------------------------------------
# ORDINARY USER: DOWNLOAD ONE INDIVIDUAL INVOICE PDF
# ---------------------------------------------------------------------

@router.get("/invoices/{invoice_id}/pdf")
def download_individual_invoice(
    invoice_id: int,
    db: Session = Depends(get_db),
):
    """Retrieve and stream one invoice PDF from Google Drive or local storage."""

    invoice = (
        db.query(InvoiceRecord)
        .filter(
            InvoiceRecord.id == invoice_id,
            InvoiceRecord.status == "Generated",
        )
        .first()
    )

    if not invoice:
        raise HTTPException(
            status_code=404,
            detail="The requested invoice was not found.",
        )

    if not invoice.pdf_path:
        raise HTTPException(
            status_code=404,
            detail="A PDF file is not available for this invoice.",
        )

    try:
        pdf_contents = download_invoice_file(
            invoice.pdf_path
        )

    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Unable to retrieve the invoice PDF: {str(exc)}",
        )

    filename = invoice_filename(invoice)

    return Response(
        content=pdf_contents,
        media_type="application/pdf",
        headers={
            "Content-Disposition": (
                f'attachment; filename="{filename}"'
            ),
            "Content-Length": str(len(pdf_contents)),
        },
    )


# ---------------------------------------------------------------------
# ADMIN: BATCH-WIDE SEARCH AND FILTERS
# ---------------------------------------------------------------------

@router.get("/admin-search")
def admin_search_invoices(
    batch_id: int = Query(None, ge=1),
    batch_name: str = Query(None, max_length=255),
    revenue_period: str = Query(
        None,
        description="Invoice period in YYYY-MM format.",
    ),
    generation_date: date = Query(
        None,
        description="Batch generation date in YYYY-MM-DD format.",
    ),
    limit: int = Query(100, ge=1, le=500),
    db: Session = Depends(get_db),
):
    """
    Return batch-wide invoice records for the WordPress administrator.

    revenue_period filters InvoiceRecord.invoice_date by YYYY-MM.
    generation_date filters InvoiceBatch.created_at by calendar date.

    The WordPress gateway must expose this endpoint only after
    checking current_user_can('manage_options').
    """

    query = (
        db.query(InvoiceRecord)
        .join(
            InvoiceBatch,
            InvoiceRecord.batch_id == InvoiceBatch.id,
        )
        .options(joinedload(InvoiceRecord.batch))
    )

    if batch_id is not None:
        query = query.filter(
            InvoiceBatch.id == batch_id
        )

    if batch_name:
        query = query.filter(
            InvoiceBatch.batch_name.ilike(
                f"%{normalize(batch_name)}%"
            )
        )

    if revenue_period:
        if not re.fullmatch(r"\d{4}-\d{2}", revenue_period):
            raise HTTPException(
                status_code=400,
                detail="Revenue period must use YYYY-MM format.",
            )

        year, month = map(
            int,
            revenue_period.split("-"),
        )

        try:
            period_start = date(year, month, 1)

            if month == 12:
                next_month = date(year + 1, 1, 1)
            else:
                next_month = date(year, month + 1, 1)

        except ValueError:
            raise HTTPException(
                status_code=400,
                detail="Revenue period contains an invalid month.",
            )

        query = query.filter(
            InvoiceRecord.invoice_date.isnot(None),
            InvoiceRecord.invoice_date >= period_start,
            InvoiceRecord.invoice_date < next_month,
        )

    if generation_date:
        start = datetime.combine(
            generation_date,
            datetime.min.time(),
        )

        end = datetime.combine(
            date.fromordinal(
                generation_date.toordinal() + 1
            ),
            datetime.min.time(),
        )

        query = query.filter(
            InvoiceBatch.created_at >= start,
            InvoiceBatch.created_at < end,
        )

    invoices = (
        query
        .order_by(InvoiceBatch.created_at.desc())
        .limit(limit)
        .all()
    )

    return {
        "total_results": len(invoices),
        "filters": {
            "batch_id": batch_id,
            "batch_name": batch_name,
            "revenue_period": revenue_period,
            "generation_date": (
                generation_date.isoformat()
                if generation_date else None
            ),
        },
        "results": [
            invoice_search_result(invoice)
            for invoice in invoices
        ],
    }


# ---------------------------------------------------------------------
# EXISTING BATCH HISTORY ENDPOINTS
# ---------------------------------------------------------------------

@router.get("/")
def get_invoice_batches(
    db: Session = Depends(get_db),
):
    """List invoice batches."""

    batches = (
        db.query(InvoiceBatch)
        .order_by(InvoiceBatch.created_at.desc())
        .all()
    )

    return [
        {
            "id": batch.id,
            "batch_name": batch.batch_name,
            "revenue_head": batch.revenue_head,
            "total_invoices": batch.total_invoices,
            "successful_invoices": batch.successful_invoices,
            "failed_invoices": batch.failed_invoices,
            "merged_pdf_path": batch.merged_pdf_path,
            "zip_path": batch.zip_path,
            "status": batch.status,
            "created_at": batch.created_at,
        }
        for batch in batches
    ]


@router.get("/{batch_id}")
def get_invoice_batch(
    batch_id: int,
    db: Session = Depends(get_db),
):
    """Retrieve one batch and its summary."""

    batch = (
        db.query(InvoiceBatch)
        .filter(InvoiceBatch.id == batch_id)
        .first()
    )

    if not batch:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    return {
        "id": batch.id,
        "batch_name": batch.batch_name,
        "revenue_head": batch.revenue_head,
        "total_invoices": batch.total_invoices,
        "successful_invoices": batch.successful_invoices,
        "failed_invoices": batch.failed_invoices,
        "merged_pdf_path": batch.merged_pdf_path,
        "zip_path": batch.zip_path,
        "status": batch.status,
        "created_at": batch.created_at,
    }


@router.get("/{batch_id}/invoices")
def get_batch_invoices(
    batch_id: int,
    db: Session = Depends(get_db),
):
    """Retrieve all invoice records belonging to one batch."""

    batch = (
        db.query(InvoiceBatch)
        .filter(InvoiceBatch.id == batch_id)
        .first()
    )

    if not batch:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    invoices = (
        db.query(InvoiceRecord)
        .filter(
            InvoiceRecord.batch_id == batch_id
        )
        .order_by(InvoiceRecord.id.asc())
        .all()
    )

    return {
        "batch_id": batch.id,
        "batch_name": batch.batch_name,
        "total_invoices": len(invoices),
        "invoices": [
            invoice_search_result(invoice)
            for invoice in invoices
        ],
    }
