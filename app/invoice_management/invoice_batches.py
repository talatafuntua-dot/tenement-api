
"""Invoice Management batch generation, search and PDF retrieval.

Preserves one consolidated invoice per payer, multiple revenue-head lines,
background progress, dated Invoice Drive storage, ordinary invoice search,
individual PDF retrieval, batch downloads and administrator workbook access.
"""

import json
import re
import uuid
from decimal import Decimal, InvalidOperation
from datetime import date, datetime, time, timedelta
from io import BytesIO
from pathlib import Path
from zoneinfo import ZoneInfo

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
from app.invoice_management.invoice_excel import parse_invoice_rows
from app.invoice_management.invoice_pdf_engine import (
    generate_invoice_pdf,
    finalize_invoice_batch,
    safe_filename,
    download_invoice_template,
    download_invoice_file,
    get_invoice_drive_client,
    extract_drive_file_id,
    upload_invoice_file,
    create_invoice_batch_drive_folder,
)

router = APIRouter(
    prefix="/invoice-management/batches",
    tags=["Invoice Management - Batches"],
)

LAGOS = ZoneInfo("Africa/Lagos")
UTC = ZoneInfo("UTC")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


# ---------------------------------------------------------------------------
# General helpers
# ---------------------------------------------------------------------------

def normalize(value):
    return re.sub(r"\s+", " ", str(value or "").strip())


def money(value):
    if value is None:
        return Decimal("0.00")

    try:
        if pd.isna(value):
            return Decimal("0.00")
    except (TypeError, ValueError):
        pass

    raw = str(value).strip()

    if not raw:
        return Decimal("0.00")

    try:
        amount = Decimal(raw.replace(",", "").replace("₦", "").strip())

        if not amount.is_finite():
            raise ValueError("Amount must be finite.")

        return amount.quantize(Decimal("0.01"))

    except (InvalidOperation, ValueError, TypeError) as exc:
        raise ValueError(f"Invalid monetary value: {value}") from exc


def _lagos_now():
    return datetime.now(LAGOS)


def _as_date(value, default_today=False):
    if value is None or value == "":
        return _lagos_now().date() if default_today else None

    if isinstance(value, datetime):
        if value.tzinfo:
            return value.astimezone(LAGOS).date()
        return value.date()

    if isinstance(value, date):
        return value

    parsed = pd.to_datetime(value, errors="raise")

    if isinstance(parsed, pd.Timestamp):
        if parsed.tzinfo is not None:
            parsed = parsed.tz_convert("Africa/Lagos")
        return parsed.date()

    return parsed.date()


def make_invoice_number(batch_id, sequence):
    stamp = _lagos_now().strftime("%Y%m%d")
    return (
        f"INV-{stamp}-{batch_id}-{sequence:04d}-"
        f"{uuid.uuid4().hex[:6].upper()}"
    )


def invoice_filename(invoice):
    return (
        f"{safe_filename(invoice.invoice_number)}_"
        f"{safe_filename(invoice.payer_name)}.pdf"
    )


def get_selected_template(db, template_id):
    template = db.query(InvoiceTemplate).filter(
        InvoiceTemplate.id == template_id,
        InvoiceTemplate.is_active.is_(True),
    ).first()

    if not template:
        raise HTTPException(
            status_code=404,
            detail="The selected active invoice template was not found.",
        )

    template_name = normalize(template.template_name).lower()
    revenue_head = normalize(template.revenue_head).lower()

    if "consolidated" not in template_name and revenue_head not in (
        "multiple",
        "all",
    ):
        raise HTTPException(
            status_code=400,
            detail=(
                "Select the consolidated revenue invoice template "
                "for multi-revenue-head batch generation."
            ),
        )

    try:
        local_path = Path(download_invoice_template(template.file_path))

        if not local_path.is_file() or local_path.stat().st_size == 0:
            raise FileNotFoundError(
                "The downloaded Word template is missing or empty."
            )

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Unable to retrieve the selected Word template: {exc}",
        ) from exc

    return template


def build_invoice_payload(payer, invoice_number, invoice_date, due_date=None):
    lines = []

    for number, source in enumerate(payer.get("lines", []), start=1):
        current = money(source.get("current_amount", 0))
        arrears = money(source.get("arrears_amount", 0))

        lines.append({
            "line_number": number,
            "revenue_head": source.get("revenue_head", ""),
            "description": source.get("description", ""),
            "current_amount": current,
            "arrears_amount": arrears,
            "total_amount": current + arrears,
        })

    current_total = sum(
        (line["current_amount"] for line in lines),
        Decimal("0.00"),
    )

    arrears_total = sum(
        (line["arrears_amount"] for line in lines),
        Decimal("0.00"),
    )

    heads = [
        normalize(line.get("revenue_head"))
        for line in lines
        if normalize(line.get("revenue_head"))
    ]

    descriptions = [
        normalize(line.get("description"))
        for line in lines
        if normalize(line.get("description"))
    ]

    return {
        "invoice_number": invoice_number,
        "payer_name": payer.get("payer_name", ""),
        "payer_reference": payer.get("payer_reference", ""),
        "payer_address": payer.get(
            "payer_address",
            payer.get("address", ""),
        ),
        "revenue_head": heads[0] if len(heads) == 1 else "Multiple",
        "description": "; ".join(descriptions),
        "invoice_date": invoice_date,
        "due_date": due_date,
        "lines": lines,
        "current_amount": current_total,
        "arrears_amount": arrears_total,
        "total_amount": current_total + arrears_total,
        "currency": "NGN",
    }


def invoice_search_result(invoice):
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
        # Merged-only batches deliberately have no individual PDF URL.
        "download_url": (
            f"/invoice-management/batches/invoices/{invoice.id}/pdf"
            if invoice.pdf_path else None
        ),
    }


# ---------------------------------------------------------------------------
# Batch progress manifest and administrator workbook
# ---------------------------------------------------------------------------

def _batch_output_directory(batch_id):
    path = Path("/tmp/invoice_management/batches") / f"batch_{batch_id}"
    path.mkdir(parents=True, exist_ok=True)
    return path


def _manifest_path(batch_id):
    return _batch_output_directory(batch_id) / "batch_info.json"


def _read_manifest(batch_id):
    path = _manifest_path(batch_id)

    if not path.is_file():
        return {}

    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def _write_manifest(batch_id, **updates):
    path = _manifest_path(batch_id)
    data = _read_manifest(batch_id)
    data.update(updates)

    temporary = path.with_suffix(".tmp")
    temporary.write_text(
        json.dumps(data, default=str),
        encoding="utf-8",
    )
    temporary.replace(path)

    return data


def _safe_excel_value(value):
    if value is None:
        return ""

    if isinstance(value, (date, datetime)):
        return value.isoformat()

    if isinstance(value, Decimal):
        return float(value)

    return value


def _create_admin_workbook(
    batch_id,
    batch_name,
    invoice_rows,
    output_directory,
):
    rows = []

    for item in invoice_rows:
        for line in item.get("lines", []):
            rows.append({
                "Batch Name": batch_name,
                "Invoice Number": item["invoice_number"],
                "Payer Name": item["payer_name"],
                "Payer Reference": item["payer_reference"],
                "Revenue Head": line.get("revenue_head", ""),
                "Description": line.get("description", ""),
                "Current Amount": _safe_excel_value(
                    line.get("current_amount")
                ),
                "Arrears Amount": _safe_excel_value(
                    line.get("arrears_amount")
                ),
                "Line Total": _safe_excel_value(
                    line.get("total_amount")
                ),
                "Invoice Total": _safe_excel_value(
                    item.get("total_amount")
                ),
                "Generation Status": item.get("status", ""),
            })

    path = (
        Path(output_directory)
        / f"Batch_{batch_id}_UPDATED_WORKBOOK.xlsx"
    )

    pd.DataFrame(rows).to_excel(path, index=False)

    return path


def _get_batch_drive_folder(batch_name, batch_id, generated_at=None):
    """The engine's folder helper returns the folder ID, not a tuple."""
    return create_invoice_batch_drive_folder(
        batch_name=batch_name,
        batch_id=batch_id,
        generated_at=generated_at,
    )


def _upload_admin_workbook(
    batch_id,
    batch_name,
    invoice_rows,
    output_directory,
    generated_at=None,
):
    workbook = _create_admin_workbook(
        batch_id,
        batch_name,
        invoice_rows,
        output_directory,
    )

    folder_id = _get_batch_drive_folder(
        batch_name,
        batch_id,
        generated_at,
    )

    uploaded = upload_invoice_file(
        workbook,
        folder_id,
        XLSX_MIME,
    )

    return workbook, f"google-drive:{uploaded['id']}", folder_id


# ---------------------------------------------------------------------------
# Background generation
# ---------------------------------------------------------------------------

def process_invoice_batch_background(
    batch_id,
    payers,
    template_file_path,
    output_format,
):
    db = SessionLocal()
    output_directory = _batch_output_directory(batch_id)

    generated_pdfs = []
    invoice_rows = []
    revenue_heads = set()

    successful = 0
    failed = 0
    total = len(payers)

    try:
        batch = db.query(InvoiceBatch).filter(
            InvoiceBatch.id == batch_id
        ).first()

        if batch is None:
            return

        batch.status = "Processing"
        db.commit()

        local_template = download_invoice_template(template_file_path)

        for sequence, payer in enumerate(payers, start=1):
            invoice_number = make_invoice_number(batch_id, sequence)
            payload = None

            try:
                invoice_date = _as_date(
                    payer.get("invoice_date"),
                    default_today=True,
                )

                due_date = _as_date(payer.get("due_date"))

                payload = build_invoice_payload(
                    payer,
                    invoice_number,
                    invoice_date,
                    due_date,
                )

                heads = [
                    normalize(line.get("revenue_head"))
                    for line in payload["lines"]
                ]

                revenue_heads.update(head for head in heads if head)

                record = InvoiceRecord(
                    batch_id=batch_id,
                    invoice_number=invoice_number,
                    payer_name=payer.get("payer_name", ""),
                    payer_reference=payer.get("payer_reference", ""),
                    revenue_head=", ".join(heads),
                    description="Consolidated revenue invoice",
                    invoice_date=invoice_date,
                    due_date=due_date,
                    current_amount=payload["current_amount"],
                    arrears_amount=payload["arrears_amount"],
                    total_amount=payload["total_amount"],
                    status="Processing",
                )

                db.add(record)
                db.flush()

                for line in payload["lines"]:
                    db.add(InvoiceLine(
                        invoice_id=record.id,
                        line_number=line["line_number"],
                        revenue_head=line["revenue_head"],
                        description=line["description"],
                        current_amount=line["current_amount"],
                        arrears_amount=line["arrears_amount"],
                        total_amount=line["total_amount"],
                    ))

                pdf_path = Path(generate_invoice_pdf(
                    invoice_data=payload,
                    template_file_path=local_template,
                    output_directory=output_directory,
                ))

                if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
                    raise FileNotFoundError(
                        "Invoice PDF was not created or is empty."
                    )

                record.status = "Generated"
                db.commit()

                generated_pdfs.append(pdf_path)
                successful += 1

                invoice_rows.append({
                    "invoice_number": invoice_number,
                    "payer_name": payer.get("payer_name", ""),
                    "payer_reference": payer.get("payer_reference", ""),
                    "total_amount": payload["total_amount"],
                    "lines": payload["lines"],
                    "status": "Generated",
                })

            except Exception as exc:
                db.rollback()
                failed += 1

                invoice_rows.append({
                    "invoice_number": invoice_number,
                    "payer_name": payer.get("payer_name", ""),
                    "payer_reference": payer.get("payer_reference", ""),
                    "total_amount": (
                        payload or {}
                    ).get("total_amount", Decimal("0.00")),
                    "lines": (payload or {}).get("lines", []),
                    "status": "Failed",
                    "error": str(exc),
                })

            batch = db.query(InvoiceBatch).filter(
                InvoiceBatch.id == batch_id
            ).first()

            if batch is None:
                raise RuntimeError(
                    "Invoice batch disappeared during processing."
                )

            batch.total_invoices = total
            batch.successful_invoices = successful
            batch.failed_invoices = failed
            batch.status = "Processing"
            db.commit()

            next_payer = (
                payers[sequence].get("payer_name", "")
                if sequence < total else ""
            )

            _write_manifest(
                batch_id,
                status="Processing",
                output_format=output_format,
                total_records=total,
                processed_records=sequence,
                current_record=(
                    sequence + 1 if sequence < total else None
                ),
                current_payer=next_payer,
                successful_records=successful,
                failed_records=failed,
                failures=[
                    row for row in invoice_rows
                    if row.get("status") == "Failed"
                ],
                invoice_rows=invoice_rows,
            )

        batch = db.query(InvoiceBatch).filter(
            InvoiceBatch.id == batch_id
        ).first()

        if batch is None:
            return

        if not generated_pdfs:
            batch.status = "Failed"
            batch.successful_invoices = 0
            batch.failed_invoices = total
            db.commit()

            try:
                workbook, workbook_drive_path, _ = _upload_admin_workbook(
                    batch_id,
                    batch.batch_name,
                    invoice_rows,
                    output_directory,
                    _read_manifest(batch_id).get("started_at"),
                )
                workbook_error = None

            except Exception as exc:
                workbook = _create_admin_workbook(
                    batch_id,
                    batch.batch_name,
                    invoice_rows,
                    output_directory,
                )
                workbook_drive_path = None
                workbook_error = str(exc)

            _write_manifest(
                batch_id,
                status="Failed",
                downloads_ready=False,
                workbook_drive_path=workbook_drive_path,
                workbook_file_name=workbook.name,
                workbook_error=workbook_error,
            )

            return

        batch.status = "Finalizing"
        db.commit()

        _write_manifest(batch_id, status="Finalizing")

        started_at = _read_manifest(batch_id).get("started_at")

        generated_at = (
            datetime.fromisoformat(started_at)
            if started_at else _lagos_now()
        )

        final_files = finalize_invoice_batch(
            batch_name=batch.batch_name,
            pdf_paths=generated_pdfs,
            batch_id=batch_id,
            output_directory=output_directory,
            output_format=output_format,
            generated_at=generated_at,
        )

        # Individual and both formats require individual PDFs in Drive.
        if output_format in ("individual", "both"):
            uploaded_by_name = {
                item.get("file_name"): item
                for item in final_files.get("individual_pdfs", [])
            }

            records = db.query(InvoiceRecord).filter(
                InvoiceRecord.batch_id == batch_id,
                InvoiceRecord.status == "Generated",
            ).all()

            for invoice in records:
                uploaded = uploaded_by_name.get(invoice_filename(invoice))

                if uploaded and uploaded.get("drive_path"):
                    invoice.pdf_path = uploaded["drive_path"]
                else:
                    invoice.status = "Storage Failed"
                    failed += 1
                    successful = max(0, successful - 1)

        else:
            # Merged-only output intentionally has no individual PDFs.
            records = db.query(InvoiceRecord).filter(
                InvoiceRecord.batch_id == batch_id,
                InvoiceRecord.status == "Generated",
            ).all()

            for invoice in records:
                invoice.pdf_path = None

        batch.merged_pdf_path = final_files.get("merged_pdf_path")
        batch.zip_path = final_files.get("zip_path")
        batch.successful_invoices = successful
        batch.failed_invoices = failed

        batch.status = (
            "Completed" if failed == 0
            else ("Partial" if successful else "Failed")
        )

        db.commit()

        # Store administrator workbook in the same dated batch folder.
        try:
            workbook, workbook_drive_path, _ = _upload_admin_workbook(
                batch_id,
                batch.batch_name,
                invoice_rows,
                output_directory,
                generated_at,
            )
            workbook_error = None

        except Exception as exc:
            workbook = _create_admin_workbook(
                batch_id,
                batch.batch_name,
                invoice_rows,
                output_directory,
            )
            workbook_drive_path = None
            workbook_error = str(exc)

        _write_manifest(
            batch_id,
            status=batch.status,
            downloads_ready=(
                batch.status in ("Completed", "Partial")
                and bool(batch.merged_pdf_path or batch.zip_path)
            ),
            output_format=output_format,
            workbook_drive_path=workbook_drive_path,
            workbook_file_name=workbook.name,
            workbook_error=workbook_error,
            merged_download_url=(
                f"/invoice-management/batches/{batch_id}/download/merged"
                if batch.merged_pdf_path else None
            ),
            zip_download_url=(
                f"/invoice-management/batches/{batch_id}/download/zip"
                if batch.zip_path else None
            ),
            revenue_heads_detected=sorted(revenue_heads),
        )

    except Exception as exc:
        db.rollback()

        batch = db.query(InvoiceBatch).filter(
            InvoiceBatch.id == batch_id
        ).first()

        if batch is not None:
            batch.status = "Finalization Failed"
            db.commit()

        _write_manifest(
            batch_id,
            status="Finalization Failed",
            downloads_ready=False,
            finalization_error=str(exc),
        )

    finally:
        db.close()


# ---------------------------------------------------------------------------
# Generate and monitor a batch
# ---------------------------------------------------------------------------

@router.post("/generate")
async def generate_invoice_batch(
    background_tasks: BackgroundTasks,
    batch_name: str = Form(...),
    template_id: int = Form(...),
    file: UploadFile = File(...),
    output_format: str = Form("both"),
    db: Session = Depends(get_db),
):
    batch_name = normalize(batch_name)

    if not batch_name or len(batch_name) > 255:
        raise HTTPException(
            status_code=400,
            detail="A batch name of 1-255 characters is required.",
        )

    if not file.filename or Path(file.filename).suffix.lower() not in (
        ".xlsx",
        ".xls",
    ):
        raise HTTPException(
            status_code=400,
            detail="Upload a valid .xlsx or .xls workbook.",
        )

    aliases = {
        "individual": "individual",
        "individual_pdfs": "individual",
        "zip": "individual",
        "merged": "merged",
        "merged_pdf": "merged",
        "both": "both",
    }

    selected_format = aliases.get(normalize(output_format).lower())

    if selected_format is None:
        raise HTTPException(
            status_code=400,
            detail="Output format must be individual, merged, or both.",
        )

    template = get_selected_template(db, template_id)

    try:
        contents = await file.read()

        if not contents:
            raise HTTPException(
                status_code=400,
                detail="The uploaded Excel file is empty.",
            )

        dataframe = pd.read_excel(BytesIO(contents))

        if dataframe.empty:
            raise HTTPException(
                status_code=400,
                detail="The Excel workbook contains no invoice records.",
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
            detail=f"Unable to read or validate the Excel file: {exc}",
        ) from exc

    batch = InvoiceBatch(
        batch_name=batch_name,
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
    started_at = _lagos_now().isoformat()

    _write_manifest(
        batch_id,
        status="Processing",
        output_format=selected_format,
        total_records=len(payers),
        processed_records=0,
        successful_records=0,
        failed_records=0,
        current_record=1,
        current_payer=payers[0].get("payer_name", ""),
        failures=[],
        started_at=started_at,
        downloads_ready=False,
    )

    background_tasks.add_task(
        process_invoice_batch_background,
        batch_id,
        payers,
        template.file_path,
        selected_format,
    )

    return {
        "message": "Invoice batch accepted. Generation is starting.",
        "batch_id": batch_id,
        "batch_name": batch_name,
        "selected_template_id": template.id,
        "selected_template_name": template.template_name,
        "total_payers": len(payers),
        "processed_records": 0,
        "successful_invoices": 0,
        "failed_invoices": 0,
        "progress_percent": 0,
        "output_format": selected_format,
        "status": "Processing",
        "progress_url": (
            f"/invoice-management/batches/{batch_id}/progress"
        ),
    }


# ---------------------------------------------------------------------------
# Batch progress
# ---------------------------------------------------------------------------

@router.get("/{batch_id}/progress")
def get_invoice_batch_progress(
    batch_id: int,
    db: Session = Depends(get_db),
):
    batch = db.query(InvoiceBatch).filter(
        InvoiceBatch.id == batch_id
    ).first()

    if batch is None:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    manifest = _read_manifest(batch_id)

    total = int(batch.total_invoices or 0)
    successful = int(batch.successful_invoices or 0)
    failed = int(batch.failed_invoices or 0)

    processed = min(successful + failed, total)

    percent = (
        round(processed * 100 / total, 1)
        if total else 0
    )

    # Database status and stored output paths are authoritative.
    completed = batch.status in ("Completed", "Partial")

    merged_available = bool(batch.merged_pdf_path)
    zip_available = bool(batch.zip_path)

    merged_url = (
        f"/invoice-management/batches/{batch.id}/download/merged"
        if completed and merged_available
        else None
    )

    zip_url = (
        f"/invoice-management/batches/{batch.id}/download/zip"
        if completed and zip_available
        else None
    )

    # A completed batch is ready when at least one selected output exists.
    ready = completed and (
        merged_available or zip_available
    )

    # Recover the format from stored outputs if the temporary manifest
    # is missing or has expired.
    output_format = manifest.get("output_format")

    if not output_format:
        if merged_available and zip_available:
            output_format = "both"
        elif merged_available:
            output_format = "merged"
        elif zip_available:
            output_format = "individual"

    invoices = (
        db.query(InvoiceRecord)
        .options(joinedload(InvoiceRecord.batch))
        .filter(
            InvoiceRecord.batch_id == batch.id,
            InvoiceRecord.status == "Generated",
        )
        .order_by(InvoiceRecord.id.asc())
        .all()
    )

    return {
        "batch_id": batch.id,
        "batch_name": batch.batch_name,
        "status": batch.status,
        "total_records": total,
        "processed_records": processed,
        "current_record": (
            manifest.get("current_record")
            if batch.status in ("Processing", "Finalizing")
            else None
        ),
        "current_payer": (
            manifest.get("current_payer")
            if batch.status in ("Processing", "Finalizing")
            else None
        ),
        "successful_records": successful,
        "failed_records": failed,
        "progress_percent": percent,
        "progress_text": (
            (
                f"Processing "
                f"{manifest.get('current_payer') or 'invoices'}: "
                f"{processed} of {total} payers completed"
            )
            if batch.status in ("Processing", "Finalizing")
            else f"{processed} of {total} payers processed"
        ),
        "output_format": output_format,
        "individual_invoices": [
            invoice_search_result(invoice)
            for invoice in invoices
        ],
        "failures": manifest.get("failures", []),
        "merged_pdf": batch.merged_pdf_path,
        "zip_file": batch.zip_path,
        "merged_download_url": merged_url,
        "zip_download_url": zip_url,
        "downloads_ready": ready,
    }


# ---------------------------------------------------------------------------
# Batch ZIP and merged PDF downloads
# ---------------------------------------------------------------------------

@router.get("/{batch_id}/download/{kind}")
def download_invoice_batch_output(
    batch_id: int,
    kind: str,
    db: Session = Depends(get_db),
):
    batch = db.query(InvoiceBatch).filter(
        InvoiceBatch.id == batch_id
    ).first()

    if batch is None:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    if batch.status not in ("Completed", "Partial"):
        raise HTTPException(
            status_code=409,
            detail="Invoice batch outputs are not ready.",
        )

    if kind == "merged":
        stored_path = batch.merged_pdf_path
        filename = f"{safe_filename(batch.batch_name)}_MERGED.pdf"
        media_type = "application/pdf"

    elif kind == "zip":
        stored_path = batch.zip_path
        filename = (
            f"{safe_filename(batch.batch_name)}_INDIVIDUAL_INVOICES.zip"
        )
        media_type = "application/zip"

    else:
        raise HTTPException(
            status_code=400,
            detail="Download kind must be merged or zip.",
        )

    if not stored_path:
        raise HTTPException(
            status_code=404,
            detail="That output was not selected for this batch.",
        )

    try:
        content = download_invoice_file(stored_path)

    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Unable to retrieve batch output: {exc}",
        ) from exc

    return Response(
        content=content,
        media_type=media_type,
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "Content-Length": str(len(content)),
        },
    )


# ---------------------------------------------------------------------------
# Administrator-only updated workbook retrieval
# WP gateway must authorize administrator access.
# ---------------------------------------------------------------------------

@router.get("/{batch_id}/admin-workbook")
def download_admin_updated_workbook(
    batch_id: int,
    db: Session = Depends(get_db),
):
    batch = db.query(InvoiceBatch).filter(
        InvoiceBatch.id == batch_id
    ).first()

    if batch is None:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    manifest = _read_manifest(batch_id)
    stored_path = manifest.get("workbook_drive_path")

    if not stored_path:
        try:
            generated_at = None

            if manifest.get("started_at"):
                generated_at = datetime.fromisoformat(
                    manifest["started_at"]
                )

            elif batch.created_at:
                generated_at = batch.created_at

                if generated_at.tzinfo is None:
                    generated_at = generated_at.replace(tzinfo=UTC)

                generated_at = generated_at.astimezone(LAGOS)

            folder_id = _get_batch_drive_folder(
                batch.batch_name,
                batch_id,
                generated_at,
            )

            service, _ = get_invoice_drive_client()

            expected_name = f"Batch_{batch_id}_UPDATED_WORKBOOK.xlsx"
            escaped = expected_name.replace("\\", "\\\\").replace("'", "\\'")

            found = service.files().list(
                q=(
                    f"name = '{escaped}' "
                    f"and '{folder_id}' in parents "
                    f"and trashed = false"
                ),
                spaces="drive",
                pageSize=10,
                fields="files(id,name)",
            ).execute().get("files", [])

            if found:
                stored_path = f"google-drive:{found[0]['id']}"

        except Exception as exc:
            raise HTTPException(
                status_code=500,
                detail=(
                    "Unable to locate administrator workbook in Invoice Drive: "
                    f"{exc}"
                ),
            ) from exc

    if not stored_path:
        raise HTTPException(
            status_code=404,
            detail="Updated Excel workbook is not available yet.",
        )

    try:
        content = download_invoice_file(stored_path)

    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Unable to retrieve administrator workbook: {exc}",
        ) from exc

    filename = (
        manifest.get("workbook_file_name")
        or f"Batch_{batch_id}_UPDATED_WORKBOOK.xlsx"
    )

    return Response(
        content=content,
        media_type=XLSX_MIME,
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "Content-Length": str(len(content)),
        },
    )


# ---------------------------------------------------------------------------
# Ordinary-user invoice search and individual PDF retrieval
# ---------------------------------------------------------------------------

@router.get("/search")
def search_invoices(
    query: str = Query(..., min_length=1, max_length=150),
    limit: int = Query(50, ge=1, le=100),
    db: Session = Depends(get_db),
):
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


@router.get("/invoices/{invoice_id}/pdf")
def download_individual_invoice(
    invoice_id: int,
    db: Session = Depends(get_db),
):
    invoice = db.query(InvoiceRecord).filter(
        InvoiceRecord.id == invoice_id,
        InvoiceRecord.status == "Generated",
    ).first()

    if not invoice:
        raise HTTPException(
            status_code=404,
            detail="The requested invoice was not found.",
        )

    if not invoice.pdf_path:
        raise HTTPException(
            status_code=404,
            detail=(
                "An individual PDF was not selected or is not available "
                "for this invoice."
            ),
        )

    try:
        contents = download_invoice_file(invoice.pdf_path)

    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Unable to retrieve the invoice PDF: {exc}",
        ) from exc

    filename = invoice_filename(invoice)

    return Response(
        content=contents,
        media_type="application/pdf",
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "Content-Length": str(len(contents)),
        },
    )


# ---------------------------------------------------------------------------
# Administrator batch-wide search and filters
# ---------------------------------------------------------------------------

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
        description="Lagos batch generation date in YYYY-MM-DD format.",
    ),
    limit: int = Query(100, ge=1, le=500),
    db: Session = Depends(get_db),
):
    query = (
        db.query(InvoiceRecord)
        .join(
            InvoiceBatch,
            InvoiceRecord.batch_id == InvoiceBatch.id,
        )
        .options(joinedload(InvoiceRecord.batch))
    )

    if batch_id is not None:
        query = query.filter(InvoiceBatch.id == batch_id)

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

        year, month = map(int, revenue_period.split("-"))

        if not 1 <= month <= 12:
            raise HTTPException(
                status_code=400,
                detail="Revenue period month must be between 01 and 12.",
            )

        start_date = date(year, month, 1)

        end_date = date(
            year + (month == 12),
            1 if month == 12 else month + 1,
            1,
        )

        query = query.filter(
            InvoiceRecord.invoice_date.isnot(None),
            InvoiceRecord.invoice_date >= start_date,
            InvoiceRecord.invoice_date < end_date,
        )

    if generation_date:
        # Database created_at values are stored as UTC.
        # Convert the requested Lagos day to UTC boundaries.
        start_local = datetime.combine(
            generation_date,
            time.min,
            tzinfo=LAGOS,
        )

        end_local = start_local + timedelta(days=1)

        start_utc = start_local.astimezone(UTC).replace(tzinfo=None)
        end_utc = end_local.astimezone(UTC).replace(tzinfo=None)

        query = query.filter(
            InvoiceBatch.created_at >= start_utc,
            InvoiceBatch.created_at < end_utc,
        )

    invoices = (
        query.order_by(InvoiceBatch.created_at.desc())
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
            {
                **invoice_search_result(invoice),
                "admin_workbook_url": (
                    f"/invoice-management/batches/"
                    f"{invoice.batch_id}/admin-workbook"
                ),
            }
            for invoice in invoices
        ],
    }


# ---------------------------------------------------------------------------
# Batch history
# ---------------------------------------------------------------------------

@router.get("/")
def get_invoice_batches(db: Session = Depends(get_db)):
    batches = (
        db.query(InvoiceBatch)
        .order_by(InvoiceBatch.created_at.desc())
        .all()
    )

    return [{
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
    } for batch in batches]


@router.get("/{batch_id}")
def get_invoice_batch(
    batch_id: int,
    db: Session = Depends(get_db),
):
    batch = db.query(InvoiceBatch).filter(
        InvoiceBatch.id == batch_id
    ).first()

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
    batch = db.query(InvoiceBatch).filter(
        InvoiceBatch.id == batch_id
    ).first()

    if not batch:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    invoices = (
        db.query(InvoiceRecord)
        .options(joinedload(InvoiceRecord.batch))
        .filter(InvoiceRecord.batch_id == batch_id)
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
