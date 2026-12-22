
"""
Invoice Management - Batch Generation

Creates one consolidated invoice per payer, supporting multiple
revenue heads per payer.

Workflow:
1. Validate the selected consolidated Word template.
2. Read and validate the uploaded Excel workbook.
3. Group Excel rows by payer.
4. Generate one PDF per payer.
5. Save invoice records and revenue-head lines.
6. Merge individual PDFs and create a ZIP archive.
7. Store generated files in the dedicated Invoice Management
   Google Drive folder.
"""

import re
import uuid
from decimal import Decimal, InvalidOperation
from datetime import date, datetime
from pathlib import Path
from io import BytesIO

import pandas as pd

from fastapi import (
    APIRouter,
    Depends,
    File,
    Form,
    HTTPException,
    UploadFile,
)

from sqlalchemy.orm import Session, selectinload

from app.database import get_db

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
    download_invoice_template,
)


router = APIRouter(
    prefix="/invoice-management/batches",
    tags=["Invoice Management - Batches"],
)

OUTPUT_DIR = Path("/tmp/invoice_management/output")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


# --------------------------------------------------
# HELPERS
# --------------------------------------------------

def normalize(value):
    return " ".join(
        str(value or "").strip().casefold().split()
    )


def money(value):
    try:
        if value is None or str(value).strip() == "":
            return Decimal("0.00")

        if pd.isna(value):
            return Decimal("0.00")

        cleaned = (
            str(value)
            .replace(",", "")
            .replace("₦", "")
            .strip()
        )

        amount = Decimal(cleaned)

        if not amount.is_finite():
            raise ValueError("Amount must be a finite number.")

        return amount.quantize(Decimal("0.01"))

    except (InvalidOperation, ValueError, TypeError):
        raise ValueError(f"Invalid monetary value: {value}")


def get_selected_template(db, template_id):
    """
    Retrieve the exact active consolidated template selected
    by the user.

    Supports local Word templates and Google Drive paths.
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
            detail="Selected invoice template was not found or is inactive.",
        )

    template_name = normalize(template.template_name)
    revenue_head = normalize(template.revenue_head)

    is_consolidated = (
        "consolidated" in template_name
        or revenue_head in (
            "multiple",
            "all",
            "all revenue heads",
        )
    )

    if not is_consolidated:
        raise HTTPException(
            status_code=400,
            detail=(
                "Select an active consolidated invoice template "
                "for multiple revenue heads."
            ),
        )

    try:
        downloaded_path = download_invoice_template(
            template.file_path
        )

        if not Path(downloaded_path).is_file():
            raise FileNotFoundError(
                "The downloaded Word template does not exist."
            )

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Unable to access the selected Word template: {exc}",
        )

    return template


def build_invoice_payload(payer, invoice_number):
    """
    Build one consolidated invoice payload for one payer.

    Excel-supplied amounts and dates are retained.
    """

    lines = payer.get("lines", [])

    if not lines:
        raise ValueError(
            f"No revenue-head lines found for payer {payer.get('payer_name')}."
        )

    current_total = sum(
        (
            money(line.get("current_amount"))
            for line in lines
        ),
        Decimal("0.00"),
    )

    arrears_total = sum(
        (
            money(line.get("arrears_amount"))
            for line in lines
        ),
        Decimal("0.00"),
    )

    total_amount = current_total + arrears_total

    revenue_heads = list(dict.fromkeys(
        line["revenue_head"] for line in lines
    ))

    description = "; ".join(
        str(line.get("description"))
        for line in lines
        if line.get("description")
    )

    invoice_date = payer.get("invoice_date") or date.today()

    return {
        "invoice_number": invoice_number,
        "invoice_date": invoice_date,
        "due_date": payer.get("due_date"),
        "payer_name": payer["payer_name"],
        "payer_reference": payer.get("payer_reference"),
        "payer_address": payer.get("payer_address", ""),
        "revenue_head": (
            revenue_heads[0]
            if len(revenue_heads) == 1
            else "Multiple"
        ),
        "description": description,
        "current_amount": current_total,
        "arrears_amount": arrears_total,
        "total_amount": total_amount,
        "currency": "NGN",
        "lines": [
            {
                "line_number": index,
                "revenue_head": line["revenue_head"],
                "description": line.get("description"),
                "current_amount": money(line["current_amount"]),
                "arrears_amount": money(line["arrears_amount"]),
                "total_amount": money(line["total_amount"]),
            }
            for index, line in enumerate(lines, start=1)
        ],
    }


def make_invoice_number(batch_id, index):
    """Create a unique invoice number."""

    unique_part = uuid.uuid4().hex[:6].upper()

    return (
        f"INV-{datetime.utcnow():%Y%m%d}-"
        f"{batch_id}-{index:04d}-{unique_part}"
    )


# --------------------------------------------------
# GENERATE CONSOLIDATED INVOICE BATCH
# --------------------------------------------------

@router.post("/generate")
async def generate_invoice_batch(
    batch_name: str = Form(...),
    template_id: int = Form(...),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
):
    batch_name = str(batch_name or "").strip()

    if not batch_name:
        raise HTTPException(
            status_code=400,
            detail="Batch name is required.",
        )

    if len(batch_name) > 255:
        raise HTTPException(
            status_code=400,
            detail="Batch name must not exceed 255 characters.",
        )

    filename = (file.filename or "").lower()

    if not filename.endswith((".xlsx", ".xls")):
        raise HTTPException(
            status_code=400,
            detail="Upload an Excel workbook (.xlsx or .xls).",
        )

    # ----------------------------------------------
    # 1. VALIDATE TEMPLATE
    # ----------------------------------------------

    template = get_selected_template(
        db=db,
        template_id=template_id,
    )

    # ----------------------------------------------
    # 2. READ EXCEL WORKBOOK
    # ----------------------------------------------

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

        if dataframe.empty:
            raise HTTPException(
                status_code=400,
                detail="The Excel workbook contains no invoice records.",
            )

        grouped_payers, validation_errors = parse_invoice_rows(
            dataframe
        )

    except HTTPException:
        raise

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Excel processing failed: {str(exc)}",
        )

    finally:
        await file.close()

    if validation_errors:
        raise HTTPException(
            status_code=400,
            detail={
                "message": "Excel validation failed. No batch was created.",
                "errors": validation_errors,
            },
        )

    if not grouped_payers:
        raise HTTPException(
            status_code=400,
            detail="No valid payer invoices were found in the workbook.",
        )

    # ----------------------------------------------
    # 3. IDENTIFY REVENUE HEADS
    # ----------------------------------------------

    all_revenue_heads = sorted({
        line["revenue_head"]
        for payer in grouped_payers
        for line in payer["lines"]
    })

    if not all_revenue_heads:
        raise HTTPException(
            status_code=400,
            detail="No revenue heads were found in the workbook.",
        )

    batch_revenue_head = (
        all_revenue_heads[0]
        if len(all_revenue_heads) == 1
        else "Multiple"
    )

    # ----------------------------------------------
    # 4. CREATE BATCH DATABASE RECORD
    # ----------------------------------------------

    batch = InvoiceBatch(
        batch_name=batch_name,
        revenue_head=batch_revenue_head,
        total_invoices=len(grouped_payers),
        successful_invoices=0,
        failed_invoices=0,
        status="Processing",
    )

    try:
        db.add(batch)
        db.flush()

    except Exception as exc:
        db.rollback()

        raise HTTPException(
            status_code=500,
            detail=f"Unable to create invoice batch: {str(exc)}",
        )

    batch_output_dir = OUTPUT_DIR / f"batch_{batch.id}"

    batch_output_dir.mkdir(
        parents=True,
        exist_ok=True,
    )

    generated_pdfs = []
    invoice_pdf_map = {}
    invoice_results = []
    failures = []

    # ----------------------------------------------
    # 5. GENERATE ONE INVOICE PER PAYER
    # ----------------------------------------------

    for index, payer in enumerate(grouped_payers, start=1):

        invoice = None

        try:
            invoice_number = make_invoice_number(
                batch.id,
                index,
            )

            payload = build_invoice_payload(
                payer=payer,
                invoice_number=invoice_number,
            )

            invoice = InvoiceRecord(
                batch_id=batch.id,
                invoice_number=invoice_number,
                payer_name=payload["payer_name"],
                payer_reference=payload["payer_reference"],
                revenue_head=payload["revenue_head"],
                description=payload["description"],
                invoice_date=payload["invoice_date"],
                due_date=payload["due_date"],
                current_amount=payload["current_amount"],
                arrears_amount=payload["arrears_amount"],
                total_amount=payload["total_amount"],
                status="Processing",
            )

            db.add(invoice)
            db.flush()

            # Save every revenue-head line for this payer.
            for line in payload["lines"]:
                invoice.lines.append(
                    InvoiceLine(
                        line_number=line["line_number"],
                        revenue_head=line["revenue_head"],
                        description=line["description"],
                        current_amount=line["current_amount"],
                        arrears_amount=line["arrears_amount"],
                        total_amount=line["total_amount"],
                    )
                )

            db.flush()

            # Generate the consolidated PDF.
            pdf_path = generate_invoice_pdf(
                invoice_data=payload,
                template_file_path=template.file_path,
                output_directory=batch_output_dir,
            )

            pdf_path = Path(pdf_path)

            if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
                raise RuntimeError(
                    "PDF engine did not produce a valid invoice PDF."
                )

            generated_pdfs.append(pdf_path)

            invoice_pdf_map[pdf_path.name] = invoice

            invoice.status = "Generated"

            invoice_results.append({
                "invoice_number": invoice_number,
                "payer_name": payload["payer_name"],
                "payer_reference": payload["payer_reference"],
                "revenue_heads": payer.get("revenue_heads", []),
                "revenue_head_lines": len(payload["lines"]),
                "total_amount": str(payload["total_amount"]),
                "pdf_file": pdf_path.name,
                "status": "Generated",
            })

        except Exception as exc:

            if invoice is not None:
                invoice.status = "Failed"

            failures.append({
                "payer_name": payer.get("payer_name", "Unknown"),
                "invoice_number": (
                    invoice.invoice_number if invoice else None
                ),
                "error": str(exc),
            })

    # ----------------------------------------------
    # 6. UPDATE GENERATION COUNTS
    # ----------------------------------------------

    batch.successful_invoices = len(generated_pdfs)
    batch.failed_invoices = len(failures)

    if not generated_pdfs:
        batch.status = "Failed"

        try:
            db.commit()
        except Exception as exc:
            db.rollback()

            raise HTTPException(
                status_code=500,
                detail=f"Unable to save failed batch: {str(exc)}",
            )

        return {
            "message": "Invoice batch failed. No PDFs were generated.",
            "batch_id": batch.id,
            "batch_name": batch.batch_name,
            "selected_template_id": template.id,
            "selected_template_name": template.template_name,
            "total_invoices": batch.total_invoices,
            "successful_invoices": 0,
            "failed_invoices": batch.failed_invoices,
            "failures": failures,
            "status": batch.status,
        }

    # ----------------------------------------------
    # 7. MERGE PDF, CREATE ZIP AND UPLOAD TO DRIVE
    # ----------------------------------------------

    try:
        final_files = finalize_invoice_batch(
            pdf_paths=generated_pdfs,
            batch_name=f"batch_{batch.id}_{batch_name}",
            output_directory=batch_output_dir,
        )

        # Map uploaded Google Drive files to their invoice records.
        uploaded_files = {
            item.get("file_name"): item
            for item in final_files.get("individual_pdfs", [])
        }

        for filename, invoice in invoice_pdf_map.items():

            uploaded = uploaded_files.get(filename)

            if uploaded and uploaded.get("drive_path"):
                invoice.pdf_path = uploaded["drive_path"]

            elif uploaded and uploaded.get("file_id"):
                invoice.pdf_path = (
                    f"google-drive:{uploaded['file_id']}"
                )

            else:
                invoice.pdf_path = None
                invoice.status = "Storage Failed"

                batch.successful_invoices -= 1
                batch.failed_invoices += 1

        batch.merged_pdf_path = final_files.get(
            "merged_pdf_path"
        )

        batch.zip_path = final_files.get(
            "zip_path"
        )

    except Exception as exc:

        batch.status = "Partial"

        try:
            db.commit()
        except Exception:
            db.rollback()

        raise HTTPException(
            status_code=500,
            detail={
                "message": (
                    "Individual invoices were generated, "
                    "but batch finalisation or Google Drive "
                    "storage failed."
                ),
                "error": str(exc),
                "batch_id": batch.id,
                "generated_invoices": invoice_results,
                "failures": failures,
            },
        )

    # ----------------------------------------------
    # 8. FINAL BATCH STATUS
    # ----------------------------------------------

    if batch.failed_invoices == 0:
        batch.status = "Completed"

    elif batch.successful_invoices > 0:
        batch.status = "Partial"

    else:
        batch.status = "Failed"

    try:
        db.commit()

    except Exception as exc:
        db.rollback()

        raise HTTPException(
            status_code=500,
            detail=f"Unable to save completed invoice batch: {str(exc)}",
        )

    return {
        "message": "Consolidated invoice batch processing completed.",
        "batch_id": batch.id,
        "batch_name": batch.batch_name,
        "selected_template_id": template.id,
        "selected_template_name": template.template_name,
        "total_payers": batch.total_invoices,
        "successful_invoices": batch.successful_invoices,
        "failed_invoices": batch.failed_invoices,
        "revenue_heads_detected": all_revenue_heads,
        "individual_invoices": invoice_results,
        "failures": failures,
        "merged_pdf": batch.merged_pdf_path,
        "zip_file": batch.zip_path,
        "status": batch.status,
    }


# --------------------------------------------------
# LIST ALL BATCHES
# --------------------------------------------------

@router.get("/")
def list_invoice_batches(
    db: Session = Depends(get_db),
):
    return (
        db.query(InvoiceBatch)
        .order_by(InvoiceBatch.created_at.desc())
        .all()
    )


# --------------------------------------------------
# GET ONE BATCH WITH ITS INVOICES AND LINES
# --------------------------------------------------

@router.get("/{batch_id}")
def get_invoice_batch(
    batch_id: int,
    db: Session = Depends(get_db),
):
    batch = (
        db.query(InvoiceBatch)
        .options(
            selectinload(InvoiceBatch.invoices)
            .selectinload(InvoiceRecord.lines)
        )
        .filter(InvoiceBatch.id == batch_id)
        .first()
    )

    if not batch:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    return batch


# --------------------------------------------------
# LIST INVOICES IN A BATCH
# --------------------------------------------------

@router.get("/{batch_id}/invoices")
def list_batch_invoices(
    batch_id: int,
    db: Session = Depends(get_db),
):
    batch = (
        db.query(InvoiceBatch)
        .options(
            selectinload(InvoiceBatch.invoices)
            .selectinload(InvoiceRecord.lines)
        )
        .filter(InvoiceBatch.id == batch_id)
        .first()
    )

    if not batch:
        raise HTTPException(
            status_code=404,
            detail="Invoice batch not found.",
        )

    return batch.invoices
