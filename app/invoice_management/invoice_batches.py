
from decimal import Decimal
from io import BytesIO
from pathlib import Path
import re

import pandas as pd

from fastapi import (
import re
import uuid
from pathlib import Path
from decimal import Decimal, InvalidOperation
from datetime import date, datetime

import pandas as pd
from fastapi import APIRouter, Depends, File, Form, HTTPException, UploadFile
from sqlalchemy.orm import Session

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


def normalize(value):
    return " ".join(str(value or "").strip().casefold().split())


def money(value):
    try:
        if value is None or pd.isna(value) or str(value).strip() == "":
            return Decimal("0.00")
        cleaned = str(value).replace(",", "").replace("₦", "").strip()
        return Decimal(cleaned).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError):
        raise ValueError(f"Invalid monetary value: {value}")


def get_selected_template(db, template_id):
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

    is_consolidated = (
        "consolidated" in normalize(template.template_name)
        or normalize(template.revenue_head)
        in {"multiple", "all", "all revenue heads"}
    )

    if not is_consolidated:
        raise HTTPException(
            status_code=400,
            detail="Select an active consolidated invoice template.",
        )

    # Supports both local templates and google-drive:FILE_ID.
    # The engine handles downloading and validating the actual file.
    try:
        download_invoice_template(template.file_path)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Unable to access selected Word template: {str(exc)}",
        )

    return template


def build_invoice_payload(payer, invoice_number):
    lines = payer["lines"]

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
        "invoice_date": date.today(),
        "due_date": payer.get("due_date"),
        "payer_name": payer["payer_name"],
        "payer_reference": payer.get("payer_reference"),
        "payer_address": payer.get("payer_address", ""),
        "revenue_head": ", ".join(
            sorted({line["revenue_head"] for line in lines})
        ),
        "description": "; ".join(
            line["description"] for line in lines if line.get("description")
        ),
        "current_amount": current_total,
        "arrears_amount": arrears_total,
        "total_amount": current_total + arrears_total,
        "lines": lines,
    }


@router.post("/generate")
async def generate_invoice_batch(
    batch_name: str = Form(...),
    template_id: int = Form(...),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
):
    if not file.filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(
            status_code=400,
            detail="Upload an Excel file (.xlsx or .xls).",
        )

    if not batch_name.strip():
        raise HTTPException(
            status_code=400,
            detail="Batch name is required.",
        )

    template = get_selected_template(db, template_id)

    try:
        contents = await file.read()
        if not contents:
            raise HTTPException(status_code=400, detail="The Excel file is empty.")

        import io
        dataframe = pd.read_excel(io.BytesIO(contents))

        if dataframe.empty:
            raise HTTPException(
                status_code=400,
                detail="The Excel file contains no invoice records.",
            )

        payers, validation_errors = parse_invoice_rows(dataframe)

        if validation_errors:
            raise HTTPException(
                status_code=400,
                detail={
                    "message": "Excel validation failed.",
                    "errors": validation_errors,
                },
            )

        if not payers:
            raise HTTPException(
                status_code=400,
                detail="No valid payer invoice records were found.",
            )

    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Excel processing failed: {str(exc)}",
        )

    revenue_heads = sorted({
        line["revenue_head"]
        for payer in payers
        for line in payer["lines"]
    })

    batch = InvoiceBatch(
        batch_name=batch_name.strip(),
        revenue_head=(
            revenue_heads[0] if len(revenue_heads) == 1 else "Multiple"
        ),
        total_invoices=len(payers),
        successful_invoices=0,
        failed_invoices=0,
        status="Processing",
    )

    db.add(batch)
    db.flush()

    generated_pdfs = []
    pdf_invoice_map = {}
    failures = []

    for payer in payers:
        invoice_number = (
            f"INV-{datetime.utcnow():%Y%m%d}-{uuid.uuid4().hex[:8].upper()}"
        )

        try:
            payload = build_invoice_payload(payer, invoice_number)

            invoice = InvoiceRecord(
                batch_id=batch.id,
                invoice_number=invoice_number,
                payer_name=payload["payer_name"],
                payer_reference=payload.get("payer_reference"),
                revenue_head=payload["revenue_head"],
                description=payload.get("description"),
                invoice_date=date.today(),
                due_date=payload.get("due_date"),
                current_amount=money(payload["current_amount"]),
                arrears_amount=money(payload["arrears_amount"]),
                total_amount=money(payload["total_amount"]),
                status="Processing",
            )

            db.add(invoice)
            db.flush()

            for index, line in enumerate(payload["lines"], start=1):
                db.add(
                    InvoiceLine(
                        invoice_id=invoice.id,
                        line_number=index,
                        revenue_head=line["revenue_head"],
                        description=line.get("description"),
                        current_amount=money(line["current_amount"]),
                        arrears_amount=money(line["arrears_amount"]),
                        total_amount=money(
                            line["current_amount"] + line["arrears_amount"]
                        ),
                    )
                )

            pdf_path = generate_invoice_pdf(
                invoice_data=payload,
                template_file_path=template.file_path,
                output_directory=OUTPUT_DIR,
            )

            pdf_path = str(pdf_path)
            generated_pdfs.append(pdf_path)
            pdf_invoice_map[Path(pdf_path).name] = invoice

            invoice.status = "Generated"
            batch.successful_invoices += 1

        except Exception as exc:
            failures.append({
                "payer_name": payer.get("payer_name", "Unknown"),
                "invoice_number": invoice_number,
                "error": str(exc),
            })
            batch.failed_invoices += 1

    db.flush()

    if not generated_pdfs:
        batch.status = "Failed"
        db.commit()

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

    try:
        final_files = finalize_invoice_batch(
            pdf_paths=generated_pdfs,
            batch_name=f"batch_{batch.id}_{batch_name.strip()}",
            output_directory=OUTPUT_DIR,
        )

        # Replace temporary local paths with permanent Google Drive paths.
        uploaded_files = {
            item.get("file_name"): item
            for item in final_files.get("individual_pdfs", [])
        }

        for filename, invoice in pdf_invoice_map.items():
            uploaded = uploaded_files.get(filename)

            if uploaded and uploaded.get("drive_path"):
                invoice.pdf_path = uploaded["drive_path"]
            elif uploaded and uploaded.get("file_id"):
                invoice.pdf_path = f"google-drive:{uploaded['file_id']}"
            else:
                invoice.pdf_path = None
                invoice.status = "Storage Failed"
                batch.successful_invoices -= 1
                batch.failed_invoices += 1

        batch.merged_pdf_path = final_files.get("merged_pdf_path")
        batch.zip_path = final_files.get("zip_path")

        if batch.failed_invoices == 0:
            batch.status = "Completed"
        elif batch.successful_invoices > 0:
            batch.status = "Partial"
        else:
            batch.status = "Failed"

        db.commit()

        return {
            "message": "Invoice batch generation completed.",
            "batch_id": batch.id,
            "batch_name": batch.batch_name,
            "selected_template_id": template.id,
            "selected_template_name": template.template_name,
            "revenue_heads": revenue_heads,
            "total_invoices": batch.total_invoices,
            "successful_invoices": batch.successful_invoices,
            "failed_invoices": batch.failed_invoices,
            "failures": failures,
            "merged_pdf": batch.merged_pdf_path,
            "zip_file": batch.zip_path,
            "status": batch.status,
        }

    except Exception as exc:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail=f"Invoice batch finalisation failed: {str(exc)}",
        )


@router.get("/")
def list_invoice_batches(db: Session = Depends(get_db)):
    batches = (
        db.query(InvoiceBatch)
        .order_by(InvoiceBatch.created_at.desc())
        .all()
    )

    return batches


@router.get("/{batch_id}")
def get_invoice_batch(batch_id: int, db: Session = Depends(get_db)):
    batch = (
        db.query(InvoiceBatch)
        .filter(InvoiceBatch.id == batch_id)
        .first()
    )

    if not batch:
        raise HTTPException(status_code=404, detail="Invoice batch not found.")

    return batch


@router.get("/{batch_id}/invoices")
def list_batch_invoices(batch_id: int, db: Session = Depends(get_db)):
    batch = (
        db.query(InvoiceBatch)
        .filter(InvoiceBatch.id == batch_id)
        .first()
    )

    if not batch:
        raise HTTPException(status_code=404, detail="Invoice batch not found.")

    return (
        db.query(InvoiceRecord)
        .filter(InvoiceRecord.batch_id == batch_id)
        .order_by(InvoiceRecord.id)
        .all()
    )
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
    InvoiceBatch,
    InvoiceRecord,
    InvoiceLine,
    InvoiceTemplate,
)

from app.invoice_management.invoice_excel import parse_invoice_rows

from app.invoice_management.invoice_pdf_engine import (
    generate_invoice_pdf,
    finalize_invoice_batch,
)


router = APIRouter(
    prefix="/invoice-management/batches",
    tags=["Invoice Management - Batches"],
)


# --------------------------------------------------
# HELPERS
# --------------------------------------------------

def normalize(value):
    return re.sub(
        r"\s+",
        " ",
        str(value or ""),
    ).strip().casefold()


def money(value):
    return Decimal(str(value or 0)).quantize(
        Decimal("0.01")
    )


def get_selected_template(db, template_id):
    """
    Retrieve the exact template selected by the user.

    Only active consolidated templates can be used for
    invoices containing multiple revenue heads.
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
                "The selected template is not registered as a "
                "consolidated invoice template. Select a template "
                "for Multiple or All Revenue Heads."
            ),
        )

    template_path = Path(template.file_path)

    if not template_path.is_file():
        raise HTTPException(
            status_code=404,
            detail="The selected Word template file could not be found.",
        )

    return template


def build_invoice_payload(
    payer,
    invoice_number,
    organisation_name=None,
):
    """
    Prepare one consolidated invoice for one payer.
    """

    return {
        "invoice_number": invoice_number,
        "payer_name": payer["payer_name"],
        "payer_reference": payer.get("payer_reference"),
        "revenue_head": payer.get("revenue_head", "Multiple"),
        "invoice_date": payer.get("invoice_date"),
        "due_date": payer.get("due_date"),

        "current_amount": money(payer["current_amount"]),
        "arrears_amount": money(payer["arrears_amount"]),
        "total_amount": money(payer["total_amount"]),

        "organisation_name": (
            organisation_name or "YOUR ORGANISATION NAME"
        ),

        "lines": [
            {
                "line_number": line["line_number"],
                "revenue_head": line["revenue_head"],
                "description": line.get("description"),
                "current_amount": money(line["current_amount"]),
                "arrears_amount": money(line["arrears_amount"]),
                "total_amount": money(line["total_amount"]),
            }
            for line in payer["lines"]
        ],
    }


# --------------------------------------------------
# GENERATE CONSOLIDATED BATCH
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
            detail="Enter a batch name before generation.",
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

    # Retrieve the exact template selected in the interface.
    template = get_selected_template(db, template_id)

    contents = await file.read()
    await file.close()

    if not contents:
        raise HTTPException(
            status_code=400,
            detail="The uploaded Excel file is empty.",
        )

    try:
        dataframe = pd.read_excel(BytesIO(contents))
        grouped_payers, errors = parse_invoice_rows(dataframe)

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Excel processing failed: {str(exc)}",
        )

    if errors:
        raise HTTPException(
            status_code=400,
            detail={
                "message": "Excel validation failed. No batch was created.",
                "errors": errors,
            },
        )

    if not grouped_payers:
        raise HTTPException(
            status_code=400,
            detail="No valid payer invoices were found in the workbook.",
        )

    # Determine all revenue heads in the workbook.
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

    # Create the batch record.
    batch = InvoiceBatch(
        batch_name=batch_name,
        revenue_head=batch_revenue_head,
        total_invoices=len(grouped_payers),
        successful_invoices=0,
        failed_invoices=0,
        status="Processing",
    )

    db.add(batch)
    db.flush()

    output_directory = (
        Path("invoice_output") / f"batch_{batch.id}"
    )

    output_directory.mkdir(
        parents=True,
        exist_ok=True,
    )

    generated_pdfs = []
    invoice_results = []
    failed_invoices = []

    # --------------------------------------------------
    # GENERATE ONE CONSOLIDATED INVOICE PER PAYER
    # --------------------------------------------------

    for index, payer in enumerate(grouped_payers, start=1):

        invoice_number = f"INV-{batch.id}-{index:04d}"

        payload = build_invoice_payload(
            payer=payer,
            invoice_number=invoice_number,
        )

        invoice = InvoiceRecord(
            batch_id=batch.id,
            invoice_number=invoice_number,
            payer_name=payer["payer_name"],
            payer_reference=payer.get("payer_reference"),
            revenue_head=payer.get("revenue_head", "Multiple"),
            invoice_date=payer.get("invoice_date"),
            due_date=payer.get("due_date"),
            current_amount=money(payer["current_amount"]),
            arrears_amount=money(payer["arrears_amount"]),
            total_amount=money(payer["total_amount"]),
            status="Pending",
        )

        # Save every revenue-head line under this payer.
        for line in payer["lines"]:
            invoice.lines.append(
                InvoiceLine(
                    line_number=line["line_number"],
                    revenue_head=line["revenue_head"],
                    description=line.get("description"),
                    current_amount=money(line["current_amount"]),
                    arrears_amount=money(line["arrears_amount"]),
                    total_amount=money(line["total_amount"]),
                )
            )

        db.add(invoice)
        db.flush()

        try:
            pdf_path = generate_invoice_pdf(
                invoice_data=payload,
                template_file_path=template.file_path,
                output_directory=output_directory,
            )

            pdf_path = Path(pdf_path)

            if not pdf_path.is_file():
                raise RuntimeError(
                    "PDF engine did not produce the expected invoice file."
                )

            generated_pdfs.append(pdf_path)

            invoice.pdf_path = str(pdf_path)
            invoice.status = "Generated"

            invoice_results.append({
                "invoice_number": invoice_number,
                "payer_name": payer["payer_name"],
                "revenue_heads": payer.get("revenue_heads", []),
                "revenue_head_lines": payer.get("total_lines", len(payer["lines"])),
                "total_amount": str(payer["total_amount"]),
                "pdf_path": str(pdf_path),
                "status": "Generated",
            })

        except Exception as exc:
            invoice.status = "Failed"

            failed_invoices.append({
                "invoice_number": invoice_number,
                "payer_name": payer["payer_name"],
                "error": str(exc),
            })

    # --------------------------------------------------
    # UPDATE BATCH COUNTS
    # --------------------------------------------------

    batch.successful_invoices = len(generated_pdfs)
    batch.failed_invoices = len(failed_invoices)

    if not generated_pdfs:
        batch.status = "Failed"
        db.commit()

        raise HTTPException(
            status_code=500,
            detail={
                "message": "No consolidated invoices could be generated.",
                "failed_invoices": failed_invoices,
            },
        )

    # --------------------------------------------------
    # MERGE PDF AND CREATE ZIP
    # --------------------------------------------------

    try:
        final_files = finalize_invoice_batch(
            pdf_paths=generated_pdfs,
            batch_name=f"batch_{batch.id}_{batch_name}",
            output_directory=output_directory,
        )

        batch.merged_pdf_path = str(
            final_files["merged_pdf_path"]
        )

        batch.zip_path = str(
            final_files["zip_path"]
        )

    except Exception as exc:
        batch.status = "Partial"
        db.commit()

        raise HTTPException(
            status_code=500,
            detail={
                "message": (
                    "Individual invoices were generated, "
                    "but merged PDF or ZIP finalisation failed."
                ),
                "error": str(exc),
                "generated_invoices": invoice_results,
                "failed_invoices": failed_invoices,
            },
        )

    batch.status = (
        "Partial" if failed_invoices else "Completed"
    )

    db.commit()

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
        "failures": failed_invoices,

        "merged_pdf": batch.merged_pdf_path,
        "zip_file": batch.zip_path,

        "status": batch.status,
    }


# --------------------------------------------------
# LIST BATCHES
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
# GET ONE BATCH WITH ITS INVOICES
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
