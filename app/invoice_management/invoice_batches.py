
from datetime import date
from pathlib import Path

from fastapi import APIRouter, Depends, File, Form, HTTPException, UploadFile
from openpyxl import load_workbook
from sqlalchemy.orm import Session
from io import BytesIO

from app.database import get_db
from app.invoice_management.models import (
    InvoiceTemplate,
    InvoiceBatch,
    InvoiceRecord,
)
from app.invoice_management.invoice_excel import parse_invoice_rows
from app.invoice_management.invoice_pdf_engine import (
    create_invoice_pdf_batch,
)


router = APIRouter(
    prefix="/invoice-management/batches",
    tags=["Invoice Management - Invoice Batches"],
)


@router.post("/generate")
async def generate_invoice_batch(
    batch_name: str = Form(...),
    revenue_head: str = Form(...),
    template_id: int = Form(...),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
):
    if not batch_name.strip() or not revenue_head.strip():
        raise HTTPException(
            status_code=400,
            detail="Batch name and revenue head are required.",
        )

    if not (file.filename or "").lower().endswith(".xlsx"):
        raise HTTPException(
            status_code=400,
            detail="Please upload an Excel .xlsx file.",
        )

    template = db.query(InvoiceTemplate).filter(
        InvoiceTemplate.id == template_id,
        InvoiceTemplate.revenue_head == revenue_head.strip(),
        InvoiceTemplate.is_active.is_(True),
    ).first()

    if not template:
        raise HTTPException(
            status_code=404,
            detail="No active template was found for this revenue head.",
        )

    content = await file.read()

    if not content:
        raise HTTPException(
            status_code=400,
            detail="The uploaded Excel file is empty.",
        )

    try:
        workbook = load_workbook(
            BytesIO(content),
            read_only=True,
            data_only=True,
        )

        worksheet = workbook.active
        invoices, errors = parse_invoice_rows(worksheet)
        workbook.close()

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Unable to process Excel file: {str(exc)}",
        )

    finally:
        await file.close()

    if errors:
        raise HTTPException(
            status_code=400,
            detail={
                "message": "Excel contains invalid rows. Correct them before generating invoices.",
                "errors": errors,
            },
        )

    if not invoices:
        raise HTTPException(
            status_code=400,
            detail="No valid invoice records were found.",
        )

    batch = InvoiceBatch(
        batch_name=batch_name.strip(),
        revenue_head=revenue_head.strip(),
        total_invoices=len(invoices),
        successful_invoices=0,
        failed_invoices=0,
        status="Processing",
    )

    try:
        db.add(batch)
        db.commit()
        db.refresh(batch)

        for index, invoice in enumerate(invoices, start=1):
            invoice["invoice_number"] = (
                f"INV-{batch.id}-{index:04d}"
            )
            invoice["revenue_head"] = revenue_head.strip()

        result = create_invoice_pdf_batch(
            template_drive_id=template.file_path.replace(
                "google-drive:", ""
            ),
            invoices=invoices,
            batch_id=batch.id,
        )

        uploaded_files = {
            item["filename"]: item["drive_file_id"]
            for item in result["individual_pdfs"]
        }

        for invoice in invoices:
            pdf_filename = (
                invoice["invoice_number"] + ".pdf"
            )

            drive_file_id = uploaded_files.get(pdf_filename)

            invoice_record = InvoiceRecord(
                batch_id=batch.id,
                invoice_number=invoice["invoice_number"],
                payer_name=invoice["payer_name"],
                payer_reference=invoice.get("payer_reference"),
                revenue_head=revenue_head.strip(),
                description=invoice.get("description"),
                invoice_date=(
                    date.fromisoformat(invoice["invoice_date"])
                    if invoice.get("invoice_date")
                    else date.today()
                ),
                due_date=(
                    date.fromisoformat(invoice["due_date"])
                    if invoice.get("due_date")
                    else None
                ),
                current_amount=invoice["current_amount"],
                arrears_amount=invoice["arrears_amount"],
                total_amount=invoice["total_amount"],
                pdf_path=drive_file_id,
                status=(
                    "Generated"
                    if drive_file_id
                    else "Failed"
                ),
            )

            db.add(invoice_record)

        batch.successful_invoices = result[
            "successful_invoices"
        ]
        batch.failed_invoices = result["failed_invoices"]
        batch.merged_pdf_path = result["merged_pdf_drive_id"]
        batch.zip_path = result["zip_drive_id"]
        batch.status = result["status"]

        db.commit()
        db.refresh(batch)

        return {
            "message": "Invoice batch generation completed.",
            "batch_id": batch.id,
            "batch_name": batch.batch_name,
            "revenue_head": batch.revenue_head,
            "total_invoices": batch.total_invoices,
            "successful_invoices": batch.successful_invoices,
            "failed_invoices": batch.failed_invoices,
            "merged_pdf_drive_id": batch.merged_pdf_path,
            "zip_drive_id": batch.zip_path,
            "status": batch.status,
            "failures": result["failures"],
        }

    except HTTPException:
        db.rollback()
        raise

    except Exception as exc:
        db.rollback()

        batch.status = "Failed"
        db.add(batch)
        db.commit()

        raise HTTPException(
            status_code=500,
            detail=f"Invoice batch generation failed: {str(exc)}",
        )


@router.get("/")
def list_invoice_batches(
    revenue_head: str = None,
    db: Session = Depends(get_db),
):
    query = db.query(InvoiceBatch)

    if revenue_head:
        query = query.filter(
            InvoiceBatch.revenue_head == revenue_head
        )

    batches = query.order_by(
        InvoiceBatch.created_at.desc()
    ).all()

    return batches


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

    invoices = db.query(InvoiceRecord).filter(
        InvoiceRecord.batch_id == batch_id
    ).order_by(InvoiceRecord.id.asc()).all()

    return {
        "batch": batch,
        "invoices": invoices,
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

    return db.query(InvoiceRecord).filter(
        InvoiceRecord.batch_id == batch_id
    ).order_by(InvoiceRecord.id.asc()).all()
