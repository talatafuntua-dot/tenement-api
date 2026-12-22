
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
"""

import re
import uuid
from decimal import Decimal
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from fastapi import (
    APIRouter,
    Depends,
    File,
    Form,
    HTTPException,
    Query,
    UploadFile,
)
from fastapi.responses import Response
from sqlalchemy.orm import Session, joinedload

from app.database import get_db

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
    download_invoice_file,
    safe_filename,
    download_invoice_template,
)


router = APIRouter(
    prefix="/invoice-management/batches",
    tags=["Invoice Management - Batches"],
)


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
    """Retrieve and verify the selected active Word template."""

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
        download_invoice_template(template.file_path)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Unable to retrieve the selected Word template: {str(exc)}",
        )

    return template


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
# GENERATE CONSOLIDATED INVOICE BATCH
# ---------------------------------------------------------------------

@router.post("/generate")
async def generate_invoice_batch(
    batch_name: str = Form(...),
    template_id: int = Form(...),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
):
    """
    Generate one consolidated invoice per payer.

    Each payer may have multiple revenue-head lines.
    The generated individual PDFs, merged PDF and ZIP are stored
    in the dedicated Invoice Management Google Drive folder.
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

    template = get_selected_template(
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

        from io import BytesIO

        dataframe = pd.read_excel(
            BytesIO(contents)
        )

        parsed = parse_invoice_rows(dataframe)

        if not parsed or not parsed.get("valid"):
            raise HTTPException(
                status_code=400,
                detail={
                    "message": "Excel validation failed.",
                    "errors": (
                        parsed.get("errors", [])
                        if parsed else []
                    ),
                },
            )

        payers = parsed.get("payers", [])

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
            detail=f"Unable to read or validate the Excel file: {str(exc)}",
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
    db.flush()

    batch_id = batch.id

    output_directory = (
        Path("/tmp/invoice_management/batches")
        / f"batch_{batch_id}"
    )

    output_directory.mkdir(
        parents=True,
        exist_ok=True,
    )

    generated_pdfs = []
    individual_results = []
    failures = []
    revenue_heads_detected = set()

    successful_count = 0
    failed_count = 0

    for sequence, payer in enumerate(payers, start=1):

        invoice_number = make_invoice_number(
            batch_id,
            sequence,
        )

        try:
            invoice_date = (
                payer.get("invoice_date")
                or date.today()
            )

            due_date = payer.get("due_date")

            payload = build_invoice_payload(
                payer=payer,
                invoice_number=invoice_number,
                invoice_date=invoice_date,
                due_date=due_date,
            )

            for line in payload["lines"]:
                revenue_heads_detected.add(
                    normalize(line.get("revenue_head"))
                )

            revenue_head_names = [
                normalize(line.get("revenue_head"))
                for line in payload["lines"]
            ]

            invoice = InvoiceRecord(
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

            db.add(invoice)
            db.flush()

            for line in payload["lines"]:
                db.add(
                    InvoiceLine(
                        invoice_id=invoice.id,
                        line_number=line["line_number"],
                        revenue_head=line["revenue_head"],
                        description=line["description"],
                        current_amount=line["current_amount"],
                        arrears_amount=line["arrears_amount"],
                        total_amount=line["total_amount"],
                    )
                )

            pdf_path = generate_invoice_pdf(
                invoice_data=payload,
                template_file_path=template.file_path,
                output_directory=output_directory,
            )

            pdf_path = Path(pdf_path)

            if not pdf_path.is_file():
                raise FileNotFoundError(
                    "The invoice PDF was not created."
                )

            generated_pdfs.append(pdf_path)

            invoice.status = "Generated"

            successful_count += 1

            individual_results.append({
                "invoice_id": invoice.id,
                "invoice_number": invoice_number,
                "payer_name": payer.get("payer_name", ""),
                "payer_reference": payer.get("payer_reference", ""),
                "revenue_heads": revenue_head_names,
                "revenue_head_lines": len(payload["lines"]),
                "total_amount": str(payload["total_amount"]),
                "pdf_file": pdf_path.name,
                "status": "Generated",
            })

        except Exception as exc:
            failed_count += 1

            failures.append({
                "payer_name": payer.get("payer_name", ""),
                "payer_reference": payer.get("payer_reference", ""),
                "error": str(exc),
            })

            # Keep a failed record for the batch history when the
            # invoice database record was already created.
            try:
                if "invoice" in locals() and invoice.batch_id == batch_id:
                    invoice.status = "Failed"
            except Exception:
                pass

    batch.total_invoices = len(payers)
    batch.successful_invoices = successful_count
    batch.failed_invoices = failed_count

    if not generated_pdfs:
        batch.status = "Failed"
        db.commit()

        raise HTTPException(
            status_code=400,
            detail={
                "message": "No invoices could be generated.",
                "batch_id": batch_id,
                "failures": failures,
            },
        )

    try:
        final_files = finalize_invoice_batch(
            pdf_paths=generated_pdfs,
            batch_name=f"{batch.batch_name}_{batch_id}",
            output_directory=output_directory,
        )

        uploaded_by_name = {
            item["file_name"]: item
            for item in final_files.get("individual_pdfs", [])
        }

        for result in individual_results:
            uploaded = uploaded_by_name.get(
                result["pdf_file"]
            )

            if uploaded:
                invoice_record = (
                    db.query(InvoiceRecord)
                    .filter(
                        InvoiceRecord.invoice_number
                        == result["invoice_number"]
                    )
                    .first()
                )

                if invoice_record:
                    invoice_record.pdf_path = uploaded["drive_path"]

        batch.merged_pdf_path = final_files["merged_pdf_path"]
        batch.zip_path = final_files["zip_path"]

        batch.status = (
            "Completed"
            if failed_count == 0
            else "Partial"
        )

        db.commit()

        return {
            "message": "Consolidated invoice batch processing completed.",
            "batch_id": batch_id,
            "batch_name": batch.batch_name,
            "selected_template_id": template.id,
            "selected_template_name": template.template_name,
            "total_payers": len(payers),
            "successful_invoices": successful_count,
            "failed_invoices": failed_count,
            "revenue_heads_detected": sorted(
                head for head in revenue_heads_detected if head
            ),
            "individual_invoices": individual_results,
            "failures": failures,
            "merged_pdf": batch.merged_pdf_path,
            "zip_file": batch.zip_path,
            "status": batch.status,
        }

    except Exception as exc:
        db.rollback()

        raise HTTPException(
            status_code=500,
            detail=(
                "Invoice PDFs were generated, but batch finalisation "
                f"or database saving failed: {str(exc)}"
            ),
        )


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
            detail="Enter an invoice number, payer name or payer reference.",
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

        query = query.filter(
            InvoiceRecord.invoice_date.isnot(None),
            InvoiceRecord.invoice_date >= date.fromisoformat(
                f"{revenue_period}-01"
            ),
        )

        year, month = map(int, revenue_period.split("-"))

        if month == 12:
            next_month = date(year + 1, 1, 1)
        else:
            next_month = date(year, month + 1, 1)

        query = query.filter(
            InvoiceRecord.invoice_date < next_month
        )

    if generation_date:
        start = datetime.combine(
            generation_date,
            datetime.min.time(),
        )

        end = datetime.combine(
            date.fromordinal(generation_date.toordinal() + 1),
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
