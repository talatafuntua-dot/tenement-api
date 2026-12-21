import os
import shutil
from pathlib import Path
from uuid import uuid4

from fastapi import APIRouter, Depends, File, Form, HTTPException, UploadFile
from sqlalchemy.orm import Session

from app.database import get_db
from app.invoice_management.models import InvoiceTemplate
from app.invoice_management.schemas import InvoiceTemplateResponse


router = APIRouter(
    prefix="/invoice-management/templates",
    tags=["Invoice Management - Templates"],
)

TEMPLATE_DIR = Path("invoice_storage/templates")
TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)

ALLOWED_EXTENSION = ".docx"


@router.post("/", response_model=InvoiceTemplateResponse)
async def upload_invoice_template(
    revenue_head: str = Form(...),
    template_name: str = Form(...),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
):
    extension = Path(file.filename or "").suffix.lower()

    if extension != ALLOWED_EXTENSION:
        raise HTTPException(
            status_code=400,
            detail="Only Microsoft Word .docx templates are accepted.",
        )

    if not revenue_head.strip() or not template_name.strip():
        raise HTTPException(
            status_code=400,
            detail="Revenue head and template name are required.",
        )

    stored_filename = f"{uuid4().hex}.docx"
    file_path = TEMPLATE_DIR / stored_filename

    try:
        with file_path.open("wb") as destination:
            shutil.copyfileobj(file.file, destination)

        template = InvoiceTemplate(
            revenue_head=revenue_head.strip(),
            template_name=template_name.strip(),
            file_path=str(file_path),
            is_active=True,
        )

        db.add(template)
        db.commit()
        db.refresh(template)

        return template

    except Exception:
        db.rollback()

        if file_path.exists():
            file_path.unlink()

        raise HTTPException(
            status_code=500,
            detail="Unable to save invoice template.",
        )

    finally:
        await file.close()


@router.get("/", response_model=list[InvoiceTemplateResponse])
def list_invoice_templates(
    revenue_head: str = None,
    db: Session = Depends(get_db),
):
    query = db.query(InvoiceTemplate)

    if revenue_head:
        query = query.filter(
            InvoiceTemplate.revenue_head == revenue_head
        )

    return query.order_by(InvoiceTemplate.created_at.desc()).all()


@router.patch("/{template_id}/deactivate")
def deactivate_invoice_template(
    template_id: int,
    db: Session = Depends(get_db),
):
    template = db.query(InvoiceTemplate).filter(
        InvoiceTemplate.id == template_id
    ).first()

    if not template:
        raise HTTPException(
            status_code=404,
            detail="Invoice template not found.",
        )

    template.is_active = False
    db.commit()

    return {
        "message": "Invoice template deactivated successfully.",
        "template_id": template_id,
    }
