
import io
import os

from fastapi import APIRouter, Depends, File, Form, HTTPException, UploadFile
from google.auth.transport.requests import Request as GoogleAuthRequest
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from sqlalchemy.orm import Session

from app.database import get_db
from app.invoice_management.models import InvoiceTemplate
from app.invoice_management.schemas import InvoiceTemplateResponse


router = APIRouter(
    prefix="/invoice-management/templates",
    tags=["Invoice Management - Templates"],
)

SCOPES = ["https://www.googleapis.com/auth/drive"]
DOCX_MIME_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
)


def get_invoice_drive_client():
    refresh_token = os.getenv("GOOGLE_REFRESH_TOKEN")
    client_id = os.getenv("GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_CLIENT_SECRET")
    folder_id = os.getenv("INVOICE_GOOGLE_DRIVE_FOLDER_ID")

    if not all([refresh_token, client_id, client_secret, folder_id]):
        raise HTTPException(
            status_code=500,
            detail="Invoice Management Google Drive settings are incomplete.",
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


@router.post("/", response_model=InvoiceTemplateResponse)
async def upload_invoice_template(
    revenue_head: str = Form(...),
    template_name: str = Form(...),
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
):
    filename = file.filename or ""

    if not filename.lower().endswith(".docx"):
        raise HTTPException(
            status_code=400,
            detail="Only Microsoft Word .docx templates are accepted.",
        )

    if not revenue_head.strip() or not template_name.strip():
        raise HTTPException(
            status_code=400,
            detail="Revenue head and template name are required.",
        )

    content = await file.read()

    if not content or not content.startswith(b"PK"):
        raise HTTPException(
            status_code=400,
            detail="The uploaded file is not a valid DOCX document.",
        )

    drive_file_id = None

    try:
        drive, folder_id = get_invoice_drive_client()

        media = MediaIoBaseUpload(
            io.BytesIO(content),
            mimetype=DOCX_MIME_TYPE,
            resumable=True,
        )

        uploaded = drive.files().create(
            body={
                "name": filename,
                "parents": [folder_id],
                "description": (
                    f"Invoice template for revenue head: {revenue_head.strip()}"
                ),
            },
            media_body=media,
            fields="id,name,mimeType",
        ).execute()

        drive_file_id = uploaded["id"]

        template = InvoiceTemplate(
            revenue_head=revenue_head.strip(),
            template_name=template_name.strip(),
            file_path=f"google-drive:{drive_file_id}",
            is_active=True,
        )

        db.add(template)
        db.commit()
        db.refresh(template)

        return template

    except HTTPException:
        raise

    except Exception as exc:
        db.rollback()

        if drive_file_id:
            try:
                drive.files().delete(
                    fileId=drive_file_id
                ).execute()
            except Exception:
                pass

        raise HTTPException(
            status_code=500,
            detail=f"Unable to save invoice template: {str(exc)}",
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

    return query.order_by(
        InvoiceTemplate.created_at.desc()
    ).all()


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
