import os
import io
from datetime import datetime, timezone, date, time, timedelta
from zoneinfo import ZoneInfo
from typing import Optional

from fastapi import (
    APIRouter,
    Depends,
    File,
    Form,
    Header,
    HTTPException,
    Query,
    UploadFile,
)
from fastapi.responses import StreamingResponse
from sqlalchemy.orm import Session
from sqlalchemy import or_

from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload, MediaIoBaseDownload

from app.database import get_db
from app.document_models import DocumentRecord


router = APIRouter(
    prefix="/document-management",
    tags=["Document Management"]
)

SCOPES = ["https://www.googleapis.com/auth/drive"]

ALLOWED_EXTENSIONS = {
    ".pdf", ".jpg", ".jpeg", ".png", ".webp",
    ".doc", ".docx", ".xls", ".xlsx",
    ".txt", ".csv"
}

MAX_FILE_SIZE = 25 * 1024 * 1024


def verify_document_access(
    x_document_api_key: str = Header(...)
):
    expected_key = os.getenv("DOCUMENT_MANAGEMENT_API_KEY")

    if not expected_key:
        raise HTTPException(
            status_code=500,
            detail="DOCUMENT_MANAGEMENT_API_KEY is not configured"
        )

    if x_document_api_key != expected_key:
        raise HTTPException(
            status_code=403,
            detail="Document management access denied"
        )


def get_drive_service():
    refresh_token = os.getenv("GOOGLE_REFRESH_TOKEN")
    client_id = os.getenv("GOOGLE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_CLIENT_SECRET")

    if not all([refresh_token, client_id, client_secret]):
        raise HTTPException(
            status_code=500,
            detail="Google Drive credentials are not configured"
        )

    credentials = Credentials(
        token=None,
        refresh_token=refresh_token,
        token_uri="https://oauth2.googleapis.com/token",
        client_id=client_id,
        client_secret=client_secret,
        scopes=SCOPES
    )

    return build(
        "drive",
        "v3",
        credentials=credentials,
        cache_discovery=False
    )


def get_document_folder(drive):
    root_folder_id = os.getenv("GOOGLE_DRIVE_FOLDER_ID")

    if not root_folder_id:
        raise HTTPException(
            status_code=500,
            detail="GOOGLE_DRIVE_FOLDER_ID is not configured"
        )

    folder_name = "DOCUMENT MANAGEMENT"

    results = drive.files().list(
        q=(
            f"name='{folder_name}' "
            f"and '{root_folder_id}' in parents "
            "and mimeType='application/vnd.google-apps.folder' "
            "and trashed=false"
        ),
        fields="files(id,name)",
        pageSize=10
    ).execute()

    folders = results.get("files", [])

    if folders:
        return folders[0]["id"]

    folder = drive.files().create(
        body={
            "name": folder_name,
            "mimeType": "application/vnd.google-apps.folder",
            "parents": [root_folder_id]
        },
        fields="id"
    ).execute()

    return folder["id"]


def user_can_access(document, username, is_admin=False):
    if is_admin:
        return True

    permissions = document.access_permissions or {}
    allowed_users = permissions.get("users", [])

    return username == document.uploaded_by or username in allowed_users


@router.post("/upload", dependencies=[Depends(verify_document_access)])
async def upload_document(
    title: str = Form(...),
    category: str = Form(...),
    uploaded_by: str = Form(...),
    description: Optional[str] = Form(None),
    lg_id: Optional[int] = Form(None),
    allowed_users: Optional[str] = Form(None),
    file: UploadFile = File(...),
    db: Session = Depends(get_db)
):
    original_filename = file.filename or "uploaded_file"
    extension = os.path.splitext(original_filename)[1].lower()

    if extension not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail="File type is not supported"
        )

    content = await file.read()

    if not content:
        raise HTTPException(
            status_code=400,
            detail="The uploaded file is empty"
        )

    if len(content) > MAX_FILE_SIZE:
        raise HTTPException(
            status_code=413,
            detail="Maximum file size is 25 MB"
        )

    try:
        drive = get_drive_service()
        folder_id = get_document_folder(drive)

        media = MediaIoBaseUpload(
            io.BytesIO(content),
            mimetype=file.content_type or "application/octet-stream",
            resumable=True
        )

        uploaded_file = drive.files().create(
            body={
                "name": original_filename,
                "parents": [folder_id]
            },
            media_body=media,
            fields="id,name,mimeType,size"
        ).execute()

        users = [
            item.strip()
            for item in (allowed_users or "").split(",")
            if item.strip()
        ]

        record = DocumentRecord(
            title=title,
            category=category,
            original_filename=original_filename,
            storage_file_id=uploaded_file["id"],
            storage_location="google_drive",
            file_type=file.content_type or "application/octet-stream",
            file_size=len(content),
            uploaded_by=uploaded_by,
            lg_id=lg_id,
            access_permissions={"users": users},
            description=description
        )

        db.add(record)
        db.commit()
        db.refresh(record)

        return {
            "success": True,
            "message": "Document uploaded successfully",
            "document_id": record.id,
            "title": record.title,
            "filename": record.original_filename,
            "uploaded_at": record.uploaded_at
        }

    except HTTPException:
        raise
    except Exception as exc:
        db.rollback()
        raise HTTPException(
            status_code=500,
            detail=f"Document upload failed: {str(exc)}"
        )


@router.get("/search", dependencies=[Depends(verify_document_access)])
def search_documents(
    search: Optional[str] = Query(None),
    category: Optional[str] = Query(None),
    lg_id: Optional[int] = Query(None),
    uploaded_by: Optional[str] = Query(None),
    start_date: Optional[date] = Query(None),
    end_date: Optional[date] = Query(None),
    db: Session = Depends(get_db)
):
    if start_date and end_date and end_date < start_date:
        raise HTTPException(
            status_code=400,
            detail="To Date cannot be earlier than From Date"
        )

    query = db.query(DocumentRecord)

    if search:
        term = f"%{search}%"
        query = query.filter(
            or_(
                DocumentRecord.title.ilike(term),
                DocumentRecord.original_filename.ilike(term),
                DocumentRecord.description.ilike(term)
            )
        )

    if category:
        query = query.filter(
            DocumentRecord.category.ilike(category)
        )

    if lg_id is not None:
        query = query.filter(DocumentRecord.lg_id == lg_id)

    if uploaded_by:
        query = query.filter(
            DocumentRecord.uploaded_by == uploaded_by
        )

    # Interpret selected calendar dates in Nigeria (Africa/Lagos),
    # then convert the boundaries to UTC for the database query.
    lagos_tz = ZoneInfo("Africa/Lagos")

    if start_date:
        start_datetime = datetime.combine(
            start_date,
            time.min,
            tzinfo=lagos_tz
        ).astimezone(timezone.utc)

        query = query.filter(
            DocumentRecord.uploaded_at >= start_datetime
        )

    if end_date:
        end_datetime = datetime.combine(
            end_date + timedelta(days=1),
            time.min,
            tzinfo=lagos_tz
        ).astimezone(timezone.utc)

        query = query.filter(
            DocumentRecord.uploaded_at < end_datetime
        )

    # No 200-record limit: administrators can retrieve all matching records.
    documents = query.order_by(
        DocumentRecord.uploaded_at.desc()
    ).all()

    return {
        "total": len(documents),
        "documents": [
            {
                "id": doc.id,
                "title": doc.title,
                "category": doc.category,
                "filename": doc.original_filename,
                "original_filename": doc.original_filename,
                "file_type": doc.file_type,
                "file_size": doc.file_size,
                "uploaded_by": doc.uploaded_by,
                "lg_id": doc.lg_id,
                "uploaded_at": doc.uploaded_at,
                "description": doc.description
            }
            for doc in documents
        ]
    }


@router.get("/{document_id}", dependencies=[Depends(verify_document_access)])
def get_document_details(
    document_id: int,
    db: Session = Depends(get_db)
):
    document = db.query(DocumentRecord).filter(
        DocumentRecord.id == document_id
    ).first()

    if not document:
        raise HTTPException(
            status_code=404,
            detail="Document not found"
        )

    return {
        "id": document.id,
        "title": document.title,
        "category": document.category,
        "filename": document.original_filename,
        "file_type": document.file_type,
        "file_size": document.file_size,
        "uploaded_by": document.uploaded_by,
        "lg_id": document.lg_id,
        "uploaded_at": document.uploaded_at,
        "description": document.description,
        "access_permissions": document.access_permissions
    }


@router.get(
    "/download/{document_id}",
    dependencies=[Depends(verify_document_access)]
)
def download_document(
    document_id: int,
    db: Session = Depends(get_db)
):
    document = db.query(DocumentRecord).filter(
        DocumentRecord.id == document_id
    ).first()

    if not document:
        raise HTTPException(
            status_code=404,
            detail="Document not found"
        )

    try:
        drive = get_drive_service()

        request = drive.files().get_media(
            fileId=document.storage_file_id
        )

        file_stream = io.BytesIO()
        downloader = MediaIoBaseDownload(file_stream, request)

        done = False
        while not done:
            _, done = downloader.next_chunk()

        file_stream.seek(0)

        return StreamingResponse(
            file_stream,
            media_type=document.file_type,
            headers={
                "Content-Disposition": (
                    f'attachment; filename="{document.original_filename}"'
                )
            }
        )

    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Document download failed: {str(exc)}"
        )


@router.get("/health/status", dependencies=[Depends(verify_document_access)])
def document_management_status():
    return {
        "success": True,
        "module": "Document Management",
        "status": "active",
        "timestamp": datetime.now(timezone.utc).isoformat()
    }
