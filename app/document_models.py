
from sqlalchemy import (
    Column,
    Integer,
    String,
    Text,
    DateTime,
    ForeignKey,
    BigInteger,
    JSON,
    Index,
    UniqueConstraint
)
from sqlalchemy.sql import func

from app.database import Base


class DocumentRecord(Base):
    __tablename__ = "document_records"

    __table_args__ = (
        UniqueConstraint(
            "storage_location",
            "storage_file_id",
            name="uq_document_storage_file"
        ),
        Index("ix_document_title", "title"),
        Index("ix_document_category", "category"),
        Index("ix_document_uploaded_by", "uploaded_by"),
        Index("ix_document_lg_id", "lg_id"),
        Index("ix_document_uploaded_at", "uploaded_at"),
    )

    # Unique document identifier
    id = Column(Integer, primary_key=True, index=True)

    # Document information
    title = Column(String(255), nullable=False)
    category = Column(String(150), nullable=False, index=True)
    original_filename = Column(String(500), nullable=False)

    # Cloud storage information
    storage_file_id = Column(String(255), nullable=False)
    storage_location = Column(String(100), nullable=False)

    # File information
    file_type = Column(String(100), nullable=False)
    file_size = Column(BigInteger, nullable=False)

    # Upload ownership
    uploaded_by = Column(String(150), nullable=False, index=True)

    # Optional local government association
    lg_id = Column(
        Integer,
        ForeignKey("local_governments.id"),
        nullable=True
    )

    # Automatic upload timestamp
    uploaded_at = Column(
        DateTime(timezone=True),
        server_default=func.now(),
        nullable=False
    )

    # Document access permissions
    access_permissions = Column(
        JSON,
        nullable=False,
        default=dict,
        server_default="{}"
    )

    # Optional description
    description = Column(Text, nullable=True)
