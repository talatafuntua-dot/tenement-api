
from datetime import datetime, date

from sqlalchemy import (
    Column,
    Integer,
    String,
    Text,
    Date,
    DateTime,
    Numeric,
    Float,
    ForeignKey,
    Boolean,
)
from sqlalchemy.orm import relationship

from app.database import Base


class InvoiceTemplate(Base):
    __tablename__ = "invoice_templates"

    id = Column(Integer, primary_key=True, index=True)
    revenue_head = Column(String(150), nullable=False, index=True)
    template_name = Column(String(255), nullable=False)
    file_path = Column(String(500), nullable=False)
    is_active = Column(Boolean, default=True, nullable=False)
    created_at = Column(DateTime, default=datetime.utcnow)
        # Batch processing timings
    started_at = Column(DateTime, nullable=True)
    completed_at = Column(DateTime, nullable=True)

    total_duration_seconds = Column(Float, nullable=True)
    template_retrieval_seconds = Column(Float, nullable=True)
    pdf_generation_seconds = Column(Float, nullable=True)
    finalization_seconds = Column(Float, nullable=True)


class InvoiceBatch(Base):
    __tablename__ = "invoice_batches"

    id = Column(Integer, primary_key=True, index=True)
    batch_name = Column(String(255), nullable=False)

    # A batch may contain several revenue heads.
    revenue_head = Column(String(150), nullable=False, index=True)

    total_invoices = Column(Integer, default=0, nullable=False)
    successful_invoices = Column(Integer, default=0, nullable=False)
    failed_invoices = Column(Integer, default=0, nullable=False)

    merged_pdf_path = Column(String(500), nullable=True)
    zip_path = Column(String(500), nullable=True)

    status = Column(String(50), default="Pending", nullable=False)
    created_at = Column(DateTime, default=datetime.utcnow)

    invoices = relationship(
        "InvoiceRecord",
        back_populates="batch",
        cascade="all, delete-orphan",
    )


class InvoiceRecord(Base):
    """
    One consolidated invoice issued to one payer.

    Multiple revenue-head entries are stored in InvoiceLine.
    """

    __tablename__ = "invoice_records"

    id = Column(Integer, primary_key=True, index=True)

    batch_id = Column(
        Integer,
        ForeignKey("invoice_batches.id"),
        nullable=False,
        index=True,
    )

    invoice_number = Column(
        String(100),
        unique=True,
        index=True,
        nullable=False,
    )

    payer_name = Column(String(255), nullable=False)
    payer_reference = Column(String(150), nullable=True)

    # Single revenue head or "Multiple" for consolidated invoices.
    revenue_head = Column(String(150), nullable=False, index=True)

    # Consolidated invoice totals.
    description = Column(Text, nullable=True)
    invoice_date = Column(Date, default=date.today)
    due_date = Column(Date, nullable=True)

    current_amount = Column(Numeric(15, 2), default=0)
    arrears_amount = Column(Numeric(15, 2), default=0)
    total_amount = Column(Numeric(15, 2), default=0)

    pdf_path = Column(String(500), nullable=True)
    status = Column(String(50), default="Pending")
    created_at = Column(DateTime, default=datetime.utcnow)

    batch = relationship(
        "InvoiceBatch",
        back_populates="invoices",
    )

    lines = relationship(
        "InvoiceLine",
        back_populates="invoice",
        cascade="all, delete-orphan",
        order_by="InvoiceLine.line_number",
    )


class InvoiceLine(Base):
    """
    One revenue-head charge within a consolidated payer invoice.
    """

    __tablename__ = "invoice_lines"

    id = Column(Integer, primary_key=True, index=True)

    invoice_id = Column(
        Integer,
        ForeignKey("invoice_records.id", ondelete="CASCADE"),
        nullable=False,
        index=True,
    )

    line_number = Column(Integer, nullable=False)

    revenue_head = Column(String(150), nullable=False, index=True)
    description = Column(Text, nullable=True)

    current_amount = Column(Numeric(15, 2), default=0)
    arrears_amount = Column(Numeric(15, 2), default=0)
    total_amount = Column(Numeric(15, 2), default=0)

    invoice = relationship(
        "InvoiceRecord",
        back_populates="lines",
    )
