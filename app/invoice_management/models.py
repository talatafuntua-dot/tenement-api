
from datetime import datetime, date

from sqlalchemy import (
    Column,
    Integer,
    String,
    Text,
    Date,
    DateTime,
    Numeric,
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
    is_active = Column(Boolean, default=True)
    created_at = Column(DateTime, default=datetime.utcnow)


class InvoiceBatch(Base):
    __tablename__ = "invoice_batches"

    id = Column(Integer, primary_key=True, index=True)
    batch_name = Column(String(255), nullable=False)

    # One revenue head, or "Multiple" for a mixed batch.
    revenue_head = Column(String(150), nullable=False, index=True)

    # These counts now represent payer invoices, not Excel rows.
    total_invoices = Column(Integer, default=0)
    successful_invoices = Column(Integer, default=0)
    failed_invoices = Column(Integer, default=0)

    merged_pdf_path = Column(String(500), nullable=True)
    zip_path = Column(String(500), nullable=True)
    status = Column(String(50), default="Pending")
    created_at = Column(DateTime, default=datetime.utcnow)

    invoices = relationship(
        "InvoiceRecord",
        back_populates="batch",
        cascade="all, delete-orphan",
    )


class InvoiceRecord(Base):
    """
    One consolidated invoice for one payer.

    A payer may have multiple revenue-head entries,
    stored separately in InvoiceLine.
    """

    __tablename__ = "invoice_records"

    id = Column(Integer, primary_key=True, index=True)
    batch_id = Column(
        Integer,
        ForeignKey("invoice_batches.id"),
        nullable=False,
        index=True,
    )

    invoice_number = Column(String(100), unique=True, index=True)

    payer_name = Column(String(255), nullable=False)
    payer_reference = Column(String(150), nullable=True, index=True)

    # "Multiple" when this invoice covers several revenue heads.
    revenue_head = Column(String(150), nullable=False, index=True)

    description = Column(Text, nullable=True)
    invoice_date = Column(Date, default=date.today)
    due_date = Column(Date, nullable=True)

    # These amounts are consolidated totals across all invoice lines.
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
        order_by="InvoiceLine.id",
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

    revenue_head = Column(String(150), nullable=False, index=True)
    description = Column(Text, nullable=True)

    current_amount = Column(Numeric(15, 2), default=0)
    arrears_amount = Column(Numeric(15, 2), default=0)
    total_amount = Column(Numeric(15, 2), default=0)

    created_at = Column(DateTime, default=datetime.utcnow)

    invoice = relationship(
        "InvoiceRecord",
        back_populates="lines",
    )
