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
    JSON,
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
    revenue_head = Column(String(150), nullable=False, index=True)
    total_invoices = Column(Integer, default=0)
    successful_invoices = Column(Integer, default=0)
    failed_invoices = Column(Integer, default=0)
    merged_pdf_path = Column(String(500), nullable=True)
    zip_path = Column(String(500), nullable=True)
    status = Column(String(50), default="Pending")
    created_at = Column(DateTime, default=datetime.utcnow)


class InvoiceRecord(Base):
    __tablename__ = "invoice_records"

    id = Column(Integer, primary_key=True, index=True)
    batch_id = Column(Integer, ForeignKey("invoice_batches.id"), nullable=False)

    invoice_number = Column(String(100), unique=True, index=True)
    payer_name = Column(String(255), nullable=False)
    payer_reference = Column(String(150), nullable=True)
    revenue_head = Column(String(150), nullable=False, index=True)

    description = Column(Text, nullable=True)
    invoice_date = Column(Date, default=date.today)
    due_date = Column(Date, nullable=True)

    current_amount = Column(Numeric(15, 2), default=0)
    arrears_amount = Column(Numeric(15, 2), default=0)
    total_amount = Column(Numeric(15, 2), default=0)

    pdf_path = Column(String(500), nullable=True)
    status = Column(String(50), default="Generated")
    created_at = Column(DateTime, default=datetime.utcnow)

    batch = relationship("InvoiceBatch")
