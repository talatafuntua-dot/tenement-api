
from datetime import date, datetime
from decimal import Decimal
from typing import Optional, List

from pydantic import BaseModel, ConfigDict, Field


# --------------------------------------------------
# INVOICE TEMPLATE SCHEMAS
# --------------------------------------------------

class InvoiceTemplateCreate(BaseModel):
    revenue_head: str
    template_name: str
    file_path: str
    is_active: bool = True


class InvoiceTemplateResponse(InvoiceTemplateCreate):
    id: int
    created_at: datetime

    model_config = ConfigDict(from_attributes=True)


# --------------------------------------------------
# INVOICE LINE SCHEMAS
# --------------------------------------------------

class InvoiceLineCreate(BaseModel):
    line_number: int = Field(ge=1)
    revenue_head: str
    description: Optional[str] = None

    current_amount: Decimal = Decimal("0.00")
    arrears_amount: Decimal = Decimal("0.00")
    total_amount: Decimal = Decimal("0.00")


class InvoiceLineResponse(InvoiceLineCreate):
    id: int

    model_config = ConfigDict(from_attributes=True)


# --------------------------------------------------
# CONSOLIDATED INVOICE SCHEMAS
# --------------------------------------------------

class InvoiceRecordCreate(BaseModel):
    invoice_number: str
    payer_name: str
    payer_reference: Optional[str] = None

    revenue_head: str = "Multiple"
    description: Optional[str] = None

    invoice_date: date = Field(default_factory=date.today)
    due_date: Optional[date] = None

    current_amount: Decimal = Decimal("0.00")
    arrears_amount: Decimal = Decimal("0.00")
    total_amount: Decimal = Decimal("0.00")

    lines: List[InvoiceLineCreate] = Field(default_factory=list)


class InvoiceRecordResponse(InvoiceRecordCreate):
    id: int
    batch_id: int
    pdf_path: Optional[str] = None
    status: str
    created_at: datetime

    lines: List[InvoiceLineResponse] = Field(default_factory=list)

    model_config = ConfigDict(from_attributes=True)


# --------------------------------------------------
# BATCH SCHEMAS
# --------------------------------------------------

class InvoiceBatchCreate(BaseModel):
    batch_name: str
    revenue_head: str = "Multiple"


class InvoiceBatchResponse(InvoiceBatchCreate):
    id: int
    total_invoices: int
    successful_invoices: int
    failed_invoices: int

    merged_pdf_path: Optional[str] = None
    zip_path: Optional[str] = None

    status: str
    created_at: datetime

    model_config = ConfigDict(from_attributes=True)


class InvoiceBatchDetailResponse(InvoiceBatchResponse):
    invoices: List[InvoiceRecordResponse] = Field(default_factory=list)
