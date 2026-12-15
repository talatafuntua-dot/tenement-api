
from datetime import date, datetime
from decimal import Decimal
from typing import Optional, Literal

from pydantic import BaseModel, ConfigDict, Field, model_validator


ApprovalStatus = Literal["Pending", "Approved", "Rejected"]


class RevenueRateBase(BaseModel):
    revenue_head_id: int = Field(..., gt=0)

    statutory_rate: Decimal = Field(..., ge=0, max_digits=18, decimal_places=2)
    approved_rate: Decimal = Field(..., ge=0, max_digits=18, decimal_places=2)

    currency_code: str = Field(
        default="NGN",
        min_length=3,
        max_length=3,
    )

    rate_basis: str = Field(..., min_length=2, max_length=150)

    effective_date: date
    expiry_date: Optional[date] = None

    legal_instrument: Optional[str] = None

    instrument_reference: Optional[str] = Field(
        default=None,
        max_length=150,
    )

    remarks: Optional[str] = None

    @model_validator(mode="after")
    def validate_dates(self):
        if (
            self.expiry_date is not None
            and self.expiry_date < self.effective_date
        ):
            raise ValueError(
                "Expiry date cannot be earlier than effective date."
            )
        return self


class RevenueRateCreate(RevenueRateBase):
    pass


class RevenueRateUpdate(BaseModel):
    statutory_rate: Optional[Decimal] = Field(
        default=None,
        ge=0,
        max_digits=18,
        decimal_places=2,
    )

    approved_rate: Optional[Decimal] = Field(
        default=None,
        ge=0,
        max_digits=18,
        decimal_places=2,
    )

    currency_code: Optional[str] = Field(
        default=None,
        min_length=3,
        max_length=3,
    )

    rate_basis: Optional[str] = Field(
        default=None,
        min_length=2,
        max_length=150,
    )

    effective_date: Optional[date] = None
    expiry_date: Optional[date] = None

    legal_instrument: Optional[str] = None

    instrument_reference: Optional[str] = Field(
        default=None,
        max_length=150,
    )

    remarks: Optional[str] = None

    @model_validator(mode="after")
    def validate_dates(self):
        if (
            self.effective_date is not None
            and self.expiry_date is not None
            and self.expiry_date < self.effective_date
        ):
            raise ValueError(
                "Expiry date cannot be earlier than effective date."
            )
        return self


class RevenueRateApproval(BaseModel):
    approval_status: Literal["Approved", "Rejected"]
    approved_by: str = Field(..., min_length=2, max_length=150)
    approval_date: date
    remarks: Optional[str] = None


class RevenueRateResponse(RevenueRateBase):
    model_config = ConfigDict(from_attributes=True)

    id: int
    approval_status: ApprovalStatus
    approved_by: Optional[str] = None
    approval_date: Optional[date] = None
    created_at: datetime
    updated_at: datetime
