
from datetime import datetime
from typing import Optional, Literal

from pydantic import (
    BaseModel,
    ConfigDict,
    Field,
    EmailStr,
)


# Permitted payer classifications
PayerType = Literal[
    "Individual",
    "Business",
    "Organisation",
]


class RevenuePayerBase(BaseModel):
    payer_type: PayerType

    payer_name: str = Field(
        ...,
        min_length=2,
        max_length=200,
    )

    tax_identification_number: Optional[str] = Field(
        default=None,
        max_length=50,
    )

    phone_number: Optional[str] = Field(
        default=None,
        max_length=30,
    )

    email: Optional[EmailStr] = None

    address: Optional[str] = None

    state: Optional[str] = Field(
        default=None,
        max_length=100,
    )

    local_government: Optional[str] = Field(
        default=None,
        max_length=100,
    )


class RevenuePayerCreate(RevenuePayerBase):
    payer_code: str = Field(
        ...,
        min_length=2,
        max_length=50,
    )


class RevenuePayerUpdate(BaseModel):
    payer_type: Optional[PayerType] = None

    payer_name: Optional[str] = Field(
        default=None,
        min_length=2,
        max_length=200,
    )

    tax_identification_number: Optional[str] = Field(
        default=None,
        max_length=50,
    )

    phone_number: Optional[str] = Field(
        default=None,
        max_length=30,
    )

    email: Optional[EmailStr] = None

    address: Optional[str] = None

    state: Optional[str] = Field(
        default=None,
        max_length=100,
    )

    local_government: Optional[str] = Field(
        default=None,
        max_length=100,
    )

    is_active: Optional[bool] = None


class RevenuePayerResponse(RevenuePayerBase):
    model_config = ConfigDict(from_attributes=True)

    id: int
    payer_code: str
    is_active: bool
    created_at: datetime
    updated_at: datetime
