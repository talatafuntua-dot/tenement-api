
from datetime import datetime
from typing import Optional

from pydantic import BaseModel, ConfigDict, Field


class RevenueHeadBase(BaseModel):
    revenue_head_name: str = Field(
        ...,
        min_length=2,
        max_length=200,
    )

    revenue_head_code: str = Field(
        ...,
        min_length=2,
        max_length=50,
    )

    category: str = Field(
        ...,
        min_length=2,
        max_length=60,
    )

    ipsas_economic_code: Optional[str] = Field(
        default=None,
        max_length=50,
    )

    authority_id: int = Field(
        ...,
        gt=0,
    )

    responsible_department: Optional[str] = Field(
        default=None,
        max_length=150,
    )

    legal_basis: Optional[str] = None

    collection_unit: str = Field(
        ...,
        min_length=2,
        max_length=100,
    )

    collection_frequency: str = Field(
        ...,
        min_length=2,
        max_length=50,
    )


class RevenueHeadCreate(RevenueHeadBase):
    pass


class RevenueHeadUpdate(BaseModel):
    revenue_head_name: Optional[str] = Field(
        default=None,
        min_length=2,
        max_length=200,
    )

    revenue_head_code: Optional[str] = Field(
        default=None,
        min_length=2,
        max_length=50,
    )

    category: Optional[str] = Field(
        default=None,
        min_length=2,
        max_length=60,
    )

    ipsas_economic_code: Optional[str] = Field(
        default=None,
        max_length=50,
    )

    authority_id: Optional[int] = Field(
        default=None,
        gt=0,
    )

    responsible_department: Optional[str] = Field(
        default=None,
        max_length=150,
    )

    legal_basis: Optional[str] = None

    collection_unit: Optional[str] = Field(
        default=None,
        min_length=2,
        max_length=100,
    )

    collection_frequency: Optional[str] = Field(
        default=None,
        min_length=2,
        max_length=50,
    )

    is_active: Optional[bool] = None


class RevenueHeadResponse(RevenueHeadBase):
    model_config = ConfigDict(from_attributes=True)

    id: int
    is_active: bool
    created_at: datetime
    updated_at: datetime
