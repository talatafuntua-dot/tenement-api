
from datetime import datetime
from typing import Optional

from pydantic import BaseModel, ConfigDict, Field


class RevenueAuthorityBase(BaseModel):
    authority_name: str = Field(..., min_length=2, max_length=200)
    authority_code: str = Field(..., min_length=2, max_length=50)

    authority_type: str = Field(..., min_length=2, max_length=40)

    state: Optional[str] = Field(default=None, max_length=100)
    local_government: Optional[str] = Field(default=None, max_length=150)

    parent_authority_id: Optional[int] = Field(default=None, gt=0)

    legal_authority: Optional[str] = None


class RevenueAuthorityCreate(RevenueAuthorityBase):
    pass


class RevenueAuthorityUpdate(BaseModel):
    authority_name: Optional[str] = Field(default=None, min_length=2, max_length=200)
    authority_code: Optional[str] = Field(default=None, min_length=2, max_length=50)
    authority_type: Optional[str] = Field(default=None, min_length=2, max_length=40)

    state: Optional[str] = Field(default=None, max_length=100)
    local_government: Optional[str] = Field(default=None, max_length=150)

    parent_authority_id: Optional[int] = Field(default=None, gt=0)

    legal_authority: Optional[str] = None
    is_active: Optional[bool] = None


class RevenueAuthorityResponse(RevenueAuthorityBase):
    model_config = ConfigDict(from_attributes=True)

    id: int
    is_active: bool
    created_at: datetime
    updated_at: datetime
