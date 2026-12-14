
from fastapi import APIRouter, Depends, HTTPException, Query
from sqlalchemy.orm import Session
from sqlalchemy.exc import IntegrityError

from app.database import get_db
from app.revenue_platform.models import RevenueHead, RevenueAuthority
from app.revenue_platform.schemas.revenue_head import (
    RevenueHeadCreate,
    RevenueHeadUpdate,
    RevenueHeadResponse,
)


router = APIRouter(
    prefix="/revenue-heads",
    tags=["Revenue Heads"],
)


def validate_authority(db: Session, authority_id: int):
    authority = db.query(RevenueAuthority).filter(
        RevenueAuthority.id == authority_id
    ).first()

    if not authority:
        raise HTTPException(
            status_code=404,
            detail="Responsible revenue authority not found.",
        )

    if not authority.is_active:
        raise HTTPException(
            status_code=400,
            detail="Cannot assign a revenue head to an inactive authority.",
        )

    return authority


@router.post(
    "",
    response_model=RevenueHeadResponse,
    status_code=201,
)
def create_revenue_head(
    revenue_head: RevenueHeadCreate,
    db: Session = Depends(get_db),
):
    validate_authority(db, revenue_head.authority_id)

    new_revenue_head = RevenueHead(**revenue_head.model_dump())

    db.add(new_revenue_head)

    try:
        db.commit()
        db.refresh(new_revenue_head)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="Revenue head code already exists or violates a database constraint.",
        )

    return new_revenue_head


@router.get(
    "",
    response_model=list[RevenueHeadResponse],
)
def list_revenue_heads(
    skip: int = Query(0, ge=0),
    limit: int = Query(100, ge=1, le=500),
    authority_id: int | None = None,
    category: str | None = None,
    is_active: bool | None = None,
    db: Session = Depends(get_db),
):
    query = db.query(RevenueHead)

    if authority_id is not None:
        query = query.filter(
            RevenueHead.authority_id == authority_id
        )

    if category:
        query = query.filter(
            RevenueHead.category == category
        )

    if is_active is not None:
        query = query.filter(
            RevenueHead.is_active == is_active
        )

    return (
        query.order_by(RevenueHead.revenue_head_name)
        .offset(skip)
        .limit(limit)
        .all()
    )


@router.get(
    "/{revenue_head_id}",
    response_model=RevenueHeadResponse,
)
def get_revenue_head(
    revenue_head_id: int,
    db: Session = Depends(get_db),
):
    revenue_head = db.query(RevenueHead).filter(
        RevenueHead.id == revenue_head_id
    ).first()

    if not revenue_head:
        raise HTTPException(
            status_code=404,
            detail="Revenue head not found.",
        )

    return revenue_head


@router.patch(
    "/{revenue_head_id}",
    response_model=RevenueHeadResponse,
)
def update_revenue_head(
    revenue_head_id: int,
    updates: RevenueHeadUpdate,
    db: Session = Depends(get_db),
):
    revenue_head = db.query(RevenueHead).filter(
        RevenueHead.id == revenue_head_id
    ).first()

    if not revenue_head:
        raise HTTPException(
            status_code=404,
            detail="Revenue head not found.",
        )

    update_data = updates.model_dump(exclude_unset=True)

    if "authority_id" in update_data:
        validate_authority(db, update_data["authority_id"])

    for field, value in update_data.items():
        setattr(revenue_head, field, value)

    try:
        db.commit()
        db.refresh(revenue_head)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="Revenue head code already exists or violates a database constraint.",
        )

    return revenue_head
