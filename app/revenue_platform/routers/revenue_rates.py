
from datetime import date
from fastapi import APIRouter, Depends, HTTPException, Query
from sqlalchemy.orm import Session
from sqlalchemy.exc import IntegrityError

from app.database import get_db
from app.revenue_platform.models import RevenueRate, RevenueHead
from app.revenue_platform.schemas.revenue_rate import (
    RevenueRateCreate,
    RevenueRateUpdate,
    RevenueRateApproval,
    RevenueRateResponse,
)


router = APIRouter(
    prefix="/revenue-rates",
    tags=["Revenue Rates"],
)


def get_rate_or_404(db: Session, rate_id: int):
    rate = db.query(RevenueRate).filter(
        RevenueRate.id == rate_id
    ).first()

    if not rate:
        raise HTTPException(
            status_code=404,
            detail="Revenue rate not found.",
        )

    return rate


def validate_revenue_head(db: Session, revenue_head_id: int):
    head = db.query(RevenueHead).filter(
        RevenueHead.id == revenue_head_id
    ).first()

    if not head:
        raise HTTPException(
            status_code=404,
            detail="Revenue head not found.",
        )

    if not head.is_active:
        raise HTTPException(
            status_code=400,
            detail="Cannot create a rate for an inactive revenue head.",
        )

    return head


def validate_rate_dates(effective_date, expiry_date):
    if expiry_date is not None and expiry_date < effective_date:
        raise HTTPException(
            status_code=400,
            detail="Expiry date cannot be earlier than effective date.",
        )


def check_overlapping_approved_rates(
    db: Session,
    revenue_head_id: int,
    effective_date: date,
    expiry_date: date | None,
    exclude_rate_id: int | None = None,
):
    existing_rates = db.query(RevenueRate).filter(
        RevenueRate.revenue_head_id == revenue_head_id,
        RevenueRate.approval_status == "Approved",
    ).all()

    for existing in existing_rates:
        if exclude_rate_id is not None and existing.id == exclude_rate_id:
            continue

        existing_end = existing.expiry_date or date.max
        new_end = expiry_date or date.max

        overlaps = (
            effective_date <= existing_end
            and existing.effective_date <= new_end
        )

        if overlaps:
            raise HTTPException(
                status_code=409,
                detail=(
                    "This rate overlaps an existing approved rate "
                    f"(rate ID {existing.id}). "
                    "Close or correct the existing rate period first."
                ),
            )


@router.post(
    "",
    response_model=RevenueRateResponse,
    status_code=201,
)
def create_revenue_rate(
    rate_data: RevenueRateCreate,
    db: Session = Depends(get_db),
):
    validate_revenue_head(db, rate_data.revenue_head_id)

    validate_rate_dates(
        rate_data.effective_date,
        rate_data.expiry_date,
    )

    new_rate = RevenueRate(
        **rate_data.model_dump(),
        approval_status="Pending",
    )

    db.add(new_rate)

    try:
        db.commit()
        db.refresh(new_rate)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="The revenue rate could not be saved because of a database constraint.",
        )

    return new_rate


@router.get(
    "",
    response_model=list[RevenueRateResponse],
)
def list_revenue_rates(
    skip: int = Query(0, ge=0),
    limit: int = Query(100, ge=1, le=500),
    revenue_head_id: int | None = None,
    approval_status: str | None = None,
    db: Session = Depends(get_db),
):
    query = db.query(RevenueRate)

    if revenue_head_id is not None:
        query = query.filter(
            RevenueRate.revenue_head_id == revenue_head_id
        )

    if approval_status is not None:
        if approval_status not in ("Pending", "Approved", "Rejected"):
            raise HTTPException(
                status_code=400,
                detail="Invalid approval status.",
            )

        query = query.filter(
            RevenueRate.approval_status == approval_status
        )

    return (
        query.order_by(RevenueRate.effective_date.desc())
        .offset(skip)
        .limit(limit)
        .all()
    )


@router.get(
    "/{rate_id}",
    response_model=RevenueRateResponse,
)
def get_revenue_rate(
    rate_id: int,
    db: Session = Depends(get_db),
):
    return get_rate_or_404(db, rate_id)


@router.patch(
    "/{rate_id}",
    response_model=RevenueRateResponse,
)
def update_revenue_rate(
    rate_id: int,
    updates: RevenueRateUpdate,
    db: Session = Depends(get_db),
):
    rate = get_rate_or_404(db, rate_id)

    if rate.approval_status == "Approved":
        raise HTTPException(
            status_code=409,
            detail=(
                "Approved rates cannot be edited. "
                "Create a new rate record to preserve the audit history."
            ),
        )

    update_data = updates.model_dump(exclude_unset=True)

    new_effective_date = update_data.get(
        "effective_date",
        rate.effective_date,
    )

    new_expiry_date = update_data.get(
        "expiry_date",
        rate.expiry_date,
    )

    validate_rate_dates(
        new_effective_date,
        new_expiry_date,
    )

    for field, value in update_data.items():
        setattr(rate, field, value)

    try:
        db.commit()
        db.refresh(rate)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="The revenue rate update violates a database constraint.",
        )

    return rate


@router.post(
    "/{rate_id}/approval",
    response_model=RevenueRateResponse,
)
def approve_or_reject_revenue_rate(
    rate_id: int,
    decision: RevenueRateApproval,
    db: Session = Depends(get_db),
):
    rate = get_rate_or_404(db, rate_id)

    if rate.approval_status != "Pending":
        raise HTTPException(
            status_code=409,
            detail="Only pending rates can be approved or rejected.",
        )

    if decision.approval_status == "Approved":
        validate_revenue_head(db, rate.revenue_head_id)

        check_overlapping_approved_rates(
            db=db,
            revenue_head_id=rate.revenue_head_id,
            effective_date=rate.effective_date,
            expiry_date=rate.expiry_date,
            exclude_rate_id=rate.id,
        )

    rate.approval_status = decision.approval_status
    rate.approved_by = decision.approved_by
    rate.approval_date = decision.approval_date

    if decision.remarks is not None:
        rate.remarks = decision.remarks

    try:
        db.commit()
        db.refresh(rate)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="The approval decision could not be saved.",
        )

    return rate
