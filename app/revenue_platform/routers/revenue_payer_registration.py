
from fastapi import APIRouter, Depends, HTTPException, Query
from sqlalchemy.orm import Session
from sqlalchemy.exc import IntegrityError

from app.database import get_db
from app.revenue_platform.models import Payer
from app.revenue_platform.schemas.revenue_payer_registration import (
    RevenuePayerCreate,
    RevenuePayerUpdate,
    RevenuePayerResponse,
)


router = APIRouter(
    prefix="/payers",
    tags=["Revenue Payer Registry"],
)


@router.post(
    "",
    response_model=RevenuePayerResponse,
    status_code=201,
)
def register_payer(
    payer_data: RevenuePayerCreate,
    db: Session = Depends(get_db),
):
    existing_payer = db.query(Payer).filter(
        Payer.payer_code == payer_data.payer_code
    ).first()

    if existing_payer:
        raise HTTPException(
            status_code=409,
            detail="Payer code already exists.",
        )

    if payer_data.tax_identification_number:
        existing_tin = db.query(Payer).filter(
            Payer.tax_identification_number
            == payer_data.tax_identification_number
        ).first()

        if existing_tin:
            raise HTTPException(
                status_code=409,
                detail="Tax identification number is already registered.",
            )

    payer = Payer(**payer_data.model_dump())

    try:
        db.add(payer)
        db.commit()
        db.refresh(payer)
        return payer

    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="A duplicate payer record was detected.",
        )


@router.get(
    "",
    response_model=list[RevenuePayerResponse],
)
def list_payers(
    payer_type: str | None = Query(default=None),
    search: str | None = Query(default=None),
    is_active: bool | None = Query(default=None),
    db: Session = Depends(get_db),
):
    query = db.query(Payer)

    if payer_type:
        query = query.filter(Payer.payer_type == payer_type)

    if is_active is not None:
        query = query.filter(Payer.is_active == is_active)

    if search:
        term = f"%{search.strip()}%"
        query = query.filter(
            (Payer.payer_name.ilike(term))
            | (Payer.payer_code.ilike(term))
            | (Payer.tax_identification_number.ilike(term))
            | (Payer.phone_number.ilike(term))
        )

    return query.order_by(Payer.id.desc()).all()


@router.get(
    "/{payer_id}",
    response_model=RevenuePayerResponse,
)
def get_payer(
    payer_id: int,
    db: Session = Depends(get_db),
):
    payer = db.query(Payer).filter(
        Payer.id == payer_id
    ).first()

    if not payer:
        raise HTTPException(
            status_code=404,
            detail="Payer not found.",
        )

    return payer


@router.patch(
    "/{payer_id}",
    response_model=RevenuePayerResponse,
)
def update_payer(
    payer_id: int,
    payer_data: RevenuePayerUpdate,
    db: Session = Depends(get_db),
):
    payer = db.query(Payer).filter(
        Payer.id == payer_id
    ).first()

    if not payer:
        raise HTTPException(
            status_code=404,
            detail="Payer not found.",
        )

    update_data = payer_data.model_dump(exclude_unset=True)

    new_tin = update_data.get("tax_identification_number")

    if new_tin:
        existing_tin = db.query(Payer).filter(
            Payer.tax_identification_number == new_tin,
            Payer.id != payer_id,
        ).first()

        if existing_tin:
            raise HTTPException(
                status_code=409,
                detail="Tax identification number is already registered.",
            )

    for field, value in update_data.items():
        setattr(payer, field, value)

    try:
        db.commit()
        db.refresh(payer)
        return payer

    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="A duplicate payer record was detected.",
        )


@router.post(
    "/{payer_id}/deactivate",
    response_model=RevenuePayerResponse,
)
def deactivate_payer(
    payer_id: int,
    db: Session = Depends(get_db),
):
    payer = db.query(Payer).filter(
        Payer.id == payer_id
    ).first()

    if not payer:
        raise HTTPException(
            status_code=404,
            detail="Payer not found.",
        )

    payer.is_active = False

    db.commit()
    db.refresh(payer)

    return payer


@router.post(
    "/{payer_id}/activate",
    response_model=RevenuePayerResponse,
)
def activate_payer(
    payer_id: int,
    db: Session = Depends(get_db),
):
    payer = db.query(Payer).filter(
        Payer.id == payer_id
    ).first()

    if not payer:
        raise HTTPException(
            status_code=404,
            detail="Payer not found.",
        )

    payer.is_active = True

    db.commit()
    db.refresh(payer)

    return payer
