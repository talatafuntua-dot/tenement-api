
from fastapi import APIRouter, Depends, HTTPException, Query
from sqlalchemy.orm import Session
from sqlalchemy.exc import IntegrityError

from app.database import get_db
from app.revenue_platform.models import RevenueAuthority
from app.revenue_platform.schemas.authority import (
    RevenueAuthorityCreate,
    RevenueAuthorityUpdate,
    RevenueAuthorityResponse,
)


router = APIRouter(
    prefix="/authorities",
    tags=["Revenue Authorities"],
)


def validate_parent(
    db: Session,
    parent_id: int | None,
    current_id: int | None = None,
):
    if parent_id is None:
        return

    if current_id is not None and parent_id == current_id:
        raise HTTPException(
            status_code=400,
            detail="An authority cannot be its own parent.",
        )

    parent = db.query(RevenueAuthority).filter(
        RevenueAuthority.id == parent_id
    ).first()

    if not parent:
        raise HTTPException(
            status_code=404,
            detail="Parent authority not found.",
        )

    # Prevent circular authority relationships.
    visited = set()
    current = parent

    while current is not None:
        if current.id in visited:
            raise HTTPException(
                status_code=400,
                detail="Existing circular authority hierarchy detected.",
            )

        visited.add(current.id)

        if current_id is not None and current.id == current_id:
            raise HTTPException(
                status_code=400,
                detail="This parent would create a circular hierarchy.",
            )

        current = current.parent_authority


@router.post(
    "",
    response_model=RevenueAuthorityResponse,
    status_code=201,
)
def create_authority(
    authority: RevenueAuthorityCreate,
    db: Session = Depends(get_db),
):
    validate_parent(db, authority.parent_authority_id)

    new_authority = RevenueAuthority(**authority.model_dump())

    db.add(new_authority)

    try:
        db.commit()
        db.refresh(new_authority)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="Authority code already exists or violates a database constraint.",
        )

    return new_authority


@router.get(
    "",
    response_model=list[RevenueAuthorityResponse],
)
def list_authorities(
    skip: int = Query(0, ge=0),
    limit: int = Query(100, ge=1, le=500),
    authority_type: str | None = None,
    state: str | None = None,
    local_government: str | None = None,
    is_active: bool | None = None,
    db: Session = Depends(get_db),
):
    query = db.query(RevenueAuthority)

    if authority_type:
        query = query.filter(
            RevenueAuthority.authority_type == authority_type
        )

    if state:
        query = query.filter(
            RevenueAuthority.state == state
        )

    if local_government:
        query = query.filter(
            RevenueAuthority.local_government == local_government
        )

    if is_active is not None:
        query = query.filter(
            RevenueAuthority.is_active == is_active
        )

    return (
        query.order_by(RevenueAuthority.authority_name)
        .offset(skip)
        .limit(limit)
        .all()
    )


@router.get(
    "/{authority_id}",
    response_model=RevenueAuthorityResponse,
)
def get_authority(
    authority_id: int,
    db: Session = Depends(get_db),
):
    authority = db.query(RevenueAuthority).filter(
        RevenueAuthority.id == authority_id
    ).first()

    if not authority:
        raise HTTPException(
            status_code=404,
            detail="Revenue authority not found.",
        )

    return authority


@router.patch(
    "/{authority_id}",
    response_model=RevenueAuthorityResponse,
)
def update_authority(
    authority_id: int,
    updates: RevenueAuthorityUpdate,
    db: Session = Depends(get_db),
):
    authority = db.query(RevenueAuthority).filter(
        RevenueAuthority.id == authority_id
    ).first()

    if not authority:
        raise HTTPException(
            status_code=404,
            detail="Revenue authority not found.",
        )

    update_data = updates.model_dump(exclude_unset=True)

    if "parent_authority_id" in update_data:
        validate_parent(
            db,
            update_data["parent_authority_id"],
            current_id=authority_id,
        )

    for field, value in update_data.items():
        setattr(authority, field, value)

    try:
        db.commit()
        db.refresh(authority)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail="Authority code already exists or violates a database constraint.",
        )

    return authority
