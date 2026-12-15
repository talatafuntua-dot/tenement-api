
from sqlalchemy import (
    Column,
    Integer,
    String,
    Text,
    Date,
    DateTime,
    ForeignKey,
    Numeric,
    CheckConstraint,
    func,
)
from sqlalchemy.orm import relationship

from app.database import Base


class RevenueRate(Base):
    __tablename__ = "revenue_rates"

    __table_args__ = (
        CheckConstraint(
            "statutory_rate >= 0",
            name="ck_revenue_rates_statutory_nonnegative",
        ),
        CheckConstraint(
            "approved_rate >= 0",
            name="ck_revenue_rates_approved_nonnegative",
        ),
        CheckConstraint(
            "expiry_date IS NULL OR expiry_date >= effective_date",
            name="ck_revenue_rates_valid_dates",
        ),
    )

    # Primary identity
    id = Column(Integer, primary_key=True, index=True)

    # Revenue head receiving this rate
    revenue_head_id = Column(
        Integer,
        ForeignKey("revenue_heads.id", ondelete="RESTRICT"),
        nullable=False,
        index=True,
    )

    revenue_head = relationship("RevenueHead")

    # Rate amounts
    statutory_rate = Column(
        Numeric(18, 2),
        nullable=False,
    )

    approved_rate = Column(
        Numeric(18, 2),
        nullable=False,
    )

    currency_code = Column(
        String(3),
        nullable=False,
        default="NGN",
    )

    # What the rate is charged against
    rate_basis = Column(
        String(150),
        nullable=False,
    )

    # Rate validity period
    effective_date = Column(
        Date,
        nullable=False,
        index=True,
    )

    expiry_date = Column(
        Date,
        nullable=True,
        index=True,
    )

    # Supporting legislation or approval instrument
    legal_instrument = Column(Text, nullable=True)

    instrument_reference = Column(
        String(150),
        nullable=True,
    )

    # Approval workflow
    approval_status = Column(
        String(30),
        nullable=False,
        default="Pending",
        index=True,
    )

    approved_by = Column(
        String(150),
        nullable=True,
    )

    approval_date = Column(
        Date,
        nullable=True,
    )

    remarks = Column(Text, nullable=True)

    # Audit timestamps
    created_at = Column(
        DateTime(timezone=True),
        server_default=func.now(),
        nullable=False,
    )

    updated_at = Column(
        DateTime(timezone=True),
        server_default=func.now(),
        onupdate=func.now(),
        nullable=False,
    )

    def __repr__(self):
        return (
            f"<RevenueRate("
            f"id={self.id}, "
            f"revenue_head_id={self.revenue_head_id}, "
            f"approved_rate={self.approved_rate}, "
            f"status='{self.approval_status}')>"
        )
