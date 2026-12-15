
from sqlalchemy import (
    Column,
    Integer,
    String,
    Boolean,
    DateTime,
    Text,
    func,
)

from app.database import Base


class Payer(Base):
    __tablename__ = "revenue_payers"

    id = Column(Integer, primary_key=True, index=True)

    # Unique payer identification
    payer_code = Column(String(50), unique=True, nullable=False, index=True)

    # Payer classification
    payer_type = Column(String(30), nullable=False, index=True)

    # Individual, business or organisation name
    payer_name = Column(String(200), nullable=False, index=True)

    # Optional tax identification
    tax_identification_number = Column(String(50), nullable=True, index=True)

    # Contact information
    phone_number = Column(String(30), nullable=True)
    email = Column(String(150), nullable=True)
    address = Column(Text, nullable=True)

    # Location
    state = Column(String(100), nullable=True)
    local_government = Column(String(100), nullable=True)

    # Record status
    is_active = Column(Boolean, default=True, nullable=False)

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
