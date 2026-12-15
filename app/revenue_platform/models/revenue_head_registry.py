
from sqlalchemy import (
    Column,
    Integer,
    String,
    Text,
    Boolean,
    DateTime,
    ForeignKey,
    func,
)
from sqlalchemy.orm import relationship

from app.database import Base


class RevenueHead(Base):
    __tablename__ = "revenue_heads"

    # Primary identity
    id = Column(Integer, primary_key=True, index=True)

    # Official identification
    revenue_head_name = Column(String(200), nullable=False, index=True)
    revenue_head_code = Column(String(50), nullable=False, unique=True, index=True)

    # Classification
    category = Column(String(60), nullable=False, index=True)
    ipsas_economic_code = Column(String(50), nullable=True, index=True)

    # Responsible authority
    authority_id = Column(
        Integer,
        ForeignKey("revenue_authorities.id", ondelete="RESTRICT"),
        nullable=False,
        index=True,
    )

    authority = relationship("RevenueAuthority")

    responsible_department = Column(String(150), nullable=True)

    # Legal and collection details
    legal_basis = Column(Text, nullable=True)

    collection_unit = Column(String(100), nullable=False)
    collection_frequency = Column(String(50), nullable=False)

    # Operational status
    is_active = Column(Boolean, nullable=False, default=True, index=True)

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
            f"<RevenueHead("
            f"id={self.id}, "
            f"code='{self.revenue_head_code}', "
            f"name='{self.revenue_head_name}')>"
        )
