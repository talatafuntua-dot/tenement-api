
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


class RevenueAuthority(Base):
    __tablename__ = "revenue_authorities"

    # Primary identity
    id = Column(Integer, primary_key=True, index=True)

    # Official identification
    authority_name = Column(String(200), nullable=False, index=True)
    authority_code = Column(String(50), nullable=False, unique=True, index=True)

    # Jurisdiction
    authority_type = Column(String(40), nullable=False)
    state = Column(String(100), nullable=True, index=True)
    local_government = Column(String(150), nullable=True, index=True)

    # Optional administrative parent
    parent_authority_id = Column(
        Integer,
        ForeignKey("revenue_authorities.id", ondelete="SET NULL"),
        nullable=True,
        index=True,
    )

    parent_authority = relationship(
        "RevenueAuthority",
        remote_side="RevenueAuthority.id",
        back_populates="subordinate_authorities",
    )

    subordinate_authorities = relationship(
        "RevenueAuthority",
        back_populates="parent_authority",
    )

    # Legal powers and enabling legislation
    legal_authority = Column(Text, nullable=True)

    # Registry status
    is_active = Column(Boolean, nullable=False, default=True, index=True)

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
            f"<RevenueAuthority("
            f"id={self.id}, "
            f"code='{self.authority_code}', "
            f"name='{self.authority_name}')>"
        )
