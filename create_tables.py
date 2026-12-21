from app.database import engine, Base
from app import models
from app import document_models

from app.revenue_platform.models import (
    RevenueAuthority,
    RevenueHead,
    RevenueRate,
)

print("Creating missing database tables...")

import app.invoice_management.models

Base.metadata.create_all(bind=engine)

print("Database tables are ready.")
