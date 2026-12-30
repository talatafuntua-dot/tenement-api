
from sqlalchemy import text

from app.database import engine, Base
from app import models
from app import document_models

from app.revenue_platform.models import (
    RevenueAuthority,
    RevenueHead,
    RevenueRate,
)

import app.invoice_management.models

print("Creating missing database tables...")

Base.metadata.create_all(bind=engine)

print("Checking invoice batch timing columns...")

timing_columns = {
    "started_at": "TIMESTAMP NULL",
    "completed_at": "TIMESTAMP NULL",
    "total_duration_seconds": "FLOAT NULL",
    "template_retrieval_seconds": "FLOAT NULL",
    "pdf_generation_seconds": "FLOAT NULL",
    "finalization_seconds": "FLOAT NULL",
}

with engine.begin() as connection:
    existing_columns = {
        row[0]
        for row in connection.execute(
            text("""
                SELECT column_name
                FROM information_schema.columns
                WHERE table_schema = current_schema()
                  AND table_name = 'invoice_batches'
            """)
        )
    }

    if not existing_columns:
        raise RuntimeError(
            "invoice_batches table was not found. "
            "Timing migration cancelled."
        )

    for column_name, column_type in timing_columns.items():
        if column_name not in existing_columns:
            connection.execute(
                text(
                    f'ALTER TABLE invoice_batches '
                    f'ADD COLUMN "{column_name}" {column_type}'
                )
            )
            print(f"Added column: {column_name}")
        else:
            print(f"Already exists: {column_name}")

print("Database tables and invoice timing columns are ready.")
