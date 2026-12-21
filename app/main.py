from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from app.routers.properties import router as properties_router
from app.routers import pdf
from app.routers.reports import router as reports_router
from app.routers.data import router as data_router
from app.routers import templates
from app.routers import importer
from app.routers import records
from app.routers import bulk_generator
from app.routers import master_journal
from app.routers import google_drive
from app.routers import storage_retriever
from app.routers import document_management
from app.revenue_platform.routers import (
    authorities,
    revenue_heads,
    revenue_rates,
)
from app.revenue_platform.routers import revenue_payer_registration

from app.invoice_management.invoice_templates import router as invoice_templates_router
from app.invoice_management.invoice_excel import router as invoice_excel_router
from app.invoice_management.invoice_batches import router as invoice_batches_router




app = FastAPI(
    title="Tenement Rate Management API",
    version="1.0.0"
)

# Allow requests from your WordPress site
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],   # Change this later to your WordPress domain
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(properties_router)
app.include_router(pdf.router)
app.include_router(reports_router)
app.include_router(data_router)
app.include_router(templates.router)
app.include_router(importer.router)
app.include_router(records.router)
app.include_router(bulk_generator.router)
app.include_router(master_journal.router)
app.include_router(google_drive.router)
app.include_router(storage_retriever.router)
app.include_router(document_management.router)
app.include_router(authorities.router)
app.include_router(revenue_heads.router)
app.include_router(revenue_rates.router)
app.include_router(revenue_payer_registration.router)

app.include_router(invoice_templates_router)
app.include_router(invoice_excel_router)
app.include_router(invoice_batches_router)




@app.get("/")
def home():
    return {
        "message": "Welcome to the Tenement Rate Management API"
    }
