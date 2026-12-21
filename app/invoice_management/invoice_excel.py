
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
import re

from fastapi import APIRouter, File, HTTPException, UploadFile
from openpyxl import load_workbook


router = APIRouter(
    prefix="/invoice-management/excel",
    tags=["Invoice Management - Excel Import"],
)


COLUMN_ALIASES = {
    "payer_name": [
        "payer name",
        "name",
        "customer name",
        "taxpayer name",
    ],
    "payer_reference": [
        "payer reference",
        "reference",
        "payer id",
        "customer id",
        "account number",
    ],
    "description": [
        "description",
        "invoice description",
        "particulars",
        "details",
    ],
    "invoice_date": [
        "invoice date",
        "date",
    ],
    "due_date": [
        "due date",
        "payment due date",
    ],
    "current_amount": [
        "current amount",
        "current charge",
        "amount",
        "invoice amount",
    ],
    "arrears_amount": [
        "arrears",
        "arrears amount",
        "outstanding amount",
        "previous balance",
    ],
    "total_amount": [
        "total amount",
        "grand total",
        "total due",
    ],
}


def normalize_header(value):
    if value is None:
        return ""

    return re.sub(
        r"\s+",
        " ",
        str(value).strip().lower().replace("_", " ").replace("-", " "),
    )


def parse_amount(value, field_name, row_number):
    if value is None or str(value).strip() == "":
        return Decimal("0.00")

    try:
        if isinstance(value, str):
            value = value.replace(",", "").replace("₦", "").strip()

        amount = Decimal(str(value))

        if not amount.is_finite() or amount < 0:
            raise ValueError

        return amount.quantize(Decimal("0.01"))

    except (InvalidOperation, ValueError):
        raise ValueError(
            f"Row {row_number}: Invalid {field_name}."
        )


def parse_date(value, field_name, row_number):
    if value is None or str(value).strip() == "":
        return None

    if isinstance(value, datetime):
        return value.date().isoformat()

    if isinstance(value, date):
        return value.isoformat()

    if isinstance(value, str):
        for date_format in (
            "%Y-%m-%d",
            "%d/%m/%Y",
            "%d-%m-%Y",
            "%m/%d/%Y",
        ):
            try:
                return datetime.strptime(
                    value.strip(),
                    date_format,
                ).date().isoformat()
            except ValueError:
                continue

    raise ValueError(
        f"Row {row_number}: Invalid {field_name}."
    )


def build_column_map(headers):
    normalized_headers = {
        normalize_header(value): index
        for index, value in enumerate(headers)
        if value is not None
    }

    column_map = {}

    for field_name, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if alias in normalized_headers:
                column_map[field_name] = normalized_headers[alias]
                break

    if "payer_name" not in column_map:
        raise ValueError(
            "Excel must contain a Payer Name column."
        )

    if "current_amount" not in column_map:
        raise ValueError(
            "Excel must contain a Current Amount or Amount column."
        )

    return column_map


def get_cell(row, column_map, field_name):
    index = column_map.get(field_name)

    if index is None or index >= len(row):
        return None

    return row[index]


def parse_invoice_rows(worksheet):
    rows = list(worksheet.iter_rows(values_only=True))

    if not rows:
        raise ValueError("The Excel worksheet is empty.")

    column_map = build_column_map(rows[0])

    invoices = []
    errors = []

    for row_number, row in enumerate(rows[1:], start=2):
        if not row or all(
            value is None or str(value).strip() == ""
            for value in row
        ):
            continue

        try:
            payer_name = get_cell(
                row, column_map, "payer_name"
            )

            if not payer_name or not str(payer_name).strip():
                raise ValueError(
                    f"Row {row_number}: Payer Name is required."
                )

            current_amount = parse_amount(
                get_cell(row, column_map, "current_amount"),
                "Current Amount",
                row_number,
            )

            arrears_amount = parse_amount(
                get_cell(row, column_map, "arrears_amount"),
                "Arrears Amount",
                row_number,
            )

            supplied_total = get_cell(
                row, column_map, "total_amount"
            )

            if supplied_total is None or str(supplied_total).strip() == "":
                total_amount = current_amount + arrears_amount
            else:
                total_amount = parse_amount(
                    supplied_total,
                    "Total Amount",
                    row_number,
                )

            invoice = {
                "excel_row": row_number,
                "payer_name": str(payer_name).strip(),
                "payer_reference": get_cell(
                    row, column_map, "payer_reference"
                ),
                "description": get_cell(
                    row, column_map, "description"
                ),
                "invoice_date": parse_date(
                    get_cell(row, column_map, "invoice_date"),
                    "Invoice Date",
                    row_number,
                ),
                "due_date": parse_date(
                    get_cell(row, column_map, "due_date"),
                    "Due Date",
                    row_number,
                ),
                "current_amount": float(current_amount),
                "arrears_amount": float(arrears_amount),
                "total_amount": float(total_amount),
            }

            if invoice["payer_reference"] is not None:
                invoice["payer_reference"] = str(
                    invoice["payer_reference"]
                ).strip()

            if invoice["description"] is not None:
                invoice["description"] = str(
                    invoice["description"]
                ).strip()

            invoices.append(invoice)

        except ValueError as exc:
            errors.append(str(exc))

    if not invoices and not errors:
        raise ValueError(
            "No invoice records were found in the worksheet."
        )

    return invoices, errors


@router.post("/preview")
async def preview_invoice_excel(
    file: UploadFile = File(...),
):
    filename = file.filename or ""

    if not filename.lower().endswith(".xlsx"):
        raise HTTPException(
            status_code=400,
            detail="Please upload an Excel .xlsx file.",
        )

    content = await file.read()

    if not content:
        raise HTTPException(
            status_code=400,
            detail="The uploaded Excel file is empty.",
        )

    try:
        workbook = load_workbook(
            BytesIO(content),
            read_only=True,
            data_only=True,
        )

        worksheet = workbook.active

        invoices, errors = parse_invoice_rows(worksheet)

        workbook.close()

        total_amount = sum(
            Decimal(str(invoice["total_amount"]))
            for invoice in invoices
        )

        return {
            "filename": filename,
            "worksheet": worksheet.title,
            "total_rows_processed": len(invoices) + len(errors),
            "valid_invoices": len(invoices),
            "invalid_rows": len(errors),
            "total_invoice_amount": float(total_amount),
            "invoices": invoices,
            "errors": errors,
            "ready_for_generation": (
                len(invoices) > 0 and len(errors) == 0
            ),
        }

    except ValueError as exc:
        raise HTTPException(
            status_code=400,
            detail=str(exc),
        )

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Unable to read Excel file: {str(exc)}",
        )

    finally:
        await file.close()
