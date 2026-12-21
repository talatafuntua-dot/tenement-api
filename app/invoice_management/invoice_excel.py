
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
import re

from fastapi import APIRouter, File, HTTPException, UploadFile
from openpyxl import load_workbook


router = APIRouter(
    prefix="/invoice-management/excel",
    tags=["Invoice Management - Excel"],
)


HEADER_ALIASES = {
    "revenue_head": [
        "revenue head",
        "revenue_head",
        "revenue type",
        "revenue_type",
        "income head",
    ],
    "payer_name": [
        "payer name",
        "payer_name",
        "name",
        "customer name",
        "debtor name",
    ],
    "payer_reference": [
        "payer reference",
        "payer_reference",
        "payer ref",
        "reference",
        "payer code",
    ],
    "description": [
        "description",
        "invoice description",
        "particulars",
        "details",
    ],
    "invoice_date": [
        "invoice date",
        "invoice_date",
        "date",
    ],
    "due_date": [
        "due date",
        "due_date",
        "payment due date",
    ],
    "current_amount": [
        "current amount",
        "current_amount",
        "amount",
        "assessment amount",
    ],
    "arrears_amount": [
        "arrears amount",
        "arrears_amount",
        "arrears",
        "outstanding amount",
    ],
    "total_amount": [
        "total amount",
        "total_amount",
        "grand total",
        "total",
    ],
}


def normalize_header(value):
    value = str(value or "").strip().lower()
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return " ".join(value.split())


def parse_decimal(value, field_name, row_number):
    if value is None or str(value).strip() == "":
        return Decimal("0.00")

    try:
        cleaned = str(value).replace(",", "").replace("₦", "").strip()
        amount = Decimal(cleaned)

        if amount < 0:
            raise ValueError(
                f"Row {row_number}: {field_name} cannot be negative."
            )

        return amount.quantize(Decimal("0.01"))

    except (InvalidOperation, ValueError):
        raise ValueError(
            f"Row {row_number}: Invalid {field_name} value: {value}"
        )


def parse_date(value, field_name, row_number, required=False):
    if value is None or str(value).strip() == "":
        if required:
            raise ValueError(
                f"Row {row_number}: {field_name} is required."
            )
        return None

    if isinstance(value, datetime):
        return value.date()

    if isinstance(value, date):
        return value

    try:
        return datetime.strptime(
            str(value).strip()[:10],
            "%Y-%m-%d",
        ).date()
    except ValueError:
        raise ValueError(
            f"Row {row_number}: {field_name} must use YYYY-MM-DD format."
        )


def parse_invoice_rows(worksheet):
    """
    Parse invoice rows from an Excel worksheet.

    Every invoice must identify its own revenue head.
    The revenue head determines which active Word template
    will be selected during batch generation.
    """

    headers = {}

    for cell in worksheet[1]:
        normalized = normalize_header(cell.value)

        for field, aliases in HEADER_ALIASES.items():
            if normalized in {
                normalize_header(alias) for alias in aliases
            }:
                headers[field] = cell.column
                break

    required_fields = [
        "revenue_head",
        "payer_name",
        "current_amount",
    ]

    missing = [
        field for field in required_fields
        if field not in headers
    ]

    if missing:
        readable = ", ".join(
            field.replace("_", " ").title()
            for field in missing
        )

        return [], [
            f"Missing required Excel column(s): {readable}."
        ]

    invoices = []
    errors = []

    for row_number in range(2, worksheet.max_row + 1):
        values = {
            field: worksheet.cell(
                row=row_number,
                column=column,
            ).value
            for field, column in headers.items()
        }

        # Ignore completely blank rows.
        if not any(
            value is not None and str(value).strip()
            for value in values.values()
        ):
            continue

        try:
            revenue_head = str(
                values.get("revenue_head") or ""
            ).strip()

            payer_name = str(
                values.get("payer_name") or ""
            ).strip()

            if not revenue_head:
                raise ValueError(
                    f"Row {row_number}: Revenue Head is required."
                )

            if not payer_name:
                raise ValueError(
                    f"Row {row_number}: Payer Name is required."
                )

            current_amount = parse_decimal(
                values.get("current_amount"),
                "Current Amount",
                row_number,
            )

            arrears_amount = parse_decimal(
                values.get("arrears_amount"),
                "Arrears Amount",
                row_number,
            )

            supplied_total = values.get("total_amount")

            if supplied_total is None or str(
                supplied_total
            ).strip() == "":
                total_amount = (
                    current_amount + arrears_amount
                ).quantize(Decimal("0.01"))
            else:
                total_amount = parse_decimal(
                    supplied_total,
                    "Total Amount",
                    row_number,
                )

            invoice = {
                "excel_row": row_number,
                "revenue_head": revenue_head,
                "payer_name": payer_name,
                "payer_reference": str(
                    values.get("payer_reference") or ""
                ).strip() or None,
                "description": str(
                    values.get("description") or ""
                ).strip() or None,
                "invoice_date": parse_date(
                    values.get("invoice_date"),
                    "Invoice Date",
                    row_number,
                    required=False,
                ) or date.today(),
                "due_date": parse_date(
                    values.get("due_date"),
                    "Due Date",
                    row_number,
                    required=False,
                ),
                "current_amount": current_amount,
                "arrears_amount": arrears_amount,
                "total_amount": total_amount,
            }

            invoices.append(invoice)

        except ValueError as exc:
            errors.append(str(exc))

    return invoices, errors


@router.post("/preview")
async def preview_invoice_excel(
    excel_file: UploadFile = File(...),
):
    if not excel_file.filename or not excel_file.filename.lower().endswith(
        ".xlsx"
    ):
        raise HTTPException(
            status_code=400,
            detail="Upload an Excel workbook with the .xlsx extension.",
        )

    contents = await excel_file.read()
    await excel_file.close()

    if not contents:
        raise HTTPException(
            status_code=400,
            detail="The uploaded Excel file is empty.",
        )

    try:
        workbook = load_workbook(
            filename=BytesIO(contents),
            data_only=True,
        )

        worksheet = workbook[workbook.sheetnames[0]]

        invoices, errors = parse_invoice_rows(worksheet)

        revenue_heads = sorted({
            invoice["revenue_head"]
            for invoice in invoices
        })

        return {
            "filename": excel_file.filename,
            "total_valid_invoices": len(invoices),
            "revenue_heads_detected": revenue_heads,
            "revenue_head_count": len(revenue_heads),
            "valid_invoices": invoices,
            "errors": errors,
            "ready_for_generation": (
                len(invoices) > 0 and len(errors) == 0
            ),
        }

    except HTTPException:
        raise

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Could not read the Excel workbook: {str(exc)}",
        )
