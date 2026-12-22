
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
import re

import pandas as pd
from fastapi import APIRouter, File, HTTPException, UploadFile


router = APIRouter(
    prefix="/invoice-management/excel",
    tags=["Invoice Management - Excel"],
)


# --------------------------------------------------
# COLUMN ALIASES
# --------------------------------------------------

COLUMN_ALIASES = {
    "revenue_head": [
        "revenue head",
        "revenue_head",
        "revenue type",
    ],
    "payer_name": [
        "payer name",
        "payer_name",
        "customer",
        "customer name",
        "name",
    ],
    "payer_reference": [
        "payer reference",
        "payer_reference",
        "payer id",
        "customer reference",
        "customer id",
    ],
    "description": [
        "description",
        "item description",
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
        "current charge",
        "amount",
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
        "line total",
        "total",
    ],
}


# --------------------------------------------------
# NORMALISATION HELPERS
# --------------------------------------------------

def normalize_text(value):
    if pd.isna(value):
        return ""

    return re.sub(r"\s+", " ", str(value)).strip()


def normalize_reference(value):
    return normalize_text(value).casefold()


def normalize_name(value):
    return normalize_text(value).casefold()


def normalize_column_name(value):
    return normalize_text(value).casefold().replace("_", " ")


def parse_decimal(value, default=None):
    if pd.isna(value) or normalize_text(value) == "":
        if default is not None:
            return Decimal(str(default))
        raise ValueError("Amount is missing")

    if isinstance(value, str):
        value = value.replace(",", "").replace("₦", "").strip()

    try:
        amount = Decimal(str(value))
    except (InvalidOperation, ValueError):
        raise ValueError(f"Invalid amount: {value}")

    if not amount.is_finite():
        raise ValueError(f"Invalid amount: {value}")

    return amount.quantize(Decimal("0.01"))


def parse_date(value, default=None):
    if pd.isna(value) or normalize_text(value) == "":
        return default

    if isinstance(value, datetime):
        return value.date()

    if isinstance(value, date):
        return value

    try:
        return pd.to_datetime(value, dayfirst=True).date()
    except (ValueError, TypeError):
        raise ValueError(f"Invalid date: {value}")


# --------------------------------------------------
# EXCEL COLUMN MAPPING
# --------------------------------------------------

def map_excel_columns(dataframe):
    mapped = {}

    actual_columns = {
        normalize_column_name(column): column
        for column in dataframe.columns
    }

    for field, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            key = normalize_column_name(alias)

            if key in actual_columns:
                mapped[field] = actual_columns[key]
                break

    required = [
        "revenue_head",
        "payer_name",
        "current_amount",
    ]

    missing = [
        field for field in required
        if field not in mapped
    ]

    if missing:
        raise ValueError(
            "Missing required Excel columns: "
            + ", ".join(missing)
        )

    return mapped


# --------------------------------------------------
# SUMMARY ROW DETECTION
# --------------------------------------------------

def is_summary_label(value):
    label = normalize_text(value).casefold()

    return bool(
        re.fullmatch(
            r"(grand\s+)?(sub)?total",
            label
        )
    )


def is_matching_payer_summary(
    row,
    mapped,
    grouped,
    payer_name,
):
    """
    Detect a summary row for a payer when its amounts
    exactly equal the accumulated payer totals.

    This prevents the Excel total row from being treated
    as an additional revenue-head line.
    """

    if not payer_name:
        return False

    payer_reference = (
        normalize_text(row.get(mapped["payer_reference"]))
        if "payer_reference" in mapped
        else ""
    )

    if payer_reference:
        payer_key = (
            "reference",
            normalize_reference(payer_reference)
        )
    else:
        payer_key = (
            "name",
            normalize_name(payer_name)
        )

    payer = grouped.get(payer_key)

    if not payer:
        return False

    try:
        current_amount = parse_decimal(
            row.get(mapped["current_amount"])
        )

        arrears_amount = (
            parse_decimal(row.get(mapped["arrears_amount"]))
            if "arrears_amount" in mapped
            else Decimal("0.00")
        )

        total_amount = (
            parse_decimal(row.get(mapped["total_amount"]))
            if "total_amount" in mapped
            else current_amount + arrears_amount
        )

    except ValueError:
        return False

    return (
        current_amount == payer["current_amount"]
        and arrears_amount == payer["arrears_amount"]
        and total_amount == payer["total_amount"]
    )


# --------------------------------------------------
# GROUP EXCEL ROWS BY PAYER
# --------------------------------------------------

def parse_invoice_rows(worksheet):
    """
    Convert Excel rows into consolidated payer invoices.

    Every payer receives one invoice containing multiple
    revenue-head lines.

    Summary rows are excluded from invoice line processing.

    Returns:
        grouped_payers: list of consolidated payer records
        errors: list of row validation errors
    """

    dataframe = pd.DataFrame(worksheet)

    if dataframe.empty:
        return [], ["The Excel worksheet contains no data."]

    mapped = map_excel_columns(dataframe)

    grouped = {}
    errors = []

    for index, row in dataframe.iterrows():
        excel_row = index + 2

        payer_name = normalize_text(
            row.get(mapped["payer_name"])
        )

        revenue_head = normalize_text(
            row.get(mapped["revenue_head"])
        )

        description = (
            normalize_text(row.get(mapped["description"]))
            if "description" in mapped
            else ""
        )

        # Ignore completely empty rows.
        if not payer_name and not revenue_head:
            continue

        # Ignore explicitly labelled total rows.
        if any(
            is_summary_label(value)
            for value in (
                payer_name,
                revenue_head,
                description,
            )
        ):
            continue

        # Ignore a summary row whose amounts exactly
        # match the accumulated totals for that payer.
        if not revenue_head and payer_name:
            if is_matching_payer_summary(
                row,
                mapped,
                grouped,
                payer_name,
            ):
                continue

        if not payer_name:
            errors.append(
                f"Row {excel_row}: Payer Name is missing."
            )
            continue

        if not revenue_head:
            errors.append(
                f"Row {excel_row}: Revenue Head is missing."
            )
            continue

        try:
            payer_reference = (
                normalize_text(row.get(mapped["payer_reference"]))
                if "payer_reference" in mapped
                else ""
            )

            current_amount = parse_decimal(
                row.get(mapped["current_amount"])
            )

            arrears_amount = (
                parse_decimal(
                    row.get(mapped["arrears_amount"])
                )
                if "arrears_amount" in mapped
                else Decimal("0.00")
            )

            if current_amount < 0 or arrears_amount < 0:
                raise ValueError(
                    "Current Amount and Arrears Amount "
                    "cannot be negative."
                )

            if "total_amount" in mapped:
                total_amount = parse_decimal(
                    row.get(mapped["total_amount"]),
                    default=current_amount + arrears_amount,
                )
            else:
                total_amount = current_amount + arrears_amount

            invoice_date = (
                parse_date(row.get(mapped["invoice_date"]))
                if "invoice_date" in mapped
                else None
            )

            due_date = (
                parse_date(row.get(mapped["due_date"]))
                if "due_date" in mapped
                else None
            )

            if total_amount != current_amount + arrears_amount:
                raise ValueError(
                    "Total Amount must equal Current Amount "
                    "plus Arrears Amount."
                )

        except ValueError as exc:
            errors.append(
                f"Row {excel_row}: {str(exc)}"
            )
            continue

        # Use payer reference where supplied.
        # Otherwise use payer name.
        if payer_reference:
            payer_key = (
                "reference",
                normalize_reference(payer_reference)
            )
        else:
            payer_key = (
                "name",
                normalize_name(payer_name)
            )

        if payer_key not in grouped:
            grouped[payer_key] = {
                "payer_name": payer_name,
                "payer_reference": payer_reference or None,
                "invoice_date": invoice_date or date.today(),
                "due_date": due_date,
                "current_amount": Decimal("0.00"),
                "arrears_amount": Decimal("0.00"),
                "total_amount": Decimal("0.00"),
                "lines": [],
            }

        payer = grouped[payer_key]

        # Prevent one payer reference from representing
        # different payer names.
        if normalize_name(payer["payer_name"]) != normalize_name(payer_name):
            errors.append(
                f"Row {excel_row}: Payer Reference "
                f"'{payer_reference}' is already associated "
                f"with payer '{payer['payer_name']}', not "
                f"'{payer_name}'."
            )
            continue

        # Ensure dates are consistent within one invoice.
        if invoice_date and payer["invoice_date"] != invoice_date:
            errors.append(
                f"Row {excel_row}: Invoice Date differs "
                "from other rows for this payer."
            )
            continue

        if due_date and payer["due_date"] and due_date != payer["due_date"]:
            errors.append(
                f"Row {excel_row}: Due Date differs "
                "from other rows for this payer."
            )
            continue

        if due_date and not payer["due_date"]:
            payer["due_date"] = due_date

        line = {
            "line_number": len(payer["lines"]) + 1,
            "revenue_head": revenue_head,
            "description": description or None,
            "current_amount": current_amount,
            "arrears_amount": arrears_amount,
            "total_amount": total_amount,
        }

        payer["lines"].append(line)

        payer["current_amount"] += current_amount
        payer["arrears_amount"] += arrears_amount
        payer["total_amount"] += total_amount

    grouped_payers = list(grouped.values())

    for payer in grouped_payers:
        revenue_heads = list(dict.fromkeys(
            line["revenue_head"] for line in payer["lines"]
        ))

        payer["revenue_head"] = (
            revenue_heads[0]
            if len(revenue_heads) == 1
            else "Multiple"
        )

        payer["revenue_heads"] = revenue_heads
        payer["total_lines"] = len(payer["lines"])

    return grouped_payers, errors


# --------------------------------------------------
# EXCEL PREVIEW ENDPOINT
# --------------------------------------------------

@router.post("/preview")
async def preview_invoice_excel(
    file: UploadFile = File(...)
):
    filename = (file.filename or "").lower()

    if not filename.endswith((".xlsx", ".xls")):
        raise HTTPException(
            status_code=400,
            detail="Upload an Excel file (.xlsx or .xls).",
        )

    try:
        contents = await file.read()

        if not contents:
            raise ValueError("The uploaded Excel file is empty.")

        dataframe = pd.read_excel(BytesIO(contents))

        grouped_payers, errors = parse_invoice_rows(dataframe)

        total_lines = sum(
            payer["total_lines"]
            for payer in grouped_payers
        )

        revenue_heads = sorted({
            line["revenue_head"]
            for payer in grouped_payers
            for line in payer["lines"]
        })

        preview = []

        for payer in grouped_payers:
            preview.append({
                "payer_name": payer["payer_name"],
                "payer_reference": payer["payer_reference"],
                "revenue_heads": payer["revenue_heads"],
                "total_lines": payer["total_lines"],
                "current_amount": str(payer["current_amount"]),
                "arrears_amount": str(payer["arrears_amount"]),
                "total_amount": str(payer["total_amount"]),
                "lines": [
                    {
                        **line,
                        "current_amount": str(line["current_amount"]),
                        "arrears_amount": str(line["arrears_amount"]),
                        "total_amount": str(line["total_amount"]),
                    }
                    for line in payer["lines"]
                ],
            })

        return {
            "status": "success" if not errors else "validation_errors",
            "filename": file.filename,
            "total_payers": len(grouped_payers),
            "total_invoices": len(grouped_payers),
            "total_revenue_head_lines": total_lines,
            "revenue_heads_detected": revenue_heads,
            "revenue_head_count": len(revenue_heads),
            "valid": len(grouped_payers) > 0 and not errors,
            "payers": preview,
            "errors": errors,
        }

    except HTTPException:
        raise

    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Excel processing failed: {str(exc)}",
        )
