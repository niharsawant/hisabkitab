"""Transform supported bank statements into HisabKitab CSV text."""

from __future__ import annotations

import csv
import importlib
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from io import BytesIO, StringIO
from pathlib import Path
from typing import Sequence


FIRST_DATA_ROW = 14
FIRST_COLUMN = 2  # B
LAST_COLUMN = 9  # I
CARD_HEADER_ROW = 16
CARD_FIRST_DATA_ROW = 18
CARD_FIRST_COLUMN = 2  # B
CARD_LAST_COLUMN = 18  # R
HEADERS = (
    "Date",
    "Amount",
    "Category",
    "Payment Mode",
    "Type",
    "Note",
    "Transaction Reference",
    "Bank",
)

SUPPORTED_BANK_FORMATS = {
    "family_account": {"ICICI": "XLS"},
    "personal_account": {"ICICI": "XLS"},
    "personal_credit_account": {"ICICI": "XLS", "HSBC": "CSV"},
}


def normalize_header(value: object) -> str:
    return " ".join(str(value or "").strip().lower().replace("\n", " ").split())


def find_column(headers: list[object], names: tuple[str, ...]) -> int:
    """Return an absolute worksheet column for one of the expected headers."""
    normalized = [normalize_header(value) for value in headers]
    for index, header in enumerate(normalized):
        if any(name in header for name in names):
            return FIRST_COLUMN + index
    raise ValueError(f"Could not find a column matching: {', '.join(names)}")


def normalize_transaction_date(value: object) -> str:
    """Return a transaction date as YYYY-MM-DD or reject an unrecognized value."""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, (int, float)):
        return (datetime(1899, 12, 30) + timedelta(days=float(value))).date().isoformat()
    text = str(value or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%m/%d/%Y", "%d/%m/%y", "%d-%b-%Y"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text).date().isoformat()
    except ValueError as exc:
        raise ValueError(f"Unrecognized transaction date: {value!r}; expected a valid date") from exc


def categorize_note(note: object, category_rules: Sequence[tuple[tuple[str, ...], str]]) -> str:
    text = str(note or "").casefold()
    for keys, category in category_rules:
        if any(key in text for key in keys):
            return category
    return "Others"


def _workbook_from_path(input_path: Path):
    try:
        calamine_workbook = importlib.import_module("python_calamine").CalamineWorkbook
    except ImportError as exc:  # pragma: no cover - exercised by command-line use
        raise RuntimeError(
            "Missing dependency: install python-calamine with 'python -m pip install python-calamine'"
        ) from exc
    return calamine_workbook.from_path(input_path)


def _workbook_from_bytes(input_path: Path):
    try:
        calamine_workbook = importlib.import_module("python_calamine").CalamineWorkbook
    except ImportError as exc:  # pragma: no cover - exercised by command-line use
        raise RuntimeError(
            "Missing dependency: install python-calamine with 'python -m pip install python-calamine'"
        ) from exc
    return calamine_workbook.from_filelike(BytesIO(input_path.read_bytes()))


def _transform_icici_account(
    input_path: Path,
    payment_mode: str,
    bank: str,
    category_rules: Sequence[tuple[tuple[str, ...], str]],
) -> list[tuple[object, ...]]:
    sheet = _workbook_from_path(input_path).get_sheet_by_index(0).to_python(skip_empty_area=False)
    headers = [
        sheet[12][column - 1] if len(sheet) > 12 and len(sheet[12]) >= column else None
        for column in range(FIRST_COLUMN, LAST_COLUMN + 1)
    ]
    date_col = find_column(headers, ("transaction date", "txn date", "date")) - 1
    withdrawal_col = find_column(headers, ("withdrawal", "debit")) - 1
    deposit_col = find_column(headers, ("deposit", "credit")) - 1
    remark_col = find_column(
        headers,
        ("transaction remark", "transaction description", "narration", "particulars", "description"),
    ) - 1

    transactions = []
    for values in sheet[FIRST_DATA_ROW - 1:]:
        row = list(values) + [None] * max(0, LAST_COLUMN - len(values))
        transaction_date = row[date_col] if len(row) > date_col else None
        withdrawal = row[withdrawal_col] if len(row) > withdrawal_col else None
        deposit = row[deposit_col] if len(row) > deposit_col else None
        remark = row[remark_col] if len(row) > remark_col else None

        if all(value is None or str(value).strip() == "" for value in (transaction_date, withdrawal, deposit, remark)):
            continue
        if withdrawal is not None and str(withdrawal).strip() != "" and float(withdrawal) == 0:
            if deposit is None or str(deposit).strip() == "":
                continue
            amount = float(deposit)
            transaction_type = "Income"
        elif withdrawal is not None and str(withdrawal).strip() != "":
            amount = -abs(float(withdrawal))
            transaction_type = "Expense"
        elif deposit is not None and str(deposit).strip() != "":
            amount = float(deposit)
            transaction_type = "Income"
        else:
            continue

        date_text = normalize_transaction_date(transaction_date)
        note = remark or ""
        record = (
            date_text,
            amount,
            categorize_note(note, category_rules),
            payment_mode,
            transaction_type,
            note,
            "",
            bank,
        )
        transactions.append((date_text, record))
    transactions.sort(key=lambda item: item[0], reverse=True)
    return [record for _, record in transactions]


def _transform_icici_credit_card(
    input_path: Path,
    bank: str,
    category_rules: Sequence[tuple[tuple[str, ...], str]],
) -> list[tuple[object, ...]]:
    sheet = _workbook_from_bytes(input_path).get_sheet_by_index(0).to_python(skip_empty_area=False)
    header_index = CARD_HEADER_ROW - 1
    headers = [
        sheet[header_index][column - 1]
        if len(sheet) > header_index and len(sheet[header_index]) >= column
        else None
        for column in range(CARD_FIRST_COLUMN, CARD_LAST_COLUMN + 1)
    ]
    date_col = find_column(headers, ("transaction date", "date")) - 1
    details_col = find_column(headers, ("details", "description", "narration")) - 1
    amount_col = find_column(headers, ("amount",)) - 1
    reference_col = find_column(headers, ("reference number", "reference no")) - 1

    transactions = []
    for values in sheet[CARD_FIRST_DATA_ROW - 1:]:
        row = list(values) + [None] * max(0, CARD_LAST_COLUMN - len(values))
        transaction_date = row[date_col] if len(row) > date_col else None
        details = row[details_col] if len(row) > details_col else None
        raw_amount = row[amount_col] if len(row) > amount_col else None
        reference = row[reference_col] if len(row) > reference_col else None
        if raw_amount is None or str(raw_amount).strip() == "":
            continue

        amount_text = str(raw_amount).strip()
        is_debit = amount_text.casefold().endswith("dr.")
        is_credit = amount_text.casefold().endswith("cr.")
        if is_debit or is_credit:
            amount_text = amount_text[:-3].strip()
        amount_text = amount_text.replace(",", "").replace("INR", "").strip()
        amount_value = float(raw_amount) if isinstance(raw_amount, (int, float)) else float(amount_text)
        if is_debit:
            amount = -abs(amount_value)
            transaction_type = "Expense"
        else:
            amount = abs(amount_value)
            transaction_type = "Income"

        date_text = normalize_transaction_date(transaction_date)
        note = details or ""
        record = (
            date_text,
            amount,
            categorize_note(note, category_rules),
            "Personal Credit Card",
            transaction_type,
            note,
            reference or "",
            bank,
        )
        transactions.append((date_text, record))
    transactions.sort(key=lambda item: item[0], reverse=True)
    return [record for _, record in transactions]


def _transform_hsbc_credit_card(
    input_path: Path,
    bank: str,
    category_rules: Sequence[tuple[tuple[str, ...], str]],
) -> list[tuple[object, ...]]:
    transactions = []
    with input_path.open("r", newline="", encoding="utf-8-sig") as csv_file:
        for line_number, row in enumerate(csv.reader(csv_file), start=1):
            if not row or all(not str(value).strip() for value in row):
                continue
            if len(row) < 3:
                raise ValueError(f"HSBC CSV row {line_number} has fewer than three columns")
            raw_date, raw_note, raw_amount = row[:3]
            try:
                amount = Decimal(raw_amount.replace(",", "").strip())
            except (InvalidOperation, AttributeError) as exc:
                raise ValueError(f"Invalid HSBC amount on CSV row {line_number}: {raw_amount!r}") from exc
            date_text = normalize_transaction_date(raw_date)
            note = raw_note.strip()
            transaction_type = "Expense" if amount < 0 else "Income"
            record = (
                date_text,
                float(amount),
                categorize_note(note, category_rules),
                "Personal Credit Card",
                transaction_type,
                note,
                "",
                bank,
            )
            transactions.append((date_text, record))
    transactions.sort(key=lambda item: item[0], reverse=True)
    return [record for _, record in transactions]


def transform_statement(
    input_path: Path,
    bank_name: str,
    file_format: str,
    statement_type: str,
    category_rules: Sequence[tuple[tuple[str, ...], str]],
    payment_mode: str = "",
) -> str:
    """Transform a supported statement and return the complete CSV text."""
    bank = str(bank_name).strip().upper()
    normalized_format = str(file_format).strip().upper().lstrip(".")
    supported_for_statement = SUPPORTED_BANK_FORMATS.get(statement_type)
    if supported_for_statement is None:
        raise ValueError(f"Unsupported statement type: {statement_type!r}")

    if bank not in supported_for_statement:
        supported_banks = ", ".join(supported_for_statement)
        raise ValueError(f"Unsupported bank {bank_name!r} for {statement_type}; supported bank(s): {supported_banks}")
    supported_format = supported_for_statement[bank]
    if normalized_format not in {"CSV", "XLS"} or normalized_format != supported_format:
        raise ValueError(
            f"File format {file_format!r} is not supported for bank '{bank}'; "
            f"supported format for {statement_type} is '{supported_format}'"
        )

    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    actual_format = input_path.suffix.lstrip(".").upper()
    if actual_format != normalized_format:
        raise ValueError(
            f"File format '{actual_format or '(none)'}' does not match configured format '{normalized_format}' "
            f"for bank '{bank}'"
        )

    if bank == "ICICI" and statement_type in {"family_account", "personal_account"}:
        records = _transform_icici_account(input_path, payment_mode, bank, category_rules)
    elif bank == "ICICI" and statement_type == "personal_credit_account":
        records = _transform_icici_credit_card(input_path, bank, category_rules)
    elif bank == "HSBC" and statement_type == "personal_credit_account":
        records = _transform_hsbc_credit_card(input_path, bank, category_rules)
    else:  # Defensive guard if the supported map and dispatch fall out of sync.
        raise ValueError(f"No transformer available for bank '{bank}' and format '{normalized_format}'")

    output = StringIO(newline="")
    writer = csv.writer(output)
    writer.writerow(HEADERS)
    writer.writerows(records)
    return output.getvalue()
