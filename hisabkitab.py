#!/usr/bin/env python3
"""Convert an ICICI family account Excel statement to the HisabKitab CSV format.

Usage: python hisabkitab.py [--dev]
"""

from __future__ import annotations

import csv
import argparse
import importlib
from io import BytesIO
from decimal import Decimal, InvalidOperation
import sys
import tempfile
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import unquote, urlparse

try:
    CalamineWorkbook = importlib.import_module("python_calamine").CalamineWorkbook
except ImportError as exc:  # pragma: no cover - exercised by command-line use
    raise SystemExit("Missing dependency: install python-calamine with 'python -m pip install python-calamine'") from exc

try:
    tomllib = importlib.import_module("tomllib")
except ModuleNotFoundError:  # Python 3.10 and earlier
    try:
        tomllib = importlib.import_module("tomli")
    except ImportError as exc:  # pragma: no cover - exercised by command-line use
        raise SystemExit("Missing dependency: install tomli with 'python -m pip install tomli'") from exc


FIRST_DATA_ROW = 14
FIRST_COLUMN = 2  # B
LAST_COLUMN = 9  # I
CARD_HEADER_ROW = 16
CARD_FIRST_DATA_ROW = 18
CARD_FIRST_COLUMN = 2  # B
CARD_LAST_COLUMN = 18  # R
HEADERS = ("Date", "Amount", "Category", "Payment Mode", "Type", "Note", "Transaction Reference", "Bank")
__version__ = "v0.1.1"
CATEGORY_RULES_PATH = Path(__file__).with_name("config.toml")

SUPPORTED_BANK_FORMATS = {
    "family_account": {"ICICI": "XLS"},
    "personal_account": {"ICICI": "XLS"},
    "personal_credit_account": {"ICICI": "XLS", "HSBC": "CSV"},
}


def load_config(path: Path = CATEGORY_RULES_PATH) -> dict[str, object]:
    if not path.is_file():
        example_path = path.with_name("config.example.toml")
        raise SystemExit(f"Category rules file not found: {path}. Copy {example_path.name} to {path.name}.")

    try:
        with path.open("rb") as rules_file:
            config = tomllib.load(rules_file)
    except tomllib.TOMLDecodeError as exc:
        raise SystemExit(f"Invalid TOML in {path}: {exc}") from exc
    return config


def load_category_rules(config: dict[str, object]) -> tuple[tuple[tuple[str, ...], str], ...]:
    rules = config.get("rules")
    if not isinstance(rules, list) or not rules:
        raise SystemExit(f"{CATEGORY_RULES_PATH} must contain one or more [[rules]] entries")

    parsed_rules = []
    for index, rule in enumerate(rules, start=1):
        keys = rule.get("keys") if isinstance(rule, dict) else None
        category = rule.get("category") if isinstance(rule, dict) else None
        if not isinstance(keys, list) or not keys or not all(isinstance(key, str) and key.strip() for key in keys):
            raise SystemExit(f"Rule {index} in {CATEGORY_RULES_PATH} must have a non-empty array of string keys")
        if not isinstance(category, str) or not category.strip():
            raise SystemExit(f"Rule {index} in {CATEGORY_RULES_PATH} must have a non-empty string category")
        parsed_rules.append((tuple(key.strip().casefold() for key in keys), category.strip()))
    return tuple(parsed_rules)


def load_statement_config(config: dict[str, object]) -> dict[str, str]:
    """Validate configured banks and file types for each statement."""
    statements = config.get("statements", {})
    if not isinstance(statements, dict):
        raise SystemExit("[statements] in config.toml must be a TOML table")

    parsed = {}
    for statement, bank_formats in SUPPORTED_BANK_FORMATS.items():
        bank_key = f"{statement}_bank"
        file_type_key = f"{statement}_file_type"
        raw_bank = str(statements.get(bank_key, "ICICI")).strip()
        supported_banks = {bank.casefold(): bank for bank in bank_formats}
        if raw_bank.casefold() not in supported_banks:
            accepted_banks = ", ".join(bank_formats)
            raise SystemExit(f"Unsupported {bank_key} value {raw_bank!r}; supported banks: {accepted_banks}")
        bank = supported_banks[raw_bank.casefold()]
        file_type = str(statements.get(file_type_key, bank_formats[bank])).strip().upper()
        if file_type not in {"CSV", "XLS"}:
            raise SystemExit(f"Unsupported {file_type_key} value {file_type!r}; choose 'CSV' or 'XLS'")
        supported_type = bank_formats[bank]
        if file_type != supported_type:
            raise SystemExit(
                f"File format '{file_type}' is not supported for bank '{bank}' in {statement}; "
                f"supported file format: '{supported_type}'"
            )
        parsed[bank_key] = bank
        parsed[file_type_key] = file_type
    return parsed


def validate_input_file_type(statement: str, input_path: Path, file_type: str) -> None:
    actual_type = input_path.suffix.lstrip(".").upper()
    if actual_type != file_type:
        bank = STATEMENT_CONFIG[f"{statement}_bank"]
        raise ValueError(
            f"File format '{actual_type or '(none)'}' is not supported for bank '{bank}' "
            f"in {statement.replace('_', ' ')}; configured file type is '{file_type}'"
        )


CONFIG = load_config()
CATEGORY_RULES = load_category_rules(CONFIG)
STATEMENT_CONFIG = load_statement_config(CONFIG)


def local_path(value: str) -> Path:
    """Accept a filesystem path or a file:// URL."""
    parsed = urlparse(value)
    if parsed.scheme and parsed.scheme != "file":
        raise ValueError("input must be a local path or a file:// URL")
    if parsed.scheme == "file":
        path = unquote(parsed.path)
        if parsed.netloc and parsed.netloc != "localhost":
            path = f"//{parsed.netloc}{path}"
        return Path(path).expanduser().resolve()
    return Path(value).expanduser().resolve()


def normalize_header(value: object) -> str:
    return " ".join(str(value or "").strip().lower().replace("\n", " ").split())


def find_column(headers: list[str], names: tuple[str, ...]) -> int:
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


def categorize_note(note: object) -> str:
    text = str(note or "").casefold()
    for keys, category in CATEGORY_RULES:
        if any(key in text for key in keys):
            return category
    return "Others"


def convert(input_path: Path, output_path: Path, payment_mode: str, bank: str) -> int:
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    workbook = CalamineWorkbook.from_path(input_path)
    sheet = workbook.get_sheet_by_index(0).to_python(skip_empty_area=False)
    headers = [sheet[12][column - 1] if len(sheet) > 12 and len(sheet[12]) >= column else None
               for column in range(FIRST_COLUMN, LAST_COLUMN + 1)]
    date_col = find_column(headers, ("transaction date", "txn date", "date")) - 1
    withdrawal_col = find_column(headers, ("withdrawal", "debit")) - 1
    deposit_col = find_column(headers, ("deposit", "credit")) - 1
    remark_col = find_column(headers, ("transaction remark", "transaction description", "narration", "particulars", "description")) - 1

    transactions = []
    for values in sheet[FIRST_DATA_ROW - 1:]:
        row = list(values) + [None] * max(0, LAST_COLUMN - len(values))
        transaction_date = row[date_col] if len(row) > date_col else None
        withdrawal = row[withdrawal_col] if len(row) > withdrawal_col else None
        deposit = row[deposit_col] if len(row) > deposit_col else None
        remark = row[remark_col] if len(row) > remark_col else None

        # Ignore trailing blank rows and rows that contain no transaction data.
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
            # Skip non-transaction rows such as repeated headings or balances.
            continue

        transaction_date = normalize_transaction_date(transaction_date)
        note = remark or ""
        record = (transaction_date, amount, categorize_note(note), payment_mode, transaction_type, note, "", bank)
        transactions.append((transaction_date, record))
    transactions.sort(key=lambda item: item[0], reverse=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.writer(csv_file)
        writer.writerow(HEADERS)
        writer.writerows(record for _, record in transactions)
    return len(transactions)


def convert_credit_card(input_path: Path, output_path: Path, bank: str, file_type: str) -> int:
    if file_type == "CSV":
        return convert_hsbc_credit_card(input_path, output_path, bank)
    return convert_icici_credit_card(input_path, output_path, bank)


def convert_icici_credit_card(input_path: Path, output_path: Path, bank: str) -> int:
    """Convert the personal credit card statement layout (headers row 16, data row 18)."""
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    workbook = CalamineWorkbook.from_filelike(BytesIO(input_path.read_bytes()))
    sheet = workbook.get_sheet_by_index(0).to_python(skip_empty_area=False)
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

        transaction_date = normalize_transaction_date(transaction_date)
        note = details or ""
        record = (transaction_date, amount, categorize_note(note), "Personal Credit Card", transaction_type, note, reference or "", bank)
        transactions.append((transaction_date, record))

    transactions.sort(key=lambda item: item[0], reverse=True)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.writer(csv_file)
        writer.writerow(HEADERS)
        writer.writerows(record for _, record in transactions)
    return len(transactions)


def convert_hsbc_credit_card(input_path: Path, output_path: Path, bank: str) -> int:
    """Convert headerless HSBC credit card CSV rows: date, note, amount."""
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")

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
            transaction_date = normalize_transaction_date(raw_date)
            note = raw_note.strip()
            transaction_type = "Expense" if amount < 0 else "Income"
            record = (
                transaction_date,
                float(amount),
                categorize_note(note),
                "Personal Credit Card",
                transaction_type,
                note,
                "",
                bank,
            )
            transactions.append((transaction_date, record))

    transactions.sort(key=lambda item: item[0], reverse=True)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8-sig") as csv_file:
        writer = csv.writer(csv_file)
        writer.writerow(HEADERS)
        writer.writerows(record for _, record in transactions)
    return len(transactions)


def main() -> int:
    temporary_output = None
    try:
        parser = argparse.ArgumentParser(description=__doc__)
        parser.add_argument("-d", "--dev", action="store_true", help="use the three statement files in ./input without prompting")
        args = parser.parse_args()

        statement_prefixes = {
            "family": "family_account",
            "personal": "personal_account",
            "credit_personal": "personal_credit_account",
        }
        if args.dev:
            input_names = {"family": "family", "personal": "personal", "credit_personal": "credit-personal"}
            expected_inputs = {
                account: Path.cwd() / "input" / (
                    f"{input_names[account]}.{STATEMENT_CONFIG[f'{statement_prefixes[account]}_file_type'].lower()}"
                )
                for account in statement_prefixes
            }
            input_paths = {}
            for account, input_path in expected_inputs.items():
                if input_path.is_file():
                    input_paths[account] = input_path
                else:
                    print(f"Warning: development input file not found for {account}: {input_path}; skipping it.", file=sys.stderr)
            if not input_paths:
                raise FileNotFoundError("No development input files were found in ./input; nothing to convert.")
        else:
            account_inputs = (
                (
                    "family",
                    f"Provide {STATEMENT_CONFIG['family_account_bank']} family bank statement "
                    f"({STATEMENT_CONFIG['family_account_file_type']}): ",
                ),
                (
                    "personal",
                    f"Provide {STATEMENT_CONFIG['personal_account_bank']} personal bank statement "
                    f"({STATEMENT_CONFIG['personal_account_file_type']}): ",
                ),
                (
                    "credit_personal",
                    f"Provide {STATEMENT_CONFIG['personal_credit_account_bank']} personal credit card statement "
                    f"({STATEMENT_CONFIG['personal_credit_account_file_type']}): ",
                ),
            )
            input_paths = {}
            for account, prompt in account_inputs:
                input_value = input(prompt).strip()
                if not input_value:
                    print(f"Warning: no file provided for {account}; skipping it.", file=sys.stderr)
                    continue
                try:
                    input_path = local_path(input_value)
                except ValueError as exc:
                    print(f"Warning: invalid path for {account} ({exc}); skipping it.", file=sys.stderr)
                    continue
                if not input_path.is_file():
                    print(f"Warning: file not found for {account}: {input_path}; skipping it.", file=sys.stderr)
                    continue
                input_paths[account] = input_path

            if not input_paths:
                raise ValueError("No valid statement files were provided; nothing to convert.")

        persistent_output_dir = Path.cwd() / "output"
        if args.dev:
            output_dir = persistent_output_dir
        else:
            temporary_output = tempfile.TemporaryDirectory(prefix="hisabkitab-")
            output_dir = Path(temporary_output.name)
        run_date = date.today().strftime("%Y-%m-%d")
        output_paths = {
            "family": output_dir / f"family-{run_date}.csv",
            "personal": output_dir / f"personal-{run_date}.csv",
            "credit_personal": output_dir / f"credit-personal-{run_date}.csv",
        }
        payment_modes = {"family": "Family", "personal": "Personal"}
        for account, input_path in input_paths.items():
            output_path = output_paths[account]
            statement = statement_prefixes[account]
            bank = STATEMENT_CONFIG[f"{statement}_bank"]
            file_type = STATEMENT_CONFIG[f"{statement}_file_type"]
            validate_input_file_type(statement, input_path, file_type)
            if account == "credit_personal":
                count = convert_credit_card(input_path, output_path, bank, file_type)
            else:
                count = convert(input_path, output_path, payment_modes[account], bank)
            if args.dev:
                print(f"Wrote {count} transactions to {output_path}")
            else:
                print(f"Prepared {count} transactions from {account} statement")
        if not args.dev:
            from google_sheets_sync import InvalidServiceAccountConfig, sync_exports

            sync_personal = "personal" in input_paths or "credit_personal" in input_paths

            def personal_csv_path(account: str):
                generated_path = output_paths[account]
                if generated_path.is_file():
                    return generated_path
                previous_output = persistent_output_dir / generated_path.name
                return previous_output if previous_output.is_file() else None

            personal_csv = personal_csv_path("personal") if sync_personal else None
            credit_personal_csv = personal_csv_path("credit_personal") if sync_personal else None

            try:
                added, duplicate_count = sync_exports(
                    CONFIG,
                    output_paths.get("family") if "family" in input_paths else None,
                    personal_csv,
                    credit_personal_csv,
                    CATEGORY_RULES_PATH.parent,
                )
            except InvalidServiceAccountConfig as exc:
                print(
                    f"Warning: Google Sheets sync was skipped because service account credentials are missing or invalid. {exc} "
                    "The CSV files were generated.",
                    file=sys.stderr,
                )
                return 0
            if "personal and credit card" in added:
                print(f"Added {added['personal and credit card']} rows to the personal and credit card Google Sheet")
            if "family" in added:
                print(f"Added {added['family']} rows to the family Google Sheet")
            if duplicate_count:
                print(f"Skipped {duplicate_count} duplicate rows already present in the Google Sheets or CSV batch")
    except (OSError, ValueError, KeyError, RuntimeError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    finally:
        if temporary_output is not None:
            temporary_output.cleanup()

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
