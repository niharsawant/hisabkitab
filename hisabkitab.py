#!/usr/bin/env python3
"""Convert an ICICI family account Excel statement to the HisabKitab CSV format.

Usage: python hisabkitab.py [--dev]
"""

from __future__ import annotations

import argparse
import csv
import importlib
import sys
import tempfile
from datetime import date
from io import StringIO
from pathlib import Path
from urllib.parse import unquote, urlparse

from statement_transformer import SUPPORTED_BANK_FORMATS, transform_statement

try:
    tomllib = importlib.import_module("tomllib")
except ModuleNotFoundError:  # Python 3.10 and earlier
    try:
        tomllib = importlib.import_module("tomli")
    except ImportError as exc:  # pragma: no cover - exercised by command-line use
        raise SystemExit("Missing dependency: install tomli with 'python -m pip install tomli'") from exc


__version__ = "v0.1.1"
CATEGORY_RULES_PATH = Path(__file__).with_name("config.toml")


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
            csv_text = transform_statement(
                input_path=input_path,
                bank_name=bank,
                file_format=file_type,
                statement_type=statement,
                category_rules=CATEGORY_RULES,
                payment_mode=payment_modes.get(account, ""),
            )
            output_path.parent.mkdir(parents=True, exist_ok=True)
            with output_path.open("w", newline="", encoding="utf-8-sig") as csv_file:
                csv_file.write(csv_text)
            count = max(0, sum(1 for _ in csv.reader(StringIO(csv_text))) - 1)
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
