#!/usr/bin/env python3
"""Send WhatsApp messages defined in a CSV/XLS/XLSX file using pywhatkit."""

from __future__ import annotations

import argparse
import csv
import sys
import time
from contextlib import suppress
from pathlib import Path
from typing import Dict, Iterable, Iterator, List, Sequence

REQUIRED_COLUMNS = ("number", "message")
SUPPORTED_EXTENSIONS = (".csv", ".xls", ".xlsx")

_pywhatkit = None  # lazy-loaded so Windows users without dependency see a friendly error

try:  # Optional dependency for .xlsx input
    from openpyxl import load_workbook
    from openpyxl.worksheet.worksheet import Worksheet
except ImportError:  # pragma: no cover - optional dependency
    load_workbook = None  # type: ignore[assignment]
    Worksheet = None  # type: ignore[assignment]

try:  # Optional dependency for .xls input
    import xlrd  # type: ignore[import]
except ImportError:  # pragma: no cover - optional dependency
    xlrd = None  # type: ignore[assignment]

ContactRow = Dict[str, str]


def require_pywhatkit():
    """Import pywhatkit only when needed to keep CLI fast and Windows-friendly."""
    global _pywhatkit
    if _pywhatkit is None:
        try:
            import pywhatkit  # type: ignore[import-untyped]
        except ImportError as exc:  # pragma: no cover - dependency error surfaced at runtime
            raise SystemExit("pywhatkit is required. Install it with: pip install pywhatkit") from exc
        _pywhatkit = pywhatkit
    return _pywhatkit


def normalize_phone(raw: str) -> str:
    """Ensure phone numbers carry a leading '+' and country code."""
    if not raw:
        return ""
    stripped = raw.strip().replace(" ", "")
    if not stripped.startswith("+"):
        raise ValueError("phone numbers must include country code and start with '+'")
    return stripped


def normalize_cell(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def build_header_map(fieldnames: Sequence[object]) -> Dict[str, int]:
    normalized: Dict[str, int] = {}
    for idx, candidate in enumerate(fieldnames):
        actual = normalize_cell(candidate)
        if not actual:
            continue
        key = actual.lower()
        if key not in normalized:
            normalized[key] = idx
    missing = [col for col in REQUIRED_COLUMNS if col not in normalized]
    if missing:
        raise SystemExit(
            f"Input file must contain columns: {', '.join(REQUIRED_COLUMNS)} (case-insensitive)"
        )
    return {col: normalized[col] for col in REQUIRED_COLUMNS}


def iter_table_contacts(rows_iterable: Iterable[Sequence[object]]) -> Iterator[ContactRow]:
    iterator = iter(rows_iterable)
    header = next(iterator, None)
    if header is None:
        return
    header_map = build_header_map(list(header))
    for row in iterator:
        record: ContactRow = {}
        for column, index in header_map.items():
            value = row[index] if index < len(row) else ""
            record[column] = normalize_cell(value)
        yield record


def iter_csv_contacts(path: Path) -> Iterator[ContactRow]:
    with path.open(newline="", encoding="utf-8") as file:
        reader = csv.reader(file)
        yield from iter_table_contacts(reader)


def iter_xlsx_contacts(path: Path) -> Iterator[ContactRow]:
    if load_workbook is None:
        raise SystemExit("Reading .xlsx files requires openpyxl. Install it with: pip install openpyxl")
    workbook = load_workbook(filename=str(path), read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = (tuple(row) for row in sheet.iter_rows(values_only=True))  # type: ignore[union-attr]
        yield from iter_table_contacts(rows)
    finally:
        with suppress(Exception):
            workbook.close()


def iter_xls_contacts(path: Path) -> Iterator[ContactRow]:
    if xlrd is None:
        raise SystemExit("Reading .xls files requires xlrd<2.0. Install it with: pip install \"xlrd<2.0\"")
    workbook = xlrd.open_workbook(str(path))  # pragma: no cover - depends on optional binary format
    sheet = workbook.sheet_by_index(0)

    def row_generator() -> Iterator[List[object]]:
        for row_idx in range(sheet.nrows):
            yield [sheet.cell_value(row_idx, col_idx) for col_idx in range(sheet.ncols)]

    yield from iter_table_contacts(row_generator())


def iter_contacts(path: Path) -> Iterator[ContactRow]:
    suffix = path.suffix.lower()
    if suffix not in SUPPORTED_EXTENSIONS:
        raise SystemExit(
            f"Unsupported file extension '{suffix}'. Use one of: {', '.join(SUPPORTED_EXTENSIONS)}"
        )
    if suffix == ".csv":
        yield from iter_csv_contacts(path)
    elif suffix == ".xlsx":
        yield from iter_xlsx_contacts(path)
    else:
        yield from iter_xls_contacts(path)


def send_message(phone: str, message: str, wait_time: int) -> None:
    require_pywhatkit().sendwhatmsg_instantly(
        phone_no=phone,
        message=message,
        wait_time=wait_time,
        tab_close=True,
        close_time=5,
    )


def positive_int(value: str) -> int:
    try:
        parsed = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("value must be an integer") from exc
    if parsed < 0:
        raise argparse.ArgumentTypeError("value must be zero or positive")
    return parsed


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Send WhatsApp messages listed in a CSV/XLS/XLSX file. Keep WhatsApp Web open and logged in."
    )
    parser.add_argument("input_path", type=Path, help="Path to CSV/XLS/XLSX file with number,message columns")
    parser.add_argument("--wait", type=positive_int, default=20, help="Seconds pywhatkit waits before typing")
    parser.add_argument("--gap", type=positive_int, default=40, help="Seconds to sleep between sends")
    parser.add_argument("--dry-run", action="store_true", help="Print actions without sending messages")
    args = parser.parse_args()

    input_path = args.input_path
    if not input_path.exists():
        raise SystemExit(f"Input file not found: {input_path}")

    processed_rows = False
    try:
        for idx, payload in enumerate(iter_contacts(input_path), start=1):
            processed_rows = True
            phone_raw = payload.get("number", "")
            message = payload.get("message", "")
            if not phone_raw or not message:
                print(f"[skip #{idx}] missing number or message")
                continue

            try:
                phone = normalize_phone(phone_raw)
            except ValueError as exc:
                print(f"[skip #{idx}] {exc}")
                continue

            preview = message if len(message) <= 60 else f"{message[:57]}..."
            print(f"[row #{idx}] sending to {phone}: {preview!r}")

            if args.dry_run:
                print(f"[row #{idx}] dry-run only; nothing sent")
                continue

            try:
                send_message(phone, message, args.wait)
            except KeyboardInterrupt:
                print("\nInterrupted by user; stopping further sends.")
                break
            except Exception as exc:  # pragma: no cover - pywhatkit raises runtime errors in many scenarios
                print(f"[error #{idx}] {exc}")
            finally:
                print(f"[row #{idx}] pausing {args.gap}s to mimic human pacing…")
                time.sleep(args.gap)
    except KeyboardInterrupt:
        print("\nInterrupted by user; exiting.")

    if not processed_rows:
        raise SystemExit("Input file contains no rows.")


if __name__ == "__main__":
    if sys.platform.startswith("win"):
        with suppress(ImportError):  # Enable ANSI colors on legacy terminals if colorama is available
            import colorama

            colorama.just_fix_windows_console()
    main()
