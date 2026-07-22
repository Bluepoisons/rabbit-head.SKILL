#!/usr/bin/env python3
"""Build a styled, validated XLSX workbook from a reviewable JSON specification."""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any
from zipfile import ZipFile

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError as exc:
    raise SystemExit(
        "openpyxl is required. Load the Codex workspace dependencies and run this script "
        "with the bundled Python runtime."
    ) from exc


TITLE = "243447"
HEADER = "2F75B5"
WHITE = "FFFFFF"
TEXT = "1F1F1F"
GRID = "B7B7B7"
STRIPE = "F7F9FB"
INPUT = "FFF2CC"
FORMULA = "D9EAF7"
CONFIRMED = "E2F0D9"
RECOMMENDED = "D9EAF7"
PENDING = "FFF2CC"
STATUS_COLORS = {"已确认": CONFIRMED, "建议": RECOMMENDED, "待确认": PENDING}
VALID_KINDS = {"text", "id", "input", "formula", "status", "number", "percent", "date"}
FORMULA_ERRORS = ("#REF!", "#NAME?", "#VALUE!")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec", type=Path, help="JSON workbook specification")
    parser.add_argument("output", type=Path, help="Destination .xlsx path")
    parser.add_argument(
        "--require-formulas",
        action="store_true",
        help="Fail when the workbook contains no formula cells",
    )
    parser.add_argument(
        "--recalculate",
        action="store_true",
        help="Use LibreOffice/soffice to populate cached formula results",
    )
    return parser.parse_args()


def require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def load_spec(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as handle:
        data = json.load(handle)
    require(isinstance(data, dict), "The specification root must be an object.")
    require(isinstance(data.get("title"), str) and data["title"].strip(), "title is required.")
    require(isinstance(data.get("sheets"), list) and data["sheets"], "sheets must be non-empty.")
    return data


def validate_sheet_names(sheets: list[dict[str, Any]]) -> None:
    names: set[str] = set()
    invalid_characters = set("[]:*?/\\")
    for sheet in sheets:
        name = sheet.get("name")
        require(isinstance(name, str) and name.strip(), "Every sheet requires a name.")
        require(len(name) <= 31, f"Sheet name exceeds 31 characters: {name}")
        require(not (set(name) & invalid_characters), f"Sheet name contains invalid characters: {name}")
        require(name not in names, f"Duplicate sheet name: {name}")
        names.add(name)


def safe_text(value: str) -> str:
    """Prevent external text from becoming an Excel formula."""
    if value.startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def default_number_format(kind: str) -> str | None:
    if kind == "percent":
        return "0.00%"
    if kind in {"number", "input", "formula"}:
        return "0.00"
    if kind == "date":
        return "yyyy-mm-dd"
    return None


def build_workbook(spec: dict[str, Any], output: Path) -> int:
    sheets = spec["sheets"]
    validate_sheet_names(sheets)

    workbook = Workbook()
    workbook.remove(workbook.active)
    workbook.properties.title = spec["title"]
    workbook.properties.subject = spec.get("subtitle", "Structured calculations and rules")
    workbook.properties.creator = spec.get("author", "Codex")
    workbook.properties.description = spec.get(
        "description", "Generated from a structured specification with auditable inputs and formulas."
    )

    thin = Side(style="thin", color=GRID)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    formula_count = 0

    for sheet_spec in sheets:
        worksheet = workbook.create_sheet(sheet_spec["name"])
        worksheet.sheet_view.showGridLines = False
        worksheet.freeze_panes = sheet_spec.get("freeze", "A5")

        columns = sheet_spec.get("columns")
        rows = sheet_spec.get("rows")
        require(isinstance(columns, list) and columns, f"{worksheet.title}: columns must be non-empty.")
        require(isinstance(rows, list), f"{worksheet.title}: rows must be an array.")

        keys: set[str] = set()
        for column in columns:
            key = column.get("key")
            header = column.get("header")
            kind = column.get("kind", "text")
            require(isinstance(key, str) and key, f"{worksheet.title}: every column requires a key.")
            require(key not in keys, f"{worksheet.title}: duplicate column key {key}.")
            require(isinstance(header, str) and header, f"{worksheet.title}: {key} requires a header.")
            require(kind in VALID_KINDS, f"{worksheet.title}: unsupported kind {kind} for {key}.")
            keys.add(key)

        column_count = len(columns)
        worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=column_count)
        title_cell = worksheet.cell(1, 1, spec["title"] + " / " + worksheet.title)
        title_cell.font = Font(name="Arial", size=18, bold=True, color=WHITE)
        title_cell.fill = PatternFill("solid", fgColor=TITLE)
        title_cell.alignment = Alignment(vertical="center")
        worksheet.row_dimensions[1].height = 30

        worksheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=column_count)
        description = sheet_spec.get("description", spec.get("subtitle", ""))
        description_cell = worksheet.cell(2, 1, description)
        description_cell.font = Font(name="Arial", size=10, color="666666")
        description_cell.alignment = Alignment(vertical="center", wrap_text=True)
        worksheet.row_dimensions[2].height = 28

        column_by_key: dict[str, int] = {}
        for index, column in enumerate(columns, 1):
            column_by_key[column["key"]] = index
            header_cell = worksheet.cell(4, index, column["header"])
            header_cell.font = Font(name="Arial", size=11, bold=True, color=WHITE)
            header_cell.fill = PatternFill("solid", fgColor=HEADER)
            header_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            header_cell.border = border
            width = max(8, min(80, float(column.get("width", 18))))
            worksheet.column_dimensions[header_cell.column_letter].width = width
        worksheet.row_dimensions[4].height = 25

        for row_offset, row_data in enumerate(rows, 5):
            require(isinstance(row_data, dict), f"{worksheet.title}: row {row_offset} must be an object.")
            worksheet.row_dimensions[row_offset].height = float(row_data.get("_height", 34))
            for column_index, column in enumerate(columns, 1):
                key = column["key"]
                kind = column.get("kind", "text")
                if column.get("required"):
                    require(key in row_data and row_data[key] not in (None, ""), f"{worksheet.title}!{key}{row_offset} is required.")

                value = row_data.get(key)
                if isinstance(value, str):
                    if kind == "formula":
                        require(value.startswith("="), f"{worksheet.title}!{key}{row_offset} must start with '='.")
                        require(not any(error in value.upper() for error in FORMULA_ERRORS), f"Broken formula token in {worksheet.title}!{key}{row_offset}.")
                        formula_count += 1
                    else:
                        value = safe_text(value)

                cell = worksheet.cell(row_offset, column_index, value)
                cell.font = Font(name="Arial", size=10, color=TEXT)
                cell.alignment = Alignment(
                    horizontal="center" if kind in {"id", "status"} else "left",
                    vertical="top",
                    wrap_text=True,
                )
                cell.border = border
                if row_offset % 2 == 0:
                    cell.fill = PatternFill("solid", fgColor=STRIPE)
                if kind == "input":
                    cell.fill = PatternFill("solid", fgColor=INPUT)
                elif kind == "formula":
                    cell.fill = PatternFill("solid", fgColor=FORMULA)
                elif kind == "status" and row_data.get(key) in STATUS_COLORS:
                    cell.fill = PatternFill("solid", fgColor=STATUS_COLORS[row_data[key]])

                number_format = column.get("number_format") or default_number_format(kind)
                if number_format:
                    cell.number_format = number_format

        end_row = max(4, 4 + len(rows))
        if sheet_spec.get("autofilter", True) and rows:
            worksheet.auto_filter.ref = f"A4:{worksheet.cell(4, column_count).column_letter}{end_row}"

        for validation_spec in sheet_spec.get("validations", []):
            key = validation_spec.get("column")
            values = validation_spec.get("values")
            require(key in column_by_key, f"{worksheet.title}: validation references unknown column {key}.")
            require(isinstance(values, list) and values, f"{worksheet.title}: validation values must be non-empty.")
            require(all(isinstance(value, (str, int, float)) for value in values), f"{worksheet.title}: validation values must be scalar.")
            formula = '"' + ",".join(str(value).replace('"', '""') for value in values) + '"'
            validation = DataValidation(
                type="list",
                formula1=formula,
                allow_blank=bool(validation_spec.get("allow_blank", False)),
            )
            validation.errorTitle = "Invalid value"
            validation.error = "Select a value from the list."
            worksheet.add_data_validation(validation)
            column_letter = worksheet.cell(4, column_by_key[key]).column_letter
            validation.add(f"{column_letter}5:{column_letter}{max(end_row, 5)}")

        worksheet.sheet_properties.pageSetUpPr.fitToPage = True
        worksheet.page_setup.fitToWidth = 1
        worksheet.page_setup.fitToHeight = 0
        worksheet.print_title_rows = "1:4"

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    return formula_count


def recalculate_with_libreoffice(path: Path) -> None:
    executable = shutil.which("soffice") or shutil.which("libreoffice")
    if executable is None:
        raise RuntimeError("LibreOffice/soffice was not found; cached formulas were not recalculated.")

    with tempfile.TemporaryDirectory(prefix="excel-recalc-") as temp_directory:
        temp = Path(temp_directory)
        source_dir = temp / "source"
        output_dir = temp / "output"
        source_dir.mkdir()
        output_dir.mkdir()
        copied = source_dir / path.name
        shutil.copy2(path, copied)
        result = subprocess.run(
            [executable, "--headless", "--convert-to", "xlsx", "--outdir", str(output_dir), str(copied)],
            check=False,
            capture_output=True,
            text=True,
        )
        recalculated = output_dir / path.name
        if result.returncode != 0 or not recalculated.exists():
            detail = (result.stderr or result.stdout).strip()
            raise RuntimeError(f"LibreOffice recalculation failed: {detail}")
        shutil.copy2(recalculated, path)


def validate_output(path: Path, expected_sheets: list[str], require_formulas: bool) -> tuple[int, int]:
    with ZipFile(path, "r") as archive:
        bad_member = archive.testzip()
        require(bad_member is None, f"Invalid XLSX member: {bad_member}")

    workbook = load_workbook(path, data_only=False)
    require(workbook.sheetnames == expected_sheets, "Saved sheet order does not match the specification.")
    formula_count = 0
    for worksheet in workbook.worksheets:
        for row in worksheet.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and value.startswith("="):
                    formula_count += 1
                    require(not any(error in value.upper() for error in FORMULA_ERRORS), f"Broken formula in {worksheet.title}!{cell.coordinate}")
    if require_formulas:
        require(formula_count > 0, "The workbook was required to contain formulas, but none were found.")
    return len(workbook.sheetnames), formula_count


def main() -> int:
    args = parse_args()
    require(args.output.suffix.lower() == ".xlsx", "output must use the .xlsx extension.")
    spec = load_spec(args.spec)
    build_workbook(spec, args.output)
    if args.recalculate:
        recalculate_with_libreoffice(args.output)
    sheet_count, formula_count = validate_output(
        args.output,
        [sheet["name"] for sheet in spec["sheets"]],
        args.require_formulas,
    )
    print(f"created={args.output.resolve()}")
    print(f"sheets={sheet_count}")
    print(f"formulas={formula_count}")
    print(f"size={args.output.stat().st_size}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
