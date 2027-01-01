"""Audits for rectangular, header-first tables. No source mutation."""
from __future__ import annotations

import csv
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Iterator

from openpyxl import load_workbook


class InputError(ValueError):
    """Invalid input or unsupported workbook layout."""


@dataclass(frozen=True)
class Cell:
    value: object
    kind: str = ""


def is_blank(value: object) -> bool:
    return value is None or isinstance(value, str) and not value.strip()


def decimal(value: object) -> Decimal:
    if isinstance(value, bool) or is_blank(value):
        raise ValueError("Expected finite number")
    try:
        result = Decimal(str(value).strip())
    except (InvalidOperation, ValueError):
        raise ValueError("Expected finite number") from None
    if not result.is_finite():
        raise ValueError("Expected finite number")
    return result


def read_rows(path: Path, sheet: str | None) -> Iterator[list[Cell]]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        if sheet is not None:
            raise InputError("--sheet is only valid for .xlsx")
        with path.open(encoding="utf-8-sig", newline="") as handle:
            for row in csv.reader(handle, strict=True):
                yield [Cell(v) for v in row]
    elif suffix == ".xlsx":
        workbook = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            if sheet is None:
                if len(workbook.sheetnames) != 1:
                    raise InputError("Workbook has multiple sheets; specify --sheet")
                sheet = workbook.sheetnames[0]
            if sheet not in workbook.sheetnames:
                raise InputError("Specified worksheet does not exist")
            for row in workbook[sheet].iter_rows():
                yield [Cell(c.value, c.data_type) for c in row]
        finally:
            workbook.close()
    else:
        raise InputError("Only .csv and .xlsx are supported")


def validate_rules(raw: object) -> dict:
    if not isinstance(raw, dict):
        raise InputError("Rules must be a JSON object")
    unknown = set(raw) - {"required", "numeric", "unique", "products"}
    if unknown:
        raise InputError("Unknown rules field")
    result = {}
    for label in ("required", "numeric", "unique"):
        cols = raw.get(label, [])
        if not isinstance(cols, list) or any(not isinstance(c, str) or not c.strip() for c in cols):
            raise InputError(f"{label} must be a list of nonempty column names")
        cols = [c.strip() for c in cols]
        if len(set(cols)) != len(cols):
            raise InputError(f"Duplicate columns in {label}")
        result[label] = cols
    products = raw.get("products", [])
    if not isinstance(products, list):
        raise InputError("products must be a list")
    result["products"] = []
    for product in products:
        if not isinstance(product, dict) or set(product) - {"quantity", "unit_price", "total", "tolerance"}:
            raise InputError("Invalid product rule")
        if any(not isinstance(product.get(k), str) or not product[k].strip()
               for k in ("quantity", "unit_price", "total")):
            raise InputError("Product rule needs quantity, unit_price, total")
        try:
            tolerance = decimal(product.get("tolerance", "0.01"))
        except ValueError:
            raise InputError("Product tolerance must be a finite number") from None
        if tolerance < 0:
            raise InputError("Product tolerance must be nonnegative")
        result["products"].append({**{k: product[k].strip() for k in ("quantity", "unit_price", "total")},
                                   "tolerance": tolerance})
    if not any(result.values()):
        raise InputError("Specify at least one check")
    return result


def audit(path: Path, rules: object, sheet: str | None = None) -> dict:
    rules = validate_rules(rules)
    rows = read_rows(path, sheet)
    try:
        return _audit_rows(rows, rules)
    finally:
        rows.close()


def _audit_rows(rows: Iterator[list[Cell]], rules: dict) -> dict:
    try:
        header = next(rows)
    except StopIteration:
        raise InputError("Empty table") from None
    while header and is_blank(header[-1].value):
        header.pop()
    if not header or any(is_blank(c.value) or c.kind in ("f", "e") for c in header):
        raise InputError("Header names cannot be blank, formula or error cells")
    names = [str(c.value).strip() for c in header]
    if len(set(names)) != len(names):
        raise InputError("Header names must be unique")
    positions = {name: i for i, name in enumerate(names)}
    checked = set(rules["required"] + rules["numeric"] + rules["unique"])
    for rule in rules["products"]:
        checked.update(rule[k] for k in ("quantity", "unit_price", "total"))
    missing = checked - positions.keys()
    if missing:
        raise InputError("Rules reference missing columns: " + ", ".join(sorted(missing)))
    issues = []
    seen: dict[tuple[str, ...], int] = {}
    count = skipped = 0

    def issue(code, row, columns, **extra):
        issues.append({"code": code, "row": row, "columns": list(columns), **extra})

    for n, row in enumerate(rows, 2):
        if all(is_blank(c.value) for c in row):
            skipped += 1
            continue
        count += 1
        if any(not is_blank(c.value) for c in row[len(names):]):
            issue("extra_cells", n, [])
        cells = {name: row[i] if i < len(row) else Cell(None) for name, i in positions.items()}
        invalid = set()
        for col in sorted(checked, key=positions.get):
            cell = cells[col]
            if cell.kind in ("f", "e"):
                issue("formula_unverified" if cell.kind == "f" else "excel_error", n, [col])
                invalid.add(col)
            elif isinstance(cell.value, str) and cell.value.lstrip().startswith("="):
                issue("formula_unverified", n, [col])
                invalid.add(col)
        for col in rules["required"]:
            if col not in invalid and is_blank(cells[col].value):
                issue("missing_required", n, [col])
        for col in rules["numeric"]:
            if col not in invalid and not is_blank(cells[col].value):
                try:
                    decimal(cells[col].value)
                except ValueError:
                    issue("invalid_number", n, [col])
        key_cols = rules["unique"]
        if key_cols and not any(c in invalid for c in key_cols):
            if any(is_blank(cells[c].value) for c in key_cols):
                issue("missing_key", n, key_cols)
            else:
                key = tuple(str(cells[c].value).strip() for c in key_cols)
                if key in seen:
                    issue("duplicate_key", n, key_cols, first_row=seen[key])
                else:
                    seen[key] = n
        for rule in rules["products"]:
            cols = [rule[k] for k in ("quantity", "unit_price", "total")]
            if any(c in invalid for c in cols):
                continue
            try:
                q, price, total = (decimal(cells[c].value) for c in cols)
                if abs(q * price - total) > rule["tolerance"]:
                    issue("product_mismatch", n, cols)
            except (ValueError, InvalidOperation, ArithmeticError):
                issue("product_unverified", n, cols)
    return {"rows_checked": count, "blank_rows_skipped": skipped,
            "issue_count": len(issues), "issues": issues}
