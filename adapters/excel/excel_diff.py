"""Read-only semantic diff for worksheets whose headers are in Excel row 1."""

import argparse
from collections import Counter
from dataclasses import dataclass
from datetime import date, time, timedelta
import json
import sys
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula


def _value(value):
    if isinstance(value, (date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    if isinstance(value, (ArrayFormula, DataTableFormula)):
        return dict(vars(value))
    return value


@dataclass
class Sheet:
    headers: dict
    rows: dict
    state: str


def _read(path):
    sheets = {}
    with open(path, "rb") as source:
        book = load_workbook(source, read_only=True, data_only=False,
                             keep_links=False, keep_vba=False)
        try:
            for sheet in book.worksheets:
                sheet.reset_dimensions()
                rows = {}
                columns = set()
                headers = {}
                for number, row in enumerate(sheet.iter_rows(), 1):
                    cells = {index: (cell.data_type, cell.value)
                             for index, cell in enumerate(row, 1)
                             if cell.value is not None}
                    columns.update(cells)
                    if number == 1:
                        headers = cells
                    elif cells:
                        rows[number] = cells
                sheets[sheet.title] = Sheet(
                    {col: headers.get(col) for col in sorted(columns)}, rows, sheet.sheet_state)
        finally:
            book.close()
    return sheets


def _is_formula(cell):
    return cell is not None and cell[0] == "f"


def _identity(cell):
    if cell is None or _is_formula(cell) or cell[1] == "":
        return None
    kind, value = cell
    return kind, bool if isinstance(value, bool) else type(value), value


def _column_pairs(old, new, emit):
    old_ids = {col: _identity(cell) for col, cell in old.items()}
    new_ids = {col: _identity(cell) for col, cell in new.items()}
    old_counts = Counter(old_ids.values())
    new_counts = Counter(new_ids.values())
    new_unique = {key: col for col, key in new_ids.items()
                  if key is not None and new_counts[key] == 1}
    pairs = {col: new_unique[key] for col, key in old_ids.items()
             if old_counts[key] == 1 and key in new_unique}
    used = set(pairs.values())
    for col, key in old_ids.items():
        if (col not in pairs and col not in used and col in new_ids
                and (key == new_ids[col] or _is_formula(old[col]) or _is_formula(new[col]))):
            pairs[col] = col
            used.add(col)
    for col in old:
        target = pairs.get(col)
        header = _value(old[col][1]) if old[col] else None
        if target is None:
            emit("column_deleted", before=_address(col), header=header,
                 evidence="unmatched_header")
        elif col != target:
            emit("column_moved", before=_address(col), after=_address(target),
                 header=header, evidence="unique_header")
    for col in new:
        if col not in used:
            emit("column_added", after=_address(col), evidence="unmatched_header",
                 header=_value(new[col][1]) if new[col] else None)
    return pairs


def _address(col, row=1):
    return f"{get_column_letter(col)}{row}"


def _resolve_key(selector, headers):
    matches = [col for col, cell in headers.items() if cell and cell[1] == selector]
    if len(matches) == 1:
        return matches[0]
    if not matches:
        for col in headers:
            if selector.upper() == get_column_letter(col):
                return col
    return None


def _row_indexes(old, new, pairs, selectors, emit):
    if selectors:
        left = [_resolve_key(selector, old.headers) for selector in selectors]
        right = [_resolve_key(selector, new.headers) for selector in selectors]
        right = [pairs.get(col, target) for col, target in zip(left, right)]
        if None in left or None in right:
            emit("key_alignment_warning", evidence="missing_or_ambiguous_key_column",
                 key_columns=list(selectors), confidence="low")
            return None
    elif 1 in pairs:
        left, right = [1], [pairs[1]]
    elif old.rows and new.rows:
        return ({row: row for row in old.rows}, {row: row for row in new.rows},
                "row_position", "low")
    else:
        return ({row: row for row in old.rows}, {row: row for row in new.rows},
                "row_presence", "high")

    indexes = []
    ambiguous = missing = False
    for side, sheet, columns in (("before", old, left), ("after", new, right)):
        groups = {}
        for row, cells in sheet.rows.items():
            key = tuple(_identity(cells.get(col)) for col in columns)
            if None in key:
                missing = True
                continue
            groups.setdefault(key, []).append(row)
        for key, rows in groups.items():
            if len(rows) > 1:
                ambiguous = True
                emit("duplicate_key_warning", side=side, rows=rows,
                     key=[_value(part[2]) for part in key],
                     evidence="duplicate_key_requires_manual_review", confidence="low")
        indexes.append({key: rows[0] for key, rows in groups.items()})
    if ambiguous:
        return None
    if missing:
        if selectors:
            emit("key_alignment_warning", evidence="missing_or_formula_key",
                 confidence="low")
            return None
        return ({row: row for row in old.rows}, {row: row for row in new.rows},
                "row_position", "low")
    return (*indexes, "explicit_key" if selectors else "unique_first_column",
            "high" if selectors else "medium")


def _compare_cell(before, after, *, before_cell, after_cell, evidence, confidence, emit):
    before_type, before_value = before or (None, None)
    after_type, after_value = after or (None, None)
    old_value, new_value = _value(before_value), _value(after_value)
    if (before_type == after_type and type(before_value) is type(after_value)
            and old_value == new_value):
        return
    emit("formula_change" if "f" in (before_type, after_type) else "value_change",
         before=old_value, after=new_value, before_cell=before_cell, after_cell=after_cell,
         before_type=before_type, after_type=after_type, evidence=evidence, confidence=confidence)


def _compare_rows(old, new, pairs, alignment, emit):
    old_index, new_index, evidence, confidence = alignment
    for key, old_row in old_index.items():
        new_row = new_index.get(key)
        if new_row is None:
            emit("row_deleted", before=old_row, evidence=evidence, confidence=confidence)
            continue
        old_cells, new_cells = old.rows[old_row], new.rows[new_row]
        for col, target in pairs.items():
            _compare_cell(old_cells.get(col), new_cells.get(target),
                          before_cell=_address(col, old_row), after_cell=_address(target, new_row),
                          evidence=evidence, confidence=confidence, emit=emit)
    for key, new_row in new_index.items():
        if key not in old_index:
            emit("row_added", after=new_row, evidence=evidence, confidence=confidence)


def diff_workbooks(before_path, after_path, *, key_columns=None):
    """Return changes and unsupported features as JSON-compatible data.

    Key selectors are exact header names, or Excel column letters when no
    header matches. A sequence defines a composite key on each common sheet.
    Otherwise the first column of the earlier sheet is the key candidate.
    Ambiguous keys suppress row/cell comparison for that sheet. With no
    usable automatic key, positional matches have low confidence.
    Formula headers do not identify a column; unmatched headers involving
    formulas can be compared at the same position with low confidence.
    Worksheet order compares only common worksheet names; a rename is an
    addition and deletion. Formula expressions are compared, not caches.
    """
    selectors = (key_columns,) if isinstance(key_columns, str) else tuple(key_columns or ())
    if any(not isinstance(selector, str) or not selector for selector in selectors):
        raise ValueError("key columns must be nonempty header names or Excel column letters")
    before, after = _read(before_path), _read(after_path)
    changes = []
    old_order = [name for name in before if name in after]
    new_order = [name for name in after if name in before]
    if old_order != new_order:
        changes.append(dict(type="sheet_order_change", before=old_order, after=new_order,
                            evidence="common_worksheet_order", confidence="high"))
    for name in dict.fromkeys((*before, *after)):
        def emit(kind, *, evidence, confidence="high", **details):
            changes.append(dict(type=kind, sheet=name, evidence=evidence,
                                confidence=confidence, **details))

        if name not in before:
            emit("sheet_added", after=name, evidence="sheet_name")
        elif name not in after:
            emit("sheet_deleted", before=name, evidence="sheet_name")
        else:
            old, new = before[name], after[name]
            if old.state != new.state:
                emit("sheet_visibility_change", before=old.state, after=new.state,
                     evidence="worksheet_state")
            pairs = _column_pairs(old.headers, new.headers, emit)
            for col, target in pairs.items():
                old_header, new_header = old.headers[col], new.headers[target]
                if _is_formula(old_header) or _is_formula(new_header):
                    _compare_cell(old_header, new_header, before_cell=_address(col),
                                  after_cell=_address(target), evidence="header_position",
                                  confidence="low", emit=emit)
            alignment = _row_indexes(old, new, pairs, selectors, emit)
            if alignment is not None:
                _compare_rows(old, new, pairs, alignment, emit)
    return {"changes": changes, "unsupported": [
        "formula_cache", "external_refresh", "formatting", "charts", "pivot_tables",
        "macros", "restore", "formula_reference_equivalence", "chart_sheets",
        "row_order", "merged_cells", "defined_names", "tables", "sheet_rename_detection",
        "data_validation", "worksheet_protection", "workbook_settings", "external_links",
    ]}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before")
    parser.add_argument("after")
    parser.add_argument("--key", action="append", metavar="COL")
    parser.add_argument("--json", action="store_true", help="emit JSON (default)")
    args = parser.parse_args(argv)
    try:
        result = diff_workbooks(args.before, args.after, key_columns=args.key)
    except (OSError, ValueError, BadZipFile, InvalidFileException, ParseError, KeyError) as error:
        print(f"excel_diff: {error}", file=sys.stderr)
        return 2
    print(json.dumps(result, indent=2, allow_nan=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
