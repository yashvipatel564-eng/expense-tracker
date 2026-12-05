"""Zero-dependency Excel (.xlsx) database helper for the Expense Tracker."""

from __future__ import annotations

import datetime as _dt
import os
import re
import tempfile
import threading
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

CATEGORIES = ("Food", "Travel", "Shopping", "Bills", "Other")
HEADERS = ("ID", "Title", "Category", "Date", "Amount")

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

_XML_INVALID_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]")
_CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")

_LOCK = threading.Lock()


def _clean_xml_text(value: Any) -> str:
    return _XML_INVALID_RE.sub("", str(value))


def _col_index(col_letters: str) -> int:
    idx = 0
    for ch in col_letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _col_letter(index: int) -> str:
    n = index + 1
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def _inline_str_cell(ref: str, value: Any, style: int = 0) -> str:
    text = escape(_clean_xml_text(value))
    preserve = ' xml:space="preserve"' if (text.startswith(" ") or text.endswith(" ")) else ""
    s_attr = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t{preserve}>{text}</t></is></c>'


def _number_cell(ref: str, value: int | float, style: int = 0) -> str:
    s_attr = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s_attr}><v>{value}</v></c>'


def _formula_cell(ref: str, formula: str, cached_value: int | float, style: int = 0) -> str:
    s_attr = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s_attr}><f>{escape(formula)}</f><v>{cached_value}</v></c>'


def _build_expenses_sheet(expenses: list[dict[str, Any]]) -> str:
    rows_xml: list[str] = []

    header_cells = "".join(
        _inline_str_cell(f"{_col_letter(i)}1", name, style=1)
        for i, name in enumerate(HEADERS)
    )
    rows_xml.append(f'<row r="1" ht="24" customHeight="1">{header_cells}</row>')

    for idx, exp in enumerate(expenses, start=2):
        cells = [
            _number_cell(f"A{idx}", int(exp["id"])),
            _inline_str_cell(f"B{idx}", exp["title"]),
            _inline_str_cell(f"C{idx}", exp["category"]),
            _inline_str_cell(f"D{idx}", exp["date"]),
            _number_cell(f"E{idx}", float(exp["amount"]), style=2),
        ]
        rows_xml.append(f'<row r="{idx}">{"".join(cells)}</row>')

    max_row = max(len(expenses) + 1, 1)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{_MAIN_NS}">'
        f'<dimension ref="A1:E{max_row}"/>'
        "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>"
        "<sheetFormatPr defaultRowHeight=\"18\"/>"
        "<cols>"
        '<col min="1" max="1" width="16" customWidth="1"/>'
        '<col min="2" max="2" width="32" customWidth="1"/>'
        '<col min="3" max="3" width="14" customWidth="1"/>'
        '<col min="4" max="4" width="14" customWidth="1"/>'
        '<col min="5" max="5" width="16" customWidth="1"/>'
        "</cols>"
        f'<sheetData>{"".join(rows_xml)}</sheetData>'
        "</worksheet>"
    )


def _build_summary_sheet(expenses: list[dict[str, Any]]) -> str:
    rows_xml: list[str] = []
    h1 = _inline_str_cell("A1", "Category", style=1)
    h2 = _inline_str_cell("B1", "Total Spent", style=1)
    rows_xml.append(f'<row r="1" ht="24" customHeight="1">{h1}{h2}</row>')

    last_data_row = len(expenses) + 1
    cat_totals: dict[str, float] = {c: 0.0 for c in CATEGORIES}
    grand_total = 0.0
    for exp in expenses:
        amt = float(exp["amount"])
        grand_total += amt
        cat = str(exp.get("category", "Other"))
        cat_totals[cat] = cat_totals.get(cat, 0.0) + amt

    for row_num, cat in enumerate(CATEGORIES, start=2):
        c_cell = _inline_str_cell(f"A{row_num}", cat)
        if expenses:
            formula = f'SUMIF(Expenses!C2:C{last_data_row},"{cat}",Expenses!E2:E{last_data_row})'
            v_cell = _formula_cell(f"B{row_num}", formula, round(cat_totals.get(cat, 0.0), 2), style=2)
        else:
            v_cell = _number_cell(f"B{row_num}", 0, style=2)
        rows_xml.append(f'<row r="{row_num}">{c_cell}{v_cell}</row>')

    total_row = len(CATEGORIES) + 2
    t_label = _inline_str_cell(f"A{total_row}", "Grand Total", style=4)
    if expenses:
        t_formula = f"SUM(Expenses!E2:E{last_data_row})"
        t_val = _formula_cell(f"B{total_row}", t_formula, round(grand_total, 2), style=3)
    else:
        t_val = _number_cell(f"B{total_row}", 0, style=3)
    rows_xml.append(f'<row r="{total_row}">{t_label}{t_val}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{_MAIN_NS}">'
        f'<dimension ref="A1:B{total_row}"/>'
        "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>"
        "<sheetFormatPr defaultRowHeight=\"18\"/>"
        "<cols>"
        '<col min="1" max="1" width="18" customWidth="1"/>'
        '<col min="2" max="2" width="18" customWidth="1"/>'
        "</cols>"
        f'<sheetData>{"".join(rows_xml)}</sheetData>'
        "</worksheet>"
    )


_CONTENT_TYPES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    "</Types>"
)

_ROOT_RELS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<Relationships xmlns="{_PKG_REL_NS}">'
    f'<Relationship Id="rId1" Type="{_REL_NS}/officeDocument" Target="xl/workbook.xml"/>'
    "</Relationships>"
)

_WORKBOOK_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<workbook xmlns="{_MAIN_NS}" xmlns:r="{_REL_NS}">'
    "<sheets>"
    '<sheet name="Expenses" sheetId="1" r:id="rId1"/>'
    '<sheet name="Summary" sheetId="2" r:id="rId2"/>'
    "</sheets>"
    "</workbook>"
)

_WORKBOOK_RELS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<Relationships xmlns="{_PKG_REL_NS}">'
    f'<Relationship Id="rId1" Type="{_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>'
    f'<Relationship Id="rId2" Type="{_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>'
    f'<Relationship Id="rId3" Type="{_REL_NS}/styles" Target="styles.xml"/>'
    "</Relationships>"
)

_STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<styleSheet xmlns="{_MAIN_NS}">'
    '<numFmts count="1">'
    '<numFmt numFmtId="164" formatCode="&quot;₹&quot;#,##0.00"/>'
    "</numFmts>"
    '<fonts count="3">'
    '<font><sz val="11"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
    "</fonts>"
    '<fills count="4">'
    '<fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FF302B63"/></patternFill></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF3F4F6"/></patternFill></fill>'
    "</fills>"
    '<borders count="2">'
    "<border><left/><right/><top/><bottom/><diagonal/></border>"
    '<border><left/><right/><top/><bottom style="thin"><color rgb="FFD1D5DB"/></bottom><diagonal/></border>'
    "</borders>"
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="5">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="164" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
    "</cellXfs>"
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    "</styleSheet>"
)


def _normalize_date(raw: Any) -> str:
    if isinstance(raw, (int, float)) and raw > 1000:
        dt = _dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(raw))
        return dt.strftime("%Y-%m-%d")
    text = str(raw).strip()
    try:
        num = float(text)
        if num > 1000 and text.replace(".", "", 1).isdigit():
            dt = _dt.datetime(1899, 12, 30) + _dt.timedelta(days=num)
            return dt.strftime("%Y-%m-%d")
    except ValueError:
        pass
    return text


def _read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    ns = {"m": _MAIN_NS}
    strings: list[str] = []
    for si in root.findall("m:si", ns):
        parts = [t.text or "" for t in si.iter(f"{{{_MAIN_NS}}}t")]
        strings.append("".join(parts))
    return strings


def _find_expenses_sheet_path(zf: zipfile.ZipFile) -> str:
    names = set(zf.namelist())
    if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map: dict[str, str] = {}
        for rel in rels_root:
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if rid and target:
                clean_target = target.lstrip("/")
                if not clean_target.startswith("xl/"):
                    clean_target = f"xl/{clean_target}"
                rel_map[rid] = clean_target

        sheets = wb_root.findall(f".//{{{_MAIN_NS}}}sheet")
        for sheet in sheets:
            if sheet.attrib.get("name", "").strip().lower() == "expenses":
                rid = sheet.attrib.get(f"{{{_REL_NS}}}id")
                if rid and rid in rel_map and rel_map[rid] in names:
                    return rel_map[rid]
        if sheets:
            rid = sheets[0].attrib.get(f"{{{_REL_NS}}}id")
            if rid and rid in rel_map and rel_map[rid] in names:
                return rel_map[rid]

    if "xl/worksheets/sheet1.xml" in names:
        return "xl/worksheets/sheet1.xml"
    raise ValueError("No worksheet found in Excel file.")


def _extract_cell_value(cell: ET.Element, shared_strings: list[str]) -> Any:
    cell_type = cell.attrib.get("t", "")
    if cell_type == "inlineStr":
        return "".join(t.text or "" for t in cell.iter(f"{{{_MAIN_NS}}}t"))
    v_el = cell.find(f"{{{_MAIN_NS}}}v")
    if v_el is None or v_el.text is None:
        return ""
    raw = v_el.text
    if cell_type == "s":
        idx = int(raw)
        return shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
    if cell_type in ("str", "b", "e"):
        return raw
    try:
        num = float(raw)
        return int(num) if num.is_integer() else num
    except ValueError:
        return raw


def write_expenses_xlsx(path: Path, expenses: list[dict[str, Any]]) -> None:
    """Write all expenses to an .xlsx workbook atomically."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".expenses_", suffix=".xlsx", dir=str(path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", _CONTENT_TYPES_XML)
            zf.writestr("_rels/.rels", _ROOT_RELS_XML)
            zf.writestr("xl/workbook.xml", _WORKBOOK_XML)
            zf.writestr("xl/_rels/workbook.xml.rels", _WORKBOOK_RELS_XML)
            zf.writestr("xl/styles.xml", _STYLES_XML)
            zf.writestr("xl/worksheets/sheet1.xml", _build_expenses_sheet(expenses))
            zf.writestr("xl/worksheets/sheet2.xml", _build_summary_sheet(expenses))
        os.replace(tmp_path, path)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def read_expenses_xlsx(path: Path) -> list[dict[str, Any]]:
    """Read expenses from an .xlsx workbook. Creates an empty sheet if missing."""
    if not path.exists():
        write_expenses_xlsx(path, [])
        return []

    with zipfile.ZipFile(path, "r") as zf:
        shared_strings = _read_shared_strings(zf)
        sheet_path = _find_expenses_sheet_path(zf)
        sheet_root = ET.fromstring(zf.read(sheet_path))

    expenses: list[dict[str, Any]] = []
    sheet_data = sheet_root.find(f"{{{_MAIN_NS}}}sheetData")
    if sheet_data is None:
        return expenses

    for row_idx, row in enumerate(sheet_data.findall(f"{{{_MAIN_NS}}}row")):
        values: dict[int, Any] = {}
        fallback_col = 0
        for cell in row.findall(f"{{{_MAIN_NS}}}c"):
            ref = cell.attrib.get("r", "")
            m = _CELL_REF_RE.match(ref)
            col = _col_index(m.group(1)) if m else fallback_col
            fallback_col = col + 1
            values[col] = _extract_cell_value(cell, shared_strings)

        if not values:
            continue

        # Support either (ID, Title, Category, Date, Amount) or 4-col (Title, Category, Date, Amount)
        first_str = str(values.get(0, "")).strip().lower()
        second_str = str(values.get(1, "")).strip().lower()
        if row_idx == 0 and first_str in ("id", "title"):
            continue

        if first_str == "total" or second_str == "total":
            continue

        if 4 in values and str(values.get(0, "")).strip() != "":
            raw_id = values.get(0)
            title = str(values.get(1, "")).strip()
            category = str(values.get(2, "Other")).strip() or "Other"
            date = _normalize_date(values.get(3, ""))
            raw_amount = values.get(4, 0)
        else:
            raw_id = row_idx + 1
            title = str(values.get(0, "")).strip()
            category = str(values.get(1, "Other")).strip() or "Other"
            date = _normalize_date(values.get(2, ""))
            raw_amount = values.get(3, 0)

        if not title:
            continue

        try:
            amount = float(raw_amount)
        except (TypeError, ValueError):
            continue

        if amount <= 0:
            continue

        try:
            exp_id = int(float(raw_id))
        except (TypeError, ValueError):
            exp_id = row_idx + 1

        expenses.append(
            {
                "id": exp_id,
                "title": title,
                "category": category if category in CATEGORIES else "Other",
                "date": date,
                "amount": int(amount) if amount.is_integer() else round(amount, 2),
            }
        )

    return expenses


def load_all(path: Path) -> list[dict[str, Any]]:
    with _LOCK:
        return read_expenses_xlsx(path)


def add_expense(path: Path, item: dict[str, Any]) -> list[dict[str, Any]]:
    with _LOCK:
        expenses = read_expenses_xlsx(path)
        expenses.append(item)
        write_expenses_xlsx(path, expenses)
        return expenses


def delete_expense(path: Path, expense_id: int) -> list[dict[str, Any]]:
    with _LOCK:
        expenses = read_expenses_xlsx(path)
        updated = [exp for exp in expenses if int(exp["id"]) != expense_id]
        write_expenses_xlsx(path, updated)
        return updated


def replace_all(path: Path, expenses: list[dict[str, Any]]) -> list[dict[str, Any]]:
    with _LOCK:
        write_expenses_xlsx(path, expenses)
        return expenses
