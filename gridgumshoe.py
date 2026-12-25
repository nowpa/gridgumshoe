#!/usr/bin/env python3
"""GridGumshoe — spreadsheet health checks with zero dependencies.

Reads .csv, .xlsx and .xlsm files (Python standard library only) and reports:
formula errors, broken and circular references, external workbook
links, totals that do not add up, magic numbers hard-coded inside
formulas, hidden rows/columns/sheets, and numbers stored as text.

Exit code is 1 when findings at or above --fail-on severity exist
(default: warning), 0 when clean, 2 on usage / unreadable input.
"""
from __future__ import annotations

import argparse
import codecs
import csv
import json
import math
import re
import signal
import sys
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree

__version__ = "0.1.0"

ERROR_TOKENS = ("#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!",
                "#N/A", "#NULL!", "#GETTING_DATA", "#SPILL!",
                "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!",
                "#BUSY!", "#PYTHON!", "#UNKNOWN!")
# Real sheets rarely label a total with the bare word "Total":
# "Total:", "Total Amount", "Grand Total ($)" and "Amount Total"
# are at least as common, and missing the label means a wrong
# total checks clean. Keep the match label-shaped (optional
# amount/sum/value suffix, optional parenthetical, optional
# colon) so prose like "Total items shipped yesterday" in a
# notes column is not mistaken for a total row.
TOTAL_LABEL = re.compile(
    r"^(?:(?:grand|net|gross)[\s-]*)?(?:sub[\s-]*)?totals?"
    r"(?:\s+(?:amount|sum|value|cost|price|due|payable))?"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    r"|^(?:amount\s+total|sum)"
    r"(?:\s+(?:amount|sum|value|cost|price|due|payable))?"
    r"(?:\s*\([^)]*\))?\s*[:：]?\s*$"
    # Chinese labels must be the whole label (optionally with
    # 金額/數/值, a parenthetical, or a colon): 小計畫 (a small
    # plan) and 合計方式說明 (how the total is computed) are prose.
    # 總金額/總額 and simplified 总计/总金额/合计/小计 are equally
    # common in real exports.
    r"|^(?:淨)?(?:合計|總計|小計|总计|合计|小计)(?:金額|金额|數|数|值)?"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$"
    r"|^(?:總金額|总金额|總額|总额)"
    r"(?:\s*(?:\([^)]*\)|（[^）]*）))?\s*[:：]?\s*$",
    re.IGNORECASE)
CELL_REF = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)", re.IGNORECASE)
RANGE_REF = re.compile(
    r"(?:'[^']+'|[A-Za-z0-9_]+)?!?\$?([A-Z]{1,3})\$?(\d+)"
    r"(?::\$?([A-Z]{1,3})\$?(\d+))?")
AGGREGATE = re.compile(
    r"\b(SUM|AVERAGE|COUNT|MIN|MAX)\s*\(\s*"
    r"(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)\s*\)",
    re.IGNORECASE)


def col_to_num(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def coord(row: int, col: int) -> str:
    return f"{num_to_col(col)}{row}"


_CURRENCY = (r"(?:NT\$|HK\$|US\$|AU\$|CA\$|R\$|[$\u20ac\u00a3\u00a5"
             r"\uffe5\u20b9\u20a9\u20bd\u20ba]|USD|EUR|GBP|JPY|TWD|CNY|"
             r"HKD|AUD|CAD|CHF|PLN|SGD|NZD|SEK|NOK|DKK|ZAR|INR|KRW|"
             r"THB|MYR|IDR|PHP|VND|AED|SAR|ILS|TRY|RUB|UAH|CZK|HUF|"
             r"ISK|RON|BGN|z\u0142|K\u010d|Ft|kr|"
             r"\u5143|\u5713|\u5186|\uc6d0)")
_CURRENCY_PREFIX = re.compile(r"^" + _CURRENCY + r"\s*", re.IGNORECASE)
_CURRENCY_SUFFIX = re.compile(r"\s*" + _CURRENCY + r"$", re.IGNORECASE)


def parse_number(value, decimal_comma: bool = False) -> float | None:
    """Return float for numeric cells / numeric-looking strings, else None.

    Money as people actually write it must count: "$1,200",
    "NT$1,200", "1,200 USD", accounting negatives "(1,200)" and
    trailing-minus "1,200-" are numbers in every spreadsheet, and
    treating them as text makes a wrong labelled total check
    clean because none of its inputs were recognised.
    """
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value) if math.isfinite(value) else None
    if not isinstance(value, str):
        return None
    s = value.strip()
    # Full-width digits/punctuation from CJK input methods.
    s = s.translate({0xFF10 + i: str(i) for i in range(10)} | {
        0xFF0C: ",", 0xFF0E: ".", 0xFF04: "$", 0xFF05: "%"})
    if not s or "_" in s:
        return None  # 1_200 is an identifier, not a number here
    frac = re.fullmatch(r"([+-]?\d+)\s+(\d+)/(\d+)|([+-]?\d+)/(\d+)", s)
    if frac:
        if frac.group(3):
            whole, num, den = (int(frac.group(1)), int(frac.group(2)),
                               int(frac.group(3)))
            return whole + (num / den if whole >= 0 else -num / den) \
                if den else None
        return int(frac.group(4)) / int(frac.group(5)) \
            if int(frac.group(5)) else None
    negative = False
    percent = False
    had_currency = False
    # Peel wrappers in any order: -$, $-, ($1,200), 1,200-, 12.5%.
    for _ in range(6):
        if had_currency and s in ("-", "—", "–"):
            return 0.0  # accounting zero: "$-" is zero, not missing
        if s.startswith("(") and s.endswith(")") and any(
                ch.isdigit() for ch in s):
            negative = True
            s = s[1:-1].strip()
        elif s.endswith("%"):
            percent = True
            s = s[:-1].strip()
        elif s.startswith("%") and any(ch.isdigit() for ch in s):
            # Turkish style writes the percent sign first: %12,5.
            percent = True
            s = s[1:].strip()
        elif s.endswith("-") and len(s) > 1 and any(
                ch.isdigit() for ch in s):
            negative = True
            s = s[:-1].strip()
        elif s.startswith("+"):
            s = s[1:].strip()
        elif s.startswith("-"):
            negative = not negative
            s = s[1:].strip()
        elif _CURRENCY_PREFIX.match(s):
            had_currency = True
            s = _CURRENCY_PREFIX.sub("", s, count=1).strip()
        elif _CURRENCY_SUFFIX.search(s) and any(
                ch.isdigit() for ch in s):
            had_currency = True
            s = _CURRENCY_SUFFIX.sub("", s, count=1).strip()
        else:
            break
    if had_currency and s in ("-", "—", "–"):
        return 0.0  # accounting zero: "$-" is zero, not missing
    # Space/apostrophe thousands grouping: 1 200.50, 1'200.50.
    if re.fullmatch(r"\d{1,3}(?:[ \u00a0\u202f']\d{3})+"
                    r"(?:[.,]\d+)?", s):
        s = re.sub(r"[ \u00a0\u202f']", "", s)
    if decimal_comma and "," in s:
        # ';'-delimited files come from locales where the comma is
        # the decimal mark and '.' groups thousands: 1.200,50 is
        # 1200.50, not 1.20050. Only rewrite when a comma is
        # present; a bare 1.200 stays 1.2 (ambiguous).
        if re.fullmatch(r"\d{1,3}(\.\d{3})+,\d+|\d+,\d+", s):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    else:
        s = s.replace(",", "")
    try:
        number = float(s)
    except ValueError:
        return None
    # 'nan'/'inf' in a CSV are text, not numbers: letting them
    # into a sum poisons the verdict ("add up to nan") or, for
    # inf == inf, manufactures a clean report.
    if not math.isfinite(number):
        return None
    if negative:
        number = -number
    return number / 100.0 if percent else number


def currency_of(value) -> str | None:
    """Currency marker in a money string, for mixed-currency checks."""
    if not isinstance(value, str):
        return None
    match = _CURRENCY_PREFIX.match(value.strip().lstrip("+-(")) or \
        _CURRENCY_SUFFIX.search(value.strip())
    return match.group(0).strip().upper() if match else None

@dataclass
class Cell:
    row: int
    col: int
    value: object = None          # cached / literal value
    formula: str | None = None    # without leading '='
    is_text: bool = False         # stored as text in the file
    decimal_comma: bool = False   # ';' CSV: 1.200,50 means 1200.50
    is_error: bool = False        # xlsx t="e": a real error value
    hidden_format: bool = False   # number format ;;; hides display

    @property
    def ref(self) -> str:
        return coord(self.row, self.col)

    @property
    def number(self) -> float | None:
        return parse_number(self.value, self.decimal_comma)


@dataclass
class Sheet:
    name: str
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[int] = field(default_factory=set)
    all_text: bool = False  # CSV: every cell is text by construction
    decimal_comma: bool = False
    hidden: bool = False  # worksheet state hidden/veryHidden
    defined_names: dict = field(default_factory=dict)
    tables: dict = field(default_factory=dict)

    def add(self, cell: Cell) -> None:
        self.cells[(cell.row, cell.col)] = cell

    def get(self, row: int, col: int) -> Cell | None:
        return self.cells.get((row, col))

    @property
    def max_row(self) -> int:
        return max((r for r, _ in self.cells), default=0)

    @property
    def max_col(self) -> int:
        return max((c for _, c in self.cells), default=0)


@dataclass
class Finding:
    severity: str   # "error" | "warning"
    code: str
    sheet: str
    cell: str
    message: str

    def as_dict(self) -> dict:
        return {"severity": self.severity, "code": self.code,
                "sheet": self.sheet, "cell": self.cell,
                "message": self.message}


# ---------------------------------------------------------------- loading

def _decode_csv(raw: bytes) -> str:
    # Excel "Unicode Text" export is UTF-16 with a BOM; decoding it
    # as Big5/latin-1 yields mojibake with no recognisable totals,
    # i.e. a false "clean" report on a file never actually read.
    for bom, encoding in ((codecs.BOM_UTF32_LE, "utf-32"),
                          (codecs.BOM_UTF32_BE, "utf-32"),
                          (codecs.BOM_UTF16_LE, "utf-16"),
                          (codecs.BOM_UTF16_BE, "utf-16")):
        if raw.startswith(bom):
            return raw.decode(encoding)
    # Excel on a Traditional-Chinese Windows writes CSV in Big5/CP950,
    # not UTF-8; refusing those files makes the tool useless there.
    for encoding in ("utf-8-sig", "cp950", "cp1252"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")  # never fails; last resort


def _csv_delimiter(text: str) -> str:
    # European Excel exports use ';' (comma is the decimal mark),
    # some tools emit TSV or pipe-delimited files. Sniff several
    # lines, not just the first (a title line has no delimiter),
    # blank quoted fields first (a note column full of "x;y" must
    # not outvote the commas), and compare candidates by how many
    # lines share a consistent count -- an unquoted semicolon in a
    # note must not hijack a comma file either.
    lines = [re.sub(r'"(?:[^"]|"")*"', '""', ln)
             for ln in text.splitlines() if ln.strip()][:20]
    if not lines:
        return ","
    best, best_key = ",", (-1, -1)
    for priority, delim in enumerate((",", "|", "\t", ";")):
        counts = [ln.count(delim) for ln in lines]
        present = [c for c in counts if c]
        if not present:
            continue
        mode = max(set(present), key=present.count)
        hits = present.count(mode)
        key = (hits, priority)
        if hits >= max(1, len(lines) // 2) and key > best_key:
            best, best_key = delim, key
    return best

def load_csv(path: Path) -> list[Sheet]:
    raw_bytes = path.read_bytes()
    # A renamed .xlsx/.xls read as text is mojibake that checks
    # "clean" without a single cell being understood. Fail loudly.
    if raw_bytes.startswith(b"PK\x03\x04"):
        raise ValueError("this is a zip-based spreadsheet (.xlsx) "
                         "with a .csv name; rename it to .xlsx")
    if raw_bytes.startswith(b"\xd0\xcf\x11\xe0"):
        raise ValueError("this is a legacy .xls spreadsheet with a "
                         ".csv name; .xls is not supported, save as "
                         ".xlsx or .csv")
    if b"\x00" in raw_bytes and not raw_bytes.startswith(
            (codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE,
             codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE)):
        raise ValueError("file contains NUL bytes; it is not a "
                         "text CSV (binary or corrupt export?)")
    text = _decode_csv(raw_bytes)
    delimiter = _csv_delimiter(text)
    sheet = Sheet(path.stem, all_text=True,
                  decimal_comma=(delimiter == ";"))
    # A cell holding a JSON blob or long note easily exceeds the csv
    # module's 128 KiB default field limit; that is a legal file,
    # not a reason to refuse the whole check.
    limit = sys.maxsize
    while True:
        try:
            csv.field_size_limit(limit)
            break
        except OverflowError:  # 32-bit / Windows C long
            limit //= 10
    rows = csv.reader(text.splitlines(), delimiter=delimiter,
                      strict=True)  # unclosed quotes are corrupt, not clean
    for r, row in enumerate(rows, start=1):
        for c, raw in enumerate(row, start=1):
            if raw == "":
                continue
            if raw.startswith("="):
                sheet.add(Cell(r, c, formula=raw[1:]))
            else:
                sheet.add(Cell(r, c, value=raw, is_text=True,
                               decimal_comma=sheet.decimal_comma))
    return [sheet]


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _children(elem, name: str):
    return [e for e in elem if _local(e.tag) == name]


def _find(elem, name: str):
    for e in elem.iter():
        if _local(e.tag) == name:
            return e
    return None



def _scrub_strings(formula: str) -> str:
    """Blank out "..." string literals (with "" escapes).

    Text a formula merely displays -- ="see #REF! /0" -- is not a
    broken reference or a division, and SUM(...) inside a string
    must not be re-evaluated against the cached value.
    """
    return re.sub(r'"(?:[^"]|"")*"', '""', formula)


_REF_TOKEN = re.compile(
    r"(?<![A-Za-z0-9_!.\'])"
    r"(?:\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?"
    r"|\$?([A-Z]{1,3}):\$?([A-Z]{1,3})"
    r"|\$?(\d+):\$?(\d+))(?![A-Za-z0-9_(])",
    re.IGNORECASE)


def _ref_bounds(match) -> tuple[int, int, int, int]:
    """(row_lo, row_hi, col_lo, col_hi) for a _REF_TOKEN match."""
    g = match.groups()
    if g[0]:  # cell or cell:cell
        c1, r1 = col_to_num(g[0]), int(g[1])
        c2 = col_to_num(g[2]) if g[2] else c1
        r2 = int(g[3]) if g[3] else r1
    elif g[4]:  # whole column A:A
        c1, c2 = col_to_num(g[4]), col_to_num(g[5])
        r1, r2 = 1, 1048576
    else:  # whole row 1:1
        r1, r2 = int(g[6]), int(g[7])
        c1, c2 = 1, 16384
    return min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)


def _translate_formula(formula: str, d_row: int, d_col: int) -> str:
    """Shift relative references, as Excel does for shared formulas."""
    def shift(match):
        text = match.group(0)
        if ":" in text and not any(ch.isdigit() for ch in text):
            def col_shift(m):
                dollar, letters = m.groups()
                col = col_to_num(letters) if dollar else \
                    col_to_num(letters) + d_col
                return f"{dollar}{num_to_col(col)}" if col >= 1 else "#REF!"
            return re.sub(r"(\$?)([A-Z]{1,3})", col_shift, text,
                          flags=re.IGNORECASE)
        if re.fullmatch(r"\$?\d+:\$?\d+", text):
            def row_shift(m):
                dollar, row = m.groups()
                new = int(row) if dollar else int(row) + d_row
                return f"{dollar}{new}" if new >= 1 else "#REF!"
            return re.sub(r"(\$?)(\d+)", row_shift, text)
        def one(m):
            col_dollar, letters, row_dollar, row = m.groups()
            col = col_to_num(letters)
            if not col_dollar:
                col += d_col
            new_row = int(row) if row_dollar else int(row) + d_row
            if col < 1 or new_row < 1:
                return "#REF!"
            return f"{col_dollar}{num_to_col(col)}{row_dollar}{new_row}"
        return re.sub(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", one, text,
                      flags=re.IGNORECASE)
    scrubbed_parts = re.split(r'("(?:[^"]|"")*")', formula)
    for i, part in enumerate(scrubbed_parts):
        if i % 2 == 0:
            scrubbed_parts[i] = _REF_TOKEN.sub(shift, part)
    return "".join(scrubbed_parts)



def _sheet_tables(zf, names, sheet_part):
    """Excel tables on one sheet: name -> (bounds, [column names],
    totals_row_count). Structured references like Table1[Amount]
    in aggregates resolve through this instead of checking clean
    because the argument was not a plain range."""
    tables = {}
    rels_part = (sheet_part.rsplit("/", 1)[0] + "/_rels/"
                 + sheet_part.rsplit("/", 1)[1] + ".rels")
    targets = []
    if rels_part in names:
        rel_root = ElementTree.fromstring(zf.read(rels_part))
        for rel in rel_root:
            target = rel.get("Target", "")
            if "tables/" in target:
                part = target.lstrip("/")
                if not part.startswith("xl/"):
                    part = "xl/" + part.replace("../", "")
                targets.append(part)
    for part in targets:
        if part not in names:
            continue
        root = ElementTree.fromstring(zf.read(part))
        ref = root.get("ref", "")
        m = _REF_TOKEN.fullmatch(ref)
        if not m:
            continue
        columns = []
        cols_elem = _find(root, "tableColumns")
        if cols_elem is not None:
            columns = [c.get("name", "")
                       for c in _children(cols_elem, "tableColumn")]
        for key in (root.get("name"), root.get("displayName")):
            if key:
                tables[key.casefold()] = (
                    _ref_bounds(m), columns,
                    int(root.get("totalsRowCount", 0) or 0))
    return tables

def load_xlsx(path: Path) -> list[Sheet]:
    try:
        # Closed explicitly: on Windows an open zip locks the file
        # and callers cannot delete or replace it afterwards.
        with zipfile.ZipFile(path) as zf:
            return _load_xlsx(zf, path)
    except zipfile.BadZipFile as exc:
        raise ValueError(f"not a valid .xlsx file: {path}") from exc


def _load_xlsx(zf, path: Path) -> list[Sheet]:
    names = set(zf.namelist())

    shared: list[str] = []
    if "xl/sharedStrings.xml" in names:
        root = ElementTree.fromstring(zf.read("xl/sharedStrings.xml"))
        for si in _children(root, "si"):
            shared.append("".join(t.text or "" for t in si.iter()
                                  if _local(t.tag) == "t"))

    # sheet name -> worksheet part, via workbook.xml + rels
    wb = ElementTree.fromstring(zf.read("xl/workbook.xml"))
    rels = {}
    if "xl/_rels/workbook.xml.rels" in names:
        rel_root = ElementTree.fromstring(
            zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rel_root:
            rels[rel.get("Id")] = rel.get("Target", "")
    sheets_meta = []
    for sh in wb.iter():
        if _local(sh.tag) != "sheet":
            continue
        rid = next((v for k, v in sh.attrib.items()
                    if _local(k) == "id"), None)
        target = rels.get(rid, "")
        part = target.lstrip("/")
        if not part.startswith("xl/"):
            part = "xl/" + part
        sheets_meta.append((sh.get("name", "Sheet"), part,
                            sh.get("state", "visible")))

    defined_names = {}
    for dn in wb.iter():
        if _local(dn.tag) == "definedName" and dn.get("name") and dn.text:
            defined_names[dn.get("name").casefold()] = dn.text.strip()
    # Number formats that hide the display entirely (;;;) let a
    # value feed totals while looking like an empty cell.
    hidden_format_styles = set()
    if "xl/styles.xml" in names:
        styles = ElementTree.fromstring(zf.read("xl/styles.xml"))
        formats = {}
        for nf in styles.iter():
            if _local(nf.tag) == "numFmt":
                formats[nf.get("numFmtId")] = nf.get("formatCode", "")
        xfs = _find(styles, "cellXfs")
        if xfs is not None:
            for i, xf in enumerate(_children(xfs, "xf")):
                code = formats.get(xf.get("numFmtId"), "")
                if re.fullmatch(r";+", code.strip()):
                    hidden_format_styles.add(i)
    sheets = []
    for name, part, state in sheets_meta:
        if part not in names:
            # A workbook that lists a sheet whose part is missing
            # was not fully read; never report it clean.
            raise ValueError(
                f"worksheet '{name}' is listed in the workbook but "
                f"its part {part} is missing from the file")
        sheet = Sheet(name, hidden=state in ("hidden", "veryHidden"),
                      defined_names=defined_names)
        sheet.tables = _sheet_tables(zf, names, part)
        root = ElementTree.fromstring(zf.read(part))
        cols = _find(root, "cols")
        if cols is not None:
            for col in _children(cols, "col"):
                if col.get("hidden") in ("1", "true"):
                    for n in range(int(col.get("min", 1)),
                                   int(col.get("max", 1)) + 1):
                        sheet.hidden_cols.add(n)
        shared_masters: dict[str, tuple[str, int, int]] = {}
        shared_followers: list[tuple[Cell, str]] = []
        data = _find(root, "sheetData")
        if data is None:
            sheets.append(sheet)
            continue
        next_row = 1
        for row_elem in _children(data, "row"):
            row_no = int(row_elem.get("r", next_row))
            next_row = row_no + 1
            if row_elem.get("hidden") in ("1", "true"):
                sheet.hidden_rows.add(row_no)
            next_col = 1
            for c_elem in _children(row_elem, "c"):
                ref = c_elem.get("r", "")
                m = CELL_REF.fullmatch(ref)
                if m:
                    col, row = col_to_num(m.group(1)), int(m.group(2))
                else:
                    # Some generators omit r; position is then the
                    # order within the row. Skipping these cells
                    # would report an unread sheet as clean.
                    col, row = next_col, row_no
                next_col = col + 1
                cell_type = c_elem.get("t")
                formula_elem = next(iter(_children(c_elem, "f")), None)
                value_elem = next(iter(_children(c_elem, "v")), None)
                formula = formula_elem.text if formula_elem is not None else None
                shared_si = None
                if formula_elem is not None and \
                        formula_elem.get("t") == "shared":
                    shared_si = formula_elem.get("si", "")
                    if formula:
                        shared_masters[shared_si] = (formula, row, col)
                raw = value_elem.text if value_elem is not None else None
                value: object = None
                is_text = False
                if cell_type == "s" and raw is not None:
                    idx = int(raw)
                    value = shared[idx] if 0 <= idx < len(shared) else ""
                    is_text = True
                elif cell_type == "inlineStr":
                    is_elem = next(iter(_children(c_elem, "is")), None)
                    value = "".join(t.text or "" for t in is_elem.iter()
                                    if _local(t.tag) == "t") if is_elem is not None else ""
                    is_text = True
                elif cell_type == "b":
                    value = raw in ("1", "true")  # logical; SUM skips it
                elif cell_type == "e":
                    value = raw  # e.g. #DIV/0!
                elif cell_type == "str":
                    value = raw
                    is_text = True
                elif raw is not None:
                    value = parse_number(raw)
                    if value is None:
                        value = raw
                if value is None and formula is None and shared_si is None:
                    continue
                style = c_elem.get("s")
                cell = Cell(row, col, value=value, formula=formula,
                            is_text=is_text,
                            is_error=(cell_type == "e"),
                            hidden_format=(
                                style is not None and style.isdigit()
                                and int(style) in hidden_format_styles))
                sheet.add(cell)
                if shared_si is not None and not formula:
                    # Excel writes the formula once (the master) and
                    # leaves follower cells empty; without translating
                    # it, every follower escapes every formula check.
                    shared_followers.append((cell, shared_si))
        for cell, si in shared_followers:
            master = shared_masters.get(si)
            if master:
                text, m_row, m_col = master
                cell.formula = _translate_formula(
                    text, cell.row - m_row, cell.col - m_col)
        sheets.append(sheet)
    if not sheets:
        raise ValueError(f"no worksheets found in {path}")
    return sheets


def load(path: Path) -> list[Sheet]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return load_csv(path)
    if suffix in (".xlsx", ".xlsm"):
        return load_xlsx(path)
    hint = ""
    if suffix in (".tsv", ".txt"):
        # The delimiter is sniffed, so the same bytes check fine
        # under a .csv name; say so instead of a dead end.
        hint = ("; tab-delimited data is read when the file is "
                "named .csv")
    raise ValueError(f"unsupported file type '{suffix}' "
                     f"(use .csv, .xlsx or .xlsm){hint}")


# ---------------------------------------------------------------- checks

def _range_bounds(ref: str):
    """(row_lo, row_hi, col_lo, col_hi) for a range ref, else None.

    Bounds only — never enumerate the rectangle. A stray value in
    XFD1048576 or a SUM over the whole grid makes the rectangle
    ~17 billion cells; checks must iterate cells that exist.
    """
    m = RANGE_REF.fullmatch(ref.strip())
    if not m:
        return None
    c1, r1 = col_to_num(m.group(1)), int(m.group(2))
    c2 = col_to_num(m.group(3)) if m.group(3) else c1
    r2 = int(m.group(4)) if m.group(4) else r1
    return min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)


def _aggregate(fn: str, numbers: list[float]) -> float | None:
    if fn == "COUNT":
        return float(len(numbers))
    if not numbers:
        # Excel: SUM/MIN/MAX over no numbers is 0 (a cached 999 is
        # stale), AVERAGE over no numbers is #DIV/0!, not a number.
        return 0.0 if fn in ("SUM", "MIN", "MAX") else None
    if fn == "SUM":
        return sum(numbers)
    if fn == "AVERAGE":
        return sum(numbers) / len(numbers)
    if fn == "MIN":
        return min(numbers)
    if fn == "MAX":
        return max(numbers)
    return None


def _close(a: float, b: float) -> bool:
    return abs(a - b) <= max(0.01, 1e-9 * max(abs(a), abs(b)))


# Argument positions (0-based) whose numeric literal is structure,
# not a magic business number: ROUND(x, 2) places, LEFT(s, 3)
# length, INDEX(range, 2) position, DATE(2024, 1, 1) components,
# VLOOKUP(..., 2, FALSE) column index. Warning on these teaches
# users to ignore the warning that matters.
_STRUCTURAL_ARGS = {
    "ROUND": {1}, "ROUNDUP": {1}, "ROUNDDOWN": {1}, "TRUNC": {1},
    "LEFT": {1}, "RIGHT": {1}, "MID": {1, 2},
    "INDEX": {1, 2}, "DATE": {0, 1, 2}, "TIME": {0, 1, 2},
    "VLOOKUP": {2}, "HLOOKUP": {2},
}
_FUNC_CALL = re.compile(r"\b([A-Z][A-Z0-9.]*)\s*\(", re.IGNORECASE)
_SHEET_QUALIFIER = re.compile(r"(?:'(?:[^']|'')+'|[^\s!]+)!")


def _blank_structural(formula: str) -> str:
    chars = list(formula)
    for match in _FUNC_CALL.finditer(formula):
        positions = _STRUCTURAL_ARGS.get(match.group(1).upper())
        if not positions:
            continue
        depth = 0
        end = None
        for i in range(match.end() - 1, len(formula)):
            if formula[i] == "(":
                depth += 1
            elif formula[i] == ")":
                depth -= 1
                if depth == 0:
                    end = i
                    break
        if end is None:
            continue
        args_text = formula[match.end():end]
        spans, depth, start = [], 0, 0
        for i, ch in enumerate(args_text):
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch in ",;" and depth == 0:
                spans.append((start, i))
                start = i + 1
        spans.append((start, len(args_text)))
        for pos, (a, b) in enumerate(spans):
            if pos in positions and re.fullmatch(
                    r"\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)\s*",
                    args_text[a:b]):
                for i in range(match.end() + a, match.end() + b):
                    chars[i] = " "
    return "".join(chars)


def _magic_numbers(formula: str, decimal_comma: bool = False) -> list[str]:
    """Numeric literals in a formula, ignoring cell refs and strings."""
    scrubbed = _scrub_strings(formula)
    if decimal_comma:
        # ';' files write =B1*0,9; read the decimal comma as a
        # point or the magic number reported is "9", not "0.9".
        scrubbed = re.sub(r"(\d),(\d)", r"\1.\2", scrubbed)
    # Sheet qualifiers are names, not numbers: 'My Sheet 2024'!A1
    # and Sheet2024!A1 hard-code nothing.
    scrubbed = _SHEET_QUALIFIER.sub("", scrubbed)
    scrubbed = _blank_structural(scrubbed)
    # An exponent is structure too: =A1^2, =A1^0.5.
    scrubbed = re.sub(r"\^\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)",
                      "^", scrubbed)
    # Protect scientific notation (1e3) before cell refs are removed,
    # or the "E3" half is mistaken for a reference and 1e3 vanishes.
    protected: list[str] = []

    def keep(match):
        protected.append(match.group(0))
        return f"\x00{len(protected) - 1}\x00"

    scrubbed = re.sub(r"(?<![\w.])(?:\d+(?:\.\d*)?|\.\d+)[eE][+-]?\d+",
                      keep, scrubbed)
    scrubbed = CELL_REF.sub("", scrubbed)
    scrubbed = re.sub(r"[A-Za-z_][A-Za-z0-9_.]*", "", scrubbed)
    found = re.findall(r"(?<![\w.])(?:\d+(?:\.\d*)?|\.\d+)", scrubbed)
    found += protected
    return [n for n in found if float(n) not in (0.0, 1.0)]

_AGG_CALL = re.compile(r"\b(SUM|AVERAGE|COUNT|MIN|MAX)\s*\(", re.IGNORECASE)
_ARG_REF = re.compile(
    r"^(?:('(?:[^']|'')+'|[^\s!]+)!)?"
    r"(\$?[A-Z]{1,3}\$?\d+(?:\s*:\s*\$?[A-Z]{1,3}\$?\d+)?"
    r"|\$?[A-Z]{1,3}\s*:\s*\$?[A-Z]{1,3}|\$?\d+\s*:\s*\$?\d+)$",
    re.IGNORECASE)


def _aggregate_calls(formula: str):
    """Yield (fn, args_text, start, end) for aggregate calls.

    String literals are blanked first, so ="SUM(A1:A9)" is text,
    not a call. Parentheses are matched, so nested calls in an
    argument do not truncate the argument list.
    """
    scrubbed = _scrub_strings(formula)
    for match in _AGG_CALL.finditer(scrubbed):
        depth = 0
        for i in range(match.end() - 1, len(scrubbed)):
            if scrubbed[i] == "(":
                depth += 1
            elif scrubbed[i] == ")":
                depth -= 1
                if depth == 0:
                    yield (match.group(1).upper(),
                           scrubbed[match.end():i],
                           match.start(), i + 1)
                    break


def _split_args(args_text: str) -> list[str]:
    args, depth, current = [], 0, ""
    for ch in args_text:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        if ch in ",;" and depth == 0:
            args.append(current)
            current = ""
        else:
            current += ch
    if current.strip():
        args.append(current)
    return [a.strip() for a in args]


def _arg_bounds(arg: str, sheet=None):
    """Bounds for one aggregate argument, or None if not resolvable
    to a same-sheet range (cross-sheet and computed arguments are
    not re-evaluated rather than guessed at). A qualifier naming
    this very sheet (SUM(Data!A1:A2) on Data) is same-sheet, and
    defined names / table columns resolve to their ranges."""
    sheet_name = sheet.name if sheet is not None else ""
    arg = arg.strip()
    while arg.startswith("(") and arg.endswith(")"):
        arg = arg[1:-1].strip()
    match = _ARG_REF.match(arg)
    if match:
        qualifier = match.group(1)
        if qualifier:
            name = qualifier[1:-1].replace("''", "'") \
                if qualifier.startswith("'") else qualifier
            if name.casefold() != sheet_name.casefold():
                return None
        ref = _REF_TOKEN.fullmatch(
            re.sub(r"\s+", "", match.group(2)))
        return _ref_bounds(ref) if ref else None
    if sheet is None:
        return None
    # Defined name: SUM(Sales) where Sales = Data!$A$1:$A$2.
    target = sheet.defined_names.get(arg.casefold())
    if target:
        return _arg_bounds(target, sheet)
    # Structured reference: SUM(Table1[Amount]) / Table1[[#Data],[Amount]]
    table_match = re.fullmatch(
        r"([A-Za-z_][A-Za-z0-9_.]*)\[(?:\[#Data\],)?\[?([^\[\]]+)\]?\]",
        arg)
    if table_match:
        table = sheet.tables.get(table_match.group(1).casefold())
        if table:
            (r_lo, r_hi, c_lo, c_hi), columns, totals = table
            column = table_match.group(2).strip()
            if column == "#Data":
                return (r_lo + 1, r_hi - totals, c_lo, c_hi)
            names = [c.casefold() for c in columns]
            if column.casefold() in names:
                col = c_lo + names.index(column.casefold())
                # Header row excluded, totals row excluded.
                return (r_lo + 1, r_hi - totals, col, col)
    return None


def _blank_iferror(formula: str) -> str:
    """Blank the first argument of IFERROR/IFNA: an error the
    formula explicitly handles (=IFERROR(A1/0, 0)) is not a fault.
    Errors outside the wrapper still count."""
    chars = list(formula)
    for match in re.finditer(r"\b(IFERROR|IFNA)\s*\(", formula,
                             re.IGNORECASE):
        depth = 0
        for i in range(match.end() - 1, len(formula)):
            if formula[i] == "(":
                depth += 1
            elif formula[i] == ")":
                depth -= 1
                if depth == 0:
                    break
            elif depth == 1 and formula[i] in ",;":
                for j in range(match.end(), i):
                    chars[j] = " "
                break
    return "".join(chars)


def check_sheet(sheet: Sheet) -> list[Finding]:
    findings: list[Finding] = []

    def add(sev, code, cell_ref, msg):
        findings.append(Finding(sev, code, sheet.name, cell_ref, msg))

    ordered = sorted(sheet.cells.values(), key=lambda c: (c.row, c.col))
    by_col: dict[int, list[Cell]] = {}
    by_row: dict[int, list[Cell]] = {}
    for cell in ordered:
        by_col.setdefault(cell.col, []).append(cell)
        by_row.setdefault(cell.row, []).append(cell)

    header_text = {}
    for row in range(1, 6):
        for c in by_row.get(row, ()):
            if isinstance(c.value, str) and \
                    parse_number(c.value, sheet.decimal_comma) is None:
                header_text.setdefault(c.col, c.value.strip().casefold())
    id_cols = {col for col, text in header_text.items()
               if re.search(r"\bid\b|code|phone|postal|zip|編號|電話|郵遞",
                            text)}
    hidden_numeric = [c for c in ordered
                      if (c.row in sheet.hidden_rows
                          or c.col in sheet.hidden_cols)
                      and c.number is not None and not c.is_text]
    if sheet.hidden and ordered:
        add("warning", "hidden-sheet", "(sheet)",
            f"sheet '{sheet.name}' is hidden but holds "
            f"{len(ordered)} cell(s); its values can still feed "
            "totals elsewhere")

    for cell in ordered:
        # stored error values / literal error tokens
        if isinstance(cell.value, str) \
                and cell.value.strip().upper() in ERROR_TOKENS \
                and (cell.is_error or sheet.all_text):
            # In .xlsx only t="e" is a real error; a text cell that
            # merely mentions #DIV/0! is documentation, not a fault.
            add("error", "formula-error", cell.ref,
                f"cell contains error value {cell.value.strip()}")
        if cell.hidden_format and cell.number is not None:
            add("warning", "hidden-by-format", cell.ref,
                "cell holds a number but its ;;; number format "
                "hides it from view; it still feeds totals")
        # numbers stored as text (xlsx only; every CSV cell is text)
        if cell.is_text and cell.formula is None and isinstance(cell.value, str):
            v = cell.value.strip()
            if parse_number(v, sheet.decimal_comma) is not None \
                    and any(ch.isdigit() for ch in v) \
                    and re.fullmatch(
                        r"[+\-()$€£¥￥₹₩\d,.\s%']+"
                        r"|(?:NT\$|HK\$|US\$|R\$|USD|EUR|GBP|JPY|TWD|CNY|HKD|CHF|PLN|zł|Kč|Ft|kr)"
                        r"[\s+\-()$€£¥￥₹₩\d,.\s%']*"
                        r"|[\s+\-()$€£¥￥₹₩\d,.\s%']*"
                        r"(?:USD|EUR|GBP|JPY|TWD|CNY|HKD|CHF|PLN|zł|Kč|Ft|kr)",
                        v, re.IGNORECASE):
                # CSV: every cell is text, so only flag values a
                # spreadsheet would misread (separators / % / leading 0);
                # currency and accounting formats import as numbers,
                # so "$1,200" / "(1,200)" in a CSV are not a smell.
                # XLSX: a numeric-looking text cell is itself the smell.
                formatted_money = bool(
                    _CURRENCY_PREFIX.match(v.lstrip("+-("))
                    or _CURRENCY_SUFFIX.search(v)
                    or (v.startswith("(") and v.endswith(")")))
                # CSV: Excel imports "1,200" and 10% as numbers, so
                # warning on them is noise; only a leading zero
                # (an ID/phone/postal code Excel will mangle) is
                # worth flagging, and not under an ID-like header.
                if not sheet.all_text \
                        or (re.match(r"^-?0\d", v)
                            and not formatted_money
                            and cell.col not in id_cols):
                    add("warning", "number-as-text", cell.ref,
                        f"'{v}' looks like a number but may be stored as "
                        "text; SUM over it can silently skip it")

        if not cell.formula:
            continue
        formula = cell.formula
        scrubbed = _blank_iferror(_scrub_strings(formula))
        if "#REF!" in scrubbed.upper():
            add("error", "broken-reference", cell.ref,
                f"formula references a deleted cell/range: ={formula}")
        for token in ERROR_TOKENS:
            if token != "#REF!" and token in scrubbed.upper():
                add("error", "formula-error", cell.ref,
                    f"formula contains error value {token}: ={formula}")
                break
        # A defined name can itself be broken/external/circular:
        # =Broken where Broken = #REF! is a broken reference even
        # though the formula text looks innocent.
        for name, target in sheet.defined_names.items():
            if not re.search(r"(?<![A-Za-z0-9_.])" + re.escape(name) +
                             r"(?![A-Za-z0-9_.])", scrubbed,
                             re.IGNORECASE):
                continue
            if "#REF!" in target.upper():
                add("error", "broken-reference", cell.ref,
                    f"formula uses defined name '{name}' which "
                    f"points at a deleted reference: {target}")
            elif re.search(r"\[(?:\d+|[^\]]*\.(?:xlsx|xlsm|xls))\]",
                           target, re.IGNORECASE):
                add("warning", "external-link", cell.ref,
                    f"formula uses defined name '{name}' which "
                    f"reads another workbook: {target}")
            else:
                bounds = _arg_bounds(target, sheet)
                if bounds and bounds[0] <= cell.row <= bounds[1] \
                        and bounds[2] <= cell.col <= bounds[3]:
                    add("error", "circular-reference", cell.ref,
                        f"formula uses defined name '{name}' which "
                        f"includes its own cell: {target}")
        # /(0) and /0 divide by zero; /(0+B1) does not -- the
        # parenthesised form must close right after the zero.
        if re.search(r"/\s*(?:\(\s*-?0+(?:\.0*)?%?\s*\)"
                     r"|-?0+(?:\.0*)?%?(?![\d.]))", scrubbed):
            add("error", "division-by-zero", cell.ref,
                f"formula divides by literal zero: ={formula}")
        if re.search(r"\[(?:\d+|[^\]]*\.(?:xlsx|xlsm|xlsm|xls|csv|xlsb))\]"
                     r"\s*'?[^'!]*'?!",
                     scrubbed, re.IGNORECASE):
            add("warning", "external-link", cell.ref,
                f"formula reads another workbook: ={formula} — "
                "the value depends on a file that may not travel "
                "with this one")
        own = re.sub(
            r"(?:'" + re.escape(sheet.name.replace("'", "''")) +
            r"'|" + re.escape(sheet.name) + r")!",
            "", scrubbed, flags=re.IGNORECASE)
        # References qualified with another sheet's name point
        # elsewhere even when the coordinates match this cell:
        # ='Other 2024'!A2 in A2 is not circular.
        own = re.sub(
            r"(?:'(?:[^']|'')+'|[^\s!]+)!"
            r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?",
            " ", own, flags=re.IGNORECASE)
        circular = any(
            r_lo <= cell.row <= r_hi and c_lo <= cell.col <= c_hi
            for r_lo, r_hi, c_lo, c_hi in
            (_ref_bounds(m) for m in _REF_TOKEN.finditer(own)))
        if circular:
            add("error", "circular-reference", cell.ref,
                f"formula refers to its own cell: ={formula}")
        magic = _magic_numbers(formula, sheet.decimal_comma)
        if magic:
            add("warning", "hardcoded-in-formula", cell.ref,
                f"formula hard-codes number(s) {', '.join(magic)}: "
                f"={formula} — put the value in a cell so it can be "
                "audited and changed in one place")

        for fn, args_text, start_at, end_at in _aggregate_calls(formula):
            arg_bounds = []
            evaluable = True
            literal_numbers = []
            for arg in _split_args(args_text):
                bounds = _arg_bounds(arg, sheet)
                if bounds is not None:
                    arg_bounds.append((arg, bounds))
                elif parse_number(arg) is not None:
                    literal_numbers.append(parse_number(arg))
                else:
                    evaluable = False
                    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", arg) \
                            or "#" in arg or "[" in arg:
                        # A name/table/spill reference we cannot
                        # resolve must not silently check clean.
                        add("warning", "unresolved-reference", cell.ref,
                            f"{fn}({arg}) could not be resolved to "
                            "a range, so its stored value was not "
                            "verified")
            for arg, (r_lo, r_hi, c_lo, c_hi) in arg_bounds:
                # Warn only when a hidden row/column inside the
                # range actually holds a number that counts; a
                # hidden note row with only text changes nothing.
                # COUNT/MIN/MAX are just as affected by hidden
                # values as SUM/AVERAGE.
                hidden = any(
                    r_lo <= o.row <= r_hi and c_lo <= o.col <= c_hi
                    for o in hidden_numeric)
                if hidden:
                    add("warning", "hidden-in-aggregate", cell.ref,
                        f"{fn}({arg}) includes hidden "
                        f"row(s)/column(s); hidden values still count")
            # Re-evaluate only when the aggregate IS the whole
            # formula: =SUM(A1:A2)+5 caches 35, not the SUM, and
            # comparing it with 30 manufactures a false alarm.
            whole = scrubbed.strip().lstrip("+").strip()
            while whole.startswith("(") and whole.endswith(")"):
                whole = whole[1:-1].strip()
            call = re.sub(r"\s+", "", scrubbed[start_at:end_at])
            if not evaluable or circular or cell.number is None \
                    or re.sub(r"\s+", "", whole) != call:
                continue
            numbers = list(literal_numbers)
            unknown = False
            for _arg, (r_lo, r_hi, c_lo, c_hi) in arg_bounds:
                # Only cells that exist can contribute; a whole-grid
                # SUM must not scan billions of empty coordinates.
                if c_lo == c_hi:
                    candidates = by_col.get(c_lo, ())
                elif r_lo == r_hi:
                    candidates = by_row.get(r_lo, ())
                else:
                    candidates = ordered
                for other in candidates:
                    if not (r_lo <= other.row <= r_hi
                            and c_lo <= other.col <= c_hi):
                        continue
                    if other.formula and other.value is None:
                        # No cached result (openpyxl-style file):
                        # the true aggregate is unknowable here.
                        unknown = True
                    elif other.number is not None and not other.is_text:
                        numbers.append(other.number)
            if unknown:
                continue
            expected = _aggregate(fn, numbers)
            if expected is not None and not _close(cell.number, expected):
                add("error", "stale-or-wrong-total", cell.ref,
                    f"{fn}({args_text}) should be {expected:g} but "
                    f"the stored value is {cell.number:g} — the file "
                    "may have been edited without recalculation")

        # A plain additive formula (=B2+B3) caches a sum too:
        # changing SUM to + must not bypass re-evaluation.
        if cell.number is not None and not circular:
            terms = _split_args(scrubbed.replace("+", ","))
            # _split_args splits on , and ;; + was mapped to ,.
            if len(terms) >= 2 and all(
                    _arg_bounds(t, sheet) is not None
                    or parse_number(t) is not None for t in terms):
                numbers, unknown = [], False
                for term in terms:
                    bounds = _arg_bounds(term, sheet)
                    if bounds is None:
                        numbers.append(parse_number(term))
                        continue
                    r_lo, r_hi, c_lo, c_hi = bounds
                    for other in ordered:
                        if not (r_lo <= other.row <= r_hi
                                and c_lo <= other.col <= c_hi):
                            continue
                        if other.formula and other.value is None:
                            unknown = True
                        elif other.number is not None:
                            numbers.append(other.number)
                if not unknown and numbers and not _close(
                        cell.number, sum(numbers)):
                    add("error", "stale-or-wrong-total", cell.ref,
                        f"={formula} should be {sum(numbers):g} but "
                        f"the stored value is {cell.number:g} — the "
                        "file may have been edited without "
                        "recalculation")


    findings.extend(_check_labelled_totals(sheet))
    return findings


def _tol(a: float, b: float, n: int = 1) -> bool:
    """Close, with rounding tolerance growing with the row count:
    33.33 x 3 legitimately totals 100.01 after cent rounding."""
    return abs(a - b) <= 0.01 + 0.005 * max(n, 1) + \
        1e-9 * max(abs(a), abs(b))


def _check_labelled_totals(sheet: Sheet) -> list[Finding]:
    """Rows/columns labelled Total whose numbers do not add up.

    Sparse throughout: only rows/columns/cells that exist are
    visited, so one stray value in the far corner of the grid
    cannot turn this into a scan of the whole sheet rectangle.
    Header-aware: price/rate/avg columns and id/year/postal/date
    columns are not amounts and are never totalled as money.
    """
    findings = []
    by_col: dict[int, list[Cell]] = {}
    by_row: dict[int, list[Cell]] = {}
    for cell in sorted(sheet.cells.values(), key=lambda c: (c.row, c.col)):
        by_col.setdefault(cell.col, []).append(cell)
        by_row.setdefault(cell.row, []).append(cell)

    def label_of(row: int):
        for cell in by_row.get(row, ()):
            if isinstance(cell.value, str) and \
                    parse_number(cell.value, sheet.decimal_comma) is None:
                return cell
        return None

    def row_is_total(row: int) -> bool:
        cell = label_of(row)
        return bool(cell and TOTAL_LABEL.match(cell.value.strip()))

    total_rows = {r for r in by_row if row_is_total(r)}
    header_text = {}
    for row in range(1, 11):
        for c in by_row.get(row, ()):
            if isinstance(c.value, str) and \
                    parse_number(c.value, sheet.decimal_comma) is None:
                header_text.setdefault(c.col, c.value.strip().casefold())
    non_amount_cols = {
        col for col, text in header_text.items()
        if re.search(r"date|time|when|日期|時間|年月日|\bid\b|code|"
                     r"year|postal|zip|phone|編號|郵遞|年份|"
                     r"avg|average|unit price|%|平均|稅率|利率|毛利率|"
                     r"折扣率|匯率|discount_rate|tax_rate", text)}
    # Rows that are really a second header line: several year
    # headings, or a repeated header label.
    header_rows = set()
    for row, cells in by_row.items():
        years = [c for c in cells if c.number is not None
                 and c.number == int(c.number)
                 and 1900 <= c.number <= 2099]
        if len(years) >= 2 and row <= 3:
            header_rows.add(row)

    for r in sorted(total_rows):
        label = label_of(r)
        label_col = label.col if label else None
        label_multiplier = 1000.0 if label and re.search(
            r"000s|千元|仟元", label.value) else 1.0
        is_subtotal = bool(label and re.search(
            r"sub[\s-]*total|小計|小计", label.value, re.IGNORECASE))
        for cell in by_row[r]:
            if cell.number is None or cell.formula \
                    or cell.col in non_amount_cols:
                continue
            # "amount (000s)" in the column header plus
            # "Total (000s)" means the data is already in
            # thousands; scaling again manufactures a mismatch
            # whose message contradicts itself.
            multiplier = label_multiplier
            if multiplier != 1.0 and re.search(
                    r"000s|千元|仟元",
                    header_text.get(cell.col, "")):
                multiplier = 1.0
            target = cell.number * multiplier
            columns = [cell.col]
            if label_col is not None and label_col != cell.col:
                columns.append(label_col)
            verdict = None
            for col in columns:
                if col in non_amount_cols:
                    continue
                above, above_no_year, visible, non_text = [], [], [], []
                currencies, unknown = set(), False
                for other in by_col.get(col, ()):
                    if other.row >= r:
                        break
                    if other.row in total_rows or \
                            other.row in header_rows:
                        continue
                    if other.formula and other.value is None:
                        unknown = True
                    elif other.number is not None:
                        above.append(other.number)
                        if not (other.row <= 2
                                and other.number == int(other.number)
                                and 1900 <= other.number <= 2099):
                            above_no_year.append(other.number)
                        if other.row not in sheet.hidden_rows:
                            visible.append(other.number)
                        if not other.is_text:
                            non_text.append(other.number)
                        cur = currency_of(other.value)
                        if cur:
                            currencies.add(cur)
                cur = currency_of(cell.value)
                if cur:
                    currencies.add(cur)
                if unknown:
                    continue
                if len(currencies) > 1:
                    verdict = ("mixed", currencies)
                    break
                candidates = [above, above_no_year, visible, non_text]
                # Summary block: Subtotal/Tax rows above compose
                # the Total even when each is itself a total row.
                parts = [c.number for row in sorted(total_rows)
                         if row < r for c in by_col.get(col, ())
                         if c.row == row and c.number is not None]
                if len(parts) >= 2:
                    candidates.append(parts)
                # Multi-section sheets: the second Subtotal sums
                # only its own section (rows after the previous
                # total row), not every number above it. Limited
                # to subtotal labels so a grand Total that merely
                # equals the last section still flags.
                if is_subtotal:
                    prev = max((row for row in total_rows if row < r),
                               default=None)
                    if prev is not None:
                        segment = [o.number for o in by_col.get(col, ())
                                   if prev < o.row < r
                                   and o.number is not None
                                   and o.row not in header_rows]
                        if segment:
                            candidates.append(segment)
                # Total at the top: amounts below it.
                if len(above_no_year) < 1:
                    below = [o.number for o in by_col.get(col, ())
                             if o.row > r and o.number is not None
                             and o.row not in total_rows]
                    if len(below) >= 2:
                        candidates.append(below)
                usable = [c for c in candidates if len(c) >= 1]
                if not usable or max(len(c) for c in usable) < 1:
                    continue
                if any(_tol(target, sum(c), len(c)) for c in usable
                       if len(c) >= 2 or c is above_no_year):
                    if visible and above and \
                            _tol(target, sum(visible), len(visible)) \
                            and not _tol(target, sum(above), len(above)):
                        verdict = ("hidden", None)
                    else:
                        verdict = "ok"
                    break
                if len(above_no_year) >= 1:
                    verdict = (len(above_no_year), sum(above_no_year))
                    break
            if verdict == "hidden":
                findings.append(Finding(
                    "warning", "hidden-in-aggregate", sheet.name,
                    cell.ref,
                    "labelled total matches only the visible rows; "
                    "hidden rows above it are excluded"))
            elif isinstance(verdict, tuple) and verdict[0] == "mixed":
                findings.append(Finding(
                    "warning", "mixed-currency", sheet.name, cell.ref,
                    "total mixes currencies ("
                    + ", ".join(sorted(verdict[1]))
                    + "); conversion cannot be verified"))
            elif verdict not in (None, "ok"):
                count, total = verdict
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name, cell.ref,
                    f"labelled total is {cell.number:g} but the "
                    f"{count} numbers above add up to {total:g}"))
    # total column: header labelled Total in the first rows
    header_total_cols = [
        (cell.col, row) for row in range(1, 11)
        for cell in by_row.get(row, ())
        if isinstance(cell.value, str)
        and TOTAL_LABEL.match(cell.value.strip())]
    for c, header_row in header_total_cols:
        for cell in by_col.get(c, ()):
            if cell.row <= header_row or cell.number is None \
                    or cell.formula:
                continue
            left_cells = [o for o in by_row.get(cell.row, ())
                          if o.col < c and o.col not in non_amount_cols
                          or (o.col < c and o.number is not None
                              and abs(o.number) < 1)]
            left_cells = [o for o in by_row.get(cell.row, ())
                          if o.col < c]
            if any(o.formula and o.value is None for o in left_cells):
                continue
            left = [o.number for o in left_cells
                    if o.number is not None
                    and o.col not in non_amount_cols]
            rates = [o.number for o in left_cells
                     if o.number is not None
                     and o.col in non_amount_cols
                     and abs(o.number) < 1]
            if len(left) < 2 and not (left and rates):
                continue
            n = len(left) + len(rates)
            candidates = [sum(left)]
            if left:
                prod = 1.0
                for v in left:
                    prod *= v
                candidates.append(prod)
            # a*b±c and a-b+c using every number on the row
            vals = left + rates
            if len(vals) == 3:
                a, b, d = vals
                candidates += [a * b + d, a * b - d, a - b + d,
                               a + b - d, a * (1 - b) + d,
                               a * (1 + b) - d]
            for v in left:
                for rate in rates:
                    candidates += [v * (1 - rate), v * (1 + rate)]
            if any(_tol(cell.number, cand, n) for cand in candidates):
                continue
            # A bare pair product with other numbers unexplained
            # (qty/price/discount where the discount was not
            # deducted) is suspicious, not a clean pass.
            pair = any(_tol(cell.number, a * b, 2)
                       for i, a in enumerate(left) for b in left[i + 1:])
            if pair and len(left) > 2:
                findings.append(Finding(
                    "warning", "total-mismatch", sheet.name, cell.ref,
                    f"row total is {cell.number:g}, which matches a "
                    "product of two numbers to its left but leaves "
                    "the rest unexplained (discount/tax not applied?)"))
            elif not pair:
                findings.append(Finding(
                    "error", "total-mismatch", sheet.name, cell.ref,
                    f"row total is {cell.number:g} but the numbers to "
                    f"its left add up to {sum(left):g}"))
    return findings

def check(sheets: list[Sheet]) -> list[Finding]:
    findings = []
    for sheet in sheets:
        findings.extend(check_sheet(sheet))
    order = {"error": 0, "warning": 1}
    return sorted(findings,
                  key=lambda f: (order[f.severity], f.sheet, f.cell, f.code))


# ---------------------------------------------------------------- output

def render_markdown(path: Path, sheets: list[Sheet],
                    findings: list[Finding]) -> str:
    errors = sum(1 for f in findings if f.severity == "error")
    warnings = len(findings) - errors
    lines = [f"# GridGumshoe report — {path.name}", ""]
    if not findings:
        lines.append("No problems found. ✅")
        return "\n".join(lines) + "\n"
    lines.append(f"**{errors} error(s), {warnings} warning(s)** "
                 f"across {len(sheets)} sheet(s).")
    lines.append("")
    lines.append("| Severity | Sheet | Cell | Check | Detail |")
    lines.append("|---|---|---|---|---|")
    for f in findings:
        msg = f.message.replace("|", "\\|").replace("\n", " ")
        sheet_name = f.sheet.replace("|", "\\|").replace("\n", " ")
        lines.append(f"| {f.severity} | {sheet_name} | {f.cell} | "
                     f"`{f.code}` | {msg} |")
    return "\n".join(lines) + "\n"


def _fail(path: Path, fmt: str, message: str) -> int:
    # Machine consumers get a parseable error object on stdout, not
    # an empty stream; humans still get the message on stderr.
    if fmt == "json":
        print(json.dumps({"file": str(path), "error": message,
                          "findings": []}, indent=2, ensure_ascii=False))
    print(f"gridgumshoe: {message}", file=sys.stderr)
    return 2


def main(argv: list[str] | None = None) -> int:
    # Reports contain ✅, — and sheet names in any language; a
    # Windows console defaulting to cp1252 must not crash on them.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError, OSError):
            pass
    try:
        # `gridgumshoe.py big.csv | head` must not end in a
        # BrokenPipeError traceback with exit 1 (== "findings").
        signal.signal(signal.SIGPIPE, signal.SIG_DFL)
    except (AttributeError, ValueError, OSError):
        pass
    parser = argparse.ArgumentParser(
        prog="gridgumshoe",
        description="Spreadsheet health checks for .csv, .xlsx and .xlsm files.")
    parser.add_argument("file", type=Path)
    parser.add_argument("--format", choices=("markdown", "json"),
                        default="markdown")
    parser.add_argument("--fail-on", choices=("error", "warning", "never"),
                        default="warning",
                        help="lowest severity that makes the exit code 1")
    parser.add_argument("--version", action="version",
                        version=f"gridgumshoe {__version__}")
    args = parser.parse_args(argv)

    if args.file.is_dir():
        return _fail(args.file, args.format,
                     f"{args.file} is a directory; pass a .csv, "
                     ".xlsx or .xlsm file")
    if not args.file.exists():
        return _fail(args.file, args.format,
                     f"no such file: {args.file}")
    if not args.file.is_file():
        return _fail(args.file, args.format,
                     f"not a regular file: {args.file}")
    try:
        sheets = load(args.file)
    except (ValueError, KeyError, ElementTree.ParseError, OSError,
            csv.Error, RuntimeError, UnicodeDecodeError) as exc:
        return _fail(args.file, args.format,
                     f"cannot read {args.file}: {exc}")
    if not any(cell.formula or cell.number is not None
               or (isinstance(cell.value, str)
                   and cell.value.strip())
               for sheet in sheets for cell in sheet.cells.values()):
        # Nothing was checked, so "no problems found" would be a
        # false green -- exactly what this tool exists to prevent.
        return _fail(args.file, args.format,
                     f"{args.file} contains no cells; nothing to "
                     "check (empty export?)")

    findings = check(sheets)
    if args.format == "json":
        print(json.dumps({"file": str(args.file),
                          "findings": [f.as_dict() for f in findings]},
                         indent=2, ensure_ascii=False))
    else:
        print(render_markdown(args.file, sheets, findings), end="")

    if args.fail_on == "never":
        return 0
    threshold = {"error": {"error"}, "warning": {"error", "warning"}}
    return 1 if any(f.severity in threshold[args.fail_on]
                    for f in findings) else 0


if __name__ == "__main__":
    raise SystemExit(main())
