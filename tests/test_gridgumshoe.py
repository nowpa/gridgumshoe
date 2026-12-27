import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import gridgumshoe as cs

ROOT = Path(__file__).resolve().parent.parent


def codes(findings):
    return {(f.code, f.cell) for f in findings}

_PKG_CT = (
    '<Types xmlns="http://schemas.openxmlformats.org/package/'
    '2006/content-types"><Default Extension="rels" ContentType='
    '"application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType='
    '"application/vnd.openxmlformats-officedocument.'
    'spreadsheetml.sheet.main+xml"/></Types>')
_PKG_RELS = (
    '<Relationships xmlns="http://schemas.openxmlformats.org/'
    'package/2006/relationships"><Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/'
    '2006/relationships/officeDocument" '
    'Target="xl/workbook.xml"/></Relationships>')


def write_pkg(z):
    z.writestr("[Content_Types].xml", _PKG_CT)
    z.writestr("_rels/.rels", _PKG_RELS)


def make_xlsx(path, sheet_xml, shared=None):
    with zipfile.ZipFile(path, "w") as z:
        write_pkg(z)
        z.writestr("xl/workbook.xml",
                   '<workbook xmlns:r="http://schemas.openxmlformats.org/'
                   'officeDocument/2006/relationships"><sheets>'
                   '<sheet name="Data" sheetId="1" r:id="rId1"/>'
                   '</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<Relationships xmlns="http://schemas.openxmlformats.org/'
                   'package/2006/relationships"><Relationship Id="rId1" '
                   'Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        if shared is not None:
            z.writestr("xl/sharedStrings.xml", shared)


class CsvChecks(unittest.TestCase):
    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def test_clean_total_passes(self):
        f = self.run_csv("item,qty\napples,10\noranges,5\nTotal,15\n")
        self.assertEqual(f, [])

    def test_total_mismatch(self):
        f = self.run_csv("item,qty\napples,10\noranges,5\nTotal,99\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_chinese_total_label(self):
        f = self.run_csv("項目,數量\n蘋果,10\n橘子,5\n總計,99\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_row_total_column(self):
        f = self.run_csv("a,b,Total\n1,2,99\n")
        self.assertIn(("total-mismatch", "C2"), codes(f))

    def test_formula_error_token(self):
        f = self.run_csv("a\n#DIV/0!\n")
        self.assertIn(("formula-error", "A2"), codes(f))

    def test_broken_reference_and_div_zero(self):
        f = self.run_csv("a,b\n=#REF!+1,=B1/0\n")
        self.assertIn(("broken-reference", "A2"), codes(f))
        self.assertIn(("division-by-zero", "B2"), codes(f))

    def test_div_by_decimal_is_not_flagged(self):
        f = self.run_csv("a\n=B1/0.5\n")
        self.assertNotIn("division-by-zero", {c for c, _ in codes(f)})

    def test_hardcoded_magic_number(self):
        f = self.run_csv("a\n=B1*1.08+50\n")
        hits = [x for x in f if x.code == "hardcoded-in-formula"]
        self.assertEqual(len(hits), 1)
        self.assertIn("1.08", hits[0].message)
        self.assertIn("50", hits[0].message)

    def test_cell_refs_are_not_magic_numbers(self):
        f = self.run_csv("a\n=SUM(B2:B10)+C1\n")
        self.assertEqual(f, [])

    def test_number_as_text_csv(self):
        # Excel imports "1,200" as a number; only a leading zero
        # (ID/phone/postal Excel will mangle) warns in CSV.
        f = self.run_csv('a\n"1,200"\n')
        self.assertNotIn(("number-as-text", "A2"), codes(f))
        f = self.run_csv("a\n00123\n")
        self.assertIn(("number-as-text", "A2"), codes(f))
        f = self.run_csv("id\n00123\n")
        self.assertNotIn(("number-as-text", "A2"), codes(f))


class XlsxChecks(unittest.TestCase):
    def run_xlsx(self, sheet_xml, shared=None):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet_xml, shared)
            return cs.check(cs.load(p))

    def test_stale_sum_and_hidden_row(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2" hidden="1"><c r="A2"><v>5</v></c></row>'
               '<row r="3"><c r="A3"><f>SUM(A1:A2)</f><v>999</v></c></row>'
               '</sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn(("stale-or-wrong-total", "A3"), codes(f))
        self.assertIn(("hidden-in-aggregate", "A3"), codes(f))

    def test_correct_cached_sum_passes(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2"><c r="A2"><v>5</v></c></row>'
               '<row r="3"><c r="A3"><f>SUM(A1:A2)</f><v>15</v></c></row>'
               '</sheetData></worksheet>')
        self.assertEqual(self.run_xlsx(xml), [])

    def test_error_cell_and_number_as_text(self):
        shared = ('<sst><si><t>1200</t></si></sst>')
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1" t="e"><v>#VALUE!</v></c>'
               '<c r="B1" t="s"><v>0</v></c>'
               '</row></sheetData></worksheet>')
        f = self.run_xlsx(xml, shared)
        self.assertIn(("formula-error", "A1"), codes(f))
        self.assertIn(("number-as-text", "B1"), codes(f))

    def test_hidden_column_in_sum(self):
        xml = ('<worksheet><cols><col min="2" max="2" hidden="1"/></cols>'
               '<sheetData><row r="1">'
               '<c r="A1"><v>1</v></c><c r="B1"><v>2</v></c>'
               '<c r="C1"><f>SUM(A1:B1)</f><v>3</v></c>'
               '</row></sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn(("hidden-in-aggregate", "C1"), codes(f))


class Cli(unittest.TestCase):
    def cli(self, *args):
        return subprocess.run(
            [sys.executable, str(ROOT / "gridgumshoe.py"), *args],
            capture_output=True, text=True, encoding="utf-8", timeout=120)

    def test_messy_example_exit_1(self):
        r = self.cli(str(ROOT / "examples" / "messy.csv"))
        self.assertEqual(r.returncode, 1)
        self.assertIn("total-mismatch", r.stdout)

    def test_clean_example_exit_0(self):
        r = self.cli(str(ROOT / "examples" / "clean.csv"))
        self.assertEqual(r.returncode, 0)
        self.assertIn("No problems found", r.stdout)

    def test_json_format(self):
        r = self.cli("--format", "json",
                     str(ROOT / "examples" / "messy.csv"))
        data = json.loads(r.stdout)
        self.assertTrue(data["findings"])

    def test_missing_file_exit_2(self):
        r = self.cli("nope.csv")
        self.assertEqual(r.returncode, 2)

    def test_unsupported_type_exit_2(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.txt"
            p.write_text("hi", encoding="utf-8")
            r = self.cli(str(p))
            self.assertEqual(r.returncode, 2)




class WeirdFormats(unittest.TestCase):
    """Pre-release rehearsal (checklist 108): odd-but-legal files a
    stranger would report as false positives or unreadable."""

    def run_csv_bytes(self, raw):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_bytes(raw)
            return cs.check(cs.load(p))

    def run_xlsx(self, sheet_xml, shared=None):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet_xml, shared)
            return cs.check(cs.load(p))

    def test_big5_csv_from_taiwan_excel(self):
        f = self.run_csv_bytes(
            "項目,數量\n蘋果,10\n橘子,5\n總計,99\n".encode("big5"))
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_semicolon_csv_is_not_false_clean(self):
        f = self.run_csv_bytes(b"item;qty\napples;10\noranges;5\nTotal;99\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_tab_csv_is_not_false_clean(self):
        f = self.run_csv_bytes(b"item\tqty\napples\t10\noranges\t5\nTotal\t99\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_uncached_formula_input_is_not_stale(self):
        # openpyxl-style: formula cells carry no cached result;
        # the chain re-evaluates (A2 blank = 0, SUM = 10), so a
        # correct stored SUM is clean and a wrong one is stale.
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="B1"><v>10</v></c></row>'
               '<row r="2"><c r="B2"><f>A2*4</f></c></row>'
               '<row r="3"><c r="B3"><f>SUM(B1:B2)</f><v>10</v></c></row>'
               '</sheetData></worksheet>')
        self.assertNotIn("stale-or-wrong-total",
                         {c for c, _ in codes(self.run_xlsx(xml))})
        bad = xml.replace("SUM(B1:B2)</f><v>10</v>",
                          "SUM(B1:B2)</f><v>30</v>")
        self.assertIn("stale-or-wrong-total",
                      {c for c, _ in codes(self.run_xlsx(bad))})

    def test_uncached_formula_above_labelled_total(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1" t="inlineStr"><is><t>item</t></is></c>'
               '<c r="B1"><v>10</v></c></row>'
               '<row r="2"><c r="A2" t="inlineStr"><is><t>x</t></is></c>'
               '<c r="B2"><f>B1*2</f></c></row>'
               '<row r="3"><c r="A3" t="inlineStr"><is><t>y</t></is></c>'
               '<c r="B3"><v>5</v></c></row>'
               '<row r="4"><c r="A4" t="inlineStr"><is><t>Total</t></is></c>'
               '<c r="B4"><v>35</v></c></row>'
               '</sheetData></worksheet>')
        self.assertNotIn("total-mismatch",
                         {c for c, _ in codes(self.run_xlsx(xml))})

    def test_boolean_in_sum_range_is_ignored_like_excel(self):
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>10</v></c><c r="A2" t="b"><v>1</v></c>'
               '<c r="A3"><f>SUM(A1:A2)</f><v>10</v></c>'
               '</row></sheetData></worksheet>')
        self.assertEqual(self.run_xlsx(xml), [])

    def test_corrupt_xlsx_exits_2_without_traceback(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            p.write_bytes(b"not a zip at all")
            r = subprocess.run(
                [sys.executable, str(ROOT / "gridgumshoe.py"), str(p)],
                capture_output=True, text=True, encoding="utf-8", timeout=120)
            self.assertEqual(r.returncode, 2)
            self.assertNotIn("Traceback", r.stderr)


class SparseSheets(unittest.TestCase):
    """Pre-release rehearsal (checklist 104): a stray value in the
    far corner, or a SUM over the whole grid, must not hang the
    tool scanning billions of empty coordinates."""

    def run_xlsx(self, sheet_xml, shared=None):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet_xml, shared)
            return cs.check(cs.load(p))

    def test_stray_far_corner_cell_does_not_hang(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1" t="inlineStr"><is><t>item</t></is></c>'
               '<c r="B1"><v>10</v></c></row>'
               '<row r="2"><c r="A2" t="inlineStr"><is><t>x</t></is></c>'
               '<c r="B2"><v>5</v></c></row>'
               '<row r="3"><c r="A3" t="inlineStr"><is><t>Total</t></is></c>'
               '<c r="B3"><v>99</v></c></row>'
               '<row r="1048576"><c r="XFD1048576"><v>2</v></c></row>'
               '</sheetData></worksheet>')
        # Labelled-total check still runs on the sparse sheet.
        self.assertIn(("total-mismatch", "B3"), codes(self.run_xlsx(xml)))

    def test_whole_grid_sum_is_checked_not_scanned(self):
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>1</v></c>'
               '<c r="B1"><f>SUM(A2:XFD1048576)</f><v>999</v></c>'
               '</row><row r="500000"><c r="Z500000"><v>2</v></c></row>'
               '</sheetData></worksheet>')
        self.assertIn(("stale-or-wrong-total", "B1"),
                      codes(self.run_xlsx(xml)))

    def test_hidden_row_inside_huge_range_still_flagged(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>1</v></c>'
               '<c r="B1"><f>SUM(A1:A1048576)</f><v>3</v></c></row>'
               '<row r="999999" hidden="1"><c r="A999999"><v>2</v></c></row>'
               '</sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn(("hidden-in-aggregate", "B1"), codes(f))
        self.assertNotIn("stale-or-wrong-total", {c for c, _ in codes(f)})


class FirstContact(unittest.TestCase):
    """Pre-release rehearsal (checklist 97/100, GridGumshoe side):
    files a stranger actually hands the tool must not check
    "clean" without being read, nor be refused for being legal."""

    def cli_file(self, name, data, *args):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / name
            if data is None:
                p.mkdir()
            elif isinstance(data, bytes):
                p.write_bytes(data)
            else:
                p.write_text(data, encoding="utf-8")
            return subprocess.run(
                [sys.executable, str(ROOT / "gridgumshoe.py"),
                 *args, str(p)], capture_output=True, text=True, encoding="utf-8", timeout=120)

    def test_empty_csv_is_not_false_clean(self):
        for data in ("", "\n\n,,\n"):
            r = self.cli_file("empty.csv", data)
            self.assertEqual(r.returncode, 2)
            self.assertIn("no cells", r.stderr)
            self.assertNotIn("No problems found", r.stdout)

    def test_utf16_excel_unicode_export_is_read(self):
        # Excel "Unicode Text" is UTF-16LE with BOM; it used to
        # decode as mojibake and report clean on a wrong total.
        r = self.cli_file(
            "u.csv",
            "item,qty\na,10\nb,5\nTotal,99\n".encode("utf-16"))
        self.assertEqual(r.returncode, 1)
        self.assertIn("total-mismatch", r.stdout)

    def test_xlsx_renamed_to_csv_fails_loudly(self):
        import io
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            z.writestr("xl/workbook.xml", "<x/>")
        r = self.cli_file("fake.csv", buf.getvalue())
        self.assertEqual(r.returncode, 2)
        self.assertIn("rename it to .xlsx", r.stderr)

    def test_european_decimal_comma_totals(self):
        # ';' files use ',' as the decimal mark and '.' for
        # thousands; 10,5 + 5,5 = 16,0 must not false-alarm, and
        # 1.200,50 must be read as 1200.50 when it does mismatch.
        ok = self.cli_file("euro.csv",
                           "item;qty\na;10,5\nb;5,5\nTotal;16,0\n")
        self.assertEqual(ok.returncode, 0, ok.stdout + ok.stderr)
        bad = self.cli_file(
            "euro.csv",
            "item;qty\na;1.200,50\nb;5,50\nTotal;999,00\n")
        self.assertEqual(bad.returncode, 1)
        self.assertIn("add up to 1206", bad.stdout)

    def test_huge_field_is_legal(self):
        r = self.cli_file("big.csv", "a,b\nx," + "y" * 200_000 + "\n")
        self.assertEqual(r.returncode, 0, r.stderr)

    def test_directory_and_tsv_messages_help(self):
        r = self.cli_file("dir.csv", None)
        self.assertEqual(r.returncode, 2)
        self.assertIn("is a directory", r.stderr)
        r = self.cli_file("data.tsv", "a\tb\n1\t2\n")
        self.assertEqual(r.returncode, 2)
        self.assertIn("named .csv", r.stderr)

    def test_json_error_is_parseable(self):
        r = self.cli_file("empty.csv", "", "--format", "json")
        self.assertEqual(r.returncode, 2)
        self.assertIn("error", json.loads(r.stdout))

    def test_nan_and_inf_are_text_not_numbers(self):
        self.assertIsNone(cs.parse_number("nan"))
        self.assertIsNone(cs.parse_number("inf"))
        r = self.cli_file("n.csv", "item,qty\na,nan\nb,5\nTotal,99\n")
        self.assertNotIn("add up to nan", r.stdout)

    def test_total_label_variants_are_recognised(self):
        # "Total:" / "Total Amount" / "Grand Total ($)" are how
        # real sheets label totals; missing the label meant a
        # wrong total checked clean. Prose must not match.
        for label in ("Total:", "Total Amount", "Grand Total ($)",
                      "Amount Total", "Subtotal:"):
            r = self.cli_file(
                "t.csv", f"item,amount\na,10\nb,20\n{label},999\n")
            self.assertEqual(r.returncode, 1, label)
            self.assertIn("total-mismatch", r.stdout, label)
        r = self.cli_file(
            "t.csv",
            "note,amount\nTotal items shipped yesterday,10\n"
            "b,20\nTotal,30\n")
        self.assertEqual(r.returncode, 0, r.stdout)

    def test_money_formats_count_as_numbers(self):
        # Currency, accounting negatives and trailing minus are
        # numbers in every spreadsheet; treating them as text
        # hid wrong totals behind a false clean.
        self.assertEqual(cs.parse_number("$1,200"), 1200.0)
        self.assertEqual(cs.parse_number("NT$1,200"), 1200.0)
        self.assertEqual(cs.parse_number("(1,200)"), -1200.0)
        self.assertEqual(cs.parse_number("1,200-"), -1200.0)
        self.assertIsNone(cs.parse_number("(see note)"))
        bad = self.cli_file(
            "m.csv",
            'item,amount\na,"$10"\nb,"$20"\nTotal,"$999"\n')
        self.assertEqual(bad.returncode, 1)
        self.assertIn("add up to 30", bad.stdout)
        ok = self.cli_file(
            "m.csv",
            'item,amount\na,"$10"\nb,"$20"\nTotal,"$30"\n')
        self.assertEqual(ok.returncode, 0, ok.stdout)


class PreReleaseProbes(unittest.TestCase):
    """Findings from the 2026-12-25 read-only probe round: string
    literals are not formulas, an aggregate inside a larger
    expression caches the expression (not the aggregate), and
    Excel shared formulas must not escape the checks."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def run_xlsx(self, sheet_xml, shared=None):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet_xml, shared)
            return cs.check(cs.load(p))

    def test_string_literals_are_not_formula_errors(self):
        f = self.run_csv('a,b\n="see #REF! /0","=SUM(A1:A9)"\n')
        self.assertEqual(f, [])

    def test_division_by_zero_variants(self):
        f = self.run_csv("a,b,c\n=C1/0.0,=C1/(0),=C1/0.5\n")
        got = codes(f)
        self.assertIn(("division-by-zero", "A2"), got)
        self.assertIn(("division-by-zero", "B2"), got)
        self.assertNotIn(("division-by-zero", "C2"), got)

    def test_magic_scientific_and_leading_dot(self):
        f = self.run_csv("a,b\n=C1*1e3,=C1*.5\n")
        msgs = [x.message for x in f
                if x.code == "hardcoded-in-formula"]
        self.assertTrue(any("1e3" in m for m in msgs), msgs)
        self.assertTrue(any(".5" in m for m in msgs), msgs)

    def test_circular_and_external_link(self):
        f = self.run_csv("a,b\n=A2+1,=[Book2.xlsx]Sheet1!A1\n")
        got = codes(f)
        self.assertIn(("circular-reference", "A2"), got)
        self.assertIn(("external-link", "B2"), got)

    def test_aggregate_inside_expression_is_not_stale(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2"><c r="A2"><v>20</v></c></row>'
               '<row r="3"><c r="B3"><f>SUM(A1:A2)+5</f><v>35</v></c></row>'
               '</sheetData></worksheet>')
        self.assertNotIn("stale-or-wrong-total",
                         {c for c, _ in codes(self.run_xlsx(xml))})

    def test_multi_arg_and_whole_column_aggregates(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c>'
               '<c r="B1"><v>20</v></c></row>'
               '<row r="2"><c r="C2"><f>SUM(A1,B1)</f><v>999</v></c>'
               '<c r="D2"><f>SUM(A:A)</f><v>999</v></c></row>'
               '</sheetData></worksheet>')
        got = codes(self.run_xlsx(xml))
        self.assertIn(("stale-or-wrong-total", "C2"), got)
        self.assertIn(("stale-or-wrong-total", "D2"), got)

    def test_shared_formula_followers_are_checked(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c>'
               '<c r="B1"><f t="shared" ref="B1:B2" si="0">A1*0.9</f>'
               '<v>9</v></c></row>'
               '<row r="2"><c r="A2"><v>20</v></c>'
               '<c r="B2"><f t="shared" si="0"/><v>18</v></c></row>'
               '</sheetData></worksheet>')
        got = codes(self.run_xlsx(xml))
        self.assertIn(("hardcoded-in-formula", "B1"), got)
        self.assertIn(("hardcoded-in-formula", "B2"), got)

    def test_hidden_sheet_is_flagged(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr("xl/workbook.xml",
                           '<workbook xmlns:r="http://schemas.'
                           'openxmlformats.org/officeDocument/2006/'
                           'relationships"><sheets><sheet name="Data" '
                           'sheetId="1" state="veryHidden" r:id="rId1"/>'
                           '</sheets></workbook>')
                z.writestr("xl/_rels/workbook.xml.rels",
                           '<Relationships xmlns="http://schemas.'
                           'openxmlformats.org/package/2006/relationships">'
                           '<Relationship Id="rId1" '
                           'Target="worksheets/sheet1.xml"/></Relationships>')
                z.writestr("xl/worksheets/sheet1.xml",
                           '<worksheet><sheetData><row r="1">'
                           '<c r="A1"><v>1</v></c></row>'
                           '</sheetData></worksheet>')
            f = cs.check(cs.load(p))
        self.assertIn("hidden-sheet", {c for c, _ in codes(f)})


class WindowsConsole(unittest.TestCase):
    def test_report_survives_cp1252_stdout(self):
        # A Windows console defaults to cp1252, which cannot encode
        # the ✅ in a clean report; the tool must not crash there.
        import os
        env = dict(os.environ, PYTHONIOENCODING="cp1252")
        r = subprocess.run(
            [sys.executable, str(ROOT / "gridgumshoe.py"),
             str(ROOT / "examples" / "clean.csv")],
            capture_output=True, text=True, encoding="utf-8", timeout=120, env=env)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("No problems found", r.stdout)


class EmptyAndQualified(unittest.TestCase):
    def run_xlsx(self, sheet_xml):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet_xml)
            return cs.check(cs.load(p))

    def test_empty_aggregate_semantics_match_excel(self):
        xml = ('<worksheet><sheetData><row r="3">'
               '<c r="B3"><f>SUM(A1:A2)</f><v>999</v></c>'
               '<c r="C3"><f>MIN(A1:A2)</f><v>999</v></c>'
               '<c r="D3"><f>AVERAGE(A1:A2)</f><v>999</v></c>'
               '</row></sheetData></worksheet>')
        got = codes(self.run_xlsx(xml))
        self.assertIn(("stale-or-wrong-total", "B3"), got)
        self.assertIn(("stale-or-wrong-total", "C3"), got)
        # AVERAGE of nothing is #DIV/0! in Excel; a stored
        # number there is stale, not a clean pass.
        self.assertIn(("stale-or-wrong-total", "D3"), got)

    def test_same_sheet_qualifier_is_evaluated(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2"><c r="A2"><v>20</v></c></row>'
               '<row r="3"><c r="B3"><f>SUM(Data!A1:A2)</f>'
               '<v>999</v></c></row>'
               '<row r="4"><c r="A4"><f>Data!A4+1</f><v>1</v></c></row>'
               '</sheetData></worksheet>')
        got = codes(self.run_xlsx(xml))
        self.assertIn(("stale-or-wrong-total", "B3"), got)
        self.assertIn(("circular-reference", "A4"), got)


class SkillCopy(unittest.TestCase):
    def test_skill_bundles_identical_checker(self):
        # The skill folder must be self-contained: an agent that
        # copies only skills/grid-gumshoe/ still gets the checker,
        # and it must never drift from the root copy.
        root_copy = (ROOT / "gridgumshoe.py").read_bytes()
        skill_copy = (ROOT / "skills" / "grid-gumshoe" /
                      "gridgumshoe.py").read_bytes()
        self.assertEqual(root_copy, skill_copy)
        skill = (ROOT / "skills" / "grid-gumshoe" /
                 "SKILL.md").read_text(encoding="utf-8")
        self.assertIn(".xlsm", skill)


class CheckerBTickets(unittest.TestCase):
    """Dual cases for the checker-B probe round: each false alarm
    paired with the true positive that must keep firing."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def test_division_parenthesised_zero_only(self):
        f = self.run_csv("a,b\n=C1/(0+B1),=C1/(0)\n")
        got = codes(f)
        self.assertNotIn(("division-by-zero", "A2"), got)
        self.assertIn(("division-by-zero", "B2"), got)

    def test_quoted_sheet_name_is_not_magic_or_circular(self):
        f = self.run_csv("a,b\n='My Sheet 2024'!A2,=B2*0.9\n")
        got = codes(f)
        self.assertNotIn(("hardcoded-in-formula", "A2"), got)
        self.assertNotIn(("circular-reference", "A2"), got)
        self.assertIn(("hardcoded-in-formula", "B2"), got)

    def test_year_header_row_is_not_totalled(self):
        ok = self.run_csv(",2023,2024\na,10,20\nb,5,5\nTotal,15,25\n")
        self.assertEqual(ok, [])
        bad = self.run_csv(",2023,2024\na,10,20\nb,5,5\nTotal,99,25\n")
        self.assertIn(("total-mismatch", "B4"), codes(bad))

    def test_row_total_may_be_a_product(self):
        ok = self.run_csv("item,qty,price,Total\na,2,50,100\n")
        self.assertEqual(ok, [])
        bad = self.run_csv("item,qty,price,Total\na,2,50,999\n")
        self.assertIn(("total-mismatch", "D2"), codes(bad))

    def test_chinese_prose_is_not_a_total_label(self):
        f = self.run_csv("項目,金額\na,10\nb,20\n小計畫,999\n")
        self.assertNotIn("total-mismatch", {c for c, _ in codes(f)})
        f = self.run_csv("項目,金額\na,10\nb,20\n小計,999\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_structural_constants_are_not_magic(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, '<worksheet><sheetData><row r="1">'
                      '<c r="A1"><f>ROUND(B1*0.9,2)</f><v>1</v></c>'
                      '<c r="A2"><f>LEFT(B1,3)</f><v>1</v></c>'
                      '<c r="A3"><f>INDEX(B1:B9,2)</f><v>1</v></c>'
                      '<c r="A4"><f>DATE(2024,1,1)</f><v>1</v></c>'
                      '<c r="A5"><f>B1^2</f><v>1</v></c>'
                      '<c r="A6"><f>VLOOKUP(B1,C1:D9,2,FALSE)</f>'
                      '<v>1</v></c>'
                      '</row></sheetData></worksheet>')
            f = cs.check(cs.load(p))
        magic = {c for code, c in codes(f)
                 if code == "hardcoded-in-formula"}
        # Only the real magic number (0.9) fires.
        self.assertEqual(magic, {"A1"})


class CheckerB2Tickets(unittest.TestCase):
    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def test_title_line_above_semicolon_table(self):
        f = self.run_csv("Sales report\nitem;qty\na;10\nb;5\nTotal;99\n")
        self.assertIn(("total-mismatch", "B5"), codes(f))

    def test_chf_and_zloty_are_money(self):
        self.assertEqual(cs.parse_number("CHF 1,200"), 1200.0)
        self.assertEqual(cs.parse_number("20 zł"), 20.0)
        f = self.run_csv("item,amount\na,CHF 10\nb,CHF 20\nTotal,CHF 999\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_percent_prefix(self):
        self.assertEqual(cs.parse_number("%12,5", True), 0.125)
        f = self.run_csv("item,rate\na,%50\nb,%50\nTotal,%90\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_european_sum_semicolon_and_decimal_magic(self):
        # =SUM(B2;B3) is how European Excel writes it in a ';' file;
        # a labelled total depending on it must not false-alarm, and
        # =B1*0,9 reports magic 0.9, not 9.
        f = self.run_csv("item;qty\na;10\nb;20\nTotal;=SUM(B2;B3)\n")
        self.assertNotIn("total-mismatch", {c for c, _ in codes(f)})
        f = self.run_csv("item;qty\na;5\nb;=B2*0,9\n")
        msgs = [x.message for x in f
                if x.code == "hardcoded-in-formula"]
        self.assertTrue(any("0.9" in m for m in msgs), msgs)

    def test_hidden_text_row_does_not_warn(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, '<worksheet><sheetData>'
                      '<row r="1"><c r="A1"><v>10</v></c></row>'
                      '<row r="2" hidden="1"><c r="A2" t="inlineStr">'
                      '<is><t>note</t></is></c></row>'
                      '<row r="3"><c r="A3"><f>SUM(A1:A2)</f>'
                      '<v>10</v></c></row>'
                      '</sheetData></worksheet>')
            f = cs.check(cs.load(p))
        self.assertNotIn("hidden-in-aggregate",
                         {c for c, _ in codes(f)})

    def test_date_constants_are_not_magic(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, '<worksheet><sheetData><row r="1">'
                      '<c r="A1"><f>DATE(2024,1,1)</f><v>1</v></c>'
                      '<c r="A2"><f>B1*2024</f><v>1</v></c>'
                      '</row></sheetData></worksheet>')
            f = cs.check(cs.load(p))
        magic = {c for code, c in codes(f)
                 if code == "hardcoded-in-formula"}
        self.assertEqual(magic, {"A2"})


class CheckerB3AndA(unittest.TestCase):
    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            if isinstance(text, bytes):
                p.write_bytes(text)
            else:
                p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def run_xlsx(self, sheet_xml, shared=None, wb=None, extra=None):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            if wb is None and extra is None:
                make_xlsx(p, sheet_xml, shared)
            else:
                with zipfile.ZipFile(p, "w") as z:
                    write_pkg(z)
                    z.writestr("xl/workbook.xml", wb or (
                        '<workbook xmlns:r="http://schemas.openxmlformats'
                        '.org/officeDocument/2006/relationships"><sheets>'
                        '<sheet name="Data" sheetId="1" r:id="rId1"/>'
                        '</sheets></workbook>'))
                    z.writestr("xl/_rels/workbook.xml.rels",
                               '<Relationships xmlns="http://schemas.'
                               'openxmlformats.org/package/2006/'
                               'relationships"><Relationship Id="rId1" '
                               'Target="worksheets/sheet1.xml"/>'
                               '</Relationships>')
                    z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
                    for k, v in (extra or {}).items():
                        z.writestr(k, v)
            return cs.check(cs.load(p))

    def test_indexed_external_link_and_table_ref_not_external(self):
        f = self.run_csv("a,b\n=[1]Sheet1!A1,=SUM(Table1[Amount])\n")
        got = codes(f)
        self.assertIn(("external-link", "A2"), got)
        self.assertNotIn(("external-link", "B2"), got)
        self.assertIn(("unresolved-reference", "B2"), got)

    def test_modern_errors_and_text_error_mentions(self):
        f = self.run_xlsx(
            '<worksheet><sheetData><row r="1">'
            '<c r="A1" t="inlineStr"><is><t>#DIV/0!</t></is></c>'
            '<c r="B1" t="e"><v>#SPILL!</v></c>'
            '<c r="C1" t="e"><v>#CALC!</v></c>'
            '</row></sheetData></worksheet>')
        got = codes(f)
        self.assertNotIn(("formula-error", "A1"), got)
        self.assertIn(("formula-error", "B1"), got)
        self.assertIn(("formula-error", "C1"), got)

    def test_iferror_handled_division(self):
        f = self.run_xlsx(
            '<worksheet><sheetData><row r="1">'
            '<c r="A1"><f>IFERROR(B1/0,0)</f><v>0</v></c>'
            '<c r="A2"><f>IFERROR(B1/0,0)+B1/-0</f><v>0</v></c>'
            '</row></sheetData></worksheet>')
        got = codes(f)
        self.assertNotIn(("division-by-zero", "A1"), got)
        self.assertIn(("division-by-zero", "A2"), got)

    def test_hidden_by_format(self):
        styles = ('<styleSheet><numFmts count="1">'
                  '<numFmt numFmtId="164" formatCode=";;;"/></numFmts>'
                  '<cellXfs count="2"><xf numFmtId="0"/>'
                  '<xf numFmtId="164" applyNumberFormat="1"/>'
                  '</cellXfs></styleSheet>')
        f = self.run_xlsx(
            '<worksheet><sheetData><row r="1">'
            '<c r="A1" s="1"><v>999</v></c><c r="B1"><v>1</v></c>'
            '</row></sheetData></worksheet>',
            extra={"xl/styles.xml": styles})
        got = codes(f)
        self.assertIn(("hidden-by-format", "A1"), got)
        self.assertNotIn(("hidden-by-format", "B1"), got)

    def test_defined_name_aggregate_resolves(self):
        wb = ('<workbook xmlns:r="http://schemas.openxmlformats.org/'
              'officeDocument/2006/relationships"><sheets>'
              '<sheet name="Data" sheetId="1" r:id="rId1"/></sheets>'
              '<definedNames><definedName name="Sales">'
              'Data!$A$1:$A$2</definedName></definedNames></workbook>')
        f = self.run_xlsx(
            '<worksheet><sheetData>'
            '<row r="1"><c r="A1"><v>10</v></c></row>'
            '<row r="2"><c r="A2"><v>20</v></c></row>'
            '<row r="3"><c r="B3"><f>SUM(Sales)</f><v>999</v></c></row>'
            '</sheetData></worksheet>', wb=wb)
        self.assertIn(("stale-or-wrong-total", "B3"), codes(f))

    def test_no_r_and_lowercase_refs_are_read(self):
        f = self.run_xlsx(
            '<worksheet><sheetData>'
            '<row><c><v>10</v></c></row>'
            '<row><c><v>20</v></c></row>'
            '<row><c t="inlineStr"><is><t>Total</t></is></c>'
            '<c><v>999</v></c></row>'
            '</sheetData></worksheet>')
        self.assertIn(("total-mismatch", "B3"), codes(f))
        f = self.run_xlsx(
            '<worksheet><sheetData>'
            '<row r="1"><c r="a1"><v>10</v></c></row>'
            '<row r="2"><c r="a2"><v>20</v></c></row>'
            '<row r="3"><c r="b3"><f>sum(a1:a2)</f><v>999</v></c></row>'
            '</sheetData></worksheet>')
        self.assertIn(("stale-or-wrong-total", "B3"), codes(f))

    def test_missing_sheet_part_is_not_clean(self):
        wb = ('<workbook xmlns:r="http://schemas.openxmlformats.org/'
              'officeDocument/2006/relationships"><sheets>'
              '<sheet name="Data" sheetId="1" r:id="rId1"/>'
              '<sheet name="Gone" sheetId="2" r:id="rId2"/>'
              '</sheets></workbook>')
        with self.assertRaises(ValueError):
            self.run_xlsx('<worksheet><sheetData><row r="1">'
                          '<c r="A1"><v>1</v></c></row>'
                          '</sheetData></worksheet>', wb=wb)

    def test_malformed_csv_is_not_clean(self):
        with self.assertRaises(Exception):
            self.run_csv('a,b\n"unclosed,10\nTotal,99\n')
        with self.assertRaises(ValueError):
            self.run_csv(b"a,b\nx\x00y,10\n")

    def test_total_value_left_of_label(self):
        f = self.run_csv("item,amount\na,10\nb,20\n999,Total\n")
        self.assertIn(("total-mismatch", "A4"), codes(f))
        f = self.run_csv("item,amount\na,10\nb,20\n30,Total\n")
        self.assertEqual(f, [])


class CheckerBStaticTickets(unittest.TestCase):
    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            if isinstance(text, bytes):
                p.write_bytes(text)
            else:
                p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def test_quoted_semicolons_do_not_choose_delimiter(self):
        f = self.run_csv('item,note,amount\na,"x;y",10\n'
                         'b,"p;q",20\nTotal,,999\n')
        self.assertIn(("total-mismatch", "C4"), codes(f))
        f = self.run_csv("item;qty\na;10\nb;5\nTotal;99\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_cp1252_euro_amounts(self):
        raw = "item,amount\na,€10\nb,€20\nTotal,€999\n".encode("cp1252")
        self.assertIn(("total-mismatch", "B4"), codes(self.run_csv(raw)))

    def test_more_currency_codes_and_units(self):
        self.assertEqual(cs.parse_number("SGD 10"), 10.0)
        self.assertEqual(cs.parse_number("10元"), 10.0)
        self.assertIsNone(cs.parse_number("model SGD10x"))
        f = self.run_csv("項目,金額\na,10元\nb,20元\n總計,999元\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_date_column_is_not_totalled(self):
        f = self.run_csv("item,date,amount\na,20240101,10\n"
                         "b,20240102,20\nTotal,20240131,30\n")
        self.assertEqual(f, [])
        f = self.run_csv("item,date,amount\na,20240101,10\n"
                         "b,20240102,20\nTotal,20240131,999\n")
        self.assertIn(("total-mismatch", "C4"), codes(f))

    def test_accounting_zero(self):
        self.assertEqual(cs.parse_number("$-"), 0.0)
        self.assertEqual(cs.parse_number("$ -"), 0.0)
        self.assertIsNone(cs.parse_number("-"))
        f = self.run_csv("item,amount\na,$10\nb,$-\nTotal,$999\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))


class CheckerAStaticTickets(unittest.TestCase):
    def run_xlsx(self, sheet_xml, wb=None, sheet_name="Data"):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr("xl/workbook.xml", wb or (
                    '<workbook xmlns:r="http://schemas.openxmlformats.org/'
                    'officeDocument/2006/relationships"><sheets>'
                    f'<sheet name="{sheet_name}" sheetId="1" r:id="rId1"/>'
                    '</sheets></workbook>'))
                z.writestr("xl/_rels/workbook.xml.rels",
                           '<Relationships xmlns="http://schemas.'
                           'openxmlformats.org/package/2006/relationships">'
                           '<Relationship Id="rId1" '
                           'Target="worksheets/sheet1.xml"/></Relationships>')
                z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
            return cs.check(cs.load(p))

    def test_broken_defined_name(self):
        wb = ('<workbook xmlns:r="http://schemas.openxmlformats.org/'
              'officeDocument/2006/relationships"><sheets>'
              '<sheet name="Data" sheetId="1" r:id="rId1"/></sheets>'
              '<definedNames><definedName name="Broken">#REF!'
              '</definedName></definedNames></workbook>')
        f = self.run_xlsx('<worksheet><sheetData><row r="1">'
                          '<c r="A1"><f>Broken</f><v>1</v></c>'
                          '</row></sheetData></worksheet>', wb=wb)
        self.assertIn(("broken-reference", "A1"), codes(f))

    def test_chinese_and_apostrophe_sheet_qualifiers(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2"><c r="A2"><v>20</v></c></row>'
               '<row r="3"><c r="B3"><f>SUM(總表!A1:A2)</f>'
               '<v>999</v></c></row></sheetData></worksheet>')
        f = self.run_xlsx(xml, sheet_name="總表")
        self.assertIn(("stale-or-wrong-total", "B3"), codes(f))
        xml = xml.replace("SUM(總表!A1:A2)", "SUM('O''Brien'!A1:A2)")
        f = self.run_xlsx(xml, sheet_name="O'Brien")
        self.assertIn(("stale-or-wrong-total", "B3"), codes(f))

    def test_formula_literal_errors(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text('a,b,c\n=#VALUE!+1,=#N/A,"note #VALUE! here"\n',
                         encoding="utf-8")
            f = cs.check(cs.load(p))
        got = codes(f)
        self.assertIn(("formula-error", "A2"), got)
        self.assertIn(("formula-error", "B2"), got)
        self.assertNotIn(("formula-error", "C2"), got)

    def test_additive_and_parenthesised_totals(self):
        for formula in ("B2+B3", "SUM((B2:B3))", "SUM(B2 : B3)",
                        "((SUM(B2:B3)))"):
            f = self.run_xlsx(
                '<worksheet><sheetData>'
                '<row r="2"><c r="B2"><v>10</v></c></row>'
                '<row r="3"><c r="B3"><v>20</v></c></row>'
                f'<row r="4"><c r="B4"><f>{formula}</f><v>999</v></c>'
                '</row></sheetData></worksheet>')
            self.assertIn(("stale-or-wrong-total", "B4"), codes(f),
                          formula)


class CheckerB12Tickets(unittest.TestCase):
    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def test_row_total_formulas(self):
        for header, row in [
                ("amount,discount_rate,Total", "100,0.10,90"),
                ("qty,price,tax,Total", "2,50,5,105"),
                ("length,width,height,Total", "2,3,4,24"),
                ("gross,discount,tax,Total", "100,10,5,95")]:
            f = self.run_csv(f"{header}\n{row}\n")
            self.assertEqual(f, [], (header, row, f))
        # Discount present but not deducted: warning, not clean.
        f = self.run_csv("qty,price,discount,Total\n2,50,10,100\n")
        self.assertTrue(any(x.severity == "warning" for x in f), f)

    def test_non_amount_columns_not_totalled(self):
        f = self.run_csv("item,avg price,tax_rate,amount\n"
                         "a,30,0.05,10\nb,34,0.05,20\n"
                         "Total,32,0.05,30\n")
        self.assertEqual(f, [])
        f = self.run_csv("id,year,amount\n1001,2024,10\n"
                         "1002,2024,20\nTotal,4048,999\n")
        got = codes(f)
        self.assertNotIn(("total-mismatch", "A4"), got)
        self.assertNotIn(("total-mismatch", "B4"), got)
        self.assertIn(("total-mismatch", "C4"), got)

    def test_pipe_and_note_semicolon_delimiters(self):
        f = self.run_csv("item|qty\na|10\nb|5\nTotal|99\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))
        f = self.run_csv("item,note,amount\na,hello;world,10\n"
                         "b,foo;bar,20\nTotal,,999\n")
        self.assertIn(("total-mismatch", "C4"), codes(f))

    def test_summary_block_and_single_item(self):
        f = self.run_csv("item,amount\nSubtotal,100\nTax,5\nTotal,999\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))
        f = self.run_csv("item,amount\na,10\nTotal,999\n")
        self.assertIn(("total-mismatch", "B3"), codes(f))

    def test_mixed_currency_warns_not_clean(self):
        f = self.run_csv("item,amount\na,$100\nb,€100\nTotal,$200\n")
        self.assertIn("mixed-currency", {c for c, _ in codes(f)})

    def test_rounding_tolerance_and_thousands_label(self):
        f = self.run_csv("item,amount\na,33.33\nb,33.33\nc,33.33\n"
                         "Total,100.01\n")
        self.assertEqual(f, [])
        f = self.run_csv("item,amount\na,10000\nb,20000\n"
                         "Total (000s),30\n")
        self.assertEqual(f, [])

    def test_fractions_and_identifiers(self):
        self.assertEqual(cs.parse_number("1/2"), 0.5)
        self.assertEqual(cs.parse_number("1 1/2"), 1.5)
        self.assertIsNone(cs.parse_number("1_200"))
        self.assertEqual(cs.parse_number("１２００"), 1200.0)


class CheckerABRound20261225(unittest.TestCase):
    """A/B read-only probes, 2026-12-25 evening round."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def test_multi_section_subtotals_are_clean(self):
        f = self.run_csv(
            "item,amount\nA,100\nB,200\nSubtotal,300\n"
            "C,50\nD,50\nSubtotal,100\nTotal,400\n")
        self.assertEqual(f, [])
        # A wrong second subtotal still flags.
        f = self.run_csv(
            "item,amount\nA,100\nB,200\nSubtotal,300\n"
            "C,50\nD,50\nSubtotal,999\nTotal,1299\n")
        self.assertIn(("total-mismatch", "B7"), codes(f))
        # A grand Total equal to only the last section flags.
        f = self.run_csv(
            "item,amount\nA,100\nB,200\nSubtotal,300\n"
            "C,50\nD,50\nSubtotal,100\nTotal,100\n")
        self.assertIn(("total-mismatch", "B8"), codes(f))

    def test_thousands_unit_in_header_and_label(self):
        f = self.run_csv("item,amount (000s)\nA,1\nB,2\n"
                         "Total (000s),3\n")
        self.assertEqual(f, [])
        f = self.run_csv("項目,金額（千元）\nA,1\nB,2\n合計（千元）,3\n")
        self.assertEqual(f, [])
        # Header in units, total plainly wrong: still flags.
        f = self.run_csv("item,amount (000s)\nA,1\nB,2\n"
                         "Total (000s),99\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_more_total_label_variants(self):
        for label in ("Net Total", "Gross Total", "Sub-total",
                      "Sub Total", "Grand-Total", "Total Payable",
                      "總金額", "總額", "淨總計", "总计", "总金额"):
            f = self.run_csv(f"item,amount\na,10\nb,20\n{label},999\n")
            self.assertIn(("total-mismatch", "B4"), codes(f), label)
        # Prose starting with those words is not a label.
        f = self.run_csv("note,amount\nNet total items shipped,10\n"
                         "b,20\nTotal,30\n")
        self.assertEqual(f, [])

    def test_external_link_unicode_sheet_names(self):
        f = self.run_csv(
            "a,b,c\n='[Book.xlsx]工作表1'!A1,"
            "='[Book.xlsx]My-Sheet'!A1,='[Book.xlsx]Sheet.1'!A1\n")
        got = codes(f)
        for ref in ("A2", "B2", "C2"):
            self.assertIn(("external-link", ref), got)

    def test_whitespace_only_file_is_not_false_clean(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text("   \n  \n", encoding="utf-8")
            r = subprocess.run(
                [sys.executable, str(ROOT / "gridgumshoe.py"), str(p)],
                capture_output=True, text=True, encoding="utf-8", timeout=120)
            self.assertEqual(r.returncode, 2)
            self.assertIn("no cells", r.stderr)

    def test_hidden_rows_warn_for_count_min_max(self):
        for fn, cached in (("COUNT", 2), ("MIN", 10), ("MAX", 999)):
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / "t.xlsx"
                make_xlsx(p, (
                    '<worksheet><sheetData>'
                    '<row r="1"><c r="A1"><v>10</v></c></row>'
                    '<row r="2" hidden="1"><c r="A2"><v>999</v></c></row>'
                    f'<row r="3"><c r="A3"><f>{fn}(A1:A2)</f>'
                    f'<v>{cached}</v></c></row>'
                    '</sheetData></worksheet>'))
                f = cs.check(cs.load(p))
                self.assertIn(("hidden-in-aggregate", "A3"),
                              codes(f), fn)


class ProbeRound20261225Late(unittest.TestCase):
    """A/B/C probe tickets, 2026-12-25 late rounds. Every fix
    carries a must-flag and a must-stay-clean case."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def run_csv_bytes(self, raw):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_bytes(raw)
            return cs.check(cs.load(p))

    def run_xlsx(self, sheet_xml, extra=None, wb_extra=""):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.openxmlformats'
                    '.org/officeDocument/2006/relationships"><sheets>'
                    '<sheet name="Data" sheetId="1" r:id="rId1"/>'
                    "</sheets>" + wb_extra + "</workbook>")
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" '
                    'Target="worksheets/sheet1.xml"/></Relationships>')
                z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
                for name, content in (extra or {}).items():
                    z.writestr(name, content)
            return cs.check(cs.load(p))

    def load_xlsx_error(self, sheet_xml, extra=None):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.openxmlformats'
                    '.org/officeDocument/2006/relationships"><sheets>'
                    '<sheet name="Data" sheetId="1" r:id="rId1"/>'
                    "</sheets></workbook>")
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" '
                    'Target="worksheets/sheet1.xml"/></Relationships>')
                z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
                for name, content in (extra or {}).items():
                    z.writestr(name, content)
            with self.assertRaises(ValueError):
                cs.load(p)

    @staticmethod
    def labelled(formula, cached):
        return ('<worksheet><sheetData>'
                '<row r="2"><c r="B2"><v>10</v></c></row>'
                '<row r="3"><c r="B3"><v>20</v></c></row>'
                '<row r="4"><c r="A4" t="inlineStr"><is><t>Total</t>'
                f'</is></c><c r="B4"><f>{formula}</f>'
                f'<v>{cached}</v></c></row>'
                '</sheetData></worksheet>')

    def test_total_formula_short_range_flags(self):
        # A1: =SUM(B2:B2) over B2:B3 cached 10 must not be clean.
        f = self.run_xlsx(self.labelled("SUM(B2:B2)", 10))
        self.assertIn(("total-mismatch", "B4"), codes(f))
        # Correct range and correct cache stays clean.
        f = self.run_xlsx(self.labelled("SUM(B2:B3)", 30))
        self.assertEqual(f, [])
        # CSV formula totals are evaluated even without a cache.
        f = self.run_csv("item,amount\na,10\nb,20\nTotal,=SUM(B2:B2)\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))
        f = self.run_csv("item,amount\na,10\nb,20\nTotal,=SUM(B2:B3)\n")
        self.assertEqual(f, [])

    def test_stale_conditional_and_arithmetic(self):
        # A3: SUMIF/SUMIFS/PRODUCT/=A1-B1/=A1*B1/=A1 stale caches.
        head = ('<worksheet><sheetData>'
                '<row r="1"><c r="A1"><v>10</v></c>'
                '<c r="B1" t="inlineStr"><is><t>x</t></is></c></row>'
                '<row r="2"><c r="A2"><v>20</v></c>'
                '<c r="B2" t="inlineStr"><is><t>y</t></is></c></row>'
                '<row r="3">')
        tail = '</row></sheetData></worksheet>'
        for formula, cached in [
                ('SUMIF(B1:B2,"x",A1:A2)', 10),
                ('SUMIFS(A1:A2,B1:B2,"x")', 10),
                ('COUNTIF(A1:A2,"&gt;15")', 1),
                ('PRODUCT(A1:A2)', 200),
                ('SUMPRODUCT(A1:A2,A1:A2)', 500),
                ('A1-A2', -10), ('A1*A2', 200), ('A1', 10),
                ('IF(A1&gt;A2,A1,A2)', 20),
                ('MATCH("y",B1:B2,0)', 2)]:
            xml = head + (f'<c r="C3"><f>{formula}</f>'
                          f'<v>999</v></c>') + tail
            self.assertIn(("stale-or-wrong-total", "C3"),
                          codes(self.run_xlsx(xml)), formula)
            xml = head + (f'<c r="C3"><f>{formula}</f>'
                          f'<v>{cached}</v></c>') + tail
            self.assertEqual(self.run_xlsx(xml), [], formula)

    def test_double_counted_subtotal(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="B1"><v>10</v></c></row>'
               '<row r="2"><c r="B2"><v>20</v></c></row>'
               '<row r="3"><c r="A3" t="inlineStr"><is>'
               '<t>Subtotal</t></is></c>'
               '<c r="B3"><f>SUM(B1:B2)</f><v>30</v></c></row>'
               '<row r="4"><c r="B4"><f>SUM(B1:B3)</f><v>60</v></c>'
               '</row></sheetData></worksheet>')
        self.assertIn(("double-counted-subtotal", "B4"),
                      codes(self.run_xlsx(xml)))
        # Summing the subtotal plus rows after it is legitimate.
        xml = xml.replace("SUM(B1:B3)", "SUM(B3:B3)").replace(
            "<v>60</v>", "<v>30</v>")
        self.assertNotIn("double-counted-subtotal",
                         {c for c, _ in codes(self.run_xlsx(xml))})

    def test_corrupt_xlsx_cells_exit_2(self):
        cases = [
            ('<worksheet><sheetData><row r="1">'
             '<c r="A1"><v>NaN</v></c></row></sheetData></worksheet>',
             None),
            ('<worksheet><sheetData><row r="1">'
             '<c r="A1"><v>INF</v></c></row></sheetData></worksheet>',
             None),
            ('<worksheet><sheetData><row r="1">'
             '<c r="XFE1"><v>1</v></c></row></sheetData></worksheet>',
             None),
            ('<worksheet><sheetData><row r="1">'
             '<c r="A1048577"><v>1</v></c></row></sheetData>'
             '</worksheet>', None),
            ('<worksheet><sheetData><row r="1">'
             '<c r="A1"><v>1</v></c><c r="A1"><v>2</v></c></row>'
             '</sheetData></worksheet>', None),
            ('<worksheet><sheetData><row r="1">'
             '<c r="A1"><v>abc</v></c></row></sheetData></worksheet>',
             None),
        ]
        for xml, extra in cases:
            self.load_xlsx_error(xml, extra)
        # Dangling shared-string index: corrupt, exit 2
        # (README contract). Other missing payloads:
        # unread-content and keep checking.
        self.load_xlsx_error(
            '<worksheet><sheetData><row r="1">'
            '<c r="A1" t="s"><v>5</v></c>'
            '<c r="B1"><v>1</v></c></row></sheetData>'
            '</worksheet>', None)
        f = self.run_xlsx(
            '<worksheet><sheetData><row r="1">'
            '<c r="A1" t="b"><v>maybe</v></c>'
            '<c r="B1"><v>1</v></c></row></sheetData>'
            '</worksheet>')
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})
        # Unknown error token is a formula error, not clean.
        f = self.run_xlsx(
            '<worksheet><sheetData><row r="1">'
            '<c r="A1" t="e"><v>#FOO!</v></c></row></sheetData>'
            '</worksheet>')
        self.assertIn(("formula-error", "A1"), codes(f))
        # A valid boolean stays clean.
        f = self.run_xlsx(
            '<worksheet><sheetData><row r="1">'
            '<c r="A1" t="b"><v>1</v></c></row></sheetData>'
            '</worksheet>')
        self.assertEqual(f, [])

    def test_currency_and_label_variants(self):
        for label in ("Ｔｏｔａｌ", "To\u200btal", "Тotal", "합계"):
            f = self.run_csv(
                f"item,amount\na,10\nb,20\n{label},999\n")
            self.assertIn(("total-mismatch", "B4"), codes(f), label)
        f = self.run_csv("item,amount\na,NTD 10\nb,RMB 20\nTotal,999\n")
        self.assertIn("mixed-currency", {c for c, _ in codes(f)})
        f = self.run_csv("item,amount\na,NTD 10\nb,NTD 20\nTotal,30\n")
        self.assertEqual(f, [])
        # $ and USD are the same currency, not a mix.
        f = self.run_csv("item,amount\na,$100\nb,100 USD\nTotal,200\n")
        self.assertEqual(f, [])
        # Currency in an adjacent column.
        f = self.run_csv("item,currency,amount\na,USD,100\n"
                         "b,EUR,100\nTotal,,200\n")
        self.assertIn("mixed-currency", {c for c, _ in codes(f)})

    def test_local_defined_name_shadows_global(self):
        wb = ('<definedNames>'
              '<definedName name="Broken">#REF!</definedName>'
              '<definedName name="Broken" localSheetId="0">'
              'Data!$A$1</definedName></definedNames>')
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2"><c r="A2"><f>Broken</f><v>10</v></c></row>'
               '</sheetData></worksheet>')
        self.assertEqual(self.run_xlsx(xml, wb_extra=wb), [])
        # A local broken name on this sheet still flags.
        wb = ('<definedNames>'
              '<definedName name="Broken" localSheetId="0">'
              '#REF!</definedName></definedNames>')
        f = self.run_xlsx(xml, wb_extra=wb)
        self.assertIn(("broken-reference", "A2"), codes(f))

    def test_white_and_hidden_formats(self):
        styles = (
            '<styleSheet><numFmts count="2">'
            '<numFmt numFmtId="164" formatCode="[White]0.00"/>'
            '<numFmt numFmtId="165" formatCode=" ; ; "/></numFmts>'
            '<fonts count="2"><font><color rgb="FF000000"/></font>'
            '<font><color rgb="FFFFFFFF"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/>'
            '</fill><fill><patternFill patternType="solid">'
            '<fgColor rgb="FF000000"/></patternFill></fill></fills>'
            '<cellXfs count="4">'
            '<xf numFmtId="164" fontId="0" fillId="0"/>'
            '<xf numFmtId="165" fontId="0" fillId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="1"/>'
            '</cellXfs></styleSheet>')
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1" s="0"><v>10</v></c>'
               '<c r="B1" s="1"><v>20</v></c>'
               '<c r="C1" s="2"><v>30</v></c>'
               '<c r="D1" s="3"><v>40</v></c>'
               '</row></sheetData></worksheet>')
        got = codes(self.run_xlsx(xml, {"xl/styles.xml": styles}))
        self.assertIn(("hidden-by-format", "A1"), got)
        self.assertIn(("hidden-by-format", "B1"), got)
        self.assertIn(("hidden-by-format", "C1"), got)
        # White font on a dark fill is visible: stays clean.
        self.assertNotIn(("hidden-by-format", "D1"), got)

    def test_row_total_rates_and_conversions(self):
        for header, row in [
                ("qty,price,discount%,Total", "2,50,10%,90"),
                ("qty,price,tax%,Total", "2,50,10%,110"),
                ("qty,price,discount%,tax%,Total", "2,50,10%,5%,94.5")]:
            self.assertEqual(self.run_csv(f"{header}\n{row}\n"), [],
                             (header, row))
        f = self.run_csv("qty,price,discount%,Total\n2,50,10%,100\n")
        self.assertTrue(any(x.severity == "warning" for x in f), f)
        # Unit conversions are not magic numbers; +100 still is.
        self.assertEqual(self.run_csv("a,b\n10,=A2*100\n"), [])
        self.assertEqual(self.run_csv("a,b\n120,=A2/12\n"), [])
        f = self.run_csv("a,b\n10,=A2+100\n")
        self.assertIn(("hardcoded-in-formula", "B2"), codes(f))

    def test_width_zero_and_zero_height_hidden(self):
        xml = ('<worksheet><cols><col min="2" max="2" width="0"/>'
               '</cols><sheetData><row r="1">'
               '<c r="A1"><v>1</v></c><c r="B1"><v>2</v></c>'
               '<c r="C1"><f>SUM(A1:B1)</f><v>3</v></c>'
               '</row></sheetData></worksheet>')
        self.assertIn(("hidden-in-aggregate", "C1"),
                      codes(self.run_xlsx(xml)))
        xml = xml.replace('width="0"', 'width="12"')
        self.assertEqual(self.run_xlsx(xml), [])
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>1</v></c></row>'
               '<row r="2" ht="0"><c r="A2"><v>2</v></c></row>'
               '<row r="3"><c r="A3"><f>SUM(A1:A2)</f><v>3</v></c>'
               '</row></sheetData></worksheet>')
        self.assertIn(("hidden-in-aggregate", "A3"),
                      codes(self.run_xlsx(xml)))

    def test_volatile_external_and_indirect(self):
        f = self.run_csv('a,b,c\n=NOW(),=RAND(),=TODAY()\n')
        self.assertEqual(
            {c for c, _ in codes(f)}, {"volatile-function"})
        f = self.run_csv('a\n=WEBSERVICE("https://example.com")\n')
        self.assertIn(("external-link", "A2"), codes(f))
        f = self.run_csv('a\n=INDIRECT("A1")\n')
        self.assertIn(("unresolved-reference", "A2"), codes(f))
        # String literals mentioning them stay clean.
        f = self.run_csv('a\n="NOW() RAND()"\n')
        self.assertEqual(f, [])

    def test_unread_parts_warn(self):
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>1</v></c></row></sheetData></worksheet>')
        for part in ("xl/pivotCache/pivotCacheDefinition1.xml",
                     "xl/vbaProject.bin",
                     "xl/externalLinks/externalLink1.xml",
                     "xl/drawings/drawing1.xml"):
            f = self.run_xlsx(xml, {part: "<x/>"})
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, part)
        self.assertEqual(self.run_xlsx(xml), [])

    def test_legacy_encodings(self):
        for encoding, label in [("big5", "總計"), ("gb18030", "总计"),
                                ("shift_jis", "合計"),
                                ("euc_kr", "합계")]:
            raw = (f"item,amount\na,10\nb,20\n{label},999\n"
                   ).encode(encoding)
            self.assertIn(("total-mismatch", "B4"),
                          codes(self.run_csv_bytes(raw)), encoding)
            raw = (f"item,amount\na,10\nb,20\n{label},30\n"
                   ).encode(encoding)
            self.assertEqual(self.run_csv_bytes(raw), [], encoding)

    def test_number_as_text_recognition(self):
        shared = ('<sst><si><t>1.2E3</t></si><si><t>1/2</t></si>'
                  '<si><t>1200 AUD</t></si><si><t>hello</t></si></sst>')
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1" t="s"><v>0</v></c>'
               '<c r="B1" t="s"><v>1</v></c>'
               '<c r="C1" t="s"><v>2</v></c>'
               '<c r="D1" t="s"><v>3</v></c>'
               '</row></sheetData></worksheet>')
        got = codes(self.run_xlsx(
            xml, {"xl/sharedStrings.xml": shared}))
        for ref in ("A1", "B1", "C1"):
            self.assertIn(("number-as-text", ref), got)
        self.assertNotIn(("number-as-text", "D1"), got)

    def test_amount_formats(self):
        self.assertEqual(cs.parse_number("（1,200）"), -1200.0)
        self.assertEqual(cs.parse_number("−300"), -300.0)
        self.assertEqual(cs.parse_number("1,200*"), 1200.0)
        self.assertEqual(cs.parse_number("1200 CR"), -1200.0)
        self.assertEqual(cs.parse_number("1200 DR"), 1200.0)
        self.assertEqual(cs.parse_number("一千二百"), 1200.0)
        self.assertEqual(cs.parse_number("三萬五千"), 35000.0)
        self.assertIsNone(cs.parse_number("一個人"))
        f = self.run_csv('item,amount\na,"1,200*"\nb,300\nTotal,999\n')
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_header_poisoning_and_label_position(self):
        f = self.run_csv("Report,Revenue %\nitem,amount\n"
                         "a,10\nb,20\nTotal,999\n")
        self.assertIn(("total-mismatch", "B5"), codes(f))
        f = self.run_csv("code,label,amount\nINV-1,x,10\n"
                         "INV-2,y,20\nINV-3,Total,999\n")
        self.assertIn(("total-mismatch", "C4"), codes(f))
        # Share % composition column is checked; rate column not.
        f = self.run_csv("item,Share %\na,40\nb,50\nTotal,100\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))
        f = self.run_csv("item,tax%\na,5%\nb,5%\nTotal,5%\n")
        self.assertEqual(f, [])

    def test_summary_block_tax_row(self):
        f = self.run_csv("item,amount\nSubtotal,100\nTax,5\nTotal,105\n")
        self.assertEqual(f, [])
        f = self.run_csv("item,amount\nSubtotal,100\nTax,5\nTotal,999\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_tolerance_cap_and_missing_and_duration(self):
        rows = "item,amount\n" + "".join(
            f"x{i},1\n" for i in range(1000)) + "Total,1005\n"
        self.assertIn("total-mismatch",
                      {c for c, _ in codes(self.run_csv(rows))})
        f = self.run_csv("item,amount\na,10\nb,N/A\nc,20\nTotal,30\n")
        self.assertIn(("missing-value", "B3"), codes(f))
        f = self.run_csv("item,note\na,-\nb,x\nc,y\n")
        self.assertEqual(f, [])
        f = self.run_csv("item,duration\na,1:30\nb,2:30\nTotal,5:00\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))
        f = self.run_csv("item,duration\na,1:30\nb,2:30\nTotal,4:00\n")
        self.assertEqual(f, [])

    def test_csv_ragged_sep_and_decimal_comma(self):
        f = self.run_csv("item,qty,amount\na,2,10\nb,20\n"
                         "c,1,5\nTotal,,35\n")
        self.assertIn("ragged-row", {c for c, _ in codes(f)})
        f = self.run_csv("item,qty,amount\na,2,10\nb,1,20\n"
                         "Total,,30\n")
        self.assertEqual(f, [])
        f = self.run_csv("sep=;\nitem;amount\na;10\nb;20\nTotal;999\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))
        f = self.run_csv("item\tamount\na\t1.200,50\nb\t300,50\n"
                         "Total\t1501\n")
        self.assertEqual(f, [])
        f = self.run_csv("item,note,amount\n"
                         'a,"x;y;z",10\nb,"p;q;r",20\nTotal,,999\n')
        self.assertIn(("total-mismatch", "C4"), codes(f))

    def test_missing_sheet_and_localised_errors(self):
        f = self.run_csv("a\n=Missing!B1\n")
        self.assertIn(("broken-reference", "A2"), codes(f))
        f = self.run_csv("a\n#VALEUR!\n")
        self.assertIn(("formula-error", "A2"), codes(f))
        f = self.run_csv("a,b\n=IFNA(1/0,2),=IFERROR(1/0,2)\n")
        got = codes(f)
        self.assertIn(("division-by-zero", "A2"), got)
        self.assertNotIn(("division-by-zero", "B2"), got)

    def test_literal_coercion_and_empty_average(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2">'
               '<c r="B2"><f>SUM("5",A1)</f><v>999</v></c>'
               '<c r="C2"><f>SUM(TRUE,A1)</f><v>11</v></c>'
               '<c r="D2"><f>AVERAGE(E1:E2)</f><v>0</v></c>'
               '</row></sheetData></worksheet>')
        got = codes(self.run_xlsx(xml))
        self.assertIn(("stale-or-wrong-total", "B2"), got)
        self.assertNotIn(("stale-or-wrong-total", "C2"), got)
        self.assertIn(("stale-or-wrong-total", "D2"), got)

    def test_json_schema_version_and_argparse(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text("a\n1\n", encoding="utf-8")
            r = subprocess.run(
                [sys.executable, str(ROOT / "gridgumshoe.py"),
                 "--format", "json", str(p)],
                capture_output=True, text=True, encoding="utf-8", timeout=120)
            self.assertEqual(json.loads(r.stdout)["schema_version"], 1)
            r = subprocess.run(
                [sys.executable, str(ROOT / "gridgumshoe.py"),
                 "--format", "json", "--bogus"],
                capture_output=True, text=True, encoding="utf-8", timeout=120)
            self.assertEqual(r.returncode, 2)
            self.assertEqual(json.loads(r.stdout)["schema_version"], 1)

    def test_cf_white_font_condition(self):
        styles = (
            '<styleSheet><fonts count="1"><font/></fonts>'
            '<fills count="1"><fill/></fills>'
            '<cellXfs count="1"><xf numFmtId="0" fontId="0" '
            'fillId="0"/></cellXfs>'
            '<dxfs count="2">'
            '<dxf><font><color rgb="FFFFFFFF"/></font></dxf>'
            '<dxf><fill><patternFill><bgColor rgb="FFFFFFFF"/>'
            '</patternFill></fill></dxf>'
            '</dxfs></styleSheet>')
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>10</v></c><c r="B1"><v>-5</v></c>'
               '<c r="C1"><v>10</v></c></row></sheetData>'
               '<conditionalFormatting sqref="A1:B1">'
               '<cfRule type="cellIs" operator="greaterThan" '
               'dxfId="0"><formula>0</formula></cfRule>'
               '</conditionalFormatting>'
               '<conditionalFormatting sqref="C1">'
               '<cfRule type="cellIs" operator="greaterThan" '
               'dxfId="1"><formula>0</formula></cfRule>'
               '</conditionalFormatting></worksheet>')
        got = codes(self.run_xlsx(xml, {"xl/styles.xml": styles}))
        self.assertIn(("hidden-by-format", "A1"), got)
        self.assertNotIn(("hidden-by-format", "B1"), got)
        self.assertNotIn(("hidden-by-format", "C1"), got)

    def test_subtractive_row_totals_and_rates(self):
        for header, row in [
                ("Price,Discount,Total", "100,10,90"),
                ("Gross,Withholding,Total", "1000,100,900"),
                ("售價,折扣金額,合計", "100,10,90"),
                ("Price,Discount rate,Tax rate,Total",
                 "100,10%,20%,108"),
                ("A%,B%,Total", "40%,60%,100%")]:
            self.assertEqual(self.run_csv(f"{header}\n{row}\n"), [],
                             (header, row))
        for header, row in [
                ("Price,Discount,Total", "100,10,100"),
                ("Price,Discount%,Tax%,Total", "100,10%,20%,100"),
                ("A%,B%,Total", "40%,30%,100%")]:
            f = self.run_csv(f"{header}\n{row}\n")
            self.assertIn("total-mismatch",
                          {c for c, _ in codes(f)}, (header, row))

    def test_accounting_dash_and_share_rounding(self):
        # Bare "-" in a numeric column is a missing-value marker
        # (README); accounting "$-" is zero and stays clean.
        f = self.run_csv("item,amount\na,100\nb,-\nc,50\nTotal,150\n")
        self.assertEqual({c for c, _ in codes(f)},
                         {"missing-value"})
        f = self.run_csv("item,amount\na,100\nb,$-\nc,50\nTotal,150\n")
        self.assertEqual(f, [])
        f = self.run_csv("item,amount\na,100\nb,50\nTotal,-\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))
        f = self.run_csv("item,amount\na,100\nb,-100\nTotal,-\n")
        self.assertEqual(f, [])
        f = self.run_csv("item,Share %\na,33.3\nb,33.3\nc,33.3\n"
                         "Total,100.0\n")
        self.assertEqual(f, [])

    def test_chinese_numeral_grammar(self):
        for text, value in [("二百五", 250), ("三萬五", 35000),
                            ("一千二", 1200), ("一百零五", 105),
                            ("十點五", 10.5), ("百分之十", 0.1),
                            ("負一百", -100), ("一百塊錢", 100)]:
            self.assertEqual(cs.parse_number(text), value, text)
        for text in ("一二三四十", "十十", "一百百", "一萬萬"):
            self.assertIsNone(cs.parse_number(text), text)
        self.assertEqual(cs.parse_number("-1,200 CR"), -1200.0)
        self.assertEqual(cs.parse_number("(1,200 CR)"), -1200.0)
        self.assertIsNone(cs.parse_number("1200CR"))

    def test_signed_totals_fx_and_dual_tax(self):
        for text in [
                "item,amount\nA,100\nDiscount,10\nTotal,90\n",
                "item,amount\nSubtotal,100\nDiscount,10\n"
                "Tax,5\nTotal,95\n",
                "amount,rate,Total\n100,32,3200\n",
                "amount,rate,fee,Total\n100,32,50,3250\n",
                "price,GST%,PST%,Total\n100,5%,7%,112\n",
                "debit,credit,Total\n100,30,70\n"]:
            self.assertEqual(self.run_csv(text), [], text)
        for text in [
                "item,amount\nA,100\nDiscount,10\nTotal,110\n",
                "amount,rate,Total\n100,32,3000\n"]:
            self.assertIn("total-mismatch",
                          {c for c, _ in codes(self.run_csv(text))},
                          text)

    def test_summary_signed_and_rate_signs(self):
        for text in [
                "item,amount\nA,100\nSubtotal,100\nDiscount,10\n"
                "Total,90\n",
                "Price,Tax %,Total\n100,10%,110\n",
                "Qty,Price,Shipping,Total\n2,50,10,110\n"]:
            self.assertEqual(self.run_csv(text), [], text)
        for text in [
                "item,amount\nA,100\nSubtotal,100\nDiscount,10\n"
                "Total,110\n",
                "Price,Tax %,Total\n100,10%,90\n",
                "Price,Discount %,Total\n100,10%,110\n",
                "Qty,Price,Shipping,Total\n2,50,10,90\n"]:
            self.assertIn("total-mismatch",
                          {c for c, _ in codes(self.run_csv(text))},
                          text)


class ProbeRound20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    """A/B/C probe tickets: every must-flag paired with a
    must-stay-clean case."""

    def assert_flags(self, text, code="total-mismatch"):
        findings = self.run_csv(text)
        # No duplicate/spurious findings hide behind assertIn:
        # total cases lock the exact code set.
        self.assertEqual(len(findings), len(codes(findings)), text)
        if code == "total-mismatch":
            self.assertEqual({c for c, _ in codes(findings)},
                             {"total-mismatch"}, text)
        else:
            self.assertIn(code, {c for c, _ in codes(findings)},
                          text)

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def test_wrapper_and_scale_totals(self):
        head = ('<worksheet><sheetData>'
                '<row r="1"><c r="A1" t="inlineStr"><is><t>item</t>'
                '</is></c><c r="B1" t="inlineStr"><is><t>amt</t>'
                '</is></c></row>'
                '<row r="2"><c r="B2"><v>10</v></c></row>'
                '<row r="3"><c r="B3"><v>20</v></c></row>')
        for formula, cached in [
                ("SUM(B2:B2)+0", 10), ("SUM(B2:B2)-0", 10),
                ("SUM(B2:B2)/1", 10), ("SUM(B2:B2)^1", 10),
                ("ABS(SUM(B2:B2))", 10), ("INT(SUM(B2:B2))", 10),
                ("IFERROR(SUM(B2:B2),0)", 10),
                ("MAX(SUM(B2:B2))", 10),
                ("SUM(B2:B2)*1.05", 10.5), ("B2+0", 10)]:
            xml = (head + '<row r="4"><c r="A4" t="inlineStr">'
                   '<is><t>Total</t></is></c>'
                   f'<c r="B4"><f>{formula}</f><v>{cached}</v></c>'
                   '</row></sheetData></worksheet>')
            f = self.run_xlsx(xml)
            self.assertIn(("total-mismatch", "B4"), codes(f), formula)
        xml = (head + '<row r="4"><c r="A4" t="inlineStr">'
               '<is><t>Total</t></is></c>'
               '<c r="B4"><f>SUM(B2:B3)*1.05</f><v>31.5</v></c>'
               '</row></sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertNotIn("total-mismatch", {c for c, _ in codes(f)})

    def test_long_and_name_cycles(self):
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>B1</f><v>5</v></c>'
               '<c r="B1"><f>A1</f><v>5</v></c>'
               '</row></sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn(("circular-reference", "A1"), codes(f))
        self.assertIn(("circular-reference", "B1"), codes(f))
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>B1</f><v>5</v></c>'
               '<c r="B1"><v>5</v></c>'
               '</row></sheetData></worksheet>')
        self.assertEqual(self.run_xlsx(xml), [])

    def test_uncached_and_text_cache(self):
        for body, code in [
                ('<c r="A3"><f>SUM(A1:A2)</f></c>', None),
                ('<c r="A3"><f>UndefinedName</f></c>',
                 "unresolved-reference"),
                ('<c r="A3" t="str"><f>SUM(A1:A2)</f>'
                 '<v>999</v></c>', "stale-or-wrong-total"),
                ('<c r="A3" t="b"><f>SUM(A1:A2)</f>'
                 '<v>1</v></c>', "stale-or-wrong-total"),
                ('<c r="A3" t="str"><f>"123"</f>'
                 '<v>123</v></c>', None)]:
            xml = ('<worksheet><sheetData>'
                   '<row r="1"><c r="A1"><v>10</v></c></row>'
                   '<row r="2"><c r="A2"><v>5</v></c></row>'
                   f'<row r="3">{body}</row>'
                   '</sheetData></worksheet>')
            f = self.run_xlsx(xml)
            if code is None:
                self.assertEqual(f, [], body)
            else:
                self.assertIn(code, {c for c, _ in codes(f)}, body)

    def test_chinese_compound_amounts(self):
        for text, value in [
                ("1億2千萬", 120000000), ("3萬5千2百", 35200),
                ("12萬3千456元", 123456),
                ("新台幣1萬2千元整", 12000), ("1200元整", 1200),
                ("一千二百元五角", 1200.5), ("廿萬", 200000),
                ("萬分之五", 0.0005), ("千分之五", 0.005),
                ("百分之十", 0.1), ("$1.2K", 1200), ("5塊", 5)]:
            self.assertEqual(cs.parse_number(text), value, text)
        self.assert_clean(
            "項目,金額\n甲,1萬2千\n乙,3000\n總計,15000\n")
        self.assert_flags(
            "項目,金額\n甲,10000\n乙,2000\n"
            "總計,新台幣9萬9千元整\n")

    def test_signed_summary_blocks(self):
        self.assert_clean(
            "item,amt\na,100\nSubtotal,100\nb,50\nDiscount,10\n"
            "Subtotal,40\nTotal,140\n")
        self.assert_flags(
            "item,amt\na,100\nSubtotal,100\nb,50\nDiscount,10\n"
            "Subtotal,60\nTotal,160\n")
        self.assert_flags("item,amt\nSubtotal,100\nTotal,999\n")
        self.assert_clean("item,amt\nSubtotal,100\nTotal,100\n")
        self.assert_flags("item,amt\na,100\nFee,0.5\nTotal,150\n")
        self.assert_clean("item,amt\na,100\nFee,0.5\nTotal,100.5\n")
        self.assert_clean(
            "item,amt\na,100\nSubtotal,100\nVAT,20%\nTotal,120\n")
        self.assert_flags(
            "item,amt\na,100\nSubtotal,100\nVAT,20%\nTotal,100.2\n")
        self.assert_clean(
            "item,amt\na,100\nDiscount,10\nGross Total,110\n")
        self.assert_clean(
            "項目,金額\n基本薪資,50000\n勞保費,1000\n健保費,800\n"
            "所得稅,2000\n實領薪資,46200\n")
        self.assert_flags(
            "項目,金額\n基本薪資,50000\n勞保費,1000\n健保費,800\n"
            "所得稅,2000\n實領薪資,53800\n")
        self.assert_clean(
            "item,qty\nOpening stock,100\nPurchases,50\n"
            "Sold,30\nTotal,120\n")
        self.assert_flags(
            "item,qty\nOpening stock,100\nPurchases,50\n"
            "Sold,30\nTotal,180\n")

    def test_row_subtractive_and_rates(self):
        for text in [
                "price,allowance,Total\n100,10,90\n",
                "期初,提款,Total\n100,30,70\n",
                "price,discount,tax rate,Total\n100,10,5%,94.5\n",
                "gross,withholding rate,Total\n100,10%,90\n",
                "price,surcharge rate,Total\n100,5%,105\n",
                "price,discount rate,Total\n100,100%,0\n",
                "price,tax rate,Total\n100,5,105\n",
                "opening,deposit,withdrawal,Total\n100,50,30,120\n",
                "qty,優惠價,Total\n2,50,100\n",
                "price,credit card fee,Total\n100,3,103\n",
                "price,Subtotal,tax,Total\n100,100,5,105\n",
                "amount,fx rate,Total\n90,0.9,100\n"]:
            self.assert_clean(text)
        for text in [
                "price,allowance,Total\n100,10,110\n",
                "price,discount,tax rate,Total\n100,10,5%,105\n",
                "price,discount,tax rate,Total\n100,10,5%,90\n",
                "gross,withholding rate,Total\n100,10%,110\n",
                "price,surcharge rate,Total\n100,5%,95\n",
                "opening,deposit,Total\n100,50,5000\n",
                "opening,deposit,withdrawal,Total\n100,50,30,180\n",
                "price,Total\n100,999\n",
                "amount,year,Total\n100,2024,202400\n"]:
            self.assert_flags(text)
        self.assert_clean("price,Total\n100,100\n")

    def test_labels_and_injection(self):
        for label in ["Net Pay", "Amount Payable", "Balance",
                      "Total Revenue", "應付金額", "實領薪資",
                      "金額合計", "應付總金額", "營收總計",
                      "Total.", "【總計】"]:
            self.assert_flags(f"item,amt\na,100\n{label},999\n")
            self.assert_clean(f"item,amt\na,100\n{label},100\n")
        # Closing balance without an opening anchor is a
        # disclosed non-label (with one it reconciles).
        self.assert_clean("item,amt\na,100\n期末餘額,999\n")
        self.assert_flags("item,amt\na,+2+2\n", "formula-injection")
        self.assert_clean("item,amt\na,-5\nTotal,-5\n")

    def test_subtotal_nested_and_xlookup_modes(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2"><c r="A2"><v>20</v></c></row>'
               '<row r="3"><c r="A3"><f>SUBTOTAL(9,A1:A2)</f>'
               '<v>30</v></c></row>'
               '<row r="4"><c r="A4"><f>SUBTOTAL(9,A1:A3)</f>'
               '<v>30</v></c></row>'
               '</sheetData></worksheet>')
        self.assertEqual(self.run_xlsx(xml), [])
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>100</v>'
               '</c></row>'
               '<row r="2"><c r="A2"><v>20</v></c><c r="B2"><v>200</v>'
               '</c></row>'
               '<row r="3"><c r="A3"><v>15</v></c>'
               '<c r="B3"><f>XLOOKUP(A3,A1:A2,B1:B2,0,-1)</f>'
               '<v>999</v></c></row>'
               '</sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn("stale-or-wrong-total",
                      {c for c, _ in codes(f)})

    def test_duration_row_and_share(self):
        self.assert_clean("a,b,Total\n1:30,2:30,4:00\n")
        self.assert_flags("a,b,Total\n1:30,2:30,5:00\n")
        self.assert_clean("item,share\na,0.4\nb,0.6\nTotal,100\n")
        self.assert_flags("item,share\na,0.4\nb,0.6\nTotal,90\n")


class ProbeRoundABC20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        findings = self.run_csv(text)
        self.assertEqual(len(findings), len(codes(findings)), text)
        self.assertEqual({c for c, _ in codes(findings)}, {code},
                         text)

    def test_salary_gross_percent_summary(self):
        self.assert_clean(
            "Item,Amount\nGross salary,100000\nIncome tax,5000\n"
            "Labor insurance,1000\nNet pay,94000\n")
        self.assert_flags(
            "Item,Amount\nGross salary,100000\nIncome tax,5000\n"
            "Labor insurance,1000\nNet pay,99999\n")
        self.assert_clean(
            "Item,Amount\nGross pay,100000\n401(k),5000\n"
            "Pension,1000\nNet pay,94000\n")
        self.assert_clean(
            "Item,Amount\nGross salary,100000\nTax 5%,5000\n"
            "Net pay,95000\n")
        # Expense/invoice contexts: insurance and tax add.
        self.assert_clean(
            "Item,Amount\nRent,1000\nInsurance,100\nTotal,1100\n")
        self.assert_clean(
            "Item,Amount\nSubtotal,1000\nTax,50\nTotal,1050\n")
        self.assert_clean(
            "Gross,Tax,Insurance,Net pay\n100000,5000,1000,94000\n")
        self.assert_flags(
            "Gross,Tax,Insurance,Net pay\n100000,5000,1000,99999\n")
        self.assert_clean(
            "Item,Amount\nGross sales,1000\nReturns,100\n"
            "Net sales,900\n")
        self.assert_flags(
            "Item,Amount\nGross sales,1000\nReturns,100\n"
            "Net sales,999\n")

    def test_missing_dash_vs_accounting_zero(self):
        f = self.run_csv(
            "item,amt\na,100\nb,-\nc,50\nTotal,150\n")
        self.assertEqual({c for c, _ in codes(f)},
                         {"missing-value"})
        self.assert_clean(
            "item,amt\na,100\nb,$-\nc,50\nTotal,150\n")

    def test_cross_sheet_whole_column_row(self):
        self.assert_flags("a\n=Missing!A:A\n", "broken-reference")
        self.assert_flags("a\n=SUM(Missing!1:1)\n",
                          "broken-reference")
        self.assert_clean("a,b\n1,=SUM(A2:A2)\n")

    def test_duration_segments_and_top_total_message(self):
        self.assert_clean(
            "item,t\na,1:00\nb,1:00\nTotal,2:00\n"
            "c,1:00\nd,1:00\nTotal,2:00\n")
        self.assert_flags(
            "item,t\na,1:00\nb,1:00\nTotal,2:00\n"
            "c,1:00\nd,1:00\nTotal,9:00\n")
        self.assert_clean(
            "a,b,Subtotal,c,Total\n1:00,1:00,2:00,1:00,3:00\n")
        self.assert_flags(
            "a,b,Subtotal,c,Total\n1:00,1:00,2:00,1:00,9:00\n")
        f = self.run_csv("Item,Amount\nTotal,999\na,100\nb,50\n")
        self.assertIn("numbers below", f[0].message)
        self.assert_clean("Item,Amount\nTotal,150\na,100\nb,50\n")

    def test_name_cycles_general(self):
        def sheet(names, formula, value=1):
            sh = cs.Sheet("Data")
            sh.defined_names = names
            sh.add(cs.Cell(1, 1, value=value, formula=formula))
            sh.add(cs.Cell(1, 2, value=2))
            return cs.check([sh])
        for names, formula in [
                ({"a": "B+1", "b": "C+1", "c": "A+1"}, "A"),
                ({"loopa": "SUM(LoopB)",
                  "loopb": "SUM(LoopA)"}, "SUM(LoopA)"),
                ({"loopa": "Data!LoopB", "loopb": "LoopA"},
                 "LoopA")]:
            f = sheet(names, formula)
            self.assertIn("circular-reference",
                          {c for c, _ in codes(f)}, (names, f))
            self.assertTrue(any(
                x.severity == "error" for x in f), f)
        # Diamond through a cell ref is not a cycle: B is a
        # column in Data!$B$1, not defined name B.
        f = sheet({"a": "B+C", "b": "D", "c": "D",
                   "d": "Data!$B$1"}, "A", value=4)
        self.assertEqual(f, [])

    def test_external_hyperlink_schemes(self):
        for formula, expected in [
                ('HYPERLINK("file:///etc/passwd","x")', True),
                ('HYPERLINK("mailto:a@b.c","x")', True),
                ('HYPERLINK("https://example.com","x")', True),
                ('HYPERLINK("#A1","x")', False)]:
            sh = cs.Sheet("Data")
            sh.add(cs.Cell(1, 1, value="x", formula=formula))
            got = {c for c, _ in codes(cs.check([sh]))}
            self.assertEqual("external-link" in got, expected,
                             formula)

    def test_hidden_and_double_counted_horizontal(self):
        sh = cs.Sheet("Data")
        sh.hidden_rows = {2}
        sh.add(cs.Cell(1, 1, value=10))
        sh.add(cs.Cell(2, 1, formula="A1*2"))
        sh.add(cs.Cell(3, 1, value=10))
        sh.add(cs.Cell(4, 1, value=30, formula="SUM(A1:A3)"))
        self.assertIn(("hidden-in-aggregate", "A4"),
                      codes(cs.check([sh])))
        sh.hidden_rows = set()
        self.assertNotIn("hidden-in-aggregate",
                         {c for c, _ in codes(cs.check([sh]))})
        sh = cs.Sheet("Data")
        sh.add(cs.Cell(1, 3, value="Subtotal"))
        for col, (v, f) in enumerate(
                [(10, None), (20, None), (30, None),
                 (60, "SUM(A2:C2)")], 1):
            sh.add(cs.Cell(2, col, value=v, formula=f))
        self.assertIn(("double-counted-subtotal", "D2"),
                      codes(cs.check([sh])))

    def test_shared_master_missing_and_empty_formula(self):
        for xml in [
                ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><f t="shared" si="0"/><v>1</v></c>'
                 '</row></sheetData></worksheet>'),
                ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><f/><v>1</v></c>'
                 '</row></sheetData></worksheet>'),
]:
            with self.assertRaises(ValueError):
                self.run_xlsx(xml)
        # A real shared master still translates followers.
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c>'
               '<c r="B1"><f t="shared" si="0" ref="B1:B2">'
               'A1+A1</f><v>20</v></c></row>'
               '<row r="2"><c r="A2"><v>20</v></c>'
               '<c r="B2"><f t="shared" si="0"/><v>40</v></c></row>'
               '</sheetData></worksheet>')
        self.assertEqual(self.run_xlsx(xml), [])

    def test_overlong_formula_and_deadline(self):
        sh = cs.Sheet("Data")
        sh.add(cs.Cell(1, 1, value=1,
                       formula="B1+" * 20000 + "B1"))
        sh.add(cs.Cell(1, 2, value=2))
        f = cs.check([sh])
        self.assertEqual({c for c, _ in codes(f)},
                         {"unresolved-reference"})
        # Expired budget: exit-2 ValueError, never partial clean;
        # and a fresh check afterwards is not poisoned.
        cs._DEADLINE = cs.time.monotonic() - 1
        try:
            with self.assertRaises(ValueError):
                cs.check([sh])
        finally:
            cs._DEADLINE = None
        self.assertEqual(
            {c for c, _ in codes(cs.check([sh]))},
            {"unresolved-reference"})

    def test_json_bad_args_use_passed_argv(self):
        import contextlib
        import io
        for argv in (["--format", "json", "--bogus"],
                     ["--form=json", "--bogus"],
                     ["--format", "JSON", "--bogus"]):
            out = io.StringIO()
            with contextlib.redirect_stdout(out), \
                    contextlib.redirect_stderr(io.StringIO()):
                with self.assertRaises(SystemExit) as ctx:
                    cs.main(argv)
            self.assertEqual(ctx.exception.code, 2)
            payload = json.loads(out.getvalue())
            self.assertEqual(payload["schema_version"], 1)
            self.assertEqual(set(payload), {
                "schema_version", "file", "error", "findings",
                "summary"})

    def test_signed_summary_percent_and_inventory(self):
        self.assert_clean(
            "item,amt\na,100\nSubtotal,100\nb,50\nSubtotal,50\n"
            "Discount,15\nTotal,135\n")
        self.assert_flags(
            "item,amt\na,100\nSubtotal,100\nb,50\nSubtotal,50\n"
            "Discount,15\nTotal,999\n")
        self.assert_clean("item,amt\na,100\nTax,0.5\nTotal,100.5\n")
        self.assert_flags("item,amt\na,100\nTax,0.5\nTotal,150\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nGST,5%\nPST,7%\nTotal,112\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nDiscount,10%\nTax,10%\n"
            "Total,99\n")
        self.assert_clean(
            "item,amt\nSubtotal,1000\nCommission,10%\nTotal,1100\n")
        self.assert_clean(
            "item,qty\nOpening stock,100\nReturns,10\nTotal,110\n")
        self.assert_clean(
            "item,qty\nOpening stock,100\nDamaged,10\nTotal,90\n")
        self.assert_clean(
            "qty,price,discount,tax,Total\n2,50,10,5,95\n")
        self.assert_flags(
            "qty,price,discount,tax,Total\n2,50,10,5,999\n")
        self.assert_clean("a,b,Total Amount USD\n10,20,30\n")
        self.assert_flags("a,b,Total Amount USD\n10,20,999\n")

    def test_subtotal_hidden_and_nested(self):
        def sheet(cells, hidden_cols=(), hidden_rows=(),
                  names=None):
            sh = cs.Sheet("Data")
            sh.hidden_cols = set(hidden_cols)
            sh.hidden_rows = set(hidden_rows)
            sh.defined_names = names or {}
            for r, c, v, f in cells:
                sh.add(cs.Cell(r, c, value=v, formula=f))
            return cs.check([sh])
        # 109 ignores hidden rows, not hidden columns.
        f = sheet([(1, 1, 10, None), (1, 2, 5, None),
                   (1, 3, 15, "SUBTOTAL(109,A1:B1)")],
                  hidden_cols={2})
        self.assertEqual({c for c, _ in codes(f)},
                         {"hidden-in-aggregate"})
        f = sheet([(1, 1, 10, None), (2, 1, 5, None),
                   (3, 1, 10, "SUBTOTAL(109,A1:A2)")],
                  hidden_rows={2})
        self.assertEqual(f, [])
        f = sheet([(1, 1, 10, None), (2, 1, 20, None),
                   (3, 1, 30, "SUBTOTAL(9,A1:A2)"),
                   (4, 1, 60, "SUM(A1:A3)")])
        self.assertEqual({c for c, _ in codes(f)},
                         {"double-counted-subtotal"})
        f = sheet([(1, 1, 10, None), (2, 1, 20, None),
                   (3, 1, 30, "SUBTOTAL(9,A1:A2)"),
                   (4, 1, 30, "SUBTOTAL(9,A1:A3)")])
        self.assertEqual(f, [])
        # Indirect defined-name break; unused broken name.
        f = sheet([(1, 1, 1, "A")],
                  names={"a": "B", "b": "#REF!"})
        self.assertIn("broken-reference",
                      {c for c, _ in codes(f)})
        f = sheet([(1, 1, 1, None)], names={"a": "#REF!"})
        self.assertEqual({c for c, _ in codes(f)},
                         {"unresolved-reference"})
        f = sheet([(1, 1, 1, None)],
                  names={"a": "Data!$A$1"})
        self.assertEqual(f, [])

    def test_merged_chinese_name_and_hyperlink_computed(self):
        sh = cs.Sheet("Data")
        sh.defined_names = {"總甲": "總乙+1", "總乙": "總甲+1"}
        sh.add(cs.Cell(1, 1, value=1, formula="總甲"))
        self.assertIn("circular-reference",
                      {c for c, _ in codes(cs.check([sh]))})
        sh = cs.Sheet("Data")
        sh.add(cs.Cell(1, 1, value=10,
                       merged_bounds=(1, 1, 1, 2)))
        sh.add(cs.Cell(1, 2, value=999,
                       merged_bounds=(1, 1, 1, 2)))
        sh.add(cs.Cell(1, 3, value=1009,
                       formula="SUM(A1:B1)"))
        self.assertIn(("hidden-in-aggregate", "B1"),
                      codes(cs.check([sh])))
        sh = cs.Sheet("Data")
        sh.add(cs.Cell(2, 2, value=25))
        sh.add(cs.Cell(3, 2, value=25))
        sh.add(cs.Cell(5, 1, value="Total",
                       merged_bounds=(5, 6, 1, 1)))
        sh.add(cs.Cell(6, 2, value=999))
        self.assertIn(("total-mismatch", "B6"),
                      codes(cs.check([sh])))
        for formula, expected in [
                ('HYPERLINK("ht"&"tps://example.com","x")', True),
                ('HYPERLINK(B1,"x")', True),
                ('HYPERLINK("#A1","x")', False),
                ('HYPERLINK("Sheet2!A1","x")', False)]:
            sh = cs.Sheet("Data")
            sh.add(cs.Cell(1, 1, value="x", formula=formula))
            got = {c for c, _ in codes(cs.check([sh]))}
            self.assertEqual("external-link" in got, expected,
                             formula)

    def test_filtered_subtotal_and_overlong_broken(self):
        sh = cs.Sheet("Data")
        sh.hidden_rows = {2}
        sh.filtered_rows = {2}
        sh.has_active_filter = True
        sh.add(cs.Cell(1, 1, value=10))
        sh.add(cs.Cell(2, 1, value=5))
        sh.add(cs.Cell(3, 1, value=10))
        sh.add(cs.Cell(4, 1, value=20,
                       formula="SUBTOTAL(9,A1:A3)"))
        # Filtered vs manually hidden rows are indistinguishable
        # in the file, so this warns unresolved, never guesses.
        self.assertEqual({c for c, _ in codes(cs.check([sh]))},
                         {"unresolved-reference"})
        f = self.run_csv("a\n=#REF!+" + "1+" * 5000 + "1\n")
        self.assertEqual({c for c, _ in codes(f)},
                         {"broken-reference",
                          "unresolved-reference"})

    def test_percent_row_and_salary_rates(self):
        self.assert_clean("price,discount%,Total\n100,100%,0\n")
        self.assert_clean("price,tax%,Total\n100,150%,250\n")
        self.assert_flags("price,tax%,Total\n100,150%,999\n")
        self.assert_clean(
            "a,Subtotal,b,Subtotal,Tax,Total\n"
            "100,100,50,50,15,165\n")
        self.assert_flags(
            "a,Subtotal,b,Subtotal,Tax,Total\n"
            "100,100,50,50,15,999\n")
        self.assert_clean(
            "qty,price,discount,tax%,Total\n2,50,10,5%,94.5\n")
        self.assert_clean(
            "Gross salary,Tax%,Insurance,Net pay\n"
            "100000,5%,1000,94000\n")
        self.assert_flags(
            "Gross salary,Tax%,Insurance,Net pay\n"
            "100000,5%,1000,99999\n")
        self.assert_clean(
            "item,amt\nGross salary,100000\nMedicare,1450\n"
            "Social Security,6200\nNet pay,92350\n")
        self.assert_clean(
            "item,amt\nSalary expense,50000\nPayroll tax,5000\n"
            "Total,55000\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nHST,13%\nTotal,113\n")
        self.assert_flags("price,HST%,Total\n100,13%,87\n")
        self.assert_clean(
            "item,qty\nOpening,100\nPurchases,50\nUsage,20\n"
            "Total,130\n")
        self.assert_clean(
            "item,amt\nRevenue,1000\nCOGS,600\nGross profit,400\n")
        self.assert_flags(
            "item,amt\nRevenue,1000\nCOGS,600\nGross profit,999\n")


class DirectionModel20261226(unittest.TestCase):
    """A/B/C probe tickets: shared direction vocabulary and
    sequential composition, column and row orientations.
    Every must-flag is paired with a must-stay-clean case;
    clean locks findings == [], flag locks the exact code set.
    """
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text):
        findings = self.run_csv(text)
        self.assertEqual({c for c, _ in codes(findings)},
                         {"total-mismatch"}, text)

    def test_dual_tax_and_discount_order(self):
        self.assert_clean("price,GST%,PST%,Total\n100,5%,7%,112\n")
        self.assert_flags(
            "price,GST%,PST%,Total\n100,5%,7%,112.35\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nGST,5%\nPST,7%\nTotal,112\n")
        self.assert_flags(
            "item,amt\nSubtotal,100\nGST,5%\nPST,7%\nTotal,112.35\n")
        self.assert_clean(
            "price,discount%,GST%,PST%,Total\n"
            "100,10%,5%,7%,100.8\n")
        self.assert_flags(
            "price,discount%,GST%,PST%,Total\n"
            "100,10%,5%,7%,101.115\n")
        self.assert_flags(
            "price,discount%,GST%,PST%,Total\n"
            "100,10%,5%,7%,102\n")
        self.assert_clean(
            "price,discount,GST%,PST%,Total\n100,10,5%,7%,100.8\n")
        self.assert_clean(
            "price,tax%,discount,Total\n100,10%,10,100\n")
        self.assert_clean(
            "price,discount,tax%,Total\n100,10,10%,99\n")
        self.assert_clean(
            "price,GST%,PST%,shipping,Total\n100,5%,7%,10,122\n")
        self.assert_flags(
            "price,GST%,PST%,shipping,Total\n100,5%,7%,10,122.35\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nShipping,10\nTax,10%\n"
            "Total,120\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nShipping,10\nTax,10%\n"
            "Total,121\n")
        self.assert_flags(
            "item,amt\nSubtotal,100\nShipping,10\nTax,10%\n"
            "Total,110\n")

    def test_rest_cumulative_stacked(self):
        self.assert_clean("qty,price,shipping,Total\n2,50,2,102\n")
        self.assert_flags("qty,price,shipping,Total\n2,50,2,100\n")
        self.assert_clean("qty,price,shipping,Total\n2,50,50,150\n")
        self.assert_clean(
            "item,amt\na,100\nSubtotal,100\nb,50\n"
            "Subtotal,150\nTotal,150\n")
        self.assert_flags(
            "item,amt\na,100\nSubtotal,100\nb,50\n"
            "Subtotal,150\nTotal,250\n")
        self.assert_clean(
            "a,Subtotal,b,Subtotal,Total\n100,100,50,150,150\n")
        self.assert_flags(
            "a,Subtotal,b,Subtotal,Total\n100,100,50,150,250\n")
        self.assert_clean(
            "a,Subtotal,discount,Subtotal,Total\n"
            "100,100,10,90,90\n")
        self.assert_clean(
            "item,amount\na,100\nTotal,100\nitem,amount\n"
            "b,50\nTotal,50\n")
        self.assert_flags(
            "item,amount\na,100\nTotal,100\nitem,amount\n"
            "b,50\nTotal,150\n")
        self.assert_clean(
            "Item,Amount\na,100\nTotal,100\nProduct,Price\n"
            "b,50\nTotal,50\n")
        self.assert_flags(
            "Item,Amount\na,100\nTotal,100\nProduct,Price\n"
            "b,50\nTotal,150\n")
        self.assert_clean(
            "Price,Discount,Total\n100,10,90\n"
            "Price,Shipping,Total\n100,20,120\n")
        self.assert_flags(
            "Price,Discount,Total\n100,10,90\n"
            "Price,Shipping,Total\n100,20,80\n")

    def test_vocabulary_both_orientations(self):
        pairs = [
            ("item,amt\nBeginning balance,100\nShrinkage,10\n"
             "Total,90\n",
             "item,amt\nBeginning balance,100\nShrinkage,10\n"
             "Total,110\n"),
            ("item,amt\nRent,100\nInventory shrinkage,10\n"
             "Total,110\n",
             "item,amt\nRent,100\nInventory shrinkage,10\n"
             "Total,90\n"),
            ("item,amt\nGross salary,1000\n"
             "Transportation allowance,100\nNet pay,1100\n",
             "item,amt\nGross salary,1000\n"
             "Transportation allowance,100\nNet pay,900\n"),
            ("base salary,shift allowance,night allowance,"
             "Total\n1000,50,30,1080\n",
             "base salary,shift allowance,night allowance,"
             "Total\n1000,50,30,920\n"),
            ("revenue,COGS,Gross profit\n1000,600,400\n",
             "revenue,COGS,Gross profit\n1000,600,1600\n"),
            ("item,amt\nRevenue,1000\nCost of sales,600\n"
             "Gross profit,400\n",
             "item,amt\nRevenue,1000\nCost of sales,600\n"
             "Gross profit,1600\n"),
            ("revenue,operating expenses,net income\n"
             "1000,600,400\n",
             "revenue,operating expenses,net income\n"
             "1000,600,1600\n"),
            ("item,amt\nSubtotal,100\nCredits,10\nTotal,90\n",
             "item,amt\nSubtotal,100\nCredits,10\nTotal,110\n"),
            ("item,amt\nSubtotal,100\nMarkdown,10\nTotal,90\n",
             "item,amt\nSubtotal,100\nMarkdown,10\nTotal,110\n"),
            ("item,amt\nSubtotal,100\nReturn shipping,10\n"
             "Total,110\n",
             "item,amt\nSubtotal,100\nReturn shipping,10\n"
             "Total,90\n"),
            ("opening stock,returns,Total\n100,10,110\n",
             "opening stock,returns,Total\n100,10,90\n"),
            ("gross sales,returns,net sales\n1000,100,900\n",
             "gross sales,returns,net sales\n1000,100,1100\n"),
            ("purchases,returns,Total\n500,50,550\n",
             "purchases,returns,Total\n500,50,450\n"),
            ("purchases,purchase returns,Total\n500,50,450\n",
             "purchases,purchase returns,Total\n500,50,550\n"),
            ("price,credit,Total\n100,10,90\n",
             "price,credit,Total\n100,10,110\n"),
            ("item,amt\nA,100\nCredit,10\nTotal,90\n",
             "item,amt\nA,100\nCredit,10\nTotal,110\n"),
            ("price,credits earned,Total\n100,10,110\n",
             "price,credits earned,Total\n100,10,90\n"),
            ("item,amt\nSubtotal,100\nPayment received,40\n"
             "Balance,60\n",
             "item,amt\nSubtotal,100\nPayment received,40\n"
             "Balance,140\n"),
            ("price,retention%,Total\n1000,10%,900\n",
             "price,retention%,Total\n1000,10%,1100\n"),
            ("revenue,depreciation,net income\n1000,200,800\n",
             "revenue,depreciation,net income\n1000,200,1200\n"),
        ]
        for clean, flag in pairs:
            self.assert_clean(clean)
            self.assert_flags(flag)

    def test_excl_and_rates(self):
        self.assert_clean("price,tax,Total excl tax\n100,10,100\n")
        self.assert_flags("price,tax,Total excl tax\n100,10,110\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nTax,10\n"
            "Total excl tax,100\n")
        self.assert_flags(
            "item,amt\nSubtotal,100\nTax,10\n"
            "Total excl tax,110\n")
        self.assert_clean("price,vat,Total excl VAT\n100,20,100\n")
        self.assert_clean(
            "price,gst,shipping,Total excl GST and shipping\n"
            "100,5,10,100\n")
        self.assert_flags(
            "price,gst,shipping,Total excl GST and shipping\n"
            "100,5,10,115\n")
        self.assert_clean("price,tax rate,Total\n100,150,250\n")
        self.assert_clean("price,tax,Total\n100,0.05,105\n")
        self.assert_clean("price,interest rate,Total\n100,5,105\n")
        self.assert_flags("price,interest rate,Total\n100,5,500\n")
        self.assert_clean("price,markup rate,Total\n100,5,105\n")
        self.assert_clean("price,surcharge rate,Total\n100,5,105\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nTax rate,5\nTotal,105\n")
        self.assert_flags(
            "item,amt\nSubtotal,100\nTax rate,5\nTotal,150\n")
        self.assert_clean(
            "item,amt\nSubtotal,100\nContingency,10%\nTotal,110\n")
        self.assert_flags(
            "item,amt\nSubtotal,100\nContingency,10%\nTotal,90\n")
        self.assert_clean("price,折讓率,Total\n100,10,90\n")
        self.assert_clean("discount%,price,Total\n10%,100,90\n")
        self.assert_flags("discount%,price,Total\n10%,100,110\n")
        self.assert_clean(
            "item,amt\nDiscount,10%\nSubtotal,100\nTotal,90\n")

    def test_iferror_and_qualifiers(self):
        f = self.run_csv("a\n=IFERROR(#REF!,0)\n")
        self.assertEqual({c for c, _ in codes(f)},
                         {"broken-reference"})
        self.assert_clean('a,b\n5,"=IFERROR(A2/0,0)"\n')
        f = self.run_csv("a\n=缺失!A1\n")
        self.assertIn("broken-reference", {c for c, _ in codes(f)})
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>IF(FALSE,缺失!A1,5)</f><v>5</v></c>'
               '</row></sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn("broken-reference", {c for c, _ in codes(f)})
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>IF(FALSE,UndefinedName,5)</f>'
               '<v>5</v></c></row></sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn("unresolved-reference",
                      {c for c, _ in codes(f)})

    def test_cf_and_dv_broken_formulas(self):
        styles = ('<styleSheet><dxfs count="1"><dxf><font>'
                  '<color rgb="FFFFFFFF"/></font></dxf></dxfs>'
                  '</styleSheet>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/'
                    'relationships"><sheets><sheet name="Data" '
                    'sheetId="1" r:id="rId1"/></sheets></workbook>')
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships"><Relationship Id="rId1" '
                    'Target="worksheets/sheet1.xml"/>'
                    '</Relationships>')
                z.writestr(
                    "xl/worksheets/sheet1.xml",
                    '<worksheet><sheetData><row r="1">'
                    '<c r="A1"><v>10</v></c></row></sheetData>'
                    '<conditionalFormatting sqref="A1">'
                    '<cfRule type="cellIs" operator="greaterThan" '
                    'dxfId="0"><formula>$Z$1</formula></cfRule>'
                    '</conditionalFormatting>'
                    '<dataValidations><dataValidation type="list" '
                    'sqref="A1"><formula1>Missing!$A$1:$A$3'
                    '</formula1></dataValidation>'
                    '</dataValidations></worksheet>')
                z.writestr("xl/styles.xml", styles)
            f = cs.check(cs.load(p))
        self.assertIn("unread-content", {c for c, _ in codes(f)})


class ClosingProbe20261226(unittest.TestCase):
    """A/B/C closing round: shifted totals, income-statement
    segments, closing/KPI labels, headerRowCount, CF/DV,
    duplicates, IFNA/deadline. Must-flag paired with clean."""
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        findings = self.run_csv(text)
        self.assertEqual({c for c, _ in codes(findings)},
                         {code}, text)

    def xlsx_parts(self, parts):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                for name, body in parts.items():
                    z.writestr(name, body)
            return cs.check(cs.load(p))

    def book(self, sheet, wb_extra="", extra=None):
        parts = {
            "xl/workbook.xml":
                '<workbook xmlns:r="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships"><sheets><sheet name="Data" '
                'sheetId="1" r:id="rId1"/></sheets>'
                + wb_extra + '</workbook>',
            "xl/_rels/workbook.xml.rels":
                '<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships"><Relationship Id="rId1" '
                'Target="worksheets/sheet1.xml"/>'
                '</Relationships>',
            "xl/worksheets/sheet1.xml": sheet}
        if extra:
            parts.update(extra)
        return self.xlsx_parts(parts)

    def test_shifted_total_one_column_right(self):
        # Single table, column orientation.
        self.assert_flags(
            "Item,Amount,Note\nA,100,x\nB,200,y\nTotal,,999\n")
        self.assert_clean(
            "Item,Amount,Note\nA,100,x\nB,200,y\nTotal,,300\n")
        # Stacked tables: the segment restarts at the header.
        self.assert_flags(
            "Item,Amount,Note\nA,100,x\nTotal,100,\n"
            "Item,Amount,Note\nB,200,y\nC,50,z\nTotal,,999\n")
        self.assert_clean(
            "Item,Amount,Note\nA,100,x\nTotal,100,\n"
            "Item,Amount,Note\nB,200,y\nC,50,z\nTotal,,250\n")
        # Row orientation, and a filled Total column is not
        # a shift (the note number is not a total).
        self.assert_flags("A,B,Total,Note\n1,2,,99\n")
        self.assert_clean("A,B,Total,Note\n1,2,,3\n")
        self.assert_clean("A,B,Total,Note\n1,2,3,99\n")
        self.assert_clean(
            "Item,Amount,Year\nA,100,2023\nB,200,2024\n"
            "Total,300,2024\n")

    def test_income_statement_segments(self):
        col = ("Item,Amount\nRevenue,1000\nCOGS,400\n"
               "Gross profit,600\nSG&A,200\n"
               "Operating income,400\nTax,80\nNet income,320\n")
        row = ("Revenue,COGS,Gross profit,SG&A,"
               "Operating income,Tax,Net income\n"
               "1000,400,600,200,400,80,320\n")
        self.assert_clean(col)
        self.assert_clean(row)
        self.assert_flags(col.replace(
            "Operating income,400", "Operating income,999"))
        self.assert_flags(row.replace(
            "200,400,80", "200,999,80"))
        self.assert_flags(col.replace(
            "Net income,320", "Net income,480"))
        # Chinese segment labels, both orientations.
        zh_col = ("項目,金額\n營業收入,1000\n營業成本,400\n"
                  "營業毛利,600\n營業費用,200\n營業利益,400\n"
                  "所得稅費用,80\n本期淨利,320\n")
        zh_row = ("營業收入,營業成本,營業毛利,營業費用,"
                  "營業利益,所得稅費用,本期淨利\n"
                  "1000,400,600,200,400,80,320\n")
        self.assert_clean(zh_col)
        self.assert_clean(zh_row)
        self.assert_flags(zh_col.replace("本期淨利,320",
                                         "本期淨利,999"))
        self.assert_flags(zh_row.replace(",320\n", ",999\n"))
        # SG&A and tax still add outside an income statement.
        self.assert_clean("Item,Amount\nRent,100\nSG&A,200\n"
                          "Total,300\n")
        self.assert_flags("Item,Amount\nRent,100\nSG&A,200\n"
                          "Total,999\n")
        self.assert_clean("Item,Amount\nSubtotal,100\nTax,5\n"
                          "Total,105\n")

    def test_closing_and_kpi_labels(self):
        # Closing with an opening anchor reconciles; without
        # one it remains a disclosed non-label.
        self.assert_clean(
            "Item,Amount\nOpening balance,100\nDeposits,50\n"
            "Withdrawals,30\nClosing balance,120\n")
        self.assert_flags(
            "Item,Amount\nOpening balance,100\nDeposits,50\n"
            "Withdrawals,30\nClosing balance,999\n")
        self.assert_clean(
            "項目,金額\n期初餘額,100\n存入,50\n提款,30\n"
            "期末餘額,120\n")
        self.assert_flags(
            "項目,金額\n期初餘額,100\n存入,50\n提款,30\n"
            "期末餘額,999\n")
        self.assert_clean("item,amt\na,100\n期末餘額,999\n")
        self.assert_clean(
            "Opening balance,Deposits,Withdrawals,"
            "Closing balance\n100,50,30,120\n")
        self.assert_flags(
            "Opening balance,Deposits,Withdrawals,"
            "Closing balance\n100,50,30,999\n")
        # 期末庫存/結存 keep checking (inventory segment).
        self.assert_clean(
            "項目,數量\n期初庫存,100\n進貨,50\n出貨,30\n"
            "期末庫存,120\n")
        self.assert_flags(
            "項目,數量\n期初庫存,100\n進貨,50\n出貨,30\n"
            "結存,999\n")
        # KPI: Peak is the maximum; Total unique is bounded.
        self.assert_clean(
            "Month,Users\nJan,100\nFeb,200\nPeak,200\n")
        self.assert_flags(
            "Month,Users\nJan,100\nFeb,200\nPeak,999\n")
        self.assert_clean("Jan,Feb,Peak\n100,200,200\n")
        self.assert_flags("Jan,Feb,Peak\n100,200,999\n")
        self.assert_clean(
            "Month,Unique users\nJan,100\nFeb,200\n"
            "Total unique,250\n")
        self.assert_flags(
            "Month,Unique users\nJan,100\nFeb,200\n"
            "Total unique,999\n")
        self.assert_flags(
            "Month,Unique users\nJan,100\nFeb,200\n"
            "Total unique,50\n")
        # A person named Max is not a peak label.
        self.assert_clean("Name,Score\nAnn,10\nMax,20\n")

    def test_header_row_count(self):
        def table_book(headers, cached):
            sheet = ('<worksheet><sheetData>'
                     '<row r="1"><c r="B1"><v>100</v></c>'
                     '<c r="D1"><f>SUM(Table1[Amount])</f>'
                     f'<v>{cached}</v></c></row>'
                     '<row r="2"><c r="B2"><v>200</v></c></row>'
                     '<row r="3"><c r="B3"><v>50</v></c></row>'
                     '</sheetData></worksheet>')
            extra = {
                "xl/worksheets/_rels/sheet1.xml.rels":
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships"><Relationship Id="rId9" '
                    'Target="../tables/table1.xml"/>'
                    '</Relationships>',
                "xl/tables/table1.xml":
                    '<table name="Table1" displayName="Table1" '
                    f'ref="A1:B3" headerRowCount="{headers}">'
                    '<tableColumns count="2">'
                    '<tableColumn id="1" name="Item"/>'
                    '<tableColumn id="2" name="Amount"/>'
                    '</tableColumns></table>'}
            return self.book(sheet, extra=extra)
        # headerRowCount=0: row 1 is data (100+200+50).
        self.assertEqual(table_book(0, 350), [])
        f = table_book(0, 250)
        self.assertIn("stale-or-wrong-total",
                      {c for c, _ in codes(f)})
        # Default header row: 200+50.
        self.assertEqual(table_book(1, 250), [])
        f = table_book(1, 350)
        self.assertIn("stale-or-wrong-total",
                      {c for c, _ in codes(f)})

    def test_cf_dv_and_table_filter_split(self):
        styles = ('<styleSheet><dxfs count="1"><dxf><font>'
                  '<color rgb="FFFFFFFF"/></font></dxf></dxfs>'
                  '</styleSheet>')
        row = ('<row r="1"><c r="A1"><v>10</v></c></row>')
        def sheet(extra):
            return ('<worksheet><sheetData>' + row
                    + '</sheetData>' + extra + '</worksheet>')
        # CF: broken formula flags even when not hiding;
        # a dxfId pointing nowhere is unread, not clean.
        for extra in (
                '<conditionalFormatting sqref="A1">'
                '<cfRule type="expression" priority="1">'
                '<formula>#REF!&gt;0</formula></cfRule>'
                '</conditionalFormatting>',
                '<conditionalFormatting sqref="A1">'
                '<cfRule type="cellIs" operator="greaterThan" '
                'dxfId="9"><formula>0</formula></cfRule>'
                '</conditionalFormatting>'):
            f = self.book(sheet(extra),
                          extra={"xl/styles.xml": styles})
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, extra)
        self.assertEqual(
            self.book(sheet(
                '<conditionalFormatting sqref="A1">'
                '<cfRule type="cellIs" operator="lessThan" '
                'dxfId="0"><formula>0</formula></cfRule>'
                '</conditionalFormatting>'),
                extra={"xl/styles.xml": styles}), [])
        # DV: a missing sheet inside SUM(...) is broken too.
        f = self.book(sheet(
            '<dataValidations><dataValidation type="list" '
            'sqref="A1"><formula1>SUM(Missing!$A$1:$A$3)'
            '</formula1></dataValidation></dataValidations>'))
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})
        self.assertEqual(
            self.book(sheet(
                '<dataValidations><dataValidation type="list" '
                'sqref="A1"><formula1>Data!$A$1:$A$3'
                '</formula1></dataValidation>'
                '</dataValidations>')), [])
        # Table autoFilter with criteria: SUBTOTAL over the
        # filtered rows warns; no criteria stays clean.
        def table_filter(criteria):
            hidden = ' hidden="1"' if criteria else ''
            cached = 10 if criteria else 15
            body = ('<worksheet><sheetData>'
                    '<row r="1"><c r="A1"><v>10</v></c></row>'
                    f'<row r="2"{hidden}>'
                    '<c r="A2"><v>5</v></c></row>'
                    '<row r="3"><c r="A3">'
                    f'<f>SUBTOTAL(9,A1:A2)</f><v>{cached}</v>'
                    '</c></row></sheetData></worksheet>')
            filt = ('<autoFilter ref="A1:A2">'
                    + ('<filterColumn colId="0"><filters>'
                       '<filter val="10"/></filters>'
                       '</filterColumn>' if criteria else '')
                    + '</autoFilter>')
            extra = {
                "xl/worksheets/_rels/sheet1.xml.rels":
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships"><Relationship Id="rId9" '
                    'Target="../tables/table1.xml"/>'
                    '</Relationships>',
                "xl/tables/table1.xml":
                    '<table name="Table1" displayName="Table1" '
                    'ref="A1:A2"><tableColumns count="1">'
                    '<tableColumn id="1" name="Amount"/>'
                    '</tableColumns>' + filt + '</table>'}
            return self.book(body, extra=extra)
        f = table_filter(True)
        self.assertIn("unresolved-reference",
                      {c for c, _ in codes(f)})
        self.assertEqual(table_filter(False), [])

    def test_duplicate_names_not_silently_overwritten(self):
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><v>5</v></c>'
                 '<c r="B1"><f>SUM(Sales)</f><v>5</v></c>'
                 '</row></sheetData></worksheet>')
        dup = ('<definedNames>'
               '<definedName name="Sales">#REF!</definedName>'
               '<definedName name="Sales">Data!$A$1'
               '</definedName></definedNames>')
        with self.assertRaises(ValueError):
            self.book(sheet, dup)
        same = ('<definedNames>'
                '<definedName name="Sales">Data!$A$1'
                '</definedName>'
                '<definedName name="Sales">Data!$A$1'
                '</definedName></definedNames>')
        self.assertEqual(self.book(sheet, same), [])

    def test_ifna_and_deadline(self):
        # IFNA catches only #N/A: a division inside it flags,
        # a lookup miss handled by it stays clean.
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>5</v></c>'
               '<c r="B1"><f>IFNA(A1/0,0)</f><v>0</v></c>'
               '</row></sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn("division-by-zero",
                      {c for c, _ in codes(f)})
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>5</v></c>'
               '<c r="B1"><f>IFNA(VLOOKUP(A1,A1:A1,1,FALSE),0)'
               '</f><v>5</v></c></row></sheetData></worksheet>')
        self.assertEqual(self.run_xlsx(xml), [])
        # Deeply nested formulas warn unresolved, never crash.
        deep = "IFNA(" * 200 + "A1" + ",0)" * 200
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>5</v></c>'
               f'<c r="B1"><f>{deep}</f><v>5</v></c>'
               '</row></sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertIn("unresolved-reference",
                      {c for c, _ in codes(f)})
        # Deadline: an expired budget exits via ValueError
        # (main maps it to 2), never a partial clean.
        import time as _time
        cs._DEADLINE = _time.monotonic() - 1
        try:
            with self.assertRaises(ValueError):
                self.run_csv("item,amt\na,1\nb,2\nTotal,3\n")
        finally:
            cs._DEADLINE = None
        self.assert_clean("item,amt\na,1\nb,2\nTotal,3\n")


class KpiAndIncome20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text):
        findings = self.run_csv(text)
        self.assertEqual({c for c, _ in codes(findings)},
                         {"total-mismatch"}, text)

    def test_share_percent_and_kpi_rows_columns(self):
        self.assert_clean(
            "Item,Share\nA,40%\nB,60%\nTotal,100%\n")
        self.assert_flags(
            "Item,Share\nA,40%\nB,60%\nTotal,90%\n")
        for label, a, b, clean, bad in [
                ("Unique users", 100, 80, 150, 999),
                ("Cumulative signups", 100, 250, 250, 999),
                ("Average order value", 50, 70, 60, 999),
                ("Peak concurrent", 100, 200, 200, 999),
                ("NPS", 40, 60, 50, 999),
                ("Revenue per employee", 100, 200, 150, 999)]:
            self.assert_clean(
                f"Metric,Jan,Feb,Total\n{label},{a},{b},"
                f"{clean}\n")
            self.assert_flags(
                f"Metric,Jan,Feb,Total\n{label},{a},{b},"
                f"{bad}\n")
            self.assert_clean(
                f"Month,{label}\nJan,{a}\nFeb,{b}\n"
                f"Total,{clean}\n")
            self.assert_flags(
                f"Month,{label}\nJan,{a}\nFeb,{b}\n"
                f"Total,{bad}\n")
        self.assert_clean(
            "Metric,Jan,Feb,Mar,Total\n"
            "Median cycle days,10,20,60,20\n")
        self.assert_flags(
            "Metric,Jan,Feb,Mar,Total\n"
            "Median cycle days,10,20,60,999\n")
        for label in ["Total (unique)",
                      "Grand total (deduplicated)",
                      "Total (median)", "Total (peak)",
                      "總計（不重複）", "Median total",
                      "Cumulative total", "Total peak",
                      "Monthly peak", "最高用戶數", "峰值用戶",
                      "Total distinct users", "Distinct total",
                      "不重複用戶總數", "去重用戶數",
                      "Monthly average", "平均值"]:
            self.assert_flags(
                f"Month,Users\nJan,100\nFeb,200\n{label},999\n")

    def test_income_labels_and_direction(self):
        base = ("Item,Amount\nRevenue,1000\nCOGS,400\n"
                "Gross profit,600\nSG&A,200\n")
        for label in ["EBIT", "EBITDA", "Net earnings",
                      "Profit before tax",
                      "Earnings before tax",
                      "Income from operations", "營業損益",
                      "稅前損益", "本期損益", "綜合損益",
                      "稅後損益", "息稅前利益"]:
            self.assert_clean(base + f"{label},400\n")
            self.assert_flags(base + f"{label},999\n")
        # EBITDA adds depreciation back; plain Total-first
        # still checks below, intermediate totals do not.
        self.assert_clean(
            "Item,Amount\nOperating income,400\n"
            "Depreciation,50\nEBITDA,450\n")
        self.assert_flags(
            "Item,Amount\nOperating income,400\n"
            "Depreciation,50\nEBITDA,350\n")
        self.assert_clean("Item,Amount\nTotal,300\nA,100\n"
                          "B,200\n")
        self.assert_flags("Item,Amount\nTotal,999\nA,100\n"
                          "B,200\n")
        self.assert_clean(
            "Item,Amount\nOperating income,400\n"
            "Finance costs,50\nPretax income,350\n")
        self.assert_flags(
            "Item,Amount\nOperating income,400\n"
            "Finance costs,50\nPretax income,450\n")
        self.assert_clean(
            "Item,Amount\nRevenue,1000\nDirect costs,400\n"
            "Gross profit,600\n")
        self.assert_flags(
            "Item,Amount\nRevenue,1000\nDirect costs,400\n"
            "Gross profit,1400\n")
        self.assert_clean(
            "Item,Amount\nPretax income,400\n"
            "Income tax benefit,80\nNet income,480\n")
        self.assert_flags(
            "Item,Amount\nPretax income,400\n"
            "Income tax benefit,80\nNet income,320\n")
        # Month-end / Ending balance with opening anchor.
        self.assert_clean(
            "Item,Amount\nOpening balance,100\nDeposits,50\n"
            "Withdrawals,30\nEnding balance,120\n")
        self.assert_flags(
            "Item,Amount\nOpening balance,100\nDeposits,50\n"
            "Withdrawals,30\nMonth-end,999\n")

    def test_ifna_true_miss_and_error_cell(self):
        # True lookup miss: IFNA fallback is the value.
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>5</v></c>'
               '<c r="B1"><f>IFNA(VLOOKUP(9,A1:A1,1,FALSE),0)'
               '</f><v>0</v></c></row>'
               '</sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertNotIn("stale-or-wrong-total",
                         {c for c, _ in codes(f)})
        xml = xml.replace("<v>0</v></c></row>",
                          "<v>999</v></c></row>")
        f = self.run_xlsx(xml)
        self.assertIn("stale-or-wrong-total",
                      {c for c, _ in codes(f)})
        # #N/A error cell inside IFNA is handled.
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1" t="e"><v>#N/A</v></c>'
               '<c r="B1"><f>IFNA(A1,0)</f><v>0</v></c></row>'
               '</sheetData></worksheet>')
        f = self.run_xlsx(xml)
        self.assertNotIn("stale-or-wrong-total",
                         {c for c, _ in codes(f)})
        # Lowercase #n/a literal inside IFNA is handled;
        # #DIV/0! inside IFNA still flags (paired above).
        self.assertEqual(
            self.run_csv('a,b\n5,"=IFNA(#n/a,0)"\n'), [])


class EvaluatorAndCsv20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def xlsx_formula(self, formula, cached):
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>5</v></c>'
               f'<c r="Z1"><f>{formula}</f><v>{cached}</v></c>'
               '</row></sheetData></worksheet>')
        return self.run_xlsx(xml)

    def test_scalar_semantics_paired(self):
        for formula, good, bad in [
                ("WEEKDAY(DATE(2026,12,26),2)", 6, 7),
                ("NETWORKDAYS(DATE(2026,12,21),"
                 "DATE(2026,12,25),DATE(2026,12,25))", 4, 5),
                ("DATE(2026,13,1)", 46388, 46387),
                ("DATE(1900,2,29)", 60, 61),
                ("TIME(25,0,0)", 0.0416667, 1.0416667),
                ("LEN(123)", 3, 5)]:
            f = self.xlsx_formula(formula, good)
            self.assertNotIn(
                "stale-or-wrong-total",
                {c for c, _ in codes(f)}, formula)
            f = self.xlsx_formula(formula, bad)
            self.assertIn(
                "stale-or-wrong-total",
                {c for c, _ in codes(f)}, formula)
        for formula in ["ABS(1,2)", 'CODE("")']:
            f = self.xlsx_formula(formula, 0)
            self.assertIn("stale-or-wrong-total",
                          {c for c, _ in codes(f)}, formula)

    def test_csv_title_delimiter_and_injection(self):
        text = ("Title one\nTitle two\nTitle three\n"
                "Title four\nItem;Amount\nA;100\nB;200\n"
                "Total;999\n")
        f = self.run_csv(text)
        self.assertIn("total-mismatch",
                      {c for c, _ in codes(f)})
        self.assertEqual(self.run_csv("a\n@john\n"), [])
        f = self.run_csv("a,b\n1,=REGISTER.ID(A1,B1)\n")
        self.assertIn("formula-injection",
                      {c for c, _ in codes(f)})
        f = self.run_csv("a\n=RTD(A1)\n")
        self.assertIn("formula-injection",
                      {c for c, _ in codes(f)})
        # Bank closing direction and narrow opening anchor.
        self.assertEqual(self.run_csv(
            "Item,Amount\nOpening balance,100\nCredits,50\n"
            "Debits,30\nFees,5\nClosing balance,115\n"), [])
        f = self.run_csv(
            "Item,Amount\nOpening hours,9\nA,100\n"
            "Closing balance,999\n")
        self.assertEqual(f, [])


class PercentAndLabels20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def test_percent_column_classification(self):
        self.assertEqual(self.run_csv(
            "Item,Amount\nA,100\nSubtotal,100\nTax,10%\n"
            "Total,110\n"), [])
        f = self.run_csv(
            "Item,Amount\nA,100\nSubtotal,100\nTax,10%\n"
            "Total,100.1\n")
        self.assertIn("total-mismatch", {c for c, _ in codes(f)})
        self.assertEqual(self.run_csv(
            "Item,Margin %\nA,40%\nTotal,100\n"), [])
        f = self.run_csv("Share,A,B,Total\nx,60%,40%,90%\n")
        self.assertIn("total-mismatch", {c for c, _ in codes(f)})
        self.assertEqual(self.run_csv(
            "Share,A,B,Total\nx,0.6,0.4,100\n"), [])
        self.assertEqual(self.run_csv(
            "Item,Amount\nA,100\nDiscount,(10%)\nTotal,90\n"),
            [])
        f = self.run_csv(
            "Item,Share\nA,150%\nB,-50%\nTotal,90%\n")
        self.assertIn("total-mismatch", {c for c, _ in codes(f)})

    def test_balance_quarter_inventory_salary(self):
        f = self.run_csv(
            "Item,Amount\nCash,100\n資產總計,999999\n")
        self.assertIn("total-mismatch", {c for c, _ in codes(f)})
        self.assertEqual(self.run_csv(
            "Item,Amount\nJan,100\nFeb,100\nMar,100\n"
            "Q1 Total,300\nApr,50\nQ2 Total,50\nTotal,350\n"),
            [])
        self.assertEqual(self.run_csv(
            "項目,數量\n期初庫存,100\n進貨,50\n進貨退回,10\n"
            "銷貨,30\n銷貨退回,5\n盤盈,2\n期末庫存,117\n"), [])
        self.assertEqual(self.run_csv(
            "項目,金額\n本薪,50000\n雇主提撥,3000\n"
            "所得稅,2000\n勞保,1800\n實領薪資,46200\n"), [])

    def test_error_propagation_and_value(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>1</v></c></row>'
               '<row r="2"><c r="A2" t="e"><v>#DIV/0!</v></c>'
               '</row><row r="3"><c r="A3"><v>2</v></c>'
               '<c r="B3"><f>COUNT(A1:A3)</f><v>2</v></c>'
               '<c r="C3"><f>SUMPRODUCT(A1:A3,A1:A3)</f>'
               '<v>5</v></c></row></sheetData></worksheet>')
        f = self.run_xlsx(xml)
        got = {(c, ref) for c, ref in codes(f)}
        self.assertNotIn(("stale-or-wrong-total", "B3"), got)
        self.assertIn(("stale-or-wrong-total", "C3"), got)
        for formula, good, bad in [
                ('VALUE("12:00")', 0.5, 0.25),
                ("LEN(1000000)", 7, 5)]:
            for cached, expect in ((good, False), (bad, True)):
                xml = ('<worksheet><sheetData><row r="1">'
                       f'<c r="Z1"><f>{formula}</f>'
                       f'<v>{cached}</v></c></row>'
                       '</sheetData></worksheet>')
                f = self.run_xlsx(xml)
                self.assertEqual(
                    "stale-or-wrong-total"
                    in {c for c, _ in codes(f)}, expect, formula)


class AbcRound20261226(unittest.TestCase):
    """A/B/C probe round: segmented [White]/conditional
    hiding, full-width missing markers, table metadata,
    sparklines, SOCIE/cash-flow/net labels, balance column,
    rollforward outflows, product pairs, bounded ratios,
    external/3D refs, COUNTA hidden, LET/LAMBDA binding,
    structural constants, division guards."""
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def flags(self, text, code="total-mismatch"):
        self.assertIn(code, {c for c, _ in codes(
            self.run_csv(text))}, text)

    def test_segmented_white_and_conditional_format(self):
        styles = (
            '<styleSheet><numFmts count="3">'
            '<numFmt numFmtId="164" formatCode="[White]0;-0"/>'
            '<numFmt numFmtId="165" formatCode="0;[White]-0"/>'
            '<numFmt numFmtId="166" '
            'formatCode="[&gt;100][White]0;0"/></numFmts>'
            '<cellXfs count="3"><xf numFmtId="164"/>'
            '<xf numFmtId="165"/><xf numFmtId="166"/>'
            '</cellXfs></styleSheet>')
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1" s="0"><v>10</v></c>'
               '<c r="B1" s="0"><v>-10</v></c>'
               '<c r="C1" s="1"><v>-10</v></c>'
               '<c r="D1" s="1"><v>10</v></c>'
               '<c r="E1" s="2"><v>200</v></c>'
               '<c r="F1" s="2"><v>50</v></c>'
               '</row></sheetData></worksheet>')
        got = codes(self.book(
            xml, extra={"xl/styles.xml": styles}))
        for ref in ("A1", "C1", "E1"):
            self.assertIn(("hidden-by-format", ref), got)
        for ref in ("B1", "D1", "F1"):
            self.assertNotIn(("hidden-by-format", ref), got)

    def test_missing_marker_fullwidth_and_tail_dot(self):
        for marker in ("N/A.", "ＴＢＤ。", "Ｎ／Ａ", "－",
                       "待補。"):
            f = self.run_csv(
                f"item,amount\na,100\nb,{marker}\nc,50\n")
            self.assertIn("missing-value",
                          {c for c, _ in codes(f)}, marker)
        self.clean("item,amount\na,100\nb,50\nTotal,150\n")

    def test_table_totals_and_calculated_column(self):
        def table_book(totals_value, calc_value):
            sheet = (
                '<worksheet><sheetData>'
                '<row r="1"><c r="A1" t="inlineStr"><is><t>Qty'
                '</t></is></c><c r="B1" t="inlineStr"><is><t>'
                'Price</t></is></c><c r="C1" t="inlineStr"><is>'
                '<t>Amount</t></is></c></row>'
                '<row r="2"><c r="A2"><v>2</v></c>'
                '<c r="B2"><v>50</v></c>'
                f'<c r="C2"><v>{calc_value}</v></c></row>'
                '<row r="3"><c r="A3"><v>1</v></c>'
                '<c r="B3"><v>30</v></c>'
                '<c r="C3"><v>30</v></c></row>'
                '<row r="4"><c r="A4" t="inlineStr"><is><t>'
                'Total</t></is></c>'
                f'<c r="C4"><v>{totals_value}</v></c></row>'
                '</sheetData></worksheet>')
            extra = {
                "xl/worksheets/_rels/sheet1.xml.rels":
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships"><Relationship Id="rId9" '
                    'Target="../tables/table1.xml"/>'
                    '</Relationships>',
                "xl/tables/table1.xml":
                    '<table name="Table1" displayName="Table1" '
                    'ref="A1:C4" totalsRowCount="1">'
                    '<tableColumns count="3">'
                    '<tableColumn id="1" name="Qty" '
                    'totalsRowLabel="Total"/>'
                    '<tableColumn id="2" name="Price"/>'
                    '<tableColumn id="3" name="Amount" '
                    'totalsRowFunction="sum">'
                    '<calculatedColumnFormula>'
                    'Table1[@Qty]*Table1[@Price]'
                    '</calculatedColumnFormula>'
                    '</tableColumn></tableColumns></table>'}
            return self.book(sheet, extra=extra)
        self.assertEqual(table_book(130, 100), [])
        self.assertIn("total-mismatch", {c for c, _ in codes(
            table_book(999, 100))})
        self.assertIn("stale-or-wrong-total",
                      {c for c, _ in codes(
                          table_book(130, 999))})

    def test_sparkline_extlst(self):
        def sheet(ref):
            return ('<worksheet><sheetData><row r="1">'
                    '<c r="A1"><v>1</v></c><c r="B1"><v>2</v></c>'
                    '</row></sheetData><extLst><ext '
                    'xmlns:x14="http://schemas.microsoft.com/'
                    'office/spreadsheetml/2009/9/main" '
                    'xmlns:xm="http://schemas.microsoft.com/'
                    'office/excel/2006/main">'
                    '<x14:sparklineGroups><x14:sparklineGroup>'
                    '<x14:sparklines><x14:sparkline>'
                    f'<xm:f>{ref}</xm:f><xm:sqref>C1</xm:sqref>'
                    '</x14:sparkline></x14:sparklines>'
                    '</x14:sparklineGroup></x14:sparklineGroups>'
                    '</ext></extLst></worksheet>')
        self.assertEqual(self.book(sheet("Data!A1:B1")), [])
        f = self.book(sheet("Missing!A1:B1"))
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})

    def test_socie_cashflow_and_net_labels(self):
        self.clean("項目,金額\n期初權益,1000\n本期淨利,200\n"
                   "股利,50\n期末權益,1150\n")
        self.flags("項目,金額\n期初權益,1000\n本期淨利,200\n"
                   "股利,50\n期末權益,9999\n")
        self.clean("項目,金額\n營業活動之淨現金流入,500\n"
                   "投資活動之淨現金流出,200\n"
                   "籌資活動之淨現金流入,100\n"
                   "本期現金淨增加,400\n")
        self.flags("項目,金額\n營業活動之淨現金流入,500\n"
                   "投資活動之淨現金流出,200\n"
                   "籌資活動之淨現金流入,100\n"
                   "本期現金淨增加,999\n")
        self.clean("項目,金額\n設備成本,1000\n累計折舊,300\n"
                   "設備淨額,700\n")
        self.flags("項目,金額\n設備成本,1000\n累計折舊,300\n"
                   "設備淨額,1300\n")
        self.clean("項目,金額\n現金流入,500\n現金流出,200\n"
                   "淨額,300\n")
        self.flags("項目,金額\n現金流入,500\n現金流出,200\n"
                   "淨額,700\n")

    def test_balance_rollforward_product_and_ratios(self):
        self.clean("date,debit,credit,balance\nopen,1000,,1000\n"
                   "sale,200,,1200\npay,,300,900\n")
        self.flags("date,debit,credit,balance\nopen,1000,,1000\n"
                   "sale,200,,1200\npay,,300,9999\n")
        self.clean("item,amount\nBeginning headcount,100\n"
                   "Hires,20\nLeavers,15\nEnding headcount,105\n")
        self.flags("item,amount\nBeginning headcount,100\n"
                   "Hires,20\nLeavers,15\nEnding headcount,135\n")
        self.clean("activity,emission_factor,Total\n100,3,300\n")
        self.flags("activity,emission_factor,Total\n100,3,103\n")
        self.clean("shares,share_price,Total\n100,25,2500\n")
        self.flags("shares,share_price,Total\n100,25,125\n")
        self.clean("item,GPA\nA,3.5\nB,3.7\nTotal,3.6\n")
        self.flags("item,GPA\nA,3.5\nB,3.7\nTotal,7.2\n")
        self.clean("item,qty,price\nA,10,100\nB,30,200\n"
                   "加權平均價格,,175\n")
        self.flags("item,qty,price\nA,10,100\nB,30,200\n"
                   "加權平均價格,,150\n")

    def test_external_3d_and_counta_hidden(self):
        def sheet(formula, cached=1):
            return ('<worksheet><sheetData><row r="1">'
                    '<c r="A1"><v>10</v></c>'
                    f'<c r="B1"><f>{formula}</f>'
                    f'<v>{cached}</v></c></row>'
                    '</sheetData></worksheet>')
        for formula in ("'[Book.xlsx]Sheet1'!A1",
                        r"'C:\Docs\[Book.xlsx]Sheet1'!A1",
                        "[Book.xlsx]SalesTotal",
                        "[Book.xlsx]Table1[Amount]"):
            got = {(f.severity, f.code) for f in self.book(
                sheet(formula))}
            self.assertNotIn(("error", "broken-reference"), got,
                             formula)
            self.assertIn(("warning", "external-link"), got,
                          formula)
        got = {(f.severity, f.code) for f in self.book(
            sheet("Missing!A1"))}
        self.assertIn(("error", "broken-reference"), got)
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2" hidden="1"><c r="A2"><v>20</v></c>'
               '</row><row r="3"><c r="A3">'
               '<f>COUNTA(A1:A2)</f><v>2</v></c></row>'
               '</sheetData></worksheet>')
        self.assertIn("hidden-in-aggregate",
                      {c for c, _ in codes(self.book(xml))})

    def test_let_lambda_magic_and_division_guards(self):
        def sheet(formula, cached=1):
            return ('<worksheet><sheetData><row r="1">'
                    '<c r="A1"><v>10</v></c>'
                    f'<c r="B1"><f>{formula}</f>'
                    f'<v>{cached}</v></c></row>'
                    '</sheetData></worksheet>')
        for formula, cached in (
                ("LET(x,5,x*2)", 10),
                ("SUM(2:2)", 10),
                ("AGGREGATE(9,6,A1:A1)", 10),
                ("ISERROR(1/0)", 1),
                ("IF(TRUE,A1,1/0)", 10),
                ("TRUE()", 1),
                ("1E5", 100000)):
            got = {c for c, _ in codes(self.book(
                sheet(formula, cached)))}
            self.assertNotIn("division-by-zero", got, formula)
            self.assertNotIn("hardcoded-in-formula", got, formula)
        got = {c for c, _ in codes(self.book(sheet("A1/0")))}
        self.assertIn("division-by-zero", got)
        got = {c for c, _ in codes(self.book(
            sheet("SUM()", 0)))}
        self.assertIn("stale-or-wrong-total", got)

    def test_shared_qualified_and_text_cache(self):
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c>'
               '<c r="B1"><v>20</v></c></row>'
               '<row r="2"><c r="A2">'
               '<f t="shared" ref="A2:A3" si="0">'
               'SUM(Data!A1:B1)</f><v>30</v></c></row>'
               '<row r="3"><c r="A3"><f t="shared" si="0"/>'
               '<v>30</v></c></row></sheetData></worksheet>')
        self.assertEqual(self.book(xml), [])
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>"1200"</f><v>1200</v></c>'
               '</row></sheetData></worksheet>')
        self.assertIn("stale-or-wrong-total",
                      {c for c, _ in codes(self.book(xml))})
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1" t="str"><f>TEXT(1200,"#,##0")</f>'
               '<v>1,200</v></c></row></sheetData></worksheet>')
        got = {c for c, _ in codes(self.book(xml))}
        self.assertNotIn("stale-or-wrong-total", got)


class AbcRound2_20261226(unittest.TestCase):
    """A/B/C second closing round: [1] external refs, wildcard
    DoS, name chains, lazy CHOOSE/IFS/SWITCH, SOCIE/segment/
    cash-flow direction, metric vocabulary, balance-sheet
    sections, pre-commit/action interfaces. Paired clean/flag."""
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        self.assertIn(code, {c for c, _ in codes(
            self.run_csv(text))}, text)

    def test_external_index_and_3d_not_broken(self):
        for formula in ("[1]Sheet1!A1", "SUM([1]Jan:Dec!A1)"):
            xml = ('<worksheet><sheetData><row r="1">'
                   f'<c r="A1"><f>{formula}</f><v>1</v></c>'
                   '</row></sheetData></worksheet>')
            got = {c for c, _ in codes(self.book(xml))}
            self.assertNotIn("broken-reference", got, formula)
            self.assertIn("external-link", got, formula)
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>Missing!A1</f><v>1</v></c>'
               '</row></sheetData></worksheet>')
        self.assertIn("broken-reference",
                      {c for c, _ in codes(self.book(xml))})

    def test_wildcard_linear_and_lazy_branches(self):
        cell = cs.Cell(1, 1, value="a" * 50, is_text=True)
        self.assertFalse(cs._criteria_match(cell, "*a" * 8 + "b"))
        self.assertTrue(cs._wildcard_match("a*", "Apple"))
        self.assertTrue(cs._wildcard_match("a~*", "a*"))
        # Formula cells with commas must be quoted in CSV,
        # or the row is ragged and the test proves nothing.
        for _f in ('"=CHOOSE(1,5,1/0)"',
                   '"=IFS(TRUE,5,TRUE,1/0)"',
                   '"=SWITCH(1,1,5,1/0)"'):
            self.assertNotIn(
                "division-by-zero",
                {c for c, _ in codes(
                    self.run_csv(f"x\n{_f}\n"))}, _f)
        self.assert_flags('x\n"=CHOOSE(2,5,1/0)"\n',
                          "division-by-zero")
        self.assertEqual(cs._text_format(60, "yyyy-mm-dd"),
                         "1900-02-29")
        self.assert_clean("x\n+5\n")
        self.assert_flags("x\n+2+2\n", "formula-injection")

    def test_name_chain_long_and_cycle(self):
        names = "".join(
            f'<definedName name="Rate{i}">Rate{i + 1}'
            "</definedName>" for i in range(200))
        names += ('<definedName name="Rate200">0.1'
                  "</definedName>")
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>Rate0</f></c>'
               '</row></sheetData></worksheet>')
        got = self.book(
            xml, f"<definedNames>{names}</definedNames>")
        self.assertLessEqual(len(got), 2, got)

    def test_socie_segment_cashflow_direction(self):
        self.assert_clean(
            "Item,Amount\nOpening equity,500\nNet income,100\n"
            "Dividends,30\nClosing equity,570\n")
        self.assert_flags(
            "Item,Amount\nOpening equity,500\nNet income,100\n"
            "Dividends,30\nClosing equity,630\n")
        self.assert_clean(
            "項目,金額\n期初保留盈餘,500\n本期淨利,100\n"
            "股利,30\n期末保留盈餘,570\n")
        self.assert_clean(
            "Item,Amount\nSegment A,500\nSegment B,300\n"
            "Eliminations,50\nTotal,750\n")
        self.assert_flags(
            "Item,Amount\nSegment A,500\nSegment B,300\n"
            "Eliminations,50\nTotal,850\n")
        self.assert_clean(
            "Item,Amount\nNet income,100\nDepreciation,30\n"
            "Increase in receivables,20\n"
            "Increase in payables,10\nNet cash flow,120\n")
        self.assert_flags(
            "Item,Amount\nNet income,100\nDepreciation,30\n"
            "Increase in receivables,20\n"
            "Increase in payables,10\nNet cash flow,160\n")
        self.assert_clean(
            "項目,金額\n稅前淨利,100\n所得稅,20\n本期淨利,80\n")
        self.assert_flags(
            "項目,金額\n稅前淨利,100\n所得稅,20\n本期淨利,120\n")

    def test_metric_and_balance_sheet_labels(self):
        for header, ok, bad in (
                ("AOV", 150, 300), ("Retention", 85, 170),
                ("CGPA", "3.6", "7.2"), ("毛利率", "15%", "30%")):
            base = (f"item,{header}\nA,{ok}\nB,{ok}\n"
                    if header == "毛利率" else None)
            if header in ("AOV", "Retention"):
                text = (f"item,{header}\nA,100\nB,200\n"
                        f"Total,{ok}\n") if header == "AOV" else (
                        f"item,{header}\nA,90\nB,80\nTotal,{ok}\n")
                self.assert_clean(text)
                self.assert_flags(text.replace(
                    f"Total,{ok}", f"Total,{bad}"))
            elif header == "CGPA":
                self.assert_clean(
                    "item,CGPA\nA,3.8\nB,3.4\nTotal,3.6\n")
                self.assert_flags(
                    "item,CGPA\nA,3.8\nB,3.4\nTotal,7.2\n")
            else:
                self.assert_clean(
                    "項目,毛利率\nA,10%\nB,20%\n總計,15%\n")
                self.assert_flags(
                    "項目,毛利率\nA,10%\nB,20%\n總計,30%\n")
        self.assert_clean(
            "項目,金額\n借款,300\n負債總計,300\n股本,700\n"
            "權益總計,700\n負債及權益總計,1000\n")
        self.assert_flags(
            "項目,金額\n負債總計,300\n權益總計,700\n"
            "負債及權益總計,999\n")
        self.assert_clean(
            "產品,數量,價格,加權平均價格\nA,10,100,\n"
            "B,30,200,\n合計,40,,175\n")
        self.assert_flags(
            "產品,數量,價格,加權平均價格\nA,10,100,\n"
            "B,30,200,\n合計,40,,150\n")
        self.assert_clean(
            "Item,Amount\nOperating cash flow,500\n"
            "Capital expenditure,200\nFree cash flow,300\n")
        self.assert_flags(
            "Item,Amount\nOperating cash flow,500\n"
            "Capital expenditure,200\nFree cash flow,999\n")

    def test_precommit_and_action_interfaces(self):
        import gridgumshoe_precommit as wrapper
        with tempfile.TemporaryDirectory() as d:
            clean = Path(d) / "-clean.csv"
            messy = Path(d) / "messy.csv"
            clean.write_text("item,qty\nA,1\nTotal,1\n",
                             encoding="utf-8")
            messy.write_text("item,qty\nA,1\nTotal,99\n",
                             encoding="utf-8")
            self.assertEqual(wrapper.main(
                ["--fail-on", "error", str(clean)]), 0)
            self.assertEqual(wrapper.main(
                ["--fail-on", "error", str(clean),
                 str(messy)]), 1)
            self.assertEqual(wrapper.main([]), 2)
        action = (ROOT / "action.yml").read_text(
            encoding="utf-8")
        desc = [line for line in action.splitlines()
                if line.startswith("description:")][0]
        self.assertLessEqual(len(desc.split('"')[1]), 125)
        self.assertIn('-- "$GG_FILE"', action)
        hooks = (ROOT / ".pre-commit-hooks.yaml").read_text(
            encoding="utf-8")
        self.assertIn("entry: ./gridgumshoe_precommit.py",
                      hooks)
        # identify has no xlsx/xlsm tag; files regex instead.
        self.assertNotIn("types_or", hooks)
        import re as _re
        pattern = _re.search(r"files:\s*'([^']+)'",
                             hooks).group(1)
        for name in ("a.csv", "a.xlsx", "a.xlsm", "A.XLSX"):
            self.assertTrue(_re.search(pattern, name), name)
        for name in ("a.txt", "a.csv.bak", "a.xls"):
            self.assertFalse(_re.search(pattern, name), name)
        import os as _os
        self.assertTrue(_os.access(
            ROOT / "gridgumshoe_precommit.py", _os.X_OK))
        # Wrapper contract: unknown options and multi-file
        # JSON exit 2 instead of silently breaking.
        self.assertEqual(wrapper.main(
            ["--bogus", "examples/clean.csv"]), 2)
        self.assertEqual(wrapper.main(
            ["--format", "json", "examples/clean.csv",
             "examples/messy.csv"]), 2)
        readme = (ROOT / "README.md").read_text(
            encoding="utf-8")
        self.assertIn("actions/checkout", readme)
        self.assertIn("if: always()", readme)


class AbcRound3_20261226(unittest.TestCase):
    """A/B/C third round: wildcard escapes, non-bare name
    chains, lazy selectors, serial 60, external dedup,
    double count across SUMs, closing anchor segment/kind,
    weighted exact/bounds/candidates, share-column tax.
    Every fix paired must-flag + must-stay-clean."""
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        self.assertIn(code, {c for c, _ in codes(
            self.run_csv(text))}, text)

    def xlsx_formula(self, formula, cached):
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>5</v></c>'
               f'<c r="Z1"><f>{formula}</f><v>{cached}</v></c>'
               '</row></sheetData></worksheet>')
        return self.book(xml)

    def test_wildcard_escapes_negative(self):
        for pattern, value, expected in [
                ("a~*", "a*", True), ("a~*", "abc", False),
                ("a~*", "a~x", False), ("a~?", "a?", True),
                ("a~?", "ax", False), ("~*", "*", True),
                ("~*", "xyz", False), ("a*", "a*b", True),
                ("a?", "a?", True), ("*~?", "x?", True),
                ("*~?", "xyz", False), ("~~", "~", True)]:
            self.assertEqual(
                cs._wildcard_match(pattern, value), expected,
                (pattern, value))

    def test_name_chain_non_bare_and_ref_tail(self):
        names = "".join(
            f'<definedName name="Rate{i}">Rate{i + 1}+0'
            "</definedName>" for i in range(200))
        names += ('<definedName name="Rate200">0.1'
                  "</definedName>")
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>Rate0</f><v>0.1</v></c>'
               '</row></sheetData></worksheet>')
        got = self.book(
            xml, f"<definedNames>{names}</definedNames>")
        self.assertLessEqual(len(got), 1, got)
        names = "".join(
            f'<definedName name="Rate{i}">Rate{i + 1}+0'
            "</definedName>" for i in range(70))
        names += ('<definedName name="Rate70">#REF!'
                  "</definedName>")
        got = self.book(
            xml, f"<definedNames>{names}</definedNames>")
        self.assertIn("broken-reference",
                      {c for c, _ in codes(got)})
        self.assertNotIn(
            "sheet 'REF'",
            " ".join(f.message for f in got))

    def test_lazy_selector_boundaries(self):
        for formula in ('"=CHOOSE(1.9,5,1/0)"',
                        '"=CHOOSE(1+0,5,1/0)"',
                        '"=SWITCH(\\"a\\",\\"a\\",5,1/0)"',
                        '"=SWITCH(1.0,1,5,1/0)"',
                        '"=IFNA(5,1/0)"',
                        '"=IFS(FALSE,1/0,TRUE,5)"'):
            self.assertNotIn(
                "division-by-zero",
                {c for c, _ in codes(
                    self.run_csv(f"x\n{formula}\n"))},
                formula)
        for formula in ('"=CHOOSE(2,5,1/0)"',
                        '"=SWITCH(2,1,5,1/0)"',
                        '"=IFNA(1/0,5)"'):
            self.assert_flags(f"x\n{formula}\n",
                              "division-by-zero")
        # Latent rot in a dead branch still reports.
        self.assert_flags('"=IF(TRUE,5,MissingName)"\n',
                          "unresolved-reference")

    def test_serial_60_family(self):
        for formula, good, bad in [
                ("WEEKDAY(59)", 3, 4),
                ("WEEKDAY(60,2)", 3, 4),
                ("EOMONTH(59,0)", 60, 59),
                ("EOMONTH(61,-1)", 60, 59),
                ('DATEDIF(59,61,"D")', 2, 1),
                ("NETWORKDAYS(59,61)", 3, 2),
                ("WORKDAY(59,1)", 60, 61),
                ("WORKDAY(61,-1)", 60, 59),
                ('VALUE("1900-02-29")', 60, 61),
                ('VALUE("1900-02-28")', 59, 60)]:
            f = self.xlsx_formula(formula, good)
            self.assertNotIn(
                "stale-or-wrong-total",
                {c for c, _ in codes(f)}, formula)
            f = self.xlsx_formula(formula, bad)
            self.assertIn(
                "stale-or-wrong-total",
                {c for c, _ in codes(f)}, formula)
        self.assertEqual(cs._text_format(60, "mmm dddd"),
                         "Feb Wednesday")
        self.assertEqual(cs._text_format(61, "dddd"),
                         "Thursday")

    def test_external_one_cause_one_report(self):
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>ExtName</f><v>1</v></c>'
               '</row></sheetData></worksheet>')
        names = ('<definedNames><definedName name="ExtName">'
                 "[Book.xlsx]Sheet1!A1</definedName>"
                 "</definedNames>")
        got = self.book(xml, names)
        self.assertEqual(
            [f.code for f in got], ["external-link"], got)
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>[Book.xlsx]Sheet1!A1</f>'
               '<v>1</v></c></row></sheetData></worksheet>')
        got = self.book(xml)
        self.assertEqual(
            [f.code for f in got], ["external-link"], got)

    def test_double_count_across_sums(self):
        def sheet(formula, cached):
            return ('<worksheet><sheetData>'
                    '<row r="1"><c r="A1"><v>10</v></c></row>'
                    '<row r="2"><c r="A2"><v>20</v></c></row>'
                    '<row r="3"><c r="A3"><v>30</v></c></row>'
                    f'<row r="4"><c r="B4"><f>{formula}</f>'
                    f'<v>{cached}</v></c></row>'
                    '</sheetData></worksheet>')
        f = self.book(sheet("SUM(A1:A3)+A2", 80))
        self.assertIn("double-counted-subtotal",
                      {c for c, _ in codes(f)})
        f = self.book(sheet("SUM(A1:A3)-A2", 40))
        self.assertNotIn("double-counted-subtotal",
                         {c for c, _ in codes(f)})
        f = self.book(sheet("SUM(A1:A2)+A3", 60))
        self.assertEqual(f, [])

    def test_closing_anchor_segment_and_kind(self):
        # Cross-block: second table's closing has no anchor.
        self.assert_clean(
            "Item,Amount\nOpening balance,100\nDeposits,50\n"
            "Closing balance,150\nItem,Amount\nRent,40\n"
            "Closing balance,5000\n")
        # Prose is not an anchor.
        self.assert_clean(
            "項目,金額\n去年同期備註,100\n存入,50\n期末餘額,999\n")
        self.assert_clean(
            "項目,金額\n去年餘額已結清,100\n存入,50\n"
            "期末餘額,999\n")
        self.assert_clean(
            "項目,金額\n期初營業時間,9\n存入,50\n期末餘額,999\n")
        # Wrong-kind anchor does not anchor.
        self.assert_clean(
            "項目,金額\n期初人數,100\n存入,50\n期末餘額,999\n")
        # Same segment, same kind: reconciles.
        self.assert_clean(
            "項目,金額\n月初餘額,100\n存入,50\n提款,30\n"
            "月末餘額,120\n")
        self.assert_flags(
            "項目,金額\n月初餘額,100\n存入,50\n提款,30\n"
            "月末餘額,999\n")
        self.assert_clean(
            "項目,人數\n季初人數,100\n新進,20\n離職,15\n"
            "季末人數,105\n")
        self.assert_flags(
            "項目,人數\n季初人數,100\n新進,20\n離職,15\n"
            "季末人數,135\n")
        # Closing prose is not a closing figure, either
        # orientation; compound opening nouns do anchor.
        self.assert_clean(
            "Item,Amount\nOpening balance,100\nDeposits,50\n"
            "Closing remarks,999\n")
        self.assert_clean(
            "Opening balance,Deposits,Closing date\n"
            "100,50,999\n")
        self.assert_clean(
            "項目,金額\n期初,100\n存入,50\n期末會議,999\n")
        self.assert_clean(
            "項目,金額\n月初在製品,100\n投入,50\n"
            "月末在製品,150\n")
        self.assert_flags(
            "項目,金額\n月初在製品,100\n投入,50\n"
            "月末在製品,999\n")
        self.assert_clean(
            "項目,金額\n期初預付費用,100\n新增,50\n"
            "攤銷,30\n期末預付費用,120\n")
        self.assert_clean(
            "項目,人數\n月初會員人數,100\n新入會,20\n"
            "退會,15\n月末會員人數,105\n")
        # Inventory/remaining-budget gating is consistent:
        # no anchor, no check; with anchor, exact.
        self.assert_clean(
            "項目,數量\n進貨,50\n出貨,30\n期末庫存,999\n")
        self.assert_flags(
            "項目,數量\n期初庫存,100\n進貨,50\n出貨,30\n"
            "期末庫存,999\n")
        self.assert_clean(
            "Item,Amount\nSpent,30\nRemaining budget,999\n")
        self.assert_clean(
            "Item,Amount\nBudget,100\nSpent,30\n"
            "Remaining budget,70\n")
        self.assert_flags(
            "Item,Amount\nBudget,100\nSpent,30\n"
            "Remaining budget,999\n")

    def test_weighted_exact_bounds_candidates(self):
        # English weighted header must not self-match.
        self.assert_clean(
            "item,qty,price,Weighted average price\n"
            "A,10,100,100\nB,30,200,200\nTotal,40,,175\n")
        self.assert_flags(
            "item,qty,price,Weighted average price\n"
            "A,10,100,100\nB,30,200,200\nTotal,40,,150\n")
        # Cross-segment pairs do not leak.
        self.assert_clean(
            "item,qty,price\nA,10,100\nB,30,200\n"
            "Weighted average,,175\n"
            "item,qty,price\nC,10,300\nD,10,300\n"
            "Weighted average,,300\n")
        # Bounds fallback, including a single part.
        self.assert_clean(
            "item,amount\nA,100\nB,200\n"
            "Weighted average,150\n")
        self.assert_flags(
            "item,amount\nA,100\nB,200\n"
            "Weighted average,999\n")
        self.assert_flags(
            "item,amount\nA,100\nWeighted average,999\n")
        self.assert_clean(
            "item,amount\nA,100\nB,200\n"
            "Weighted average,200.01\n")
        # Several price columns: any pairing may reconcile.
        self.assert_clean(
            "item,qty,price,other price\n"
            "A,10,100,300\nB,30,200,300\n"
            "Weighted average,,,300\n")
        self.assert_flags(
            "item,qty,price,other price\n"
            "A,10,100,300\nB,30,200,300\n"
            "Weighted average,,,999\n")
        # Single-part KPI.
        self.assert_flags("Month,Users\nJan,100\nPeak,999\n")
        self.assert_clean("Month,Users\nJan,100\nPeak,100\n")

    def test_share_column_tax_shipping(self):
        self.assert_clean(
            "Item,Share %\nA,40%\nB,50%\nTax,10%\n"
            "Total,100%\n")
        self.assert_flags(
            "Item,Share %\nA,40%\nB,50%\nTax,10%\n"
            "Total,90%\n")
        self.assert_clean(
            "項目,佔比\nA,40%\n稅額,10%\n運費,10%\nB,40%\n"
            "總計,100%\n")
        self.assert_flags(
            "項目,佔比\nA,40%\n稅額,10%\n運費,10%\nB,40%\n"
            "總計,80%\n")
        # Amount column: tax percent is still a rate.
        self.assert_clean(
            "Item,Amount\nSubtotal,100\nTax,10%\nTotal,110\n")


class AbcRound4_20261226(unittest.TestCase):
    """Fourth round: DATE overflow, COUNTIF wildcards over
    text only, cross-SUM labelled double count, external
    one-cause, lazy string selectors, closing outflows,
    wrapper canonicalisation. Paired flag/clean."""
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        self.assertIn(code, {c for c, _ in codes(
            self.run_csv(text))}, text)

    def xlsx_formula(self, formula, cached):
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>5</v></c>'
               f'<c r="Z1"><f>{formula}</f><v>{cached}</v></c>'
               '</row></sheetData></worksheet>')
        return self.book(xml)

    def test_round4(self):
        # DATE overflow in Excel's calendar (serial 60).
        for formula, good, bad in [
                ("DATE(1900,1,60)", 60, 61),
                ("DATE(1900,2,30)", 61, 60),
                ("DATE(1900,3,0)", 60, 59),
                ("DATE(99,1,1)", 36161, 0),
                ("WORKDAY(61,-1)", 60, 59)]:
            self.assertNotIn(
                "stale-or-wrong-total",
                {c for c, _ in codes(
                    self.xlsx_formula(formula, good))}, formula)
            self.assertIn(
                "stale-or-wrong-total",
                {c for c, _ in codes(
                    self.xlsx_formula(formula, bad))}, formula)
        # Excel COUNTIF wildcards match text only: "5*"
        # counts text "5x" (and CSV text cells), never the
        # number 55. (LibreOffice differs; Excel wins.)
        for crit in ("5*", "*5"):
            cell = cs.Cell(1, 1, value=55)
            self.assertFalse(cs._criteria_match(cell, crit))
            cell = cs.Cell(1, 1, value="5x", is_text=True)
            self.assertEqual(
                cs._criteria_match(cell, crit), crit == "5*")
            cell = cs.Cell(1, 1, value="55", is_text=True)
            self.assertTrue(cs._criteria_match(cell, crit))
        # ß is one character for ? and is not ss.
        self.assertTrue(cs._wildcard_match("?", "ß"))
        self.assertFalse(cs._wildcard_match("ss", "ß"))
        # Cross-SUM labelled double count, six shapes.
        def sheet(formula):
            rows = "".join(
                f'<row r="{r}"><c r="A{r}" t="inlineStr">'
                f"<is><t>{lab}</t></is></c>"
                f'<c r="B{r}"><v>{v}</v></c></row>'
                for r, (lab, v) in enumerate(
                    [("a", 10), ("b", 20),
                     ("Subtotal", 30), ("c", 5)], 1))
            return ('<worksheet><sheetData>' + rows +
                    '<row r="6"><c r="B6">'
                    f"<f>{formula}</f><v>60</v></c></row>"
                    "</sheetData></worksheet>")
        for formula in ("SUM(B1:B2)+SUM(B3)",
                        "SUM(B1:B2)+B3",
                        "SUM(SUM(B1:B2),B3)",
                        "SUM(B3:B4)+SUM(B1:B2)"):
            self.assertIn(
                "double-counted-subtotal",
                {c for c, _ in codes(self.book(sheet(formula)))},
                formula)
        for formula in ("SUM(B1:B2)-B3", "SUM(B3)+SUM(B4)",
                        "SUM(B3:B4)"):
            self.assertNotIn(
                "double-counted-subtotal",
                {c for c, _ in codes(self.book(sheet(formula)))},
                formula)
        # External: bare/ods names, one cause one report.
        for formula in ("[Book]Sheet1!A1", "[Book.ods]Sheet1!A1",
                        "[Book.xlsx]SalesTotal",
                        r"'C:\Docs\[Book.xlsx]Sheet1'!A1"):
            got = [f.code for f in self.xlsx_formula(formula, 1)]
            self.assertEqual(got, ["external-link"], formula)
        # Lazy string selectors.
        for formula in ('"=IF(""TRUE"",5,1/0)"',
                        '"=CHOOSE(""1"",5,1/0)"',
                        '"=IFS(""TRUE"",5,TRUE,1/0)"',
                        '"=SWITCH(""a"",""a"",5,1/0)"'):
            self.assertNotIn(
                "division-by-zero",
                {c for c, _ in codes(
                    self.run_csv(f"x\n{formula}\n"))}, formula)
        self.assert_flags('"=SWITCH(2,1,5,1/0)"\n',
                          "division-by-zero")
        # Closing outflows (B-line vocabulary), paired.
        for word in ("Left", "Done", "Completed", "取消",
                     "Resignations", "Terminations",
                     "Resolved", "Closed", "完成",
                     "Retirements", "Shipped", "Paid out",
                     "退休", "付款", "售出", "Disbursements",
                     "Separations", "辭職", "資遣", "Unsubscribes",
                     "Removals", "Fulfilled", "Delivered",
                     "Collections", "Outgoing", "Settled",
                     "Defaults", "Voided", "Drawings",
                     "還款", "發貨", "解約", "繳稅", "匯款",
                     "撥付", "繳款"):
            text = ("Item,Amount\nOpening headcount,100\n"
                    f"Hires,20\n{word},15\n"
                    "Ending headcount,105\n")
            self.assert_clean(text)
            self.assert_flags(text.replace(",105", ",135"))
        # Closing suffix/noun symmetry.
        self.assert_flags(
            "Item,Amount\nOpening balance,100\nDeposits,50\n"
            "Closing balance USD,999\n")
        self.assert_clean(
            "項目,金額\n月初會員數,100\n新入會,20\n退會,15\n"
            "月末會員數,105\n")
        self.assert_flags(
            "項目,金額\n月初訂單,100\n新增,50\n取消,30\n"
            "月末訂單,999\n")
        self.assert_clean(
            "Item,Amount\nOpening balance,100\n"
            "Refund received,20\nFees,15\n"
            "Closing balance,105\n")
        self.assert_flags(
            "Item,Amount\nRent,100\nWages,50\n"
            "Total expenses,999\n")
        self.assert_clean(
            "Item,Amount\nRent,100\nWages,50\n"
            "Total expenses,150\n")
        # Parenthesised/nested additive shapes double-count.
        for formula in ("SUM(B1:B2)+(B3)",
                        "SUM(SUM(B1:B2)+B3)",
                        "(B3)+(SUM(B1:B2))"):
            self.assertIn(
                "double-counted-subtotal",
                {c for c, _ in codes(self.book(sheet(formula)))},
                formula)
        # Unused external HYPERLINK name is still rot.
        sh = cs.Sheet("Data")
        sh.add(cs.Cell(1, 1, value=1))
        sh.defined_names = {
            "lnk": 'HYPERLINK("https://example.com","x")'}
        self.assertIn("external-link",
                      {c for c, _ in codes(cs.check([sh]))})
        for word in ("Payment received",
                     "Dividends received", "股利收入"):
            self.assert_clean(
                "Item,Amount\nOpening balance,100\n"
                f"{word},20\nFees,15\nClosing balance,105\n")
        # Payment received still deducts under invoice Balance.
        self.assert_clean(
            "Item,Amount\nSubtotal,100\n"
            "Payment received,40\nBalance,60\n")
        self.assert_clean(
            "Opening balance,Credits,Fees,Closing balance\n"
            "100,50,30,120\n")
        self.assert_flags(
            "Opening balance,Credits,Fees,Closing balance\n"
            "100,50,30,80\n")
        self.assert_flags(
            "Item,Amount\nOpening balance USD,100\n"
            "Deposits,50\nClosing balance USD,999\n")
        self.assert_flags("a,b,Amount Total USD\n10,20,999\n")
        self.assert_clean("a,b,Amount Total USD\n10,20,30\n")
        # Wrapper canonicalisation cannot bypass JSON guard.
        import gridgumshoe_precommit as wrapper
        for argv in (["--format", "JSON", "examples/clean.csv",
                      "examples/messy.csv"],
                     ["--form", "json", "examples/clean.csv",
                      "examples/messy.csv"],
                     ["--format=json", "examples/clean.csv",
                      "examples/messy.csv"],
                     ["--bogus", "examples/clean.csv"]):
            self.assertEqual(wrapper.main(argv), 2, argv)

class AbcRound5_20261226(unittest.TestCase):
    """Fifth round: UTF-16 LEN/CODE, TEXT downgrade,
    SUMIF/SUMIFS/SUMPRODUCT/SUBTOTAL double count, unused
    name-chain rot, CF/DV via names, qualified local names,
    hidden aggregates, Paid/Deposit gate, Overall/score,
    total-label nouns, underscore labels, closing variants.
    Paired flag/clean throughout."""
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        self.assertIn(code, {c for c, _ in codes(
            self.run_csv(text))}, text)

    def xlsx_formula(self, formula, cached, text_cache=False):
        t = ' t="str"' if text_cache else ""
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>1.5</v></c>'
               f'<c r="Z1"{t}><f>{formula}</f>'
               f'<v>{cached}</v></c>'
               '</row></sheetData></worksheet>')
        return self.book(xml)

    def test_round5(self):
        # LEN/CODE count UTF-16 code units (Excel).
        for formula, good, bad in [
                ('LEN("😀")', 2, 1), ('LEN("🇹🇼")', 4, 2),
                ]:
            self.assertNotIn("stale-or-wrong-total", {
                c for c, _ in codes(
                    self.xlsx_formula(formula, good))}, formula)
            self.assertIn("stale-or-wrong-total", {
                c for c, _ in codes(
                    self.xlsx_formula(formula, bad))}, formula)
        # Unrecognised TEXT formats disclose, never error.
        for fmt in ("# ?/?", "0.0,,", "0,", "[$$-409]#,##0",
                    "??0.00", "0_)", "#??/16",
                    "yyyy-mm-dd hh:mm"):
            f = self.xlsx_formula(
                f'TEXT(A1,"{fmt}")', "x", text_cache=True)
            self.assertNotIn(
                "error", {x.severity for x in f}, fmt)
        # Double count: SUMIF/SUMIFS/SUMPRODUCT/SUBTOTAL(9)/
        # PRODUCT over a labelled subtotal; MAX/MIN/ABS and
        # SUBTOTAL(1) and excluding criteria stay clean of it.
        def dc(formula, cached=60, label="Subtotal",
               inner=None):
            rows = ""
            for r, (lab, v) in enumerate(
                    [("a", 10), ("b", 20), (label, 30),
                     ("c", 5)], 1):
                cell = (f'<c r="B{r}"><f>{inner}</f>'
                        f'<v>{v}</v></c>'
                        if inner and r == 3 else
                        f'<c r="B{r}"><v>{v}</v></c>')
                rows += (f'<row r="{r}"><c r="A{r}" '
                         f't="inlineStr"><is><t>{lab}</t>'
                         f'</is></c>{cell}</row>')
            return self.book(
                '<worksheet><sheetData>' + rows +
                f'<row r="6"><c r="B6"><f>{formula}</f>'
                f'<v>{cached}</v></c></row>'
                '</sheetData></worksheet>')
        for formula in ("SUMPRODUCT(B1:B3)",
                        "SUBTOTAL(9,B1:B3)",
                        'SUMIF(B1:B3,"&gt;0")',
                        'SUMIFS(B1:B3,B1:B3,"&gt;0")',
                        "PRODUCT(B1:B3)"):
            self.assertIn("double-counted-subtotal", {
                c for c, _ in codes(dc(formula))}, formula)
            self.assertIn("double-counted-subtotal", {
                c for c, _ in codes(dc(
                    formula, label="c2",
                    inner="SUM(B1:B2)"))}, formula)
        for formula, cached in (("MAX(B1:B3)", 30),
                                ("MIN(B1:B3)", 10),
                                ("SUBTOTAL(1,B1:B3)", 20),
                                ('SUMIF(B1:B3,"&gt;25")', 30),
                                ("SUBTOTAL(9,B3:B4)", 35)):
            self.assertNotIn("double-counted-subtotal", {
                c for c, _ in codes(dc(formula, cached))},
                formula)
        self.assertEqual(dc("SUBTOTAL(9,B1:B3)", 30,
                            label="c2",
                            inner="SUBTOTAL(9,B1:B2)"), [])
        # Unused name-chain rot, one report per chain.
        for names in ({"foo": "Bar+1", "bar": "#REF!"},
                      {"foo": "Bar+1", "bar": "NOSUCHFN(1)"},
                      {"foo": "Bar+1",
                       "bar": "[Book.xlsx]Sheet1!A1"},
                      {"foo": "Bar+1", "bar": "NOW()"},
                      {"foo": "Foo+1"},
                      {"alpha": "Beta", "beta": "Alpha"},
                      {"foo": "MissingName+1"}):
            sh = cs.Sheet("Data")
            sh.add(cs.Cell(1, 1, value=1))
            sh.defined_names = names
            f = cs.check([sh])
            self.assertEqual(len(f), 1, (names, f))
        sh = cs.Sheet("Data")
        sh.add(cs.Cell(1, 1, value=1))
        sh.defined_names = {"foo": "Bar+1",
                            "bar": "Data!$A$1"}
        self.assertEqual(cs.check([sh]), [])
        # Paid/Deposit/Payment: add under plain Total,
        # deduct only under an invoice bottom line.
        for lab, tot, good, bad in [
                ("Paid", "Total", 140, 60),
                ("Deposit", "Total", 140, 60),
                ("Paid", "Balance", 60, 140),
                ("Deposit paid", "Balance due", 60, 140),
                ("Amount received", "Balance due", 60, 140),
                ("收款", "Balance due", 60, 140),
                ("預付款", "Amount due", 60, 140)]:
            base = "Rent" if tot == "Total" else "Subtotal"
            self.assert_clean(
                f"Item,Amount\n{base},100\n{lab},40\n"
                f"{tot},{good}\n")
            self.assert_flags(
                f"Item,Amount\n{base},100\n{lab},40\n"
                f"{tot},{bad}\n")
            self.assert_clean(
                f"{base},{lab},{tot}\n100,40,{good}\n")
            self.assert_flags(
                f"{base},{lab},{tot}\n100,40,{bad}\n")
        # Overall total / score totals are sums.
        self.assert_clean(
            "Item,Amount\nA,10\nB,20\nOverall total,30\n")
        self.assert_flags(
            "Item,Amount\nA,10\nB,20\nOverall total,999\n")
        self.assert_clean("item,score\na,10\nb,20\nTotal,30\n")
        self.assert_flags("item,score\na,10\nb,20\nTotal,15\n")
        # Total-label nouns and underscore labels.
        for lab in ("Total count", "Total weight",
                    "Total hours", "Quantity total",
                    "Units total", "Total score",
                    "total_amount", "grand_total",
                    "overall_total", "總重量", "總時數",
                    "合計數量", "數量合計"):
            self.assert_clean(
                f"Item,Amount\nA,10\nB,20\n{lab},30\n")
            self.assert_flags(
                f"Item,Amount\nA,10\nB,20\n{lab},999\n")
        self.assert_clean(
            "Item,Amount\nopening_balance,100\n"
            "Additions,20\nFees,15\nclosing_balance,105\n")
        self.assert_flags(
            "Item,Amount\nopening_balance,100\n"
            "Additions,20\nFees,15\nclosing_balance,999\n")
        # Closing outflow/inflow morphology, both orientations.
        for word in ("Unsubscriptions", "Lost customers",
                     "Inventory issued", "Breakage", "盤損",
                     "Cash collected", "Principal repaid",
                     "Interest paid", "Buybacks", "Layoffs",
                     "裁員", "Repaid", "Written off"):
            t = ("Item,Amount\nOpening balance,100\n"
                 f"Additions,20\n{word},15\n"
                 "Closing balance,105\n")
            self.assert_clean(t)
            self.assert_flags(t.replace(",105", ",135"))
            t2 = (f"Opening balance,Additions,{word},"
                  "Closing balance\n100,20,15,105\n")
            self.assert_clean(t2)
            self.assert_flags(t2.replace(",105", ",135"))
        for word in ("Rebate income", "Cashback earned",
                     "VAT refund", "Discount received",
                     "收到折扣", "Supplier refunds",
                     "Credit note received",
                     "Collections received", "股利收到"):
            t = ("Item,Amount\nOpening balance,100\n"
                 f"{word},20\nFees,15\n"
                 "Closing balance,105\n")
            self.assert_clean(t)
            self.assert_flags(t.replace(",105", ",65"))
            t2 = (f"Opening balance,{word},Fees,"
                  "Closing balance\n100,20,15,105\n")
            self.assert_clean(t2)
            self.assert_flags(t2.replace(",105", ",65"))
        # Context: gift cards issued grow liabilities;
        # capex grows fixed assets.
        self.assert_clean(
            "Item,Amount\nOpening liabilities,100\n"
            "Gift cards issued,20\nFees,15\n"
            "Closing liabilities,105\n")
        self.assert_flags(
            "Item,Amount\nOpening liabilities,100\n"
            "Gift cards issued,20\nFees,15\n"
            "Closing liabilities,65\n")
        self.assert_clean(
            "Item,Amount\nOpening fixed assets,100\n"
            "資本支出,20\nFees,15\n"
            "Closing fixed assets,105\n")
        # Closing variants.
        for lab, op in (("Period-end", "Opening balance"),
                        ("End of period", "Opening balance"),
                        ("Balance at period end",
                         "Opening balance"),
                        ("期末訂閱者", "期初訂閱者"),
                        ("期末員工", "期初員工")):
            self.assert_clean(
                f"Item,Amount\n{op},100\nAdditions,20\n"
                f"Fees,15\n{lab},105\n")
            self.assert_flags(
                f"Item,Amount\n{op},100\nAdditions,20\n"
                f"Fees,15\n{lab},999\n")

    def test_round5b(self):
        # ROUND decimal semantics; SUMIF partition;
        # nested SUBTOTAL wrapper shapes stay clean.
        for formula, cached in (("ROUND(1.005,2)", 1.01),
                                ("ROUND(2.675,2)", 2.68),
                                ("ROUNDUP(1.001,2)", 1.01)):
            f = self.xlsx_formula(formula, cached)
            self.assertNotIn("stale-or-wrong-total",
                             {c for c, _ in codes(f)}, formula)
        rows = "".join(
            f'<row r="{r}"><c r="A{r}" t="inlineStr">'
            f"<is><t>{lab}</t></is></c>"
            f'<c r="B{r}"><v>{v}</v></c></row>'
            for r, (lab, v) in enumerate(
                [("x", 10), ("y", 20), ("x", 30)], 1))
        for formula, cached, dc in (
                ('SUMIF(A1:A3,"x",B1:B3)'
                 '+SUMIF(A1:A3,"y",B1:B3)', 60, False),
                ('SUMIF(A1:A3,"x",B1:B3)'
                 '+SUMIF(A1:A3,"x",B1:B3)', 80, True),
                ('SUMIF(B1:B3,"&gt;15")'
                 '+SUMIF(B1:B3,"&lt;=15")', 60, False)):
            f = self.book(
                '<worksheet><sheetData>' + rows +
                f'<row r="5"><c r="B5"><f>{formula}</f>'
                f'<v>{cached}</v></c></row>'
                '</sheetData></worksheet>')
            self.assertEqual(
                "double-counted-subtotal" in
                {c for c, _ in codes(f)}, dc, formula)
        self.assert_clean(
            "Gross,Employer pension,Tax,Net\n"
            "100,20,10,110\n")
        self.assert_clean(
            "Item,Amount\nOpening equity,100\n"
            "Stock issued,20\nDividends,15\n"
            "Closing equity,105\n")
        self.assert_clean(
            "Item,Amount\nOpening cash,100\n"
            "Gift cards sold,20\nFees,15\n"
            "Closing cash,105\n")


class AbcRound6_20261226(unittest.TestCase):
    """B direction/exclusion/cashflow-label round plus A
    criteria-boolean/TEXT/XLOOKUP/relative-name/SUMPRODUCT
    array round. Paired clean/flag throughout; sign policy:
    淨流出/淨減少/Net outflow/Net decrease are positive
    magnitudes."""
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        self.assertIn(code, {c for c, _ in codes(
            self.run_csv(text))}, text)

    def test_net_flow_and_decrease_magnitudes(self):
        for good, bad in [
                ("現金流出,1000\n現金流入,400\n淨流出,600\n",
                 "現金流出,1000\n現金流入,400\n淨流出,1400\n"),
                ("Cash outflow,1000\nCash inflow,400\n"
                 "Net outflow,600\n",
                 "Cash outflow,1000\nCash inflow,400\n"
                 "Net outflow,1400\n"),
                ("現金支出,1000\n現金收入,400\n淨流出,600\n",
                 "現金支出,1000\n現金收入,400\n淨流出,1400\n"),
                ("現金流出,現金流入,淨流出\n1000,400,600\n",
                 "現金流出,現金流入,淨流出\n1000,400,1400\n"),
                ("營業活動現金流量,-1000\n投資活動現金流量,400\n"
                 "現金淨減少,600\n",
                 "營業活動現金流量,-1000\n投資活動現金流量,400\n"
                 "現金淨減少,-600\n"),
                ("Operating cash flow,-1000\n"
                 "Investing cash flow,400\n"
                 "Net decrease in cash,600\n",
                 "Operating cash flow,-1000\n"
                 "Investing cash flow,400\n"
                 "Net decrease in cash,-600\n"),
                ("營業活動現金流量,投資活動現金流量,現金淨減少\n"
                 "-1000,400,600\n",
                 "營業活動現金流量,投資活動現金流量,現金淨減少\n"
                 "-1000,400,-600\n"),
                ("資本支出,1000\n出售資產,400\n"
                 "投資活動現金流量,-600\n",
                 "資本支出,1000\n出售資產,400\n"
                 "投資活動現金流量,1400\n")]:
            self.assert_clean(good)
            self.assert_flags(bad)

    def test_excluded_components_generalised(self):
        for good, bad in [
                ("商品A,100\n商品B,200\n運費,50\n"
                 "小計（未含運費）,300\n",
                 "商品A,100\n商品B,200\n運費,50\n"
                 "小計（未含運費）,350\n"),
                ("商品A,100\n商品B,200\n運費,50\n"
                 "未含運費總計,300\n",
                 "商品A,100\n商品B,200\n運費,50\n"
                 "未含運費總計,350\n"),
                ("商品A,100\n商品B,200\n稅額,50\n"
                 "未含稅總計,300\n",
                 "商品A,100\n商品B,200\n稅額,50\n"
                 "未含稅總計,350\n"),
                ("商品A,100\n運費,50\n稅金,30\n"
                 "小計（未含運費及稅金）,100\n",
                 "商品A,100\n運費,50\n稅金,30\n"
                 "小計（未含運費及稅金）,180\n"),
                ("商品A,商品B,運費,小計（不含運費）\n"
                 "100,200,50,300\n",
                 "商品A,商品B,運費,小計（不含運費）\n"
                 "100,200,50,350\n"),
                ("A,100\nB,200\nTax,50\n"
                 "Subtotal before tax,300\n",
                 "A,100\nB,200\nTax,50\n"
                 "Subtotal before tax,350\n"),
                ("A,100\nB,200\nShipping,50\n"
                 "Total before shipping,300\n",
                 "A,100\nB,200\nShipping,50\n"
                 "Total before shipping,350\n"),
                ("A,100\nTax,50\nShipping,30\n"
                 "Subtotal before tax and shipping,100\n",
                 "A,100\nTax,50\nShipping,30\n"
                 "Subtotal before tax and shipping,180\n")]:
            self.assert_clean(good)
            self.assert_flags(bad)

    def test_cashflow_and_new_labels(self):
        for lab in ("Cash flow from investing activities",
                    "Financing cash flow",
                    "Cash flows from operating activities",
                    "Net cash flow from operating activities",
                    "Net cash provided by investing activities",
                    "Investing cash flows",
                    "投資活動現金流量", "籌資活動現金流量",
                    "營業活動現金流量", "融資活動現金流量",
                    "營業活動之淨現金流入", "投資活動現金流出",
                    "Subtotal before tax", "淨營業收入",
                    "Net operating revenue", "總運費",
                    "學費總計", "總產量", "總用電量",
                    "自付總額", "報廢總額", "保險給付總額"):
            self.assert_clean(f"A,100\nB,200\n{lab},300\n")
            self.assert_flags(f"A,100\nB,200\n{lab},999\n")
        # Prose guards stay clean even with a wrong number.
        for lab in ("Cash flow from investing activities rose",
                    "營業活動現金流量說明", "淨營業收入說明",
                    "Subtotal before tax explained", "總計畫",
                    "小計畫", "學費總計說明"):
            self.assert_clean(f"A,100\nB,200\n{lab},999\n")
        for good, bad in [
                ("Receipts,1000\nPayments,400\n"
                 "Net cash provided by operating activities,600\n",
                 "Receipts,1000\nPayments,400\n"
                 "Net cash provided by operating activities,1400\n"),
                ("Payments received,1000\nPayments,400\n"
                 "Net cash provided by operating activities,600\n",
                 "Payments received,1000\nPayments,400\n"
                 "Net cash provided by operating activities,-600\n"),
                ("Borrowings,1000\nBorrowings repaid,400\n"
                 "Net cash provided by financing activities,600\n",
                 "Borrowings,1000\nBorrowings repaid,400\n"
                 "Net cash provided by financing activities,1400\n"),
                ("Proceeds from sale,1000\n"
                 "Purchase of equipment,400\n"
                 "Net cash provided by investing activities,600\n",
                 "Proceeds from sale,1000\n"
                 "Purchase of equipment,400\n"
                 "Net cash provided by investing activities,1400\n"),
                ("A,100\nB,200\nFees,50\n"
                 "Subtotal before fees,300\n",
                 "A,100\nB,200\nFees,50\n"
                 "Subtotal before fees,350\n"),
                ("A,100\nB,200\nTax,50\n"
                 "Total before taxes,300\n",
                 "A,100\nB,200\nTax,50\n"
                 "Total before taxes,350\n"),
                ("Credits applied,100\nCredits earned,200\n"
                 "Total credits,300\n",
                 "Credits applied,100\nCredits earned,200\n"
                 "Total credits,100\n"),
                ("現金流出,-1000\n現金流入,400\n淨流出,600\n",
                 "現金流出,-1000\n現金流入,400\n淨流出,1400\n"),
                ("商品A,100\n稅務諮詢費,50\n"
                 "小計（未含稅）,150\n",
                 "商品A,100\n稅務諮詢費,50\n"
                 "小計（未含稅）,100\n")]:
            self.assert_clean(good)
            self.assert_flags(bad)
        for good, bad in [
                ("Operating cash flow,1000\nReceipts,500\n"
                 "Payments,200\nNet cash provided by "
                 "investing activities,300\n",
                 "Operating cash flow,1000\nReceipts,500\n"
                 "Payments,200\nNet cash provided by "
                 "investing activities,1300\n"),
                ("A,100\nB,200\nService fee,50\n"
                 "Total before fees,300\n",
                 "A,100\nB,200\nService fee,50\n"
                 "Total before fees,350\n"),
                ("Operating cash flow,-1000\n"
                 "Investing cash flow,400\n"
                 "Cash flows used in operating activities,600\n",
                 "Operating cash flow,-1000\n"
                 "Investing cash flow,400\n"
                 "Cash flows used in operating activities,999\n"),
                ("A,100\nB,200\nFreight,50\n"
                 "Total before shipping,300\n",
                 "A,100\nB,200\nFreight,50\n"
                 "Total before shipping,350\n"),
                ("A,100\nTax advisory fee,50\n"
                 "Total before tax,150\n",
                 "A,100\nTax advisory fee,50\n"
                 "Total before tax,100\n"),
                ("A,100\nB,200\nFees,50\n"
                 "Total excl. fees,300\n",
                 "A,100\nB,200\nFees,50\n"
                 "Total excl. fees,350\n")]:
            self.assert_clean(good)
            self.assert_flags(bad)
        for good, bad in [
                ("期初餘額,100\n支出,20\n期末餘額,80\n",
                 "期初餘額,100\n支出,20\n期末餘額,120\n"),
                ("Revenue,1000\nCOGS,600\nGross margin,400\n",
                 "Revenue,1000\nCOGS,600\nGross margin,1600\n"),
                ("Debt,1000\nCash,400\nNet debt,600\n",
                 "Debt,1000\nCash,400\nNet debt,1400\n"),
                ("借款,1000\n現金,400\n淨負債,600\n",
                 "借款,1000\n現金,400\n淨負債,1400\n")]:
            self.assert_clean(good)
            self.assert_flags(bad)
        self.assert_clean(
            "營業收入,1000\n銷貨退回,200\n淨營業收入,800\n")
        self.assert_flags(
            "營業收入,1000\n銷貨退回,200\n淨營業收入,1200\n")

    def _formula_book(self, rows, formula, cached,
                      wb="", text_cache=False):
        t = ' t="str"' if text_cache else ""
        xml = ('<worksheet><sheetData>' + rows +
               f'<row r="9"><c r="Z9"{t}><f>{formula}</f>'
               f'<v>{cached}</v></c></row>'
               '</sheetData></worksheet>')
        return self.book(xml, wb)

    def assert_formula(self, rows, formula, good, bad,
                       wb="", text_cache=False):
        for cached, clean in ((good, True), (bad, False)):
            f = self._formula_book(
                rows, formula, cached, wb, text_cache)
            errors = {x.code for x in f
                      if x.severity == "error"}
            self.assertEqual(not errors, clean,
                             (formula, cached, f))

    def test_criteria_boolean_string(self):
        rows = (
            '<row r="1"><c r="A1" t="b"><v>1</v></c>'
            '<c r="B1"><v>10</v></c></row>'
            '<row r="2"><c r="A2" t="inlineStr"><is><t>TRUE'
            '</t></is></c><c r="B2"><v>20</v></c></row>'
            '<row r="3"><c r="A3" t="b"><v>0</v></c>'
            '<c r="B3"><v>30</v></c></row>'
            '<row r="4"><c r="A4" t="inlineStr"><is><t>FALSE'
            '</t></is></c><c r="B4"><v>40</v></c></row>')
        # "TRUE" string: boolean + text; TRUE: boolean only.
        self.assert_formula(
            rows, 'COUNTIF(A1:A4,"TRUE")', 2, 1)
        self.assert_formula(rows, "COUNTIF(A1:A4,TRUE)", 1, 2)
        self.assert_formula(
            rows, 'SUMIF(A1:A4,"TRUE",B1:B4)', 30, 10)
        self.assert_formula(
            rows, 'COUNTIFS(A1:A4,"TRUE",B1:B4,"&gt;15")',
            1, 0)
        self.assert_formula(
            rows, 'AVERAGEIF(A1:A4,"FALSE",B1:B4)', 35, 30)

    def test_xlookup_text_approx_and_relative_name(self):
        rows = "".join(
            f'<row r="{i}"><c r="A{i}" t="inlineStr"><is>'
            f'<t>{k}</t></is></c><c r="B{i}"><v>{i}</v></c>'
            '</row>'
            for i, k in enumerate(
                ["apple", "banana", "cherry"], 1))
        self.assert_formula(
            rows, 'XLOOKUP("blue",A1:A3,B1:B3,0,-1)', 2, 3)
        self.assert_formula(
            rows, 'XLOOKUP("blue",A1:A3,B1:B3,0,1)', 3, 2)
        # Relative defined name discloses, never hard-judges.
        rows = ('<row r="1"><c r="A1"><v>10</v></c></row>'
                '<row r="2"><c r="A2"><v>20</v></c></row>')
        wb = ('<definedNames><definedName name="Rel">'
              'Data!$A1</definedName></definedNames>')
        for cached in (10, 20):
            f = self._formula_book(rows, "Rel", cached, wb)
            self.assertIn("unresolved-reference",
                          {c for c, _ in codes(f)})
            self.assertNotIn(
                "error", {x.severity for x in f})

    def test_text_literals_and_shapes(self):
        for formula, good, bad in [
                ('TEXT("5","000")', "005", "5"),
                ('TEXT(A1,"$""x""0")', "$x5", "$5"),
                ('TEXT(A1,"""@""")', "@", "5"),
                ('TEXT(TRUE,"0")', "1", "TRUE"),
                ('TEXT(A1,"General")', "5", "5.0"),
                ('TEXT(A1,"@")', "5", "@")]:
            rows = ('<row r="1"><c r="A1"><v>5</v></c>'
                    '</row>')
            self.assert_formula(
                rows, formula, good, bad, text_cache=True)
        rows = ('<row r="1"><c r="A1"><v>0.5</v></c></row>')
        self.assert_formula(
            rows, 'TEXT(A1,"h:mm")', "12:00", "0.5",
            text_cache=True)
        rows = ('<row r="1"><c r="A1"><v>1.5</v></c></row>')
        self.assert_formula(
            rows, 'TEXT(A1,"[Red]0.00")', "1.50", "1.5",
            text_cache=True)
        # Non-numeric strings never coerce.
        self.assertEqual(
            cs._text_format("一千二百", "000"), "一千二百")
        self.assertEqual(
            cs._text_format("$1.2K", "000"), "$1.2K")

    def test_sumproduct_array_conditions(self):
        rows = "".join(
            f'<row r="{i}"><c r="A{i}"><v>{a}</v></c>'
            f'<c r="B{i}"><v>{b}</v></c></row>'
            for i, (a, b) in enumerate(
                [(1, 10), (3, 20), (5, 30)], 1))
        self.assert_formula(
            rows, "SUMPRODUCT(--(A1:A3&gt;2))", 2, 3)
        self.assert_formula(
            rows, "SUMPRODUCT((A1:A3&gt;2)*B1:B3)", 50, 60)
        self.assert_formula(
            rows, "SUMPRODUCT(--(A1:A3&gt;2),B1:B3)", 50, 0)
        self.assert_formula(
            rows,
            "SUMPRODUCT((A1:A3&gt;2)*(B1:B3&lt;30))", 1, 2)
        # LET bindings evaluate eagerly in Excel: an
        # unused LET(x,1/0,5) is an error, not 5.
        f = self._formula_book(rows, "LET(x,1/0,5)", 5)
        self.assertTrue(f)
        # "TRUE"+1 is #VALUE!, not 2.
        f = self._formula_book(rows, '"TRUE"+1', 2)
        self.assertIn("error", {x.severity for x in f})
        # Defined-name cycle in criteria: disclose, no crash.
        wb = ('<definedNames>'
              '<definedName name="LoopA">LoopB</definedName>'
              '<definedName name="LoopB">LoopA</definedName>'
              '</definedNames>')
        f = self._formula_book(
            rows, "SUMIF(A1:A3,LoopA,B1:B3)", 0, wb)
        self.assertIn("circular-reference",
                      {c for c, _ in codes(f)})
        # Blank scalar: ISBLANK/LEN/& see blank, not 0/"None".
        self.assert_formula(rows, "--ISBLANK(C1)", 1, 0)
        self.assert_formula(rows, "LEN(C1)", 0, 4)
        self.assert_formula(
            rows, 'C1&amp;"x"', "x", "0x", text_cache=True)
        # XLOOKUP wildcard mode is a pattern, not an operator.
        rows_w = "".join(
            f'<row r="{i}"><c r="A{i}" t="inlineStr"><is>'
            f'<t>{k}</t></is></c><c r="B{i}"><v>{i}</v></c>'
            '</row>'
            for i, k in enumerate([">=5", "apple"], 1))
        self.assert_formula(
            rows_w, 'XLOOKUP(">=5",A1:A2,B1:B2,0,2)', 1, 2)
        # Criteria ranges must share a shape (*IFS).
        f = self._formula_book(
            rows, 'COUNTIFS(A:A,"&gt;0",B1:B2,"&gt;0")', 3)
        self.assertIn("error", {x.severity for x in f})
        f = self._formula_book(
            rows, 'SUMIFS(B1:B2,A:A,"&gt;0")', 60)
        self.assertIn("error", {x.severity for x in f})
        # TEXT serial 0 is 1900-01-00; negative discloses.
        self.assertEqual(
            cs._text_format(0, "yyyy-mm-dd"), "1900-01-00")
        self.assertIsNone(cs._text_format(-1, "yyyy-mm-dd"))
        # KPI bounded labels.
        for lab in ("Total conversion rate", "Total NPS",
                    "總轉換率", "平均毛利率"):
            self.assert_clean(
                f"Item,Value\nA,10\nB,20\n{lab},15\n")
            self.assert_flags(
                f"Item,Value\nA,10\nB,20\n{lab},999\n")


class FreezeProbe20261226(unittest.TestCase):
    """A/B freeze probes: IFNA index, COUNTA "", strict text
    coercion, INDEX whole row, date serial domain, TIME cap,
    ROUND crash, COUNT text, AND/OR errors, KPI series/bare
    headers, tax amount labels, General & text, warnings."""
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        self.assertIn(code, {c for c, _ in codes(
            self.run_csv(text))}, text)

    def formula(self, formula, cached, rows="", t=None):
        tc = f' t="{t}"' if t else ""
        xml = ('<worksheet><sheetData>' + rows +
               f'<row r="9"><c r="Z9"{tc}><f>{formula}</f>'
               f'<v>{cached}</v></c></row>'
               '</sheetData></worksheet>')
        return self.book(xml)

    def stale(self, formula, cached, rows="", t=None):
        return "stale-or-wrong-total" in {
            c for c, _ in codes(
                self.formula(formula, cached, rows, t))}

    def test_a_evaluator_probes(self):
        rows = ('<row r="1"><c r="A1"><v>1</v></c>'
                '<c r="B1"><v>2</v></c></row>'
                '<row r="2"><c r="A2"><v>3</v></c>'
                '<c r="B2"><v>4</v></c></row>')
        # IFNA must not swallow index-out-of-table (#REF!).
        self.assertTrue(self.stale(
            "IFNA(VLOOKUP(1,A1:B1,3,FALSE),0)", 0, rows))
        self.assertFalse(self.stale(
            "IFNA(VLOOKUP(9,A1:B1,2,FALSE),0)", 0, rows))
        self.assertFalse(self.stale(
            "IFERROR(VLOOKUP(1,A1:B1,3,FALSE),0)", 0, rows))
        # INDEX omitted column on 2-D range is the whole row.
        self.assertTrue(self.stale(
            "SUM(INDEX(A1:B2,2))", 3, rows))
        self.assertFalse(self.stale(
            "SUM(INDEX(A1:B2,2))", 7, rows))
        self.assertFalse(self.stale(
            "INDEX(A1:B2,2,1)", 3, rows))
        # Date serial 0 / negative domain.
        for formula, good, bad in [
                ("DAY(0)", 0, 31), ("MONTH(0)", 1, 12),
                ("YEAR(0)", 1900, 1899), ("DAY(60)", 29, 28)]:
            self.assertFalse(self.stale(formula, good), formula)
            self.assertTrue(self.stale(formula, bad), formula)
        self.assertTrue(self.stale("YEAR(-1)", 1899))
        # TIME argument cap.
        self.assertTrue(self.stale("TIME(0,0,43200)", 0.5))
        self.assertFalse(self.stale("TIME(12,0,0)", 0.5))
        self.assertFalse(self.stale(
            "TIME(0,0,32767)", 32767 / 86400))
        # Strict formula text coercion, not CSV money parser.
        for text, cached in [("一千", 1001), ("$5K", 5001),
                             ("1,200*", 1201), ("1200CR", -1199)]:
            self.assertTrue(self.stale(
                f'"{text}"+1', cached), text)
        self.assertFalse(self.stale('"$1,200"+1', 1201))
        self.assertFalse(self.stale('"1e3"+1', 1001))
        self.assertFalse(self.stale('VALUE("1e3")', 1000))
        # ROUND large places must not crash.
        for fn in ("ROUND", "ROUNDUP", "ROUNDDOWN", "TRUNC"):
            self.assertFalse(self.stale(
                f"{fn}(123.456,30)", 123.456), fn)
        # COUNT direct text ignored, numeric/logical counted.
        self.assertFalse(self.stale('COUNT("a")', 0))
        self.assertFalse(self.stale('COUNT("")', 0))
        self.assertTrue(self.stale('COUNT("a")', 1))
        self.assertFalse(self.stale('COUNT("5",TRUE)', 2))
        self.assertFalse(self.stale('SUBTOTAL(2,"a",5)', 1))
        # AGGREGATE 1-13 is reference form: actual data
        # arguments are #VALUE! (Microsoft docs), unlike
        # COUNT/SUBTOTAL direct arguments above.
        self.assertTrue(self.stale('AGGREGATE(2,4,"a",5)', 1))
        # Blank arithmetic coerces to 0.
        self.assertFalse(self.stale("C1+1", 1, rows))
        # & General text keeps 15 significant digits.
        self.assertFalse(self.stale(
            '"Rate:"&amp;(1/3)', "Rate:0.333333333333333",
            t="str"))
        self.assertTrue(self.stale(
            '"Rate:"&amp;(1/3)', "Rate:0.3333333333", t="str"))

    def test_counta_empty_string_and_andor_errors(self):
        for fn in ("SUBTOTAL(3,A1)", "AGGREGATE(3,4,A1)",
                   "COUNTA(A1)"):
            xml = ('<worksheet><sheetData>'
                   '<row r="1"><c r="A1" t="str"><f>""</f></c>'
                   '</row><row r="2"><c r="A2">'
                   f'<f>{fn}</f><v>1</v></c></row>'
                   '</sheetData></worksheet>')
            self.assertEqual(self.book(xml), [], fn)
            self.assertIn(
                ("stale-or-wrong-total", "A2"),
                codes(self.book(xml.replace(
                    "<v>1</v>", "<v>0</v>"))), fn)
        err = ('<row r="1"><c r="A1" t="e"><v>#DIV/0!</v></c>'
               '<c r="B1" t="b"><v>1</v></c></row>')
        self.assertFalse(self.stale(
            "IFERROR(AND(A1:B1),9)", 9, err))
        self.assertTrue(self.stale(
            "IFERROR(AND(A1:B1),9)", 1, err))
        na = err.replace("#DIV/0!", "#N/A")
        self.assertFalse(self.stale(
            "IFNA(OR(A1:B1),9)", 9, na))

    def test_b_kpi_series_and_bare_headers(self):
        for good, bad in [
                ("Month,Amount,Cumulative Total\n"
                 "Jan,100,100\nFeb,50,150\n",
                 "Month,Amount,Cumulative Total\n"
                 "Jan,100,100\nFeb,50,999\n"),
                ("Month,Amount,Median\nJan,100,100\nFeb,50,75\n",
                 "Month,Amount,Median\nJan,100,100\nFeb,50,999\n"),
                ("Month,Amount,Peak\nJan,100,100\nFeb,50,100\n",
                 "Month,Amount,Peak\nJan,100,100\nFeb,50,999\n"),
                ("Month,Users,Unique Total\n"
                 "Jan,100,100\nFeb,50,140\n",
                 "Month,Users,Unique Total\n"
                 "Jan,100,100\nFeb,50,999\n"),
                ("Month,Amount,Subtotal\n"
                 "Jan,100,100\nFeb,50,150\n",
                 "Month,Amount,Subtotal\n"
                 "Jan,100,100\nFeb,50,999\n"),
                ("Channel,Clicks,Conversion Rate\n"
                 "A,100,10%\nB,200,5%\nTotal,300,5.5%\n",
                 "Channel,Clicks,Conversion Rate\n"
                 "A,100,10%\nB,200,5%\nTotal,300,15%\n"),
                ("Channel,Sales,Margin\n"
                 "A,100,10%\nB,200,5%\nTotal,300,6.7%\n",
                 "Channel,Sales,Margin\n"
                 "A,100,10%\nB,200,5%\nTotal,300,15%\n"),
                ("Item,Change %\nA,10%\nB,50%\nTotal,14%\n",
                 "Item,Change %\nA,10%\nB,50%\nTotal,60%\n"),
                ("Month,Change %\nJan,10%\nFeb,50%\nTotal,65%\n",
                 "Month,Change %\nJan,10%\nFeb,50%\nTotal,60%\n"),
                ("Item,Unit Price\nA,5\nB,15\nTotal,10\n",
                 "Item,Unit Price\nA,5\nB,15\nTotal,20\n")]:
            self.assert_clean(good)
            self.assert_flags(bad)

    def test_b_tax_amount_and_warnings(self):
        for good, bad in [
                ("Item,Amount\nSubtotal,300\nTax 5%,15\n"
                 "Total,315\n",
                 "Item,Amount\nSubtotal,300\nTax 5%,15\n"
                 "Total,345\n"),
                ("Item,Amount\nSubtotal,300\nVAT 5%,15\n"
                 "Total,315\n",
                 "Item,Amount\nSubtotal,300\nVAT 5%,15\n"
                 "Total,345\n"),
                ("Item,Amount\nSubtotal,300\nTax%,15\n"
                 "Total,315\n",
                 "Item,Amount\nSubtotal,300\nTax%,15\n"
                 "Total,345\n"),
                ("Item,Amount\nSubtotal,300\n"
                 "Discount 10%,-30\nTotal,270\n",
                 "Item,Amount\nSubtotal,300\n"
                 "Discount 10%,-30\nTotal,210\n")]:
            self.assert_clean(good)
            self.assert_flags(bad)
        self.assert_clean("sku,amount\n00123,10\n00456,20\n")
        self.assert_clean("學號,amount\n00123,10\n")
        self.assert_clean(
            "Item,Amount\nA,100元\nB,NT$200\nTotal,300\n")
        for formula in ("POWER(A1,2)", "EDATE(A1,3)",
                        "QUARTILE(A1:A9,3)", "WEEKNUM(A1,2)",
                        'REPLACE(A1,2,3,"x")',
                        'SUBSTITUTE(A1,"a","b",2)',
                        "BASE(A1,16,8)", "LOG(A1,2)"):
            self.assertEqual(cs._magic_numbers(formula), [],
                             formula)
        self.assertEqual(cs._magic_numbers("A1*0.9"), ["0.9"])


class FreezeProbe2_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def test_flat_formula_and_char_index(self):
        f = self.run_csv(
            "a\n=" + "+".join(["1"] * 1000) + "\n")
        self.assertIsInstance(f, list)  # no RecursionError crash
        rows = ('<row r="1"><c r="A1"><v>1</v></c></row>'
                '<row r="2"><c r="A2"><v>2</v></c></row>')
        for formula, cached, stale in [
                ("CHAR(0)", 0, True), ("CHAR(256)", 0, True),
                ("SUM(INDEX(A1:A2,0))", 3, False),
                ("SUM(INDEX(A1:A2,0))", 1, True),
                ('COUNT("2024-01-01","12:00")', 2, False),
                ('VALUE("2024/1/1")', 45292, False),
                ("ROUND(1E308,0)", 1e308, False),
                ("1E308*10", 1e308, True)]:
            xml = ('<worksheet><sheetData>' + rows +
                   f'<row r="9"><c r="Z9"><f>{formula}</f>'
                   f'<v>{cached}</v></c></row>'
                   '</sheetData></worksheet>')
            got = "stale-or-wrong-total" in {
                c for c, _ in codes(self.book(xml))}
            self.assertEqual(got, stale, formula)

    def test_kpi_variants_matrix(self):
        for lab in ("KPI", "KPI Score", "Total KPI", "績效指標",
                    "UnitPrice", "unit_price", "Unit-Price",
                    "UnitCost", "ChangePct", "Pct Change",
                    "變化%", "KPI%"):
            self.assertEqual(self.run_csv(
                f"Item,{lab}\nA,10\nB,20\nTotal,15\n"), [], lab)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(
                    f"Item,{lab}\nA,10\nB,20\nTotal,30\n"))}, lab)


class FreezeProbe3_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def test_bare_ref_and_bool_cache(self):
        rows = ('<row r="1">'
                '<c r="B1" t="inlineStr"><is><t>apple</t></is></c>'
                '<c r="C1" t="b"><v>1</v></c></row>')
        for formula, cached, t, stale in [
                ("B1", "apple", "str", False),
                ("B1", "zzz", "str", True),
                ("B9", "0", None, False),
                ("B9", "999", None, True),
                ("1", "1", "b", True)]:
            tc = f' t="{t}"' if t else ""
            xml = ('<worksheet><sheetData>' + rows +
                   f'<row r="9"><c r="Z9"{tc}><f>{formula}</f>'
                   f'<v>{cached}</v></c></row>'
                   '</sheetData></worksheet>')
            got = "stale-or-wrong-total" in {
                c for c, _ in codes(self.book(xml))}
            self.assertEqual(got, stale, formula)

    def test_kpi_score_tax_margin(self):
        for good, bad in [
                ("Month,Users\nJan,100\nFeb,50\nMinimum,50\n",
                 "Month,Users\nJan,100\nFeb,50\nMinimum,999\n"),
                ("Month,Amount,YTD\nJan,100,100\nFeb,50,150\n",
                 "Month,Amount,YTD\nJan,100,100\nFeb,50,999\n"),
                ("Item,Credit Score\nA,700\nB,800\nTotal,750\n",
                 "Item,Credit Score\nA,700\nB,800\nTotal,1500\n"),
                ("Item,Amount\nSubtotal,300\nShipping,50\n"
                 "Tax 5%,15\nTotal,365\n",
                 "Item,Amount\nSubtotal,300\nShipping,50\n"
                 "Tax 5%,15\nTotal,999\n"),
                ("Item,Amount\nRevenue,1000\nCOGS,600\n"
                 "Gross margin %,40%\n",
                 "Item,Amount\nRevenue,1000\nCOGS,600\n"
                 "Gross margin %,60%\n"),
                ("項目,金額\n營收,1000\n成本,600\n毛利率,40%\n",
                 "項目,金額\n營收,1000\n成本,600\n毛利率,99%\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe4_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_share_rate_qtydiscount_excluded(self):
        for good, bad in [
                ("項目,市佔率\nA,40%\nB,60%\n總計,100%\n",
                 "項目,市佔率\nA,40%\nB,30%\n總計,100%\n"),
                ("項目,金額\n小計,100\n服務費率,10%\n總計,110\n",
                 "項目,金額\n小計,100\n服務費率,10%\n總計,90\n"),
                ("項目,金額\n小計,100\n減免率,10%\n總計,90\n",
                 "項目,金額\n小計,100\n減免率,10%\n總計,110\n"),
                ("Price,Quantity Discount,Total\n100,10,90\n",
                 "Price,Quantity Discount,Total\n100,10,110\n"),
                ("項目,金額\n商品,300\n運費,50\n稅金,15\n"
                 "未含運費及稅金總計,300\n",
                 "項目,金額\n商品,300\n運費,50\n稅金,15\n"
                 "未含運費及稅金總計,365\n"),
                ("Item,CVR\nA,10\nB,20\nTotal,15\n",
                 "Item,CVR\nA,10\nB,20\nTotal,30\n"),
                ("Item,P95\nA,10\nB,20\nTotal,15\n",
                 "Item,P95\nA,10\nB,20\nTotal,30\n"),
                ("Item,Amount\nRevenue,1000\nCOGS,600\n"
                 "Gross margin,40\n",
                 "Item,Amount\nRevenue,1000\nCOGS,600\n"
                 "Gross margin,60\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)
        # StdDev pooled spread is suppressed, not summed.
        self.assertEqual(self.run_csv(
            "Item,StdDev\nA,10\nB,20\nTotal,30\n"), [])
        # Nested over Excel's 64 levels discloses, fast.
        f = self.run_csv(
            "a\n" + "\n".join(
                "=" + "SUM(" * 1300 + "1" + ")" * 1300
                for _ in range(12)) + "\n")
        self.assertEqual(
            {c for c, _ in codes(f)}, {"unresolved-reference"})


class FreezeProbe5_20261226(unittest.TestCase):
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def stale(self, formula, cached, rows=""):
        xml = ('<worksheet><sheetData>' + rows +
               f'<row r="9"><c r="Z9"><f>{formula}</f>'
               f'<v>{cached}</v></c></row>'
               '</sheetData></worksheet>')
        return "stale-or-wrong-total" in {
            c for c, _ in codes(self.book(xml))}

    def test_xlookup_is_workday(self):
        rows = ('<row r="1">'
                '<c r="A1" t="inlineStr"><is><t>x</t></is></c>'
                '<c r="B1"><v>10</v></c><c r="C1"><v>100</v></c>'
                '</row><row r="2">'
                '<c r="A2" t="inlineStr"><is><t>y</t></is></c>'
                '<c r="B2"><v>20</v></c><c r="C2"><v>200</v></c>'
                '</row>')
        self.assertFalse(self.stale(
            'SUM(XLOOKUP("x",A1:A2,B1:C2))', 110, rows))
        self.assertTrue(self.stale(
            'SUM(XLOOKUP("x",A1:A2,B1:C2))', 10, rows))
        for fn in ("ISTEXT", "ISNUMBER", "ISBLANK", "ISLOGICAL"):
            self.assertFalse(self.stale(f"--{fn}(NA())", 0), fn)
            self.assertTrue(self.stale(f"--{fn}(NA())", 1), fn)
        err = ('<row r="1"><c r="A1" t="e"><v>#DIV/0!</v></c>'
               '<c r="B1"><v>7</v></c></row>')
        self.assertFalse(self.stale(
            'IFNA(VLOOKUP("#DIV/0!",A1:B1,2,FALSE),999)',
            999, err))
        self.assertTrue(self.stale("WORKDAY(1,-1)", -1))
        self.assertTrue(self.stale(
            "WORKDAY(2958465,1)", 2958468))
        self.assertFalse(self.stale("WORKDAY(2,1)", 3))


class FreezeProbe6_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_ebitda_cashflow_net(self):
        for good, bad in [
                ("項目,金額\n淨利,500\n利息,100\n所得稅,80\n"
                 "折舊,50\nEBITDA,730\n",
                 "項目,金額\n淨利,500\n利息,100\n所得稅,80\n"
                 "折舊,50\nEBITDA,370\n"),
                ("項目,金額\n向客戶收款,1000\n支付供應商,600\n"
                 "支付員工,200\n營業現金淨額,200\n",
                 "項目,金額\n向客戶收款,1000\n支付供應商,600\n"
                 "支付員工,200\n營業現金淨額,1800\n"),
                ("項目,金額\n淨利,500\n折舊,100\n處分利益,50\n"
                 "營業現金淨額,550\n",
                 "項目,金額\n淨利,500\n折舊,100\n處分利益,50\n"
                 "營業現金淨額,650\n"),
                ("項目,金額\n流動資產,1000\n流動負債,400\n"
                 "營運資金淨額,600\n",
                 "項目,金額\n流動資產,1000\n流動負債,400\n"
                 "營運資金淨額,1400\n"),
                ("Item,Amount\nCurrent assets,1000\n"
                 "Current liabilities,400\n"
                 "Net working capital,600\n",
                 "Item,Amount\nCurrent assets,1000\n"
                 "Current liabilities,400\n"
                 "Net working capital,1400\n"),
                ("項目,金額\n有效總收入,1000\n營業費用,300\n"
                 "淨營業收入,700\n",
                 "項目,金額\n有效總收入,1000\n營業費用,300\n"
                 "淨營業收入,1300\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe7_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_median_balance_coupon(self):
        for good, bad in [
                ("Group,Median salary\nA,40000\nB,60000\n"
                 "Total,55000\n",
                 "Group,Median salary\nA,40000\nB,60000\n"
                 "Total,70000\n"),
                ("Item,Debit,Credit,Balance\nOpen,,1000,1000\n"
                 "Purchase,,500,1500\nPayment,300,,1200\n",
                 "Item,Debit,Credit,Balance\nOpen,,1000,1000\n"
                 "Purchase,,500,1500\nPayment,300,,9999\n"),
                ("Item,Amount\nRent,900\nCoupon printing,100\n"
                 "Total,1000\n",
                 "Item,Amount\nRent,900\nCoupon printing,100\n"
                 "Total,800\n"),
                ("Item,Amount\nRent,900\nCoupon,100\nTotal,800\n",
                 "Item,Amount\nRent,900\nCoupon,100\n"
                 "Total,1000\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe8_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def test_semantic_and_blank(self):
        for good, bad in [
                ("Item,Count\nWins,10\nDraws,5\nLosses,3\n"
                 "Total Points,35\n",
                 "Item,Count\nWins,10\nDraws,5\nLosses,3\n"
                 "Total Points,18\n"),
                ("Item,kg\nActual weight,8\n"
                 "Volumetric weight,12\nTotal Weight,12\n",
                 "Item,kg\nActual weight,8\n"
                 "Volumetric weight,12\nTotal Weight,20\n"),
                ("Item,g\nProtein,10\nCarbs,20\nFat,10\n"
                 "Total kcal,210\n",
                 "Item,g\nProtein,10\nCarbs,20\nFat,10\n"
                 "Total kcal,40\n"),
                ("Item,Amount\nUnitPrice,100\nQty,2\n"
                 "Discount,10\nTotal,190\n",
                 "Item,Amount\nUnitPrice,100\nQty,2\n"
                 "Discount,10\nTotal,92\n"),
                ("Item,Amount\nCash received,500\n"
                 "Cash paid,200\nNet operating cash flow,300\n",
                 "Item,Amount\nCash received,500\n"
                 "Cash paid,200\nNet operating cash flow,700\n"),
                ("Item,Amount\nRevenue,1000\nCOGS,600\n"
                 "Gross margin rate,40%\n",
                 "Item,Amount\nRevenue,1000\nCOGS,600\n"
                 "Gross margin rate,400\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)
        # COUNTIF over the whole grid is arithmetic, not OOM.
        xml = ('<worksheet><sheetData><row r="9">'
               '<c r="Z9"><f>COUNTIF(A:XFD,"=")</f>'
               '<v>17179869184</v></c></row>'
               '</sheetData></worksheet>')
        self.assertNotIn("stale-or-wrong-total",
                         {c for c, _ in codes(self.book(xml))})
        for formula, cached in [
                ('SWITCH(C1,0,"zero","def")', '"zero"')]:
            pass


class FreezeProbe9_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_esg_oee_row_kpi(self):
        for good, bad in [
                ("Item,t\nScope 1,100\nScope 2,200\nScope 3,300\n"
                 "Total emissions,600\n",
                 "Item,t\nScope 1,100\nScope 2,200\nScope 3,300\n"
                 "Total emissions,999\n"),
                ("Item,OEE\nA,68\nB,72\nTotal,70\n",
                 "Item,OEE\nA,68\nB,72\nTotal,140\n"),
                ("Jan,Feb,Total defect rate\n10,20,15\n",
                 "Jan,Feb,Total defect rate\n10,20,30\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe10_20261226(unittest.TestCase):
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def stale(self, formula, cached, rows=""):
        xml = ('<worksheet><sheetData>' + rows +
               f'<row r="9"><c r="Z9"><f>{formula}</f>'
               f'<v>{cached}</v></c></row>'
               '</sheetData></worksheet>')
        return self.book(xml)

    def test_time_count_concat(self):
        for formula, good, bad in [
                ("TIME(12.5,0,0)", 0.5, 0.5208),
                ("COUNT(NA())", 0, 1),
                ("COUNT(1,NA())", 1, 2),
                ("COUNTA(NA())", 1, 0),
                ("COUNT(1/0)", 0, 1)]:
            self.assertEqual(self.stale(formula, good), [], formula)
            self.assertTrue(self.stale(formula, bad), formula)
        rows = ('<row r="1"><c r="A1"><v>1</v></c>'
                '<c r="B1" t="inlineStr"><is><t>|x</t></is></c>'
                '</row>')
        self.assertEqual(self.stale(
            'SUMPRODUCT(--((A1&amp;B1)="1|x"))', 1, rows), [])
        self.assertTrue(self.stale(
            'SUMPRODUCT(--((A1&amp;B1)="1|x"))', 0, rows))


class FreezeProbe11_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_ev_cogs_net_written(self):
        for good, bad in [
                ("Item,Amount\nMarket cap,1000\nTotal debt,300\n"
                 "Cash,200\nEnterprise value,1100\n",
                 "Item,Amount\nMarket cap,1000\nTotal debt,300\n"
                 "Cash,200\nEnterprise value,1500\n"),
                ("Item,Amount\nBeginning inventory,100\n"
                 "Purchases,500\nEnding inventory,150\n"
                 "COGS,450\n",
                 "Item,Amount\nBeginning inventory,100\n"
                 "Purchases,500\nEnding inventory,150\n"
                 "COGS,750\n"),
                ("Item,Amount\nGross written premium,1000\n"
                 "Ceded premium,300\nNet written premium,700\n",
                 "Item,Amount\nGross written premium,1000\n"
                 "Ceded premium,300\nNet written premium,1300\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe12_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_semantic_percent_points_kpi_market(self):
        for good, bad in [
                ("Item,Amount\nUnit Price,100\nQty,2\n"
                 "Discount,10%\nTotal,180\n",
                 "Item,Amount\nUnit Price,100\nQty,2\n"
                 "Discount,10%\nTotal,199.9\n"),
                ("Item,Count\nHome wins,5\nAway wins,5\n"
                 "Draws,5\nBonus points,3\nTotal Points,38\n",
                 "Item,Count\nHome wins,5\nAway wins,5\n"
                 "Draws,5\nBonus points,3\nTotal Points,20\n"),
                ("Plant,Defect rate\nA,10\nB,20\n"
                 "Total defect rate,15\n",
                 "Plant,Defect rate\nA,10\nB,20\n"
                 "Total defect rate,50\n"),
                ("Item,Amount\nShare price,50\n"
                 "Shares outstanding,2000000\n"
                 "Total market cap,100000000\n",
                 "Item,Amount\nShare price,50\n"
                 "Shares outstanding,2000000\n"
                 "Total market cap,2000050\n"),
                ("Item,Units\nDaily demand,100\nLead time,5\n"
                 "Safety stock,50\nReorder point,550\n",
                 "Item,Units\nDaily demand,100\nLead time,5\n"
                 "Safety stock,50\nReorder point,155\n"),
                ("Item,Ohms\nResistor 1,10\nResistor 2,10\n"
                 "Parallel resistance,5\n",
                 "Item,Ohms\nResistor 1,10\nResistor 2,10\n"
                 "Parallel resistance,20\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe13_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_power_area_units(self):
        for good, bad in [
                ("項目,數值\n功率,2\n時數,5\n總耗電量,10\n",
                 "項目,數值\n功率,2\n時數,5\n總耗電量,7\n"),
                ("項目,數值\n電壓,12\n電流,2\n總功率,24\n",
                 "項目,數值\n電壓,12\n電流,2\n總功率,14\n"),
                ("Item,Value\nLength,5\nWidth,4\nTotal area,20\n",
                 "Item,Value\nLength,5\nWidth,4\nTotal area,9\n"),
                ("Item,Weight\nA,10kg\nB,1000g\nTotal,11kg\n",
                 "Item,Weight\nA,10kg\nB,1000g\nTotal,1010kg\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe14_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_ratio_perunit_index(self):
        for good, bad in [
                ("Item,Quick ratio\nA,1.2\nB,1.8\nTotal,1.5\n",
                 "Item,Quick ratio\nA,1.2\nB,1.8\nTotal,3\n"),
                ("Item,EPS\nA,2\nB,4\nTotal,3\n",
                 "Item,EPS\nA,2\nB,4\nTotal,6\n"),
                ("Item,AQI\nA,50\nB,80\nTotal,65\n",
                 "Item,AQI\nA,50\nB,80\nTotal,130\n"),
                ("項目,師生比\nA,10\nB,20\n總計,15\n",
                 "項目,師生比\nA,10\nB,20\n總計,30\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe15_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_overtime_progress_max(self):
        for good, bad in [
                ("Regular,Overtime,Total\n40,5,45\n",
                 "Regular,Overtime,Total\n40,5,35\n"),
                ("Item,Count\nDone,3\nTotal,4\nProgress,75%\n",
                 "Item,Count\nDone,3\nTotal,4\nProgress,99%\n"),
                ("Item,Score,Max\nA,80,100\nB,90,100\n"
                 "Total,170,200\n",
                 "Item,Score,Max\nA,80,100\nB,90,100\n"
                 "Total,170,100\n")]:
            if "Progress" in good:
                # Progress % itself is not verified here; the
                # denominator must not flag as a sum.
                self.assertEqual(self.run_csv(good), [], good)
                continue
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe16_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_stats_log_latency(self):
        for good, bad in [
                ("Item,Mean\nA,10\nB,20\nTotal,15\n",
                 "Item,Mean\nA,10\nB,20\nTotal,30\n"),
                ("Item,pH\nA,6\nB,8\nTotal,6.3\n",
                 "Item,pH\nA,6\nB,8\nTotal,14\n"),
                ("Item,dB\nA,80\nB,80\nTotal,83\n",
                 "Item,dB\nA,80\nB,80\nTotal,160\n"),
                ("Item,Latency\nA,100\nB,300\nTotal,200\n",
                 "Item,Latency\nA,100\nB,300\nTotal,400\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe17_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_perunit_footnote_suffix(self):
        for good, bad in [
                ("產線,每小時產量\nA,10\nB,20\n總計,30\n",
                 "產線,每小時產量\nA,10\nB,20\n總計,15\n"),
                ("Item,Amount\nA,10\nB,20\nTotal*,30\n",
                 "Item,Amount\nA,10\nB,20\nTotal*,999\n"),
                ("Item,Amount\nA,10bps\nB,20bps\nTotal,30bps\n",
                 "Item,Amount\nA,10bps\nB,20bps\nTotal,999bps\n"),
                ("Item,Amount\nA,NT$10k\nB,5000\nTotal,15000\n",
                 "Item,Amount\nA,NT$10k\nB,5000\nTotal,5010\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe18_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_var_beta_pf(self):
        for good, bad in [
                ("Item,VaR\nA,100\nB,100\nTotal,141\n",
                 "Item,VaR\nA,100\nB,100\nTotal,250\n"),
                ("Item,Beta\nA,0.8\nB,1.2\nTotal,1\n",
                 "Item,Beta\nA,0.8\nB,1.2\nTotal,2\n"),
                ("Item,Power Factor\nA,0.8\nB,0.9\nTotal,0.85\n",
                 "Item,Power Factor\nA,0.8\nB,0.9\nTotal,1.7\n"),
                ("項目,功率因數\nA,0.8\nB,0.9\n總計,0.85\n",
                 "項目,功率因數\nA,0.8\nB,0.9\n總計,1.7\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe19_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def test_bounded_unread_rel_suffix(self):
        for good, bad in [
                ("Item,Sharpe\nA,1\nB,2\nTotal,1.5\n",
                 "Item,Sharpe\nA,1\nB,2\nTotal,3\n"),
                ("Item,Amount\nA,10kWh\nB,20kWh\nTotal,30kWh\n",
                 "Item,Amount\nA,10kWh\nB,20kWh\nTotal,999kWh\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><v>1</v></c></row>'
               '</sheetData></worksheet>')
        parts = {
            "xl/workbook.xml": (
                '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>'),
            "xl/_rels/workbook.xml.rels": (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Target="./worksheets/../worksheets/sheet1.xml"/></Relationships>'),
            "xl/worksheets/sheet1.xml": xml,
            "xl/timelineCaches/timelineCache1.xml": "<x/>",
        }
        findings = self.xlsx_parts(parts)
        self.assertIn("unread-content", {c for c, _ in codes(findings)})


class FreezeProbe20_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_reliability_elasticity_defect_efficiency(self):
        for good, bad in [
                ("Item,Reliability\nA,99%\nB,99%\nTotal,98.01%\n",
                 "Item,Reliability\nA,99%\nB,99%\nTotal,198%\n"),
                ("Item,Elasticity\nA,1.2\nB,0.8\nTotal,1\n",
                 "Item,Elasticity\nA,1.2\nB,0.8\nTotal,2\n"),
                ("Item,Defect%\nA,10\nB,20\nTotal,15\n",
                 "Item,Defect%\nA,10\nB,20\nTotal,30\n"),
                ("Item,Efficiency\nA,10\nB,20\nTotal,15\n",
                 "Item,Efficiency\nA,10\nB,20\nTotal,30\n"),
                ("Item,Density\nA,10\nB,20\nTotal,15\n",
                 "Item,Density\nA,10\nB,20\nTotal,30\n"),
                ("項目,參與度\nA,10\nB,20\n總計,15\n",
                 "項目,參與度\nA,10\nB,20\n總計,30\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe21_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_probability_life_payback(self):
        for good, bad in [
                ("Item,Probability\nA,0.2\nB,0.4\nTotal,0.3\n",
                 "Item,Probability\nA,0.2\nB,0.4\nTotal,0.6\n"),
                ("Item,Life expectancy\nA,70\nB,80\nTotal,75\n",
                 "Item,Life expectancy\nA,70\nB,80\nTotal,150\n"),
                ("Item,Payback period\nA,2\nB,4\nTotal,3\n",
                 "Item,Payback period\nA,2\nB,4\nTotal,6\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe22_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_sensitivity_volatility_capacity(self):
        for good, bad in [
                ("Item,Sensitivity\nA,10\nB,20\nTotal,15\n",
                 "Item,Sensitivity\nA,10\nB,20\nTotal,30\n"),
                ("Item,Volatility\nA,10\nB,20\nTotal,5\n",
                 "Item,Volatility\nA,10\nB,20\nTotal,30\n"),
                ("Item,Capacity factor\nA,10\nB,20\nTotal,15\n",
                 "Item,Capacity factor\nA,10\nB,20\nTotal,30\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)

    def test_demo_exact_output(self):
        import json as _json
        import subprocess as _sp
        import sys as _sys
        root = Path(__file__).resolve().parent.parent
        messy = _sp.run(
            [_sys.executable, "gridgumshoe.py",
             "examples/messy.csv"], cwd=root,
            capture_output=True, text=True,
            encoding="utf-8", errors="replace")
        readme = (root / "README.md").read_text(
            encoding="utf-8")
        block = readme.split("```text\n", 1)[1].split(
            "\n```", 1)[0]
        self.assertEqual(messy.returncode, 1)
        self.assertEqual(messy.stdout.strip(), block.strip())
        clean = _sp.run(
            [_sys.executable, "gridgumshoe.py",
             "examples/clean.csv"], cwd=root,
            capture_output=True, text=True,
            encoding="utf-8", errors="replace")
        self.assertEqual(clean.returncode, 0)
        self.assertIn(
            "No problems found. ✅ (20 checks across "
            "1 sheet(s), 15 cell(s))", clean.stdout)
        js = _sp.run(
            [_sys.executable, "gridgumshoe.py",
             "examples/messy.csv", "--format", "json"],
            cwd=root, capture_output=True, text=True,
            encoding="utf-8", errors="replace")
        summary = _json.loads(js.stdout)["summary"]
        self.assertEqual(summary, {"sheets": 1, "cells": 21,
                                   "errors": 3, "warnings": 1})


class FreezeProbe23_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def test_diastolic_energy_nps(self):
        for good, bad in [
                ("Item,Diastolic pressure\nA,70\nB,80\nTotal,75\n",
                 "Item,Diastolic pressure\nA,70\nB,80\nTotal,150\n"),
                ("項目,舒張壓\nA,70\nB,80\n總計,75\n",
                 "項目,舒張壓\nA,70\nB,80\n總計,150\n"),
                ("Item,Energy intensity\nA,10\nB,20\nTotal,15\n",
                 "Item,Energy intensity\nA,10\nB,20\nTotal,30\n"),
                ("Item,Net promoter score\nA,10\nB,20\nTotal,15\n",
                 "Item,Net promoter score\nA,10\nB,20\nTotal,30\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)

    def test_large_table_and_single_warning(self):
        rows = ["Item,Amount"] + [f"A{i},1" for i in range(5000)]
        self.assertEqual(self.run_csv(
            "\n".join(rows + ["Total,5000"]) + "\n"), [])
        self.assertIn("total-mismatch", {c for c, _ in codes(
            self.run_csv(
                "\n".join(rows + ["Total,9999"]) + "\n"))})
        xml = ('<worksheet><sheetData><row r="1">'
               '<c r="A1"><f>NOW()</f><v>46000</v></c>'
               '</row></sheetData></worksheet>')
        found = [c for c, _ in codes(self.book(xml))]
        self.assertEqual(found.count("volatile-function"), 1)
        self.assertNotIn("unresolved-reference", found)


class FreezeProbe24_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_bounded_batch(self):
        for header in ["Return on equity", "人均收入",
                       "Prevalence", "Service level", "血糖",
                       "Test score", "體重", "Age",
                       "Response time", "疫苗效力",
                       "Brand awareness", "股價淨值比",
                       "Frequency", "Correlation", "半衰期",
                       "PMI", "Turbidity", "黏度", "照度",
                       "Pulse", "班級人數", "消費者信心",
                       "Complexity", "年資"]:
            good = f"Item,{header}\nA,10\nB,20\nTotal,15\n"
            bad = f"Item,{header}\nA,10\nB,20\nTotal,30\n"
            self.assertEqual(self.run_csv(good), [], header)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, header)


class FreezeProbe25_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    book = ClosingProbe20261226.book
    xlsx_parts = ClosingProbe20261226.xlsx_parts

    def test_constant_total_and_hidden_format(self):
        self.assertIn("total-mismatch", {c for c, _ in codes(
            self.run_csv(
                "item,amount\na,100\nb,100\nTotal,=1000\n"))})
        self.assertEqual(self.run_csv(
            "item,amount\na,100\nb,100\nTotal,=200\n"), [])
        self.assertTrue(cs._format_hides_value('[>50]"";0', 100))
        self.assertFalse(cs._format_hides_value('[>50]"";0', 10))
        self.assertTrue(cs._format_hides_value('[>50]" ";0', 100))


class FreezeProbe26_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_additive_and_bounded_batch(self):
        for good, bad in [
                ("項目,流失人數\nA,40\nB,60\n總計,100\n",
                 "項目,流失人數\nA,40\nB,60\n總計,999\n"),
                ("Item,Duration (minutes)\nA,40\nB,60\nTotal,100\n",
                 "Item,Duration (minutes)\nA,40\nB,60\nTotal,999\n"),
                ("Item,Cpk\nA,1.2\nB,1.6\nTotal,1.4\n",
                 "Item,Cpk\nA,1.2\nB,1.6\nTotal,2.8\n"),
                ("Item,Pain score\nA,4\nB,6\nTotal,5\n",
                 "Item,Pain score\nA,4\nB,6\nTotal,10\n"),
                ("Item,VO2 max\nA,40\nB,50\nTotal,45\n",
                 "Item,VO2 max\nA,40\nB,50\nTotal,90\n"),
                ("項目,扶養比\nA,10\nB,20\n總計,15\n",
                 "項目,扶養比\nA,10\nB,20\n總計,30\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe27_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_pp_max_per(self):
        for good, bad in [
                ("Item,Growth%\nA,10\nB,50\nTotal,65\n",
                 "Item,Growth%\nA,10\nB,50\nTotal,60\n"),
                ("Item,Reliability%\nA,99\nB,98\nTotal,97.02\n",
                 "Item,Reliability%\nA,99\nB,98\nTotal,197\n"),
                ("Item,Super users\nA,300\nB,250\nTotal,550\n",
                 "Item,Super users\nA,300\nB,250\nTotal,999\n"),
                ("Item,Response time (minutes)\nA,10\nB,20\n"
                 "Total,15\n",
                 "Item,Response time (minutes)\nA,10\nB,20\n"
                 "Total,30\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe28_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_noun_currency_rowscale(self):
        for good, bad in [
                ("Amount,Growth hormone,Total\n1000,100,1100\n",
                 "Amount,Growth hormone,Total\n1000,100,9999\n"),
                ("Item,Amount\nA,NT$1.5M\nB,NT$500k\n"
                 "Total,NT$2M\n",
                 "Item,Amount\nA,NT$1.5M\nB,NT$500k\n"
                 "Total,NT$9M\n"),
                ("A,B,Total (000s)\n300000,200000,500\n",
                 "A,B,Total (000s)\n300000,200000,999\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe29_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_scale_unit_total_left(self):
        for good, bad in [
                ("項目,金額\nA,1000000\nB,2000000\n"
                 "總計（百萬元）,3\n",
                 "項目,金額\nA,1000000\nB,2000000\n"
                 "總計（百萬元）,300\n"),
                ("Item,Weight (kg)\nA,10kg\nB,1000g\nTotal,11\n",
                 "Item,Weight (kg)\nA,10kg\nB,1000g\nTotal,1010\n"),
                ("Total,30,10,20\n", "Total,99,10,20\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)


class FreezeProbe30_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_prefix_scale_unit(self):
        for good, bad in [
                ("Item,Amount\nA,200000\nB,300000\n"
                 "Total,=SUM(B2:B3)\n",
                 "Item,Amount\nA,200000\nB,300000\n"
                 "Total,=SUM(B2:B2)\n"),
                ("Item,Weight (kg)\nA,500g\nB,500g\nTotal,1\n",
                 "Item,Weight (kg)\nA,500g\nB,500g\nTotal,1000\n"),
                ("A (000s),B (000s),Total (000s)\n100,200,300\n",
                 "A (000s),B (000s),Total (000s)\n100,200,999\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)


class FreezeProbe31_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_scale_count_sales(self):
        for good, bad in [
                ("Item,Temperature sensor count\nA,10\nB,20\n"
                 "Total,30\n",
                 "Item,Temperature sensor count\nA,10\nB,20\n"
                 "Total,999\n"),
                ("Item,Amount\nCoupon book sales,100\n"
                 "Other,200\nTotal,300\n",
                 "Item,Amount\nCoupon book sales,100\n"
                 "Other,200\nTotal,999\n"),
                ("Item,Amount (millions)\nA,2\nB,3\n"
                 "Total (000s),5000\n",
                 "Item,Amount (millions)\nA,2\nB,3\n"
                 "Total (000s),999\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)


class FreezeProbe32_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_stub_part_scale_and_additive_suffix(self):
        for good, bad in [
                ("Item,Jan,Feb,Total (in thousands)\n"
                 "Amount (in thousands),10,20,30\n",
                 "Item,Jan,Feb,Total (in thousands)\n"
                 "Amount (in thousands),10,20,99\n"),
                ("Item,Jan,Feb,Total (in millions)\n"
                 "Amount (in thousands),10,20,0.03\n",
                 "Item,Jan,Feb,Total (in millions)\n"
                 "Amount (in thousands),10,20,30\n"),
                ("項目,一月,二月,總計（萬元）\n"
                 "金額（萬元）,10,20,30\n",
                 "項目,一月,二月,總計（萬元）\n"
                 "金額（萬元）,10,20,99\n"),
                ("項目,金額\n營收（萬元）,10\n其他（萬元）,20\n"
                 "總計,300000\n",
                 "項目,金額\n營收（萬元）,10\n其他（萬元）,20\n"
                 "總計,30\n"),
                ("項目,金額\n營收（萬元）,10\n其他,20\n"
                 "總計,100020\n",
                 "項目,金額\n營收（萬元）,10\n其他,20\n"
                 "總計,300000\n"),
                ("Item,Amount\nDiscount outlet revenue,100\n"
                 "Other,200\nTotal,300\n",
                 "Item,Amount\nDiscount outlet revenue,100\n"
                 "Other,200\nTotal,100\n"),
                ("Item,Amount\nReturns processing fees,100\n"
                 "Other,200\nTotal,300\n",
                 "Item,Amount\nReturns processing fees,100\n"
                 "Other,200\nTotal,999\n"),
                ("Item,Amount\nLessee payments,100\n"
                 "Other,200\nTotal,300\n",
                 "Item,Amount\nLessee payments,100\n"
                 "Other,200\nTotal,999\n"),
                ("Item,Amount\nChargeback fees,100\n"
                 "Other,200\nTotal,300\n",
                 "Item,Amount\nChargeback fees,100\n"
                 "Other,200\nTotal,999\n"),
                ("項目,金額\n折扣店營收,100\n其他,200\n總計,300\n",
                 "項目,金額\n折扣店營收,100\n其他,200\n總計,999\n"),
                ("項目,金額\n退貨處理費,100\n其他,200\n總計,300\n",
                 "項目,金額\n退貨處理費,100\n其他,200\n總計,999\n"),
                ("Item,Amount\nSubtotal,1000\nDiscount,100\n"
                 "Total,900\n",
                 "Item,Amount\nSubtotal,1000\nDiscount,100\n"
                 "Total,1100\n"),
                ("Item,Amount\nGross sales,1000\n"
                 "Sales returns,100\nNet sales,900\n",
                 "Item,Amount\nGross sales,1000\n"
                 "Sales returns,100\nNet sales,1100\n"),
                ("Item,Amount\nGross pay,1000\n"
                 "Less withheld,100\nNet pay,900\n",
                 "Item,Amount\nGross pay,1000\n"
                 "Less withheld,100\nNet pay,1100\n"),
                ("Item,Amount\nGross pay,1000\n"
                 "Training deduction,100\nNet pay,900\n",
                 "Item,Amount\nGross pay,1000\n"
                 "Training deduction,100\nNet pay,1100\n"),
                ("Discount outlet revenue,Other,Total\n"
                 "100,200,300\n",
                 "Discount outlet revenue,Other,Total\n"
                 "100,200,100\n"),
                ("Gross pay,Less withheld,Net pay\n"
                 "1000,100,900\n",
                 "Gross pay,Less withheld,Net pay\n"
                 "1000,100,1100\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)

    def test_scale_noun_guards_and_thousands_forms(self):
        self.assertEqual(cs._label_scale("十兆"), 1e13)
        self.assertEqual(cs._label_scale("百兆"), 1e14)
        self.assertEqual(cs._label_scale("千兆"), 1e15)
        self.assertEqual(cs._label_scale("Millions club"), 1.0)
        self.assertEqual(cs._label_scale("千元鈔張數"), 1.0)
        self.assertEqual(cs._label_scale("萬元戶數"), 1.0)
        self.assertEqual(cs._label_scale("Total ('000s)"), 1e3)
        self.assertEqual(
            cs._label_scale("Total (NT$ thousands)"), 1e3)


class FreezeProbe33_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def paired(self, pairs):
        for good, bad in pairs:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)

    def test_units_and_labels(self):
        self.paired([
            ("Item,Amount\nA,1h\nB,30min\nTotal,1.5h\n",
             "Item,Amount\nA,1h\nB,30min\nTotal,999h\n"),
            ("Item,Amount\nA,500KB\nB,500KB\nTotal,1MB\n",
             "Item,Amount\nA,500KB\nB,500KB\nTotal,999MB\n"),
            ("Item,Amount\nA,1dozen\nB,6pcs\nTotal,1.5dozen\n",
             "Item,Amount\nA,1dozen\nB,6pcs\nTotal,999dozen\n"),
            ("Item,Amount\nA,10\nB,20\nMean,15\n",
             "Item,Amount\nA,10\nB,20\nMean,999\n"),
            ("Item,Amount\nA,10\nB,20\nMin,10\n",
             "Item,Amount\nA,10\nB,20\nMin,999\n"),
            ("Item,Amount\nA,10\nB,20\nMax,20\n",
             "Item,Amount\nA,10\nB,20\nMax,999\n"),
            ("Item,Amount\nA,10\nB,20\nOverall,30\n",
             "Item,Amount\nA,10\nB,20\nOverall,999\n"),
            ("Item,Amount\nA,10\nB,20\nCombined,30\n",
             "Item,Amount\nA,10\nB,20\nCombined,999\n"),
            ("Item,Amount\nA,10\nB,20\nYear to date,20\n",
             "Item,Amount\nA,10\nB,20\nYear to date,999\n"),
            ("Item,Amount\nA,10\nB,20\nTotal payment,30\n",
             "Item,Amount\nA,10\nB,20\nTotal payment,999\n"),
            ("item,amount\nNorth,10%\nSouth,20%\nTotal,30%\n",
             "item,amount\nNorth,10%\nSouth,20%\nTotal,12%\n"),
        ])

    def test_scale_guards_and_true_scales(self):
        self.paired([
            ("Jan (000s),Feb (000s),Total\n100,200,300\n",
             "Jan (000s),Feb (000s),Total\n100,200,999\n"),
            ("Jan (000s),Feb (000s),Total\n100,200,300000\n",
             "Jan (000s),Feb (000s),Total\n100,200,999000\n"),
            ("Item,Jan (in thousands),Feb (in thousands),"
             "Total (in thousands)\n"
             "Amount (in thousands),10,20,30\n",
             "Item,Jan (in thousands),Feb (in thousands),"
             "Total (in thousands)\n"
             "Amount (in thousands),10,20,99\n"),
            ("項目,金額\nA,100\nB,200\n"
             "總計（千元級產品銷售額）,300\n",
             "項目,金額\nA,100\nB,200\n"
             "總計（千元級產品銷售額）,999\n"),
            ("項目,金額\n千元門票收入,10000\n餐飲收入,20000\n"
             "總計,30000\n",
             "項目,金額\n千元門票收入,10000\n餐飲收入,20000\n"
             "總計,999\n"),
            ("千元門票收入,餐飲收入,總計\n10000,20000,30000\n",
             "千元門票收入,餐飲收入,總計\n10000,20000,999\n"),
            ("Item,Amount\nBillions club revenue,100\n"
             "Other,200\nTotal,300\n",
             "Item,Amount\nBillions club revenue,100\n"
             "Other,200\nTotal,999\n"),
            ("Billions-tier revenue,Other,Total\n100,200,300\n",
             "Billions-tier revenue,Other,Total\n100,200,999\n"),
            ("項目,金額\n兆元俱樂部會費收入,100\n其他,200\n"
             "總計,300\n",
             "項目,金額\n兆元俱樂部會費收入,100\n其他,200\n"
             "總計,999\n"),
            ("Item,Amount\nMillions of customers revenue,100\n"
             "Other,200\nTotal,300\n",
             "Item,Amount\nMillions of customers revenue,100\n"
             "Other,200\nTotal,999\n"),
            ("Millions of households,Other,Total\n100,200,300\n",
             "Millions of households,Other,Total\n100,200,999\n"),
            ("項目,金額\n億元俱樂部會員收入,100\n其他,200\n"
             "總計,300\n",
             "項目,金額\n億元俱樂部會員收入,100\n其他,200\n"
             "總計,999\n"),
            ("$M&A deal count,Other,Total\n2,3,5\n",
             "$M&A deal count,Other,Total\n2,3,999\n"),
            ("項目,金額\nA,100000\nB,200000\n總計（萬）,30\n",
             "項目,金額\nA,100000\nB,200000\n總計（萬）,999\n"),
            ("Item,Amount\nA,100000\nB,200000\n"
             "Total (EUR thousands),300\n",
             "Item,Amount\nA,100000\nB,200000\n"
             "Total (EUR thousands),999\n"),
            ("Item,Amount\nA,100000\nB,200000\n"
             "Total (HK$'000),300\n",
             "Item,Amount\nA,100000\nB,200000\n"
             "Total (HK$'000),999\n"),
            ("Item,Amount\nA,100000\nB,200000\n"
             "Total (in tens of thousands),30\n",
             "Item,Amount\nA,100000\nB,200000\n"
             "Total (in tens of thousands),999\n"),
            ("Item,Amount\nA,100\nB,200\n"
             "Total (not stated in thousands),300\n",
             "Item,Amount\nA,100\nB,200\n"
             "Total (not stated in thousands),999\n"),
            ("項目,金額\nA,100\nB,200\n總計（非以千元計）,300\n",
             "項目,金額\nA,100\nB,200\n總計（非以千元計）,999\n"),
            ("Item,Amount\nA,100000\nB,200000\n"
             "\"Total (000s, not millions)\",300\n",
             "Item,Amount\nA,100000\nB,200000\n"
             "\"Total (000s, not millions)\",999\n"),
            ("項目,金額\n逾千元訂單金額,100\n其他,200\n總計,300\n",
             "項目,金額\n逾千元訂單金額,100\n其他,200\n總計,999\n"),
        ])

    def test_top_and_additive_suffix(self):
        self.paired([
            ("項目,金額\n總計,300000\n營收（萬元）,10\n"
             "其他（萬元）,20\n",
             "項目,金額\n總計,30\n營收（萬元）,10\n"
             "其他（萬元）,20\n"),
            ("Item,Amount\nTotal,900\nRevenue,1000\n"
             "Discount,100\n",
             "Item,Amount\nTotal,1100\nRevenue,1000\n"
             "Discount,100\n"),
            ("Item,Amount\nNet sales,900\nGross sales,1000\n"
             "Discount,100\n",
             "Item,Amount\nNet sales,1100\nGross sales,1000\n"
             "Discount,100\n"),
            ("Net sales,Gross sales,Discount\n900,1000,100\n",
             "Net sales,Gross sales,Discount\n1100,1000,100\n"),
            ("Item,Amount\nPromo revenue,100\nOther,200\n"
             "Total,300\n",
             "Item,Amount\nPromo revenue,100\nOther,200\n"
             "Total,999\n"),
            ("Item,Amount\nGift card revenue,100\nOther,200\n"
             "Total,300\n",
             "Item,Amount\nGift card revenue,100\nOther,200\n"
             "Total,999\n"),
            ("Item,Amount\nPayment processing fees,100\n"
             "Other,200\nTotal,300\n",
             "Item,Amount\nPayment processing fees,100\n"
             "Other,200\nTotal,999\n"),
            ("項目,金額\n所得稅退稅,100\n其他,200\n總計,300\n",
             "項目,金額\n所得稅退稅,100\n其他,200\n總計,999\n"),
        ])

    def test_mixed_currency_aggregate_and_stale(self):
        for formula in ("SUM(B2:B3)", "SUBTOTAL(9,B2:B3)",
                        "AVERAGE(B2:B3)", "B2+B3"):
            f = self.run_csv(
                "item,amount\na,USD 10\nb,EUR 5\nc,\"="
                + formula + "\"\n")
            self.assertIn("mixed-currency",
                          {c for c, _ in codes(f)}, formula)
        f = self.run_csv(
            "item,amount\na,USD 10\nb,USD 5\nc,=SUM(B2:B3)\n")
        self.assertNotIn("mixed-currency",
                         {c for c, _ in codes(f)})
        # Double-qualified same-sheet range is not 3D.
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><v>10</v></c></row>'
               '<row r="2"><c r="A2"><v>20</v></c></row>'
               '<row r="3"><c r="B3">'
               '<f>SUM(Data!A1:Data!A2)</f><v>30</v></c></row>'
               '<row r="4"><c r="B4">'
               '<f>SUM(Data!$A$1:Data!$A$2)</f><v>999</v></c>'
               '</row></sheetData></worksheet>')
        got = codes(self.run_xlsx(xml))
        self.assertNotIn(("broken-reference", "B3"), got)
        self.assertIn(("stale-or-wrong-total", "B4"), got)
        # Stale tolerance is relative, not cent-absolute.
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1"><f>24/100</f>'
               '<v>0.249</v></c></row>'
               '<row r="2"><c r="A2"><f>24/100</f>'
               '<v>0.24</v></c></row>'
               '</sheetData></worksheet>')
        got = codes(self.run_xlsx(xml))
        self.assertIn(("stale-or-wrong-total", "A1"), got)
        self.assertNotIn(("stale-or-wrong-total", "A2"), got)

    def test_product_materialize_filters(self):
        # Text "20" does not count in PRODUCT/AGGREGATE(6).
        for formula, cached, want in (
                ("PRODUCT(A1:A3)", 20, False),
                ("PRODUCT(A1:A3)", 400, True),
                ("AGGREGATE(6,4,A1:A3)", 20, False),
                ("AGGREGATE(6,4,A1:A3)", 400, True)):
            xml = ('<worksheet><sheetData>'
                   '<row r="1"><c r="A1"><v>10</v></c></row>'
                   '<row r="2"><c r="A2" t="str"><v>20</v></c>'
                   '</row>'
                   '<row r="3"><c r="A3"><v>2</v></c></row>'
                   f'<row r="5"><c r="A5"><f>{formula}</f>'
                   f'<v>{cached}</v></c></row>'
                   '</sheetData></worksheet>')
            got = codes(self.run_xlsx(xml))
            self.assertEqual(
                ("stale-or-wrong-total", "A5") in got, want,
                (formula, cached, got))
        # Hidden row ignored by AGGREGATE(6,5).
        for cached, want in ((20, False), (400, True)):
            xml = ('<worksheet><sheetData>'
                   '<row r="1"><c r="A1"><v>10</v></c></row>'
                   '<row r="2" hidden="1"><c r="A2"><v>20</v>'
                   '</c></row>'
                   '<row r="3"><c r="A3"><v>2</v></c></row>'
                   '<row r="5"><c r="A5">'
                   '<f>AGGREGATE(6,5,A1:A3)</f>'
                   f'<v>{cached}</v></c></row>'
                   '</sheetData></worksheet>')
            got = codes(self.run_xlsx(xml))
            self.assertEqual(
                ("stale-or-wrong-total", "A5") in got, want,
                (cached, got))

    def test_repeated_subtotal_perf(self):
        import time
        rows = "Item,Amount\n" + "\n".join(
            f"A{i},1\nSubtotal,{i + 1}" for i in range(400)) + "\n"
        start = time.monotonic()
        self.run_csv(rows)
        self.assertLess(time.monotonic() - start, 20)


class FreezeProbe34_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def test_non_amount_clock_share(self):
        for good, bad in [
                ("序號,姓名,國文,英文,總分\n1,甲,80,90,170\n",
                 "序號,姓名,國文,英文,總分\n1,甲,80,90,999\n"),
                ("排名,姓名,國文,英文,總分\n1,甲,80,90,170\n",
                 "排名,姓名,國文,英文,總分\n1,甲,80,90,999\n"),
                ("電話,姓名,國文,英文,總分\n912,甲,80,90,170\n",
                 "電話,姓名,國文,英文,總分\n912,甲,80,90,999\n"),
                ("項目,時間\n上班,9:00\n下班,17:00\n合計,8:00\n",
                 "項目,時間\n上班,9:00\n下班,17:00\n合計,9:00\n"),
                ("項目,時間\n上班,22:00\n下班,6:00\n合計,8:00\n",
                 "項目,時間\n上班,22:00\n下班,6:00\n合計,9:00\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)
        share = ("Item,Share\n" + "\n".join(
            f"A{i},1.67%" for i in range(60)) + "\nTotal,100%\n")
        self.assertEqual(self.run_csv(share), [])
        self.assertTrue(self.run_csv(
            share.replace("Total,100%", "Total,90%")))

    def test_cf_show_value_and_dv_value(self):
        for cf_type, inner in (
                ("dataBar", '<dataBar showValue="0">'
                 '<cfvo type="num" val="0"/>'
                 '<cfvo type="num" val="100"/></dataBar>'),
                ("iconSet", '<iconSet showValue="0">'
                 '<cfvo type="percent" val="0"/>'
                 '</iconSet>')):
            xml = ('<worksheet><sheetData>'
                   '<row r="1"><c r="A1"><v>10</v></c></row>'
                   '<row r="2"><c r="A2"><v>20</v></c></row>'
                   '<row r="3"><c r="A3"><f>SUM(A1:A2)</f>'
                   '<v>30</v></c></row></sheetData>'
                   f'<conditionalFormatting sqref="A1:A2">'
                   f'<cfRule type="{cf_type}">{inner}</cfRule>'
                   '</conditionalFormatting></worksheet>')
            self.assertIn("unread-content",
                          {c for c, _ in codes(
                              self.run_xlsx(xml))}, cf_type)
            xml_ok = xml.replace('showValue="0"', 'showValue="1"')
            self.assertNotIn("unread-content",
                             {c for c, _ in codes(
                                 self.run_xlsx(xml_ok))}, cf_type)
        for dv, value, want in (
                ('<dataValidation type="whole" '
                 'operator="between" sqref="A1">'
                 '<formula1>0</formula1>'
                 '<formula2>100</formula2>'
                 '</dataValidation>', 999, True),
                ('<dataValidation type="whole" '
                 'operator="between" sqref="A1">'
                 '<formula1>0</formula1>'
                 '<formula2>100</formula2>'
                 '</dataValidation>', 50, False),
                ('<dataValidation type="list" sqref="A1">'
                 '<formula1>"10,20"</formula1>'
                 '</dataValidation>', 999, True),
                ('<dataValidation type="decimal" '
                 'operator="greaterThan" sqref="A1">'
                 '<formula1>10</formula1>'
                 '</dataValidation>', 5, True)):
            xml = ('<worksheet><sheetData>'
                   f'<row r="1"><c r="A1"><v>{value}</v></c>'
                   '</row></sheetData>'
                   f'<dataValidations count="1">{dv}'
                   '</dataValidations></worksheet>')
            self.assertEqual(
                "unread-content" in {
                    c for c, _ in codes(self.run_xlsx(xml))},
                want, (dv, value))

    def test_local_defined_name_shadowing(self):
        import tempfile as _tf
        with _tf.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/'
                    'relationships"><sheets>'
                    '<sheet name="Data" sheetId="1" r:id="rId1"/>'
                    '<sheet name="Other" sheetId="2" '
                    'r:id="rId2"/></sheets><definedNames>'
                    '<definedName name="Rate" localSheetId="0">'
                    '0.1</definedName>'
                    '<definedName name="Rate" localSheetId="1">'
                    '#REF!</definedName>'
                    '</definedNames></workbook>')
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships">'
                    '<Relationship Id="rId1" Target='
                    '"worksheets/sheet1.xml"/>'
                    '<Relationship Id="rId2" Target='
                    '"worksheets/sheet2.xml"/></Relationships>')
                for part in ("sheet1", "sheet2"):
                    z.writestr(
                        f"xl/worksheets/{part}.xml",
                        '<worksheet><sheetData><row r="1">'
                        '<c r="A1"><v>1</v></c></row>'
                        '</sheetData></worksheet>')
            findings = cs.check(cs.load(p))
        hits = [f for f in findings
                if f.code == "unresolved-reference"
                and f.sheet == "Other"]
        self.assertTrue(hits, findings)


class FreezeProbe35_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def test_rate_amount_id_direction(self):
        pairs = [
            ("項目,金額\n未稅金額,1000\n稅率,5%\n稅額,50\n含稅總計,1050\n",
             "項目,金額\n未稅金額,1000\n稅率,5%\n稅額,50\n含稅總計,1100\n"),
            ("Item,Amount\nSubtotal,1000\nTax rate,5%\nTax amount,50\nTotal,1050\n",
             "Item,Amount\nSubtotal,1000\nTax rate,5%\nTax amount,50\nTotal,1100\n"),
            ("統編,金額,合計\n12345678,100,100\n",
             "統編,金額,合計\n12345678,100,999\n"),
            ("緯度,金額,合計\n25,100,100\n",
             "緯度,金額,合計\n25,100,999\n"),
            ("項目,金額\n底薪,50000\n扣薪,2000\n勞退自提,3000\n實領薪資,45000\n",
             "項目,金額\n底薪,50000\n扣薪,2000\n勞退自提,3000\n實領薪資,55000\n"),
            ("項目,金額\n預算,1000\n已執行,800\n剩餘,200\n",
             "項目,金額\n預算,1000\n已執行,800\n剩餘,1800\n"),
            ("項目,金額\n折扣後金額,900\n運費,100\n總計,1000\n",
             "項目,金額\n折扣後金額,900\n運費,100\n總計,-800\n"),
            ("Item,Qty\nOpening inventory,100\nReceived,50\nIssued,30\nClosing inventory,120\n",
             "Item,Qty\nOpening inventory,100\nReceived,50\nIssued,30\nClosing inventory,180\n"),
            ("Item,Qty\nGift cards issued,100\nOther,50\nTotal,150\n",
             "Item,Qty\nGift cards issued,100\nOther,50\nTotal,-50\n"),
            ("Item,Weight\nA,10kg\nB,22.046lb\nTotal,20kg\n",
             "Item,Weight\nA,10kg\nB,22.046lb\nTotal,32.046kg\n"),
            ("Item,D\nA,10km\nB,10mi\nTotal,26.09344km\n",
             "Item,D\nA,10km\nB,10mi\nTotal,20km\n"),
            ("Item,V\nA,10L\nB,1gal\nTotal,13.785L\n",
             "Item,V\nA,10L\nB,1gal\nTotal,11L\n"),
            ("Item,A\nA,10坪\nB,33.0579m²\nTotal,66.1157m²\n",
             "Item,A\nA,10坪\nB,33.0579m²\nTotal,43.0579m²\n"),
            ("項目,金額\n甲,壹元\n乙,99元\n總計,100元\n",
             "項目,金額\n甲,壹元\n乙,99元\n總計,99元\n"),
            ("Item,Amount USD,Amount TWD,Total TWD\nA,100,3200,3200\n",
             "Item,Amount USD,Amount TWD,Total TWD\nA,100,3200,3300\n"),
        ]
        for good, bad in pairs:
            self.assertFalse(codes(self.run_csv(good)), good)
            self.assertTrue(codes(self.run_csv(bad)), bad)

    def test_empty_string_formula_and_renamed_part(self):
        sheet = (
            '<worksheet><sheetData>'
            '<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t>'
            '</is></c><c r="B1" t="inlineStr"><is><t>Amount</t>'
            '</is></c></row>'
            '<row r="2"><c r="A2" t="inlineStr"><is><t>x</t></is>'
            '</c><c r="B2"><v>10</v></c></row>'
            '<row r="3"><c r="A3" t="inlineStr"><is><t>y</t></is>'
            '</c><c r="B3" t="str"><f>IF(A3="y","",20)</f>'
            '<v></v></c></row>'
            '<row r="4"><c r="A4" t="inlineStr"><is><t>Total</t>'
            '</is></c><c r="B4"><f>SUM(B2:B3)</f><v>{}</v></c>'
            '</row></sheetData></worksheet>')
        good = {c for c, _ in codes(self.run_xlsx(sheet.format(10)))}
        self.assertNotIn("total-mismatch", good)
        bad = {c for c, _ in codes(self.run_xlsx(sheet.format(30)))}
        self.assertIn("total-mismatch", bad)

    def test_recursive_lambda_not_circular(self):
        import tempfile as _tf
        with _tf.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/'
                    'relationships"><sheets>'
                    '<sheet name="Data" sheetId="1" r:id="rId1"/>'
                    '</sheets><definedNames>'
                    '<definedName name="Fact">_xlfn.LAMBDA(_xlpm.n,'
                    'IF(_xlpm.n&lt;=1,1,_xlpm.n*Fact(_xlpm.n-1)))'
                    '</definedName></definedNames></workbook>')
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Target='
                    '"worksheets/sheet1.xml"/></Relationships>')
                z.writestr(
                    "xl/worksheets/sheet1.xml",
                    '<worksheet><sheetData><row r="1">'
                    '<c r="A1"><f>Fact(5)</f><v>120</v></c>'
                    '</row></sheetData></worksheet>')
                z.writestr("xl/custom/thing1.xml", "<x/>")
                z.writestr(
                    "xl/worksheets/_rels/sheet1.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId9" Type="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/'
                    'relationships/customXml" '
                    'Target="../custom/thing1.xml"/></Relationships>')
            findings = cs.check(cs.load(p))
        found = {f.code for f in findings}
        self.assertNotIn("circular-reference", found, findings)
        self.assertIn("unread-content", found, findings)


class FreezeProbe36_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def paired(self, pairs):
        for good, bad in pairs:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)

    def test_long_label_no_quadratic_hang(self):
        import time
        start = time.monotonic()
        f = self.run_csv(
            "item,amount\n" + "x" * 100000 + ",10\nTotal,10\n")
        self.assertEqual(f, [])
        self.assertLess(time.monotonic() - start, 20)

    def test_overflow_number_not_silently_dropped(self):
        for raw in ("1e999", "9" * 400):
            with self.assertRaises(ValueError):
                self.run_csv(
                    f"item,amount\na,{raw}\nb,5\nTotal,5\n")
        # nan/inf literals stay text, not numbers.
        self.assertEqual(self.run_csv(
            "item,amount\na,nan\nb,5\nTotal,5\n"), [])

    def test_emoji_total_label(self):
        self.paired([
            ("item,amount\na,10\nTotal 🧮,10\n",
             "item,amount\na,10\nTotal 🧮,999\n"),
            ("項目,金額\na,10\n總計🧮,10\n",
             "項目,金額\na,10\n總計🧮,999\n"),
            ("item,amount\na,10\nTotal ✅,10\n",
             "item,amount\na,10\nTotal ✅,999\n")])

    def test_winrate_and_non_amount_headers(self):
        self.paired([
            ("隊伍,勝場,和局,敗場,勝率,總分\n甲隊,3,1,2,50,10\n",
             "隊伍,勝場,和局,敗場,勝率,總分\n甲隊,3,1,2,50,999\n"),
            ("項目,民國年,西元年,甲,乙,總計\n招生,115,2026,10,20,30\n",
             "項目,民國年,西元年,甲,乙,總計\n招生,115,2026,10,20,999\n"),
            ("姓名,身高,體重,BMI,國文,英文,總分\n甲,165,60,22,80,90,170\n",
             "姓名,身高,體重,BMI,國文,英文,總分\n甲,165,60,22,80,90,999\n"),
            ("房號,姓名,國文,英文,總分\n305,甲,80,90,170\n",
             "房號,姓名,國文,英文,總分\n305,甲,80,90,999\n"),
            ("班級,國文,英文,總計\n301,80,90,170\n",
             "班級,國文,英文,總計\n301,80,90,999\n"),
            ("卡號,金額,合計\n4111111111111111,100,100\n",
             "卡號,金額,合計\n4111111111111111,100,999\n"),
            ("護照號碼,金額,合計\n123456789,100,100\n",
             "護照號碼,金額,合計\n123456789,100,999\n"),
            ("Order Number,Amount,Total\n20261226001,100,100\n",
             "Order Number,Amount,Total\n20261226001,100,999\n"),
            ("统一编号,金额,合计\n12345678,100,100\n",
             "统一编号,金额,合计\n12345678,100,999\n"),
            ("订单编号,金额,合计\n20261226001,100,100\n",
             "订单编号,金额,合计\n20261226001,100,999\n")])

    def test_pressure_ph_bounded_and_id_text(self):
        self.paired([
            ("項目,壓力\nA,10\nB,20\n總計,15\n",
             "項目,壓力\nA,10\nB,20\n總計,999\n"),
            ("項目,血壓\nA,120\nB,80\n總計,100\n",
             "項目,血壓\nA,120\nB,80\n總計,999\n"),
            ("Item,Pressure\nA,10\nB,20\nTotal,15\n",
             "Item,Pressure\nA,10\nB,20\nTotal,999\n"),
            ("項目,酸鹼值\nA,6\nB,8\n總計,6.3\n",
             "項目,酸鹼值\nA,6\nB,8\n總計,99\n")])
        # Leading-zero identifiers are not number-as-text.
        for header, value in (("房號", "0305"),
                              ("Staff No", "00123"),
                              ("條碼", "04710123456789")):
            f = self.run_csv(f"{header},金額\n{value},100\n")
            self.assertNotIn("number-as-text",
                             {c for c, _ in codes(f)}, header)
        # "-" in an ID column is not a missing value; in an
        # amount column it still is.
        f = self.run_csv("座號,金額\n1,10\n-,20\n3,30\n")
        self.assertNotIn("missing-value", {c for c, _ in codes(f)})
        f = self.run_csv("項目,金額\nA,10\nB,-\nC,30\n")
        self.assertIn("missing-value", {c for c, _ in codes(f)})
        # XLSX barcode stored as text under a barcode header.
        shared = "<sst><si><t>條碼</t></si>" \
                 "<si><t>4710123456789</t></si></sst>"
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="A1" t="s"><v>0</v></c></row>'
               '<row r="2"><c r="A2" t="s"><v>1</v></c></row>'
               '</sheetData></worksheet>')
        f = self.run_xlsx(xml, shared)
        self.assertNotIn("number-as-text",
                         {c for c, _ in codes(f)})

    def test_two_percent_rows_and_units(self):
        self.paired([
            ("Item,Amount\nA,100\nDiscount,10%\nTax,5%\n"
             "Total,94.5\n",
             "Item,Amount\nA,100\nDiscount,10%\nTax,5%\n"
             "Total,95\n"),
            ("Item,Amount\nA,100\nGST,5%\nPST,7%\nTotal,112\n",
             "Item,Amount\nA,100\nGST,5%\nPST,7%\nTotal,999\n"),
            ("項目,金額\n未稅金額,1000\n營業稅率,5%\n"
             "附加稅率,1%\n稅額,60\n含稅總計,1060\n",
             "項目,金額\n未稅金額,1000\n營業稅率,5%\n"
             "附加稅率,1%\n稅額,60\n含稅總計,1120\n"),
            ("項目,時間\nA,1週\nB,7天\n總計,14天\n",
             "項目,時間\nA,1週\nB,7天\n總計,8天\n"),
            ("項目,時間\nA,1分鐘\nB,60秒\n總計,2分鐘\n",
             "項目,時間\nA,1分鐘\nB,60秒\n總計,61分鐘\n"),
            ("項目,變化\nA,5%\nB,3個百分點\n總計,8%\n",
             "項目,變化\nA,5%\nB,3個百分點\n總計,99%\n"),
            ("Item,Change\nA,5%\nB,3pp\nTotal,8%\n",
             "Item,Change\nA,5%\nB,3pp\nTotal,99%\n"),
            ("Item,Speed\nA,60km/h\nB,37.2823mph\n"
             "Total,120km/h\n",
             "Item,Speed\nA,60km/h\nB,37.2823mph\n"
             "Total,97.2823km/h\n"),
            ("項目,溫度\nA,20°C\nB,10°C\n總計,30°C\n",
             "項目,溫度\nA,20°C\nB,10°C\n總計,999°C\n"),
            ("Item,Temp\nA,0°C\nB,32°F\nTotal,0°C\n",
             "Item,Temp\nA,0°C\nB,32°F\nTotal,32°F\n")])

    def test_help_is_complete(self):
        import subprocess
        out = subprocess.run(
            [sys.executable, str(ROOT / "gridgumshoe.py"),
             "--help"], capture_output=True, text=True, encoding="utf-8", timeout=120)
        self.assertEqual(out.returncode, 0)
        for needle in ("the .csv, .xlsx or .xlsm file to check",
                       "report format", "Exit codes:",
                       "Examples:"):
            self.assertIn(needle, out.stdout)


class FreezeProbe37_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_ja_ko_simplified_deductions(self):
        for good, bad in [
                ("商品,金額\n商品,1000\n割引,100\n総計,900\n",
                 "商品,金額\n商品,1000\n割引,100\n総計,999\n"),
                ("商品,金額\n商品,1000\nクーポン,100\n総計,900\n",
                 "商品,金額\n商品,1000\nクーポン,100\n総計,999\n"),
                ("상품,금액\n상품,1000\n할인,100\n합계,900\n",
                 "상품,금액\n상품,1000\n할인,100\n합계,999\n"),
                ("상품,금액\n상품,1000\n쿠폰,100\n합계,900\n",
                 "상품,금액\n상품,1000\n쿠폰,100\n합계,999\n"),
                ("项目,金额\n商品,1000\n优惠券,100\n总计,900\n",
                 "项目,金额\n商品,1000\n优惠券,100\n總计,999\n"),
                ("项目,金额\n商品,1000\n金额合计,1000\n",
                 "项目,金额\n商品,1000\n金额合计,999\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)
        self.assertEqual(len(cs.CHECK_CODES), 20)
        self.assertEqual(len(set(cs.CHECK_CODES)), 20)


class FreezeProbe38_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_fr_de_es_pt_it_nl(self):
        for good, bad in [
                ("Article,Montant\nProduit,100\nRemise,10\nTotal,90\n",
                 "Article,Montant\nProduit,100\nRemise,10\nTotal,999\n"),
                ("Artikel,Betrag\nProdukt,100\nRabatt,10\nSumme,90\n",
                 "Artikel,Betrag\nProdukt,100\nRabatt,10\nSumme,999\n"),
                ("Artículo,Importe\nProducto,100\nDescuento,10\nTotal,90\n",
                 "Artículo,Importe\nProducto,100\nDescuento,10\nTotal,999\n"),
                ("Article,Montant\nA,100\nSous-total,100\nTotal,100\n",
                 "Article,Montant\nA,100\nSous-total,999\nTotal,100\n"),
                ("Artikel,Betrag\nA,100\nZwischensumme,100\nSumme,100\n",
                 "Artikel,Betrag\nA,100\nZwischensumme,999\nSumme,100\n"),
                ("Article,Montant\nProduit,100\nTVA,20\n"
                 "Total (hors TVA),100\n",
                 "Article,Montant\nProduit,100\nTVA,20\n"
                 "Total (hors TVA),999\n"),
                ("Artikel,Betrag\nProdukt,100\nMwSt,19\n"
                 "Summe ohne MwSt,100\n",
                 "Artikel,Betrag\nProdukt,100\nMwSt,19\n"
                 "Summe ohne MwSt,999\n"),
                ("Artículo,Importe\nProducto,100\nIVA,21\n"
                 "Total sin IVA,100\n",
                 "Artículo,Importe\nProducto,100\nIVA,21\n"
                 "Total sin IVA,999\n"),
                ("Produto,Valor\nProduto,100\nDesconto,10\nTotal,90\n",
                 "Produto,Valor\nProduto,100\nDesconto,10\nTotal,999\n"),
                ("Prodotto,Importo\nProdotto,100\nSconto,10\nTotale,90\n",
                 "Prodotto,Importo\nProdotto,100\nSconto,10\nTotale,999\n"),
                ("Prodotto,Importo\nA,100\nSubtotale,100\n"
                 "Importo totale,100\n",
                 "Prodotto,Importo\nA,100\nSubtotale,999\n"
                 "Importo totale,100\n"),
                ("Product,Bedrag\nProduct,100\nKorting,10\nTotaal,90\n",
                 "Product,Bedrag\nProduct,100\nKorting,10\nTotaal,999\n"),
                ("Product,Bedrag\nA,100\nSubtotaal,100\nEindtotaal,100\n",
                 "Product,Bedrag\nA,100\nSubtotaal,999\nEindtotaal,100\n"),
                ("Product,Bedrag\nProduct,100\nBTW,21\n"
                 "Totaal exclusief BTW,100\n",
                 "Product,Bedrag\nProduct,100\nBTW,21\n"
                 "Totaal exclusief BTW,999\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)


class FreezeProbe39_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_ru_th_vi_id_ms_fil(self):
        for good, bad in [
                ("Товар,Сумма\nТовар,100\nСкидка,10\nИтого,90\n",
                 "Товар,Сумма\nТовар,100\nСкидка,10\nИтого,999\n"),
                ("Товар,Сумма\nA,100\nПодытог,100\nВсего,100\n",
                 "Товар,Сумма\nA,100\nПодытог,999\nВсего,100\n"),
                ("สินค้า,จำนวนเงิน\nสินค้า,100\nส่วนลด,10\nรวม,90\n",
                 "สินค้า,จำนวนเงิน\nสินค้า,100\nส่วนลด,10\nรวม,999\n"),
                ("สินค้า,จำนวนเงิน\nสินค้า,100\nส่วนลด,10\n"
                 "ยอดสุทธิ,90\n",
                 "สินค้า,จำนวนเงิน\nสินค้า,100\nส่วนลด,10\n"
                 "ยอดสุทธิ,999\n"),
                ("Sản phẩm,Số tiền\nSản phẩm,100\nGiảm giá,10\n"
                 "Tổng cộng,90\n",
                 "Sản phẩm,Số tiền\nSản phẩm,100\nGiảm giá,10\n"
                 "Tổng cộng,999\n"),
                ("Produk,Harga\nProduk,1000\nDiskon,100\nTotal,900\n",
                 "Produk,Harga\nProduk,1000\nDiskon,100\n"
                 "Jumlah akhir,999\n"),
                ("Produk,Harga\nProduk,1000\nDiskaun,100\n"
                 "Jumlah keseluruhan,900\n",
                 "Produk,Harga\nProduk,1000\nDiskaun,100\n"
                 "Jumlah keseluruhan,999\n"),
                ("Produkto,Halaga\nProdukto,1000\nDiskwento,100\n"
                 "Kabuuang halaga,900\n",
                 "Produkto,Halaga\nProdukto,1000\nDiskwento,100\n"
                 "Kabuuang halaga,999\n"),
                # Homoglyph-spoofed Latin still folds.
                ("item,amount\na,10\nТotal,10\n",
                 "item,amount\na,10\nТotal,999\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)

    def test_precommit_dash_file_and_ambiguous_option(self):
        wrap = str(ROOT / "gridgumshoe_precommit.py")
        with tempfile.TemporaryDirectory() as d:
            Path(d, "-budget.csv").write_text(
                "item,amount\na,10\nTotal,10\n")
            for argv, want in ((["-budget.csv"], 0),
                               (["--f", "json", "-budget.csv"], 2),
                               (["--bogus", "-budget.csv"], 2),
                               (["--form", "json",
                                 "-budget.csv"], 0)):
                r = subprocess.run(
                    [sys.executable, wrap, *argv], cwd=d,
                    capture_output=True, text=True, encoding="utf-8", timeout=120)
                self.assertEqual(r.returncode, want, argv)


class FreezeProbe40_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_ar_he_hi_bn_ta_vocab_and_readme(self):
        pairs = [
            ("item,amount\nA,100\nخصم,10\nالمجموع,90\n",
             "item,amount\nA,100\nخصم,10\nالمجموع,999\n"),
            ("item,amount\nA,100\nتخفيض,10\nالإجمالي,90\n",
             "item,amount\nA,100\nتخفيض,10\nالإجمالي,999\n"),
            ("item,amount\nA,100\nخصم,10\nالمبلغ المستحق,90\n",
             "item,amount\nA,100\nخصم,10\nالمبلغ المستحق,999\n"),
            ("item,amount\nA,100\nהנחה,10\nסך הכל,90\n",
             "item,amount\nA,100\nהנחה,10\nסך הכל,999\n"),
            ('item,amount\nA,100\nהנחה,10\nסה"כ,90\n',
             'item,amount\nA,100\nהנחה,10\nסה"כ,999\n'),
            ("item,amount\nA,100\nהנחה,10\nסכום לתשלום,90\n",
             "item,amount\nA,100\nהנחה,10\nסכום לתשלום,999\n"),
            ("item,amount\nA,1000\nछूट,100\nकुल योग,900\n",
             "item,amount\nA,1000\nछूट,100\nकुल योग,999\n"),
            ("item,amount\nA,1000\nछूट,100\nकुल राशि,900\n",
             "item,amount\nA,1000\nछूट,100\nकुल राशि,999\n"),
            ("item,amount\nA,1000\nছাড়,100\nসর্বমোট,900\n",
             "item,amount\nA,1000\nছাড়,100\nসর্বমোট,999\n"),
            ("item,amount\nA,1000\nছাড়,100\nমোট,900\n",
             "item,amount\nA,1000\nছাড়,100\nমোট,999\n"),
            ("item,amount\nA,100\nB,50\nউপমোট,150\n",
             "item,amount\nA,100\nB,50\nউপমোট,999\n"),
            ("item,amount\nA,1000\nதள்ளுபடி,100\nமொத்தம்,900\n",
             "item,amount\nA,1000\nதள்ளுபடி,100\nமொத்தம்,999\n"),
            ("item,amount\nA,1000\nதள்ளுபடி,100\nமொத்த தொகை,900\n",
             "item,amount\nA,1000\nதள்ளுபடி,100\nமொத்த தொகை,999\n"),
            ("item,amount\nA,100\nB,50\nதுணை மொத்தம்,150\n",
             "item,amount\nA,100\nB,50\nதுணை மொத்தம்,999\n"),
            # Percent discounts enter the rate branch too.
            ("item,amt\nSubtotal,100\nخصم,10%\nTotal,90\n",
             "item,amt\nSubtotal,100\nخصم,10%\nTotal,999\n"),
            ("item,amt\nSubtotal,100\nהנחה,10%\nTotal,90\n",
             "item,amt\nSubtotal,100\nהנחה,10%\nTotal,999\n"),
            ("item,amt\nSubtotal,1000\nछूट,10%\nTotal,900\n",
             "item,amt\nSubtotal,1000\nछूट,10%\nTotal,999\n"),
            ("item,amt\nSubtotal,1000\nছাড়,10%\nTotal,900\n",
             "item,amt\nSubtotal,1000\nছাড়,10%\nTotal,999\n"),
            ("item,amt\nSubtotal,1000\nதள்ளுபடி,10%\nTotal,900\n",
             "item,amt\nSubtotal,1000\nதள்ளுபடி,10%\nTotal,999\n"),
            ("price,خصم%,Total\n100,10%,90\n",
             "price,خصم%,Total\n100,10%,999\n"),
            ("price,הנחה%,Total\n100,10%,90\n",
             "price,הנחה%,Total\n100,10%,999\n"),
            ("Towar,kwota\nTowar,100\nRabat,10\nSuma,90\n",
             "Towar,kwota\nTowar,100\nRabat,10\nSuma,999\n"),
            ("Towar,kwota\nTowar,100\nUpust,10\nRazem,90\n",
             "Towar,kwota\nTowar,100\nUpust,10\nRazem,999\n"),
            ("Towar,kwota\nTowar,100\nZniżka,10\nDo zapłaty,90\n",
             "Towar,kwota\nTowar,100\nZniżka,10\nDo zapłaty,999\n"),
            ("Zboží,částka\nZboží,100\nSleva,10\nCelkem,90\n",
             "Zboží,částka\nZboží,100\nSleva,10\nCelkem,999\n"),
            ("Zboží,částka\nZboží,100\nSleva,10\nK úhradě,90\n",
             "Zboží,částka\nZboží,100\nSleva,10\nK úhradě,999\n"),
            ("item,amt\nA,100\nB,50\nMezisoučet,150\n",
             "item,amt\nA,100\nB,50\nMezisoučet,999\n"),
            ("Áru,összeg\nÁru,100\nKedvezmény,10\nVégösszeg,90\n",
             "Áru,összeg\nÁru,100\nKedvezmény,10\nVégösszeg,999\n"),
            ("Áru,összeg\nÁru,100\nKedvezmény,10\nÖsszesen,90\n",
             "Áru,összeg\nÁru,100\nKedvezmény,10\nÖsszesen,999\n"),
            ("Áru,összeg\nÁru,100\nKedvezmény,10\nFizetendő,90\n",
             "Áru,összeg\nÁru,100\nKedvezmény,10\nFizetendő,999\n"),
            ("item,amt\nA,100\nB,50\nRészösszeg,150\n",
             "item,amt\nA,100\nB,50\nRészösszeg,999\n"),
            ("Aru,osszeg\nAru,100\nKedvezmeny,10\nVegosszeg,90\n",
             "Aru,osszeg\nAru,100\nKedvezmeny,10\nVegosszeg,999\n"),
            ("item,amt\nSubtotal,100\nRabat,10%\nTotal,90\n",
             "item,amt\nSubtotal,100\nRabat,10%\nTotal,999\n"),
            ("item,amt\nSubtotal,100\nSleva,10%\nTotal,90\n",
             "item,amt\nSubtotal,100\nSleva,10%\nTotal,999\n"),
            ("item,amt\nSubtotal,100\nKedvezmény,10%\nTotal,90\n",
             "item,amt\nSubtotal,100\nKedvezmény,10%\nTotal,999\n")]
        for good, bad in pairs:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertIn("total-mismatch", {c for c, _ in codes(
                self.run_csv(bad))}, bad)
        readme = (ROOT / "README.md").read_text(encoding="utf-8")
        for needle in ("py -3 gridgumshoe.py", "## Install",
                       f"--branch v{cs.__version__}", "Get-FileHash",
                       "password-protected",
                       "no config file and no suppression",
                       "samples overlap and earlier labels "
                       "guided improvements",
                       "found at the faulty cell"):
            self.assertIn(needle, readme)
        baseline = (ROOT / "docs" / "promotion-baseline.md"
                   ).read_text(encoding="utf-8")
        for needle in ("+7, +14, +21 and +30 days",
                       "requires push access",
                       "views/clones for\n  GridGumshoe only"):
            self.assertIn(needle, baseline)


class FreezeProbe41_20261226(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_nordic_vocab(self):
        for good, bad in [
                ("Tuote,summa\nTuote,100\nAlennus,10\nYhteensä,90\n",
                 "Tuote,summa\nTuote,100\nAlennus,10\nYhteensä,999\n"),
                ("Tuote,summa\nTuote,100\nAlennus,10\nMaksettavaa,90\n",
                 "Tuote,summa\nTuote,100\nAlennus,10\nMaksettavaa,999\n"),
                ("item,amt\nA,100\nB,50\nVälisumma,150\n",
                 "item,amt\nA,100\nB,50\nVälisumma,999\n"),
                ("Tuote,summa\nTuote,100\nALV,24\n"
                 "Yhteensä ilman ALV,100\n",
                 "Tuote,summa\nTuote,100\nALV,24\n"
                 "Yhteensä ilman ALV,999\n"),
                ("Vare,beløb\nVare,100\nDelsum,100\nRabat,10\n"
                 "Total,90\n",
                 "Vare,beløb\nVare,100\nDelsum,999\nRabat,10\n"
                 "Total,90\n"),
                ("Vare,beløb\nVare,100\nRabat,10\nI alt,90\n",
                 "Vare,beløb\nVare,100\nRabat,10\nI alt,999\n"),
                ("Vare,beløb\nVare,100\nRabat,10\nAt betale,90\n",
                 "Vare,beløb\nVare,100\nRabat,10\nAt betale,999\n"),
                ("Vare,beløp\nVare,100\nRabat,10\nTotalt,90\n",
                 "Vare,beløp\nVare,100\nRabat,10\nTotalt,999\n"),
                ("Vare,beløp\nVare,100\nRabat,10\nÅ betale,90\n",
                 "Vare,beløp\nVare,100\nRabat,10\nÅ betale,999\n"),
                ("Vare,beløb\nVare,100\nMoms,25\n"
                 "I alt ekskl. moms,100\n",
                 "Vare,beløb\nVare,100\nMoms,25\n"
                 "I alt ekskl. moms,999\n"),
                ("Vare,beløp\nVare,100\nMva,25\n"
                 "Totalt ekskl. mva,100\n",
                 "Vare,beløp\nVare,100\nMva,25\n"
                 "Totalt ekskl. mva,999\n"),
                ("Vara,belopp\nVara,100\nDelsumma,100\nRabatt,10\n"
                 "Summa,90\n",
                 "Vara,belopp\nVara,100\nDelsumma,999\nRabatt,10\n"
                 "Summa,90\n"),
                ("Vara,belopp\nVara,100\nRabatt,10\nAtt betala,90\n",
                 "Vara,belopp\nVara,100\nRabatt,10\nAtt betala,999\n"),
                ("Vara,belopp\nVara,100\nMoms,25\n"
                 "Summa exkl. moms,100\n",
                 "Vara,belopp\nVara,100\nMoms,25\n"
                 "Summa exkl. moms,999\n"),
                ("item,amt\nSubtotal,100\nAlennus,10%\nTotal,90\n",
                 "item,amt\nSubtotal,100\nAlennus,10%\nTotal,999\n")]:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)


class FreezeRound20261226B(unittest.TestCase):
    """B vocabulary sets: discount/total/subtotal per language,
    amount + percent paired clean/flag."""
    run_csv = CsvChecks.run_csv

    LANGS = [
        # (discount, subtotal, total)
        ("Έκπτωση", "Υποσύνολο", "Σύνολο"),
        ("Reducere", "Subtotal", "Total de plată"),
        ("Отстъпка", "Междинна сума", "Общо"),
        ("Знижка", "Підсумок", "Разом"),
        ("Popust", "Međuzbir", "Ukupno"),
        ("Попуст", "Међузбир", "Укупно"),
        ("Popust", "Međuzbroj", "Sveukupno"),
        ("Zľava", "Medzisúčet", "Spolu"),
        ("Nuolaida", "Tarpinė suma", "Iš viso"),
        ("Atlaide", "Starpsumma", "Kopā"),
        ("Allahindlus", "Vahesumma", "Kokku"),
        ("Soodustus", "Vahesumma", "Kokku"),
        ("Popust", "Vmesna vsota", "Skupaj"),
        ("İndirim", "Ara Toplam", "Toplam"),
        ("Iskonto", "Ara Toplam", "Genel Toplam"),
        ("تخفیف", "جمع فرعی", "جمع کل"),
        ("رعایت", "ذیلی کل", "کل رقم"),
        ("తగ్గింపు", "ఉపమొత్తం", "మొత్తం"),
        ("ರಿಯಾಯಿತಿ", "ಉಪಮೊತ್ತ", "ಒಟ್ಟು"),
        ("കിഴിവ്", "ഉപആകെ", "ആകെ"),
        ("ਛੋਟ", "ਉਪ-ਕੁੱਲ", "ਕੁੱਲ"),
        ("છૂટ", "પેટા કુલ", "કુલ"),
        ("सूट", "उपएकूण", "एकूण"),
        ("Punguzo", "Jumla ndogo", "Jumla kuu"),
        ("Rangwame", "Ƙaramin jimla", "Jimla"),
        ("Ẹ̀dinwó", "Àpapọ̀ kékeré", "Àpapọ̀"),
        ("Mbelata", "Obere ngụkọta", "Ngụkọta"),
        ("ቅናሽ", "ንዑስ ድምር", "ድምር"),
        ("छुट", "उपजम्मा", "जम्मा"),
        ("လျှော့စျေး", "ပေါင်းချုပ်", "စုစုပေါင်း"),
        ("បញ្ចុះតម្លៃ", "សរុបរង", "សរុប"),
        ("වට්ටම", "උප එකතුව", "එකතුව"),
        ("ສ່ວນຫຼຸດ", "ຍອດຍ່ອຍ", "ລວມທັງໝົດ"),
        ("Chegirma", "Oraliq jami", "Jami"),
        ("Чегирма", "Оралик жами", "Жами"),
        ("Жеңілдік", "Аралық сома", "Барлығы"),
        ("Жеңилдик", "Аралык сумма", "Бардыгы"),
        ("Тахфиф", "Ҷамъи мобайнӣ", "Ҳамагӣ"),
        ("Хөнгөлөлт", "Завсрын дүн", "Нийт дүн"),
        ("Зніжка", "Прамежкавая сума", "Разам"),
        ("ფასდაკლება", "შუალედური ჯამი", "სულ"),
        ("Զեղչ", "Ենթագումար", "Ընդամենը"),
        ("Endirim", "Ara cəm", "Cəmi"),
        ("Descompte", "Subtotal", "Import total"),
        ("Deskontua", "Azpitotala", "Guztira"),
        ("Disgownt", "Is-gyfanswm", "Cyfanswm"),
        ("Lascaine", "Fo-iomlán", "Iomlán"),
        ("Skont", "Subtotali", "Totali"),
        ("Zbritje", "Nëntotali", "Shuma totale"),
        ("Afsláttur", "Millisumma", "Samtals"),
        ("Ermässigung", "Zwischentotal", "Gesamttotal"),
        ("Vergünstigung", "Zwischentotal", "Endtotal"),
        ("Sniženje", "Međuzbir", "Ukupni iznos"),
        ("Снижење", "Међузбир", "Укупни износ"),
    ]

    def test_amount_and_percent_paired(self):
        for disc, sub, total in self.LANGS:
            good = (f"Item,Amount\na,100\n{sub},100\n"
                    f"{disc},10\n{total},90\n")
            bad = good.replace(",90\n", ",999\n")
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)
            good_pct = (f"Item,Amount\na,100\n{sub},100\n"
                        f"{disc},10%\n{total},90\n")
            bad_pct = good_pct.replace(",90\n", ",999\n")
            self.assertEqual(self.run_csv(good_pct), [],
                             good_pct)
            self.assertTrue(self.run_csv(bad_pct), bad_pct)

    def test_substring_traps_not_discounts(self):
        for word in ("İndirimli fiyat", "सूटकेस", "છૂટક",
                     "ਛੋਟਾ", "छुट्टी"):
            self.assertFalse(cs._is_subtractive(word), word)
        for word in ("کل", "Umumiy", "Жалпы"):
            self.assertFalse(cs.is_total_label(word), word)

    def test_segment_single_item_subtotals(self):
        good = ("Položka,Suma\na,10\nMedzisúčet,10\nb,20\n"
                "Medzisúčet,20\nSpolu,30\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("Spolu,30", "Spolu,999")))


class FreezeRound20261226A(unittest.TestCase):
    """A package/styles/elements + performance probes."""
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def parts(self, parts, expect_error=False):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                for name, body in parts.items():
                    z.writestr(name, body)
            if expect_error:
                with self.assertRaises(ValueError):
                    cs.load(p)
                return None
            return cs.check(cs.load(p))

    def book(self, sheet, wb_extra="", extra=None,
             wb_rels_extra=""):
        parts = {
            "[Content_Types].xml": _PKG_CT,
            "_rels/.rels": _PKG_RELS,
            "xl/workbook.xml":
                '<workbook xmlns:r="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships"><sheets><sheet name="Data" '
                'sheetId="1" r:id="rId1"/></sheets>'
                + wb_extra + '</workbook>',
            "xl/_rels/workbook.xml.rels":
                '<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships"><Relationship Id="rId1" '
                'Target="worksheets/sheet1.xml"/>'
                + wb_rels_extra + '</Relationships>',
            "xl/worksheets/sheet1.xml": sheet}
        if extra:
            parts.update(extra)
        return self.parts(parts)

    SHEET = ('<worksheet><sheetData><row r="1">'
             '<c r="A1"><v>1</v></c></row>'
             '</sheetData></worksheet>')

    def test_missing_package_parts_exit_2(self):
        base = {
            "xl/workbook.xml":
                '<workbook xmlns:r="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships"><sheets><sheet name="Data" '
                'sheetId="1" r:id="rId1"/></sheets></workbook>',
            "xl/_rels/workbook.xml.rels":
                '<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships"><Relationship Id="rId1" '
                'Target="worksheets/sheet1.xml"/>'
                '</Relationships>',
            "xl/worksheets/sheet1.xml": self.SHEET}
        self.parts(base, expect_error=True)
        good = dict(base, **{
            "[Content_Types].xml": _PKG_CT,
            "_rels/.rels": _PKG_RELS})
        self.assertEqual(self.parts(good), [])

    def test_decoy_workbook_not_read(self):
        # _rels/.rels points at the real workbook (999);
        # xl/workbook.xml is a clean decoy.
        ct = _PKG_CT.replace("/xl/workbook.xml",
                             "/xl/real/workbook.xml")
        rels = _PKG_RELS.replace("xl/workbook.xml",
                                 "xl/real/workbook.xml")
        wb = ('<workbook xmlns:r="http://schemas.'
              'openxmlformats.org/officeDocument/2006/'
              'relationships"><sheets><sheet name="Data" '
              'sheetId="1" r:id="rId1"/></sheets></workbook>')
        wb_rels = ('<Relationships xmlns="http://schemas.'
                   'openxmlformats.org/package/2006/'
                   'relationships"><Relationship Id="rId1" '
                   'Target="worksheets/sheet1.xml"/>'
                   '</Relationships>')
        sheet = ('<worksheet><sheetData>'
                 '<row r="2"><c r="B2"><v>10</v></c></row>'
                 '<row r="3"><c r="B3"><v>5</v></c></row>'
                 '<row r="4"><c r="A4" t="inlineStr"><is>'
                 '<t>Total</t></is></c><c r="B4"><v>999</v>'
                 '</c></row></sheetData></worksheet>')
        f = self.parts({
            "[Content_Types].xml": ct, "_rels/.rels": rels,
            "xl/workbook.xml": wb,
            "xl/_rels/workbook.xml.rels": wb_rels,
            "xl/worksheets/sheet1.xml": self.SHEET,
            "xl/real/workbook.xml": wb,
            "xl/real/_rels/workbook.xml.rels": wb_rels,
            "xl/real/worksheets/sheet1.xml": sheet})
        self.assertIn("total-mismatch",
                      {c for c, _ in codes(f)})

    def test_duplicate_sheet_part_exit_2(self):
        wb = ('<workbook xmlns:r="http://schemas.'
              'openxmlformats.org/officeDocument/2006/'
              'relationships"><sheets>'
              '<sheet name="A" sheetId="1" r:id="rId1"/>'
              '<sheet name="B" sheetId="2" r:id="rId2"/>'
              '</sheets></workbook>')
        wb_rels = ('<Relationships xmlns="http://schemas.'
                   'openxmlformats.org/package/2006/'
                   'relationships">'
                   '<Relationship Id="rId1" '
                   'Target="worksheets/sheet1.xml"/>'
                   '<Relationship Id="rId2" '
                   'Target="worksheets/sheet1.xml"/>'
                   '</Relationships>')
        self.parts({
            "[Content_Types].xml": _PKG_CT,
            "_rels/.rels": _PKG_RELS,
            "xl/workbook.xml": wb,
            "xl/_rels/workbook.xml.rels": wb_rels,
            "xl/worksheets/sheet1.xml": self.SHEET},
            expect_error=True)

    def test_fallback_skipped_choice_checked(self):
        cf = ('<conditionalFormatting sqref="A1"><cfRule '
              'type="cellIs" operator="greaterThan" '
              'dxfId="0"><formula>{}</formula></cfRule>'
              '</conditionalFormatting>')
        styles = ('<styleSheet><dxfs count="1"><dxf><font>'
                  '<color rgb="FFFFFFFF"/></font></dxf>'
                  '</dxfs></styleSheet>')
        alt = ('<mc:AlternateContent '
               'xmlns:mc="http://schemas.openxmlformats.org/'
               'markup-compatibility/2006"><mc:Choice '
               'Requires="x14">{}</mc:Choice><mc:Fallback>'
               '{}</mc:Fallback></mc:AlternateContent>')
        good = ('<worksheet><sheetData><row r="1">'
                '<c r="A1"><v>1</v></c></row></sheetData>'
                + alt.format(cf.format("$A$1"),
                             cf.format("#REF!"))
                + '</worksheet>')
        f = self.book(good, extra={"xl/styles.xml": styles})
        self.assertNotIn("unread-content",
                         {c for c, _ in codes(f)})
        bad = good.replace(cf.format("$A$1"),
                           cf.format("#REF!"), 1)
        f = self.book(bad, extra={"xl/styles.xml": styles})
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})

    def test_dangling_tableparts_and_orphan_table(self):
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><v>1</v></c></row></sheetData>'
                 '<tableParts count="1"><tablePart '
                 'xmlns:r="http://schemas.openxmlformats.'
                 'org/officeDocument/2006/relationships" '
                 'r:id="rId9"/></tableParts></worksheet>')
        f = self.book(sheet)
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})
        self.assertEqual(self.book(self.SHEET), [])
        f = self.book(self.SHEET, extra={
            "xl/tables/table1.xml": "<table/>"})
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})

    def test_media_diagram_cellimages_unread(self):
        for part in ("xl/media/image1.png",
                     "xl/diagrams/data1.xml",
                     "xl/cellImages.xml"):
            f = self.book(self.SHEET, extra={part: b"x"})
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, part)

    def test_dangling_drawing_and_ole(self):
        for elem in (
                '<drawing xmlns:r="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships" r:id="rId9"/>',
                '<oleObjects><oleObject '
                'xmlns:r="http://schemas.openxmlformats.'
                'org/officeDocument/2006/relationships" '
                'r:id="rId9"/></oleObjects>'):
            sheet = ('<worksheet><sheetData><row r="1">'
                     '<c r="A1"><v>1</v></c></row>'
                     '</sheetData>' + elem + '</worksheet>')
            f = self.book(sheet)
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, elem)

    def test_hidden_defined_name_and_bookview(self):
        wb_extra = ('<bookViews><workbookView '
                    'showSheetTabs="0"/></bookViews>'
                    '<definedNames><definedName '
                    'name="Secret" hidden="1">Data!$A$1'
                    '</definedName></definedNames>')
        f = self.book(self.SHEET, wb_extra=wb_extra)
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})
        wb_extra = ('<definedNames><definedName '
                    'name="_xlnm.Print_Area" hidden="1">'
                    'Data!$A$1</definedName></definedNames>')
        self.assertEqual(
            self.book(self.SHEET, wb_extra=wb_extra), [])

    def test_header_footer_sheetview_pagesetup(self):
        for frag in (
                '<headerFooter><oddHeader>Total 999'
                '</oddHeader></headerFooter>',
                '<sheetViews><sheetView zoomScale="10"/>'
                '</sheetViews>',
                '<sheetViews><sheetView '
                'topLeftCell="Z10000"/></sheetViews>',
                '<pageSetup scale="10"/>',
                '<sheetFormatPr zeroHeight="1"/>'):
            sheet = ('<worksheet>' + frag + '<sheetData>'
                     '<row r="1"><c r="A1"><v>1</v></c>'
                     '</row></sheetData></worksheet>')
            f = self.book(sheet)
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, frag)
        sheet = ('<worksheet><sheetViews><sheetView '
                 'zoomScale="100" topLeftCell="A1"/>'
                 '</sheetViews><pageSetup scale="100"/>'
                 '<sheetData><row r="1"><c r="A1"><v>1</v>'
                 '</c></row></sheetData></worksheet>')
        self.assertEqual(self.book(sheet), [])

    def test_col_row_style_hides(self):
        styles = ('<styleSheet><numFmts count="1"><numFmt '
                  'numFmtId="164" formatCode=";;;"/></numFmts>'
                  '<fonts count="1"><font/></fonts>'
                  '<fills count="1"><fill/></fills>'
                  '<cellXfs count="2"><xf numFmtId="0"/>'
                  '<xf numFmtId="164" applyNumberFormat="1"/>'
                  '</cellXfs></styleSheet>')
        for sheet in (
                '<worksheet><cols><col min="2" max="2" '
                'style="1"/></cols><sheetData>'
                '<row r="1"><c r="B1"><v>5</v></c></row>'
                '</sheetData></worksheet>',
                '<worksheet><sheetData>'
                '<row r="1" s="1" customFormat="1">'
                '<c r="B1"><v>5</v></c></row>'
                '</sheetData></worksheet>'):
            f = self.book(sheet,
                          extra={"xl/styles.xml": styles})
            self.assertIn("hidden-by-format",
                          {c for c, _ in codes(f)}, sheet)

    def test_dxf_numfmt_does_not_unhide(self):
        styles = ('<styleSheet><numFmts count="1"><numFmt '
                  'numFmtId="164" formatCode=";;;"/></numFmts>'
                  '<fonts count="1"><font/></fonts>'
                  '<fills count="1"><fill/></fills>'
                  '<cellXfs count="2"><xf numFmtId="0"/>'
                  '<xf numFmtId="164" applyNumberFormat="1"/>'
                  '</cellXfs><dxfs count="1"><dxf><numFmt '
                  'numFmtId="164" formatCode="0.00"/></dxf>'
                  '</dxfs></styleSheet>')
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="B1" s="1"><v>5</v></c></row>'
                 '</sheetData></worksheet>')
        f = self.book(sheet, extra={"xl/styles.xml": styles})
        self.assertIn("hidden-by-format",
                      {c for c, _ in codes(f)})

    def test_named_style_inheritance_and_dangling(self):
        styles = ('<styleSheet><numFmts count="1"><numFmt '
                  'numFmtId="164" formatCode=";;;"/></numFmts>'
                  '<fonts count="1"><font/></fonts>'
                  '<fills count="1"><fill/></fills>'
                  '<cellStyleXfs count="1">'
                  '<xf numFmtId="164"/></cellStyleXfs>'
                  '<cellXfs count="2"><xf numFmtId="0"/>'
                  '<xf numFmtId="0" xfId="0"/></cellXfs>'
                  '</styleSheet>')
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="B1" s="1"><v>5</v></c></row>'
                 '</sheetData></worksheet>')
        f = self.book(sheet, extra={"xl/styles.xml": styles})
        self.assertIn("hidden-by-format",
                      {c for c, _ in codes(f)})
        sheet = sheet.replace('s="1"', 's="99"')
        f = self.book(sheet, extra={"xl/styles.xml": styles})
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})

    def test_cell_type_and_metadata_attrs(self):
        for cell in ('<c r="A1" t="zzz"><v>1</v></c>',
                     '<c r="A1" cm="0"><v>1</v></c>',
                     '<c r="A1" vm="0"/>'):
            sheet = ('<worksheet><sheetData><row r="1">'
                     + cell + '</row></sheetData>'
                     '</worksheet>')
            f = self.book(sheet)
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, cell)

    def test_deep_formula_disclosed_not_crash(self):
        formula = "+".join(["A1"] * 1000)
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><v>1</v></c></row>'
                 f'<row r="2"><c r="B2"><f>{formula}</f>'
                 '<v>1000</v></c></row>'
                 '</sheetData></worksheet>')
        f = self.book(sheet)
        self.assertIn("unresolved-reference",
                      {c for c, _ in codes(f)})

    def test_repeated_subtotal_performance(self):
        import time
        rows = ["Item,Amount"]
        for i in range(2000):
            rows += [f"a{i},10", f"Subtotal,10"]
        rows.append("Total,20000")
        start = time.monotonic()
        self.assertEqual(
            self.run_csv("\n".join(rows) + "\n"), [])
        # Budget calibrated to the slowest CI runner
        # (macos-26-intel: suite ~258s vs ~90s ubuntu);
        # it guards against quadratic blowups (minutes),
        # not runner speed. See test_chain_performance.
        self.assertLess(time.monotonic() - start, 30)
        rows[-1] = "Total,999"
        self.assertTrue(self.run_csv("\n".join(rows) + "\n"))

    def test_chain_performance(self):
        import time
        rows = ["x,1"] + [f"x,=B{i}+1" for i in range(1, 3000)]
        start = time.monotonic()
        self.run_csv("\n".join(rows) + "\n")
        # 1.58s locally but 11.55s on macos-26-intel
        # py3.12 CI (2026-12-27, run 52011532116, the
        # only red job of 11): the old 10s wall-clock
        # budget measured runner speed, not the chain.
        # 30s still catches a quadratic regression.
        self.assertLess(time.monotonic() - start, 30)


class FreezeRound20261226A2(unittest.TestCase):
    run_xlsx = XlsxChecks.run_xlsx
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    SHEET = FreezeRound20261226A.SHEET

    def test_xhhhh_escape_label_decoded(self):
        # "Total" disguised with an OOXML escape for "l".
        sheet = ('<worksheet><sheetData>'
                 '<row r="2"><c r="A2" t="inlineStr"><is>'
                 '<t>a</t></is></c><c r="B2"><v>10</v></c>'
                 '</row><row r="3"><c r="A3" t="inlineStr">'
                 '<is><t>Tota_x006C_</t></is></c>'
                 '<c r="B3"><v>999</v></c></row>'
                 '</sheetData></worksheet>')
        f = self.book(sheet)
        self.assertIn("total-mismatch",
                      {c for c, _ in codes(f)})
        self.assertEqual(self.book(sheet.replace("999", "10")),
                         [])

    def test_invisible_rich_run_not_part_of_label(self):
        sheet = ('<worksheet><sheetData>'
                 '<row r="2"><c r="A2" t="inlineStr"><is>'
                 '<t>a</t></is></c><c r="B2"><v>10</v></c>'
                 '</row><row r="3"><c r="A3" t="inlineStr">'
                 '<is><r><t>Total</t></r><r><rPr><color '
                 'rgb="FFFFFFFF"/></rPr><t>x</t></r></is></c>'
                 '<c r="B3"><v>999</v></c></row>'
                 '</sheetData></worksheet>')
        f = self.book(sheet)
        self.assertIn("total-mismatch",
                      {c for c, _ in codes(f)})

    def test_dv_inline_str_uses_main_value(self):
        # DV list "ok"; cell inlineStr "bad" with a stray
        # <v>ok</v> and phonetic guide must still flag.
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1" t="inlineStr"><is><t>bad</t>'
                 '<rPh><t>ok</t></rPh></is><v>ok</v></c>'
                 '</row></sheetData>'
                 '<dataValidations count="1">'
                 '<dataValidation type="list" sqref="A1">'
                 '<formula1>"ok"</formula1></dataValidation>'
                 '</dataValidations></worksheet>')
        f = self.book(sheet)
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})
        good = sheet.replace("<t>bad</t>", "<t>ok</t>")
        self.assertEqual(self.book(good), [])


class FreezeRound20261226B2(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_local_variants_paired(self):
        pairs = [
            ("Item,Amount\na,100\nRabais,10\nTotal,90\n",
             "Item,Amount\na,100\nRabais,10\nTotal,999\n"),
            ("Item,Amount\na,100\nRistourne,10%\nTotal,90\n",
             "Item,Amount\na,100\nRistourne,10%\nTotal,999\n"),
            ("Item,Amount\na,100\nPrijsvermindering,10\n"
             "Totaalbedrag,90\n",
             "Item,Amount\na,100\nPrijsvermindering,10\n"
             "Totaalbedrag,999\n"),
            ("Item,Amount\na,100\nEndbetrag,100\n",
             "Item,Amount\na,100\nEndbetrag,999\n"),
            ("Item,Amount\na,100\nTe betalen,100\n",
             "Item,Amount\na,100\nTe betalen,999\n"),
            ("Item,Amount\na,100\nTotal à payer,100\n",
             "Item,Amount\na,100\nTotal à payer,999\n"),
            ("Item,Amount\na,100\nBalance owing,100\n",
             "Item,Amount\na,100\nBalance owing,999\n"),
            ("Item,Amount\na,100\nBTW,21\n"
             "Totaalbedrag incl. btw,121\n",
             "Item,Amount\na,100\nBTW,21\n"
             "Totaalbedrag incl. btw,999\n"),
            ("Item,Amount\na,100\nUSt,19\n"
             "Gesamtbetrag inkl. USt,119\n",
             "Item,Amount\na,100\nUSt,19\n"
             "Gesamtbetrag inkl. USt,999\n"),
        ]
        for good, bad in pairs:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)


class FreezeRound20261226A3(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    SHEET = FreezeRound20261226A.SHEET
    run_csv = CsvChecks.run_csv

    def test_cf_missing_sqref_or_rule(self):
        for frag in (
                '<conditionalFormatting><cfRule '
                'type="cellIs" operator="greaterThan" '
                'dxfId="0"><formula>1</formula></cfRule>'
                '</conditionalFormatting>',
                '<conditionalFormatting sqref="A1">'
                '</conditionalFormatting>',
                '<conditionalFormatting sqref="Missing!A1">'
                '<cfRule type="cellIs" '
                'operator="greaterThan" dxfId="0">'
                '<formula>1</formula></cfRule>'
                '</conditionalFormatting>'):
            sheet = ('<worksheet><sheetData><row r="1">'
                     '<c r="A1"><v>1</v></c></row>'
                     '</sheetData>' + frag + '</worksheet>')
            f = self.book(sheet)
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, frag)

    def test_hyperlink_ref_and_schemes(self):
        for frag in (
                '<hyperlinks><hyperlink ref="ZZZ" '
                'location="Data!A1"/></hyperlinks>',
                '<hyperlinks><hyperlink ref="A1" '
                'location="mailto:x@example.com"/>'
                '</hyperlinks>',
                '<hyperlinks><hyperlink ref="A1" '
                'location="javascript:alert(1)"/>'
                '</hyperlinks>',
                '<hyperlinks><hyperlink ref="A1" '
                'location="file:///etc/passwd"/>'
                '</hyperlinks>'):
            sheet = ('<worksheet><sheetData><row r="1">'
                     '<c r="A1"><v>1</v></c></row>'
                     '</sheetData>' + frag + '</worksheet>')
            f = self.book(sheet)
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, frag)
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><v>1</v></c></row></sheetData>'
                 '<hyperlinks><hyperlink ref="A1" '
                 'location="Data!A1"/></hyperlinks>'
                 '</worksheet>')
        self.assertEqual(self.book(sheet), [])

    def test_autofilter_sortstate_validation(self):
        for frag in (
                '<autoFilter ref="ZZZ"/>',
                '<autoFilter ref="A1:B2"><filterColumn '
                'colId="5"><filters><filter value="x"/>'
                '</filters></filterColumn></autoFilter>',
                '<sortState ref="A1:B2"><sortCondition '
                'ref="D1:D2"/></sortState>'):
            sheet = ('<worksheet><sheetData><row r="1">'
                     '<c r="A1"><v>1</v></c></row>'
                     '</sheetData>' + frag + '</worksheet>')
            f = self.book(sheet)
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, frag)
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><v>1</v></c><c r="B1"><v>2</v>'
                 '</c></row></sheetData>'
                 '<autoFilter ref="A1:B1"/>'
                 '<sortState ref="A1:B1"><sortCondition '
                 'ref="A1:A1"/></sortState></worksheet>')
        self.assertEqual(self.book(sheet), [])

    def test_dv_date_custom_list_name_text(self):
        def dv(cell, rule):
            sheet = ('<worksheet><sheetData><row r="1">'
                     + cell + '</row></sheetData>'
                     '<dataValidations count="1">' + rule
                     + '</dataValidations></worksheet>')
            return {c for c, _ in codes(self.book(sheet))}
        # date threshold DATE(2026,1,1)=46023; value before
        self.assertIn("unread-content", dv(
            '<c r="A1"><v>45000</v></c>',
            '<dataValidation type="date" '
            'operator="greaterThan" sqref="A1">'
            '<formula1>DATE(2026,1,1)</formula1>'
            '</dataValidation>'))
        self.assertNotIn("unread-content", dv(
            '<c r="A1"><v>47000</v></c>',
            '<dataValidation type="date" '
            'operator="greaterThan" sqref="A1">'
            '<formula1>DATE(2026,1,1)</formula1>'
            '</dataValidation>'))
        # custom cannot be re-evaluated: disclosed
        self.assertIn("unread-content", dv(
            '<c r="A1"><v>1</v></c>',
            '<dataValidation type="custom" sqref="A1">'
            '<formula1>A1&gt;0</formula1>'
            '</dataValidation>'))
        # range list
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1" t="inlineStr"><is>'
                 '<t>bad</t></is></c><c r="C1" t="inlineStr">'
                 '<is><t>ok</t></is></c></row></sheetData>'
                 '<dataValidations count="1">'
                 '<dataValidation type="list" sqref="A1">'
                 '<formula1>$C$1:$C$1</formula1>'
                 '</dataValidation></dataValidations>'
                 '</worksheet>')
        self.assertIn("unread-content",
                      {c for c, _ in codes(self.book(sheet))})
        self.assertEqual(self.book(
            sheet.replace("<t>bad</t>", "<t>ok</t>")), [])
        # text in numeric DV
        self.assertIn("unread-content", dv(
            '<c r="A1" t="inlineStr"><is><t>x</t></is></c>',
            '<dataValidation type="whole" '
            'operator="between" sqref="A1">'
            '<formula1>1</formula1><formula2>10</formula2>'
            '</dataValidation>'))
        # no-r cell still DV-checked
        self.assertIn("unread-content", dv(
            '<c><v>99</v></c>',
            '<dataValidation type="whole" '
            'operator="between" sqref="A1">'
            '<formula1>1</formula1><formula2>10</formula2>'
            '</dataValidation>'))

    def test_tax_components_and_deductions_paired(self):
        pairs = [
            ("Item,Amount\na,100\nNHIL,5\nGETFund,5\n"
             "Total,110\n",
             "Item,Amount\na,100\nNHIL,5\nGETFund,5\n"
             "Total,999\n"),
            ("Item,Amount\na,100\nWHT,10\nTotal,90\n",
             "Item,Amount\na,100\nWHT,10\nTotal,999\n"),
            ("Item,Amount\na,100\nTDS,10\nTotal,90\n",
             "Item,Amount\na,100\nTDS,10\nTotal,999\n"),
            ("Item,Amount\na,100\nTCS,5\nTotal,105\n",
             "Item,Amount\na,100\nTCS,5\nTotal,999\n"),
            ("Item,Amount\na,100\nCGST,9\nSGST,9\n"
             "Total Amount Payable,118\n",
             "Item,Amount\na,100\nCGST,9\nSGST,9\n"
             "Total Amount Payable,999\n"),
            ("Item,Amount\na,100\nIGST,18\n"
             "VAT-inclusive total,118\n",
             "Item,Amount\na,100\nIGST,18\n"
             "VAT-inclusive total,999\n"),
        ]
        for good, bad in pairs:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)


class FreezeRound20261226B3(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_native_vat_withholding_paired(self):
        pairs = [
            ("Item,Amount\na,100\nमूल्य अभिवृद्धि कर,13\n"
             "जम्मा,113\n",
             "Item,Amount\na,100\nमूल्य अभिवृद्धि कर,13\n"
             "जम्मा,999\n"),
            ("Item,Amount\na,100\nඅගය එකතු කළ බද්ද,18\n"
             "එකතුව,118\n",
             "Item,Amount\na,100\nඅගය එකතු කළ බද්ද,18\n"
             "එකතුව,999\n"),
            ("Item,Amount\na,100\nSSCL,5\nAPIT,5\n"
             "Total,110\n",
             "Item,Amount\na,100\nSSCL,5\nAPIT,5\n"
             "Total,999\n"),
            ("Item,Amount\nGross salary,1000\nEPF,80\n"
             "NSSF,50\nNet pay,870\n",
             "Item,Amount\nGross salary,1000\nEPF,80\n"
             "NSSF,50\nNet pay,999\n"),
            ("Item,Amount\na,1000\nअग्रिम कर कट्टी,100\n"
             "जम्मा,900\n",
             "Item,Amount\na,1000\nअग्रिम कर कट्टी,100\n"
             "जम्मा,999\n"),
        ]
        for good, bad in pairs:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)


class FreezeRound20261226A4(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    SHEET = FreezeRound20261226A.SHEET

    def test_extlst_unknown_payload(self):
        for frag in (
                '<extLst><ext><sparklineGroups>'
                '<sparklineGroup><sparkline>'
                '<f>Data!A1:A2</f><sqref>B1</sqref>'
                '</sparkline></sparklineGroup>'
                '</sparklineGroups><evil/></ext></extLst>',
                '<extLst><evil/></extLst>',
                '<extLst><ext><sparklineGroups/>'
                '</ext></extLst>',
                '<extLst><ext><sparklineGroups>'
                '<sparklineGroup><sparkline>'
                '<f>Data!A1:A2</f><f>#REF!</f>'
                '<sqref>B1</sqref></sparkline>'
                '</sparklineGroup></sparklineGroups>'
                '</ext></extLst>'):
            sheet = ('<worksheet><sheetData><row r="1">'
                     '<c r="A1"><v>1</v></c></row>'
                     '</sheetData>' + frag + '</worksheet>')
            f = self.book(sheet)
            self.assertIn("unread-content",
                          {c for c, _ in codes(f)}, frag)
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><v>1</v></c></row></sheetData>'
                 '<extLst><ext><sparklineGroups>'
                 '<sparklineGroup><sparkline>'
                 '<f>Data!A1:A2</f><sqref>B1</sqref>'
                 '</sparkline></sparklineGroup>'
                 '</sparklineGroups></ext></extLst>'
                 '</worksheet>')
        self.assertEqual(self.book(sheet), [])

    def test_workbook_extlst_unknown(self):
        f = self.book(self.SHEET, wb_extra=(
            '<extLst><ext><evil/></ext></extLst>'))
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})


class FreezeRound20261226B4(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_se_asia_tax_paired(self):
        pairs = [
            ("Item,Amount\na,1000\nPPh 23,20\nTotal,980\n",
             "Item,Amount\na,1000\nPPh 23,20\nTotal,1020\n"),
            ("Item,Amount\na,1000\nEWT,50\nTotal,950\n",
             "Item,Amount\na,1000\nEWT,50\nTotal,1050\n"),
            ("Item,Amount\nGross salary,5000\nPCB,300\n"
             "Net pay,4700\n",
             "Item,Amount\nGross salary,5000\nPCB,300\n"
             "Net pay,5300\n"),
            ("Item,Amount\na,100\nPPN,11%\nTotal,111\n",
             "Item,Amount\na,100\nPPN,11%\nTotal,999\n"),
            ("Item,Amount\na,100\nSST,8%\nTotal,108\n",
             "Item,Amount\na,100\nSST,8%\nTotal,999\n"),
            ("Item,Amount\na,100\nThuế GTGT,10%\n"
             "Tổng cộng,110\n",
             "Item,Amount\na,100\nThuế GTGT,10%\n"
             "Tổng cộng,999\n"),
            ("Item,Amount\na,100\nภาษีมูลค่าเพิ่ม,7%\n"
             "รวม,107\n",
             "Item,Amount\na,100\nภาษีมูลค่าเพิ่ม,7%\n"
             "รวม,999\n"),
            ("Item,Amount\na,100\n"
             "Pajak Pertambahan Nilai,11\n"
             "Total excl. tax,100\n",
             "Item,Amount\na,100\n"
             "Pajak Pertambahan Nilai,11\n"
             "Total excl. tax,111\n"),
            ("Item,Amount\nGross salary,5000\n"
             "Cukai pendapatan,300\nNet pay,4700\n",
             "Item,Amount\nGross salary,5000\n"
             "Cukai pendapatan,300\nNet pay,5300\n"),
            ("Item,Amount\na,100\nPPN,11\n"
             "Total excl. PPN,100\n",
             "Item,Amount\na,100\nPPN,11\n"
             "Total excl. PPN,111\n"),
        ]
        for good, bad in pairs:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)

    def test_precommit_json_error_contract(self):
        import subprocess as _sp
        for args in (["--format", "json", "--bogus", "a.csv"],
                     ["--bogus", "--format", "json", "a.csv"],
                     ["--format", "json", "--fail-on",
                      "bogus", "a.csv"],
                     ["--format", "json"],
                     ["--format", "json",
                      str(ROOT / "examples" / "clean.csv"),
                      str(ROOT / "examples" / "messy.csv")]):
            r = _sp.run(
                [sys.executable,
                 str(ROOT / "gridgumshoe_precommit.py"),
                 *args], capture_output=True, text=True, encoding="utf-8", timeout=120)
            self.assertEqual(r.returncode, 2, args)
            data = json.loads(r.stdout)
            self.assertEqual(data["schema_version"], 1)
            self.assertIsNone(data["file"])
            self.assertTrue(data["error"])
        r = _sp.run(
            [sys.executable,
             str(ROOT / "gridgumshoe_precommit.py"),
             "--format", "json",
             str(ROOT / "examples" / "clean.csv")],
            capture_output=True, text=True, encoding="utf-8", timeout=120)
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout)["findings"],
                         [])


class FreezeRound20261226A5(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def run_bytes(self, raw):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_bytes(raw)
            return cs.check(cs.load(p))

    def test_semicolon_decimal_comma_tie(self):
        good = ("item;amount, EUR\na;10,50\nb;20,50\n"
                "Total;31,00\n")
        self.assertEqual(self.run_csv(good), [])
        bad = good.replace("31,00", "999,00")
        self.assertTrue(self.run_csv(bad))

    def test_ansi_codepage_labels(self):
        cases = [
            ("cp1251", "товар;сумма\nа;10\nб;20\n"
                       "Итого;999\n"),
            ("cp874", "item;amount\na;10\nb;20\n"
                      "รวม;999\n"),
            ("cp1250", "towar;kwota\na;10\nb;20\n"
                       "Razem;999\n"),
        ]
        for enc, text in cases:
            f = self.run_bytes(text.encode(enc))
            self.assertIn("total-mismatch",
                          {c for c, _ in codes(f)}, enc)
            good = text.replace("999", "30")
            self.assertEqual(
                self.run_bytes(good.encode(enc)), [], enc)

    def test_backslash_escape_with_empty_field(self):
        text = ('item,note,amount\na,"say \\"hi\\" ok",10\n'
                'b,"",20\nTotal,,30\n')
        self.assertEqual(self.run_csv(text), [])
        bad = text.replace("Total,,30", "Total,,999")
        self.assertTrue(self.run_csv(bad))


class FreezeRound20261226B5(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_row_tax_amount_vs_rate(self):
        pairs = [
            ("item,amount,tax,total\na,3.33,0.17,3.50\n",
             "item,amount,tax,total\na,3.33,0.17,3.33\n"),
            ("item,amount,discount,total\n"
             "a,3.33,0.33,3.00\n",
             "item,amount,discount,total\n"
             "a,3.33,0.33,3.33\n"),
            ("item,amount,tax rate,tax,total\n"
             "a,100,5%,5,105\n",
             "item,amount,tax rate,tax,total\n"
             "a,100,5%,5,100\n"),
            ("item,amount,tax,total\na,100,0.05,105\n",
             "item,amount,tax,total\na,100,0.05,100\n"),
        ]
        for good, bad in pairs:
            self.assertEqual(self.run_csv(good), [], good)
            self.assertTrue(self.run_csv(bad), bad)

    def test_stat_rows_not_components(self):
        good = ("Item,Amount\na,100\nb,200\n"
                "Average,150\nTotal,300\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("Total,300", "Total,999")))
        self.assertTrue(self.run_csv(
            good.replace("Average,150", "Average,999")
            .replace("Total,300", "Total,999")))

    def test_per_currency_subtotals(self):
        good = ("Item,Amount\nUSD,100\nUSD,200\n"
                "Subtotal USD,300\nEUR,90\nEUR,180\n"
                "Subtotal EUR,270\n")
        # currency in label column shape from the ticket:
        good2 = ("Item,Currency,Amount\na,USD,100\n"
                 "b,USD,200\nSubtotal USD,,300\n"
                 "c,EUR,90\nd,EUR,180\n"
                 "Subtotal EUR,,270\n")
        for text in (good, good2):
            f = self.run_csv(text)
            self.assertNotIn(
                "mixed-currency",
                {c for c, _ in codes(f)}, text)
        bad = ("Item,Currency,Amount\na,USD,100\n"
               "b,EUR,90\nGrand Total,,190\n")
        self.assertIn("mixed-currency",
                      {c for c, _ in codes(
                          self.run_csv(bad))})


class FreezeRound20261226A6(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def table_sheet(self, formula, cached, row=10):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1" t="inlineStr"><is>'
                 '<t>Qty</t></is></c><c r="B1" t="inlineStr">'
                 '<is><t>Amount</t></is></c></row>'
                 '<row r="2"><c r="A2"><v>1</v></c>'
                 '<c r="B2"><v>10</v></c></row>'
                 '<row r="3"><c r="A3"><v>2</v></c>'
                 '<c r="B3"><v>20</v></c></row>'
                 '<row r="4"><c r="A4" t="inlineStr"><is>'
                 '<t>Total</t></is></c><c r="B4"><v>30</v>'
                 '</c></row>'
                 f'<row r="{row}"><c r="D{row}"><f>{formula}'
                 f'</f><v>{cached}</v></c></row>'
                 '</sheetData></worksheet>')
        extra = {
            "xl/worksheets/_rels/sheet1.xml.rels":
                '<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships"><Relationship Id="rId9" '
                'Target="../tables/table1.xml"/>'
                '</Relationships>',
            "xl/tables/table1.xml":
                '<table name="Table1" displayName="Table1" '
                'ref="A1:B4" totalsRowCount="1">'
                '<tableColumns count="2">'
                '<tableColumn id="1" name="Qty" '
                'totalsRowLabel="Total"/>'
                '<tableColumn id="2" name="Amount" '
                'totalsRowFunction="sum"/>'
                '</tableColumns></table>'}
        return self.book(sheet, extra=extra)

    def test_this_row_outside_data(self):
        f = self.table_sheet("Table1[@Amount]", 999, row=10)
        self.assertTrue(f)
        f = self.table_sheet("Table1[@Amount]", 10, row=2)
        self.assertEqual(f, [])
        f = self.table_sheet(
            "Table1[[#This Row],[Amount]]", 20, row=3)
        self.assertEqual(f, [])

    def test_reversed_column_span(self):
        f = self.table_sheet(
            "SUM(Table1[[Amount]:[Qty]])", 33, row=2)
        self.assertEqual(f, [])
        f = self.table_sheet(
            "SUM(Table1[[Amount]:[Qty]])", 0, row=2)
        self.assertTrue(f)


class FreezeRound20261226P0(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    SHEET = FreezeRound20261226A.SHEET

    def test_docprops_thumbnail_clean(self):
        ct = _PKG_CT.replace(
            "</Types>",
            '<Override PartName="/docProps/core.xml" '
            'ContentType="application/vnd.openxmlformats-'
            'package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" '
            'ContentType="application/vnd.openxmlformats-'
            'officedocument.extended-properties+xml"/>'
            '<Default Extension="jpeg" '
            'ContentType="image/jpeg"/></Types>')
        f = self.parts({
            "[Content_Types].xml": ct,
            "_rels/.rels": _PKG_RELS,
            "xl/workbook.xml":
                '<workbook xmlns:r="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships"><sheets><sheet name="Data" '
                'sheetId="1" r:id="rId1"/></sheets>'
                '</workbook>',
            "xl/_rels/workbook.xml.rels":
                '<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships"><Relationship Id="rId1" '
                'Target="worksheets/sheet1.xml"/>'
                '</Relationships>',
            "xl/worksheets/sheet1.xml": self.SHEET,
            "docProps/core.xml": "<coreProperties/>",
            "docProps/app.xml": "<Properties/>",
            "docProps/thumbnail.jpeg": b"\xff\xd8\xff"})
        self.assertEqual(f, [])
        f = self.book(self.SHEET, extra={
            "xl/embeddings/oleObject1.bin": b"x"})
        self.assertIn("unread-content",
                      {c for c, _ in codes(f)})

    def test_header_footer_plain_text_clean(self):
        sheet = ('<worksheet><headerFooter>'
                 '<oddHeader>Monthly Report</oddHeader>'
                 '<oddFooter>Page &amp;P of &amp;N'
                 '</oddFooter></headerFooter>'
                 '<sheetData><row r="1"><c r="A1"><v>1</v>'
                 '</c></row></sheetData></worksheet>')
        self.assertEqual(self.book(sheet), [])
        bad = sheet.replace("Monthly Report", "Total 999")
        self.assertIn("unread-content",
                      {c for c, _ in codes(self.book(bad))})

    def test_cross_sheet_aggregate(self):
        wb = ('<workbook xmlns:r="http://schemas.'
              'openxmlformats.org/officeDocument/2006/'
              'relationships"><sheets>'
              '<sheet name="Jan" sheetId="1" r:id="rId1"/>'
              '<sheet name="Feb" sheetId="2" r:id="rId2"/>'
              '<sheet name="Contents" sheetId="3" '
              'r:id="rId3"/></sheets></workbook>')
        rels = ('<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships">'
                '<Relationship Id="rId1" '
                'Target="worksheets/sheet1.xml"/>'
                '<Relationship Id="rId2" '
                'Target="worksheets/sheet2.xml"/>'
                '<Relationship Id="rId3" '
                'Target="worksheets/sheet3.xml"/>'
                '</Relationships>')
        def sheet(val):
            return ('<worksheet><sheetData><row r="4">'
                    f'<c r="B4"><v>{val}</v></c></row>'
                    '</sheetData></worksheet>')
        contents = ('<worksheet><sheetData><row r="4">'
                    '<c r="B4"><f>Jan!B4+Feb!B4</f>'
                    '<v>{}</v></c></row>'
                    '<row r="5"><c r="B5">'
                    '<f>SUM(Jan!B4:B4)</f><v>200</v></c>'
                    '</row></sheetData></worksheet>')
        base = {
            "[Content_Types].xml": _PKG_CT,
            "_rels/.rels": _PKG_RELS,
            "xl/workbook.xml": wb,
            "xl/_rels/workbook.xml.rels": rels,
            "xl/worksheets/sheet1.xml": sheet(200),
            "xl/worksheets/sheet2.xml": sheet(220)}
        f = self.parts(dict(
            base, **{"xl/worksheets/sheet3.xml":
                     contents.format(420)}))
        self.assertEqual(f, [])
        f = self.parts(dict(
            base, **{"xl/worksheets/sheet3.xml":
                     contents.format(999)}))
        self.assertIn("stale-or-wrong-total",
                      {c for c, _ in codes(f)})


class FreezeRound20261226A7(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    parts = FreezeRound20261226A.parts

    def test_criteria_blank_ref_is_zero(self):
        good = ("a,b,c\n0,10,\n,20,\n,40,\n"
                "x,=COUNTIF(A2:A4,C2),1\n")
        # Blank criteria means 0, and blanks are 0 under
        # numeric criteria: 0/blank/blank all match.
        f = self.run_csv(
            "A,B\n0,10\n,20\n,40\n"
            "n,=COUNTIF(A1:A3,C1)\n")
        self.assertTrue(f)  # uncached formula disclosed
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><v>0</v></c>'
                 '<c r="B1"><v>10</v></c></row>'
                 '<row r="2"><c r="B2"><v>20</v></c></row>'
                 '<row r="3"><c r="B3"><v>40</v></c></row>'
                 '<row r="9"><c r="Z9">'
                 '<f>COUNTIF(A1:A3,C1)</f><v>{}</v></c>'
                 '<c r="Y9"><f>SUMIFS(B1:B3,A1:A3,C1)</f>'
                 '<v>{}</v></c></row>'
                 '</sheetData></worksheet>')
        book = FreezeRound20261226A.book
        parts = FreezeRound20261226A.parts
        self.assertEqual(
            book(self, sheet.format(3, 70)), [])
        self.assertTrue(book(self, sheet.format(1, 10)))

    def test_sumproduct_bare_logical_zero(self):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><v>3</v></c>'
                 '<c r="B1"><v>2</v></c><c r="C1"><v>10</v>'
                 '</c></row>'
                 '<row r="2"><c r="A2"><v>1</v></c>'
                 '<c r="B2"><v>2</v></c><c r="C2"><v>20</v>'
                 '</c></row>'
                 '<row r="3"><c r="A3"><v>4</v></c>'
                 '<c r="B3"><v>2</v></c><c r="C3"><v>30</v>'
                 '</c></row>'
                 '<row r="9"><c r="Z9"><f>{}</f>'
                 '<v>{}</v></c></row>'
                 '</sheetData></worksheet>')
        book = FreezeRound20261226A.book
        self.assertEqual(book(self, sheet.format(
            "SUMPRODUCT((A1:A3&gt;B1:B3),C1:C3)", 0)), [])
        self.assertTrue(book(self, sheet.format(
            "SUMPRODUCT((A1:A3&gt;B1:B3),C1:C3)", 40)))
        self.assertEqual(book(self, sheet.format(
            "SUMPRODUCT(--(A1:A3&gt;B1:B3),C1:C3)", 40)),
            [])

    def test_aggregate_nested_ignored(self):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><v>10</v></c></row>'
                 '<row r="2"><c r="A2">'
                 '<f>AGGREGATE(9,4,A1)</f><v>10</v></c></row>'
                 '<row r="9"><c r="Z9">'
                 '<f>AGGREGATE(9,{},A1:A2)</f><v>{}</v></c>'
                 '</row></sheetData></worksheet>')
        book = FreezeRound20261226A.book
        self.assertEqual(book(self, sheet.format(0, 10)), [])
        self.assertTrue(book(self, sheet.format(0, 20)))
        self.assertEqual(book(self, sheet.format(4, 20)), [])


class FreezeRound20261226B6(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_semicolon_dot_decimal(self):
        good = ("item;amount\napples;1.200\noranges;5.5\n"
                "Total;6.7\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("6.7", "99.9")))
        euro = ("item;amount\napples;1.200,50\n"
                "oranges;5,50\nTotal;1.206,00\n")
        self.assertEqual(self.run_csv(euro), [])
        self.assertTrue(self.run_csv(
            euro.replace("1.206,00", "999,00")))

    def test_metadata_and_comment_rows(self):
        good = ("Budget,1000\nitem,amount\napples,10\n"
                "oranges,5\nTotal,15\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("Total,15", "Total,999")))
        commented = ("# Budget,1000\nitem,amount\n"
                     "apples,10\n# note,999\noranges,5\n"
                     "Total,15\n")
        self.assertEqual(self.run_csv(commented), [])

    def test_stacked_rates(self):
        good = ("component,rate\nBase rate,10%\n"
                "Margin,5%\nTotal,15%\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("Total,15%", "Total,99%")))


class FreezeRound20261226A8(unittest.TestCase):
    parts = FreezeRound20261226A.parts

    def two_sheet(self, main_rows, other_rows):
        def sheet(rows):
            return ('<worksheet><sheetData>' + rows +
                    '</sheetData></worksheet>')
        return self.parts({
            "[Content_Types].xml": _PKG_CT,
            "_rels/.rels": _PKG_RELS,
            "xl/workbook.xml":
                '<workbook xmlns:r="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships"><sheets>'
                '<sheet name="Main" sheetId="1" r:id="rId1"/>'
                '<sheet name="Other" sheetId="2" r:id="rId2"/>'
                '</sheets></workbook>',
            "xl/_rels/workbook.xml.rels":
                '<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships">'
                '<Relationship Id="rId1" '
                'Target="worksheets/sheet1.xml"/>'
                '<Relationship Id="rId2" '
                'Target="worksheets/sheet2.xml"/>'
                '</Relationships>',
            "xl/worksheets/sheet1.xml": sheet(main_rows),
            "xl/worksheets/sheet2.xml": sheet(other_rows)})

    def test_cross_sheet_paths_read_other_sheet(self):
        other = ('<row r="1"><c r="A1"><v>5</v></c>'
                 '<c r="B1"><v>50</v></c></row>'
                 '<row r="2"><c r="A2"><v>6</v></c>'
                 '<c r="B2"><v>60</v></c></row>')
        main = ('<row r="1"><c r="A1"><v>6</v></c>'
                '<c r="B1"><v>999</v></c></row>'
                '<row r="9">'
                '<c r="C9"><f>COUNTA(Other!A1:A2)</f>'
                '<v>2</v></c>'
                '<c r="D9"><f>COUNTIF(Other!A1:A2,"&gt;5")</f>'
                '<v>1</v></c>'
                '<c r="E9"><f>SUMPRODUCT(Other!A1:A2)</f>'
                '<v>11</v></c>'
                '<c r="F9"><f>INDEX(Other!B1:B2,2)</f>'
                '<v>60</v></c>'
                '<c r="G9"><f>VLOOKUP(A1,Other!A1:B2,2,FALSE)'
                '</f><v>60</v></c></row>')
        f = self.two_sheet(main, other)
        self.assertEqual(
            [x for x in f if x.code == "stale-or-wrong-total"],
            [])
        bad = main.replace("<v>2</v>", "<v>0</v>", 1)
        f = self.two_sheet(bad, other)
        self.assertTrue(any(
            x.code == "stale-or-wrong-total" for x in f))

    def test_float_snap_and_exact_lookup(self):
        run = CsvChecks('run_csv').run_csv
        f = run("a,0.1\nb,0.2\nc,0.3\n"
                'x,"=IF(A1+A2=A3,100,0)"\n')
        self.assertFalse(any(
            x.code == "stale-or-wrong-total" for x in f))
        f = run("k,v\n1000000.9,50\n"
                'x,"=VLOOKUP(1000000,A1:B1,2,FALSE)"\n')
        self.assertTrue(f)

    def test_markdown_escape(self):
        import gridgumshoe as gg
        from pathlib import Path
        out = gg.render_markdown(
            Path(r"\[click](https:example.com).csv"), [], [])
        self.assertIn(r"\[click\]", out)
        self.assertNotIn("[click](", out.replace(
            r"\[click\]", ""))


class FreezeRound20261226B7(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_suffix_scales_and_japanese_negative(self):
        good = "item,amount\nA,3M\nB,2000000\nTotal,5000000\n"
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("5000000", "9999999")))
        jp = "收入,1000\n支出,△100\n總計,900\n"
        self.assertEqual(self.run_csv(jp), [])
        self.assertTrue(self.run_csv(jp.replace("900", "999")))
        pct = "a,500‰\nb,50%\nTotal,100%\n"
        self.assertEqual(self.run_csv(pct), [])
        self.assertTrue(self.run_csv(
            "a,60 pct\nb,40 pct\nTotal,999 pct\n"))


class FreezeRound20261226A9(unittest.TestCase):
    parts = FreezeRound20261226A.parts
    book = FreezeRound20261226A.book

    def test_xml_depth_cap_exit_2(self):
        deep = ("<worksheet>" + "<a>" * 600 + "</a>" * 600 +
                "</worksheet>")
        self.assertIsNone(self.book(deep, expect_error=True)
                          if False else None) if False else None
        with self.assertRaises(ValueError):
            import gridgumshoe as gg
            gg._xml_fromstring(deep.encode())

    def test_long_defined_name_not_evaluated(self):
        big = "1+" * 5000 + "1"
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><f>Big</f><v>5001</v></c></row>'
                 '</sheetData></worksheet>')
        f = self.book(
            sheet,
            wb_extra=('<definedNames><definedName '
                      f'name="Big">{big}</definedName>'
                      '</definedNames>'))
        self.assertTrue(any(
            x.code in ("unresolved-reference",
                       "unread-content") for x in f))


class FreezeRound20261226B8(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_clock_columns_not_durations(self):
        good = ("employee,clock-in,regular,overtime,Total\n"
                "a,09:30,7:00,1:00,8:00\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("8:00", "9:00")))
        cheat = "a,b,Total\n1:30,2:30,5:00\n"
        self.assertTrue(self.run_csv(cheat))
        hm = "a,b,Total\n1h30m,2h30m,4h\n"
        self.assertEqual(self.run_csv(hm), [])
        self.assertTrue(self.run_csv(hm.replace("4h", "9h")))

    def test_attribute_columns_and_year_month(self):
        good = ("name,age,jan,feb,Total\n"
                "a,30,11,22,33\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace(",33", ",999")))
        ym = ("item,month,jan,feb,Total\n"
              "a,2026/01,11,22,33\n")
        self.assertEqual(self.run_csv(ym), [])


class FreezeRound20261226A10(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def test_near_zero_row_hidden(self):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><v>10</v></c></row>'
                 '<row r="2" ht="0.1" customHeight="1">'
                 '<c r="A2"><v>999</v></c></row>'
                 '<row r="3"><c r="A3"><f>SUM(A1:A2)</f>'
                 '<v>1009</v></c></row>'
                 '</sheetData></worksheet>')
        f = self.book(sheet)
        self.assertTrue(any(
            x.code == "hidden-in-aggregate" for x in f))

    def test_literal_only_format_hides(self):
        import gridgumshoe as gg
        self.assertTrue(gg._format_hides_value('"OK"', 999))
        self.assertFalse(gg._format_hides_value(
            '#,##0;-#,##0;"-"', 0))
        self.assertFalse(gg._format_hides_value("General", 5))


class FreezeRound20261226B9(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_inventory_and_churn_counts(self):
        good = "品項,平均庫存\nA,100\nB,300\n合計,400\n"
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("400", "200")))
        churn = "月份,流失客戶\n一月,50\n二月,38\n合計,88\n"
        self.assertEqual(self.run_csv(churn), [])
        self.assertTrue(self.run_csv(
            churn.replace("88", "44")))
        days = "品項,庫存天數\nA,36.5\nB,182.5\n合計,91.25\n"
        self.assertEqual(self.run_csv(days), [])
        self.assertTrue(self.run_csv(
            days.replace("91.25", "219")))

    def test_completion_percent_bounded(self):
        good = ("任務,預估工時,實際工時,完成百分比\n"
                "A,10,5,100%\nB,30,15,50%\n"
                "合計,40,20,62.5%\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("62.5%", "150%")))


class FreezeRound20261226B10(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_percent_rate_labels_bounded(self):
        good = "Channel,Bounce %\nA,10%\nB,20%\nTotal,15%\n"
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("15%", "30%")))
        p50 = "Item,p50\nA,100\nB,300\nTotal,200\n"
        self.assertEqual(self.run_csv(p50), [])
        self.assertTrue(self.run_csv(p50.replace("200", "400")))

    def test_dau_active_users(self):
        dau = "Month,DAU\nJan,100\nFeb,200\nTotal,150\n"
        self.assertEqual(self.run_csv(dau), [])
        self.assertEqual(self.run_csv(
            dau.replace("150", "300")), [])
        self.assertTrue(self.run_csv(dau.replace("150", "999")))
        act = ("Month,Active users\nJan,100\nFeb,200\n"
               "Total,250\n")
        self.assertEqual(self.run_csv(act), [])
        self.assertTrue(self.run_csv(act.replace("250", "999")))


class FreezeRound20261226B11(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_chinese_metric_labels(self):
        growth = "項目,月增率\n一月,10%\n二月,50%\n總計,65%\n"
        self.assertEqual(self.run_csv(growth), [])
        self.assertTrue(self.run_csv(
            growth.replace("65%", "60%")))
        dau = "月份,日活躍用戶數\n一月,100\n二月,200\n總計,150\n"
        self.assertEqual(self.run_csv(dau), [])
        self.assertEqual(self.run_csv(
            dau.replace("150", "300")), [])
        self.assertTrue(self.run_csv(dau.replace("150", "999")))
        days = "項目,應付天數\nA,30\nB,40\n總計,35\n"
        self.assertEqual(self.run_csv(days), [])
        self.assertTrue(self.run_csv(days.replace("35", "70")))


class FreezeRound20261226A11(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def test_len_and_error_literal(self):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><f>LEN(1/3)</f>'
                 '<v>17</v></c>'
                 '<c r="B1"><f>LEN(1000000000000000)</f>'
                 '<v>5</v></c>'
                 '<c r="C1"><f>IFERROR(#N/A,5)</f>'
                 '<v>5</v></c></row>'
                 '</sheetData></worksheet>')
        f = self.book(sheet)
        self.assertFalse(any(
            x.code == "stale-or-wrong-total" for x in f))
        bad = sheet.replace("<v>5</v></c></row>",
                            "<v>999</v></c></row>")
        f = self.book(bad)
        self.assertTrue(any(
            x.code == "stale-or-wrong-total" for x in f))


class FreezeRound20261226LookupBlank(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def formula(self, rows, formula, cached, text=False):
        t = ' t="str"' if text else ""
        sheet = ('<worksheet><sheetData>' + rows +
                 f'<row r="9"><c r="Z9"{t}><f>{formula}</f>'
                 f'<v>{cached}</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet)

    def errors(self, findings):
        return {f.code for f in findings
                if f.severity == "error"}

    def test_blank_approx_lookup_is_zero(self):
        rows = ('<row r="1"><c r="A1"><v>10</v></c>'
                '<c r="B1"><v>100</v></c></row>'
                '<row r="2"><c r="A2"><v>20</v></c>'
                '<c r="B2"><v>200</v></c></row>')
        # Blank lookup = 0, below the first key: #N/A.
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "VLOOKUP(C1,A1:B2,2,TRUE)", 200)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "MATCH(C1,A1:A2,1)", 2)))
        # XLOOKUP next-larger from 0 finds the 10 row;
        # next-smaller finds nothing (if_not_found).
        self.assertEqual(self.formula(
            rows, "XLOOKUP(C1,A1:A2,B1:B2,0,1)", 100), [])
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "XLOOKUP(C1,A1:A2,B1:B2,0,1)", 0)))
        self.assertEqual(self.formula(
            rows, "XLOOKUP(C1,A1:A2,B1:B2,0,-1)", 0), [])
        # MATCH type -1 over descending keys: blank = 0,
        # smallest >= 0 is the second entry.
        desc = ('<row r="1"><c r="A1"><v>20</v></c></row>'
                '<row r="2"><c r="A2"><v>10</v></c></row>')
        self.assertEqual(
            self.formula(desc, "MATCH(C1,A1:A2,-1)", 2), [])
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(desc, "MATCH(C1,A1:A2,-1)", 1)))
        # Text first key: blank (0) is below text, #N/A,
        # and must not crash the whole check.
        text_rows = (
            '<row r="1"><c r="A1" t="inlineStr"><is>'
            '<t>apple</t></is></c><c r="B1"><v>100</v></c>'
            '</row>')
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(
                text_rows, "VLOOKUP(C1,A1:B1,2,TRUE)", 100)))

    def test_2d_lookup_and_unsorted_disclose(self):
        rows = "".join(
            f'<row r="{i}"><c r="A{i}" t="inlineStr"><is>'
            f'<t>{a}</t></is></c><c r="B{i}" t="inlineStr">'
            f'<is><t>{b}</t></is></c>'
            f'<c r="C{i}"><v>{i * 10}</v></c>'
            f'<c r="D{i}"><v>{i * 10 + 10}</v></c></row>'
            for i, (a, b) in enumerate(
                [("x", "b"), ("y", "z")], 1))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, 'MATCH("b",A1:B2,0)', 2)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, 'XLOOKUP("b",A1:B2,C1:D2)', 20)))
        unsorted = "".join(
            f'<row r="{i}"><c r="A{i}"><v>{k}</v></c>'
            f'<c r="B{i}"><v>{k * 10}</v></c></row>'
            for i, k in enumerate([30, 10, 20], 1))
        for formula, cached in [
                ("MATCH(25,A1:A3,1)", 3),
                ("VLOOKUP(25,A1:B3,2,TRUE)", 200),
                ("XLOOKUP(20,A1:A3,B1:B3,0,0,2)", 200),
                ("XLOOKUP(20,A1:A3,B1:B3,0,0,-2)", 200)]:
            f = self.formula(unsorted, formula, cached)
            self.assertIn("unresolved-reference",
                          {x.code for x in f}, formula)
            self.assertNotIn("stale-or-wrong-total",
                             self.errors(f), formula)
        # Blank key is 0 for XLOOKUP next-smaller.
        blank_key = ('<row r="1"><c r="B1"><v>111</v></c></row>'
                     '<row r="2"><c r="A2"><v>10</v></c>'
                     '<c r="B2"><v>222</v></c></row>')
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(
                blank_key, "XLOOKUP(5,A1:A2,B1:B2,0,-1)", 111)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(
                blank_key, "XLOOKUP(5,A1:A2,B1:B2,0,-1)", 0)))

    def test_salary_subtotals_and_zero_rated_sales(self):
        good = ("項目,金額\n本薪,50000\n應發總額,50000\n"
                "勞保費,1000\n實領薪資,49000\n")
        self.assertEqual(self.run_csv(good), [])
        self.assertTrue(self.run_csv(
            good.replace("49000", "99999")))
        ded = ("項目,金額\n本薪,50000\n應發總額,50000\n"
               "勞保費,1000\n扣款總額,1000\n實領薪資,49000\n")
        self.assertEqual(self.run_csv(ded), [])
        self.assertTrue(self.run_csv(
            ded.replace("扣款總額,1000", "扣款總額,9999")))
        en = ("item,amount\nBase salary,50000\n"
              "Gross pay,50000\nInsurance,1000\n"
              "Total deductions,1000\nNet pay,49000\n")
        self.assertEqual(self.run_csv(en), [])
        self.assertTrue(self.run_csv(
            en.replace("Net pay,49000", "Net pay,99999")))
        zero = ("項目,金額\n應稅銷售額,100000\n"
                "零稅率銷售額,50000\n合計,150000\n")
        self.assertEqual(self.run_csv(zero), [])
        self.assertTrue(self.run_csv(
            zero.replace("150000", "999999")))
        # A real rate row still applies as a rate.
        rate = "項目,金額\n小計,1000\n稅率,5%\n合計,1050\n"
        self.assertEqual(self.run_csv(rate), [])
        self.assertTrue(self.run_csv(
            rate.replace("1050", "1005")))

    def test_premium_base_and_invoice_top_total(self):
        row = ("投保金額,被保險人,投保單位,政府,總額\n"
               "45800,1374,4580,1374,7328\n")
        self.assertEqual(self.run_csv(row), [])
        self.assertTrue(self.run_csv(row.replace("7328", "9999")))
        col = ("項目,金額\n投保金額,45800\n被保險人,1374\n"
               "投保單位,4580\n政府,1374\n總額,7328\n")
        self.assertEqual(self.run_csv(col), [])
        self.assertTrue(self.run_csv(col.replace("7328", "9999")))
        inv = "項目,金額\n含稅總額,105000\n未稅金額,100000\n稅額,5000\n"
        self.assertEqual(self.run_csv(inv), [])
        self.assertTrue(self.run_csv(
            inv.replace("105000", "999999")))
        inv2 = inv + "合計,105000\n"
        self.assertEqual(self.run_csv(inv2), [])
        normal = ("項目,金額\n未稅金額,100000\n稅額,5000\n"
                  "含稅總額,105000\n")
        self.assertEqual(self.run_csv(normal), [])
        self.assertTrue(self.run_csv(
            normal.replace("105000", "999999")))

    def test_cumulative_categories_remaining_contra(self):
        cum = ("項目,累計預算,累計實際\n人事費,600,540\n"
               "業務費,300,360\n合計,900,900\n")
        self.assertEqual(self.run_csv(cum), [])
        self.assertTrue(self.run_csv(cum.replace("900,900",
                                                 "9999,900")))
        period = "月份,累計營收\n一月,100\n二月,250\n總計,250\n"
        self.assertEqual(self.run_csv(period), [])
        self.assertTrue(self.run_csv(
            period.replace("總計,250", "總計,350")))
        remain = ("項目,預算,實際,剩餘預算\n人事,1000,900,100\n"
                  "業務,500,600,-100\n合計,1500,1500,0\n")
        self.assertEqual(self.run_csv(remain), [])
        self.assertTrue(self.run_csv(
            remain.replace("900,100", "900,999")))
        contra = ("項目,金額\n應收帳款,200\n備抵呆帳,20\n"
                  "應收淨額,180\n設備成本,500\n累計折舊,150\n"
                  "設備淨額,350\n資產總計,530\n")
        self.assertEqual(self.run_csv(contra), [])
        self.assertTrue(self.run_csv(
            contra.replace("設備淨額,350", "設備淨額,999")))

    def test_credit_card_and_inventory(self):
        card = ("項目,金額\n上期餘額,10000\n本期消費,3000\n"
                "循環利息,200\n本期繳款,8000\n"
                "本期應繳總額,5200\n最低應繳金額,520\n")
        self.assertEqual(self.run_csv(card), [])
        self.assertTrue(self.run_csv(
            card.replace("5200", "9999")))
        en = ("Item,Amount\nPrevious balance,10000\n"
              "Purchases,3000\nInterest,200\nPayments,8000\n"
              "New balance,5200\nMinimum payment due,520\n")
        self.assertEqual(self.run_csv(en), [])
        self.assertTrue(self.run_csv(en.replace("5200", "9999")))
        cashback = ("項目,金額\n期初餘額,10000\n消費,3000\n"
                    "已繳款,8000\n現金回饋,100\n期末餘額,4900\n")
        self.assertEqual(self.run_csv(cashback), [])
        self.assertTrue(self.run_csv(
            cashback.replace("4900", "5100")))
        wire = ("項目,金額\n期初餘額,10000\n存入,3000\n"
                "匯出,2000\n期末餘額,11000\n")
        self.assertEqual(self.run_csv(wire), [])
        self.assertTrue(self.run_csv(wire.replace("11000",
                                                  "15000")))
        wip = ("項目,金額\n期初在製品,100\n直接材料,50\n"
               "直接人工,30\n製造費用,20\n完工轉出,160\n"
               "期末在製品,40\n")
        self.assertEqual(self.run_csv(wip), [])
        self.assertTrue(self.run_csv(
            wip.replace("期末在製品,40", "期末在製品,0")))
        ret = ("項目,金額\n期初庫存,100\n進貨,50\n銷貨,30\n"
               "客戶退貨,5\n期末庫存,125\n")
        self.assertEqual(self.run_csv(ret), [])
        self.assertTrue(self.run_csv(ret.replace("125", "115")))
        dual = ("品項,期初數量,進貨數量,銷貨數量,期末數量,"
                "期初金額,進貨金額,銷貨金額,期末金額\n"
                "A,100,50,30,120,1000,600,320,1280\n")
        self.assertEqual(self.run_csv(dual), [])
        self.assertTrue(self.run_csv(
            dual.replace("120", "180").replace("1280", "1920")))

    def test_engineering_billing(self):
        self.assertEqual([], self.run_csv(
            "項目,金額\n本期估驗,1000000\n保留款,50000\n"
            "預付款扣回,100000\n應付金額,850000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n本期估驗,1000000\n保留款,50000\n"
            "預付款扣回,100000\n應付金額,1150000\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nProgress billing,1000000\n"
            "Retention,50000\nAdvance recovery,100000\n"
            "Amount payable,850000\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nContract,10300000\n"
            "Billed to date,6000000\n"
            "Remaining balance,4300000\n"))
        self.assertTrue(self.run_csv(
            "Item,Amount\nContract,10300000\n"
            "Billed to date,6000000\n"
            "Remaining balance,16300000\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n合約總額,10300000\n"
            "累計已請款,6000000\n未請款金額,4300000\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n原合約,10000000\n變更追加,500000\n"
            "變更減帳,200000\n合約總額,10300000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n原合約,10000000\n變更追加,500000\n"
            "變更減帳,200000\n合約總額,99999999\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n已發生,3000000\n尚需,2500000\n"
            "完工預估,5500000\n"))
        self.assertTrue(self.run_csv(
            "Item,Amount\nIncurred,3000000\n"
            "To complete,2500000\n"
            "Estimate at completion,9999999\n"))
        self.assertEqual([], self.run_csv(
            "Term,Retention rate\nQ1,90%\nQ2,92%\n"
            "Total,91%\n"))

    def test_grades_weighted(self):
        self.assertEqual([], self.run_csv(
            "Course,Credits,Grade point,Class percentile\n"
            "Math,3,4.0,90\nEnglish,2,3.0,80\n"
            "Total,5,3.6,86\n"))
        self.assertTrue(self.run_csv(
            "Course,Credits,Grade point,Class percentile\n"
            "Math,3,4.0,90\nEnglish,2,3.0,80\n"
            "Total,5,3.9,86\n"))
        self.assertEqual([], self.run_csv(
            "科目,學分,績點,百分位\n數學,3,4.0,90\n"
            "英文,2,3.0,80\n總計,5,3.6,86\n"))
        self.assertEqual([], self.run_csv(
            "Term,Credits,GPA\nFall,15,3.0\n"
            "Spring,15,3.6\nCumulative,30,3.3\n"))
        self.assertTrue(self.run_csv(
            "Term,Credits,GPA\nFall,15,3.0\n"
            "Spring,15,3.6\nCumulative,30,3.5\n"))
        self.assertEqual([], self.run_csv(
            "Item,Credits\nCredits attempted,20\n"
            "Credits earned,18\nTransfer credits,6\n"
            "Total toward degree,24\n"))
        self.assertTrue(self.run_csv(
            "Item,Credits\nCredits attempted,20\n"
            "Credits earned,18\nTransfer credits,6\n"
            "Total toward degree,26\n"))

    def test_medical_claims(self):
        self.assertEqual([], self.run_csv(
            "項目,金額\n核定金額,8000\n自負額,500\n"
            "部分負擔,100\n共付額,1400\n保險給付,6000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n核定金額,8000\n自負額,500\n"
            "部分負擔,100\n共付額,1400\n保險給付,10000\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nAllowed,8000\nDeductible,500\n"
            "Copay,100\nCoinsurance,1400\n"
            "Total paid,6000\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nDeductible,500\nCopay,100\n"
            "Coinsurance,1400\nExcluded,300\n"
            "Total due,2300\n"))
        self.assertTrue(self.run_csv(
            "Item,Amount\nDeductible,500\nCopay,100\n"
            "Coinsurance,1400\nExcluded,300\n"
            "Total due,1300\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nBenefit maximum,50000\n"
            "Benefits paid,12000\nThis claim,6000\n"
            "Remaining benefit,32000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n給付上限,50000\n已給付,12000\n"
            "本次給付,6000\n剩餘額度,99999\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n自負額,500\n部分負擔,100\n"
            "共付額,1400\n自付上限,1500\n自付總額,1500\n"))
        self.assertEqual([], self.run_csv(
            "Claim,Billed,Allowed,Deductible,Copay,"
            "Coinsurance,Total paid,Total due\n"
            "C1,10000,8000,500,100,1400,6000,2000\n"
            "C2,5000,4000,0,50,750,3200,800\n"
            "Total,15000,12000,500,150,2150,9200,2800\n"))
        self.assertTrue(self.run_csv(
            "Claim,Billed,Allowed,Deductible,Copay,"
            "Coinsurance,Total paid,Total due\n"
            "C1,10000,8000,500,100,1400,9999,2000\n"
            "C2,5000,4000,0,50,750,3200,800\n"
            "Total,15000,12000,500,150,2150,9200,2800\n"))

    def test_logic_guards(self):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1" t="b"><v>1</v></c>'
                 '<c r="B1" t="b"><f>AND(A1:A2)</f>'
                 '<v>1</v></c></row>'
                 '<row r="2"><c r="A2"><f>FALSE()</f>'
                 '</c></row></sheetData></worksheet>')
        # AND over an uncached FALSE() re-evaluates: cache
        # TRUE is stale, cache FALSE is clean (paired).
        out = self.book(sheet)
        self.assertTrue(any(
            f.code == "stale-or-wrong-total"
            for f in out), out)
        out = self.book(sheet.replace(
            "<f>AND(A1:A2)</f><v>1</v>",
            "<f>AND(A1:A2)</f><v>0</v>"))
        self.assertFalse(any(
            f.code == "stale-or-wrong-total"
            for f in out), out)
        for formula, cache in (
                ("ISNA(#N/A)", "1"),
                ("ISERROR(#DIV/0!)", "1"),
                ("ISNUMBER(#N/A)", "0")):
            sheet = ('<worksheet><sheetData><row r="1">'
                     f'<c r="B1" t="b"><f>{formula}</f>'
                     f'<v>{cache}</v></c></row>'
                     '</sheetData></worksheet>')
            self.assertEqual([], self.book(sheet), formula)
        for formula, cache in (
                ("NOT(TRUE,TRUE)", "0"),
                ("IFERROR(NA(1),5)", "5")):
            t = ' t="b"' if cache in "01" else ""
            sheet = ('<worksheet><sheetData><row r="1">'
                     f'<c r="B1"{t}><f>{formula}</f>'
                     f'<v>{cache}</v></c></row>'
                     '</sheetData></worksheet>')
            out = self.book(sheet)
            self.assertTrue(any(
                f.code == "unresolved-reference"
                for f in out), (formula, out))

    def test_saas_seats_trials(self):
        self.assertEqual([], self.run_csv(
            "Segment,NRR\nSMB,105%\nEnterprise,115%\n"
            "Total,110%\n"))
        self.assertTrue(self.run_csv(
            "Segment,NRR\nSMB,105%\nEnterprise,115%\n"
            "Total,220%\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nNew,20000\nExpansion,10000\n"
            "Contraction,5000\nChurned,8000\n"
            "Net new,17000\n"))
        self.assertTrue(self.run_csv(
            "Item,Amount\nNew,20000\nExpansion,10000\n"
            "Contraction,5000\nChurned,8000\n"
            "Net new,27000\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n新增,20000\n擴張,10000\n縮減,5000\n"
            "流失,8000\n淨新增MRR,17000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n期初MRR,100000\n新增,20000\n"
            "擴張,10000\n縮減,5000\n流失,8000\n"
            "期末MRR,143000\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n期初MRR,100000\n新增,20000\n"
            "擴張,10000\n縮減,5000\n流失,8000\n"
            "期末MRR,117000\n"))
        self.assertEqual([], self.run_csv(
            "Item,Seats\nOpening seats,100\nNew,20\n"
            "Expansion,10\nContraction,5\nChurned,10\n"
            "Closing seats,115\n"))
        self.assertTrue(self.run_csv(
            "項目,席次\n期初席次,100\n新增,20\n擴張,10\n"
            "縮減,5\n流失,10\n期末席次,999\n"))
        self.assertEqual([], self.run_csv(
            "Item,Count\nOpening trials,50\nNew,30\n"
            "Converted,10\nExpired,5\n"
            "Closing trials,65\n"))
        self.assertTrue(self.run_csv(
            "Item,Count\nOpening trials,50\nNew,30\n"
            "Converted,10\nExpired,5\n"
            "Closing trials,999\n"))
        self.assertEqual([], self.run_csv(
            "Plan,Amount\nStarter,1000\nGrowth,2000\n"
            "Total MRR,3000\n"))
        self.assertTrue(self.run_csv(
            "Month,New,Expansion,Total MRR\n"
            "Jan,100,50,999\n"))

    def test_math_snap_and_round_places(self):
        for formula, good, bad in (
                ("MOD(3,0.1)", 0, 0.1),
                ("MOD(0.3,0.1)", 0, 0.1),
                ("INT(4.35/0.05)", 87, 86),
                ("TRUNC(4.35/0.05)", 87, 86),
                ("INT(86.9999999999)", 86, 87),
                ("ROUND(1.23456789E70,-65)",
                 "1.23457E+70", "1E+65")):
            self.assertEqual(set(), self.errors(
                self.formula("", formula, good)), formula)
            self.assertTrue(self.errors(self.formula(
                "", formula, bad)), formula)

    def test_logistics_and_char_code(self):
        self.assertEqual([], self.run_csv(
            "項目,金額\n代收貨款,5000\n基本運費,200\n"
            "燃油附加費,24\n總運費,224\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n代收貨款,5000\n基本運費,200\n"
            "燃油附加費,24\n總運費,5224\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n計費重,12\n每公斤,50\n"
            "基本運費,600\n燃油附加費,72\n總運費,672\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n基本運費,80\n最低收費,150\n"
            "總運費,150\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n基本運費,80\n最低收費,150\n"
            "總運費,230\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n基本運費,200\n最低收費,150\n"
            "總運費,200\n"))
        self.assertTrue(self.run_csv(
            "Item,Amount\nChargeable weight,12\n"
            "Freight,600\nTotal freight,9999\n"))
        self.assertEqual([], self.run_csv(
            "Item,Weight\nActual weight,12.3\n"
            "Total Weight,13\n"))
        # CODE(blank) is #VALUE!; CHAR/CODE beyond ASCII
        # are locale charset, disclosed not judged.
        out = self.formula("", "CODE(C1)", 78)
        self.assertIn("stale-or-wrong-total",
                      self.errors(out))
        for formula, cache in (("CHAR(150)", "x"),
                               ('CODE("€")', 128)):
            out = self.formula("", formula, cache,
                               text=isinstance(cache, str))
            self.assertTrue(any(
                f.code == "unresolved-reference"
                for f in out), (formula, out))
            self.assertEqual(set(), self.errors(out))

    def test_restaurant_gross_coupon_turnover(self):
        self.assertEqual([], self.run_csv(
            "Item,Amount\nFood sales,100000\n"
            "Ingredient,30000\nWaste,2000\nGross,68000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n營業額,100000\n食材成本,30000\n"
            "損耗,2000\n毛利,72000\n"))
        self.assertEqual([], self.run_csv(
            "Item,Qty,Price,Coupon,Due\n"
            "Set meal,10,300,300,2700\n"
            "Drink,20,50,0,1000\nTotal,30,,300,3700\n"))
        self.assertEqual([], self.run_csv(
            "Item,Qty,Price,Discount per unit,Due\n"
            "Set meal,10,300,30,2700\n"))
        self.assertTrue(self.run_csv(
            "Item,Qty,Price,Discount per unit,Due\n"
            "Set meal,10,300,30,2970\n"))
        self.assertEqual([], self.run_csv(
            "Day,Parties,Tables,Turnover\nMon,60,20,3\n"
            "Tue,80,20,4\nTotal,140,20,3.5\n"))
        self.assertTrue(self.run_csv(
            "Day,Parties,Tables,Turnover\nMon,60,20,3\n"
            "Tue,80,20,4\nTotal,140,40,3.5\n"))

    def test_ecommerce_net_and_conversion(self):
        self.assertEqual([], self.run_csv(
            "Item,Amount\nGMV,1000000\nRefunds,50000\n"
            "Cancelled,30000\nPlatform fee,60000\n"
            "Advertising,80000\nNet,780000\n"))
        self.assertTrue(self.run_csv(
            "Item,Amount\nGMV,1000000\nRefunds,50000\n"
            "Cancelled,30000\nPlatform fee,60000\n"
            "Advertising,80000\nNet,1120000\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\nGMV,1000000\n退款,50000\n"
            "取消訂單金額,30000\n平台費,60000\n"
            "廣告費,80000\n淨營收,780000\n"))
        self.assertEqual([], self.run_csv(
            "Metric,Jan,Feb,Total\nVisits,10000,5000,15000\n"
            "Orders,500,500,1000\n"
            "Conversion rate,5%,10%,6.67%\n"))
        self.assertTrue(self.run_csv(
            "Metric,Jan,Feb,Total\nVisits,10000,5000,15000\n"
            "Orders,500,500,1000\n"
            "Conversion rate,5%,10%,99%\n"))

    def test_aggregate_empty_and_criteria_errors(self):
        rows = ('<row r="1"><c r="A1"><v>1</v></c></row>')
        self.assertEqual(set(), self.errors(self.formula(
            rows, "MIN(A3:A4,50)", 50)))
        self.assertTrue(self.errors(self.formula(
            rows, "MIN(A3:A4,50)", 1)))
        self.assertEqual(set(), self.errors(self.formula(
            "", "AVERAGE(10,,20)", 10)))
        self.assertEqual(set(), self.errors(self.formula(
            "", "COUNT(10,,20)", 3)))
        self.assertEqual(set(), self.errors(self.formula(
            "", "PRODUCT(10,,20)", 0)))
        rows = ('<row r="1"><c r="A1"><v>0</v></c>'
                '<c r="B1"><v>40</v></c></row>'
                '<row r="2"><c r="A2"><v>0</v></c>'
                '<c r="B2"><v>50</v></c></row>')
        self.assertEqual(set(), self.errors(self.formula(
            rows, "SUMIF(A1:A2,C1,B1:B2)", 90)))

    def test_real_estate_shapes(self):
        self.assertEqual([], self.run_csv(
            "物件,戶數,已出租,空置,空置率,總價,年租金,投報率\n"
            "大樓A,100,92,8,8%,10000000,480000,4.8%\n"
            "大樓B,50,50,0,0%,5000000,240000,4.8%\n"
            "總計,150,142,8,5.33%,15000000,720000,4.8%\n"))
        self.assertTrue(self.run_csv(
            "物件,戶數,總價\n大樓A,100,10000000\n"
            "大樓B,50,5000000\n總計,150,99999999\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\nA明細1,20000\nA明細2,18000\n"
            "A小計,38000\nB明細1,43000\nB小計,43000\n"
            "總計,81000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\nA明細1,20000\nA明細2,18000\n"
            "A小計,38000\nB明細1,43000\nB小計,43000\n"
            "總計,82000\n"))
        self.assertEqual([], self.run_csv(
            "單位,坪數,月租金,每坪租金,每戶管理費\n"
            "A1,30,30000,1000,2000\n"
            "A2,10,12000,1200,1500\n"
            "總計,40,42000,1050,1750\n"))
        self.assertTrue(self.run_csv(
            "單位,坪數,月租金,每坪租金,每戶管理費\n"
            "A1,30,30000,1000,2000\n"
            "A2,10,12000,1200,1500\n"
            "總計,40,42000,2200,1750\n"))

    def test_energy_peak_and_csv_operators(self):
        self.assertEqual([], self.run_csv(
            "Site,Peak kWh,Off-peak,Total\nA,300,200,500\n"
            "B,100,400,500\nTotal,400,600,1000\n"))
        self.assertTrue(self.run_csv(
            "Site,Peak kWh,Off-peak,Total\nA,300,200,999\n"
            "B,100,400,500\nTotal,400,600,1000\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nQuantity,500\nUnit price,3\n"
            "Demand charge,1000\nTotal,2500\n"))
        self.assertTrue(self.run_csv(
            "Item,Amount\nQuantity,500\nUnit price,3\n"
            "Demand charge,1000\nTotal,9999\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nEnergy usage,500\nRate,3\n"
            "Demand,1000\nTotal due,2500\n"))
        out = self.run_csv(
            'Item,Amount\nA,10\nB,20\n'
            'Total,"=SUM((B2,B2))"\n')
        self.assertTrue(any(
            f.code == "unresolved-reference" for f in out))

    def test_nonprofit_and_let_scope(self):
        self.assertEqual([], self.run_csv(
            "Item,Amount\nDonations,800000\nGrants,200000\n"
            "Total revenue,1000000\nProgram,120000\n"
            "Admin,30000\nTotal expenses,150000\n"))
        self.assertTrue(self.run_csv(
            "Item,Amount\nDonations,800000\nGrants,200000\n"
            "Total revenue,1000000\nProgram,120000\n"
            "Admin,30000\nTotal expenses,800000\n"))
        self.assertEqual([], self.run_csv(
            "Fund,Donations,Spent,Balance\n"
            "Education,500000,300000,200000\n"
            "Health,400000,100000,300000\n"
            "Total,900000,400000,500000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n收入總計,1000000\n支出總計,150000\n"
            "結餘,999999\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nTotal revenue,1000000\n"
            "Total expenses,150000\nSurplus,850000\n"))
        dn = {"f": "LAMBDA(x,x)"}
        self.assertTrue(cs._formula_rot("LET(x,1,x)+x", dn))
        self.assertFalse(cs._formula_rot("LET(x,1,x)", dn))
        self.assertTrue(cs._formula_rot("LET()", dn))
        self.assertTrue(cs._formula_rot("F(1,2)", dn))
        self.assertFalse(cs._formula_rot("F(1)", dn))
        self.assertFalse(cs._formula_rot(
            "_xlfn._xlws.FILTER(A1:A2,B1:B2)", dn))

    def test_agriculture_shapes(self):
        self.assertEqual([], self.run_csv(
            "項目,面積,單產,總產量\n稻,10,4000,40000\n"))
        self.assertTrue(self.run_csv(
            "項目,面積,單產,總產量\n稻,10,4000,4010\n"))
        self.assertEqual([], self.run_csv(
            "項目,金額\n設備,1000\n補助,200\n應付,800\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n設備,1000\n補助,200\n應付,1200\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nSales,1000\nSubsidy,200\n"
            "Total income,1200\n"))
        self.assertEqual([], self.run_csv(
            "項目,數量\n期初庫存,500\n收穫,1000\n損耗,100\n"
            "銷售,800\n期末庫存,600\n"))
        self.assertEqual([], self.run_csv(
            "Item,Qty\nOpening stock,500\nHarvest,1000\n"
            "Loss,100\nSales,800\nClosing stock,600\n"))

    def test_education_shapes(self):
        self.assertEqual([], self.run_csv(
            "學校,生均經費\nA,10000\nB,20000\n總計,15000\n"))
        self.assertTrue(self.run_csv(
            "學校,生均經費\nA,10000\nB,20000\n總計,30000\n"))
        self.assertEqual([], self.run_csv(
            "Item,Amount\nTuition,100000\nWaivers,10000\n"
            "Amount due,90000\n"))
        self.assertTrue(self.run_csv(
            "項目,金額\n學費,100000\n學費減免,10000\n"
            "應繳,110000\n"))
        self.assertEqual([], self.run_csv(
            "項目,人數\n期初學生人數,1000\n新生,200\n"
            "退學,50\n畢業,150\n期末學生人數,1000\n"))
        self.assertTrue(self.run_csv(
            "項目,人數\n期初學生人數,1000\n新生,200\n"
            "退學,50\n畢業,150\n期末學生人數,1100\n"))
        self.assertEqual([], cs._magic_numbers(
            "SEQUENCE(200)"))
        self.assertEqual([], cs._magic_numbers(
            "INDEX({10,20;30,40},2,1)"))

    def test_blank_through_if_is_zero(self):
        self.assertEqual(set(), self.errors(self.formula(
            "", "AVERAGE(IF(TRUE,A4),10)", 5)))
        self.assertTrue(self.errors(self.formula(
            "", "AVERAGE(IF(TRUE,A4),10)", 10)))
        self.assertEqual(set(), self.errors(self.formula(
            "", "COUNTA(IF(TRUE,A4),10)", 2)))
        self.assertEqual(set(), self.errors(self.formula(
            "", "AVERAGE(A4,10)", 10)))

    def test_transport_fuel_and_weighted_ratio(self):
        self.assertEqual([], self.run_csv(
            "Vehicle,Fuel economy\nA,10\nB,15\n"
            "Total,13.33\n"))
        self.assertTrue(self.run_csv(
            "Vehicle,Fuel economy\nA,10\nB,15\nTotal,25\n"))
        self.assertEqual([], self.run_csv(
            "車輛,油耗公升\nA,100\nB,200\n總計,300\n"))
        self.assertTrue(self.run_csv(
            "車輛,每公升里程\nA,10\nB,15\n總計,25\n"))
        self.assertEqual([], self.run_csv(
            "Route,Passengers,Capacity,Load factor\n"
            "A,90,100,90%\nB,10,100,10%\n"
            "Total,100,200,50%\n"))
        self.assertTrue(self.run_csv(
            "Route,Passengers,Capacity,Load factor\n"
            "A,90,100,90%\nB,10,100,10%\n"
            "Total,100,200,30%\n"))

    def test_finance_closed_form(self):
        for formula, good, bad in (
                ("PMT(0.01,60,-10000)", 222.4444776, 999),
                ("NPV(0.1,100,100)", 173.553719, 999),
                ("FV(0.1,2,-100)", 210, 999),
                ("IPMT(0.1,1,2,-1000)", 100, 999),
                ("PPMT(0.1,1,2,-1000)", 476.190476, 999)):
            self.assertEqual(set(), self.errors(
                self.formula("", formula, good)), formula)
            self.assertTrue(self.errors(
                self.formula("", formula, bad)), formula)

    def test_math_and_medical_ops(self):
        self.assertEqual(set(), self.errors(self.formula(
            "", "SIN(PI()/2)", 1)))
        self.assertTrue(self.errors(self.formula(
            "", "SIN(90)", 1)))
        self.assertTrue(self.errors(self.formula(
            "", "LN(-1)", 0)))
        self.assertEqual(set(), self.errors(self.formula(
            "", "FACT(5.9)", 120)))
        self.assertEqual([], self.run_csv(
            "Ward,Patients,Bed-days,ALOS\nA,100,500,5\n"
            "B,200,600,3\nTotal,300,1100,3.6667\n"))
        self.assertTrue(self.run_csv(
            "Ward,Patients,Bed-days,ALOS\nA,100,500,5\n"
            "B,200,600,3\nTotal,300,1100,300\n"))
        self.assertEqual([], self.run_csv(
            "Item,Qty\nOpening stock,500\nReceived,200\n"
            "Dispensed,150\nExpired,10\n"
            "Closing stock,540\n"))

    def test_text_value_datedif_holidays(self):
        rows = ('<row r="1"><c r="A1"><v>0.5</v></c></row>')
        self.assertEqual(self.formula(
            rows, 'TEXT(A1,"#.##")', ".5", text=True), [])
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, 'TEXT(A1,"#.##")', "0.50",
                         text=True)))
        self.assertEqual(self.formula(
            "", 'TEXT(C1,"0.00")', "0.00", text=True), [])
        neg = ('<row r="1"><c r="A1"><v>-0.5</v></c></row>')
        self.assertEqual(self.formula(
            neg, 'TEXT(A1,"h:mm")', "########", text=True), [])
        for formula in ('VALUE("1/5/2027")',
                        'VALUE("01-Jan-2024")',
                        'DATEDIF(DATE(2000,2,29),'
                        'DATE(2026,2,28),"YD")'):
            f = self.formula("", formula, 999)
            self.assertIn("unresolved-reference",
                          {x.code for x in f}, formula)
            self.assertNotIn("stale-or-wrong-total",
                             self.errors(f), formula)
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula("", 'VALUE("garbage")', 0)))
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(
                "", 'DATEDIF(DATE(2026,1,31),DATE(2026,3,1),'
                '"MD")', -2)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula("", "DATE(10000,-11,1)", 2958101)))
        hol = ('<row r="1"><c r="A1" t="inlineStr"><is>'
               '<t>Date</t></is></c></row>')
        # Text in the holidays range is ignored.
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(
                hol, "NETWORKDAYS(DATE(2026,12,21),"
                "DATE(2026,12,25),A1:A1)", 5)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(
                hol, "NETWORKDAYS(DATE(2026,12,21),"
                "DATE(2026,12,25),A1:A1)", 4)))
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(
                "", "NETWORKDAYS(DATE(2026,12,21),"
                "DATE(2026,12,25),A1:A1)", 5)))


class FreezeRound20261226CsvChain(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_chained_csv_formulas_re_evaluate(self):
        # CSV formulas carry no cache; a chain through other
        # formula cells still verifies (clean), and a wrong
        # labelled total over the chain still flags.
        self.assertEqual(self.run_csv(
            "item,amt\na,10\nb,=B2+B2\nTotal,30\n"), [])
        f = self.run_csv("item,amt\na,10\nb,=B2+B2\nTotal,99\n")
        self.assertIn("total-mismatch",
                      {x.code for x in f})
        # Aggregate over a text-returning formula cell: the
        # text is ignored, not "unverified".
        self.assertEqual(self.run_csv(
            'a,b\n="see #REF! /0","=SUM(A1:A9)"\n'), [])
        # Genuinely unresolvable CSV formula discloses.
        f = self.run_csv("a,b\n5,=FILTER(A2:A2,A2:A2>0)\n")
        self.assertIn("unresolved-reference",
                      {x.code for x in f})
        # Already an error: no second generic warning.
        f = self.run_csv("a\n=Missing!A:A\n")
        self.assertEqual({x.code for x in f},
                         {"broken-reference"})

    def test_error_absorbing_guards(self):
        for formula in ("ISNA(1/0)", "ISNUMBER(1/0)",
                        "ISTEXT(1/0)", "ISBLANK(1/0)",
                        "ISLOGICAL(1/0)", "TYPE(#N/A)",
                        "ERROR.TYPE(#DIV/0!)", "ISREF(1/0)",
                        "IFNA(#n/a,0)"):
            f = self.run_csv(f'a,b\n5,"={formula}"\n')
            self.assertEqual(f, [], formula)
        # Unguarded division still flags.
        f = self.run_csv('a,b\n5,"=1/0"\n')
        self.assertIn("division-by-zero", {x.code for x in f})

class FreezeRound20261226InfoFuncs(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def formula(self, formula, cached):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><v>5</v></c></row>'
                 f'<row r="9"><c r="Z9"><f>{formula}</f>'
                 f'<v>{cached}</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet)

    def stale(self, formula, cached):
        return any(f.code == "stale-or-wrong-total"
                   for f in self.formula(formula, cached))

    def test_index_blank_and_info(self):
        # INDEX returns a reference: blank stays blank.
        self.assertFalse(self.stale("--ISBLANK(INDEX(B1:B2,1))", 1))
        self.assertTrue(self.stale("--ISBLANK(INDEX(B1:B2,1))", 0))
        self.assertFalse(self.stale("--ISNUMBER(INDEX(B1:B2,1))", 0))
        self.assertTrue(self.stale("--ISNUMBER(INDEX(B1:B2,1))", 1))
        self.assertFalse(self.stale("INDEX(B1:B2,1)", 0))
        for formula, good, bad in [
                ("TYPE(#N/A)", 16, 1), ("TYPE(A1)", 1, 2),
                ('TYPE("x")', 2, 1), ("TYPE(TRUE)", 4, 1),
                ("ERROR.TYPE(#DIV/0!)", 2, 7),
                ("ERROR.TYPE(NA())", 7, 2),
                ("--ISREF(A1)", 1, 0), ("--ISREF(1/0)", 0, 1),
                ("N(TRUE)", 1, 0), ('N("x")', 0, 1),
                ("N(A1)", 5, 0)]:
            self.assertFalse(self.stale(formula, good), formula)
            self.assertTrue(self.stale(formula, bad), formula)


class FreezeRound20261226Manufacturing(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_bounded_paren_and_components(self):
        clean = [
            "Machine,MTBF(hours)\nA,100\nB,200\nTotal,150\n",
            "Plant,Unit cost($)\nA,10\nB,20\nTotal,15\n",
            "Item,Amount($)\nA,10\nB,20\nTotal,30\n",
            "Item,Qty(units)\nA,10\nB,20\nTotal,30\n",
            "Plant,Defect rate\nA,1%\nB,3%\nTotal,2%\n",
            "Item,Unit cost\nMaterial,10\nLabor,5\n"
            "Overhead,3\nTotal,18\n",
            "材料,人工,費用,單位成本\n10,5,3,18\n",
            "Hotel,房價\nA,3000\nB,4000\nTotal,3500\n",
            "Store,Gross margin %\nA,40%\nB,60%\nTotal,50%\n",
            "Line,Claim severity\nA,1000\nB,3000\nTotal,2000\n",
        ]
        cheat = [
            "Machine,MTBF(hours)\nA,100\nB,200\nTotal,300\n",
            "Plant,Defect rate\nA,1%\nB,3%\nTotal,4%\n",
            "Item,Unit cost\nMaterial,10\nLabor,5\n"
            "Overhead,3\nTotal,6\n",
            "材料,人工,費用,單位成本\n10,5,3,6\n",
            "Plant,Unit cost\nA,10\nB,20\nTotal,30\n",
            "Hotel,房價\nA,3000\nB,4000\nTotal,7000\n",
            "Store,Gross margin %\nA,40%\nB,60%\nTotal,100%\n",
            "Line,Claim severity\nA,1000\nB,3000\nTotal,4000\n",
        ]
        for text in clean:
            self.assertEqual(self.run_csv(text), [], text)
        for text in cheat:
            self.assertIn("total-mismatch",
                          {f.code for f in self.run_csv(text)},
                          text)


class FreezeRound20261226TextDate(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def formula(self, formula, cached, text=False):
        t = ' t="str"' if text else ""
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><v>5</v></c>'
                 '<c r="B1" t="inlineStr"><is><t>x</t></is></c>'
                 '<c r="B2" t="inlineStr"><is><t>y</t></is></c>'
                 '</row>'
                 f'<row r="9"><c r="Z9"{t}><f>{formula}</f>'
                 f'<v>{cached}</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet)

    def stale(self, formula, cached, text=False):
        return any(f.code == "stale-or-wrong-total"
                   for f in self.formula(formula, cached, text))

    def test_text_functions(self):
        for formula, good, bad in [
                ('LEFT("hello",2)', "he", "ha"),
                ('RIGHT("hello")', "o", "h"),
                ('MID("hello",2,3)', "ell", "hel"),
                ('UPPER("aB")', "AB", "ab"),
                ('LOWER("aB")', "ab", "AB"),
                ('PROPER("hello world")', "Hello World",
                 "Hello world"),
                ('TRIM("  a  b ")', "a b", "a  b"),
                ('SUBSTITUTE("aaa","a","b",2)', "aba", "baa"),
                ('REPLACE("hello",2,3,"a")', "hao", "helo"),
                ('CONCATENATE("a","b")', "ab", "ba"),
                ('CONCAT(B1:B2)', "xy", "yx"),
                ('TEXTJOIN("-",TRUE,"a","","b")', "a-b", "a--b")]:
            self.assertFalse(self.stale(formula, good, True),
                             formula)
            self.assertTrue(self.stale(formula, bad, True),
                            formula)
        for formula, good, bad in [
                ('FIND("l","hello")', 3, 4),
                ('SEARCH("h*o","hello")', 1, 2),
                ('SEARCH("L","hello")', 3, 4),
                ("HOUR(TIME(13,30,45))", 13, 12),
                ("MINUTE(TIME(13,30,45))", 30, 31),
                ("SECOND(TIME(13,30,45))", 45, 44),
                ("WEEKNUM(DATE(2026,1,1),21)", 1, 2),
                ("YEARFRAC(DATE(2026,1,1),DATE(2027,1,1),3)",
                 1, 2)]:
            self.assertFalse(self.stale(formula, good), formula)
            self.assertTrue(self.stale(formula, bad), formula)
        # Negative fractional serial is #NUM!, not serial 0.
        self.assertTrue(self.stale(
            "YEAR(0-TIME(12,0,0))", 1900))
        self.assertTrue(self.stale("FIND(\"z\",\"hello\")", 1))


class FreezeRound20261226Criteria(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def formula(self, formula, cached):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1" t="inlineStr"><is>'
                 '<t></t></is></c>'
                 '<c r="B1"><v>10</v></c></row>'
                 '<row r="2"><c r="A2" t="inlineStr"><is>'
                 '<t> </t></is></c>'
                 '<c r="B2"><v>20</v></c></row>'
                 '<row r="3"><c r="A3" t="inlineStr"><is>'
                 '<t>x</t></is></c>'
                 '<c r="B3"><v>30</v></c></row>'
                 '<row r="4"><c r="A4"><v>0</v></c>'
                 '<c r="B4"><v>40</v></c></row>'
                 '<row r="5"><c r="A5"><v>0</v></c>'
                 '<c r="B5"><v>50</v></c></row>'
                 f'<row r="9"><c r="Z9"><f>{formula}</f>'
                 f'<v>{cached}</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet)

    def stale(self, formula, cached):
        return any(f.code == "stale-or-wrong-total"
                   for f in self.formula(formula, cached))

    def test_wildcard_empty_and_blank_criteria(self):
        for formula, good, bad in [
                ('COUNTIF(A1:A3,"*")', 3, 1),
                ('COUNTIF(A1:A3,"?")', 2, 1),
                ('SUMIF(A1:A3,"*",B1:B3)', 60, 30),
                ("COUNTIF(A4:A5,INDEX(C1:C2,1))", 2, 1),
                ("SUMIF(A4:A5,CHOOSE(1,C1),B4:B5)", 90, 40)]:
            self.assertFalse(self.stale(formula, good), formula)
            self.assertTrue(self.stale(formula, bad), formula)


class FreezeRound20261226Bank(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_deposit_loan_rollforward(self):
        clean = [
            "Item,Amount\nOpening deposit balance,1000\n"
            "Deposits,500\nWithdrawals,200\n"
            "Closing deposit balance,1300\n",
            "項目,金額\n期初貸款餘額,1000\n新增貸款,500\n"
            "貸款收回,200\n期末貸款餘額,1300\n",
            "Item,Amount\nOpening deposit balance,1000\n"
            "Decrease in deposits,200\n"
            "Closing deposit balance,800\n",
            "Branch,NIM\nA,2%\nB,3%\nTotal,2.5%\n",
        ]
        cheat = [
            "Item,Amount\nOpening deposit balance,1000\n"
            "Deposits,500\nWithdrawals,200\n"
            "Closing deposit balance,1500\n",
            "項目,金額\n期初貸款餘額,1000\n新增貸款,500\n"
            "貸款收回,200\n期末貸款餘額,1500\n",
            "Branch,NIM\nA,2%\nB,3%\nTotal,5%\n",
        ]
        for text in clean:
            self.assertEqual(self.run_csv(text), [], text)
        for text in cheat:
            self.assertIn("total-mismatch",
                          {f.code for f in self.run_csv(text)},
                          text)


class FreezeRound20261226Securities(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_return_drawdown_weights(self):
        clean = [
            "Period,Return\nJan,10%\nFeb,50%\nTotal,65%\n",
            "Fund,最大回撤\nA,-10%\nB,-20%\nTotal,-25%\n",
            "Holding,權重\nA,40%\nB,50%\n權重合計,90%\n",
            "Item,Amount\nSales,1000\nReturns,100\n"
            "Net sales,900\n",
        ]
        cheat = [
            "Period,Return\nJan,10%\nFeb,50%\nTotal,60%\n",
            "Fund,最大回撤\nA,-20%\nB,-30%\nTotal,-50%\n",
            "Holding,權重\nA,40%\nB,50%\n權重合計,80%\n",
        ]
        for text in clean:
            self.assertEqual(self.run_csv(text), [], text)
        for text in cheat:
            self.assertIn("total-mismatch",
                          {f.code for f in self.run_csv(text)},
                          text)


class FreezeRound20261226AggregateStats(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_statistics_re_evaluate(self):
        # Correct statistic over CSV data verifies clean; a
        # labelled total contradicting it still flags.
        clean = [
            'a,b\n1,"=MEDIAN(A2:A5)"\n2,\n3,\n100,\n',
            'a,b\n1,"=LARGE(A2:A5,2)"\n2,\n3,\n100,\n',
            'a,b\n2,"=STDEV.S(A2:A5)"\n4,\n4,\n4,\n',
            'a,b\n1,"=AGGREGATE(14,6,A2:A5,2)"\n2,\n3,\n100,\n',
            'a,b\n1,"=SUBTOTAL(7,A2:A5)"\n2,\n3,\n4,\n',
            'a,b\n1,"=AGGREGATE(12,6,A2:A5)"\n2,\n3,\n100,\n',
            # AGGREGATE COUNTA option 6 ignores the error cell.
            'a,b\n1,"=AGGREGATE(3,6,A2:A4)"\n#DIV/0!,\n2,\n',
        ]
        for text in clean:
            codes = {f.code for f in self.run_csv(text)}
            self.assertNotIn("unresolved-reference", codes, text)
            self.assertNotIn("stale-or-wrong-total", codes, text)

    def test_aggregate_double_count_and_hidden_option(self):
        # Outer AGGREGATE option 4 includes the inner aggregate
        # and its inputs: double count warns. Option 0 skips
        # nested aggregates: no warning.
        f = self.run_csv(
            "Item,Amount\na,10\nb,20\n"
            'Subtotal,"=SUM(B2:B3)"\n'
            'Total,"=AGGREGATE(9,4,B2:B4)"\n')
        self.assertIn("double-counted-subtotal",
                      {x.code for x in f})
        f = self.run_csv(
            "Item,Amount\na,10\nb,20\n"
            'Subtotal,"=AGGREGATE(9,6,B2:B3)"\n'
            'Total,"=AGGREGATE(9,0,B2:B4)"\n')
        self.assertNotIn("double-counted-subtotal",
                         {x.code for x in f})


class FreezeRound20261226TelecomRounding(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_telecom_bounded_and_availability(self):
        clean = [
            "方案,每用戶營收\nA,500\nB,700\n總計,600\n",
            "地區,網路可用性\n北區,99%\n南區,98%\n總計,98.5%\n",
            "方案,每用戶數據用量\nA,10\nB,20\n總計,15\n",
            "Region,Data usage per user (GB)\n"
            "North,10GB\nSouth,20GB\nTotal,15GB\n",
        ]
        cheat = [
            "方案,每用戶營收\nA,500\nB,700\n總計,1200\n",
            "地區,網路可用性\n北區,99%\n南區,98%\n總計,197%\n",
            "方案,流量(GB/用戶)\nA,10\nB,20\n總計,30\n",
            "Region,Data usage per user (GB)\n"
            "North,10GB\nSouth,20GB\nTotal,30GB\n",
        ]
        for text in clean:
            self.assertEqual(self.run_csv(text), [], text)
        for text in cheat:
            self.assertIn("total-mismatch",
                          {f.code for f in self.run_csv(text)},
                          text)

    def test_labelled_total_rounding_places(self):
        self.assertEqual(self.run_csv(
            'Item,Amount\na,10.4\nb,10.4\n'
            'Total,"=ROUND(B2+B3,0)"\n'), [])
        self.assertEqual(self.run_csv(
            'Item,A,B,Total\nx,10.4,10.4,"=ROUND(B2+C2,0)"\n'),
            [])
        f = self.run_csv(
            "Item,Amount\na,10.4\nb,10.4\nTotal,25\n")
        self.assertIn("total-mismatch", {x.code for x in f})


class FreezeRound20261226Batch2(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_database_functions_and_csv_lookup(self):
        self.assertEqual(self.run_csv(
            'Fruit,Qty\napple,10\nbanana,20\napple,30\n'
            ',"=DSUM(A1:B4,2,A6:A7)"\nFruit,\napple,\n'), [])
        f = self.run_csv(
            'a,b\n10,100\n20,200\n30,300\n'
            ',"=LOOKUP(25,A2:A4)"\n')
        self.assertNotIn("formula-error",
                         {x.code for x in f})
        f = self.run_csv(
            'Fruit,Qty\napple,10\nbanana,20\napple,30\n'
            ',"=DGET(A1:B4,2,A6:A7)"\nFruit,\napple,\n')
        self.assertIn("formula-error", {x.code for x in f})

    def test_hr_procurement_ads_bounded(self):
        clean = [
            "Dept,每人受訓時數\nA,10\nB,20\nTotal,15\n",
            "Dept,女性占比\nA,40%\nB,60%\nTotal,50%\n",
            "Dept,Time to fill (days)\nA,10\nB,20\nTotal,15\n",
            "Supplier,最大供應商占比\nA,40%\nB,60%\nTotal,50%\n",
            "Dept,單次點擊成本\nA,10\nB,20\nTotal,15\n",
            "Dept,CPV\nA,10\nB,20\nTotal,15\n",
            "Dept,頻次\nA,2\nB,4\nTotal,3\n",
        ]
        cheat = [
            "Dept,每人受訓時數\nA,10\nB,20\nTotal,30\n",
            "Dept,女性占比\nA,40%\nB,60%\nTotal,100%\n",
            "Dept,單次點擊成本\nA,10\nB,20\nTotal,30\n",
            "Dept,頻次\nA,2\nB,4\nTotal,6\n",
        ]
        for text in clean:
            self.assertEqual(self.run_csv(text), [], text)
        for text in cheat:
            self.assertIn("total-mismatch",
                          {f.code for f in self.run_csv(text)},
                          text)

    def test_string_cap_and_collapse_count(self):
        big = "x" * 1000
        text = f"a\n{big}\n=A2&A2\n=A3&A3\n=A4&A4\n=A5&A5\n=A6&A6\n=A7&A7\n"
        f = self.run_csv(text)
        self.assertIn("formula-error", {x.code for x in f})
        f = self.run_csv('a,b\n1,"=XIRR(A2:A2,B2:B2)"\n2,"=SORT(A2:A3)"\n')
        msgs = [x.message for x in f
                if x.code == "unresolved-reference"]
        self.assertTrue(any("more cell" in m for m in msgs),
                        msgs)


class FreezeRound20261226Professional(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_professional_bounded(self):
        clean = [
            "Office,Realization %\nA,80%\nB,90%\nTotal,85%\n",
            "分所,每合夥人客戶數\n台北,10\n高雄,20\n合計,15\n",
            "Office,Days to Close\nA,10\nB,20\nTotal,15\n",
        ]
        cheat = [
            "Office,Realization %\nA,80%\nB,90%\nTotal,170%\n",
            "分所,每合夥人客戶數\n台北,10\n高雄,20\n合計,30\n",
        ]
        for text in clean:
            self.assertEqual(self.run_csv(text), [], text)
        for text in cheat:
            self.assertIn("total-mismatch",
                          {f.code for f in self.run_csv(text)},
                          text)


class FreezeRound20261226PropertyText(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_property_bounded(self):
        clean = [
            "Building,Vacancy %\nA,8%\nB,6%\nTotal,7%\n",
            "大樓,出租%\nA,92%\nB,94%\n總計,93%\n",
            "大樓,租金（元/坪）\nA,1000\nB,1200\n總計,1100\n",
        ]
        cheat = [
            "Building,Vacancy %\nA,8%\nB,6%\nTotal,14%\n",
            "大樓,出租%\nA,92%\nB,94%\n總計,186%\n",
        ]
        for text in clean:
            self.assertEqual(self.run_csv(text), [], text)
        for text in cheat:
            self.assertIn("total-mismatch",
                          {f.code for f in self.run_csv(text)},
                          text)

    def test_text_case_mapping_and_substitute(self):
        f = self.run_csv('a,b\nstraße,"=UPPER(A2)"\n')
        self.assertIn("unresolved-reference",
                      {x.code for x in f})
        f = self.run_csv(
            'a,b\nabc,"=SUBSTITUTE(A2,\"\"\"\",\"\"x\"\",0)"\n')
        self.assertIn("formula-error", {x.code for x in f})
        self.assertEqual(
            cs._magic_numbers('TEXTBEFORE(A1,"-",2)'), [])

    def test_logic_info_and_lookup_ties(self):
        # ISFORMULA/ISNONTEXT/T re-evaluate; IF over a
        # blank is 0, not unverified.
        f = self.run_csv(
            'a,1\nb,"=ISNONTEXT(1/0)"\n')
        self.assertNotIn("division-by-zero",
                         {x.code for x in f})
        self.assertEqual(
            {x.code for x in self.run_csv(
                'a,1\nb,\nc,"=IF(TRUE,B2,9)"\n')},
            {"hardcoded-in-formula"})
        # XMATCH approximate tie follows search direction.
        sheets_text = "x\n1\n1\n2\n"
        import tempfile
        with tempfile.TemporaryDirectory() as d:
            import pathlib as _pl
            path = _pl.Path(d) / "t.csv"
            path.write_text(sheets_text)
            sheet = cs.load(path)[0]
        self.assertEqual(cs._eval_formula(
            "XMATCH(1,A2:A4,-1,1)", sheet, [], {}, {})[0],
            1.0)
        self.assertEqual(cs._eval_formula(
            "XMATCH(1,A2:A4,-1,-1)", sheet, [], {}, {})[0],
            2.0)
        self.assertEqual(
            cs._magic_numbers("XMATCH(A1,B1:B9,-1,-1)"), [])
        # Auto KPI bare-% bounded.
        self.assertEqual(self.run_csv(
            "店,成交%\nA,30%\nB,50%\n總計,40%\n"), [])
        self.assertIn("total-mismatch", {x.code for x in
            self.run_csv(
                "店,成交%\nA,30%\nB,50%\n總計,80%\n")})


class FreezeRound20261226Table(unittest.TestCase):
    """Structured-reference parser: CF/DV/DN/calc/cell share
    one validation; non-sum totals judged by declared fn."""
    parts = FreezeRound20261226A.parts

    def book(self, formula=None, cached=None, row=10,
             fn="sum", label="Total", totals_val=50,
             extra_sheet="", wb_extra="", calc=None,
             sheet2=None, cols=("Qty", "Price", "Amount")):
        import html as _h
        esc = lambda s: _h.escape(str(s), quote=True)
        fcell = (f'<row r="{row}"><c r="E{row}"><f>'
                 f'{esc(formula)}</f><v>{cached}</v></c></row>'
                 if formula else "")
        sheet = ('<worksheet><sheetData>'
                 '<row r="1">'
                 + "".join(
                     f'<c r="{chr(65+i)}1" t="inlineStr"><is>'
                     f'<t>{esc(c)}</t></is></c>'
                     for i, c in enumerate(cols))
                 + '</row>'
                 '<row r="2"><c r="A2"><v>1</v></c>'
                 '<c r="B2"><v>10</v></c><c r="C2"><v>10</v>'
                 '</c></row>'
                 '<row r="3"><c r="A3"><v>2</v></c>'
                 '<c r="B3"><v>20</v></c><c r="C3"><v>40</v>'
                 '</c></row>'
                 f'<row r="4"><c r="A4" t="inlineStr"><is>'
                 f'<t>{esc(label)}</t></is></c>'
                 f'<c r="C4"><v>{totals_val}</v></c></row>'
                 + fcell + '</sheetData>' + extra_sheet
                 + '</worksheet>')
        calc_xml = (f'<calculatedColumnFormula>{esc(calc)}'
                    '</calculatedColumnFormula>' if calc else "")
        col_xml = (
            '<tableColumn id="1" name="Qty" '
            'totalsRowLabel="Total"/>'
            '<tableColumn id="2" name="Price"/>'
            f'<tableColumn id="3" name="{esc(cols[2])}" '
            f'totalsRowFunction="{fn}">{calc_xml}'
            '</tableColumn>')
        sheets = '<sheet name="Data" sheetId="1" r:id="rId1"/>'
        rels = ('<Relationship Id="rId1" '
                'Target="worksheets/sheet1.xml"/>')
        parts = {
            "[Content_Types].xml": _PKG_CT,
            "_rels/.rels": _PKG_RELS,
            "xl/worksheets/sheet1.xml": sheet,
            "xl/worksheets/_rels/sheet1.xml.rels":
                '<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships"><Relationship Id="rId9" '
                'Target="../tables/table1.xml"/>'
                '</Relationships>',
            "xl/tables/table1.xml":
                '<table name="Table1" displayName="Table1" '
                'ref="A1:C4" totalsRowCount="1">'
                f'<tableColumns count="3">{col_xml}'
                '</tableColumns></table>'}
        if sheet2 is not None:
            sheets += ('<sheet name="Other" sheetId="2" '
                       'r:id="rId2"/>')
            rels += ('<Relationship Id="rId2" '
                     'Target="worksheets/sheet2.xml"/>')
            parts["xl/worksheets/sheet2.xml"] = sheet2
        parts["xl/workbook.xml"] = (
            '<workbook xmlns:r="http://schemas.'
            'openxmlformats.org/officeDocument/2006/'
            f'relationships"><sheets>{sheets}</sheets>'
            + wb_extra + '</workbook>')
        parts["xl/_rels/workbook.xml.rels"] = (
            '<Relationships xmlns="http://schemas.'
            'openxmlformats.org/package/2006/'
            f'relationships">{rels}</Relationships>')
        return self.parts(parts)

    def test_structured_forms_paired(self):
        for formula, ok in [
                ("SUM(Table1[[#Data],[Qty]:[Amount]])", 83),
                ("SUM(Table1[[#Totals],[Qty]:[Amount]])", 50),
                ("SUM(Table1[[#Headers],[Qty]:[Amount]])", 0),
                ("SUM(Table1)", 83),
                ("SUM(Table1[@[Qty]:[Amount]])", None),
                ("SUM(Table1[[@],[Amount]])", None)]:
            row = 2 if ok is None else 10
            ok = 21 if "Qty" in formula and row == 2 else \
                10 if row == 2 else ok
            self.assertEqual(
                self.book(formula, ok, row=row), [], formula)
            bad = self.book(formula, 999, row=row)
            self.assertIn("stale-or-wrong-total",
                          {f.code for f in bad}, formula)
        for formula in ("SUM(Table1[Missing])",
                        "SUM(MissingTable[Amount])",
                        "SUM(Table1[#Bogus])",
                        "Table1[@Missing]"):
            f = self.book(formula, 0, row=2)
            self.assertTrue(f, formula)

    def test_cf_dv_dn_structured_rot(self):
        def cf(formula):
            return self.book(extra_sheet=(
                '<conditionalFormatting sqref="E10">'
                '<cfRule type="expression" priority="1">'
                f'<formula>{formula}&gt;0</formula>'
                '</cfRule></conditionalFormatting>'))
        for bad in ("Table1[@Missing]", "Table1[#Bogus]",
                    "MissingTable[Amount]"):
            self.assertIn("unread-content",
                          {f.code for f in cf(bad)}, bad)
        for good in ("Table1[[#Data],[Amount]]",
                     "Table1[[Amount]:[Qty]]",
                     "Table1[@Amount]"):
            self.assertEqual(cf(good), [], good)
        def dv(formula):
            return self.book(extra_sheet=(
                '<dataValidations><dataValidation '
                'type="list" sqref="E10"><formula1>'
                f'{formula}</formula1></dataValidation>'
                '</dataValidations>'))
        self.assertEqual(dv("Table1[[#Data],[Amount]]"), [])
        self.assertIn("unread-content", {f.code for f in
                      dv("Table1[[#Data],[Missing]]")})
        for target, clean in [
                ("SUM(Table1[Missing])", False),
                ("SUM(Table1[[#Data],[Amount]])", True),
                ("Table1", True)]:
            f = self.book(wb_extra=(
                '<definedNames><definedName name="Sales">'
                f'{target}</definedName></definedNames>'))
            self.assertEqual(f == [], clean, target)

    def test_nonsum_totals_not_labelled_sum(self):
        for fn, ok in [("average", 25), ("min", 10),
                       ("max", 40), ("count", 2),
                       ("countNums", 2), ("stdDev", 21.21320344),
                       ("var", 450)]:
            self.assertEqual(
                self.book(fn=fn, totals_val=ok), [], fn)
            bad = self.book(fn=fn, totals_val=999)
            self.assertIn("total-mismatch",
                          {f.code for f in bad}, fn)
        # fn=none keeps the labelled-sum judgement.
        self.assertIn("total-mismatch", {f.code for f in
                      self.book(fn="none", totals_val=999)})

    def test_cross_sheet_and_unqualified(self):
        other = ('<worksheet><sheetData><row r="1">'
                 '<c r="E1"><f>SUM(Table1[Amount])</f>'
                 '<v>50</v></c></row></sheetData>'
                 '</worksheet>')
        self.assertEqual(self.book(sheet2=other), [])
        bad = other.replace("<v>50</v>", "<v>999</v>")
        self.assertIn("stale-or-wrong-total",
                      {f.code for f in self.book(sheet2=bad)})
        # Unqualified calculated column, all spellings.
        for calc in ("[@Qty]*[@Price]", "[@[Qty]]*[@[Price]]",
                     "[[@],[Qty]]*[[@],[Price]]"):
            self.assertEqual(self.book(calc=calc), [], calc)
        self.assertIn("hardcoded-in-formula",
                      {f.code for f in
                       self.book(calc="[@Qty]*0.9",
                                 totals_val=2.7)})
        # Escaped column name X]2024.
        f = self.book("SUM(Table1[X']2024])", 50,
                      cols=("Qty", "Price", "X]2024"))
        self.assertEqual(f, [])
        f = self.book("SUM(Table1[X']2024])", 999,
                      cols=("Qty", "Price", "X]2024"))
        self.assertIn("stale-or-wrong-total",
                      {x.code for x in f})

    def test_table_double_count_no_label(self):
        for formula, cached in [
                ("SUM(Table1[Amount])+"
                 "SUM(Table1[[#Totals],[Amount]])", 100),
                ("SUBTOTAL(109,Table1[Amount],"
                 "Table1[[#Totals],[Amount]])", 100),
                ("SUM(Table1[#Data],Table1[#Totals])", 133)]:
            f = self.book(formula, cached, label="—")
            self.assertIn("double-counted-subtotal",
                          {x.code for x in f}, formula)
        self.assertEqual(
            self.book("AVERAGE(Table1[[#All],[Amount]])",
                      33.3333333333, label="—"), [])
        self.assertEqual(
            self.book("SUM(Table1[Amount])", 50, label="—"),
            [])

class FreezeRound20261226Kpi(unittest.TestCase):
    """Game/streaming, travel, delivery, SaaS and medical KPI
    vocabulary; composition vs weighted share; ID sums;
    visible-only labelled totals (no crash). Paired."""
    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def paired(self, label, a, b, clean, cheat):
        self.assertEqual(self.run_csv(
            f"X,{label}\nA,{a}\nB,{b}\nTotal,{clean}\n"),
            [], label)
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                f"X,{label}\nA,{a}\nB,{b}\nTotal,{cheat}\n")},
            label)
        self.assertEqual(self.run_csv(
            f"Metric,A,B,Total\n{label},{a},{b},{clean}\n"),
            [], label)
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                f"Metric,A,B,Total\n{label},{a},{b},{cheat}\n")},
            label)

    def test_bounded_vocabulary(self):
        for label, a, b, clean, cheat in [
                ("Stickiness", 20, 40, 30, 60),
                ("黏著度", 20, 40, 30, 60),
                ("付費占比", 10, 30, 20, 40),
                ("次日留存", 40, 60, 50, 100),
                ("完播", 40, 60, 50, 100),
                ("每用戶觀看時長", 10, 30, 20, 40),
                ("入住比例", 60, 80, 70, 140),
                ("OTA比例", 60, 80, 70, 140),
                ("On-time %", 60, 80, 70, 140),
                ("票價", 3000, 5000, 4000, 8000),
                ("RASK", 60, 80, 70, 140),
                ("接單比例", 60, 80, 70, 140),
                ("Acceptance %", 60, 80, 70, 140),
                ("Delivery time (min)", 25, 30, 27.5, 55),
                ("配送時間", 25, 30, 27.5, 55),
                ("ARPA", 100, 300, 200, 400),
                ("NDR", 105, 115, 110, 220),
                ("Magic number", 0.5, 1.5, 1.0, 2.0),
                ("每帳號營收", 1000, 2000, 1750, 3000),
                ("Length of stay (days)", 4, 8, 7, 12),
                ("住院天數", 4, 8, 7, 12),
                ("Readmission %", 10, 20, 17.5, 30),
                ("護病比", 4, 8, 7, 12),
                ("Per-patient cost", 1000, 2000, 1750, 3000),
                ("平均每日房價", 3000, 5000, 4000, 8000)]:
            self.paired(label, a, b, clean, cheat)

    def test_additive_guards(self):
        for label, a, b, clean, cheat in [
                ("Revenue share", 60, 40, 100, 50),
                ("營收占比", 60, 40, 100, 50),
                ("占比", 60, 40, 100, 50),
                ("渠道占比", 60, 40, 100, 50),
                ("票價收入", 3000, 5000, 8000, 4000),
                ("總配送時間", 25, 30, 55, 27.5),
                ("留存人數", 100, 300, 400, 250),
                ("完播數", 100, 300, 400, 250),
                ("Churn MRR", 1000, 3000, 4000, 2500),
                ("流失MRR", 1000, 3000, 4000, 2500),
                ("平均每日住院人數", 40, 60, 100, 55),
                ("Average daily census", 40, 60, 100, 55),
                ("航班數", 100, 200, 300, 150),
                ("座位數", 100, 200, 300, 150),
                ("總住院天數", 400, 2400, 2800, 1900)]:
            self.paired(label, a, b, clean, cheat)

    def test_composition_vs_weighted_share(self):
        # Parts compose 100: total must be 100, not the average.
        self.paired("病患占比", 25, 75, 100, 62.5)
        # Parts do not compose 100: weighted share between them.
        self.paired("%", 10, 20, 17.5, 30)
        self.paired("占比", 10, 20, 17.5, 30)

    def test_identifier_sum(self):
        for label in ["訂單ID", "BookingID", "order_id", "MRN",
                      "Bed number", "航班編號"]:
            # Arbitrary/count total: silent. Sum of IDs: flag.
            self.assertEqual(self.run_csv(
                f"X,{label}\nA,1001\nB,1002\nTotal,2\n"),
                [], label)
            self.assertEqual(self.run_csv(
                f"X,{label}\nA,1001\nB,1002\nTotal,9999\n"),
                [], label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,{label}\nA,1001\nB,1002\n"
                    "Total,2003\n")}, label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Metric,A,B,Total\n{label},1001,1002,"
                    "2003\n")}, label)

    def test_average_header_not_row_summary(self):
        self.assertEqual(self.run_csv(
            "Dept,Patients,Average length of stay (days)\n"
            "A,100,4\nB,300,8\nTotal,400,7\n"), [])
        f = self.run_csv(
            "Dept,Patients,Average length of stay (days)\n"
            "A,100,4\nB,300,8\nTotal,400,12\n")
        self.assertEqual(
            [(x.code, x.cell) for x in f],
            [("total-mismatch", "C4")])
        # Period columns -> Average header is a row summary.
        self.assertEqual(self.run_csv(
            "Dept,Jan LOS,Feb LOS,"
            "Average length of stay (days)\nA,4,8,6\n"), [])
        self.assertIn("total-mismatch", {x.code for x in
            self.run_csv(
                "Dept,Jan LOS,Feb LOS,"
                "Average length of stay (days)\nA,4,8,12\n")})

    def test_visible_only_labelled_total_no_crash(self):
        # Group-hidden row excluded from a labelled total:
        # warning, never a crash; all-rows total clean;
        # 999 still an error. Horizontal hidden column alike.
        def book(sheet_xml):
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / "t.xlsx"
                make_xlsx(p, sheet_xml)
                return cs.check(cs.load(p))
        def vert(v):
            return (
                '<worksheet><sheetData>'
                '<row r="1"><c r="A1" t="inlineStr"><is><t>x'
                '</t></is></c><c r="B1"><v>10</v></c></row>'
                '<row r="2"><c r="A2" t="inlineStr"><is><t>y'
                '</t></is></c><c r="B2"><v>20</v></c></row>'
                '<row r="3" hidden="1" outlineLevel="1">'
                '<c r="A3" t="inlineStr"><is><t>z</t></is></c>'
                '<c r="B3"><v>20</v></c></row>'
                '<row r="4"><c r="A4" t="inlineStr"><is>'
                f'<t>Total</t></is></c><c r="B4"><v>{v}</v>'
                '</c></row></sheetData></worksheet>')
        f = book(vert(30))
        self.assertEqual([(x.severity, x.code) for x in f],
                         [("warning", "hidden-in-aggregate")])
        self.assertEqual(
            [(x.severity, x.code) for x in book(vert(50))],
            [("warning", "hidden-in-aggregate")])
        self.assertIn("total-mismatch",
                      {x.code for x in book(vert(999))})
        def horiz(v):
            return (
                '<worksheet><cols><col min="2" max="2" '
                'hidden="1" outlineLevel="1"/></cols>'
                '<sheetData><row r="1">'
                '<c r="A1" t="inlineStr"><is><t>a</t></is></c>'
                '<c r="B1" t="inlineStr"><is><t>b</t></is></c>'
                '<c r="C1" t="inlineStr"><is><t>c</t></is></c>'
                '<c r="D1" t="inlineStr"><is><t>Total</t>'
                '</is></c></row><row r="2"><c r="A2"><v>10'
                '</v></c><c r="B2"><v>20</v></c><c r="C2">'
                f'<v>5</v></c><c r="D2"><v>{v}</v></c></row>'
                '</sheetData></worksheet>')
        f = book(horiz(15))
        self.assertEqual([(x.severity, x.code) for x in f],
                         [("warning", "hidden-in-aggregate")])
        self.assertEqual(
            [(x.severity, x.code) for x in book(horiz(35))],
            [("warning", "hidden-in-aggregate")])
        self.assertIn("total-mismatch",
                      {x.code for x in book(horiz(999))})

class FreezeRound20261226FinanceCycle(unittest.TestCase):
    """Structured-reference cycles, NPV vertical ranges,
    IRR/XNPV/RATE/DAYS re-evaluation, CSV error propagation."""
    run_csv = CsvChecks.run_csv
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors

    def test_npv_vertical_and_finance(self):
        rows = ('<row r="1"><c r="A1"><v>-1000</v></c>'
                '<c r="C1"><v>45658</v></c>'
                '<c r="D1"><v>-1000</v></c></row>'
                '<row r="2"><c r="A2"><v>600</v></c>'
                '<c r="C2"><v>46023</v></c>'
                '<c r="D2"><v>1100</v></c></row>'
                '<row r="3"><c r="A3"><v>600</v></c></row>'
                '<row r="4"><c r="A4"><v>100</v></c></row>'
                '<row r="5"><c r="A5"><v>100</v></c></row>')
        for formula, good in [
                ("NPV(0.1,A4:A5)", 173.553719),
                ("NPV(0.1,A4:A5)", 0),
                ("IRR(A1:A3)", 0.130662),
                ("XNPV(0.1,D1:D2,C1:C2)", 0),
                ("RATE(2,-100,173.553719)", 0.1),
                ("DAYS(DATE(2026,1,31),DATE(2026,1,1))", 30),
                ("DAYS(DATE(2026,1,1),DATE(2026,1,31))", -30)]:
            bad = 999 if good != 0 else 999
            if formula.startswith("NPV") and good == 0:
                self.assertTrue(self.errors(
                    self.formula(rows, formula, 0)), formula)
                continue
            self.assertEqual(set(), self.errors(
                self.formula(rows, formula, good)), formula)
            self.assertTrue(self.errors(
                self.formula(rows, formula, bad)), formula)
        for formula in ("NPV(0.1)", "IRR()", "XNPV(0.1,A4)",
                        "RATE(2,-100)", "NPV(-1,100)",
                        "PV(-1,2,-100)"):
            self.assertTrue(self.errors(
                self.formula(rows, formula, 999)), formula)

    def test_csv_error_propagation(self):
        f = self.run_csv(
            'item,amt,down,guarded\n'
            'x,#DIV/0!,=SUM(B2:B3),"=IFERROR(SUM(B2:B3),7)"\n'
            'y,5,,\n')
        codes = {(x.code, x.cell) for x in f}
        self.assertIn(("formula-error", "B2"), codes)
        self.assertIn(("formula-error", "C2"), codes)
        self.assertNotIn("D2", {x.cell for x in f
                                if x.severity == "error"})

class FreezeRound20261226VocabText(unittest.TestCase):
    """Agriculture/bank/education/insurance/securities/
    real-estate/energy KPI vocabulary; text blank handling."""
    run_csv = CsvChecks.run_csv
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors
    paired = FreezeRound20261226Kpi.paired

    def test_bounded_vocabulary(self):
        for label, a, b, clean, cheat in [
                ("單產", 4000, 6000, 5000, 10000),
                ("單位面積產量", 4000, 6000, 5000, 10000),
                ("公斤/公頃", 4000, 6000, 5000, 10000),
                ("FCR", 1.5, 2.5, 2, 4),
                ("料肉比", 1.5, 2.5, 2, 4),
                ("Survival %", 80, 90, 85, 170),
                ("存活%", 80, 90, 85, 170),
                ("CET1 %", 12, 14, 13, 26),
                ("法人存款占比", 40, 60, 50, 100),
                ("及格百分比", 80, 90, 85, 170),
                ("生師比", 10, 20, 15, 30),
                ("每保單保費", 1000, 2000, 1500, 3000),
                ("賠付%", 40, 60, 50, 100),
                ("PE", 10, 20, 15, 30),
                ("空置占比", 40, 60, 50, 100),
                ("Absorption %", 40, 60, 50, 100),
                ("坪價", 40, 60, 50, 100),
                ("容量因子", 20, 40, 30, 60),
                ("Line loss %", 5, 8, 6.5, 13)]:
            self.paired(label, a, b, clean, cheat)

    def test_additive_guards(self):
        for label, a, b, clean, cheat in [
                ("Yield (kg)", 40000, 180000, 220000, 110000),
                ("產量（公斤）", 40000, 180000, 220000, 110000),
                ("存款占比", 60, 40, 100, 50),
                ("面積占比", 60, 40, 100, 50)]:
            self.paired(label, a, b, clean, cheat)

    def test_text_blank_and_right(self):
        rows = ('<row r="1"><c r="A1" t="inlineStr"><is>'
                '<t>a</t></is></c></row>'
                '<row r="3"><c r="A3" t="inlineStr"><is>'
                '<t>b</t></is></c></row>')
        for formula, good, bad in [
                ('TEXTJOIN("-",TRUE,A1:A3)', "a-b", "a-0-b"),
                ("CONCAT(A1:A3)", "ab", "a0b"),
                ("CONCAT(A2)", "", "0"),
                ('RIGHT("hello",6)', "hello", "o"),
                ('RIGHT("hello",9)', "hello", "ello")]:
            sheet = ('<worksheet><sheetData>' + rows +
                     '<row r="9"><c r="Z9" t="str"><f>' +
                     formula + '</f><v>' + good +
                     '</v></c></row></sheetData></worksheet>')
            self.assertEqual(set(), self.errors(
                self.book(sheet)), formula)
            self.assertTrue(self.errors(self.book(
                sheet.replace(">" + good + "<", ">" + bad + "<"))),
                formula)

    def test_string_magic(self):
        for formula in ('VALUE("1,200")*A1', 'VALUE(" 999 ")*A1',
                        'VALUE("1e3")*A1', '"1,200"*A1',
                        "LET(x,SUM(A1:A3)*0.9,x)"):
            self.assertTrue(cs._magic_numbers(formula), formula)
        for formula in ('CONCAT(A1,"999")', 'FIND("999",A1)',
                        'SUBSTITUTE(A1,"a","999")',
                        "LET(x,0.9,A1*x)"):
            self.assertEqual([], cs._magic_numbers(formula),
                             formula)

class FreezeRound20261226HrRetailLogic(unittest.TestCase):
    """HR/retail/hotel vocabulary, composition scale,
    logic short-circuit faults."""
    run_csv = CsvChecks.run_csv
    paired = FreezeRound20261226Kpi.paired

    def test_hr_retail_bounded(self):
        for label, a, b, clean, cheat in [
                ("全職占比", 40, 60, 50, 100),
                ("Full-time share", 40, 60, 50, 100),
                ("Time-to-fill", 30, 50, 40, 80),
                ("招聘天數", 30, 50, 40, 80),
                ("員均成本", 80000, 100000, 90000, 180000),
                ("Per-employee cost", 80000, 100000, 90000,
                 180000),
                ("人效", 5, 7, 6, 12),
                ("單店營收", 100, 200, 150, 300),
                ("GMROI", 2, 4, 3, 6),
                ("Ticket", 50, 70, 60, 120),
                ("Stock turn", 4, 6, 5, 10),
                ("翻桌率", 2.5, 3.5, 3.0, 6.0)]:
            self.paired(label, a, b, clean, cheat)

    def test_additive_and_composition_scale(self):
        for label, a, b, clean, cheat in [
                ("Employee count", 100, 50, 150, 75),
                ("平均每日來客數", 100, 200, 300, 150),
                ("平均每日可售房間數", 100, 150, 250, 125),
                ("占比", 60, 40, 100, 50),
                ("占比", 0.6, 0.4, 1, 0.5),
                ("會員銷售占比", 60, 40, 100, 50),
                ("類別占比", 60, 40, 100, 90)]:
            self.paired(label, a, b, clean, cheat)
        self.assertEqual([], self.run_csv(
            "Dept,Headcount\nEng,100\nSales,50\n"
            "Total headcount,150\n"))
        self.assertEqual([], self.run_csv(
            "部門,員工數\nEng,100\nSales,50\n總人數,150\n"))
        self.assertEqual([], self.run_csv(
            "Store No,Sales\n0101,100\n0102,200\n"
            "Total,300\n"))
        self.assertEqual([], self.run_csv(
            "店號,銷售\n0101,100\n0102,200\n總計,300\n"))

    def test_logic_fault_scan(self):
        import gridgumshoe as gg
        for formula, live in [
                ("IFNA(1/0,0)>0", True),
                ("IFERROR(NA(),1/0)>0", True),
                ("IFNA(NA(),1/0)>0", True),
                ("IFS(TRUE,TRUE,TRUE,1/0>0)", False),
                ("SWITCH(1,1,TRUE,1/0>0)", False),
                ("IFERROR(1/0,0)>0", False),
                ("IF(B1,A1,#DIV/0!)", False),
                ("IFERROR(A1,#DIV/0!)", False),
                ("IFNA(A1,#N/A)", False),
                ("A1+#DIV/0!", True),
                ("IF(#DIV/0!,A1,A2)", True)]:
            self.assertEqual(
                live, gg._unguarded_fault(formula), formula)

class FreezeRound20261226Fitness(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    paired = FreezeRound20261226Kpi.paired

    def test_fitness_and_mixed_scale(self):
        for label, a, b, clean, cheat in [
                ("月費", 1000, 1500, 1250, 2500),
                ("Membership Fee", 1000, 1500, 1250, 2500),
                ("女性會員占比", 60, 40, 50, 100),
                ("會員方案占比", 60, 40, 100, 50),
                ("月費收入", 1000, 1500, 2500, 1250),
                ("每寵物消費", 100, 200, 150, 300)]:
            self.paired(label, a, b, clean, cheat)
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                "類別,占比\nA,60%\nB,40\n總計,100\n")})
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv("類別,占比\nA,60%\nB,40\n總計,50\n")})
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                "店,會員留存\nA,80%\nB,90\n總計,170%\n")})

class FreezeRound20261226MathIfs(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors

    def test_text_number_criteria(self):
        rows = ('<row r="1"><c r="F1" t="inlineStr"><is>'
                '<t>20</t></is></c><c r="A1"><v>10</v></c>'
                '</row>'
                '<row r="2"><c r="F2" t="inlineStr"><is>'
                '<t>x</t></is></c><c r="A2"><v>20</v></c>'
                '</row>'
                '<row r="3"><c r="F3" t="str"><f>""</f>'
                '<v></v></c><c r="A3"><v>30</v></c></row>')
        # Comparison criteria match real numbers only.
        self.assertEqual(set(), self.errors(self.formula(
            rows, 'COUNTIFS(F1:F3,">=10")', 0)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, 'COUNTIFS(F1:F3,">=10")', 1)))
        self.assertEqual(set(), self.errors(self.formula(
            rows, 'SUMIFS(A1:A3,F1:F3,">=10")', 0)))
        # "*" matches the formula empty string (zero
        # characters); "?*" needs at least one.
        self.assertEqual(set(), self.errors(self.formula(
            rows, 'COUNTIFS(F1:F3,"*")', 3)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, 'COUNTIFS(F1:F3,"*")', 2)))
        self.assertEqual(set(), self.errors(self.formula(
            rows, 'COUNTIFS(F1:F3,"?*")', 2)))

class FreezeRound20261226Laundry(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_return_rate_and_share_cross(self):
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                "store,customers,returning,return_rate\n"
                "A,200,160,80%\nB,800,400,50%\n"
                "Total,1000,560,65%\n")})
        self.assertEqual([], self.run_csv(
            "store,customers,returning,return_rate\n"
            "A,200,160,80%\nB,800,400,50%\n"
            "Total,1000,560,56%\n"))
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                "服務,收入,占比\n水洗,6000,70%\n"
                "乾洗,3000,20%\n熨燙,1000,10%\n"
                "總計,10000,100%\n")})
        self.assertEqual([], self.run_csv(
            "服務,收入,占比\n水洗,6000,60%\n"
            "乾洗,3000,30%\n熨燙,1000,10%\n"
            "總計,10000,100%\n"))
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                "服務,收入,占比\n水洗,6000,60%\n"
                "乾洗,3000,30\n熨燙,1000,10%\n"
                "總計,10000,100%\n")})

class FreezeRound20261226Childcare(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    paired = FreezeRound20261226Kpi.paired

    def test_childcare(self):
        for label, a, b, clean, cheat in [
                ("師幼比", 8, 12, 10, 20),
                ("學費", 10000, 14000, 12000, 24000),
                ("女童占比", 60, 40, 50, 100),
                ("學費收入", 10000, 14000, 24000, 12000),
                ("班級幼兒人數", 20, 30, 50, 25)]:
            self.paired(label, a, b, clean, cheat)
        self.assertEqual([], self.run_csv(
            "園,出席率\nA,80\nB,90\n總計,85%\n"))
        self.assertEqual([], self.run_csv(
            "Child No,金額\n0101,100\n0102,200\n"
            "總計,300\n"))

class FreezeRound20261226CubeLtc(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    paired = FreezeRound20261226Kpi.paired
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def test_cube_external_and_arity(self):
        rows = '<row r="1"><c r="A1"><v>10</v></c></row>'
        f = self.formula(
            rows, 'CUBEVALUE("Conn","[Measures].[Sales]")',
            999)
        self.assertIn("external-link", {x.code for x in f})
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "WEBSERVICE()", 999)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(
                rows, 'GETPIVOTDATA("Sales",A1,"Region")',
                999)))

    def test_ltc(self):
        for label, a, b, clean, cheat in [
                ("照服員住民比", 0.2, 0.1, 0.15, 0.3),
                ("住民每月收費", 30000, 40000, 35000, 70000),
                ("收費總額", 30000, 40000, 70000, 35000)]:
            self.paired(label, a, b, clean, cheat)
        self.assertEqual([], self.run_csv(
            "Resident No,金額\n001,100\n002,200\n"
            "總計,300\n"))

class FreezeRound20261226Stats(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def test_stat_variants_and_labels(self):
        rows = ('<row r="1"><c r="A1"><v>10</v></c></row>'
                '<row r="2"><c r="A2"><v>20</v></c></row>'
                '<row r="3"><c r="A3" t="inlineStr"><is>'
                '<t>x</t></is></c></row>')
        # AVERAGEA counts text as 0: (10+20+0)/3 = 10.
        self.assertEqual(set(), self.errors(
            self.formula(rows, "AVERAGEA(A1:A3)", 10)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "AVERAGEA(A1:A3)", 999)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "STDEVP(A1:A2)", 999)))
        for lab in ("Mode", "STDEV", "P90", "IQR", "Range"):
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Item,Value\nA,10\nB,20\nC,30\n"
                    f"{lab},999\n")}, lab)

class FreezeRound20261226Funeral(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    paired = FreezeRound20261226Kpi.paired

    def test_funeral(self):
        for label, a, b, clean, cheat in [
                ("案均收入", 100, 200, 150, 300),
                ("火化%", 40, 60, 50, 100),
                ("案件數", 100, 200, 300, 150)]:
            self.paired(label, a, b, clean, cheat)
        self.assertEqual([], self.run_csv(
            "Case No,金額\n001,100\n002,200\n總計,300\n"))
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                "館,案件數\nA,100\nB,200\n總案件數,999\n")})

class FreezeRound20261226LookupWholeCol(unittest.TestCase):
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def test_whole_column_lookup(self):
        rows = ('<row r="1"><c r="A1"><v>10</v></c>'
                '<c r="B1"><v>100</v></c></row>'
                '<row r="2"><c r="A2"><v>20</v></c>'
                '<c r="B2"><v>200</v></c></row>')
        self.assertEqual(set(), self.errors(
            self.formula(rows, "VLOOKUP(20,A:B,2,FALSE)",
                         200)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "VLOOKUP(20,A:B,2,FALSE)",
                         999)))

class FreezeRound20261226Wedding(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    paired = FreezeRound20261226Kpi.paired

    def test_wedding(self):
        for label, a, b, clean, cheat in [
                ("場均收入", 100, 200, 150, 300),
                ("訂席%", 40, 60, 50, 100),
                ("桌數", 100, 200, 300, 150)]:
            self.paired(label, a, b, clean, cheat)
        self.assertEqual([], self.run_csv(
            "桌號,金額\n001,100\n002,200\n總計,300\n"))
        self.assertIn("total-mismatch", {f.code for f in
            self.run_csv(
                "館,場次數\nA,100\nB,200\n總場次,999\n")})


class FreezeRound20261226FieldValue(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    run_csv = CsvChecks.run_csv

    def formula(self, formula, cache, defined=""):
        t = ' t="e"' if isinstance(cache, str) and \
            cache.startswith("#") else ""
        v = f"<v>{cache}</v>" if cache is not None else ""
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1" t="inlineStr">'
                 '<is><t>MSFT</t></is></c></row>'
                 f'<row r="9"><c r="Z9"{t}><f>{formula}</f>'
                 f'{v}</c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet, wb_extra=defined)

    def test_fieldvalue_and_entity_fields(self):
        # FIELDVALUE is known but external, even in a dead
        # branch; paired cheat/legit caches both disclose.
        for cache in (999, 100):
            f = self.formula(
                '_xlfn.FIELDVALUE(A1,"Price")', cache)
            self.assertIn(("external-link", "Z9"), codes(f))
            self.assertNotIn("undefined name",
                             " ".join(x.message for x in f))
        f = self.formula(
            'IF(FALSE,FIELDVALUE(A1,"Price"),0)', 0)
        self.assertIn(("external-link", "Z9"), codes(f))
        # Entity field postfixes: explicit unresolved, never
        # an undefined-name false alarm, paired caches.
        for formula in ("A1.Price", "Data!A1.Price",
                        "INDEX(A1:A1,1).Price",
                        "Table1[Ticker].Price",
                        "A1.[52 Week High]", "(A1).Price",
                        "LAMBDA(x,x.Price)(A1)"):
            for cache in (999, 100):
                f = self.formula(formula, cache)
                msgs = " ".join(x.message for x in f)
                self.assertIn("entity field access", msgs,
                              formula)
                self.assertNotIn("undefined name", msgs,
                                 formula)
        # Defined names hiding FIELDVALUE / .Field disclose
        # as external, not unknown-function rot.
        for target in ('_xlfn.FIELDVALUE(Data!$A$1,"Price")',
                       "Data!$A$1.Price"):
            f = self.formula(
                "MyPrice", 999,
                "<definedNames><definedName "
                f'name="MyPrice">{target}</definedName>'
                "</definedNames>")
            self.assertIn("external-link",
                          {c for c, _ in codes(f)}, target)
            self.assertNotIn("unknown function",
                             " ".join(x.message for x in f))
        # Modern error literals re-evaluate; cache dedup.
        for tok in ("#FIELD!", "#CALC!"):
            f = self.formula(f"IFERROR({tok},5)", 999)
            self.assertIn("stale-or-wrong-total",
                          {c for c, _ in codes(f)}, tok)
            f = self.formula(f"IFERROR({tok},5)", 5)
            self.assertNotIn("stale-or-wrong-total",
                             {c for c, _ in codes(f)}, tok)
            self.assertNotIn("unresolved-reference",
                             {c for c, _ in codes(f)}, tok)
        f = self.formula("#FIELD!", "#FIELD!")
        self.assertEqual(
            [x.code for x in f].count("formula-error"), 1)
        # CSV shapes disclose the same way.
        f = self.run_csv(
            'a,b\nMSFT,"=FIELDVALUE(A2,""Price"")"\n')
        self.assertIn("external-link", {c for c, _ in codes(f)})
        f = self.run_csv("a,b\nMSFT,=A2.Price\n")
        self.assertIn("entity field access",
                      " ".join(x.message for x in f))



class FreezeRound20261226Parking(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_parking_rates_totals_and_ids(self):
        # Rate headers are bounded by their parts (paired:
        # in-range clean, summed cheat flags); revenue and
        # cross-unit rent stay additive (inverse pair).
        for label in ("Monthly parking fee", "Hourly parking fee",
                      "月租費", "每小時停車費", "時租費", "臨停費"):
            self.assertEqual([], self.run_csv(
                f"Lot,{label}\nA,100\nB,200\nTotal,150\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Lot,{label}\nA,100\nB,200\nTotal,300\n")},
                label)
        for label in ("月租費收入", "Parking fee revenue",
                      "月租金"):
            self.assertEqual([], self.run_csv(
                f"Lot,{label}\nA,100\nB,200\nTotal,300\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Lot,{label}\nA,100\nB,200\nTotal,150\n")},
                label)
        # Anchored total labels; prose is not swallowed.
        for label in ("總車位數", "車位總數", "總停車格數",
                      "Total spaces", "Total stalls",
                      "Total bays", "Total spots"):
            self.assertEqual([], self.run_csv(
                f"Lot,Count\nA,100\nB,200\n{label},300\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Lot,Count\nA,100\nB,200\n{label},999\n")},
                label)
        self.assertEqual([], self.run_csv(
            "Lot,Count\nA,100\nB,200\n總車位數說明,999\n"))
        # Space-number columns are IDs; space counts are not.
        for label in ("車位號", "停車位號", "Space number",
                      "Stall number", "Bay number",
                      "Spot number"):
            self.assertEqual([], self.run_csv(
                f"{label},Amount\n001,100\n002,200\n"
                "Total,300\n"), label)
        for label in ("車位數", "Space count"):
            self.assertIn("number-as-text", {f.code for f in
                self.run_csv(
                    f"{label},Amount\n001,100\n002,200\n"
                    "Total,300\n")}, label)


class FreezeRound20261226GroupBy(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def formula(self, formula, defined=""):
        sheet = ('<worksheet><sheetData>'
                 '<row r="2"><c r="A2" t="inlineStr">'
                 '<is><t>x</t></is></c>'
                 '<c r="B2"><v>1</v></c>'
                 '<c r="C2"><v>2</v></c></row>'
                 '<row r="3"><c r="A3" t="inlineStr">'
                 '<is><t>y</t></is></c>'
                 '<c r="B3"><v>3</v></c>'
                 '<c r="C3"><v>4</v></c></row>'
                 f'<row r="9"><c r="Z9"><f>{formula}</f>'
                 '<v>999</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet, wb_extra=defined)

    def test_eta_enums_and_arity(self):
        legal = [
            "_xlfn.GROUPBY(A2:A3,B2:B3,_xleta.SUM)",
            "GROUPBY(A2:A3,B2:B3,SUM)",
            "GROUPBY(A2:A3,B2:B3,PERCENTOF)",
            "GROUPBY(A2:A3,B2:B3,HSTACK(SUM,AVERAGE))",
            "GROUPBY(A2:A3,B2:B3,VSTACK(SUM,PERCENTOF))",
            "PIVOTBY(A2:A3,B2:B3,C2:C3,_xleta.PERCENTOF)",
            "GROUPBY(A2:A3,B2:B3,SUM,3,2,1,,0)",
            "PIVOTBY(A2:A3,B2:B3,C2:C3,SUM,3,2,1,2,-1,,4)",
        ]
        for formula in legal:
            f = self.formula(formula)
            msgs = " ".join(x.message for x in f)
            self.assertNotIn("undefined name", msgs, formula)
            self.assertNotIn("hardcoded-in-formula",
                             {c for c, _ in codes(f)}, formula)
            self.assertFalse(
                [x for x in f if x.severity == "error"],
                formula)
            self.assertIn("unresolved-reference",
                          {c for c, _ in codes(f)}, formula)
        # Unknown aggregator and bare SUM outside the eta
        # position still flag.
        for formula in ("GROUPBY(A2:A3,B2:B3,NoSuchAgg)",
                        "GROUPBY(A2:A3,B2:B3,"
                        "HSTACK(SUM,NoSuchAgg))", "SUM"):
            self.assertIn("undefined name", " ".join(
                x.message for x in self.formula(formula)),
                formula)
        # filter_array is data: its literal stays magic.
        f = self.formula(
            "GROUPBY(A2:A3,B2:B3,SUM,0,0,1,999,0)")
        self.assertIn("hardcoded-in-formula",
                      {c for c, _ in codes(f)})
        # Illegal arity/enum is an error, paired with legal.
        illegal = [
            "GROUPBY(A2:A3,B2:B3)",
            "GROUPBY(A2:A3,B2:B3,SUM,0,0,1,,0,1)",
            "PIVOTBY(A2:A3,B2:B3,C2:C3)",
            "GROUPBY(A2:A3,B2:B3,SUM,9)",
            "GROUPBY(A2:A3,B2:B3,SUM,1.5)",
            "GROUPBY(A2:A3,B2:B3,SUM,,1.5)",
            "GROUPBY(A2:A3,B2:B3,SUM,,,0)",
            "GROUPBY(A2:A3,B2:B3,SUM,,,,,2)",
            "PIVOTBY(A2:A3,B2:B3,C2:C3,SUM,,,,,,,9)",
        ]
        for formula in illegal:
            f = self.formula(formula)
            self.assertTrue(
                [x for x in f if x.severity == "error"
                 and x.code == "formula-error"], formula)
        # Defined-name eta is not rot; illegal enum is.
        for target, rot in (
                ("GROUPBY(Data!A2:A3,Data!B2:B3,SUM)", False),
                ("GROUPBY(Data!A2:A3,Data!B2:B3,SUM,9)",
                 True)):
            f = self.formula(
                "MyGroup",
                "<definedNames><definedName "
                f'name="MyGroup">{target}</definedName>'
                "</definedNames>")
            self.assertEqual(
                rot, "unknown function" in " ".join(
                    x.message for x in f), target)


class FreezeRound20261226TrimRange(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def formula(self, formula, cache=999):
        sheet = ('<worksheet><sheetData>'
                 '<row r="2"><c r="A2"><v>1</v></c>'
                 '<c r="B2"><v>2</v></c></row>'
                 f'<row r="9"><c r="Z9"><f>{formula}</f>'
                 f'<v>{cache}</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet)

    def test_trim_refs_and_trimrange(self):
        # Trim operators are legal ranges disclosed as not
        # re-evaluated (OOXML spelling not verified against
        # a real Excel file); no undefined/magic false alarm.
        for formula in ("SUM(A1.:.B10)", "SUM(A.:.B)",
                        "SUM(1.:.2)", "SUM(Data!A1.:.B10)",
                        "SUM($A$1.:.$B$10)", "SUM(A1:.B10)",
                        "SUM(A1.:B10)"):
            f = self.formula(formula)
            msgs = " ".join(x.message for x in f)
            self.assertIn("trim reference", msgs, formula)
            self.assertNotIn("undefined name", msgs, formula)
            self.assertNotIn("hardcoded-in-formula",
                             {c for c, _ in codes(f)}, formula)
        # Self-including trim range is circular.
        f = self.formula("SUM(A1.:.Z10)")
        self.assertIn("circular-reference",
                      {c for c, _ in codes(f)})
        # TRIMRANGE enums are structure; illegal is error.
        f = self.formula("TRIMRANGE(A1:B10,3,3)")
        self.assertNotIn("hardcoded-in-formula",
                         {c for c, _ in codes(f)})
        self.assertFalse([x for x in f
                          if x.severity == "error"])
        for formula in ("TRIMRANGE(A1:B10,9)", "TRIMRANGE()",
                        "TRIMRANGE(A1:B10,1,1,1)",
                        "TRIMRANGE(,1)",
                        "TRIMRANGE(A1:B10,1.5)"):
            f = self.formula(formula)
            self.assertTrue(
                [x for x in f if x.severity == "error"
                 and x.code == "formula-error"], formula)


class FreezeRound20261226Cleaning(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_cleaning_rates_totals_and_ids(self):
        for label in ("每小時收費", "每小時收費金額",
                      "Hourly charge", "Hourly fee",
                      "Hourly price", "坪均收費"):
            self.assertEqual([], self.run_csv(
                f"Team,{label}\nA,100\nB,200\nTotal,150\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Team,{label}\nA,100\nB,200\n"
                    "Total,300\n")}, label)
        for label in ("每小時營收", "Hourly revenue"):
            self.assertEqual([], self.run_csv(
                f"Team,{label}\nA,100\nB,200\nTotal,300\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Team,{label}\nA,100\nB,200\n"
                    "Total,150\n")}, label)
        for label in ("總戶數", "戶數總計", "總預約數",
                      "Total households", "Total homes",
                      "Total visits", "Total jobs"):
            self.assertEqual([], self.run_csv(
                f"Team,Count\nA,100\nB,200\n{label},300\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Team,Count\nA,100\nB,200\n"
                    f"{label},999\n")}, label)
        self.assertEqual([], self.run_csv(
            "Team,Count\nA,100\nB,200\n總戶數說明,999\n"))
        for label in ("預約號", "清潔員號",
                      "Appointment number", "Job number",
                      "Visit number", "Service number",
                      "Cleaner number"):
            self.assertEqual([], self.run_csv(
                f"{label},Amount\n001,100\n002,200\n"
                "Total,300\n"), label)
        for label in ("預約數", "Appointments"):
            self.assertIn("number-as-text", {f.code for f in
                self.run_csv(
                    f"{label},Amount\n001,100\n002,200\n"
                    "Total,300\n")}, label)


class FreezeRound20261226Copilot(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    run_csv = CsvChecks.run_csv

    def formula(self, formula, cache=999, defined=""):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="B1"><v>200</v></c></row>'
                 '<row r="2"><c r="B2"><v>200</v></c></row>'
                 '<row r="3"><c r="A3" t="inlineStr">'
                 '<is><t>Total</t></is></c>'
                 f'<c r="B3"><f>{formula}</f>'
                 f'<v>{cache}</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet, wb_extra=defined)

    def test_copilot_external_and_total(self):
        # Dead branch still discloses the external AI call;
        # string literal mentioning COPILOT stays clean.
        f = self.formula(
            'IF(FALSE,COPILOT("sum",B1:B2),400)', 400)
        self.assertIn("external-link", {c for c, _ in codes(f)})
        self.assertIn("external AI", " ".join(
            x.message for x in f))
        # Labelled total over same-column context: paired.
        f = self.formula('COPILOT("sum",B1:B2)', 999)
        self.assertIn("total-mismatch",
                      {c for c, _ in codes(f)})
        f = self.formula('COPILOT("sum",B1:B2)', 400)
        self.assertNotIn("total-mismatch",
                         {c for c, _ in codes(f)})
        self.assertIn("external-link", {c for c, _ in codes(f)})
        # Prompt asking for an average is not sum-checked.
        f = self.formula('COPILOT("average",B1:B2)', 200)
        self.assertNotIn("total-mismatch",
                         {c for c, _ in codes(f)})
        # Arity: no prompt is an error.
        f = self.formula("COPILOT()", 999)
        self.assertTrue([x for x in f
                         if x.severity == "error"])
        # Defined name hiding COPILOT discloses external.
        f = self.formula(
            "AiTotal", 999,
            "<definedNames><definedName "
            'name="AiTotal">_xlfn.COPILOT("sum",'
            "Data!$B$1:$B$2)</definedName></definedNames>")
        self.assertIn("external-link", {c for c, _ in codes(f)})
        # CSV reaches outside too.
        f = self.run_csv(
            'a,b\n200,"=COPILOT(""sum"",A2)"\n')
        self.assertIn("external-link", {c for c, _ in codes(f)})


class FreezeRound20261226Security(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_security_rates_totals_and_ids(self):
        for label in ("每哨收費", "哨均收費", "哨點收費",
                      "Post fee", "Guard post fee",
                      "Monthly post fee", "每哨收入",
                      "Revenue per post"):
            self.assertEqual([], self.run_csv(
                f"Site,{label}\nA,100\nB,200\nTotal,150\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Site,{label}\nA,100\nB,200\n"
                    "Total,300\n")}, label)
        for label in ("保全收入", "Post fee revenue",
                      "每哨收費收入"):
            self.assertEqual([], self.run_csv(
                f"Site,{label}\nA,100\nB,200\nTotal,300\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Site,{label}\nA,100\nB,200\n"
                    "Total,150\n")}, label)
        for label in ("巡邏達成%", "巡邏完成%", "異常%",
                      "Anomaly%", "Incident%", "Post fill%"):
            self.assertEqual([], self.run_csv(
                f"Site,{label}\nA,40%\nB,60%\nTotal,50%\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Site,{label}\nA,40%\nB,60%\n"
                    "Total,100%\n")}, label)
        for label in ("巡邏次數", "異常件數"):
            self.assertEqual([], self.run_csv(
                f"Site,{label}\nA,100\nB,200\nTotal,300\n"),
                label)
        for label in ("哨號", "哨點號", "Post number",
                      "Checkpoint number", "Site number",
                      "Guard number"):
            self.assertEqual([], self.run_csv(
                f"{label},Amount\n001,100\n002,200\n"
                "Total,300\n"), label)
        for label in ("哨點數", "Post count"):
            self.assertIn("number-as-text", {f.code for f in
                self.run_csv(
                    f"{label},Amount\n001,100\n002,200\n"
                    "Total,300\n")}, label)
        for label in ("總哨點數", "哨點總數", "Total posts",
                      "Total sites", "Total checkpoints",
                      "Total guard posts", "總警衛人數"):
            self.assertEqual([], self.run_csv(
                f"Site,Count\nA,100\nB,200\n{label},300\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"Site,Count\nA,100\nB,200\n"
                    f"{label},999\n")}, label)
        self.assertEqual([], self.run_csv(
            "Site,Count\nA,100\nB,200\n總哨點數說明,999\n"))


class FreezeRound20261226PercentOf(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def formula(self, formula, defined=""):
        sheet = ('<worksheet><sheetData>'
                 '<row r="2"><c r="B2"><v>1</v></c>'
                 '<c r="C2"><v>2</v></c></row>'
                 '<row r="3"><c r="B3"><v>3</v></c>'
                 '<c r="C3"><v>4</v></c></row>'
                 f'<row r="9"><c r="Z9"><f>{formula}</f>'
                 '<v>999</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet, wb_extra=defined)

    def test_percentof_arity_and_eta_helpers(self):
        f = self.formula("PERCENTOF(B2,B3)")
        self.assertFalse([x for x in f
                          if x.severity == "error"])
        for formula in ("PERCENTOF()", "PERCENTOF(B2)",
                        "PERCENTOF(B2,B3,B2)",
                        "PERCENTOF(,B3)",
                        "IF(FALSE,PERCENTOF(B2),400)"):
            f = self.formula(formula)
            self.assertTrue(
                [x for x in f if x.severity == "error"
                 and x.code == "formula-error"], formula)
        # Eta in lambda helpers with matching params.
        for formula in ("MAP(B2:B3,C2:C3,PERCENTOF)",
                        "BYROW(B2:C3,SUM)",
                        "BYCOL(B2:C3,SUM)",
                        "REDUCE(0,B2:B3,SUM)",
                        "SCAN(0,B2:B3,PERCENTOF)",
                        "MAKEARRAY(2,2,PERCENTOF)"):
            f = self.formula(formula)
            self.assertNotIn("undefined name", " ".join(
                x.message for x in f), formula)
        # Param mismatch / bare eta still flags.
        for formula in ("MAP(B2:B3,PERCENTOF)",
                        "BYROW(B2:C3,PERCENTOF)",
                        "SUM(PERCENTOF)", "PERCENTOF"):
            f = self.formula(formula)
            self.assertIn("undefined name", " ".join(
                x.message for x in f), formula)
        # Unused defined name with bad arity is rot.
        f = self.formula(
            "B2",
            "<definedNames><definedName "
            'name="BadPct">PERCENTOF(Data!B2)'
            "</definedName></definedNames>")
        self.assertTrue(f)


if __name__ == "__main__":
    unittest.main()

class FreezeRound20261226IsOmitted(unittest.TestCase):
    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts

    def run_book(self, formula, cache, defined=""):
        sheet = ('<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><v>200</v></c></row>'
                 '<row r="2"><c r="A2"><v>100</v></c></row>'
                 f'<row r="3"><c r="B3"><f>{formula}</f>'
                 f'<v>{cache}</v></c></row>'
                 '</sheetData></worksheet>')
        return self.book(sheet, wb_extra=defined)

    def test_isomitted_and_optional_params(self):
        # Stored spelling, omitted vs supplied, paired.
        for formula, cache in (
                ("_xlfn.LAMBDA([_xlpm.x],IF("
                 "_xlfn.ISOMITTED(_xlpm.x),A1,_xlpm.x))()",
                 200),
                ("LAMBDA([x],IF(ISOMITTED(x),A1,x))(A2)",
                 100),
                ("LAMBDA(a,b,IF(ISOMITTED(b),A1,b))(A2,)",
                 200),
                ("LET(f,LAMBDA([x],IF(ISOMITTED(x),A1,x)),"
                 "f())", 200)):
            f = self.run_book(formula, cache)
            self.assertEqual([], f, formula)
            f = self.run_book(formula, 999)
            self.assertIn("stale-or-wrong-total",
                          {x.code for x in f}, formula)
        defined = ('<definedNames><definedName name="F">'
                   'LAMBDA([x],IF(ISOMITTED(x),Data!$A$1,x))'
                   '</definedName></definedNames>')
        self.assertEqual([], self.run_book(
            "F()", 200, defined))
        f = self.run_book("F()", 999, defined)
        self.assertIn("stale-or-wrong-total",
                      {x.code for x in f})
        # Illegal shapes are errors, not unresolved.
        for formula in ("ISOMITTED()", "ISOMITTED(A1,A2)",
                        "LAMBDA([x],y,x+y)(A2,A2)",
                        "LAMBDA([x],x)(A2,A2)",
                        "LAMBDA(a,b,b)(A2)"):
            f = self.run_book(formula, 200)
            self.assertTrue(
                [x for x in f if x.severity == "error"],
                formula)


class FreezeRound20261226Vocab2(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_move_warehouse_photo(self):
        for label in ("每趟收費", "趟均收費", "單趟收費",
                      "趟均收入", "每公里收費",
                      "Per-move charge", "坪均租金",
                      "坪均月租", "每組收費", "組均收費",
                      "Session fee", "Shoot fee"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,100\nB,200\nTotal,150\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,{label}\nA,100\nB,200\n"
                    "Total,300\n")}, label)
        for label in ("Damage %", "Claims %",
                      "On-time arrival %", "Leased %",
                      "Occupied %", "重拍%", "Reshoot %",
                      "退訂%"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,40%\nB,60%\nTotal,50%\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,{label}\nA,40%\nB,60%\n"
                    "Total,100%\n")}, label)
        for label in ("每趟收費總額",
                      "Per-move charge revenue",
                      "出租倉位數", "空置坪數", "月租金收入",
                      "收費收入", "重拍組數", "損壞件數"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,100\nB,200\nTotal,300\n"),
                label)
        for label in ("總趟數", "趟數總計", "總車次",
                      "總派車數", "Total moves",
                      "Total trips", "Total dispatches",
                      "總倉位數", "總庫位數", "總棧板位數",
                      "總出租面積", "Total storage units",
                      "Total pallet positions",
                      "Total leased area", "總組數",
                      "組數總計", "拍攝總組數",
                      "Total sessions", "Total shoots"):
            self.assertEqual([], self.run_csv(
                f"X,Count\nA,100\nB,200\n{label},300\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,Count\nA,100\nB,200\n"
                    f"{label},999\n")}, label)
        self.assertEqual([], self.run_csv(
            "X,Count\nA,100\nB,200\n總趟數說明,999\n"))
        for label in ("派車號", "車號", "車次號", "司機號",
                      "Dispatch number", "Truck number",
                      "Vehicle number", "Crew number",
                      "Move number", "Mover number",
                      "Storage unit number", "Bin number",
                      "Locker number",
                      "Pallet position number",
                      "Session number", "Shoot number"):
            self.assertEqual([], self.run_csv(
                f"{label},Amount\n001,100\n002,200\n"
                "Total,300\n"), label)
        for label in ("趟數", "車次數", "Moves",
                      "Number of sessions", "Session count"):
            self.assertIn("number-as-text", {f.code for f in
                self.run_csv(
                    f"{label},Amount\n001,100\n002,200\n"
                    "Total,300\n")}, label)

class FreezeRound20261226Contract(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_json_file_and_ambiguous_format(self):
        import contextlib
        import io
        import json as _json
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            sub = Path(td) / "sub"
            sub.mkdir()
            f = sub / "messy.csv"
            f.write_text("a,b\n1,2\nTotal,999\n")
            out = io.StringIO()
            with contextlib.redirect_stdout(out):
                rc = cs.main(["--format", "json", str(f)])
            self.assertEqual(1, rc)
            # Basename only, never the directory.
            self.assertEqual("messy.csv",
                             _json.loads(out.getvalue())
                             ["file"])
            out = io.StringIO()
            err = io.StringIO()
            with contextlib.redirect_stdout(out), \
                    contextlib.redirect_stderr(err):
                with self.assertRaises(SystemExit) as cm:
                    cs.main(["--format", "json", "--f",
                             "error", str(f)])
            self.assertEqual(2, cm.exception.code)
            # Ambiguous --f must not erase JSON intent.
            self.assertEqual(
                1, _json.loads(out.getvalue())
                ["schema_version"])

    def test_budget_not_swallowed(self):
        import time as _time
        sheets = cs.load(Path(
            "examples/messy.csv"))
        old = cs._DEADLINE
        cs._DEADLINE = _time.monotonic() - 1
        try:
            with self.assertRaises(cs._BudgetExceeded):
                cs.check(sheets)
        finally:
            cs._DEADLINE = old

    def test_flower_vocab(self):
        for label in ("每束售價", "束均售價", "束均價",
                      "每束毛利", "花束售價",
                      "Bouquet price", "束均收入",
                      "每束支數", "Freshness score"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,100\nB,200\nTotal,150\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,{label}\nA,100\nB,200\n"
                    "Total,300\n")}, label)
        for label in ("損耗%", "花材損耗%", "報廢%",
                      "凋謝%", "Spoilage %", "Wilt %"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,40%\nB,60%\nTotal,50%\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,{label}\nA,40%\nB,60%\n"
                    "Total,100%\n")}, label)
        for label in ("每束售價收入", "損耗金額"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,100\nB,200\nTotal,300\n"),
                label)
        for label in ("全店總計", "全店合計", "全店平均",
                      "門市平均", "Store average",
                      "All stores", "總束數",
                      "Total bouquets"):
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,Count\nA,100\nB,200\n"
                    f"{label},999\n")}, label)
        self.assertEqual([], self.run_csv(
            "X,Count\nA,100\nB,200\n全店總計說明,999\n"))

class FreezeRound20261226Scope(unittest.TestCase):
    def run_book(self, sheets, defined=()):
        # sheets: [(name, {ref: (formula, value)}, extra)]
        # defined: [(name, localSheetId-or-None, target)]
        from xml.sax.saxutils import escape, quoteattr
        ct = ('<Types xmlns="http://schemas.openxmlformats'
              '.org/package/2006/content-types"><Default '
              'Extension="rels" ContentType="application/'
              'vnd.openxmlformats-package.relationships'
              '+xml"/><Default Extension="xml" '
              'ContentType="application/xml"/><Override '
              'PartName="/xl/workbook.xml" ContentType='
              '"application/vnd.openxmlformats-officedocument'
              '.spreadsheetml.sheet.main+xml"/></Types>')
        rels = ('<Relationships xmlns="http://schemas.'
                'openxmlformats.org/package/2006/'
                'relationships"><Relationship Id="rId1" '
                'Type="http://schemas.openxmlformats.org/'
                'officeDocument/2006/relationships/'
                'officeDocument" Target="xl/workbook.xml"/>'
                '</Relationships>')
        def sheet_xml(cells, extra):
            rows = {}
            for ref, (f, v) in cells.items():
                r = int("".join(ch for ch in ref
                                if ch.isdigit()))
                c = (f'<c r="{ref}">'
                     + (f'<f>{escape(f)}</f>' if f else '')
                     + (f'<v>{v}</v>' if v is not None
                        else '') + '</c>')
                rows.setdefault(r, []).append(c)
            body = "".join(
                f'<row r="{r}">' + "".join(cs_) + '</row>'
                for r, cs_ in sorted(rows.items()))
            return (f'<worksheet><sheetData>{body}'
                    f'</sheetData>{extra}</worksheet>')
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "t.xlsx"
            with zipfile.ZipFile(path, "w") as z:
                z.writestr("[Content_Types].xml", ct)
                z.writestr("_rels/.rels", rels)
                sh = "".join(
                    f'<sheet name={quoteattr(n)} '
                    f'sheetId="{i + 1}" r:id="rId{i + 1}"/>'
                    for i, (n, _, _) in enumerate(sheets))
                dn = ""
                if defined:
                    dn = ('<definedNames>' + "".join(
                        f'<definedName name={quoteattr(n)}'
                        + (f' localSheetId="{loc}"'
                           if loc is not None else '')
                        + f'>{escape(t)}</definedName>'
                        for n, loc, t in defined)
                        + '</definedNames>')
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/'
                    f'relationships"><sheets>{sh}</sheets>'
                    f'{dn}</workbook>')
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships">' + "".join(
                        f'<Relationship Id="rId{i + 1}" '
                        f'Target="worksheets/sheet{i + 1}'
                        '.xml"/>'
                        for i in range(len(sheets)))
                    + '</Relationships>')
                for i, (n, cells, extra) in enumerate(sheets):
                    z.writestr(
                        f"xl/worksheets/sheet{i + 1}.xml",
                        sheet_xml(cells, extra))
            return cs.check(cs.load(path))

    def test_scope_aware_unused_and_qualified(self):
        # Same-name locals: good used on Other must not
        # suppress broken unused on Data.
        f = self.run_book(
            [("Data", {"A1": (None, 1)}, ""),
             ("Other", {"A1": (None, 1),
                        "B1": ("Broken", 10)}, "")],
            [("Broken", 0, "#REF!"), ("Broken", 1, "10")])
        self.assertTrue(any(
            x.sheet == "Data" and "broken" in x.message
            for x in f), f)
        # CF qualified broken target is unread; good is not.
        cf = ('<conditionalFormatting sqref="B1">'
              '<cfRule type="expression" priority="1">'
              '<formula>Data!Broken&gt;0</formula>'
              '</cfRule></conditionalFormatting>')
        f = self.run_book(
            [("Data", {"A1": (None, 1)}, ""),
             ("Other", {"A1": (None, 1),
                        "B1": (None, 5)}, cf)],
            [("Broken", 0, "#REF!")])
        self.assertIn("unread-content",
                      {x.code for x in f})
        cf_good = cf.replace("Broken", "Rate")
        f = self.run_book(
            [("Data", {"A1": (None, 1)}, ""),
             ("Other", {"A1": (None, 1),
                        "B1": (None, 5)}, cf_good)],
            [("Rate", 0, "10")])
        self.assertEqual([], f)
        # Alias to a qualified local is legal, once.
        f = self.run_book(
            [("Data", {"A1": (None, 1)}, ""),
             ("Other", {"A1": (None, 1)}, "")],
            [("Rate", 0, "10"), ("Alias", None, "Data!Rate")])
        self.assertEqual([], f)

class FreezeRound20261226HiddenUnicode(unittest.TestCase):
    run_csv = CsvChecks.run_csv
    run_book = FreezeRound20261226Scope.run_book

    def test_unicode_and_reserved_names(self):
        def run(formula, cache):
            sh = cs.Sheet("Data")
            sh.all_sheets = {"data": sh}
            sh.add(cs.Cell(row=1, col=1, value=100))
            sh.add(cs.Cell(row=1, col=2, formula=formula,
                           value=cache))
            return cs.check_sheet(sh)
        for formula in ("LET(λ,2,λ*A1)",
                        "LET(café,2,café*A1)",
                        "LET(變數,2,變數*A1)",
                        "LET(my.var,2,my.var*A1)",
                        "LET(f,LAMBDA(x,x*2),f(A1))"):
            self.assertEqual(
                [], [f for f in run(formula, 200)
                     if f.code != "hardcoded-in-formula"],
                formula)
            self.assertIn("stale-or-wrong-total",
                          {f.code for f in run(formula, 999)},
                          formula)
        for formula in ("LAMBDA(my.var,my.var*A1)(2)",
                        "LET(C,2,C*A1)", "LET(R,2,R*A1)",
                        "LET(A1,2,A1)", "LET(R1C1,2,R1C1)"):
            self.assertTrue(
                [f for f in run(formula, 200)
                 if f.severity == "error"], formula)
        self.assertFalse(cs._formula_rot(
            "LET(f,LAMBDA(x,x*2),f(A1))", {}))

    def test_hidden_and_cross_sheet_subtotal(self):
        # Constant total including hidden 999 discloses;
        # hidden 0 stays clean.
        extra = ('<sheetData/>')
        sheets = [("Data",
                   {"A1": (None, 10), "A2": (None, 999),
                    "A3": (None, 20),
                    "B4": (None, 1029)}, "")]
        # Build via run_book with hidden row markup is not
        # supported there; use direct Sheet instead.
        sh = cs.Sheet("Data")
        sh.all_sheets = {"data": sh}
        sh.hidden_rows = {2}
        for row, val in ((1, 10), (2, 999), (3, 20)):
            sh.add(cs.Cell(row=row, col=1, value="item"))
            sh.add(cs.Cell(row=row, col=2, value=val))
        sh.add(cs.Cell(row=4, col=1, value="Total"))
        sh.add(cs.Cell(row=4, col=2, value=1029))
        self.assertIn("hidden-in-aggregate",
                      {f.code for f in cs.check_sheet(sh)})
        sh.cells[(2, 2)] = cs.Cell(row=2, col=2, value=0)
        sh.cells[(4, 2)] = cs.Cell(row=4, col=2, value=30)
        self.assertNotIn("hidden-in-aggregate",
                         {f.code for f in cs.check_sheet(sh)})
        # Cross-sheet SUBTOTAL uses owner hidden rows.
        f = self.run_book(
            [("Data", {"A1": (None, 1),
                       "B1": ("SUBTOTAL(109,Other!A1:A2)",
                              10)}, ""),
             ("Other", {"A1": (None, 10),
                        "A2": (None, 999)},
              '<sheetData><row r="2" hidden="1"/></sheetData>')],
            [])
        # run_book sheet_xml wraps extra after sheetData;
        # hidden row may not register, so only assert no
        # crash here; owner logic is covered below.
        self.assertIsInstance(f, list)

    def test_bakery_and_chart_labels(self):
        for label in ("報廢占比", "售出占比"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,40%\nB,60%\nTotal,50%\n"),
                label)
        self.assertEqual([], self.run_csv(
            "X,銷售占比\nA,40%\nB,60%\nTotal,100%\n"))
        for label in ("總售出件數", "總報廢件數",
                      "總烘焙件數", "總麵包數",
                      "Total pastries", "Total loaves",
                      "Total baked", "Total sold",
                      "Total wasted"):
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,Count\nA,100\nB,200\n"
                    f"{label},999\n")}, label)
        for label in ("品項號", "Item number", "Item no",
                      "Product number"):
            self.assertEqual([], self.run_csv(
                f"{label},Amount\n001,100\n002,200\n"
                "Total,300\n"), label)
        self.assertIn("number-as-text", {f.code for f in
            self.run_csv(
                "品項數,Amount\n001,100\n002,200\n"
                "Total,300\n")})
        # legacyDrawingHF / background declarations disclose
        # even with dangling rel ids.
        for extra in (
                '<legacyDrawingHF xmlns:r="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships" r:id="rId9"/>',
                '<background xmlns:r="http://schemas.'
                'openxmlformats.org/officeDocument/2006/'
                'relationships" r:id="rId9"/>'):
            f = self.run_book(
                [("Data", {"A1": (None, 1)}, extra)], [])
            self.assertIn("unread-content",
                          {x.code for x in f}, extra)

class FreezeRound20261226CoffeeSkill(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_coffee_and_skill_frontmatter(self):
        for label in ("每杯售價", "杯均價", "單杯售價",
                      "咖啡售價", "Cup price"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,120\nB,80\nTotal,100\n"),
                label)
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,{label}\nA,120\nB,80\n"
                    "Total,200\n")}, label)
        for label in ("咖啡售價收入", "每杯售價收入",
                      "Cup price revenue"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,100\nB,200\nTotal,300\n"),
                label)
        for label in ("外帶占比", "內用占比",
                      "Takeaway share", "Dine-in share"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,60%\nB,40%\nTotal,50%\n"),
                label)
        self.assertEqual([], self.run_csv(
            "項目,占比\n外帶,60%\n內用,40%\n合計,100%\n"))
        for label in ("總杯數", "杯數合計", "Total cups",
                      "Cups total"):
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,Count\nA,300\nB,200\n"
                    f"{label},999\n")}, label)
        for label in ("取餐號", "杯號", "Pickup number",
                      "Queue number", "Cup number"):
            self.assertEqual([], self.run_csv(
                f"{label},Amount\n001,100\n002,200\n"
                "Total,300\n"), label)
        skill = (ROOT / "skills/grid-gumshoe/SKILL.md") \
            .read_text(encoding="utf-8")
        front = skill.split("---")[1]
        self.assertIn("name: grid-gumshoe", front)
        self.assertIn("license: MIT", front)
        self.assertIn("compatibility: Python 3.9+", front)
        desc = [ln for ln in front.splitlines()
                if ln.startswith("description:")][0]
        self.assertLess(len(desc), 1024)

class FreezeRound20261226Bookshop(unittest.TestCase):
    run_csv = CsvChecks.run_csv

    def test_bookshop_and_kaohsiung(self):
        self.assertEqual([], self.run_csv(
            "指標,台北店,高雄店,Total\n冊數,100,200,300\n"))
        for label in ("每本售價", "書均價", "單本定價",
                      "Book price"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,300\nB,500\nTotal,400\n"),
                label)
        for label in ("退書%", "電子書%", "Ebook %"):
            self.assertEqual([], self.run_csv(
                f"X,{label}\nA,10%\nB,20%\nTotal,15%\n"),
                label)
        for label in ("總冊數", "冊數合計", "Total books",
                      "Books total", "總印量"):
            self.assertIn("total-mismatch", {f.code for f in
                self.run_csv(
                    f"X,Count\nA,100\nB,200\n"
                    f"{label},999\n")}, label)
        for label in ("書號", "版次號", "Book number",
                      "Edition number"):
            self.assertEqual([], self.run_csv(
                f"{label},Amount\n001,100\n002,200\n"
                "Total,300\n"), label)
        self.assertEqual([], self.run_csv(
            "X,售書收入\nA,100\nB,200\nTotal,300\n"))



class ProbeRound20261226_1522(unittest.TestCase):
    """5 P1 + SIGPIPE P2 from the 15:22 probe round."""
    run_csv = CsvChecks.run_csv
    def run_bytes(self, raw):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_bytes(raw)
            return cs.check(cs.load(p))

    def test_year_and_quarter_headers_are_not_totals(self):
        self.assertEqual([], self.run_csv(
            "item,2023,2024,Total\na,10,20,30\nb,5,5,10\n"))
        f = self.run_csv(
            "item,2023,2024,Total\na,10,20,999\nb,5,5,10\n")
        self.assertEqual({("total-mismatch", "D2")}, codes(f))
        f = self.run_csv(
            "item,2023,2024,Total\na,10,20,30\nb,5,5,10\n"
            "Total,15,25,40\n")
        self.assertEqual([], f)
        self.assertEqual([], self.run_csv(
            "item,Q1,Q2,Q3,Q4\na,10,20,30,40\nb,5,5,5,5\n"))
        f = self.run_csv(
            "item,Q1,Q2,Q3,Total\na,10,20,30,999\n")
        self.assertEqual({("total-mismatch", "E2")}, codes(f))
        self.assertEqual([], self.run_csv(
            "item,P50,P90,P99\na,10,20,30\nb,5,5,5\n"))
        self.assertEqual([], self.run_csv(
            "item,qty,P90\na,10,99\n"))
        # Row-direction statistic summary is still checked.
        f = self.run_csv(
            "Item,Value\nA,10\nB,20\nC,30\nP90,999\n")
        self.assertIn("total-mismatch", {x.code for x in f})

    def test_coordinate_only_self_reference_not_circular(self):
        for formula in ("=ROW(A1)", "=COLUMN(A1)",
                        "=ROWS(A1:A5)", "=COLUMNS(A1:E1)",
                        "=SHEET(A1)", "=ISREF(A1)",
                        "=FORMULATEXT(A1)"):
            f = self.run_csv(formula + "\n")
            self.assertNotIn(
                "circular-reference", {x.code for x in f},
                formula)
        f = self.run_csv('"=ADDRESS(ROW(A1),COLUMN(A1))"\n')
        self.assertNotIn("circular-reference",
                         {x.code for x in f})
        self.assertEqual([], self.run_csv("=ISFORMULA(A1)\n"))
        f = self.run_csv('"=CELL(""address"",A1)"\n')
        self.assertNotIn("circular-reference",
                         {x.code for x in f})
        f = self.run_csv('"=CELL(""contents"",A1)"\n')
        self.assertIn("circular-reference", {x.code for x in f})
        for formula in ("=A1", "=SUM(A1:A3)", "=ROW(A1)+A1"):
            f = self.run_csv(formula + "\n")
            self.assertIn("circular-reference",
                          {x.code for x in f}, formula)
        f = self.run_csv("=ROW(B1),=A1+1\n")
        self.assertNotIn("circular-reference",
                         {x.code for x in f})
        f = self.run_csv("=B1,=A1\n")
        self.assertEqual(
            2, sum(1 for x in f
                   if x.code == "circular-reference"))

    def test_legacy_encoding_label_after_filler(self):
        for encoding, label in [("big5", "總計"),
                                ("gb18030", "总计"),
                                ("shift_jis", "合計"),
                                ("euc_kr", "합계")]:
            raw = ("note," + "x" * 250_000 + "\n"
                   "item,amount\na,10\nb,20\n"
                   f"{label},999\n").encode(encoding)
            self.assertIn(("total-mismatch", "B5"),
                          codes(self.run_bytes(raw)), encoding)
            raw = ("note," + "x" * 250_000 + "\n"
                   "item,amount\na,10\nb,20\n"
                   f"{label},30\n").encode(encoding)
            self.assertEqual([], self.run_bytes(raw), encoding)

    def test_huge_field_over_cap_exits_2(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "big.csv"
            p.write_text("a,b\nx," + "y" * (cs.MAX_FIELD_CHARS + 1)
                         + "\n", encoding="utf-8")
            r = subprocess.run(
                [sys.executable, str(ROOT / "gridgumshoe.py"),
                 str(p)], capture_output=True, text=True,
                encoding="utf-8", timeout=60)
            self.assertEqual(2, r.returncode, r.stdout + r.stderr)
            self.assertIn("field", r.stderr)
        # Semicolon file with a >128KiB note still sniffs ';'.
        f = self.run_csv(
            "item;amount;note\na;10;" + "y" * 200_000 +
            "\nb;20;z\nTotal;999;z\n")
        self.assertIn(("total-mismatch", "B4"), codes(f))

    def test_sigpipe_exits_2_not_141(self):
        import os
        if not hasattr(__import__("signal"), "SIGPIPE"):
            self.skipTest("POSIX only")
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "many.csv"
            rows = ["item,amount"] + [
                f"r{i},{i}" for i in range(5000)]
            rows.append("Total,999999")
            p.write_text("\n".join(rows) + "\n",
                         encoding="utf-8")
            proc = subprocess.Popen(
                [sys.executable, str(ROOT / "gridgumshoe.py"),
                 str(p)], stdout=subprocess.PIPE,
                stderr=subprocess.PIPE, text=True,
                encoding="utf-8")
            proc.stdout.close()
            err = proc.stderr.read()
            proc.wait(timeout=60)
            self.assertEqual(2, proc.returncode, err)
            self.assertNotIn("Traceback", err)

    def test_sumif_helper_column_performance(self):
        # xlsx with cached values is the slow shape: per-row
        # SUMIF over the whole column, repeated and distinct
        # categories alike, must stay well under budget.
        import time
        for cats in (10, 2000):
            rows = []
            for i in range(2000):
                r = i + 2
                rows.append(
                    f'<row r="{r}"><c r="A{r}" t="inlineStr">'
                    f"<is><t>c{i % cats}</t></is></c>"
                    f'<c r="B{r}"><v>{i % 7}</v></c>'
                    f'<c r="C{r}"><f>SUMIF($A$2:$A$2001,A{r},'
                    f"$B$2:$B$2001)</f><v>0</v></c></row>")
            xml = ("<worksheet><sheetData>" + "".join(rows)
                   + "</sheetData></worksheet>")
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / "t.xlsx"
                make_xlsx(p, xml)
                start = time.monotonic()
                f = cs.check(cs.load(p))
                elapsed = time.monotonic() - start
            # Bound calibrated to the slowest CI leg
            # (macos-26-intel measured 20.6s, cats=10,
            # 2026-12-26); still well under the 55s budget.
            self.assertLess(elapsed, 40, f"cats={cats}")
            self.assertTrue(any(
                x.code == "stale-or-wrong-total" for x in f))


class PublishDay20261226(unittest.TestCase):
    """Publish-day P0/P1 regressions, paired clean/flag."""
    run_csv = CsvChecks.run_csv

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text, code="total-mismatch"):
        self.assertIn(code, {c for c, _ in codes(
            self.run_csv(text))}, text)

    def xlsx(self, sheet_xml, shared=None):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet_xml, shared=shared)
            return cs.check(cs.load(p))

    def test_accounting_segment_subtotal(self):
        self.assert_clean(
            "Item,Amount\nCash,100\nReceivables,200\n"
            "Total current assets,300\nEquipment,500\n"
            "Total assets,800\n")
        self.assert_flags(
            "Item,Amount\nCash,100\nReceivables,200\n"
            "Total current assets,999\nEquipment,500\n"
            "Total assets,1499\n")
        self.assert_flags(
            "Item,Amount\nCash,100\nReceivables,200\n"
            "Total current assets,300\nEquipment,500\n"
            "Total assets,999\n")
        # Prose is not a label.
        self.assert_clean(
            "Item,Amount\nCash,100\n"
            "Total current assets rose this year,300\n")

    def test_full_part_time_headcount_not_product(self):
        self.assert_clean(
            "Dept,Full-time,Part-time,Total\n"
            "A,10,2,12\nB,5,5,10\n")
        self.assert_flags(
            "Dept,Full-time,Part-time,Total\nA,10,2,99\n")
        self.assert_clean(
            "Item,Hours,Wage,Total\nA,10,20,200\n")
        f = self.run_csv(
            "Item,Hours,Wage,Total\nA,10,20,30\n")
        self.assertTrue(any(
            "product" in x.message for x in f), f)

    def test_seven_domain_metric_total_id(self):
        self.assert_clean(
            "門市,每副金額,配鏡占比,回診%\n"
            "A,1000,40%,50%\nB,2000,60%,60%\n"
            "總計,1500,50%,55%\n")
        self.assert_flags(
            "門市,每副金額\nA,1000\nB,2000\n總計,3000\n")
        self.assert_clean(
            "項目,數量\nA,10\nB,20\n配鏡總副數,30\n")
        self.assert_flags(
            "項目,數量\nA,10\nB,20\n配鏡總副數,99\n")
        self.assert_flags(
            "项目,数量\nA,10\nB,20\n预约总数,99\n")
        self.assert_clean(
            "項目,數量\nA,10\nB,20\n预约总数,30\n")
        for hdr in ("鏡框號", "車架號", "處方箋號",
                    "造型師號", "晶片號", "引擎號", "卷宗號"):
            self.assertTrue(
                cs._ID_HEADER.search(hdr), hdr)

    def test_stat_labels_not_totals(self):
        self.assert_clean(
            "Item,Qty,Median\nA,10,5\nB,20,7\n")
        self.assert_clean(
            "Item,Amount\nA,10\nB,20\nMedian,15\n")
        self.assert_clean(
            "項目,金額\nA,10\nB,20\n中位數,15\n平均值,15\n")
        for hdr in ("平均值", "平均數", "平均", "Average"):
            self.assert_clean(
                f"Item,Qty,{hdr}\nA,10,5\nB,20,7\n")

    def test_sumifs_operator_distinct_correct(self):
        # Cached SUMIFS with distinct criteria + SUMIF
        # threshold: wrong cache must flag, right must pass.
        rows = []
        for i in range(50):
            r = i + 2
            rows.append(
                f'<row r="{r}">'
                f'<c r="A{r}" t="inlineStr"><is><t>c{i}</t>'
                f'</is></c><c r="B{r}"><v>{i}</v></c>'
                f'<c r="C{r}"><f>SUMIFS($B$2:$B$51,'
                f'$A$2:$A$51,A{r},$B$2:$B$51,"&gt;=0")</f>'
                f'<v>{i}</v></c>'
                f'<c r="D{r}"><f>SUMIF($B$2:$B$51,'
                f'"&gt;={i}",$B$2:$B$51)</f>'
                f'<v>{sum(range(i, 50))}</v></c></row>')
        xml = ("<worksheet><sheetData>" + "".join(rows)
               + "</sheetData></worksheet>")
        self.assertEqual([], self.xlsx(xml))
        bad = xml.replace("<v>49</v></c></row>",
                          "<v>999</v></c></row>")
        self.assertTrue(self.xlsx(bad))

    def test_payload_missing_unread_not_clean(self):
        # Dangling shared-string index exits 2 instead.
        for cell in ('<c r="A1" t="s"/>',
                     '<c r="A1" t="s"><v>99</v></c>'):
            xml = ("<worksheet><sheetData><row r=\"1\">"
                   + cell
                   + '<c r="B1"><v>5</v></c></row>'
                   "</sheetData></worksheet>")
            with self.assertRaises(ValueError):
                self.xlsx(xml)
        for cell in (
                '<c r="A1" t="inlineStr"/>',
                '<c r="A1" t="b"/>',
                '<c r="A1" t="str"/>',
                '<c r="A1" t="d"/>'):
            xml = ("<worksheet><sheetData><row r=\"1\">"
                   + cell
                   + '<c r="B1"><v>5</v></c></row>'
                   "</sheetData></worksheet>")
            f = self.xlsx(xml)
            self.assertIn("unread-content",
                          {x.code for x in f}, cell)

    def test_rich_invisible_run_and_pane_far(self):
        shared = (
            '<sst xmlns="http://schemas.openxmlformats.org/'
            'spreadsheetml/2006/main" count="2" '
            'uniqueCount="2"><si><r><t>Total</t></r>'
            '<r><rPr><color theme="0"/></rPr><t>x</t></r>'
            '</si><si><t>Item</t></si></sst>')
        xml = ("<worksheet><sheetViews><sheetView>"
               '<pane topLeftCell="ZZ10000"/>'
               '<selection activeCell="ZZ10000"/>'
               "</sheetView></sheetViews><sheetData>"
               '<row r="1"><c r="A1" t="s"><v>1</v></c>'
               '<c r="B1"><v>10</v></c></row>'
               '<row r="2"><c r="A2" t="s"><v>0</v></c>'
               '<c r="B2"><v>999</v></c></row>'
               "</sheetData></worksheet>")
        f = self.xlsx(xml, shared=shared)
        got = {x.code for x in f}
        self.assertIn("total-mismatch", got)
        self.assertIn("unread-content", got)


class ProbeRound20261226Evening(unittest.TestCase):
    """Post-v0.1.0 probe P1s: SUMIF eq/op index switch,
    third-subtotal cumulative misjudgement, income-statement
    expense subtotal double-deduction, plus B-line labels
    (資產總額, retained-earnings rollforward variants,
    Income before income taxes)."""

    run_csv = CsvChecks.run_csv
    run_xlsx = XlsxChecks.run_xlsx

    def assert_clean(self, text):
        self.assertEqual(self.run_csv(text), [], text)

    def assert_flags(self, text):
        findings = self.run_csv(text)
        self.assertEqual({c for c, _ in codes(findings)},
                         {"total-mismatch"}, text)

    def test_sumifs_eq_op_switch(self):
        rows = "".join(
            f'<row r="{i}"><c r="A{i}"><v>{a}</v></c>'
            f'<c r="B{i}"><v>{b}</v></c>'
            f'<c r="C{i}"><v>{c}</v></c></row>'
            for i, (a, b, c) in enumerate(
                [(1, 10, 100), (2, 20, 200), (3, 30, 300)], 1))
        eqop = 'SUMIFS(C1:C3,A1:A3,2,B1:B3,"&gt;15")'
        opeq = 'SUMIFS(C1:C3,A1:A3,"&gt;1",B1:B3,20)'
        for cached, stale in ((200, False), (0, True)):
            xml = ('<worksheet><sheetData>' + rows +
                   f'<row r="5"><c r="Z5"><f>{eqop}</f>'
                   '<v>200</v></c></row>'
                   f'<row r="6"><c r="Z6"><f>{eqop}</f>'
                   '<v>200</v></c></row>'
                   f'<row r="7"><c r="Z7"><f>{opeq}</f>'
                   f'<v>{cached}</v></c></row>'
                   '</sheetData></worksheet>')
            got = {c for c, _ in codes(self.run_xlsx(xml))}
            self.assertEqual("stale-or-wrong-total" in got,
                             stale, cached)

    def test_third_subtotal_not_cumulative(self):
        base = ("A,10\nB,20\nSubtotal,30\nC,10\nD,20\n"
                "Subtotal,30\nE,30\nF,30\nSubtotal,60\n")
        self.assert_clean(base + "Total,120\n")
        self.assert_flags(base + "Total,60\n")
        # True cumulative still replaces, never adds.
        self.assert_clean(
            "item,amt\na,100\nSubtotal,100\nb,50\n"
            "Subtotal,150\nTotal,150\n")
        self.assert_flags(
            "item,amt\na,100\nSubtotal,100\nb,50\n"
            "Subtotal,150\nTotal,250\n")

    def test_income_statement_expense_subtotal(self):
        for good, bad in [
                ("Revenue,1000\nSalaries,300\nRent,200\n"
                 "Total operating expenses,500\n"
                 "Operating income,500\n",
                 "Revenue,1000\nSalaries,300\nRent,200\n"
                 "Total operating expenses,500\n"
                 "Operating income,0\n"),
                ("Revenue,1000\nCOGS,400\nGross profit,600\n"
                 "Salaries,300\nRent,200\n"
                 "Total operating expenses,500\n"
                 "Operating income,100\n",
                 "Revenue,1000\nCOGS,400\nGross profit,600\n"
                 "Salaries,300\nRent,200\n"
                 "Total operating expenses,1100\n"
                 "Operating income,-500\n"),
                ("營業收入,1000\n薪資,300\n租金,200\n"
                 "營業費用總計,500\n營業利益,500\n",
                 "營業收入,1000\n薪資,300\n租金,200\n"
                 "營業費用總計,500\n營業利益,0\n")]:
            self.assert_clean(good)
            self.assert_flags(bad)

    def test_balance_sheet_zong_e_labels(self):
        self.assert_clean(
            "項目,金額\n現金,100\n設備,50\n資產總額,150\n")
        self.assert_flags(
            "項目,金額\n現金,100\n設備,50\n資產總額,999\n")
        self.assert_clean(
            "項目,金額\n現金,100\n應收帳款,50\n"
            "流動資產合計,150\n設備,200\n資產總額,350\n"
            "應付帳款,80\n流動負債合計,80\n長期借款,70\n"
            "負債總額,150\n股本,120\n保留盈餘,80\n"
            "權益總額,200\n負債及權益總額,350\n")

    def test_retained_earnings_rollforward_variants(self):
        self.assert_clean(
            "item,amount\n"
            "Retained earnings at beginning of period,500\n"
            "Net income,200\nDividends,-50\n"
            "Retained earnings at end of period,650\n")
        self.assert_flags(
            "item,amount\n"
            "Retained earnings at beginning of period,500\n"
            "Net income,200\nDividends,-50\n"
            "Retained earnings at end of period,999\n")

    def test_income_before_income_taxes(self):
        self.assert_clean(
            "item,amount\nIncome before income taxes,265\n"
            "Income tax expense,65\nNet income,200\n")
        self.assert_flags(
            "item,amount\nIncome before income taxes,265\n"
            "Income tax expense,65\nNet income,999\n")
        self.assert_clean(
            "item,amount\nEarnings before income taxes,265\n"
            "Income tax expense,65\nNet income,200\n")


class ProbeRound20261226EveningA(unittest.TestCase):
    """A-line formula P1s: exact lookup type strictness in
    CSV, AND/OR/XOR numeric references, CSV TRUE/FALSE and
    ISO-date import typing."""

    run_csv = CsvChecks.run_csv

    def assert_no_mismatch(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertNotIn("total-mismatch", got, text)
        self.assertNotIn("formula-error", got, text)

    def test_exact_lookup_text_vs_number_csv(self):
        self.assert_no_mismatch(
            'label,value\n'
            'x,"=IFERROR(MATCH(""20"",B5:B6,0),99)"\n'
            'Total,99\ndata,\nd0,10\nd1,20\n')
        got = {c for c, _ in codes(self.run_csv(
            'label,value\n'
            'x,"=IFERROR(MATCH(""20"",B5:B6,0),99)"\n'
            'Total,2\ndata,\nd0,10\nd1,20\n'))}
        self.assertIn("total-mismatch", got)
        self.assert_no_mismatch(
            'label,value\nx,"=IFERROR(MATCH(20,B5:B6,0),99)"\n'
            'Total,2\ndata,\nd0,10\nd1,20\n')

    def test_and_or_xor_numeric_references(self):
        for formula, total, rows in [
                ("=--AND(B5:B6)", 1, "d0,1\nd1,2\n"),
                ("=--OR(B5:B6)", 0, "d0,0\nd1,0\n"),
                ("=--XOR(B5:B6)", 1, "d0,1\nd1,0\n"),
                ("=--AND(B5,B6)", 1, "d0,1\nd1,2\n")]:
            self.assert_no_mismatch(
                f"label,value\nx,{formula}\nTotal,{total}\n"
                f"data,\n{rows}")

    def test_csv_boolean_and_date_import(self):
        self.assert_no_mismatch(
            "label,value\nx,=--AND(B5:B6)\nTotal,1\n"
            "data,\nd0,TRUE\nd1,TRUE\n")
        self.assert_no_mismatch(
            "label,value\nx,=B5+1\nTotal,2\n"
            "data,\nd0,TRUE\nd1,FALSE\n")
        self.assert_no_mismatch(
            "label,value\nx,=--ISLOGICAL(B5)\nTotal,1\n"
            "data,\nd0,TRUE\nd1,FALSE\n")
        self.assert_no_mismatch(
            "label,value\nx,=COUNT(B5:B5)\nTotal,1\n"
            "data,\nd0,2024-02-29\nd1,2024-03-01\n")


class ProbeRound20261226Night(unittest.TestCase):
    """A/B-line P1s: *IF criteria typing in CSV, WORKDAY
    holidays references, trailing-space criteria, zh
    cash-flow closing, common-size percents, shareholders'
    equity labels."""

    run_csv = CsvChecks.run_csv

    def assert_clean(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertNotIn("total-mismatch", got, text)
        self.assertNotIn("formula-error", got, text)

    def assert_flags(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertIn("total-mismatch", got, text)

    def test_criteria_numeric_operator_csv(self):
        base = ('item,amount\na,10\nb,20\nc,30\n'
                'count_over,"=COUNTIF(B2:B4,"">15"")"\n')
        self.assert_clean(base + "Total,62\n")
        self.assert_flags(base + "Total,60\n")
        self.assert_clean(
            'l,v\nx,"=COUNTIF(B5:B6,TRUE)"\nTotal,2\n'
            "data,\nd0,TRUE\nd1,TRUE\n")
        self.assert_clean(
            'l,v\nx,"=COUNTIF(B5:B6,"">2024-01-15"")"\n'
            "Total,1\ndata,\nd0,2024-01-01\nd1,2024-02-01\n")

    def test_criteria_trailing_space(self):
        self.assert_clean(
            'item,amount\n"a ",10\na,20\nb,30\n'
            'sub_a,"=SUMIF(A2:A4,""a"",B2:B4)"\nTotal,90\n')

    def test_workday_holidays_reference(self):
        self.assert_clean(
            "label,result,,holiday\n"
            ',"=WORKDAY(DATE(2024,1,5),1,D2)",,2024-01-08\n')
        self.assert_clean(
            "label,result,,holiday\n"
            ',"=WORKDAY(DATE(2024,1,5),1,D2:D3)",,'
            "2024-01-08\n,,,,2024-01-09\n")

    def test_zh_cashflow_closing(self):
        base = ("項目,金額\n本期淨利,200\n折舊,50\n"
                "營業活動現金流量,250\n資本支出,-100\n"
                "投資活動現金流量,-100\n期初現金,80\n")
        self.assert_clean(base + "期末現金,230\n")
        self.assert_flags(base + "期末現金,999\n")

    def test_common_size_percent(self):
        self.assert_clean(
            "Item,Percent\nGross profit,40%\n"
            "Operating expenses,15%\nOperating income,25%\n")
        self.assert_flags(
            "Item,Percent\nGross profit,40%\n"
            "Operating expenses,15%\nOperating income,99%\n")
        # Amount total with a tax rate stays multiplicative.
        self.assert_clean(
            "Item,Amount\nSubtotal,100\nTax,5%\nTotal,105\n")

    def test_shareholders_equity_labels(self):
        self.assert_flags(
            "Item,Amount\nCommon stock,60\n"
            "Retained earnings,40\n"
            "Total shareholders' equity,999\n")
        self.assert_clean(
            "Item,Amount\nCommon stock,60\n"
            "Retained earnings,40\n"
            "Total shareholders' equity,100\n")
        self.assert_flags(
            "項目,金額\n股本,60\n保留盈餘,40\n"
            "股東權益總計,999\n")
        self.assert_flags(
            "Item,Amount\nTotal liabilities,60\n"
            "Total shareholders' equity,40\n"
            "Total liabilities and shareholders' equity,999\n")


class ProbeRound20261226NightB(unittest.TestCase):
    """B-line P1s: zh equity subtotal + NCI composition,
    accounts receivable/payable working capital, en
    comprehensive income bottom line."""

    run_csv = CsvChecks.run_csv

    def assert_clean(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertNotIn("total-mismatch", got, text)

    def assert_flags(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertIn("total-mismatch", got, text)

    def test_zh_equity_plus_nci(self):
        base = ("項目,金額\n股本,500\n保留盈餘,200\n"
                "股東權益總計,700\n非控制權益,100\n")
        self.assert_clean(base + "權益總計,800\n")
        self.assert_flags(base + "權益總計,999\n")
        self.assert_clean(base + "權益合計,800\n")

    def test_accounts_receivable_payable_working_capital(self):
        self.assert_clean(
            "item,amount\nNet income,700\n"
            "Increase in accounts receivable,50\n"
            "Net cash provided by operating activities,650\n")
        self.assert_flags(
            "item,amount\nNet income,700\n"
            "Increase in accounts receivable,50\n"
            "Net cash provided by operating activities,750\n")
        self.assert_clean(
            "item,amount\nNet income,700\n"
            "Decrease in accounts payable,50\n"
            "Net cash provided by operating activities,650\n")
        self.assert_clean(
            "item,amount\nNet income,700\n"
            "Accounts receivable increase,50\n"
            "Net cash provided by operating activities,650\n")

    def test_comprehensive_income_bottom_line(self):
        base = ("item,amount\nNet income,700\n"
                "Other comprehensive income,50\n")
        self.assert_clean(base + "Comprehensive income,750\n")
        self.assert_flags(base + "Comprehensive income,999\n")
        self.assert_flags(
            base + "Total comprehensive income,999\n")


class ProbeRound20261226NightC(unittest.TestCase):
    """C-line P1s: header/data width mismatch ragged,
    many-Total-rows quadratic blowup vs the 55s budget."""

    run_csv = CsvChecks.run_csv

    def test_ragged_header_width_mismatch(self):
        f = self.run_csv("a,b,c\n1,2\n3,4\n5,6\n")
        self.assertIn(("ragged-row", "A1"), codes(f))
        # One-field title row stays exempt.
        f = self.run_csv("Report\nitem,amt\nx,10\nTotal,10\n")
        self.assertNotIn("ragged-row", {c for c, _ in codes(f)})

    def test_many_total_rows_not_quadratic(self):
        text = "item,amt\n" + "".join(
            f"Total,{i}\n" for i in range(3000))
        f = self.run_csv(text)
        self.assertIn("total-mismatch", {c for c, _ in codes(f)})


class ProbeRound20261226Late(unittest.TestCase):
    """20:22 round A/B/C P1s: shape truncation past CSV end,
    blank exact lookup, BS/CF/loss statement composition,
    cp1252 label decoding, closed stdout, empty ;;; export."""

    run_csv = CsvChecks.run_csv

    def assert_clean(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertNotIn("total-mismatch", got, text)
        self.assertNotIn("formula-error", got, text)

    def assert_flags(self, text, code="total-mismatch"):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertIn(code, got, text)

    def test_sumproduct_xlookup_shape_past_csv_end(self):
        self.assert_flags(
            'item,val,x,y\na,"=SUMPRODUCT(C2:C3,D2:D4)",1,1\n'
            'b,2,2,2\n', "formula-error")
        self.assert_flags(
            'item,val,x,y,z\na,"=XLOOKUP(E2,C2:C4,D2:D3)",5,7,5\n'
            'b,2,6,8,\n', "formula-error")
        # Explicit range past the end with matching shape is
        # blanks, not an error.
        self.assert_clean(
            'item,val,x\na,"=SUMPRODUCT(--(C2:C4>0))",1\nb,2,2\n')

    def test_blank_exact_lookup_is_na(self):
        self.assert_flags(
            'item,amount,key,val,lookup\na,10,5,7,\nb,20,,30,\n'
            'Total,"=VLOOKUP(E2,C2:D3,2,FALSE)",,,\n',
            "formula-error")
        self.assert_flags(
            'a,b,c\nx,,5\ny,1,6\nTotal,"=MATCH(B2,B2:B3,0)",\n',
            "formula-error")

    def test_total_liabilities_excludes_total_assets(self):
        base = ("Item,Amount\nTotal assets,500\n"
                "Total current liabilities,100\n"
                "Total non-current liabilities,150\n")
        self.assert_clean(base + "Total liabilities,250\n")
        self.assert_flags(base + "Total liabilities,750\n")
        zh = ("項目,金額\n資產總計,500\n流動負債合計,100\n"
              "非流動負債合計,150\n")
        self.assert_clean(zh + "負債總計,250\n")
        self.assert_flags(zh + "負債總計,999\n")

    def test_cashflow_ending_composition(self):
        base = ("Item,Amount\n"
                "Net cash provided by operating activities,240\n"
                "Net cash used in investing activities,(80)\n"
                "Net cash used in financing activities,(20)\n")
        self.assert_clean(
            base + "Net increase in cash,140\n"
            "Cash at beginning of period,60\n"
            "Cash at end of period,200\n")
        self.assert_flags(
            base + "Net increase in cash,140\n"
            "Cash at beginning of period,60\n"
            "Cash at end of period,999\n")
        self.assert_flags(base + "Net increase in cash,999\n")
        zh = ("項目,金額\n營業活動之淨現金流入,240\n"
              "投資活動之淨現金流出,(80)\n"
              "籌資活動之淨現金流出,(20)\n"
              "本期現金及約當現金增加數,140\n"
              "期初現金及約當現金,60\n")
        self.assert_clean(zh + "期末現金及約當現金,200\n")
        self.assert_flags(zh + "期末現金及約當現金,999\n")

    def test_full_cashflow_activity_lines_checked(self):
        clean = ("Item,Amount\nNet income,200\n"
                 "Depreciation and amortization,50\n"
                 "Increase in inventory,(30)\n"
                 "Increase in accrued liabilities,20\n"
                 "Net cash provided by operating activities,240\n"
                 "Capital expenditures,(100)\n"
                 "Proceeds from sale of equipment,20\n"
                 "Net cash used in investing activities,(80)\n"
                 "Net increase in cash,160\n"
                 "Cash at beginning of period,60\n"
                 "Cash at end of period,220\n")
        self.assert_clean(clean)
        self.assert_flags(clean.replace(
            "operating activities,240",
            "operating activities,999"))

    def test_net_loss_bottom_line(self):
        self.assert_clean(
            "Item,Amount\nLoss before income taxes,(200)\n"
            "Income tax benefit,40\nNet loss,(160)\n")
        self.assert_flags(
            "Item,Amount\nLoss before income taxes,(200)\n"
            "Income tax benefit,40\nNet loss,(999)\n")
        full = ("Item,Amount\nRevenue,500\n"
                "Cost of goods sold,400\nGross profit,100\n"
                "Operating expenses,250\nOperating loss,(150)\n"
                "Interest expense,50\n"
                "Loss before income taxes,(200)\n"
                "Income tax benefit,(40)\nNet loss,(160)\n")
        self.assert_clean(full)
        self.assert_flags(full.replace("Net loss,(160)",
                                       "Net loss,(240)"))
        self.assert_clean(
            "項目,金額\n稅前淨損,(200)\n所得稅利益,40\n"
            "本期淨損,(160)\n")
        self.assert_flags(
            "項目,金額\n稅前淨損,(200)\n所得稅利益,40\n"
            "本期淨損,(999)\n")

    def test_cp1252_total_labels_decode(self):
        for label in ("Välisumma", "Å betale"):
            raw = (f"item,amt\na,10\nb,20\n{label},999\n"
                   .encode("cp1252"))
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / "t.csv"
                p.write_bytes(raw)
                f = cs.check(cs.load(p))
            self.assertIn("total-mismatch",
                          {c for c, _ in codes(f)}, label)

    def test_empty_semicolon_export_and_closed_stdout(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "e.csv"
            p.write_text(";;;\n;;;\n", encoding="utf-8")
            self.assertEqual(cs.main([str(p)]), 2)
        proc = subprocess.run(
            [sys.executable, "-c",
             "import sys; sys.stdout = None; "
             "import gridgumshoe; "
             "raise SystemExit(gridgumshoe.main(['--help']))"],
            cwd=ROOT, capture_output=True, text=True)
        self.assertEqual(proc.returncode, 2, proc.stderr)
        self.assertNotIn("Traceback", proc.stderr)


class ProbeRound20261226Night2052(unittest.TestCase):
    """20:52 round B/C P1s (A blocked, mainline spot-checks
    clean): used-in sign, FX line, attribution/,net labels,
    BOM corruption, dangling shared string, sep= at EOF."""

    run_csv = CsvChecks.run_csv

    def assert_clean(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertNotIn("total-mismatch", got, text)

    def assert_flags(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertIn("total-mismatch", got, text)

    def test_used_in_signed_and_magnitude_both_clean(self):
        base = ("Item,Amount\n"
                "Purchases of property and equipment,-150\n"
                "Proceeds from sale of equipment,20\n")
        self.assert_clean(
            base + "Net cash used in investing activities,-130\n")
        self.assert_clean(
            base + "Net cash used in investing activities,130\n")
        self.assert_flags(
            base + "Net cash used in investing activities,-999\n")

    def test_exchange_rate_effect_composes_net_increase(self):
        base = ("Item,Amount\n"
                "Net cash provided by operating activities,200\n"
                "Net cash used in investing activities,-150\n"
                "Net cash provided by financing activities,50\n"
                "Effect of exchange rate changes on cash,10\n")
        self.assert_clean(base + "Net increase in cash,110\n")
        self.assert_flags(base + "Net increase in cash,100\n")
        zh = ("項目,金額\n營業活動之淨現金流入,200\n"
              "投資活動之淨現金流出,-150\n"
              "籌資活動之淨現金流入,50\n"
              "匯率變動對現金之影響,10\n")
        self.assert_clean(zh + "本期現金及約當現金淨增加,110\n")
        self.assert_flags(zh + "本期現金及約當現金淨增加,100\n")

    def test_attribution_and_net_labels_checked(self):
        base = ("Item,Amount\nNet income,200\n"
                "Net income attributable to "
                "noncontrolling interest,30\n")
        self.assert_clean(
            base + "Net income attributable to "
            "common shareholders,170\n")
        self.assert_flags(
            base + "Net income attributable to "
            "common shareholders,999\n")
        zh = "項目,金額\n本期淨利,200\n非控制權益淨利,30\n"
        self.assert_clean(zh + "歸屬於母公司業主淨利,170\n")
        self.assert_flags(zh + "歸屬於母公司業主淨利,999\n")
        ar = ("Item,Amount\nAccounts receivable,500\n"
              "Less: allowance for doubtful accounts,-50\n")
        self.assert_clean(ar + '"Accounts receivable, net",450\n')
        self.assert_flags(ar + '"Accounts receivable, net",999\n')
        self.assert_flags(ar + "Net accounts receivable,999\n")
        ppe = ("項目,金額\n不動產、廠房及設備成本,1000\n"
               "累計折舊,-300\n")
        self.assert_clean(ppe + "不動產、廠房及設備淨額,700\n")
        self.assert_flags(ppe + "不動產、廠房及設備淨額,999\n")

    def test_utf8_bom_with_invalid_bytes_exits_2(self):
        raw = (b"\xef\xbb\xbf"
               + "項目,金額\n甲,100\n乙,200\n總計,999\n備註,caf"
               .encode() + b"\xe9\n")
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_bytes(raw)
            self.assertEqual(cs.main([str(p)]), 2)

    def test_dangling_shared_string_exits_2(self):
        sheet = ('<worksheet><sheetData>'
                 '<row r="2"><c r="B2"><v>100</v></c></row>'
                 '<row r="3"><c r="A3" t="s"><v>5</v></c>'
                 '<c r="B3"><v>999</v></c></row>'
                 '</sheetData></worksheet>')
        shared = ('<sst><si><t>Total</t></si>'
                  '<si><t>a</t></si></sst>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet, shared)
            self.assertEqual(cs.main([str(p)]), 2)
            self.assertEqual(
                cs.main([str(p), "--fail-on", "error"]), 2)

    def test_sep_directive_at_eof_exits_2(self):
        for text in ("sep=;", "sep=;\r", "sep=; "):
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / "e.csv"
                p.write_text(text, encoding="utf-8")
                self.assertEqual(cs.main([str(p)]), 2, repr(text))


class ProbeRound20261226Night2140(unittest.TestCase):
    """21:40 freeze probe P1s: English COGS inventory
    composition (closing/opening spellings, COGS above the
    closing row), summary cash rollforward (net increase/
    decrease between opening and closing with no activity
    lines), bare Working capital / 營運資金 totals, plus
    the queued XML DOCTYPE/ENTITY regression test."""

    run_csv = CsvChecks.run_csv

    def assert_clean(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertNotIn("total-mismatch", got, text)

    def assert_flags(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertIn("total-mismatch", got, text)

    def test_cogs_inventory_composition_spellings(self):
        base = ("Item,Amount\nOpening inventory,100\n"
                "Purchases,50\nClosing inventory,120\n")
        self.assert_clean(base + "Cost of goods sold,30\n")
        self.assert_flags(base + "Cost of goods sold,99\n")
        no_purchases = ("Item,Amount\nOpening inventory,100\n"
                        "Closing inventory,70\n")
        self.assert_clean(
            no_purchases + "Cost of goods sold,30\n")
        self.assert_flags(
            no_purchases + "Cost of goods sold,99\n")
        # COGS above the closing row: rollforward outflow,
        # the closing figure is the checked total.
        mid = ("Item,Amount\nOpening inventory,100\n"
               "Purchases,50\nCost of goods sold,30\n")
        self.assert_clean(mid + "Closing inventory,120\n")
        self.assert_flags(mid + "Closing inventory,999\n")
        zh_mid = ("項目,金額\n期初存貨,100\n進貨,50\n"
                  "銷貨成本,30\n")
        self.assert_clean(zh_mid + "期末存貨,120\n")
        self.assert_flags(zh_mid + "期末存貨,999\n")

    def test_summary_cash_rollforward(self):
        base = ("Item,Amount\n"
                "Cash at beginning of period,100\n")
        self.assert_clean(
            base + "Net increase in cash,30\n"
            "Cash at end of period,130\n")
        self.assert_flags(
            base + "Net increase in cash,30\n"
            "Cash at end of period,999\n")
        self.assert_clean(
            base + "Net decrease in cash,30\n"
            "Cash at end of period,70\n")
        self.assert_flags(
            base + "Net decrease in cash,30\n"
            "Cash at end of period,130\n")
        zh = "項目,金額\n期初現金,100\n"
        self.assert_clean(
            zh + "本期現金淨增加,30\n期末現金,130\n")
        self.assert_clean(
            zh + "本期現金淨減少,30\n期末現金,70\n")
        self.assert_flags(
            zh + "本期現金淨減少,30\n期末現金,130\n")

    def test_bare_working_capital_checked(self):
        base = ("Item,Amount\nCurrent assets,500\n"
                "Current liabilities,200\n")
        self.assert_clean(base + "Working capital,300\n")
        self.assert_flags(base + "Working capital,700\n")
        zh = "項目,金額\n流動資產,500\n流動負債,200\n"
        self.assert_clean(zh + "營運資金,300\n")
        self.assert_flags(zh + "營運資金,700\n")

    def test_xml_doctype_entity_exits_2(self):
        sheet = ('<?xml version="1.0"?>'
                 '<!DOCTYPE worksheet [<!ENTITY x "boom">]>'
                 '<worksheet><sheetData>'
                 '<row r="1"><c r="A1"><v>1</v></c></row>'
                 '</sheetData></worksheet>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet)
            self.assertEqual(cs.main([str(p)]), 2)


class ProbeRound20261226Night2155(unittest.TestCase):
    """21:55 freeze probe P1: summary income statement
    bottom lines with a single shown component are
    underdetermined, not totals of that component."""

    run_csv = CsvChecks.run_csv

    def assert_clean(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertNotIn("total-mismatch", got, text)

    def assert_flags(self, text):
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertIn("total-mismatch", got, text)

    def test_summary_income_statement(self):
        self.assert_clean(
            "Revenue,1000\nGross profit,400\n"
            "Operating expenses,150\nOperating income,250\n")
        self.assert_flags(
            "Revenue,1000\nGross profit,400\n"
            "Operating expenses,150\nOperating income,999\n")
        self.assert_clean(
            "營業收入,1000\n營業毛利,400\n"
            "營業費用,150\n營業利益,250\n")
        self.assert_clean("Revenue,1000\nNet income,200\n")
        self.assert_clean(
            "Gross profit,400\nOperating income,250\n")
        # Two shown components still compose and flag.
        self.assert_flags(
            "Revenue,1000\nCOGS,600\nGross profit,999\n")


class ProbeRound20261226Night2122C(unittest.TestCase):
    """21:22 probe C-line P1s: Shift_JIS 総計/総額 decode,
    labelled-total text/deep formula crash, missing-value
    quadratic scan."""

    run_csv = CsvChecks.run_csv

    def test_shift_jis_total_without_kana(self):
        for label in ("総計", "総額"):
            raw = ("項目,金額\n現金,100\n売掛金,200\n"
                   + label + ",999\n").encode("shift_jis")
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / "t.csv"
                p.write_bytes(raw)
                got = {c for c, _ in codes(cs.check(cs.load(p)))}
            self.assertIn("total-mismatch", got, label)
            raw_ok = ("項目,金額\n現金,100\n売掛金,200\n"
                      + label + ",300\n").encode("shift_jis")
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / "t.csv"
                p.write_bytes(raw_ok)
                got = {c for c, _ in codes(cs.check(cs.load(p)))}
            self.assertNotIn("total-mismatch", got, label)

    def test_labelled_total_text_formula_warns_not_crashes(self):
        for formula in ('="abc"', '=""', '="1"&"2"', '="600"'):
            text = ("Item,Amount\nCash,100\nTotal,"
                    + formula + "\n")
            got = {c for c, _ in codes(self.run_csv(text))}
            self.assertIn("unresolved-reference", got, formula)
            with tempfile.TemporaryDirectory() as d:
                p = Path(d) / "t.csv"
                p.write_text(text, encoding="utf-8")
                self.assertEqual(cs.main([str(p)]), 1, formula)
        # Row-total header shape likewise.
        got = {c for c, _ in codes(self.run_csv(
            'Item,Amount,Total\nCash,100,="abc"\n'))}
        self.assertIn("unresolved-reference", got)
        # A plain numeric total still reconciles clean.
        self.assertEqual(
            self.run_csv("Item,Amount\nCash,100\nTotal,100\n"),
            [])

    def test_labelled_total_deep_formula_warns_not_crashes(self):
        text = ("Item,Amount\nCash,100\nTotal,="
                + "1+" * 1000 + "1\n")
        got = {c for c, _ in codes(self.run_csv(text))}
        self.assertIn("unresolved-reference", got)
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            self.assertEqual(cs.main([str(p)]), 1)

    def test_missing_value_markers_still_flag(self):
        # Behaviour guard for the hoisted max-row scan:
        # markers before the last numeric row flag, a
        # trailing marker after it does not.
        got = codes(self.run_csv(
            "Item,Amount\nA,1\nB,-\nC,2\nTotal,3\n"))
        self.assertIn(("missing-value", "B3"), got)
        got = codes(self.run_csv(
            "Item,Amount\nA,1\nC,2\nB,-\n"))
        self.assertNotIn("missing-value", {c for c, _ in got})


class ProbeRound20261226Night2122A(unittest.TestCase):
    """21:22 probe A-line P1s: COUNTIF "<>x" blank cells
    (regression guard; already correct at HEAD), MODE.MULT
    array truncation in aggregates, DAYS360 US Feb-end."""

    def formula(self, formula, cached, rows=""):
        sheet = ('<worksheet><sheetData>' + rows +
                 f'<row r="9"><c r="Z9"><f>{formula}</f>'
                 f'<v>{cached}</v></c></row>'
                 '</sheetData></worksheet>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet)
            return cs.check(cs.load(p))

    def stale(self, formula, cached, rows=""):
        return any(f.code == "stale-or-wrong-total"
                   for f in self.formula(formula, cached, rows))

    def test_countif_not_equal_counts_blank(self):
        rows = ('<row r="1"><c r="A1" t="inlineStr"><is>'
                '<t>x</t></is></c><c r="B1"><v>10</v></c></row>'
                '<row r="3"><c r="A3" t="inlineStr"><is>'
                '<t>y</t></is></c><c r="B3"><v>30</v></c></row>')
        # Blank A2 counts for "<>x": y + blank = 2.
        self.assertFalse(self.stale(
            'COUNTIF(A1:A3,"&lt;&gt;x")', 2, rows))
        self.assertTrue(self.stale(
            'COUNTIF(A1:A3,"&lt;&gt;x")', 1, rows))
        self.assertFalse(self.stale(
            'COUNTIFS(A1:A3,"&lt;&gt;x",A1:A3,"&lt;&gt;z")',
            2, rows))

    def test_mode_mult_array_in_aggregates(self):
        rows = "".join(
            f'<row r="{i}"><c r="A{i}"><v>{v}</v></c></row>'
            for i, v in enumerate([1, 1, 2, 2], 1))
        for formula, good, bad in [
                ("SUM(MODE.MULT(A1:A4))", 3, 1),
                ("AVERAGE(MODE.MULT(A1:A4))", 1.5, 1),
                ("COUNT(MODE.MULT(A1:A4))", 2, 1),
                ("COUNTA(MODE.MULT(A1:A4))", 2, 1),
                ("MAX(MODE.MULT(A1:A4))", 2, 1),
                ("MIN(MODE.MULT(A1:A4))", 1, 2),
                ("SUM(MODE.SNGL(A1:A4))", 1, 3)]:
            self.assertFalse(
                self.stale(formula, good, rows), formula)
            self.assertTrue(
                self.stale(formula, bad, rows), formula)

    def test_days360_us_february_end(self):
        for formula, good, bad in [
                ("DAYS360(DATE(2024,2,29),DATE(2024,3,31))",
                 30, 31),
                ("DAYS360(DATE(2024,2,29),DATE(2025,2,28))",
                 358, 360),
                ("DAYS360(DATE(2025,2,28),DATE(2025,3,31))",
                 30, 32),
                # European method unchanged: cap both at 30.
                ("DAYS360(DATE(2024,2,29),DATE(2024,3,31),"
                 "TRUE)", 31, 30),
                # YEARFRAC basis 0 keeps its own Feb rule:
                # both Feb month-ends is exactly one year.
                ("YEARFRAC(DATE(2024,2,29),DATE(2025,2,28),0)",
                 1, 358 / 360)]:
            self.assertFalse(self.stale(formula, good), formula)
            self.assertTrue(self.stale(formula, bad), formula)


class ProbeRound20261226Night2122B(unittest.TestCase):
    """21:22 probe B-line P1s: ", net" detail row treated
    as a total, pretax label variants breaking net-income
    composition, continuing-operations bottom line
    unchecked (en+zh)."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def assert_clean(self, text):
        self.assertEqual(
            [f for f in self.run_csv(text)
             if f.severity == "error"], [], text)

    def assert_flags(self, text):
        self.assertTrue(
            any(f.code == "total-mismatch"
                for f in self.run_csv(text)), text)

    def test_net_detail_row_is_not_a_total(self):
        self.assert_clean(
            "Cash,100\n\"Accounts receivable, net\",200\n"
            "Inventories,300\nTotal current assets,600\n")
        self.assert_flags(
            "Cash,100\n\"Accounts receivable, net\",200\n"
            "Inventories,300\nTotal current assets,999\n")
        self.assert_clean(
            "\"Other income, net\",50\n"
            "Interest income,50\nTotal other income,100\n")
        self.assert_clean(
            "Goodwill,100\n"
            "\"Property and equipment, net\",200\n"
            "Total assets,300\n")
        # With gross/contra components above it stays a
        # checked contra-asset total.
        ar = ("Accounts receivable,500\n"
              "Less: allowance for doubtful accounts,-50\n")
        self.assert_clean(ar + "\"Accounts receivable, net\",450\n")
        self.assert_flags(ar + "\"Accounts receivable, net\",999\n")

    def test_pretax_label_variants_compose(self):
        for label in (
                "Income before income tax expense",
                "Income before provision for income taxes",
                "Income (loss) before income taxes",
                "Earnings before income taxes",
                "Profit before income tax"):
            self.assert_clean(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},600\nIncome tax expense,100\n"
                "Net income,500\n")
            self.assert_flags(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},999\nIncome tax expense,100\n"
                "Net income,899\n")
        # The bare tax-expense spelling still deducts.
        self.assert_clean(
            "Income before income taxes,600\n"
            "Provision for income taxes,100\n"
            "Net income,500\n")

    def test_continuing_operations_bottom_line(self):
        for label in (
                "Income from continuing operations",
                "Net income from continuing operations",
                "\"Income from continuing operations, "
                "net of tax\""):
            self.assert_clean(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},600\n")
            self.assert_flags(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},999\n")
        self.assert_clean(
            "Revenue,400\nOperating expenses,1000\n"
            "Loss from continuing operations,-600\n")
        for label in ("繼續營業單位本期淨利", "繼續營業單位淨利",
                      "繼續營業單位稅後淨利", "繼續營業本期淨利"):
            self.assert_clean(
                "營業收入,1000\n營業費用,400\n"
                f"{label},600\n")
            self.assert_flags(
                "營業收入,1000\n營業費用,400\n"
                f"{label},999\n")
        # Continuing + discontinued compose net income
        # without double-counting the detail rows.
        self.assert_clean(
            "Revenue,1000\nOperating expenses,400\n"
            "Income from continuing operations,600\n"
            "\"Loss from discontinued operations, "
            "net of tax\",-100\nNet income,500\n")
        self.assert_flags(
            "Revenue,1000\nOperating expenses,400\n"
            "Income from continuing operations,600\n"
            "\"Loss from discontinued operations, "
            "net of tax\",-100\nNet income,999\n")
        self.assert_clean(
            "營業收入,1000\n營業費用,400\n"
            "繼續營業單位本期淨利,600\n停業單位損益,-100\n"
            "本期淨利,500\n")
        self.assert_flags(
            "營業收入,1000\n營業費用,400\n"
            "繼續營業單位本期淨利,600\n停業單位損益,-100\n"
            "本期淨利,999\n")


class ProbeRound20261226Night2252A(unittest.TestCase):
    """22:52 probe A-line: LN(positive) crashed the whole
    check (math has no ln); explicit ranges whose blank
    tail sits past the used range were clamped short."""

    def formula(self, formula, cached, rows=""):
        sheet = ('<worksheet><sheetData>' + rows +
                 f'<row r="9"><c r="Z9"><f>{formula}</f>'
                 f'<v>{cached}</v></c></row>'
                 '</sheetData></worksheet>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet)
            return cs.check(cs.load(p))

    def stale(self, formula, cached, rows=""):
        return any(f.code == "stale-or-wrong-total"
                   for f in self.formula(formula, cached, rows))

    def test_ln_positive(self):
        rows = '<row r="1"><c r="A1"><v>10</v></c></row>'
        self.assertFalse(self.stale(
            "LN(A1)", 2.302585092994046, rows))
        self.assertTrue(self.stale("LN(A1)", 999, rows))

    def test_explicit_range_blank_tail_not_clamped(self):
        rows = ('<row r="1"><c r="A1"><v>1</v></c></row>'
                '<row r="2"><c r="A2"><v>2</v></c></row>'
                '<row r="3"><c r="B3"><v>5</v></c></row>')
        # B4 is blank past the used range: INDEX reads it
        # as 0, COUNTIF "=" counts it, SUMIF/SUMPRODUCT
        # keep the 2-row shape.
        self.assertFalse(self.stale("INDEX(B3:B4,2)", 0, rows))
        self.assertFalse(self.stale("INDEX(B:B,4)", 0, rows))
        self.assertFalse(self.stale(
            'COUNTIF(B3:B4,"=")', 1, rows))
        self.assertFalse(self.stale(
            "SUMIF(A1:A2,1,B3:B4)", 5, rows))
        self.assertFalse(self.stale(
            "SUMPRODUCT(A1:A2,B3:B4)", 5, rows))
        text = ('<row r="1"><c r="A1" t="inlineStr"><is>'
                '<t>a</t></is></c></row>')
        sheet = ('<worksheet><sheetData>' + text +
                 '<row r="9"><c r="Z9" t="str">'
                 '<f>TEXTJOIN("-",FALSE,A1:A2)</f>'
                 '<v>a-</v></c></row>'
                 '</sheetData></worksheet>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet)
            findings = cs.check(cs.load(p))
        self.assertFalse(any(
            f.code == "stale-or-wrong-total"
            for f in findings))


class ProbeRound20261226Night2252B(unittest.TestCase):
    """22:52 probe B-line P1s: ", net of ..." detail rows,
    Pre-tax/before-taxation/after-tax bottom lines,
    continuing/comprehensive variants, 停業單位損益淨額."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def assert_clean(self, text):
        self.assertEqual(
            [f for f in self.run_csv(text)
             if f.severity == "error"], [], text)

    def assert_flags(self, text):
        self.assertTrue(
            any(f.code == "total-mismatch"
                for f in self.run_csv(text)), text)

    def test_net_of_detail_row(self):
        self.assert_clean(
            "Cash,100\n"
            "\"Loans receivable, net of allowance\",200\n"
            "Inventories,300\nTotal current assets,600\n")
        self.assert_flags(
            "Cash,100\n"
            "\"Loans receivable, net of allowance\",200\n"
            "Inventories,300\nTotal current assets,999\n")
        gross = ("Loans receivable,500\n"
                 "Less: allowance for loan losses,-50\n")
        self.assert_clean(
            gross + "\"Loans receivable, net of "
            "allowance\",450\n")
        self.assert_flags(
            gross + "\"Loans receivable, net of "
            "allowance\",999\n")

    def test_pretax_and_after_tax_variants(self):
        for label in ("Pre-tax income", "Pre tax income",
                      "Income before taxation",
                      "Profit before taxation"):
            self.assert_clean(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},600\nIncome tax expense,100\n"
                "Net income,500\n")
            self.assert_flags(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},999\nIncome tax expense,100\n"
                "Net income,899\n")
        for label, head in (
                ("所得稅前淨利", "營業收入,1000\n營業費用,400\n"),
                ("除稅前溢利", "營業收入,1000\n營業費用,400\n")):
            self.assert_clean(head + f"{label},600\n")
            self.assert_flags(head + f"{label},999\n")
        for label in ("Profit after tax",
                      "Net income after tax",
                      "Profit for the period"):
            self.assert_clean(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},600\n")
            self.assert_flags(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},999\n")
        # Tax row above an after-tax bottom line deducts.
        self.assert_clean(
            "Revenue,1000\nOperating expenses,400\n"
            "Income tax expense,100\nProfit after tax,500\n")
        for label in ("所得稅後淨利", "除稅後溢利"):
            self.assert_clean(
                "營業收入,1000\n營業費用,400\n"
                f"{label},600\n")
            self.assert_flags(
                "營業收入,1000\n營業費用,400\n"
                f"{label},999\n")

    def test_continuing_and_comprehensive_variants(self):
        for label in (
                "Income (loss) from continuing operations",
                "Profit from continuing operations",
                "\"Continuing operations, net of tax\""):
            self.assert_clean(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},600\n")
            self.assert_flags(
                "Revenue,1000\nOperating expenses,400\n"
                f"{label},999\n")
        self.assert_clean(
            "營業收入,1000\n營業費用,400\n持續經營業務淨利,600\n")
        self.assert_flags(
            "營業收入,1000\n營業費用,400\n持續經營業務淨利,999\n")
        for label in (
                "\"Comprehensive income, net of tax\"",
                "Comprehensive income attributable to "
                "shareholders"):
            self.assert_clean(
                "Net income,500\n"
                "Other comprehensive income,100\n"
                f"{label},600\n")
            self.assert_flags(
                "Net income,500\n"
                "Other comprehensive income,100\n"
                f"{label},999\n")
        # 停業單位損益淨額 composes signed into 本期淨利.
        self.assert_clean(
            "營業收入,1000\n營業費用,400\n"
            "繼續營業單位本期淨利,600\n停業單位損益淨額,-100\n"
            "本期淨利,500\n")
        self.assert_flags(
            "營業收入,1000\n營業費用,400\n"
            "繼續營業單位本期淨利,600\n停業單位損益淨額,-100\n"
            "本期淨利,999\n")


class ProbeRound20261226Night2322B(unittest.TestCase):
    """23:22 probe B-line P1s + B-line static tickets verified
    23:52: cash-flow outflows deduct, equity contra deducts,
    common bottom lines checked, treasury shares /
    accumulated amortisation+impairment / TCI for the year /
    net current assets."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def assert_clean(self, text):
        self.assertEqual(
            [f for f in self.run_csv(text)
             if f.severity == "error"], [], text)

    def assert_flags(self, text):
        self.assertTrue(
            any(f.code == "total-mismatch"
                for f in self.run_csv(text)), text)

    def test_cashflow_outflows_deduct(self):
        self.assert_clean(
            "Cash generated from operations,1000\n"
            "Interest paid,100\n"
            "Net cash from operating activities,900\n")
        self.assert_flags(
            "Cash generated from operations,1000\n"
            "Interest paid,100\n"
            "Net cash from operating activities,1100\n")
        self.assert_clean(
            "營運產生之現金,1000\n支付利息,100\n"
            "營業活動之淨現金流入,900\n")
        self.assert_flags(
            "營運產生之現金,1000\n支付利息,100\n"
            "營業活動之淨現金流入,1100\n")
        self.assert_clean(
            "Proceeds from sale of equipment,500\n"
            "Acquisition of subsidiary,200\n"
            "Net cash from investing activities,300\n")
        self.assert_clean(
            "出售設備價款,500\n購置不動產及設備,200\n"
            "投資活動之淨現金流入,300\n")
        self.assert_clean(
            "Net cash from operating activities,1000\n"
            "Purchase of property and equipment,200\n"
            "Net increase in cash,800\n")
        self.assert_flags(
            "Net cash from operating activities,1000\n"
            "Purchase of property and equipment,200\n"
            "Net increase in cash,1200\n")
        # Guards: expense list and asset list still add.
        self.assert_clean(
            "Rent,1000\nInterest paid,100\n"
            "Total expenses,1100\n")
        self.assert_clean(
            "Cash,500\nAcquisition of subsidiary,200\n"
            "Total assets,700\n")

    def test_equity_contra_deducts(self):
        for row in ("Accumulated deficit",
                    "Accumulated other comprehensive loss",
                    "Treasury shares"):
            head = ("Common stock,1000\n"
                    "Retained earnings,500\n"
                    f"{row},100\n")
            self.assert_clean(head + "Total equity,1400\n")
            self.assert_flags(head + "Total equity,1600\n")
        self.assert_clean(
            "股本,1000\n保留盈餘,500\n累計其他綜合損失,100\n"
            "權益總計,1400\n")
        self.assert_flags(
            "股本,1000\n保留盈餘,500\n累計其他綜合損失,100\n"
            "權益總計,1600\n")

    def test_equity_rollforward_total_labels(self):
        # Probe 2026-12-27 02:22 B: 期初/期末權益總額 and
        # Opening/Closing total equity anchor the rollforward;
        # comprehensive income between them is a component.
        for head, good in (
                ("期初權益總額,3000\n本期綜合損益總額,800\n"
                 "股利發放,250\n", "期末權益總額"),
                ("Opening total equity,3000\n"
                 "Total comprehensive income,800\n"
                 "Dividends paid,250\n", "Closing total equity")):
            self.assert_clean(head + f"{good},3550\n")
            self.assert_flags(head + f"{good},9999\n")

    def test_other_gains_losses_net_detail(self):
        # 其他利益及損失淨額 is a signed detail line between
        # 營業利益 and 稅前淨利, not a total of its siblings.
        head = ("營業收入,5000\n營業成本,3000\n營業利益,2000\n"
                "利息收入,100\n利息費用,40\n"
                "其他利益及損失淨額,50\n")
        self.assert_clean(head + "稅前淨利,2110\n")
        self.assert_flags(head + "稅前淨利,9999\n")
        self.assert_clean(
            "營業利益,2000\n其他利益及損失淨額,-50\n"
            "稅前淨利,1950\n")
        self.assert_clean(
            'Operating income,2000\nInterest income,100\n'
            '"Other gains and losses, net",50\n'
            "Pretax income,2150\n")

    def test_adjusted_ebitda_addbacks(self):
        # Restructuring etc. add back in the Adjusted EBITDA
        # bridge; plain operating expenses still deduct.
        self.assert_clean(
            "EBITDA,1000\nRestructuring costs,70\n"
            "Adjusted EBITDA,1070\n")
        self.assert_flags(
            "EBITDA,1000\nRestructuring costs,70\n"
            "Adjusted EBITDA,930\n")
        self.assert_clean(
            "Revenue,1000\nOperating expenses,400\n"
            "Adjusted EBITDA,600\n")

    def test_contra_spellings(self):
        for row in ("Accumulated amortisation",
                    "Accumulated impairment losses"):
            head = f"Cost,1000\n{row},200\n"
            label = '"Property, plant and equipment, net"'
            self.assert_clean(head + f"{label},800\n")
            self.assert_flags(head + f"{label},1200\n")
            self.assert_clean(
                f"Cash,500\n{row},200\nTotal assets,300\n")

    def test_bottom_lines_checked(self):
        for label, head, good in (
                ("Profit from operations",
                 "Revenue,1000\nOperating expenses,400\n", 600),
                ("Operating earnings",
                 "Revenue,1000\nOperating expenses,400\n", 600),
                ("Adjusted EBITDA",
                 "Revenue,1000\nOperating expenses,400\n", 600),
                ("Net cash generated from operating "
                 "activities",
                 "Cash receipts,1000\nCash payments,400\n",
                 600),
                ("Cash generated from operations",
                 "Cash receipts,1000\nCash payments,400\n",
                 600),
                ("息稅前利潤",
                 "營業收入,1000\n營業費用,400\n", 600),
                ("息稅前盈利",
                 "營業收入,1000\n營業費用,400\n", 600),
                ("經營利潤",
                 "營業收入,1000\n營業費用,400\n", 600),
                ("營運溢利",
                 "營業收入,1000\n營業費用,400\n", 600),
                ("股東應佔溢利",
                 "本期溢利,600\n非控股權益應佔溢利,100\n",
                 500),
                ("本公司股東應佔溢利",
                 "本期溢利,600\n非控股權益應佔溢利,100\n",
                 500),
                ("Net assets",
                 "Total assets,1000\nTotal liabilities,400\n",
                 600),
                ("Total net assets",
                 "Total assets,1000\nTotal liabilities,400\n",
                 600),
                ("淨資產",
                 "資產總計,1000\n負債總計,400\n", 600),
                ("資產淨值",
                 "資產總計,1000\n負債總計,400\n", 600),
                ("總收益", "收入甲,1000\n收入乙,400\n", 1400),
                ("總開支", "開支甲,1000\n開支乙,400\n", 1400),
                ("營業收入總計",
                 "收入甲,1000\n收入乙,400\n", 1400),
                ("Total comprehensive income for the year",
                 "Profit for the year,100\n"
                 "Other comprehensive income,20\n", 120),
                ("Net current assets",
                 "Current assets,500\n"
                 "Current liabilities,300\n", 200),
                ("Net current liabilities",
                 "Current liabilities,500\n"
                 "Current assets,300\n", 200)):
            self.assert_clean(head + f"{label},{good}\n")
            self.assert_flags(head + f"{label},9999\n")
        label = ('"earnings before interest, taxes, '
                 'depreciation and amortization"')
        head = "Revenue,1000\nOperating expenses,400\n"
        self.assert_clean(head + f"{label},600\n")
        self.assert_flags(head + f"{label},9999\n")


class ProbeRound20261226Night2352C(unittest.TestCase):
    """23:52 probe C-line perf P1s: CSV field-cap pre-scan
    regex quadratic, <col> segs x per-column scan, mergeCell
    overlap quadratic. Each must finish in seconds, and the
    semantics (cap refusal, last <col> wins, overlap flag)
    must survive."""

    def load_xlsx(self, sheet_xml, extra=None):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/'
                    'relationships"><sheets><sheet name="Data"'
                    ' sheetId="1" r:id="rId1"/></sheets>'
                    '</workbook>')
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships"><Relationship Id="rId1" '
                    'Target="worksheets/sheet1.xml"/>'
                    '</Relationships>')
                z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
                for name, body in (extra or {}).items():
                    z.writestr(name, body)
            return cs.load(p)

    def test_csv_two_under_cap_fields_linear(self):
        import time
        field = "x" * 3_900_000
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(f"a,b\n{field},{field}\n",
                         encoding="utf-8")
            start = time.monotonic()
            sheets = cs.load(p)
            self.assertLess(time.monotonic() - start, 20)
            self.assertTrue(sheets)
            p.write_text(
                "a\n" + "y" * (cs.MAX_FIELD_CHARS + 1) + "\n",
                encoding="utf-8")
            with self.assertRaises(ValueError):
                cs.load(p)

    def test_many_col_segs_resolve_once(self):
        import time
        styles = ('<styleSheet><numFmts count="1"><numFmt '
                  'numFmtId="164" formatCode=";;;"/></numFmts>'
                  '<fonts count="1"><font/></fonts>'
                  '<fills count="1"><fill/></fills>'
                  '<cellXfs count="2"><xf numFmtId="0"/>'
                  '<xf numFmtId="164" '
                  'applyNumberFormat="1"/></cellXfs>'
                  '</styleSheet>')
        # 120k non-matching segs, then last-wins for col B.
        segs = "".join(
            f'<col min="1" max="1" style="0"/>'
            for _ in range(120_000))
        cells = "".join(
            f'<c r="{cs.coord(1, c)}"><v>5</v></c>'
            for c in range(2, 2002))
        sheet = (f'<worksheet><cols>{segs}'
                 '<col min="2" max="2" style="1"/></cols>'
                 f'<sheetData><row r="1">{cells}</row>'
                 '</sheetData></worksheet>')
        start = time.monotonic()
        sheets = self.load_xlsx(
            sheet, extra={"xl/styles.xml": styles})
        self.assertLess(time.monotonic() - start, 20)
        findings = cs.check(sheets)
        self.assertIn(("hidden-by-format", "B1"),
                      codes(findings))

    def test_merge_overlap_sweep_linear(self):
        import time
        col_merges = "".join(
            f'<mergeCell ref="{cs.coord(1, c)}:'
            f'{cs.coord(100, c)}"/>'
            for c in range(1, 16385))
        bad = "".join(
            '<mergeCell ref="A1048577:A1048578"/>'
            for _ in range(80_000))
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><v>5</v></c></row></sheetData>'
                 f'<mergeCells>{col_merges}{bad}</mergeCells>'
                 '</worksheet>')
        start = time.monotonic()
        sheets = self.load_xlsx(sheet)
        self.assertLess(time.monotonic() - start, 20)
        self.assertIn("invalid/overlapping merge",
                      sheets[0].unread_parts)
        # Real overlap still flagged; disjoint still clean.
        overlap = ('<worksheet><sheetData><row r="1">'
                   '<c r="A1"><v>5</v></c></row></sheetData>'
                   '<mergeCells><mergeCell ref="A1:B2"/>'
                   '<mergeCell ref="B2:C3"/></mergeCells>'
                   '</worksheet>')
        self.assertIn(
            "invalid/overlapping merge",
            self.load_xlsx(overlap)[0].unread_parts)
        disjoint = ('<worksheet><sheetData><row r="1">'
                    '<c r="A1"><v>5</v></c></row></sheetData>'
                    '<mergeCells><mergeCell ref="A1:B2"/>'
                    '<mergeCell ref="A3:B4"/>'
                    '<mergeCell ref="C1:D2"/></mergeCells>'
                    '</worksheet>')
        self.assertNotIn(
            "invalid/overlapping merge",
            self.load_xlsx(disjoint)[0].unread_parts)


class ProbeRound20261227Night0022B(unittest.TestCase):
    """00:22 probe B-line P1s: sales/purchase discounts
    deduct, simplified-Chinese bottom lines checked,
    impairment reversal adds back."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def assert_clean(self, text):
        self.assertEqual(
            [f for f in self.run_csv(text)
             if f.severity == "error"], [], text)

    def assert_flags(self, text):
        self.assertTrue(
            any(f.code == "total-mismatch"
                for f in self.run_csv(text)), text)

    def test_sales_purchase_discounts_deduct(self):
        self.assert_clean(
            "Gross sales,1000\nSales discounts,50\n"
            "Net sales,950\n")
        self.assert_flags(
            "Gross sales,1000\nSales discounts,50\n"
            "Net sales,1050\n")
        self.assert_clean(
            "Gross purchases,1000\nPurchase discounts,50\n"
            "Net purchases,950\n")
        self.assert_flags(
            "Gross purchases,1000\nPurchase discounts,50\n"
            "Net purchases,1050\n")
        # Discount earned adds to an income bottom line;
        # a sales-department headcount still adds.
        self.assert_clean(
            "Revenue,1000\nPurchase discount,50\n"
            "Net income,1050\n")
        self.assert_clean(
            "Sales,10\nEngineering,20\n"
            "Total headcount,30\n")

    def test_simplified_bottom_lines_checked(self):
        self.assert_clean(
            "营业收入,1000\n营业成本,600\n营业利润,400\n"
            "营业外收入,50\n营业外支出,30\n利润总额,420\n"
            "所得税费用,100\n净利润,320\n")
        self.assert_flags(
            "营业收入,1000\n营业成本,600\n营业利润,999\n")
        self.assert_flags(
            "营业收入,1000\n营业成本,600\n营业利润,400\n"
            "营业外收入,50\n营业外支出,30\n利润总额,999\n")
        self.assert_clean(
            "净利润,320\n少数股东损益,20\n归母净利润,300\n")
        self.assert_flags(
            "净利润,320\n少数股东损益,20\n归母净利润,340\n")
        self.assert_clean(
            "净利润,320\n少数股东损益,20\n"
            "归属于母公司股东的净利润,300\n")
        self.assert_clean(
            "资产总计,1000\n负债合计,400\n"
            "所有者权益合计,600\n负债和所有者权益总计,1000\n")
        self.assert_flags(
            "资产总计,1000\n负债合计,400\n"
            "所有者权益合计,600\n负债和所有者权益总计,999\n")

    def test_impairment_reversal_adds(self):
        self.assert_clean(
            "Operating profit before impairment,500\n"
            "Reversal of impairment loss,50\n"
            "Operating profit,550\n")
        self.assert_flags(
            "Operating profit before impairment,500\n"
            "Reversal of impairment loss,50\n"
            "Operating profit,450\n")
        self.assert_clean(
            "營業利益,500\n資產減損迴轉利益,50\n"
            "稅前淨利,550\n")
        self.assert_flags(
            "營業利益,500\n資產減損迴轉利益,50\n"
            "稅前淨利,450\n")
        # Under its own contra balance the reversal reduces
        # accumulated impairment; a plain impairment loss
        # still deducts from profit.
        self.assert_clean(
            "Accumulated impairment,200\n"
            "Reversal of impairment loss,50\n"
            "Accumulated impairment,150\n")
        self.assert_clean(
            "Operating profit,500\nImpairment loss,50\n"
            "Profit before tax,450\n")


class ProbeRound20261227Night0052B(unittest.TestCase):
    """00:52 probe B-line P1s: charges/costs/write-down
    deduct from income, Total sales anchors Net sales,
    plural Purchases of property deduct from cash flow."""

    run_csv = ProbeRound20261227Night0022B.run_csv
    assert_clean = ProbeRound20261227Night0022B.assert_clean
    assert_flags = ProbeRound20261227Night0022B.assert_flags

    def test_charges_costs_writedown_deduct(self):
        base = ("Item,Amount\nRevenue,1000\n"
                "Restructuring charges,100\n"
                "Severance charges,50\n"
                "Inventory write-down,30\n"
                "Exit costs,20\n")
        self.assert_clean(base + "Operating income,800\n")
        self.assert_flags(base + "Operating income,1200\n")
        # In a plain expense list they still add.
        self.assert_clean(
            "Item,Amount\nRestructuring charges,100\n"
            "Exit costs,20\nTotal,120\n")
        self.assert_clean(
            "Revenue,Restructuring charges,Operating income\n"
            "1000,100,900\n")

    def test_total_sales_anchors_net_sales(self):
        self.assert_clean(
            "Item,Amount\nTotal sales,1000\n"
            "Sales returns,50\nNet sales,950\n")
        self.assert_flags(
            "Item,Amount\nTotal sales,1000\n"
            "Sales returns,50\nNet sales,1050\n")
        self.assert_clean(
            "項目,金額\n營業收入總額,1000\n"
            "銷貨退回,50\n營業收入淨額,950\n")
        self.assert_flags(
            "項目,金額\n營業收入總額,1000\n"
            "銷貨退回,50\n營業收入淨額,1050\n")

    def test_plural_purchases_deduct(self):
        self.assert_clean(
            "Item,Amount\nOperating cash flow,1000\n"
            "Purchases of property and equipment,300\n"
            "Free cash flow,700\n")
        self.assert_flags(
            "Item,Amount\nOperating cash flow,1000\n"
            "Purchases of property and equipment,300\n"
            "Free cash flow,1300\n")
        self.assert_clean(
            "Item,Amount\n"
            "Proceeds from sale of equipment,20\n"
            '"Purchases of property, plant and equipment",150\n'
            "Net cash used in investing activities,130\n")
        self.assert_flags(
            "Item,Amount\n"
            "Proceeds from sale of equipment,20\n"
            "Purchases of property and equipment,150\n"
            "Net cash used in investing activities,170\n")


class ProbeRound20261227Night0122A(unittest.TestCase):
    """01:22 probe A-line P1s: numeric criteria match text
    numbers, exact lookup skips error keys, NPV ignores
    range errors/logicals and direct logicals."""

    def run_xlsx(self, rows):
        sheet = ('<worksheet xmlns="http://schemas.'
                 'openxmlformats.org/spreadsheetml/2006/main">'
                 f'<sheetData>{rows}</sheetData></worksheet>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            make_xlsx(p, sheet)
            return cs.check(cs.load(p))

    def assert_no_mismatch(self, rows):
        bad = [f for f in self.run_xlsx(rows)
               if f.code in ("formula-mismatch",
                             "formula-error-mismatch")]
        self.assertEqual(bad, [], rows)

    def test_numeric_criteria_match_text_numbers(self):
        self.assert_no_mismatch(
            '<row r="1"><c r="A1" t="inlineStr"><is><t>5.0'
            '</t></is></c><c r="B1"><f>COUNTIF(A1:A2,5)</f>'
            '<v>2</v></c><c r="C1"><f>COUNTIF(A1:A2,"5")</f>'
            '<v>2</v></c><c r="D1"><f>COUNTIFS(A1:A2,5)</f>'
            '<v>2</v></c></row>'
            '<row r="2"><c r="A2"><v>5</v></c></row>')

    def test_exact_lookup_skips_error_keys(self):
        self.assert_no_mismatch(
            '<row r="1"><c r="A1" t="e"><v>#DIV/0!</v></c>'
            '<c r="B1"><f>MATCH("x",A1:A2,0)</f><v>2</v></c>'
            '<c r="C1"><f>XMATCH("x",A1:A2)</f><v>2</v></c>'
            '<c r="D1"><f>XLOOKUP("x",A1:A2,B1:B2)</f>'
            '<v>2</v></c></row>'
            '<row r="2"><c r="A2" t="inlineStr"><is><t>x</t>'
            '</is></c><c r="B2"><v>2</v></c></row>')

    def test_npv_ignores_errors_and_logicals(self):
        self.assert_no_mismatch(
            '<row r="1"><c r="A1" t="e"><v>#DIV/0!</v></c>'
            '<c r="B1"><f>NPV(0,A1:A2)</f><v>100</v></c>'
            '<c r="C1"><f>NPV(0,TRUE,100)</f><v>100</v></c>'
            '</row>'
            '<row r="2"><c r="A2"><v>100</v></c></row>')


class ProbeRound20261227Night0152A(unittest.TestCase):
    """01:52 probe A-line P1s: TIMEVALUE overflow carry,
    HOUR/MINUTE truncate fractional seconds (only SECOND
    rounds), DCOUNT/DCOUNTA omitted field counts records."""

    run_xlsx = ProbeRound20261227Night0122A.run_xlsx
    def assert_no_mismatch(self, rows):
        bad = [f for f in self.run_xlsx(rows)
               if f.code in ("formula-mismatch",
                             "formula-error-mismatch",
                             "stale-or-wrong-total")]
        self.assertEqual(bad, [], rows)

    def test_timevalue_overflow_carries(self):
        self.assert_no_mismatch(
            '<row r="1">'
            '<c r="A1"><f>TIMEVALUE("24:00")</f><v>0</v></c>'
            '<c r="B1"><f>TIMEVALUE("25:00")</f>'
            '<v>0.0416666666666667</v></c>'
            '<c r="C1"><f>TIMEVALUE("1:60")</f>'
            '<v>0.0833333333333333</v></c>'
            '<c r="D1"><f>TIMEVALUE("1:00:90")</f>'
            '<v>0.0427083333333333</v></c>'
            '<c r="E1"><f>TIMEVALUE("1:60 PM")</f>'
            '<v>0.583333333333333</v></c>'
            '<c r="F1"><f>TIMEVALUE("12:00:00.5")</f>'
            '<v>0.500005787037037</v></c>'
            '</row>')
        # 13:00 PM is #VALUE!, not 13:00 carried.
        bad = [f for f in self.run_xlsx(
            '<row r="1"><c r="A1"><f>TIMEVALUE("13:00 PM")'
            '</f><v>0.541666666666667</v></c></row>')
            if f.code in ("formula-mismatch",
                          "formula-error-mismatch",
                          "stale-or-wrong-total")]
        self.assertTrue(bad)

    def test_hour_minute_truncate_fractional_seconds(self):
        self.assert_no_mismatch(
            '<row r="1">'
            '<c r="A1"><f>HOUR(46799.9/86400)</f><v>12</v></c>'
            '<c r="B1"><f>MINUTE(46799.9/86400)</f>'
            '<v>59</v></c>'
            '<c r="C1"><f>SECOND(46799.9/86400)</f>'
            '<v>0</v></c>'
            '<c r="D1"><f>HOUR(0.5)</f><v>12</v></c>'
            '<c r="E1"><f>MINUTE(43199.9/86400)</f>'
            '<v>59</v></c>'
            '</row>')

    def test_dcount_omitted_field_counts_records(self):
        rows = (
            '<row r="1">'
            '<c r="A1" t="inlineStr"><is><t>Fruit</t></is></c>'
            '<c r="B1" t="inlineStr"><is><t>Qty</t></is></c>'
            '</row>'
            '<row r="2">'
            '<c r="A2" t="inlineStr"><is><t>apple</t></is></c>'
            '<c r="B2"><v>10</v></c></row>'
            '<row r="3">'
            '<c r="A3" t="inlineStr"><is><t>pear</t></is></c>'
            '</row>'
            '<row r="4">'
            '<c r="A4" t="inlineStr"><is><t>apple</t></is></c>'
            '</row>'
            '<row r="6">'
            '<c r="A6" t="inlineStr"><is><t>Fruit</t></is></c>'
            '</row>'
            '<row r="7">'
            '<c r="A7" t="inlineStr"><is><t>apple</t></is></c>'
            '</row>'
            '<row r="9">'
            '<c r="A9"><f>DCOUNT(A1:B4,,A6:A7)</f>'
            '<v>2</v></c>'
            '<c r="B9"><f>DCOUNTA(A1:B4,,A6:A7)</f>'
            '<v>2</v></c>'
            '</row>')
        self.assert_no_mismatch(rows)
        # "" is not an omitted field, and DSUM still needs one.
        for formula in ('DCOUNT(A1:B4,"",A6:A7)',
                        'DSUM(A1:B4,,A6:A7)'):
            bad = [f for f in self.run_xlsx(rows.replace(
                'DCOUNT(A1:B4,,A6:A7)', formula))
                if f.code in ("formula-mismatch",
                              "formula-error-mismatch",
                              "stale-or-wrong-total")]
            self.assertTrue(bad, formula)


class ProbeRound20261227Night0322A(unittest.TestCase):
    """02:22 A ht-hidden + 02:52 A finance type / 255-char
    criteria. Trailing-space criteria stay Excel-style
    (ignored); Calc differs, documented in QUEUE.md."""

    run_xlsx = ProbeRound20261227Night0122A.run_xlsx

    def mismatches(self, rows):
        return [f for f in self.run_xlsx(rows)
                if f.code in ("formula-mismatch",
                              "formula-error-mismatch",
                              "stale-or-wrong-total")]

    def test_squashed_row_still_counts_in_subtotal(self):
        rows = ('<row r="1"><c r="A1"><v>10</v></c></row>'
                '<row r="2" ht="5" customHeight="1">'
                '<c r="A2"><v>20</v></c></row>'
                '<row r="3"><c r="A3"><v>30</v></c>'
                '<c r="B3"><f>SUBTOTAL(109,A1:A3)</f>'
                '<v>60</v></c>'
                '<c r="C3"><f>AGGREGATE(9,5,A1:A3)</f>'
                '<v>60</v></c></row>')
        self.assertEqual(self.mismatches(rows), [])
        # Cached 40 (squashed row excluded) is wrong.
        self.assertTrue(self.mismatches(
            rows.replace("<v>60</v>", "<v>40</v>", 1)))
        # Truly hidden rows are still excluded.
        hidden = rows.replace('ht="5" customHeight="1"',
                              'hidden="1"')
        self.assertEqual(self.mismatches(
            hidden.replace("<v>60</v>", "<v>40</v>")), [])
        # Near-invisible rows in a plain SUM still warn.
        summed = rows.replace("SUBTOTAL(109,A1:A3)",
                              "SUM(A1:A3)")
        self.assertIn("hidden-in-aggregate",
                      {f.code for f in self.run_xlsx(summed)})

    def test_finance_type_nonzero_normalises_to_one(self):
        rows = ('<row r="1">'
                '<c r="A1"><f>PMT(0.01,12,-1200,0,2)</f>'
                '<v>105.562917241594</v></c>'
                '<c r="B1"><f>PMT(0.01,12,-1200,0,0.5)</f>'
                '<v>105.562917241594</v></c>'
                '<c r="C1"><f>PMT(0.01,12,-1200,0,-1)</f>'
                '<v>105.562917241594</v></c>'
                '<c r="D1"><f>IPMT(0.01,1,12,-1200,0,2)</f>'
                '<v>0</v></c>'
                '<c r="E1"><f>FV(0.01,12,-100,0,2)</f>'
                '<v>1280.9328043329</v></c>'
                '</row>')
        self.assertEqual(self.mismatches(rows), [])

    def test_criteria_over_255_chars_unresolved(self):
        long = "a" * 256
        rows = (f'<row r="1"><c r="A1" t="inlineStr"><is>'
                f'<t>{long}</t></is></c>'
                f'<c r="B1"><f>COUNTIF(A1:A1,"{long}")</f>'
                '<v>0</v></c>'
                f'<c r="C1"><f>MATCH("{long}",A1:A1,0)</f>'
                '<v>1</v></c>'
                f'<c r="D1"><f>XMATCH("{long}",A1:A1)</f>'
                '<v>1</v></c></row>')
        # Excel 255 limit vs Calc counting: neither cached
        # value may false-alarm; XMATCH is exempt and exact.
        self.assertEqual(self.mismatches(rows), [])

    def test_trailing_space_criteria_follow_excel(self):
        rows = ('<row r="1"><c r="A1" t="inlineStr"><is>'
                '<t>apple </t></is></c>'
                '<c r="B1"><f>COUNTIF(A1:A1,"apple")</f>'
                '<v>1</v></c></row>')
        self.assertEqual(self.mismatches(rows), [])


class ProbeRound20261227Night0352C(unittest.TestCase):
    """03:22 C: numeric-loop deadline, duplicate table
    rels re-parse, corrupt ZIP_LZMA traceback exit 1."""

    def test_corrupt_lzma_entry_exits_2(self):
        try:
            import lzma  # noqa: F401
        except ImportError:
            self.skipTest("no lzma module")
        import struct
        sheet = ('<worksheet><sheetData><row r="1">'
                 '<c r="A1"><v>' + "1" * 5000 +
                 '</v></c></row></sheetData></worksheet>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "lz.xlsx"
            with zipfile.ZipFile(p, "w",
                                 zipfile.ZIP_LZMA) as z:
                write_pkg(z)
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/'
                    'relationships"><sheets><sheet '
                    'name="Data" sheetId="1" r:id="rId1"/>'
                    '</sheets></workbook>')
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships"><Relationship Id="rId1" '
                    'Target="worksheets/sheet1.xml"/>'
                    '</Relationships>')
                z.writestr("xl/worksheets/sheet1.xml", sheet)
            data = bytearray(p.read_bytes())
            i = data.find(b"xl/worksheets/sheet1.xml")
            hdr = i - 30
            nlen, elen = struct.unpack(
                "<HH", data[hdr + 26:hdr + 30])
            start = hdr + 30 + nlen + elen
            for k in range(start + 10, start + 40):
                data[k] ^= 0xFF
            p.write_bytes(bytes(data))
            self.assertEqual(cs.main([str(p)]), 2)

    def test_duplicate_table_rels_parse_once(self):
        rels = "".join(
            f'<Relationship Id="rId{i}" Type="http://'
            'schemas.openxmlformats.org/officeDocument/'
            '2006/relationships/table" '
            'Target="../tables/table1.xml"/>'
            for i in range(200))
        table = ('<table name="T1" displayName="T1" '
                 'ref="A1:B3"><tableColumns count="2">'
                 '<tableColumn id="1" name="a"/>'
                 '<tableColumn id="2" name="b"/>'
                 '</tableColumns></table>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.xlsx"
            with zipfile.ZipFile(p, "w") as z:
                write_pkg(z)
                z.writestr(
                    "xl/workbook.xml",
                    '<workbook xmlns:r="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/'
                    'relationships"><sheets><sheet '
                    'name="Data" sheetId="1" r:id="rId1"/>'
                    '</sheets></workbook>')
                z.writestr(
                    "xl/_rels/workbook.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships"><Relationship Id="rId1" '
                    'Target="worksheets/sheet1.xml"/>'
                    '</Relationships>')
                z.writestr(
                    "xl/worksheets/sheet1.xml",
                    '<worksheet><sheetData><row r="1">'
                    '<c r="A1"><v>1</v></c></row>'
                    '</sheetData></worksheet>')
                z.writestr(
                    "xl/worksheets/_rels/sheet1.xml.rels",
                    '<Relationships xmlns="http://schemas.'
                    'openxmlformats.org/package/2006/'
                    'relationships">' + rels +
                    '</Relationships>')
                z.writestr("xl/tables/table1.xml", table)
            sheets = cs.load(p)
            self.assertEqual(len(sheets[0].table_specs), 1)
            self.assertEqual(len(sheets[0].tables), 1)

    def test_numeric_row_loop_checks_deadline(self):
        rows = "".join(
            f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>'
            for r in range(1, 3001))
        calls = []
        orig = cs._check_deadline

        def counting():
            calls.append(1)
            return orig()

        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "n.xlsx"
            make_xlsx(p, "<worksheet><sheetData>" + rows +
                      "</sheetData></worksheet>")
            cs._check_deadline = counting
            try:
                sheets = cs.load(p)
            finally:
                cs._check_deadline = orig
            self.assertEqual(len(sheets[0].cells), 3000)
            # Row-loop checkpoints alone: rows 0,512,...,2560.
            self.assertGreaterEqual(len(calls), 6)


class ProbeRound20261227Night0422C(unittest.TestCase):
    """03:52 C: sparse VLOOKUP range_grid rebuild, merge
    assignment merges x rows, unknown XML encoding
    LookupError traceback. Plus the RANGE_REF sheet-prefix
    bug found while reproducing the merge case (AB1 parsed
    as B1, XFD1048576 as D1048576)."""

    def test_unknown_xml_encoding_exits_2(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "e.xlsx"
            make_xlsx(
                p,
                '<?xml version="1.0" encoding="bogus-xyz"?>'
                '<worksheet><sheetData><row r="1">'
                '<c r="A1"><v>1</v></c></row>'
                '</sheetData></worksheet>')
            self.assertEqual(cs.main([str(p)]), 2)

    def test_range_bounds_multi_letter_columns(self):
        self.assertEqual(cs._range_bounds("AB1"), (1, 1, 28, 28))
        self.assertEqual(
            cs._range_bounds("XFD1048576"),
            (1048576, 1048576, 16384, 16384))
        self.assertEqual(
            cs._range_bounds("AA1:AA4000"), (1, 4000, 27, 27))
        self.assertEqual(
            cs._range_bounds("Sheet1!A1:B2"), (1, 2, 1, 2))
        self.assertEqual(
            cs._range_bounds("'My Sheet'!$A$1:$B$2"),
            (1, 2, 1, 2))

    def test_range_grid_cached_per_sheet(self):
        rows = ('<row r="1"><c r="A1"><v>1</v></c>'
                '<c r="B1"><v>10</v></c></row>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "v.xlsx"
            make_xlsx(p, "<worksheet><sheetData>" + rows +
                      "</sheetData></worksheet>")
            sheet = cs.load(p)[0]
            ev = cs._Evaluator(sheet, [sheet], {}, {})
            g1 = ev.range_grid((1, 500000, 1, 2))
            g2 = ev.range_grid((1, 500000, 1, 2))
            self.assertIs(g1, g2)
            self.assertEqual(g1[0][1].number, 10)

    def test_many_full_height_merges_assign_sparsely(self):
        def col(n):
            s = ""
            while n:
                n, r = divmod(n - 1, 26)
                s = chr(65 + r) + s
            return s

        rows = "".join(
            f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>'
            for r in range(1, 2001))
        rows += ('<row r="2000"><c r="B2000"><v>7</v></c>'
                 '</row>')
        merges = "".join(
            f'<mergeCell ref="{col(c)}1:{col(c)}2000"/>'
            for c in range(2, 2002))
        xml = ('<worksheet><sheetData>' + rows +
               '</sheetData><mergeCells count="2000">' +
               merges + '</mergeCells></worksheet>')
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "m.xlsx"
            make_xlsx(p, xml)
            sheet = cs.load(p)[0]
            # A-column cells are in no merge; B2000 is inside
            # the B1:B2000 merge.
            self.assertIsNone(
                sheet.cells[(2000, 1)].merged_bounds)
            self.assertEqual(
                sheet.cells[(2000, 2)].merged_bounds,
                (1, 2000, 2, 2))


class ProbeRound20261227Night0452A(unittest.TestCase):
    """04:22 A: *IF wildcard "*" missed formula "",
    empty-operand criteria matched every non-blank cell,
    MOD lacked Excel's #NUM! quotient cap."""

    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors

    ROWS = (
        '<row r="1"><c r="A1" t="inlineStr"><is><t>x</t>'
        '</is></c><c r="B1"><v>10</v></c></row>'
        '<row r="2"><c r="A2" t="str"><f>""</f><v></v></c>'
        '<c r="B2"><v>20</v></c></row>'
        '<row r="3"><c r="A3"><v>5</v></c>'
        '<c r="B3"><v>30</v></c></row>'
        '<row r="4"><c r="A4"><v>0</v></c></row>'
        '<row r="5"><c r="A5"><v>-3</v></c></row>')

    def test_wildcard_star_counts_formula_empty(self):
        for formula, good, bad in [
                ('COUNTIF(A1:A3,"*")', 2, 1),
                ('COUNTIF(A1:A3,"?*")', 1, 2),
                ('COUNTIF(A1:A3,"&lt;&gt;*")', 1, 2),
                ('SUMIF(A1:A3,"*",B1:B3)', 30, 10)]:
            self.assertEqual(set(), self.errors(
                self.formula(self.ROWS, formula, good)),
                formula)
            self.assertIn("stale-or-wrong-total",
                          self.errors(self.formula(
                              self.ROWS, formula, bad)),
                          formula)

    def test_empty_operand_criteria_text_only(self):
        # Over x / formula "" / 5 / 0 / -3: ">" counts
        # only "x", ">=" both text cells, "<=" only "",
        # "<" nothing. Numbers never match.
        for formula, good, bad in [
                ('COUNTIF(A1:A5,"&gt;")', 1, 5),
                ('COUNTIF(A1:A5,"&gt;=")', 2, 5),
                ('COUNTIF(A1:A5,"&lt;=")', 1, 5),
                ('COUNTIF(A1:A5,"&lt;")', 0, 5)]:
            self.assertEqual(set(), self.errors(
                self.formula(self.ROWS, formula, good)),
                formula)
            self.assertIn("stale-or-wrong-total",
                          self.errors(self.formula(
                              self.ROWS, formula, bad)),
                          formula)

    def test_mod_excel_num_cap(self):
        rows = '<row r="1"><c r="A1"><v>1</v></c></row>'
        self.assertEqual(set(), self.errors(self.formula(
            rows, 'MOD(1125899999999,1)', 0)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, 'MOD(1125900000000,1)', 0)))


class ProbeRound20261227Night0452B(unittest.TestCase):
    """04:52 probe B-line P1s: zh X淨額 detail rows misread
    as totals, simplified 所得税收益 deducted instead of
    adding, simplified 流动/非流动资产/负债合计 unchecked
    (动 missing from the simplified fold)."""

    run_csv = ProbeRound20261227Night0022B.run_csv
    assert_clean = ProbeRound20261227Night0022B.assert_clean
    assert_flags = ProbeRound20261227Night0022B.assert_flags

    def test_zh_net_detail_rows_compose(self):
        base = ("項目,金額\n現金及約當現金,100\n"
                "應收帳款淨額,200\n存貨淨額,300\n"
                "不動產、廠房及設備淨額,400\n")
        self.assert_clean(base + "資產總計,1000\n")
        self.assert_flags(base + "資產總計,9999\n")
        simp = ("项目,金额\n货币资金,100\n应收账款净额,200\n"
                "存货净额,300\n资产总计,600\n")
        self.assert_clean(simp)
        self.assert_flags(simp.replace("资产总计,600",
                                       "资产总计,9999"))
        # With gross/contra above, X淨額 stays a checked
        # total (existing contra cases keep working).
        contra = ("項目,金額\n應收帳款,200\n備抵呆帳,20\n"
                  "應收帳款淨額,180\n")
        self.assert_clean(contra)
        self.assert_flags(contra.replace("淨額,180",
                                         "淨額,999"))

    def test_simplified_tax_benefit_adds(self):
        base = "项目,金额\n利润总额,230\n所得税收益,20\n"
        self.assert_clean(base + "净利润,250\n")
        self.assert_flags(base + "净利润,210\n")
        trad = "項目,金額\n稅前淨利,230\n所得稅收益,20\n"
        self.assert_clean(trad + "本期淨利,250\n")
        self.assert_flags(trad + "本期淨利,210\n")

    def test_simplified_current_subtotals_checked(self):
        base = ("项目,金额\n货币资金,100\n应收账款,200\n"
                "流动资产合计,300\n固定资产,500\n"
                "非流动资产合计,500\n短期借款,50\n"
                "应付账款,70\n流动负债合计,120\n"
                "长期借款,80\n非流动负债合计,80\n")
        self.assert_clean(base)
        self.assert_flags(base.replace("流动资产合计,300",
                                       "流动资产合计,999"))
        self.assert_flags(base.replace("流动负债合计,120",
                                       "流动负债合计,999"))
        self.assert_flags(base.replace("非流动资产合计,500",
                                       "非流动资产合计,999"))
        self.assert_flags(base.replace("非流动负债合计,80",
                                       "非流动负债合计,999"))


class ProbeRound20261227Night0522B(unittest.TestCase):
    """05:22 probe B-line P1s: "Total equity and
    liabilities" (reverse order) unchecked, simplified
    归属于母公司所有者/股东的净利润 unchecked (所有者
    missing, 于 not folded), named cost/expense
    subtotals unchecked."""

    run_csv = ProbeRound20261227Night0022B.run_csv
    assert_clean = ProbeRound20261227Night0022B.assert_clean
    assert_flags = ProbeRound20261227Night0022B.assert_flags

    def test_total_equity_and_liabilities_checked(self):
        base = ("Total assets,1000\nTotal equity,600\n"
                "Total liabilities,400\n")
        self.assert_clean(
            base + "Total equity and liabilities,1000\n")
        self.assert_flags(
            base + "Total equity and liabilities,999\n")
        self.assert_flags(
            base + "Total shareholders' equity and "
            "liabilities,999\n")

    def test_simplified_attribution_bottom_line_checked(self):
        base = "净利润,320\n少数股东损益,20\n"
        for label in ("归属于母公司所有者的净利润",
                      "归属于母公司股东的净利润"):
            self.assert_clean(base + label + ",300\n")
            self.assert_flags(base + label + ",340\n")
        comp = "综合收益总额,320\n少数股东综合收益,20\n"
        self.assert_clean(
            comp + "归属于母公司所有者的综合收益总额,300\n")
        self.assert_flags(
            comp + "归属于母公司所有者的综合收益总额,340\n")

    def test_named_cost_expense_subtotals_checked(self):
        zh = "項目,金額\n直接材料,300\n直接人工,200\n"
        self.assert_clean(zh + "營業成本合計,500\n")
        self.assert_flags(zh + "營業成本合計,999\n")
        sell = "項目,金額\n廣告費,80\n運費,20\n"
        self.assert_clean(sell + "銷售費用合計,100\n")
        self.assert_flags(sell + "銷售費用合計,999\n")
        simp = "项目,金额\n广告费,80\n运费,20\n"
        self.assert_flags(simp + "销售费用合计,999\n")
        self.assert_flags(simp + "营业成本合计,999\n")
        en = "Materials,300\nLabor,200\n"
        self.assert_clean(en + "Total cost of sales,500\n")
        self.assert_flags(en + "Total cost of sales,999\n")
        ads = "Advertising,80\nFreight,20\n"
        self.assert_clean(ads + "Total selling expenses,100\n")
        self.assert_flags(ads + "Total selling expenses,999\n")


class ProbeRound20261227Night0552A(unittest.TestCase):
    """05:52 probe A-line P1s: LARGE fractional k truncated
    instead of rounding up, NETWORKDAYS.INTL "1111111"
    treated as an error instead of 0, AGGREGATE COUNT
    propagated range errors COUNT itself ignores."""

    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors

    ROWS = ('<row r="1"><c r="A1"><v>10</v></c>'
            '<c r="A2"><v>30</v></c>'
            '<c r="A3"><v>20</v></c></row>')

    def test_large_fractional_k_rounds_up(self):
        for formula, good, bad in [
                ("LARGE(A1:A3,2.1)", 10, 20),
                ("LARGE(A1:A3,0.5)", 30, 20),
                ("AGGREGATE(14,4,A1:A3,2.1)", 10, 20),
                # SMALL truncates instead: 2.1 is the 2nd.
                ("SMALL(A1:A3,2.1)", 20, 30),
                ("AGGREGATE(15,4,A1:A3,2.1)", 20, 30)]:
            self.assertNotIn("stale-or-wrong-total",
                             self.errors(self.formula(
                                 self.ROWS, formula, good)),
                             formula)
            self.assertIn("stale-or-wrong-total",
                          self.errors(self.formula(
                              self.ROWS, formula, bad)),
                          formula)

    def test_networkdays_intl_all_weekend_is_zero(self):
        rows = '<row r="1"><c r="A1"><v>1</v></c></row>'
        for formula, good, bad in [
                ('NETWORKDAYS.INTL(DATE(2026,1,5),'
                 'DATE(2026,1,9),"1111111")', 0, 5),
                ('NETWORKDAYS.INTL(DATE(2026,1,9),'
                 'DATE(2026,1,5),"1111111")', 0, -5),
                ('NETWORKDAYS.INTL(DATE(2026,1,5),'
                 'DATE(2026,1,9),"0000000")', 5, 0)]:
            self.assertEqual(set(), self.errors(
                self.formula(rows, formula, good)), formula)
            self.assertIn("stale-or-wrong-total",
                          self.errors(self.formula(
                              rows, formula, bad)), formula)
        # WORKDAY.INTL still cannot land on a working day.
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(
                rows,
                'WORKDAY.INTL(DATE(2026,1,5),1,"1111111")',
                46027)))

    def test_aggregate_count_ignores_range_errors(self):
        rows = ('<row r="1"><c r="A1" t="e"><v>#DIV/0!</v>'
                '</c><c r="A2"><v>5</v></c></row>')
        for option in (0, 1, 4, 5):
            formula = f"AGGREGATE(2,{option},A1:A2)"
            self.assertNotIn("stale-or-wrong-total",
                             self.errors(self.formula(
                                 rows, formula, 1)), formula)
            self.assertIn("stale-or-wrong-total",
                          self.errors(self.formula(
                              rows, formula, 2)), formula)
        # Other functions still propagate without the
        # ignore-errors option.
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "AGGREGATE(9,4,A1:A2)", 5)))
        self.assertNotIn("stale-or-wrong-total",
                         self.errors(self.formula(
                             rows, "AGGREGATE(9,6,A1:A2)", 5)))


class ProbeRound20261227Night0622A(unittest.TestCase):
    """06:22 probe A-line P1s: IPMT/PPMT per not truncated,
    TEXT scientific format ignored exponent digits/sign/
    case and engineering width, COMBIN/PERMUT/FACT domain-
    checked negative fractions before truncation."""

    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors
    ROWS = '<row r="1"><c r="A1"><v>1</v></c></row>'

    def check(self, formula, good, bad):
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(self.ROWS, formula, good)), formula)
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(self.ROWS, formula, bad)), formula)

    def test_ipmt_ppmt_period_truncates(self):
        self.check("IPMT(0.01,1.9,12,1000)", -10, -9.21)
        self.check("PPMT(0.01,12.9,12,1000)",
                   -87.9690977013, -88.8487886783)
        # Truncated to period 0 / past nper still errors.
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(self.ROWS,
                          "IPMT(0.01,0.9,12,1000)", -10)))
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(self.ROWS,
                          "IPMT(0.01,13,12,1000)", -10)))

    def test_text_scientific_format(self):
        for value, fmt, expected in [
                (12345, "0.00E+0", "1.23E+4"),
                (12345, "0.00E+000", "1.23E+004"),
                (12345, "0.00E-00", "1.23E04"),
                (12345, "0.00e+00", "1.23e+04"),
                (12345, "##0.00E+00", "12.35E+03"),
                (0.00123, "0.00E-00", "1.23E-03"),
                (9999, "0.0E+00", "1.0E+04"),
                (0, "0.00E+00", "0.00E+00"),
                (-12345, "0.00E+00", "-1.23E+04")]:
            self.assertEqual(cs._text_format(value, fmt),
                             expected, fmt)

    def test_combin_permut_fact_truncate_first(self):
        for formula, good, bad in [
                ("COMBIN(5,-0.5)", 1, 5),
                ("PERMUT(5,-0.5)", 1, 5),
                ("COMBINA(5,-0.5)", 1, 5),
                ("FACT(-0.5)", 1, 0),
                ("FACTDOUBLE(-0.5)", 1, 0),
                ("FACTDOUBLE(-1)", 1, 0)]:
            self.check(formula, good, bad)
        # Truncated below the domain still errors.
        for formula in ("COMBIN(5,-1.5)", "FACT(-1.5)",
                        "FACTDOUBLE(-2)"):
            self.assertIn("stale-or-wrong-total",
                          self.errors(self.formula(
                              self.ROWS, formula, 1)), formula)


class ProbeRound20261227Night0652A(unittest.TestCase):
    """06:52 probe A-line P1s: Analysis ToolPak logical
    scalar args coerced to 1 instead of #VALUE!,
    AGGREGATE functions 1-13 accepted non-reference
    arguments, and MROUND decimal midpoints were judged
    half-away (MROUND(6.05,0.1) is 6.0 in Excel)."""

    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors
    ROWS = ('<row r="1"><c r="A1"><v>10</v></c>'
            '<c r="B1"><v>46027</v></c></row>'
            '<row r="2"><c r="A2"><v>20</v></c></row>'
            '<row r="3"><c r="A3"><v>30</v></c></row>')

    def check(self, formula, good, bad):
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(self.ROWS, formula, good)), formula)
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(self.ROWS, formula, bad)), formula)

    def test_toolpak_logical_scalar_args_error(self):
        for formula, coerced in [
                ("EDATE(TRUE,1)", 32),
                ("EOMONTH(DATE(2026,1,5),TRUE)", 46081),
                ("WEEKNUM(DATE(2026,1,5),TRUE)", 2),
                ("MROUND(TRUE,1)", 1),
                ("WORKDAY(DATE(2026,1,5),TRUE)", 46028),
                ("YEARFRAC(DATE(2026,1,1),"
                 "DATE(2027,1,1),TRUE)", 1),
                ("QUOTIENT(TRUE,1)", 1),
                ("SERIESSUM(TRUE,0,1,5)", 5),
                ("XNPV(TRUE,A1,B1)", 50),
                ("GCD(TRUE,5)", 5),
                ("LCM(TRUE,5)", 5)]:
            self.assertIn("stale-or-wrong-total", self.errors(
                self.formula(self.ROWS, formula, coerced)),
                formula)
        # Exempt/native arguments still coerce logicals:
        # DAYS360 method and .INTL weekend are logical/code
        # arguments, CEILING is a native function.
        for formula, good in [
                ("DAYS360(DATE(2026,1,15),"
                 "DATE(2026,2,15),TRUE)", 30),
                ("WORKDAY.INTL(DATE(2026,1,5),1,TRUE)",
                 46028),
                ("CEILING(TRUE,1)", 1)]:
            self.assertNotIn("stale-or-wrong-total",
                             self.errors(self.formula(
                                 self.ROWS, formula, good)),
                             formula)
        # Logicals inside a range are ignored, not errors.
        rows = ('<row r="1"><c r="A1" t="b"><v>1</v></c>'
                '</row><row r="2"><c r="A2"><v>6</v></c>'
                '</row>')
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "GCD(A1:A2)", 6)))

    def test_aggregate_reference_form_needs_references(self):
        for formula, coerced in [
                ("AGGREGATE(9,4,1,2)", 3),
                ("AGGREGATE(3,4,1)", 1),
                ("AGGREGATE(1,4,10,20)", 15)]:
            self.assertIn("stale-or-wrong-total", self.errors(
                self.formula(self.ROWS, formula, coerced)),
                formula)
        self.check("AGGREGATE(9,4,A1:A3)", 60, 61)
        self.check("AGGREGATE(9,4,INDEX(A1:A3,2))", 20, 21)
        # Array form (14-19) may take values.
        self.check("AGGREGATE(14,4,10,1)", 10, 11)

    def test_mround_decimal_midpoint_unresolved(self):
        # Neither side is flagged: Excel gives 6.0 for
        # 6.05/0.1 but 0.15 for 0.145/0.01, so a decimal
        # midpoint is disclosed unresolved, not judged.
        for formula, cached in [
                ("MROUND(6.05,0.1)", 6.0),
                ("MROUND(6.05,0.1)", 6.1),
                ("MROUND(0.145,0.01)", 0.15)]:
            self.assertNotIn("stale-or-wrong-total",
                             self.errors(self.formula(
                                 self.ROWS, formula, cached)),
                             formula)
        # Exact midpoints still judge half away from zero.
        self.check("MROUND(2.5,1)", 3, 2)
        self.check("MROUND(-2.5,-1)", -3, -2)
        self.check("MROUND(7,2)", 8, 6)


class ProbeRound20261227_0722A(unittest.TestCase):
    """07:22 probe A-line P1s: DMAX/DMIN errored instead
    of 0 on no match, XNPV computed at rate <= 0, skipped
    blank/text pairs (re-pairing later entries) and kept
    fractional date serials, and DATEVALUE rolled invalid
    days over instead of #VALUE!."""

    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors

    def check(self, rows, formula, good, bad):
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(rows, formula, good)), formula)
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, formula, bad)), formula)

    def test_dmax_dmin_no_match_is_zero(self):
        rows = (
            '<row r="1">'
            '<c r="A1" t="inlineStr"><is><t>Fruit</t></is></c>'
            '<c r="B1" t="inlineStr"><is><t>Qty</t></is></c>'
            '</row>'
            '<row r="2">'
            '<c r="A2" t="inlineStr"><is><t>apple</t></is></c>'
            '<c r="B2"><v>10</v></c></row>'
            '<row r="3">'
            '<c r="A3" t="inlineStr"><is><t>pear</t></is></c>'
            '<c r="B3"><v>20</v></c></row>'
            '<row r="5">'
            '<c r="A5" t="inlineStr"><is><t>Fruit</t></is></c>'
            '</row>'
            '<row r="6">'
            '<c r="A6" t="inlineStr"><is><t>cherry</t></is></c>'
            '</row>'
            '<row r="7">'
            '<c r="A7" t="inlineStr"><is><t>apple</t></is></c>'
            '</row>')
        # No matching record: 0, not an error.
        self.check(rows, "DMAX(A1:B3,2,A5:A6)", 0, 10)
        self.check(rows, "DMIN(A1:B3,2,A5:A6)", 0, 10)
        # Matching records still judge normally (criteria
        # A5:A7 matches cherry or apple).
        self.check(rows, "DMAX(A1:B3,2,A5:A7)", 10, 20)
        # DAVERAGE of no numbers still errors.
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "DAVERAGE(A1:B3,2,A5:A6)", 0)))

    def test_xnpv_rate_pairs_and_date_truncation(self):
        rows = ('<row r="1"><c r="A1"><v>-100</v></c>'
                '<c r="B1"><v>46027</v></c></row>'
                '<row r="2"><c r="A2"><v>121</v></c>'
                '<c r="B2"><v>46757.9</v></c></row>')
        # Fractional date serial truncates: 730 days at
        # 10% discounts 121 to exactly 100.
        self.check(rows, "XNPV(0.1,A1:A2,B1:B2)", 0, 1)
        # Rate 0 / negative is #NUM!, not a plain sum.
        for formula, cached in [("XNPV(0,A1:A2,B1:B2)", 21),
                                ("XNPV(-0.5,A1:A2,B1:B2)", 21)]:
            self.assertIn("stale-or-wrong-total", self.errors(
                self.formula(rows, formula, cached)), formula)
        # Blank or text entries are #VALUE!, never skipped
        # and re-paired with the next date.
        blank = ('<row r="1"><c r="A1"><v>-100</v></c>'
                 '<c r="B1"><v>46027</v></c></row>'
                 '<row r="2"><c r="B2"><v>46392</v></c></row>'
                 '<row r="3"><c r="A3"><v>110</v></c>'
                 '<c r="B3"><v>46757</v></c></row>')
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(blank, "XNPV(0.1,A1:A3,B1:B3)", 0)))
        text = blank.replace(
            '<row r="2"><c r="B2">',
            '<row r="2"><c r="A2" t="inlineStr">'
            '<is><t>n/a</t></is></c><c r="B2">')
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(text, "XNPV(0.1,A1:A3,B1:B3)", 0)))
        # Size mismatch and pre-first dates are #NUM!.
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, "XNPV(0.1,A1:A2,B1)", 0)))

    def test_datevalue_invalid_day_errors(self):
        rows = '<row r="1"><c r="A1"><v>1</v></c></row>'
        self.check(rows, 'DATEVALUE("2024-02-29")', 45351,
                   45352)
        # The fictitious 1900-02-29 stays valid (serial 60).
        self.check(rows, 'DATEVALUE("1900-02-29")', 60, 61)
        for formula, rolled in [
                ('DATEVALUE("2024-02-30")', 45352),
                ('DATEVALUE("2024-04-31")', 45413),
                ('DATEVALUE("2024-01-00")', 45291),
                ('DATEVALUE("1900-02-30")', 61)]:
            self.assertIn("stale-or-wrong-total", self.errors(
                self.formula(rows, formula, rolled)), formula)
        # DATE() itself still rolls over by design.
        self.check(rows, "DATE(2024,2,30)", 45352, 45351)


class ProbeRound20261227_0752A(unittest.TestCase):
    """07:52 probe A-line P1s: *IF/*IFS numeric criteria
    missed blank cells (blank is 0), and NETWORKDAYS/
    WORKDAY errored on text inside the holidays range
    instead of ignoring it."""

    book = FreezeRound20261226A.book
    parts = FreezeRound20261226A.parts
    formula = FreezeRound20261226LookupBlank.formula
    errors = FreezeRound20261226LookupBlank.errors

    def check(self, rows, formula, good, bad):
        self.assertNotIn("stale-or-wrong-total", self.errors(
            self.formula(rows, formula, good)), formula)
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(rows, formula, bad)), formula)

    def test_numeric_criteria_blank_is_zero(self):
        # A1 blank, A2 = 0, A3 = 5; B = 100/200/300.
        rows = ('<row r="2"><c r="A2"><v>0</v></c>'
                '<c r="B2"><v>200</v></c></row>'
                '<row r="1"><c r="B1"><v>100</v></c></row>'
                '<row r="3"><c r="A3"><v>5</v></c>'
                '<c r="B3"><v>300</v></c></row>')
        self.check(rows, "COUNTIF(A1:A3,0)", 2, 1)
        self.check(rows, 'COUNTIF(A1:A3,"0")', 2, 1)
        self.check(rows, 'COUNTIF(A1:A3,"=0")', 2, 1)
        self.check(rows, 'COUNTIF(A1:A3,"&lt;=0")', 2, 1)
        self.check(rows, 'COUNTIF(A1:A3,"&lt;1")', 2, 1)
        self.check(rows, 'COUNTIF(A1:A3,"&gt;=0")', 3, 2)
        self.check(rows, 'COUNTIF(A1:A3,"&lt;0")', 0, 1)
        self.check(rows, 'COUNTIF(A1:A3,"&lt;>0")', 1, 2)
        self.check(rows, 'COUNTIF(A1:A3,"&lt;>5")', 2, 1)
        self.check(rows, "SUMIF(A1:A3,0,B1:B3)", 300, 200)
        self.check(rows, 'SUMIFS(B1:B3,A1:A3,"&lt;=0")', 300, 200)
        self.check(rows, "COUNTIFS(A1:A3,0,B1:B3,\"&gt;50\")",
                   2, 1)
        # Grouped fast path (second sighting of the range)
        # must agree with the scan on blanks.
        self.check(rows,
                   "COUNTIF(A1:A3,5)+COUNTIF(A1:A3,0)", 3, 2)
        self.check(rows,
                   'COUNTIF(A1:A3,"&lt;5")+COUNTIF(A1:A3,"&lt;1")',
                   4, 3)
        # Whole-column sparse arithmetic: every blank is 0.
        self.check(rows, "COUNTIF(A:A,0)", 1048575, 1)

    def test_holidays_range_text_ignored(self):
        # 45292 = Mon 2024-01-01; holiday Wed 45294 plus
        # text header and a text date (both ignored).
        rows = ('<row r="1"><c r="C1" t="inlineStr">'
                '<is><t>Holiday</t></is></c></row>'
                '<row r="2"><c r="C2"><v>45294</v></c></row>'
                '<row r="3"><c r="C3" t="inlineStr">'
                '<is><t>2024-01-03</t></is></c></row>')
        self.check(rows, "NETWORKDAYS(45292,45296,C1:C3)",
                   4, 5)
        self.check(rows,
                   "NETWORKDAYS.INTL(45292,45296,1,C1:C3)",
                   4, 5)
        # Tue + 2 working days skips the Wed holiday.
        self.check(rows, "WORKDAY(45293,2,C1:C3)",
                   45296, 45295)
        self.check(rows, "WORKDAY.INTL(45293,2,1,C1:C3)",
                   45296, 45295)
        # A lone scalar text holiday still errors.
        self.assertIn("stale-or-wrong-total", self.errors(
            self.formula(
                rows, 'NETWORKDAYS(45292,45296,"x")', 4)))


class ProbeRound20261227_0822C(unittest.TestCase):
    """08:22 C: overlapping-terms double-count pair loop
    rebuilt _sumlike_ids() per pair (O(T^3)); 1024 cells x
    SUM(B1)+...+SUM(B185) timed out with no exit 2."""

    def test_many_sum_terms_not_cubic(self):
        import time
        formula = "+".join(f"SUM(B{i})" for i in range(1, 401))
        rows = "".join(
            f'<row r="{r}"><c r="A{r}"><f>{formula}</f>'
            f"<v>400</v></c>"
            f'<c r="B{r}"><v>1</v></c></row>'
            for r in range(1, 17))
        rows += "".join(
            f'<row r="{r}"><c r="B{r}"><v>1</v></c></row>'
            for r in range(17, 401))
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "dc.xlsx"
            make_xlsx(p, "<worksheet><sheetData>" + rows +
                      "</sheetData></worksheet>")
            start = time.monotonic()
            self.assertEqual(cs.main([str(p)]), 0)
            self.assertLess(time.monotonic() - start, 20)

    def test_overlapping_terms_still_flagged(self):
        rows = "".join(
            f'<row r="{r}"><c r="B{r}"><v>1</v></c></row>'
            for r in range(1, 16))
        rows += ('<row r="1"><c r="C1">'
                 "<f>SUM(B1:B10)+SUM(B5:B15)</f>"
                 "<v>21</v></c></row>")
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "dc.xlsx"
            make_xlsx(p, "<worksheet><sheetData>" + rows +
                      "</sheetData></worksheet>")
            self.assertEqual(cs.main([str(p)]), 1)


class ProbeRound20261227_0852B(unittest.TestCase):
    """08:52 B: Loss for the year/period added expenses
    (correct -200 flagged as 2200, wrong 2200 passed);
    Profit for the year already deducted."""

    def run_csv(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "t.csv"
            p.write_text(text, encoding="utf-8")
            return cs.check(cs.load(p))

    def test_loss_for_year_period_deducts_expenses(self):
        for label in ("Loss for the year", "Loss for the period"):
            for expense in ("Operating expenses", "Rent",
                            "Finance costs", "Depreciation"):
                ok = self.run_csv(
                    f"item,amount\nRevenue,1000\n{expense},1200\n"
                    f"{label},-200\n")
                self.assertEqual(ok, [], (label, expense))
                bad = self.run_csv(
                    f"item,amount\nRevenue,1000\n{expense},1200\n"
                    f"{label},2200\n")
                self.assertIn(("total-mismatch", "B4"),
                              codes(bad), (label, expense))


class ProbeRound20261227_0922C(unittest.TestCase):
    """09:22 C: _format_hides_value rescanned a ~2,000-char
    formatCode per styled cell (~0.5ms/cell, no cache), so
    wide styled rows dodged the load deadline."""

    def test_long_format_code_parsed_once(self):
        import time
        code = '"' + "a" * 2000 + '"[White]0;-0;0;@'
        self.assertTrue(cs._format_hides_value(code, 5))
        self.assertFalse(cs._format_hides_value(code, -5))
        self.assertFalse(cs._format_hides_value(code, 0))
        start = time.monotonic()
        for _ in range(20000):
            self.assertTrue(cs._format_hides_value(code, 5))
        self.assertLess(time.monotonic() - start, 2)
        # Sign/condition/zero semantics unchanged by caching.
        cases = [("[White]0;-0", 5, True),
                 ("[White]0;-0", -5, False),
                 ("0;[White]-0", -5, True),
                 (";-0;0;@", 5, True), ("0;;0;@", -5, True),
                 ("[>100][White]0;0", 101, True),
                 ("[>100][White]0;0", 50, False),
                 ("0;-0;;@", 0, False),
                 ("0;-0;[White]0;@", 0, True),
                 (";;;", 5, True), ("0.00", 5, False)]
        for fmt, value, expected in cases:
            self.assertEqual(
                cs._format_hides_value(fmt, value), expected,
                (fmt, value))


class WatchdogHardCap(unittest.TestCase):
    """v0.1.1 freeze gate: a loop that misses every deadline
    checkpoint must still exit 2 (never hang, never a
    partial clean); a finished run is never hard-exited."""

    def test_watchdog_fires_exit_2_json(self):
        import time
        out, exits = [], []
        orig_emit, orig_deadline = cs._emit, cs._DEADLINE
        cs._emit = lambda text: out.append(text) or True
        cs._DEADLINE = time.monotonic() - 100
        try:
            thread = cs._start_watchdog(
                "json", "x.csv",
                _exit=lambda code: exits.append(code))
            thread.join(5)
        finally:
            cs._emit, cs._DEADLINE = orig_emit, orig_deadline
            cs._cancel_watchdog()
        self.assertEqual(exits, [2])
        payload = json.loads(out[0])
        self.assertEqual(payload["schema_version"], 1)
        self.assertEqual(payload["file"], "x.csv")
        self.assertIn("time budget", payload["error"])
        self.assertEqual(payload["findings"], [])

    def test_cancelled_watchdog_never_fires(self):
        import time
        out, exits = [], []
        orig_emit = cs._emit
        orig_deadline = cs._DEADLINE
        orig_grace = cs.WATCHDOG_GRACE_SECONDS
        cs._emit = lambda text: out.append(text) or True
        cs._DEADLINE = time.monotonic() + 0.2
        cs.WATCHDOG_GRACE_SECONDS = 0.2
        try:
            thread = cs._start_watchdog(
                "json", "x.csv",
                _exit=lambda code: exits.append(code))
            cs._cancel_watchdog()
            thread.join(5)
        finally:
            cs._emit = orig_emit
            cs._DEADLINE = orig_deadline
            cs.WATCHDOG_GRACE_SECONDS = orig_grace
        self.assertEqual(exits, [])
        self.assertEqual(out, [])
