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


def make_xlsx(path, sheet_xml, shared=None):
    with zipfile.ZipFile(path, "w") as z:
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
        f = self.run_csv('a\n"1,200"\n')
        self.assertIn(("number-as-text", "A2"), codes(f))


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
            capture_output=True, text=True, encoding="utf-8")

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


if __name__ == "__main__":
    unittest.main()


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
        # openpyxl-style: formula cells carry no cached result, so a
        # correct stored SUM must not be flagged as stale.
        xml = ('<worksheet><sheetData>'
               '<row r="1"><c r="B1"><v>10</v></c></row>'
               '<row r="2"><c r="B2"><f>A2*4</f></c></row>'
               '<row r="3"><c r="B3"><f>SUM(B1:B2)</f><v>30</v></c></row>'
               '</sheetData></worksheet>')
        self.assertNotIn("stale-or-wrong-total",
                         {c for c, _ in codes(self.run_xlsx(xml))})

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
                capture_output=True, text=True, encoding="utf-8")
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
                 *args, str(p)], capture_output=True, text=True, encoding="utf-8")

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
            capture_output=True, text=True, encoding="utf-8", env=env)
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
        # AVERAGE of nothing is #DIV/0! in Excel, not a number to
        # compare against, so it is skipped rather than guessed.
        self.assertNotIn(("stale-or-wrong-total", "D3"), got)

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
