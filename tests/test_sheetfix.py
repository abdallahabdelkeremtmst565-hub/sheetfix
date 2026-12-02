import csv, io, os, re, subprocess, sys, tempfile, unittest, zipfile
from pathlib import Path
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import sheetfix as sf

ROOT = os.path.join(os.path.dirname(__file__), "..")
S = lambda *p: os.path.join(ROOT, *p)


def rd(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def slurp(path):
    with open(path, encoding="utf-8") as f:
        return f.read()


def clean(text, *extra, name="in.csv"):
    d = tempfile.mkdtemp()
    p = os.path.join(d, name)
    Path(p).write_text(text, encoding="utf-8")
    code = sf.main(["clean", "--file", p, "--out", os.path.join(d, "o"), *extra])
    return d, code


def out(d, name):
    return rd(os.path.join(d, "o", name))


class Phone(unittest.TestCase):
    def test_styles_give_one_number(self):
        for s in ["01012345678", "+201012345678", "+20 101 234 5678", "00201012345678", "٠١٠١٢٣٤٥٦٧٨", "0101-234-5678", "(0101) 2345678"]:
            self.assertEqual(sf.fix_phone(s)[0], "+201012345678", s)

    def test_unreadable(self):
        for s in ["123", "abc", "1" * 20, "12345678"]:
            self.assertIsNone(sf.fix_phone(s)[0], s)

    def test_other_country_code(self):
        self.assertEqual(sf.fix_phone("0501234567", "966")[0], "+966501234567")
        self.assertEqual(sf.fix_phone("+966501234567", "20")[0], "+966501234567")

    def test_cc_only_prefix_without_plus(self):
        self.assertEqual(sf.fix_phone("201012345678")[0], "+201012345678")


class Dates(unittest.TestCase):
    def test_styles(self):
        for s in ["2027-01-31", "31/01/2027", "31-1-27", "31 Jan 2027", "٣١/٠١/٢٠٢٧", "31.01.2027", "2027-01-31 10:30", "31 January 2027"]:
            self.assertEqual(sf.fix_date(s)[0], "2027-01-31", s)

    def test_day_first_default(self):
        self.assertEqual(sf.fix_date("03/04/2027")[0], "2027-04-03")
        self.assertEqual(sf.fix_date("03/04/2027", True)[0], "2027-03-04")

    def test_bad(self):
        for s in ["31/02/2027", "soon", "2027-13-01", "1/1"]:
            self.assertIsNone(sf.fix_date(s)[0], s)


class Numbers(unittest.TestCase):
    def test_styles(self):
        cases = {"1,234.50": "1234.5", "1.234,50": "1234.5", "١٢٣٤٫٥٠": "1234.5", "EGP 1 200": "1200", "$1,200": "1200",
                 "1,234": "1234", "12,5": "12.5", "12.5": "12.5", "(300)": "-300", "-45": "-45", "1,234,567": "1234567", "1,234,567.89": "1234567.89", "1.234.567,89": "1234567.89",
                 "1.234.567": "1234567", "٥٠٠ ج.م": "500", "0": "0", "3.00": "3"}
        for s, want in cases.items():
            self.assertEqual(sf.fix_number(s)[0], want, s)

    def test_ambiguous_and_bad_left_alone(self):
        for s in ["1.234", "12,34,56", "abc", "1.2.3,4", "", "1,23,456.7", "12,3456.5", "1.234,567,8"]:
            self.assertIsNone(sf.fix_number(s)[0], s)


class Clean(unittest.TestCase):
    def test_all_rules_and_log(self):
        d, code = clean("name,phone,date,amt\n  omar   ALI ,01012345678,31/01/2027,\"1,200\"\n", "--phone", "phone", "--date", "date",
                        "--number", "amt", "--case", "name:title")
        self.assertEqual(code, 0)
        r = out(d, "cleaned.csv")[0]
        self.assertEqual((r["name"], r["phone"], r["date"], r["amt"]), ("Omar Ali", "+201012345678", "2027-01-31", "1200"))
        rules = {x["rule"] for x in out(d, "changes.csv")}
        self.assertTrue({"case", "phone", "date", "number"} <= rules)

    def test_unreadable_left_as_is_and_logged(self):
        d, code = clean("phone,date\n123,soon\n", "--phone", "phone", "--date", "date")
        r = out(d, "cleaned.csv")[0]
        self.assertEqual((r["phone"], r["date"]), ("123", "soon"))
        self.assertEqual(len([x for x in out(d, "changes.csv") if "left as is" in x["rule"]]), 2)
        self.assertIn("could not be read: 2", slurp(os.path.join(d, "o", "summary.md")))

    def test_invisible_characters_removed(self):
        d, _ = clean("a\nx\u200by\u00a0z\n")
        self.assertEqual(out(d, "cleaned.csv")[0]["a"], "x y z")

    def test_dedupe_moves_not_deletes(self):
        d, _ = clean("name,phone\nOmar Ali,01012345678\nomar  ali,+201012345678\nSara,01099999999\n", "--phone", "phone", "--dedupe", "name,phone")
        self.assertEqual(len(out(d, "cleaned.csv")), 2)
        dup = out(d, "duplicates.csv")
        self.assertEqual((len(dup), dup[0]["duplicate_of_row"], dup[0]["row"]), (1, "2", "3"))

    def test_dedupe_does_not_merge_different_people(self):
        d, _ = clean("name,phone\nOmar Ali,01012345678\nOmar Ali,01012345679\n", "--dedupe", "name,phone")
        self.assertEqual(len(out(d, "cleaned.csv")), 2)

    def test_dedupe_blank_keys_not_merged(self):
        d, _ = clean("name,x\n,1\n,2\n", "--dedupe", "name")
        self.assertEqual(len(out(d, "cleaned.csv")), 2)

    def test_dedupe_phone_only_key(self):
        d, _ = clean("p\n01012345678\n+20 101 234 5678\n", "--phone", "p", "--dedupe", "p")
        self.assertEqual(len(out(d, "cleaned.csv")), 1)

    def test_formula_cells_guarded(self):
        d, _ = clean("a,b\n=HYPERLINK(1),5\n-1+1,x\n")
        r = out(d, "cleaned.csv")
        self.assertEqual((r[0]["a"], r[1]["a"]), ("'=HYPERLINK(1)", "'-1+1"))
        d, _ = clean("a\n=1+1\n", "--raw")
        self.assertEqual(out(d, "cleaned.csv")[0]["a"], "=1+1")

    def test_negative_number_not_guarded(self):
        d, _ = clean("a\n(300)\n", "--number", "a")
        self.assertEqual(out(d, "cleaned.csv")[0]["a"], "-300")

    def test_long_cell_cut_and_logged(self):
        d, _ = clean("a\n" + "x" * 3000 + "\n")
        self.assertEqual(len(out(d, "cleaned.csv")[0]["a"]), 2000)
        self.assertTrue(any("cut" in x["rule"] for x in out(d, "changes.csv")))

    def test_original_untouched(self):
        d, _ = clean("a\n  x  \n")
        self.assertEqual(slurp(os.path.join(d, "in.csv")), "a\n  x  \n")

    def test_no_options_still_cleans(self):
        d, code = clean("a,b\n x ,y\n")
        self.assertEqual((code, out(d, "cleaned.csv")[0]["a"]), (0, "x"))

    def test_log_cap(self):
        keep = sf.MAX_LOG
        sf.MAX_LOG = 5
        try:
            d, _ = clean("a\n" + "x\u200by\n" * 20)
        finally:
            sf.MAX_LOG = keep
        self.assertEqual(len(out(d, "changes.csv")), 5)
        self.assertIn("first 5 changes only", slurp(os.path.join(d, "o", "summary.md")))
        self.assertIn("| whitespace | 20 |", slurp(os.path.join(d, "o", "summary.md")))

    def test_errors(self):
        for extra in (["--phone", "nope"], ["--case", "a:weird"], ["--case", "a"], ["--dedupe", "nope"], ["--country-code", "abc"]):
            _, code = clean("a\n1\n", *extra)
            self.assertEqual(code, 2, extra)
        self.assertEqual(sf.main(["clean", "--file", "/nonexistent.csv", "--out", tempfile.mkdtemp()]), 2)

    def test_mdy_flag(self):
        d, _ = clean("d\n03/04/2027\n", "--date", "d", "--mdy")
        self.assertEqual(out(d, "cleaned.csv")[0]["d"], "2027-03-04")

    def test_arabic_text_not_changed_by_case(self):
        d, _ = clean("n\nمحمد علي\n", "--case", "n:title")
        self.assertEqual(out(d, "cleaned.csv")[0]["n"], "محمد علي")

    def test_xlsx_input(self):
        d = tempfile.mkdtemp()
        rows = [["name", "phone"], ["omar", "01012345678"]]
        strings, cells = [], []
        for ri, row in enumerate(rows, 1):
            cs = ""
            for ci, v in enumerate(row):
                if v not in strings:
                    strings.append(v)
                cs += f'<c r="{chr(65+ci)}{ri}" t="s"><v>{strings.index(v)}</v></c>'
            cells.append(f'<row r="{ri}">{cs}</row>')
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        with zipfile.ZipFile(d + "/a.xlsx", "w") as z:
            z.writestr("xl/sharedStrings.xml", f"<sst {ns}>" + "".join(f"<si><t>{s}</t></si>" for s in strings) + "</sst>")
            z.writestr("xl/worksheets/sheet1.xml", f"<worksheet {ns}><sheetData>" + "".join(cells) + "</sheetData></worksheet>")
        self.assertEqual(sf.main(["clean", "--file", d + "/a.xlsx", "--out", d + "/o", "--phone", "phone", "--case", "name:title"]), 0)
        r = rd(d + "/o/cleaned.csv")[0]
        self.assertEqual((r["name"], r["phone"]), ("Omar", "+201012345678"))


class PallyRound3(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()

    def two_sheet_xlsx(self, name, first_data, second_data):
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        rel = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        rid = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        def sheet(cell):
            return (f"<worksheet {ns}><sheetData>"
                    f'<row r="1"><c r="A1" t="inlineStr"><is><t>name</t></is></c></row>'
                    f'<row r="2"><c r="A2" t="inlineStr"><is><t>{cell}</t></is></c></row></sheetData></worksheet>')
        p = self.d + "/" + name
        with zipfile.ZipFile(p, "w") as z:
            # tab order puts sheet2 first; filename order would wrongly pick sheet1
            z.writestr("xl/workbook.xml", f'<workbook {ns} {rid}><sheets>'
                       '<sheet name="First" sheetId="1" r:id="rId1"/><sheet name="Second" sheetId="2" r:id="rId2"/>'
                       "</sheets></workbook>")
            z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships {rel}>'
                       '<Relationship Id="rId1" Target="worksheets/sheet2.xml"/>'
                       '<Relationship Id="rId2" Target="worksheets/sheet1.xml"/></Relationships>')
            z.writestr("xl/worksheets/sheet1.xml", sheet(second_data))
            z.writestr("xl/worksheets/sheet2.xml", sheet(first_data))
        return p

    def test_first_sheet_is_tab_order_not_filename_order(self):
        p = self.two_sheet_xlsx("t.xlsx", "TAB-ONE", "TAB-TWO")
        out = self.d + "/o"
        self.assertEqual(sf.main(["clean", "--file", p, "--out", out]), 0)
        self.assertEqual(rd(out + "/cleaned.csv")[0]["name"], "TAB-ONE")

    def test_formula_like_header_guarded(self):
        p = self.d + "/f.csv"
        with open(p, "w", encoding="utf-8") as f:
            f.write('=HYPERLINK("http://x"),b\n1,2\n')
        out = self.d + "/o"
        self.assertEqual(sf.main(["clean", "--file", p, "--out", out]), 0)
        with open(out + "/cleaned.csv", encoding="utf-8-sig") as f:
            first = next(csv.reader(f))
        self.assertTrue(first[0].startswith("'=HYPERLINK"), first)

    def test_wide_row_refused(self):
        p = self.d + "/w.csv"
        with open(p, "w", encoding="utf-8") as f:
            f.write("a,b\n1,2,3\n")
        with self.assertRaises(sf.UserError) as cm:
            sf.read_table(p)
        self.assertIn("silently lost", str(cm.exception))

    def test_output_never_overwrites_input(self):
        p = self.d + "/cleaned.csv"
        with open(p, "w", encoding="utf-8") as f:
            f.write("a\n1\n")
        self.assertEqual(sf.main(["clean", "--file", p, "--out", self.d]), 2)
        with open(p, encoding="utf-8") as f:
            self.assertEqual(f.read(), "a\n1\n")

    def test_output_symlink_refused(self):
        p = self.d + "/in.csv"
        with open(p, "w", encoding="utf-8") as f:
            f.write("a\n1\n")
        os.symlink(p, self.d + "/cleaned.csv")
        self.assertEqual(sf.main(["clean", "--file", p, "--out", self.d]), 2)
        with open(p, encoding="utf-8") as f:
            self.assertEqual(f.read(), "a\n1\n")

    def test_output_hardlink_refused(self):
        p = self.d + "/in.csv"
        with open(p, "w", encoding="utf-8") as f:
            f.write("a\n1\n")
        os.link(p, self.d + "/cleaned.csv")
        self.assertEqual(sf.main(["clean", "--file", p, "--out", self.d]), 2)
        with open(p, encoding="utf-8") as f:
            self.assertEqual(f.read(), "a\n1\n")

    def test_output_dangling_symlink_refused(self):
        p = self.d + "/in.csv"
        with open(p, "w", encoding="utf-8") as f:
            f.write("a\n1\n")
        os.symlink(self.d + "/gone.csv", self.d + "/cleaned.csv")  # target does not exist
        self.assertEqual(sf.main(["clean", "--file", p, "--out", self.d]), 2)
        with open(p, encoding="utf-8") as f:
            self.assertEqual(f.read(), "a\n1\n")

    def test_international_phones_not_merged(self):
        p = self.d + "/i.csv"
        with open(p, "w", encoding="utf-8") as f:
            f.write("name,phone\nsaudi,+966512345678\neg,+201512345678\n")
        out = self.d + "/o"
        self.assertEqual(sf.main(["clean", "--file", p, "--out", out, "--phone", "phone", "--dedupe", "phone"]), 0)
        rows = rd(out + "/cleaned.csv")
        self.assertEqual(len(rows), 2)


class Caps(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()
        self.keep = (sf.MAX_ROWS, sf.MAX_CELLS, sf.MAX_PART_MB, sf.MAX_FILE_MB)

    def tearDown(self):
        sf.MAX_ROWS, sf.MAX_CELLS, sf.MAX_PART_MB, sf.MAX_FILE_MB = self.keep

    def err(self, path):
        with self.assertRaises(sf.UserError) as cm:
            sf.read_table(path)
        return str(cm.exception)

    def raw_xlsx(self, name, sheet, sst=None):
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        p = self.d + "/" + name
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            if sst is not None:
                z.writestr("xl/sharedStrings.xml", sst)
            z.writestr("xl/worksheets/sheet1.xml", sheet.replace("NS", ns))
        return p

    def test_zip_bomb_part_refused(self):
        row = '<row r="1"><c r="A1" t="inlineStr"><is><t>' + "a" * 1000 + "</t></is></c></row>"
        p = self.raw_xlsx("bomb.xlsx", "<worksheet NS><sheetData>" + row * 3000 + "</sheetData></worksheet>")
        self.assertLess(os.path.getsize(p), 100000)
        sf.MAX_PART_MB = 1
        self.assertIn("after unzipping", self.err(p))

    def test_actual_bytes_counted_not_header(self):
        row = '<row r="1"><c r="A1" t="inlineStr"><is><t>' + "a" * 1000 + "</t></is></c></row>"
        p = self.raw_xlsx("b2.xlsx", "<worksheet NS><sheetData>" + row * 3000 + "</sheetData></worksheet>")
        sf.MAX_PART_MB = 0.002
        self.assertTrue(self.err(p))

    def test_row_cap(self):
        Path(self.d + "/r.csv").write_text("a,b\n" + "1,2\n" * 50, encoding="utf-8")
        sf.MAX_ROWS = 10
        self.assertIn("more than 10 rows", self.err(self.d + "/r.csv"))

    def test_cell_cap(self):
        Path(self.d + "/c.csv").write_text("a,b,c\n" + "1,2,3\n" * 50, encoding="utf-8")
        sf.MAX_CELLS = 30
        self.assertIn("cells", self.err(self.d + "/c.csv"))

    def test_file_size_cap(self):
        Path(self.d + "/f.csv").write_text("a\n" + "x\n" * 2000, encoding="utf-8")
        sf.MAX_FILE_MB = 0.001
        self.assertIn("larger than", self.err(self.d + "/f.csv"))

    def test_huge_csv_field(self):
        Path(self.d + "/h.csv").write_text("a,b\n" + "x" * 200000 + ",1\n", encoding="utf-8")
        self.assertIn("CSV problem", self.err(self.d + "/h.csv"))

    def test_too_many_columns_ref(self):
        p = self.raw_xlsx("w.xlsx", '<worksheet NS><sheetData><row r="1"><c r="ZZZ1" t="inlineStr"><is><t>x</t></is></c></row></sheetData></worksheet>')
        self.assertIn("columns", self.err(p))

    def test_cell_without_ref_ok(self):
        p = self.raw_xlsx("n.xlsx", '<worksheet NS><sheetData><row><c t="inlineStr"><is><t>a</t></is></c><c t="inlineStr"><is><t>b</t></is></c></row><row><c><v>1</v></c><c><v>2</v></c></row></sheetData></worksheet>')
        h, rows = sf.read_table(p)
        self.assertEqual((h, rows[0]["b"]), (["a", "b"], "2"))

    def test_sst_index_out_of_range_and_non_numeric(self):
        sst = '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>a</t></si></sst>'
        for bad in ("5", "x", "-1"):
            p = self.raw_xlsx("s.xlsx", f'<worksheet NS><sheetData><row r="1"><c r="A1" t="s"><v>{bad}</v></c></row></sheetData></worksheet>', sst)
            self.assertIn("damaged", self.err(p), bad)

    def test_broken_xml_and_not_zip(self):
        p = self.raw_xlsx("x.xlsx", "<worksheet><sheetData><row>")
        self.assertIn("damaged", self.err(p))
        Path(self.d + "/z.xlsx").write_bytes(b"not a zip")
        self.assertIn("not a valid", self.err(self.d + "/z.xlsx"))

    def test_doctype_refused(self):
        p = self.raw_xlsx("d.xlsx", '<!DOCTYPE x [<!ENTITY a "aaaa">]><worksheet NS><sheetData/></worksheet>')
        self.assertIn("DOCTYPE", self.err(p))

    def test_utf16_csv_with_bom(self):
        Path(self.d + "/u.csv").write_bytes("a,b\nمرحبا,2\n".encode("utf-16"))
        h, rows = sf.read_table(self.d + "/u.csv")
        self.assertEqual(rows[0]["a"], "مرحبا")

    def test_nul_bytes_refused(self):
        Path(self.d + "/n.csv").write_bytes(b"a,b\n1\x00,2\n")
        self.assertIn("binary", self.err(self.d + "/n.csv"))

    def test_cp1256_late_bad_byte_no_duplicate_rows(self):
        body = "a,b\n" + "1,2\n" * 20000 + "مرحبا,3\n"
        Path(self.d + "/l.csv").write_bytes(body.encode("cp1256"))
        h, rows = sf.read_table(self.d + "/l.csv")
        self.assertEqual(len(rows), 20001)
        self.assertEqual(rows[-1]["a"], "مرحبا")

    def test_header_reader_shares_logic(self):
        Path(self.d + "/t.csv").write_bytes("اسم;سعر\n".encode("cp1256"))
        self.assertEqual(sf.read_header(self.d + "/t.csv"), ["اسم", "سعر"])
        Path(self.d + "/e.csv").write_text("", encoding="utf-8")
        with self.assertRaises(sf.UserError):
            sf.read_header(self.d + "/e.csv")


class CyberRound1(unittest.TestCase):
    def test_huge_digit_string_left_alone_not_crash(self):
        d, code = clean("a,b\n" + "9" * 5000 + ",1\n", "--number", "a")
        self.assertEqual(code, 0)
        self.assertEqual(out(d, "cleaned.csv")[0]["a"], "9" * 2000)  # cut by the 2000 cap, not converted
        self.assertTrue(any("left as is" in x["rule"] for x in out(d, "changes.csv")))
        self.assertIsNone(sf.fix_number("9" * 150)[0])
        self.assertEqual(sf.fix_number("9" * 90)[0], "9" * 90)

    def test_duplicate_header_refused(self):
        d, code = clean("a,a\n1,2\n")
        self.assertEqual(code, 2)
        self.assertFalse(os.path.exists(os.path.join(d, "o", "cleaned.csv")))

    def test_column_named_row_keeps_user_data(self):
        d, code = clean("_row,row,duplicate_of_row\nx,y,z\nx,y,z\n", "--dedupe", "_row,row")
        self.assertEqual(code, 0)
        self.assertEqual(out(d, "cleaned.csv")[0], {"_row": "x", "row": "y", "duplicate_of_row": "z"})
        with open(os.path.join(d, "o", "duplicates.csv"), encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
        self.assertEqual(rows, [["row", "duplicate_of_row", "_row", "row", "duplicate_of_row"], ["3", "2", "x", "y", "z"]])

    def test_all_zero_phone_left_alone(self):
        for s in ["0000000000", "+0000000000", "00000000000"]:
            self.assertIsNone(sf.fix_phone(s)[0], s)
        d, _ = clean("p\n0000000000\n", "--phone", "p")
        self.assertEqual(out(d, "cleaned.csv")[0]["p"], "0000000000")

    def test_row_numbers_with_blank_rows(self):
        d, _ = clean("a\n x\n\n\n y\n", "--case", "a:upper")
        rows = [(x["row"], x["after"]) for x in out(d, "changes.csv") if x["rule"] == "case"]
        self.assertEqual(rows, [("2", "X"), ("3", "Y")])  # rows with data are counted, empties skipped
        self.assertIn("rows that have data", slurp(os.path.join(d, "o", "summary.md")))


class WorkedExample(unittest.TestCase):
    def test_committed_output_matches_fresh_run(self):
        d = tempfile.mkdtemp()
        self.assertEqual(sf.main(["clean", "--file", S("sample/customers_messy.csv"), "--out", d, "--phone", "phone", "--date", "signup_date",
                                  "--number", "balance", "--case", "customer:title", "--dedupe", "customer,phone"]), 0)
        for n in ("cleaned.csv", "changes.csv", "duplicates.csv", "summary.md"):
            self.assertEqual(slurp(os.path.join(d, n)), slurp(S("examples/output", n)), n)

    def test_before_after_numbers(self):
        r = subprocess.run([sys.executable, S("examples/before_after.py")], capture_output=True, text=True).stdout
        self.assertIn("BEFORE: 120 distinct customers (truth 80), 24/120 ISO dates", r)
        self.assertIn("AFTER:  80 distinct customers (truth 80), 80/80 ISO dates, 80/80 balances readable, total balance 24,850", r)

    def test_sample_generator_is_deterministic(self):
        before = slurp(S("sample/customers_messy.csv"))
        subprocess.run([sys.executable, S("examples/make_sample.py")], capture_output=True)
        self.assertEqual(slurp(S("sample/customers_messy.csv")), before)


class CiPinned(unittest.TestCase):
    def test_workflow_actions_pinned_to_sha(self):
        uses = re.findall(r"uses:\s*(\S+)", slurp(S(".github/workflows/ci.yml")))
        self.assertTrue(uses)
        for u in uses:
            self.assertRegex(u, r"@[0-9a-f]{40}$")


class ReaderEdges(unittest.TestCase):
    def read(self, text):
        d = tempfile.mkdtemp()
        p = os.path.join(d, "x.csv")
        Path(p).write_text(text, encoding="utf-8")
        return p

    def test_duplicate_column_names_refused(self):
        with self.assertRaises(sf.UserError) as cm:
            sf.read_table(self.read("a,a\n1,2\n"))
        self.assertIn("appears more than once", str(cm.exception))

    def test_one_blank_column_name_ok_two_refused(self):
        h, rows = sf.read_table(self.read("a,\n1,2\n"))
        self.assertEqual(rows[0][""], "2")
        with self.assertRaises(sf.UserError) as cm:
            sf.read_table(self.read(",,x\n1,2,3\n"))
        self.assertIn("no name", str(cm.exception))

    def test_column_named_like_internal_keys_keeps_user_data(self):
        h, rows = sf.read_table(self.read("_row,_name,_norm,_id\nx,y,z,w\n"))
        self.assertEqual([rows[0][k] for k in h], ["x", "y", "z", "w"])
        self.assertEqual(rows[0]["\x00row"], 2)


class MetaBomb(unittest.TestCase):
    def _xlsx(self, workbook_xml):
        d = tempfile.mkdtemp()
        p = d + "/b.xlsx"
        ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/workbook.xml", workbook_xml)
            z.writestr("xl/worksheets/sheet1.xml", f"<worksheet {ns}><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>a</t></is></c></row></sheetData></worksheet>")
        return p

    def test_workbook_xml_bomb_refused_not_read(self):
        # cyber: a tiny xlsx whose workbook.xml inflates to hundreds of MB used to be read whole
        p = self._xlsx("<workbook>" + "<!-- -->" * 700000 + "</workbook>")
        self.assertLess(os.path.getsize(p), 100000)
        with self.assertRaises(sf.UserError) as cm:
            sf.read_table(p)
        self.assertIn("larger than", str(cm.exception))

    def test_workbook_xml_doctype_refused(self):
        p = self._xlsx('<!DOCTYPE x [<!ENTITY a "b">]><workbook/>')
        with self.assertRaises(sf.UserError):
            sf.read_table(p)

    def test_unresolved_first_tab_is_an_error_not_a_guess(self):
        p = self._xlsx("<workbook/>")  # a workbook.xml with no tab list: refuse, do not guess
        with self.assertRaises(sf.UserError):
            sf.read_table(p)
        # several sheets and no usable tab list: refuse
        d = tempfile.mkdtemp()
        q = d + "/two.xlsx"
        sh = "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>%s</t></is></c></row></sheetData></worksheet>"
        with zipfile.ZipFile(q, "w") as z:
            z.writestr("xl/workbook.xml", "<workbook/>")
            z.writestr("xl/worksheets/sheet1.xml", sh % "one")
            z.writestr("xl/worksheets/sheet2.xml", sh % "two")
        with self.assertRaises(sf.UserError) as cm:
            sf.read_table(q)
        self.assertIn("first tab", str(cm.exception))

    def test_first_tab_follows_workbook_order_and_dangling_rel_errors(self):
        d = tempfile.mkdtemp()
        ns = "xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'"
        sh = "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>%s</t></is></c></row></sheetData></worksheet>"
        def build(path, target):
            with zipfile.ZipFile(path, "w") as z:
                z.writestr("xl/workbook.xml", f"<workbook {ns}><sheets><sheet name='First' sheetId='1' r:id='rId9'/></sheets></workbook>")
                z.writestr("xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId9' Target='%s'/></Relationships>" % target)
                z.writestr("xl/worksheets/sheet1.xml", sh % "wrong")
                z.writestr("xl/worksheets/sheet2.xml", sh % "right")
        ok = d + "/ok.xlsx"; build(ok, "worksheets/sheet2.xml")
        h, _ = sf.read_table(ok)
        self.assertEqual(h, ["right"])
        bad = d + "/bad.xlsx"; build(bad, "worksheets/sheet9.xml")
        with self.assertRaises(sf.UserError):
            sf.read_table(bad)


class Round4(unittest.TestCase):
    def _xlsx_formula(self, cached):
        d = tempfile.mkdtemp(); p = d + "/f.xlsx"
        ns = "xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'"
        v = "<v>6</v>" if cached else ""
        sheet = (f"<worksheet {ns}><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>a</t></is></c><c r='B1' t='inlineStr'><is><t>b</t></is></c></row>"
                 f"<row r='2'><c r='A2'><v>1</v></c><c r='B2'><f>A2*6</f>{v}</c></row></sheetData></worksheet>")
        with zipfile.ZipFile(p, "w") as z:
            z.writestr("xl/worksheets/sheet1.xml", sheet)
        return p

    def test_formula_without_cached_value_warns(self):
        h, rows = sf.read_table(self._xlsx_formula(False))
        self.assertEqual(rows[0]["b"], "")
        self.assertEqual(len(sf.WARNINGS), 1)
        self.assertIn("no saved result", sf.WARNINGS[0])

    def test_formula_with_cached_value_no_warning(self):
        h, rows = sf.read_table(self._xlsx_formula(True))
        self.assertEqual(rows[0]["b"], "6")
        self.assertEqual(sf.WARNINGS, [])

    def test_warning_reaches_summary_and_stderr(self):
        p = self._xlsx_formula(False); out = tempfile.mkdtemp() + "/o"
        rc = subprocess.run([sys.executable, str(Path(__file__).resolve().parent.parent / "sheetfix.py"), "clean", "--file", p, "--out", out],
                            capture_output=True, text=True)
        self.assertEqual(rc.returncode, 0)
        self.assertIn("warning:", rc.stderr)
        self.assertIn("Warning:", open(out + "/summary.md", encoding="utf-8").read())

    def test_text_budget_refuses_huge_file(self):
        d = tempfile.mkdtemp(); p = d + "/w.csv"
        Path(p).write_text("name\n" + "ابجد هوز\n" * 1000, encoding="utf-8")
        keep = sf.MAX_DATA_MB
        sf.MAX_DATA_MB = 0.001
        try:
            with self.assertRaises(sf.UserError):
                sf.read_table(p)
        finally:
            sf.MAX_DATA_MB = keep


if __name__ == "__main__":
    unittest.main()
