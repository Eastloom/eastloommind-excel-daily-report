"""东织AI / Eastloommind — https://eastloommind.com/.

Behavior tests using small, independently constructed OOXML fixtures.
"""

import csv
import hashlib
import io
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile


HEADERS = ["订单号", "业务日期", "状态", "销售额", "成本", "渠道"]
DAY = "2026-12-02"
REPO = Path(__file__).resolve().parents[1]


def write_xlsx(path, rows, *, shared=False, extras=None, date1904=False,
               headers=None, sheet_name="订单"):
    """Only test fixtures: no external workbook library or production helpers."""
    texts = []

    def cell(value, col, row):
        address = f"{chr(65 + col)}{row}"
        if value is None:
            return ""
        if isinstance(value, dict):
            kind = value.get("t", "n")
            formula = f'<f>{escape(value["f"])}</f>' if "f" in value else ""
            return f'<c r="{address}" t="{kind}">{formula}<v>{escape(str(value.get("v", "")))}</v></c>'
        if isinstance(value, str):
            if shared:
                texts.append(value)
                return f'<c r="{address}" t="s"><v>{len(texts)-1}</v></c>'
            return f'<c r="{address}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
        return f'<c r="{address}"><v>{value}</v></c>'

    xml_rows = []
    for number, row in enumerate([HEADERS if headers is None else headers] + rows, 1):
        xml_rows.append(f'<row r="{number}">' + "".join(cell(v, c, number) for c, v in enumerate(row)) + '</row>')
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    relationship_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    members = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
        "xl/workbook.xml": f'<workbook xmlns="{main_ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="{1 if date1904 else 0}"/><sheets><sheet name="{escape(sheet_name)}" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{relationship_ns}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{main_ns}"><sheetData>{"".join(xml_rows)}</sheetData></worksheet>',
    }
    if shared:
        members["xl/sharedStrings.xml"] = f'<sst xmlns="{main_ns}">' + "".join(f'<si><t>{escape(t)}</t></si>' for t in texts) + '</sst>'
    members.update(extras or {})
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, value in members.items():
            archive.writestr(name, value)


def clean_rows():
    # All literal expected amounts below were hand calculated.
    return [
        ["D001", DAY, "已完成", 1200, 700, "直营"],
        ["D002", DAY, "已完成", 99.99, 59.99, "直营"],
        ["D003", DAY, "已完成", 0, 0, "直营"],
        ["D004", DAY, "已完成", 2000.25, 1500.10, "渠道合作"],
        ["D005", DAY, "已完成", 1300.25, 800.15, "渠道合作"],
        ["D006", DAY, "已取消", 100, 50, "直营"],
        ["D007", "2026-12-01", "已完成", 999, 500, "直营"],
        ["D008", "2026-12-03", "已完成", 999, 500, "直营"],
    ]


class ReportTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.source = self.root / "orders.xlsx"
        self.out = self.root / "reports"

    def tearDown(self):
        self.temp.cleanup()

    def cli(self, *args):
        return subprocess.run([sys.executable, "-m", "eastloom_report", *map(str, args)], cwd=REPO,
                              capture_output=True, text=True, encoding="utf-8")

    def generate(self, rows=None, **options):
        write_xlsx(self.source, clean_rows() if rows is None else rows, **options)
        return self.cli("generate", "--input", self.source, "--date", DAY, "--output-dir", self.out)

    def summary(self):
        return json.loads((self.out / "summary.json").read_text(encoding="utf-8"))

    def review(self, *, custom=None):
        args = ["check-review", "--input", self.source, "--report-dir", self.out]
        if custom:
            args += ["--review-file", custom]
        return self.cli(*args)

    def approve(self, **overrides):
        review_path = self.out / "review.json"
        review = json.loads(review_path.read_text(encoding="utf-8"))
        review.update(reviewer="示例测试复核人", decision="approve", checks={"source": True, "rules": True, "exceptions": True}, note="已按合成测试数据核对")
        review.update(overrides)
        review_path.write_text(json.dumps(review, ensure_ascii=False), encoding="utf-8")

    def assert_input_error(self, result):
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        self.assertIn("输入错误", result.stderr)
        self.assertNotIn(str(self.root), result.stdout + result.stderr)

    def test_clean_totals_channels_and_offline_draft_files(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        summary = self.summary()
        self.assertEqual(summary["totals"], {"sales": "4600.49", "cost": "3060.24", "gross_profit": "1540.25", "gross_margin": "0.334801"})
        self.assertEqual(summary["counts"], {"input_rows": 8, "valid_rows": 8, "invalid_rows": 0, "completed_orders": 5, "cancelled_rows": 1, "other_date_rows": 2})
        self.assertEqual(summary["channels"][0], {"channel": "直营", "completed_orders": 3, "sales": "1299.99", "cost": "759.99", "gross_profit": "540.00", "gross_margin": "0.415388"})
        self.assertEqual(summary["source"], {"filename": "orders.xlsx", "sha256": hashlib.sha256(self.source.read_bytes()).hexdigest()})
        self.assertEqual(summary["review_status"], "pending")
        self.assertEqual(summary["result_status"], "clean")
        self.assertEqual({p.name for p in self.out.iterdir()}, {"summary.json", "report.html", "report.md", "issues.csv", "review.json"})
        for filename in ("report.html", "report.md"):
            report = (self.out / filename).read_text(encoding="utf-8")
            for text in ("东织AI", "Eastloommind", "https://eastloommind.com/", "0.1.0", "orders.xlsx", "待人工复核", summary["source"]["sha256"]):
                self.assertIn(text, report)
            self.assertNotIn(str(self.root), report)
        html = (self.out / "report.html").read_text(encoding="utf-8")
        self.assertIn("<style>", html)
        self.assertNotIn("<script", html)
        self.assertNotIn('<link', html)

    def test_all_duplicate_rows_excluded_and_original_excel_rows_reported(self):
        rows = clean_rows() + [["D009", DAY, "已完成", None, 1, "直营"],
             ["D010", "not-date", "已完成", 1, 1, "直营"],
             ["D011", DAY, "已完成", -1, 1, "直营"],
             ["D012", DAY, "未知", 1, 1, "直营"],
             ["D013", DAY, "已完成", 1, 1, None],
             ["D014", DAY, "已完成", "100", 1, "直营"],
             ["D001", DAY, "已完成", 1, 1, "直营"]]
        result = self.generate(rows)
        self.assertEqual(result.returncode, 2, result.stderr)
        summary = self.summary()
        self.assertEqual(summary["counts"]["invalid_rows"], 8)
        self.assertEqual(summary["counts"]["valid_rows"], 7)
        self.assertEqual(summary["counts"]["completed_orders"], 4)
        self.assertEqual(summary["totals"]["sales"], "3400.49")
        self.assertEqual(summary["totals"]["cost"], "2360.24")
        self.assertEqual(summary["totals"]["gross_profit"], "1040.25")
        self.assertEqual([issue["excel_row"] for issue in summary["issues"]], [2, 10, 11, 12, 13, 14, 15, 16])
        self.assertIn("校验通过行小计，非完整经营结果", (self.out / "report.html").read_text(encoding="utf-8"))

    def test_excel_serial_shared_strings_and_1904_dates(self):
        for serial, date1904 in ((46358, False), (44896, True)):
            with self.subTest(serial=serial):
                result = self.generate([["S1", serial, "已完成", 0.1, 0.2, "直营"], ["S2", DAY, "已完成", 0.2, 0.1, "直营"]], shared=True, date1904=date1904)
                self.assertEqual(result.returncode, 0, result.stderr)
                self.assertEqual(self.summary()["totals"]["sales"], "0.30")
                self.assertEqual(self.summary()["totals"]["gross_profit"], "0.00")

    def test_zero_sales_has_no_margin_and_valid_order(self):
        result = self.generate([["Z", DAY, "已完成", 0, 2, "直营"]])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.summary()["totals"], {"sales": "0.00", "cost": "2.00", "gross_profit": "-2.00", "gross_margin": None})
        self.assertEqual(self.summary()["counts"]["completed_orders"], 1)

    def test_booleans_missing_fields_precision_and_invalid_dates_are_issues(self):
        bad = [["B1", {"t": "b", "v": "1"}, "已完成", 1, 1, "直营"],
               ["B2", DAY, "已完成", {"t": "b", "v": "0"}, 1, "直营"],
               ["B3", None, "已完成", 1, 1, "直营"],
               ["B4", "2026-02-30", "已完成", 1, 1, "直营"],
               ["B5", DAY, "已完成", 1.001, 1, "直营"],
               ["B6", DAY, "已完成", {"v": "NaN"}, 1, "直营"],
               [123, DAY, "已完成", 1, 1, "直营"],
               ["B8", 60, "已完成", 1, 1, "直营"],
               ["B9", 46358.5, "已完成", 1, 1, "直营"]]
        result = self.generate(bad)
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertEqual(self.summary()["counts"]["invalid_rows"], 9)
        self.assertEqual(self.summary()["totals"]["sales"], "0.00")

    def test_invalid_cancelled_and_other_date_rows_are_still_validated(self):
        result = self.generate([["C", DAY, "已取消", None, 0, "直营"], ["O", "2026-12-01", "已完成", -1, 0, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertEqual(self.summary()["counts"]["invalid_rows"], 2)
        self.assertEqual(self.summary()["counts"]["cancelled_rows"], 0)
        self.assertEqual(self.summary()["counts"]["other_date_rows"], 0)

    def test_html_and_csv_escape_untrusted_text(self):
        evil = '<script>alert("x")</script>'
        result = self.generate([[evil, DAY, "已完成", 1, 1, evil], ["=HYPERLINK(\"x\")", DAY, "已完成", None, 0, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        html = (self.out / "report.html").read_text(encoding="utf-8")
        self.assertNotIn(evil, html)
        self.assertIn("&lt;script&gt;", html)
        table = list(csv.DictReader(io.StringIO((self.out / "issues.csv").read_text(encoding="utf-8-sig"))))
        self.assertTrue(table[0]["order_id"].startswith("'="), table)

    def test_formula_macro_external_link_and_xml_entities_rejected(self):
        variations = [
            {"rows": [["F", DAY, "已完成", {"f": "1+1", "v": "2"}, 0, "直营"]]},
            {"extras": {"xl/vbaProject.bin": b"macro"}},
            {"extras": {"xl/externalLinks/externalLink1.xml": "<externalLink/>"}},
            {"extras": {"xl/worksheets/_rels/sheet1.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="https://example.com" TargetMode="External"/></Relationships>'}},
            {"extras": {"xl/worksheets/sheet2.xml": '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row></sheetData></worksheet>'}},
            {"extras": {"xl/sharedStrings.xml": '<!DOCTYPE sst [<!ENTITY x "x">]><sst/>'}},
        ]
        for variation in variations:
            with self.subTest(variation=variation):
                self.assert_input_error(self.generate(**variation))

    def test_bad_zip_headers_sheet_and_zip_path_are_explained(self):
        self.source.write_bytes(b"not an excel workbook")
        result = self.cli("generate", "--input", self.source, "--date", DAY, "--output-dir", self.out)
        self.assert_input_error(result)
        for options in ({"headers": ["wrong"]}, {"sheet_name": "wrong"}, {"extras": {"../escape.xml": "<x/>"}}):
            with self.subTest(options=options):
                self.assert_input_error(self.generate(**options))
        write_xlsx(self.source, clean_rows())
        with ZipFile(self.source) as archive:
            member = archive.getinfo("xl/workbook.xml")
            offset = member.header_offset + 30 + len(member.filename.encode("utf-8")) + len(member.extra)
        broken = bytearray(self.source.read_bytes())
        broken[offset] = 7  # Reserved DEFLATE block type: zlib must reject it.
        self.source.write_bytes(broken)
        self.assert_input_error(self.cli("generate", "--input", self.source, "--date", DAY, "--output-dir", self.out))

    def test_large_files_and_excel_row_limit_rejected(self):
        self.source.write_bytes(b"x" * (10 * 1024 * 1024 + 1))
        self.assert_input_error(self.cli("generate", "--input", self.source, "--date", DAY, "--output-dir", self.out))
        self.assert_input_error(self.generate(extras={"xl/worksheets/sheet1.xml": '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="50002"/></sheetData></worksheet>'}))

    def test_invalid_command_date_rejected(self):
        write_xlsx(self.source, clean_rows())
        self.assert_input_error(self.cli("generate", "--input", self.source, "--date", "2026-02-30", "--output-dir", self.out))

    def test_pending_and_incomplete_review_cannot_approve(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.review().returncode, 1)
        self.assertFalse((self.out / "review-record.json").exists())
        for overrides in ({"reviewer": " "}, {"decision": "reject"}, {"checks": {"source": True, "rules": True, "exceptions": False}}, {"checks": {"source": "yes", "rules": True, "exceptions": True}}):
            with self.subTest(overrides=overrides):
                self.approve(**overrides)
                self.assertEqual(self.review().returncode, 1)
                self.assertFalse((self.out / "review-record.json").exists())

    def test_complete_review_writes_trace_record_using_custom_file(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.approve()
        custom = self.root / "custom-review.json"
        (self.out / "review.json").rename(custom)
        result = self.review(custom=custom)
        self.assertEqual(result.returncode, 0, result.stderr)
        record = json.loads((self.out / "review-record.json").read_text(encoding="utf-8"))
        self.assertEqual(record["reviewer"], "示例测试复核人")
        self.assertEqual(record["decision"], "approve")
        self.assertEqual(record["source_sha256"], hashlib.sha256(self.source.read_bytes()).hexdigest())
        self.assertEqual(record["summary_sha256"], hashlib.sha256((self.out / "summary.json").read_bytes()).hexdigest())
        self.assertIn("不是数字签名或身份验证", record["notice"])
        self.assertEqual(self.summary()["review_status"], "pending")

    def test_changed_source_blocks_review(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.approve()
        write_xlsx(self.source, [["NEW", DAY, "已完成", 1, 0, "直营"]])
        self.assertEqual(self.review().returncode, 1)
        self.assertFalse((self.out / "review-record.json").exists())

    def test_tampered_summary_blocks_even_with_updated_hash(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.approve()
        summary = self.summary()
        summary["totals"]["sales"] = "999999.00"
        summary_path = self.out / "summary.json"
        summary_path.write_text(json.dumps(summary, ensure_ascii=False), encoding="utf-8")
        self.approve(summary_sha256=hashlib.sha256(summary_path.read_bytes()).hexdigest())
        self.assertEqual(self.review().returncode, 1)
        self.assertFalse((self.out / "review-record.json").exists())

    def test_review_hash_binds_summary_bytes(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.approve()
        path = self.out / "summary.json"
        path.write_bytes(path.read_bytes() + b"\n")
        self.assertEqual(self.review().returncode, 1)

    def test_issue_draft_never_approves_and_generation_clears_old_record(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.approve()
        self.assertEqual(self.review().returncode, 0)
        result = self.generate([["BAD", DAY, "已完成", None, 0, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertFalse((self.out / "review-record.json").exists())
        self.approve()
        self.assertEqual(self.review().returncode, 1)

    def test_malformed_numeric_lexeme_is_not_treated_as_money(self):
        result = self.generate([["N", DAY, "已完成", {"v": "1_000"}, 0, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertEqual(self.summary()["counts"]["invalid_rows"], 1)
        self.assertEqual(self.summary()["totals"]["sales"], "0.00")

    def test_nonstandard_json_numbers_block_review_without_traceback(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.approve()
        path = self.out / "summary.json"
        summary = self.summary()
        summary["totals"]["sales"] = float("nan")
        path.write_text(json.dumps(summary), encoding="utf-8")
        result = self.review()
        self.assertEqual(result.returncode, 1)
        self.assertNotIn("Traceback", result.stderr)
        self.assertFalse((self.out / "review-record.json").exists())

    def test_bad_review_after_success_removes_old_success_record(self):
        result = self.generate()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.approve()
        self.assertEqual(self.review().returncode, 0)
        self.assertTrue((self.out / "review-record.json").exists())
        self.approve(decision="pending")
        self.assertEqual(self.review().returncode, 1)
        self.assertFalse((self.out / "review-record.json").exists())

    def test_duplicate_order_on_an_invalid_row_excludes_all_copies(self):
        result = self.generate([[" DUP ", DAY, "已完成", 100, 0, "直营"], ["DUP", "invalid", "已完成", 1, 0, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertEqual(self.summary()["counts"]["invalid_rows"], 2)
        self.assertEqual(self.summary()["counts"]["completed_orders"], 0)
        for issue in self.summary()["issues"]:
            self.assertTrue(any("重复" in reason for reason in issue["reasons"]))

    def test_sparse_cells_keep_excel_row_and_do_not_convert_blanks_to_zero(self):
        result = self.generate([[], ["M", DAY, "已完成", None, 0, "直营"], ["V", DAY, "已完成", 1, 0, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertEqual(self.summary()["counts"]["input_rows"], 2)
        self.assertEqual(self.summary()["issues"][0]["excel_row"], 3)
        self.assertEqual(self.summary()["totals"]["sales"], "1.00")

    def test_large_safe_amounts_are_aggregated_exactly(self):
        result = self.generate([["A", DAY, "已完成", {"v": "999999999999.99"}, {"v": "0.01"}, "直营"], ["B", DAY, "已完成", {"v": "0.01"}, 0, "直营"]])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.summary()["totals"]["sales"], "1000000000000.00")
        self.assertEqual(self.summary()["totals"]["gross_profit"], "999999999999.99")

    def test_unsupported_excel_type_and_wrong_column_are_not_guessed(self):
        for rows in ([[["D", {"t": "d", "v": DAY}, "已完成", 10, 0, "直营"]]], [[["D", DAY, "已完成", 10, 0, "直营", "extra"]]]):
            with self.subTest(rows=rows):
                self.assert_input_error(self.generate(rows[0]))

    def test_artifact_export_plain_string_cells_are_supported_without_formulas(self):
        result = self.generate([[{"t": "str", "v": "D"}, 46358, {"t": "str", "v": "已完成"}, 10, 1, {"t": "str", "v": "直营"}]])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.summary()["totals"]["sales"], "10.00")
        result = self.generate([["D", DAY, "已完成", {"t": "str", "v": "10"}, 1, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertEqual(self.summary()["counts"]["invalid_rows"], 1)

    def test_numeric_id_conflicts_exclude_text_copy_without_removing_leading_zeroes(self):
        result = self.generate([["123", DAY, "已完成", 100, 0, "直营"],
                                [{"v": " 123 "}, DAY, "已完成", 200, 0, "直营"],
                                ["00123", DAY, "已完成", 7, 0, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        summary = self.summary()
        self.assertEqual(summary["counts"]["invalid_rows"], 2)
        self.assertEqual(summary["counts"]["completed_orders"], 1)
        self.assertEqual(summary["totals"]["sales"], "7.00")
        self.assertEqual([issue["excel_row"] for issue in summary["issues"]], [2, 3])
        for issue in summary["issues"]:
            self.assertTrue(any("重复" in reason for reason in issue["reasons"]))
        self.assertTrue(any("非空文本" in reason for reason in summary["issues"][1]["reasons"]))

    def test_integer_excel_dates_accept_scientific_notation_and_reject_unbounded_values(self):
        result = self.generate([["E1", {"v": "4.6358E+04"}, "已完成", 3, 0, "直营"],
                                ["E2", {"v": "+46358.000"}, "已完成", 7, 0, "直营"]])
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.summary()["counts"]["completed_orders"], 2)
        self.assertEqual(self.summary()["totals"]["sales"], "10.00")
        result = self.generate([["H1", {"v": "1e1000"}, "已完成", 1, 0, "直营"],
                                ["H2", {"v": "46358.5"}, "已完成", 1, 0, "直营"],
                                ["H3", {"v": "4_6358"}, "已完成", 1, 0, "直营"],
                                ["H4", {"v": "-1"}, "已完成", 1, 0, "直营"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertEqual(self.summary()["counts"]["invalid_rows"], 4)
        self.assertEqual(self.summary()["counts"]["completed_orders"], 0)

    def test_html_wide_tables_preserve_identifiers_and_keyboard_scroll(self):
        result = self.generate([["D001", DAY, "已完成", None, 0, None],
                                ["D002", DAY, "已完成", 3300.50, 0, "渠道合作"]])
        self.assertEqual(result.returncode, 2, result.stderr)
        rendered = (self.out / "report.html").read_text(encoding="utf-8")
        self.assertIn('class="channels-table"', rendered)
        self.assertIn('class="issues-table"', rendered)
        self.assertEqual(rendered.count('class="table-scroll" tabindex="0"'), 2)
        self.assertIn("可横向滚动", rendered)
        self.assertRegex(rendered, r"\.channels-table\{[^}]*min-width:\s*650px")
        self.assertRegex(rendered, r"\.issues-table\{[^}]*min-width:\s*650px")
        self.assertRegex(rendered, r"\.channels-table td\{[^}]*white-space:\s*nowrap")
        self.assertRegex(rendered, r"\.issues-table td:nth-child\(2\)\{[^}]*white-space:\s*nowrap")
        self.assertRegex(rendered, r"\.issues-table td:nth-child\(3\)\{[^}]*text-align:\s*left")
        self.assertIn('<td class="issue-reasons"><div>', rendered)


if __name__ == "__main__":
    unittest.main()
