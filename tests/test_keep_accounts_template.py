"""In-memory and temporary synthetic v2 source workbooks only."""
from __future__ import annotations

import contextlib
import csv
from datetime import datetime
from io import BytesIO, StringIO
from pathlib import Path
import runpy
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest import mock
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

import keep_accounts_offline as app
import keep_accounts_template as feature

OLD = Path(app.__file__).with_name("KeepAccounts_v2.0.py")
HEAD = ["交易时间", "月份", "来源", "收/支", "支付状态", "类型", "交易对方", "商品",
        "金额", "逻辑1", "逻辑2", "乘后金额", "类别标记1", "类别标记2"]
CSV = ["当前状态", "交易时间", "收/支", "交易对方", "商品", "交易类型", "金额", "交易单号"]
ROW = ["支付成功", "2025-02-03 12:34:56", "支出", "合成商户", "合成商品", "消费", "12.34", "TEST-ID"]


def fixture(*rows, columns=CSV):
    buffer = StringIO(newline="")
    writer = csv.writer(buffer)
    writer.writerow(columns)
    writer.writerows(rows or [ROW])
    return buffer.getvalue().encode("utf-8-sig")


def template(*, headers=HEAD, chart=True, custom=None):
    book = Workbook()
    sheet = book.active
    sheet.title = "消费类型2.0"
    sheet.append(["类别", "蔬菜", "其他"])
    detail = book.create_sheet("明细")
    detail.append(headers)
    detail.append([datetime(2024, 2, 3), 2, "微信", "收入", "收款成功", "转账", "A", "B",
                   1, 1, 1, "=I2*J2*K2", "其他", "手工"])
    check = DataValidation(type="list", formula1='"其他,蔬菜"')
    detail.add_data_validation(check)
    check.add("M2:M500")
    if chart:
        graph = BarChart()
        graph.add_data(Reference(detail, min_col=9, min_row=2, max_row=2))
        sheet.add_chart(graph)
    if custom:
        custom(book, detail)
    stream = BytesIO()
    book.save(stream)
    book.close()
    return stream.getvalue()


class TemplateCopy(unittest.TestCase):
    def setUp(self):
        parent = TemporaryDirectory()
        self.addCleanup(parent.cleanup)
        self.root = Path(parent.name)
        self.source = self.root / "源数据.xlsx"
        self.csv = self.root / "合成账单.csv"
        self.new = self.root / "本月 新建.xlsx"
        self.csv.write_bytes(fixture())
        self.source.write_bytes(template())
        self.original = self.source.read_bytes()

    def export(self, output=None):
        return app.export([self.csv], output or self.new, template=self.source)

    def open_result(self):
        result = load_workbook(BytesIO(self.new.read_bytes()))
        self.addCleanup(result.close)
        return result

    def assert_preserved(self):
        self.assertEqual(self.source.read_bytes(), self.original)
        self.assertFalse(list(self.root.glob("*.part")))

    def test_roundtrip_preserves_every_other_member(self):
        self.assertEqual(self.export(), [1, 0, 0])
        self.assert_preserved()
        self.assertEqual(self.csv.read_bytes(), fixture())
        with ZipFile(BytesIO(self.original)) as old, ZipFile(self.new) as new:
            self.assertEqual(old.namelist(), new.namelist())
            diff = [f for f in old.namelist() if old.read(f) != new.read(f)]
            self.assertEqual(diff, ["xl/worksheets/sheet2.xml"])
            self.assertIsNone(new.testzip())
        book = self.open_result()
        sheet = book["明细"]
        self.assertEqual(sheet["L2"].value, "=I2*J2*K2")
        self.assertEqual(sheet["M2"].value, "其他")
        self.assertEqual(sheet.data_validations.count, 1)
        self.assertEqual(list(sheet.values)[2], (
            datetime(2025, 2, 3, 12, 34, 56), 2, "微信", "支出", "支付成功", "消费", "合成商户", "合成商品",
            12.34, -1, 1, -12.34, None, None,
        ))
        self.assertEqual(sheet.calculate_dimension(), "A1:N4")
        self.assertTrue(sheet["A4"].value.startswith("👆导入时间"))
        self.assertNotIn("TEST-ID", repr(list(sheet.values)))

    def test_formula_looking_text_and_markup_stay_literal(self):
        word = '=1+1 & <x> "y"\n\r＄'
        self.csv.write_bytes(fixture([*ROW[:3], "#REF!", word, *ROW[5:]]))
        self.export()
        page = self.open_result()["明细"]
        for ref, text in [("G3", "#REF!"), ("H3", word)]:
            self.assertEqual((page[ref].value, page[ref].data_type), (text, "s"))

    def test_carry_forward_and_refuse_previous_transaction(self):
        self.export()
        old = self.new.read_bytes()
        third = self.root / "下月.xlsx"
        with self.assertRaises(app.LedgerError):
            app.export([self.csv], third, template=self.new)
        self.assertFalse(third.exists())
        self.csv.write_bytes(fixture([ROW[0], "2025/03/01", *ROW[2:]]))
        self.assertEqual(app.export([self.csv], third, template=self.new), [1, 0, 0])
        self.assertEqual(self.new.read_bytes(), old)
        self.assert_preserved()
        book = load_workbook(BytesIO(third.read_bytes()), read_only=True)
        try:
            self.assertEqual(book["明细"].max_row, 6)
            self.assertEqual(book["明细"]["B5"].value, 3)
        finally:
            book.close()

    def test_partial_refund_aliases_and_duplicates(self):
        for alias in ["成功退款", "成功退款(元)", "已退款金额", "已退款金额(元)",
                      "成功退款金额（元）", "退款金额", "退款金额（元）"]:
            with self.subTest(alias=alias):
                rows = app.parse_csv(fixture(ROW + ["3.00"], columns=CSV + [alias]))
                self.assertEqual(app.classify(rows[0])[1], app.REVIEW)
        with self.assertRaises(app.LedgerError):
            app.parse_csv(fixture(ROW + ["0", "3.00"], columns=CSV + ["退款金额", "已退款金额"]))
        self.csv.write_bytes(fixture(ROW + ["3.00"], columns=CSV + ["退款金额"]))
        self.assertEqual(self.export(), [0, 0, 1])
        self.assertEqual(self.open_result()["明细"]["L3"].value, 0)

    def test_old_comparison_ignores_extra_spaces_and_normalizes_numeric_descriptions(self):
        for column in ("A", "C", "D", "G", "H"):
            with self.subTest(column=column):
                def prior(book, detail):
                    for key, value in {"A": ROW[1], "C": "微信", "D": ROW[2], "G": 42, "H": 0,
                                       "I": 12.34}.items():
                        detail[key + "2"] = f"　{value} " if key == column else value
                original = template(custom=prior)
                self.source.write_bytes(original)
                self.csv.write_bytes(fixture([*ROW[:3], "42", "0", *ROW[5:]]))
                with self.assertRaisesRegex(app.LedgerError, "重复"):
                    self.export()
                self.assertFalse(self.new.exists())
                self.assertEqual(self.source.read_bytes(), original)

    def test_bad_range_and_conflicting_merge_are_rejected(self):
        with ZipFile(BytesIO(self.original)) as original:
            data = original.read("xl/worksheets/sheet2.xml")
            for edited in (
                data.replace(b'A1:N2', b'A1:H2'),
                data.replace(b'r="C2"', b'r="C3"'),
                data.replace(b'</sheetData>', b'</sheetData><mergeCells count="1">'
                             b'<mergeCell ref="A3:D3"/></mergeCells>'),
            ):
                self.assertNotEqual(data, edited)
                with ZipFile(self.source, "w") as copy:
                    for name in original.namelist():
                        copy.writestr(name, edited if name == "xl/worksheets/sheet2.xml" else original.read(name))
                with self.assertRaises(app.LedgerError):
                    self.export()
                self.assertFalse(self.new.exists())

    def test_both_origins_preserve_real_direction_and_zero_skipped_rows(self):
        ali = self.root / "支付宝.csv"
        ali.write_bytes(fixture(
            ["交易成功", "2025/02/04", "收入", "乙", "普通商品", "衣服", "2.10", "A"],
            ["交易关闭", "2025/02/05", "支出", "甲", "商品", "机票", "3.10", "B"],
            columns=["交易状态", "交易时间", "收/支", "交易对方", "商品", "交易分类", "金额", "交易号"],
        ))
        self.assertEqual(app.export([self.csv, ali], self.new, template=self.source), [2, 1, 0])
        page = self.open_result()["明细"]
        self.assertEqual([page[f"L{i}"].value for i in range(3, 6)], [-12.34, 2.10, 0])

    def test_reject_static_summary_and_bad_templates(self):
        invalid = [
            b"not a workbook", template(headers=["wrong", *HEAD[1:]]),
            template(headers=[*HEAD[:12], "处理", "依据"]),
            template(custom=lambda b, d: setattr(d, "title", "汇总")),
            template(custom=lambda b, d: setattr(d.protection, "sheet", True)),
            template(custom=lambda b, d: setattr(d["A2"], "hyperlink", "https://example.invalid")),
        ]
        for content in invalid:
            self.source.write_bytes(content)
            with self.assertRaises(app.LedgerError):
                self.export()
            self.assertEqual(self.source.read_bytes(), content)
            self.assertFalse(self.new.exists())
            self.assertFalse(list(self.root.glob("*.part")))

    def test_same_path_and_racing_writer(self):
        with self.assertRaises(app.LedgerError):
            self.export(self.source)
        target = self.new
        real = feature.append_copy

        def race(*args):
            result = real(*args)
            target.write_bytes(b"other")
            return result

        with mock.patch.object(feature, "append_copy", race), self.assertRaises(FileExistsError):
            self.export()
        self.assertEqual(self.new.read_bytes(), b"other")
        self.assert_preserved()

    def test_failure_or_interrupt_cleans_temporary_output(self):
        for failure, expected in [(OSError("secret"), app.LedgerError),
                                  (KeyboardInterrupt(), KeyboardInterrupt)]:
            with mock.patch.object(feature, "append_copy", side_effect=failure), self.assertRaises(expected):
                self.export()
            self.assert_preserved()
            self.assertFalse(self.new.exists())

    def test_old_launcher_no_overwrite_no_private_echo(self):
        base = [sys.executable, "-B", "-X", "utf8", str(OLD), str(self.csv)]
        for args, expected in [([], 1), (["--template", str(self.source)], 0),
                               (["--template", str(self.source)], 1)]:
            p = subprocess.run(base + args + ["-o", str(self.new)], capture_output=True, timeout=30)
            self.assertEqual(p.returncode, expected, p.stderr)
            self.assertFalse(p.stderr)
            self.assertNotIn(str(self.root), p.stdout.decode())
            self.assertNotIn("合成商户", p.stdout.decode())
        self.assert_preserved()

    def test_legacy_gui_cancel_at_each_step(self):
        fake_tk = mock.MagicMock()
        dialog = fake_tk.filedialog
        for step in range(3):
            fake_tk.reset_mock()
            dialog.askopenfilenames.return_value = (str(self.csv),) if step else ()
            dialog.askopenfilename.return_value = str(self.source) if step == 2 else ""
            dialog.asksaveasfilename.return_value = ""
            with mock.patch.dict(sys.modules, {"tkinter": fake_tk}), \
                    mock.patch.object(sys, "argv", [str(OLD)]), self.assertRaises(SystemExit) as result:
                runpy.run_path(str(OLD), run_name="__main__")
            self.assertEqual(result.exception.code, 0)
            fake_tk.Tk.return_value.destroy.assert_called_once()
            self.assertEqual(len(dialog.mock_calls), step + 1)
            self.assertFalse(self.new.exists())

    def test_legacy_gui_success(self):
        fake_tk = mock.MagicMock()
        dialog = fake_tk.filedialog
        dialog.askopenfilenames.return_value = (str(self.csv),)
        dialog.askopenfilename.return_value = str(self.source)
        dialog.asksaveasfilename.return_value = str(self.new)
        with mock.patch.dict(sys.modules, {"tkinter": fake_tk}), \
                mock.patch.object(sys, "argv", [str(OLD)]), self.assertRaises(SystemExit) as result, \
                contextlib.redirect_stdout(StringIO()):
            runpy.run_path(str(OLD), run_name="__main__")
        self.assertEqual(result.exception.code, 0)
        self.assertEqual(self.open_result()["明细"]["L3"].value, -12.34)
        self.assert_preserved()


if __name__ == "__main__":
    unittest.main()
