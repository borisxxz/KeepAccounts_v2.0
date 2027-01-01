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
from openpyxl.cell.rich_text import CellRichText
from openpyxl.chart import BarChart, Reference
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel
from openpyxl.utils.escape import unescape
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


def investment(item, direction, amount="9.99", *, category="投资理财", status="交易成功", refund=""):
    return [category, item, direction, amount, status, refund]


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
        def money_formats(book, sheet):
            sheet["I2"].number_format = "0.00"
            sheet["L2"].number_format = "#,##0.00"

        self.original = template(custom=money_formats)
        self.source.write_bytes(self.original)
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
        self.assertEqual(sheet["A3"].number_format, sheet["A2"].number_format)
        self.assertEqual(sheet["I3"].number_format, "0.00")
        self.assertEqual(sheet["L3"].number_format, "#,##0.00")
        self.assertEqual(sheet["I4"].number_format, "General")
        self.assertEqual(sheet["M2"].value, "其他")
        self.assertEqual(sheet.data_validations.count, 1)
        self.assertEqual(list(sheet.values)[2], (
            datetime(2025, 2, 3, 12, 34, 56), 2, "微信", "支出", "支付成功", "消费", "合成商户", "合成商品",
            12.34, -1, 1, -12.34, None, None,
        ))
        self.assertEqual(sheet.calculate_dimension(), "A1:N4")
        self.assertTrue(sheet["A4"].value.startswith("👆导入时间"))
        self.assertNotIn("TEST-ID", repr(list(sheet.values)))

    def test_excel_saved_serial_dates_keep_duplicates_and_allow_next_period(self):
        # The first serial is what desktop Excel saved for an unformatted ISO cell.
        moment = datetime(2025, 12, 31, 23, 59, 58)
        for epoch, serial in [(WINDOWS_EPOCH, 46022.999976851854), (MAC_EPOCH, to_excel(moment, MAC_EPOCH))]:
            with self.subTest(epoch=epoch):
                def saved(book, sheet):
                    book.epoch = epoch
                    sheet["A2"].number_format = r"yyyy\-mm\-dd\ h:mm:ss"
                    sheet.append([serial, 12, "微信", "支出", "支付成功", "消费", "合成商户", "合成商品", 12.34])

                original = template(custom=saved)
                self.source.write_bytes(original)
                self.csv.write_bytes(fixture([ROW[0], str(moment), *ROW[2:]]))
                with self.assertRaisesRegex(app.LedgerError, "重复"):
                    self.export()
                self.assertFalse(self.new.exists())
                self.csv.write_bytes(fixture([ROW[0], "2026-01-01 00:00:01", *ROW[2:]]))
                output = self.root / f"下期{epoch.year}.xlsx"
                self.assertEqual(self.export(output), [1, 0, 0])
                self.assertEqual(self.source.read_bytes(), original)
                book = load_workbook(BytesIO(output.read_bytes()))
                self.addCleanup(book.close)
                page = book["明细"]
                before = load_workbook(BytesIO(original), read_only=True)
                self.addCleanup(before.close)
                self.assertEqual(page["A3"].value, before["明细"]["A3"].value)
                self.assertEqual(page["A4"].value, datetime(2026, 1, 1, 0, 0, 1))
                self.assertEqual(page["A4"].number_format, page["A2"].number_format)

    def test_unverifiable_numeric_dates_stop_import(self):
        for serial, month in [(46022, 11), (46022, None), (0.5, 1), (60, 2), (True, 1),
                              (46022.123456, 12), (10**10, 12)]:
            with self.subTest(serial=serial, month=month):
                def invalid(book, sheet):
                    sheet["A2"] = serial
                    sheet["A2"].number_format = "General"
                    sheet["B2"] = month

                self.source.write_bytes(template(custom=invalid))
                with self.assertRaisesRegex(app.LedgerError, "旧明细"):
                    self.export()
                self.assertFalse(self.new.exists())
                self.assertFalse(list(self.root.glob("*.part")))

    def test_missing_full_date_format_preserves_styles_and_uses_readable_text(self):
        def header_only(book, sheet):
            sheet.delete_rows(2)

        def date_only(book, sheet):
            sheet["A2"].number_format = "yyyy-mm-dd"
            sheet["I2"].number_format = "0.00%"
            sheet["L2"].number_format = "0"

        for modify in (header_only, date_only):
            with self.subTest(template=modify.__name__):
                self.source.write_bytes(template(chart=False, custom=modify))
                output = self.root / f"{modify.__name__}.xlsx"
                self.export(output)
                with ZipFile(self.source) as old, ZipFile(output) as new:
                    changed = [f for f in old.namelist() if old.read(f) != new.read(f)]
                    self.assertEqual(changed, ["xl/worksheets/sheet2.xml"])
                book = load_workbook(BytesIO(output.read_bytes()))
                self.addCleanup(book.close)
                page = book["明细"]
                cell = page.cell(page.max_row - 1, 1)
                self.assertEqual((cell.value, cell.data_type), (ROW[1], "s"))
                for col, amount in ((9, 12.34), (12, -12.34)):
                    price = page.cell(page.max_row - 1, col)
                    self.assertEqual((price.value, price.number_format), (amount, "General"))
                with self.assertRaisesRegex(app.LedgerError, "重复"):
                    app.export([self.csv], self.new, template=output)
                self.assertFalse(self.new.exists())

    def test_formula_looking_text_and_markup_stay_literal(self):
        word = '=1+1 & <x> "y"\n\r＄'
        self.csv.write_bytes(fixture([*ROW[:3], "#REF!", word, *ROW[5:]]))
        self.export()
        page = self.open_result()["明细"]
        for ref, text in [("G3", "#REF!"), ("H3", word)]:
            self.assertEqual((page[ref].value, page[ref].data_type), (text, "s"))

    def test_literal_excel_escape_sequences_and_line_breaks_in_both_outputs(self):
        item = "合成_x0041_ & <项>_x005F_x000D_\r\n换行"
        self.csv.write_bytes(fixture([*ROW[:3], "=甲_x4E2D_", item, *ROW[5:]]))
        summary = self.root / "汇总.xlsx"
        app.export([self.csv], summary)
        self.export()
        for result, row, part, expected in (
            (self.new, 3, "sheet2", item),
            (summary, 2, "sheet1", item.replace("\r\n", "\n")),
        ):
            with self.subTest(result=result.name):
                book = load_workbook(BytesIO(result.read_bytes()))
                self.addCleanup(book.close)
                sheet = book["明细"]
                escaped = result == summary and not hasattr(CellRichText, "to_tree")
                partner, value = sheet[f"G{row}"].value, sheet[f"H{row}"].value
                if escaped:
                    self.assertIn("_x005F_x0041_", value)
                    partner, value = unescape(partner), unescape(value)
                self.assertEqual(partner, "=甲_x4E2D_")
                self.assertEqual(sheet[f"G{row}"].data_type, "s")
                self.assertEqual(value, expected)
                if not escaped:
                    with ZipFile(result) as package:
                        xml = package.read(f"xl/worksheets/{part}.xml")
                    for token in (b"_x0041_", b"_x005F_", b"_x000D_", b"_x4E2D_"):
                        self.assertNotIn(token, xml)

    def test_legacy_writer_escapes_without_truncating_at_the_excel_limit(self):
        item = "_x0041_" + "测" * 32757 + "end"
        self.assertEqual(len(item), 32767)
        self.csv.write_bytes(fixture([*ROW[:4], item, *ROW[5:]]))
        with mock.patch("openpyxl.cell.rich_text.CellRichText", list):
            self.assertEqual(app.export([self.csv], self.new), [1, 0, 0])
        cell = self.open_result()["明细"]["H2"]
        self.assertEqual(cell.data_type, "s")
        self.assertEqual(cell.value, "_x005F_x0041_" + "测" * 32757 + "end")
        self.assertEqual(unescape(cell.value), item)

    def test_excel_saved_shared_strings_still_reject_individual_duplicates(self):
        # Desktop Excel encodes literal escape sequences differently from CR.
        for item, stored in [("_x0041_", "_x005F_x0041_"), ("x005F_", "x005F_"),
                             ("_x005F_", "_x005F_x005F_"), ("a\rb", "a_x000D_b")]:
            with self.subTest(item=item):
                def prior(book, sheet):
                    sheet.append([datetime.fromisoformat(ROW[1]), 2, "微信", "支出", "支付成功",
                                  "消费", "合成商户", "PLACEHOLDER", 12.34])

                with ZipFile(BytesIO(template(custom=prior))) as old, ZipFile(self.source, "w") as new:
                    for name in old.namelist():
                        data = old.read(name)
                        if name == "xl/worksheets/sheet2.xml":
                            first = data.index(b'<c r="H3"')
                            end = data.index(b"</c>", first) + 4
                            data = data[:first] + b'<c r="H3" t="s"><v>0</v></c>' + data[end:]
                        elif name == "[Content_Types].xml":
                            data = data.replace(b"</Types>", b'<Override PartName="/xl/sharedStrings.xml" '
                                                b'ContentType="application/vnd.openxmlformats-officedocument.'
                                                b'spreadsheetml.sharedStrings+xml"/></Types>')
                        new.writestr(name, data)
                    new.writestr("xl/sharedStrings.xml",
                                 f'<sst xmlns="{feature.SHEET_NS}"><si><t>{stored}</t></si></sst>')
                self.csv.write_bytes(fixture([*ROW[:4], item, *ROW[5:]]))
                before = self.source.read_bytes()
                with self.assertRaisesRegex(app.LedgerError, "重复"):
                    self.export()
                self.assertFalse(self.new.exists())
                self.assertEqual(self.source.read_bytes(), before)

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

    def test_late_overlap_in_second_bill_rejects_whole_batch_then_allows_retry(self):
        # The seed has a WeChat payment of 1.00 from A for B at this instant.
        same = ["交易成功", "2024/02/03", "收入", "A", "B", "转账", "1.00", "other-id"]
        ali = self.root / "支付宝.csv"
        ali.write_bytes(fixture(same, columns=[
            "交易状态", "交易时间", "收/支", "交易对方", "商品", "交易分类", "金额", "交易号",
        ]))
        # Each new payment differs by just one of the other five comparison fields.
        changes = [(1, "2024/02/03 00:00:01"), (2, "支出"), (3, "C"), (4, "D"), (6, "1.01")]
        fresh = []
        for index, value in changes:
            row = same.copy()
            row[index] = value
            row[-1] = f"id-{index}"
            fresh.append(row)
        self.csv.write_bytes(fixture(*fresh, same))
        original = {p: p.read_bytes() for p in (self.csv, ali, self.source)}
        with self.assertRaisesRegex(app.LedgerError, "重复"):
            app.export([ali, self.csv], self.new, template=self.source)
        self.assertEqual(set(self.root.iterdir()), set(original))

        clean = self.root / "微信无重叠.csv"
        clean.write_bytes(fixture(*fresh))
        self.assertEqual(app.export([ali, clean], self.new, template=self.source), [6, 0, 0])
        self.assertEqual({p: p.read_bytes() for p in original}, original)
        self.assert_preserved()
        page = self.open_result()["明细"]
        self.assertEqual(page.max_row, 9)
        self.assertEqual(page["C3"].value, "支付宝")
        self.assertEqual(page["A4"].value, datetime(2024, 2, 3, 0, 0, 1))
        self.assertEqual([page[f"L{i}"].value for i in range(3, 9)], [1, 1, -1, 1, 1, 1.01])
        self.assertTrue(page["A9"].value.startswith("👆导入时间"))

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

    def test_capacity_includes_separator_at_row_100000(self):
        for last in (99998, 99999):
            with self.subTest(last=last):
                original = template(custom=lambda b, d: d.cell(last, 1, "手工备注"))
                self.source.write_bytes(original)
                if last == 99998:
                    self.export()
                    page = self.open_result()["明细"]
                    self.assertEqual(page.max_row, 100000)
                    self.assertEqual(page["I99999"].value, 12.34)
                    self.assertTrue(page["A100000"].value.startswith("👆导入时间"))
                else:
                    other = self.root / "超限.xlsx"
                    with self.assertRaisesRegex(app.LedgerError, "100,000"):
                        self.export(other)
                    self.assertFalse(other.exists())
                self.assertEqual(self.source.read_bytes(), original)
                self.assertFalse(list(self.root.glob("*.part")))

    def test_expanded_xml_is_bounded_after_escaping(self):
        self.csv.write_bytes(fixture([*ROW[:4], "&" * 6000, *ROW[5:]]))
        with mock.patch.object(feature, "LIMIT", 12000):
            with self.assertRaisesRegex(app.LedgerError, "64 MiB"):
                self.export()
        self.assertFalse(self.new.exists())
        self.assert_preserved()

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

    def check_investments(self, cases, totals):
        """Read back both exports of the same CSV, including the template's extra old row."""
        columns = ["交易分类", "商品说明", "收/支", "金额（元）", "交易状态", "成功退款金额（元）",
                   "交易对方", "交易创建时间", "交易号"]
        rows = [[*fields, "合成机构", f"2026-03-{i:02d}", f"ID-{i}"]
                for i, (fields, _, _) in enumerate(cases, 1)]
        data = fixture(*rows, columns=columns)
        self.csv.write_bytes(data)
        output = self.root / "独立汇总.xlsx"
        self.assertEqual(app.export([self.csv], output), list(totals[3:]))
        self.assertEqual(self.export(), list(totals[3:]))
        self.assertEqual(self.csv.read_bytes(), data)
        self.assert_preserved()

        summary = load_workbook(BytesIO(output.read_bytes()))
        self.addCleanup(summary.close)
        detail = list(summary["明细"].values)[1:]
        copy = list(self.open_result()["明细"].values)[2:-1]
        self.assertEqual((len(detail), len(copy)), (len(cases), len(cases)))
        pending = [(i, "支付宝", verdict[1]) for i, (_, verdict, _) in enumerate(cases, 2)
                   if verdict[0] == "待核对"]
        for i, (fields, verdict, logic) in enumerate(cases):
            category, item, direction, amount, status, _ = fields
            with self.subTest(item=item, direction=direction, row=i + 2):
                expected = (datetime(2026, 3, i + 1), 3, "支付宝", direction or None, status,
                            category, "合成机构", item, float(amount))
                self.assertEqual(detail[i][:9], expected)
                self.assertEqual(copy[i][:9], expected)
                # Summary J is the applied sign. Template J also records a known
                # direction for excluded rows, reserving numeric zero for review.
                sign, included, net = logic
                self.assertEqual(detail[i][9:12], (sign if included else 0, included, net))
                self.assertEqual(detail[i][12:], verdict)
                self.assertEqual(copy[i][9:12], logic)
                self.assertEqual(copy[i][12:], (None, None))
        self.assertEqual(list(summary["待核对"].values)[1:], pending)
        self.assertEqual(list(summary["按月汇总"].values)[1:], [
            ("2026-03", "支付宝", *totals), ("合计", "全部", *totals),
        ])

    def test_investment_cash_flows_in_both_exports(self):
        counted = ("计入", "账单方向与理财动作一致")
        self.check_investments([
            (investment("买入", "支出", "100.01"), counted, (-1, 1, -100.01)),
            (investment("基金买入", "支出", "200.02", category="基金"), counted, (-1, 1, -200.02)),
            (investment("卖出", "收入", "50.03"), counted, (1, 1, 50.03)),
            (investment("基金卖出", "收入", "240.04", category="基金"), counted, (1, 1, 240.04)),
            (investment("现金分红", "收入", "1.05", category="理财"), counted, (1, 1, 1.05)),
            (investment("收益发放", "收入", "0.06", refund="0.00"), counted, (1, 1, 0.06)),
        ], (291.18, 300.03, -8.85, 6, 0, 0))

    def test_excluded_investments_keep_only_known_template_directions(self):
        excluded = ("不计入", "退款、还款、提现或未成交")
        neutral = ("不计入", "账单明示中性交易")
        self.check_investments([
            (investment("买入", "支出", status="已全额退款"), excluded, (-1, 0, 0)),
            (investment("卖出", "收入", status="交易关闭"), excluded, (1, 0, 0)),
            (investment("基金买入", "", status="已退款"), excluded, (None, 0, 0)),
            (investment("买入", "不计收支"), neutral, (None, 0, 0)),
            (investment("卖出", "不计入收支"), neutral, (None, 0, 0)),
            (investment("收益发放", "/"), neutral, (None, 0, 0)),
        ], (0, 0, 0, 0, 6, 0))

    def test_investment_review_reasons_and_zero_values_in_both_exports(self):
        conflict = ("待核对", "理财动作未明确或与收支方向冲突")
        unknown = ("待核对", "缺少明确收支方向")
        refunded = ("待核对", "存在退款金额")
        cases = [
            (investment("买入", "收入"), conflict),
            (investment("基金卖出", "支出", category="基金"), conflict),
            (investment("现金分红", "支出"), conflict),
            (investment("收益发放", "支出", category="理财"), conflict),
            (investment("分红", "收入"), conflict),
            (investment("未买入", "支出"), conflict),
            (investment("卖出", ""), unknown),
            (investment("基金买入", "其他"), unknown),
            (investment("现金分红", "收入", refund="0.01"), refunded),
            (investment("买入", "支出", status="已退款", refund="1.20"), refunded),
            (investment("基金卖出", "收入", status="处理中"), ("待核对", "交易状态尚未确认")),
        ]
        self.check_investments([(fields, reason, (0, 0, 0)) for fields, reason in cases],
                               (0, 0, 0, 0, 0, len(cases)))

    def test_investment_blanks_and_numeric_zeros_survive_the_next_import(self):
        self.check_investments([
            (investment("卖出", ""), ("待核对", "缺少明确收支方向"), (0, 0, 0)),
            (investment("买入", "/"), ("不计入", "账单明示中性交易"), (None, 0, 0)),
            (investment("收益发放", "收入", "0.00"), ("计入", "账单方向与理财动作一致"), (1, 1, 0)),
        ], (0, 0, 0, 1, 1, 1))
        first = self.new.read_bytes()
        later = self.root / "下期.csv"
        later.write_bytes(fixture([ROW[0], "2026-04-01", *ROW[2:]]))
        result = self.root / "下期副本.xlsx"
        self.assertEqual(app.export([later], result, template=self.new), [1, 0, 0])
        self.assertEqual(self.new.read_bytes(), first)
        book = load_workbook(BytesIO(result.read_bytes()), read_only=True)
        self.addCleanup(book.close)
        page = book["明细"]
        self.assertIsNone(page["D3"].value)
        self.assertEqual(list(page.iter_rows(min_row=3, max_row=5, min_col=10, max_col=12, values_only=True)),
                         [(0, 0, 0), (None, 0, 0), (1, 1, 0)])
        self.assertEqual(page["L7"].value, -12.34)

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

    def test_reader_warnings_do_not_echo_values_or_drop_extensions(self):
        part = "xl/worksheets/sheet2.xml"
        extension = b'<extLst><ext uri="PRIVATE-MARKER"/></extLst>'
        for invalid in (True, False):
            with self.subTest(invalid=invalid):
                with ZipFile(BytesIO(self.original)) as old, ZipFile(self.source, "w") as new:
                    for name in old.namelist():
                        data = old.read(name)
                        if name == part:
                            data = data.replace(b"</worksheet>", extension + b"</worksheet>")
                            if invalid:
                                first = data.index(b"<v>", data.index(b'<c r="A2"')) + 3
                                data = data[:first] + b"9123456789" + data[data.index(b"</v>", first):]
                        new.writestr(name, data)
                before = self.source.read_bytes()
                result = subprocess.run(
                    [sys.executable, "-B", "-X", "utf8", str(OLD), str(self.csv),
                     "--template", str(self.source), "-o", str(self.new)],
                    capture_output=True, timeout=30,
                )
                self.assertEqual(result.returncode, int(invalid))
                self.assertFalse(result.stderr)
                self.assertNotIn(b"9123456789", result.stdout)
                self.assertNotIn(b"PRIVATE-MARKER", result.stdout)
                self.assertEqual(self.source.read_bytes(), before)
                if invalid:
                    self.assertIn("旧明细", result.stdout.decode())
                    self.assertFalse(self.new.exists())
                else:
                    with ZipFile(self.new) as saved:
                        self.assertIn(extension, saved.read(part))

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
