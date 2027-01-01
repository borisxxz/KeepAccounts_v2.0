"""Synthetic inputs only. This suite never opens pre-existing workbooks."""

import contextlib
import csv
import io
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest import mock
from zipfile import ZipFile

from openpyxl import load_workbook

import keep_accounts_offline as app


WX = ["交易时间", "交易类型", "交易对方", "商品", "收/支", "金额(元)", "支付方式", "当前状态", "交易单号"]
ALI = ["交易号", "交易创建时间", "类型", "交易对方", "商品名称", "金额（元）", "收/支", "交易状态"]
A2 = ["交易分类", "交易对方", "商品说明", "收/支", "金额", "交易状态", "交易时间"]
WHEN = "2025-02-04 09:05:30"


def fixture(columns, *rows, encoding="utf-8-sig", skip=0, footer=()):
    stream = io.StringIO(newline="")
    writer = csv.writer(stream)
    writer.writerows([["合成说明"]] * skip)
    writer.writerow(columns)
    writer.writerows(rows)
    writer.writerows([[item] for item in footer])
    return stream.getvalue().encode(encoding)


def wx(item="测试商品", serial="W1", money="¥12.34", status="支付成功", direction="支出"):
    return [WHEN, "合成类型", "合成商家", item, direction, money, "零钱", status, serial]


def ali(item, serial="A1", *, amount="9.01", direction="其他", category="投资理财", status="交易成功"):
    return [serial, WHEN, category, "合成机构", item, amount, direction, status]


class LedgerCases(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.dest = self.root / "新建 工作簿.xlsx"
        self.wx = self.root / "wx.csv"
        self.ali = self.root / "ali.csv"
        self.wx.write_bytes(fixture(WX, wx()))
        self.ali.write_bytes(fixture(ALI, ali("现金分红", direction="收入")))

    def book(self):
        workbook = load_workbook(io.BytesIO(self.dest.read_bytes()))
        self.addCleanup(workbook.close)
        return workbook

    def test_legacy_and_new_layouts(self):
        w = fixture(WX, wx(), skip=16, encoding="utf-8")
        a = fixture(ALI, ali("卖出"), encoding="gbk", skip=4, footer=("-" * 20, "共1笔记录", "收入：9.01"))
        self.assertEqual([app.parse_csv(x)[0].source for x in [w, a]], ["微信", "支付宝"])
        modern = ["日常", "商家", "项目", "支出", "￥1,234.56", "交易成功", "2025/2/3 09:01"]
        data = app.parse_csv(fixture(A2, modern, skip=24))
        self.assertEqual((data[0].moment.day, data[0].cents), (3, 123456))

    def test_reordered_columns_and_whitespace(self):
        headers = [" " + x + " " for x in reversed(WX)]
        r = app.parse_csv(fixture(headers, list(reversed(wx("合成,\n商品")))))[0]
        self.assertEqual((r.item, r.cents), ("合成,\n商品", 1234))

    def test_streaming_encoding_retry_and_malformed_last_byte(self):
        for encoding in ("utf-8-sig", "utf-8", "gb18030"):
            with self.subTest(encoding=encoding):
                data = b" " * 20000 + b"\r\n" + fixture(WX, wx("商品𠮷\r\n换行"), encoding=encoding)
                # A UTF-8 BOM belongs at the beginning of the file.
                if encoding == "utf-8-sig":
                    data = b"\xef\xbb\xbf" + data.replace(b"\xef\xbb\xbf", b"")
                self.assertEqual(app.parse_csv(data)[0].item, "商品𠮷\r\n换行")
                self.wx.write_bytes(data + b"\xff")
                with self.assertRaisesRegex(app.LedgerError, "编码"):
                    app.export([self.wx], self.dest)
                self.assertFalse(self.dest.exists())

    def test_byte_limit_is_per_file_and_row_limit_is_combined(self):
        first = fixture(WX, wx())
        second = fixture(ALI, ali("买入", direction="支出"), footer=("共1笔",))
        limit = max(len(first), len(second))
        self.wx.write_bytes(first.ljust(limit, b"\n"))
        self.ali.write_bytes(second.ljust(limit, b"\n"))
        with mock.patch.object(app, "MAX_BYTES", limit), mock.patch.object(app, "MAX_ROWS", 2):
            self.assertEqual(app.export([self.wx, self.ali], self.dest), [2, 0, 0])
            self.ali.write_bytes(self.ali.read_bytes() + b"\n")
            other = self.root / "超限.xlsx"
            with self.assertRaisesRegex(app.LedgerError, "20 MiB"):
                app.export([self.wx, self.ali], other)
            self.assertFalse(other.exists())
        self.ali.write_bytes(fixture(ALI, ali("买入"), ali("卖出", "A2")))
        with mock.patch.object(app, "MAX_ROWS", 2):
            for sources in ([self.wx, self.ali], [self.ali, self.wx]):
                with self.assertRaisesRegex(app.LedgerError, "30,000"):
                    app.export(sources, other)
                self.assertFalse(other.exists())
        self.assertFalse(list(self.root.glob("*.part")))

    def test_investment_directions_and_cents(self):
        words = ["基金买入", "卖出", "收益发放", "现金分红", "转换至"]
        directions = ["支出", "收入", "收入", "收入", "不计收支"]
        rows = [ali(s, str(i), amount="0.01", direction=directions[i]) for i, s in enumerate(words)]
        self.ali.write_bytes(fixture(ALI, *rows))
        self.assertEqual(app.export([self.ali], self.dest), [4, 1, 0])
        book = self.book()
        self.assertEqual([r[11] for r in list(book["明细"].values)[1:]], [-0.01, 0.01, 0.01, 0.01, 0])
        self.assertEqual(list(book["按月汇总"].values)[-1][2:], (0.03, 0.01, 0.02, 4, 1, 0))

    def test_ambiguous_text_does_not_reverse_explicit_sign(self):
        rows = [
            ali("卖出", "one", direction="支出"), ali("买入并转换至", "two"),
            ali("现金分红", "three", category="其他"), ali("普通商品", "four", direction=""),
            ali("邮件", "five", status="处理中"),
        ]
        self.ali.write_bytes(fixture(ALI, *rows))
        self.assertEqual(app.export([self.ali], self.dest), [0, 0, 5])
        self.assertTrue(all(r[11] == 0 for r in list(self.book()["明细"].values)[1:]))

    def test_partial_phrases_unknown_direction_and_similar_names(self):
        words = ["取消买入", "未买入", "买入失败", "卖出失败", "未卖出", "转换至", "预售基金买入", "买入卖出"]
        rows = [ali(s, str(i), direction="支出") for i, s in enumerate(words)]
        rows += [ali(s, "amb-" + str(i)) for i, s in enumerate(["卖出", "买入", "现金分红", "收益发放"])]
        similar = ali("卖出", "lookalike", category="普通商品")
        similar[3] = "蚂蚁财富同名测试商家"
        rows.append(similar)
        self.ali.write_bytes(fixture(ALI, *rows))
        self.assertEqual(app.export([self.ali], self.dest), [0, 0, len(rows)])

    def test_non_footer_record_cannot_disappear(self):
        row = ["收入：测试", "商家", "商品", "支出", "2", "交易成功", WHEN]
        result = app.parse_csv(fixture(A2, row, ["----", *row[1:]]))
        self.assertEqual(len(result), 2)
        cols = ["备注", "交易时间", "收/支", "交易状态", "交易分类", "交易对方", "商品", "金额", "交易号"]
        for tail in ["", "A01"]:
            bad = ["测试", WHEN, "收入", "交易成功", "其他", "交易方", "商品", "1", "234.56", tail]
            with self.assertRaises(app.LedgerError):
                app.parse_csv(fixture(cols, bad))
        with self.assertRaises(app.LedgerError):
            app.parse_csv(fixture(ALI, ali("卖出"), footer=("----", "共2笔记录")))
        with self.assertRaises(app.LedgerError):
            app.parse_csv(fixture(ALI, ali("卖出") + ["多出一列"]))

    def test_footer_count_must_be_an_integer_and_agree_with_data(self):
        for tail in [("----", "交易总笔数：7"), ("共1笔", "交易总笔数：7"),
                     ("----", "交易总笔数：1.2"), ("共1笔", "交易总笔数：")]:
            with self.subTest(tail=tail), self.assertRaises(app.LedgerError):
                app.parse_csv(fixture(ALI, ali("买入"), footer=tail))
        valid = fixture(ALI, ali("卖出"), footer=("----", "共1笔", "交易总笔数：1笔"))
        self.assertEqual(len(app.parse_csv(valid)), 1)

    def test_excel_precision_and_unrepresentable_total(self):
        big = "9999999999.99"
        self.wx.write_bytes(fixture(WX, wx(money=big)))
        app.export([self.wx], self.dest)
        self.assertEqual(self.book()["明细"]["I2"].value, 9999999999.99)
        many = [wx(money=big, serial=str(i)) for i in range(1001)]
        self.wx.write_bytes(fixture(WX, *many))
        other = self.root / "overflow.xlsx"
        with self.assertRaises(app.LedgerError):
            app.export([self.wx], other)
        self.assertFalse(other.exists())

    def test_exact_total_limit_and_display_widths(self):
        rows = [wx(money="9999999999.99", serial=str(i)) for i in range(1000)]
        self.wx.write_bytes(fixture(WX, *rows, wx(money="9.99", serial="last")))
        self.assertEqual(app.export([self.wx], self.dest), [1001, 0, 0])
        book = self.book()
        self.assertEqual(book["按月汇总"]["E3"].value, -9999999999999.99)
        for name, keys, width in (("明细", "IL", 21), ("按月汇总", "CDE", 25)):
            for key in keys:
                self.assertGreaterEqual(book[name].column_dimensions[key].width, width)
                self.assertEqual(book[name][key + "2"].number_format, "#,##0.00")

        self.wx.write_bytes(fixture(WX, *rows, wx(money="10.00", serial="last")))
        overflow = self.root / "overflow.xlsx"
        with self.assertRaisesRegex(app.LedgerError, "累计金额"):
            app.export([self.wx], overflow)
        self.assertFalse(overflow.exists())
        self.assertFalse(list(self.root.glob("*.part")))

    def test_wechat_outside_special_rule(self):
        self.wx.write_bytes(fixture(WX, wx("现金分红", direction="其他"), wx("卖出", "W2")))
        self.assertEqual(app.export([self.wx], self.dest), [1, 0, 1])
        self.assertEqual(self.book()["明细"]["L3"].value, -12.34)

    def test_refunds_unknown_status_and_neutral(self):
        rows = [wx(serial=f"ignored{i}", status=s) for i, s in enumerate(sorted(app.IGNORE))]
        rows.extend([wx(serial="other", direction="不计收支"), wx(serial="pending", status="部分退款")])
        self.wx.write_bytes(fixture(WX, *rows))
        self.assertEqual(app.export([self.wx], self.dest), [0, len(rows) - 1, 1])
        self.assertEqual(self.book()["待核对"]["A2"].value, len(rows) + 1)

    def test_successful_partial_refund_requires_review(self):
        a = fixture(ALI + ["成功退款（元）"], ali("卖出") + ["2.00"])
        self.assertEqual(app.classify(app.parse_csv(a)[0])[1], app.REVIEW)

    def test_all_ambiguous_duplicates_omitted(self):
        self.wx.write_bytes(fixture(WX, wx(), wx(money="20"), wx(serial=""), wx(serial="")))
        self.assertEqual(app.export([self.wx], self.dest), [0, 0, 4])
        self.assertEqual(self.book()["待核对"].max_row, 5)

    def test_mixed_missing_and_present_ids(self):
        self.wx.write_bytes(fixture(WX, wx(), wx(serial=""), wx(serial="W2")))
        self.assertEqual(app.export([self.wx], self.dest), [0, 0, 3])

    def test_all_unc_prefixes_rejected_before_io(self):
        for prefix in ("//", "\\\\", "\\/", "/\\"):
            with self.subTest(prefix=prefix), self.assertRaises(app.LedgerError):
                app.local_path(prefix + "synthetic/share/never-open.csv")

    def test_same_day_not_automatically_a_duplicate(self):
        self.wx.write_bytes(fixture(WX, wx(), wx(serial="W2")))
        self.assertEqual(app.export([self.wx], self.dest), [2, 0, 0])

    def test_time_group_includes_year_and_source(self):
        other = wx(serial="W2", direction="收入")
        other[0] = "2026-02-04"
        self.wx.write_bytes(fixture(WX, wx(), other))
        self.assertEqual(app.export([self.wx, self.ali], self.dest), [3, 0, 0])
        rows = list(self.book()["按月汇总"].values)
        self.assertEqual(len(rows), 5)
        self.assertEqual(rows[-1][2:], (21.35, 12.34, 9.01, 3, 0, 0))
        self.assertEqual(set(r[0] for r in rows[1:-1]), {"2025-02", "2026-02"})

    def test_formula_text_remains_plain(self):
        inputs = ["=1+1", "+1", "-2", "@示例", "#REF!", "=HYPERLINK(\"file:///fake\")"]
        rows = [wx(v, str(i)) for i, v in enumerate(inputs)]
        self.wx.write_bytes(fixture(WX, *rows))
        app.export([self.wx], self.dest)
        sheet = self.book()["明细"]
        for i, value in enumerate(inputs, 2):
            self.assertEqual((sheet[f"H{i}"].value, sheet[f"H{i}"].data_type), (value, "s"))
        with ZipFile(self.dest) as archive:
            self.assertFalse(any("externalLinks" in p for p in archive.namelist()))
            self.assertNotIn(b"<f>", archive.read("xl/worksheets/sheet1.xml"))

    def test_missing_duplicate_and_ambiguous_columns(self):
        for cols in [WX[1:], WX + ["金额"], WX + ["交易状态"], ALI + ["交易时间"]]:
            with self.subTest(cols=cols), self.assertRaises(app.LedgerError):
                app.parse_csv(fixture(cols, wx()))

    def test_bad_rows_do_not_create_output(self):
        invalid = [
            b"", fixture(WX), fixture(WX, ["短行"]), fixture(WX, ["2025-02-31"] + wx()[1:]),
            fixture(WX, wx("x\x01y")), fixture(WX, wx("x" * 32768)),
            fixture(ALI, ali("买入"), footer=("----", "意外记录")),
        ]
        invalid.extend(fixture(WX, wx(money=m)) for m in ["-1", "NaN", "1.005", "∞", "1,23", "1e9", "¥¥1"])
        for x in invalid:
            self.wx.write_bytes(x)
            with self.assertRaises(app.LedgerError):
                app.export([self.wx], self.dest)
            self.assertFalse(self.dest.exists())

    def test_cancel_does_not_prompt_again(self):
        picker = mock.Mock()
        picker.askopenfilenames.return_value = ()
        self.assertIsNone(app.choose(picker))
        picker.asksaveasfilename.assert_not_called()
        picker.askopenfilenames.return_value = ("合成.csv",)
        picker.asksaveasfilename.return_value = ""
        self.assertIsNone(app.choose(picker))
        picker.asksaveasfilename.assert_called_once()
        self.assertFalse(self.dest.exists())

    def test_no_overwrite_or_input_reuse(self):
        inputs = {p: p.read_bytes() for p in [self.wx, self.ali]}
        self.dest.write_bytes(b"already exists")
        for arg in [self.dest, self.wx, self.ali]:
            with self.assertRaises(app.LedgerError):
                app.export([self.wx, self.ali], arg)
        self.assertEqual(self.dest.read_bytes(), b"already exists")
        self.assertEqual(inputs, {p: p.read_bytes() for p in inputs})
        for sources in [[], [self.wx, self.wx], [self.dest]]:
            with self.assertRaises(app.LedgerError):
                app.export(sources, self.root / "another.xlsx")

    def test_destination_created_during_export_is_preserved(self):
        from openpyxl import Workbook

        save = Workbook.save

        def race(book, stream):
            self.dest.write_bytes(b"concurrent writer")
            save(book, stream)

        with mock.patch.object(Workbook, "save", race), self.assertRaises(FileExistsError):
            app.export([self.wx], self.dest)
        self.assertEqual(self.dest.read_bytes(), b"concurrent writer")
        self.assertFalse(list(self.root.glob("*.part")))

    def test_io_failure_does_not_leave_partial_file(self):
        with mock.patch("openpyxl.Workbook.save", side_effect=OSError("synthetic")), self.assertRaises(OSError):
            app.export([self.wx], self.dest)
        self.assertFalse(self.dest.exists())
        self.assertFalse(list(self.root.glob("*.part")))

    def test_cli_only_counts_and_no_original_edits(self):
        before = self.wx.read_bytes()
        p = subprocess.run([sys.executable, "-B", "-X", "utf8", str(Path(app.__file__).resolve()),
                            str(self.wx), "-o", str(self.dest)], cwd=self.root, capture_output=True)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(before, self.wx.read_bytes())
        text = p.stdout.decode("utf8")
        self.assertIn("计入 1 笔", text)
        self.assertNotIn(str(self.wx), text)
        self.assertNotIn("合成商家", text)
        self.assertNotIn("12.34", text)
        self.assertEqual(self.book()["明细"]["L2"].value, -12.34)

    def test_no_paths_or_values_on_failure(self):
        self.wx.write_bytes(fixture(WX, wx(money="private-fixture-marker")))
        stream = io.StringIO()
        with mock.patch.object(sys, "argv", ["tool", str(self.wx), "-o", str(self.dest)]):
            with contextlib.redirect_stdout(stream):
                self.assertEqual(app.main(), 1)
        self.assertNotIn("private-fixture-marker", stream.getvalue())
        self.assertNotIn(str(self.root), stream.getvalue())


if __name__ == "__main__":
    unittest.main()
