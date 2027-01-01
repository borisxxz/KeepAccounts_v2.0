"""Merge explicitly selected WeChat / Alipay CSV exports into a new local workbook."""

from __future__ import annotations

import argparse
import csv
import errno
import io
import os
import re
import stat
import sys
import tempfile
import warnings
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path

MAX_BYTES = 20 * 1024 * 1024
MAX_ROWS = 30_000
FIELDS = {
    "微信": (
        ("交易时间",), ("收/支",), ("当前状态",), ("交易类型",),
        ("交易对方",), ("商品",), ("金额(元)", "金额"),
    ),
    "支付宝": (
        ("交易创建时间", "交易时间"), ("收/支",), ("交易状态",), ("交易分类", "类型"),
        ("交易对方",), ("商品名称", "商品说明", "商品"), ("金额(元)", "金额"),
    ),
}
COMPLETE = {"交易成功", "支付成功", "已支付", "收款成功", "已收款", "已存入零钱", "对方已收钱"}
IGNORE = {"提现已到账", "已全额退款", "已退款", "退款成功", "还款成功", "交易关闭", "支付失败", "已关闭"}
DIRECTION = {"收入": 1, "支出": -1}
HANDLED = "计入"
SKIP = "不计入"
REVIEW = "待核对"


class LedgerError(ValueError):
    """A safe diagnostic that contains no filenames, transaction values or IDs."""


@dataclass(frozen=True)
class Entry:
    source: str
    moment: datetime
    direction: str
    status: str
    category: str
    partner: str
    item: str
    cents: int
    serial: str
    partial: bool

    def fingerprint(self):
        return self.source, self.moment, self.cents, self.partner, self.item, self.direction

    def key(self):
        return None if self.serial in {"", "/", "-"} else (self.source, self.serial)


def classify(row: Entry) -> tuple[int, str, str]:
    """Return cash-flow sign, inclusion state and an explanation. Never infer investment returns."""
    if row.partial:
        return 0, REVIEW, "存在退款金额"
    if row.status in IGNORE:
        return 0, SKIP, "退款、还款、提现或未成交"
    if row.status not in COMPLETE:
        return 0, REVIEW, "交易状态尚未确认"
    if row.direction in {"不计收支", "不计入收支", "/"}:
        return 0, SKIP, "账单明示中性交易"

    explicit = DIRECTION.get(row.direction)
    if explicit is None:
        return 0, REVIEW, "缺少明确收支方向"
    if row.source == "支付宝" and row.category in {"投资理财", "理财", "基金"}:
        # The description may veto an inconsistent sign, but can never supply a missing one.
        expected = {
            "买入": -1, "基金买入": -1, "卖出": 1, "基金卖出": 1,
            "收益发放": 1, "现金分红": 1,
        }.get(row.item)
        if expected != explicit:
            return 0, REVIEW, "理财动作未明确或与收支方向冲突"
        return explicit, HANDLED, "账单方向与理财动作一致"
    return explicit, HANDLED, "按账单收支方向"


def amount(text: str) -> int:
    value = re.sub(r"^[¥￥]\s*", "", text.strip())
    if not re.fullmatch(r"(?:[0-9]{1,10}|[0-9]{1,3}(?:,[0-9]{3}){1,3})(?:\.[0-9]{1,2})?", value):
        raise ValueError
    total = int(Decimal(value.replace(",", "")) * 100)
    if total >= 10**12:
        raise ValueError
    return total


def parse_date(text: str) -> datetime:
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            day = datetime.strptime(text.replace("/", "-"), fmt)
            if day.year >= 1900:
                return day
        except ValueError:
            continue
    raise ValueError


def header(cells: list[str]):
    names = [s.strip().replace("（", "(").replace("）", ")") for s in cells]
    sources = [name for name, spec in FIELDS.items() if spec[2][0] in names]
    if "收/支" not in names or not sources:
        return None
    if len(sources) != 1:
        raise LedgerError("同一表头出现两种来源，无法判断。")

    def find(aliases, *, optional=False):
        positions = [i for i, label in enumerate(names) if label in aliases]
        if not positions and optional:
            return None
        if len(positions) != 1:
            raise LedgerError("表头缺少必要列或存在重复列，请确认导出格式。")
        return positions[0]

    source = sources[0]
    columns = [find(a) for a in FIELDS[source]]
    serial = find(("交易号", "交易单号", "交易订单号"), optional=True)
    refunded = find(("成功退款(元)", "成功退款", "退款金额(元)", "退款金额",
                     "已退款金额(元)", "已退款金额", "成功退款金额(元)", "成功退款金额"), optional=True)
    return source, columns, serial, refunded


def parse_csv(content: bytes, *, already_read=0):
    if len(content) > MAX_BYTES:
        raise LedgerError("单个文件请控制在 20 MiB 以内。")
    # Decode incrementally. Keep just the bounded input bytes for an encoding
    # retry, not another full Unicode copy and a second in-memory text buffer.
    for encoding in ("utf-8-sig", "gb18030"):
        try:
            with io.TextIOWrapper(io.BytesIO(content), encoding=encoding, newline="") as stream:
                return read_entries(stream, already_read)
        except UnicodeDecodeError:
            continue
    raise LedgerError("请使用 UTF-8 或 GB18030 编码的 CSV。")


def read_entries(stream, already_read):
    reader = csv.reader(stream, strict=True)
    layout = None
    entries = []
    end = False
    width = None
    for cells in reader:
        if not any(s.strip() for s in cells):
            continue
        if layout is None:
            if reader.line_num > 60:
                break
            layout = header(cells)
            if layout:
                width = len(cells)
            continue
        source, columns, serial, refunded = layout
        fields = [s.strip() for s in cells]
        if source == "支付宝" and entries and not any(fields[1:]):
            count = re.fullmatch(r"共\s*(\d{1,8})\s*笔(?:记录)?[。.]*", fields[0])
            if not count:
                count = re.fullmatch(r"交易总笔数\s*[:：]\s*(\d{1,8})\s*笔?", fields[0])
            if count:
                if int(count[1]) != len(entries):
                    raise LedgerError("账单声明的笔数与明细不符，请核对导出文件。")
                end = True
                continue
            if re.fullmatch(r"-{4,}", fields[0]) or (end and re.fullmatch(
                r"(?:收入|支出|不计收支|其他)\s*[:：]\s*[0-9,.\s笔元￥¥]+", fields[0]
            )):
                end = True
                continue
        if end:
            raise LedgerError("统计尾行后仍有记录，请分开导出后重试。")
        if len(fields) != width:
            raise LedgerError(f"{source}第 {reader.line_num} 行列数与表头不符。")
        try:
            when, direction, status, category, partner, item, money = [fields[i] for i in columns]
            if any(len(v.encode("utf-16-le")) > 65534 or re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", v)
                   for v in (direction, status, category, partner, item)):
                raise ValueError
            refund = fields[refunded] if refunded is not None else ""
            entries.append(Entry(
                source, parse_date(when), direction, status, category, partner, item,
                amount(money), fields[serial] if serial is not None else "",
                refund not in ("", "-", "/") and amount(refund) > 0,
            ))
        except (IndexError, ValueError):
            raise LedgerError(f"{source}第 {reader.line_num} 行格式异常，请检查日期、金额和列数。") from None
        if already_read + len(entries) > MAX_ROWS:
            raise LedgerError("单次最多导入 30,000 行，请分批处理。")
    if not layout or not entries:
        raise LedgerError("没有找到支持的表头和明细记录。")
    return entries


def set_row(sheet, values):
    from openpyxl.cell import Cell

    row = []
    for value in values:
        if isinstance(value, str):
            # XML line endings are normalized by readers. Emit one line break
            # for CRLF even on Windows, where the XML writer translates LF.
            value = value.replace("\r\n", "\n").replace("\r", "\n")
            cell = Cell(sheet, value=value)
            if "_x" in value:
                from openpyxl.cell.rich_text import CellRichText
                from keep_accounts_template import literal_parts

                parts = literal_parts(value)
                if len(parts) > 1:
                    if hasattr(CellRichText, "to_tree"):
                        cell.value = CellRichText(parts)
                    else:
                        # openpyxl 3.1.0–2 cannot write runs without lxml.
                        # Excel's escaped underscores may expand a valid 32767-
                        # character string. Do not truncate the encoded form.
                        cell._value = "x005F_".join(parts)
            cell.data_type = "s"  # Never let a description or merchant become a formula.
            row.append(cell)
        else:
            row.append(value)
    sheet.append(row)


def classified(entries):
    seen = Counter(r.key() for r in entries if r.key() is not None)
    similar = Counter(r.fingerprint() for r in entries)
    incomplete = {r.fingerprint() for r in entries if r.key() is None}
    for row in entries:
        direction, action, note = classify(row)
        if seen[row.key()] > 1 or (row.fingerprint() in incomplete and similar[row.fingerprint()] > 1):
            direction, action, note = 0, REVIEW, "重复交易号或无编号的相似记录"
        yield row, direction, action, note


def make_workbook(entries):
    from openpyxl import Workbook

    book = Workbook()
    detail = book.active
    detail.title = "明细"
    summary = book.create_sheet("按月汇总")
    pending = book.create_sheet(REVIEW)
    set_row(detail, ["交易时间", "月份", "来源", "收/支", "支付状态", "类型", "交易对方", "商品",
                     "金额", "逻辑1", "逻辑2", "乘后金额", "处理", "依据"])
    set_row(pending, ["明细行号", "来源", "原因"])
    set_row(summary, ["年月", "来源", "流入", "流出", "净流入", "计入笔数", "不计入笔数", "待核对笔数"])
    stats = defaultdict(lambda: [0, 0, 0, 0, 0])
    for line, (row, direction, action, note) in enumerate(classified(entries), 2):
        signed = row.cents * direction
        if action == REVIEW:
            set_row(pending, [line, row.source, note])
        time = row.moment
        set_row(detail, [
            time, time.month, row.source, row.direction, row.status, row.category, row.partner,
            row.item, Decimal(row.cents) / 100, direction, int(action == HANDLED),
            Decimal(signed) / 100, action, note,
        ])
        for key in ((time.strftime("%Y-%m"), row.source), ("合计", "全部")):
            totals = stats[key]
            totals[0] += max(0, signed)
            totals[1] += max(0, -signed)
            totals[{HANDLED: 2, SKIP: 3, REVIEW: 4}[action]] += 1

    for (month, source), (credit, debit, included, skipped, uncertain) in sorted(stats.items()):
        if max(credit, debit) >= 10**15:
            raise LedgerError("累计金额超出 Excel 可精确显示的范围，请拆分批次。")
        values = [Decimal(n) / 100 for n in (credit, debit, credit - debit)]
        set_row(summary, [month, source, *values, included, skipped, uncertain])
    for page in (detail, summary, pending):
        page.freeze_panes = "A2"
        page.auto_filter.ref = page.dimensions
        page.column_dimensions["A"].width = 22
        page.column_dimensions["B"].width = 12
    for key in ("C", "D", "E", "F", "M"):
        detail.column_dimensions[key].width = 15
    for key in ("G", "H", "N"):
        detail.column_dimensions[key].width = 36
    for key in ("F", "G", "H"):
        summary.column_dimensions[key].width = 15
    pending.column_dimensions["C"].width = 42
    # Leave room for sign, grouping and cents, including the 15-digit total.
    for sheet, cols, width in ((detail, "IL", 21), (summary, "CDE", 25)):
        for key in cols:
            sheet.column_dimensions[key].width = width
            for cell in sheet[key][1:]:
                cell.number_format = "#,##0.00"
    return book, stats["合计", "全部"][2:]


def local_path(path):
    if re.match(r"^[\\/]{2}", str(path)):
        raise LedgerError("请选择本机的普通文件。")
    # Path would silently strip a trailing separator or "/." from a filename.
    if os.path.basename(path) in {"", ".", ".."}:
        raise LedgerError("路径必须以文件名结尾，请检查末尾的目录分隔符。")
    return Path(path)


def export(paths, output, *, template=None):
    if not 1 <= len(paths) <= 2:
        raise LedgerError("请选择一份 CSV，或各选一份微信和支付宝 CSV。")
    dest = local_path(output)
    if dest.suffix.lower() != ".xlsx":
        raise LedgerError("输出必须为新的 .xlsx 文件。")
    if os.path.lexists(dest):
        raise LedgerError("目标已存在，请另选新文件名。")
    if not dest.parent.is_dir():
        raise LedgerError("保存目录不存在或无法访问，请选择已有的本机目录。")
    entries, sources = [], set()
    for raw in paths:
        p = local_path(raw)
        if p.suffix.lower() != ".csv" or p.is_symlink() or not stat.S_ISREG(p.stat().st_mode):
            raise LedgerError("只接受本机普通 CSV 文件。")
        with p.open("rb") as stream:
            data = parse_csv(stream.read(MAX_BYTES + 1), already_read=len(entries))
        source = data[0].source
        if source in sources:
            raise LedgerError("同一来源请只选择一份，避免重复计入。")
        sources.add(source)
        entries.extend(data)
    scratch = None
    try:
        with tempfile.NamedTemporaryFile(dir=dest.parent, suffix=".part", delete=False) as tmp, \
                warnings.catch_warnings():
            scratch = Path(tmp.name)
            # Older openpyxl versions call utcnow() when reading or saving a
            # workbook. Do not expose a local dependency path in our receipt.
            warnings.filterwarnings("ignore", message=r"datetime\.datetime\.utcnow\(\) is deprecated",
                                    category=DeprecationWarning, module=r"^openpyxl\.")
            if template is None:
                book, counts = make_workbook(entries)
                try:
                    book.save(tmp)
                finally:
                    book.close()
            else:
                from keep_accounts_template import append_copy, TemplateError
                source = local_path(template)
                if source.suffix.lower() != ".xlsx" or source.is_symlink() or not stat.S_ISREG(source.stat().st_mode):
                    raise LedgerError("请选择本机的普通 .xlsx 源数据模板。")
                try:
                    counts = append_copy(source, classified(entries), tmp)
                except TemplateError as exc:
                    raise LedgerError(str(exc)) from None
                except Exception:
                    # Never include worksheet contents, filenames or low-level XML errors.
                    raise LedgerError("模板不兼容或无法写入。请核对明细表头、文件格式、重复记录和可用空间。") from None
        if os.name == "nt":
            os.rename(scratch, dest)  # On Windows rename refuses an existing destination.
        else:
            os.link(scratch, dest)
    finally:
        if scratch is not None:
            scratch.unlink(missing_ok=True)
    return counts


def choose(dialog, *, template_mode=False, initial_dir=None):
    directory = {"initialdir": str(initial_dir)} if initial_dir else {}
    paths = dialog.askopenfilenames(title="选择一份或两份不同来源的账单",
                                    filetypes=[("CSV 账单", "*.csv")], **directory)
    if not paths:
        return None
    selected_dir = str(Path(paths[0]).parent)
    if template_mode:
        template = dialog.askopenfilename(title="选择 v2.0 源数据模板（只读）",
                                          filetypes=[("Excel 工作簿", "*.xlsx")], initialdir=selected_dir)
        if not template:
            return None
    output = dialog.asksaveasfilename(title="新建模板副本" if template_mode else "新建汇总工作簿",
                                      defaultextension=".xlsx",
                                      initialdir=selected_dir, confirmoverwrite=False,
                                      filetypes=[("Excel 工作簿", "*.xlsx")])
    if not output:
        return None
    return (paths, output, template) if template_mode else (paths, output)


class InputParser(argparse.ArgumentParser):
    def error(self, message):
        # argparse's default error may echo an entire filename or a pasted value.
        self.exit(2, "命令行参数有误，请用 --help 查看用法。\n")


class SinglePath(argparse.Action):
    def __call__(self, parser, namespace, values, option_string=None):
        # A CSV such as "-orders.csv" can be parsed as an attached -o value.
        # Never let a later option hide that mistake and import only the other CSV.
        if getattr(namespace, self.dest) is not None:
            parser.exit(2, "输出路径和模板各只能指定一次。文件名以 - 开头时，请使用完整路径。\n")
        setattr(namespace, self.dest, values)


def configure_console():
    # Help and syntax errors can exit before parse_args returns. Respect the
    # end of options so a positional filename cannot change the encoding.
    argv = sys.argv[1:]
    options = argv[:argv.index("--")] if "--" in argv else argv
    utf8 = "--utf8" in options
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            # Unencodable messages must not turn a successful export into a failure.
            encoding = "utf-8" if utf8 and not stream.isatty() else None
            stream.reconfigure(encoding=encoding, errors="backslashreplace")


def main(*, template_mode=False, initial_dir=None, window_factory=None):
    configure_console()
    parser = InputParser(description="合并本地导出的账单，仅生成新的工作簿。", allow_abbrev=False,
                         epilog="文件名以 - 开头时请使用完整路径。也可先写全部选项，再用 -- 分隔后面的 CSV 文件名。")
    parser.add_argument("csv", nargs="*", help="微信或支付宝交易明细 CSV")
    parser.add_argument("-o", "--output", action=SinglePath, help="尚不存在的 .xlsx 路径")
    parser.add_argument("--template", action=SinglePath, help="只读的 v2.0 源数据模板，结果写入新副本")
    parser.add_argument("--utf8", action="store_true", help="重定向时用 UTF-8 输出提示和错误")
    args = parser.parse_args()
    template = args.template
    root = None
    try:
        # An empty path supplied by a script must not open a blocking picker.
        if len(sys.argv) == 1:
            try:
                import tkinter as tk
                from tkinter import filedialog, messagebox
            except ImportError:
                raise LedgerError("文件选择需要 Tk，请改用命令行参数。") from None
            try:
                root = (window_factory or tk.Tk)()
                root.withdraw()
                picked = choose(filedialog, template_mode=template_mode, initial_dir=initial_dir)
                if not picked:
                    root.destroy()
                    return 0
                if template_mode:
                    paths, output, template = picked
                else:
                    paths, output = picked
            except tk.TclError:
                print("当前环境无法打开文件选择器，请使用命令行参数。")
                return 1
        else:
            if not args.csv or not args.output:
                raise LedgerError("命令行必须同时给出 CSV 和 -o 新文件路径。")
            if template_mode and not template:
                raise LedgerError("模板入口还须给出 --template 指定只读源数据账本。")
            paths, output = args.csv, args.output
        included, skipped, pending = export(paths, output, template=template)
        text = f"新工作簿已生成。计入 {included} 笔，不计入 {skipped} 笔，待核对 {pending} 笔。"
        if template:
            text += " 仅统计本次追加，原账本未改动。请在新副本核对月份、类别和图表范围。"
        code = 0
    except LedgerError as exc:
        text, code = str(exc), 1
    except ImportError:
        text, code = "缺少 openpyxl，请在本机 Python 环境中准备此依赖。", 1
    except FileExistsError:
        text, code = "目标已存在，请另选新文件名。", 1
    except (FileNotFoundError, NotADirectoryError):
        text, code = "找不到文件或目录，请核对本机路径后重试。", 1
    except (OSError, csv.Error, ValueError, OverflowError) as exc:
        if getattr(exc, "winerror", None) in (123, 206) or getattr(exc, "errno", None) == errno.ENAMETOOLONG:
            text = "路径无效或过长，请检查文件名或改用较短的本机路径。"
        else:
            text = "文件读写失败，请检查导出格式、目录与可用空间。原文件不会被替换。"
        code = 1
    if root is not None:
        try:
            (messagebox.showerror if code else messagebox.showinfo)("离线账单汇总", text)
        finally:
            root.destroy()
    print(text)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
