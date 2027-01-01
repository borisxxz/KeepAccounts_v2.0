"""Opt-in four-year history test. Uses only new synthetic data and trusted local builds."""

import argparse
from calendar import monthrange
from collections import defaultdict
import csv
from datetime import datetime
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from check_limits import FORMATS, invoke, signature
from check_portable import NAMES, make_samples, require

# 2025-12 to 2029-11, starting just after the seed ledger. Includes 2028-02-29.
MONTHS = 48
DUPLICATE = "模板中有与本次相似的明细，无法排除重复。请缩小导入范围。"


def month_rows(index, provider):
    year, m = divmod(2025 * 12 + 11 + index, 12)
    month = m + 1
    for day in range(1, monthrange(year, month)[1] + 1):
        start = datetime(year, month, day)
        end = start.replace(hour=23, minute=59, second=59)
        cents = 1000 + 100 * index + day
        # Date, type, direction, status, cents, item, expected template J and K.
        if provider == "微信":
            cases = ((start, "转账", "收入", "收款成功", cents * 3, "=2+3", 1, 1),
                     (start.replace(hour=8), "消费", "支出", "支付成功", cents, "早餐,豆浆", -1, 1),
                     (end.replace(hour=18), "消费", "支出", "已全额退款", 101, "退货", -1, 0),
                     (end, "消费", "支出", "处理中", 125, "月末_x0041_", 0, 0))
        else:
            cases = ((start, "基金", "收入", "交易成功", cents, "现金分红", 1, 1),
                     (start.replace(hour=9), "投资理财", "支出", "交易成功", cents * 2, "买入", -1, 1),
                     (end.replace(hour=17), "日常", "", "交易关闭", 14, "取消", None, 0),
                     (end, "理财", "收入", "交易成功", 60, "买入", 0, 0))
        for n, (when, kind, direction, status, price, item, sign, flag) in enumerate(cases):
            serial = f"SYN-{index}-{day}-{n}"  # Deliberately shared between providers.
            partner = "合成商户𠮷"
            row = (str(when), kind, partner, item, direction, f"{price // 100}.{price % 100:02}", status, serial)
            expected = (when, month, provider, direction or None, status, kind, partner, item,
                        price, sign, flag, (sign or 0) * flag * price)
            yield row, expected


def write_bill(path, provider, data, encoding):
    with path.open("x", encoding=encoding, newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(FORMATS[provider][1].split(","))
        writer.writerows(record for record, _ in data)
        if provider == "支付宝":
            writer.writerow([f"共 {len(data)} 笔记录"])
    return path


def run_import(command, bills, dest, template=None, *, overlap=False):
    files = set(dest.parent.iterdir())
    require(dest not in files, "output already exists before test")
    args = [*command, "--utf8", *bills, "-o", dest]
    inputs = {p: signature(p) for p in bills}
    if template:
        args.extend(["--template", template])
        inputs[template] = signature(template)
    code, text, err, _ = invoke(args, dest.parent)
    require(code == int(overlap) and not err, f"unexpected exit for {dest.name} overlap={overlap}")
    require(set(dest.parent.iterdir()) == (files if overlap else files | {dest}), "missing or extra output")
    require(all(signature(p) == sig for p, sig in inputs.items()), "a source changed")
    if overlap:
        require(text == DUPLICATE, "wrong reason for rejecting overlap")
    return text


def check_append(original, result, last, added):
    # Compare all previous rows byte-for-byte, including earlier separators.
    part = "xl/worksheets/sheet2.xml"
    with ZipFile(original) as src, ZipFile(result) as new:
        require(src.namelist() == new.namelist() and new.testzip() is None, "package structure")
        require(all(src.read(n) == new.read(n) for n in src.namelist() if n != part), "unrelated part changed")
        prefix, suffix = src.read(part).split(b"</sheetData>")
        old_ref = f'ref="A1:N{last}"'.encode()
        require(old_ref in prefix, "old dimension missing")
        last += added + 1
        updated = new.read(part)
        require(updated.startswith(prefix.replace(old_ref, f'ref="A1:N{last}"'.encode(), 1)) and
                updated.endswith(b"</sheetData>" + suffix), "old rows, columns or rules changed")
        return last


def check_workbook(path, batches, *, summary=False, escaped=False):
    book = load_workbook(path, read_only=True)
    try:
        start = 2 if summary else 3
        rows = book["明细"].iter_rows(min_row=start, max_col=14)
        totals = defaultdict(lambda: [0] * 6)
        reviews = []
        number = start
        for batch in batches:
            for _, expected in batch:
                when, _, provider = expected[:3]
                price, sign, flag, net = expected[8:]
                action = "计入" if flag else "待核对" if sign == 0 else "不计入"
                row = next(rows)
                actual = tuple(cell.value for cell in row)
                item = expected[7]
                if escaped:
                    item = item.replace("_x0041_", "_x005F_x0041_")
                logic = 0 if summary and not flag else sign
                want = (*expected[:7], item, price / 100, logic, flag, net / 100)
                require(actual[:12] == want and row[7].data_type == "s", f"wrong detail at row {number}")
                if summary:
                    require(actual[12] == action, "unexpected action")
                    if action == "待核对":
                        reviews.append((number, provider))
                else:
                    require(actual[12:] == (None, None), "unexpected classification")
                for key in ((when.strftime("%Y-%m"), provider), ("合计", "全部")):
                    sums = totals[key]
                    sums[0] += max(0, net)
                    sums[1] += max(0, -net)
                    sums[2] += net
                    sums[{"计入": 3, "不计入": 4, "待核对": 5}[action]] += 1
                number += 1
            if not summary:
                marker = tuple(cell.value for cell in next(rows))
                require(str(marker[0]).startswith("👆导入时间") and marker[1:] == ("-",) * 11 + (None, None),
                        "incorrect separator")
                number += 1
        require(next(rows, None) is None, "unexpected rows")
        if summary:
            groups = [(*key, *(c / 100 for c in s[:3]), *s[3:]) for key, s in sorted(totals.items())]
            require(list(book["按月汇总"].values)[1:] == groups, "month split or total mismatch")
            require([r[:2] for r in list(book["待核对"].values)[1:]] == reviews, "wrong review positions")
        return totals["合计", "全部"]
    finally:
        book.close()


def check_history(root, portable):
    if portable:
        commands = [[portable / name] for name in NAMES]
    else:
        commands = [[sys.executable, "-B", HERE.parent / name]
                    for name in ("keep_accounts_offline.py", "KeepAccounts_v2.0.py")]
    previous = make_samples(root / "seed")[-1]
    saved = {previous: signature(previous)}
    last = 2
    history = []
    full = {s: [] for s in FORMATS}
    for i in range(MONTHS):
        dest = root / f"{i}.xlsx"
        bills, batch = [], []
        order = list(FORMATS) if i % 2 == 0 else list(reversed(FORMATS))
        for j, source in enumerate(order):
            data = list(month_rows(i, source))
            if i % 3 == 0:
                data.reverse()
            encoding = ("utf-8-sig", "gb18030", "utf-8")[(i + j) % 3]
            bills.append(write_bill(root / f"{i}-{source}.csv", source, data, encoding))
            if i and j:
                # Only the final row of the second file overlaps. Retry at the same path.
                prior = full[source][0 if i % 4 == 0 or i == MONTHS - 1 else -1]
                bad = write_bill(root / f"{i}-overlap.csv", source, [*data, prior], encoding)
                run_import(commands[1], [bills[0], bad], dest, previous, overlap=True)
            full[source].extend(data)
            batch.extend(data)
        receipt = run_import(commands[1], bills, dest, previous)
        days = len(batch) // 8
        require(f"计入 {4 * days} 笔，不计入 {2 * days} 笔，待核对 {2 * days} 笔。" in receipt, "monthly counts")
        last = check_append(previous, dest, last, len(batch))
        history.append(batch)
        saved[dest] = signature(dest)
        previous = dest
        if (i + 1) % 12 == 0:
            print(f"{i + 1} imports, last row {last}, {i} overlaps rejected", flush=True)

    bills = []
    for source, data in full.items():
        bill = write_bill(root / (source + ".csv"), source, data, "utf-8-sig")
        bills.append(bill)
        run_import(commands[1], [bill], root / "repeat.xlsx", previous, overlap=True)
    summary = root / "all.xlsx"
    notice = run_import(commands[0], bills, summary)
    require("计入 5844 笔，不计入 2922 笔，待核对 2922 笔。" in notice, "summary counts")
    appended = check_workbook(previous, history)
    escaped = not portable and not hasattr(CellRichText, "to_tree")
    combined = check_workbook(summary, full.values(), summary=True, escaped=escaped)
    # Each day credits 4 * cents and debits 3 * cents. The seed row and the
    # 48 separator rows do not belong in the balance of this four-year batch.
    require(appended == combined == [19674324, 14755743, 4918581, 5844, 2922, 2922] and last == 11738,
            "unexpected totals or row count")
    require(all(signature(p) == sig for p, sig in saved.items()), "old workbook changed")
    require(not list(root.rglob("*.part")), "leftover data")
    print("PASS 48 months, 49 rejections and 96 monthly groups. Cents and counts:", combined)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--portable", type=Path, help="extracted folder of your own trusted local build")
    args = parser.parse_args()
    folder = args.portable.resolve(strict=True) if args.portable else None
    if folder:
        require(all((folder / name).is_file() for name in NAMES), "missing launchers")
    with TemporaryDirectory(prefix="ka-history-") as temp:
        check_history(Path(temp), folder)


if __name__ == "__main__":
    main()
