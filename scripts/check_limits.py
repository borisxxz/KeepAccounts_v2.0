"""Opt-in full-size synthetic acceptance test. Only run trusted local builds."""

import argparse
from collections import defaultdict
from datetime import datetime, timedelta
import hashlib
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import perf_counter
from zipfile import ZipFile

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from check_portable import NAMES, make_samples, require

# Deliberately independent of the application constants and classification code.
SIZE = 20 * 1024 * 1024
START = datetime(2025, 12, 31, 22)
# CSV direction, status, cents, followed by expected sign in the template and handling.
PATTERN = (
    ("收入", "交易成功", 123, 1, "计入", "按账单收支方向"),
    ("支出", "交易成功", 234, -1, "计入", "按账单收支方向"),
    ("支出", "交易关闭", 345, -1, "不计入", "退款、还款、提现或未成交"),
    ("支出", "处理中", 456, 0, "待核对", "交易状态尚未确认"),
)
FORMATS = {
    "微信": ("utf-8", "交易时间,交易类型,交易对方,商品,收/支,金额(元),当前状态,交易单号"),
    "支付宝": ("gb18030", "交易创建时间,交易分类,交易对方,商品名称,收/支,金额（元）,交易状态,交易号"),
}
ROWS_ERROR = "单次最多导入 30,000 行，请分批处理。"
SIZE_ERROR = "单个文件请控制在 20 MiB 以内。"
# Each tuple is (provider, row count, exact byte size or None).
CASES = (
    ("single-below", (("支付宝", 29999, None),), None),
    ("single-at", (("微信", 30000, None),), None),
    ("single-over", (("微信", 30001, None),), ROWS_ERROR),
    ("pair-below", (("微信", 15000, None), ("支付宝", 14999, None)), None),
    ("pair-at", (("支付宝", 15000, None), ("微信", 15000, None)), None),
    ("pair-over", (("微信", 15000, None), ("支付宝", 15001, None)), ROWS_ERROR),
    ("bytes-below", (("微信", 1024, SIZE - 1),), None),
    ("bytes-at", (("支付宝", 1024, SIZE),), None),
    ("bytes-over", (("微信", 1024, SIZE + 1),), SIZE_ERROR),
    ("second-over", (("微信", 1, None), ("支付宝", 1024, SIZE + 1)), SIZE_ERROR),
    ("both-at", (("微信", 15000, SIZE), ("支付宝", 15000, SIZE)), None),
)


def write_bill(path, provider, count, size):
    encoding, labels = FORMATS[provider]
    header = (labels + "\r\n").encode("utf-8-sig" if provider == "微信" else encoding)
    rows = []
    for i in range(count):
        direction, status, cents = PATTERN[i % 4][:3]
        when = START + timedelta(seconds=i)
        left = f"{when},日常,合成{i},项目"
        right = f",{direction},{cents // 100}.{cents % 100:02d},{status},ID-{i}\r\n"
        rows.append((left.encode(encoding), right.encode(encoding)))
    used = len(header) + sum(len(a) + len(b) for a, b in rows)
    padding, extra = divmod((size or used) - used, count)
    require(0 <= padding < 32000, "invalid byte fixture")
    with path.open("xb") as stream:
        stream.write(header)
        for i, (left, right) in enumerate(rows):
            stream.write(left + b"X" * (padding + (i < extra)) + right)
    require(path.stat().st_size == (size or used), "incorrect fixture length")
    return provider, count, padding, extra


def check_rows(book, specs, template):
    first = 3 if template else 2
    detail = book["明细"].iter_rows(min_row=first, max_col=14, values_only=True)
    totals = defaultdict(lambda: [0] * 6)
    pending = []
    number = first
    for provider, count, padding, extra in specs:
        for i in range(count):
            direction, status, cents, sign, action, note = PATTERN[i % 4]
            when = START + timedelta(seconds=i)
            item = "项目" + "X" * (padding + (i < extra))
            counted = int(action == "计入")
            net = cents * sign * counted
            expected = (when, when.month, provider, direction, status, "日常", f"合成{i}", item,
                        cents / 100, sign if template or counted else 0, counted, net / 100)
            tail = (None, None) if template else (action, note)
            require(next(detail, None) == expected + tail, f"detail mismatch at row {number}")
            if action == "待核对":
                pending.append((number, provider, note))
            for key in ((when.strftime("%Y-%m"), provider), ("合计", "全部")):
                sums = totals[key]
                sums[0] += max(net, 0)
                sums[1] += max(-net, 0)
                sums[2] += net
                sums[{"计入": 3, "不计入": 4, "待核对": 5}[action]] += 1
            number += 1
    if template:
        separator = next(detail)
        require(str(separator[0]).startswith("👆导入时间") and separator[1:12] == ("-",) * 11,
                "incorrect separator")
    else:
        expected = [(*key, *(c / 100 for c in sums[:3]), *sums[3:]) for key, sums in sorted(totals.items())]
        require(list(book["按月汇总"].values)[1:] == expected, "monthly or overall totals differ")
        require(list(book["待核对"].values)[1:] == pending, "review references differ")
    require(next(detail, None) is None, "unexpected extra row")
    return totals["合计", "全部"]


def verify(path, specs, template):
    with ZipFile(path) as package:
        require(package.testzip() is None, "ZIP integrity failed")
        if template:
            with ZipFile(template) as original:
                require(package.namelist() == original.namelist() and
                        [n for n in package.namelist() if package.read(n) != original.read(n)]
                        == ["xl/worksheets/sheet2.xml"], "unexpected change outside details")
    book = load_workbook(path, read_only=True)
    try:
        return check_rows(book, specs, template)
    finally:
        book.close()


def signature(path):
    return path.stat().st_mtime_ns, hashlib.sha256(path.read_bytes()).digest()


def invoke(command, root):
    started = perf_counter()
    result = subprocess.run(command, cwd=root, stdin=subprocess.DEVNULL, capture_output=True,
                            timeout=300, encoding="utf-8")
    return result.returncode, result.stdout.strip(), result.stderr, perf_counter() - started


def check_case(root, case, portable):
    label, bills, error = case
    _, _, seed = make_samples(root / "seed")
    files = [root / f"合成{i}.csv" for i in range(len(bills))]
    specs = [write_bill(path, *bill) for path, bill in zip(files, bills)]
    existing = root / "已存在.xlsx"
    existing.write_bytes(b"preserve previous file")
    protected = {p: signature(p) for p in [*files, seed, existing]}
    for mode, name in enumerate(NAMES):
        script = "KeepAccounts_v2.0.py" if mode else "keep_accounts_offline.py"
        program = [portable / name] if portable else [sys.executable, "-B", HERE.parent / script]
        args = [*program, "--utf8", *files]
        if mode:
            args.extend(["--template", seed])
        output = root / f"new-{mode}.xlsx"
        before = set(root.iterdir())
        rc, message, stderr, elapsed = invoke([*args, "-o", output], root)
        require(rc == int(bool(error)) and not stderr, f"exit code or stderr for {label}")
        require(set(root.iterdir()) == (before if error else before | {output}), "unexpected files")
        if error:
            require(message == error, "wrong limit or unsafe diagnostic")
            description = "rejected"
        else:
            sums = verify(output, specs, seed if mode else None)
            included, skipped, pending = sums[3:]
            expected = f"新工作簿已生成。计入 {included} 笔，不计入 {skipped} 笔，待核对 {pending} 笔。"
            if mode:
                expected += " 仅统计本次追加，原账本未改动。请在新副本核对月份、类别和图表范围。"
            require(message == expected, "incorrect receipt")
            description = f"counts={included}/{skipped}/{pending} cents={sums[0]}/{sums[1]}/{sums[2]}"
        conflict = invoke([*args, "-o", existing], root)
        require(conflict[:3] == (1, "目标已存在，请另选新文件名。", ""), "overwrite check failed")
        require(all(signature(p) == old for p, old in protected.items()), "original changed")
        require(not list(root.rglob("*.part")), "temporary file left behind")
        print(f"{label} {program[-1].name} {elapsed:.2f}s {description}", flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--portable", type=Path, help="extracted KeepAccounts directory of your own trusted build")
    args = parser.parse_args()
    portable = args.portable
    if portable:
        portable = portable.resolve(strict=True)
        require(all((portable / name).is_file() for name in NAMES), "missing launchers")
    for case in CASES:
        with TemporaryDirectory(prefix="ka-limits-") as temp:
            check_case(Path(temp), case, portable)
    print(f"PASS: {len(CASES) * len(NAMES)} imports and the same number of output conflicts")


if __name__ == "__main__":
    main()
