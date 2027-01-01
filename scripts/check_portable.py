"""Checks for a new, locally built, trusted bundle. Never run third-party archives."""

import csv
from datetime import datetime
from io import BytesIO
import json
import locale
import os
from pathlib import Path
import subprocess
from zipfile import ZipFile

NAMES = ("KeepAccounts.exe", "KeepAccounts-Template.exe")

# CSV fields followed by the expected J:L in the template. Keep these values
# independent of the application's parser and accounting rules.
SAMPLE_ROWS = (
    ("微信", "2025-12-31 23:59:58", "消费", "甲店", "=2+3", "支出", 12.34, "支付成功", -1, 1, -12.34),
    ("微信", "2026-01-01 00:00:01", "转账", "甲", "入账", "收入", 100.50, "收款成功", 1, 1, 100.50),
    ("微信", "2026-01-02", "消费", "乙店", "已退商品", "支出", 6, "已全额退款", -1, 0, 0),
    ("微信", "2026-01-03", "消费", "丙店", "待确认", "支出", 1, "处理中", 0, 0, 0),
    ("支付宝", "2025-12-30", "投资理财", "合成基金", "基金买入", "支出", 20, "交易成功", -1, 1, -20),
    ("支付宝", "2026-01-02", "基金", "合成基金", "基金卖出", "收入", 15.20, "交易成功", 1, 1, 15.20),
    ("支付宝", "2026-01-03", "基金", "合成基金", "买入", "收入", 8.99, "交易成功", 0, 0, 0),
    ("支付宝", "2026-01-04", "餐饮", "丁店", "餐费", "支出", 3.25, "交易成功", -1, 1, -3.25),
)


def require(ok, description):
    if not ok:
        raise RuntimeError(description)


def check_files(folder, private_roots):
    from PyInstaller.archive.readers import CArchiveReader

    markers = []
    for root in private_roots:
        if root and Path(root).is_absolute() and len(Path(root).parts) > 1:
            for value in (str(root), Path(root).as_posix()):
                markers.extend(value.encode(enc).lower() for enc in ("utf-8", "utf-16-le"))

    def inspect(data):
        lower = data.lower()
        require(not any(marker in lower for marker in markers), "local input path detected in application")

    def safe_name(name):
        path = Path(name)
        require(not path.is_absolute() and ".." not in path.parts, "non-local member name")
        require(path.suffix.lower() not in {
            ".csv", ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods", ".db", ".sqlite", ".sqlite3",
            ".env", ".ini", ".log", ".pem", ".key", ".pfx", ".p12", ".part", ".spec", ".py",
        } and not path.name.startswith("."), "unexpected file type")

    expected = {"_internal", "licenses", "README.md", "OFFLINE.md", "WINDOWS.md", *NAMES}
    require({p.name for p in folder.iterdir()} == expected, "unexpected files in program folder")
    for path in folder.rglob("*"):
        require(not path.is_symlink() and not path.is_junction(), "link in portable folder")
        name = path.relative_to(folder).as_posix()
        safe_name(name)
        if path.is_dir():
            continue
        inspect(path.read_bytes())
        if path.suffix.lower() == ".zip":
            require(path.name == "base_library.zip", "unexpected nested ZIP")
            with ZipFile(path) as library:
                for member in library.namelist():
                    safe_name(member)
                    inspect(library.read(member))

    require((folder / NAMES[0]).read_bytes() == (folder / NAMES[1]).read_bytes(),
            "launchers must have the same loader")
    archive = CArchiveReader(str(folder / NAMES[0]))
    modules = set()
    for name in archive.toc:
        safe_name(name)
        if name.endswith(".pyz"):
            pyz = archive.open_embedded_archive(name)
            for module in pyz.toc:
                modules.add(module)
                inspect(pyz.extract(module, raw=True) or b"")
        else:
            inspect(archive.extract(name))
    require({"keep_accounts_offline", "keep_accounts_template", "openpyxl", "tkinter"} <= modules,
            "required Python modules missing")
    return len(modules)


def make_samples(sandbox):
    """Create only synthetic files in a new directory, never reuse an existing one."""
    from openpyxl import Workbook
    from openpyxl.worksheet.datavalidation import DataValidation

    sandbox.mkdir()
    wechat, alipay = sandbox / "01 微信.csv", sandbox / "02 支付宝.csv"
    for path, provider, encoding, header in (
        (wechat, "微信", "utf-8-sig", "交易时间 交易类型 交易对方 商品 收/支 金额(元) 当前状态"),
        (alipay, "支付宝", "gb18030", "交易创建时间 交易分类 交易对方 商品名称 收/支 金额（元） 交易状态"),
    ):
        with path.open("x", newline="", encoding=encoding) as stream:
            writer = csv.writer(stream)
            writer.writerow(header.split())
            writer.writerows(row[1:8] for row in SAMPLE_ROWS if row[0] == provider)

    source = sandbox / "上期 模板.xlsx"
    book = Workbook()
    book.active.title = "自有分类"
    book.active["B2"] = "保留"
    detail = book.create_sheet("明细")
    detail.column_dimensions["A"].width = 24
    for key in ("I", "L"):
        detail.column_dimensions[key].width = 21
    detail.append("交易时间 月份 来源 收/支 支付状态 类型 交易对方 商品 金额 逻辑1 逻辑2 乘后金额 一级分类 二级分类".split())
    detail.append([datetime(2025, 11, 1), 11, "微信", "支出", "支付成功", "消费", "旧店", "旧项目",
                   90, -1, 1, "=I2*J2*K2", "生活", "手工"])
    for key in ("I2", "L2"):
        detail[key].number_format = "#,##0.00"
    validation = DataValidation(type="list", formula1='"生活,其他"')
    detail.add_data_validation(validation)
    validation.add("M2:M100")
    try:
        with source.open("xb") as stream:
            book.save(stream)
    finally:
        book.close()
    return wechat, alipay, source


def check_template_copy(template, output, page):
    from xml.etree import ElementTree

    last = 3 + len(SAMPLE_ROWS)
    require(page.max_row == last and page.max_column == 14, "unexpected template size")
    require(str(page[f"A{last}"].value).startswith("👆导入时间：") and
            all(c.value == "-" for c in page[last][1:12]), "missing import separator")

    # Only the dimension and the appended rows may change in the sample's second sheet.
    with ZipFile(template) as old, ZipFile(output) as new:
        part = "xl/worksheets/sheet2.xml"
        require(old.namelist() == new.namelist() and
                all(old.read(n) == new.read(n) for n in old.namelist() if n != part),
                "changed unrelated workbook parts")
        before, end = old.read(part).split(b"</sheetData>")
        updated = new.read(part)
        prefix = before.replace(b'ref="A1:N2"', f'ref="A1:N{last}"'.encode())
        require(updated.startswith(prefix) and updated.endswith(b"</sheetData>" + end),
                "changed old rows or validation rules")
        rows = ElementTree.fromstring(updated).find("{*}sheetData")
        require(len(rows) == last, "unexpected number of XML rows")
        for i, row in enumerate(rows[2:], 3):
            require([cell.get("r") for cell in row] == [f"{col}{i}" for col in "ABCDEFGHIJKL"],
                    f"expected only columns A:L in appended row {i}")


def check_summary(result):
    require(result.sheetnames == ["明细", "按月汇总", "待核对"] and
            result["明细"].max_row == 1 + len(SAMPLE_ROWS), "unexpected summary layout")
    require(list(result["按月汇总"].values)[1:] == [
        ("2025-12", "微信", 0, 12.34, -12.34, 1, 0, 0),
        ("2025-12", "支付宝", 0, 20, -20, 1, 0, 0),
        ("2026-01", "微信", 100.50, 0, 100.50, 1, 1, 1),
        ("2026-01", "支付宝", 15.20, 3.25, 11.95, 2, 0, 1),
        ("合计", "全部", 115.70, 35.59, 80.11, 5, 1, 2),
    ], "incorrect monthly summary or total")
    require(list(result["待核对"].values)[1:] == [
        (5, "微信", "交易状态尚未确认"),
        (8, "支付宝", "理财动作未明确或与收支方向冲突"),
    ], "incorrect review rows")


def check_result(output, template=None):
    """Check a two-file import, with the WeChat sample selected first."""
    from openpyxl import load_workbook

    result = load_workbook(BytesIO(output.read_bytes()))
    try:
        page = result["明细"]
        if template is None:
            check_summary(result)
            start = 2
        else:
            check_template_copy(template, output, page)
            start = 3
        for i, row in enumerate(SAMPLE_ROWS, start):
            provider, when, category, partner, item, direction, amount, status, sign, flag, net = row
            moment = datetime.fromisoformat(when)
            # Only the template preserves the direction of an excluded refund in J.
            expected = (moment, moment.month, provider, direction, status, category, partner, item, amount,
                        sign if template is not None or flag else 0, flag, net)
            require(tuple(c.value for c in page[i][:12]) == expected, f"incorrect transaction in row {i}")
            require(page[f"A{i}"].number_format == "yyyy-mm-dd h:mm:ss",
                    f"missing date and time format in row {i}")
            require(page[f"H{i}"].data_type == "s", "expected a literal description")
    finally:
        result.close()


def check_programs(folder, sandbox):
    wechat, alipay, source = make_samples(sandbox)
    invalid = sandbox / "bad.csv"
    invalid.write_bytes(wechat.read_bytes().replace(b"=2+3", "\ufffe".encode()))
    dash_csv = sandbox / "-oprivate-input（𠮷）.CSV"
    dash_csv.write_bytes(wechat.read_bytes())
    original = {src: src.read_bytes() for src in (wechat, alipay, source, invalid, dash_csv)}
    env = {key: os.environ[key] for key in ("SYSTEMROOT", "WINDIR", "COMSPEC") if key in os.environ}
    env["PATH"] = str(Path(env["SYSTEMROOT"]) / "System32")
    for key in ("TEMP", "TMP", "USERPROFILE", "HOME", "APPDATA", "LOCALAPPDATA"):
        env[key] = str(sandbox)
    if hasattr(subprocess, "CREATE_NO_WINDOW"):
        flags = subprocess.CREATE_NO_WINDOW
    else:
        flags = 0

    def run(*args, code=0, created=None, message=None):
        task = subprocess.run([folder / program, *args], cwd=sandbox, env=env, capture_output=True,
                              stdin=subprocess.DEVNULL, timeout=45, creationflags=flags)
        require(task.returncode == code, f"unexpected {program} exit code {task.returncode}")
        data, other = (task.stderr, task.stdout) if code == 2 else (task.stdout, task.stderr)
        require(data and not other and b"Traceback" not in data and b"private-input" not in data,
                f"unexpected {program} output stream")
        if message is not None:
            encoding = "utf-8" if "--utf8" in args else locale.getencoding()
            require(data == (message + os.linesep).encode(encoding, errors="backslashreplace"),
                    f"unexpected {program} message or encoding ({encoding}, exit {code})")
        require(all(p.read_bytes() == raw for p, raw in original.items()), "input changed")
        expected = set(original)
        if created is not None:
            expected.add(created)
        require(set(sandbox.iterdir()) == expected, "unexpected files or missing output")
        return data

    for program, mode, stops in zip(NAMES, ("summary", "template"), (2, 3)):
        proof = json.loads(run("--self-test"))
        require(proof["mode"] == mode and proof["cancellations"] == stops and
                proof["openpyxl"] == "3.1.5" and proof["tcl"].startswith("8.6."), "invalid self-test")
        help_text = run("--utf8", "--help").decode("utf-8")
        require("--utf8" in help_text and "合并本地导出的账单" in help_text, "invalid UTF-8 help")
        options = ["--template", source] if mode == "template" else []
        status = "新工作簿已生成。计入 5 笔，不计入 1 笔，待核对 2 笔。"
        if options:
            status += " 仅统计本次追加，原账本未改动。请在新副本核对月份、类别和图表范围。"
            run(wechat, "-o", sandbox / "no-template.xlsx", code=1,
                message="模板入口还须给出 --template 指定只读源数据账本。")
        for switches, suffix in (([], ""), (["--utf8"], "-utf8")):
            output = sandbox / (mode + suffix + ".xlsx")
            args = [*switches, wechat, alipay, *options, "-o", output]
            run(*args, created=output, message=status)
            check_result(output, source if options else None)
            original[output] = output.read_bytes()
            run(*args, code=1, message="目标已存在，请另选新文件名。")
            run("--private-input", *switches, code=2, message="命令行参数有误，请用 --help 查看用法。")
        run(wechat, alipay, *options, "-o", source, code=1, message="目标已存在，请另选新文件名。")
        rejected = sandbox / "must-not-exist.xlsx"
        run("--utf8", invalid, *options, "-o", rejected, code=1,
            message="微信第 2 行格式异常，请检查日期、金额和列数。")
        run("--utf8", wechat, *options, "-o", sandbox / "missing" / rejected.name, code=1,
            message="保存目录不存在或无法访问，请选择已有的本机目录。")
        run("--utf8", wechat, *options, "-o", str(rejected) + os.sep, code=1,
            message="路径必须以文件名结尾，请检查末尾的目录分隔符。")
        # A bare -o… CSV must not disappear into a duplicate output option.
        run("--utf8", dash_csv.name, alipay.name, *options, "-o", rejected, code=2,
            message="输出路径和模板各只能指定一次。文件名以 - 开头时，请使用完整路径。")
        output = sandbox / f"-结果 ({mode}) 𠮷.xlsx"
        run("--utf8", *options, "-o", output, "--", dash_csv.name, alipay.name, created=output, message=status)
        check_result(output, source if options else None)
        original[output] = output.read_bytes()
