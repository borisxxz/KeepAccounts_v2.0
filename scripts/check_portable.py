"""Checks for a new, locally built, trusted bundle. Never run third-party archives."""

from io import BytesIO
import json
from pathlib import Path
import os
import subprocess
from zipfile import ZipFile

NAMES = ("KeepAccounts.exe", "KeepAccounts-Template.exe")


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


def check_programs(folder, sandbox):
    from openpyxl import Workbook, load_workbook

    sandbox.mkdir()
    source = sandbox / "合成 中文.xlsx"
    csv = sandbox / "合成 中文.csv"
    book = Workbook()
    book.active.title = "明细"
    book.active.append("交易时间 月份 来源 收/支 支付状态 类型 交易对方 商品 金额 逻辑1 逻辑2 乘后金额".split())
    book.create_sheet("自有分类")["B2"] = "保留"
    book.save(source)
    book.close()
    data = ("交易时间,交易类型,交易对方,商品,收/支,金额(元),当前状态\n"
            "2025-02-03 12:34:56,合成测试,合成对方,=2+3,支出,12.34,支付成功\n")
    csv.write_bytes(data.encode("utf-8-sig"))
    original = {src: src.read_bytes() for src in [csv, source]}
    env = {key: os.environ[key] for key in ("SYSTEMROOT", "WINDIR", "COMSPEC") if key in os.environ}
    env["PATH"] = str(Path(env["SYSTEMROOT"]) / "System32")
    for key in ("TEMP", "TMP", "USERPROFILE", "HOME", "APPDATA", "LOCALAPPDATA"):
        env[key] = str(sandbox)
    if hasattr(subprocess, "CREATE_NO_WINDOW"):
        flags = subprocess.CREATE_NO_WINDOW
    else:
        flags = 0

    def run(*args, code=0):
        task = subprocess.run([folder / program, *args], cwd=sandbox, env=env, capture_output=True,
                              stdin=subprocess.DEVNULL, timeout=45, creationflags=flags)
        require(task.returncode == code, f"unexpected {program} exit code {task.returncode}")
        require(b"Traceback" not in task.stderr and b"private-input" not in task.stderr + task.stdout,
                "unexpected error output")
        require(all(p.read_bytes() == raw for p, raw in original.items()), "input changed")
        require(not list(sandbox.glob("*.part")), "temporary output left after operation")
        return task.stdout

    for program, mode, stops in zip(NAMES, ("summary", "template"), (2, 3)):
        proof = json.loads(run("--self-test"))
        require(proof["mode"] == mode and proof["cancellations"] == stops and
                proof["openpyxl"] == "3.1.5" and proof["tcl"].startswith("8.6."), "invalid self-test")
        output = sandbox / (mode + ".xlsx")
        options = ["--template", source] if mode == "template" else []
        if options:
            run(csv, "-o", output, code=1)
            require(not output.exists(), "template launcher accepted missing template")
        run(csv, *options, "-o", output)
        result = load_workbook(BytesIO(output.read_bytes()))
        try:
            page = result["明细"]
            require(page["L2"].value == -12.34 and page["H2"].value == "=2+3" and
                    page["H2"].data_type == "s", "incorrect transaction or cell type")
            if options:
                require(result["自有分类"]["B2"].value == "保留", "lost sheet")
            else:
                require(result["按月汇总"]["E2"].value == -12.34, "incorrect summary")
        finally:
            result.close()
        original[output] = output.read_bytes()
        run(csv, *options, "-o", output, code=1)
        run(csv, *options, "-o", source, code=1)
        run("--private-input", code=2)
        invalid = sandbox / "bad.csv"
        invalid.write_bytes(data.replace("=2+3", "\ufffe").encode("utf-8-sig"))
        rejected = sandbox / "must-not-exist.xlsx"
        run(invalid, *options, "-o", rejected, code=1)
        require(not rejected.exists(), "unexpected output on invalid XML character")
