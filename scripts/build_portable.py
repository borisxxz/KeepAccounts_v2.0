"""Build and verify a private Windows x64 ZIP with installed, pinned tools only."""
from __future__ import annotations

import argparse
import hashlib
from importlib import metadata
import os
from pathlib import Path
import platform
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(HERE))
from check_portable import NAMES, check_files, check_programs, require

NAME = "KeepAccounts"
SOURCES = (ROOT / "keep_accounts_offline.py", ROOT / "keep_accounts_template.py", HERE / "portable_entry.py")
DOCUMENTS = ("README.md", "OFFLINE.md", "WINDOWS.md")
EPOCH = "1767225600"


def verify_tools():
    require(sys.platform == "win32" and platform.machine().upper() == "AMD64" and
            sys.version_info[:3] == (3, 14, 3) and sys.maxsize > 2**32 and
            sys.implementation.name == "cpython", "use CPython 3.14.3 Windows x64")
    require(sys.prefix != sys.base_prefix and sys.flags.isolated, "use a private venv and python -I")
    requested = dict(row.split("==") for row in (HERE / "windows-build.txt").read_text("utf-8").splitlines()
                     if row and not row.startswith("#"))
    for name, version in requested.items():
        dist = metadata.distribution(name)
        require(dist.version == version and Path(dist.locate_file("")).resolve().is_relative_to(
            Path(sys.prefix).resolve()), f"missing or unexpected {name}")
    installed = {item.metadata["Name"].lower().replace("_", "-")
                 for item in metadata.distributions(path=[str(Path(sys.prefix) / "Lib/site-packages")])}
    require(not installed - requested.keys() - {"pip", "wheel"}, "use a clean venv with only the pinned tools")


def copy_licenses(folder):
    target = folder / "licenses"
    target.mkdir()
    base = Path(sys.base_prefix)
    shutil.copyfile(base / "LICENSE.txt", target / "CPython.txt")
    shutil.copyfile(base / "tcl/tk8.6/license.terms", target / "Tk.txt")
    for package, suffix in [
        ("openpyxl", "LICENCE.rst"), ("et_xmlfile", "LICENCE.rst"),
        ("et_xmlfile", "LICENCE.python"), ("pyinstaller", "COPYING.txt"),
    ]:
        dist = metadata.distribution(package)
        matches = [f for f in dist.files if f.name == suffix and f.parts[0].endswith(".dist-info")]
        require(len(matches) == 1, "missing dependency license")
        shutil.copyfile(dist.locate_file(matches[0]), target / f"{package}-{suffix}")


def package_files(folder, destination):
    with ZipFile(destination, "x") as out:
        for path in sorted(file for file in folder.rglob("*") if file.is_file()):
            entry = ZipInfo(path.relative_to(folder.parent).as_posix(), (2026, 1, 1, 0, 0, 0))
            entry.create_system = 0
            entry.external_attr = 0x20
            out.writestr(entry, path.read_bytes(), compress_type=ZIP_DEFLATED, compresslevel=9)
    with ZipFile(destination) as saved:
        require(saved.testzip() is None, "invalid ZIP member")
        # The archive was created immediately above from already screened local files.
        saved.extractall(destination.parent / "smoke")
    return destination.parent / "smoke" / NAME


def build(dest):
    verify_tools()
    require(dest.suffix.lower() == ".zip" and dest.parent.is_dir() and not os.path.lexists(dest)
            and not os.path.isreserved(dest.name), "choose a new local .zip in an existing folder")
    with TemporaryDirectory(dir=dest.parent, prefix="ka-") as scratch:
        stage = Path(scratch)
        # Run PyInstaller only on this allowlist. Never walk the source repository.
        source = stage / "src"
        source.mkdir()
        for path in SOURCES:
            shutil.copyfile(path, source / path.name)
        env = {key: value for key, value in os.environ.items()
               if not key.upper().startswith(("PYTHON", "PYI_", "PYINSTALLER", "TCL_", "TK_"))}
        env.update(PYTHONHASHSEED="0", SOURCE_DATE_EPOCH=EPOCH,
                   PYINSTALLER_CONFIG_DIR=str(stage / "cache"),
                   PYTHONDONTWRITEBYTECODE="1", TMP=scratch, TEMP=scratch)
        command = [
            sys.executable, "-s", "-B", "-m", "PyInstaller", "--onedir", "--console",
            "--hide-console", "hide-early", "--noupx", "--log-level", "WARN", "--name", NAME,
            "--distpath", str(stage / "dist"), "--workpath", str(stage / "build"),
            "--specpath", str(stage), "--exclude-module", "pytest", "--exclude-module", "numpy",
            "--exclude-module", "pandas", "--exclude-module", "lxml", "portable_entry.py",
        ]
        subprocess.run(command, check=True, cwd=source, env=env)
        folder = stage / "dist" / NAME
        # Same reviewed loader, two entry names, one set of runtime dependencies.
        shutil.copyfile(folder / NAMES[0], folder / NAMES[1])
        for filename in DOCUMENTS:
            shutil.copyfile(ROOT / filename, folder / filename)
        copy_licenses(folder)
        private = [ROOT, stage, Path(sys.prefix), os.environ.get("USERPROFILE"), os.environ.get("APPDATA")]
        modules = check_files(folder, private)
        archive = stage / "portable.zip"
        program_dir = package_files(folder, archive)
        check_programs(program_dir, stage / "synthetic")
        with archive.open("rb") as handle:
            digest = hashlib.file_digest(handle, "sha256").hexdigest()
        os.rename(archive, dest)  # Win32 refuses destinations created after preflight.
        print(f"Verified two launchers, {modules} modules and isolated receipts. SHA256 {digest}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    require(not str(args.output).startswith(("//", "\\\\")), "choose a local path")
    build(args.output.absolute())


if __name__ == "__main__":
    main()
