"""Boot the Windows portable build. Self-test does not open a window or any files."""

import json
from pathlib import Path
import sys
import tkinter

import keep_accounts_offline as ledger


class PortableWindow(tkinter.Tk):
    """Do not read or run user profile scripts."""

    def readprofile(self, *args):
        pass


def self_test(template_mode, directory):
    from tkinter import filedialog, messagebox
    import openpyxl
    import keep_accounts_template

    # Initialize Tcl without Tk windows or profile scripts, even when invoked
    # outside the frozen build. Verifies the bundled Tcl library can start.
    tcl = PortableWindow(useTk=False)
    steps = ["csv", "template", "output"] if template_mode else ["csv", "output"]

    class CancelDialog:
        def pick(self, stage, value):
            calls.append(stage)
            return "" if stage == stop else value

        def askopenfilenames(self, **options):
            if options.get("initialdir") != str(directory):
                raise RuntimeError("unexpected startup directory")
            return self.pick("csv", ("example.csv",))

        def askopenfilename(self, **options):
            return self.pick("template", "example.xlsx")

        def asksaveasfilename(self, **options):
            return self.pick("output", "copy.xlsx")

    for stop in steps:
        calls = []
        result = ledger.choose(CancelDialog(), template_mode=template_mode, initial_dir=directory)
        if result is not None or calls != steps[:steps.index(stop) + 1]:
            raise RuntimeError("unexpected cancellation sequence")
    return dict(mode="template" if template_mode else "summary", cancellations=len(steps),
                tcl=tcl.eval("info patchlevel"), openpyxl=openpyxl.__version__)


def run():
    exe = Path(sys.executable)
    if exe.name.casefold() not in {"keepaccounts.exe", "keepaccounts-template.exe"}:
        ledger.configure_console()
        print("请恢复程序原名 KeepAccounts.exe 或 KeepAccounts-Template.exe。", file=sys.stderr)
        return 2
    use_template = exe.stem.casefold() == "keepaccounts-template"
    if sys.argv[1:] == ["--self-test"]:
        print(json.dumps(self_test(use_template, exe.parent)))
        return 0
    return ledger.main(template_mode=use_template, initial_dir=exe.parent, window_factory=PortableWindow)


if __name__ == "__main__":
    raise SystemExit(run())
