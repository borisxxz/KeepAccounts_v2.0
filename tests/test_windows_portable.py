"""Portable entry tests. Use synthetic data, no desktop or personal files."""

from contextlib import redirect_stderr, redirect_stdout
import io
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

import keep_accounts_offline as ledger

try:
    from scripts import portable_entry
except ImportError as exc:
    if exc.name not in {"tkinter", "_tkinter"}:
        raise
    portable_entry = None


class PortableInputs(unittest.TestCase):
    def test_reject_non_xml_text_before_writing(self):
        with TemporaryDirectory() as root:
            folder = Path(root)
            path = folder / "synthetic.csv"
            template = folder / "previous.xlsx"
            template.write_bytes(b"must not be opened")
            for char in ("\ufffe", "\uffff"):
                path.write_text("交易时间,收/支,当前状态,交易类型,交易对方,商品,金额\n"
                                f"2026-01-01,支出,支付成功,合成,测试,项{char}目,1.00\n",
                                encoding="utf-8-sig")
                for existing in (template, None):
                    with self.subTest(char=repr(char), has_template=bool(existing)):
                        with self.assertRaisesRegex(ledger.LedgerError, "第 2 行"):
                            ledger.export([path], folder / "new.xlsx", template=existing)
                        self.assertEqual(set(folder.iterdir()), {path, template})
                        self.assertEqual(template.read_bytes(), b"must not be opened")

    def test_picker_uses_explicit_directories(self):
        dialog = Mock()
        source = Path("selected") / "bill.csv"
        dialog.askopenfilenames.return_value = (str(source),)
        dialog.askopenfilename.return_value = "previous.xlsx"
        dialog.asksaveasfilename.return_value = ""
        self.assertIsNone(ledger.choose(dialog, template_mode=True, initial_dir=Path("program")))
        self.assertEqual(dialog.askopenfilenames.call_args.kwargs["initialdir"], "program")
        self.assertEqual(dialog.askopenfilename.call_args.kwargs["initialdir"], "selected")
        self.assertEqual(dialog.asksaveasfilename.call_args.kwargs["initialdir"], "selected")
        self.assertFalse(dialog.asksaveasfilename.call_args.kwargs["confirmoverwrite"])

    def test_success_and_failure_in_legacy_pipe(self):
        for result, code in [([1, 0, 0], 0), (ledger.LedgerError("无效输入"), 1)]:
            with io.TextIOWrapper(io.BytesIO(), encoding="cp1252") as pipe:
                with redirect_stdout(pipe), patch.object(sys, "argv", ["app", "a.csv", "-o", "b.xlsx"]):
                    with patch.object(ledger, "export", side_effect=[result]):
                        self.assertEqual(ledger.main(), code)
                pipe.flush()
                self.assertEqual(pipe.encoding, "cp1252")
                self.assertIn(b"\\u", pipe.buffer.getvalue())

    def test_argument_errors_do_not_echo_values(self):
        with io.TextIOWrapper(io.BytesIO(), encoding="cp1252") as pipe:
            with redirect_stderr(pipe), patch.object(sys, "argv", ["app", "--private-argument"]):
                with self.assertRaises(SystemExit) as error:
                    ledger.main()
            pipe.flush()
            self.assertEqual(error.exception.code, 2)
            self.assertNotIn(b"private-argument", pipe.buffer.getvalue())


@unittest.skipIf(portable_entry is None, "Optional Tk is not installed")
class PortableLauncher(unittest.TestCase):
    def test_route_by_name_only(self):
        for name, mode in [("KeepAccounts.exe", False), ("KEEPACCOUNTS-TEMPLATE.EXE", True)]:
            with patch.object(sys, "executable", str(Path("program") / name)), patch.object(sys, "argv", [name]):
                with patch.object(ledger, "main", return_value=0) as launch:
                    self.assertEqual(portable_entry.run(), 0)
                    launch.assert_called_once_with(template_mode=mode, initial_dir=Path("program"),
                                                   window_factory=portable_entry.PortableWindow)

    def test_unknown_filename_cannot_silently_change_mode(self):
        with patch.object(sys, "executable", "renamed.exe"), redirect_stderr(io.StringIO()):
            with patch.object(ledger, "main") as launch:
                self.assertEqual(portable_entry.run(), 2)
                launch.assert_not_called()

    def test_self_test_simulates_cancellation_without_real_tk_windows(self):
        for mode, expected in [(True, 3), (False, 2)]:
            with patch.object(portable_entry, "PortableWindow") as window, patch.object(ledger, "export") as write:
                probe = portable_entry.self_test(mode, Path("program"))
                self.assertEqual(probe["cancellations"], expected)
                window.assert_called_once_with(useTk=False)
                write.assert_not_called()
