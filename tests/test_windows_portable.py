"""Portable entry tests. Use synthetic data, no desktop or personal files."""

from contextlib import redirect_stderr, redirect_stdout
import errno
import io
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

import keep_accounts_offline as ledger
from scripts import check_portable

try:
    from scripts import portable_entry
except ImportError as exc:
    if exc.name not in {"tkinter", "_tkinter"}:
        raise
    portable_entry = None


class SampleFiles(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name) / "合成 𠮷（账单）"
        self.wechat, self.alipay, self.template = check_portable.make_samples(self.folder)
        self.output = self.folder / "本期 结果.xlsx"

    def snapshot(self):
        return {p: p.read_bytes() for p in self.folder.iterdir()}


class LocalPaths(SampleFiles):
    def test_directory_syntax_is_not_silently_treated_as_a_file(self):
        original = self.snapshot()
        paths = (self.wechat, self.output, self.template)
        for ending in sorted({"/", "/.", os.sep}):
            for path in paths:
                with self.subTest(path=path.name, ending=ending):
                    bill, dest, template = (str(p) + ending if p == path else p for p in paths)
                    with self.assertRaisesRegex(ledger.LedgerError, "以文件名结尾"):
                        ledger.export([bill, self.alipay], dest, template=template)
                    self.assertEqual(self.snapshot(), original)

    def test_output_parent_must_be_an_existing_directory(self):
        original = self.snapshot()
        for parent in (self.folder / "private-missing", self.wechat):
            for template in (None, self.template):
                with self.subTest(parent=parent.name, template=bool(template)):
                    with self.assertRaisesRegex(ledger.LedgerError, "保存目录"):
                        ledger.export([self.wechat], parent / "新结果.xlsx", template=template)
                    self.assertEqual(self.snapshot(), original)

    def test_missing_csv_or_template_keeps_paths_private_and_cleans_up(self):
        original = self.snapshot()
        for args in ([self.folder / "private.csv"], [self.wechat, "--template", self.folder / "private.xlsx"]):
            argv = ["app", *map(str, args), "-o", str(self.output)]
            with (
                self.subTest(args=args), patch.object(sys, "argv", argv),
                redirect_stdout(io.StringIO()) as out, redirect_stderr(io.StringIO()) as err,
            ):
                self.assertEqual(ledger.main(), 1)
                self.assertEqual(out.getvalue(), "找不到文件或目录，请核对本机路径后重试。\n")
                self.assertEqual(err.getvalue(), "")
                self.assertEqual(self.snapshot(), original)

    def test_hyphenated_unicode_paths_import_both_csvs(self):
        scripts = Path(ledger.__file__).resolve().parent
        wx = self.wechat.rename(self.folder / "-o微信(𠮷).CSV")
        ali = self.alipay.rename(self.folder / "-支付宝（𠀀）.csv")
        source = self.template.rename(self.folder / "-模板 (上期).xlsx")
        original = self.snapshot()
        for script, template in (("keep_accounts_offline.py", None), ("KeepAccounts_v2.0.py", source)):
            options = ["--template", "." + os.sep + source.name] if template else []
            for stop in (False, True):
                with self.subTest(script=script, stop=stop):
                    out = self.folder / f"-结果 𠮷（{script} {stop}）.xlsx"
                    names = ["--", wx.name, ali.name] if stop else ["." + os.sep + p.name for p in (wx, ali)]
                    task = subprocess.run(
                        [sys.executable, "-B", str(scripts / script), "--utf8", *options,
                         "-o", "." + os.sep + out.name, *names],
                        cwd=self.folder, capture_output=True, timeout=30)
                    self.assertEqual((task.returncode, task.stderr), (0, b""))
                    self.assertIn("计入 5 笔，不计入 1 笔，待核对 2 笔。", task.stdout.decode())
                    check_portable.check_result(out, template)
                    original[out] = out.read_bytes()
                    self.assertEqual(self.snapshot(), original)

    def test_deep_local_paths_when_supported(self):
        deep = self.folder.joinpath(*(["子目录" * 22] * 4))
        try:
            deep.mkdir(parents=True)
            untouched = deep / "其他任务的临时文件.part"
            untouched.write_bytes(b"keep")
        except OSError as exc:
            if getattr(exc, "winerror", None) in (3, 123, 206) or exc.errno == errno.ENAMETOOLONG:
                self.skipTest("Host cannot create long local paths")
            raise
        wx, ali, source = check_portable.make_samples(deep / "本月")
        originals = {p: p.read_bytes() for p in (wx, ali, source, untouched)}
        for name, template in (("合并", None), ("副本", source)):
            output = deep / f"本期（{name}）.xlsx"
            ledger.export([wx, ali], output, template=template)
            check_portable.check_result(output, template)
            originals[output] = output.read_bytes()
        self.assertEqual({p: p.read_bytes() for p in deep.rglob("*") if p.is_file()}, originals)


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


class CommandOutput(unittest.TestCase):
    def invoke(self, *args, stdout_is_console=False):
        with (
            io.TextIOWrapper(io.BytesIO(), encoding="gbk", newline="\n") as out,
            io.TextIOWrapper(io.BytesIO(), encoding="cp1252", newline="\n") as err,
            patch.object(out, "isatty", return_value=stdout_is_console),
            redirect_stdout(out), redirect_stderr(err),
            patch.object(sys, "argv", ["app", *args]),
        ):
            try:
                code = ledger.main(window_factory=Mock(side_effect=AssertionError("unexpected GUI")))
            except SystemExit as exc:
                code = exc.code
            out.flush()
            err.flush()
            return code, out.buffer.getvalue(), err.buffer.getvalue()

    def test_utf8_status_and_legacy_output(self):
        status = "新工作簿已生成。计入 1 笔，不计入 0 笔，待核对 0 笔。\n"
        args = ("private.csv", "-o", "private.xlsx")
        with patch.object(ledger, "export", return_value=(1, 0, 0)):
            self.assertEqual(self.invoke(*args), (0, status.encode("gbk"), b""))
            self.assertEqual(self.invoke("--utf8", *args), (0, status.encode(), b""))
            self.assertEqual(self.invoke(*args, "--utf8", stdout_is_console=True), (0, status.encode("gbk"), b""))
        with patch.object(ledger, "export", side_effect=FileExistsError("private.xlsx")):
            self.assertEqual(self.invoke(*args, "--utf8"), (1, "目标已存在，请另选新文件名。\n".encode(), b""))

    def test_utf8_help_and_syntax_errors_before_parsing_completes(self):
        code, out, err = self.invoke("--help", "--utf8")
        self.assertEqual((code, err), (0, b""))
        self.assertIn("合并本地导出的账单", out.decode("utf-8"))
        self.assertIn(b"--utf8", out)
        for args in [("--private-argument", "--utf8"), ("--utf8", "private.csv", "-o")]:
            with self.subTest(args=args):
                self.assertEqual(self.invoke(*args, stdout_is_console=True),
                                 (2, b"", "命令行参数有误，请用 --help 查看用法。\n".encode()))

    def test_utf8_alone_never_opens_a_picker(self):
        self.assertEqual(self.invoke("--utf8"), (1, "命令行必须同时给出 CSV 和 -o 新文件路径。\n".encode(), b""))

    def test_empty_path_arguments_do_not_open_a_picker(self):
        for args in (("-o", ""), ("--template", ""), ("--",)):
            with self.subTest(args=args):
                self.assertEqual(self.invoke(*args),
                                 (1, "命令行必须同时给出 CSV 和 -o 新文件路径。\n".encode("gbk"), b""))

    def test_utf8_after_option_terminator_is_a_filename(self):
        with patch.object(ledger, "export", side_effect=ledger.LedgerError("无效输入")) as write:
            self.assertEqual(self.invoke("-o", "copy.xlsx", "--", "--utf8"), (1, "无效输入\n".encode("gbk"), b""))
        write.assert_called_once_with(["--utf8"], "copy.xlsx", template=None)

    def test_duplicate_path_options_cannot_drop_a_csv_or_replace_a_template(self):
        message = "输出路径和模板各只能指定一次。文件名以 - 开头时，请使用完整路径。\n"
        with patch.object(ledger, "export", return_value=(1, 0, 0)) as write:
            for args in (
                ["-o私人账单.csv", "second.csv", "-o", "out.xlsx"],
                ["-o", "out.xlsx", "second.csv", "-o私人账单.csv"],
                ["first.csv", "--output=one.xlsx", "-o", "two.xlsx"],
                ["first.csv", "--template", "private.xlsx", "--template=other.xlsx", "-o", "out.xlsx"],
            ):
                with self.subTest(args=args):
                    self.assertEqual(self.invoke("--utf8", *args), (2, b"", message.encode()))
            write.assert_not_called()

    def test_path_errors_give_an_action_without_disclosing_filenames(self):
        for winerror in (None, 123, 206):
            error = OSError(errno.EINVAL if winerror else errno.ENAMETOOLONG, "private")
            error.winerror = winerror
            with self.subTest(winerror=winerror), patch.object(ledger, "export", side_effect=error):
                self.assertEqual(self.invoke("--utf8", "a.csv", "-o", "b.xlsx"),
                                 (1, "路径无效或过长，请检查文件名或改用较短的本机路径。\n".encode(), b""))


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
        message = "请恢复程序原名 KeepAccounts.exe 或 KeepAccounts-Template.exe。\n"
        for switches, encoding in (([], "gbk"), (["--utf8"], "utf-8")):
            with (
                patch.object(sys, "executable", "private-name.exe"),
                patch.object(sys, "argv", ["private-name.exe", *switches]),
                io.TextIOWrapper(io.BytesIO(), encoding="gbk", newline="\n") as err,
                redirect_stdout(io.StringIO()) as out, redirect_stderr(err),
                patch.object(ledger, "main") as launch,
            ):
                self.assertEqual(portable_entry.run(), 2)
                launch.assert_not_called()
                err.flush()
                self.assertEqual(err.buffer.getvalue(), message.encode(encoding))
                self.assertEqual(out.getvalue(), "")

    def test_self_test_simulates_cancellation_without_real_tk_windows(self):
        for mode, expected in [(True, 3), (False, 2)]:
            with patch.object(portable_entry, "PortableWindow") as window, patch.object(ledger, "export") as write:
                probe = portable_entry.self_test(mode, Path("program"))
                self.assertEqual(probe["cancellations"], expected)
                window.assert_called_once_with(useTk=False)
                write.assert_not_called()


@unittest.skipIf(portable_entry is None, "Optional Tk is not installed")
class PortableDialogs(SampleFiles):
    """Exercise both launcher names through main, replacing just the desktop."""

    def launch(self, program, output, cancel=None):
        window, picker, notice = Mock(), Mock(), Mock()
        picker.askopenfilenames.return_value = () if cancel == "csv" else (str(self.wechat), str(self.alipay))
        picker.askopenfilename.return_value = "" if cancel == "template" else str(self.template)
        picker.asksaveasfilename.return_value = "" if cancel == "output" else str(output)
        executable = self.folder.parent / program
        with (
            patch.object(sys, "executable", str(executable)), patch.object(sys, "argv", [program]),
            patch.object(portable_entry, "PortableWindow", return_value=window),
            patch.object(portable_entry.tkinter, "filedialog", picker, create=True),
            patch.object(portable_entry.tkinter, "messagebox", notice, create=True),
            redirect_stdout(io.StringIO()) as console, redirect_stderr(io.StringIO()) as errors,
        ):
            code = portable_entry.run()
        self.assertEqual(errors.getvalue(), "")
        window.withdraw.assert_called_once_with()
        window.destroy.assert_called_once_with()
        calls = {"csv": "askopenfilenames"}
        if program == "KeepAccounts-Template.exe":
            calls["template"] = "askopenfilename"
        calls["output"] = "asksaveasfilename"
        count = list(calls).index(cancel) + 1 if cancel else len(calls)
        self.assertEqual([call[0] for call in picker.method_calls], list(calls.values())[:count])
        for index, call in enumerate(picker.method_calls):
            self.assertEqual(call.kwargs["initialdir"], str(self.folder if index else executable.parent))
        text = console.getvalue().strip()
        if cancel:
            self.assertEqual(console.getvalue(), "")
            self.assertEqual(notice.method_calls, [])
        else:
            dialog = notice.showerror if code else notice.showinfo
            dialog.assert_called_once_with("离线账单汇总", text)
            self.assertEqual(len(notice.method_calls), 1)
        return code, text

    def test_cancel_at_every_picker_exits_without_writing(self):
        original = self.snapshot()
        for program, stops in zip(check_portable.NAMES, (("csv", "output"), ("csv", "template", "output"))):
            for stop in stops:
                with self.subTest(program=program, stop=stop):
                    with patch.object(ledger, "export") as write:
                        self.assertEqual(self.launch(program, self.output, stop), (0, ""))
                    write.assert_not_called()
                    self.assertEqual(self.snapshot(), original)

    def test_existing_target_and_source_are_preserved(self):
        self.output.write_bytes(b"existing file")
        original = self.snapshot()
        for program in check_portable.NAMES:
            for target in (self.output, self.template):
                with self.subTest(program=program, target=target.name):
                    self.assertEqual(self.launch(program, target), (1, "目标已存在，请另选新文件名。"))
                    self.assertEqual(self.snapshot(), original)

    def test_monthly_summary_and_template_copy(self):
        original = self.snapshot()
        for program, template in zip(check_portable.NAMES, (None, self.template)):
            with self.subTest(program=program):
                output = self.folder / (Path(program).stem + ".xlsx")
                code, notice = self.launch(program, output)
                self.assertEqual(code, 0)
                self.assertIn("计入 5 笔，不计入 1 笔，待核对 2 笔。", notice)
                self.assertEqual("仅统计本次追加" in notice, template is not None)
                check_portable.check_result(output, template)
                original[output] = output.read_bytes()
                self.assertEqual(self.snapshot(), original)
