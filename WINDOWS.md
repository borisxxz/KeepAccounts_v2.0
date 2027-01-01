# Windows x64 便携版

便携版由本仓库源码手动构建，运行时无需另装 Python。恢复包保存在仓库的 `recovery` 目录，含该次验收的便携程序和源码。程序未签名，不会自动升级。历史下载的同名程序不会自动获得这些修复。

## 从仓库恢复

从同一行下载 ZIP 和校验文件，保留原文件名，放在同一空目录。在该目录打开 PowerShell。

| 来源 | 恢复包 | SHA-256 |
| --- | --- | --- |
| GitHub | [KeepAccounts-Recovery.zip](https://github.com/borisxxz/KeepAccounts_v2.0/raw/refs/heads/main/recovery/KeepAccounts-Recovery.zip) | [校验文件](https://github.com/borisxxz/KeepAccounts_v2.0/raw/refs/heads/main/recovery/KeepAccounts-Recovery.zip.sha256) |
| CNB | [KeepAccounts-Recovery.zip](https://cnb.cool/boris007/boris007/KeepAccounts_v2.0/-/git/raw/main/recovery/KeepAccounts-Recovery.zip) | [校验文件](https://cnb.cool/boris007/boris007/KeepAccounts_v2.0/-/git/raw/main/recovery/KeepAccounts-Recovery.zip.sha256) |

```powershell
$name = 'KeepAccounts-Recovery.zip'
$expected = ((Get-Content -LiteralPath "$name.sha256" -Raw -ErrorAction Stop) -split '\s+')[0]
if ((Get-FileHash -LiteralPath $name -Algorithm SHA256 -ErrorAction Stop).Hash -ne $expected) {
    throw '恢复包与校验文件不一致，请停止解压并核对来源。'
}
if (Test-Path -LiteralPath '.\Restored') { throw 'Restored 已存在，请先换到空目录。' }
Expand-Archive -LiteralPath $name -DestinationPath '.\Restored' -ErrorAction Stop
```

解压后打开 `Restored\KeepAccounts` 运行程序。维护项目时读 `Restored\source\项目交接.md`。恢复包未包含个人账本、模板或 Git 历史，若要查看提交历史请另外克隆仓库。

## 使用已核验的本地包

1. 只使用可信来源的构建。恢复包按上文校验并解压。自行构建的便携包可用 `Get-FileHash .\KeepAccounts-Windows-x64.zip -Algorithm SHA256` 与构建结束时保存的摘要核对。摘要只能核对文件是否一致。
2. 自行构建的 ZIP 也要整体解压到空目录。打开其中的 `KeepAccounts` 目录，不要把文件混入历史程序目录。保留 `_internal`、两份启动程序、说明和许可证。若系统提示来源异常，请先核查来源，不要关闭安全检查。
3. 双击 `KeepAccounts.exe` 生成本批独立汇总。要续写原有模板，请双击 `KeepAccounts-Template.exe`，选择 CSV 后再选择只读的 v2.0 源数据模板，并为副本指定新文件。两个文件使用同一套程序，按文件名选择入口，请勿重命名。
4. 初次选文件时从程序所在目录开始。选择 CSV 后，后续窗口以第一份 CSV 所在目录为起点。取消任一步就会退出。已有输出不会被替换，重试前请换用新文件名。请将私人账单、模板和结果存放在程序、仓库和公共同步目录以外。
5. 按照[账单格式和核对方法](OFFLINE.md)核对结果。工作簿未加密，模板副本仍包含历史数据。不要把私人文件连同程序一起分享。

以下命令需在解压后的 `KeepAccounts` 目录中运行。前两条只做启动与模拟取消检查，输出模式、取消步骤数、Tcl 和 openpyxl 版本，无需选择文件，也不会弹出窗口。自检不代表已实测 Windows 文件窗口或真实账单。后两条演示命令行用法，请换成自己的本机文件路径。

```powershell
.\KeepAccounts.exe --self-test
.\KeepAccounts-Template.exe --self-test
.\KeepAccounts.exe "D:\Example\本月.csv" -o "D:\Example\本月汇总.xlsx"
.\KeepAccounts-Template.exe "D:\Example\本月.csv" --template "D:\Example\上期.xlsx" -o "D:\Example\本期.xlsx"
```

## 本地文件路径

**文件名以 `-` 开头时，请用完整路径或在文件名前加 `.\`。** 只加引号仍可能被当成选项。例如 `-orders.csv` 会被识别为 `-o` 后面紧跟输出名。`-o` 和 `--output` 是同一个选项。重复指定输出或模板时，程序会停止并返回 2，避免只导入部分账单。

下面假定程序解压在 `D:\Tools\KeepAccounts`，PowerShell 当前目录是存放账单的本机目录。请先核对 `$PWD`。实测 Windows PowerShell 5.1 在目录名含方括号时可能从其他位置启动，可用 `Set-Location -LiteralPath 'D:\Example\账单[12月]' -ErrorAction Stop` 切换到实际目录。以下两种写法都能读取两份账单。第二种把全部选项放在 `--` 前面，后面只写 CSV 文件名。

```powershell
& 'D:\Tools\KeepAccounts\KeepAccounts.exe' '.\-o微信（本月）.csv' '.\-支付宝.csv' -o '.\-汇总.xlsx'
& 'D:\Tools\KeepAccounts\KeepAccounts-Template.exe' --template '.\-上期.xlsx' -o '.\-本期.xlsx' -- '-o微信（本月）.csv' '-支付宝.csv'
```

- 输入、模板和输出路径都应以文件名结尾。请先建好保存目录，输出使用全新文件名。若目标已存在或被其他进程抢先创建，程序会停止并保留已有文件。
- [Windows 路径长度限制](https://learn.microsoft.com/zh-cn/windows/win32/fileio/maximum-file-path-limitation)与系统、文件系统和应用有关。单个文件名和完整路径各有限制。文件或目录明明存在却提示找不到或无法访问时，也请试试缩短文件名或改用层级较少的本机目录，无需更改系统设置。
- 成功生成后，Excel 仍可能因路径太长而打不开文件。可将结果复制到更短的本机私有路径，再用 Excel 打开。本机 Excel 16.0 在完整路径长度 255 时能打开合成工作簿，256 时已拒绝。这个分界会因环境而异。
- 文件窗口可能先拦截无效路径，窗口内能看到文件名和位置。此时可修改路径，或取消退出。不要分享含私人路径的截图。

## 命令行中文输出

在控制台直接查看中文时，沿用上面的导入命令即可。两个入口都支持 `--utf8`，让程序以**不带 BOM 的 UTF-8** 写入被重定向的标准输出和标准错误，包括帮助文本和参数报错。它不改变控制台编码、CSV 读取方式或工作簿内容。只传 `--utf8` 会提示缺少输入并返回 1。`--self-test` 请单独使用。

| 操作结果 | 退出码 | 程序输出 |
| --- | ---: | --- |
| 导入成功 | 0 | 标准输出显示本批计数，模板另有核对提醒 |
| 在文件窗口取消 | 0 | 两个输出流均为空，不生成工作簿 |
| 输入不完整、文件内容有误或目标已存在 | 1 | 标准输出显示原因，必要时包含来源和行号 |
| 参数语法错误、重复指定输出或模板、启动程序被改名 | 2 | 标准错误显示用法提示或恢复原名的提示 |

### 在 PowerShell 中接收提示

先查看 `[Console]::OutputEncoding.CodePage`。管道按 UTF-8（`65001`）解码时加 `--utf8`。如果系统默认编码和管道都是 `936`，保留默认参数即可。默认重定向沿用[标准流原有编码](https://docs.python.org/zh-cn/3.14/library/sys.html#sys.stdout)，旧编码无法表示的字符会被转义。其他环境可先用 `--help` 核对中文，无需更改系统设置。

在解压后的 `KeepAccounts` 目录中，以下例子先用帮助文本检查管道，再用自己的文件路径运行导入。模板入口同样可以在程序名后加 `@encodingArgs`。

```powershell
$encodingArgs = @()
if ([Console]::OutputEncoding.CodePage -eq 65001) { $encodingArgs = @('--utf8') }
.\KeepAccounts.exe @encodingArgs --help | Out-String

$notice = .\KeepAccounts.exe @encodingArgs "D:\Example\本月.csv" -o "D:\Example\本月汇总.xlsx" 2>&1 |
    ForEach-Object { $_.ToString() }
$code = $LASTEXITCODE
$notice
$code
```

**注意隐私。** 实测 Windows PowerShell 5.1 用 `2>` 保存参数错误时，可能附带整条命令和私人路径。上例只取提示文本。命令历史仍可能记录路径，处理私人文件时优先使用文件窗口。

### 保存提示到文件

确认上例中文正确后，可用以下命令写入新的本机私有文件。`-NoClobber` 可防止覆盖已有文件。实测 Windows PowerShell 5.1 写入 UTF-8 BOM，PowerShell 7.5.3 不写 BOM。

```powershell
$notice | Out-File -Encoding utf8 -NoClobber -FilePath "D:\Example\提示.txt"
```

若直接使用 `>`，请先确认目标路径未占用，避免覆盖同名文件。

- [PowerShell 7.4 及以上](https://learn.microsoft.com/zh-cn/powershell/module/microsoft.powershell.core/about/about_redirection?view=powershell-7.5)直接重定向原生程序标准输出时保留原始字节。例如 `.\KeepAccounts.exe --utf8 --help > .\用法.txt` 可生成无 BOM 的 UTF-8 文件。合并错误流或经过 PowerShell 命令的管道时不适用。
- Windows PowerShell 5.1 的 `>` 先解码，再按[默认文件编码](https://learn.microsoft.com/zh-cn/powershell/module/microsoft.powershell.core/about/about_character_encoding?view=powershell-7.5)写成 UTF-16LE。

## 在 Windows 上手动构建

准备 x64 版 CPython 3.14.3，含 Tcl/Tk 8.6 和 venv。另在可信离线目录中备好 [scripts/windows-build.txt](scripts/windows-build.txt) 列出的全部匹配版本的 wheel。不要使用包含真实账单的工作目录。使用新的独立虚拟环境，并保证输出目录已存在且 ZIP 文件名未被使用。

以下 PowerShell 命令从仓库根目录执行。示例假定离线 wheel 文件在 `D:\Wheels`，输出目录为 `D:\Builds`。每条命令成功后再进行下一步。

```powershell
py -3.14 -m venv --copies .venv
.\.venv\Scripts\python.exe -I -m pip --disable-pip-version-check install --no-index --find-links D:\Wheels --only-binary=:all: --no-deps -r scripts\windows-build.txt
.\.venv\Scripts\python.exe -s -B -m unittest discover -s tests -v
.\.venv\Scripts\python.exe -I -B scripts\build_portable.py D:\Builds\KeepAccounts-Windows-x64.zip
```

构建前检查 Python 架构、版本、虚拟环境和工具版本。在临时目录中只复制入口及两份业务模块，连同运行库、[项目说明](README.md)、操作说明和许可证打包。不会从仓库收集 CSV、工作簿或以前的 EXE。

构建程序检查文件类型、本机构建路径、内嵌模块与 ZIP 完整性，解压并运行两个新入口。它通过命令行导入两份跨年的合成 CSV，逐行核对明细、月汇总、待核对清单和模板副本，并检查目标冲突、非法输入与原件保护。路径用例包括扩展汉字、以 `-o` 开头的 CSV、缺失的保存目录和路径末尾的分隔符。默认编码与 `--utf8` 两种管道下均核对提示字节、输出通道和退出码。取消步骤由 `--self-test` 模拟。

所有检查成功后才会写入新的 ZIP 并输出 SHA256。失败时保留已有文件。请检查错误、不足的依赖和可用磁盘空间后再试，不要绕过检查或把临时目录当作成品。

脚本采用 [PyInstaller 目录模式与控制台选项](https://pyinstaller.org/en/stable/usage.html)，固定 [Python 哈希种子和构建时间](https://pyinstaller.org/en/stable/advanced-topics.html)，并统一 ZIP 成员顺序及时间。不同的 Python 安装、底层运行库和源码换行仍可能影响文件摘要，需核验每次构建所得的实际文件。

## 用合成账单复核文件窗口

在隔离的 Windows 环境中解压刚构建的包。以下命令在**源码仓库根目录**执行，沿用上面的虚拟环境。它会新建临时目录，生成两份 CSV 和一份带旧明细的测试模板，并记录原件摘要。请保持当前 PowerShell 窗口打开。

```powershell
$python = '.\.venv\Scripts\python.exe'
$sample = Join-Path ([IO.Path]::GetTempPath()) ('ka-' + [guid]::NewGuid().ToString('N'))
& $python -s -B -c "import sys; from pathlib import Path; from scripts.check_portable import make_samples; make_samples(Path(sys.argv[1]))" $sample
if ($LASTEXITCODE -ne 0) { throw '样例生成失败，请停止验收' }
$before = Get-ChildItem -LiteralPath $sample -File | Get-FileHash -Algorithm SHA256
$sample
```

1. 分别启动两个新 EXE。每次只取消一步，依次覆盖选账单、选模板（仅模板入口）、另存。试用“取消”按钮和 Esc。每次都应直接退出，样例目录仍只有三个原件。
2. 在两个入口分别选择 `01 微信.csv`、`02 支付宝.csv`，按此顺序一起导入。模板入口选择 `上期 模板.xlsx`。在同一目录将汇总保存为 `summary.xlsx`，将模板副本保存为 `copy.xlsx`。两个入口都应提示计入 5 笔、不计入 1 笔、待核对 2 笔。
3. 用下列命令记录两个结果的摘要，再分别重试保存到同名结果和原模板。应提示“目标已存在”，没有覆盖或遗留 `.part` 文件。用 Tab 检查焦点能移动到文件类型和操作按钮，并在较窄窗口下复核。

```powershell
$before += Get-FileHash -LiteralPath "$sample\summary.xlsx","$sample\copy.xlsx" -Algorithm SHA256
```

按月汇总应有四组和一行合计，流入 115.70 元、流出 35.59 元、净流入 80.11 元。待核对清单应指向明细第 5、8 行。副本中第 2 行的公式及分类保留，第 3 至 10 行为本批明细，第 11 行为导入分隔行，新增内容只占 A 至 L 列。以下命令复核原件及结果内容，验证完成后可清理本次临时目录。

```powershell
if (@(Get-ChildItem -LiteralPath $sample -Force).Count -ne 5) { throw '目录中有文件缺失或残留' }
foreach ($file in $before) {
    if ((Get-FileHash -LiteralPath $file.Path -Algorithm SHA256).Hash -ne $file.Hash) { throw '文件已变化' }
}
& $python -s -B -c "import sys; from pathlib import Path; from scripts.check_portable import check_result; d=Path(sys.argv[1]); check_result(d/'summary.xlsx'); check_result(d/'copy.xlsx', d/'上期 模板.xlsx')" $sample
if ($LASTEXITCODE -ne 0) { throw '工作簿内容核对失败' }
```
