# Windows x64 便携版

便携版由本仓库源码手动构建，运行时无需另装 Python。历史下载的同名程序不会自动获得这些修复。仓库不存放生成的 EXE 和 ZIP，也不提供自动升级或签名。

## 使用已核验的本地包

1. 只使用可信来源的构建。在 PowerShell 中运行 `Get-FileHash .\KeepAccounts-Windows-x64.zip -Algorithm SHA256`，与构建结束时保存的摘要核对。摘要只能核对文件是否一致。
2. 将 ZIP 整体解压到一个空的本地文件夹，打开其中的 `KeepAccounts` 目录。不要把文件混入历史程序目录。保留 `_internal`、两份启动程序、说明和许可证。若系统提示来源异常，请先核查来源，不要关闭安全检查。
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

命令行成功或主动取消返回 0，导入失败返回 1，参数语法有误或无法辨认启动器名称返回 2。重定向到不能显示中文的旧编码管道时，无法表示的中文会显示为转义字符。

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

构建程序检查文件类型、本机构建路径、内嵌模块与 ZIP 完整性，解压并运行两个新入口，使用合成材料验证独立汇总、模板副本、取消、目标冲突、非法输入和原件保护。仅在全部成功后写入新的 ZIP，输出 SHA256。失败时保留已有文件。请检查错误、不足的依赖和可用磁盘空间后再试，不要绕过检查或把临时目录当作成品。

脚本采用 [PyInstaller 目录模式与控制台选项](https://pyinstaller.org/en/stable/usage.html)，固定 [Python 哈希种子和构建时间](https://pyinstaller.org/en/stable/advanced-topics.html)，并统一 ZIP 成员顺序及时间。不同的 Python 安装、底层运行库和源码换行仍可能影响文件摘要，需核验每次构建所得的实际文件。
