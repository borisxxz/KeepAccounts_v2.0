# 恢复 KeepAccounts

## 只想记账

下载一份恢复包和对应的校验文件。Windows x64 无需安装 Python。

| 来源 | ZIP | SHA-256 |
| --- | --- | --- |
| GitHub | [下载恢复包](https://github.com/borisxxz/KeepAccounts_v2.0/raw/refs/heads/main/recovery/KeepAccounts-Recovery.zip) | [下载校验文件](https://github.com/borisxxz/KeepAccounts_v2.0/raw/refs/heads/main/recovery/KeepAccounts-Recovery.zip.sha256) |
| CNB | [下载恢复包](https://cnb.cool/boris007/boris007/KeepAccounts_v2.0/-/git/raw/main/recovery/KeepAccounts-Recovery.zip) | [下载校验文件](https://cnb.cool/boris007/boris007/KeepAccounts_v2.0/-/git/raw/main/recovery/KeepAccounts-Recovery.zip.sha256) |

按[校验和解压步骤](../WINDOWS.md#从仓库恢复)操作。解压到新的空目录后即可使用。

| 解压后的位置 | 用途 |
| --- | --- |
| `KeepAccounts\KeepAccounts.exe` | 将微信或支付宝 CSV 整理为独立汇总 |
| `KeepAccounts\KeepAccounts-Template.exe` | 在上期源数据模板的副本中追加本期交易 |
| `source\项目交接.md` | 查看已完成的工作、验收范围和复核命令 |
| `source\验收报告.md` | 查阅 Excel 续写、窗口、金额和容量测试结果 |
| `SHA256SUMS.txt` | 核对解压后的文件内容 |

请保留整个 `KeepAccounts` 目录和其中的 `_internal`。程序未签名，没有自动升级。恢复包不含账单、个人模板、分类数据或已生成的工作簿。更换电脑或清理旧目录前，请另行备份个人文件。

## 继续开发

解压后的 `source` 目录含 Python 源码、测试、构建脚本、依赖版本、[项目交接](../项目交接.md)和[验收报告](../验收报告.md)。可以直接在那里开发和运行单测。它不含 Git 历史，也没有再次嵌套恢复 ZIP。

## 需要版本历史时

以下 PowerShell 命令适用于全新的 `KeepAccounts-work` 目录。按文件类型和目录签出项目文件，跳过旧工作簿。可将第一行换成 `$repo = 'https://cnb.cool/boris007/boris007/KeepAccounts_v2.0.git'`。

```powershell
$repo = 'https://github.com/borisxxz/KeepAccounts_v2.0.git'
if (Test-Path -LiteralPath 'KeepAccounts-work') { throw '请选择新的空目录。' }
git clone --filter=blob:none --no-checkout --single-branch --branch main --no-tags $repo KeepAccounts-work
if ($LASTEXITCODE -ne 0) { throw '克隆失败。' }
git -C KeepAccounts-work sparse-checkout set --no-cone '/.gitignore' '/*.py' '/*.md' '/scripts/' '/tests/' '/recovery/'
if ($LASTEXITCODE -ne 0) { throw '部分签出配置失败。' }
git -C KeepAccounts-work checkout main
if ($LASTEXITCODE -ne 0) { throw '签出失败。' }
git -C KeepAccounts-work status --short --branch
git -C KeepAccounts-work log -1 --oneline
```

恢复包对应一次验收快照。若远端后来继续开发，先核对提交和本地改动，避免直接用旧快照覆盖新版本。
