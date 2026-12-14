# 构建 Windows x64 便携包

直接运行请下载 [v1.0.1 的 Windows ZIP](https://github.com/ChenQi-bit/TrgID_Sync/releases/download/v1.0.1/TrgID-Sync-v1.0.1-windows-x64.zip)。完整解压后双击 `TrgID_Sync.exe`，命令行使用 `TrgID_Sync_CLI.exe`。两个入口共用 `_internal`，请保留整个目录。

## 从源码构建

在含有 `windows/` 的主分支根目录打开 PowerShell。本次使用 python.org 的 Windows x64 CPython 3.14.5，安装时包含 Tcl/Tk。构建脚本会从 Python 安装目录复制许可文件。

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r windows/requirements-build.txt
.\.venv\Scripts\python.exe windows/build.py
```

产物写入 `dist/`，包括一个 ZIP 和对应的 `.zip.sha256` 文件。脚本仅将程序、运行库、许可文件、使用说明和两张指定示例工作簿打包。重复构建同一版本会更新同名产物。

## 运行测试

在仓库根目录执行以下命令。也可将下载的 ZIP 放到 `dist/` 中直接复测。解压目标应为新目录。

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
$package = 'TrgID-Sync-v1.0.1-windows-x64'
Expand-Archive -LiteralPath ".\dist\$package.zip" -DestinationPath .\dist\check
$env:TRGID_SYNC_EXE = (Resolve-Path ".\dist\check\$package\TrgID_Sync_CLI.exe").Path
try {
    .\.venv\Scripts\python.exe -m unittest discover -s tests -v
} finally {
    Remove-Item Env:TRGID_SYNC_EXE
}
```

第一轮调用源码，第二轮调用解压后的命令行程序及随包示例。检查图形界面时，请使用 [证据包中的操作步骤](../evidence/codex/README.md)。[查看本次验收结果](../evidence/codex/test_reports/README.md)
