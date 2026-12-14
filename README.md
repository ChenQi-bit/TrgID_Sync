# TrgID Sync

一个用于两个 XLSX 工作表按 `TrgID` 求交集并保持原始数据列与顺序的桌面/命令行工具。

[**下载 Windows x64 便携包**](https://github.com/ChenQi-bit/TrgID_Sync/releases/download/v1.0.1/TrgID-Sync-v1.0.1-windows-x64.zip) · [Release v1.0.1](https://github.com/ChenQi-bit/TrgID_Sync/releases/tag/v1.0.1) · [Codex Evidence Pack](evidence/codex/README.md)

## Windows 快速体验

1. 将 ZIP 完整解压到可写目录，保留 `_internal` 文件夹。无需另装 Python 或 Excel。
2. 双击 `TrgID_Sync.exe`，分别使用两个“浏览…”按钮选择 `examples/demo_a.xlsx` 和 `examples/demo_b.xlsx`。
3. 点击“开始匹配并输出”。示例两表各有 6 条记录，其中 4 条共有、各 2 条独有。打开“交集结果”可查看按 A 表顺序对齐的两份工作簿和匹配报告。

命令行入口为 `TrgID_Sync_CLI.exe`。便携包未做代码签名，窗口标题沿用原版的“V1.0.1 测试版”。[SHA-256 核验与测试报告](evidence/codex/test_reports/README.md) · [构建说明](windows/README.md)

## 核心特性

- 使用 `openpyxl` 以文本保存和验收17位 `TrgID`，避免处理过程中再次损失精度；Excel 已经把长数字四舍五入或截断的输入无法恢复。
- 在生成输出前检查非法编号、重复编号和待输出公式的缓存值。
- 先写入带 `_tmp_` 前缀的临时批次目录，完成输入 SHA-256 复核、输出回读和逐单元格验收后再发布正式目录。
- 同时提供 GUI 和 CLI；没有图形环境时可使用 CLI。

## 从源码运行

安装 Python 3.8 或更新版本及依赖：

```text
python -m pip install -r requirements.txt
```

Linux 若需要 GUI，请另外安装 Tk：

```text
sudo apt install python3-tk
```

只使用 CLI 时不需要打开窗口，但 `--check-env` 会把 Tk 缺失报告为环境检查失败。

生成完全合成的示例工作簿：

```text
python examples/generate_demo_data.py
```

运行命令行示例：

```text
python TrgID_Sync.py --cli examples/demo_a.xlsx SheetA examples/demo_b.xlsx SheetB --out examples/run_output
```

不带参数运行 `python TrgID_Sync.py` 会打开图形界面。也可以双击 `启动程序.bat`；启动器只使用本机已有的 Python，不会下载或安装依赖。

运行回归测试：

```text
python -m unittest discover -s tests -p "test_*.py"
```

测试会把输出写入目标目录中的临时目录，并在结束时清理。它不改写示例输入工作簿。

## 输入约定

- 输入文件必须是 `.xlsx`，每个输入选择一个工作表。
- 表头区域内必须有 `TrgID` 列。
- `TrgID` 以文本保存，必须是 ASCII 17 位纯数字；不要让 Excel 把它转换成数值。
- 其余列会随交集行保留，两个输入的列顺序可以不同。
- 默认基础参照为文件 A；可用 `--base B` 改为文件 B。
- 默认输出目录是程序所在目录下的 `交集结果`；`--out` 可指定相对或绝对输出目录。

## 示例数据说明

`examples/demo_a.xlsx` 与 `examples/demo_b.xlsx` 使用 `90000000000000001` 到 `90000000000000008` 的人工构造 ID。它们不是现实事件编号，也不来自任何真实项目。示例包含四条交集记录、两条 A 独有记录和两条 B 独有记录，并故意使用不同列顺序。

## 版本说明

Windows 便携包基于 `v1.0.1` 主程序构建。打包脚本、扩展测试和 Codex 开发记录位于 `main` 分支。示例均为合成数据。

## 文档

- [根因与修复记录](docs/BUG_ROOT_CAUSE.md)
- [更新记录](CHANGELOG.md)
- [许可证](LICENSE)
