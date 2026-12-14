# TrgID Sync · Codex Evidence Pack

[Windows x64 ZIP](https://github.com/ChenQi-bit/TrgID_Sync/releases/download/v1.0.1/TrgID-Sync-v1.0.1-windows-x64.zip) · [Release v1.0.1](https://github.com/ChenQi-bit/TrgID_Sync/releases/tag/v1.0.1) · [开发记录](development_log.md) · [改动清单](changes_summary.md)

On 14 December 2026, Codex packaged the existing v1.0.1 application for Windows, extended the regression suite and tested the extracted executables. Both the source and the packaged CLI passed all seven cases. A GUI run with the bundled synthetic data produced four aligned records.

## 本次工作

Codex 从 [v1.0.1 对应提交](https://github.com/ChenQi-bit/TrgID_Sync/commit/94b8a521ea56a50f9b241cd4da6ab7becc548a8d) 开始，补充 Windows 构建脚本、便携包、测试和发布文档。原有的匹配算法、示例工作簿和 5 项基础测试在该提交中已经存在。此次保留 `TrgID_Sync.py` 原文件。

| 核对内容 | 证据 |
| --- | --- |
| Codex 如何处理打包路径、中文乱码和回归测试 | [本次会话摘录与操作记录](development_log.md) |
| 哪些文件有改动，如何重建 Windows 包 | [改动清单](changes_summary.md) · [构建说明](../../windows/README.md) |
| 源码和发布包能否通过同一组测试 | [源码 7/7](test_reports/source.txt) · [解压后的 CLI 7/7](test_reports/windows-cli.txt) · [测试代码](../../tests/test_smoke.py) |
| 选择不同参照表后如何对齐 | [图形界面输入](codex_screenshots/windows-input.jpg) · [图形界面结果](codex_screenshots/windows-pass.jpg) · [以 B 为参照的程序原始报告](test_reports/match-base-b.txt) |
| 如何核对下载内容 | [测试环境、复现步骤和文件散列](test_reports/README.md) |

## 用合成数据复现

将 [便携 ZIP](https://github.com/ChenQi-bit/TrgID_Sync/releases/download/v1.0.1/TrgID-Sync-v1.0.1-windows-x64.zip) 完整解压到可写目录，双击 `TrgID_Sync.exe`。分别点“浏览…”选择 `examples/demo_a.xlsx` 和 `examples/demo_b.xlsx`，保留默认的文件 A 参照，再点“开始匹配并输出”。

两个工作表各有 6 条记录，`TrgID` 分别位于 A 列和 C 列。两份交集表各保留 4 行，按 A 表顺序排列。两表各有 2 条独有记录，默认只统计这些记录。勾选相应输出选项后可另外保存独有记录表。

![Windows 实测。A、B 各 6 条，共同 4 条，各自独有 2 条，逐行对齐通过](codex_screenshots/windows-pass.jpg)

截图来自本次 Codex 操作的 Windows 程序窗口。会话证据采用文字摘录，保留与任务有关的公开进度和测试结果。所有工作簿均使用仓库内的合成数据或由其构造的测试变体。
