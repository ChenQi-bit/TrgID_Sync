# Windows 发布验收

2026-12-14 在 Windows 11 x64（build 26300）运行。使用 CPython 3.14.5、Tk 8.6.15、openpyxl 3.1.5、et_xmlfile 2.0.0、PyInstaller 6.22.3 和 hooks-contrib 2026.11。

## 自动化测试

[源码输出](source.txt)与[解压后的命令行程序输出](windows-cli.txt)各记录 7 个相同用例。测试使用[同一套断言](../../../tests/test_smoke.py)，CLI 轮次从解压目录读取随包示例。

| 用例 | 核对条件 | 源码 | EXE |
| --- | --- | --- | --- |
| 环境与默认匹配 | 两份交集表按 A 表顺序输出，17 位编号为文本，输入哈希不变 | 通过 | 通过 |
| 以 B 为参照 | 按 B 顺序对齐，另有两份各 2 行的独有表及报告 | 通过 | 通过 |
| 零交集 | 两张表保留表头，没有事件行，`--no-report` 不生成报告 | 通过 | 通过 |
| 源文件没有主题 | 正常匹配，输出仍无主题 | 通过 | 通过 |
| 编号重复 | 拒绝输入，不留下正式工作簿或临时批次 | 通过 | 通过 |
| 编号非法 | 拒绝输入，不留下正式工作簿或临时批次 | 通过 | 通过 |
| 公式缺少缓存 | 拒绝输出，不留下正式工作簿或临时批次 | 通过 | 通过 |

## 两次示例运行

[图形界面](../codex_screenshots/windows-pass.jpg)采用默认参照 A。[CLI 原始匹配报告](match-base-b.txt)采用参照 B。在两次运行后重新打开 6 个输出工作簿，检查 `TrgID` 的文本类型、`@` 格式及顺序。下表只展示合成编号的末位。

| 入口 | 两份交集表的编号顺序 | A 独有表 | B 独有表 |
| --- | --- | --- | --- |
| GUI，A 参照 | 3 → 1 → 5 → 2 | 未勾选 | 未勾选 |
| CLI，B 参照 | 5 → 2 → 1 → 3 | 6 → 7 | 4 → 8 |

在完整解压目录中用 PowerShell 复现第二次运行。

```powershell
.\TrgID_Sync_CLI.exe --check-env
.\TrgID_Sync_CLI.exe --cli examples/demo_a.xlsx SheetA examples/demo_b.xlsx SheetB --base B --only-a --only-b
```

## 核验下载

[发布包](https://github.com/ChenQi-bit/TrgID_Sync/releases/download/v1.0.1/TrgID-Sync-v1.0.1-windows-x64.zip) 共 16,685,967 字节，已通过 ZIP CRC 校验。将文件保存在当前目录后可运行以下命令，结果应为 `True`。

```powershell
(Get-FileHash .\TrgID-Sync-v1.0.1-windows-x64.zip -Algorithm SHA256).Hash -eq 'b7cc97dbbd68f12622764268a5e7fff754e75035ccd6e615cd149ab4c9339a9f'
```

[文件 SHA-256 清单](SHA256SUMS.txt)包括本次上传的 ZIP、两个 EXE、主程序和两张示例表。重新构建的 ZIP 可能因文件时间戳等因素产生不同的哈希。[构建与测试命令](../../../windows/README.md)

测试范围为这台 Windows 11 x64 电脑上的合成数据。没有开展其他 Windows 版本、全新系统、大规模真实工作簿或代码签名验证。
