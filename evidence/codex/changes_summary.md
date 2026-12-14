# 本次改动清单

[证据包首页](README.md) · [开发记录](development_log.md) · [从 v1.0.1 查看主分支差异](https://github.com/ChenQi-bit/TrgID_Sync/compare/v1.0.1...main)

| 文件 | 本次改动 | 验证方式 |
| --- | --- | --- |
| [windows/launcher.py](../../windows/launcher.py) | 将默认结果保存在程序旁，重定向的命令行输出使用 UTF-8 | 解压后测试默认目录和中文状态 |
| [windows/TrgID_Sync.spec](../../windows/TrgID_Sync.spec) 与 [build.py](../../windows/build.py) | 生成共享运行库的 GUI 与 CLI，打包许可、说明及两张合成示例表，输出 SHA-256 | 校验 ZIP、核对内容、分别启动两个 EXE |
| [tests/test_smoke.py](../../tests/test_smoke.py) | 让同一组测试覆盖源码和解压后的程序，检查编号的文本类型与格式，增加 B 表排序、独有表和零交集场景 | [两轮各 7 项测试](test_reports/README.md) |
| [项目首页](../../README.md)、[构建说明](../../windows/README.md) 与 [证据包](README.md) | 提供下载、运行、复测和审阅入口 | 按公开示例复现匹配 |
| [.gitignore](../../.gitignore) | 忽略本机构建目录 `dist/` | ZIP 和校验文件通过 Release 分发 |

## 版本范围

[原始主程序](https://github.com/ChenQi-bit/TrgID_Sync/blob/v1.0.1/TrgID_Sync.py)、匹配逻辑、工作簿示例、源码依赖和启动批处理保持原样。窗口继续显示原版的“V1.0.1 测试版”。本次新增的打包文件和扩展测试位于 `main`，GitHub 自动生成的标签源码包保留标签当时的内容。
