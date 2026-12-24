# 银行询证函批量生成工具

**中文** · [English](README.en.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Latest release](https://img.shields.io/github/v/release/Lee2277-t/bank-confirmation-tool)](https://github.com/Lee2277-t/bank-confirmation-tool/releases/latest)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-0078D6)](https://github.com/Lee2277-t/bank-confirmation-tool/releases/latest)
[![Offline](https://img.shields.io/badge/offline-100%25-2ea44f)](#隐私与说明)

一个**本地离线**的 Windows 桌面工具：把审计发函清单 Excel 拖进窗口，即可按标准《银行询证函（格式一）》批量生成每家银行独立的一份 Word 询证函，也可按需导出 PDF、合并打印总档和发函控制清单。**无需准备 Word 模板，无需联网，客户数据只留在本机。**

> 当前工具与内置样例均为虚构/占位数据，仓库不包含任何真实客户信息。

## 功能

- **内置标准模板**：内置已脱敏的《银行询证函（格式一）》Word 模板（含第 1～14 项与附表），保留原字体、字号、列宽、页眉页脚与版式，生成时自动清除高亮标记。
- **回函信息自动记忆**：在主界面填写会计师事务所、审计年度、基准日、落款日期、联系人、电话、邮编、邮箱、回函地址；保存后下次自动带出。落款日期支持一键「今天」或「留空」。
- **Excel 清单即拖即用**：自动匹配 `单位名称`、`银行余额`、`银行账号`、`函证抬头`、`索引号` 等核心列，也兼容常见表头变体；保留账号前导零，金额按 `Decimal + ROUND_HALF_UP` 精确格式化。
- **审计增强（全部默认关闭，按需勾选）**：
  - 同公司同银行多账户合并进同一份函证（表 1 多行）；
  - 跳过 Excel 筛选隐藏行，只生成当前可见行；
  - 导出《全部合并打印版.docx》，按分页符拼接全量打印；
  - 同步导出 PDF（调用本机 Microsoft Word 或 WPS）；
  - 导出《发函控制清单.xlsx》，含冻结表头、筛选与生成状态，便于回函追踪。
- **纯本地运行**：不联网、不上传；生成结果输出到用户选择的目录。

## 快速开始

### 使用现成 EXE（Windows 10/11）

1. 打开 [Releases](https://github.com/Lee2277-t/bank-confirmation-tool/releases/latest)，下载 Windows x64 发布包（文件名形如 `bank-confirmation-tool-v1.0.0-windows-x64.zip`，校验和见同页的 `.sha256` 附件）。
2. 解压后双击 `银行询证函批量生成工具.exe`，无需安装 Python；首次启动解压约 1～2 秒。
3. 在主界面顶部填写回函与日期信息；将 Excel 发函清单拖入窗口（或点「试用内置样例」体验完整流程）。
4. 选择输出目录，点击「一键批量生成银行询证函」。勾选「同步导出 PDF」时，本机需安装 Microsoft Word 或 WPS；未安装不影响 Word 生成。

> 首次运行如出现 Windows「已保护你的电脑」提示，这是本地独立打包、未购买商业代码签名证书所致，可点「更多信息 → 仍要运行」。请只从本仓库 Releases 下载。

## 发函清单格式

最少需要以下 5 个核心列（`余额` 列的表头含「余额」即可，如 `25/12/31余额`、`账户余额`、`银行余额`）：

| 列名 | 必填 | 说明 |
| --- | --- | --- |
| 单位名称 | 是 | 被审计单位全称；也可用 `单位名称-最新名称`、`被审计单位`、`公司名称`、`账户名称` |
| 银行余额 | 是 | 基准日余额，软件自动格式化为千分位两位小数 |
| 银行账号 | 是 | 建议设为文本格式，避免长账号丢失前导零；自动排除「差异」列 |
| 函证抬头 | 是 | 发函银行全称（含支行） |
| 索引号 | 是 | 函证编号，默认同时作为生成文件名的一部分 |

可选列：币种、利率、账户类型（账户性质）、资金归集、起始日期、终止日期、使用限制、备注。未填时按标准默认值填入。直接点界面右上角「查看 Excel 参考样例」可打开内置样例表（含「发函整理」与「填写说明」两个工作表）。

## 从源码运行

环境：Windows + Python 3.11 及以上（python.org 安装包自带 tkinter）。

```powershell
python -m pip install -r requirements.txt
python gui.py
```

也可以双击 `启动工具.bat`，它会寻找已安装依赖的 Python 并启动界面。

> 依赖：`lxml`、`openpyxl`；`pywin32` 仅在调用本机 Word/WPS 导出 PDF 时需要。

## 自动化测试

```powershell
python -m unittest discover -s tests -v
```

公开测试使用内置脱敏模板与临时合成的 Excel 工作簿，不依赖任意真实客户数据。GitHub Actions 在 `windows-latest` 上运行同一套测试（见 `.github/workflows/tests.yml`）。

## 与《银行对账单自动识别工具》配合

如果手头只有银行对账单 PDF，可以先用 [银行对账单自动识别工具](https://github.com/Lee2277-t/bank-statement-extractor) 批量识别账号和期末余额并导出发函清单 Excel，再直接拖进本工具；两个工具的表头已经对齐。

## 隐私与说明

- 工具完全离线运行，不上传数据；内置 Word 模板、Excel 样例与测试数据均为虚构的占位内容。
- 本工具只负责批量生成与整理询证函，不替代审计判断，也不验证函证内容的完整性；发函前请由项目组复核账户、余额、基准日、落款日期、回函地址等关键字段，并以事务所最新模板与监管要求为准。
- 发布包为本地独立打包，未进行商业代码签名，首次运行可能被 Windows SmartScreen 提示。

## 许可证

[MIT](LICENSE)

## English

A 100% offline Windows desktop tool that batch-generates bank confirmation letters (Format 1) from an Excel list. Download the standalone executable from [Releases](https://github.com/Lee2277-t/bank-confirmation-tool/releases/latest); source code and tests are in this repository. All data stays on your machine. MIT licensed.
