# Bank Confirmation Tool

[中文说明](README.md) · **English** · [Releases](https://github.com/Lee2277-t/bank-confirmation-tool/releases/latest)

100% offline Windows desktop tool for batch-generating individual standard **Bank Confirmation Letter (Format 1)** `.docx` files from an Excel confirmation roster — with optional PDF export, merged print edition, and tracking checklist `.xlsx`.

> All built-in templates and samples use synthetic placeholder data. Customer data never leaves your computer.

## Features

- **Built-in standard template**: Includes a sanitized Format 1 Word template (Items 1–14 and appendix), preserving fonts, widths, headers/footers, and stripping highlight marks automatically.
- **Persistent return info**: Remembers firm name, audit period, cutoff date, contact details, phone, postal code, email, and return address.
- **Drag-and-drop Excel roster**: Matches core columns (`单位名称`, `银行余额`, `银行账号`, `函证抬头`, `索引号`) and common header aliases, preserves leading zeros in account numbers, and formats amounts with `Decimal + ROUND_HALF_UP`.
- **Optional audit helpers (all off by default)**: Merge multiple accounts for the same bank into one letter, skip hidden/filtered rows, export a merged print `.docx`, batch-export PDFs (via local Word/WPS), and export a tracking control sheet `.xlsx`.

## Quick Start

- **Windows EXE**: Download the latest ZIP from [Releases](https://github.com/Lee2277-t/bank-confirmation-tool/releases/latest), unzip, and launch the executable.
- **From source (Windows, Python 3.11+)**:

```powershell
python -m pip install -r requirements.txt
python gui.py
```

## License

[MIT](LICENSE) © 2026 LeeConstantine
