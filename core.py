# -*- coding: utf-8 -*-
"""银行询证函批量生成工具（特化版）- 核心引擎（100% 离线）。

设计定位：
- 内置彻底脱敏的标准《银行询证函（格式一）》Word 模板（固定使用，无需每次选模板）
  与脱敏《银行询证函清单_参考样例.xlsx》（首次使用可一键导出参考）。
- 支持一次配置并自动记住「事务所与回函信息 / 审计年度 / 基准日 / 落款日期」。
- 智能识别常见审计发函清单表头（兼容原清单列头与参考样例列头），保留账号前导零，
  金额使用 Decimal + ROUND_HALF_UP 精确千分位两位小数。
- 内置按需开启（默认关闭）的审计增强能力：
  1) 同公司同银行多账户自动合并进同一份函证表1多行
  2) 跳过 Excel 筛选隐藏行
  3) 纯 XML 离线导出《全部合并打印版.docx》
  4) 调用本机 Word / WPS 批量导出 PDF
  5) 导出审计底稿级《发函控制清单.xlsx》
"""

from __future__ import annotations

import copy
import datetime as _dt
import json
import os
import re
import shutil
import sys
import zipfile
from dataclasses import asdict, dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple

import lxml.etree as ET
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NS = {"w": W_NS}

BUILTIN_WORD_FILENAME = "银行询证函模板_内置标准版.docx"
BUILTIN_EXCEL_FILENAME = "银行询证函清单_参考样例.xlsx"

# 内置脱敏模板中的固定锚点样例文本
_TPL_INDEX = "甲-A行-1"
_TPL_COMPANY = "甲有限公司"
_TPL_BANK = "A银行股份有限公司XX支行"
_TPL_ACCOUNT = "1000000000000000001"
_TPL_BALANCE = "100,000.00"
_TPL_FIRM = "XX会计师事务所（特殊普通合伙）"
_TPL_ADDRESS = "XX省XX市XX区XX路XX号"
_TPL_CONTACT = "XX（联系人）"
_TPL_PHONE = "138-XXXX-XXXX"
_TPL_POSTAL = "XXXXXX"
_TPL_EMAIL = "xxx@xxcpa.com"
_TPL_AUDIT_YEAR = "2025年度"
_TPL_CONFIRM_DATE = "2025年12月31日"
_TPL_CANCEL_PERIOD = "自2025年01月01日起至2025年12月31日期间"

_INVALID_FILENAME_CHARS_RE = re.compile(r'[\\/:*?"<>|\r\n\t]+')
_PLACEHOLDER_RE = re.compile(r"\{([^{}]+)\}")
_DATE_YMD_RE = re.compile(
    r"^\s*(\d{4})\s*[-/\.年]\s*(\d{1,2})\s*[-/\.月]\s*(\d{1,2})\s*日?\s*$"
)


# ----------------------------------------------------------------------
# 资源路径与持久化配置（兼容源码运行与 PyInstaller 单文件 EXE）
# ----------------------------------------------------------------------
def get_base_resource_dir() -> Path:
    """返回静态资源根目录（PyInstaller 打包后为 sys._MEIPASS，源码为脚本所在目录）。"""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return Path(meipass)
    return Path(__file__).resolve().parent


def get_app_data_dir() -> Path:
    """返回可写的配置文件目录（优先程序同级目录，不可写时回退到用户 AppData）。"""
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
    else:
        exe_dir = Path(__file__).resolve().parent

    try:
        test_file = exe_dir / ".write_probe_tmp"
        test_file.write_text("ok", encoding="utf-8")
        test_file.unlink(missing_ok=True)
        return exe_dir
    except Exception:
        fallback = Path(os.environ.get("APPDATA") or Path.home()) / "BankConfirmationTool"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


def get_builtin_word_template_path() -> Path:
    return get_base_resource_dir() / "assets" / BUILTIN_WORD_FILENAME


def get_builtin_excel_sample_path() -> Path:
    return get_base_resource_dir() / "assets" / BUILTIN_EXCEL_FILENAME


def export_reference_file(kind: str, dest_path: str) -> str:
    """将内置脱敏参考样例（'word' 或 'excel'）导出到指定路径供用户查看或填写。"""
    src = (
        get_builtin_word_template_path()
        if kind == "word"
        else get_builtin_excel_sample_path()
    )
    if not src.is_file():
        raise FileNotFoundError(f"找不到内置参考文件：{src}")
    dst = Path(dest_path)
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)
    return str(dst)


def prepare_reference_preview_file(kind: str) -> str:
    """将内置参考样例复制到临时预览目录供系统默认软件直接打开查看（若前一份被占用则自动换名）。"""
    import tempfile

    src = (
        get_builtin_word_template_path()
        if kind == "word"
        else get_builtin_excel_sample_path()
    )
    if not src.is_file():
        raise FileNotFoundError(f"找不到内置参考文件：{src}")

    preview_dir = Path(tempfile.gettempdir()) / "BankConfirmationTool_Preview"
    preview_dir.mkdir(parents=True, exist_ok=True)

    base_name = BUILTIN_WORD_FILENAME if kind == "word" else BUILTIN_EXCEL_FILENAME
    target = preview_dir / base_name
    try:
        shutil.copy2(src, target)
        return str(target)
    except PermissionError:
        stem = target.stem
        suffix = target.suffix
        for idx in range(2, 50):
            cand = preview_dir / f"{stem}_{idx}{suffix}"
            try:
                shutil.copy2(src, cand)
                return str(cand)
            except PermissionError:
                continue
        raise


# ----------------------------------------------------------------------
# 数据模型
# ----------------------------------------------------------------------
@dataclass
class ProjectInfo:
    """银行询证函公共项目与回函信息（一次填写，自动记住）。"""

    firm_name: str = _TPL_FIRM
    audit_year: str = "2025"
    confirm_date: str = _TPL_CONFIRM_DATE
    cancel_period: str = _TPL_CANCEL_PERIOD
    return_address: str = _TPL_ADDRESS
    contact_person: str = _TPL_CONTACT
    contact_phone: str = _TPL_PHONE
    postal_code: str = _TPL_POSTAL
    contact_email: str = _TPL_EMAIL
    sign_date: str = ""  # 如 "2026-12-15"，留空则落款日期打下划线留白手填

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "ProjectInfo":
        defaults = cls()
        return cls(
            firm_name=str(data.get("firm_name", defaults.firm_name)),
            audit_year=str(data.get("audit_year", defaults.audit_year)),
            confirm_date=str(data.get("confirm_date", defaults.confirm_date)),
            cancel_period=str(data.get("cancel_period", defaults.cancel_period)),
            return_address=str(data.get("return_address", defaults.return_address)),
            contact_person=str(data.get("contact_person", defaults.contact_person)),
            contact_phone=str(data.get("contact_phone", defaults.contact_phone)),
            postal_code=str(data.get("postal_code", defaults.postal_code)),
            contact_email=str(data.get("contact_email", defaults.contact_email)),
            sign_date=str(data.get("sign_date", defaults.sign_date)),
        )


def derive_cancel_period(audit_year: str, confirm_date: str) -> str:
    """根据审计年度与函证基准日自动推算第3项注销账户期间。"""
    y = re.sub(r"\D+", "", str(audit_year or ""))
    cd = str(confirm_date or "").strip()
    if len(y) == 4 and cd:
        return f"自{y}年01月01日起至{cd}期间"
    return _TPL_CANCEL_PERIOD


def get_config_file_path() -> Path:
    return get_app_data_dir() / "bank_tool_config.json"


def load_project_info(config_path: Optional[str] = None) -> ProjectInfo:
    p = Path(config_path) if config_path else get_config_file_path()
    if not p.is_file():
        return ProjectInfo()
    try:
        raw = json.loads(p.read_text(encoding="utf-8"))
        return ProjectInfo.from_dict(raw.get("project_info", raw))
    except Exception:
        return ProjectInfo()


def save_project_info(info: ProjectInfo, config_path: Optional[str] = None) -> str:
    p = Path(config_path) if config_path else get_config_file_path()
    p.parent.mkdir(parents=True, exist_ok=True)
    payload = {"version": 1, "project_info": info.to_dict()}
    p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return str(p)


@dataclass
class ColumnMapping:
    """Excel 清单各列到银行询证函固定字段的映射。"""

    # 5 个核心必填字段
    company: str = ""
    balance: str = ""
    account_no: str = ""
    bank_header: str = ""
    index_no: str = ""
    # 表 1 可选扩展字段（未映射或为空时自动填充标准默认值）
    currency: str = ""
    interest_rate: str = ""
    account_type: str = ""
    is_cash_pool: str = ""
    start_date: str = ""
    end_date: str = ""
    is_restricted: str = ""
    remark: str = ""

    def missing_required(self) -> List[str]:
        labels = [
            ("company", "单位名称"),
            ("balance", "账户余额"),
            ("account_no", "银行账号"),
            ("bank_header", "函证抬头"),
            ("index_no", "索引号"),
        ]
        return [lbl for attr, lbl in labels if not getattr(self, attr)]


@dataclass
class ExcelRow:
    row_number: int
    hidden: bool
    values: Dict[str, Any]
    display_values: Dict[str, str]


@dataclass
class ExcelDataset:
    sheet_names: List[str]
    active_sheet: str
    header_row: int
    headers: List[str]
    rows: List[ExcelRow]
    visible_count: int
    hidden_count: int


@dataclass
class BankGenerationConfig:
    """特化版银行询证函批量生成配置（所有高阶增强项均默认关闭）。"""

    excel_path: str
    output_dir: str
    project_info: ProjectInfo = field(default_factory=ProjectInfo)
    column_mapping: Optional[ColumnMapping] = None
    template_path: Optional[str] = None  # None 时固定使用内置标准版脱敏模板
    sheet_name: Optional[str] = None
    header_row: int = 1
    filename_pattern: str = "{索引号}_{单位名称}"
    group_by_column: str = ""
    merge_same_company_bank: bool = False
    skip_hidden_rows: bool = False
    selected_row_numbers: Optional[Set[int]] = None
    overwrite: bool = True
    export_merged_print_docx: bool = False
    merged_print_filename: str = "全部合并打印版.docx"
    export_pdf: bool = False
    export_ledger: bool = False
    ledger_filename: str = "发函控制清单.xlsx"


@dataclass
class GenerationItemResult:
    row_number: int
    output_path: str
    status: str  # "ok" | "error"
    message: str
    row_numbers: List[int] = field(default_factory=list)
    merged_count: int = 1
    pdf_path: str = ""


@dataclass
class PdfExportSummary:
    total: int = 0
    succeeded: int = 0
    failed: int = 0
    engine_name: str = ""
    pdf_dir: str = ""
    pdf_paths: Dict[str, str] = field(default_factory=dict)
    errors: List[str] = field(default_factory=list)


@dataclass
class GenerationSummary:
    total: int
    succeeded: int
    failed: int
    output_dir: str
    items: List[GenerationItemResult] = field(default_factory=list)
    merged_print_path: str = ""
    pdf_dir: str = ""
    pdf_succeeded: int = 0
    pdf_failed: int = 0
    pdf_engine: str = ""
    pdf_error: str = ""
    ledger_path: str = ""


# ----------------------------------------------------------------------
# 数值格式化与 Excel 加载/智能列匹配
# ----------------------------------------------------------------------
def format_text(raw_val: Any, default: str = "") -> str:
    """文本格式化：严格保留银行账号前导零，避免纯整数浮点出现 .0。"""
    if raw_val is None:
        return default
    if isinstance(raw_val, str):
        s = raw_val.strip()
        return s if s else default
    if isinstance(raw_val, bool):
        return str(raw_val)
    if isinstance(raw_val, _dt.datetime):
        return raw_val.strftime("%Y-%m-%d")
    if isinstance(raw_val, _dt.date):
        return raw_val.strftime("%Y-%m-%d")
    if isinstance(raw_val, int):
        return str(raw_val)
    if isinstance(raw_val, float):
        if raw_val.is_integer():
            return str(int(raw_val))
        return format(Decimal(str(raw_val)).normalize(), "f")
    s = str(raw_val).strip()
    return s if s else default


def format_balance(raw_val: Any) -> str:
    """金额格式化为标准千分位两位小数（Decimal + ROUND_HALF_UP）。"""
    if raw_val is None:
        return "0.00"
    if isinstance(raw_val, bool):
        return str(raw_val)
    cleaned = str(raw_val).replace(",", "").replace("￥", "").replace("¥", "").strip()
    if not cleaned:
        return "0.00"
    try:
        dec = Decimal(cleaned).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        return f"{dec:,.2f}"
    except InvalidOperation:
        return str(raw_val).strip()


def load_excel_data(
    excel_path: str,
    sheet_name: Optional[str] = None,
    header_row: int = 1,
) -> ExcelDataset:
    path = Path(excel_path)
    if not path.is_file():
        raise FileNotFoundError(f"找不到 Excel 清单文件：{excel_path}")
    if header_row < 1:
        raise ValueError("表头行号必须大于等于 1")

    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet_names = list(wb.sheetnames)
        if not sheet_names:
            raise ValueError("Excel 文件中没有任何工作表")
        if sheet_name:
            if sheet_name not in sheet_names:
                raise ValueError(f"Excel 工作表不存在：{sheet_name}")
            ws = wb[sheet_name]
            active_sheet = sheet_name
        else:
            ws = wb.active
            active_sheet = ws.title

        max_col = ws.max_column or 0
        max_row = ws.max_row or 0

        col_indices: List[int] = []
        raw_headers: Dict[int, str] = {}
        for c in range(1, max_col + 1):
            hdr_val = ws.cell(header_row, c).value
            hdr_text = format_text(hdr_val)
            has_data = bool(hdr_text)
            if not has_data:
                for r in range(header_row + 1, max_row + 1):
                    v = ws.cell(r, c).value
                    if v is not None and str(v).strip() != "":
                        has_data = True
                        break
            if has_data:
                col_indices.append(c)
                raw_headers[c] = hdr_text or f"列{get_column_letter(c)}"

        headers: List[str] = []
        col_to_header: Dict[int, str] = {}
        seen_counts: Dict[str, int] = {}
        reserved = set(raw_headers.values())
        used = set()
        for c in col_indices:
            base = raw_headers[c]
            cnt = seen_counts.get(base, 0) + 1
            unique = base
            if cnt > 1:
                unique = f"{base}({cnt})"
                while unique in reserved or unique in used:
                    cnt += 1
                    unique = f"{base}({cnt})"
            seen_counts[base] = cnt
            used.add(unique)
            headers.append(unique)
            col_to_header[c] = unique

        rows: List[ExcelRow] = []
        visible_count = 0
        hidden_count = 0

        for r in range(header_row + 1, max_row + 1):
            values: Dict[str, Any] = {}
            display_values: Dict[str, str] = {}
            non_empty = False
            for c in col_indices:
                h_name = col_to_header[c]
                val = ws.cell(r, c).value
                values[h_name] = val
                disp = format_text(val)
                display_values[h_name] = disp
                if disp != "":
                    non_empty = True
            if not non_empty:
                continue

            is_hidden = bool(ws.row_dimensions[r].hidden)
            if is_hidden:
                hidden_count += 1
            else:
                visible_count += 1

            rows.append(
                ExcelRow(
                    row_number=r,
                    hidden=is_hidden,
                    values=values,
                    display_values=display_values,
                )
            )

        return ExcelDataset(
            sheet_names=sheet_names,
            active_sheet=active_sheet,
            header_row=header_row,
            headers=headers,
            rows=rows,
            visible_count=visible_count,
            hidden_count=hidden_count,
        )
    finally:
        wb.close()


def _pick_header(
    headers: Sequence[str],
    exact_candidates: Sequence[str],
    keyword_candidates: Sequence[str],
    exclude_keywords: Sequence[str] = (),
) -> str:
    for cand in exact_candidates:
        if cand in headers:
            return cand
    for kw in keyword_candidates:
        for h in headers:
            if kw in h and not any(ex in h for ex in exclude_keywords):
                return h
    return ""


def auto_match_bank_columns(headers: Sequence[str]) -> ColumnMapping:
    """自动匹配银行询证函所需的核心列与可选明细列。"""
    return ColumnMapping(
        company=_pick_header(
            headers,
            ("单位名称-最新名称", "被审计单位", "单位名称", "公司名称", "账户名称"),
            ("单位名称", "被审计", "公司", "账户名称", "企业名称", "名称"),
            exclude_keywords=("旧", "银行", "抬头"),
        ),
        balance=_pick_header(
            headers,
            ("25/12/31余额", "账户余额", "银行余额", "期末余额", "余额"),
            ("余额", "金额"),
            exclude_keywords=("差异", "核对"),
        ),
        account_no=_pick_header(
            headers,
            ("账号", "银行账号", "账户号"),
            ("账号", "账户号", "卡号"),
        ),
        bank_header=_pick_header(
            headers,
            ("函证抬头", "银行抬头", "发函银行", "银行名称", "开户银行"),
            ("抬头", "发函银行", "银行名称", "开户行", "银行"),
            exclude_keywords=("账号", "余额", "索引"),
        ),
        index_no=_pick_header(
            headers,
            ("索引号", "函证索引号", "函证编号", "编号"),
            ("索引", "编号"),
        ),
        currency=_pick_header(headers, ("币种",), ("币种",)),
        interest_rate=_pick_header(headers, ("利率",), ("利率",)),
        account_type=_pick_header(headers, ("账户类型", "账户性质"), ("账户类型", "账户性质")),
        is_cash_pool=_pick_header(headers, ("资金归集", "是否资金归集"), ("资金归集", "资金池")),
        start_date=_pick_header(headers, ("起始日期", "起息日"), ("起始日期", "起息")),
        end_date=_pick_header(headers, ("终止日期", "到期日"), ("终止日期", "到期")),
        is_restricted=_pick_header(headers, ("使用限制", "是否冻结", "是否存在限制"), ("限制", "冻结", "担保")),
        remark=_pick_header(headers, ("备注",), ("备注",)),
    )


def sanitize_path_component(name: str, max_len: int = 120) -> str:
    cleaned = _INVALID_FILENAME_CHARS_RE.sub("_", str(name or ""))
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(" .")
    return cleaned


def render_bank_filename(
    pattern: str,
    row: ExcelRow,
    col_map: ColumnMapping,
) -> str:
    """渲染输出 .docx 文件名，同时支持逻辑字段名（索引号/单位名称/函证抬头/账号）与原始 Excel 表头名。"""
    logical_values = {
        "索引号": row.display_values.get(col_map.index_no, ""),
        "单位名称": row.display_values.get(col_map.company, ""),
        "函证抬头": row.display_values.get(col_map.bank_header, ""),
        "账号": row.display_values.get(col_map.account_no, ""),
        "行号": str(row.row_number),
    }

    def repl(m: re.Match[str]) -> str:
        key = m.group(1).strip()
        if key in row.display_values:
            return row.display_values[key]
        if key in logical_values:
            return logical_values[key]
        return ""

    effective = (pattern or "").strip() or "{索引号}_{单位名称}"
    rendered = _PLACEHOLDER_RE.sub(repl, effective)
    if rendered.lower().endswith(".docx"):
        rendered = rendered[:-5]
    stem = sanitize_path_component(rendered)
    if not stem or stem.strip("_") == "":
        stem = sanitize_path_component(
            f"{logical_values['索引号']}_{logical_values['单位名称']}"
            or f"银行询证函_第{row.row_number}行"
        )
    return f"{stem}.docx"


# ----------------------------------------------------------------------
# Word XML 精准替换与表 1 一对多多行克隆
# ----------------------------------------------------------------------
def _set_t_preserve(t_el: ET._Element, text: str) -> None:
    t_el.text = text
    if text and (text[0].isspace() or text[-1].isspace()):
        t_el.set(f"{{{XML_NS}}}space", "preserve")
    elif f"{{{XML_NS}}}space" in t_el.attrib:
        del t_el.attrib[f"{{{XML_NS}}}space"]


def _replace_in_paragraph(
    p_el: ET._Element, old: str, new: str, start_offset: int = 0
) -> int:
    """替换段落中从 start_offset 起的首个匹配项；命中返回下一次搜索起点，未命中返回 -1。"""
    if not old or old == new:
        return -1
    t_nodes = p_el.xpath(".//w:t", namespaces=NS)
    if not t_nodes:
        return -1
    spans = []
    parts = []
    cur = 0
    for t in t_nodes:
        s = t.text or ""
        parts.append(s)
        spans.append((cur, cur + len(s), t))
        cur += len(s)
    full = "".join(parts)
    pos = full.find(old, start_offset)
    if pos == -1:
        return -1
    end = pos + len(old)
    overlapping = [(s, e, t) for s, e, t in spans if e > pos and s < end]
    if not overlapping:
        return -1
    f_s, _f_e, f_t = overlapping[0]
    f_txt = f_t.text or ""
    head = f_txt[: pos - f_s]
    if len(overlapping) == 1:
        tail = f_txt[end - f_s :]
        _set_t_preserve(f_t, head + new + tail)
    else:
        _set_t_preserve(f_t, head + new)
        for _ms, _me, mt in overlapping[1:-1]:
            mt.text = ""
        l_s, _l_e, l_t = overlapping[-1]
        l_txt = l_t.text or ""
        _set_t_preserve(l_t, l_txt[end - l_s :])
    return pos + len(new)


def _replace_all_in_paragraph(p_el: ET._Element, old: str, new: str) -> None:
    """安全替换段落中的全部匹配项，每次前进到新文本末尾，杜绝子串自包含导致的死循环。"""
    if not old or old == new:
        return
    offset = 0
    while True:
        next_offset = _replace_in_paragraph(p_el, old, new, offset)
        if next_offset == -1:
            break
        offset = next_offset


def _set_cell_text_keep_style(tc_el: ET._Element, new_text: str) -> None:
    """替换表格单元格文本，完整保留第一个 run 的字体/字号/对齐属性。"""
    p_list = tc_el.findall(f"{{{W_NS}}}p")
    if not p_list:
        return
    p0 = p_list[0]
    t_nodes = p0.xpath(".//w:t", namespaces=NS)
    if t_nodes:
        # 若原本有左右空格包装 run（如表1余额单元格 [' ', '125,000.00', ' ']），保留结构写中间或首个非空
        non_ws = [t for t in t_nodes if (t.text or "").strip()]
        target = non_ws[0] if non_ws else t_nodes[0]
        _set_t_preserve(target, new_text)
        for other in t_nodes:
            if other is not target and (other.text or "").strip():
                other.text = ""
    else:
        r = ET.SubElement(p0, f"{{{W_NS}}}r")
        t = ET.SubElement(r, f"{{{W_NS}}}t")
        _set_t_preserve(t, new_text)


def _update_signature_date_paragraph(root: ET._Element, sign_date_raw: str) -> None:
    """更新落款日期行（保留原有的单下划线加粗样式；留空时保持下划线空白供手填）。"""
    sign_p = None
    for p in root.xpath(".//w:p", namespaces=NS):
        txt = "".join(t.text or "" for t in p.xpath(".//w:t", namespaces=NS))
        if "2026" in txt and "年" in txt and "月" in txt and "日" in txt:
            sign_p = p
            break
    if sign_p is None:
        return

    raw = str(sign_date_raw or "").strip()
    if not raw:
        y_str, m_str, d_str = "      ", "    ", "    "
    else:
        m = _DATE_YMD_RE.match(raw)
        if m:
            y_str = f" {int(m.group(1)):04d} "
            m_str = f" {int(m.group(2)):02d} "
            d_str = f" {int(m.group(3)):02d} "
        else:
            # 非标准日期文本时直接整体替换年份并清空月日，避免丢信息
            y_str, m_str, d_str = f" {raw} ", "  ", "  "

    runs = sign_p.findall(f"{{{W_NS}}}r")
    # 在保留原样式前提下按 年 / 月 / 日 三个锚点精准写入三段下划线值
    t_nodes = [t for r in runs for t in r.findall(f"{{{W_NS}}}t")]
    year_idx = next((i for i, t in enumerate(t_nodes) if (t.text or "").strip() == "年"), -1)
    month_idx = next((i for i, t in enumerate(t_nodes) if (t.text or "").strip() == "月"), -1)
    day_idx = next((i for i, t in enumerate(t_nodes) if (t.text or "").strip() == "日"), -1)

    if year_idx > 0 and month_idx > year_idx and day_idx > month_idx:
        _set_t_preserve(t_nodes[0], y_str)
        for i in range(1, year_idx):
            t_nodes[i].text = ""
        _set_t_preserve(t_nodes[year_idx + 1], m_str)
        for i in range(year_idx + 2, month_idx):
            t_nodes[i].text = ""
        _set_t_preserve(t_nodes[month_idx + 1], d_str)
        for i in range(month_idx + 2, day_idx):
            t_nodes[i].text = ""


def _fill_deposit_table_row(
    tr_el: ET._Element,
    row: ExcelRow,
    col_map: ColumnMapping,
) -> None:
    """将一条银行存款明细填入表 1（1.银行存款）的 11 个单元格。"""
    tcs = tr_el.findall(f"{{{W_NS}}}tc")
    if len(tcs) < 6:
        return

    company = row.display_values.get(col_map.company, "")
    account_no = row.display_values.get(col_map.account_no, "")
    balance_str = format_balance(row.values.get(col_map.balance))

    cell_values: List[Tuple[int, str]] = [
        (0, company),
        (1, account_no),
        (5, balance_str),
    ]

    optional_specs = [
        (2, col_map.currency, "人民币(CNY)"),
        (3, col_map.interest_rate, "活期"),
        (4, col_map.account_type, "一般存款账户"),
        (6, col_map.is_cash_pool, "否"),
        (7, col_map.start_date, "活期"),
        (8, col_map.end_date, "活期"),
        (9, col_map.is_restricted, "否"),
        (10, col_map.remark, "无"),
    ]
    for c_idx, mapped_col, default_val in optional_specs:
        if c_idx < len(tcs) and mapped_col:
            val = row.display_values.get(mapped_col, "") or default_val
            cell_values.append((c_idx, val))

    for c_idx, val in cell_values:
        if c_idx < len(tcs):
            _set_cell_text_keep_style(tcs[c_idx], val)


def read_template_bytes_map(template_path: Optional[str] = None) -> Dict[str, bytes]:
    path = Path(template_path) if template_path else get_builtin_word_template_path()
    if not path.is_file():
        raise FileNotFoundError(f"找不到 Word 模板文件：{path}")
    with zipfile.ZipFile(path, "r") as zin:
        return {item.filename: zin.read(item.filename) for item in zin.infolist()}


def generate_bank_confirmation_docx(
    template_bytes_map: Dict[str, bytes],
    out_path: str,
    rows: Sequence[ExcelRow],
    col_map: ColumnMapping,
    project_info: ProjectInfo,
) -> None:
    """生成一份独立的银行询证函 .docx（支持单账户或同银行多账户自动扩展表 1 多行）。"""
    if not rows:
        raise ValueError("生成询证函至少需要 1 条有效记录")

    primary = rows[0]
    root = ET.fromstring(template_bytes_map["word/document.xml"])

    # 1. 先定位「1.银行存款」表（第 2 个表格，11 列），处理明细行克隆与填充
    tables = root.xpath(".//w:tbl", namespaces=NS)
    deposit_tr_set: Set[ET._Element] = set()
    if len(tables) >= 2:
        deposit_tbl = tables[1]
        tr_list = deposit_tbl.findall(f"{{{W_NS}}}tr")
        if len(tr_list) >= 2:
            tmpl_tr = tr_list[1]
            insert_pos = list(deposit_tbl).index(tmpl_tr)
            tr_instances: List[ET._Element] = [tmpl_tr]
            for idx_copy in range(1, len(rows)):
                cloned = copy.deepcopy(tmpl_tr)
                deposit_tbl.insert(insert_pos + idx_copy, cloned)
                tr_instances.append(cloned)
            for tr_el, row_item in zip(tr_instances, rows):
                deposit_tr_set.add(tr_el)
                _fill_deposit_table_row(tr_el, row_item, col_map)

    # 2. 替换非表 1 明细行区域的所有项目信息与函证主体信息
    audit_year_clean = re.sub(r"年度$", "", (project_info.audit_year or "2025").strip()) or "2025"
    cancel_period = (project_info.cancel_period or "").strip() or derive_cancel_period(
        audit_year_clean, project_info.confirm_date
    )

    body_replacements = [
        (_TPL_INDEX, primary.display_values.get(col_map.index_no, "")),
        (_TPL_COMPANY, primary.display_values.get(col_map.company, "")),
        (_TPL_BANK, primary.display_values.get(col_map.bank_header, "")),
        (_TPL_ACCOUNT, primary.display_values.get(col_map.account_no, "")),
        (_TPL_FIRM, project_info.firm_name.strip() or _TPL_FIRM),
        (_TPL_ADDRESS, project_info.return_address.strip() or _TPL_ADDRESS),
        (_TPL_CONTACT, project_info.contact_person.strip() or _TPL_CONTACT),
        (_TPL_EMAIL, project_info.contact_email.strip() or _TPL_EMAIL),
        (_TPL_PHONE, project_info.contact_phone.strip() or _TPL_PHONE),
        (_TPL_POSTAL, project_info.postal_code.strip() or _TPL_POSTAL),
        (_TPL_CANCEL_PERIOD, cancel_period),
        (_TPL_CONFIRM_DATE, project_info.confirm_date.strip() or _TPL_CONFIRM_DATE),
        (_TPL_AUDIT_YEAR, f"{audit_year_clean}年度"),
    ]

    tr_tag = f"{{{W_NS}}}tr"
    for p in root.xpath(".//w:p", namespaces=NS):
        # 跳过已经精确填充好的表 1 明细行
        cur = p.getparent()
        in_deposit = False
        while cur is not None:
            if cur.tag == tr_tag and cur in deposit_tr_set:
                in_deposit = True
                break
            cur = cur.getparent()
        if in_deposit:
            continue
        for old, new in body_replacements:
            _replace_all_in_paragraph(p, old, new)

    # 3. 更新落款日期
    _update_signature_date_paragraph(root, project_info.sign_date)

    # 4. 确保无任何残留黄色高亮
    for hl in root.xpath(".//w:highlight", namespaces=NS):
        parent = hl.getparent()
        if parent is not None:
            parent.remove(hl)

    new_doc_xml = ET.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    out_file = Path(out_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_file, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in template_bytes_map.items():
            if name == "word/document.xml":
                zout.writestr(name, new_doc_xml)
            else:
                zout.writestr(name, data)


# ----------------------------------------------------------------------
# 合并打印总档、批量转 PDF、导出发函控制清单 Excel
# ----------------------------------------------------------------------
def merge_docx_files(docx_paths: Sequence[str], output_path: str) -> str:
    valid_paths = [Path(p) for p in docx_paths if p and Path(p).is_file()]
    if not valid_paths:
        raise ValueError("没有可供合并的有效 .docx 文件")

    out_file = Path(output_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(valid_paths[0], "r") as zbase:
        base_map = {item.filename: zbase.read(item.filename) for item in zbase.infolist()}

    base_root = ET.fromstring(base_map["word/document.xml"])
    base_body = base_root.find(f"{{{W_NS}}}body")
    if base_body is None:
        raise ValueError("基础 Word 文档缺少 w:body 节点")

    sect_pr_tag = f"{{{W_NS}}}sectPr"
    saved_sect_pr = None
    for child in list(base_body):
        if child.tag == sect_pr_tag:
            saved_sect_pr = child
            base_body.remove(child)

    for next_path in valid_paths[1:]:
        pb_p = ET.Element(f"{{{W_NS}}}p")
        pb_r = ET.SubElement(pb_p, f"{{{W_NS}}}r")
        pb_br = ET.SubElement(pb_r, f"{{{W_NS}}}br")
        pb_br.set(f"{{{W_NS}}}type", "page")
        base_body.append(pb_p)

        with zipfile.ZipFile(next_path, "r") as znext:
            next_root = ET.fromstring(znext.read("word/document.xml"))
        next_body = next_root.find(f"{{{W_NS}}}body")
        if next_body is None:
            continue
        for child in next_body:
            if child.tag == sect_pr_tag:
                continue
            base_body.append(copy.deepcopy(child))

    if saved_sect_pr is not None:
        base_body.append(saved_sect_pr)

    base_map["word/document.xml"] = ET.tostring(
        base_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    with zipfile.ZipFile(out_file, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in base_map.items():
            zout.writestr(name, data)

    return str(out_file)


def export_docx_to_pdf(
    docx_paths: Sequence[str],
    pdf_output_dir: Optional[str] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> PdfExportSummary:
    valid_paths = [Path(p).resolve() for p in docx_paths if p and Path(p).is_file()]
    summary = PdfExportSummary(total=len(valid_paths))
    if not valid_paths:
        return summary

    if pdf_output_dir:
        pdf_root = Path(pdf_output_dir).resolve()
        pdf_root.mkdir(parents=True, exist_ok=True)
        summary.pdf_dir = str(pdf_root)
    else:
        pdf_root = None

    if sys.platform != "win32":
        summary.failed = len(valid_paths)
        summary.errors.append("仅 Windows 系统支持调用本机 Word/WPS 自动转 PDF。")
        return summary

    try:
        import pythoncom  # type: ignore[import-not-found]
        import win32com.client  # type: ignore[import-not-found]
    except Exception:
        summary.failed = len(valid_paths)
        summary.errors.append("当前运行环境未包含 pywin32 COM 组件，无法自动转 PDF。")
        return summary

    pythoncom.CoInitialize()
    word_app = None
    try:
        for prog_id, label in (
            ("Word.Application", "Microsoft Word"),
            ("Kwps.Application", "WPS Office"),
            ("KWPS.Application", "WPS Office"),
            ("wps.Application", "WPS Office"),
        ):
            try:
                word_app = win32com.client.DispatchEx(prog_id)
                summary.engine_name = label
                break
            except Exception:
                word_app = None

        if word_app is None:
            summary.failed = len(valid_paths)
            summary.errors.append(
                "未检测到可用的 Microsoft Word 或 WPS Office，已跳过 PDF 导出（Word 文件已正常生成）。"
            )
            return summary

        try:
            word_app.Visible = False
        except Exception:
            pass
        try:
            word_app.DisplayAlerts = 0
        except Exception:
            pass

        for idx, src in enumerate(valid_paths, start=1):
            dst = (pdf_root / f"{src.stem}.pdf") if pdf_root else src.with_suffix(".pdf")
            dst.parent.mkdir(parents=True, exist_ok=True)
            doc = None
            try:
                doc = word_app.Documents.Open(str(src), ReadOnly=True)
                try:
                    doc.SaveAs2(str(dst), FileFormat=17)
                except Exception:
                    doc.SaveAs(str(dst), FileFormat=17)
                summary.pdf_paths[str(src)] = str(dst)
                summary.succeeded += 1
            except Exception as exc:  # noqa: BLE001
                summary.failed += 1
                summary.errors.append(f"{src.name} 转 PDF 失败：{exc}")
            finally:
                if doc is not None:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
            if progress_callback is not None:
                progress_callback(idx, len(valid_paths), str(dst))
    finally:
        if word_app is not None:
            try:
                word_app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return summary


def _col_display_width(text: str) -> int:
    return sum(2 if ord(ch) > 127 else 1 for ch in str(text or ""))


def export_control_ledger(
    summary: GenerationSummary,
    dataset: ExcelDataset,
    col_map: ColumnMapping,
    config: BankGenerationConfig,
    ledger_path: Optional[str] = None,
) -> str:
    out_root = Path(config.output_dir)
    out_root.mkdir(parents=True, exist_ok=True)
    target = Path(ledger_path) if ledger_path else (out_root / config.ledger_filename)
    target.parent.mkdir(parents=True, exist_ok=True)

    row_by_num = {r.row_number: r for r in dataset.rows}
    include_pdf = bool(config.export_pdf or any(it.pdf_path for it in summary.items))

    headers = [
        "序号",
        "生成状态",
        "输出文件名",
        "合并账户数",
        "Excel行号",
        "函证索引号",
        "被审计单位",
        "函证抬头（银行）",
        "银行账号",
        "余额合计/明细",
    ]
    if include_pdf:
        headers.append("PDF文件")
    headers.extend(["生成时间", "发函/回函追踪备注"])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "发函控制清单"

    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="微软雅黑", size=10, color="1F2937")
    ok_font = Font(name="微软雅黑", size=10, bold=True, color="15803D")
    err_font = Font(name="微软雅黑", size=10, bold=True, color="DC2626")
    stripe_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(headers)
    ws.row_dimensions[1].height = 24
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    now_str = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    widths = [_col_display_width(h) + 4 for h in headers]

    for seq, item in enumerate(summary.items, start=1):
        nums = item.row_numbers if item.row_numbers else [item.row_number]
        src_rows = [row_by_num[n] for n in nums if n in row_by_num]

        rel_out = ""
        if item.output_path:
            try:
                rel_out = str(Path(item.output_path).relative_to(out_root))
            except ValueError:
                rel_out = Path(item.output_path).name

        def join_uniq(col: str) -> str:
            vals: List[str] = []
            for r in src_rows:
                v = r.display_values.get(col, "")
                if v and v not in vals:
                    vals.append(v)
            return " / ".join(vals)

        bals = [format_balance(r.values.get(col_map.balance)) for r in src_rows]
        bal_text = " / ".join(bals)

        row_cells: List[Any] = [
            seq,
            "成功" if item.status == "ok" else f"失败：{item.message}",
            rel_out,
            item.merged_count,
            ", ".join(str(n) for n in nums),
            join_uniq(col_map.index_no),
            join_uniq(col_map.company),
            join_uniq(col_map.bank_header),
            join_uniq(col_map.account_no),
            bal_text,
        ]
        if include_pdf:
            pdf_rel = ""
            if item.pdf_path:
                try:
                    pdf_rel = str(Path(item.pdf_path).relative_to(out_root))
                except ValueError:
                    pdf_rel = Path(item.pdf_path).name
            row_cells.append(pdf_rel)
        row_cells.extend([now_str, ""])
        ws.append(row_cells)

        r_idx = seq + 1
        ws.row_dimensions[r_idx].height = 20
        for c_idx, val in enumerate(row_cells, start=1):
            cell = ws.cell(r_idx, c_idx)
            # A control ledger contains source values, not executable formulas.
            if cell.data_type == "f":
                cell.data_type = "s"
            cell.border = border
            if c_idx == 2:
                cell.font = ok_font if item.status == "ok" else err_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (1, 4, 5):
                cell.font = body_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = body_font
                cell.alignment = Alignment(horizontal="left", vertical="center")
            if seq % 2 == 0:
                cell.fill = stripe_fill
            widths[c_idx - 1] = max(widths[c_idx - 1], min(_col_display_width(str(val)) + 4, 48))

    for c_idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = max(w, 10)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(summary.items) + 1}"
    wb.save(target)
    wb.close()
    return str(target)


def group_bank_rows(
    rows: Sequence[ExcelRow],
    col_map: ColumnMapping,
    merge_same_company_bank: bool,
) -> List[List[ExcelRow]]:
    """按需将同一公司同一银行的多个账户合并到同一份询证函中。"""
    if not merge_same_company_bank:
        return [[r] for r in rows]

    groups: Dict[Tuple[str, str], List[ExcelRow]] = {}
    result: List[List[ExcelRow]] = []
    for r in rows:
        comp = r.display_values.get(col_map.company, "").strip()
        bank = r.display_values.get(col_map.bank_header, "").strip()
        if not comp or not bank:
            result.append([r])
            continue
        key = (comp, bank)
        if key not in groups:
            groups[key] = []
            result.append(groups[key])
        groups[key].append(r)
    return result


def batch_generate_bank_confirmations(
    config: BankGenerationConfig,
    progress_callback: Optional[Callable[[int, int, GenerationItemResult], None]] = None,
) -> GenerationSummary:
    """特化版银行询证函批量生成主入口。"""
    template_bytes_map = read_template_bytes_map(config.template_path)
    dataset = load_excel_data(
        config.excel_path,
        sheet_name=config.sheet_name,
        header_row=config.header_row,
    )
    col_map = config.column_mapping or auto_match_bank_columns(dataset.headers)
    missing = col_map.missing_required()
    if missing:
        raise ValueError(f"以下必填字段未匹配到 Excel 列，请先选择对应列：{'、'.join(missing)}")
    mapped_columns = set(asdict(col_map).values()) | {config.group_by_column}
    missing_columns = sorted(mapped_columns.difference(dataset.headers, {""}))
    if missing_columns:
        raise ValueError(f"Excel 映射列不存在，请重新核对：{'、'.join(missing_columns)}")

    target_rows = [
        r
        for r in dataset.rows
        if (not config.skip_hidden_rows or not r.hidden)
        and (config.selected_row_numbers is None or r.row_number in config.selected_row_numbers)
    ]
    row_groups = group_bank_rows(target_rows, col_map, config.merge_same_company_bank)

    out_root = Path(config.output_dir)
    out_root.mkdir(parents=True, exist_ok=True)

    used_paths_lower: Set[str] = set()
    items: List[GenerationItemResult] = []
    generated_paths: List[str] = []
    succeeded = 0
    failed = 0
    total = len(row_groups)

    for idx, grp in enumerate(row_groups, start=1):
        primary = grp[0]
        row_nums = [r.row_number for r in grp]
        try:
            folder = out_root
            if config.group_by_column:
                grp_val = primary.display_values.get(config.group_by_column, "")
                folder = out_root / (sanitize_path_component(grp_val) or "未分组")

            filename = render_bank_filename(config.filename_pattern, primary, col_map)
            candidate = folder / filename

            stem = candidate.stem
            suffix = candidate.suffix
            seq = 2
            while (
                str(candidate).lower() in used_paths_lower
                or (not config.overwrite and candidate.exists())
            ):
                candidate = folder / f"{stem}_{seq}{suffix}"
                seq += 1

            used_paths_lower.add(str(candidate).lower())

            generate_bank_confirmation_docx(
                template_bytes_map=template_bytes_map,
                out_path=str(candidate),
                rows=grp,
                col_map=col_map,
                project_info=config.project_info,
            )
            item = GenerationItemResult(
                row_number=primary.row_number,
                output_path=str(candidate),
                status="ok",
                message="生成成功" if len(grp) == 1 else f"生成成功（合并 {len(grp)} 个账户）",
                row_numbers=row_nums,
                merged_count=len(grp),
            )
            generated_paths.append(str(candidate))
            succeeded += 1
        except Exception as exc:  # noqa: BLE001
            item = GenerationItemResult(
                row_number=primary.row_number,
                output_path="",
                status="error",
                message=str(exc),
                row_numbers=row_nums,
                merged_count=len(grp),
            )
            failed += 1

        items.append(item)
        if progress_callback is not None:
            progress_callback(idx, total, item)

    summary = GenerationSummary(
        total=total,
        succeeded=succeeded,
        failed=failed,
        output_dir=str(out_root),
        items=items,
    )

    if config.export_merged_print_docx and generated_paths:
        merged_name = sanitize_path_component(config.merged_print_filename) or "全部合并打印版.docx"
        if not merged_name.lower().endswith(".docx"):
            merged_name += ".docx"
        summary.merged_print_path = merge_docx_files(
            generated_paths, str(out_root / merged_name)
        )

    if config.export_pdf and generated_paths:
        pdf_res = export_docx_to_pdf(
            generated_paths, pdf_output_dir=str(out_root / "PDF导出")
        )
        summary.pdf_dir = pdf_res.pdf_dir
        summary.pdf_succeeded = pdf_res.succeeded
        summary.pdf_failed = pdf_res.failed
        summary.pdf_engine = pdf_res.engine_name
        if pdf_res.errors:
            summary.pdf_error = "；".join(pdf_res.errors[:3])
        for it in summary.items:
            if it.output_path:
                key = str(Path(it.output_path).resolve())
                if key in pdf_res.pdf_paths:
                    it.pdf_path = pdf_res.pdf_paths[key]

    if config.export_ledger:
        ledger_name = sanitize_path_component(config.ledger_filename) or "发函控制清单.xlsx"
        if not ledger_name.lower().endswith(".xlsx"):
            ledger_name += ".xlsx"
        summary.ledger_path = export_control_ledger(
            summary, dataset, col_map, config, ledger_path=str(out_root / ledger_name)
        )

    return summary
