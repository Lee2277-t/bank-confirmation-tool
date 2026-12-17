# -*- coding: utf-8 -*-
"""银行询证函批量生成工具（特化版）- 中文桌面界面（100% 离线）。

设计定位：
- 固定内置标准脱敏版《银行询证函（格式一）》Word 模板，打开即可使用，无需反复选模板。
- 顶部一键导出内置脱敏 Excel 参考样例与 Word 模板，支持「试用内置样例」3 秒体验全流程。
- 一次填写事务所与回函信息自动记住；导入 Excel 后自动匹配 5 个必填列与 8 个可选明细列。
- 全部高阶审计增强开关（多账户合并、跳过隐藏行、合并打印总档、同步转 PDF、发函控制清单）
  默认关闭，按需勾选开启。
"""

from __future__ import annotations

import ctypes
import os
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Dict, List, Optional, Sequence, Set, Tuple

from core import (
    BUILTIN_EXCEL_FILENAME,
    BUILTIN_WORD_FILENAME,
    BankGenerationConfig,
    ColumnMapping,
    ExcelDataset,
    ExcelRow,
    GenerationItemResult,
    GenerationSummary,
    ProjectInfo,
    auto_match_bank_columns,
    batch_generate_bank_confirmations,
    derive_cancel_period,
    export_reference_file,
    get_app_data_dir,
    get_builtin_excel_sample_path,
    group_bank_rows,
    load_excel_data,
    load_project_info,
    prepare_reference_preview_file,
    render_bank_filename,
    sanitize_path_component,
    save_project_info,
)

APP_TITLE = "银行询证函批量生成工具"

UNMAPPED_REQUIRED_LABEL = "（未匹配，请选择）"
OPTIONAL_DEFAULT_LABEL = "（使用默认标准值）"
NO_GROUP_LABEL = "（不分文件夹，全部平铺）"
NO_SECOND_NAME_COL_LABEL = "（仅用前面一列）"

CHECKED_MARK = "☑"
UNCHECKED_MARK = "☐"

LOGICAL_NAME_TOKENS: Tuple[str, ...] = ("索引号", "单位名称", "函证抬头", "账号", "行号")

FILENAME_SEPARATORS: Dict[str, str] = {
    "下划线 _": "_",
    "短横线 -": "-",
    "空格": " ",
    "无连接符": "",
}

REQUIRED_FIELD_SPECS: Tuple[Tuple[str, str], ...] = (
    ("company", "单位名称"),
    ("balance", "账户余额"),
    ("account_no", "银行账号"),
    ("bank_header", "函证抬头"),
    ("index_no", "索引号"),
)

OPTIONAL_FIELD_SPECS: Tuple[Tuple[str, str, str], ...] = (
    ("currency", "币种", "人民币(CNY)"),
    ("interest_rate", "利率", "活期"),
    ("account_type", "账户类型", "一般存款账户"),
    ("is_cash_pool", "资金归集", "否"),
    ("start_date", "起始日期", "活期"),
    ("end_date", "终止日期", "活期"),
    ("is_restricted", "使用限制", "否"),
    ("remark", "备注", "无"),
)


def enable_high_dpi_awareness() -> None:
    """Windows 高 DPI 适配（容错调用，非 Windows 或旧系统自动跳过）。"""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _open_path_in_system(target_path: str) -> None:
    """使用系统默认程序打开文件或文件夹。"""
    target = Path(target_path)
    if not target.exists():
        raise FileNotFoundError(f"目标路径不存在：{target_path}")
    if sys.platform == "win32":
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


class _WindowsFileDropHook:
    """Windows 原生 WM_DROPFILES 拖放钩子（纯 ctypes 标准库，64 位指针安全，零外部依赖）。"""

    GWL_WNDPROC = -4
    WM_DROPFILES = 0x0233
    WM_NCDESTROY = 0x0082

    def __init__(self, root: tk.Tk, on_drop: Callable[[List[str]], None]) -> None:
        self._root = root
        self._on_drop = on_drop
        self._hwnd: int = 0
        self._old_wndproc: int = 0
        self._wndproc_ref: Optional[object] = None
        self._installed: bool = False
        self._user32: Optional[ctypes.WinDLL] = None
        self._shell32: Optional[ctypes.WinDLL] = None
        self._set_wnd_long: Optional[object] = None

    def install(self) -> bool:
        if sys.platform != "win32" or self._installed:
            return False
        try:
            self._root.update_idletasks()
            inner_hwnd = int(self._root.winfo_id())
            if not inner_hwnd:
                return False

            is_64bit = ctypes.sizeof(ctypes.c_void_p) == 8
            LONG_PTR = ctypes.c_ssize_t
            LRESULT = ctypes.c_ssize_t
            HWND = ctypes.c_void_p
            UINT = ctypes.c_uint
            WPARAM = ctypes.c_size_t
            LPARAM = ctypes.c_ssize_t
            HDROP = ctypes.c_void_p

            user32 = ctypes.WinDLL("user32", use_last_error=True)
            shell32 = ctypes.WinDLL("shell32", use_last_error=True)

            user32.GetParent.argtypes = [HWND]
            user32.GetParent.restype = HWND
            user32.IsWindow.argtypes = [HWND]
            user32.IsWindow.restype = ctypes.c_int

            set_wnd_long = user32.SetWindowLongPtrW if is_64bit else user32.SetWindowLongW
            set_wnd_long.argtypes = [HWND, ctypes.c_int, LONG_PTR]
            set_wnd_long.restype = LONG_PTR

            user32.CallWindowProcW.argtypes = [LONG_PTR, HWND, UINT, WPARAM, LPARAM]
            user32.CallWindowProcW.restype = LRESULT

            shell32.DragAcceptFiles.argtypes = [HWND, ctypes.c_int]
            shell32.DragAcceptFiles.restype = None
            shell32.DragQueryFileW.argtypes = [HDROP, UINT, ctypes.c_wchar_p, UINT]
            shell32.DragQueryFileW.restype = UINT
            shell32.DragFinish.argtypes = [HDROP]
            shell32.DragFinish.restype = None

            parent_hwnd = user32.GetParent(inner_hwnd)
            hwnd = int(parent_hwnd) if parent_hwnd else inner_hwnd
            if not hwnd or not user32.IsWindow(hwnd):
                return False

            WNDPROC_TYPE = ctypes.WINFUNCTYPE(LRESULT, HWND, UINT, WPARAM, LPARAM)

            def _wndproc(h: int, msg: int, wparam: int, lparam: int) -> int:
                if msg == self.WM_DROPFILES:
                    paths: List[str] = []
                    try:
                        count = shell32.DragQueryFileW(wparam, 0xFFFFFFFF, None, 0)
                        for idx in range(count):
                            buf_len = shell32.DragQueryFileW(wparam, idx, None, 0)
                            if buf_len > 0:
                                buf = ctypes.create_unicode_buffer(buf_len + 1)
                                shell32.DragQueryFileW(wparam, idx, buf, buf_len + 1)
                                if buf.value:
                                    paths.append(buf.value)
                    except Exception:
                        pass
                    finally:
                        try:
                            shell32.DragFinish(wparam)
                        except Exception:
                            pass
                    if paths:
                        try:
                            if self._root.winfo_exists():
                                self._root.after(0, self._on_drop, paths)
                        except Exception:
                            pass
                    return 0

                old_proc = self._old_wndproc
                if msg == self.WM_NCDESTROY:
                    self.uninstall()
                if old_proc:
                    return int(user32.CallWindowProcW(old_proc, h, msg, wparam, lparam))
                return 0

            wndproc_cb = WNDPROC_TYPE(_wndproc)
            cb_addr = ctypes.cast(wndproc_cb, ctypes.c_void_p).value
            if not cb_addr:
                return False

            # 先保留引用，防止 SetWindowLongPtrW 生效后触发消息时回调被回收
            self._user32 = user32
            self._shell32 = shell32
            self._set_wnd_long = set_wnd_long
            self._hwnd = hwnd
            self._wndproc_ref = wndproc_cb

            old_proc = int(
                set_wnd_long(hwnd, self.GWL_WNDPROC, ctypes.c_ssize_t(cb_addr).value)
            )
            if not old_proc:
                self._wndproc_ref = None
                self._hwnd = 0
                return False

            self._old_wndproc = old_proc
            self._installed = True
            shell32.DragAcceptFiles(hwnd, 1)
            return True
        except Exception:
            self._installed = False
            return False

    def uninstall(self) -> None:
        if not self._installed:
            return
        self._installed = False
        hwnd = self._hwnd
        old_proc = self._old_wndproc
        user32 = self._user32
        shell32 = self._shell32
        set_wnd_long = self._set_wnd_long
        self._hwnd = 0
        self._old_wndproc = 0
        try:
            if hwnd and user32 is not None and user32.IsWindow(hwnd):
                if shell32 is not None:
                    shell32.DragAcceptFiles(hwnd, 0)
                if old_proc and set_wnd_long is not None:
                    set_wnd_long(
                        hwnd, self.GWL_WNDPROC, ctypes.c_ssize_t(old_proc).value
                    )
        except Exception:
            pass
        finally:
            self._wndproc_ref = None


class BatchGeneratorApp:
    """银行询证函批量生成工具（特化版）主界面控制器。"""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self._configure_window_geometry()

        # 核心数据状态
        self.dataset: Optional[ExcelDataset] = None
        self.selected_row_numbers: Set[int] = set()
        self.column_mapping: ColumnMapping = ColumnMapping()
        self._auto_suggested_output_dir: str = ""
        self._is_generating: bool = False
        self._suppress_mapping_events: bool = False
        self._drop_hook: Optional[_WindowsFileDropHook] = None

        # 区域一：导入 Excel 与输出目录变量
        self.excel_var = tk.StringVar(value="")
        self.output_var = tk.StringVar(value="")
        self.sheet_var = tk.StringVar(value="")
        self.header_row_var = tk.StringVar(value="1")
        self.load_status_var = tk.StringVar(
            value="请拖入/选择 Excel 清单，或点击「试用内置样例」快速体验"
        )

        # 区域二 - 标签页 1：清单预览统计
        self.preview_stats_var = tk.StringVar(value="尚未加载 Excel 清单")

        # 区域二 - 标签页 2：项目与回函信息（从持久化配置加载）
        saved_info = load_project_info()
        self.firm_name_var = tk.StringVar(value=saved_info.firm_name)
        self.audit_year_var = tk.StringVar(value=saved_info.audit_year)
        self.confirm_date_var = tk.StringVar(value=saved_info.confirm_date)
        self.cancel_period_var = tk.StringVar(value=saved_info.cancel_period)
        self.return_address_var = tk.StringVar(value=saved_info.return_address)
        self.contact_person_var = tk.StringVar(value=saved_info.contact_person)
        self.contact_phone_var = tk.StringVar(value=saved_info.contact_phone)
        self.postal_code_var = tk.StringVar(value=saved_info.postal_code)
        self.contact_email_var = tk.StringVar(value=saved_info.contact_email)
        self.sign_date_var = tk.StringVar(value=saved_info.sign_date)
        self.project_saved_hint_var = tk.StringVar(
            value="已自动读取上次保存的回函信息（开始生成时也会自动记住）"
        )

        # 区域二 - 标签页 3：字段列核对映射变量
        self.mapping_vars: Dict[str, tk.StringVar] = {}
        self.mapping_combos: Dict[str, ttk.Combobox] = {}
        self.mapping_badges: Dict[str, ttk.Label] = {}
        for attr, _label in REQUIRED_FIELD_SPECS:
            self.mapping_vars[attr] = tk.StringVar(value=UNMAPPED_REQUIRED_LABEL)
        for attr, _label, _default in OPTIONAL_FIELD_SPECS:
            self.mapping_vars[attr] = tk.StringVar(value=OPTIONAL_DEFAULT_LABEL)

        # 区域三：输出命名、分文件夹与增强选项（全部 5 项增强默认关闭 False）
        self.name_col1_var = tk.StringVar(value="索引号")
        self.name_sep_var = tk.StringVar(value="下划线 _")
        self.name_col2_var = tk.StringVar(value="单位名称")
        self.filename_preview_var = tk.StringVar(value="—")
        self.group_by_var = tk.StringVar(value=NO_GROUP_LABEL)
        self.overwrite_var = tk.BooleanVar(value=True)

        self.merge_same_company_bank_var = tk.BooleanVar(value=False)
        self.skip_hidden_var = tk.BooleanVar(value=False)
        self.export_merged_print_var = tk.BooleanVar(value=False)
        self.export_pdf_var = tk.BooleanVar(value=False)
        self.export_ledger_var = tk.BooleanVar(value=False)

        self.progress_var = tk.DoubleVar(value=0.0)
        self.status_var = tk.StringVar(value="就绪")

        self._setup_style()
        self._build_layout()
        self._bind_events()
        self._install_file_drop_hook()
        self._update_filename_preview()

    # ------------------------------------------------------------------
    # 窗口、样式与界面构建
    # ------------------------------------------------------------------
    def _configure_window_geometry(self) -> None:
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        win_w = min(1080, max(900, sw - 80))
        win_h = min(820, max(640, sh - 90))
        pos_x = max(0, (sw - win_w) // 2)
        pos_y = max(0, (sh - win_h) // 2)
        self.root.geometry(f"{win_w}x{win_h}+{pos_x}+{pos_y}")
        self.root.minsize(880, 620)

    def _setup_style(self) -> None:
        style = ttk.Style(self.root)
        available = set(style.theme_names())
        for preferred in ("vista", "xpnative", "clam", "default"):
            if preferred in available:
                try:
                    style.theme_use(preferred)
                    break
                except tk.TclError:
                    continue

        base_font = ("Microsoft YaHei UI", 9)
        bold_font = ("Microsoft YaHei UI", 9, "bold")
        title_font = ("Microsoft YaHei UI", 11, "bold")

        self.root.option_add("*Font", base_font)
        self.root.configure(background="#F4F6F9")

        style.configure(".", font=base_font)
        style.configure("TFrame", background="#F4F6F9")
        style.configure("Header.TFrame", background="#1E3A5F")
        style.configure(
            "HeaderTitle.TLabel",
            background="#1E3A5F",
            foreground="#FFFFFF",
            font=title_font,
        )
        style.configure("TLabelframe", background="#F4F6F9")
        style.configure(
            "TLabelframe.Label",
            background="#F4F6F9",
            foreground="#1E293B",
            font=bold_font,
        )
        style.configure("TLabel", background="#F4F6F9", foreground="#1F2937")
        style.configure("Muted.TLabel", background="#F4F6F9", foreground="#64748B")
        style.configure(
            "Preview.TLabel",
            background="#F4F6F9",
            foreground="#0B57D0",
            font=bold_font,
        )
        style.configure(
            "Ok.TLabel",
            background="#F4F6F9",
            foreground="#15803D",
            font=bold_font,
        )
        style.configure(
            "Warn.TLabel",
            background="#F4F6F9",
            foreground="#DC2626",
            font=bold_font,
        )
        style.configure("TCheckbutton", background="#F4F6F9")
        style.configure("TNotebook", background="#F4F6F9")
        style.configure("TNotebook.Tab", padding=(14, 5), font=bold_font)
        style.configure("Treeview", rowheight=25, font=base_font)
        style.configure("Treeview.Heading", font=bold_font)
        style.configure("TButton", padding=(9, 4))
        style.configure("Small.TButton", padding=(7, 2))
        style.configure("Accent.TButton", font=bold_font, padding=(14, 5))

    def _build_layout(self) -> None:
        # 顶部清爽深蓝标题栏（左侧仅标题，右侧 2 个实用按钮，不放任何宣传副标题）
        header = tk.Frame(self.root, bg="#1E3A5F", padx=14, pady=7)
        header.pack(fill="x")

        tk.Label(
            header,
            text=APP_TITLE,
            bg="#1E3A5F",
            fg="#FFFFFF",
            font=("Microsoft YaHei UI", 11, "bold"),
        ).pack(side="left")

        btn_cfg = {
            "bg": "#2B4C7E",
            "fg": "#FFFFFF",
            "activebackground": "#3B629C",
            "activeforeground": "#FFFFFF",
            "relief": "flat",
            "bd": 0,
            "padx": 10,
            "pady": 3,
            "cursor": "hand2",
            "font": ("Microsoft YaHei UI", 9),
        }
        self.export_word_btn = tk.Button(
            header,
            text="查看内置 Word 模板",
            command=self._view_word_template,
            **btn_cfg,
        )
        self.export_word_btn.pack(side="right", padx=(8, 0))

        self.export_excel_btn = tk.Button(
            header,
            text="查看 Excel 参考样例",
            command=self._view_excel_sample,
            **btn_cfg,
        )
        self.export_excel_btn.pack(side="right")

        main = ttk.Frame(self.root, padding=(10, 5, 10, 7))
        main.pack(fill="both", expand=True)
        # Row 0: 回函与日期信息（常驻主界面）
        # Row 1: 导入 Excel 与输出目录
        # Row 2: 核心选项卡 Notebook（弹性扩展，保障高 DPI 笔记本不被挤扁）
        # Row 3: 输出命名与批量生成
        main.rowconfigure(2, weight=1, minsize=185)
        main.columnconfigure(0, weight=1)

        self._build_section_project(main)
        self._build_section_files(main)
        self._build_section_notebook(main)
        self._build_section_execution(main)

    def _build_section_project(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(
            parent,
            text="一、回函与日期信息（可直接填写，自动记住）",
            padding=(10, 4),
        )
        frame.grid(row=0, column=0, sticky="ew", pady=(0, 5))
        frame.columnconfigure(0, weight=1)

        # Row 0: 会计师事务所 + 审计年度 + 函证基准日 + 落款日期（带今天/留空）
        r0 = ttk.Frame(frame)
        r0.grid(row=0, column=0, sticky="ew", pady=1)
        ttk.Label(r0, text="会计师事务所：").pack(side="left")
        ttk.Entry(r0, textvariable=self.firm_name_var).pack(
            side="left", fill="x", expand=True, padx=(2, 10)
        )
        ttk.Label(r0, text="审计年度：").pack(side="left")
        ttk.Entry(r0, textvariable=self.audit_year_var, width=6).pack(
            side="left", padx=(2, 10)
        )
        ttk.Label(r0, text="基准日：").pack(side="left")
        ttk.Entry(r0, textvariable=self.confirm_date_var, width=14).pack(
            side="left", padx=(2, 10)
        )
        ttk.Label(r0, text="落款日期：").pack(side="left")
        ttk.Entry(r0, textvariable=self.sign_date_var, width=11).pack(
            side="left", padx=(2, 4)
        )
        ttk.Button(
            r0, text="今天", style="Small.TButton", command=self._fill_sign_date_today
        ).pack(side="left")
        ttk.Button(
            r0, text="留空", style="Small.TButton", command=self._clear_sign_date
        ).pack(side="left", padx=(3, 0))

        # Row 1: 联系人 + 电话 + 邮编 + 电子邮箱
        r1 = ttk.Frame(frame)
        r1.grid(row=1, column=0, sticky="ew", pady=2)
        ttk.Label(r1, text="联系人：").pack(side="left")
        ttk.Entry(r1, textvariable=self.contact_person_var, width=14).pack(
            side="left", padx=(2, 10)
        )
        ttk.Label(r1, text="电话：").pack(side="left")
        ttk.Entry(r1, textvariable=self.contact_phone_var, width=15).pack(
            side="left", padx=(2, 10)
        )
        ttk.Label(r1, text="邮编：").pack(side="left")
        ttk.Entry(r1, textvariable=self.postal_code_var, width=9).pack(
            side="left", padx=(2, 10)
        )
        ttk.Label(r1, text="电子邮箱：").pack(side="left")
        ttk.Entry(r1, textvariable=self.contact_email_var).pack(
            side="left", fill="x", expand=True, padx=(2, 0)
        )

        # Row 2: 回函地址 + 保存默认按钮
        r2 = ttk.Frame(frame)
        r2.grid(row=2, column=0, sticky="ew", pady=1)
        ttk.Label(r2, text="回函地址：").pack(side="left")
        ttk.Entry(r2, textvariable=self.return_address_var).pack(
            side="left", fill="x", expand=True, padx=(2, 8)
        )
        ttk.Button(
            r2,
            text="保存为默认",
            style="Small.TButton",
            command=self._save_project_info_clicked,
        ).pack(side="right")

    def _build_section_files(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(
            parent,
            text="二、导入 Excel 清单与输出目录（支持直接拖入 .xlsx / 文件夹）",
            padding=(10, 4),
        )
        frame.grid(row=1, column=0, sticky="ew", pady=(0, 5))
        frame.columnconfigure(1, weight=1)

        # Row 0: Excel 清单路径 + 浏览 + 试用内置样例
        ttk.Label(frame, text="Excel 清单 (.xlsx)：").grid(
            row=0, column=0, sticky="w", pady=2
        )
        ttk.Entry(frame, textvariable=self.excel_var).grid(
            row=0, column=1, sticky="ew", padx=(6, 8), pady=2
        )
        excel_btns = ttk.Frame(frame)
        excel_btns.grid(row=0, column=2, sticky="e", pady=2)
        ttk.Button(
            excel_btns, text="浏览...", width=9, command=self._browse_excel
        ).pack(side="left")
        ttk.Button(
            excel_btns,
            text="试用内置样例",
            command=self._load_builtin_sample,
        ).pack(side="left", padx=(6, 0))

        # Row 1: 输出文件夹 + 浏览
        ttk.Label(frame, text="输出文件夹：").grid(row=1, column=0, sticky="w", pady=2)
        ttk.Entry(frame, textvariable=self.output_var).grid(
            row=1, column=1, sticky="ew", padx=(6, 8), pady=2
        )
        ttk.Button(
            frame, text="浏览...", width=9, command=self._browse_output_dir
        ).grid(row=1, column=2, sticky="w", pady=2)

        # Row 2: 工作表 + 表头行号 + 重新读取 + 状态提示
        row2 = ttk.Frame(frame)
        row2.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(4, 1))

        ttk.Label(row2, text="工作表 (Sheet)：").pack(side="left")
        self.sheet_combo = ttk.Combobox(
            row2,
            textvariable=self.sheet_var,
            state="readonly",
            width=18,
        )
        self.sheet_combo.pack(side="left", padx=(4, 12))

        ttk.Label(row2, text="表头行号：").pack(side="left")
        self.header_spin = ttk.Spinbox(
            row2,
            from_=1,
            to=200,
            textvariable=self.header_row_var,
            width=5,
            command=self._on_excel_option_changed,
        )
        self.header_spin.pack(side="left", padx=(4, 10))

        self.reload_btn = ttk.Button(
            row2,
            text="重新读取",
            style="Small.TButton",
            command=self._reload_current_excel,
        )
        self.reload_btn.pack(side="left")

        self.load_status_label = ttk.Label(
            row2,
            textvariable=self.load_status_var,
            style="Preview.TLabel",
        )
        self.load_status_label.pack(side="left", padx=(12, 0), fill="x", expand=True)

    def _build_section_notebook(self, parent: ttk.Frame) -> None:
        self.notebook = ttk.Notebook(parent)
        self.notebook.grid(row=2, column=0, sticky="nsew", pady=(0, 5))

        self.tab_preview = ttk.Frame(self.notebook, padding=6)
        self.tab_mapping = ttk.Frame(self.notebook, padding=(10, 6))

        self.notebook.add(self.tab_preview, text=" 清单数据预览与勾选 ")
        self.notebook.add(
            self.tab_mapping, text=" 字段列核对与更多设置（已自动匹配，一般无需修改） "
        )

        self._build_preview_tab(self.tab_preview)
        self._build_mapping_tab(self.tab_mapping)

    def _build_preview_tab(self, parent: ttk.Frame) -> None:
        parent.rowconfigure(1, weight=1)
        parent.columnconfigure(0, weight=1)

        toolbar = ttk.Frame(parent)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ttk.Button(
            toolbar,
            text="全选",
            style="Small.TButton",
            command=self._select_all_rows,
        ).pack(side="left")
        ttk.Button(
            toolbar,
            text="仅选可见行",
            style="Small.TButton",
            command=self._select_visible_rows,
        ).pack(side="left", padx=(6, 0))
        ttk.Button(
            toolbar,
            text="取消全选",
            style="Small.TButton",
            command=self._clear_row_selection,
        ).pack(side="left", padx=(6, 0))

        ttk.Label(
            toolbar,
            text="（点击任意行可切换勾选状态）",
            style="Muted.TLabel",
        ).pack(side="left", padx=(10, 0))

        ttk.Label(
            toolbar,
            textvariable=self.preview_stats_var,
            style="Preview.TLabel",
        ).pack(side="right")

        tree_wrap = ttk.Frame(parent)
        tree_wrap.grid(row=1, column=0, sticky="nsew")
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        self.preview_tree = ttk.Treeview(
            tree_wrap,
            columns=("_check", "_row", "_visible"),
            show="headings",
            selectmode="none",
        )
        self.preview_tree.heading("_check", text="勾选", anchor="center")
        self.preview_tree.heading("_row", text="行号", anchor="center")
        self.preview_tree.heading("_visible", text="状态", anchor="center")
        self.preview_tree.column(
            "_check", width=50, minwidth=44, anchor="center", stretch=False
        )
        self.preview_tree.column(
            "_row", width=56, minwidth=48, anchor="center", stretch=False
        )
        self.preview_tree.column(
            "_visible", width=62, minwidth=54, anchor="center", stretch=False
        )

        self.preview_tree.tag_configure(
            "visible_odd", background="#FFFFFF", foreground="#111827"
        )
        self.preview_tree.tag_configure(
            "visible_even", background="#F8FAFC", foreground="#111827"
        )
        self.preview_tree.tag_configure(
            "hidden_odd", background="#F3F4F6", foreground="#9CA3AF"
        )
        self.preview_tree.tag_configure(
            "hidden_even", background="#ECEEF2", foreground="#9CA3AF"
        )

        v_scroll = ttk.Scrollbar(
            tree_wrap, orient="vertical", command=self.preview_tree.yview
        )
        h_scroll = ttk.Scrollbar(
            tree_wrap, orient="horizontal", command=self.preview_tree.xview
        )
        self.preview_tree.configure(
            yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set
        )

        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

    def _build_mapping_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.columnconfigure(1, weight=2)
        parent.rowconfigure(0, weight=1)

        # 左侧：5 个核心必填字段
        req_box = ttk.LabelFrame(parent, text="核心必填字段（5 项）", padding=(10, 6))
        req_box.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        req_box.columnconfigure(1, weight=1)

        for idx, (attr, label) in enumerate(REQUIRED_FIELD_SPECS):
            ttk.Label(req_box, text=f"{label}：").grid(
                row=idx, column=0, sticky="w", pady=4
            )
            combo = ttk.Combobox(
                req_box,
                textvariable=self.mapping_vars[attr],
                values=[UNMAPPED_REQUIRED_LABEL],
                state="readonly",
                width=22,
            )
            combo.grid(row=idx, column=1, sticky="ew", padx=(6, 6), pady=4)
            badge = ttk.Label(req_box, text="待匹配", style="Muted.TLabel", width=6)
            badge.grid(row=idx, column=2, sticky="e", pady=4)
            self.mapping_combos[attr] = combo
            self.mapping_badges[attr] = badge

        # 右侧：8 个可选表1明细字段（2 列排布，紧凑直观）
        opt_box = ttk.LabelFrame(
            parent,
            text="表1 可选明细字段（8 项，未选时自动填充标准默认值）",
            padding=(10, 6),
        )
        opt_box.grid(row=0, column=1, sticky="nsew")
        opt_box.columnconfigure(1, weight=1)
        opt_box.columnconfigure(3, weight=1)

        for idx, (attr, label, default_val) in enumerate(OPTIONAL_FIELD_SPECS):
            r = idx // 2
            c_base = (idx % 2) * 2
            ttk.Label(opt_box, text=f"{label}（默认:{default_val}）：").grid(
                row=r,
                column=c_base,
                sticky="w",
                padx=(0 if c_base == 0 else 12, 0),
                pady=5,
            )
            combo = ttk.Combobox(
                opt_box,
                textvariable=self.mapping_vars[attr],
                values=[OPTIONAL_DEFAULT_LABEL],
                state="readonly",
                width=16,
            )
            combo.grid(row=r, column=c_base + 1, sticky="ew", padx=(4, 0), pady=5)
            self.mapping_combos[attr] = combo

        # 底部：第3项注销期间微调 + 固定内置模板说明
        extra_bar = ttk.Frame(parent)
        extra_bar.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Label(extra_bar, text="第3项注销账户期间：").pack(side="left")
        ttk.Entry(extra_bar, textvariable=self.cancel_period_var, width=36).pack(
            side="left", padx=(4, 6)
        )
        ttk.Button(
            extra_bar,
            text="按年度推算",
            style="Small.TButton",
            command=self._auto_derive_cancel_period,
        ).pack(side="left")
        ttk.Label(
            extra_bar,
            text="内置模板：银行询证函（格式一）标准脱敏版（固定）",
            style="Muted.TLabel",
        ).pack(side="right")

    def _build_section_execution(self, parent: ttk.Frame) -> None:
        frame = ttk.LabelFrame(parent, text="三、输出命名与批量生成", padding=(10, 4))
        frame.grid(row=3, column=0, sticky="ew")
        frame.columnconfigure(0, weight=1)

        # Row 0: 直观文件命名行 + 实时命名效果示例
        row0 = ttk.Frame(frame)
        row0.grid(row=0, column=0, sticky="ew", pady=(1, 2))

        ttk.Label(row0, text="输出文件命名：").pack(side="left")
        ttk.Label(row0, text="主名称列", style="Muted.TLabel").pack(side="left")
        self.name_col1_combo = ttk.Combobox(
            row0,
            textvariable=self.name_col1_var,
            values=list(LOGICAL_NAME_TOKENS),
            state="readonly",
            width=14,
        )
        self.name_col1_combo.pack(side="left", padx=(4, 6))

        ttk.Label(row0, text="+", style="Muted.TLabel").pack(side="left")
        self.name_sep_combo = ttk.Combobox(
            row0,
            textvariable=self.name_sep_var,
            values=list(FILENAME_SEPARATORS.keys()),
            state="readonly",
            width=9,
        )
        self.name_sep_combo.pack(side="left", padx=(4, 6))

        ttk.Label(row0, text="+", style="Muted.TLabel").pack(side="left")
        ttk.Label(row0, text="附加列", style="Muted.TLabel").pack(
            side="left", padx=(4, 0)
        )
        self.name_col2_combo = ttk.Combobox(
            row0,
            textvariable=self.name_col2_var,
            values=[NO_SECOND_NAME_COL_LABEL] + list(LOGICAL_NAME_TOKENS),
            state="readonly",
            width=15,
        )
        self.name_col2_combo.pack(side="left", padx=(4, 12))

        ttk.Label(row0, text="示例：", style="Muted.TLabel").pack(side="left")
        ttk.Label(
            row0,
            textvariable=self.filename_preview_var,
            style="Preview.TLabel",
        ).pack(side="left", padx=(2, 0), fill="x", expand=True)

        # Row 1: 按列分文件夹 + 覆盖同名文件 + 2 个数据行增强开关（默认 False）
        row1 = ttk.Frame(frame)
        row1.grid(row=1, column=0, sticky="ew", pady=(1, 2))

        ttk.Label(row1, text="按列分文件夹：").pack(side="left")
        self.group_by_combo = ttk.Combobox(
            row1,
            textvariable=self.group_by_var,
            values=[NO_GROUP_LABEL],
            state="readonly",
            width=22,
        )
        self.group_by_combo.pack(side="left", padx=(4, 14))

        ttk.Checkbutton(
            row1,
            text="覆盖同名文件",
            variable=self.overwrite_var,
        ).pack(side="left", padx=(0, 14))

        ttk.Checkbutton(
            row1,
            text="同公司同银行多账户合并进同份函证",
            variable=self.merge_same_company_bank_var,
            command=self._on_generation_option_changed,
        ).pack(side="left", padx=(0, 14))

        ttk.Checkbutton(
            row1,
            text="跳过 Excel 筛选隐藏行",
            variable=self.skip_hidden_var,
            command=self._on_generation_option_changed,
        ).pack(side="left")

        # Row 2: 3 个导出增强开关（默认全部 False，按需勾选）
        row2 = ttk.Frame(frame)
        row2.grid(row=2, column=0, sticky="ew", pady=(1, 3))

        ttk.Label(row2, text="按需增强导出：").pack(side="left")
        ttk.Checkbutton(
            row2,
            text="导出合并打印总档(.docx)",
            variable=self.export_merged_print_var,
        ).pack(side="left", padx=(4, 16))

        ttk.Checkbutton(
            row2,
            text="同步导出PDF(需Word/WPS)",
            variable=self.export_pdf_var,
        ).pack(side="left", padx=(0, 16))

        ttk.Checkbutton(
            row2,
            text="导出发函控制清单(.xlsx)",
            variable=self.export_ledger_var,
        ).pack(side="left")

        # Row 3: 执行按钮、打开输出文件夹、进度条与状态
        action_row = ttk.Frame(frame)
        action_row.grid(row=3, column=0, sticky="ew", pady=(2, 4))

        self.generate_btn = ttk.Button(
            action_row,
            text="一键批量生成银行询证函",
            style="Accent.TButton",
            command=self._start_batch_generation,
        )
        self.generate_btn.pack(side="left")

        self.open_dir_btn = ttk.Button(
            action_row,
            text="打开输出文件夹",
            command=self._open_output_dir,
        )
        self.open_dir_btn.pack(side="left", padx=(8, 14))

        self.progress_bar = ttk.Progressbar(
            action_row,
            variable=self.progress_var,
            maximum=100.0,
            mode="determinate",
        )
        self.progress_bar.pack(side="left", fill="x", expand=True, padx=(0, 10))

        ttk.Label(
            action_row,
            textvariable=self.status_var,
            style="Muted.TLabel",
            width=22,
            anchor="e",
        ).pack(side="right")

        # Row 4: 紧凑 3 行日志框
        log_wrap = ttk.Frame(frame)
        log_wrap.grid(row=4, column=0, sticky="ew")
        log_wrap.columnconfigure(0, weight=1)

        self.log_text = tk.Text(
            log_wrap,
            height=3,
            wrap="word",
            state="disabled",
            background="#FFFFFF",
            foreground="#1F2937",
            relief="solid",
            borderwidth=1,
            font=("Microsoft YaHei UI", 8),
        )
        log_scroll = ttk.Scrollbar(
            log_wrap, orient="vertical", command=self.log_text.yview
        )
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.grid(row=0, column=0, sticky="ew")
        log_scroll.grid(row=0, column=1, sticky="ns")

    def _bind_events(self) -> None:
        self.sheet_combo.bind("<<ComboboxSelected>>", self._on_excel_option_changed)
        self.header_spin.bind("<Return>", self._on_excel_option_changed)
        self.header_spin.bind("<FocusOut>", self._on_excel_option_changed)
        self.preview_tree.bind("<Button-1>", self._on_preview_click)

        for combo in self.mapping_combos.values():
            combo.bind("<<ComboboxSelected>>", self._on_mapping_changed)

        self.name_col1_combo.bind(
            "<<ComboboxSelected>>", lambda _e: self._update_filename_preview()
        )
        self.name_sep_combo.bind(
            "<<ComboboxSelected>>", lambda _e: self._update_filename_preview()
        )
        self.name_col2_combo.bind(
            "<<ComboboxSelected>>", lambda _e: self._update_filename_preview()
        )
        self.group_by_combo.bind(
            "<<ComboboxSelected>>", lambda _e: self._update_filename_preview()
        )

        self.audit_year_var.trace_add("write", lambda *_: self._sync_cancel_period_auto())
        self.confirm_date_var.trace_add("write", lambda *_: self._sync_cancel_period_auto())
        self.root.bind("<Destroy>", self._on_root_destroy, add="+")

    # ------------------------------------------------------------------
    # Windows 原生文件拖放
    # ------------------------------------------------------------------
    def _install_file_drop_hook(self) -> None:
        if sys.platform != "win32":
            return
        try:
            hook = _WindowsFileDropHook(self.root, self.handle_dropped_paths)
            if hook.install():
                self._drop_hook = hook
        except Exception:
            self._drop_hook = None

    def _on_root_destroy(self, event: tk.Event) -> None:
        if event.widget is self.root and self._drop_hook is not None:
            self._drop_hook.uninstall()
            self._drop_hook = None

    def handle_dropped_paths(
        self, paths: Sequence[str], show_errors: bool = True
    ) -> None:
        """处理拖入窗口的文件/文件夹路径（可由 WM_DROPFILES 回调或测试直接调用）。"""
        if not paths:
            return

        new_excel: Optional[str] = None
        new_dir: Optional[str] = None

        for raw in paths:
            cleaned = str(raw or "").strip().strip('"')
            if not cleaned:
                continue
            p = Path(cleaned)
            if p.is_dir():
                if new_dir is None:
                    new_dir = str(p)
                continue
            if not p.is_file() or p.name.startswith("~$"):
                continue
            if p.suffix.lower() in (".xlsx", ".xlsm") and new_excel is None:
                new_excel = str(p)

        if not new_excel and not new_dir:
            self._append_log(
                "拖入的项目不包含受支持的 Excel 清单（.xlsx/.xlsm）或文件夹。"
            )
            if show_errors:
                messagebox.showinfo(
                    "拖放提示",
                    "请拖入 Excel 发函清单（.xlsx/.xlsm）或输出文件夹。\n"
                    "（本工具已固定内置标准银行询证函 Word 模板，无需拖入 Word 模板。）",
                    parent=self.root,
                )
            return

        if new_dir:
            self.output_var.set(new_dir)
            self._auto_suggested_output_dir = ""
            self._append_log(f"已通过拖放设置输出文件夹：{new_dir}")

        if new_excel:
            self.load_excel_path(new_excel, show_errors=show_errors)

    # ------------------------------------------------------------------
    # 顶部参考样例直接查看 & 内置样例试用
    # ------------------------------------------------------------------
    def _view_excel_sample(self) -> None:
        try:
            preview_path = prepare_reference_preview_file("excel")
            _open_path_in_system(preview_path)
            self._append_log(f"已打开 Excel 参考样例：{preview_path}")
        except Exception as exc:
            messagebox.showerror("打开参考样例失败", str(exc), parent=self.root)

    def _view_word_template(self) -> None:
        try:
            preview_path = prepare_reference_preview_file("word")
            _open_path_in_system(preview_path)
            self._append_log(f"已打开内置 Word 模板预览：{preview_path}")
        except Exception as exc:
            messagebox.showerror("打开内置模板失败", str(exc), parent=self.root)

    def _sync_cancel_period_auto(self) -> None:
        year = self.audit_year_var.get().strip()
        confirm = self.confirm_date_var.get().strip()
        if year and confirm:
            self.cancel_period_var.set(derive_cancel_period(year, confirm))

    def _load_builtin_sample(self) -> None:
        sample_path = get_builtin_excel_sample_path()
        if not sample_path.is_file():
            messagebox.showerror(
                "找不到内置样例",
                f"未找到内置参考样例文件：\n{sample_path}",
                parent=self.root,
            )
            return
        if self.load_excel_path(str(sample_path), show_errors=True):
            self._append_log("已加载内置脱敏参考样例，可直接点击「一键批量生成银行询证函」体验效果。")

    # ------------------------------------------------------------------
    # Excel 清单加载、自动匹配与预览
    # ------------------------------------------------------------------
    def _browse_excel(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="选择银行询证函 Excel 清单",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")],
        )
        if selected:
            self.load_excel_path(selected, show_errors=True)

    def _browse_output_dir(self) -> None:
        initial = self.output_var.get().strip() or str(get_app_data_dir())
        selected = filedialog.askdirectory(
            parent=self.root,
            title="选择输出文件夹",
            initialdir=initial if Path(initial).exists() else None,
        )
        if selected:
            self.output_var.set(selected)
            self._auto_suggested_output_dir = ""

    def _parse_header_row(self) -> int:
        try:
            val = int(str(self.header_row_var.get() or "1").strip())
            return max(1, val)
        except ValueError:
            self.header_row_var.set("1")
            return 1

    def _suggest_output_dir(self, excel_path: str) -> str:
        p = Path(excel_path).resolve()
        sample_p = get_builtin_excel_sample_path().resolve()
        if p == sample_p:
            return str(get_app_data_dir() / "生成结果_银行询证函_参考样例")
        return str(p.parent / f"{p.stem}_银行询证函")

    def load_excel_path(
        self,
        path: str,
        show_errors: bool = True,
        sheet_name: Optional[str] = None,
        header_row: Optional[int] = None,
    ) -> bool:
        """加载指定 Excel 清单、自动匹配列并刷新预览与命名示例。"""
        cleaned = str(path or "").strip()
        if not cleaned:
            return False

        is_new_file = cleaned != self.excel_var.get().strip()
        target_sheet = None if is_new_file else sheet_name
        target_header = 1 if (is_new_file and header_row is None) else (
            header_row if header_row is not None else self._parse_header_row()
        )

        try:
            ds = load_excel_data(
                cleaned,
                sheet_name=target_sheet,
                header_row=target_header,
            )
        except Exception as exc:
            self._append_log(f"[错误] 读取 Excel 失败：{exc}")
            if show_errors:
                messagebox.showerror("读取 Excel 失败", str(exc), parent=self.root)
            return False

        self.excel_var.set(cleaned)
        self.dataset = ds
        self.sheet_combo.configure(values=ds.sheet_names)
        self.sheet_var.set(ds.active_sheet)
        self.header_row_var.set(str(ds.header_row))

        # 若输出目录为空或仍为上次自动建议目录，自动填入合理输出目录
        current_out = self.output_var.get().strip()
        suggested = self._suggest_output_dir(cleaned)
        if not current_out or current_out == self._auto_suggested_output_dir:
            self.output_var.set(suggested)
            self._auto_suggested_output_dir = suggested

        # 默认勾选全部行
        self.selected_row_numbers = {r.row_number for r in ds.rows}

        # 自动匹配 5 个必填字段 + 8 个可选明细字段
        self.column_mapping = auto_match_bank_columns(ds.headers)
        self._apply_mapping_to_ui(ds.headers, self.column_mapping)
        self._refresh_naming_and_group_combos(ds.headers)
        self._rebuild_preview_tree()
        self._refresh_load_status()
        self._update_filename_preview()

        self._append_log(
            f"已加载清单「{Path(cleaned).name}」（工作表：{ds.active_sheet}，共 {len(ds.rows)} 行，可见 {ds.visible_count} 行）。"
        )
        return True

    def _reload_current_excel(self) -> None:
        excel_path = self.excel_var.get().strip()
        if not excel_path:
            messagebox.showinfo(
                "提示", "请先选择或拖入 Excel 清单文件。", parent=self.root
            )
            return
        self.load_excel_path(
            excel_path,
            show_errors=True,
            sheet_name=self.sheet_var.get().strip() or None,
            header_row=self._parse_header_row(),
        )

    def _on_excel_option_changed(self, _event: Optional[tk.Event] = None) -> None:
        excel_path = self.excel_var.get().strip()
        if not excel_path or self.dataset is None:
            return
        sheet = self.sheet_var.get().strip() or None
        hdr = self._parse_header_row()
        if sheet == self.dataset.active_sheet and hdr == self.dataset.header_row:
            return
        self.load_excel_path(
            excel_path, show_errors=True, sheet_name=sheet, header_row=hdr
        )

    def _apply_mapping_to_ui(
        self, headers: Sequence[str], mapping: ColumnMapping
    ) -> None:
        self._suppress_mapping_events = True
        try:
            req_values = [UNMAPPED_REQUIRED_LABEL] + list(headers)
            opt_values = [OPTIONAL_DEFAULT_LABEL] + list(headers)

            for attr, _label in REQUIRED_FIELD_SPECS:
                self.mapping_combos[attr].configure(values=req_values)
                val = getattr(mapping, attr, "")
                self.mapping_vars[attr].set(
                    val if val in headers else UNMAPPED_REQUIRED_LABEL
                )

            for attr, _label, _default in OPTIONAL_FIELD_SPECS:
                self.mapping_combos[attr].configure(values=opt_values)
                val = getattr(mapping, attr, "")
                self.mapping_vars[attr].set(
                    val if val in headers else OPTIONAL_DEFAULT_LABEL
                )
        finally:
            self._suppress_mapping_events = False
        self._refresh_mapping_badges()

    def _refresh_mapping_badges(self) -> None:
        for attr, _label in REQUIRED_FIELD_SPECS:
            val = self.mapping_vars[attr].get().strip()
            badge = self.mapping_badges[attr]
            if val and val != UNMAPPED_REQUIRED_LABEL:
                badge.configure(text="已匹配", style="Ok.TLabel")
            else:
                badge.configure(text="未匹配", style="Warn.TLabel")

    def _on_mapping_changed(self, _event: Optional[tk.Event] = None) -> None:
        if self._suppress_mapping_events:
            return
        self.column_mapping = self.get_column_mapping()
        self._refresh_mapping_badges()
        self._refresh_load_status()
        self._refresh_preview_stats()
        self._update_filename_preview()

    def get_column_mapping(self) -> ColumnMapping:
        """从界面当前下拉框状态构建 ColumnMapping。"""

        def _read(attr: str, empty_sentinel: str) -> str:
            v = self.mapping_vars[attr].get().strip()
            return "" if (not v or v == empty_sentinel) else v

        return ColumnMapping(
            company=_read("company", UNMAPPED_REQUIRED_LABEL),
            balance=_read("balance", UNMAPPED_REQUIRED_LABEL),
            account_no=_read("account_no", UNMAPPED_REQUIRED_LABEL),
            bank_header=_read("bank_header", UNMAPPED_REQUIRED_LABEL),
            index_no=_read("index_no", UNMAPPED_REQUIRED_LABEL),
            currency=_read("currency", OPTIONAL_DEFAULT_LABEL),
            interest_rate=_read("interest_rate", OPTIONAL_DEFAULT_LABEL),
            account_type=_read("account_type", OPTIONAL_DEFAULT_LABEL),
            is_cash_pool=_read("is_cash_pool", OPTIONAL_DEFAULT_LABEL),
            start_date=_read("start_date", OPTIONAL_DEFAULT_LABEL),
            end_date=_read("end_date", OPTIONAL_DEFAULT_LABEL),
            is_restricted=_read("is_restricted", OPTIONAL_DEFAULT_LABEL),
            remark=_read("remark", OPTIONAL_DEFAULT_LABEL),
        )

    def _refresh_load_status(self) -> None:
        if self.dataset is None:
            self.load_status_var.set(
                "请拖入/选择 Excel 清单，或点击「试用内置样例」快速体验"
            )
            self.load_status_label.configure(style="Preview.TLabel")
            return

        missing = self.get_column_mapping().missing_required()
        if not missing:
            self.load_status_var.set(
                f"已加载 {len(self.dataset.rows)} 行，5 个必填列已全部自动匹配"
            )
            self.load_status_label.configure(style="Ok.TLabel")
        else:
            self.load_status_var.set(
                f"已加载 {len(self.dataset.rows)} 行，以下必填列待手动指定：{'、'.join(missing)}"
            )
            self.load_status_label.configure(style="Warn.TLabel")

    def _refresh_naming_and_group_combos(self, headers: Sequence[str]) -> None:
        extra_headers = [h for h in headers if h not in LOGICAL_NAME_TOKENS]
        col1_values = list(LOGICAL_NAME_TOKENS) + extra_headers
        col2_values = [NO_SECOND_NAME_COL_LABEL] + col1_values

        self.name_col1_combo.configure(values=col1_values)
        self.name_col2_combo.configure(values=col2_values)
        if self.name_col1_var.get() not in col1_values:
            self.name_col1_var.set("索引号")
        if self.name_col2_var.get() not in col2_values:
            self.name_col2_var.set("单位名称")

        group_values = [NO_GROUP_LABEL] + list(headers)
        self.group_by_combo.configure(values=group_values)
        if self.group_by_var.get() not in group_values:
            self.group_by_var.set(NO_GROUP_LABEL)

    # ------------------------------------------------------------------
    # 清单数据预览与勾选
    # ------------------------------------------------------------------
    def _rebuild_preview_tree(self) -> None:
        for item in self.preview_tree.get_children():
            self.preview_tree.delete(item)

        if self.dataset is None:
            self.preview_tree.configure(columns=("_check", "_row", "_visible"))
            self._refresh_preview_stats()
            return

        headers = self.dataset.headers
        col_ids = ["_check", "_row", "_visible"] + [f"c_{i}" for i in range(len(headers))]
        self.preview_tree.configure(columns=col_ids)

        self.preview_tree.heading("_check", text="勾选", anchor="center")
        self.preview_tree.heading("_row", text="行号", anchor="center")
        self.preview_tree.heading("_visible", text="状态", anchor="center")
        self.preview_tree.column(
            "_check", width=48, minwidth=44, anchor="center", stretch=False
        )
        self.preview_tree.column(
            "_row", width=52, minwidth=46, anchor="center", stretch=False
        )
        self.preview_tree.column(
            "_visible", width=58, minwidth=52, anchor="center", stretch=False
        )

        for idx, hdr in enumerate(headers):
            cid = f"c_{idx}"
            self.preview_tree.heading(cid, text=hdr, anchor="w")
            width = 180 if any(k in hdr for k in ("单位", "公司", "抬头", "银行", "账号")) else 115
            self.preview_tree.column(cid, width=width, minwidth=72, anchor="w", stretch=True)

        for idx, row in enumerate(self.dataset.rows):
            checked = CHECKED_MARK if row.row_number in self.selected_row_numbers else UNCHECKED_MARK
            vis_text = "隐藏" if row.hidden else "可见"
            vals = [checked, str(row.row_number), vis_text] + [
                row.display_values.get(h, "") for h in headers
            ]
            if row.hidden:
                tag = "hidden_odd" if idx % 2 == 0 else "hidden_even"
            else:
                tag = "visible_odd" if idx % 2 == 0 else "visible_even"
            self.preview_tree.insert(
                "", "end", iid=f"row_{row.row_number}", values=vals, tags=(tag,)
            )

        self._refresh_preview_stats()

    def _on_preview_click(self, event: tk.Event) -> None:
        if self.dataset is None:
            return
        region = self.preview_tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree"):
            return
        iid = self.preview_tree.identify_row(event.y)
        if not iid or not iid.startswith("row_"):
            return
        try:
            row_num = int(iid[4:])
        except ValueError:
            return

        if row_num in self.selected_row_numbers:
            self.selected_row_numbers.remove(row_num)
            mark = UNCHECKED_MARK
        else:
            self.selected_row_numbers.add(row_num)
            mark = CHECKED_MARK

        vals = list(self.preview_tree.item(iid, "values"))
        if vals:
            vals[0] = mark
            self.preview_tree.item(iid, values=vals)
        self._refresh_preview_stats()
        self._update_filename_preview()

    def _select_all_rows(self) -> None:
        if self.dataset is None:
            return
        self.selected_row_numbers = {r.row_number for r in self.dataset.rows}
        self._sync_preview_checkmarks()

    def _select_visible_rows(self) -> None:
        if self.dataset is None:
            return
        self.selected_row_numbers = {
            r.row_number for r in self.dataset.rows if not r.hidden
        }
        self._sync_preview_checkmarks()

    def _clear_row_selection(self) -> None:
        if self.dataset is None:
            return
        self.selected_row_numbers.clear()
        self._sync_preview_checkmarks()

    def _sync_preview_checkmarks(self) -> None:
        for iid in self.preview_tree.get_children():
            if not iid.startswith("row_"):
                continue
            row_num = int(iid[4:])
            vals = list(self.preview_tree.item(iid, "values"))
            if vals:
                vals[0] = (
                    CHECKED_MARK if row_num in self.selected_row_numbers else UNCHECKED_MARK
                )
                self.preview_tree.item(iid, values=vals)
        self._refresh_preview_stats()
        self._update_filename_preview()

    def _get_effective_target_rows(self) -> List[ExcelRow]:
        if self.dataset is None:
            return []
        skip_hidden = bool(self.skip_hidden_var.get())
        return [
            r
            for r in self.dataset.rows
            if r.row_number in self.selected_row_numbers
            and (not skip_hidden or not r.hidden)
        ]

    def _refresh_preview_stats(self) -> None:
        if self.dataset is None:
            self.preview_stats_var.set("尚未加载 Excel 清单")
            return
        total = len(self.dataset.rows)
        vis = self.dataset.visible_count
        hid = self.dataset.hidden_count
        checked = len(self.selected_row_numbers)
        text = f"共 {total} 行 | 可见 {vis} 行 | 隐藏 {hid} 行 | 已勾选 {checked} 行"
        if self.merge_same_company_bank_var.get():
            eff_rows = self._get_effective_target_rows()
            groups = group_bank_rows(
                eff_rows, self.get_column_mapping(), merge_same_company_bank=True
            )
            text += f" | 合并后预计生成 {len(groups)} 份"
        self.preview_stats_var.set(text)

    # ------------------------------------------------------------------
    # 项目与回函信息表单操作
    # ------------------------------------------------------------------
    def get_project_info(self) -> ProjectInfo:
        """返回当前表单中的项目与回函信息。"""
        return ProjectInfo(
            firm_name=self.firm_name_var.get().strip(),
            audit_year=self.audit_year_var.get().strip(),
            confirm_date=self.confirm_date_var.get().strip(),
            cancel_period=self.cancel_period_var.get().strip(),
            return_address=self.return_address_var.get().strip(),
            contact_person=self.contact_person_var.get().strip(),
            contact_phone=self.contact_phone_var.get().strip(),
            postal_code=self.postal_code_var.get().strip(),
            contact_email=self.contact_email_var.get().strip(),
            sign_date=self.sign_date_var.get().strip(),
        )

    def _auto_derive_cancel_period(self) -> None:
        derived = derive_cancel_period(
            self.audit_year_var.get(), self.confirm_date_var.get()
        )
        self.cancel_period_var.set(derived)
        self.project_saved_hint_var.set(f"已按年度与基准日推算注销账户期间：{derived}")

    def _fill_sign_date_today(self) -> None:
        today_str = datetime.now().strftime("%Y-%m-%d")
        self.sign_date_var.set(today_str)

    def _clear_sign_date(self) -> None:
        self.sign_date_var.set("")

    def _save_project_info_clicked(self) -> None:
        try:
            saved_path = save_project_info(self.get_project_info())
            self.project_saved_hint_var.set(
                f"已保存为默认回函信息（{datetime.now().strftime('%H:%M:%S')}）"
            )
            self._append_log(f"已保存默认项目与回函信息：{saved_path}")
        except Exception as exc:
            messagebox.showerror("保存失败", str(exc), parent=self.root)

    # ------------------------------------------------------------------
    # 输出命名、配置构建与批量生成
    # ------------------------------------------------------------------
    def get_filename_pattern(self) -> str:
        col1 = self.name_col1_var.get().strip() or "索引号"
        sep = FILENAME_SEPARATORS.get(self.name_sep_var.get(), "_")
        col2 = self.name_col2_var.get().strip()
        if not col2 or col2 == NO_SECOND_NAME_COL_LABEL:
            return f"{{{col1}}}"
        return f"{{{col1}}}{sep}{{{col2}}}"

    def _on_generation_option_changed(self) -> None:
        self._refresh_preview_stats()
        self._update_filename_preview()

    def _update_filename_preview(self) -> None:
        if self.dataset is None or not self.dataset.rows:
            self.filename_preview_var.set(f"{self.get_filename_pattern()}.docx")
            return

        eff_rows = self._get_effective_target_rows()
        sample_row = eff_rows[0] if eff_rows else self.dataset.rows[0]
        col_map = self.get_column_mapping()
        fname = render_bank_filename(self.get_filename_pattern(), sample_row, col_map)

        group_col = self.group_by_var.get().strip()
        if group_col and group_col != NO_GROUP_LABEL:
            folder_val = (
                sanitize_path_component(sample_row.display_values.get(group_col, ""))
                or "未分组"
            )
            self.filename_preview_var.set(f"{folder_val} / {fname}")
        else:
            self.filename_preview_var.set(fname)

    def build_generation_config(self) -> BankGenerationConfig:
        """校验界面当前输入并构建 BankGenerationConfig（失败时抛出 ValueError）。"""
        excel_path = self.excel_var.get().strip()
        if not excel_path or not Path(excel_path).is_file():
            raise ValueError("请先选择有效的 Excel 清单文件（或点击「试用内置样例」）。")

        output_dir = self.output_var.get().strip()
        if not output_dir:
            raise ValueError("请先设置输出文件夹。")

        if self.dataset is None:
            raise ValueError("尚未成功加载 Excel 清单数据，请先读取清单。")

        col_map = self.get_column_mapping()
        missing = col_map.missing_required()
        if missing:
            raise ValueError(
                f"以下必填字段未匹配到 Excel 列，请在「字段列核对」选项卡中指定：{'、'.join(missing)}"
            )

        if not self.selected_row_numbers:
            raise ValueError("请先在「清单数据预览与勾选」中至少勾选 1 行数据。")

        eff_rows = self._get_effective_target_rows()
        if not eff_rows:
            raise ValueError(
                "当前筛选条件下没有可生成的有效数据行（请检查勾选行，或取消勾选「跳过 Excel 筛选隐藏行」）。"
            )

        group_col = self.group_by_var.get().strip()
        if group_col == NO_GROUP_LABEL:
            group_col = ""

        return BankGenerationConfig(
            excel_path=excel_path,
            output_dir=output_dir,
            project_info=self.get_project_info(),
            column_mapping=col_map,
            template_path=None,  # 固定使用内置标准脱敏 Word 模板
            sheet_name=self.sheet_var.get().strip() or None,
            header_row=self._parse_header_row(),
            filename_pattern=self.get_filename_pattern(),
            group_by_column=group_col,
            merge_same_company_bank=bool(self.merge_same_company_bank_var.get()),
            skip_hidden_rows=bool(self.skip_hidden_var.get()),
            selected_row_numbers=set(self.selected_row_numbers),
            overwrite=bool(self.overwrite_var.get()),
            export_merged_print_docx=bool(self.export_merged_print_var.get()),
            export_pdf=bool(self.export_pdf_var.get()),
            export_ledger=bool(self.export_ledger_var.get()),
        )

    def _start_batch_generation(self) -> None:
        if self._is_generating:
            return

        try:
            config = self.build_generation_config()
        except ValueError as exc:
            messagebox.showwarning("无法开始生成", str(exc), parent=self.root)
            return

        # 开始生成时自动记住当前项目与回函信息
        try:
            save_project_info(config.project_info)
            self.project_saved_hint_var.set(
                f"已自动记住回函信息（{datetime.now().strftime('%H:%M:%S')}）"
            )
        except Exception as exc:
            self._append_log(f"[提示] 自动保存回函信息失败：{exc}")

        self._is_generating = True
        self.generate_btn.configure(state="disabled", text="正在批量生成...")
        self.reload_btn.configure(state="disabled")
        self.progress_var.set(0.0)
        self.status_var.set("正在生成...")

        extras: List[str] = []
        if config.merge_same_company_bank:
            extras.append("同公司同银行多账户合并")
        if config.skip_hidden_rows:
            extras.append("跳过隐藏行")
        if config.export_merged_print_docx:
            extras.append("合并打印总档")
        if config.export_pdf:
            extras.append("同步导出PDF")
        if config.export_ledger:
            extras.append("发函控制清单")
        extra_note = f"（已开启：{'、'.join(extras)}）" if extras else ""
        self._append_log(f"开始批量生成银行询证函{extra_note}...")

        def _worker() -> None:
            try:
                def _on_prog(done: int, total: int, item: GenerationItemResult) -> None:
                    try:
                        if self.root.winfo_exists():
                            self.root.after(0, self._on_progress_update, done, total, item)
                    except tk.TclError:
                        pass

                summary = batch_generate_bank_confirmations(
                    config, progress_callback=_on_prog
                )
                try:
                    if self.root.winfo_exists():
                        self.root.after(0, self._on_generation_done, summary)
                except tk.TclError:
                    pass
            except Exception as exc:  # noqa: BLE001
                err_text = str(exc)
                try:
                    if self.root.winfo_exists():
                        self.root.after(0, self._on_generation_error, err_text)
                except tk.TclError:
                    pass

        threading.Thread(target=_worker, daemon=True).start()

    def _on_progress_update(
        self, done: int, total: int, item: GenerationItemResult
    ) -> None:
        pct = (done / total * 100.0) if total > 0 else 100.0
        self.progress_var.set(pct)
        self.status_var.set(f"进度 {done} / {total}")
        if item.status == "ok":
            fname = Path(item.output_path).name if item.output_path else ""
            suffix = f"（合并 {item.merged_count} 个账户）" if item.merged_count > 1 else ""
            self._append_log(f"[成功] 第 {item.row_number} 行 -> {fname}{suffix}")
        else:
            self._append_log(f"[失败] 第 {item.row_number} 行：{item.message}")

    def _on_generation_done(self, summary: GenerationSummary) -> None:
        self._is_generating = False
        self.generate_btn.configure(state="normal", text="一键批量生成银行询证函")
        self.reload_btn.configure(state="normal")
        self.progress_var.set(100.0 if summary.total > 0 else 0.0)
        self.status_var.set(
            f"完成：成功 {summary.succeeded} / 失败 {summary.failed}"
        )

        detail_lines: List[str] = [
            f"银行询证函：共 {summary.total} 份，成功 {summary.succeeded} 份"
            + (f"，失败 {summary.failed} 份" if summary.failed else "")
        ]
        if summary.merged_print_path:
            detail_lines.append(f"合并打印总档：{summary.merged_print_path}")
        if summary.pdf_succeeded > 0 or summary.pdf_failed > 0 or summary.pdf_error:
            if summary.pdf_succeeded > 0 and summary.pdf_failed == 0:
                engine = f"（{summary.pdf_engine}）" if summary.pdf_engine else ""
                detail_lines.append(
                    f"PDF 导出：成功 {summary.pdf_succeeded} 份{engine} -> {summary.pdf_dir}"
                )
            elif summary.pdf_succeeded > 0:
                detail_lines.append(
                    f"PDF 导出：成功 {summary.pdf_succeeded} 份，失败 {summary.pdf_failed} 份（{summary.pdf_error}）"
                )
            else:
                reason = summary.pdf_error or "未检测到可用的 Word / WPS COM 组件"
                detail_lines.append(
                    f"PDF 导出：未生成（{reason}；Word 文档已正常保留）"
                )
        if summary.ledger_path:
            detail_lines.append(f"发函控制清单：{summary.ledger_path}")

        for line in detail_lines:
            self._append_log(f"[汇总] {line}")
        self._append_log(f"输出目录：{summary.output_dir}")

        dialog_body = "\n".join(detail_lines) + f"\n\n输出文件夹：\n{summary.output_dir}"
        if summary.failed == 0:
            messagebox.showinfo("批量生成完成", dialog_body, parent=self.root)
        else:
            messagebox.showwarning(
                "批量生成完成（部分失败）",
                dialog_body + "\n\n请查看下方日志了解失败原因。",
                parent=self.root,
            )

    def _on_generation_error(self, error_msg: str) -> None:
        self._is_generating = False
        self.generate_btn.configure(state="normal", text="一键批量生成银行询证函")
        self.reload_btn.configure(state="normal")
        self.status_var.set("生成出错")
        self._append_log(f"[错误] 批量生成中止：{error_msg}")
        messagebox.showerror("批量生成失败", error_msg, parent=self.root)

    def _open_output_dir(self) -> None:
        out_dir = self.output_var.get().strip()
        if not out_dir:
            messagebox.showinfo("提示", "请先设置输出文件夹。", parent=self.root)
            return
        try:
            _open_path_in_system(out_dir)
        except Exception as exc:
            messagebox.showerror("无法打开文件夹", str(exc), parent=self.root)

    def _append_log(self, message: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        try:
            self.log_text.configure(state="normal")
            self.log_text.insert("end", f"[{ts}] {message}\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        except tk.TclError:
            pass


def main() -> None:
    enable_high_dpi_awareness()
    root = tk.Tk()
    BatchGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
