# -*- coding: utf-8 -*-
"""银行询证函批量生成工具（特化版）自动化测试套件。

覆盖范围：
1. 内置双模板脱敏与零隐私泄露审计（全 XML/rels 成员扫描 + 参考样例导出）。
2. 项目回函信息注入、落款日期留空/自定义、以及 JSON 配置往返持久化。
3. 内置 Excel 参考样例全流程（单行模式 + 同公司同银行一对多合并模式）。
4. Excel 筛选隐藏行与「差异」列识别的合成工作簿回归测试。
5. 合并打印总档、发函控制清单 Excel 与 Word/WPS COM PDF 导出容错测试。
"""

from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import lxml.etree as ET
import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import core  # noqa: E402


def _read_docx_root(docx_path: str | Path) -> ET._Element:
    with zipfile.ZipFile(docx_path, "r") as zin:
        return ET.fromstring(zin.read("word/document.xml"))


def _extract_docx_full_text(docx_path: str | Path) -> str:
    root = _read_docx_root(docx_path)
    return "\n".join(
        "".join(t.text or "" for t in p.xpath(".//w:t", namespaces=core.NS))
        for p in root.xpath(".//w:p", namespaces=core.NS)
    )


def _extract_table_matrix(tbl_el: ET._Element) -> list[list[str]]:
    matrix: list[list[str]] = []
    for tr in tbl_el.findall(f"{{{core.W_NS}}}tr"):
        row_cells: list[str] = []
        for tc in tr.findall(f"{{{core.W_NS}}}tc"):
            txt = "".join(t.text or "" for t in tc.xpath(".//w:t", namespaces=core.NS))
            row_cells.append(txt.strip())
        matrix.append(row_cells)
    return matrix


def _find_signature_date_paragraph(root: ET._Element) -> ET._Element:
    """定位落款日期段落（区别于文末银行经办人空行）。"""
    for p in root.xpath(".//w:p", namespaces=core.NS):
        txt = "".join(t.text or "" for t in p.xpath(".//w:t", namespaces=core.NS))
        if (
            "年" in txt
            and "月" in txt
            and "日" in txt
            and "经办人" not in txt
            and "基准日" not in txt
            and "注销" not in txt
        ):
            return p
    raise AssertionError("未在文档中定位到落款日期段落")


def _count_page_breaks(root: ET._Element) -> int:
    return sum(
        1
        for el in root.xpath(".//w:br", namespaces=core.NS)
        if el.get(f"{{{core.W_NS}}}type") == "page"
    )


class TestBuiltinTemplatesSanitization(unittest.TestCase):
    """场景 1：内置双模板彻底脱敏零隐私泄露审计与参考文件导出测试。"""

    def _audit_zip_archive(self, archive_path: Path, required_members: tuple[str, ...]) -> None:
        self.assertTrue(archive_path.is_file(), f"内置模板文件不存在：{archive_path}")
        with zipfile.ZipFile(archive_path, "r") as zin:
            names = set(zin.namelist())
            for req in required_members:
                self.assertIn(req, names, f"{archive_path.name} 缺少关键成员：{req}")

            xml_or_rels_members = [
                info.filename
                for info in zin.infolist()
                if not info.is_dir()
                and (info.filename.lower().endswith(".xml") or info.filename.lower().endswith(".rels"))
            ]
            self.assertGreater(len(xml_or_rels_members), 0, "未扫描到任何 XML/rels 成员")

            for member in xml_or_rels_members:
                raw_bytes = zin.read(member)
                text = raw_bytes.decode("utf-8", errors="ignore")

                # 1. 严禁出现任何黄色高亮标签残留
                self.assertNotIn(
                    "w:highlight",
                    text,
                    f"{archive_path.name} -> {member} 中残留 w:highlight 标记",
                )
                if member.lower().endswith(".xml"):
                    try:
                        xml_root = ET.fromstring(raw_bytes)
                    except ET.XMLSyntaxError as exc:
                        self.fail(f"{archive_path.name} -> {member} XML 解析失败：{exc}")
                    highlights = xml_root.xpath(".//w:highlight", namespaces=core.NS)
                    self.assertEqual(
                        len(highlights),
                        0,
                        f"{archive_path.name} -> {member} 存在 {len(highlights)} 处 <w:highlight> 节点",
                    )

                # 2. 严禁残留批注、修订等可能携带作者信息的标记
                for marker in ("w:commentReference", "w:ins ", "w:del "):
                    self.assertNotIn(
                        marker,
                        text,
                        f"{archive_path.name} -> {member} 残留可能携带作者信息的标记：{marker!r}",
                    )

    def test_builtin_word_template_zero_privacy_leak_and_no_highlight(self) -> None:
        word_path = core.get_builtin_word_template_path()
        self._audit_zip_archive(
            word_path,
            required_members=(
                "docProps/core.xml",
                "docProps/custom.xml",
                "word/document.xml",
            ),
        )

    def test_builtin_excel_sample_zero_privacy_leak(self) -> None:
        excel_path = core.get_builtin_excel_sample_path()
        self._audit_zip_archive(
            excel_path,
            required_members=(
                "docProps/core.xml",
                "xl/workbook.xml",
            ),
        )
        # 确认 xl/ 目录下的工作表与共享字符串均已检查
        with zipfile.ZipFile(excel_path, "r") as zin:
            xl_xmls = [n for n in zin.namelist() if n.startswith("xl/") and n.endswith(".xml")]
            self.assertGreaterEqual(len(xl_xmls), 2)

    def test_export_reference_files_word_and_excel(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            word_dst = Path(tmpdir) / "sub_word" / "导出的标准模板.docx"
            excel_dst = Path(tmpdir) / "sub_excel" / "导出的参考清单.xlsx"

            ret_word = core.export_reference_file("word", str(word_dst))
            ret_excel = core.export_reference_file("excel", str(excel_dst))

            self.assertEqual(Path(ret_word), word_dst)
            self.assertEqual(Path(ret_excel), excel_dst)
            self.assertTrue(word_dst.is_file())
            self.assertTrue(excel_dst.is_file())

            # 验证导出的 Word 可被正常读取并解析
            tpl_map = core.read_template_bytes_map(str(word_dst))
            self.assertIn("word/document.xml", tpl_map)
            doc_root = ET.fromstring(tpl_map["word/document.xml"])
            self.assertGreaterEqual(len(doc_root.xpath(".//w:tbl", namespaces=core.NS)), 2)

            # 验证导出的 Excel 可被正常加载并包含 5 行参考数据
            dataset = core.load_excel_data(str(excel_dst))
            self.assertEqual(len(dataset.rows), 5)
            col_map = core.auto_match_bank_columns(dataset.headers)
            self.assertEqual(col_map.missing_required(), [])


class TestProjectInfoAndSignatureDate(unittest.TestCase):
    """场景 2：项目回函信息注入、落款日期留空/自定义与持久化测试。"""

    def test_save_and_load_project_info_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            cfg_path = Path(tmpdir) / "nested" / "bank_tool_config.json"
            original = core.ProjectInfo(
                firm_name="华信联合会计师事务所（特殊普通合伙）",
                audit_year="2026",
                confirm_date="2026年06月30日",
                cancel_period="自2026年01月01日起至2026年06月30日期间",
                return_address="北京市西城区金融大街88号院1号楼12层",
                contact_person="林明远",
                contact_phone="13800138000",
                postal_code="100033",
                contact_email="linmy@huaxin-cpa.example",
                sign_date="2026-07-15",
            )

            saved_path = core.save_project_info(original, config_path=str(cfg_path))
            self.assertEqual(Path(saved_path), cfg_path)
            self.assertTrue(cfg_path.is_file())

            loaded = core.load_project_info(config_path=str(cfg_path))
            self.assertEqual(loaded, original)

            # 配置文件缺失或损坏时优雅回退默认配置
            missing_loaded = core.load_project_info(config_path=str(Path(tmpdir) / "missing.json"))
            self.assertEqual(missing_loaded, core.ProjectInfo())

            broken_path = Path(tmpdir) / "broken.json"
            broken_path.write_text("{not valid json", encoding="utf-8")
            broken_loaded = core.load_project_info(config_path=str(broken_path))
            self.assertEqual(broken_loaded, core.ProjectInfo())

    def test_custom_project_info_injection_and_blank_signature_date(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_dir = Path(tmpdir) / "out_blank"
            custom_info = core.ProjectInfo(
                firm_name="天衡至诚会计师事务所（特殊普通合伙）",
                audit_year="2024",
                confirm_date="2024年12月31日",
                cancel_period="自2024年01月01日起至2024年12月31日期间",
                return_address="上海市浦东新区陆家嘴环路999号22楼",
                contact_person="陈审计",
                contact_phone="021-88889999",
                postal_code="200120",
                contact_email="chen@tianheng.example",
                sign_date="",
            )

            config = core.BankGenerationConfig(
                excel_path=str(core.get_builtin_excel_sample_path()),
                output_dir=str(out_dir),
                project_info=custom_info,
                selected_row_numbers={2},
            )
            summary = core.batch_generate_bank_confirmations(config)
            self.assertEqual(summary.total, 1)
            self.assertEqual(summary.succeeded, 1)
            self.assertEqual(summary.failed, 0)

            docx_path = Path(summary.items[0].output_path)
            full_text = _extract_docx_full_text(docx_path)

            # 校验自定义事务所与回函字段全部精准注入
            for expected in (
                custom_info.firm_name,
                custom_info.return_address,
                custom_info.contact_person,
                custom_info.contact_phone,
                custom_info.postal_code,
                custom_info.contact_email,
                "2024年度",
                custom_info.confirm_date,
                custom_info.cancel_period,
            ):
                self.assertIn(expected, full_text, f"未在生成文档中找到预期字段：{expected}")

            # 校验内置模板默认回函信息未残留
            for leftover in (
                core._TPL_FIRM,
                core._TPL_ADDRESS,
                core._TPL_CONTACT,
                core._TPL_PHONE,
                core._TPL_POSTAL,
                core._TPL_EMAIL,
                core._TPL_AUDIT_YEAR,
                core._TPL_CONFIRM_DATE,
                core._TPL_CANCEL_PERIOD,
            ):
                self.assertNotIn(leftover, full_text, f"文档中仍残留默认模板文本：{leftover}")

            # 校验 sign_date="" 时落款日期保留下划线留白，无残留 "2026" 或 "15"
            root = _read_docx_root(docx_path)
            sign_p = _find_signature_date_paragraph(root)
            sign_txt = "".join(t.text or "" for t in sign_p.xpath(".//w:t", namespaces=core.NS))
            self.assertIn("年", sign_txt)
            self.assertIn("月", sign_txt)
            self.assertIn("日", sign_txt)
            self.assertNotIn("2026", sign_txt)
            self.assertNotIn("15", sign_txt)
            self.assertNotIn("01", sign_txt)
            # 确认下划线留白 run 完整保留（年/月/日前各有一段带 w:u 的空白 run）
            underlined_ws_runs = [
                r
                for r in sign_p.findall(f"{{{core.W_NS}}}r")
                if r.xpath(".//w:u", namespaces=core.NS)
                and any((t.text or "").strip() == "" and len(t.text or "") > 0 for t in r.findall(f"{{{core.W_NS}}}t"))
            ]
            self.assertGreaterEqual(len(underlined_ws_runs), 3)

    def test_custom_signature_date_formatting(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_dir = Path(tmpdir) / "out_dated"
            info = core.ProjectInfo(sign_date="2026-03-09")
            config = core.BankGenerationConfig(
                excel_path=str(core.get_builtin_excel_sample_path()),
                output_dir=str(out_dir),
                project_info=info,
                selected_row_numbers={2},
            )
            summary = core.batch_generate_bank_confirmations(config)
            self.assertEqual(summary.succeeded, 1)

            root = _read_docx_root(summary.items[0].output_path)
            sign_p = _find_signature_date_paragraph(root)
            sign_txt = "".join(t.text or "" for t in sign_p.xpath(".//w:t", namespaces=core.NS))
            self.assertIn("2026", sign_txt)
            self.assertIn("03", sign_txt)
            self.assertIn("09", sign_txt)
            self.assertEqual(sign_txt.replace(" ", ""), "2026年03月09日")
            self.assertNotIn("15", sign_txt)


class TestBuiltinExcelWorkflow(unittest.TestCase):
    """场景 3：内置 Excel 参考样例全流程测试（单行模式 + 同公司同银行一对多合并模式）。"""

    def test_single_row_mode_preserves_leading_zeros_and_optional_columns(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_dir = Path(tmpdir) / "single"
            config = core.BankGenerationConfig(
                excel_path=str(core.get_builtin_excel_sample_path()),
                output_dir=str(out_dir),
                merge_same_company_bank=False,
            )
            summary = core.batch_generate_bank_confirmations(config)

            self.assertEqual(summary.total, 5)
            self.assertEqual(summary.succeeded, 5)
            self.assertEqual(summary.failed, 0)

            by_filename = {Path(it.output_path).name: Path(it.output_path) for it in summary.items}
            self.assertEqual(len(by_filename), 5)

            # 1) 验证第 1 条（基本存款账户可选列准确写入表 1）
            f1 = by_filename["甲-A行-1_甲有限公司.docx"]
            root1 = _read_docx_root(f1)
            tables1 = root1.xpath(".//w:tbl", namespaces=core.NS)
            self.assertEqual(len(tables1[0].findall(f"{{{core.W_NS}}}tr")), 2)
            tbl1_rows = _extract_table_matrix(tables1[1])
            self.assertEqual(len(tbl1_rows), 2)
            self.assertEqual(tbl1_rows[1][0], "甲有限公司")
            self.assertEqual(tbl1_rows[1][1], "1000000000000000001")
            self.assertEqual(tbl1_rows[1][2], "人民币(CNY)")
            self.assertEqual(tbl1_rows[1][3], "活期")
            self.assertEqual(tbl1_rows[1][4], "基本存款账户")
            self.assertEqual(tbl1_rows[1][5], "100,000.00")

            # 2) 验证前导零账号 03000000001 完整保留（表 1 + 扣费授权正文）
            f2 = by_filename["甲-A行-2_甲有限公司.docx"]
            root2 = _read_docx_root(f2)
            tbl2_rows = _extract_table_matrix(root2.xpath(".//w:tbl", namespaces=core.NS)[1])
            self.assertEqual(tbl2_rows[1][1], "03000000001")
            self.assertEqual(tbl2_rows[1][4], "一般存款账户")
            self.assertEqual(tbl2_rows[1][5], "50,000.00")
            self.assertIn("03000000001", _extract_docx_full_text(f2))

            # 3) 验证长前导零账号 0701000000000000000001 与 0.00 余额完整保留
            f5 = by_filename["丙-D行-1_丙有限公司.docx"]
            root5 = _read_docx_root(f5)
            tbl5_rows = _extract_table_matrix(root5.xpath(".//w:tbl", namespaces=core.NS)[1])
            self.assertEqual(tbl5_rows[1][0], "丙有限公司")
            self.assertEqual(tbl5_rows[1][1], "0701000000000000000001")
            self.assertEqual(tbl5_rows[1][5], "0.00")
            self.assertIn("0701000000000000000001", _extract_docx_full_text(f5))

    def test_merge_same_company_bank_mode(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_dir = Path(tmpdir) / "merged"
            config = core.BankGenerationConfig(
                excel_path=str(core.get_builtin_excel_sample_path()),
                output_dir=str(out_dir),
                merge_same_company_bank=True,
            )
            summary = core.batch_generate_bank_confirmations(config)

            self.assertEqual(summary.total, 4)
            self.assertEqual(summary.succeeded, 4)
            self.assertEqual(summary.failed, 0)

            by_filename = {Path(it.output_path).name: it for it in summary.items}
            self.assertIn("甲-A行-1_甲有限公司.docx", by_filename)
            merged_item = by_filename["甲-A行-1_甲有限公司.docx"]
            self.assertEqual(merged_item.merged_count, 2)
            self.assertEqual(merged_item.row_numbers, [2, 3])

            root = _read_docx_root(merged_item.output_path)
            tables = root.xpath(".//w:tbl", namespaces=core.NS)
            self.assertGreaterEqual(len(tables), 2)

            # 表 0 必须保持 2 行不被克隆
            tbl0_trs = tables[0].findall(f"{{{core.W_NS}}}tr")
            self.assertEqual(len(tbl0_trs), 2)

            # 表 1 精确扩展为 3 行（1 表头 + 2 账户明细）
            tbl1_rows = _extract_table_matrix(tables[1])
            self.assertEqual(len(tbl1_rows), 3)

            # 第 1 笔明细
            self.assertEqual(tbl1_rows[1][0], "甲有限公司")
            self.assertEqual(tbl1_rows[1][1], "1000000000000000001")
            self.assertEqual(tbl1_rows[1][4], "基本存款账户")
            self.assertEqual(tbl1_rows[1][5], "100,000.00")

            # 第 2 笔明细
            self.assertEqual(tbl1_rows[2][0], "甲有限公司")
            self.assertEqual(tbl1_rows[2][1], "03000000001")
            self.assertEqual(tbl1_rows[2][4], "一般存款账户")
            self.assertEqual(tbl1_rows[2][5], "50,000.00")

            # 其余 3 份均为单账户（表 1 保持 2 行）
            for name, item in by_filename.items():
                if name == "甲-A行-1_甲有限公司.docx":
                    continue
                self.assertEqual(item.merged_count, 1)
                other_root = _read_docx_root(item.output_path)
                other_tbl1 = other_root.xpath(".//w:tbl", namespaces=core.NS)[1]
                self.assertEqual(len(other_tbl1.findall(f"{{{core.W_NS}}}tr")), 2)


class TestExcelInputIntegrity(unittest.TestCase):
    def test_existing_suffix_headers_do_not_overwrite_columns(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir) / "synthetic.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["余额", "余额", "余额(2)", "余额"])
            ws.append([100, 200, 300, 400])
            wb.save(source)
            wb.close()
            dataset = core.load_excel_data(str(source))
            self.assertEqual(dataset.headers, ["余额", "余额(3)", "余额(2)", "余额(4)"])
            self.assertEqual(list(dataset.rows[0].values.values()), [100, 200, 300, 400])

    def test_explicit_missing_sheet_and_stale_mapping_do_not_generate(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir) / "synthetic.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Approved"
            ws.append(["单位名称", "余额", "银行账号", "函证抬头", "索引号"])
            ws.append(["合成企业", 42.5, "000123", "示例银行", "SYN-1"])
            wb.save(source)
            wb.close()
            config = core.BankGenerationConfig(
                excel_path=str(source), output_dir=str(Path(tmpdir) / "not-created"), sheet_name="Missing"
            )
            with self.assertRaisesRegex(ValueError, "工作表不存在"):
                core.batch_generate_bank_confirmations(config)
            self.assertFalse(Path(config.output_dir).exists())
            config.sheet_name = "Approved"
            config.column_mapping = core.auto_match_bank_columns(core.load_excel_data(str(source)).headers)
            config.column_mapping.balance = "Removed balance header"
            with self.assertRaisesRegex(ValueError, "列不存在"):
                core.batch_generate_bank_confirmations(config)
            self.assertFalse(Path(config.output_dir).exists())
            config.column_mapping.balance = "余额"
            summary = core.batch_generate_bank_confirmations(config)
            self.assertEqual((summary.total, summary.succeeded, summary.failed), (1, 1, 0))

    def test_incomplete_identity_is_never_merged(self):
        mapping = core.ColumnMapping(company="company", bank_header="bank")
        data = [("A", ""), ("A", ""), ("", "B"), ("", "B"), ("A","B"), ("A","B")]
        rows = [
            core.ExcelRow(i, False, {}, {"company":company, "bank":bank})
            for i, (company,bank) in enumerate(data, start=2)
        ]
        grouped = core.group_bank_rows(rows, mapping, True)
        self.assertEqual([[r.row_number for r in group] for group in grouped], [[2],[3],[4],[5],[6,7]])

    def test_ledger_keeps_source_text_as_literal(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir) / "synthetic.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["单位名称", "余额", "银行账号", "函证抬头", "索引号"])
            ws.append(["合成企业", 42.5, "000123", "示例银行", "=1+1"])
            ws["E2"].data_type = "s"
            wb.save(source)
            wb.close()
            config = core.BankGenerationConfig(
                excel_path=str(source), output_dir=str(Path(tmpdir) / "out"), export_ledger=True
            )
            summary = core.batch_generate_bank_confirmations(config)
            self.assertEqual(summary.succeeded, 1)
            result = openpyxl.load_workbook(summary.ledger_path, data_only=False)
            try:
                self.assertEqual(result.active["F2"].value, "=1+1")
                self.assertEqual(result.active["F2"].data_type, "s")
            finally:
                result.close()


class TestSyntheticFilteredExcelRegression(unittest.TestCase):
    """场景 4：Excel 筛选隐藏行与「差异」列识别（使用临时合成工作簿）。"""

    @staticmethod
    def _make_workbook(path: Path) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "发函整理"
        ws.append(
            ["单位名称-最新名称", "25/12/31余额", "差异", "账号", "函证抬头", "索引号"]
        )
        ws.append(
            ["甲有限公司", 100000, 0, "03000000001", "A银行股份有限公司XX支行", "甲-A行-1"]
        )
        ws.append(
            ["甲有限公司", 50000, 0, "03000000002", "A银行股份有限公司XX支行", "甲-A行-2"]
        )
        ws.append(
            ["乙有限公司", 80000, 0, "03000000003", "B银行股份有限公司XX支行", "乙-B行-1"]
        )
        ws.row_dimensions[3].hidden = True
        wb.save(path)
        wb.close()

    def test_auto_match_columns_excludes_diff_column(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx = Path(tmpdir) / "synthetic.xlsx"
            self._make_workbook(xlsx)

            dataset = core.load_excel_data(str(xlsx))
            self.assertEqual(len(dataset.rows), 3)
            self.assertEqual(dataset.visible_count, 2)
            self.assertEqual(dataset.hidden_count, 1)

            col_map = core.auto_match_bank_columns(dataset.headers)
            self.assertEqual(col_map.missing_required(), [])
            self.assertEqual(col_map.company, "单位名称-最新名称")
            self.assertEqual(col_map.balance, "25/12/31余额")
            self.assertNotEqual(col_map.balance, "差异")
            self.assertNotIn("差异", col_map.balance)
            self.assertEqual(col_map.account_no, "账号")
            self.assertEqual(col_map.bank_header, "函证抬头")
            self.assertEqual(col_map.index_no, "索引号")

    def test_skip_hidden_rows_generation(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx = Path(tmpdir) / "synthetic.xlsx"
            self._make_workbook(xlsx)

            cfg_all = core.BankGenerationConfig(
                excel_path=str(xlsx),
                output_dir=str(Path(tmpdir) / "all_3"),
                skip_hidden_rows=False,
            )
            summary_all = core.batch_generate_bank_confirmations(cfg_all)
            self.assertEqual(summary_all.total, 3)
            self.assertEqual(summary_all.succeeded, 3)
            self.assertEqual(summary_all.failed, 0)

            cfg_visible = core.BankGenerationConfig(
                excel_path=str(xlsx),
                output_dir=str(Path(tmpdir) / "visible_2"),
                skip_hidden_rows=True,
            )
            summary_visible = core.batch_generate_bank_confirmations(cfg_visible)
            self.assertEqual(summary_visible.total, 2)
            self.assertEqual(summary_visible.succeeded, 2)
            self.assertEqual(summary_visible.failed, 0)


class TestMergedPrintLedgerAndPdf(unittest.TestCase):
    """场景 5：合并打印总档、发函控制清单与 PDF 导出容错测试。"""

    def test_merged_print_docx_and_control_ledger(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_dir = Path(tmpdir) / "bundle"
            config = core.BankGenerationConfig(
                excel_path=str(core.get_builtin_excel_sample_path()),
                output_dir=str(out_dir),
                merge_same_company_bank=True,
                export_merged_print_docx=True,
                export_ledger=True,
            )
            summary = core.batch_generate_bank_confirmations(config)
            self.assertEqual(summary.succeeded, 4)

            # --- 校验《全部合并打印版.docx》 ---
            merged_path = Path(summary.merged_print_path)
            self.assertEqual(merged_path.name, "全部合并打印版.docx")
            self.assertTrue(merged_path.is_file())

            merged_root = _read_docx_root(merged_path)
            merged_body = merged_root.find(f"{{{core.W_NS}}}body")
            self.assertIsNotNone(merged_body)
            assert merged_body is not None

            # <w:sectPr> 唯一且严格位于 <w:body> 末尾
            sect_prs = [c for c in merged_body if c.tag == f"{{{core.W_NS}}}sectPr"]
            self.assertEqual(len(sect_prs), 1)
            self.assertEqual(merged_body[-1].tag, f"{{{core.W_NS}}}sectPr")

            # 校验硬分页符增量恰好为 N - 1（同时校验插入的独立分页段落数 == N - 1）
            n_docs = len(summary.items)
            single_doc_breaks = sum(
                _count_page_breaks(_read_docx_root(it.output_path)) for it in summary.items
            )
            merged_breaks = _count_page_breaks(merged_root)
            self.assertEqual(merged_breaks - single_doc_breaks, n_docs - 1)

            inserted_sep_paras = [
                child
                for child in merged_body
                if child.tag == f"{{{core.W_NS}}}p"
                and not child.attrib
                and len(child) == 1
                and child[0].tag == f"{{{core.W_NS}}}r"
                and len(child[0]) == 1
                and child[0][0].tag == f"{{{core.W_NS}}}br"
                and child[0][0].get(f"{{{core.W_NS}}}type") == "page"
            ]
            self.assertEqual(len(inserted_sep_paras), n_docs - 1)

            # --- 校验《发函控制清单.xlsx》 ---
            ledger_path = Path(summary.ledger_path)
            self.assertEqual(ledger_path.name, "发函控制清单.xlsx")
            self.assertTrue(ledger_path.is_file())

            wb = openpyxl.load_workbook(ledger_path)
            try:
                ws = wb.active
                self.assertEqual(ws.title, "发函控制清单")
                self.assertEqual(ws.freeze_panes, "A2")
                self.assertTrue(ws.auto_filter.ref)
                self.assertTrue(ws.auto_filter.ref.startswith("A1:"))
                self.assertTrue(ws.auto_filter.ref.endswith(str(n_docs + 1)))

                headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
                idx_merged_cnt = headers.index("合并账户数") + 1
                idx_row_nums = headers.index("Excel行号") + 1
                idx_account = headers.index("银行账号") + 1
                idx_status = headers.index("生成状态") + 1

                self.assertEqual(ws.max_row, n_docs + 1)
                # 第 1 条（原 Excel 第 2、3 行合并）
                self.assertEqual(ws.cell(2, idx_status).value, "成功")
                self.assertEqual(ws.cell(2, idx_merged_cnt).value, 2)
                self.assertEqual(ws.cell(2, idx_row_nums).value, "2, 3")
                self.assertIn("1000000000000000001", str(ws.cell(2, idx_account).value))
                self.assertIn("03000000001", str(ws.cell(2, idx_account).value))

                # 其余 3 条均为单账户
                expected_rows = [(3, 1, "4"), (4, 1, "5"), (5, 1, "6")]
                for excel_r, exp_cnt, exp_src_rows in expected_rows:
                    self.assertEqual(ws.cell(excel_r, idx_merged_cnt).value, exp_cnt)
                    self.assertEqual(ws.cell(excel_r, idx_row_nums).value, exp_src_rows)
            finally:
                wb.close()

    def test_export_docx_to_pdf_graceful_degradation_when_com_unavailable(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            dummy_docx = Path(tmpdir) / "sample.docx"
            dummy_docx.write_bytes(b"placeholder")
            pdf_dir = Path(tmpdir) / "pdfs"

            # 情况 A：环境缺少 pywin32（import 失败）
            with mock.patch.dict(
                sys.modules,
                {"pythoncom": None, "win32com": None, "win32com.client": None},
            ):
                res_no_pywin32 = core.export_docx_to_pdf(
                    [str(dummy_docx)], pdf_output_dir=str(pdf_dir)
                )
            self.assertEqual(res_no_pywin32.total, 1)
            self.assertEqual(res_no_pywin32.succeeded, 0)
            self.assertEqual(res_no_pywin32.failed, 1)
            self.assertTrue(res_no_pywin32.errors)

            # 情况 B：pywin32 存在，但本机未安装 Word / WPS（DispatchEx 全部失败）
            fake_pythoncom = SimpleNamespace(
                CoInitialize=mock.MagicMock(),
                CoUninitialize=mock.MagicMock(),
            )
            fake_win32_client = SimpleNamespace(
                DispatchEx=mock.MagicMock(side_effect=RuntimeError("COM class not registered"))
            )
            fake_win32com = SimpleNamespace(client=fake_win32_client)

            with mock.patch.dict(
                sys.modules,
                {
                    "pythoncom": fake_pythoncom,
                    "win32com": fake_win32com,
                    "win32com.client": fake_win32_client,
                },
            ):
                res_no_app = core.export_docx_to_pdf(
                    [str(dummy_docx)], pdf_output_dir=str(pdf_dir)
                )

            self.assertEqual(res_no_app.total, 1)
            self.assertEqual(res_no_app.succeeded, 0)
            self.assertEqual(res_no_app.failed, 1)
            self.assertEqual(res_no_app.engine_name, "")
            self.assertTrue(any("Word" in e or "WPS" in e for e in res_no_app.errors))
            fake_pythoncom.CoInitialize.assert_called_once()
            fake_pythoncom.CoUninitialize.assert_called_once()

    def test_export_docx_to_pdf_calls_saveas2_and_releases_resources(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            doc1 = Path(tmpdir) / "a.docx"
            doc2 = Path(tmpdir) / "b.docx"
            doc1.write_bytes(b"docx-1")
            doc2.write_bytes(b"docx-2")
            pdf_dir = Path(tmpdir) / "pdf_out"

            mock_doc_instances: list[mock.MagicMock] = []

            def fake_open(path: str, ReadOnly: bool = True) -> mock.MagicMock:
                self.assertTrue(ReadOnly)
                d = mock.MagicMock(name=f"Doc({Path(path).name})")
                mock_doc_instances.append(d)
                return d

            mock_word_app = mock.MagicMock(name="WordApplication")
            mock_word_app.Documents.Open.side_effect = fake_open

            fake_pythoncom = SimpleNamespace(
                CoInitialize=mock.MagicMock(),
                CoUninitialize=mock.MagicMock(),
            )
            fake_win32_client = SimpleNamespace(
                DispatchEx=mock.MagicMock(return_value=mock_word_app)
            )
            fake_win32com = SimpleNamespace(client=fake_win32_client)

            progress_events: list[tuple[int, int, str]] = []

            with mock.patch.dict(
                sys.modules,
                {
                    "pythoncom": fake_pythoncom,
                    "win32com": fake_win32com,
                    "win32com.client": fake_win32_client,
                },
            ):
                summary = core.export_docx_to_pdf(
                    [str(doc1), str(doc2)],
                    pdf_output_dir=str(pdf_dir),
                    progress_callback=lambda i, n, p: progress_events.append((i, n, p)),
                )

            self.assertEqual(summary.total, 2)
            self.assertEqual(summary.succeeded, 2)
            self.assertEqual(summary.failed, 0)
            self.assertEqual(summary.engine_name, "Microsoft Word")
            self.assertEqual(summary.errors, [])
            self.assertEqual(len(progress_events), 2)

            # 验证每个文档均正确调用 SaveAs2(..., FileFormat=17) 与 Close(False)
            self.assertEqual(len(mock_doc_instances), 2)
            expected_pdfs = [
                str((pdf_dir / "a.pdf").resolve()),
                str((pdf_dir / "b.pdf").resolve()),
            ]
            for d_mock, exp_pdf in zip(mock_doc_instances, expected_pdfs):
                d_mock.SaveAs2.assert_called_once_with(exp_pdf, FileFormat=17)
                d_mock.Close.assert_called_once_with(False)

            self.assertEqual(summary.pdf_paths[str(doc1.resolve())], expected_pdfs[0])
            self.assertEqual(summary.pdf_paths[str(doc2.resolve())], expected_pdfs[1])

            # 验证 COM 资源彻底释放
            fake_win32_client.DispatchEx.assert_called_once_with("Word.Application")
            mock_word_app.Quit.assert_called_once()
            fake_pythoncom.CoInitialize.assert_called_once()
            fake_pythoncom.CoUninitialize.assert_called_once()

    def test_prepare_reference_preview_file_excel_and_word(self) -> None:
        excel_preview = Path(core.prepare_reference_preview_file("excel"))
        word_preview = Path(core.prepare_reference_preview_file("word"))
        self.assertTrue(excel_preview.is_file())
        self.assertTrue(word_preview.is_file())
        self.assertEqual(excel_preview.suffix.lower(), ".xlsx")
        self.assertEqual(word_preview.suffix.lower(), ".docx")
        self.assertGreater(excel_preview.stat().st_size, 1000)
        self.assertGreater(word_preview.stat().st_size, 1000)


if __name__ == "__main__":
    unittest.main(verbosity=2)
