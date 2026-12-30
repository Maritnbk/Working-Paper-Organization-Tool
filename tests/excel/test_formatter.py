"""核心行为测试：用测试文件里的真实底稿验证排版结果。"""

from __future__ import annotations

import os
import shutil
import struct
import tempfile
import unittest
import zipfile

from lxml import etree

from excel_formatter import (
    BatchPlanningError,
    BatchRequest,
    FormattingError,
    InputMode,
    WorkbookIntegrityError,
    format_file,
    find_skipped_legacy_files,
    is_formatted_output_name,
    plan_batch,
    validate,
)
from excel_formatter import rules, printer_settings, row_height, xls_support
from excel_formatter.ooxml import qn

_M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
_SAMPLES = os.path.join(_ROOT, "测试文件")
_SAMPLE = os.path.join(_SAMPLES, "4104 应收账款.xlsx")
# 测试样例含真实底稿数据，不随仓库分发；缺少样例时自动跳过依赖它的用例。
_HAS_SAMPLES = os.path.isdir(_SAMPLES) and os.path.isfile(_SAMPLE)
_MISSING_SAMPLES = "缺少 测试文件/ 样例（样例不随仓库分发）"


def _load(path: str, entry: str):
    with zipfile.ZipFile(path) as archive:
        return etree.fromstring(archive.read(entry))


class RulesTests(unittest.TestCase):
    def test_target_formats(self):
        self.assertEqual(rules.get_target_number_format(), "#,##0.00;-#,##0.00")
        self.assertEqual(rules.get_target_percentage_format(), "0.00%")
        self.assertEqual(rules.get_target_chinese_font_name(), "宋体")
        self.assertEqual(rules.get_target_western_font_name(), "Times New Roman")

    def test_date_detection(self):
        self.assertTrue(rules.is_date_number_format("yyyy-mm-dd"))
        self.assertTrue(rules.is_date_number_format("[h]:mm:ss"))
        self.assertFalse(rules.is_date_number_format("#,##0.00"))

    def test_percentage_detection(self):
        self.assertTrue(rules.is_percentage_number_format("0.00%"))
        self.assertFalse(rules.is_percentage_number_format('0.00"%"'))
        self.assertFalse(rules.is_percentage_number_format("0.00\\%"))

    def test_mode_helpers(self):
        self.assertTrue(rules.includes_number_format(3))
        self.assertTrue(rules.includes_border_uniform(3))
        self.assertFalse(rules.includes_number_format(2))
        self.assertFalse(rules.includes_border_uniform(1))

    def test_non_monetary_header_keywords(self):
        for text in ("索引号", "索引", "页码", "页次"):
            self.assertTrue(rules.is_non_monetary_header_text(text), text)
        self.assertFalse(rules.is_non_monetary_header_text("索引号金额"))
        self.assertFalse(rules.is_non_monetary_header_text("金额"))


class PlannerTests(unittest.TestCase):
    def test_formatted_name_detection(self):
        self.assertTrue(is_formatted_output_name("a_已排版.xlsx"))
        self.assertTrue(is_formatted_output_name("a_已排版 (2).xlsx"))
        self.assertFalse(is_formatted_output_name("a.xlsx"))

    @unittest.skipUnless(_HAS_SAMPLES, _MISSING_SAMPLES)
    def test_folder_plan_rejects_source_output(self):
        with self.assertRaises(BatchPlanningError):
            plan_batch(
                BatchRequest(
                    mode=InputMode.FOLDER,
                    selected_folder=_SAMPLES,
                    output_root_directory=_SAMPLES,
                )
            )

    @unittest.skipUnless(_HAS_SAMPLES, _MISSING_SAMPLES)
    def test_folder_plan_appends_marker(self):
        with tempfile.TemporaryDirectory() as output:
            plan = plan_batch(
                BatchRequest(
                    mode=InputMode.FOLDER,
                    selected_folder=_SAMPLES,
                    output_root_directory=output,
                )
            )
            # 样本数量随「测试文件」目录变化，动态统计，避免每加一个文件就要改测试。
            expected = len(
                [
                    name
                    for name in os.listdir(_SAMPLES)
                    if name.lower().endswith(".xlsx") and not name.startswith("~$")
                ]
            )
            self.assertEqual(len(plan), expected)
            self.assertGreater(expected, 0)
            for operation in plan:
                self.assertTrue(os.path.basename(operation.output_path).endswith("_已排版.xlsx"))

    def test_no_mode_rejected(self):
        with self.assertRaises(BatchPlanningError):
            plan_batch(
                BatchRequest(mode=InputMode.FILES, selected_files=(_SAMPLE,), processing_modes=0)
            )


@unittest.skipUnless(_HAS_SAMPLES, _MISSING_SAMPLES)
class FormattingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.directory = tempfile.mkdtemp()
        cls.output = os.path.join(cls.directory, "4104 应收账款_已排版.xlsx")
        cls.result = format_file(_SAMPLE, cls.output)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.directory, ignore_errors=True)

    def test_result_counts(self):
        self.assertGreater(self.result.sheet_count, 0)
        self.assertGreater(self.result.formatted_cell_count, 0)
        self.assertEqual(self.result.warnings, ())

    def test_integrity_validator_accepts_output(self):
        validate(_SAMPLE, self.output)

    def test_theme_fonts_rewritten(self):
        theme = _load(self.output, "xl/theme/theme1.xml")
        for scheme in theme.iter(_A + "fontScheme"):
            for which in ("majorFont", "minorFont"):
                fonts = scheme.find(_A + which)
                self.assertEqual(fonts.find(_A + "latin").get("typeface"), "Times New Roman")
                self.assertEqual(fonts.find(_A + "ea").get("typeface"), "宋体")

    def test_fills_cleared_and_borders_thin(self):
        styles = _load(self.output, "xl/styles.xml")
        self.assertEqual(len(styles.findall(f".//{_M}fills/{_M}fill")), 2)
        for border in styles.findall(f".//{_M}borders/{_M}border"):
            for edge in border:
                style = edge.get("style")
                if style and style != "none":
                    self.assertEqual(style, "thin")

    def test_amount_format_applied(self):
        styles = _load(self.output, "xl/styles.xml")
        codes = {
            node.get("numFmtId"): node.get("formatCode")
            for node in styles.findall(f".//{_M}numFmts/{_M}numFmt")
        }
        self.assertIn(rules.get_target_number_format(), codes.values())

    def test_page_setup_is_a4_fit_to_page(self):
        with zipfile.ZipFile(self.output) as archive:
            workbook = etree.fromstring(archive.read("xl/workbook.xml"))
            rels = etree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
            targets = {rel.get("Id"): rel.get("Target") for rel in rels}
            ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
            for sheet in workbook.iter(_M + "sheet"):
                target = targets[sheet.get(ns_r + "id")].lstrip("/")
                part = target if target.startswith("xl/") else "xl/" + target
                worksheet = etree.fromstring(archive.read(part))
                setup = worksheet.find(_M + "pageSetup")
                self.assertEqual(setup.get("paperSize"), "9")
                self.assertEqual(setup.get("fitToWidth"), "1")
                properties = worksheet.find(f"{_M}sheetPr/{_M}pageSetUpPr")
                self.assertEqual(properties.get("fitToPage"), "1")
                margins = worksheet.find(_M + "pageMargins")
                self.assertAlmostEqual(float(margins.get("left")), 0.5906, places=3)

    def test_print_area_defined(self):
        workbook = _load(self.output, "xl/workbook.xml")
        areas = [
            node
            for node in workbook.iter(_M + "definedName")
            if (node.get("name") or "").lower() == "_xlnm.print_area"
        ]
        self.assertTrue(areas)

    def test_printer_settings_orientation_matches_page_setup(self):
        """DEVMODE 的打印方向必须跟 pageSetup 一致，否则 Excel 按旧方向分页。"""
        with zipfile.ZipFile(self.output) as archive:
            workbook = etree.fromstring(archive.read("xl/workbook.xml"))
            rels = etree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
            targets = {rel.get("Id"): rel.get("Target") for rel in rels}
            ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

            checked = 0
            for sheet in workbook.iter(_M + "sheet"):
                target = targets[sheet.get(ns_r + "id")].lstrip("/")
                part = target if target.startswith("xl/") else "xl/" + target
                worksheet = etree.fromstring(archive.read(part))
                setup = worksheet.find(_M + "pageSetup")
                if setup is None:
                    continue

                settings = printer_settings.resolve_printer_settings_path(
                    _Archive(archive), part, worksheet
                )
                if settings is None:
                    continue

                devmode = printer_settings.read_devmode(archive.read(settings))
                self.assertIsNotNone(devmode, "DEVMODE 应可解析：%s" % settings)
                expected = 2 if setup.get("orientation") == "landscape" else 1
                self.assertEqual(
                    devmode.orientation,
                    expected,
                    "工作表“%s”的 DEVMODE 方向与 pageSetup 不一致" % sheet.get("name"),
                )
                checked += 1

            self.assertGreater(checked, 0, "样例文件应至少有一张表带 printerSettings")


class _Archive:
    """给 printer_settings 用的最小归档视图，复用 zipfile 的读取接口。"""

    def __init__(self, archive) -> None:
        self._archive = archive

    def namelist(self):
        return self._archive.namelist()

    def read(self, name):
        return self._archive.read(name)


class PrinterSettingsTests(unittest.TestCase):
    """DEVMODE 解析与改写的单元测试，不依赖样例文件。"""

    def _sample_devmode(self, orientation: int = 1) -> bytes:
        data = bytearray(220 + 358)
        struct.pack_into("<H", data, 68, 220)
        struct.pack_into("<H", data, 70, 358)
        struct.pack_into("<I", data, 72, 0x0780FF43)
        struct.pack_into("<h", data, 76, orientation)
        struct.pack_into("<h", data, 78, 9)
        struct.pack_into("<h", data, 80, 2970)
        struct.pack_into("<h", data, 82, 2100)
        return bytes(data)

    def test_read_devmode_rejects_truncated_part(self):
        self.assertIsNone(printer_settings.read_devmode(b"\x00" * 40))

    def test_read_devmode_rejects_inconsistent_size(self):
        data = bytearray(self._sample_devmode())
        struct.pack_into("<H", data, 70, 1)
        self.assertIsNone(printer_settings.read_devmode(bytes(data)))

    def test_read_devmode_parses_header(self):
        devmode = printer_settings.read_devmode(self._sample_devmode())
        self.assertEqual(devmode.orientation, 1)
        self.assertEqual(devmode.paper_size, 9)
        self.assertEqual(devmode.paper_width, 2100)
        self.assertEqual(devmode.paper_length, 2970)

    def test_patch_devmode_sets_landscape_and_keeps_length(self):
        original = self._sample_devmode(orientation=1)
        patched = printer_settings._patch_devmode(original, landscape=True)
        self.assertEqual(len(patched), len(original))
        self.assertEqual(printer_settings.read_devmode(patched).orientation, 2)

    def test_patch_devmode_is_idempotent(self):
        once = printer_settings._patch_devmode(self._sample_devmode(), landscape=True)
        twice = printer_settings._patch_devmode(once, landscape=True)
        self.assertEqual(once, twice)


class RowHeightTests(unittest.TestCase):
    """行高自适应：只调被换行文字撑破的行，且不越界、不缩行。"""

    def _worksheet(self, rows_xml: str, cols_xml: str = "", styles_xml: str = ""):
        root = etree.fromstring(
            '<worksheet xmlns="%s"><sheetFormatPr defaultRowHeight="14.25"/>'
            "%s<sheetData>%s</sheetData></worksheet>"
            % (_M[1:-1], cols_xml, rows_xml)
        )
        return root

    def _styles(self, wrap: bool = True, size: float = 9.0):
        alignment = '<alignment wrapText="1"/>' if wrap else ""
        return etree.fromstring(
            '<styleSheet xmlns="%s"><fonts><font><sz val="%s"/></font></fonts>'
            '<cellXfs><xf fontId="0">%s</xf></cellXfs></styleSheet>'
            % (_M[1:-1], size, alignment)
        )

    def test_raises_row_when_wrapped_text_needs_two_lines(self):
        # 列宽 15.8 装不下 19 个字符的中文，需 2 行；行高 14.25 只够 1 行。
        sheet = self._worksheet(
            '<row r="13" ht="14.25" customHeight="1">'
            '<c r="G13" s="0" t="inlineStr"><is><t>应付账款;主营业务成本;应交税费</t></is></c>'
            "</row>",
            '<cols><col min="7" max="7" width="15.8"/></cols>',
        )
        stats = row_height.autofit_rows(sheet, [], self._styles())
        self.assertEqual(stats.rows_raised, 1)
        row = sheet.find(qn("sheetData")).find(qn("row"))
        self.assertGreater(float(row.get("ht")), 14.25)
        self.assertEqual(row.get("customHeight"), "1")

    def test_leaves_tall_enough_row_untouched(self):
        sheet = self._worksheet(
            '<row r="13" ht="60" customHeight="1">'
            '<c r="G13" s="0" t="inlineStr"><is><t>应付账款;主营业务成本;应交税费</t></is></c>'
            "</row>",
            '<cols><col min="7" max="7" width="15.8"/></cols>',
        )
        stats = row_height.autofit_rows(sheet, [], self._styles())
        self.assertEqual(stats.rows_raised, 0)
        self.assertEqual(sheet.find(qn("sheetData")).find(qn("row")).get("ht"), "60")

    def test_ignores_cells_without_wrap(self):
        sheet = self._worksheet(
            '<row r="5" ht="14.25" customHeight="1">'
            '<c r="A5" s="0" t="inlineStr"><is><t>很长很长很长很长很长很长很长很长很长很长的文字</t></is></c>'
            "</row>",
            '<cols><col min="1" max="1" width="6"/></cols>',
        )
        stats = row_height.autofit_rows(sheet, [], self._styles(wrap=False))
        self.assertEqual(stats.rows_raised, 0)

    def test_does_not_exceed_excel_height_limit(self):
        # 近三千字的批注块：撑到上限也装不下，应保持原样而不是顶到 409。
        long_text = "调整分录:\n" + "\n".join("第%d行说明文字" % index for index in range(200))
        sheet = self._worksheet(
            '<row r="26" ht="15" customHeight="1">'
            '<c r="B26" s="0" t="inlineStr"><is><t>%s</t></is></c>'
            "</row>" % long_text,
            '<cols><col min="2" max="2" width="9.9"/></cols>',
        )
        stats = row_height.autofit_rows(sheet, [], self._styles())
        self.assertEqual(stats.rows_raised, 0)
        self.assertEqual(sheet.find(qn("sheetData")).find(qn("row")).get("ht"), "15")

    def test_hidden_row_is_skipped(self):
        sheet = self._worksheet(
            '<row r="1" ht="14.25" customHeight="1" hidden="1">'
            '<c r="A1" s="0" t="inlineStr"><is><t>---表名---\n审计程序\n---end---</t></is></c>'
            "</row>",
            '<cols><col min="1" max="1" width="16"/></cols>',
        )
        stats = row_height.autofit_rows(sheet, [], self._styles())
        self.assertEqual(stats.rows_raised, 0)

    def test_merged_anchor_uses_combined_width(self):
        # 横向合并 B:F 后宽度足够，不应撑高。
        sheet = self._worksheet(
            '<row r="4" ht="15" customHeight="1">'
            '<c r="B4" s="0" t="inlineStr"><is><t>被审计单位: 杭州铭智科技有限公司</t></is></c>'
            "</row>",
            '<cols><col min="2" max="6" width="9.9"/></cols>',
        )
        sheet.append(
            etree.fromstring(
                '<mergeCells xmlns="%s" count="1"><mergeCell ref="B4:F4"/></mergeCells>' % _M[1:-1]
            )
        )
        stats = row_height.autofit_rows(sheet, [], self._styles())
        self.assertEqual(stats.rows_raised, 0)

    def test_count_lines_respects_explicit_newlines(self):
        self.assertEqual(row_height._count_lines("a\nb\nc", 100), 3)
        self.assertEqual(row_height._count_lines("", 100), 1)

    def test_display_width_counts_wide_characters(self):
        self.assertEqual(row_height.display_width("abc"), 3)
        self.assertEqual(row_height.display_width("中文"), 4)


class SafetyTests(unittest.TestCase):
    @unittest.skipUnless(_HAS_SAMPLES, _MISSING_SAMPLES)
    def test_same_path_rejected(self):
        with self.assertRaises(FormattingError):
            format_file(_SAMPLE, _SAMPLE)

    @unittest.skipUnless(_HAS_SAMPLES, _MISSING_SAMPLES)
    def test_existing_output_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            output = os.path.join(directory, "x_已排版.xlsx")
            format_file(_SAMPLE, output)
            with self.assertRaises(FormattingError):
                format_file(_SAMPLE, output)

    def test_non_xlsx_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            fake = os.path.join(directory, "fake.xlsx")
            with open(fake, "w", encoding="utf-8") as handle:
                handle.write("not a zip")
            with self.assertRaises(Exception):
                format_file(fake, os.path.join(directory, "out.xlsx"))


class XlsSupportTests(unittest.TestCase):
    def _make_xls(self, path):
        xlwt = xls_support.xlwt
        workbook = xlwt.Workbook(encoding="utf-8")
        sheet = workbook.add_sheet("报表")
        sheet.write(0, 0, "项目")
        sheet.write(0, 1, "金额")
        sheet.write(1, 0, "营业收入")
        sheet.write(1, 1, 1234.567)
        sheet.write(2, 0, "备注")
        sheet.write(2, 1, "中文内容")
        sheet.write_merge(3, 3, 0, 1, "合并单元格")
        sheet.write(4, 0, xlwt.Formula("B2*2"))
        sheet.col(0).width = 6000
        sheet.col(1).width = 4000
        sheet.row(0).height = 400
        sheet.row(0).height_mismatch = True
        hidden = workbook.add_sheet("底稿目录")
        hidden.write(0, 0, "底稿目录")
        hidden.write(1, 0, "审计程序")
        hidden.visibility = 1
        workbook.save(path)

    def test_xls_formats_to_xlsx(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "旧表.xls")
            output = os.path.join(directory, "旧表_已排版.xlsx")
            self._make_xls(source)
            result = format_file(source, output)
            self.assertEqual(result.output_path, output)
            self.assertTrue(os.path.isfile(output))
            self.assertTrue(zipfile.is_zipfile(output))
            with zipfile.ZipFile(output) as archive:
                shared = etree.fromstring(archive.read("xl/sharedStrings.xml"))
                texts = ["".join(node.itertext()) for node in shared.findall(_M + "si")]
                self.assertIn("中文内容", texts)
                sheet = etree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
                values = [node.text for node in sheet.iter(_M + "v")]
                self.assertIn("1234.567", values)
                formulas = [node.text for node in sheet.iter(_M + "f")]
                self.assertTrue(any(formula and "B2*2" in formula for formula in formulas))
                merges = [node.get("ref") for node in sheet.iter(_M + "mergeCell")]
                self.assertIn("A4:B4", merges)
                workbook = etree.fromstring(archive.read("xl/workbook.xml"))
                relationships = etree.fromstring(
                    archive.read("xl/_rels/workbook.xml.rels")
                )
                targets = {
                    relationship.get("Id"): relationship.get("Target")
                    for relationship in relationships
                }
                namespace_r = (
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
                )
                hidden_sheet = next(
                    item
                    for item in workbook.iter(_M + "sheet")
                    if item.get("name") == "底稿目录"
                )
                self.assertEqual(hidden_sheet.get("state"), "hidden")
                target = targets[hidden_sheet.get(namespace_r + "id")].lstrip("/")
                hidden_part = target if target.startswith("xl/") else "xl/" + target
                hidden_root = etree.fromstring(archive.read(hidden_part))
                setup = hidden_root.find(_M + "pageSetup")
                self.assertEqual(setup.get("paperSize"), "9")
                self.assertEqual(setup.get("fitToWidth"), "1")

    def test_hidden_sheet_stays_hidden_and_active_tab_is_visible(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "隐藏表.xls")
            output = os.path.join(directory, "隐藏表_已排版.xlsx")
            xlwt = xls_support.xlwt
            workbook = xlwt.Workbook(encoding="utf-8")
            hidden = workbook.add_sheet("dxnsjtempsheet")
            hidden.write(0, 0, "隐藏表")
            hidden.visibility = 1
            visible = workbook.add_sheet("审计底稿目录")
            visible.write(0, 0, "序号")
            visible.write(0, 1, "索引号")
            visible.write(1, 0, 1)
            visible.write(1, 1, 1000)
            workbook.save(source)

            format_file(source, output)

            root = _load(output, "xl/workbook.xml")
            sheets = {sheet.get("name"): sheet for sheet in root.iter(_M + "sheet")}
            self.assertEqual(sheets["dxnsjtempsheet"].get("state"), "hidden")
            self.assertIn(sheets["审计底稿目录"].get("state"), (None, "visible"))
            view = root.find(f"{_M}bookViews/{_M}workbookView")
            self.assertEqual(view.get("activeTab"), "1")

    def test_xls_to_xls_output_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "旧表.xls")
            output = os.path.join(directory, "旧表_已排版.xls")
            self._make_xls(source)
            with self.assertRaises(FormattingError):
                format_file(source, output)

    def test_xls_output_has_no_generated_page_number_footer(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "旧表.xls")
            output = os.path.join(directory, "旧表_已排版.xlsx")
            self._make_xls(source)
            format_file(source, output)
            with zipfile.ZipFile(output) as archive:
                for name in archive.namelist():
                    if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
                        continue
                    worksheet = etree.fromstring(archive.read(name))
                    header_footer = worksheet.find(_M + "headerFooter")
                    if header_footer is None:
                        continue
                    for tag in ("oddFooter", "evenFooter", "firstFooter"):
                        footer = header_footer.find(_M + tag)
                        if footer is None:
                            continue
                        text = footer.text or ""
                        self.assertNotIn("&P", text)
                        self.assertNotIn("&N", text)

    def test_xls_to_xlsx_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "旧表.xls")
            output = os.path.join(directory, "旧表_已排版.xlsx")
            self._make_xls(source)
            format_file(source, output)
            self.assertTrue(zipfile.is_zipfile(output))

    def test_xlsx_to_xls_output(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "旧表.xls")
            intermediate = os.path.join(directory, "中间.xlsx")
            output = os.path.join(directory, "结果.xls")
            self._make_xls(source)
            format_file(source, intermediate)
            format_file(intermediate, output)
            book = xls_support.xlrd.open_workbook(output, formatting_info=True)
            sheet = book.sheet_by_index(0)
            self.assertEqual(sheet.cell_value(1, 1), 1234.567)
            self.assertEqual(sheet.cell_value(2, 1), "中文内容")

    def test_planner_accepts_xls_and_skips_xlsm(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "旧表.xls")
            self._make_xls(source)
            plan = plan_batch(
                BatchRequest(mode=InputMode.FILES, selected_files=(source,))
            )
            self.assertEqual(len(plan), 1)
            self.assertTrue(plan[0].output_path.endswith("_已排版.xlsx"))

            xlsm = os.path.join(directory, "宏表.xlsm")
            with open(xlsm, "wb") as handle:
                handle.write(b"not a workbook")
            request = BatchRequest(mode=InputMode.FILES, selected_files=(xlsm,))
            self.assertEqual(len(find_skipped_legacy_files(request)), 1)


class HiddenHeaderNumberFormatTests(unittest.TestCase):
    """隐藏标记行不能抢占表头，序号/索引号列应保留原数字格式。"""

    def _make_hidden_marker_xls(self, path):
        xlwt = xls_support.xlwt
        workbook = xlwt.Workbook(encoding="utf-8")

        serial_style = xlwt.XFStyle()
        serial_style.num_format_str = "0_  "

        sheet = workbook.add_sheet("审计底稿目录")
        sheet.write(0, 0, "---表名---")
        sheet.row(0).hidden = True
        sheet.write(1, 0, "calction")
        sheet.write(1, 1, "calction")
        sheet.row(1).hidden = True
        sheet.write(2, 0, "审计底稿目录")
        sheet.write(3, 0, "编制单位：测试公司")
        headers = ("是否修改", "序号", "底稿名称", "是否适用", "索引号", "页次")
        for column, text in enumerate(headers, start=1):
            sheet.write(4, column, text)
        sheet.write(5, 1, "是否修改")
        sheet.write(5, 2, "底稿显示名称")
        sheet.write(5, 5, "索引号")
        sheet.write(5, 6, "页次")
        sheet.row(5).hidden = True
        sheet.write(6, 2, 0, serial_style)
        sheet.row(6).hidden = True
        sheet.write(7, 1, "否")
        sheet.write(7, 2, 1, serial_style)
        sheet.write(7, 3, "名称A")
        sheet.write(7, 4, "是")
        sheet.write(7, 5, 1000)
        sheet.write(7, 6, 1)
        sheet.write(8, 1, "否")
        sheet.write(8, 2, 2, serial_style)
        sheet.write(8, 3, "名称B")
        sheet.write(8, 4, "是")
        sheet.write(8, 5, 1100)
        sheet.write(8, 6, 2)

        hidden_sheet = workbook.add_sheet("永久性档案清单")
        hidden_sheet.write(0, 1, "是否修改")
        hidden_sheet.write(0, 2, "序号")
        hidden_sheet.write(0, 3, "底稿名称")
        hidden_sheet.write(0, 4, "索引号")
        hidden_sheet.write(0, 5, "页次")
        hidden_sheet.write(1, 2, 0, serial_style)
        hidden_sheet.row(1).hidden = True
        hidden_sheet.write(2, 1, "否")
        hidden_sheet.write(2, 2, 1, serial_style)
        hidden_sheet.write(2, 3, "名称C")
        hidden_sheet.write(2, 4, 2000)
        hidden_sheet.write(2, 5, 1)
        hidden_sheet.visibility = 1
        workbook.save(path)

    def _make_hidden_header_only_xls(self, path):
        xlwt = xls_support.xlwt
        workbook = xlwt.Workbook(encoding="utf-8")
        sheet = workbook.add_sheet("隐藏表头")
        sheet.write(0, 0, "项目")
        sheet.write(0, 1, "金额")
        sheet.row(0).hidden = True
        sheet.write(1, 0, "营业收入")
        sheet.write(1, 1, 1234.567)
        workbook.save(path)

    def _cell_number_format(self, output, sheet_part, reference):
        with zipfile.ZipFile(output) as archive:
            styles = etree.fromstring(archive.read("xl/styles.xml"))
            sheet = etree.fromstring(archive.read(sheet_part))
        cell = next(node for node in sheet.iter(_M + "c") if node.get("r") == reference)
        style_index = int(cell.get("s") or 0)
        xf = styles.findall(f"{_M}cellXfs/{_M}xf")[style_index]
        num_fmt_id = int(xf.get("numFmtId") or 0)
        if num_fmt_id == 0:
            return "General"
        for node in styles.findall(f"{_M}numFmts/{_M}numFmt"):
            if int(node.get("numFmtId")) == num_fmt_id:
                return node.get("formatCode")
        return "builtin:%d" % num_fmt_id

    def test_hidden_marker_row_does_not_override_visible_header(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "隐藏行.xls")
            output = os.path.join(directory, "隐藏行_已排版.xlsx")
            self._make_hidden_marker_xls(source)
            format_file(source, output)

            for reference in ("C7", "C8", "C9"):
                self.assertEqual(
                    self._cell_number_format(output, "xl/worksheets/sheet1.xml", reference),
                    "0_  ",
                    reference,
                )
            for reference in ("F8", "F9", "G8", "G9"):
                self.assertEqual(
                    self._cell_number_format(output, "xl/worksheets/sheet1.xml", reference),
                    "General",
                    reference,
                )

            for reference in ("C2", "C3"):
                self.assertEqual(
                    self._cell_number_format(output, "xl/worksheets/sheet2.xml", reference),
                    "0_  ",
                    reference,
                )
            self.assertEqual(
                self._cell_number_format(output, "xl/worksheets/sheet2.xml", "E3"),
                "General",
            )

    def test_falls_back_to_hidden_header_when_no_visible_header_exists(self):
        with tempfile.TemporaryDirectory() as directory:
            source = os.path.join(directory, "隐藏表头.xls")
            output = os.path.join(directory, "隐藏表头_已排版.xlsx")
            self._make_hidden_header_only_xls(source)
            format_file(source, output)
            self.assertEqual(
                self._cell_number_format(output, "xl/worksheets/sheet1.xml", "B2"),
                rules.get_target_number_format(),
            )


class FullSampleTests(unittest.TestCase):
    def test_all_samples_format(self):
        if not _HAS_SAMPLES:  # pragma: no cover
            self.skipTest(_MISSING_SAMPLES)
        failures = []
        with tempfile.TemporaryDirectory() as directory:
            for name in sorted(os.listdir(_SAMPLES)):
                if not name.lower().endswith(".xlsx") or name.startswith("~$"):
                    continue
                source = os.path.join(_SAMPLES, name)
                target = os.path.join(directory, name.replace(".xlsx", "_已排版.xlsx"))
                try:
                    format_file(source, target)
                except (FormattingError, WorkbookIntegrityError, Exception) as error:  # noqa: BLE001
                    failures.append((name, str(error)))
        self.assertEqual(failures, [])


if __name__ == "__main__":
    unittest.main()
