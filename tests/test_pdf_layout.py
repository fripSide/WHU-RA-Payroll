"""Regressions for the bundled payroll forms, without an Office/PDF reader dependency."""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt
from reportlab.platypus import LongTable, Paragraph

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import docx_gen
import pdf_gen
from pdf_fonts import font_for_text
from template_style import TemplateStyles


COLLEGE = "国家网络安全学院"


def cell_paragraphs(value):
    if isinstance(value, Paragraph):
        return [value]
    if isinstance(value, (tuple, list)):
        return [item for item in value if isinstance(item, Paragraph)]
    return []


def row_text(row):
    return "|".join(
        "".join(p.getPlainText() for p in cell_paragraphs(value))
        for value in row
    )


class PdfLayoutTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(prefix="payroll-pdf-layout-", dir=ROOT)
        self.addCleanup(self.tmp.cleanup)
        self.work = Path(self.tmp.name)

    def capture_form(self, kind, count):
        template = ROOT / "templates" / (
            "武汉大学学生劳务费发放明细表（%s经费）.docx"
            % ("科研" if kind == "research" else "非科研")
        )
        students = [
            {
                "studentId": "202600%08d" % index,
                "name": "测试甲",
                "college": COLLEGE,
                "amount": "1234.56",
                "rate": "100",
                "hours": "12.3456",
                "manual": True,
                "checked": True,
                "reason": "参与科研项目",
            }
            for index in range(1, count + 1)
        ]
        source = self.work / (kind + ".docx")
        docx_gen.generate_docx(
            {
                "settings": {
                    "projectType": kind,
                    "period": "2026年10月",
                    "unitName": "测试发放单位",
                    "projectCode": "AUDIT-2026",
                    "projectName": "测试项目",
                    "note": "参与科研项目",
                },
                "projectName": "测试项目",
                "students": students,
            },
            str(source),
            template_path=str(template),
        )
        document = Document(source)
        layout = docx_gen.inspect_template(document)
        with mock.patch.object(pdf_gen.SimpleDocTemplate, "build", autospec=True) as build:
            pdf_gen.generate_pdf(str(source), str(self.work / (kind + ".pdf")))
        build.assert_called_once()
        pdf_document, story = build.call_args[0][:2]
        # SimpleDocTemplate's default Frame reserves 6 points on every side.
        available_width = pdf_document.width - 12
        available_height = pdf_document.height - 12
        tables = [item for item in story if isinstance(item, LongTable)]
        form = max(tables, key=lambda table: len(table._cellvalues))
        form.wrap(available_width, 1_000_000)
        return document, layout, pdf_document, story, form, available_width, available_height

    def test_college_fits_one_line_at_original_body_size(self):
        document, _, _, _, table, width, _ = self.capture_form("non_research", 10)
        matches = []
        for row_index, row in enumerate(table._cellvalues):
            for column_index, value in enumerate(row):
                for paragraph in cell_paragraphs(value):
                    if paragraph.getPlainText() == COLLEGE:
                        matches.append((row_index, column_index, paragraph))
        self.assertEqual(len(matches), 10)
        for row_index, column_index, paragraph in matches:
            with self.subTest(row=row_index):
                span = table._spanRanges.get((column_index, row_index))
                end_column = span[2] if span is not None else column_index
                cell_width = sum(table._colWidths[column_index:end_column + 1])
                style = table._cellStyles[row_index][column_index]
                content_width = cell_width - style.leftPadding - style.rightPadding
                paragraph.wrap(content_width, 1_000_000)
                self.assertEqual(paragraph.style.fontSize, 10.5)
                self.assertEqual(len(paragraph.blPara.lines), 1)
                self.assertAlmostEqual(paragraph.height, paragraph.style.leading)

        grid = document.tables[0]._tbl.find(qn("w:tblGrid"))
        original_total = sum(int(column.get(qn("w:w"))) / 20 for column in grid)
        self.assertAlmostEqual(sum(table._colWidths), min(original_total, width), places=5)

    def test_non_research_ten_people_and_surrounding_text_fit_one_page(self):
        _, _, _, story, _, width, height = self.capture_form("non_research", 10)
        needed = 0
        for flowable in story:
            actual_width, actual_height = flowable.wrap(width, 1_000_000)
            self.assertLessEqual(actual_width, width + 0.01)
            needed += actual_height + flowable.getSpaceBefore() + flowable.getSpaceAfter()
        self.assertLessEqual(
            needed,
            height + 0.01,
            "non_research needs %.2f pt but the page frame has %.2f pt" % (needed, height),
        )

    def test_default_template_titles_keep_their_distinct_fonts_size_and_weight(self):
        for kind, expected_font in (("research", "等线"), ("non_research", "宋体")):
            with self.subTest(kind=kind):
                template = ROOT / "templates" / (
                    "武汉大学学生劳务费发放明细表（%s经费）.docx"
                    % ("科研" if kind == "research" else "非科研")
                )
                document = Document(template)
                styles = TemplateStyles(document)
                title = next(p for p in document.paragraphs if "劳务费发放明细表" in p.text)
                for run in title.runs:
                    if run.text.strip():
                        properties = styles.resolve(run, "eastAsia")
                        self.assertEqual(properties["font"], expected_font)
                        self.assertEqual(properties["size"], 15.5)
                        self.assertTrue(properties["bold"])
                rendered = pdf_gen._paragraph(title._p, styles)
                fragments = [f for f in rendered.frags if getattr(f, "text", "").strip()]
                self.assertTrue(fragments)
                for fragment in fragments:
                    self.assertEqual(fragment.fontSize, 15.5)
                    expected = {"font": expected_font, "size": 15.5, "bold": True,
                                "italic": False, "highlight": False}
                    self.assertEqual(fragment.fontName,
                                     font_for_text(expected, fragment.text, styles, "eastAsia"))
                    regular = dict(expected, bold=False)
                    self.assertNotEqual(fragment.fontName,
                                        font_for_text(regular, fragment.text, styles, "eastAsia"))

    def test_explicit_arial_song_and_times_runs_override_inherited_bold(self):
        document = Document(ROOT / "templates" / "武汉大学学生劳务费发放明细表（非科研经费）.docx")
        base = document.styles.add_style("AuditBoldBase", WD_STYLE_TYPE.PARAGRAPH)
        base.font.bold = True
        paragraph = document.add_paragraph(style=base)
        specifications = (("Arial123", "Arial", "ascii", 11),
                          ("宋体测试", "宋体", "eastAsia", 12),
                          ("Times456", "Times New Roman", "ascii", 13))
        runs = []
        for text, face, script, size in specifications:
            run = paragraph.add_run(text)
            run.font.name = face
            if script == "eastAsia":
                run._r.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), face)
            run.font.size = Pt(size)
            run.bold = False
            runs.append(run)
        styles = TemplateStyles(document)
        expected_fragments = {}
        for run, (text, face, script, size) in zip(runs, specifications):
            properties = styles.resolve(run, script)
            self.assertEqual(properties["font"], face)
            self.assertEqual(properties["size"], size)
            self.assertFalse(properties["bold"])
            expected_fragments[text] = (size, font_for_text(properties, text, styles, script))

        rendered = pdf_gen._paragraph(paragraph._p, styles)
        seen = set()
        for fragment in rendered.frags:
            text = getattr(fragment, "text", "")
            if text:
                self.assertIn(text, expected_fragments)
                size, font = expected_fragments[text]
                self.assertEqual(fragment.fontSize, size)
                self.assertEqual(fragment.fontName, font)
                seen.add(text)
        self.assertEqual(seen, set(expected_fragments))
        self.assertNotEqual(expected_fragments["Arial123"][1], expected_fragments["Times456"][1])

    def test_theme_fonts_and_based_on_style_properties_are_inherited(self):
        document = Document(ROOT / "templates" / "武汉大学学生劳务费发放明细表（非科研经费）.docx")
        base = document.styles.add_style("AuditFamilyBase", WD_STYLE_TYPE.PARAGRAPH)
        base.font.name = "Times New Roman"
        base.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "宋体")
        base.font.size = Pt(11.5)
        base.font.bold = True
        derived = document.styles.add_style("AuditFamilyDerived", WD_STYLE_TYPE.PARAGRAPH)
        derived.base_style = base
        derived.font.italic = True
        paragraph = document.add_paragraph(style=derived)
        inherited = paragraph.add_run("继承ABC")
        themed = paragraph.add_run("主题ABC")
        fonts = themed._r.get_or_add_rPr().get_or_add_rFonts()
        fonts.set(qn("w:ascii"), "Arial")
        fonts.set(qn("w:asciiTheme"), "majorAscii")
        fonts.set(qn("w:eastAsia"), "黑体")
        fonts.set(qn("w:eastAsiaTheme"), "minorEastAsia")
        themed.bold = False
        styles = TemplateStyles(document)

        for script, face in (("ascii", "Times New Roman"), ("eastAsia", "宋体")):
            with self.subTest(script=script):
                properties = styles.resolve(inherited, script)
                self.assertEqual(properties["font"], face)
                self.assertEqual(properties["size"], 11.5)
                self.assertTrue(properties["bold"])
                self.assertTrue(properties["italic"])

        self.assertEqual(styles.theme_font("ascii", major=True), "Cambria")
        self.assertEqual(styles.theme_font("eastAsia"), "宋体")
        for script, face in (("ascii", "Cambria"), ("eastAsia", "宋体")):
            with self.subTest(theme_script=script):
                properties = styles.resolve(themed._r.find(qn("w:t")), script)
                self.assertEqual(properties["font"], face)
                self.assertEqual(properties["size"], 11.5)
                self.assertFalse(properties["bold"])
                self.assertTrue(properties["italic"])

    def test_continuation_repeats_only_column_labels(self):
        for kind in ("research", "non_research"):
            with self.subTest(kind=kind):
                _, layout, _, _, table, width, height = self.capture_form(kind, 40)
                self.assertEqual(table.repeatRows, (layout["header"],))
                expected_header = row_text(table._cellvalues[layout["header"]])
                parts = table.split(width, height)
                self.assertEqual(len(parts), 2)
                continuation = parts[1]
                self.assertEqual(row_text(continuation._cellvalues[0]), expected_header)
                # The next row must be a person, not the unit/project/title rows.
                self.assertIn("202600", row_text(continuation._cellvalues[1]))


if __name__ == "__main__":
    unittest.main()
