"""Render the supported Word payroll tables to PDF without an Office installation.

Reads the generated DOCX, including its text, table grid, merged cells, type size,
page size and margins. This is a form renderer, not a general Word converter.
"""
import os
import re
from xml.sax.saxutils import escape

from docx import Document
from docx.oxml.ns import qn
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.platypus import SimpleDocTemplate, Spacer, LongTable, TableStyle

import docx_gen
from pdf_fonts import font_for_text
from pdf_text import TemplateParagraph
from template_style import TemplateStyles


def _paragraph_text(element):
    return "".join(node.text or "" if node.tag == qn("w:t") else
                   "\n" if node.tag == qn("w:br") else "\t"
                   for node in element.iter()
                   if node.tag in (qn("w:t"), qn("w:br"), qn("w:tab")))


def _paragraph(element, styles, default_align=0, text_range=None):
    """Render each run using the original document's inherited font and weight."""
    pieces = []
    offset = 0
    start, end = text_range or (0, None)
    if text_range is not None:
        raw = _paragraph_text(element)
        end = len(raw) if end is None else end
        while start < end and raw[start].isspace():
            start += 1
        while end > start and raw[end - 1].isspace():
            end -= 1
    for node in element.iter():
        if node.tag == qn("w:t"):
            text = node.text or ""
        elif node.tag == qn("w:br"):
            text = "\n"
        elif node.tag == qn("w:tab"):
            text = "\t"
        else:
            continue
        selected = text[max(0, start - offset):None if end is None else max(0, end - offset)]
        offset += len(text)
        for part in re.findall(r"[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef]+|[^\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef]+", selected):
            script = "eastAsia" if docx_gen.CJK_RE.match(part) else "ascii"
            properties = styles.resolve(node, script)
            face = font_for_text(properties, part, styles, script)
            pieces.append((part, properties, face))

    base = styles.resolve(element)
    size = max((properties["size"] for _, properties, _ in pieces), default=base["size"])
    face = pieces[0][2] if pieces else font_for_text(base, "", styles, "eastAsia")

    # Text before the table can contain the document title and signature line.
    align = element.find("w:pPr/w:jc", namespaces=element.nsmap)
    align = {"center": 1, "right": 2}.get(align.get(qn("w:val")), 0) if align is not None else default_align
    style = ParagraphStyle("form", fontName=face, fontSize=size, leading=size * 1.35,
                           alignment=align, wordWrap="CJK", spaceAfter=0, spaceBefore=0)

    markup = ""
    for chunk, properties, face in pieces:
        body = escape(chunk).replace("\n", "<br/>").replace("\t", "&#160;" * 4)
        body = re.sub(r" {2,}", lambda m: "&#160;" * len(m.group()), body)
        body = '<font name="%s" size="%s">%s</font>' % (face, properties["size"], body)
        markup += '<span backColor="#FFFF00">%s</span>' % body if properties["highlight"] else body
    return TemplateParagraph(markup or "&#160;", style)


def _single_line_width(paragraph):
    """Measure the actual embedded fonts, respecting explicit line breaks."""
    widest = current = 0
    for fragment in paragraph.frags:
        if getattr(fragment, "lineBreak", False):
            widest = max(widest, current)
            current = 0
        else:
            current += pdfmetrics.stringWidth(fragment.text, fragment.fontName, fragment.fontSize)
    return max(widest, current)


def _detail_widths(table, layout, widths, styles):
    """Keep short college names and student IDs on one line without shrinking the text.

    The Word grid includes narrow internal columns for merged project headers.
    Work with the detail header's logical cells and preserve the total table width.
    Long arbitrary labels can still wrap; they must not consume the whole table.
    """
    if layout["research"]:
        return widths
    rows = table.findall(qn("w:tr"))
    groups = []
    start = 0
    for index, cell in enumerate(rows[layout["header"]].findall(qn("w:tc"))):
        span = cell.find("w:tcPr/w:gridSpan", namespaces=cell.nsmap)
        count = int(span.get(qn("w:val"))) if span is not None else 1
        label = re.sub(r"\s+", "", docx_gen.cell_text(cell))
        content_width = 0
        for row in rows[layout["header"]:layout["total"]]:
            cells = row.findall(qn("w:tc"))
            if index < len(cells):
                for p in cells[index].findall(qn("w:p")):
                    content_width = max(content_width, _single_line_width(_paragraph(p, styles)))
        groups.append({"start": start, "count": count, "label": label,
                       "minimum": content_width + 8.5})
        start += count

    result = list(widths)
    def group_width(group):
        return sum(result[group["start"]:group["start"] + group["count"]])

    def resize(group, delta):
        size = group_width(group)
        for column in range(group["start"], group["start"] + group["count"]):
            result[column] += delta * result[column] / size

    donors = [g for label in ("序号", "标准", "工时", "实发金额", "姓名")
              for g in groups if label in g["label"]]
    for label in ("学院", "学号"):
        for target in (g for g in groups if label in g["label"]):
            needed = min(target["minimum"], sum(widths) * .25) - group_width(target)
            for donor in donors:
                if needed <= 0:
                    break
                available = max(0, group_width(donor) - donor["minimum"])
                transfer = min(needed, available)
                if transfer:
                    resize(donor, -transfer)
                    resize(target, transfer)
                    needed -= transfer
    return result


def generate_pdf(docx_path, out_path):
    doc = Document(docx_path)
    layout = docx_gen.inspect_template(doc)
    if doc.inline_shapes:
        raise ValueError("PDF 导出支持文字和表格底板；含图片的自定义底板请先移除图片或用 Word 另存 PDF")
    section = doc.sections[0]
    styles = TemplateStyles(doc)
    width, height = section.page_width.pt, section.page_height.pt
    left, right = section.left_margin.pt, section.right_margin.pt
    usable = width - left - right - 12  # Platypus frame includes 6pt padding per side.
    story = []
    for element in doc.element.body:
        if element.tag == qn("w:p"):
            raw_text = _paragraph_text(element)
            if "单位盖章" in raw_text and "负责人签字" in raw_text:
                split = raw_text.index("负责人签字")
                signature = LongTable([[_paragraph(element, styles, text_range=(0, split)),
                                        _paragraph(element, styles, text_range=(split, None))]],
                                      colWidths=[usable * .65, usable * .35])
                story.extend([signature, Spacer(1, 5)])
                continue
            if raw_text.count("（线下报销）") == 2:
                split = raw_text.rindex("（线下报销）")
                labels = LongTable([[_paragraph(element, styles, text_range=(0, split)),
                                     _paragraph(element, styles, text_range=(split, None))]],
                                   colWidths=[usable * .65, usable * .35])
                story.extend([labels, Spacer(1, 5)])
                continue
            if "".join(element.itertext()).strip():
                story.append(_paragraph(element, styles))
                story.append(Spacer(1, 5))
            else:
                story.append(Spacer(1, 5))
        elif element.tag == qn("w:tbl"):
            grid = element.find(qn("w:tblGrid"))
            widths = [int(c.get(qn("w:w"))) / 20 for c in grid] if grid is not None else []
            if not widths:
                raise ValueError("Word 模板缺少表格列宽")
            scale = min(1, usable / sum(widths))
            widths = [w * scale for w in widths]
            widths = _detail_widths(element, layout, widths, styles)
            rows, spans, backgrounds, minimums = [], [], [], []
            for ri, row in enumerate(element.findall(qn("w:tr"))):
                values, ci = [""] * len(widths), 0
                for cell in row.findall(qn("w:tc")):
                    span = cell.find("w:tcPr/w:gridSpan", namespaces=cell.nsmap)
                    count = int(span.get(qn("w:val"))) if span is not None else 1
                    values[ci] = [_paragraph(p, styles, default_align=1)
                                  for p in cell.findall(qn("w:p"))]
                    if count > 1:
                        spans.append(("SPAN", (ci, ri), (ci + count - 1, ri)))
                    shade = cell.find("w:tcPr/w:shd", namespaces=cell.nsmap)
                    if shade is not None and re.fullmatch(r"[0-9a-fA-F]{6}", shade.get(qn("w:fill"), "")):
                        backgrounds.append(("BACKGROUND", (ci, ri), (ci + count - 1, ri),
                                            colors.HexColor("#" + shade.get(qn("w:fill")))))
                    ci += count
                rows.append(values)
                row_height = row.find("w:trPr/w:trHeight", namespaces=row.nsmap)
                minimums.append(float(row_height.get(qn("w:val"))) / 20 if row_height is not None else 20)
            table = LongTable(rows, colWidths=widths, minRowHeights=minimums,
                              repeatRows=(layout["header"],), hAlign="CENTER")
            table.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), .5, colors.black),
                ("LINEABOVE", (0, layout["header"]), (-1, layout["header"]), .5, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ] + spans + backgrounds))
            story.append(table)
            story.append(Spacer(1, 10))
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    result = SimpleDocTemplate(out_path, pagesize=(width, height), leftMargin=left, rightMargin=right,
                               topMargin=section.top_margin.pt, bottomMargin=section.bottom_margin.pt,
                               title="武汉大学学生劳务费发放明细表", author="")
    result.build(story)
    return {"path": out_path}
