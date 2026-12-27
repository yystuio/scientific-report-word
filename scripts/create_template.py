#!/usr/bin/env python3
"""Generate the reusable scientific-report Word template."""
import argparse
import json
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from PIL import Image, ImageDraw

ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def set_fonts(style, east_asia, latin, size_pt, bold):
    style.font.name = latin
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for key, value in (("ascii", latin), ("hAnsi", latin), ("cs", latin), ("eastAsia", east_asia)):
        rfonts.set(qn("w:" + key), value)


def configure_styles(doc, config):
    for name, spec in config["styles"].items():
        if name in doc.styles:
            style = doc.styles[name]
        else:
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        set_fonts(style, spec["east_asia"], spec["latin"], spec["size_pt"], spec["bold"])
        pf = style.paragraph_format
        pf.alignment = ALIGNMENTS[spec["alignment"]]
        pf.line_spacing = spec["line_spacing"]
        pf.space_before = Pt(spec.get("space_before_pt", 0))
        pf.space_after = Pt(spec.get("space_after_pt", 0))
        pf.widow_control = True
        if name.startswith("Heading"):
            pf.keep_with_next = True
            pf.keep_together = True
        if spec.get("first_line_chars"):
            pf.first_line_indent = Pt(spec["size_pt"] * spec["first_line_chars"])
        if spec.get("hanging_chars"):
            amount = Pt(spec["size_pt"] * spec["hanging_chars"])
            pf.left_indent = amount
            pf.first_line_indent = -amount


def add_field(paragraph, instruction, cached_text=""):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    run._r.extend((begin, instr, separate))
    for line_index, line in enumerate(cached_text.split("\n")):
        if line_index:
            run._r.append(OxmlElement("w:br"))
        for tab_index, part in enumerate(line.split("\t")):
            if tab_index:
                run._r.append(OxmlElement("w:tab"))
            text = OxmlElement("w:t")
            text.set(qn("xml:space"), "preserve")
            text.text = part
            run._r.append(text)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(end)
    return run


def set_repeat_table_header(row):
    trpr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    trpr.append(header)


def set_three_line_borders(table):
    tblpr = table._tbl.tblPr
    old = tblpr.find(qn("w:tblBorders"))
    if old is not None:
        tblpr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement("w:" + edge)
        if edge in ("top", "bottom"):
            node.set(qn("w:val"), "single")
            node.set(qn("w:sz"), "12")
            node.set(qn("w:color"), "000000")
        else:
            node.set(qn("w:val"), "nil")
        borders.append(node)
    tblpr.append(borders)
    for cell in table.rows[0].cells:
        tcpr = cell._tc.get_or_add_tcPr()
        tcborders = OxmlElement("w:tcBorders")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:color"), "000000")
        tcborders.append(bottom)
        tcpr.append(tcborders)


def add_placeholder_figure(doc, width_mm):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "figure-placeholder.png"
        image = Image.new("RGB", (1500, 560), "white")
        draw = ImageDraw.Draw(image)
        draw.rectangle((4, 4, 1495, 555), outline="#7F8C8D", width=5)
        draw.line((20, 20, 1480, 540), fill="#D5D8DC", width=3)
        draw.line((20, 540, 1480, 20), fill="#D5D8DC", width=3)
        image.save(path, dpi=(300, 300))
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(str(path), width=Mm(width_mm))


def add_body_paragraph(doc, text, style="Normal"):
    return doc.add_paragraph(text, style=style)


def build(output, config_path):
    config = json.loads(config_path.read_text(encoding="utf-8"))
    doc = Document()
    configure_styles(doc, config)
    page = config["page"]
    section = doc.sections[0]
    section.page_width = Mm(page["width_mm"])
    section.page_height = Mm(page["height_mm"])
    section.top_margin = Mm(page["margin_top_mm"])
    section.bottom_margin = Mm(page["margin_bottom_mm"])
    section.left_margin = Mm(page["margin_left_mm"])
    section.right_margin = Mm(page["margin_right_mm"])
    section.header_distance = Mm(page["header_mm"])
    section.footer_distance = Mm(page["footer_mm"])
    section.different_first_page_header_footer = True
    header_p = section.header.paragraphs[0]
    header_p.style = doc.styles["Header"]
    header_p.text = "【科研报告简称】"
    footer_p = section.footer.paragraphs[0]
    footer_p.style = doc.styles["Footer"]
    add_field(footer_p, "PAGE")

    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    update.set(qn("w:val"), "true")

    doc.core_properties.title = "科研报告标准模板"
    doc.core_properties.subject = "科研报告通用排版模板"
    doc.core_properties.comments = "通用默认样式；单位或期刊模板优先。替换全部占位内容后使用。"

    doc.add_paragraph("【科研报告题目】", style="Report Title")
    doc.add_paragraph("【副标题（可选）】", style="Report Subtitle")
    for label in ("项目名称", "承担单位", "报告作者", "完成日期"):
        doc.add_paragraph(f"{label}：【请填写】", style="Report Metadata")
    doc.add_page_break()

    doc.add_paragraph("摘要", style="Front Heading")
    add_body_paragraph(doc, "【在此概述研究目的、方法、主要结果和结论。摘要应独立完整，不使用图表编号和未定义缩写。】")
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.first_line_indent = Pt(0)
    p.add_run("关键词：").bold = True
    p.add_run("【关键词1；关键词2；关键词3】")
    doc.add_page_break()

    doc.add_paragraph("目录", style="Front Heading")
    toc = doc.add_paragraph()
    toc.paragraph_format.first_line_indent = Pt(0)
    toc.paragraph_format.tab_stops.add_tab_stop(Mm(150), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    cached_toc = (
        "1 研究背景\t4\n"
        "    1.1 研究目的\t4\n"
        "        1.1.1 研究内容\t4\n"
        "2 研究方法\t4\n"
        "3 结果与分析\t4\n"
        "4 结论与建议\t5\n"
        "参考文献\t5\n"
        "附录A 补充材料\t5"
    )
    add_field(toc, 'TOC \\o "1-3" \\h \\z \\u', cached_toc)
    doc.add_page_break()

    doc.add_paragraph("1 研究背景", style="Heading 1")
    add_body_paragraph(doc, "【说明研究背景、现有问题、研究意义和报告范围，并引用真实来源。】")
    doc.add_paragraph("1.1 研究目的", style="Heading 2")
    add_body_paragraph(doc, "【明确研究目标、拟解决的关键科学或技术问题。】")
    doc.add_paragraph("1.1.1 研究内容", style="Heading 3")
    add_body_paragraph(doc, "【列出与目标对应的研究内容，避免将工作清单写成研究结论。】")

    doc.add_paragraph("2 研究方法", style="Heading 1")
    add_body_paragraph(doc, "【说明研究区、数据、材料、实验设计、模型或分析方法，使研究过程可复核。】")
    add_placeholder_figure(doc, config["figure"]["max_width_mm"])
    doc.add_paragraph("图1  技术路线图（替换为实际图件）", style="Caption")
    p = doc.add_paragraph(style="Equation")
    p.paragraph_format.tab_stops.add_tab_stop(Mm(150), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("【在此插入 Word 原生公式】")
    p.add_run("\t(1)")

    doc.add_paragraph("3 结果与分析", style="Heading 1")
    add_body_paragraph(doc, "【按研究问题组织结果，先陈述证据，再进行分析；图表数据须与正文一致。】")
    table_caption = doc.add_paragraph("表1  主要结果汇总（替换为实际数据）", style="Caption")
    table_caption.paragraph_format.keep_with_next = True
    table_caption.paragraph_format.page_break_before = True
    table = doc.add_table(rows=3, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = [Mm(50), Mm(50), Mm(50)]
    for column, width in zip(table.columns, widths):
        column.width = width
    tblw = table._tbl.tblPr.find(qn("w:tblW"))
    tblw.set(qn("w:w"), str(sum(width.twips for width in widths)))
    tblw.set(qn("w:type"), "dxa")
    values = [["指标", "方法", "结果"], ["【指标1】", "【方法】", "【结果】"], ["【指标2】", "【方法】", "【结果】"]]
    for row_index, (row, row_values) in enumerate(zip(table.rows, values)):
        trpr = row._tr.get_or_add_trPr()
        cant_split = OxmlElement("w:cantSplit")
        cant_split.set(qn("w:val"), "true")
        trpr.append(cant_split)
        for cell, value, width in zip(row.cells, row_values, widths):
            cell.width = width
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell.text = value
            for p in cell.paragraphs:
                p.style = doc.styles["Table Text"]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.keep_with_next = row_index < len(table.rows) - 1
    for cell in table.rows[0].cells:
        for p in cell.paragraphs:
            for run in p.runs:
                run.bold = True
    set_repeat_table_header(table.rows[0])
    set_three_line_borders(table)

    doc.add_paragraph("4 结论与建议", style="Heading 1")
    add_body_paragraph(doc, "【概括由结果直接支持的结论，说明适用范围、局限和可执行建议，不引入未论证的新结果。】")
    doc.add_paragraph("参考文献", style="Heading 1")
    doc.add_paragraph("[1] 【作者】. 【题名】[【文献类型】]. 【来源】, 【年份】. 【DOI或页码，按实际填写】.", style="Reference")
    doc.add_paragraph("附录A  补充材料（按需保留）", style="Heading 1")
    add_body_paragraph(doc, "【放置补充数据、调查表、计算过程或其他支撑材料。】")

    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    print(f"TEMPLATE_CREATED={output}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--config", required=True, type=Path)
    args = parser.parse_args()
    if not args.config.is_file():
        parser.error(f"配置文件不存在：{args.config}")
    build(args.output.resolve(), args.config.resolve())


if __name__ == "__main__":
    main()
