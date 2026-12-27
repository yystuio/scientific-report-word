#!/usr/bin/env python3
"""Audit a scientific-report DOCX against a JSON style configuration."""
import argparse
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

MM_PER_EMU = 1 / 36000


def mm(value):
    return None if value is None else value * MM_PER_EMU


def pt(value):
    return None if value is None else value.pt


def close(actual, expected, tolerance):
    return actual is not None and abs(actual - expected) <= tolerance


def paragraph_text(element):
    return "".join(element.xpath(".//w:t/text()")).strip()


def style_name(element):
    values = element.xpath("./w:pPr/w:pStyle/@w:val")
    return values[0] if values else "Normal"


def audit(docx_path, config, final=False):
    issues = []

    def add(severity, code, message):
        issues.append({"severity": severity, "code": code, "message": message})

    try:
        doc = Document(docx_path)
    except Exception as exc:
        add("error", "DOCX_OPEN", f"无法读取文档：{exc}")
        return issues, {}

    for index, section in enumerate(doc.sections, 1):
        expected = config["page"]
        checks = [
            ("page_width", mm(section.page_width), expected["width_mm"]),
            ("page_height", mm(section.page_height), expected["height_mm"]),
            ("margin_top", mm(section.top_margin), expected["margin_top_mm"]),
            ("margin_bottom", mm(section.bottom_margin), expected["margin_bottom_mm"]),
            ("margin_left", mm(section.left_margin), expected["margin_left_mm"]),
            ("margin_right", mm(section.right_margin), expected["margin_right_mm"]),
        ]
        for name, actual, target in checks:
            if not close(actual, target, 1.0):
                add("error", "PAGE_SETUP", f"节{index} {name}={actual:.2f} mm，应为 {target} mm（±1 mm）。")

    for name, spec in config["styles"].items():
        candidates = [candidate for candidate in doc.styles if candidate.name == name]
        if not candidates:
            add("error", "STYLE_MISSING", f"缺少样式：{name}。")
            continue
        style = candidates[-1]
        rpr = style.element.rPr
        rfonts = None if rpr is None else rpr.rFonts
        east_asia = None if rfonts is None else rfonts.get(qn("w:eastAsia"))
        latin = None if rfonts is None else rfonts.get(qn("w:ascii"))
        if east_asia != spec["east_asia"]:
            add("error", "STYLE_FONT", f"样式“{name}”中文字体为 {east_asia or '未明确设置'}，应为 {spec['east_asia']}。")
        if latin != spec["latin"]:
            add("error", "STYLE_FONT", f"样式“{name}”西文字体为 {latin or '未明确设置'}，应为 {spec['latin']}。")
        if not close(pt(style.font.size), spec["size_pt"], 0.1):
            actual = pt(style.font.size)
            add("error", "STYLE_SIZE", f"样式“{name}”字号为 {actual or '未设置'} pt，应为 {spec['size_pt']} pt。")
        if bool(style.font.bold) != bool(spec["bold"]):
            add("error", "STYLE_BOLD", f"样式“{name}”加粗设置不符合配置。")
        pf = style.paragraph_format
        actual_spacing = pf.line_spacing
        if not isinstance(actual_spacing, float) or not close(actual_spacing, spec["line_spacing"], 0.01):
            add("error", "STYLE_LINE", f"样式“{name}”行距为 {actual_spacing}，应为 {spec['line_spacing']} 倍。")
        if spec.get("first_line_chars"):
            expected_indent = spec["size_pt"] * spec["first_line_chars"]
            if not close(pt(pf.first_line_indent), expected_indent, 0.2):
                add("error", "STYLE_INDENT", f"样式“{name}”首行缩进不是 {spec['first_line_chars']} 字符。")
        if spec.get("hanging_chars"):
            expected_indent = -spec["size_pt"] * spec["hanging_chars"]
            if not close(pt(pf.first_line_indent), expected_indent, 0.2):
                add("error", "STYLE_INDENT", f"样式“{name}”悬挂缩进不是 {spec['hanging_chars']} 字符。")

    paragraphs = list(doc.paragraphs)
    texts = [p.text.strip() for p in paragraphs]
    full_text = "\n".join(texts)
    placeholders = [t for t in texts if re.search(r"【[^】]*】|TODO|待补充|待填写", t, re.I)]
    if placeholders:
        severity = "error" if final else "warning"
        add(severity, "PLACEHOLDER", f"发现 {len(placeholders)} 个占位或待补段落；最终交付前须替换或删除。")

    headings = [p for p in paragraphs if p.style and p.style.name in ("Heading 1", "Heading 2", "Heading 3")]
    if not headings:
        add("warning", "NO_HEADINGS", "未使用 Heading 1—3；长报告无法生成可靠目录和导航。")
    for p in headings:
        if re.match(r"^\d+(?:\.\d+)*\s*$", p.text.strip()):
            add("warning", "EMPTY_HEADING", "存在只有编号而无标题文字的段落。")

    figure_captions = [t for t in texts if re.match(r"^图\s*\d+(?:[-–.]\d+)*\s*", t)]
    table_captions = [t for t in texts if re.match(r"^表\s*\d+(?:[-–.]\d+)*\s*", t)]
    drawing_count = len(doc.element.body.xpath(".//w:drawing | .//w:pict"))
    table_count = len(doc.tables)
    if drawing_count != len(figure_captions):
        add("warning", "FIGURE_CAPTION_COUNT", f"检测到 {drawing_count} 个图形对象、{len(figure_captions)} 条图题；封面标志或组合图可能造成差异，请人工核对。")
    if table_count != len(table_captions):
        add("warning", "TABLE_CAPTION_COUNT", f"检测到 {table_count} 个表格、{len(table_captions)} 条表题；封面信息表可能造成差异，请人工核对。")

    for caption in figure_captions + table_captions:
        if caption not in texts:
            continue
        p = paragraphs[texts.index(caption)]
        if p.style.name != "Caption":
            add("warning", "CAPTION_STYLE", f"图表题未使用 Caption 样式：{caption[:50]}")

    body_children = list(doc.element.body)
    for i, child in enumerate(body_children):
        if child.tag == qn("w:p") and child.xpath(".//w:drawing | .//w:pict"):
            following = []
            for nxt in body_children[i + 1:]:
                if nxt.tag == qn("w:p"):
                    text = paragraph_text(nxt)
                    if text:
                        following.append(text)
                        break
            if not following or not re.match(r"^图\s*\d+", following[0]):
                add("warning", "FIGURE_CAPTION_POSITION", "有图形对象后未紧跟图题；若为封面标志可忽略，否则应补充或调整。")
        if child.tag == qn("w:tbl"):
            previous = ""
            for prev in reversed(body_children[:i]):
                if prev.tag == qn("w:p"):
                    previous = paragraph_text(prev)
                    if previous:
                        break
            if not re.match(r"^表\s*\d+", previous):
                add("warning", "TABLE_CAPTION_POSITION", "有表格前未紧邻表题；若为封面信息表可忽略，否则应补充或调整。")

    toc_present = bool(doc.element.body.xpath(".//w:instrText[contains(., 'TOC')]"))
    if len(paragraphs) > 30 and not toc_present:
        add("warning", "TOC_MISSING", "文档较长但未检测到目录域。")

    has_reference_heading = any(re.sub(r"\s", "", t) == "参考文献" for t in texts)
    has_citations = bool(re.search(r"\[\d+(?:[-–,，]\d+)*\]", full_text))
    if has_citations and not has_reference_heading:
        add("error", "REFERENCES_MISSING", "正文存在顺序编码引文，但未找到“参考文献”标题。")
    if has_reference_heading:
        ref_entries = [t for t in texts if re.match(r"^\[\d+\]", t)]
        if not ref_entries:
            add("warning", "REFERENCES_EMPTY", "存在参考文献标题，但未检测到编号条目。")

    stats = {
        "paragraphs": len(paragraphs),
        "headings": len(headings),
        "figures": drawing_count,
        "figure_captions": len(figure_captions),
        "tables": table_count,
        "table_captions": len(table_captions),
        "placeholders": len(placeholders),
        "toc_present": toc_present,
    }
    return issues, stats


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("--config", required=True, type=Path)
    parser.add_argument("--json", dest="json_path", type=Path)
    parser.add_argument("--final", action="store_true", help="Treat placeholders and sample content as errors")
    args = parser.parse_args()
    try:
        config = json.loads(args.config.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"CONFIG_ERROR={exc}", file=sys.stderr)
        return 2
    if not args.docx.is_file():
        print(f"INPUT_ERROR=文件不存在：{args.docx}", file=sys.stderr)
        return 2
    issues, stats = audit(args.docx, config, args.final)
    report = {"file": str(args.docx.resolve()), "final_mode": args.final, "statistics": stats, "issues": issues}
    errors = sum(i["severity"] == "error" for i in issues)
    warnings = sum(i["severity"] == "warning" for i in issues)
    report["summary"] = {"errors": errors, "warnings": warnings, "status": "FAILED" if errors else "PASSED"}
    for issue in issues:
        print(f"{issue['severity'].upper()} [{issue['code']}] {issue['message']}")
    print(f"AUDIT_{report['summary']['status']} errors={errors} warnings={warnings}")
    if args.json_path:
        args.json_path.parent.mkdir(parents=True, exist_ok=True)
        args.json_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"AUDIT_JSON={args.json_path.resolve()}")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
