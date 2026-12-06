"""Interpret page measurements produced by desktop Word, without editing the DOCX."""

from hashlib import sha256
import json
from pathlib import Path

from check import field_codes
from layout import DOCUMENT
from ooxml import find, items, style_id, text, value


def printed_number(number, format_):
    if format_ not in {"upperRoman", "lowerRoman"}:
        return str(number)
    parts = []
    for magnitude, symbol in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
                              (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        count, number = divmod(number, magnitude)
        parts.append(symbol * count)
    value_ = "".join(parts)
    return value_.lower() if format_ == "lowerRoman" else value_


def audit_word_layout(layout_path, document_path, package, *, final=False):
    evidence = json.loads(Path(layout_path).read_text(encoding="utf-8-sig"))
    if evidence["version"] not in {1, 2} or final and evidence["version"] != 2:
        raise ValueError("Word 分页报告版本无效，请用当前预览脚本重新生成")
    if evidence["docx_sha256"].lower() != sha256(Path(document_path).read_bytes()).hexdigest():
        raise ValueError("Word 分页报告属于另一版本，请对当前 DOCX 重新渲染")
    problems = []

    def issue(code, location, message, severity="ERROR"):
        problems.append({"code": code, "location": location, "message": message, "severity": severity})

    body = find(package.xml(DOCUMENT), "w:body")
    xml_sections = items(body, ".//w:sectPr")
    formats = [value(find(section, "w:pgNumType"), "fmt", "decimal") for section in xml_sections]
    sections = evidence["sections"]
    if len(xml_sections) != len(sections):
        issue("WORD_SECTION_COUNT", "分节", "Word 分页报告和 DOCX 的分节数量不同")
    for index, (measured, props) in enumerate(zip(sections, xml_sections), 1):
        where = f"第 {index} 节，物理页 {measured['physical']}"
        page_start = value(find(props, "w:pgNumType"), "start")
        if page_start is not None and int(page_start) != measured["logical"]:
            issue("WORD_PAGE_RESTART", where, f"Word 从 {measured['logical']} 开始，应从 {page_start} 开始")
        if index > 1 and sections[index - 2]["last_physical"] >= measured["physical"]:
            issue("WORD_SECTION_PAGE", where, "相邻两节落在同一物理页")

    paragraphs = items(body, ".//w:p")
    if any(style_id(par) == "ReportCoverTitle" for par in paragraphs) and sections:
        if sections[0]["last_physical"] != 1:
            issue("WORD_COVER_LENGTH", "封面", f"封面占了 {sections[0]['last_physical']} 页")
        if sections[0]["page_field"]:
            issue("WORD_COVER_PAGE_FIELD", "封面", "Word 在封面节检测到了页码域")
    entries = evidence["toc_entries"]
    if evidence["toc_count"] != len(field_codes(body, "TOC")):
        issue("WORD_TOC_COUNT", "目录", "Word 分页报告与 DOCX 的目录个数不一致")
    if evidence["toc_count"] and not entries:
        issue("WORD_TOC_EMPTY", "目录", "Word 未生成有效目录条目")
    if evidence["toc_count"]:
        entry_titles = {entry["title"] for entry in entries}
        for par in paragraphs:
            if style_id(par) == "ReportFrontTitle" and text(par).strip() not in entry_titles:
                issue("WORD_TOC_ABSTRACT", text(par).strip(), "Word 目录里缺少摘要条目")
    for entry in entries:
        if entry["logical"] is None or not 1 <= entry["physical"] <= evidence["pages"]:
            issue("WORD_TOC_BOOKMARK", entry["title"], "目录项缺少有效的 Word 书签")
            continue
        section_index = entry["section"] - 1
        if not 0 <= section_index < len(xml_sections):
            issue("WORD_TOC_BOOKMARK", entry["title"], "目录书签不属于有效分节")
            continue
        expected = printed_number(entry["logical"], formats[section_index])
        if expected != entry["displayed"]:
            issue("WORD_TOC_PAGE", entry["title"], f"目录显示 {entry['displayed']}，Word 实际编号为 {expected}（物理页 {entry['physical']}）")
    table_measurements = 0
    for item in evidence["objects"]:
        if item["caption_page"] != item["object_page"]:
            issue("WORD_CAPTION_SPLIT", item["caption"], f"题注在物理页 {item['caption_page']}，对象在物理页 {item['object_page']}")
        if "table_width_pt" in item:
            table_measurements += 1
            if item["table_width_pt"] > item["body_width_pt"] + 2:
                issue("WORD_TABLE_OVERFLOW", item["caption"], f"物理页 {item['object_page']} 表格宽 {item['table_width_pt']:.1f} pt，正文可用 {item['body_width_pt']:.1f} pt")
    caption_count = sum(style_id(par) in {"TableCaption", "ImageCaption"} for par in paragraphs)
    if len(evidence["objects"]) != caption_count:
        issue("WORD_CAPTION_COUNT", "图表题注", f"Word 定位到 {len(evidence['objects'])} 个图表，DOCX 含 {caption_count} 个图表题注")
    if evidence["version"] == 2 and table_measurements != sum(style_id(par) == "TableCaption" for par in paragraphs):
        issue("WORD_TABLE_MEASURE", "表格", "Word 未返回所有带题注表格的宽度")
    equations = evidence.get("equations", [])
    equation_count = sum(style_id(par) == "ReportEquation" for par in paragraphs)
    if evidence["version"] == 2 and len(equations) != equation_count:
        issue("WORD_EQUATION_COUNT", "编号公式", f"Word 测得 {len(equations)} 项，DOCX 含 {equation_count} 项")
    for equation in equations:
        where = f"公式 {equation['label']}，物理页 {equation['page']}"
        positions = (equation["math_y_pt"], equation["label_y_pt"], equation["math_left_pt"], equation["math_right_pt"], equation["label_right_pt"])
        if equation["page"] != equation["label_page"]:
            issue("WORD_EQUATION_WRAP", where, f"编号落在物理页 {equation['label_page']}")
        if any(position < 0 for position in positions):
            issue("WORD_EQUATION_MEASURE", where, "Word 未返回公式坐标，请在 PDF 中人工复核", "WARN")
            continue
        if equation["page"] == equation["label_page"] and abs(equation["math_y_pt"] - equation["label_y_pt"]) > 8:
            issue("WORD_EQUATION_WRAP", where, "公式编号换到了另一行")
        if equation["math_left_pt"] < equation["body_left_pt"] - 2 or max(equation["math_right_pt"], equation["label_right_pt"]) > equation["body_right_pt"] + 2:
            issue("WORD_EQUATION_OVERFLOW", where, "公式或编号超出正文版心")
    summary = {key: evidence[key] for key in ("pages", "toc_entries", "objects")}
    summary["equations"] = equations
    summary["sections"] = []
    for index, measured in enumerate(sections):
        format_ = formats[index] if index < len(formats) else "decimal"
        shown = printed_number(measured["logical"], format_) if measured["page_field"] else "隐藏"
        summary["sections"].append(dict(measured, displayed=shown))
    return problems, summary
