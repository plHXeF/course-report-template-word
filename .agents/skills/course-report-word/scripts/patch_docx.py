"""Apply explicit, local formatting changes to a copy of a report."""

import json
import math
from copy import copy
from pathlib import Path

from content import DRAWING_NS, audit_content
from layout import COVER_TABLE_STYLE, DOCUMENT, STYLES, apply_table
from ooxml import element, ensure, find, items, q, set_style, text, value
from profile import text_width

PARAGRAPH_KEYS = {"paragraph", "contains", "clear", "style", "keep_next", "keep_lines", "page_break_before", "image_width_mm"}
PARAGRAPH_OVERRIDES = {"spacing": "spacing", "indent": "ind", "alignment": "jc"}
RUN_OVERRIDES = {"font": ("rFonts",), "size": ("sz", "szCs"), "color": ("color",)}
PAGINATION = {"keep_next": "keepNext", "keep_lines": "keepLines", "page_break_before": "pageBreakBefore"}


def select(sequence, number, label):
    if type(number) is not int or not 1 <= number <= len(sequence):
        raise ValueError(f"{label}序号 {number} 超出 1 至 {len(sequence)}")
    return sequence[number - 1]


def match_text(edit, node):
    phrase = edit.get("contains")
    if phrase is not None and (not isinstance(phrase, str) or not phrase or node is None or phrase not in text(node)):
        raise ValueError(f"定位文字 {phrase!r} 与当前文件不一致，请重新运行检查")


def remove_properties(parent, tags):
    if parent is not None:
        for tag in tags:
            child = parent.find(q(tag))
            if child is not None:
                parent.remove(child)


def restore_overrides(paragraph, names):
    known = PARAGRAPH_OVERRIDES.keys() | RUN_OVERRIDES.keys()
    if not isinstance(names, list) or any(not isinstance(name, str) or name not in known for name in names):
        raise ValueError("clear 须列出 spacing、indent、alignment、font、size 或 color")
    ppr = find(paragraph, "w:pPr")
    if "indent" in names and find(ppr, "w:numPr") is not None:
        raise ValueError("删除列表段落缩进可能改变列表层次，请单独核对段落属性")
    remove_properties(ppr, (PARAGRAPH_OVERRIDES[name] for name in names if name in PARAGRAPH_OVERRIDES))
    for props in items(paragraph, ".//w:r/w:rPr"):
        remove_properties(props, (tag for name in names for tag in RUN_OVERRIDES.get(name, ())))


def set_pagination(paragraph, changes):
    order = tuple(map(q, ("pStyle", *PAGINATION.values())))
    for name, tag in PAGINATION.items():
        if name not in changes:
            continue
        if type(changes[name]) is not bool:
            raise ValueError(f"{name} 须使用布尔值")
        props = ensure(paragraph, "pPr", first=True)
        remove_properties(props, (tag,))
        predecessors = order[:order.index(q(tag))]
        index = next((index for index, part in enumerate(props) if part.tag not in predecessors), len(props))
        props.insert(index, element(tag, {"val": int(changes[name])}))


def resize_image(paragraph, millimetres, profile):
    if type(millimetres) not in {int, float} or not math.isfinite(millimetres) or millimetres <= 0:
        raise ValueError("image_width_mm 须为正数")
    width = round(millimetres * 36000)
    if not 0 < width <= text_width(profile) * 635:
        raise ValueError("目标图宽须在正文可用宽度内")
    frames = items(paragraph, ".//wp:inline") + items(paragraph, ".//wp:anchor")
    if len(frames) != 1:
        raise ValueError("调整图片宽度需要定位到恰好包含一张图片的段落")
    frame = frames[0]
    extent = find(frame, "wp:extent")
    extents = frame.xpath(".//a:graphicData//pic:pic/pic:spPr/a:xfrm/a:ext", namespaces={
        "a": DRAWING_NS, "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    })
    if extent is None or not extents or int(extent.get("cx", 0)) <= 0:
        raise ValueError("图片缺少可调整的 Word 尺寸属性")
    ratio = width / int(extent.get("cx"))
    for node in (extent, *extents):
        for attr in ("cx", "cy"):
            node.set(attr, str(round(int(node.get(attr)) * ratio)))


def patch_paragraph(paragraph, edit, styles, profile):
    if set(edit) - PARAGRAPH_KEYS or not set(edit) - {"paragraph", "contains"}:
        raise ValueError("段落修改项为空或含未识别字段")
    match_text(edit, paragraph)
    if "style" in edit:
        style = edit["style"]
        if not isinstance(style, str) or style.casefold() not in styles:
            raise ValueError(f"未找到 Word 段落样式 {style}")
        set_style(paragraph, styles[style.casefold()])
    if "clear" in edit:
        restore_overrides(paragraph, edit["clear"])
    set_pagination(paragraph, edit)
    if "image_width_mm" in edit:
        resize_image(paragraph, edit["image_width_mm"], profile)


def apply_edits(package, edits_path, profile):
    edits = json.loads(Path(edits_path).read_text(encoding="utf-8-sig"))
    if not isinstance(edits, list) or not edits or any(not isinstance(edit, dict) for edit in edits):
        raise ValueError("修改方案须为非空的 JSON 对象数组")
    document = package.xml(DOCUMENT)
    body = find(document, "w:body")
    paragraphs = items(body, ".//w:p")
    tables = [table for table in items(body, ".//w:tbl") if value(find(table, "w:tblPr/w:tblStyle")) != COVER_TABLE_STYLE]
    styles = {}
    for style in items(package.xml(STYLES), "w:style"):
        if value(style, "type") == "paragraph":
            identifier = value(style, "styleId")
            styles[identifier.casefold()] = identifier
            styles[value(find(style, "w:name"), default=identifier).casefold()] = identifier
    candidate = copy(package)
    candidate.parts = package.parts.copy()
    for number, edit in enumerate(edits, 1):
        try:
            if "paragraph" in edit:
                patch_paragraph(select(paragraphs, edit["paragraph"], "段落"), edit, styles, profile)
            elif "table" in edit and not set(edit) - {"table", "contains", "restore"} and edit.get("restore") is True:
                table = select(tables, edit["table"], "表格")
                caption = table.getprevious()
                while caption is not None and caption.tag in {q("bookmarkStart"), q("bookmarkEnd")}:
                    caption = caption.getprevious()
                match_text(edit, caption)
                apply_table(table, profile)
            else:
                raise ValueError("请指定 paragraph 及格式修改项，或 table 和 restore=true")
        except (ValueError, TypeError) as error:
            raise ValueError(f"修改方案第 {number} 项：{error}") from error
    candidate.put(DOCUMENT, document)
    problems = audit_content(package, candidate)
    if problems:
        raise ValueError("微调修改了受保护的内容，未生成副本。" + problems[0]["location"])
    return candidate
