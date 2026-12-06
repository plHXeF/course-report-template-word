"""Validate the Word package, its applied styles, and optional source expectations."""

from collections import Counter
from pathlib import PurePosixPath
import posixpath
import re

from layout import COVER_TABLE_STYLE, DOCUMENT, RELATIONSHIPS, STYLES
from ooxml import find, items, q, style_id, text, value
from profile import BODY_STYLES, CAPTION_STYLES, page_properties, style_format, style_specs, table_rules, text_width
from source import COVER_FIELDS


def detail(par):
    snippet = text(par).strip()[:42]
    return f" {snippet}" if snippet else ""


def field_codes(part, name):
    return [code for node in items(part, ".//w:instrText") + items(part, ".//w:fldSimple")
            if (code := (node.text or value(node, "instr", "")).strip()).split()[:1] == [name]]


def controlled_attributes(actual, expected):
    if actual is None:
        return []
    return [key.rsplit("}", 1)[-1] for key, val in actual.attrib.items() if key in expected.attrib and expected.get(key) != val]


def enabled(element):
    return element is not None and value(element, default="1") not in {"0", "false", "off"}


def style_chain(styles, actual_styles, identifier, group):
    defaults = find(styles, f"w:docDefaults/w:{group}Default/w:{group}")
    ancestry = []
    seen = set()
    while identifier in actual_styles and identifier not in seen:
        seen.add(identifier)
        style = actual_styles[identifier]
        ancestry.append(find(style, f"w:{group}"))
        identifier = value(find(style, "w:basedOn"))
    return [node for node in (defaults, *reversed(ancestry)) if node is not None]


def effective(chain, tag):
    attrs = {}
    for properties in chain:
        item = properties.find(tag)
        if item is None:
            continue
        if tag in {q("keepNext"), q("keepLines"), q("widowControl"), q("b")}:
            attrs[q("val")] = "1" if enabled(item) else "0"
        else:
            attrs.update(item.attrib)
    return attrs


DEFAULT_VALUES = {
    q("keepNext"): {q("val"): "0"}, q("keepLines"): {q("val"): "0"}, q("widowControl"): {q("val"): "1"},
    q("b"): {q("val"): "0"}, q("color"): {q("val"): "000000"}, q("jc"): {q("val"): "left"},
    q("ind"): {q(key): "0" for key in ("left", "right", "firstLine", "firstLineChars")},
    q("spacing"): {q("before"): "0", q("after"): "0", q("line"): "240", q("lineRule"): "auto"},
    q("outlineLvl"): {q("val"): "9"},
}


def effective_matches(target, chain):
    observed = effective(chain, target.tag)
    defaults = DEFAULT_VALUES.get(target.tag, {})
    for key, val in target.attrib.items():
        actual = observed.get(key, defaults.get(key))
        if key == q("firstLine") and target.tag == q("ind") and observed.get(q("firstLineChars")) not in {None, "0"}:
            continue
        if target.tag == q("color") and key == q("val") and actual == "auto":
            actual = "000000"
        if target.tag == q("lang") and key == q("eastAsia") and actual == "zh-Hans":
            actual = "zh-CN"
        if target.tag == q("rFonts") and {actual, val} in ({"SimSun", "宋体"}, {"SimHei", "黑体"}):
            actual = val
        if actual != val:
            return False
    if target.tag == q("rFonts"):
        return not any(q(theme) in observed for theme in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"))
    if len(target):
        candidates = [item for group in reversed(chain) if (item := group.find(target.tag)) is not None]
        for spec in target:
            actual = next((child for item in candidates for child in item if child.tag == spec.tag and
                           (spec.tag != q("tab") or value(child, "pos") == value(spec, "pos"))), None)
            if actual is None or any(actual.get(key) != val for key, val in spec.attrib.items()):
                return False
    return True


def audit(package, profile, source=None, *, final=False):
    problems = []

    def issue(code, location, message, severity="ERROR"):
        problems.append({"code": code, "location": location, "message": message, "severity": severity})

    document = package.xml(DOCUMENT)
    body = find(document, "w:body")
    if body is None:
        raise ValueError("DOCX 缺少正文节点")
    styles = package.xml(STYLES)
    all_styles = {value(style, "styleId"): style for style in items(styles, "w:style")}
    specs = style_specs(profile)
    canonical_names = {name.casefold(): identifier for identifier, (name, _) in specs.items()}
    style_keys = {key: canonical_names.get(value(find(style, "w:name"), default="").casefold(), key) for key, style in all_styles.items()}
    word_keys = {canonical: key for key, canonical in style_keys.items()}

    def paragraph_style(par):
        key = style_id(par)
        return style_keys.get(key, key)

    paragraphs = items(body, ".//w:p")
    options = profile["report"]
    page_size, page_margins = page_properties(profile)
    width = text_width(profile)
    height = page_size["h"] - page_margins["top"] - page_margins["bottom"]
    region_styles = set()
    for name in package.parts:
        if re.fullmatch(r"word/(header|footer)\d+\.xml", name):
            region_styles.update(paragraph_style(par) for par in items(package.xml(name), ".//w:p"))
    obligations = (BODY_STYLES - {"ReportAbstract"}) | ({paragraph_style(par) for par in paragraphs} | region_styles) & specs.keys()
    for identifier in sorted(obligations):
        key = word_keys.get(identifier)
        if key is None:
            issue("DOC_STYLE_MISSING", f"styles.xml/{identifier}", "缺少所需的 Word 样式")
            continue
        expected = style_format(profile, identifier, specs[identifier][1])
        for group, properties in zip(("pPr", "rPr"), expected):
            chain = style_chain(styles, all_styles, key, group)
            for target in properties:
                if not effective_matches(target, chain):
                    key = target.tag.rsplit("}", 1)[-1]
                    issue("DOC_STYLE", f"styles.xml/{identifier}/{key}", "样式属性偏离课程配置，请检查参考样式或重新构建")

    headings = []
    heading_breaks = set()
    numbers = {"Equation": [], "Figure": [], "Table": []}
    style_counts = Counter()
    drawing_count = math_count = 0
    for index, par in enumerate(paragraphs, 1):
        identifier = paragraph_style(par)
        style_counts[identifier] += 1
        location = f"正文段落 {index}{detail(par)}"
        drawings = items(par, ".//wp:inline/wp:extent") + items(par, ".//wp:anchor/wp:extent")
        drawing_count += len(drawings)
        for extent in drawings:
            if int(extent.get("cx", 0)) > (width + 2) * 635:
                issue("DOC_IMAGE_WIDTH", location, "图片宽于正文可用宽度")
            if int(extent.get("cy", 0)) > (height + 2) * 635:
                issue("DOC_IMAGE_HEIGHT", location, "图片高于单页正文可用高度")
        math = items(par, ".//m:oMath")
        math_count += len(math)
        if identifier == "ReportEquation":
            number = re.fullmatch(r"\((\d+(?:-\d+)?)\)", text(par))
            if len(math) != 1 or len(items(par, "w:r/w:tab")) != 2 or number is None:
                issue("DOC_EQUATION", location, "编号公式须包含一个 Word 原生公式及右侧编号")
            else:
                numbers["Equation"].append(number[1])
        if identifier in CAPTION_STYLES:
            kind = "表" if identifier == "TableCaption" else "图"
            number = re.match(rf"{kind}(\d+(?:-\d+)?)\s+\S", text(par))
            if number is None:
                issue("DOC_CAPTION", location, "题注须含正确的类型、序号和标题")
            else:
                numbers["Table" if kind == "表" else "Figure"].append(number[1])
            if text(par).rstrip().endswith(("。", "；", ";", "，", ",")):
                issue("DOC_CAPTION_PUNCTUATION", location, "请核对题注末尾标点是否符合课程要求", "WARN")
        if re.fullmatch(r"Heading[1-4]", identifier):
            if enabled(find(par, "w:pPr/w:pageBreakBefore")):
                heading_breaks.add(len(headings))
            title = "".join(part.text or "" for part in par.iter(q("t"))
                            if value(find(part.getparent(), "w:rPr/w:rStyle")) != "SectionNumber").strip()
            number_run = next((run for run in items(par, "w:r") if value(find(run, "w:rPr/w:rStyle")) == "SectionNumber"), None)
            numbered = number_run is not None
            if numbered:
                visible = text(par)
                if not re.match(r"^\d+(?:\.\d+)* [^\s]", visible) or not re.fullmatch(r"\d+(?:\.\d+)*", text(number_run)):
                    issue("DOC_HEADING_SEPARATOR", location, "章节编号后应有一个半角空格")
            headings.append((int(identifier[-1]), title, numbered))
        if identifier not in word_keys:
            issue("DOC_STYLE_MISSING", location, f"使用了未定义的样式 {identifier}")
        elif identifier not in specs and text(par) and not any(ancestor.tag == q("sdt") for ancestor in par.iterancestors()):
            issue("DOC_STYLE_UNEXPECTED", location, f"段落使用了报告配置之外的样式 {identifier}")
        candidate = find(par, "w:pPr")
        if identifier in specs and identifier not in {"ReportCoverTitle", "ReportCoverItem"}:
            for tag, option in (("keepNext", "keep"), ("keepLines", "together")):
                prop = find(candidate, f"w:{tag}")
                if specs[identifier][1].get(option) and prop is not None and not enabled(prop):
                    issue("DOC_KEEP_OVERRIDE", location, f"{tag} 取消了此样式要求的分页保护")
        if identifier not in BODY_STYLES | CAPTION_STYLES | {"Bibliography", "ReportTableText", "ReportEquation", "ReportKeywords"} and not identifier.startswith("Heading"):
            continue
        if not text(par):
            continue
        ppr, rpr = style_format(profile, identifier, specs[identifier][1]) if identifier in specs else (None, None)
        if ppr is None:
            continue
        in_list = find(candidate, "w:numPr") is not None
        for tag in ("spacing", "ind", "jc"):
            # Table column alignment and list indentation are semantic writer overrides.
            if tag == "jc" and identifier == "ReportTableText" or tag == "ind" and in_list:
                continue
            actual, expected = find(candidate, f"w:{tag}"), find(ppr, f"w:{tag}")
            conflict = controlled_attributes(actual, expected)
            if tag == "ind" and "firstLine" in conflict:
                char_indent = value(actual, "firstLineChars")
                twip_difference = abs(int(value(actual, "firstLine")) - int(value(expected, "firstLine")))
                if char_indent == value(expected, "firstLineChars") or twip_difference <= 4:
                    conflict.remove("firstLine")
            if actual is not None:
                names = {"beforeLines", "afterLines", "beforeAutospacing", "afterAutospacing"} if tag == "spacing" else {"hanging", "hangingChars", "leftChars", "rightChars", "start", "end"} if tag == "ind" else set()
                conflict.extend(key for key in sorted(names) if value(actual, key) not in {None, "0", "off", "false"})
            if conflict:
                issue("DOC_PARAGRAPH_OVERRIDE", location, f"直接段落格式覆盖了样式 {tag} {', '.join(conflict)}")
        for props in items(par, ".//w:r/w:rPr"):
            for tag in ("rFonts", "sz", "szCs", "color"):
                observed = find(props, f"w:{tag}")
                conflict = controlled_attributes(observed, find(rpr, f"w:{tag}"))
                if observed is not None and tag == "rFonts":
                    conflict.extend(key for key in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme") if value(observed, key))
                if tag == "color" and value(observed) == "auto":
                    conflict = [key for key in conflict if key != "val"]
                if conflict:
                    issue("DOC_RUN_OVERRIDE", location, f"直接字符格式覆盖了样式 {tag} {', '.join(conflict)}")
                    break
            else:
                continue
            break

    tables, cover_tables = [], []
    for table in items(body, ".//w:tbl"):
        target = cover_tables if value(find(table, "w:tblPr/w:tblStyle")) == COVER_TABLE_STYLE else tables
        target.append(table)
    for table in cover_tables:
        style = find(table, "w:tblPr/w:jc")
        rows = [items(row, "w:tc") for row in items(table, "w:tr")]
        if value(style) != "center" or not rows or any(len(row) != 2 for row in rows):
            issue("DOC_COVER_DETAILS", "封面信息", "封面信息应使用居中的双列布局")
    if len(cover_tables) > 1 or cover_tables and not style_counts["ReportCoverTitle"]:
        issue("DOC_COVER_DETAILS", "封面信息", "封面信息表须属于一个封面")
    for index, table in enumerate(tables, 1):
        location = f"表格 {index}"
        caption = table.getprevious()
        while caption is not None and caption.tag in {q("bookmarkStart"), q("bookmarkEnd")}:
            caption = caption.getprevious()
        if caption is None or caption.tag != q("p") or paragraph_style(caption) != "TableCaption":
            issue("DOC_CAPTION_POSITION", location, "表题须位于表格正上方")
        tbl_style = value(find(table, "w:tblPr/w:tblStyle"))
        if tbl_style != "Table":
            issue("DOC_TABLE_STYLE", location, "表格须使用 Table 样式")
        for side, expected in table_rules(profile).items():
            borders = find(table, f"w:tblPr/w:tblBorders/w:{side}")
            if borders is None:
                borders = find(all_styles.get(tbl_style), f"w:tblPr/w:tblBorders/w:{side}")
            if any(value(borders, attr) != str(val) for attr, val in expected.items()):
                issue("DOC_TABLE_BORDER", location, f"表格边线 {side} 偏离课程配置")
        widths = items(table, "w:tblGrid/w:gridCol")
        if sum(int(value(col, "w", 0)) for col in widths) > width + 2:
            issue("DOC_TABLE_WIDTH", location, "表格网格宽于正文可用宽度")
        declared = find(table, "w:tblPr/w:tblW")
        kind = value(declared, "type")
        size = value(declared, "w", "0")
        declared_width = float(size.rstrip("%")) if size.endswith("%") else int(size)
        if (kind == "dxa" and declared_width > width + 2) or (kind == "pct" and declared_width > (100.05 if size.endswith("%") else 5002)):
            issue("DOC_TABLE_WIDTH", location, "表格首选宽度超出正文版心")
        headers = [row for row in items(table, "w:tr") if enabled(find(row, "w:trPr/w:tblHeader"))]
        if not headers:
            issue("DOC_TABLE_HEADER", location, "表格缺少可跨页重复的表头")
        elif options["table_style"] == "three-line":
            condition = next((part for part in items(all_styles.get(tbl_style), "w:tblStylePr") if value(part, "type") == "firstRow"), None)
            for cell in items(headers[-1], "w:tc"):
                border = find(cell, "w:tcPr/w:tcBorders/w:bottom")
                if border is None and headers[-1] == table.find(q("tr")) and value(find(table, "w:tblPr/w:tblLook"), "firstRow") == "1":
                    border = find(condition, "w:tcPr/w:tcBorders/w:bottom")
                if value(border) != "single" or value(border, "sz") != "6":
                    issue("DOC_TABLE_HEADER", location, "三线表表头下方须有分隔线")
                    break

    fig_pars = [par for par in paragraphs if paragraph_style(par) == "CaptionedFigure"]
    for index, par in enumerate(fig_pars, 1):
        next_ = par.getnext()
        while next_ is not None and next_.tag in {q("bookmarkStart"), q("bookmarkEnd")}:
            next_ = next_.getnext()
        if not items(par, ".//w:drawing") or next_ is None or next_.tag != q("p") or paragraph_style(next_) != "ImageCaption":
            issue("DOC_CAPTION_POSITION", f"题注图 {index}", "图须为嵌入图片，图题须紧跟在图下方")

    bookmarks = {value(bookmark, "name") for bookmark in items(body, ".//w:bookmarkStart")}
    for link in items(body, ".//w:hyperlink"):
        anchor = value(link, "anchor")
        if anchor and anchor not in bookmarks and value(link, "r:id") is None:
            issue("DOC_LINK", f"书签 {anchor}", "找不到内部链接目标")

    relations = {item.get("Id"): item for item in package.xml(RELATIONSHIPS)}
    for rel in relations.values():
        if rel.get("TargetMode") == "External":
            continue
        target = rel.get("Target", "")
        part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(str(PurePosixPath("word", target)))
        if part not in package.parts:
            issue("DOC_RELATIONSHIP", part, "文档包缺少关系引用的内部文件")

    cover = bool(style_counts["ReportCoverTitle"])
    toc = field_codes(body, "TOC")
    front = bool(style_counts["ReportFrontTitle"] or toc)
    expected_sections = [("封面", None, False)] if cover else []
    if front:
        expected_sections.append(("前置部分", options["front_number_format"], True))
    expected_sections.append(("正文", "decimal", True))
    sections = items(body, ".//w:sectPr")
    if len(sections) != len(expected_sections):
        issue("DOC_SECTION_COUNT", "文档分节", f"应有 {len(expected_sections)} 节，实际 {len(sections)} 节")
    for index, (section, (label, format_, numbered)) in enumerate(zip(sections, expected_sections), 1):
        location = f"第 {index} 节 {label}"
        if value(find(section, "w:type"), default="nextPage") != "nextPage":
            issue("DOC_SECTION_BREAK", location, "报告各节应在下一页开始")
        for tag, expected in (("pgSz", page_size), ("pgMar", page_margins)):
            node = find(section, f"w:{tag}")
            for attr, val in expected.items():
                observed = value(node, attr)
                matches = observed == str(val) or (isinstance(val, int) and observed is not None and abs(int(observed) - val) <= 1)
                if not matches:
                    issue("DOC_PAGE_GEOMETRY", location, f"{tag}.{attr} 应为 {val}，实际 {observed}")
        footer_ref = find(section, "w:footerReference")
        has_page = False
        if footer_ref is not None:
            relation = relations.get(value(footer_ref, "r:id"))
            if relation is not None:
                target = relation.get("Target")
                path = target.lstrip("/") if target.startswith("/") else f"word/{target}"
                if path in package.parts:
                    has_page = bool(field_codes(package.xml(path), "PAGE"))
        want_page = numbered and options["page_numbers"]
        if has_page != want_page:
            issue("DOC_PAGE_FIELD", location, "页脚的 Word PAGE 域与分页配置不一致")
        if want_page:
            page_number = find(section, "w:pgNumType")
            if value(page_number, "fmt", "decimal") != format_ or value(page_number, "start") != "1":
                issue("DOC_PAGE_NUMBER", location, f"页码应采用 {format_}，从 1 开始")
    if toc and (len(toc) != 1 or f'"1-{options["toc_depth"]}"' not in toc[0]):
        issue("DOC_TOC", "目录", "Word TOC 域的标题级数偏离课程配置")
    if toc and style_counts["ReportFrontTitle"] and r"\u" not in toc[0].split():
        issue("DOC_TOC_ABSTRACT", "目录", "TOC 域缺少摘要条目的 Word 样式映射")
    if toc and not any(style_counts[f"TOC{level}"] for level in range(1, 5)):
        issue("DOC_TOC_PENDING", "目录", "目录域尚无缓存条目，请在 Word 更新整个目录并复查页码", "ERROR" if final else "WARN")
    if final and any(items(body, f".//w:{tag}") for tag in ("ins", "del", "moveFrom", "moveTo")):
        issue("DOC_TRACKED_CHANGES", "正文", "交付前核实并处理尚未定稿的修订内容")

    if source:
        if cover != source.cover or bool(toc) != source.toc or style_counts["ReportFrontTitle"] != source.abstracts:
            issue("DOC_FRONT_MATTER", "文档前置部分", "封面、摘要或目录与源稿配置不一致")
        if "word/footnotes.xml" in package.parts:
            notes = package.xml("word/footnotes.xml")
            math_count += len(items(notes, ".//m:oMath"))
            drawing_count += len(items(notes, ".//w:drawing"))
        for name, actual in (("Table", len(tables)), ("Figure", style_counts["ImageCaption"]), ("Equation", style_counts["ReportEquation"]),
                             ("Image", drawing_count), ("Math", math_count)):
            if actual != source.counts[name]:
                issue("DOC_CONTENT_COUNT", name, f"源稿含 {source.counts[name]} 项，Word 含 {actual} 项")
        for kind, expected in source.numbers.items():
            if numbers[kind] != expected:
                issue("DOC_OBJECT_NUMBER", kind, f"编号应为 {', '.join(expected)}，实际 {', '.join(numbers[kind])}")
        normalize = lambda string: " ".join(string.split())
        for index, (level, title, numbered) in enumerate(source.headings):
            if index >= len(headings) or (level, normalize(title), numbered) != (headings[index][0], normalize(headings[index][1]), headings[index][2]):
                issue("DOC_HEADING", f"标题 {index + 1} {title}", "Word 标题层级、文字或编号与源稿不一致")
            if index in source.page_breaks and index not in heading_breaks:
                issue("DOC_HEADING_PAGE_BREAK", f"标题 {index + 1} {title}", "标题未保留源稿的另起页标记")
        if source.cover:
            expected_details = [(label, source.meta[key]) for key, label in COVER_FIELDS if source.meta.get(key)]
            actual_details = [tuple(text(cell).strip() for cell in items(row, "w:tc")) for table in cover_tables for row in items(table, "w:tr")]
            if actual_details != expected_details:
                issue("DOC_COVER_DETAILS", "封面信息", "封面信息与源稿 YAML 不一致")
        extra = headings[len(source.headings):]
        bibliography_title = source.meta.get("reference-section-title", "参考文献")
        if extra and (len(extra) != 1 or extra[0][1:] != (bibliography_title, False)):
            issue("DOC_HEADING", "正文标题", "Word 包含源稿或文献配置之外的标题")
    return problems
