"""Apply the section, caption and table layout around Pandoc's editable content."""

from copy import deepcopy

from ooxml import NS, child, element, ensure, find, items, paragraph, q, run, set_attrs, set_style, style_id, text, value
from profile import apply_styles, page_properties, table_rules, text_width
from source import COVER_FIELDS

DOCUMENT = "word/document.xml"
STYLES = "word/styles.xml"
SETTINGS = "word/settings.xml"
RELATIONSHIPS = "word/_rels/document.xml.rels"
CONTENT_TYPES = "[Content_Types].xml"
COVER_TABLE_STYLE = "ReportCoverDetails"


def field(par, instruction, result):
    container = child(par, "fldSimple", {"instr": instruction, "dirty": "true"})
    run(container, result)


def add_part(package, kind, root):
    rels = package.xml(RELATIONSHIPS)
    types = package.xml(CONTENT_TYPES)
    number = 1
    while f"word/{kind}{number}.xml" in package.parts:
        number += 1
    target = f"{kind}{number}.xml"
    path = f"word/{target}"
    rid = f"rIdCourseReport{kind.capitalize()}{number}"
    relation = child(rels, "rel:Relationship")
    relation.attrib.update({"Id": rid, "Type": f"{NS['r']}/{kind}", "Target": target})
    content_type = child(types, "ct:Override")
    content_type.attrib.update({"PartName": f"/{path}", "ContentType": f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"})
    for name, root_ in ((RELATIONSHIPS, rels), (CONTENT_TYPES, types), (path, root)):
        package.put(name, root_)
    return rid


def footer(package, blank=False):
    root = element("ftr", nsmap={"w": NS["w"]})
    par = paragraph("ReportFooter")
    root.append(par)
    if not blank:
        field(par, " PAGE ", "1")
    return add_part(package, "footer", root)


def section(profile, *, header=None, footer_id=None, fmt=None, restart=False):
    props = element("sectPr")
    for kind, rid in (("header", header), ("footer", footer_id)):
        if rid:
            child(props, f"{kind}Reference", {"type": "default", "r:id": rid})
    child(child(props, "footnotePr"), "numRestart", {"val": "continuous"})
    child(props, "type", {"val": "nextPage"})
    size, margins = page_properties(profile)
    child(props, "pgSz", size)
    child(props, "pgMar", margins)
    if fmt is not None:
        attrs = {"fmt": fmt}
        if restart:
            attrs["start"] = 1
        child(props, "pgNumType", attrs)
    return props


def section_break(properties):
    boundary = paragraph()
    props = child(boundary, "pPr")
    child(props, "spacing", {"before": 0, "after": 0, "line": 20, "lineRule": "exact"})
    props.append(properties)
    return boundary


def make_reference(package, profile):
    styles = package.xml(STYLES)
    apply_styles(styles, profile)
    package.put(STYLES, styles)
    document = package.xml(DOCUMENT)
    body = find(document, "w:body")
    # A Pandoc reference is a style package. Keep its document body intentionally empty.
    for old in list(body):
        body.remove(old)
    foot = footer(package) if profile["report"]["page_numbers"] else None
    body.append(section(profile, footer_id=foot, fmt="decimal" if foot else None))
    package.put(DOCUMENT, document)


def apply_table(table, profile):
    properties = ensure(table, "tblPr", first=True)
    ensure(properties, "tblStyle", first=True).set(q("val"), "Table")
    borders = element("tblBorders")
    for side, attrs in table_rules(profile).items():
        child(borders, side, attrs)
    existing_borders = find(properties, "w:tblBorders")
    if existing_borders is not None:
        properties.remove(existing_borders)
    look = find(properties, "w:tblLook")
    properties.insert(properties.index(look) if look is not None else len(properties), borders)
    if look is not None:
        set_attrs(look, {"noHBand": 1, "noVBand": 1, "val": "0620"})
    table_width = text_width(profile)
    columns = items(table, "w:tblGrid/w:gridCol")
    widths = [int(value(col, "w", 0)) for col in columns]
    if widths and sum(widths) > 0:
        scaled = [round(width * table_width / sum(widths)) for width in widths]
        scaled[-1] += table_width - sum(scaled)
        for col, width in zip(columns, scaled):
            col.set(q("w"), str(width))
        set_attrs(ensure(properties, "tblW"), {"type": "dxa", "w": table_width})
    rows = items(table, "w:tr")
    header_rows = [row for row in rows if find(row, "w:trPr/w:tblHeader") is not None]
    if not header_rows and rows:
        header_rows = [rows[0]]
        child(ensure(rows[0], "trPr", first=True), "tblHeader", {"val": 1})
    if header_rows and profile["report"]["table_style"] == "three-line":
        for cell in items(header_rows[-1], "w:tc"):
            rules = ensure(ensure(cell, "tcPr", first=True), "tcBorders")
            set_attrs(ensure(rules, "bottom"), {"val": "single", "sz": 6, "color": "000000"})
    for par in items(table, "w:tr/w:tc/w:p"):
        if style_id(par) in {"Normal", "BodyText", "FirstParagraph", "Compact"}:
            set_style(par, "ReportTableText")
    if len(rows) <= 6:
        for row in rows[:-1]:
            for par in items(row, "w:tc/w:p"):
                props = ensure(par, "pPr", first=True)
                keep = find(props, "w:keepNext")
                if keep is None:
                    props.insert(1 if find(props, "w:pStyle") is not None else 0, element("keepNext"))
                else:
                    keep.set(q("val"), "1")


def cover_details(fields, profile):
    table = element("tbl")
    props = child(table, "tblPr")
    child(props, "tblStyle", {"val": COVER_TABLE_STYLE})
    width = round(text_width(profile) * 0.64)
    child(props, "tblW", {"type": "dxa", "w": width})
    child(props, "jc", {"val": "center"})
    borders = child(props, "tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        child(borders, side, {"val": "nil"})
    child(props, "tblLayout", {"type": "fixed"})
    cols = (round(width * 0.4), width - round(width * 0.4))
    grid = child(table, "tblGrid")
    for col in cols:
        child(grid, "gridCol", {"w": col})
    for label, detail in fields:
        row = child(table, "tr")
        for column, content in zip(cols, (label, detail)):
            cell = child(row, "tc")
            child(child(cell, "tcPr"), "tcW", {"type": "dxa", "w": column})
            cell.append(paragraph("ReportCoverItem", content))
    return table


def cover(report, profile):
    pars = [paragraph("ReportCoverLabel", report.meta.get("report-type") or "课程报告"),
            paragraph("ReportCoverTitle", report.meta["title"])]
    if report.meta.get("subtitle"):
        child(find(pars[-1], "w:r"), "br")
        run(pars[-1], report.meta["subtitle"])
    fields = [(label, report.meta[key]) for key, label in COVER_FIELDS if report.meta.get(key)]
    if fields:
        pars.append(cover_details(fields, profile))
    if report.meta.get("date"):
        pars.append(paragraph("ReportCoverDate", report.meta["date"]))
    last = pars[-1] if pars[-1].tag == q("p") else items(pars[-1], ".//w:p")[-1]
    child(ensure(last, "pPr", first=True), "keepNext", {"val": 0})
    return pars


def finish(package, profile, report):
    document = package.xml(DOCUMENT)
    body = find(document, "w:body")
    options = profile["report"]
    marker = next((node for node in body if node.tag == q("p") and style_id(node) == "ReportBoundary" and text(node) == "body"), None)
    if marker is None:
        raise ValueError("Pandoc 未保留正文边界，请检查 Pandoc 版本")
    front = list(body)[:body.index(marker)]
    content = [node for node in list(body)[body.index(marker) + 1:] if node.tag != q("sectPr")]
    title, abstract, toc = [], [], []
    for node in front:
        if node.tag == q("sdt"):
            toc.append(node)
        elif node.tag == q("p") and style_id(node) in {"Title", "Subtitle", "Author", "Date"}:
            title.append(node)
        else:
            abstract.append(node)
    if title and report.meta.get("course") and not report.cover:
        title.insert(1, paragraph("Subtitle", report.meta["course"]))
    for node in list(body):
        body.remove(node)

    page_numbers = options["page_numbers"]
    foot = footer(package) if page_numbers else None
    has_front = bool(abstract or toc)
    if report.cover:
        body.extend(cover(report, profile))
        blank_foot = footer(package, blank=True) if page_numbers else None
        body.append(section_break(section(profile, footer_id=blank_foot)))
    else:
        body.extend(title)
    if has_front:
        body.extend(abstract)
        if toc and abstract:
            heading = find(toc[0], "w:sdtContent/w:p")
            props = ensure(heading, "pPr", first=True)
            props.insert(3 if len(props) >= 3 else len(props), element("pageBreakBefore"))
        body.extend(toc)
        fmt = options["front_number_format"] if page_numbers else None
        body.append(section_break(section(profile, footer_id=foot, fmt=fmt, restart=page_numbers)))
    header_id = None
    if report.meta.get("running-header"):
        header = element("hdr", nsmap={"w": NS["w"]})
        header.append(paragraph("ReportHeader", report.meta["running-header"]))
        header_id = add_part(package, "header", header)
    first_heading = True
    heading_index = 0
    for node in content:
        if node.tag == q("p") and style_id(node).startswith("Heading"):
            for tab in items(node, "w:r/w:tab"):
                previous = tab.getparent().getprevious()
                if previous is not None and value(find(previous, "w:rPr/w:rStyle")) == "SectionNumber":
                    tab.tag = q("t")
                    tab.set(q("xml:space"), "preserve")
                    tab.text = " "
            chapter_heading = style_id(node) == "Heading1"
            if heading_index in report.page_breaks or (chapter_heading and options["chapter_page_break"] and not first_heading):
                props = ensure(node, "pPr", first=True)
                props.insert(1, element("pageBreakBefore"))
            if chapter_heading:
                first_heading = False
            heading_index += 1
        body.append(node)
        if node.tag == q("tbl"):
            body.append(paragraph("ReportTableEnd"))
    body.append(section(profile, header=header_id, footer_id=foot, fmt="decimal" if page_numbers else None, restart=page_numbers))

    for table in items(body, ".//w:tbl"):
        if value(find(table, "w:tblPr/w:tblStyle")) != COVER_TABLE_STYLE:
            apply_table(table, profile)
    for par in items(body, ".//w:p"):
        if style_id(par) == "ReportEquation":
            math = find(par, "m:oMath")
            if math is not None:
                tab_before = element("r")
                child(tab_before, "tab")
                sep = deepcopy(tab_before)
                par.insert(par.index(math), tab_before)
                par.insert(par.index(math) + 1, sep)
        elif find(par, "m:oMathPara") is not None and style_id(par) in {"Normal", "BodyText", "FirstParagraph"}:
            set_style(par, "ReportDisplayMath")

    styles = package.xml(STYLES)
    apply_styles(styles, profile)
    # Turn the writer's temporary style into an implementation detail of the build.
    for style in items(styles, "w:style"):
        if value(style, "styleId") == "ReportBoundary":
            styles.remove(style)
    settings = package.xml(SETTINGS)
    # Pandoc supplies a temporary styles reference as input. Remove parts rendered unused by section assembly.
    refs = {value(ref, "r:id") for name in ("headerReference", "footerReference") for ref in items(body, f".//w:{name}")}
    rels = package.xml(RELATIONSHIPS)
    types = package.xml(CONTENT_TYPES)
    for relation in list(rels):
        if relation.get("Type", "").rsplit("/", 1)[-1] not in {"header", "footer"} or relation.get("Id") in refs:
            continue
        target = f"word/{relation.get('Target')}"
        package.parts.pop(target, None)
        for content_type in list(types):
            if content_type.get("PartName") == f"/{target}":
                types.remove(content_type)
        rels.remove(relation)
    for name, part in ((DOCUMENT, document), (STYLES, styles), (SETTINGS, settings), (RELATIONSHIPS, rels), (CONTENT_TYPES, types)):
        package.put(name, part)
