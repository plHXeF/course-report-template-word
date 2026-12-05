"""Course profile schema and the corresponding Word style definitions."""

import json
import math
from pathlib import Path

from ooxml import child, element, ensure, find, items, q, set_attrs, value

ASSETS = Path(__file__).resolve().parent.parent / "assets"
DEFAULT_PROFILE = ASSETS / "profile.json"
BODY_STYLES = {"Normal", "BodyText", "FirstParagraph", "ReportAbstract"}
CAPTION_STYLES = {"TableCaption", "ImageCaption"}
NUMBER_FORMATS = {"decimal", "upperRoman", "lowerRoman"}


def load_profile(path=None):
    profile = json.loads(DEFAULT_PROFILE.read_text(encoding="utf-8"))
    if path:
        overrides = json.loads(Path(path).read_text(encoding="utf-8-sig"))
        if not isinstance(overrides, dict):
            raise ValueError("格式配置必须是 JSON 对象")
        for section, settings in overrides.items():
            if section not in profile or not isinstance(settings, dict):
                raise ValueError(f"无效的格式配置分组 {section}")
            for key, val in settings.items():
                if key not in profile[section]:
                    raise ValueError(f"未知配置项 {section}.{key}")
                default = profile[section][key]
                if type(default) in {int, float}:
                    valid = type(val) in {int, float} and math.isfinite(val) and 0 <= val <= 2000
                else:
                    valid = type(val) is type(default)
                if not valid:
                    raise ValueError(f"配置项 {section}.{key} 的值无效")
                profile[section][key] = val
    page, fonts, typography, report = (profile[key] for key in ("page", "fonts", "text", "report"))
    if page["width_mm"] <= page["left_mm"] + page["right_mm"] + 30 or page["height_mm"] <= page["top_mm"] + page["bottom_mm"] + 30:
        raise ValueError("纸张尺寸必须大于页边距，并至少留出 30 mm 的正文宽度和高度")
    if page["header_mm"] > page["top_mm"] or page["footer_mm"] > page["bottom_mm"]:
        raise ValueError("页眉和页脚距离须在对应的页边距内")
    if not all(font.strip() for font in fonts.values()):
        raise ValueError("字体名称不能为空")
    sizes = typography["heading_sizes_pt"]
    if len(sizes) != 4 or not all(type(size) in {int, float} and 6 <= size <= 48 for size in sizes):
        raise ValueError("text.heading_sizes_pt 须包含 4 个有效字号")
    if any(not 6 <= size <= 48 for key, size in typography.items() if key.endswith("_pt") and key != "heading_sizes_pt"):
        raise ValueError("字号须在 6 至 48 pt 范围内")
    if not 0.8 <= typography["line_multiple"] <= 4 or not 0 <= typography["first_line_chars"] <= 8:
        raise ValueError("行距或首行缩进超出支持范围")
    if type(report["toc_depth"]) is not int or not 1 <= report["toc_depth"] <= 4:
        raise ValueError("report.toc_depth 须为 1 至 4 的整数")
    if report["object_numbering"] not in {"chapter", "continuous"}:
        raise ValueError("report.object_numbering 须为 chapter 或 continuous")
    if report["front_number_format"] not in NUMBER_FORMATS:
        raise ValueError("report.front_number_format 须为 decimal、upperRoman 或 lowerRoman")
    if report["table_style"] not in {"three-line", "grid"}:
        raise ValueError("report.table_style 须为 three-line 或 grid")
    return profile


def twips(mm):
    return round(mm * 1440 / 25.4)


def page_properties(profile):
    page = profile["page"]
    size = {"w": twips(page["width_mm"]), "h": twips(page["height_mm"])}
    if page["width_mm"] > page["height_mm"]:
        size["orient"] = "landscape"
    margins = {key: twips(page[f"{key}_mm"]) for key in ("top", "right", "bottom", "left", "header", "footer")}
    margins["gutter"] = 0
    return size, margins


def text_width(profile):
    size, margins = page_properties(profile)
    return size["w"] - margins["left"] - margins["right"]


def paragraph_format(profile, *, size=None, align="left", indent=0, before=0, after=0, keep=False, together=False,
                     heading=False, bold=False, mono=False, outline=None, line=None):
    typography, fonts = profile["text"], profile["fonts"]
    ppr = element("pPr")
    child(ppr, "keepNext", {"val": int(keep)})
    child(ppr, "keepLines", {"val": int(together)})
    child(ppr, "widowControl", {"val": 1})
    child(ppr, "spacing", {"before": before, "after": after, "line": round(240 * (line or typography["line_multiple"])), "lineRule": "auto"})
    child(ppr, "ind", {"left": 0, "right": 0, "firstLine": round(indent * (size or typography["size_pt"]) * 20), "firstLineChars": round(indent * 100)})
    child(ppr, "jc", {"val": align})
    if outline is not None:
        child(ppr, "outlineLvl", {"val": outline})
    rpr = element("rPr")
    latin = fonts["code" if mono else "latin"]
    east_asia = fonts["heading_east_asia" if heading else "east_asia"]
    child(rpr, "rFonts", {"ascii": latin, "hAnsi": latin, "eastAsia": east_asia, "cs": latin})
    child(rpr, "b", {"val": int(bold)})
    child(rpr, "color", {"val": "000000"})
    child(rpr, "sz", {"val": round((size or typography["size_pt"]) * 2)})
    child(rpr, "szCs", {"val": round((size or typography["size_pt"]) * 2)})
    child(rpr, "lang", {"val": "en-US", "eastAsia": "zh-CN"})
    return ppr, rpr


def style_specs(profile):
    t = profile["text"]
    specs = {key: (name, {"align": "both", "indent": t["first_line_chars"]}) for key, name in {
        "Normal": "Normal", "BodyText": "Body Text", "FirstParagraph": "First Paragraph", "ReportAbstract": "Report Abstract",
    }.items()}
    common_heading = {"heading": True, "keep": True, "together": True}
    specs.update({
        "Title": ("Title", {**common_heading, "size": t["heading_sizes_pt"][0], "align": "center", "after": 360}),
        "Subtitle": ("Subtitle", {"align": "center", "keep": True}),
        "Author": ("Author", {"align": "center", "keep": True}),
        "Date": ("Date", {"align": "center", "after": 320}),
        "TOCHeading": ("TOC Heading", {**common_heading, "size": t["heading_sizes_pt"][0], "align": "center", "after": 360, "outline": 9}),
        "ReportFrontTitle": ("Report Front Title", {**common_heading, "size": t["heading_sizes_pt"][0], "align": "center", "after": 360, "outline": 0}),
        "ReportCoverLabel": ("Report Cover Label", {**common_heading, "size": 31, "align": "center", "before": 1700, "after": 540}),
        "ReportCoverTitle": ("Report Cover Title", {**common_heading, "size": 22, "align": "center", "after": 900}),
        "ReportCoverItem": ("Report Cover Item", {"size": 14, "after": 180, "keep": True}),
        "ReportCoverDate": ("Report Cover Date", {"size": 13, "align": "center", "before": 430}),
        "ReportKeywords": ("Report Keywords", {"size": t["size_pt"], "before": 180}),
        "ReportHeader": ("Report Header", {"size": t["caption_pt"], "align": "center", "line": 1.0}),
        "ReportFooter": ("Report Footer", {"size": t["caption_pt"], "align": "center", "line": 1.0}),
        "Caption": ("Caption", {"size": t["caption_pt"], "align": "center", "together": True}),
        "TableCaption": ("Table Caption", {"size": t["caption_pt"], "align": "center", "keep": True, "together": True, "before": 240, "after": 60}),
        "ImageCaption": ("Image Caption", {"size": t["caption_pt"], "align": "center", "together": True, "before": 60, "after": 240}),
        "Figure": ("Figure", {"align": "center", "before": 240}),
        "CaptionedFigure": ("Captioned Figure", {"align": "center", "before": 240, "keep": True}),
        "Compact": ("Compact", {}),
        "ReportTableText": ("Report Table Text", {"size": t["table_pt"], "line": 1.15}),
        "ReportTableEnd": ("Report Table End", {"size": 6, "line": 1.0, "after": 120}),
        "ReportNote": ("Report Note", {"size": t["caption_pt"], "align": "right", "after": 160}),
        "ReportEquation": ("Report Equation", {"before": 240, "after": 240, "together": True, "line": 1.0}),
        "ReportDisplayMath": ("Report Display Math", {"align": "center", "before": 240, "after": 240, "together": True, "line": 1.0}),
        "Bibliography": ("Bibliography", {"size": t["bibliography_pt"], "align": "left"}),
        "BlockText": ("Block Text", {"align": "both"}),
        "DefinitionTerm": ("Definition Term", {"keep": True, "bold": True}),
        "Definition": ("Definition", {"align": "both", "indent": t["first_line_chars"]}),
        "FootnoteText": ("Footnote Text", {"size": t["caption_pt"], "line": 1.0}),
        "FootnoteBlockText": ("Footnote Block Text", {"size": t["caption_pt"], "line": 1.0}),
        "SourceCode": ("Source Code", {"size": t["code_pt"], "mono": True, "before": 120, "after": 120, "line": 1.0}),
    })
    for level in range(1, 5):
        specs[f"Heading{level}"] = (f"heading {level}", {
            **common_heading, "size": t["heading_sizes_pt"][level - 1], "outline": level - 1,
            "align": "center" if level == 1 else "left", "after": 360 if level == 1 else 0,
        })
        specs[f"TOC{level}"] = (f"toc {level}", {"size": t["size_pt"], "align": "left"})
    return specs


def table_rules(profile):
    grid = profile["report"]["table_style"] == "grid"
    return {side: {"val": "single", "sz": 4 if grid else 12, "color": "000000"} if grid or side in {"top", "bottom"}
            else {"val": "nil"} for side in ("top", "left", "bottom", "right", "insideH", "insideV")}


def style_format(profile, identifier, spec):
    ppr, rpr = paragraph_format(profile, **spec)
    spacing = ppr.find(q("spacing"))
    indentation = ppr.find(q("ind"))
    position = text_width(profile)
    is_toc = identifier.startswith("TOC") and identifier[-1].isdigit()
    if identifier == "ReportEquation" or is_toc:
        tabs = element("tabs")
        if identifier == "ReportEquation":
            child(tabs, "tab", {"val": "center", "pos": position // 2})
        child(tabs, "tab", {"val": "right", "pos": position, **({"leader": "dot"} if is_toc else {})})
        ppr.insert(ppr.index(spacing), tabs)
    if is_toc:
        set_attrs(indentation, {"left": (int(identifier[-1]) - 1) * 300})
    if identifier == "ReportHeader":
        border = element("pBdr")
        child(border, "bottom", {"val": "single", "sz": 4, "space": 3, "color": "000000"})
        ppr.insert(ppr.index(spacing), border)
    return ppr, rpr


def apply_styles(styles, profile):
    index = {value(style, "styleId"): style for style in items(styles, "w:style")}
    if "ReportCoverDetails" not in index:
        cover_table = child(styles, "style", {"type": "table", "styleId": "ReportCoverDetails"})
        child(cover_table, "name", {"val": "Report Cover Details"})
    for identifier, (name, spec) in style_specs(profile).items():
        style = index.get(identifier)
        if style is None:
            style = child(styles, "style", {"type": "paragraph", "styleId": identifier})
            child(style, "name", {"val": name})
            child(style, "basedOn", {"val": "Normal"})
        for tag in ("pPr", "rPr"):
            old = style.find(q(tag))
            if old is not None:
                style.remove(old)
        ppr, rpr = style_format(profile, identifier, spec)
        style.extend((ppr, rpr))
    defaults = find(styles, "w:docDefaults/w:rPrDefault/w:rPr")
    if defaults is not None:
        defaults.clear()
        defaults.extend(paragraph_format(profile)[1])
    for identifier in ("SectionNumber", "VerbatimChar", "Hyperlink"):
        style = index.get(identifier)
        if style is None:
            continue
        rpr = ensure(style, "rPr")
        rpr.clear()
        if identifier == "VerbatimChar":
            rpr.append(paragraph_format(profile, mono=True)[1][0])
    table = index["Table"]
    for tag in ("tblPr", "tblStylePr", "rPr", "pPr"):
        for old in table.findall(q(tag)):
            table.remove(old)
    properties = child(table, "tblPr")
    borders = child(properties, "tblBorders")
    for side, attributes in table_rules(profile).items():
        child(borders, side, attributes)
    margins = child(properties, "tblCellMar")
    for side, width in (("top", 60), ("left", 100), ("bottom", 60), ("right", 100)):
        child(margins, side, {"w": width, "type": "dxa"})
    if profile["report"]["table_style"] == "three-line":
        first = child(table, "tblStylePr", {"type": "firstRow"})
        border = child(child(first, "tcPr"), "tcBorders")
        child(border, "bottom", {"val": "single", "sz": 6, "color": "000000"})
