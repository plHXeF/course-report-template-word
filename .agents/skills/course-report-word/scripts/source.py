"""Read and validate Pandoc's AST before asking the DOCX writer to render it."""

from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
import re
from urllib.parse import unquote, urlsplit


MARKDOWN = "markdown+implicit_figures+fenced_divs+citations+tex_math_dollars"
ATTRIBUTES = {"Header": 1, **dict.fromkeys(("Div", "Span", "CodeBlock", "Code", "Table", "Figure", "Link", "Image"), 0)}
COVER_FIELDS = (("course", "课程名称"), ("author", "学生姓名"), ("student-id", "学号"), ("department", "院系"),
                ("major", "专业／班级"), ("instructor", "任课教师"))
LABELS = {"Figure": "图", "Table": "表", "Equation": "式"}


def node(tag, content):
    return {"t": tag, "c": content}


def walk(value):
    if isinstance(value, dict) and "t" in value:
        yield value
        yield from walk(value.get("c"))
    elif isinstance(value, list):
        for item in value:
            yield from walk(item)


def inlines(value):
    words = []
    for piece in re.findall(r"\s+|\S+", value):
        words.append({"t": "Space"} if piece.isspace() else node("Str", piece))
    return words


def plain(value, *, include_math=True):
    if isinstance(value, dict):
        tag, content = value.get("t"), value.get("c")
        if tag in {"Str", "MetaString"}:
            return content
        if tag in {"Space", "SoftBreak", "LineBreak"}:
            return " "
        if tag == "Math" and not include_math:
            return ""
        if tag in {"Code", "Math"}:
            return content[1]
        if tag == "Quoted":
            left, right = ("‘", "’") if content[0]["t"] == "SingleQuote" else ("“", "”")
            return left + plain(content[1], include_math=include_math) + right
        if tag in {"Link", "Image", "Span", "Cite"}:
            return plain(content[1], include_math=include_math)
        return plain(content, include_math=include_math)
    if isinstance(value, list):
        separator = ", " if all(isinstance(part, dict) and part.get("t", "").startswith("Meta") for part in value) else ""
        return separator.join(plain(part, include_math=include_math) for part in value)
    return ""


def styled(style, blocks, identifier=""):
    return node("Div", [[identifier, [], [["custom-style", style]]], blocks])


def marker(name):
    return styled("Report Boundary", [node("Para", inlines(name))])


@dataclass
class Source:
    ast: dict
    meta: dict
    cover: bool
    toc: bool
    path: Path
    abstracts: int = 0
    counts: Counter = field(default_factory=Counter)
    numbers: dict = field(default_factory=lambda: {kind: [] for kind in LABELS})
    headings: list = field(default_factory=list)
    page_breaks: set = field(default_factory=set)
    problems: list = field(default_factory=list)

    def issue(self, code, location, message):
        self.problems.append({"code": code, "location": location, "message": message})


def resolve_asset(base, name):
    return base / unquote(name)


def prepare(ast, path, profile):
    metadata = ast["meta"]
    meta = {key: plain(val).strip() for key, val in metadata.items()}
    options = profile["report"]
    flags = {name: metadata.get(name, node("MetaBool", options[name])) for name in ("cover", "toc")}
    report = Source(ast, meta, flags["cover"]["c"] is True, flags["toc"]["c"] is True, path)
    for name, flag in flags.items():
        if flag["t"] != "MetaBool":
            report.issue("SRC_META", f"YAML.{name}", "请填写 true 或 false")
    if not meta.get("title"):
        report.issue("SRC_TITLE", "YAML.title", "请填写报告标题")
    for name in ("bibliography", "csl"):
        if name not in metadata:
            continue
        entry = metadata[name]
        parts = entry["c"] if entry["t"] == "MetaList" and name == "bibliography" else [entry]
        for part in parts:
            asset = plain(part).strip()
            if not asset or not resolve_asset(path.parent, asset).is_file():
                report.issue("SRC_ASSET", f"YAML.{name}", f"找不到本地文件 {asset}")
    if meta.get("lang", "zh-CN") in {"zh", "zh-CN", "zh-SG"}:
        metadata["lang"] = node("MetaString", "zh-Hans")
    elif meta.get("lang") in {"zh-TW", "zh-HK", "zh-MO"}:
        metadata["lang"] = node("MetaString", "zh-Hant")
    metadata.setdefault("reference-section-title", node("MetaString", "参考文献"))
    metadata.setdefault("toc-title", node("MetaString", "目 录"))
    metadata.setdefault("csl", node("MetaString", ""))
    bibliography = metadata.get("bibliography", {}).get("c") or metadata.get("references", {}).get("c")
    if not ast["blocks"]:
        report.issue("SRC_EMPTY", str(path.name), "文档缺少正文")

    used_ids = set()
    refs = {}
    links = []
    sequence = Counter()
    previous_level = 0
    chapter = 0
    abstract_blocks = []
    body_blocks = []

    def number(tag, identifier):
        report.counts[tag] += 1
        sequence[tag] += 1
        prefix = f"{chapter}-" if chapter and options["object_numbering"] == "chapter" else ""
        index = f"{prefix}{sequence[tag]}"
        report.numbers[tag].append(index)
        refs[identifier] = f"{LABELS[tag]}{index}"
        return index

    def register(identifier, location):
        if identifier in used_ids:
            report.issue("SRC_DUPLICATE_ID", location, f"重复的标识符 #{identifier}")
        used_ids.add(identifier)

    for index, block in enumerate(ast["blocks"], 1):
        tag, content = block["t"], block.get("c")
        location = f"源块 {index} {plain(block).strip()[:32]}".strip()
        classes = content[0][1] if tag == "Div" else []
        if tag == "Header":
            level, attrs, heading = content
            if level > 4 or level > previous_level + 1:
                report.issue("SRC_HEADING", location, "标题须从一级开始，逐级使用，最多四级")
            previous_level = level
            numbered = "unnumbered" not in attrs[1]
            if "new-page" in attrs[1]:
                report.page_breaks.add(len(report.headings))
            report.headings.append((level, plain(heading, include_math=False), numbered and options["number_headings"]))
            if level == 1 and numbered:
                chapter += 1
                if options["object_numbering"] == "chapter":
                    sequence.clear()

        parts = list(walk(block))
        image_ids = set()
        for part in parts:
            kind, data = part["t"], part.get("c")
            if kind in {"RawBlock", "RawInline"}:
                report.issue("SRC_RAW", location, f"Word 流程不接收原始 {data[0]} 块，请改用 Markdown 结构或数学语法")
            if kind == "Header" and part is not block:
                report.issue("SRC_HEADING", location, "标题应放在最外层")
            if kind == "Math":
                report.counts["Math"] += 1
            if kind == "Cite" and not bibliography:
                report.issue("SRC_BIBLIOGRAPHY", location, "引用需要 bibliography 文件或 references 元数据")
            if kind == "Image":
                target = data[2][0]
                report.counts["Image"] += 1
                if (urlsplit(target).scheme and not Path(target).is_absolute()) or not resolve_asset(path.parent, target).is_file():
                    report.issue("SRC_IMAGE", location, f"找不到本地图片 {target}")
                elif Path(target).suffix.lower() not in {".png", ".jpg", ".jpeg"}:
                    report.issue("SRC_IMAGE_TYPE", location, f"请将图片转为 PNG 或 JPEG {target}")
                if not plain(data[1]).strip():
                    report.issue("SRC_IMAGE_ALT", location, "请为图片填写替代文字或图题")
            if kind == "Link" and data[2][0].startswith("#"):
                links.append((location, data))
            if kind in ATTRIBUTES:
                identifier, _, attributes = data[ATTRIBUTES[kind]]
                if kind == "Figure" and identifier:
                    image_ids.add(identifier)
                if identifier and not (kind == "Image" and identifier in image_ids):
                    register(identifier, location)
                if any(key == "custom-style" and val != "Report Note" for key, val in attributes):
                    report.issue("SRC_STYLE", location, "自定义段落请通过课程格式配置或受支持的语义块处理")

        if "abstract" in classes:
            if body_blocks or not content[1] or any(part["t"] in {"Header", "Table", "Figure"} for part in parts):
                report.issue("SRC_ABSTRACT", location, "摘要须在正文前，使用有内容的文本块")
            report.abstracts += 1
            title = dict(content[0][2]).get("title", "摘 要")
            abstract_paragraphs = [styled("Report Keywords", [part]) if part["t"] in {"Para", "Plain"} and
                                   re.match(r"^关键词[：:\s]", plain(part)) else part for part in content[1]]
            abstract_blocks.extend([styled("Report Front Title", [node("Para", inlines(title))], content[0][0]),
                                    styled("Report Abstract", abstract_paragraphs)])
            continue

        if "equation" in classes:
            if len(content[1]) != 1 or content[1][0]["t"] not in {"Para", "Plain"}:
                math = []
            else:
                math = content[1][0]["c"]
            if not (len(math) == 1 and math[0]["t"] == "Math" and math[0]["c"][0]["t"] == "DisplayMath"):
                report.issue("SRC_EQUATION", location, "编号公式块须只包含一个独立的 $$ 公式")
            else:
                identifier = content[0][0]
                index_ = number("Equation", identifier)
                math[0]["c"][0] = {"t": "InlineMath"}
                block = styled("Report Equation", [node("Para", [math[0], node("Str", f"({index_})")])], identifier)

        for part in parts:
            if part["t"] not in {"Table", "Figure"}:
                continue
            kind, data = part["t"], part["c"]
            caption = data[1][1]
            identifier = data[0][0]
            if not identifier and tag == "Div" and content[1] == [part]:
                identifier = content[0][0]
            number_ = number(kind, identifier)
            if not caption or caption[0]["t"] not in {"Plain", "Para"} or not plain(caption).strip():
                report.issue("SRC_CAPTION", location, f"请为{LABELS[kind]}填写题注")
                continue
            caption[0]["c"][:0] = inlines(f"{LABELS[kind]}{number_} ")
        body_blocks.append(block)

    for location, link in links:
        identifier = unquote(link[2][0][1:])
        if identifier not in used_ids and not (identifier == "refs" and bibliography):
            report.issue("SRC_REFERENCE", location, f"找不到文档内目标 #{identifier}")
        link[2][0] = f"#{identifier}"
        if not link[1]:
            link[1] = inlines(refs.get(identifier, identifier))
    if not body_blocks:
        report.issue("SRC_EMPTY", str(path.name), "文档缺少正文")
    if report.toc and not report.headings:
        report.issue("SRC_TOC", "YAML.toc", "目录至少需要一个正文标题")
    report.ast["blocks"] = [*abstract_blocks, marker("body"), *body_blocks]
    return report
