"""Compare editable report content across formatting edits and Word field updates."""

from hashlib import sha256
from itertools import zip_longest
import posixpath

from layout import DOCUMENT
from ooxml import NS, find, items, q, value

DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
STORIES = {DOCUMENT: "正文", "word/footnotes.xml": "脚注", "word/endnotes.xml": "尾注"}
NOTE_PARTS = {q("footnoteReference"): ("word/footnotes.xml", "footnote"), q("endnoteReference"): ("word/endnotes.xml", "endnote")}
KINDS = ("文字", "公式", "图片", "表格结构", "链接", "注释引用")


def relations(package, part):
    folder, filename = posixpath.split(part)
    path = posixpath.join(folder, "_rels", filename + ".rels")
    if path not in package.parts:
        return {}
    targets = {}
    for rel in package.xml(path):
        target = rel.get("Target", "")
        internal = rel.get("TargetMode") != "External"
        if internal:
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
        targets[rel.get("Id")] = (internal, target)
    return targets


def toc_container(node):
    gallery = find(node, "w:sdtPr/w:docPartObj/w:docPartGallery")
    return value(gallery) == "Table of Contents" or any(
        (entry.text or "").split()[:1] == ["TOC"] for entry in items(node, ".//w:instrText")
    )


def report_nodes(node):
    if node.tag == q("sdt") and toc_container(node):
        return
    if node.tag in {q("footnote"), q("endnote")} and value(node, "type") in {"separator", "continuationSeparator"}:
        return
    yield node
    for child in node:
        yield from report_nodes(child)


def paragraph_text(paragraph):
    chunks = []
    for node in paragraph.iter():
        if node.tag == q("t"):
            chunks.append(node.text or "")
        elif node.tag == q("tab") and node.getparent().tag == q("r"):
            chunks.append("\t")
        elif node.tag == q("cr") or node.tag == q("br") and value(node, "type") not in {"page", "column"}:
            chunks.append("\n")
    return "".join(chunks)


def math_signature(root):
    events = []

    def visit(node):
        if not isinstance(node.tag, str) or not node.tag.startswith(f"{{{NS['m']}}}"):
            return
        local = node.tag.rsplit("}", 1)[-1]
        if local == "t":
            value_ = (node.text or "").replace("−", "-")
            if events and events[-1][0] == "text":
                events[-1] = ("text", events[-1][1] + value_)
            else:
                events.append(("text", value_))
            return
        if local.endswith("Pr"):
            for key in ("begChr", "endChr", "sepChr", "chr", "pos", "limLoc", "subHide", "supHide", "degHide"):
                property_ = node.find(q(f"m:{key}"))
                val = value(property_, "m:val")
                if val is None or (key, val) in {("begChr", "("), ("endChr", ")")}:
                    continue
                if key != "sepChr" or len(node.getparent().findall(q("m:e"))) > 1:
                    events.append((key, val))
            return
        if local != "r":
            events.append(("open", local))
        for child in node:
            visit(child)
        if local != "r":
            events.append(("close", local))

    visit(root)
    return tuple(events)


def cell_content(cell):
    merge = find(cell, "w:tcPr/w:vMerge")
    paragraphs = (paragraph_text(p) for p in items(cell, "w:p"))
    return (
        value(find(cell, "w:tcPr/w:gridSpan"), default="1"),
        value(merge, default="continue") if merge is not None else None,
        tuple(paragraph for paragraph in paragraphs if paragraph.strip()),
    )


def story_content(package, part):
    result = {key: [] for key in KINDS}
    if part not in package.parts:
        return result
    root = package.xml(part)
    if part == DOCUMENT:
        root = find(root, "w:body")
        if root is None:
            raise ValueError("作为内容对照的 DOCX 缺少正文节点")
    targets = relations(package, part)
    note_targets = {}
    for reference, (name, tag) in NOTE_PARTS.items():
        if name in package.parts:
            note_targets[reference] = {value(note, "id"): tuple(paragraph_text(p) for p in items(note, "w:p"))
                                       for note in items(package.xml(name), f"w:{tag}")}
    for node in report_nodes(root):
        if node.tag == q("p"):
            content = paragraph_text(node)
            if content.strip():
                result["文字"].append(content)
        elif node.tag == q("m:oMath"):
            result["公式"].append(math_signature(node))
        elif node.tag == f"{{{DRAWING_NS}}}blip":
            key = value(node, "r:embed") or value(node, "r:link")
            internal, target = targets.get(key, (False, "关系缺失"))
            data = package.parts.get(target) if internal else None
            result["图片"].append(sha256(data).hexdigest() if data is not None else target)
        elif node.tag == q("tbl"):
            rows = [[cell_content(cell) for cell in items(row, "w:tc")] for row in items(node, "w:tr")]
            result["表格结构"].append(rows)
        elif node.tag == q("hyperlink"):
            _, target = targets.get(value(node, "r:id"), (False, ""))
            result["链接"].append((paragraph_text(node), target, value(node, "anchor", "")))
        elif node.tag in NOTE_PARTS:
            destination = note_targets.get(node.tag, {}).get(value(node, "id"))
            result["注释引用"].append((NOTE_PARTS[node.tag][1], destination))
    return result


def audit_content(baseline, candidate):
    issues = []
    for part, region in STORIES.items():
        before = story_content(baseline, part)
        after = story_content(candidate, part)
        for kind, original in before.items():
            edited = after[kind]
            if original == edited:
                continue
            first = next(index for index, (left, right) in enumerate(zip_longest(original, edited), 1) if left != right)
            issues.append({"severity": "ERROR", "code": "DOC_CONTENT_CHANGED", "location": f"{region} / {kind}第 {first} 项",
                           "message": f"{kind}与初稿不同。初稿 {len(original)} 项，当前 {len(edited)} 项"})
    return issues
