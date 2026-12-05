"""OOXML package and element helpers for the Word report pipeline."""

from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from lxml import etree as ET

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "xml": "http://www.w3.org/XML/1998/namespace",
}


def q(name):
    prefix, local = name.split(":") if ":" in name else ("w", name)
    return f"{{{NS[prefix]}}}{local}"


def element(name, attrs=None, nsmap=None):
    return ET.Element(q(name), {q(key): str(value) for key, value in (attrs or {}).items()}, nsmap=nsmap)


def child(parent, name, attrs=None):
    node = element(name, attrs)
    parent.append(node)
    return node


def find(parent, path):
    return parent.find(path, NS) if parent is not None else None


def items(parent, path):
    return parent.findall(path, NS) if parent is not None else []


def value(node, key="val", default=None):
    return node.get(q(key), default) if node is not None else default


def ensure(parent, name, first=False):
    node = parent.find(q(name))
    if node is None:
        node = element(name)
        parent.insert(0 if first else len(parent), node)
    return node


def set_attrs(node, attrs):
    for name, value_ in attrs.items():
        node.set(q(name), str(value_))
    return node


def style_id(paragraph):
    return value(find(paragraph, "w:pPr/w:pStyle"), default="Normal")


def set_style(paragraph, style):
    props = ensure(paragraph, "pPr", first=True)
    ensure(props, "pStyle", first=True).set(q("val"), style)


def text(node):
    return "".join(part.text or "" for part in node.iter(q("t")))


def run(paragraph, value_):
    piece = child(paragraph, "r")
    child(piece, "t", {"xml:space": "preserve"}).text = value_
    return piece


def paragraph(style=None, value_=None):
    node = element("p")
    if style:
        set_style(node, style)
    if value_ is not None:
        run(node, value_)
    return node


class Package:
    def __init__(self, source):
        with ZipFile(source) as archive:
            self.parts = {name: archive.read(name) for name in archive.namelist()}

    def xml(self, name):
        parser = ET.XMLParser(resolve_entities=False, no_network=True)
        return ET.fromstring(self.parts[name], parser)

    def put(self, name, root):
        self.parts[name] = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)

    def write(self, path):
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(path, "w", compression=ZIP_DEFLATED) as archive:
            for name, data in self.parts.items():
                archive.writestr(ZipInfo(name), data, compress_type=ZIP_DEFLATED)
