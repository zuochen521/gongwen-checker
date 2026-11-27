"""Offline paragraph recognition and first-line indentation for Word documents."""
import re
import xml.etree.ElementTree as ET

NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


class BodyRules:
    def __init__(self, document, styles_xml):
        styles = ET.fromstring(styles_xml) if styles_xml else ET.Element("styles")
        self.styles = {}
        self.default_style = None
        for style in styles.findall(NS + "style"):
            if style.get(NS + "type") == "paragraph":
                key = style.get(NS + "styleId")
                self.styles[key] = style
                if style.get(NS + "default") in ("1", "true", "on"):
                    self.default_style = key
        self.defaults = styles.find(f"{NS}docDefaults/{NS}pPrDefault/{NS}pPr")
        body = document.find(NS + "body")
        self.paragraphs = set(body.findall(NS + "p")) if body is not None else set()
        self.in_appendix = False

    def properties(self, paragraph):
        direct = paragraph.find(NS + "pPr")
        key = paragraph.find(f"{NS}pPr/{NS}pStyle")
        current = key.get(NS + "val") if key is not None else self.default_style
        chain = []
        visited = set()
        while current in self.styles and current not in visited:
            visited.add(current)
            style = self.styles[current]
            chain.append(style.find(NS + "pPr"))
            parent = style.find(NS + "basedOn")
            current = parent.get(NS + "val") if parent is not None else None
        return [p for p in [self.defaults, *reversed(chain), direct] if p is not None]

    def is_body(self, paragraph, text):
        if paragraph not in self.paragraphs:
            return False
        if re.match(r"^附件(?:\s*[:：]|\s*[0-9一二三四五六七八九十]+(?:$|[：:、])|$)", text):
            self.in_appendix = True
        if self.in_appendix or re.match(r"^(?:[0-9]+[.．、]|[（(][0-9]+[）)]|抄送[：:]|印发[：:]|联系人[：:]|附件说明|签发人[：:])", text):
            return False
        props = self.properties(paragraph)
        if any(p.find(NS + k) is not None for p in props for k in ("numPr", "outlineLvl")):
            return False
        alignment = [j.get(NS + "val") for p in props if (j := p.find(NS + "jc")) is not None]
        if alignment and alignment[-1] in ("center", "right", "end"):
            return False
        return bool(re.search(r"[一-鿿]", text) and re.search(r"[。！？；][”’）】]?$", text)
                    or re.search(r"(?:如下|以下事项|下列事项)[：:]$", text))

    def check_indent(self, paragraph, fix):
        first = hanging = None
        for props in self.properties(paragraph):
            indent = props.find(NS + "ind")
            if indent is None:
                continue
            for key in ("firstLine", "firstLineChars", "hanging", "hangingChars"):
                value = indent.get(NS + key)
                if value is None:
                    continue
                if key.startswith("first"):
                    first, hanging = (key, value), None
                elif value.lstrip("0"):
                    hanging = value
        if first == ("firstLineChars", "200") and not hanging:
            return True
        if fix:
            props = paragraph.find(NS + "pPr")
            if props is None:
                props = ET.Element(NS + "pPr")
                paragraph.insert(0, props)
            indent = props.find(NS + "ind")
            if indent is None:
                indent = ET.Element(NS + "ind")
                later = set("contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split())
                index = next((i for i, node in enumerate(props) if node.tag.removeprefix(NS) in later), len(props))
                props.insert(index, indent)
            for key in ("firstLine", "hanging", "hangingChars"):
                indent.attrib.pop(NS + key, None)
            indent.set(NS + "firstLineChars", "200")
        return False
