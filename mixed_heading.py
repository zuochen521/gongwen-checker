import copy
import re
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
SPACE = '{http://www.w3.org/XML/1998/namespace}space'
PREFIX = re.compile(r'^\s*(?:[一二三四五六七八九十百]+、|（[一二三四五六七八九十百]+）)[^：:\n]+?[：:](?=\s*\S)')


def mixed_boundary(paragraph):
    text = ''.join(t.text or '' for t in paragraph.iter(W + 't'))
    match = PREFIX.match(text)
    return match.end() if match else None


def formatted_runs(paragraph, boundary, heading_font):
    runs = [(parent, run) for parent in paragraph.iter() for run in parent if run.tag == W+'r']
    text = ''.join(t.text or '' for _, run in runs for t in run.findall(W+'t'))
    marker = re.match(r'^\s*(?:[（(]\d+[）)]|\d+(?:[.．]\d+)*[、)）]|\d+(?:[.．]\d+)*[.．](?!\d)|[①-⑳])', text)
    exempt = marker.end() if marker else 0
    def role(index):
        body = boundary is not None and index >= boundary
        font = '方正仿宋简体' if body else heading_font
        if index >= exempt and text[index].isdecimal():
            font = 'Times New Roman'
        return font, body

    offset = 0
    for parent, run in runs:
        value = ''.join(t.text or '' for t in run.findall(W+'t'))
        if not value:
            continue
        start = offset
        offset += len(value)
        cuts = [i for i in range(start+1, offset) if role(i) != role(i-1)]
        for cut in cuts:
            tail = ET.Element(run.tag, run.attrib.copy())
            props = run.find(W+'rPr')
            if props is not None:
                tail.append(copy.deepcopy(props))
            remaining = cut-start
            for node in list(run):
                if node is props:
                    continue
                if remaining == 0:
                    run.remove(node)
                    tail.append(node)
                elif node.tag == W+'t':
                    content = node.text or ''
                    if remaining < len(content):
                        suffix = copy.deepcopy(node)
                        node.text, suffix.text = content[:remaining], content[remaining:]
                        for part in (node,suffix):
                            if part.text != part.text.strip():
                                part.set(SPACE,'preserve')
                        tail.append(suffix)
                    remaining = max(0,remaining-len(content))
            parent.insert(list(parent).index(run)+1,tail)
            yield run, *role(start)
            run, start = tail, cut
        yield run, *role(start)
