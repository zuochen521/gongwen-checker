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
    """Split only the run that straddles the boundary, keeping inline objects in order."""
    parents = {run: parent for parent in paragraph.iter() for run in parent if run.tag == W + 'r'}
    position = 0
    for run, parent in parents.items():
        texts = run.findall(W + 't')
        length = sum(len(t.text or '') for t in texts)
        start = position
        position += length
        if boundary is None or position <= boundary:
            yield run, heading_font
            continue
        if start < boundary:
            tail = ET.Element(run.tag, run.attrib.copy())
            props = run.find(W + 'rPr')
            if props is not None:
                tail.append(copy.deepcopy(props))
            remaining = boundary - start
            for node in list(run):
                if node is props:
                    continue
                if remaining == 0:
                    run.remove(node)
                    tail.append(node)
                elif node.tag == W + 't':
                    value = node.text or ''
                    if remaining < len(value):
                        suffix = copy.deepcopy(node)
                        node.text, suffix.text = value[:remaining], value[remaining:]
                        for part in (node, suffix):
                            if part.text != part.text.strip():
                                part.set(SPACE, 'preserve')
                        tail.append(suffix)
                    remaining = max(0, remaining - len(value))
            parent.insert(list(parent).index(run) + 1, tail)
            yield run, heading_font
            run = tail
        yield run, '方正仿宋简体'
