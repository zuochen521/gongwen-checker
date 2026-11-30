from document_input import read_parts
from body_rules import BodyRules
from mixed_heading import mixed_boundary, formatted_runs
from pathlib import Path
import tempfile, zipfile, xml.etree.ElementTree as ET, re, copy

W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
ET.register_namespace('w', W)
def q(n): return '{%s}%s' % (W,n)
def child(parent, name):
    node=parent.find(q(name))
    if node is None: node=ET.SubElement(parent,q(name))
    return node

class RunStyles:
    def __init__(self, data):
        root = ET.fromstring(data) if data else ET.Element('styles')
        self.styles = {s.get(q('styleId')): s for s in root.findall(q('style'))}
        self.default = next((k for k,s in self.styles.items() if s.get(q('type')) == 'paragraph' and s.get(q('default')) in ('1','true','on')), None)
        self.base = root.find(f"{q('docDefaults')}/{q('rPrDefault')}/{q('rPr')}")

    def chain(self, key):
        layers = []
        seen = set()
        while key in self.styles and key not in seen:
            seen.add(key)
            style = self.styles[key]
            layers.append(style.find(q('rPr')))
            parent = style.find(q('basedOn'))
            key = parent.get(q('val')) if parent is not None else None
        return reversed(layers)

    def layers(self, p, run):
        para = p.find(f"{q('pPr')}/{q('pStyle')}")
        char = run.find(f"{q('rPr')}/{q('rStyle')}")
        layers = [self.base, *self.chain(para.get(q('val')) if para is not None else self.default)]
        if char is not None:
            layers.extend(self.chain(char.get(q('val'))))
        layers.append(run.find(q('rPr')))
        return [layer for layer in layers if layer is not None]


def effective(layers, element, attr, theme=None):
    for layer in reversed(layers):
        node = layer.find(q(element))
        if node is not None:
            if theme and node.get(q(theme)):
                return '主题字体 ' + node.get(q(theme))
            value = node.get(q(attr))
            if value is not None:
                return value
    return '未明确设置'


def audit_runs(p, boundary, font, size, styles, location):
    issues = []
    for run, expected, body in formatted_runs(p, boundary, font):
        text = ''.join(t.text or '' for t in run.iter(q('t'))).strip()
        if not text:
            continue
        layers = styles.layers(p, run)
        channels = []
        if any(ord(c) > 127 for c in text):
            channels.append(('eastAsia', 'eastAsiaTheme'))
        if any(ord(c) <= 127 for c in text):
            channels.append(('ascii', 'asciiTheme'))
        label = location + ('（冒号后正文）' if body else '')
        for attr, theme in channels:
            actual = effective(layers, 'rFonts', attr, theme)
            if actual != expected:
                issues.append(f'{label}：字体为“{actual}”，应为{expected}。')
        actual = effective(layers, 'sz', 'val')
        if actual != str(size):
            display = f'{int(actual)/2:g} 磅' if actual.isdecimal() else actual
            issues.append(f'{label}：字号为{display}，应为{size/2:g} 磅。')
        if body:
            bold = next((b for layer in reversed(layers) if (b := layer.find(q('b'))) is not None), None)
            if bold is not None and bold.get(q('val'), '1') not in ('0','false','off'):
                issues.append(f'{label}：正文不应沿用标题加粗。')
    return list(dict.fromkeys(issues))


def is_salutation(text):
    if not text.endswith(('：', ':')):
        return False
    name = text[:-1].strip()
    return bool(re.fullmatch(r'(?:尊敬的|敬爱的|亲爱的|各位|各(?!项|类)).{1,100}', name)
                or re.fullmatch(r'[\w、，和及]{1,100}(?:同志们?|领导|老师|先生|女士|同事们|同学们|人民政府|办公室|委员会|教育局|管理局|部门|单位)', name)) and not re.search(r'如下|事项|要求如下|说明如下|[。；]', name)


def check_start_position(p, rules, fix, first_chars=0):
    keys = 'left start leftChars startChars firstLine firstLineChars hanging hangingChars'.split()
    values = {}
    alignment = 'left'
    for props in rules.properties(p):
        ind = props.find(q('ind'))
        if ind is not None:
            values.update(ind.attrib)
        jc = props.find(q('jc'))
        if jc is not None:
            alignment = jc.get(q('val'))
    bad = alignment not in ('left','start','both','distribute') or any(values.get(q(k),'0') != (str(first_chars) if k == 'firstLineChars' else '0') for k in keys)
    for parent in p.iter():
        for node in list(parent):
            if node.tag == q('tab') and parent.tag == q('r'):
                bad = True
                if fix: parent.remove(node)
            if node.tag == q('t'):
                raw = node.text or ''
                bad |= raw != raw.lstrip()
                if fix: node.text = raw.lstrip()
                if raw.strip(): break
        else:
            continue
        break
    if bad and fix:
        props = child(p,'pPr')
        p.remove(props)
        p.insert(0,props)
        indent = child(props,'ind')
        for k in keys:
            if k in ('left','firstLine','firstLineChars') or q(k) in values:
                indent.set(q(k),str(first_chars) if k == 'firstLineChars' else '0')
        child(props,'jc').set(q('val'),'left')
    return not bad


def process(path, fix=False, destination=None):
    path=Path(path)
    files=read_parts(path)
    root=ET.fromstring(files['word/document.xml'])
    body_rules = BodyRules(root, files.get('word/styles.xml'))
    findings=[]
    styles = RunStyles(files.get('word/styles.xml'))
    if root.find('.//'+q('sectPr')) is None:
        body=root.find(q('body'))
        if body is None: raise ValueError('未找到文档正文。')
        ET.SubElement(body,q('sectPr'))
    for section,sect in enumerate(root.iter(q('sectPr')),1):
        margins=child(sect,'pgMar') if fix else sect.find(q('pgMar'))
        for key, cm in [('top',3.7),('bottom',3.5),('left',2.8),('right',2.6)]:
            expected=round(cm/2.54*1440)
            actual=margins.get(q(key)) if margins is not None else None
            if actual is None or abs(int(actual)-expected)>3:
                side={'top':'上','bottom':'下','left':'左','right':'右'}[key]
                current=f'{int(actual)*2.54/1440:.2f} 厘米' if actual else '未直接设置'
                findings.append(f'第 {section} 节：{side}页边距为{current}，应为 {cm} 厘米。')
                if fix: margins.set(q(key),str(expected))
    first_text=True
    for i,p in enumerate(root.iter(q('p')),1):
        text=''.join(t.text or '' for t in p.iter(q('t'))).strip()
        if not text: continue
        is_body = body_rules.is_body(p, text)
        boundary = mixed_boundary(p)
        if is_salutation(text):
            kind, font, size = '称谓', '方正仿宋简体', 32
            if not check_start_position(p, body_rules, fix):
                findings.append(f'第 {i} 段「{text[:16]}」：称谓应顶格，首行不缩进。')
        elif (p in body_rules.paragraphs and re.match(r'^\d+[.．](?!\d)\s*\S', text)
              and not any(props.find(q('numPr')) is not None for props in body_rules.properties(p))):
            kind, font, size = '数字编号条目', '方正仿宋简体', 32
            if not check_start_position(p, body_rules, fix, first_chars=200):
                findings.append(f'第 {i} 段「{text[:16]}」：数字编号条目应统一首行缩进 2 个字符，清除序号前的额外空白和左缩进。')
        elif first_text and boundary is None:
            kind, font, size = '标题', '方正小标宋简体', 44
            first_text=False
        elif re.match(r'^[一二三四五六七八九十百]+、',text):
            kind, font, size = '一级标题', '方正黑体简体', 32
        elif re.match(r'^（[一二三四五六七八九十百]+）',text):
            kind, font, size = '二级标题', '方正楷体简体', 32
        elif text == '附件':
            kind, font, size = '附件标识', '方正黑体简体', 32
        elif is_body:
            kind, font, size = '正文', '方正仿宋简体', 32
            if not body_rules.check_indent(p, fix):
                findings.append('第 %d 段：正文首行应缩进 2 个字符。' % i)
        else:
            kind, font, size = '其他要素或待确认段落', '方正仿宋简体', 32
        first_text = False
        location=f'第 {i} 段「{text[:16]}」'
        findings.extend(audit_runs(copy.deepcopy(p), boundary, font, size, styles, location))
        if kind == '标题':
            alignments=[j.get(q('val')) for props in body_rules.properties(p) if (j:=props.find(q('jc'))) is not None]
            if not alignments or alignments[-1]!='center':
                findings.append(f'{location}：文档标题应居中。')
        if fix:
            for run, run_font, body in formatted_runs(p, boundary, font):
                if not any((t.text or '').strip() for t in run.iter(q('t'))): continue
                props=child(run,'rPr'); fonts=child(props,'rFonts')
                for attr in ('eastAsia','ascii','hAnsi','cs'): fonts.set(q(attr),run_font)
                for attr in ('eastAsiaTheme','asciiTheme','hAnsiTheme','cstheme','csTheme'):
                    fonts.attrib.pop(q(attr), None)
                if body:
                    for attr in ('b', 'bCs'):
                        child(props, attr).set(q('val'), '0')
                child(props,'sz').set(q('val'),str(size))
                child(props,'szCs').set(q('val'),str(size))
            if kind == '标题': child(child(p,'pPr'),'jc').set(q('val'),'center')
        for match in re.finditer(r'(?<!〔)[\[（(](\d{4})[\]）)](?=\d+号)',text):
            findings.append('第 %d 段：发文字号年份括号疑似有误：%s；请人工核对。' % (i,match.group()))
        if text.startswith('附件：') and re.search(r'[。；;]$',text):
            findings.append('第 %d 段：附件名称末尾可能多了标点，请核对。' % i)
        if re.match(r'^\d{4}年\d{1,2}月\d{1,2}日$',text):
            findings.append('人工复核 · 第 %d 段：请核对成文日期是否为领导签发日期。' % i)
    if first_text: raise ValueError('未发现可审核的正文文字。')
    if fix:
        files['word/document.xml']=ET.tostring(root,encoding='utf-8',xml_declaration=True)
        output=Path(destination) if destination else path.with_name(path.stem+'_已调整字体和页边距.docx')
        if output.suffix.lower()!='.docx': raise ValueError('请选择 .docx 作为导出格式。')
        if output.resolve()==path.resolve() or (output.exists() and output.samefile(path)):
            raise ValueError('请选择与原件不同的文件名。')
        if destination is None and output.exists(): raise FileExistsError('输出文件已存在：'+str(output))
        with tempfile.NamedTemporaryFile(dir=output.parent,delete=False) as temp:
            staged=Path(temp.name)
        try:
            with zipfile.ZipFile(staged,'w',zipfile.ZIP_DEFLATED) as z:
                for name,data in files.items(): z.writestr(name,data)
            if destination is None: staged.rename(output)
            else: staged.replace(output)
        finally:
            staged.unlink(missing_ok=True)
        return findings,output
    return findings,None

