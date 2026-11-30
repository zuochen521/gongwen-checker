"""Offline import for the rule checker and local model."""
import codecs
import os
from pathlib import Path
import subprocess
import sys
import shutil
from tempfile import TemporaryDirectory
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile

FILE_TYPES = [('支持的文档', '*.doc *.docx *.wps *.txt *.md *.rtf *.odt'),
              ('Word / WPS', '*.doc *.docx *.wps'), ('纯文本 / Markdown', '*.txt *.md'),
              ('其他文字文档', '*.rtf *.odt')]
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


class DocumentError(ValueError):
    pass


def text_parts(path):
    data = path.read_bytes()
    if data.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        text = data.decode('utf-16')
    else:
        try:
            text = data.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = data.decode('gb18030')
    if any(ord(c) < 32 and c not in '\n\r\t' for c in text):
        raise DocumentError('文件包含非文本数据，请确认文件格式或另存为 UTF-8 文本。')
    root = ET.Element(W + 'document')
    body = ET.SubElement(root, W + 'body')
    for line in text.splitlines():
        run = ET.SubElement(ET.SubElement(body, W + 'p'), W + 'r')
        for i, piece in enumerate(line.split('\t')):
            if i:
                ET.SubElement(run, W + 'tab')
            ET.SubElement(run, W + 't', {'{http://www.w3.org/XML/1998/namespace}space':'preserve'}).text = piece
    ET.SubElement(body, W + 'sectPr')
    return {
        'word/document.xml': ET.tostring(root, encoding='utf-8'),
        '[Content_Types].xml': b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
        '_rels/.rels': b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    }


def word_parts(path, text_only):
    with ZipFile(path) as archive:
        names = ['word/document.xml'] if text_only else archive.namelist()
        return {name: archive.read(name) for name in names}


def read_parts(path, text_only=False):
    path = Path(path).resolve()
    ext = path.suffix.lower()
    if path.name.startswith('~$'):
        raise DocumentError('请选择原文档，当前文件是办公软件的临时文件。')
    try:
        if ext in ('.txt', '.md'):
            return text_parts(path)
        if ext == '.docx':
            return word_parts(path, text_only)
        if ext not in ('.doc', '.wps', '.rtf', '.odt'):
            raise DocumentError('不支持此文件格式。')
        if ext == '.wps':
            try:
                return word_parts(path, text_only)
            except (BadZipFile, KeyError):
                pass
        with TemporaryDirectory() as folder:
            target = Path(folder) / 'converted.docx'
            if sys.platform == 'darwin':
                # LibreOffice supports the broadest set of legacy formats.
                office = shutil.which('libreoffice') or '/Applications/LibreOffice.app/Contents/MacOS/soffice'
                if Path(office).is_file():
                    result = subprocess.run([office, '--headless', '--convert-to', 'docx',
                                             '--outdir', folder, str(path)],
                                            timeout=90, capture_output=True)
                    converted = Path(folder) / (path.stem + '.docx')
                    if converted.is_file():
                        target = converted
                elif ext in ('.doc', '.rtf'):
                    result = subprocess.run(['/usr/bin/textutil', '-convert', 'docx',
                                             '-output', str(target), str(path)],
                                            timeout=90, capture_output=True)
                else:
                    raise DocumentError('此格式需要安装 LibreOffice，或先将文件另存为 DOCX。')
            else:
                env = dict(os.environ, GW_INPUT=str(path), GW_OUTPUT=str(target))
                script = Path(__file__).with_name('convert_document.ps1')
                result = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive',
                                         '-ExecutionPolicy', 'Bypass', '-File', str(script)],
                                        env=env, creationflags=subprocess.CREATE_NO_WINDOW,
                                        timeout=90, capture_output=True)
            if result.returncode or not target.is_file():
                raise DocumentError('本机 Word / WPS 未能转换此文件。请确认已安装可打开该格式的办公软件，或将文件另存为未加密的 DOCX。')
            return word_parts(target, text_only)
    except subprocess.TimeoutExpired as exc:
        raise DocumentError('本机办公软件转换超时，请用 Word 或 WPS 打开文件并另存为 DOCX。') from exc
    except (BadZipFile, KeyError, OSError, UnicodeError, RuntimeError) as exc:
        raise DocumentError('无法读取文件，请检查文件格式、编码、加密状态和读取权限。') from exc
