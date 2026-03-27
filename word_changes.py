from typing import NamedTuple
from docx.oxml.ns import qn, nsmap
from docx import Document
import json


try:
    from xml.etree.cElementTree import XML
except ImportError:
    from xml.etree.ElementTree import XML


WORD_NAMESPACE = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
TEXT = WORD_NAMESPACE + "t"


def original_text(p):
    def _original_text(p):
        text = ''
        # index = 0
        # text_list = []
        for run in p.xpath('w:r[not(w:pPr/w:rPr/w:moveFrom/ancestor::ins)] | w:del/w:r '):
            for child in run:
                if child.tag == qn('w:t'):
                    text += child.text or ''
                elif child.tag == qn('w:tab'):
                    text += '\t'
                elif child.tag in (qn('w:br'), qn('w:cr')):
                    text += '\n'
                elif child.tag in (qn('w:delText')):
                    text += child.text
                elif child.tag == qn('mc:AlternateContent'):
                    for nested_p in child.xpath('mc:Choice[1]//w:p', namespaces=nsmap):
                        text += _original_text(nested_p)
                        text += '\n'
        return text

    nsmap['mc'] = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
    return _original_text(p._p)


def changed_text(p):
    def _changed_text(p):
        text = ''
        tt = ''
        for run in p.xpath('w:r[not(w:pPr/w:rPr/w:moveFrom)] | w:ins/w:r'):
            for child in run:
                tt += child.text or ''
                if child.tag == qn('w:t'):
                    text += child.text or ''
                elif child.tag == qn('w:tab'):
                    text += '\t'
                elif child.tag in (qn('w:br'), qn('w:cr')):
                    text += '\n'
                elif child.tag == qn('mc:AlternateContent'):
                    for nested_p in child.xpath('mc:Choice[1]//w:p', namespaces=nsmap):
                        text += _changed_text(nested_p)
                        text += '\n'
        return text

    nsmap['mc'] = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
    return _changed_text(p._p)


class Change(NamedTuple):
    original: str
    change: str
    paragraph_index: int


def get_changes(word_file: str) -> list[Change]:
    doc = Document(word_file)
    diffs = []
    for i, p in enumerate(doc.paragraphs):
        original = original_text(p)
        changed = changed_text(p)
        if (len(original.strip()) > 0 or len(changed.strip()) > 0) and not original.strip() == changed.strip():
            diffs.append(
                Change(original=original, change=changed, paragraph_index=i)
            )
    return diffs


if __name__ == '__main__':
    changes = get_changes("data/Э.АВКС.00350-01 97 01_изменения.docx")
    print(json.dumps(changes, ensure_ascii=False, indent=2))
