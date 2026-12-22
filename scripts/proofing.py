"""Keep proofing local to the exported PowerPoint and inherited editing styles."""
import re
from lxml import etree as ET

DRAWING = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
PROPERTIES = tuple(DRAWING + tag for tag in ('rPr', 'defRPr', 'endParaRPr'))
PART = re.compile(r'/?ppt/(presentation|slides/slide\d+|charts/chart\d+|slideMasters/slideMaster\d+|slideLayouts/slideLayout\d+)\.xml$')


def _ensure(parent, tag, first=False):
    child = parent.find(DRAWING + tag)
    if child is None:
        child = ET.Element(DRAWING + tag)
        extension = parent.find(DRAWING + 'extLst')
        if first:
            parent.insert(0, child)
        elif extension is None:
            parent.append(child)
        else:
            extension.addprevious(child)
    return child


def disable_proofing(root):
    for paragraph in root.iter(DRAWING + 'p'):
        _ensure(paragraph, 'endParaRPr')
        props = _ensure(paragraph, 'pPr', first=True)
        _ensure(props, 'defRPr')
    for run in root.iter(*(DRAWING + name for name in ('r', 'fld', 'br'))):
        _ensure(run, 'rPr', first=True)
    for props in root.iter(*PROPERTIES):
        props.set('noProof', '1')
        props.set('dirty', '0')
        props.set('err', '0')


def protect_editing(document):
    for part in document.part.package.iter_parts():
        if PART.fullmatch(str(part.partname)):
            disable_proofing(part._element)


def proofing_counts(root):
    total = missing = 0
    for element in root.iter(*PROPERTIES):
        total += 1
        if element.get('noProof') not in ('1', 'true') or element.get('err') in ('1', 'true'):
            missing += 1
    for paragraph in root.iter(DRAWING + 'p'):
        missing += int(paragraph.find(DRAWING + 'endParaRPr') is None)
        missing += int(paragraph.find(DRAWING + 'pPr/' + DRAWING + 'defRPr') is None)
    for run in root.iter(*(DRAWING + name for name in ('r', 'fld', 'br'))):
        missing += int(run.find(DRAWING + 'rPr') is None)
    return total, missing
