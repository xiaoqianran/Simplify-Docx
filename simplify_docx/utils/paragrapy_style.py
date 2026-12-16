"""Resolve paragraph indentation without creating missing numbering parts."""

from docx.oxml.ns import qn
from ..elements.base import number_value
from docx.opc.constants import RELATIONSHIP_TYPE as RT


def get_pStyle(p, doc):
    if p.style:
        return next(
            (
                style
                for style in doc.styles.element.findall(qn("w:style"))
                if style.get(qn("w:styleId")) == p.style
            ),
            None,
        )


def get_num_style(p, doc):
    props = p.pPr.numPr if p.pPr is not None else None
    num_id = number_value(props, "numId") if props is not None else None
    if not num_id:
        return None
    try:
        root = doc.part.part_related_by(RT.NUMBERING).element
    except KeyError:
        return None
    number = root.find(f"{qn('w:num')}[@{qn('w:numId')}='{num_id}']")
    if number is None:
        return None
    level = number_value(props, "ilvl") or 0
    override = number.find(
        f"{qn('w:lvlOverride')}[@{qn('w:ilvl')}='{level}']/{qn('w:lvl')}"
    )
    if override is not None:
        return override
    ref = number.find(qn("w:abstractNumId"))
    if ref is None:
        return None
    for abstract in root.findall(qn("w:abstractNum")):
        if abstract.get(qn("w:abstractNumId")) == ref.get(qn("w:val")):
            return abstract.find(f"{qn('w:lvl')}[@{qn('w:ilvl')}='{level}']")


def get_paragraph_ind(p, doc):
    if p.pPr is None:
        return None
    if p.pPr.ind is not None:
        return p.pPr.ind
    for resolve in (get_pStyle, get_num_style):
        style = resolve(p, doc)
        if style is not None:
            ind = style.find(qn("w:pPr") + "/" + qn("w:ind"))
            if ind is not None:
                return ind
