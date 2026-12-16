"""
Elements which inherit from EG_PContent
"""
from typing import Optional, Dict, List, Any, Sequence, Iterator
from warnings import warn
from docx.oxml.ns import qn
from . import el, container
from .form import fldChar
from .run_contents import RE_SPACES
from ..utils.paragrapy_style import get_paragraph_ind

class EG_PContent(container):
    """
    Base class for elements which with  EG_PContent
    """

    def to_json(
        self, doc, options: Dict[str, str], super_iter: Optional[Iterator] = None
    ) -> Dict[str, Any]:

        fields = []
        items = []
        source = self
        while True:
            for item in source:
                if isinstance(item, fldChar):
                    if item.marker == "begin":
                        fields.append(item)
                        continue
                    if not fields:
                        warn("Ignoring unmatched field marker")
                        continue
                    if item.marker == "separate":
                        fields[-1].target = fields[-1].fieldResults
                        continue
                    if item.marker != "end":
                        warn("Ignoring unknown field marker")
                        continue
                    item = fields.pop()
                if fields:
                    fields[-1].target.append(item)
                else:
                    items.append(item)
            if not fields:
                break
            if (options.get("greedy-text-input", True) and super_iter is not None
                    and isinstance(super_iter.peek(None), paragraph)
                    and any(f.fragment.find(qn("w:ffData") + "/" + qn("w:textInput"))
                            is not None for f in fields)):
                source = next(super_iter)
                continue
            warn("Unclosed field, recovering visible text")
            while fields:
                field = fields.pop()
                recovered = field.fieldResults or [
                    e for e in field.fieldCodes if e.fragment.tag != qn("w:instrText")
                ]
                (fields[-1].target if fields else items).extend(recovered)
            break

        bare_contents = [item.to_json(doc, options) for item in items]
        contents = merge_run_contents(bare_contents, options)
        out = el.to_json(self, doc, options)
        out["VALUE"] = contents
        return out


def merge_run_contents(x: Sequence[Dict[str, Any]], options: Dict[str, str]):
    """
    Merge a series of run contents as appropriate
    """

    out: List[Dict[str, Any]] = []
    prev_data: Optional[Dict[str, Any]] = None
    if options.get("flatten-generic-field", True):
        x = [child for node in x for child in (
            node["VALUE"] if node["TYPE"] == "generic-field" else [node]
        )]
    for data in x:

        if (
            options.get("ignore-empty-text", True)
            and data["TYPE"] == "CT_Text"
            and not data["VALUE"]
        ):
            continue

        if not prev_data:
            prev_data = data
            out.append(data)
            continue

        if (
            prev_data["TYPE"] == "CT_Text"
            and data["TYPE"] == "CT_Text"
            and options.get("merge-consecutive-text", True)
        ):
            prev_data["VALUE"] += data["VALUE"]

        else:
            prev_data = data
            out.append(data)

    if options.get("flatten-inner-spaces", False):
        for node in out:
            if node["TYPE"] == "CT_Text":
                node["VALUE"] = RE_SPACES.sub(" ", node["VALUE"])
    return out


class numPr(el):
    """
    The paragraph numbering property
    """

    __type__ = "numPr"
    __props__ = ["ilvl", "numId"]


class indentation(el):
    """
    ``<w:ind>`` element, specifying paragraph indentation.
    """

    __type__ = "CT_Ind"
    __props__ = ["left", "right", "firstLine", "hanging"]


class paragraph(EG_PContent):
    """
    Represents a simple paragraph
    """

    __name__ = "CT_P"
    __type__ = "CT_P"

    def to_json(
        self, doc, options: Dict[str, str], super_iter: Optional[Iterator] = None
    ) -> Dict[str, Any]:
        """Coerce a container object to JSON
        """
        out: Dict[str, Any] = super(paragraph, self).to_json(doc, options, super_iter)

        if options.get("remove-leading-white-space", True):
            children: List[Dict[str, Any]] = out["VALUE"]
            while children:
                if children[0]["TYPE"] != "CT_Text":
                    break
                first = children.pop(0)
                first["VALUE"] = first["VALUE"].lstrip()
                if first["VALUE"]:
                    children.insert(0, first)
                    break

        if options.get("remove-trailing-white-space", True):
            children = out["VALUE"]
            while children:
                if children[-1]["TYPE"] != "CT_Text":
                    break
                last = children.pop()
                last["VALUE"] = last["VALUE"].rstrip()
                if last["VALUE"]:
                    children.append(last)
                    break

        if options.get("include-paragraph-indent", True):
            _indent = get_paragraph_ind(self.fragment, doc)
            if _indent is not None:
                out["style"] = {"indent": indentation(_indent).to_json(doc, options)}

        if (
            options.get("include-paragraph-numbering", True)
            and self.fragment.pPr is not None
            and self.fragment.pPr.numPr is not None
        ):
            out["style"] = out.get("style", {})
            out["style"]["numPr"] = numPr(self.fragment.pPr.numPr).to_json(doc, options)

        return out


class hyperlink(EG_PContent):
    """
    The hyperlink element
    """

    __type__ = "CT_Hyperlink"
    __props__ = ["anchor", "docLocation", "history", "id", "tgtFrame", "tooltip"]


class fldSimple(EG_PContent):
    """
    The SimpleField element
    """

    __type__ = "CT_SimpleField"
    __props__ = ["instr", "fldLock", "dirty"]


class customXml(EG_PContent):
    """
    The customXml element
    """

    __name__ = "CustomXmlRun"
    __type__ = "CT_CustomXmlRun"
    __props__ = ["element"]


class smartTag(EG_PContent):
    """
    The smartTag element
    """

    __name__ = "CT_SmartTagRun"
    __type__ = "CT_SmartTagRun"
    __props__ = ["element", "uri"]
