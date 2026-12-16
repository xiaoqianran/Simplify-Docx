"""
Table elements
"""
from typing import Dict, Any, Optional, Iterator
from more_itertools import peekable
from docx.oxml.ns import qn
from . import container


class tc(container):
    """
    A table cell
    """

    __type__ = "CT_Tc"
    __friendly__ = "table-cell"

    def to_json(
        self, doc, options: Dict[str, str] = None, super_iter: Optional[Iterator] = None
    ) -> Dict[str, Any]:
        """
        Coerce a container object to JSON
        """
        contents = []
        iter_me = peekable(self)
        for elt in iter_me:
            JSON = elt.to_json(doc, options, iter_me)

            if (
                JSON["TYPE"] == "CT_P"
                and options.get("ignore-empty-paragraphs", False)
                and not JSON["VALUE"]
            ):
                continue

            contents.append(JSON)

        out: Dict[str, Any] = {"TYPE": self.__type__, "VALUE": contents}
        return out


class tr(container):
    """
    A table row
    """

    __type__ = "CT_Row"
    __friendly__ = "table-row"


class table(container):
    """
    A Table object
    """

    __type__ = "CT_Tbl"
    __friendly__ = "table"

    def to_json(
        self, doc, options: Dict[str, str] = None, super_iter: Optional[Iterator] = None
    ) -> Dict[str, Any]:
        out = super(table, self).to_json(doc, options, super_iter)

        for key in ("Caption", "Description"):
            tag = "tbl" + key
            node = self.fragment.find(qn("w:tblPr") + "/" + qn("w:" + tag))
            if node is not None:
                value = node.get(qn("w:val"), "")
                if value or not options.get("ignore-empty-table-" + key.lower(), True):
                    out[tag] = value
        return out
