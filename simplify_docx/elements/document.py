"""
The body element
"""
from typing import Dict, Any, Optional, Iterator
from .base import container
from docx.oxml.ns import qn

class document(container):
    """
    A document body element
    """
    __type__ = "CT_Document"


class CT_Rel(container):
    """
    A document body element
    """

    __type__ = "CT_Rel"
    __name__ = "CT_Rel"

    def to_json(
        self, doc, options: Dict[str, str] = None, super_iter: Optional[Iterator] = None
    ) -> Dict[str, Any]:
        """
        Coerce a container object to JSON
        """
        # A linked part may be HTML, RTF, a binary document or an external URL.
        # Preserve the reference without opening links or assuming a document tree.
        rid = self.fragment.get(qn("r:id"))
        out = {"TYPE": self.__type__, "id": rid, "VALUE": None}
        rel = doc.part.rels.get(rid)
        if rel is not None and not rel.is_external:
            out["contentType"] = rel.target_part.content_type
        return out


class subDoc(CT_Rel):
    __type__ = "subDoc"


class contentPart(CT_Rel):
    __type__ = "contentPart"


class altChunk(CT_Rel):
    __type__ = "CT_AltChunk"
