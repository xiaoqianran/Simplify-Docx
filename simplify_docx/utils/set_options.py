"""Build per-call XML handlers so different parsing options can run concurrently."""

from contextlib import contextmanager

from docx.oxml.ns import qn

from ..iterators.generic import ElementHandlers, active_handlers, build_iterators
from ..elements import smartTag, fldSimple, hyperlink, customXml, subDoc


@contextmanager
def set_options(options):
    emit = {qn("w:subDoc"): subDoc}
    nest = {qn("w:r"): "CT_R", qn("w:dir"): "EG_PContent", qn("w:bdo"): "EG_PContent"}
    for tag, option, cls in (
        ("fldSimple", "simpleField", fldSimple),
        ("hyperlink", "hyperlink", hyperlink),
        ("smartTag", "smartTag", smartTag),
        ("customXml", "customXml", customXml),
    ):
        if options["flatten-" + option]:
            nest[qn("w:" + tag)] = "EG_PContent"
        else:
            emit[qn("w:" + tag)] = cls
    handlers = ElementHandlers(
        TAGS_TO_YIELD=emit,
        TAGS_TO_NEST=nest,
        TAGS_TO_IGNORE=[qn("w:customXmlPr"), qn("w:smartTagPr")],
        extends=["EG_RunLevelElts"],
    )
    token = active_handlers.set(build_iterators({"EG_PContent": handlers}))
    try:
        yield
    finally:
        active_handlers.reset(token)
