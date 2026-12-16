"""
base classes for the docx elements
"""
from typing import Optional, Dict, Any, Sequence, Generator, Iterator
from warnings import warn
from docx.shared import Length
from docx.oxml.ns import qn
from ..types import xmlFragment

# --------------------------------------------------
# Base Classes
# --------------------------------------------------

class IncompatibleTypeError(Exception):
    """
    Incompatible types
    """

class el:
    """
    Abstract base class for docx element
    """
    __type__: str
    parent: "el"
    fragment: xmlFragment
    __iter_name__: Optional[str] = None
    __iter_xpath__: Optional[str] = None
    __props__: Optional[Sequence[str]]
    props: Dict[str, Any]

    def __init__(self, x: xmlFragment):
        self.fragment = x
        __props__ = getattr(self, "__props__", None)
        if __props__:
            self.props = {}
            for prop in __props__:
                if self.__type__ == "numPr":
                    self.props[prop] = number_value(x, prop)
                elif self.__type__ == "CT_Ind":
                    try:
                        length = getattr(x, prop)
                        self.props[prop] = length.twips if isinstance(length, Length) else length
                    except (ValueError, TypeError):
                        warn(f"Invalid indentation: {prop}")
                        self.props[prop] = None
                else:
                    value = x.get(qn("r:id" if prop == "id" else "w:" + prop))
                    if prop in ("history", "dirty", "fldLock") and value is not None:
                        value = value not in ("0", "false", "off")
                    self.props[prop] = value

    def to_json(self,
            doc, # pylint: disable=unused-argument
            options: Dict[str, str],# pylint: disable=unused-argument
            super_iter: Optional[Iterator] = None) -> Dict[str, Any]:# pylint: disable=unused-argument
        """
        coerce an object to JSON
        """

        out = {"TYPE": self.__type__}

        if hasattr(self, "__props__"):
            for key, prop in self.props.items():
                if prop is None:
                    continue
                out[key] = prop
            #return dict(self.props, **out)
        return out

    def __iter__(self) -> Generator['el', None, None]:
        from ..iterators import xml_iter
        node: xmlFragment = (self.fragment
                             if self.__iter_xpath__ is None
                             else self.fragment.xpath(self.__iter_xpath__))
        for elt in xml_iter(node,
                            self.__iter_name__ if self.__iter_name__ else self.__type__):
            yield elt

    def simplify(self, options: Dict[str, str]) -> 'el': # pylint: disable=unused-argument
        """
        Join the next element to the current one
        """
        return self

    def append(self, x: 'el') -> None: # pylint: disable=no-self-use
        """
        Join the next element to the current one
        """
        raise IncompatibleTypeError


def number_value(props, name):
    node = props.find(qn("w:" + name))
    if node is None:
        return None
    try:
        return int(node.get(qn("w:val")))
    except (TypeError, ValueError):
        warn(f"Invalid numbering property: {name}")
        return None


class container(el):
    """
    Represents an object that can contain other objects
    """

    def to_json(self,
            doc,
            options: Dict[str, str],
            super_iter: Optional[Iterator] = None) -> Dict[str, Any]:
        """Coerce a container object to JSON
        """
        out: Dict[str, Any] = super(container, self,).to_json(doc, options, super_iter)
        out.update({
                "TYPE": self.__type__,
                "VALUE": [ elt.to_json(doc, options) for elt in self],
                })
        return out
