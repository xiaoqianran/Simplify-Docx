"""
A utility function for walking a simplified document
"""
from inspect import signature


def walk(document, fun, TYPE="document", no_iter=None):
    """
    Walk an document tree and apply a function to matching nodes

    :param document: Simplified Docx element to walk
    :type document:object
    :param fun: A function to apply at each node in the document. If ``fun``
            takes just one parameter, it is passed the current element,
            otherwise it is passed the current element, the containing element,
            and the position of the current element within the containing
            element which is an integer in the current element is contained in
            an array of ``VALUE``s and ``None`` if the current element is the
            parent's ``VALUE``.
    :type fun: Callable
    :param TYPE: The node ``TYPE``s at which to apply the function ``fun``
    :type TYPE: str
    :param no_iter: Optional. A list of elmenet ``TYPE``s into which the walker
            should refrain from walking into. For example, setting
            ``no_iter=["paragraph"]`` would prevent the walker from traversing
            children (``VALUE``s) paragraph nodes.
    :type no_iter: Sequence[str]

    :return: ``None``
    :return type: None
    """
    _sig = signature(fun)
    _params = _sig.parameters

    has_multiple_parameters = len(_params) > 1 or any(
        param.kind in (param.VAR_KEYWORD, param.VAR_POSITIONAL)
        for param in _params.values()
    )

    stack = [(document, None, None)]
    while stack:
        current, parent, index = stack.pop()
        if TYPE is None or current.get("TYPE") == TYPE:
            out = fun(current, parent, index) if has_multiple_parameters else fun(current)
            if out is not None:
                return out
        if no_iter and current.get("TYPE") in no_iter:
            continue
        val = current.get("VALUE")
        if isinstance(val, dict) and "TYPE" in val:
            stack.append((val, current, None))
        elif isinstance(val, list):
            for i in reversed(range(len(val))):
                if isinstance(val[i], dict) and "TYPE" in val[i]:
                    stack.append((val[i], val, i))
