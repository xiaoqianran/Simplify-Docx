"""Read legacy Word fields directly from namespaced OOXML."""

from warnings import warn

from docx.oxml.ns import qn

from .base import el


def _value(node, name, kind=str):
    child = node.find(qn("w:" + name))
    if child is None:
        return None
    raw = child.get(qn("w:val"))
    if kind is bool:
        return raw not in ("0", "false", "off")
    if kind is int:
        try:
            return int(raw)
        except (TypeError, ValueError):
            warn(f"Invalid {name} value: {raw!r}")
            return None
    return raw


class _Properties(el):
    fields = {}

    def __init__(self, node):
        super().__init__(node)
        self.props = {key: _value(node, key, kind) for key, kind in self.fields.items()}

    def to_json(self, doc, options, super_iter=None):
        return {
            "TYPE": self.__type__,
            **{k: v for k, v in self.props.items() if v is not None},
        }


class checkBox(_Properties):
    __type__ = "CT_FFCheckBox"
    fields = {"default": bool, "checked": bool}


class ddList(_Properties):
    __type__ = "CT_FFDDList"
    fields = {"default": int, "result": int}

    def to_json(self, doc, options, super_iter=None):
        out = super().to_json(doc, options)
        entries = [
            e.get(qn("w:val"), "") for e in self.fragment.findall(qn("w:listEntry"))
        ]
        if options.get("trim-dropdown-options", True):
            entries = [entry.strip() for entry in entries]
        out["listEntry_lst"] = entries
        return out


class textInput(_Properties):
    __type__ = "CT_FFTextInput"
    fields = {"default": str, "type": str, "format": str}


class ffData(_Properties):
    __type__ = "CT_FFData"
    fields = {
        "name": str,
        "label": int,
        "tabIndex": int,
        "enabled": bool,
        "calcOnExit": bool,
        "entryMacro": str,
        "exitMacro": str,
        "helpText": str,
        "statusText": str,
    }

    def to_json(self, doc, options, super_iter=None):
        out = super().to_json(doc, options)
        for key, cls in (
            ("checkBox", checkBox),
            ("ddList", ddList),
            ("textInput", textInput),
        ):
            node = self.fragment.find(qn("w:" + key))
            if node is not None:
                out[key] = cls(node).to_json(doc, options)
        return out


class fldChar(el):
    __type__ = "fldChar"

    def __init__(self, node):
        super().__init__(node)
        self.marker = node.get(qn("w:fldCharType"))
        self.fieldCodes = []
        self.fieldResults = []
        self.target = self.fieldCodes

    def to_json(self, doc, options, super_iter=None):
        from .paragraph import merge_run_contents

        results = merge_run_contents(
            [e.to_json(doc, options) for e in self.fieldResults], options
        )
        data = self.fragment.find(qn("w:ffData"))
        meta = ffData(data).to_json(doc, options) if data is not None else {}
        out = {k: meta[k] for k in ("name", "label") if k in meta}
        if "checkBox" in meta:
            kind = "Checkbox"
            props = meta["checkBox"]
            value = props.get("checked")
            if value is None and options.get("use-checkbox-default", True):
                value = props.get("default")
        elif "ddList" in meta:
            kind = "DropDown"
            props = meta["ddList"]
            entries = props["listEntry_lst"]
            index = props.get("result", props.get("default", 0))
            value = entries[index] if 0 <= index < len(entries) else None
            if entries and value is None:
                warn("Dropdown index out of range")
            out["options"] = entries
            if "result" in props:
                out["result"] = props["result"]
        elif "textInput" in meta:
            kind = "TextInput"
            props = meta["textInput"]
            value = (
                "".join(e["VALUE"] for e in results)
                if all(e["TYPE"] == "CT_Text" for e in results)
                else results
            )
        else:
            kind, props, value = "generic-field", {}, results
        if "default" in props:
            out["default"] = props["default"]
        key = kind.lower()
        if options.get(key + "-as-text", False):
            return {"TYPE": "CT_Text", "VALUE": f"[{kind}:{value}]"}
        out.update(TYPE=kind, VALUE=value)
        simple = (
            "flatten-generic-field" if kind == "generic-field" else "simplify-" + key
        )
        if not options.get(simple, True):
            out.update(
                fldCharType=self.marker,
                ffData=meta or None,
                fieldResults=results,
                fieldCodes=[e.to_json(doc, options) for e in self.fieldCodes],
            )
            for attr in ("dirty", "fldLock"):
                flag = self.fragment.get(qn("w:" + attr))
                if flag is not None:
                    out[attr] = flag not in ("0", "false", "off")
        return out
