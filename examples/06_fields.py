# python -m examples.06_fields input.docx
import sys
from docx import Document
from simplify_docx import simplify, walk

options = {
    "simplify-checkbox": False,
    "simplify-dropdown": False,
    "simplify-textinput": False,
    "flatten-generic-field": False,
    "flatten-simpleField": False,
}


def show_field(node):
    if node["TYPE"] in {"check-box", "drop-down", "text-input", "generic-field", "simple-field"}:
        print(node["TYPE"], node.get("name"), node.get("VALUE"), node.get("fieldCodes"))


walk(simplify(Document(sys.argv[1]), options), show_field, TYPE=None)
