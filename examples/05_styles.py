# python -m examples.05_styles input.docx
import sys
from docx import Document
from simplify_docx import simplify, walk


def show_style(node):
    style = node.get("style", {})
    if style:
        print("缩进（缇）", style.get("indent"), "编号", style.get("numPr"))
        print(node["VALUE"])


walk(simplify(Document(sys.argv[1])), show_style, TYPE="paragraph")
