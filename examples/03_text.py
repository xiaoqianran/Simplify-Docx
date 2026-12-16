# python -m examples.03_text input.docx
import sys
from docx import Document
from simplify_docx import simplify, walk


def print_paragraph(paragraph):
    parts = []
    walk(paragraph, lambda node: parts.append(node["VALUE"]), TYPE="text")
    print("".join(parts))


walk(simplify(Document(sys.argv[1])), print_paragraph, TYPE="paragraph")
