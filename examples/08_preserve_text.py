# python -m examples.08_preserve_text input.docx
import sys
from docx import Document
from simplify_docx import simplify

options = {
    "friendly-name": False,
    "merge-consecutive-text": False,
    "ignore-empty-paragraphs": False,
    "ignore-empty-text": False,
    "remove-leading-white-space": False,
    "remove-trailing-white-space": False,
    "ignore-joiners": False,
    "dumb-quotes": False,
    "dumb-hyphens": False,
    "dumb-spaces": False,
    "special-characters-as-text": False,
    "symbol-as-text": False,
}
print(simplify(Document(sys.argv[1]), options))
