# python -m examples.01_basic input.docx
import sys
from docx import Document
from simplify_docx import simplify

doc = Document(sys.argv[1])
print(simplify(doc))
