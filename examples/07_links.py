# python -m examples.07_links input.docx
import sys
from docx import Document
from simplify_docx import simplify, walk

doc = Document(sys.argv[1])


def show_link(node):
    rel = doc.part.rels.get(node.get("id"))
    target = rel.target_ref if rel else ""
    if node.get("anchor"):
        target += "#" + node["anchor"]
    parts = []
    walk(node, lambda item: parts.append(item["VALUE"]), TYPE="text")
    print("".join(parts), target)


walk(simplify(doc, {"flatten-hyperlink": False}), show_link, TYPE="hyperlink")
