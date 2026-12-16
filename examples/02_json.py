# python -m examples.02_json input.docx
import json
import sys
from pathlib import Path
from docx import Document
from simplify_docx import simplify

source = Path(sys.argv[1])
target = source.parent / "output" / source.with_suffix(".json").name
target.parent.mkdir(exist_ok=True)
data = simplify(Document(source))
target.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
print(target)
