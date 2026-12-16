# python -m examples.10_batch ./docs --recursive
import argparse
import json
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from simplify_docx import simplify

parser = argparse.ArgumentParser()
parser.add_argument("folder", type=Path)
parser.add_argument("--recursive", action="store_true")
args = parser.parse_args()
root = args.folder
if not root.is_dir():
    parser.error("请提供有效目录")

output = root / "output"
for source in root.glob("**/*" if args.recursive else "*"):
    if output in source.parents or source.name.startswith("~$"):
        continue
    if source.suffix.lower() != ".docx" or not source.is_file():
        continue
    target = output / source.relative_to(root).with_suffix(".json")
    try:
        result = simplify(Document(source))
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(target)
    except (OSError, BadZipFile, PackageNotFoundError, ValueError, KeyError) as exc:
        print("处理失败", source, exc)
