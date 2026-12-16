# python -m examples.09_upload input.docx
from io import BytesIO
from docx import Document
from simplify_docx import simplify


def parse_upload(content: bytes) -> dict:
    return simplify(Document(BytesIO(content)))


if __name__ == "__main__":
    import sys
    from pathlib import Path

    print(parse_upload(Path(sys.argv[1]).read_bytes()))
