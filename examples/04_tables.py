# python -m examples.04_tables input.docx
import sys
from docx import Document
from simplify_docx import simplify, walk


def print_table(table):
    print("表格", table.get("tblCaption", ""), table.get("tblDescription", ""))
    for row in table["VALUE"]:
        if row["TYPE"] != "table-row":
            continue
        values = []
        for cell in row["VALUE"]:
            parts = []
            # 嵌套表格由外层 walk 单独处理
            walk(cell, lambda n: parts.append(n["VALUE"]), TYPE="text", no_iter=["table"])
            values.append(" ".join(parts))
        print(values)


walk(simplify(Document(sys.argv[1])), print_table, TYPE="table")
