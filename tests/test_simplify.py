"""Round-trip OOXML fixtures through the public python-docx interface."""

import json
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from unittest import TestCase

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Twips

from simplify_docx import simplify, walk


def run(text):
    return f"<w:r><w:t>{text}</w:t></w:r>"


def marker(kind, data=""):
    return f'<w:r><w:fldChar w:fldCharType="{kind}">{data}</w:fldChar></w:r>'


def field(data="", result=""):
    meta = '<w:ffData><w:name w:val="A"/>' + data + "</w:ffData>" if data else ""
    return (
        marker("begin", meta)
        + "<w:r><w:instrText>PAGE</w:instrText></w:r>"
        + marker("separate")
        + result
        + marker("end")
    )


def fixture(xml):
    doc = Document()
    body = parse_xml(f"<w:body {nsdecls('w', 'r')}><w:p>{xml}</w:p></w:body>")
    for index, paragraph in enumerate(body[:]):
        doc.element.body.insert(index, paragraph)
    buf = BytesIO()
    doc.save(buf)
    return Document(buf)


def blocks(doc, **opts):
    before = doc.element.xml
    result = simplify(doc, opts)
    json.dumps(result)
    if doc.element.xml != before:
        raise AssertionError("Source XML changed")
    return result["VALUE"][0]["VALUE"]


def inline(xml, **opts):
    return blocks(fixture(xml), **opts)[0]["VALUE"][0]


class Regression(TestCase):
    def test_wrappers(self):
        for tag, option, kind, attr in [
            ("hyperlink", "hyperlink", "hyperlink", 'r:id="A"'),
            ("fldSimple", "simpleField", "simple-field", 'w:instr="A"'),
            ("customXml", "customXml", "custom-xml", 'w:element="A"'),
            ("smartTag", "smartTag", "smart-tag", 'w:element="A"'),
        ]:
            with self.subTest(tag=tag):
                xml = f"<w:{tag} {attr}>{run('中文')}</w:{tag}>"
                self.assertEqual(inline(xml)["VALUE"], "中文")
                item = inline(xml, **{"flatten-" + option: False})
                self.assertEqual(item["TYPE"], kind)
                self.assertIn("A", item.values())
                self.assertEqual(item["VALUE"][0]["VALUE"], "中文")

    def test_spaces(self):
        self.assertEqual(
            inline(run("甲  乙　丙"), **{"flatten-inner-spaces": True})["VALUE"],
            "甲 乙 丙",
        )
        self.assertEqual(
            inline(run("甲 乙"), **{"dumb-spaces": False})["VALUE"], "甲 乙"
        )

    def test_numbering(self):
        for num in (0, 1, 99999):
            xml = f'<w:pPr><w:numPr><w:numId w:val="{num}"/></w:numPr></w:pPr>'
            style = blocks(fixture(xml + run("A")))[0]["style"]
            self.assertEqual(style["numPr"]["numId"], num)
            if num == 1:
                self.assertEqual(style["indent"]["left"], 360)

    def test_indent(self):
        doc = Document()
        doc.add_paragraph("A").paragraph_format.left_indent = Twips(720)
        self.assertEqual(blocks(doc)[0]["style"]["indent"]["left"], 720)

    def test_table(self):
        doc = Document()
        table = doc.add_table(1, 2)
        cell = table.cell(0, 0).merge(table.cell(0, 1))
        cell.add_table(1, 1).cell(0, 0).text = "嵌套"
        for tag in ["tblCaption", "tblDescription"]:
            table._tbl.tblPr.append(
                parse_xml(f'<w:{tag} {nsdecls("w")} w:val="{tag}"/>')
            )
        result = blocks(doc)[0]
        self.assertEqual(result["tblCaption"], "tblCaption")
        self.assertEqual(result["tblDescription"], "tblDescription")
        self.assertIn("嵌套", str(result))

    def test_revisions(self):
        xml = (
            '<w:moveFromRangeStart w:id="1"/>'
            + run("旧")
            + '<w:moveFromRangeEnd w:id="1"/>'
            + "<w:ins>"
            + run("新")
            + "</w:ins><w:del>"
            + run("删")
            + "</w:del>"
            + "<w:sdt><w:sdtContent>"
            + run("值")
            + "</w:sdtContent></w:sdt>"
        )
        self.assertEqual(inline(xml)["VALUE"], "新值")

    def test_nested_fields(self):
        xml = field(result=run("页") + field(result=run("2")))
        self.assertEqual(inline(xml)["VALUE"], "页2")
        item = inline(xml, **{"flatten-generic-field": False})
        self.assertEqual(item["fieldCodes"][0]["VALUE"], "PAGE")
        self.assertIsNone(item["ffData"])

    def test_checkbox(self):
        xml = field(
            '<w:checkBox><w:default w:val="1"/><w:checked w:val="0"/></w:checkBox>'
        )
        self.assertIs(inline(xml)["VALUE"], False)
        self.assertEqual(inline(xml)["name"], "A")
        self.assertEqual(
            inline(xml, **{"checkbox-as-text": True})["VALUE"], "[Checkbox:False]"
        )

    def test_dropdown(self):
        xml = field(
            '<w:ddList><w:result w:val="1"/><w:listEntry w:val="a"/><w:listEntry w:val=" b "/></w:ddList>'
        )
        self.assertEqual(inline(xml)["VALUE"], "b")
        self.assertEqual(
            inline(xml, **{"trim-dropdown-options": False})["VALUE"], " b "
        )
        with self.assertWarns(UserWarning):
            self.assertIsNone(inline(xml.replace('val="1"', 'val="9"'))["VALUE"])

    def test_input(self):
        xml = field("<w:textInput/>", run("甲") + run("乙"))
        self.assertEqual(
            inline(xml, **{"textinput-as-text": True})["VALUE"], "[TextInput:甲乙]"
        )
        self.assertEqual(
            inline(xml.replace("</w:r><w:r><w:t>乙", "</w:r></w:p><w:p><w:r><w:t>乙"))[
                "VALUE"
            ],
            "甲乙",
        )

    def test_incomplete(self):
        with self.assertWarns(UserWarning):
            self.assertEqual(
                inline(marker("begin") + marker("separate") + run("可见"))["VALUE"],
                "可见",
            )

    def test_missing_part(self):
        doc = Document()
        doc.element.body.insert(
            0, parse_xml(f'<w:altChunk {nsdecls("w", "r")} r:id="missing"/>')
        )
        self.assertEqual(blocks(doc)[0]["id"], "missing")

    def test_walk(self):
        result = simplify(
            fixture('<w:r><w:sym w:char="F001"/></w:r>'), {"symbol-as-text": False}
        )
        seen = []
        walk(result, lambda node: seen.append(node["TYPE"]), TYPE=None)
        self.assertEqual(seen, ["document", "body", "paragraph", "symbol"])

    def test_parallel(self):
        doc = fixture("<w:hyperlink>" + run("A") + "</w:hyperlink>")

        def parse(flag):
            return blocks(doc, **{"flatten-hyperlink": flag})[0]["VALUE"][0]["TYPE"]

        with ThreadPoolExecutor(4) as pool:
            self.assertEqual(
                list(pool.map(parse, [True, False] * 30)), ["text", "hyperlink"] * 30
            )

    def test_names(self):
        for key in ("friendly-name", "friendly-names"):
            self.assertEqual(inline(run("A"), **{key: False})["TYPE"], "CT_Text")

    def test_spaces_across_runs(self):
        xml = run("a ") + run(" b")
        self.assertEqual(inline(xml, **{"flatten-inner-spaces": True})["VALUE"], "a b")

    def test_invalid_number(self):
        xml = "<w:pPr><w:numPr><w:numId/></w:numPr></w:pPr>" + run("正文")
        with self.assertWarns(UserWarning):
            self.assertEqual(inline(xml)["VALUE"], "正文")

    def test_table_controls(self):
        doc = Document()
        table = doc.add_table(1, 1)
        table.cell(0, 0).text = "保留"
        for element in (table.cell(0, 0)._tc, table.rows[0]._tr, table._tbl):
            wrapper = parse_xml(f"<w:sdt {nsdecls('w')}><w:sdtContent/></w:sdt>")
            element.addprevious(wrapper)
            wrapper[0].append(element)
        self.assertIn("保留", str(blocks(doc)))

    def test_full_form(self):
        xml = field("<w:checkBox><w:default/></w:checkBox>")
        item = inline(xml, **{"simplify-checkbox": False})
        self.assertIs(item["ffData"]["checkBox"]["default"], True)
        self.assertEqual(item["fieldCodes"][0]["VALUE"], "PAGE")

    def test_missing_numbering_part(self):
        from docx.opc.constants import RELATIONSHIP_TYPE as RT

        doc = fixture(
            '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>' + run("A")
        )
        rid = next(r.rId for r in doc.part.rels.values() if r.reltype == RT.NUMBERING)
        doc.part.drop_rel(rid)
        self.assertEqual(blocks(doc)[0]["style"]["numPr"]["numId"], 1)
