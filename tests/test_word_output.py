"""Word files must follow the element order Word expects and fit the page."""

import io

from docx import Document
from docx.oxml.ns import qn

import main
from extractor.schemas import MergedDocumentPayload, ProseBlock


def build(blocks):
    payload = MergedDocumentPayload(output_format="word", filename="t", pages_processed=1, pages=[blocks])
    return Document(io.BytesIO(main.build_word(payload).getvalue()))


def split(left="L", right="R"):
    return ProseBlock(kind="split_row", left_text=left, right_text=right)


TABLE = ProseBlock(kind="table", table_headers=["A", "B"], table_rows=[["1", "2"]])


def children(el):
    return [c.tag.split("}")[1] for c in el]


def test_table_borders_follow_the_schema_order():
    tbl_pr = build([split()]).tables[0]._tbl.tblPr
    names = children(tbl_pr)
    assert names.index("tblW") < names.index("tblBorders")
    assert all(n in ("tblStyle", "tblW", "jc", "tblBorders", "tblLayout", "tblLook") for n in names)
    assert names.index("tblBorders") < names.index("tblLayout")


def test_header_shading_is_valid_and_ordered():
    cell = build([TABLE]).tables[0].cell(0, 0)
    tc_pr = cell._tc.tcPr
    shd = tc_pr.find(qn("w:shd"))
    assert shd.get(qn("w:val")) == "clear"
    names = children(tc_pr)
    assert names.index("shd") < names.index("tcMar")


def test_consecutive_split_rows_share_one_table():
    doc = build([split("a", "b"), split("c", "d"), split("e", "f")])
    assert len(doc.tables) == 1
    assert [[c.text for c in r.cells] for r in doc.tables[0].rows] == [["a", "b"], ["c", "d"], ["e", "f"]]


def test_tables_are_never_back_to_back():
    doc = build([TABLE, TABLE, split(), TABLE, split(), split()])
    body = [el.tag for el in doc.element.body if el.tag != qn("w:sectPr")]
    assert all(not (a == b == qn("w:tbl")) for a, b in zip(body, body[1:]))
    assert len(doc.tables) == 5


def test_split_rows_fit_the_text_width():
    doc = build([split()])
    section = doc.sections[0]
    usable = section.page_width - section.left_margin - section.right_margin
    widths = [c.width for c in doc.tables[0].rows[0].cells]
    assert sum(widths) <= usable
