from officeport.model import Document, Inline, Paragraph
from officeport.txtwrite import text


def para(*items):
    return Paragraph({}, list(items), {})


def test_footnotes_follow_reference_order():
    body = para(Inline("t", "Sales rose"), Inline("fn", data="9"),
                Inline("t", " and costs fell"), Inline("fn", data="2"))
    doc = Document(blocks=[body], footnotes={
        "2": [para(Inline("t", "Source B"))],
        "9": [para(Inline("t", "Source A"))],
    })
    assert text(doc) == "Sales rose[1] and costs fell[2]\n[1] Source A\n[2] Source B\n"


def test_repeated_reference_shares_one_note():
    mark = Inline("fn", data="a")
    doc = Document(blocks=[para(mark, mark)], footnotes={"a": [para(Inline("t", "One"))]})
    assert text(doc) == "[1][1]\n[1] One\n"
