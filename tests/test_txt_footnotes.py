from officeport.model import Document, Inline, Paragraph
from officeport.html import Writer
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


def test_a_notes_own_number_is_not_written_twice():
    """Word keeps the number at the start of the note as well."""
    body = para(Inline("t", "Sales"), Inline("fn", "4", data="a"), Inline("fn", "*", data="b"))
    doc = Document(blocks=[body], footnotes={
        "a": [para(Inline("t", "4"), Inline("t", " Source A")), para(Inline("t", "4 more"))],
        "b": [para(Inline("t", "* Own"))],
    })
    assert text(doc) == "Sales[1][2]\n[1] Source A\n4 more\n[2] Own\n"


def test_endnotes_are_marked_as_the_document_numbers_them():
    body = para(Inline("t", "Sales"), Inline("t", "i", data=("endnote", "7")), Inline("t", " rose"),
                Inline("t", "ii", data=("endnote", "3")))
    doc = Document(blocks=[body], endnotes=[[para(Inline("t", "i End A"))], [para(Inline("t", "End B"))]],
                   endnote_ids=["7", "3"])
    assert text(doc) == "Sales[i] rose[ii]\n[i] End A\n[ii] End B\n"


def test_a_year_at_the_start_of_a_note_is_not_its_number():
    blocks = [para(Inline("t", "1984 report"))]
    doc = Document(blocks=[para(Inline("t", "x"), Inline("fn", "1", data="a"))], footnotes={"a": blocks})
    assert text(doc) == "x[1]\n[1] 1984 report\n"
    assert Writer.strip_mark(blocks, "1")[0].items[0].text == "1984 report"
