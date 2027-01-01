"""What an .odt leaves for its reader to know: indents of zero, whose indent counts in a list, line numbers that are on
unless they are off, and the width of marks that Latin and East Asian fonts both have."""

import zipfile

import pytest
from test_m16c2 import paragraphs, text, write_odt

from officeport import layout, odt, write_document


def levels(name: str, align: str) -> str:
    return (f'<text:list-style style:name="{name}"><text:list-level-style-number text:level="1" style:num-format="1">'
            '<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
            f'<style:list-level-label-alignment text:label-followed-by="listtab" {align}/></style:list-level-properties>'
            '</text:list-level-style-number></text:list-style>')


def style(name: str, parent: str = "", list_name: str | None = None, props: str = "") -> str:
    return (f'<style:style style:name="{name}" style:family="paragraph"'
            + (f' style:parent-style-name="{parent}"' if parent else "")
            + (f' style:list-style-name="{list_name}"' if list_name else "")
            + f'><style:paragraph-properties {props}/></style:style>')


OWN = 'fo:margin-left="1in" fo:text-indent="-0.25in"'


@pytest.mark.parametrize(("common", "own", "align", "indents"), [
    # the paragraph brings the list: its level's indents stand over the style's, and one left out is zero
    (style("Base", props=OWN), style("P", "Base", "L"), "", (0.0, 0.0)),
    (style("Base", props=OWN), style("P", "Base", "L"), 'fo:margin-left="0.5in"', (36.0, 0.0)),
    # it brings the list and says its own indent
    (style("Base", props=OWN), style("P", "Base", "L", 'fo:margin-left="2in" fo:text-indent="0in"'), "", (144.0, 0.0)),
    # a named style brings both: its own indent stands over the level's, also through a style based on it
    (style("Base", "", "L", OWN), style("P", "Base"), 'fo:margin-left="0.5in"', (72.0, -18.0)),
    # a style under the one with the indent brings the list
    (style("Top", props=OWN) + style("Base", "Top", "L"), style("P", "Base"), 'fo:margin-left="0.5in"', (36.0, 0.0)),
    # no style brings it, only the list around the paragraph: the paragraph's own style counts, a named one doesn't
    (style("Base", props=OWN), style("P", "Base"), 'fo:margin-left="0.5in"', (36.0, 0.0)),
    (style("Base"), style("P", "Base", props=OWN), 'fo:margin-left="0.5in"', (72.0, -18.0)),
    (style("P", props=OWN), "", 'fo:margin-left="0.5in"', (36.0, 0.0)),
])
def test_whose_indent_counts_in_a_list(tmp_path, common, own, align, indents):
    body = '<text:list text:style-name="L"><text:list-item><text:p text:style-name="P">one</text:p></text:list-item></text:list>'
    p = paragraphs(odt.read(write_odt(tmp_path / "a.odt", body, auto=own, styles=common, lists=levels("L", align))))[0]
    assert p.label.text == "1" and (p.pp.get("ind_left", 0.0), p.pp.get("ind_first", 0.0)) == indents


@pytest.mark.parametrize(("words", "numbers"), [
    ('text:increment="1"', (1, 18.0, "continuous")), ('text:number-lines="true" text:increment="5"', (5, 18.0, "continuous")),
    ('text:number-lines="false" text:increment="1"', None), (None, None)])
def test_lines_are_numbered_unless_the_file_says_not(tmp_path, words, numbers):
    setting = f'<text:linenumbering-configuration text:offset="0.25in" {words}/>' if words else ""
    doc = odt.read(write_odt(tmp_path / "a.odt", "<text:p>one</text:p>", styles=setting))
    assert doc.final_section.line_numbers == numbers
    left = [op for op in layout.layout(doc)[0][0]["ops"] if op[0] == "T" and op[1] < 72.0]
    assert bool(left) is bool(numbers and numbers[0] == 1)


def test_marks_are_wide_in_a_paragraph_of_east_asian_text_alone(tmp_path):
    han = "字" * 6
    body = (f"<text:p>{han}“{han}”3·23…<text:a xlink:href=\"http://a.example/\">{han}”</text:a></text:p>"
            "<text:p>Latin “letters” and one 字</text:p><text:p>“letters”</text:p>"
            "<text:p>字“2024”: 1, 2, 3, 4, 5, 6, 7</text:p>")
    doc = odt.read(write_odt(tmp_path / "a.odt", body))
    first, second, third, digits = paragraphs(doc)
    wide = [(i.text, i.link is not None) for i in first.items if i.rp.get("hint") == "eastAsia"]
    assert wide == [("“", False), ("”", False), ("·", False), ("…", False), ("”", True)]
    assert text(first) == f"{han}“{han}”3·23…{han}”"
    assert [i.text for i in digits.items if i.rp.get("hint")] == ["“", "”"]  # digits belong to neither
    assert not any(i.rp.get("hint") for p in (second, third) for i in p.items)
    write_document(tmp_path / "a.odt", tmp_path / "b.docx")  # and Word is told
    assert zipfile.ZipFile(tmp_path / "b.docx").read("word/document.xml").decode().count('w:hint="eastAsia"') >= 5
