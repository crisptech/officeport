"""Making a PDF loads what that needs and no more: the imports were half the time of a small document."""

import subprocess
import sys
from xml.sax import saxutils

import pytest

from officeport import common

HEAVY = ("urllib.request", "http.client", "officeport.html", "officeport.odtwrite", "officeport.odpwrite", "officeport.docxwrite",
         "officeport.sheet", "bookport.book", "bookport.registry")


def loaded(code: str) -> set:
    out = subprocess.run([sys.executable, "-c", f"import sys; sys.path[:] = {sys.path!r}\n{code}\nprint(*sys.modules)"],
                         capture_output=True, text=True, check=True).stdout
    return set(out.split())


def test_the_way_to_a_pdf_loads_no_writer_and_no_http_client():
    there = loaded("import officeport.docx, officeport.layout, officeport.pdf")
    assert "officeport.pdf" in there and not there.intersection(HEAVY)
    assert set(HEAVY) <= loaded("import officeport.html, officeport.docxwrite, officeport.odpwrite, bookport, urllib.request\n"
                                "import officeport.odtwrite\nbookport.Book, bookport.read")  # the names are real


@pytest.mark.parametrize("text", ["", "a < b & c > d", 'say "yes"', "it's", "both ' and \"", "line\nend\r\ttab", "&amp;"])
def test_markup_is_escaped_as_the_standard_library_does(text):
    assert common.escape(text) == saxutils.escape(text) and common.quoteattr(text) == saxutils.quoteattr(text)
