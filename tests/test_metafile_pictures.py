"""Windows metafile pictures (WMF, EMF) that Pillow can't open are drawn in vector through bookport.metafile as
form XObjects, not shown as empty boxes: the plain WMF (no placeable header) that LibreOffice's RTF holds, and the
same gzipped. Each WMF here is built in code: a red rectangle filling its window."""

from __future__ import annotations

import gzip
import struct

import pytest
from test_m16c2 import write_rtf

import officeport
from officeport.pdf import PdfOut

BOXES = "pictures in a format that is not drawn (shown as boxes)"


def _rec(function: int, *params: int) -> bytes:
    return struct.pack("<IH", 3 + len(params), function) + struct.pack(f"<{len(params)}h", *params)


def red_wmf(size: int = 1000) -> bytes:
    """A plain WMF (METAHEADER, no placeable header): window 0..size, a solid red brush, one rectangle over it all."""
    body = (_rec(0x020B, 0, 0) + _rec(0x020C, size, size)  # SETWINDOWORG, SETWINDOWEXT (y, x)
            + struct.pack("<IHHIH", 7, 0x02FC, 0, 0x000000FF, 0)  # CREATEBRUSHINDIRECT: BS_SOLID, red COLORREF
            + _rec(0x012D, 0)  # SELECTOBJECT 0
            + _rec(0x0106, 5)  # SETPOLYFILLMODE (harmless)
            + _rec(0x041B, size, size, 0, 0)  # RECTANGLE bottom, right, top, left
            + _rec(0x0000))  # EOF
    words = (18 + len(body)) // 2
    head = struct.pack("<HHHIHIH", 1, 9, 0x0300, words, 1, 7, 0)
    return head + body


def _red_pixels(pdf_path) -> int:
    pdfium = pytest.importorskip("pypdfium2")
    img = pdfium.PdfDocument(str(pdf_path))[0].render(scale=1).to_pil().convert("RGB")
    px = img.tobytes()
    return sum(1 for i in range(0, len(px), 3) if px[i] > 200 and px[i + 1] < 60 and px[i + 2] < 60)


def test_a_plain_wmf_in_rtf_is_drawn_in_vector_not_boxed(tmp_path):
    body = r"\pard {\pict\wmetafile8\picw1000\pich1000\picwgoal1440\pichgoal1440 " + red_wmf().hex() + r"}\par"
    src = write_rtf(tmp_path / "a.rtf", body)
    report = officeport.convert(src, tmp_path / "a.pdf")
    assert BOXES not in report["unsupported"]
    data = (tmp_path / "a.pdf").read_bytes()
    assert b"/Form" in data
    # 1 x 1 inch at 72 dpi: 5,184 pixels, nearly all red (a box would be light grey)
    assert 4500 < _red_pixels(tmp_path / "a.pdf") < 5600


def test_a_gzipped_metafile_is_drawn_and_sized_by_its_frame():
    out = PdfOut(blobs={"a.wmz": gzip.compress(red_wmf(2000))})
    name = out.image("a.wmz")
    assert name is not None and name in out.form_size
    w, h = out.form_size[name]
    assert w > 0 and h > 0 and abs(w - h) < 0.01
    assert BOXES not in out.notes


def test_a_damaged_metafile_is_still_a_box_and_the_file_opens(tmp_path):
    broken = red_wmf()[:18] + struct.pack("<IH", 0x7FFFFFFF, 0x041B) + b"\x00" * 6
    body = r"\pard {\pict\wmetafile8\picw10\pich10\picwgoal720\pichgoal720 " + broken.hex() + r"}\par after\par"
    src = write_rtf(tmp_path / "a.rtf", body)
    report = officeport.convert(src, tmp_path / "a.pdf")
    assert report["pages"] == 1
    pdfium = pytest.importorskip("pypdfium2")
    assert "after" in pdfium.PdfDocument(str(tmp_path / "a.pdf"))[0].get_textpage().get_text_range()


def red_emf() -> bytes:
    """An EMF (100 x 100 device pixels over 100 x 100 mm): a red brush, no pen, one rectangle over it all."""
    def rec(kind: int, payload: bytes = b"") -> bytes:
        return struct.pack("<II", kind, 8 + len(payload)) + payload
    records = [rec(39, struct.pack("<IIII", 1, 0, 0x000000FF, 0)), rec(37, struct.pack("<I", 1)),
               rec(37, struct.pack("<I", 0x80000008)), rec(43, struct.pack("<4i", 0, 0, 100, 100))]
    body = b"".join(records) + rec(14, struct.pack("<III", 0, 16, 20))
    head = struct.pack("<II4i4iIIIIHHIII2i2i", 1, 88, 0, 0, 99, 99, 0, 0, 10000, 10000, 0x464D4520,
                       0x10000, 0, 0, 16, 0, 0, 0, 0, 100, 100, 100, 100)
    data = bytearray(head + body)
    struct.pack_into("<II", data, 48, len(data), 2 + len(records))
    return bytes(data)


def test_an_emf_is_vector_even_where_pillow_could_draw_it():
    """On Windows Pillow draws EMF through GDI as a bitmap; bookport's vector drawing comes first, so the picture is
    a form XObject (sharp at any zoom, the same on every system) and still red where it should be."""
    out = PdfOut(blobs={"a.emf": red_emf()})
    name = out.image("a.emf")
    assert name is not None and name in out.form_size
    w, h = out.form_size[name]
    assert abs(w - h) < 0.01 and 270 < w < 290  # 100 mm is 283.5 points
    assert BOXES not in out.notes


def test_not_a_picture_at_all_is_a_box():
    out = PdfOut(blobs={"x.bin": b"not a picture"})
    assert out.image("x.bin") is None and out.notes[BOXES] == 1


def text_emf(words: str = "CHART") -> bytes:
    """An EMF (100 x 100 device pixels over 100 x 100 mm) with one line of Arial text at (10, 50)."""
    def rec(kind: int, payload: bytes = b"") -> bytes:
        payload += b"\0" * (-len(payload) % 4)
        return struct.pack("<II", kind, 8 + len(payload)) + payload
    face = "Arial".encode("utf-16-le").ljust(64, b"\0")
    chars = words.encode("utf-16-le")
    chars += b"\0" * (-len(chars) % 4)
    records = [rec(82, struct.pack("<I5i8B", 1, -10, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0) + face),
               rec(37, struct.pack("<I", 1)),
               rec(84, struct.pack("<4iIff", 0, 0, -1, -1, 1, 0, 0)
                   + struct.pack("<2iIII4iI", 10, 50, len(words), 76, 0, 0, 0, -1, -1, 0) + chars)]
    body = b"".join(records) + rec(14, struct.pack("<III", 0, 16, 20))
    head = struct.pack("<II4i4iIIIIHHIII2i2i", 1, 88, 0, 0, 99, 99, 0, 0, 10000, 10000, 0x464D4520,
                       0x10000, 0, 0, 16, 0, 0, 0, 0, 100, 100, 100, 100)
    data = bytearray(head + body)
    struct.pack_into("<II", data, 48, len(data), 2 + len(records))
    return bytes(data)


PICTURE = ("I", 100.0, 50.0, 141.75, 141.75, "a.emf")  # half size: the text's 10 mm in lands 14.17 pt in


@pytest.mark.parametrize(("ops", "left_at"), [
    ([PICTURE], 114.17),  # placed on the page
    ([("X+", 1.0, 0.0, 0.0, 1.0, 40.0, 25.0), PICTURE, ("X-",)], 154.17),  # moved by a group
    ([("X+", 0.8, 0.0, 0.0, 0.8, 10.0, 5.0), ("X+", 1.0, 0.0, 0.0, 1.0, 20.0, 30.0), PICTURE, ("X-",), ("X-",)],
     0.8 * (114.17 + 20) + 10),  # scaled, then moved again
    ([("X+", 1.0, 0.0, 0.0, 1.0, 40.0, 25.0), ("X-",), PICTURE], 114.17),  # after a group has closed
])
def test_metafile_text_is_found_where_it_is_drawn(tmp_path, ops, left_at):
    """bookport keeps metafile text searchable with /ActualText spans; PDFium (Chrome, Edge) then reports that text
    in the form's own space, ignoring the cm that places the form and any group transform around it. The placement
    goes in the form's own /Matrix, so search and copy find the words where they are drawn: the word is drawn where
    the picture puts it (MuPDF), and PDFium's first letter sits there too."""
    pdfium = pytest.importorskip("pypdfium2")
    pymupdf = pytest.importorskip("pymupdf")
    out = PdfOut(blobs={"a.emf": text_emf()})
    data = out.write([{"width": 600.0, "height": 400.0, "ops": ops}])
    page = pymupdf.open(stream=data, filetype="pdf")[0]
    words = page.get_text("words")
    assert [w[4] for w in words] == ["CHART"]
    x0, top, _x1, bottom = words[0][:4]
    assert abs(x0 - left_at) < 1, (x0, left_at)
    tp = pdfium.PdfDocument(data)[0].get_textpage()
    assert tp.get_text_range().strip() == "CHART"
    left, low, _right, high = tp.get_charbox(0)
    assert abs(left - x0) < 3, (left, x0)
    assert abs((400 - (low + high) / 2) - (top + bottom) / 2) < 3, (low, high, top, bottom)


# --- colour effects on a metafile picture: recoloured in vector -----------------------------------------------------

@pytest.mark.parametrize(("effect", "expect"), [
    ("", (255, 0, 0)),
    ("<a:grayscl/>", (76, 76, 76)),  # red in ITU-R 601 grey
    ('<a:biLevel thresh="75000"/>', (0, 0, 0)),  # grey 76 is under the threshold
    ('<a:biLevel thresh="25000"/>', (255, 255, 255)),
])
def test_a_metafile_picture_takes_its_colour_effect_and_stays_vector(tmp_path, effect, expect):
    pdfium = pytest.importorskip("pypdfium2")
    from deckmake import deck
    from test_slides import PIC_RELS, picture
    src = deck(tmp_path / "d.pptx", [picture(effect)], slide_rels=[PIC_RELS.replace("a.png", "a.emf")],
               parts={"ppt/media/a.emf": red_emf()})
    report = officeport.convert(src, tmp_path / "d.pdf")
    page = pdfium.PdfDocument(str(tmp_path / "d.pdf"))[0]
    assert page.render(scale=1).to_pil().convert("RGB").getpixel((150, 50)) == expect
    assert not any("drawn as they are" in k for k in report["unsupported"])
    raw = (tmp_path / "d.pdf").read_bytes()
    assert b"/Subtype /Form" in raw or b"/Subtype/Form" in raw  # still a vector drawing, not a bitmap


def test_the_drawing_and_bitmap_recolour_agree_on_every_effect():
    import io

    from PIL import Image

    from officeport import pdf
    for fx in ((("gray",),), (("bilevel", 0.5),), (("duotone", "112233", "DDEEFF"),), (("lum", 0.7, -0.7),),
               (("lum", -0.3, 0.4),), (("gray",), ("lum", 0.2, 0.0))):
        for c in ((249, 161, 27), (0, 128, 255), (12, 200, 90), (255, 255, 255), (0, 0, 0)):
            data = io.BytesIO()
            Image.new("RGB", (1, 1), c).save(data, "PNG")
            with Image.open(io.BytesIO(pdf._recolored(data.getvalue(), fx))) as im:
                assert im.convert("RGB").getpixel((0, 0)) == pdf._effect_rgb(c, fx), (fx, c)


def test_the_drawing_recolour_leaves_text_alone_and_turns_cmyk_into_rgb():
    from officeport import pdf
    out = pdf._recolor_stream(b"q 1 0 0 rg 0 0 1 RG 0.5 g (1 0 0 rg) Tj 0 1 1 0 k /GS1 gs 2 w Q", (("gray",),))
    assert out == b"q 0.298 0.298 0.298 rg 0.1137 0.1137 0.1137 RG 0.502 0.502 0.502 rg (1 0 0 rg) Tj " \
                  b"0.298 0.298 0.298 rg /GS1 gs 2 w Q"
