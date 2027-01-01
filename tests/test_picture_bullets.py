"""Paragraphs of slides with a picture as their bullet: drawn from .pptx, .ppt and .odp and kept by every way of writing."""

import io
import itertools
import re
import struct
import zipfile

import pytest
from deckmake import OD, para
from deckmake import deck as pptx_deck
from deckmake import sp as shape
from PIL import Image
from pptmake import PptMake, box, cf, pf, rec, sp, text_box
from pypdfium2 import PdfDocument, raw

import officeport

RED, BLUE = (200, 30, 30), (30, 30, 200)


def png(color, size=(30, 20)) -> bytes:
    out = io.BytesIO()
    Image.new("RGB", size, color).save(out, "PNG")
    return out.getvalue()


def rel(rid: str, name: str) -> str:
    return f'<Relationship Id="{rid}" Type="{OD}/image" Target="../media/{name}"/>'


def bullet(rid: str = "rId7", size: str = "") -> str:
    return f'<a:pPr marL="342900" indent="-342900">{size}<a:buBlip><a:blip r:embed="{rid}"/></a:buBlip></a:pPr>'


def slides(path, body: str, rels: str = "", parts=None, **more) -> None:
    pptx_deck(path, [shape("Text", 50, 50, 400, 200, body, bodypr='lIns="0"', **more)], slide_rels=[rels or rel("rId7", "a.png")],
              parts=parts if parts is not None else {"ppt/media/a.png": png(RED), "ppt/media/b.png": png(BLUE, (20, 20))})


def bullets(path, tmp_path) -> tuple:
    """The small pictures on the first page, from the top: (left, bottom, width, height, colour), and its text."""
    officeport.convert(path, tmp_path / "out.pdf")
    page = PdfDocument(tmp_path / "out.pdf")[0]
    found = []
    for o in page.get_objects(max_depth=8):
        if o.type == raw.FPDF_PAGEOBJ_IMAGE:
            a, b, c, d = o.get_bounds() if hasattr(o, "get_bounds") else o.get_pos()
            r, _g, blue = o.get_bitmap().to_pil().convert("RGB").getpixel((1, 1))
            found.append((round(a, 1), round(b, 1), round(c - a, 1), round(d - b, 1), "red" if r > blue else "blue"))
    text = page.get_textpage()
    said = text.get_text_range().split()
    return sorted(found, key=lambda f: -f[1]), said, [round(text.get_charbox(i)[1], 1) for i in range(text.count_chars())]


def test_a_picture_stands_on_the_line_as_powerpoint_draws_it(tmp_path):
    slides(tmp_path / "a.pptx", para("Hill", 'sz="2000"', bullet()) + para("Lake", 'sz="1000"', bullet()))
    (one, two), said, feet = bullets(tmp_path / "a.pptx", tmp_path)
    assert said == ["Hill", "Lake"]  # no dot beside it
    assert one[2:] == (21.0, 14.0, "red") and two[2:] == (10.5, 7.0, "red")  # 0.7 of the text's size, in its own shape
    assert one[0] == 50.0 and abs(one[1] - feet[0]) < 0.4  # at the bullet's place, its foot where the letters' feet are


@pytest.mark.parametrize(("size", "high"), [('<a:buSzPct val="50000"/>', 7.0), ('<a:buSzPts val="3000"/>', 21.0)])
def test_the_bullets_own_size_counts(tmp_path, size, high):
    slides(tmp_path / "a.pptx", para("Hill", 'sz="2000"', bullet(size=size)))
    assert bullets(tmp_path / "a.pptx", tmp_path)[0][0][3] == high


def test_a_large_picture_doesnt_move_the_lines(tmp_path):
    def feet(size):
        slides(tmp_path / "a.pptx", para("Hill", 'sz="2000"', bullet(size=size)) + para("Hill", 'sz="2000"', bullet()))
        return [b[1] for b in bullets(tmp_path / "a.pptx", tmp_path)[0]]
    assert feet('<a:buSzPct val="100000"/>') == feet('<a:buSzPct val="130000"/>')


def test_a_line_with_a_picture_is_as_high_as_its_largest_text(tmp_path):
    feet = []
    for ppr in (bullet(), bullet().replace(bullet()[bullet().index("<a:buBlip"):], '<a:buChar char="-"/></a:pPr>')):
        slides(tmp_path / "a.pptx", para("H", 'sz="4000"', ppr).replace("</a:p>", '<a:r><a:rPr sz="1000"/><a:t>ill</a:t></a:r></a:p>') + para("Lake"))
        feet.append(bullets(tmp_path / "a.pptx", tmp_path)[2][-4:])
    assert feet[0] == feet[1]


def test_the_masters_picture_is_found_in_the_masters_own_files(tmp_path):
    """The same relationship name means another picture in the slide."""
    level = bullet().replace("a:pPr", "a:lvl1pPr").replace("</a:lvl1pPr>", '<a:defRPr sz="2000"/></a:lvl1pPr>')
    ph = '<p:ph type="body" idx="1"/>'
    pptx_deck(tmp_path / "a.pptx", [shape("Body", 50, 50, 400, 200, para("Hill") + para("Lake", ppr=bullet()), ph=ph, bodypr='lIns="0"')],
              master_tree=shape("Body", 50, 50, 400, 200, para("x"), ph=ph, lst=level), slide_rels=[rel("rId7", "a.png")],
              parts={"ppt/media/a.png": png(RED), "ppt/media/b.png": png(BLUE)})
    with zipfile.ZipFile(tmp_path / "a.pptx") as z:
        files = {n: z.read(n) for n in z.namelist()}
    name = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    files[name] = files[name].replace(b"</Relationships>", rel("rId7", "b.png").encode() + b"</Relationships>")
    with zipfile.ZipFile(tmp_path / "a.pptx", "w") as z:
        for n, data in files.items():
            z.writestr(n, data)
    assert [b[4] for b in bullets(tmp_path / "a.pptx", tmp_path)[0]] == ["blue", "red"]


@pytest.mark.parametrize("parts", [{}, {"ppt/media/a.png": b"not a picture"}])
def test_a_picture_that_cant_be_read_is_a_dot(tmp_path, parts):
    slides(tmp_path / "a.pptx", para("Hill", ppr=bullet()), parts=parts)
    found, said, _feet = bullets(tmp_path / "a.pptx", tmp_path)
    assert not found and said == ["•", "Hill"]


def ppt(path, refs, blips) -> None:
    """A .ppt text box, a paragraph for each of `refs`: which of the document's bullet pictures it has, or None."""
    d = PptMake()
    words = ["Hill", "Lake", "Wood"][:len(refs)]
    runs = b"".join(struct.pack("<I", 0 if r is None else 0x800000) + (b"" if r is None else struct.pack("<H", r)) + bytes(8) for r in refs)

    def tagged(*records):
        return box(0x1388, box(0x138A, rec(0x0FBA, "___PPT9".encode("utf-16-le")), rec(0x138B, b"".join(records))))
    text = "\r".join(words)
    made = text_box(text, pfs=[(len(text) + 1, 0, pf(0x1 | 0x80 | 0x100 | 0x400, struct.pack("<HHhh", 1, 0x2022, 288, 0)))],
                    cfs=[(len(w) + 1, cf(0x3C00, struct.pack("<H", k << 10))) for k, w in enumerate(words)])
    d.slide([sp(202, (300, 300, 5000, 4000), text=made, click=tagged(rec(0x0FAC, runs)))])
    d.tags = tagged(box(0x07F8, *(rec(0x07F9, b"\x06\x06" + rec(0xF01E, bytes(17) + data, inst=0x6E0), inst=k)
                                  for k, data in enumerate(blips))))
    d.write(path)


def test_a_ppt_files_picture_bullets(tmp_path):
    ppt(tmp_path / "a.ppt", [1, 0, None], [png(RED), png(BLUE)])
    found, said, _feet = bullets(tmp_path / "a.ppt", tmp_path)
    assert [b[4] for b in found] == ["blue", "red"] and said == ["Hill", "Lake", "•", "Wood"]


def test_a_ppt_bullet_that_names_no_picture_is_a_dot(tmp_path):
    ppt(tmp_path / "a.ppt", [0xFFFF, 5, 0], [png(RED)])
    found, said, _feet = bullets(tmp_path / "a.ppt", tmp_path)
    assert [b[4] for b in found] == ["red"] and said == ["•", "Hill", "•", "Lake", "Wood"]


@pytest.mark.parametrize("way", [("a.pptx", "b.odp"), ("a.pptx", "b.odp", "c.pptx"), ("a.ppt", "b.pptx"), ("a.ppt", "b.odp")])
def test_every_way_of_writing_keeps_them(tmp_path, way):
    if way[0] == "a.ppt":
        ppt(tmp_path / "a.ppt", [1, 0], [png(RED), png(BLUE)])
    else:
        rels = rel("rId7", "a.png") + rel("rId8", "b.png")
        slides(tmp_path / "a.pptx", para("Hill", 'sz="2000"', bullet("rId8", '<a:buSzPct val="80000"/>')) + para("Lake", 'sz="2000"', bullet()), rels)
    before = bullets(tmp_path / way[0], tmp_path)
    for a, b in itertools.pairwise(way):
        officeport.write_slides(tmp_path / a, tmp_path / b)
    after = bullets(tmp_path / way[-1], tmp_path)
    assert after[1] == before[1] and len(after[0]) == 2
    for a, b in zip(after[0], before[0]):
        assert a[4] == b[4] and all(abs(x - y) <= 0.3 for x, y in zip(a[:4], b[:4])), (a, b)
    if way[-1] == "b.odp":
        with zipfile.ZipFile(tmp_path / "b.odp") as z:
            assert len(re.findall("<text:list-level-style-image ", z.read("content.xml").decode())) == 2
            sizes = re.findall(r'fo:width="([\d.]+)pt" fo:height="([\d.]+)pt"[^>]*vertical-pos', z.read("content.xml").decode())
        assert len(sizes) == 2
        for (w, h), drawn in zip(sizes, before[0], strict=True):
            assert abs(float(w) - drawn[2]) < 0.1 and abs(float(h) - drawn[3]) < 0.1
