# officeport

Office documents laid out as pages, for Latheport 2.0: reads a Word document (`.docx`), lays it out with fixed
pages and writes a PDF with real text. Python, on [typeport](../typeport) (fonts and text) and on the PDF writer
of bookport. No LibreOffice.

**Status: a spike on text documents.** The question it answers: can an in-house library lay out Word documents
at least as faithfully as LibreOffice does, measured against Word's own PDFs, and faster? Today: **faster, yes;
as faithful on Latin-script text documents, yes; not on Arabic, forms with columns or merged cells, and charts**
(numbers below).

## Measured

26 Word documents (439 pages) from publishers' sites, each with the PDF that Microsoft Word itself exported.
One scale for both engines (`benchmarks/scoring.py`), each scored against Word's PDF. Windows 11, i5-12600K,
LibreOffice as installed on that computer.

| measure | officeport | LibreOffice |
|---|---|---|
| documents with Word's page count | 22 of 26 | 21 of 26 |
| Word's text lines found as the same line on the same page | 78.4 % | 61.6 % |
| Word's page breaks followed by the same line | 76.0 % | 56.4 % |
| distance of matching lines from Word's, median / 95th percentile (mean over documents, points) | 18.4 / 83.8 | 9.2 / 52.7 |
| page picture similarity (SSIM over the inked parts), mean / worst quarter of pages | 0.534 / 0.381 | 0.419 / 0.295 |
| line agreement, document by document: officeport better / equal / worse | 16 / 3 / 7 | |
| time per document, fresh process, median (all 26 together) | 0.35 s (10.0 s) | 1.38 s (39.5 s) |
| installed size | 0.4 MB (officeport and typeport) | 723 MB |

Without the two Arabic documents (right-to-left text is not done), on the other 24: lines 89.0 % against 69.1 %,
page count 22 against 20 of 24, page breaks 82.8 % against 59.0 %, distance 4.2 / 54.2 against 9.9 / 53.3 points,
picture similarity 0.590 / 0.412 against 0.448 / 0.313, documents 16 / 3 / 5. LibreOffice is still closer to Word
in seven documents: the two Arabic ones, a form in three text columns (four pages here instead of one), a form
with 132 vertically merged cells, a report with 17 charts, a Chinese report whose lines break one character
early here, and a template with tables that takes nine pages here instead of six (cause not found yet).

The scale's controls hold: Word's PDF against itself is perfect, against another document's PDF it scores 0 %
of lines and 0.014 picture similarity, and a copy shifted by 3 points moves the position numbers by 3.00 points.
The full table, per document, is in `benchmarks/results/m4-word-round2.json`; the first measurement, before the
layout rules below were found (54.0 % of lines, 18 documents with Word's page count, 7 / 3 / 16), stays in
`benchmarks/results/m4-word.json`. The scale did not change between the two.

Damaged input: 2150 mutated documents through the reader, the layout and the PDF writer, 0 crashes, 0 hangs
(962 converted, 1188 refused with an error; slowest case 0.45 s).

## What works

- Reading: paragraphs and runs with style inheritance and document defaults, theme fonts, lists (numbering.xml),
  sections, headers and footers (first, even, default), footnotes, tables, fields (stored results; page number
  and page count are computed), inline pictures, the font table.
- Layout: page size and margins, headers and footers that push the text down, paragraph spacing, the three line
  spacing rules, indents, alignment and justification (with the squeezed spaces of Word 2013 and later), tabs
  with leaders, page and section breaks, widow and orphan control, keep with next, keep lines together, lists,
  paragraph borders and shading, tables (fixed grid, borders, shading, rows that split across pages, header rows
  repeated on each page), footnotes at the foot of the page, line numbers, character spacing and scale, kerning
  and ligatures where the document asks for them, small capitals, superscript and subscript.
- Floating objects: pictures, text boxes with their text and straight lines, placed against the page, the
  margins, the column, the paragraph or the line, in front of or behind the text; text keeps clear of an object
  that is at least half as wide as the text area and asks for it. Text frames aligned to the bottom.
- PDF: fonts embedded as subsets with a text layer (Symbol and Wingdings characters as the signs they are);
  JPEG and PNG pictures.
- Whatever a document needs that is not done is counted and named in the report that `convert` returns; nothing
  is dropped silently. Fonts that are not installed are named with their stand-ins.

## What does not work yet (by how many corpus documents need it)

Charts and shapes other than straight lines (9 documents: counted, not drawn), text flowing beside a narrow
floating object, floating tables (5, laid out in the flow), text frames other than bottom-aligned ones (4),
vertically merged cells (4, drawn but not sized), right-to-left paragraphs and complex scripts (2: no Arabic
joining, no bidirectional order), text columns and column breaks (1: a one-page form comes out as four pages),
lines snapped to a document grid and whatever else makes Word fit one more character into the lines of the
Chinese documents, text boxes with turned text, conditional table styles, rotated cell text, endnotes,
hyphenation, table columns sized to their content, mathematics. `.doc`, `.rtf`, `.odt`, spreadsheets and
presentations are not read at all.

## What Word does that the standard does not say

Found by comparing with Word's PDFs (Word and LibreOffice are black boxes here; no source code of any other
layout engine was read):

- A line is, from the top: the font's external leading, its ascent, its descent. What a line spacing above
  "single" adds goes below the line. (Arial 20 pt: baseline 18.86 pt under the top.)
- Between two paragraphs the larger of "space after" and "space before" counts, not their sum.
- An inline picture adds its height, with its effect extent, above the baseline and nothing below; a line is
  never lower than a line of text in the picture's own run would be (an inline shape of height 0 takes a line).
- Text is placed with unrounded advances at the size the document asks for (within 0.2 pt over 370 pt), although
  Word's PDF carries the font at a whole number of 1/600 inch to the em (9.96 pt for 10, 11.04 for 11). Tab
  leader characters are spaced in whole device units: at 9 pt Word draws fewer dots than fit, at 10 pt more.
- Text with a character scale or character spacing is placed glyph by glyph at that device size: 103 % and
  0.2 pt at 10 pt come out 0.4 % narrower than scale and spacing predict (0.015 pt a character).
- Justified lines take one more word when it fits once every space has given up a quarter of its width, counted
  in whole device units; the spaces are drawn that much narrower (2.5 pt spaces as 1.92 pt, never less).
- A paragraph border takes its space and its width above or below the paragraph (3.5 pt for a half-point line
  3 pt away); paragraphs with the same borders and indents share one frame.
- At the top of a page the first paragraph loses its space before, after a page break of any kind (in the
  layout of Word 2013 and later); the first paragraph of a section keeps it, less the space after before it.
- Above the baseline each font of a line counts its leading and ascent together. A list number or bullet in
  another font raises the line that way, but its descent is not counted. A tab's font is not counted at all.
- A table row is taller by the width of the line above it.
- An empty paragraph that only carries a page or section break never starts a page of its own.
- On a page with footnotes, the last line of a paragraph needs room for the paragraph's space after; without
  footnotes the space after hangs over the edge. The separator takes one line of the default text.
- A list level override that says nothing starts the level at 0. A style that brings its own list level takes
  that level's indents instead of the indent it inherits.
- Lists that share a definition count together even under different list ids.
- A field without instructions shows nothing; other fields show their stored result.
- Lines break after spaces and dashes and between East Asian characters, not at every place UAX #14 allows
  (not after a slash, for one).
- Line numbers sit right-aligned 18 pt left of the text and skip tables.

## Use

```
python -m officeport in.docx out.pdf --report
```

```python
import officeport
report = officeport.convert("in.docx", "out.pdf")   # pages, fonts asked for and missing, what is not done
```

## Build, test, measure

```
python -m pip install -e . --no-deps --no-build-isolation     # needs typeport and bookport installed
python -m pytest -q
python benchmarks/run_libreoffice.py     # LibreOffice's PDFs of the corpus (once)
python benchmarks/run_ours.py            # ours
python benchmarks/speed.py               # times, the engines taking turns
python benchmarks/score.py               # controls, then benchmarks/results/m4-word.json
python benchmarks/diff.py 024 --page 2   # where a document parts ways with Word
python benchmarks/diff.py --first        # each document's first difference, ranked by pages lost
```

The corpus is not part of the repository (third-party documents); the scripts look for it in the sibling
project's scratch folder or take `--corpus`.

## Licence

MIT, copyright Pure Tech.
