# deskport

Office documents laid out as pages, for Latheport 2.0: reads a Word document (`.docx`), lays it out with fixed
pages and writes a PDF with real text. Python, on [typeport](../typeport) (fonts and text) and on the PDF writer
of bookport. No LibreOffice.

**Status: a spike on text documents.** The question it answers: can an in-house library lay out Word documents
at least as faithfully as LibreOffice does, measured against Word's own PDFs, and faster? Today: **faster, yes;
as faithful, not yet** (numbers below).

## Measured

26 Word documents (439 pages) from publishers' sites, each with the PDF that Microsoft Word itself exported.
One scale for both engines (`benchmarks/scoring.py`), each scored against Word's PDF. Windows 11, i5-12600K,
LibreOffice as installed on that computer.

| measure | deskport | LibreOffice |
|---|---|---|
| documents with Word's page count | 18 of 26 | 21 of 26 |
| Word's text lines found as the same line on the same page | 54.0 % | 61.6 % |
| Word's page breaks followed by the same line | 41.9 % | 56.4 % |
| distance of matching lines from Word's, median / 95th percentile (mean over documents, points) | 22.8 / 121.9 | 9.2 / 52.7 |
| page picture similarity (SSIM over the inked parts), mean / worst quarter of pages | 0.237 / 0.138 | 0.419 / 0.295 |
| line agreement, document by document: deskport better / equal / worse | 7 / 3 / 16 | |
| time per document, fresh process, median (all 26 together) | 0.33 s (9.6 s) | 1.35 s (39.1 s) |
| installed size | 0.4 MB (deskport and typeport) | 723 MB |

The scale's controls hold: Word's PDF against itself is perfect, against another document's PDF it scores 0 %
of lines and 0.014 picture similarity, and a copy shifted by 3 points moves the position numbers by 3.00 points.
The full table, per document, is in `benchmarks/results/m4-word.json`.

Damaged input: 2150 mutated documents through the reader, the layout and the PDF writer, 0 crashes, 0 hangs
(slowest case 0.10 s).

## What works

- Reading: paragraphs and runs with style inheritance and document defaults, theme fonts, lists (numbering.xml),
  sections, headers and footers (first, even, default), footnotes, tables, fields (stored results; page number
  and page count are computed), inline pictures, the font table.
- Layout: page size and margins, headers and footers that push the text down, paragraph spacing, the three line
  spacing rules, indents, alignment and justification, tabs with leaders, page and section breaks, widow and
  orphan control, keep with next, keep lines together, lists, tables (fixed grid, borders, shading, rows that
  split across pages), footnotes at the foot of the page, line numbers, character spacing and scale, kerning and
  ligatures where the document asks for them, small capitals, superscript and subscript.
- PDF: fonts embedded as subsets with a text layer; JPEG and PNG pictures.
- Whatever a document needs that is not done is counted and named in the report that `convert` returns; nothing
  is dropped silently. Fonts that are not installed are named with their stand-ins.

## What does not work yet (by how many corpus documents need it)

Floating pictures (11 documents), floating shapes and charts (9), text boxes (8), table header rows repeated on
each page (6), paragraph shading (6), floating tables (5), text frames (5), vertically merged cells (4, drawn but
not sized), right-to-left paragraphs and complex scripts (2: no Arabic joining, no bidirectional order), text
columns (1), conditional table styles, rotated cell text, endnotes, hyphenation, lines snapped to a document
grid, table columns sized to their content, mathematics. `.doc`, `.rtf`, `.odt`, spreadsheets and presentations
are not read at all.

## What Word does that the standard does not say

Found by comparing with Word's PDFs (Word and LibreOffice are black boxes here; no source code of any other
layout engine was read):

- A line is, from the top: the font's external leading, its ascent, its descent. What a line spacing above
  "single" adds goes below the line. (Arial 20 pt: baseline 18.86 pt under the top.)
- Between two paragraphs the larger of "space after" and "space before" counts, not their sum.
- An inline picture adds its height, with its effect extent, above the baseline and nothing below; a line is
  never lower than a line of text in the picture's own run would be (an inline shape of height 0 takes a line).
- Text is placed with unrounded advances (within 0.2 pt over 370 pt), but tab leader characters are spaced in
  whole device units of 1/600 inch: at 9 pt Word draws fewer dots than fit, at 10 pt more.
- Lists that share a definition count together even under different list ids.
- A field without instructions shows nothing; other fields show their stored result.
- Lines break after spaces and dashes and between East Asian characters, not at every place UAX #14 allows
  (not after a slash, for one).
- Line numbers sit right-aligned 18 pt left of the text and skip tables.
- Not explained yet: text with a character scale (103 %) and spacing (0.2 pt) comes out 0.015 pt per character
  narrower in Word than scale and spacing predict, which moves line breaks in the United Nations documents.

## Use

```
python -m deskport in.docx out.pdf --report
```

```python
import deskport
report = deskport.convert("in.docx", "out.pdf")   # pages, fonts asked for and missing, what is not done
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
```

The corpus is not part of the repository (third-party documents); the scripts look for it in the sibling
project's scratch folder or take `--corpus`.

## Licence

MIT, copyright Pure Tech.
