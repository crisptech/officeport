# How officeport is measured

## How it is measured

One scale for both programs (`benchmarks/scoring.py`): each program's PDF is scored against the PDF that Microsoft
Word itself exported. Windows 11, i5-12600K. The first set is 26 Word documents (439 pages) from publishers' sites;
the layout rules were found on them. A second set of 30 was only scored. LibreOffice 25.2 is the version recorded for
the ODT, RTF, ODP and Hangul measurements; the other tables record no version.

The scale's controls hold: Word's PDF against itself is perfect, against another document's PDF it scores 0 %
of lines and 0.014 picture similarity, and a copy shifted by 3 points moves the position numbers by 3.00 points.

3,000 damaged documents (under a 2 GB memory cap): 0 crashes, 0 hangs (slowest 9.5 s).

## Word documents (.docx)

LibreOffice makes no PDF of one held-out document, so its column covers 29.

| held-out set (30 documents) | officeport | LibreOffice |
|---|---|---|
| documents with Word's page count | 27 | 24 |
| Word's text lines found as the same line on the same page | 87.8 % | 74.7 % |
| Word's page breaks followed by the same line | 68.1 % | 48.1 % |
| distance of matching lines, median / 95th percentile (mean over documents, points) | 9.88 / 44.07 | 14.59 / 81.51 |
| page picture similarity, mean / worst quarter of pages | 0.495 / 0.318 | 0.375 / 0.189 |
| time per document, median (10 documents, 3 runs each, engines taking turns) | 0.44 s | 1.65 s |
| peak memory per document, median (whole process tree) | 49 MB | 341 MB |

| first set, the 26 documents tuned on | officeport | LibreOffice |
|---|---|---|
| documents with Word's page count | 25 | 21 |
| lines | 86.9 % | 61.6 % |
| page breaks | 90.8 % | 56.4 % |
| distance median / 95th percentile (points) | 0.29 / 27.66 | 9.24 / 53.04 |
| page pictures, mean / worst quarter | 0.705 / 0.588 | 0.479 / 0.287 |

Without the two Arabic documents, whose text the PDF keeps in another order, 22 of the other 24 have 94 % or more of their lines in place; the PDFs of the
other two (a form and a template) were not made from the same version of the file.

Document by document on the held-out set, against LibreOffice, officeport is better / equal / worse on lines in 21 / 3 / 5.

## OpenDocument text and RTF

LibreOffice 25.2 made an .odt and an .rtf of every corpus document (26 tuned on, 30 held out); both engines read
the very same file and are scored against Word's PDF of the original with the same scale (its controls passing).
That favours LibreOffice: it reads files it wrote itself, and what its export lost is lost to both. LibreOffice
makes no PDF of one held-out .odt, so its ODT column covers 29.

| held-out set (30 documents) | RTF: officeport | RTF: LibreOffice | ODT: officeport | ODT: LibreOffice |
|---|---|---|---|---|
| documents with Word's page count | 25 | 17 | 27 | 24 |
| Word's text lines found as the same line on the same page | 63.0 % | 33.3 % | 85.0 % | 74.7 % |
| Word's page breaks followed by the same line | 36.8 % | 14.7 % | 58.9 % | 48.1 % |
| distance of matching lines, median / 95th percentile (points) | 27.74 / 173.10 | 80.20 / 312.28 | 13.94 / 64.55 | 14.62 / 81.93 |
| page picture similarity, mean / worst quarter | 0.339 / 0.183 | 0.123 / 0.048 | 0.425 / 0.223 | 0.373 / 0.187 |
| lines, document by document: better / equal / worse | 28 / 0 / 2 | | 18 / 4 / 7 | |
| time per document, median (10 documents, 3 runs each, taking turns) | 0.45 s | 1.71 s | 0.43 s | 1.52 s |
| peak memory per document, median (whole process tree) | 49 MB | 331 MB | 50 MB | 335 MB |

| tuning set (26 documents) | RTF: officeport | RTF: LibreOffice | ODT: officeport | ODT: LibreOffice |
|---|---|---|---|---|
| documents with Word's page count | 15 | 11 | 21 | 21 |
| lines | 39.7 % | 17.9 % | 74.1 % | 61.4 % |
| page breaks | 32.7 % | 12.8 % | 68.5 % | 56.4 % |
| distance median / 95th percentile (points) | 11.53 / 180.24 | 77.03 / 319.86 | 2.74 / 57.14 | 9.25 / 62.06 |
| page pictures, mean / worst quarter | 0.381 / 0.243 | 0.099 / 0.028 | 0.615 / 0.437 | 0.474 / 0.283 |

Both kinds are as close to Word as LibreOffice or closer on every measure of both sets. What is left on the tuning set was lost when LibreOffice wrote the files: a second section's
margins, where line numbers begin, paper sizes rounded to A4, and in RTF the page breaks its styles ask for (it writes
them into the colour table, without saying whose they are).

What LibreOffice's files leave for the reader to know, found by comparing them with the documents they were made from:

- In RTF a style has no word for turning "keep with next" off, so an inherited one counts for headings only (right for
  all 388 heading paragraphs, wrong for 14 of 177 others). Space before and after without the contextual word turns
  contextual spacing off (10,325 of 10,325 paragraphs). Tab stops come as whole lists: a new run replaces the last.
- A list item's first `\li` is the level's indent plus the style's; the level's own is the true one. A label says only how
  it differs from its paragraph's text. A bullet whose font is missing from the font table is Wingdings.
- East Asian text has its size and weight in the associated words after `\dbch`. Quotation marks, dashes and dots next
  to digits are written as Latin; they are wide in a paragraph of East Asian text (50 of 52 places). ODT says neither.
- A drawing in the line is a floating shape in a SHAPE field that ends on the baseline.
- An ODT made from a document in one of Word's compatibility modes (before 2013) says so in five settings, always the
  same five; the first of them, `JustifyLinesWithShrinking`, tells the reader that justified lines are not squeezed.
- In ODT an indent of zero is left out of a list level, and the level's indent gives way only to the style that brings
  the list and those based on it (1,579 of 1,625 numbered paragraphs right; the other 46 are written wrong).
  Lines are numbered unless the file says they are not.

## Word 97-2003 (.doc)

`officeport.doc` reads the binary format from [MS-DOC] (the compound file through `officeport.cfb`, from
[MS-CFB]): piece table, style sheet, fonts, character and paragraph property pages, sections, tables (merges,
borders, shading), headers and footers, footnotes and endnotes, list numbers, fields (PAGE and NUMPAGES laid out),
inline and floating pictures, text boxes, frames at the foot of the page. Encrypted files are refused with a
reason; macros are never read. Held-out sets, on the same scale (`benchmarks/scoring.py`):

| held-out | pages right | lines | breaks | distance median / p95 | page pictures / worst quarter |
|---|---|---|---|---|---|
| 17 .doc saved by Word, officeport | 12 | 78.9 % | 56.8 % | 26.8 / 141.8 | 0.517 / 0.247 |
| same, LibreOffice | 13 | 80.7 % | 55.0 % | 4.6 / 31.5 | 0.498 / 0.263 |
| 30 .doc saved by LibreOffice from Word documents, officeport | 25 | 70.8 % | 42.6 % | 28.5 / 160.5 | 0.320 / 0.156 |
| same, LibreOffice (28 opened) | 24 | 72.4 % | 50.7 % | 14.5 / 85.3 | 0.387 / 0.193 |
| 17 .doc saved by Word, tuned on, officeport | 16 | 96.9 % | 90.6 % | 3.1 / 21.5 | 0.803 / 0.746 |
| same, LibreOffice | 16 | 86.5 % | 63.5 % | 17.0 / 57.8 | 0.659 / 0.584 |

Document by document on the 17 held-out files Word saved officeport is better on lines in 10, equal in 2 and worse in 5: a few
long documents run apart by a page, which costs them most of their lines and the distances.
A file takes 0.34 s and 47 MB at the median against LibreOffice's 1.08 s and 314 MB (6 files, 3 runs, taking turns). 300 damaged files
(`benchmarks/binary_damaged.py`, compound-file damage included): 0 crashes, 0 hangs.

## Excel 97-2003 (.xls)

`officeport.sheet.xls` reads the BIFF8 workbook from [MS-XLS] into the same model as .xlsx: cells (shared strings
across CONTINUE records, numbers, RK, booleans, errors, cached formula results), fonts, number formats, fills,
borders, alignment, column widths, row heights, merged cells, frozen panes, the print area and titles, page setup,
margins, headers, footers and page breaks; and what Excel 2007 and later add: exact and theme colours of cells and
their text (`sheet.xfext`), first and even headers (made from the specification, not yet seen in a file Excel
saved).

Over the cells: pictures (turned ones too), shapes and text boxes with their words, groups, and charts of every kind
but surfaces, read into the same chart model as those of today's files (`sheet.xlsdraw`, `sheet.xlschart`). Formulas
are read from their parsed tokens (`sheet.ptg`, shared with .xlsb), shared and array formulas and defined names with
them; one that uses another workbook, or something else that is not read, keeps its value, and data tables do too.
The report counts both. Sheets that are only a chart are printed, not written to other workbooks. Not read yet, and
named in the report: form controls.

On 9 tuning workbooks (LibreOffice-saved copies of Excel workbooks, scored against Excel's PDFs): page counts 9 of 9
(LibreOffice 9), lines 99.0 % (95.1 %), page pictures 0.172 (0.071). Columns are as wide as the printer's digits
make them and rows take whole printer dots, as in Excel's PDFs; 0.55 s and 49 MB a workbook at the median against
LibreOffice's 1.16 s and 275 MB. No held-out .xls set exists yet. 300 damaged files: 0 crashes, 0 hangs (slowest
25.5 s, a mutated print area of 1,635 pages).

## Hangul documents (.hwp, .hwpx)

`officeport.hwp` reads HWP 5 compound files and HWPX packages into the document model and replays Hancom's stored
line layout: where each line, page and column starts, and each line's height and baseline. Master pages are drawn
behind every page (odd and even ones apart, none on a section's first page when it says so), and drawn lines,
rectangles, rounded rectangles and ellipses with their line and fill, groups part by part. Distributed and divided
alignment fill every line. Scored against the PDFs Hancom made of each file:

| set | read | pages right | lines in place | page breaks | position median / p95 (pt) | picture / worst quarter |
|---|---|---|---|---|---|---|
| 23 held out, officeport (2026-12-25) | 23 | 21 | 33.6 % | 46.6 % | 24.6 / 41.7 | 0.126 / 0.085 |
| 23 held out, LibreOffice 25.2 | 0 | | | | | |
| 17 tuned on, officeport (2026-12-25) | 17 | 10 | 82.6 % | 65.5 % | 16.8 / 81.9 | 0.220 / 0.121 |

On 40 more files scored against the preview text a file stores (PrvText; 28 of them have one), 97.5 % of its words
are found and 96.4 % are in order (LibreOffice: 0 of 40 opened). Lines in place are weighted by lines, so the one
103-page held-out document weighs most;  All 80 files come from public repositories' test fixtures, most from one
repository, so the set leans to that repository's documents.

The page picture stays low because it asks for every glyph within a point: Hancom's own page moved by 2 pt scores
0.23 to 0.32, and Hancom draws 함초롬바탕, a serif, where a PC without Korean serif fonts draws Malgun Gothic. Not done
yet: equations, OLE objects and charts, polygons, arcs and curves, rotated shapes (drawn unrotated), HWPX master
pages, and text boxes placed as characters (put at the column's left).

## WordPerfect documents (.wpd)

`officeport.wpd` reads WordPerfect 6 and later documents (the "WPC" header with major version 2) as text into the
document model, from Corel's published file format layouts: the header and the prefix's index area, then the
document area's text, single-byte functions (soft and hard spaces, hyphens, hard returns), variable-length groups
(end-of-line codes: soft and hard returns, page and column breaks, table cells and rows; the table definition's
column widths; tabs) and fixed-length functions (extended characters, attributes on and off).

Bold, italic, underline, double underline, strikeout, superscript, subscript and small caps are kept, and 13 French
and German letters WordPerfect 6 keeps as bytes under 32 (its default set; the places LibreOffice's text of real
files showed: on 12 WordPerfect 6 files, LibreOffice's words found 82.8 % to 85.1 %, a file's mean). Not read yet:
fonts and sizes, styles, headers and footers, footnotes and endnotes, graphics and equations, and characters
`wpd.char()` does not map (a replacement mark, counted in the report). Password-protected files and WordPerfect 4.2
and earlier (no header) are refused with the reason; WordPerfect 5.0 and 5.1 are read by `officeport.wpd5`, below.

There is no WordPerfect-made truth (no PDFs), so two checks, neither of them ground truth: the words of
LibreOffice's text found in ours (and ours in LibreOffice's) and their order, and the words of the document
summary found in the text.

| set | read | LibreOffice's words in ours | ours in LibreOffice's | order (mean of files) |
|---|---|---|---|---|
| 8 held out | 8 | 97.21 % | 93.91 % | 91.7 % |
| 4 tuned on (two groups) | 4 | 99.97 % | 99.97 % | 99.97 % |

## WordPerfect 5.0 and 5.1 documents (.wpd, .wp5, .w51)

`officeport.wpd5` reads WordPerfect 5.0 and 5.1 documents (the "WPC" header with major version 0), written from
WordPerfect Corporation's WordPerfect 5.1 Developer's Toolkit ("WordPerfect 5.1 Document Format"; no other
implementation was read): the prefix packets (the font list and its names, the document's initial codes), then the
document area's text, control characters, single-byte functions, fixed-length functions (extended characters, tabs,
centring and flush right, indents, attributes) and variable-length functions.

Read: paragraphs, page breaks, tabs and indents (as tabs), centred and flush right lines, the attributes above,
tables (column widths, cells joined across and down), headers and footers (the first of each kind for the whole
document), footnotes and endnotes.

Also read: fonts and sizes (the printer's font names set as Courier New, Times New Roman or
Arial; 5.0 keeps only a printer font's cell height, so its printer fonts are set at the size their name gives, 10cpi
as 12 points; a font change whose check value is not its font's, from a fast-saved file, is not followed), margins,
justification, line spacing and tab stops, and paragraph numbers, counted as WordPerfect counts them (the level, the
definition's styles and starting numbers, legal numbers carrying the levels above, bullets) rather than taken from
the text the file stores with each, which 5.0 leaves at "1".

Not read: graphics and styles, each counted in the report.

No published table of WordPerfect's character sets was found, so `wpd.char()` holds what LibreOffice's text of the
tuning files showed: Multinational 1's accented letters (26-75, each capital before its small letter; four places
seen, the rest following them), and the box, typographic and maths characters those files use. WordPerfect 6 files
use the same table.

Checked against LibreOffice's PDFs of the same files (made by LibreOffice 24 and 25; Latheport 1.5 converted these
files through LibreOffice), 45 documents from 30 old shareware, legal and standards discs, split by disc:

| set | read | LibreOffice's words in ours | ours in LibreOffice's | order (mean of files) | replacement marks |
|---|---|---|---|---|---|
| 14 held out | 14 | 99.9 % | 100.0 % | 99.9 % | 2,324 (2,297 in one map drawn in box characters) |
| 31 tuned on | 31 | 99.2 % | 99.9 % | 98.8 % | 9 |

The held-out set was scored twice: once when the reader was done, and once more after 17 further tuning files
widened the character table (the words did not change). 12 of the 14 match LibreOffice word for word. LibreOffice
sets every one of these documents in Liberation Sans 12 whatever its fonts; officeport uses the document's own, so
the pages differ where the fonts do (8 of the 14 first tuning files have LibreOffice's page count).

LibreOffice leaves paragraph numbers out, so they count against "ours in LibreOffice's" on the two tuning files that
have them; in 5.1 files, which store each number as WordPerfect last printed it, ours match 3 of 3.

The summary check finds 33 % of the summary's words in the text on 7 held-out files: the summary holds the subject,
author and typist rather than body text, so it says little. Time and memory, taking turns with LibreOffice on the
12 files: to text 0.16 s and 23 MB a file against LibreOffice's 0.91 s and 288 MB (medians, taking turns). 200 damaged files: 0 crashes, 0 hangs.

## Running the measurements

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

The corpus is not part of the repository (third-party documents). Pass `--corpus` or set `OFFICEPORT_CORPUS`.
