# Changelog

## Unreleased

- CSV and TSV files say how many sheets were left out when only the first one was written. Contributed by [@ame-ml-ai](https://github.com/ame-ml-ai) in [#6](https://github.com/crisptech/officeport/pull/6).
- Plain text files mark where each footnote belongs, with the same number on the note. Contributed by [@Ankitkumar1141](https://github.com/Ankitkumar1141) in [#7](https://github.com/crisptech/officeport/pull/7).

## 2026-12-26: officeport 0.1.0, the first release: Office documents, workbooks and slides read, laid out and written

officeport lays out office files as PDF pages with real text, on typeport and bookport's PDF writer, without
LibreOffice.

- Lays out Word (`.docx`, `.docm`, `.dotx`), OpenDocument text and RTF with fixed pages, following what Word's PDFs
  show: styles, lists, sections, headers, footnotes, tables, columns, text beside floating objects.
- Reads Word 97-2003 (`.doc`, `.dot`), Hangul (`.hwp`, `.hwpx`) and WordPerfect 5.0 and later (`.wpd`, `.wp5`, `.w51`).
- Right-to-left text, Arabic joining, Indian and Southeast Asian scripts, and Chinese and Japanese line breaking and
  spacing.
- Equations from Office's maths and MathML, set with Cambria Math.
- Charts drawn from their cached values (column, bar, line, area, pie, doughnut, scatter, bubble, radar, stock), with
  shapes, text boxes, WordArt, SVG and Windows metafile pictures in vector.
- Draws PowerPoint presentations, including 97-2003 `.ppt`, one slide a page, with layouts, masters, themes, preset and
  custom shapes, tables, charts and SmartArt's saved drawing.
- Draws OpenDocument presentations and drawings, and Visio drawings (`.vsdx` and its macro, template and stencil kinds).
- Reads workbooks from `.xlsx`, `.xlsm`, `.xltx`, `.xlsb`, Excel 97-2003 `.xls`, `.ods`, `.csv` and `.dbf`, and writes
  `.xlsx`, `.ods` and `.csv`, with values, formulas, formats, page setup, comments, validation, filters and protection.
- Prints workbooks as Excel does: print areas, page breaks, scale and fit to pages, headers and footers, conditional
  formatting, charts and pictures.
- Writes text documents as `.docx`, `.odt`, `.rtf`, plain text and HTML, keeping headings, lists that count, tables,
  links, pictures and drawings.
- Writes presentations and drawings as `.odp` or `.pptx`.
- Rewrites macro-enabled and template files as `.docx`, `.pptx` and `.xlsx`, every part kept byte for byte, the macro
  project left out.
- Each conversion returns a report naming missing fonts and what was not drawn or not written.
- Damaged files raise `OfficeportError`. Runs of damaged documents, decks and workbooks ended with 0 crashes and
  0 hangs.
- A command line: `officeport in.docx out.pdf --report`. The output's name says what is written: a PDF, or any of the
  kinds above.
- Never writes over the file it reads.
- A scorer that measures a PDF against the one the original application made, with controls that must fail.
- Held-out Word documents (30): 87.8 % of Word's text lines on the same line and page (LibreOffice 74.7 %), in 0.44 s
  and 49 MB a document (LibreOffice 1.65 s, 341 MB).
- Held-out OpenDocument and RTF copies of them: 85.0 % and 63.0 % of lines (LibreOffice 25.2: 74.7 % and 33.3 %).
- Held-out `.doc` files saved by Word (17): 78.9 % of lines; LibreOffice is closer, with 80.7 %.
- Held-out PowerPoint decks (30): 90.8 % of lines (LibreOffice 74.8 %); as `.odp` (28): 87.6 % (LibreOffice 84.9 %).
- Held-out Hangul files (23): 33.6 % of lines; LibreOffice opened none.
- Held-out Visio previews (38): picture similarity 0.262; LibreOffice Draw is closer, with 0.323.
- Workbooks Excel saved (5): Excel's page count on all, 94.8 % of cell text on the same page, as LibreOffice.
- Python 3.10 or later, MIT license; preset shape definitions from ECMA-376 under Ecma's license.
