# Writing documents

## Plain text and HTML

`write_document(src, "out.txt")` writes any document kind officeport reads as plain text (`officeport.txtwrite`): a
line a paragraph, a table's cells a tab apart, a cell's own paragraphs a line each, notes after the body.

`write_document(src, "out.html")` writes any Word, OpenDocument text or RTF document as HTML from the document model
(`officeport.html`; `officeport.html.body(doc, src)` gives the markup of the body alone): Word's Heading 1 to 6 and
Title as h1 to h6, paragraphs, bold, italic, underline, strike-through, superscript and subscript, bulleted and
numbered lists nested by level (a numbered list that goes on after other text keeps its number) and tables with merged
cells as colspan and rowspan and header rows as thead.

It also writes hyperlinks (web, mail, phone, relative and bookmark addresses
only; a javascript: or data: link keeps its text and loses its address), bookmarks as anchors, pictures embedded as
data: URIs with their alternative text (the other pictures and text boxes of a group of shapes too), footnotes and
endnotes as linked lists after the body, line and page breaks, right-to-left paragraphs as dir="rtl".

LibreOffice's and Word's Emphasis, Strong, Strong Emphasis, Source Text and Teletype styles become em, strong and
code, Preformatted Text one pre, Block Quotation, Quotations and Quote one blockquote. Fonts, colours, sizes and
pages are left out, and so is hidden text. Everything is escaped and nothing runs or is fetched when the page is
opened. The reader keeps for it where a link goes (`Inline.link`), the bookmarks of a paragraph, the names of styles
(`Document.style_names`), what a list counts in (`pp["list_fmt"]`) and a picture's alternative text.

## Without the macros

A .docm or .dotx rewritten as .docx (`to_docx`): on the 52 tuning files 1,864 parts compared, every one byte-equal
but `[Content_Types].xml` and, in a .docm, the document's relationships; the check catches a rewrite that changes
one run of text (52 of 52); officeport and LibreOffice both open every output with pages equal to the source's. `to_pptx` and `to_xlsx` are the
same rewrite with PowerPoint's and Excel's content types: a workbook with a chart 0.002 s against LibreOffice's
0.81 s (medians of 3), the chart part kept byte for byte.

## Writing the old formats

`write_document("in.doc", "out.docx")` writes a Word 97-2003 document as .docx (also .odt and .rtf) from the
document model the .doc reader fills; `write_workbook("in.xls", "out.xlsx")` writes an Excel 97-2003 workbook as
.xlsx (also .ods, .csv, .tsv) through the workbook model. Both return what was written and, by name, what was not.

Against Word's PDFs, lines in place of the .docx (officeport / LibreOffice renders): 30 .doc made by LibreOffice
61.1 % / 56.9 % (LibreOffice's own .docx 57.4 % / 61.5 %), 11 .doc made by Word 68.6 % / 50.6 % (72.1 % / 76.5 %),
measured before headings, link targets, list numbering, shapes and charts were kept, as they are now (links 42 of 43
on held-out files).

The .xlsx from 9 workbooks: every cell kept (95,276 of 95,276), formulas become their values, and with the page
fields written (breaks, page order, first page number, headings, first and even headers) 9 of 9 print on Excel's
page count as LibreOffice's file does (lines 94.2 % against 94.2 %). 0.27 to 0.29 s and 32 to 35 MB a file against
LibreOffice's 0.9 to 1.0 s and 242 to 308 MB. 600 damaged files (`benchmarks/binary_damaged.py --into docx|xlsx`): 0
crashes, 0 hangs.

## Word, OpenDocument text and RTF into each other

`write_document` writes the document model as a Word document (`.docx`), an OpenDocument text (`.odt`) or an RTF
document (`.rtf`): every paragraph and run with its resolved properties as direct formatting on top of real heading
styles, a page style per section (Word's header distance as the page margin), headers and footers, footnotes, tables
with spans and merges (right-to-left ones too), links and bookmarks, pictures. What Word drew stays a drawing: shapes,
groups, text boxes with their text and WordArt; charts stay charts in `.docx` and `.odt` and become drawings in `.rtf`.

Lists count again in the written file, so a paragraph added to one renumbers what follows. `officeport.numbering`
plans each list from the labels the source shows; where a list can't be said in the target's own numbering, its label
is written as fixed text and looks the same. On 26 documents with 1,091 numbered paragraphs, 1,082 count again in
`.docx`, 1,073 in `.odt`, 1,082 in `.rtf`, and the labels read back the same.

Measured on 30 held-out documents: each output rendered to PDF by LibreOffice and scored against the PDF Word exported
of the source document, beside LibreOffice's own conversion rendered the same way. Lines found on the same page (all
documents' lines together), Word's page count, and the pictures of the pages:

| pair | lines: officeport | lines: LibreOffice | page count, officeport / LibreOffice | page pictures, officeport / LibreOffice |
|---|---|---|---|---|
| .docx to .odt | 75.3 % | 74.7 % | 26 of 30 / 24 of 29 | 0.474 / 0.373 |
| .odt to .docx | 72.4 % | 73.2 % | 24 of 30 / 24 of 28 | 0.349 / 0.373 |
| .docx to .rtf | 61.3 % | 33.3 % | 24 of 30 / 17 of 30 | 0.230 / 0.123 |
| .odt to .rtf | 63.8 % | 33.3 % | 23 of 30 / 18 of 30 | 0.278 / 0.123 |
| .rtf to .docx | 51.2 % | 33.2 % | 21 of 30 / 15 of 28 | 0.275 / 0.113 |
| .rtf to .odt | 52.0 % | 33.4 % | 22 of 30 / 17 of 30 | 0.283 / 0.123 |

officeport is ahead for every pair with RTF in it.  For `.docx` to `.odt` it is ahead on lines,
page counts and page pictures; for `.odt` to `.docx` LibreOffice is a little closer (its own reading of its own files). On the
26 tuning documents officeport is ahead in all six directions (`.docx` to
`.odt` 80.0 % against 75.4 % of lines a document, `.odt` to `.docx` 75.9 % against 71.8 %).

The 17 held-out `.doc` files Word saved, written anew and drawn by LibreOffice:

| | lines: officeport | lines: LibreOffice | page counts right | page pictures | better / equal / worse by document |
|---|---|---|---|---|---|
| .doc to .docx | 64.6 % | 80.7 % | 12 / 13 of 17 | 0.481 / 0.475 | 9 / 2 / 6 |
| .doc to .odt | 71.7 % | 80.7 % | 14 / 13 of 17 | 0.499 / 0.498 | 9 / 4 / 4 |
| .doc to .rtf | 61.9 % | 59.5 % | 11 / 12 of 17 | 0.370 / 0.334 | 10 / 2 / 5 |

More documents come out better, but a few long ones run apart by a page and take most of the lines with them. On the 17 tuned
on, officeport is ahead in all three: 86.2, 91.7 and 83.5 % against 85.9, 86.4 and 82.3 %.

Kept on the 26 tuning documents: 594 of 598 headings and 1,746 of 1,754 links; links on the held-out ones 640 of 646.
A file takes 0.22 to 0.28 s and 26 to 33 MB at the median against LibreOffice's 1.3 to 1.6 s and 322 to 331 MB
(measured on an earlier version). 300 damaged documents (`benchmarks/word_kinds_damaged.py`, 2 GB cap, 60 s watchdog):
198 written, 102 refused with an OfficeportError, 0 crashes, 0 hangs.

Still behind: a label with a literal "%" in it is written as fixed text, a table of contents and other fields become
plain text, comments are left out and tracked changes come out as accepted.
