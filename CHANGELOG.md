# Changelog

## Unreleased

- New library: officeport reads Word documents (.docx), lays them out as pages and writes PDF with real text, on typeport and bookport's PDF writer, without LibreOffice.
- Reads paragraphs, runs, styles with inheritance, theme fonts, lists, sections, headers and footers, footnotes, tables, fields and inline pictures.
- Lays out page size and margins, paragraph and line spacing, indents, alignment and justification, tabs with leaders, page and section breaks, widow and orphan control, keep with next, keep lines, lists, tables, footnotes and line numbers.
- `python -m officeport in.docx out.pdf`; `officeport.convert` returns a report that names the fonts that are missing and everything the document needs that is not done yet.
- A scorer that measures any engine's PDF against the PDF Microsoft Word exported: page count, line agreement, page-break agreement, line positions, page picture similarity; with controls that must fail.
- Measured on 26 documents (439 pages): Word's lines found on the same page 54.0 % (LibreOffice 61.6 %), Word's page count in 18 documents (LibreOffice 21), median time per document 0.33 s (LibreOffice 1.35 s), installed size 0.4 MB with typeport (LibreOffice 723 MB).
- Damaged documents give an error, never a crash: 2150 mutated documents in the tests, 0 crashes, 0 hangs.
- Paragraph borders take the room Word gives them (their space and width above and below), paragraphs with the same borders share one frame, and paragraph shading and side borders are drawn.
- A paragraph with "page break before" starts at the top of the page without its space before; the first paragraph of a section keeps it, less the space after of the paragraph before.
- A tab no longer makes a line taller when its font is larger than the text's (tables of contents keep Word's line distance).
- A list level override that says nothing starts that level at 0, as Word shows it ("1.0").
- List numbers and bullets in another font raise their line as in Word (by what the font needs above the baseline, not below), and fonts mixed in one line each bring leading and ascent together.
- Table rows are taller by the width of the line above them, and a row that continues on the next page is closed and opened again with its lines.
- A style that brings its own list level takes that level's indents instead of the indent it inherits.
- An empty paragraph that only carries a page or section break stays at the foot of a full page instead of taking a blank page of its own.
- After a manual page break the next paragraph starts without its space before, as Word 2013 and later place it.
- On a page with footnotes the last line of a paragraph moves to the next page when the paragraph's space after does not fit above the footnotes.
- Justified lines take one more word when it fits with every space a quarter narrower, as Word 2013 and later break them; the spaces are then drawn narrower.
- Text with a character scale or character spacing is measured at the font size Word uses for it (a whole number of 1/600 inch to the em: 9.96 points for 10).
- Bullets and signs from the Symbol and Wingdings fonts are real characters in the PDF's text ("−", "•", "◼"), so they can be found and copied.
- Floating pictures, text boxes with their text and straight line shapes are placed where their anchors say (page, margin, column, paragraph or line; offset or alignment), in front of or behind the text. Text keeps clear of wide objects that ask for it.
- Text frames aligned to the bottom stand at the foot of the text area, out of the flow.
- Table header rows come again at the top of every page the table continues on.
- A missing East Asian font is replaced by an installed East Asian font (a sans serif for SimHei or STXihei, a serif otherwise), no longer by Courier New.
- `benchmarks/diff.py --first`: for each document the first line where a PDF departs from Word's, and the pages lost after it.
- Measured again on the same 26 documents with the same scale (`benchmarks/results/m4-word-round2.json`): Word's lines found on the same page 78.4 % (was 54.0 %; LibreOffice 61.6 %), Word's page count in 22 documents (was 18; LibreOffice 21), page breaks 76.0 % (was 41.9 %; LibreOffice 56.4 %), picture similarity 0.534 (was 0.237; LibreOffice 0.419), closer to Word than LibreOffice in 16 documents, equal in 3, further in 7 (was 7, 3, 16); median time per document 0.35 s (LibreOffice 1.38 s).
