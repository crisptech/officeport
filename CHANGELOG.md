# Changelog

## Unreleased

- New library: deskport reads Word documents (.docx), lays them out as pages and writes PDF with real text, on typeport and bookport's PDF writer, without LibreOffice.
- Reads paragraphs, runs, styles with inheritance, theme fonts, lists, sections, headers and footers, footnotes, tables, fields and inline pictures.
- Lays out page size and margins, paragraph and line spacing, indents, alignment and justification, tabs with leaders, page and section breaks, widow and orphan control, keep with next, keep lines, lists, tables, footnotes and line numbers.
- `python -m deskport in.docx out.pdf`; `deskport.convert` returns a report that names the fonts that are missing and everything the document needs that is not done yet.
- A scorer that measures any engine's PDF against the PDF Microsoft Word exported: page count, line agreement, page-break agreement, line positions, page picture similarity; with controls that must fail.
- Measured on 26 documents (439 pages): Word's lines found on the same page 54.0 % (LibreOffice 61.6 %), Word's page count in 18 documents (LibreOffice 21), median time per document 0.33 s (LibreOffice 1.35 s), installed size 0.4 MB with typeport (LibreOffice 723 MB).
- Damaged documents give an error, never a crash: 2150 mutated documents in the tests, 0 crashes, 0 hangs.
