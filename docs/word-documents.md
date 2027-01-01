# Word, OpenDocument text and RTF documents

The layout follows the rules in [word-layout.md](word-layout.md). Results are in [measured.md](measured.md).

## What is read and laid out

- Reading: paragraphs and runs with style inheritance and document defaults, theme fonts, lists (numbering.xml),
  sections, headers and footers (first, even, default), footnotes, tables, fields (stored results; page number
  and page count are computed), inline pictures, the font table.
- Layout: page size and margins, headers and footers that push the text down, paragraph spacing, the three line
  spacing rules, indents, alignment and justification (with the squeezed spaces of Word 2013 and later), tabs
  with leaders, page and section breaks, widow and orphan control, keep with next, keep lines together, lists,
  paragraph borders and shading, tables (fixed grid, borders, shading, rows that split across pages, header rows
  repeated on each page), footnotes at the foot of the page, line numbers, character spacing and scale, kerning
  and ligatures where the document asks for them, small capitals, superscript and subscript.
- Right-to-left paragraphs: the line starts at the right margin, alignment and indents are read the bidirectional
  way, words and numbers are put in display order (UAX #9), brackets are mirrored, Arabic letters are joined
  (their final, initial and medial forms and lam-alef), and complex script runs take their own size, bold and
  italic. The text layer keeps the letters as typed.
- Scripts whose letters join, stack or change places (Hindi, Bengali, Tamil, Khmer, Burmese and others), Thai and Lao
  are shaped through typeport by the system's own engine: DirectWrite on Windows, HarfBuzz on Linux. A line ends between
  syllables, and between words in the scripts written without spaces (that needs ICU, which Windows has; without it such
  a line breaks at spaces only). Chart text, worksheet cells, SVG pictures and WordArt are set the same way.
- Equations (Office's maths in .docx, .pptx and .rtf, MathML in .odt) are set with Cambria Math and the measures its
  MATH table carries; a longer one goes on in the next line before a sign. Written .docx, .odt, .rtf and .pptx keep them
  as equations, .html has MathML, .txt and .odp their one-line form. Equations of the old Equation Editor stay the
  pictures they are in the file, and those in Hangul files are not drawn.
- Vertically merged cells: a merged cell does not make its first row taller; when its text needs more room than
  its rows give, the last of them grows.
- Charts drawn from the values cached in the document (column and bar, clustered, stacked and percent; line with
  markers; area; pie and doughnut; scatter, bubble and radar), smoothed and dashed lines, trendlines with their
  equation and R², error bars (not on heaped lines and areas), up and down bars of line and stock charts: title,
  legend, axes with round steps that cross where the file says, gridlines, category and data labels in the
  document's number formats, colours from the chart and its theme, single points with a colour, line or marker of
  their own.

  Pies and rings start at the file's angle, with slices pulled out, several rings, and labels (name, category,
  value, share) in or round them. Preset shapes (rectangles, rounded and cut corners, ellipses, triangles, diamonds,
  arrows, polygons, chevrons and more) with their fill and line, and text boxes drawn with theirs; groups of shapes,
  free-form shapes, WordArt, gradients and shadows, from .docx (DrawingML and VML), .odt, .rtf and .doc.
- Pictures in any format Pillow opens. Windows metafiles (EMF with its EMF+ drawing, WMF placeable or plain as
  LibreOffice writes it into RTF, .emz and .wmz) are drawn in vector by bookport's metafile reader as form
  XObjects: sharp at any zoom, their text kept as text, the same on every system. Pillow takes a metafile only
  when bookport can't draw it.
- Endnotes after the last line of the text, numbered i, ii, iii unless the document says otherwise.
- Page numbers in their section's format (a preface i, ii, iii, then chapters from 1) or the field's own
  (`PAGE \* roman`); footnotes and endnotes in the format and from the number the document or its section says, beginning
  again in each section or on each page. Read from .docx, .doc, .odt and .rtf, written to the first, third and last.
- Lists, page numbers and notes in 47 more number formats (`officeport.counting`): Chinese, Japanese and Korean counting,
  legal and digit forms, enclosed numbers, the letters of Hebrew, Arabic, Hindi, Thai, Russian, Japanese and Korean. An
  .odt can name 18 of them; there the others stay as fixed text.
- OpenDocument text (ODF 1.3) and RTF (1.9.1) read into the same document model: styles with what they inherit,
  page styles as sections with their headers and footers (first, left, right), lists and outline numbering with
  their continuation, footnotes and endnotes, page number fields, tables with spanned and covered cells, frames
  and pictures, text boxes, lines, fonts' kinds for stand-ins; in RTF also Unicode with its fallback, code pages
  per font, list numbers as written, nested tables, shapes with text. The paragraph mark's own text style
  (`loext:marker-style-name`) sizes empty paragraphs and list numbers, as Word's paragraph mark does.
- Text beside floating objects: lines beside pictures, text boxes and tables, in every part of the line that has room
  (72 points of it, as Word asks), square, tight and through; drop capitals; text frames (`w:framePr`).
- Tables as Word lays them out: conditional table styles (.docx, .odt), every border kind, turned cell text, rows with a
  height moved whole, rows taller than a page, header rows together, hidden cell marks.
- The document grid of Japanese and Chinese documents (.docx, .doc, RTF), automatic ("web") paragraph spacing, long
  footnotes that go on at the foot of the next page, notes with marks of their own, the document's own note separator.
- Text columns, equal or each with its own width and space, and column breaks; columns that end at a continuous
  section break are balanced. An ODT section with columns is laid out as its own section.
- The room Word puts between Chinese, Japanese or Korean text and Latin letters or digits (autoSpaceDE,
  autoSpaceDN; in ODT `style:text-autospace`, in RTF `\aspalpha` and `\aspnum`), which takes
  up what a justified line has left over, or gives way for one more character, before anything else does; a closing
  mark past the margin (`w:overflowPunct`); and Word's line height for fonts with East Asian characters.
- Floating tables placed against the page or the margin (a letterhead block above the top margin, for example)
  sit where they are placed, and the text goes below them. One placed against its paragraph stays in the flow.
- Floating objects: pictures, text boxes with their text and straight lines, placed against the page, the
  margins, the column, the paragraph or the line, in front of or behind the text; text keeps clear of an object
  that asks for it.
- PDF: fonts embedded as subsets with a text layer (Symbol and Wingdings characters as the signs they are);
  JPEG and PNG pictures.
- Whatever a document needs that is not done is counted and named in the report that `convert` returns; nothing
  is dropped silently. Fonts that are not installed are named with their stand-ins.

## What is not done yet

Surface charts (counted, not drawn), 3-D charts (drawn flat), shapes drawn over a chart, a picture
that fills a shape in tiles (stretched instead), Arabic stretched with kashida and its letter numbering, Syriac or Thaana
joining, text boxes with stacked text, conditional table styles in .doc and .rtf, a row's own table properties
(`w:tblPrEx`), hyphenation, table columns sized to their content, the notes of a table row that goes over a
page (they stay on its first page), a floating table that text would stand beside (laid out in the flow).
