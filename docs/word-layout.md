# What Word does that the standard does not say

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
- Between Chinese text and Latin letters or digits that touch it, Word puts a quarter of the Chinese text's size
  (2.6 to 2.8 pt at 11 pt); the standard names the setting but not the amount.
- An empty line that only ends in a page or column break (a break at the start of a paragraph) stays at the foot
  of the full page or column, like an empty paragraph that carries a break.
