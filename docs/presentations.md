# Presentations and drawings

## Presentations as pages

`officeport.convert("in.pptx", "out.pdf")` (or `.pptm .potx .potm .ppsx .ppsm`; `convert_slides` directly) draws
each shown slide as a page of the slide's size, from ECMA-376 (PresentationML and DrawingML), [MS-PPTX] and
[MS-ODRAWXML] and what PowerPoint's own PDFs show: the slide over its layout over its master, placeholders that take
their place and text styles from the layout and master, the theme's colours (through the colour map) and fonts,
backgrounds, all 187 preset shapes from the standard's own definitions (with their darker and lighter parts;
upArrow, which the standard's file leaves out, as its downArrow turned over) and custom geometry with its guide
formulas, groups, turned and flipped shapes, solid, gradient and picture fills, lines with dashes and arrowheads,
outer shadows.

Also drawn: pictures (cropped, stretched, see-through; SVG pictures drawn in vector by `officeport.svg`,
metafiles through bookport), tables with their table styles, charts drawn from their cached values in the theme's
colours, SmartArt from the drawing PowerPoint saves with it, and text: insets, anchoring, columns, text that doesn't
wrap, vertical text, autofit as saved, bullets (letters and pictures) and numbering in PowerPoint's 41 schemes,
tabs, links.

Hidden slides and hidden shapes are left out. The text is searchable and the fonts are embedded; the report names
the fonts that stood in and what isn't drawn yet.

Rules found in PowerPoint's PDFs (each with a test in `tests/test_slides.py` that fails with its rule taken out): a
line at 100 % is 1.2 times its largest text, the extra room of wider spacing all above the baseline, which sits a
single line's descent (shared as the font shares its ascent and descent) above the foot; space before is not given
to a box's first paragraph.

Also: a bullet larger than its text doesn't make the line taller; autofit sizes round to whole
points, halves up; a link prints in the theme's hyperlink colour unless it says to keep the text's; a missing heavy
face (Poppins SemiBold) stands in bold, Poppins as Verdana with its own metrics, and a missing symbol font as a face
no text uses, so letters keep their text.

### Measured

Against PowerPoint's own PDFs of public decks from Zenodo (CC licences), on the same scale as the Word documents
(`benchmarks/scoring.py`), with LibreOffice on the same files. Rules were tuned on 25 decks (845 slides); 30
others (719 slides) were held out. Scored on 2026-12-25 on all 30:

| held-out, 30 decks | PowerPoint's page count | lines in place | slide starts | distance, median of decks (p95) | slide pictures (worst quarter) |
|---|---|---|---|---|---|
| officeport | 30 of 30 | 90.8 % | 95.1 % | 0.99 pt (26.8) | 0.794 (0.645) |
| LibreOffice | 30 of 30 | 74.8 % | 93.3 % | 3.40 pt (34.9) | 0.692 (0.542) |

Two of the 30 PDFs were processed by another program after PowerPoint saved them.

Tuning set: lines 82.8 % against 78.8 %, distance 0.67 pt against 2.54 (p95 16.3 against 28.7), slide pictures 0.816
against 0.705 (worst quarter 0.677 against 0.535). A held-out deck takes 1.22 s instead of 6.83 s in 150 MB instead
of 538 MB (all 30; medians of 3 runs taking turns, memory the peak of every process of the run summed): faster on 30
of 30, less memory on 29 (one deck with large pictures: 649 MB against 486). 500 damaged copies of the tuning decks
(`benchmarks/slide_damaged.py`, 2 GB cap, 60 s watchdog): 306 drawn, 194 refused, 0 crashes, 0 hangs, slowest 8.8 s.

Not drawn yet, and named in the report: 3-D effects (drawn flat), glow, soft edges, reflections, inner and preset
shadows, text along a path (drawn straight), up and down bars of stock charts, and fonts that aren't installed (a stand-in is used). Also not drawn, without a
name in the report: pattern fills (drawn as a mix of their two colours), the blur of outer shadows, and media (their
poster frame is drawn). Equations and ink are drawn from the pictures PowerPoint saves with them.

## PowerPoint 97-2003 (.ppt)

`officeport.ppt` reads a `.ppt`, `.pps` or `.pot` from [MS-PPT] and [MS-ODRAW] (on officeport's own compound-file
reader) and writes each slide as the PresentationML the `.pptx` painter draws, as `officeport.odp` does: the slide
size, masters (main and title) with their colour schemes, backgrounds, text styles and footer placeholders, slides
with their flags, text from TextCharsAtom and TextBytesAtom with paragraph and character runs, rulers, bullets and
fields, shapes (presets, vertices and segments, groups with child coordinates, flips, rotation, fills, lines,
arrowheads) and pictures from the Pictures stream (PNG, JPEG, DIB, TIFF, EMF, WMF). Hidden slides and notes are left
out; encrypted decks are refused.

Scored once on held-out decks against PowerPoint's PDFs: on 28 decks LibreOffice saved as .ppt, lines in place 81.9
% against LibreOffice's 80.9 %, distance p95 40.0 against 45.0 pt, slide pictures 0.732 against 0.656; on 5 decks
PowerPoint saved (scored again on 2026-12-25), lines 82.0 % against 84.3 %, slide pictures 0.784 against 0.775,
distance 0.21 pt against 0.96. 1.38 s and 112 MB at the median against LibreOffice's 2.83 s and 363 MB per deck (25
decks, 3 runs taking turns). 300 damaged files: 0 crashes, 0 hangs.

## OpenDocument presentations

`officeport.convert("in.odp", "out.pdf")` (or `.otp`) reads an OpenDocument presentation (ODF 1.3 Part 3) and writes
each slide as the PresentationML elements the PowerPoint painter draws, so both kinds share the drawing, the text
layout and the PDF writer.

Read: the page layout's size; master pages (their shapes and background; their placeholders are not drawn; footer,
date and slide-number frames as each slide shows them, with the slide's footer text); hidden slides and slides that
hide the master's shapes; empty placeholders left out; shapes placed by svg:x/y/width/height or `draw:transform`;
custom shapes (the `ooxml-` presets with their modifiers, other enhanced geometry worked out from its equations),
rectangles, ellipses, lines, polylines, polygons, paths, connectors and groups.

Also read: graphic and presentation styles with
their parents and the default style; solid, gradient, bitmap and hatch fills, opacity and transparency gradients
(drawn at their clearest, as PowerPoint's alpha gradients are), dashes, markers as arrowheads, shadows; pictures
with their crop (`fo:clip`), SVG pictures in vector; tables with spans and cell styles; chart objects drawn from
their own table by `officeport.chart` (bar, column, line, area, pie, doughnut, scatter, bubble, radar; stacked and
percent; trendlines and error bars); text with paragraph and span styles, the master's outline styles for deeper
levels, lists with bullets, numbers and their indents; text set to shrink is made smaller in PowerPoint's own steps
until it fits (the file keeps no scale).

Each rule has a test in `tests/test_odp.py` that fails with it taken out.

Measured as the PowerPoint decks were: the 25 tuning and 28 held-out decks saved as `.odp` by LibreOffice 25.2 (so
both engines read the very same file, and LibreOffice reads a file it wrote itself), scored against PowerPoint's own
PDFs of the originals, the held-out set scored once when the reader was done:

| held-out, 28 decks | PowerPoint's page count | lines in place | slide starts | distance, median of decks (p95) | slide pictures (worst quarter) |
|---|---|---|---|---|---|
| officeport | 28 of 28 | 87.6 % | 94.4 % | 1.50 pt (27.6) | 0.751 (0.551) |
| LibreOffice | 28 of 28 | 84.9 % | 93.6 % | 3.00 pt (36.3) | 0.703 (0.545) |

PowerPoint's words found in the text: 99.0 % against 97.6 % (controls: PowerPoint's PDF against itself 100 %,
against another deck's 18.6 %). Tuning set: lines 80.7 % against 79.0 %, distance 0.92 pt against 2.41 (p95 23.5
against 28.7), slide pictures 0.769 against 0.703. A held-out deck takes 1.04 s instead of 4.53 s in 156 MB instead
of 529 MB (medians of 3 runs taking turns, memory the peak of every process of the run summed): faster and smaller
on 28 of 28.

300 damaged copies of the tuning decks (`benchmarks/slide_damaged.py --kind odp`): 226 drawn, 74 refused, 0 crashes,
0 hangs, slowest 2.2 s; the crash and hang controls both caught. Not drawn yet, and named in the report: StarView
metafiles (the replacement pictures LibreOffice saves for objects it can't keep; a bitmap beside one is drawn
instead), stock and other chart kinds (their picture), text along a path, 3-D.

## OpenDocument drawings

`officeport.convert("in.odg", "out.pdf")` (or `.otg`) reads the same package with `office:drawing` as its body: the
pages of a drawing are `draw:page` elements holding the shapes, connectors, text boxes, pictures, tables and styles a
presentation's slides hold, so the reader above draws them; presentation-only parts (notes, placeholders, transitions)
do not occur. Each page takes the size of its own master page's page layout, so pages of different sizes come out at
their own sizes. Tests in `tests/test_odp.py` (drawings built in code: two page sizes, shapes, a connector, a text box,
a picture, a template, refused mimetypes and bodies) each fail with their piece taken out.

LibreOffice Draw writes these files, so its own PDF is the truth and officeport can only match it. The sets are the
25 tuning and 28 held-out decks saved as `.odp` above, turned into drawings (the package's mimetype and body element
changed, then opened and saved as `.odg` by LibreOffice Draw, whose PDF of each is the reference); the held-out set was scored once when the reader was done:

| held-out, 28 drawings | lines in place | page starts | distance, median of drawings (p95) | page pictures (worst quarter) | words found |
|---|---|---|---|---|---|
| officeport | 74.9 % | 68.6 % | 2.72 pt (38.6) | 0.695 (0.522) | 98.0 % |
| LibreOffice (a second run of its own conversion) | 100 % | 100 % | 0 pt | 1.000 | 100 % |

Tuning set: 80.5 %, 67.8 %, 2.20 pt (32.4), 0.705 (0.537), 97.7 %. Page counts equal on 53 of 53 drawings. 1.13 s and 154 MB at the median against LibreOffice's 4.31 s and 519 MB (28 drawings, 3 runs taking turns).
300 damaged copies of the tuning drawings: 231 drawn, 69 refused, 0 crashes, 0 hangs. Known gaps against Draw: bullets
(the symbol font LibreOffice ships is not on every machine) and master title text sized differently on some drawings.

## Presentations written as OpenDocument presentations

`officeport.write_slides("in.pptx", "out.odp")` writes any presentation officeport reads (`.pptx`, `.pptm`, `.potx`,
`.ppsx`, `.ppt`, `.pps`, `.vsdx`, `.odp`, `.odg`) as an OpenDocument presentation (ODF 1.3), from the slide model
the drawing uses (`officeport.odpwrite`), each slide resolved as the painter resolves it: masters and layouts as
master pages at the slide size with their own shapes and backgrounds, shapes as custom shapes carrying the path the
painter draws and their text area, straight lines, groups, flips and rotation.

It writes text with paragraph, text and list
styles at the sizes PowerPoint draws (a saved autofit applied), bullets and numbers by level, placeholders as frames
with their class, solid and gradient fills, transparency, dashes, arrowheads, shadows, cropped pictures (SVG with
its bitmap), tables with spans, fills and borders, charts as chart objects with their own table, speaker notes,
hidden slides and slides that hide the master's shapes.

What it can't write is counted by name in the report (on the held-out decks: gradient stops between the two ends;
pictures cut to a shape, written as rectangles; built-in table styles not in the file; on the `.ppt` copies, one
shape type drawn as a rectangle). Hidden shapes are left out, as the painter leaves them out. Each rule has a test
in `tests/test_odpwrite.py` that fails with it taken out (`benchmarks/odpwrite_mutants.py`: 56 of 56 caught).

Measured once on the held-out decks: our `.odp` drawn to PDF by LibreOffice Impress and by officeport's own `.odp`
reader, scored against PowerPoint's PDFs, against LibreOffice's own conversion to `.odp` drawn by LibreOffice:

| set | drawn by | lines | starts | distance median / p95 | slide pictures (worst quarter) | words |
|---|---|---|---|---|---|---|
| 28 PowerPoint decks | LibreOffice | 84.9 % | 92.3 % | 3.00 / 33.0 pt | 0.685 (0.515) | 98.4 % |
| 28 PowerPoint decks | officeport | 87.5 % | 94.4 % | 1.09 / 29.0 pt | 0.788 (0.621) | 99.0 % |
| 28 PowerPoint decks | LibreOffice's own | 84.9 % | 93.6 % | 3.00 / 36.3 pt | 0.686 (0.531) | 97.6 % |
| the same as .ppt | LibreOffice | 78.9 % | 78.2 % | 4.04 / 48.4 pt | 0.653 (0.469) | 97.7 % |
| the same as .ppt | officeport | 81.9 % | 80.1 % | 2.54 / 40.2 pt | 0.733 (0.534) | 98.2 % |
| the same as .ppt | LibreOffice's own | 80.9 % | 79.1 % | 3.90 / 45.0 pt | 0.641 (0.451) | 96.9 % |

Drawn by officeport the written file is closer to PowerPoint than LibreOffice's own on every measure; drawn by
LibreOffice it is ahead on words and the far distances but behind on slide starts and pictures. All 56 files pass
the package check (mimetype first and stored, every part in the manifest, every XML part parsing), open in
LibreOffice without a repair and read back with the same slides, text and pictures; the package check and the
read-back also pass on 25 `.ppt`, 25 `.odg` and 42 `.vsdx` tuning files.

0.18 s and 84 MB a deck at the median against LibreOffice's 2.79 s and 548 MB (28 decks, 3 runs taking turns; faster
and lighter on 28 of 28). 300 damaged decks (`benchmarks/slide_damaged.py --write`): 182 written, 118 refused, 0
crashes, 0 hangs.

## Presentations written as PowerPoint presentations

`officeport.write_slides("in.odp", "out.pptx")` (or `fmt="pptx"`) writes any presentation officeport reads (`.ppt`,
`.pps`, `.odp`, `.odg`, `.vsdx`, and the PresentationML kinds) as a PowerPoint presentation (`officeport.pptxwrite`,
ECMA-376 5th edition).

The slide model is already PresentationML, so each slide goes into a fresh package with its layout, master and theme
(a theme made from the deck's colours and fonts when the source has none): every part named in `[Content_Types].xml`
and reached from a relationship, slide ids from 256 and master and layout ids from 2147483648, shape ids unique per
slide, each element's children in the schema's order with the pieces a reader needs made (non-visual properties, a
group's transform, a cell's text body, two gradient stops).

Markup-compatibility choices are resolved to their Fallback,
extension lists and other namespaces left out (but an SVG picture's own extension, so the SVG stays beside its
bitmap), pictures as media parts written once, tables, charts (a source chart part without its workbook; an `.odp`
chart object's values as a chart part with literal data and its text styles), web links, speaker notes with a notes
master, hidden slides and shapes.

An `.odp`'s shrink-to-fit is written as the font scale officeport's painter chose. Animations are left out (they
name shapes by their old ids), as are SmartArt frames; what can't be written is counted by name in the report.
`officeport.pptxwrite.check(path)` is the structural checker the tests run on every file written
(`tests/test_pptxwrite.py`: each rule shown failing on a package broken that one way). Each writer rule has a test
that fails with it taken out (`benchmarks/pptxwrite_mutants.py`: 39 of 39 caught).

Measured once on held-out decks: our `.pptx` drawn to PDF by officeport's `.pptx` reader and by LibreOffice Impress,
scored against PowerPoint's PDFs of the original decks, against LibreOffice's own conversion to `.pptx` drawn the
same two ways:

| set | drawn by | written by | lines | starts | distance median / p95 | slide pictures (worst quarter) | words |
|---|---|---|---|---|---|---|---|
| 28 decks as .ppt | officeport | officeport | 81.9 % | 80.1 % | 2.51 / 40.0 pt | 0.732 (0.531) | 98.2 % |
| 28 decks as .ppt | officeport | LibreOffice | 84.3 % | 80.9 % | 2.46 / 34.4 pt | 0.696 (0.495) | 98.5 % |
| 28 decks as .ppt | LibreOffice | officeport | 80.4 % | 78.7 % | 3.71 / 47.5 pt | 0.650 (0.464) | 97.8 % |
| 28 decks as .ppt | LibreOffice | LibreOffice | 80.6 % | 79.5 % | 4.12 / 46.1 pt | 0.649 (0.462) | 97.9 % |
| 28 decks as .odp | officeport | officeport | 87.2 % | 94.4 % | 1.50 / 26.2 pt | 0.751 (0.551) | 99.0 % |
| 28 decks as .odp | officeport | LibreOffice | 87.9 % | 94.4 % | 1.22 / 22.4 pt | 0.777 (0.592) | 99.1 % |
| 28 decks as .odp | LibreOffice | officeport | 85.3 % | 93.3 % | 3.14 / 35.6 pt | 0.666 (0.493) | 97.6 % |
| 28 decks as .odp | LibreOffice | LibreOffice | 83.9 % | 93.6 % | 2.92 / 36.6 pt | 0.682 (0.521) | 97.6 % |

officeport draws the written `.pptx` as it draws the source (24 of 25 `.ppt` tuning decks pixel-identical), so most
of each gap is how the two programs read the `.ppt` or `.odp`, not the writer. All 56 files pass the checker, open
in LibreOffice without a repair and read back with the same slides, text and pictures; the checker also passes on 25
`.pptx`, 25 `.odg` and 2 `.vsdx` tuning files.

A deck takes 0.21 s and 92 MB (from .ppt) or 0.35 s and 103 MB (from .odp) at the median against LibreOffice's 1.65
s and 474 MB or 2.55 s and 517 MB (28 decks each, 3 runs taking turns; faster and lighter on 28 of 28 both times).
300 damaged decks through the writer (150 `.odp` with `benchmarks/slide_damaged.py --write-pptx`, 150 `.ppt` with
`benchmarks/binary_damaged.py --into pptx`; a written package failing the checker counts as a crash): 190 written,
110 refused, 0 crashes, 0 hangs. PowerPoint itself was not available to open the files; nothing here proves
PowerPoint opens them without a repair prompt.
