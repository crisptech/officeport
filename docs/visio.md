# Visio drawings

`officeport.convert("in.vsdx", "out.pdf")` (also `.vsdm`, `.vstx`, `.vstm`, `.vssx`, `.vssm`) reads the drawing
([MS-VSDX]) into the slide model above: one page per foreground page, at its own size and drawing scale, with its
background pages behind it. A shape's cells come from the shape, then its master shape, then its style sheets (line,
fill and text parents apart), with rows and sections merged by index and deleted ones dropped. Themed cells take the
theme through the quick style cells: colours 0 to 7 and the variation colours 100 to 106, line and fill styles 1 to
6 and the variation styles 100 to 103 (a variation index of 65534 follows the page).

In a file with no theme, Themed cells take [MS-VSDX]'s "No Theme" values: fixed fill, line, shadow and text colours,
the other line, fill and shadow cells from the root style sheet. Geometry: MoveTo, LineTo, ArcTo, EllipticalArcTo,
NURBSTo, PolylineTo, splines (as lines through their knots), Ellipse, InfiniteLine and the Rel* rows; filled
sections are filled together even-odd, open ones are not filled, and Rounding rounds the corners.

Lines (weight, colour, pattern, cap, arrowheads at Visio's sizes; patterns 2, 3 and 23 with the dash and gap lengths
Visio's own PDFs use, in line weights, the others as the nearest preset), shadows (the Shadow cells or the page's
default shadow, or the theme's effect style for Themed cells, drawn under the shape at its offset, colour,
transparency and scale; blur drawn sharp, oblique shadows straight, inner shadows left out), solid, pattern and
gradient fills, text blocks (their own transform, character and paragraph rows, fields, text background, margins;
flipped shapes keep their text readable), groups and pictures. Hidden or non-printing layers and non-printing shapes
are left out.

Tests are in `tests/test_vsdx.py`, with drawings built in code by `tests/vsdxmake.py`.

Public drawings with Visio's own PDF are scarce: 2 to tune on and 1 held out. Visio also saves a preview of the
first page in each file (`docProps/thumbnail.emf`, one bitmap of about 100 pixels, cropped to the drawn extent), so
38 more held-out drawings from 18 sources were scored against it, each engine's page 1 cropped to what it drew and
brought to the preview's pixels (`benchmarks/vsdx_previews.py`, which also scores the PDF pairs). Held-out results:

| held out | officeport | LibreOffice Draw |
|---|---|---|
| Visio's PDF, 1 drawing: lines in place | 84.1 % | 73.9 % |
| distance median (p95) | 0.80 pt (1.92) | 1.53 pt (5.36) |
| page picture | 0.781 | 0.686 |
| Visio's previews, 38 drawings: SSIM over ink | 0.262 | 0.323 (35 drawn) |
| edge agreement | 0.106 | 0.111 |
| colour difference (lower is better) | 32.1 | 38.3 |
| previews, by source (18): SSIM better / tie / worse | 10 / 2 / 6 | |

Looked at by eye, 8 tuning previews agree with the measure on 7, the eighth a near tie it gives LibreOffice; where
LibreOffice fills shapes solid black the measure favours officeport. On the PDF pair officeport is closer on every
measure but further on the previews, mostly from drawings whose chart pictures it does not draw yet. LibreOffice
draws Visio pages dark when Windows apps use the dark colour scheme, so the scoring profile pins its light
appearance. 0.37 s and 37 MB a drawing at the median against LibreOffice's 1.02 s and 250 MB (41 drawings, 3 runs
taking turns; faster and lighter on 38 of 38).

300 damaged drawings: 0 crashes, 0 hangs (193 drawn, 107 refused). Not done: effects other than outer shadows (blur,
glow, bevels), line jumps, text on a path, OLE objects other than pictures, and the legacy binary `.vsd`.
