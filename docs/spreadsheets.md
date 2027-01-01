# Spreadsheets

`officeport.sheet` reads a workbook into one model and writes it out again.

- In: xlsx, xlsm (macros left out) and xltx (ECMA-376 SpreadsheetML); xlsb (Excel's binary workbook,
  [MS-XLSB]); xls and xlt (Excel 97-2003, BIFF8 from [MS-XLS], read for printing and conversion); ods (OpenDocument 1.3); csv (its encoding and delimiter found; numbers, ISO dates and times and
  TRUE/FALSE typed); dbf (dBASE III to 7, FoxPro, Visual FoxPro, in the table's code page).
- Out: xlsx; ods; csv (UTF-8 with a byte order mark, the first sheet).

Kept: values and their types (numbers, text, true/false, errors, dates, times and durations, the 1904 date system),
formulas (Excel's grammar and OpenFormula translated both ways, shared formulas filled in, array formulas) with
their stored results, number formats (Excel codes and OpenDocument data styles both ways), fonts (name, size, bold, italic, underline, strike, colour, super- and subscript; theme and indexed colours resolved).

Also kept: fills, borders,
alignment (wrap, indent, rotation, shrink), cell protection flags, merged ranges, column widths, row heights, hidden
rows (also all of them to the sheet's end), columns and sheets, frozen panes, defined names, the active sheet,
right-to-left sheets, gridlines shown, and the page setup (paper, orientation, margins, scale or fit to pages,
printed gridlines, centring; headers and footers with their fonts, fields, first and even pages), grouped rows and
columns with the closed ones, tab colours, and the lock on a workbook's sheets (its password is named as left out;
.ods has no word for totals above or before their group, which is named too).

An ods written gives rows with wrapped text the height their lines need, since LibreOffice prints the heights a file
carries.

Conditional formatting (icon sets too; LibreOffice shows those that are turned round or hide the value as plain ones, which
the report says), and the pictures, charts, text boxes and shapes of .xlsx, .xlsb, .xls and .ods workbooks, are written to
xlsx and ods (charts linked to their cells where these hold what the chart shows, else with their values; in ods, scatter
and bubble charts have their values, and groups come apart into their objects).

From .ods the drawings over cells and those placed on the sheet are read: charts of the kinds listed for slides
(column, bar, line, area, pie, doughnut, radar, scatter, bubble and combinations, with titles, legend, colours, data
labels, stacking and a second value axis), shapes, lines and connectors with fill, line, arrows, turn and flip, text
boxes with their text, and groups. Not read, and named in the report: other chart kinds, embedded objects that are
not charts (drawn from their stand-in picture where the file has one), form controls, dimension lines and other
drawing kinds, and bullets and links inside shape text.

Pictures that fill a shape are read; 3-D and other looks the shape model lacks are not.

Comments on cells (author, text and its formatting; Excel's threaded comments as plain ones), data validation,
filters with their plain criteria (ticked values, one or two comparisons, top and bottom) and the sort state, and
sheet protection with what it still allows are read from .xlsx, .xlsm, .xlsb, .xls and .ods and written to .xlsx and
.ods; rows a filter hid stay hidden; from .xls the sort state is not read. A protection password goes from .xlsx and
.xlsb to .xlsx only, elsewhere the sheet is protected without one. .ods has no words for allowing formatting, links,
sorting or filtering on a protected sheet.

PDF pages show no comments, as Excel prints by default, and the report says so. Every .ods written says Excel's
rules for its formulas (`sheet.calc`): no case in comparisons, `*` and `?` in criteria, circular formulas with their
limits; an .ods read with other rules has the formulas they change named. What an .ods says of its printing is
followed and written: print ranges, header rows and columns, sheets not to be printed, headers and footers with
their fonts, fields, first and left pages (`sheet.odsprint`, `sheet.hfcode`).

Formatted empty cells that run to the sheet's right edge or end are kept as the columns' formatting; a fill or
border that can't be is named in the report. From .xlsb a column with two comparisons is named and left out, because
the specification does not settle whether both must hold or one.

Left out, each named in `wb.lost` with how often: macros, form controls, the conditional formatting rules and drawings that
can't be written, filter criteria by colour, icon, date or a moving range, split (not frozen)
windows, mixed formatting inside one cell in anything but .xlsx and .ods (the cell's own is kept), gradient fills (their first colour), what-if
tables (their values), formulas in a grammar other than OpenFormula (their values), chart and dialog sheets,
deleted dBASE records and memo fields. CSV holds values only, of the first sheet.

Damaged or hostile files give an `OfficeportError` within bounded time and memory: XML parts are streamed and may
not declare a document type, parts and repeated rows are capped, and a workbook holds at most 10 million cells.

## Measured against LibreOffice

Measured against LibreOffice on 42 generated workbooks (four of 40 rows, one of 2,000 and one of 50,000, each as
xlsx, xlsm, xltx, xlsb, ods, csv and dbf), 16 pairs, three runs taking turns. Content is read back by openpyxl
(an ods through LibreOffice's xlsx of it); the look is both outputs and the source drawn by LibreOffice and
PDFium, SSIM per page.

| pair | content kept, officeport / LibreOffice | look (SSIM) | time per file, median | memory, median |
|---|---|---|---|---|
| xlsx, xlsm, xltx to ods | 1,465,821 / 1,465,713 of 1,465,862 | 0.883 / 0.862 | 0.10 / 0.96 s | 79 / 350 MB |
| xlsb to ods | 1,465,821 / 1,465,804 | 0.893 / 0.863 | 0.10 / 0.95 s | 79 / 348 MB |
| xlsb to xlsx | 1,465,856 / 1,465,798 | 0.999 / 1.000 | 0.06 / 0.90 s | 56 / 336 MB |
| xlsm, xltx to xlsx | 1,465,856 / 1,465,827 | 0.985 / 1.000 | 0.06 / 0.90 to 0.94 s | 56 / 338 MB |
| ods to xlsx | 1,465,787 / 1,465,713 | 0.932 / 0.931 | 0.06 / 1.04 s | 57 / 337 MB |
| xlsm, xltx, xlsb to csv | 700,519 / 601,771 of 700,519 | | 0.05 to 0.06 / 0.86 to 0.88 s | 56 / 324 to 326 MB |
| dbf to xlsx | 501,225 / 432,995 of 501,585 | | 0.05 / 0.83 s | 56 / 303 MB |
| csv to ods | 496,220 / 387,218 of 544,021 | | 0.05 / 0.87 s | 56 / 326 MB |

The xlsm and xltx to xlsx look sits under LibreOffice's because LibreOffice lays out an xlsx 0.25 pt lower when its
`docProps/app.xml` doesn't name Microsoft Excel (the test files name it; officeport's output names officeport): an
xlsb source, which names no application, ties. The look of csv and dbf is LibreOffice's own reading of the file
and is not judged. A 50,000-row ods converts slower than in LibreOffice (5.9 s against 3.3 s). Every xlsx and ods written opens in
LibreOffice and openpyxl. The scorer and the test set's generator are in [Latheport](https://github.com/crisptech/Latheport) (`benchmarks/scorecard/`).

## Spreadsheets as pages

`officeport.convert("in.xlsx", "out.pdf")` (or .xlsm .xltx .xlsb .ods .csv .dbf) lays a workbook out as Excel prints
it, from ECMA-376, [MS-XLSX], [MS-OI29500] and what Excel's own PDFs show: column widths and row heights in Excel's
pixel sizes for the workbook's font, print areas and print titles, manual and automatic page breaks, scale and fit
to pages (the largest whole percent that fits), down-then-over or over-then-down page order, the first page number,
centring, right-to-left sheets printed from the right margin, headers and footers with their codes (&P &N &A &F &D
&T, fonts, sizes, colours; first and even pages), printed gridlines and row and column headings.

It also prints fills, borders,
merged cells, text running over empty neighbours, `####` for numbers that don't fit, General shown in the digits a
column has room for, number formats, wrapped, turned and stacked text, pictures, and charts drawn from their values.

The text is searchable and the fonts are embedded. A dBASE table, which carries no widths, gets columns as wide as
their widest shown text; a CSV shows dates and times in the PC's own short formats. `convert_workbook(wb,
"out.pdf")` does the same for a workbook already read. The report names what isn't laid out yet: mixed formatting in
stacked or right-to-left cells (drawn in the cell's own), table styles, rules of conditional formatting with
functions `sheet.compute` doesn't work out, such as OFFSET, or with ranges as arrays (in .xlsb also icon sets
without icons of their own, because the specification leaves their direction unsure), and pictures in headers and
footers.

Measured against Excel's own PDFs of 9 public workbooks no rule was tuned on, with LibreOffice on the same
files (cell text items matched on the same page, their
distance, SSIM per page; controls: the truth against itself perfect, against another workbook 1.7 %, a 3 pt shift
read as 3.00 pt):

| set | Excel's page count | cell text on the same page | distance, median (p95) | SSIM mean, worst quarter |
|---|---|---|---|---|
| saved by Excel (5), officeport | 5 of 5 | 94.8 % | 3.93 pt (6.64) | 0.146, 0.121 |
| saved by Excel (5), LibreOffice | 5 of 5 | 94.8 % | 5.51 pt (13.35) | 0.097, 0.062 |
| through PDFMaker (4), officeport | 3 of 4 | 0.6 % | 23.2 pt (336.7) | 0.131, 0.044 |
| through PDFMaker (4), LibreOffice | 4 of 4 | 1.3 % | 11.4 pt (335.8) | 0.139, 0.041 |

PDFMaker's text layer doesn't split into cells for either engine, so its text measures say little. One of those
workbooks, printed at a fixed 39 %, takes a page more than Excel's (8 against 7). Over 36 workbooks (27 generated,
9 public; three runs taking turns) a workbook takes 0.45 s against 1.14 s and 59 MB against 275 MB (medians);
the 50-page one takes 3.6 s against 2.6 s. Damaged workbooks give an `OfficeportError`, never a crash or a hang:
600 damaged copies of the test set, 410 laid out, 190 refused, slowest 0.95 s.
