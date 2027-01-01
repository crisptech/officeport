# officeport

A Python library that lays out office documents, spreadsheets, presentations and drawings as PDF pages with real,
searchable text, for developers who need that without LibreOffice. It is written for
[Latheport](https://github.com/crisptech/Latheport).

## Install

```
pip install https://github.com/crisptech/typeport/releases/download/v0.1.0/typeport-0.1.0-py3-none-win_amd64.whl
pip install git+https://github.com/crisptech/officeport@v0.1.0
```

This installs officeport with bookport (the PDF writer), Pillow (pictures) and, on 64-bit Windows,
[typeport](https://github.com/crisptech/typeport) (fonts and text). The first line is the Windows wheel of typeport;
elsewhere build typeport first. Installing from `git+` needs Git.

## Use

```python
import officeport

report = officeport.convert("in.docx", "out.pdf")
print(report["pages"], report["fonts_missing"], report["unsupported"])
```

```
python -m officeport in.docx out.pdf --report
```

The file name's extension says what the file is (`kind=` says it when the name does not). The report gives the page
count, the fonts the file asks for and those not installed, and what the file needs that is not done yet. A damaged
file raises `OfficeportError`.

More calls, for workbooks, presentations and writing other formats, are in [docs/api.md](docs/api.md).

## What it reads and writes

| input | to PDF | also written as |
|---|---|---|
| Word `.docx` `.docm` `.dotx`, OpenDocument text `.odt` `.ott`, `.rtf` | yes | `.docx`, `.odt`, `.rtf`, `.txt`, `.html` |
| Word 97-2003 `.doc` `.dot` | yes | the same |
| Hangul `.hwp` `.hwpx` | yes | the same |
| WordPerfect `.wpd` `.wp5` `.w51` (5.0 and later, text and tables) | yes | the same |
| Spreadsheets `.xlsx` `.xlsm` `.xltx` `.xlsb` `.xls` `.xlt` `.ods` `.csv` `.dbf` | yes | `.xlsx`, `.ods`, `.csv` |
| PowerPoint `.pptx` `.pptm` `.potx` `.potm` `.ppsx` `.ppsm` `.ppt` `.pps` `.pot` | yes | `.odp`, `.pptx` |
| OpenDocument presentations and drawings `.odp` `.otp` `.odg` `.otg` | yes | `.odp`, `.pptx` |
| Visio `.vsdx` `.vsdm` `.vstx` `.vstm` `.vssx` `.vssm` | yes | `.odp`, `.pptx` |

`.docm`/`.dotx`, `.pptm`/`.potx`/`.ppsx` and `.xlsm`/`.xltx` can also be rewritten as `.docx`, `.pptx` and `.xlsx`,
with every part kept byte for byte and the macro project left out.

## What it does not do

- Text documents: 3-D charts are drawn flat and surface charts not at all; no hyphenation; table columns are not sized
  to their content; comments are left out when writing, and tracked changes come out as accepted.
- Presentations: 3-D effects, glow, soft edges, reflections and inner shadows are not drawn.
- Hangul: equations, OLE objects, charts, polygons, arcs and curves are not drawn.
- Visio: effects other than outer shadows, line jumps, text on a path, and the binary `.vsd`.
- Encrypted `.doc` and `.ppt` files and password-protected WordPerfect files are refused.
- WordPerfect 4.2 and earlier is not read.

The full lists are in [docs/word-documents.md](docs/word-documents.md#what-is-not-done-yet) and the other pages below.

## Results

Each program's PDF was scored against the PDF that the original application made (Word, PowerPoint, Excel, Visio or
Hancom's), on held-out files that no rule was tuned on. "Lines" is the share of that PDF's text lines found as the
same line on the same page.

| held-out set | measure | officeport | LibreOffice |
|---|---|---|---|
| 30 `.docx` | lines | 87.8 % | 74.7 % |
| 30 `.odt` (LibreOffice made a PDF of 29) | lines | 85.0 % | 74.7 % |
| 30 `.rtf` | lines | 63.0 % | 33.3 % |
| 17 `.doc` saved by Word | lines | 78.9 % | 80.7 % |
| 17 `.doc` saved by Word | distance of matching lines, median | 26.8 pt | 4.6 pt |
| 30 `.pptx` decks | lines | 90.8 % | 74.8 % |
| 28 `.odp` decks | lines | 87.6 % | 84.9 % |
| 38 Visio drawings, against their stored previews | picture similarity | 0.262 | 0.323 (35 drawn) |
| 23 Hangul files | lines | 33.6 % | opened none |

LibreOffice is closer on `.doc` files and on the Visio previews. The version is 25.2 where a measurement records one
(ODT, RTF, ODP and Hangul). Hangul documents are far from Hancom's pages. On the 30 Word documents officeport took
0.44 s and 49 MB per document (median) against LibreOffice's 1.65 s and 341 MB.

## More

- [docs/api.md](docs/api.md): the calls and the command line
- [docs/word-documents.md](docs/word-documents.md): what is read and laid out in text documents
- [docs/word-layout.md](docs/word-layout.md): what Word does that the standard does not say
- [docs/spreadsheets.md](docs/spreadsheets.md): the workbook model and printed pages
- [docs/presentations.md](docs/presentations.md): PowerPoint and OpenDocument slides and drawings
- [docs/visio.md](docs/visio.md): Visio drawings
- [docs/converting.md](docs/converting.md): writing documents in other formats
- [docs/measured.md](docs/measured.md): how it is measured, and the full tables
- [CHANGELOG.md](CHANGELOG.md), [CONTRIBUTING.md](CONTRIBUTING.md), [SECURITY.md](SECURITY.md)

## Requirements

Python 3.10 or later, with bookport, typeport and Pillow. The tests run on Windows with Python 3.10 and 3.13. Text in
scripts whose letters join or change places is shaped by DirectWrite on Windows and HarfBuzz on Linux.

## License

[MIT](LICENSE), copyright Crisp Tech.

`src/officeport/_presets.py` holds preset shape definitions taken from ECMA-376 Part 1
(presetShapeDefinitions.xml), copyright Ecma International, used under Ecma's license for products that implement the
standard. The file carries Ecma's notice and license in full ([NOTICE-ECMA.txt](NOTICE-ECMA.txt)). It is the
standard's text unchanged; the two mistakes found in it (pie's text rectangle, and upArrow missing) are made up for in
`geometry.py`.
