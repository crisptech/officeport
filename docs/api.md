# Calls and command line

## Command line

```
python -m officeport in.docx out.pdf --report     # any input officeport reads
python -m officeport in.docx out.odt              # a text document as .docx, .odt, .rtf, .txt or .html
python -m officeport in.xls out.xlsx              # a workbook as .xlsx, .ods, .csv or .tsv
python -m officeport in.pptx out.odp              # a presentation or drawing as .odp or .pptx
```

The names' extensions say what the files are. An output named like the input is refused, here and in every call
below.

The installed `officeport` command is the same.

## Python

```python
import officeport

report = officeport.convert("in.docx", "out.pdf")   # pages, fonts asked for and missing, what is not done
officeport.convert("in.rtf", "out.pdf")              # or .odt; kind= names the kind when the file name doesn't
officeport.convert_slides("in.pptx", "out.pdf")      # a presentation, one page a shown slide (convert takes it too)
officeport.convert("in.odp", "out.pdf")              # an OpenDocument presentation (.odp, .otp)
officeport.convert("in.odg", "out.pdf")              # an OpenDocument drawing (.odg, .otg), each page at its own size
officeport.convert("in.vsdx", "out.pdf")             # a Visio drawing, with its background pages
officeport.write_slides("in.pptx", "out.odp")        # a presentation or drawing as .odp
officeport.write_slides("in.odp", "out.pptx")        # or as .pptx
officeport.to_docx("in.docm", "out.docx")            # the same document without its macros (or a .dotx's)
officeport.to_pptx("in.potx", "out.pptx")            # PowerPoint (.pptm .potx .ppsx)
officeport.to_xlsx("in.xlsm", "out.xlsx")            # Excel (.xlsm .xltx)
officeport.write_workbook("in.xls", "out.xlsx")      # a workbook as .xlsx, .ods, .csv or .tsv
officeport.write_document("in.odt", "out.docx")      # a text document as .docx, .odt, .rtf, .txt or .html
officeport.read_document("in.docx")                  # the document model

from officeport import sheet
wb = sheet.read("in.xlsb")                           # or .xlsx .xlsm .xltx .ods .csv .dbf .xls
sheet.write(wb, "out.ods")                           # or .xlsx .csv
officeport.convert("in.xlsx", "out.pdf")             # a workbook as printed pages
print(wb.lost)                                       # what the model left out, with counts
```

`officeport.convert_workbook(wb, "out.pdf")` prints a workbook that is already read.

Errors are `officeport.OfficeportError`. Setting the environment variable `OFFICEPORT_DEBUG=1` shows where a layout
error came from.
