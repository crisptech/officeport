"""PowerPoint's built-in table styles, for a .pptx that names one by its GUID without carrying its definition in
tableStyles.xml. Each family is one definition with its accent left open; every GUID here is one whose definition
PowerPoint itself wrote into the tableStyles.xml of a tuning deck. Other built-in styles stay unknown (and are
reported) rather than have their colours guessed."""

from __future__ import annotations

from .package import parse_xml

_THEMED1 = ('<tblBg><fillRef idx="2"><schemeClr val="{x}"/></fillRef><effectRef idx="1"><schemeClr val="{x}"/></effectRef></tblBg>'
    '<wholeTbl><tcTxStyle><fontRef idx="minor"><scrgbClr r="0" g="0" b="0"/></fontRef><schemeClr val="dk1"/></tcTxStyle>'
    '<tcStyle><tcBdr><left><lnRef idx="1"><schemeClr val="{x}"/></lnRef></left><right><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></right><top><lnRef idx="1"><schemeClr val="{x}"/></lnRef></top><bottom><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></bottom><insideH><lnRef idx="1"><schemeClr val="{x}"/></lnRef></insideH><insideV>'
    '<lnRef idx="1"><schemeClr val="{x}"/></lnRef></insideV></tcBdr><fill><noFill/></fill></tcStyle></wholeTbl><band1H>'
    '<tcStyle><fill><solidFill><schemeClr val="{x}"><alpha val="40000"/></schemeClr></solidFill></fill></tcStyle></band1H>'
    '<band1V><tcStyle><tcBdr><top><lnRef idx="1"><schemeClr val="{x}"/></lnRef></top><bottom><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></bottom></tcBdr><fill><solidFill><schemeClr val="{x}">'
    '<alpha val="40000"/></schemeClr></solidFill></fill></tcStyle></band1V><lastCol><tcTxStyle b="on"/><tcStyle><tcBdr>'
    '<left><lnRef idx="2"><schemeClr val="{x}"/></lnRef></left><right><lnRef idx="1"><schemeClr val="{x}"/></lnRef></right>'
    '<top><lnRef idx="1"><schemeClr val="{x}"/></lnRef></top><bottom><lnRef idx="1"><schemeClr val="{x}"/></lnRef></bottom>'
    '<insideH><lnRef idx="1"><schemeClr val="{x}"/></lnRef></insideH><insideV><ln>'
    '<noFill/></ln></insideV></tcBdr></tcStyle></lastCol><firstCol><tcTxStyle b="on"/><tcStyle><tcBdr><left><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></left><right><lnRef idx="2"><schemeClr val="{x}"/></lnRef></right><top><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></top><bottom><lnRef idx="1"><schemeClr val="{x}"/></lnRef></bottom><insideH>'
    '<lnRef idx="1"><schemeClr val="{x}"/></lnRef></insideH><insideV><ln>'
    '<noFill/></ln></insideV></tcBdr></tcStyle></firstCol><lastRow><tcTxStyle b="on"/><tcStyle><tcBdr><left><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></left><right><lnRef idx="1"><schemeClr val="{x}"/></lnRef></right><top><lnRef idx="2">'
    '<schemeClr val="{x}"/></lnRef></top><bottom><lnRef idx="2"><schemeClr val="{x}"/></lnRef></bottom><insideH><ln>'
    '<noFill/></ln></insideH><insideV><ln><noFill/></ln></insideV></tcBdr><fill><noFill/></fill></tcStyle></lastRow>'
    '<firstRow><tcTxStyle b="on"><fontRef idx="minor"><scrgbClr r="0" g="0" b="0"/></fontRef>'
    '<schemeClr val="lt1"/></tcTxStyle><tcStyle><tcBdr><left><lnRef idx="1"><schemeClr val="{x}"/></lnRef></left><right>'
    '<lnRef idx="1"><schemeClr val="{x}"/></lnRef></right><top><lnRef idx="1"><schemeClr val="{x}"/></lnRef></top><bottom>'
    '<lnRef idx="2"><schemeClr val="lt1"/></lnRef></bottom><insideH><ln><noFill/></ln></insideH><insideV><ln>'
    '<noFill/></ln></insideV></tcBdr><fill><solidFill><schemeClr val="{x}"/></solidFill></fill></tcStyle></firstRow>')
_THEMED2 = ('<tblBg><fillRef idx="3"><schemeClr val="{x}"/></fillRef><effectRef idx="3"><schemeClr val="{x}"/></effectRef></tblBg>'
    '<wholeTbl><tcTxStyle><fontRef idx="minor"><scrgbClr r="0" g="0" b="0"/></fontRef><schemeClr val="lt1"/></tcTxStyle>'
    '<tcStyle><tcBdr><left><lnRef idx="1"><schemeClr val="{x}"><tint val="50000"/></schemeClr></lnRef></left><right>'
    '<lnRef idx="1"><schemeClr val="{x}"><tint val="50000"/></schemeClr></lnRef></right><top><lnRef idx="1">'
    '<schemeClr val="{x}"><tint val="50000"/></schemeClr></lnRef></top><bottom><lnRef idx="1"><schemeClr val="{x}">'
    '<tint val="50000"/></schemeClr></lnRef></bottom><insideH><ln><noFill/></ln></insideH><insideV><ln>'
    '<noFill/></ln></insideV></tcBdr><fill><noFill/></fill></tcStyle></wholeTbl><band1H><tcStyle><fill><solidFill>'
    '<schemeClr val="lt1"><alpha val="20000"/></schemeClr></solidFill></fill></tcStyle></band1H><band1V><tcStyle><fill>'
    '<solidFill><schemeClr val="lt1"><alpha val="20000"/></schemeClr></solidFill></fill></tcStyle></band1V><lastCol>'
    '<tcTxStyle b="on"/><tcStyle><tcBdr><left><lnRef idx="2">'
    '<schemeClr val="lt1"/></lnRef></left></tcBdr></tcStyle></lastCol><firstCol><tcTxStyle b="on"/><tcStyle><tcBdr><right>'
    '<lnRef idx="2"><schemeClr val="lt1"/></lnRef></right></tcBdr></tcStyle></firstCol><lastRow><tcTxStyle b="on"/>'
    '<tcStyle><tcBdr><top><lnRef idx="2"><schemeClr val="lt1"/></lnRef></top></tcBdr><fill>'
    '<noFill/></fill></tcStyle></lastRow><seCell><tcStyle><tcBdr><left><ln><noFill/></ln></left><top><ln>'
    '<noFill/></ln></top></tcBdr></tcStyle></seCell><swCell><tcStyle><tcBdr><right><ln><noFill/></ln></right><top><ln>'
    '<noFill/></ln></top></tcBdr></tcStyle></swCell><firstRow><tcTxStyle b="on"/><tcStyle><tcBdr><bottom><lnRef idx="3">'
    '<schemeClr val="lt1"/></lnRef></bottom></tcBdr><fill><noFill/></fill></tcStyle></firstRow><neCell><tcStyle><tcBdr>'
    '<bottom><ln><noFill/></ln></bottom></tcBdr></tcStyle></neCell>')
_LIGHT1 = ('<wholeTbl><tcTxStyle><fontRef idx="minor"><scrgbClr r="0" g="0" b="0"/></fontRef><schemeClr val="tx1"/></tcTxStyle>'
    '<tcStyle><tcBdr><left><ln><noFill/></ln></left><right><ln><noFill/></ln></right><top><ln w="12700"><solidFill>'
    '<schemeClr val="{x}"/></solidFill></ln></top><bottom><ln w="12700"><solidFill>'
    '<schemeClr val="{x}"/></solidFill></ln></bottom><insideH><ln><noFill/></ln></insideH><insideV><ln>'
    '<noFill/></ln></insideV></tcBdr><fill><noFill/></fill></tcStyle></wholeTbl><band1H><tcStyle><fill><solidFill>'
    '<schemeClr val="{x}"><alpha val="20000"/></schemeClr></solidFill></fill></tcStyle></band1H><band1V><tcStyle><fill>'
    '<solidFill><schemeClr val="{x}"><alpha val="20000"/></schemeClr></solidFill></fill></tcStyle></band1V><lastCol>'
    '<tcTxStyle b="on"/><tcStyle/></lastCol><firstCol><tcTxStyle b="on"/><tcStyle/></firstCol><lastRow><tcTxStyle b="on"/>'
    '<tcStyle><tcBdr><top><ln w="12700"><solidFill><schemeClr val="{x}"/></solidFill></ln></top></tcBdr><fill>'
    '<noFill/></fill></tcStyle></lastRow><firstRow><tcTxStyle b="on"/><tcStyle><tcBdr><bottom><ln w="12700"><solidFill>'
    '<schemeClr val="{x}"/></solidFill></ln></bottom></tcBdr><fill><noFill/></fill></tcStyle></firstRow>')
_LIGHT2 = ('<wholeTbl><tcTxStyle><fontRef idx="minor"><scrgbClr r="0" g="0" b="0"/></fontRef><schemeClr val="tx1"/></tcTxStyle>'
    '<tcStyle><tcBdr><left><lnRef idx="1"><schemeClr val="{x}"/></lnRef></left><right><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></right><top><lnRef idx="1"><schemeClr val="{x}"/></lnRef></top><bottom><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></bottom><insideH><ln><noFill/></ln></insideH><insideV><ln>'
    '<noFill/></ln></insideV></tcBdr><fill><noFill/></fill></tcStyle></wholeTbl><band1H><tcStyle><tcBdr><top>'
    '<lnRef idx="1"><schemeClr val="{x}"/></lnRef></top><bottom><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></bottom></tcBdr></tcStyle></band1H><band1V><tcStyle><tcBdr><left><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></left><right><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></right></tcBdr></tcStyle></band1V><band2V><tcStyle><tcBdr><left><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></left><right><lnRef idx="1">'
    '<schemeClr val="{x}"/></lnRef></right></tcBdr></tcStyle></band2V><lastCol><tcTxStyle b="on"/><tcStyle/></lastCol>'
    '<firstCol><tcTxStyle b="on"/><tcStyle/></firstCol><lastRow><tcTxStyle b="on"/><tcStyle><tcBdr><top>'
    '<ln w="50800" cmpd="dbl"><solidFill><schemeClr val="{x}"/></solidFill></ln></top></tcBdr></tcStyle></lastRow>'
    '<firstRow><tcTxStyle b="on"><fontRef idx="minor"><scrgbClr r="0" g="0" b="0"/></fontRef>'
    '<schemeClr val="bg1"/></tcTxStyle><tcStyle><fillRef idx="1"><schemeClr val="{x}"/></fillRef></tcStyle></firstRow>')
_MEDIUM2 = ('<wholeTbl><tcTxStyle><fontRef idx="minor"><prstClr val="black"/></fontRef><schemeClr val="dk1"/></tcTxStyle><tcStyle>'
    '<tcBdr><left><ln w="12700"><solidFill><schemeClr val="lt1"/></solidFill></ln></left><right><ln w="12700"><solidFill>'
    '<schemeClr val="lt1"/></solidFill></ln></right><top><ln w="12700"><solidFill>'
    '<schemeClr val="lt1"/></solidFill></ln></top><bottom><ln w="12700"><solidFill>'
    '<schemeClr val="lt1"/></solidFill></ln></bottom><insideH><ln w="12700"><solidFill>'
    '<schemeClr val="lt1"/></solidFill></ln></insideH><insideV><ln w="12700"><solidFill>'
    '<schemeClr val="lt1"/></solidFill></ln></insideV></tcBdr><fill><solidFill><schemeClr val="{x}">'
    '<tint val="20000"/></schemeClr></solidFill></fill></tcStyle></wholeTbl><band1H><tcStyle><fill><solidFill>'
    '<schemeClr val="{x}"><tint val="40000"/></schemeClr></solidFill></fill></tcStyle></band1H><band1V><tcStyle><fill>'
    '<solidFill><schemeClr val="{x}"><tint val="40000"/></schemeClr></solidFill></fill></tcStyle></band1V><lastCol>'
    '<tcTxStyle b="on"><fontRef idx="minor"><prstClr val="black"/></fontRef><schemeClr val="lt1"/></tcTxStyle><tcStyle>'
    '<fill><solidFill><schemeClr val="{x}"/></solidFill></fill></tcStyle></lastCol><firstCol><tcTxStyle b="on">'
    '<fontRef idx="minor"><prstClr val="black"/></fontRef><schemeClr val="lt1"/></tcTxStyle><tcStyle><fill><solidFill>'
    '<schemeClr val="{x}"/></solidFill></fill></tcStyle></firstCol><lastRow><tcTxStyle b="on"><fontRef idx="minor">'
    '<prstClr val="black"/></fontRef><schemeClr val="lt1"/></tcTxStyle><tcStyle><tcBdr><top><ln w="38100"><solidFill>'
    '<schemeClr val="lt1"/></solidFill></ln></top></tcBdr><fill><solidFill>'
    '<schemeClr val="{x}"/></solidFill></fill></tcStyle></lastRow><firstRow><tcTxStyle b="on"><fontRef idx="minor">'
    '<prstClr val="black"/></fontRef><schemeClr val="lt1"/></tcTxStyle><tcStyle><tcBdr><bottom><ln w="38100"><solidFill>'
    '<schemeClr val="lt1"/></solidFill></ln></bottom></tcBdr><fill><solidFill>'
    '<schemeClr val="{x}"/></solidFill></fill></tcStyle></firstRow>')
_MEDIUM4 = ('<wholeTbl><tcTxStyle><fontRef idx="minor"><scrgbClr r="0" g="0" b="0"/></fontRef><schemeClr val="dk1"/></tcTxStyle>'
    '<tcStyle><tcBdr><left><ln w="12700"><solidFill><schemeClr val="{x}"/></solidFill></ln></left><right><ln w="12700">'
    '<solidFill><schemeClr val="{x}"/></solidFill></ln></right><top><ln w="12700"><solidFill>'
    '<schemeClr val="{x}"/></solidFill></ln></top><bottom><ln w="12700"><solidFill>'
    '<schemeClr val="{x}"/></solidFill></ln></bottom><insideH><ln w="12700"><solidFill>'
    '<schemeClr val="{x}"/></solidFill></ln></insideH><insideV><ln w="12700"><solidFill>'
    '<schemeClr val="{x}"/></solidFill></ln></insideV></tcBdr><fill><solidFill><schemeClr val="{x}">'
    '<tint val="20000"/></schemeClr></solidFill></fill></tcStyle></wholeTbl><band1H><tcStyle><fill><solidFill>'
    '<schemeClr val="{x}"><tint val="40000"/></schemeClr></solidFill></fill></tcStyle></band1H><band1V><tcStyle><fill>'
    '<solidFill><schemeClr val="{x}"><tint val="40000"/></schemeClr></solidFill></fill></tcStyle></band1V><lastCol>'
    '<tcTxStyle b="on"/><tcStyle/></lastCol><firstCol><tcTxStyle b="on"/><tcStyle/></firstCol><lastRow><tcTxStyle b="on"/>'
    '<tcStyle><tcBdr><top><ln w="25400"><solidFill><schemeClr val="{x}"/></solidFill></ln></top></tcBdr><fill><solidFill>'
    '<schemeClr val="{x}"><tint val="20000"/></schemeClr></solidFill></fill></tcStyle></lastRow><firstRow>'
    '<tcTxStyle b="on"/><tcStyle><fill><solidFill><schemeClr val="{x}">'
    '<tint val="20000"/></schemeClr></solidFill></fill></tcStyle></firstRow>')
_DARK1 = ('<wholeTbl><tcTxStyle><fontRef idx="minor"><scrgbClr r="0" g="0" b="0"/></fontRef><schemeClr val="lt1"/></tcTxStyle>'
    '<tcStyle><tcBdr><left><ln><noFill/></ln></left><right><ln><noFill/></ln></right><top><ln><noFill/></ln></top><bottom>'
    '<ln><noFill/></ln></bottom><insideH><ln><noFill/></ln></insideH><insideV><ln><noFill/></ln></insideV></tcBdr><fill>'
    '<solidFill><schemeClr val="{x}"/></solidFill></fill></tcStyle></wholeTbl><band1H><tcStyle><fill><solidFill>'
    '<schemeClr val="{x}"><shade val="60000"/></schemeClr></solidFill></fill></tcStyle></band1H><band1V><tcStyle><fill>'
    '<solidFill><schemeClr val="{x}"><shade val="60000"/></schemeClr></solidFill></fill></tcStyle></band1V><lastCol>'
    '<tcTxStyle b="on"/><tcStyle><tcBdr><left><ln w="25400"><solidFill>'
    '<schemeClr val="lt1"/></solidFill></ln></left></tcBdr><fill><solidFill><schemeClr val="{x}">'
    '<shade val="60000"/></schemeClr></solidFill></fill></tcStyle></lastCol><firstCol><tcTxStyle b="on"/><tcStyle><tcBdr>'
    '<right><ln w="25400"><solidFill><schemeClr val="lt1"/></solidFill></ln></right></tcBdr><fill><solidFill>'
    '<schemeClr val="{x}"><shade val="60000"/></schemeClr></solidFill></fill></tcStyle></firstCol><lastRow>'
    '<tcTxStyle b="on"/><tcStyle><tcBdr><top><ln w="25400"><solidFill><schemeClr val="lt1"/></solidFill></ln></top></tcBdr>'
    '<fill><solidFill><schemeClr val="{x}"><shade val="40000"/></schemeClr></solidFill></fill></tcStyle></lastRow><seCell>'
    '<tcStyle><tcBdr><left><ln><noFill/></ln></left></tcBdr></tcStyle></seCell><swCell><tcStyle><tcBdr><right><ln>'
    '<noFill/></ln></right></tcBdr></tcStyle></swCell><firstRow><tcTxStyle b="on"/><tcStyle><tcBdr><bottom><ln w="25400">'
    '<solidFill><schemeClr val="lt1"/></solidFill></ln></bottom></tcBdr><fill><solidFill>'
    '<schemeClr val="dk1"/></solidFill></fill></tcStyle></firstRow><neCell><tcStyle><tcBdr><left><ln>'
    '<noFill/></ln></left></tcBdr></tcStyle></neCell><nwCell><tcStyle><tcBdr><right><ln>'
    '<noFill/></ln></right></tcBdr></tcStyle></nwCell>')

_FAMILIES = {
    # family: (definition, {accent number or 0 for the style without an accent: GUID}, the colour that stands for 0)
    "Themed Style 1": (_THEMED1, {1: "3C2FFA5D-87B4-456A-9821-1D502468CF0F", 2: "284E427A-3D55-4303-BF80-6455036E1DE7",
                                  6: "08FB837D-C827-4EFA-A057-4D05807E0F7C"}, None),
    "Themed Style 2": (_THEMED2, {1: "D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7"}, None),
    "Light Style 1": (_LIGHT1, {0: "9D7B26C5-4107-4FEC-AEDC-1716B250A1EF", 1: "3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5",
                                6: "68D230F3-CF80-4859-8CE7-A43EE81993B5"}, "tx1"),
    "Light Style 2": (_LIGHT2, {0: "7E9639D4-E3E2-4D34-9284-5A2195B3D0D7", 1: "69012ECD-51FC-41F1-AA8D-1B2483CD663E",
                                3: "F2DE63D5-997A-4646-A377-4702673A728D"}, "tx1"),
    "Medium Style 2": (_MEDIUM2, {0: "073A0DAA-6AF3-43AB-8588-CEC1D06C72B9", 1: "5C22544A-7EE6-4342-B048-85BDC9FD1C3A",
                                  2: "21E4AEA4-8DFA-4A89-87EB-49C32662AFE0", 3: "F5AB1C69-6EDB-4FF4-983F-18BD219EF322",
                                  4: "00A15C55-8517-42AA-B614-E9B94910E393", 5: "7DF18680-E054-41AD-8BC1-D1AEF772440D",
                                  6: "93296810-A885-4BE3-A3E7-6D5BEEA58F35"}, "dk1"),
    "Medium Style 4": (_MEDIUM4, {1: "69CF1AB2-1976-4502-BF36-3FF5EA218861"}, None),
    "Dark Style 1": (_DARK1, {1: "125E5076-3810-47DD-B79F-674D7AD40C01"}, None),
}
_BY_GUID = {"{" + guid + "}": (body, f"accent{n}" if n else plain)
            for body, guids, plain in _FAMILIES.values() for n, guid in guids.items()}
_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def builtin(guid: str):
    """The a:tblStyle of a built-in style's GUID ("{...}", upper case), or None."""
    found = _BY_GUID.get(guid)
    if found is None:
        return None
    body, colour = found
    text = f'<tblStyle xmlns="{_A}" styleId="{guid}">{body.replace("{x}", colour)}</tblStyle>'
    return parse_xml(text.encode())
