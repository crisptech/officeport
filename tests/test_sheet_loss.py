import pytest

import officeport
from officeport import sheet
from officeport.sheet.model import Sheet, Workbook


@pytest.mark.parametrize("kind", ["csv", "tsv"])
@pytest.mark.parametrize("count", [1, 2, 3])
def test_text_export_reports_omitted_sheets(tmp_path, kind, count):
    source = tmp_path / "source.xlsx"
    sheet.write(Workbook(sheets=[Sheet(f"Tab{i}") for i in range(count)]), source)
    report = officeport.write_workbook(source, tmp_path / f"out.{kind}")
    assert report["not_written"] == ({"Sheets left out": count - 1} if count > 1 else {})
