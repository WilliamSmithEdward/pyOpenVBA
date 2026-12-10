"""ListObjects.Add widening its header cells' columns, replayed against the in-memory model (issue #662).

tests/fixtures/table_widen_96.json is what scripts/measure_table_widen.py saw in live Excel on a 96-DPI display
(StandardHeight 15 at both ends of every case), matching the display the model lays sheets out at. Every case is
compared in full: status, r, column widths before and after, AutoFit widths, table address/headers/style and hidden
state. Excel widens each non-hidden header column to the header text's width (in the header style's bold plus any
cell font, plus italic overhang) plus 22 pixels, capped at 514 pixels, never narrower, writing customWidth without
bestFit; AutoFit on a table header column adds 16 pixels for its dropdown.

tests/fixtures/table_widen.json keeps the earlier 144-DPI measurement (StandardHeight 14.5) and is still checked
for its display-independent facts.
"""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURES = Path(__file__).parent / "fixtures"
RECORD_96 = json.loads((FIXTURES / "table_widen_96.json").read_text(encoding="utf-8"))
CASES_96: list[list[str]] = RECORD_96["cases"]
RECORD_144 = json.loads((FIXTURES / "table_widen.json").read_text(encoding="utf-8"))
CASES_144: list[list[str]] = RECORD_144["cases"]


def _facts(answer: str) -> tuple[str, ...]:
    """What a case's answer says that does not depend on the display: how it ended, r, the table and the hidden
    column."""
    fields = answer.split("|")
    rest = tuple(one for one in fields[6:] if not one.startswith("sh "))
    return (fields[1], fields[2], *rest)


def _ran(record: dict[str, object], index: int) -> str:
    app = ExcelApplication()
    app.add_workbook()
    app.add_module(str(record["source"]), name="Probe")
    return str(app.run("Probe", index))


@pytest.mark.parametrize("index", range(len(CASES_96)))
def test_table_widens_at_96_dpi_exactly_as_excel_does(index: int) -> None:
    assert _ran(RECORD_96, index) == CASES_96[index][1]


def test_the_96_dpi_fixture_was_measured_at_standard_height_15() -> None:
    assert {re.findall(r"sh ([\d.]+)", answer)[0] for _, answer in CASES_96} == {"15"}


@pytest.mark.parametrize("index", range(len(CASES_144)))
def test_144_dpi_fixture_display_independent_facts(index: int) -> None:
    assert _facts(_ran(RECORD_144, index)) == _facts(CASES_144[index][1])


def test_the_144_dpi_fixture_was_measured_at_one_dpi() -> None:
    assert {re.findall(r"sh ([\d.]+)", answer)[0] for _, answer in CASES_144} == {"14.5"}


def test_table_widen_non_bold_style_italic_calibri_cap_and_saved_xml(tmp_path: Path) -> None:
    """Measured at 96 DPI: non-bold TableStyleDark8 headers, bold italic in Aptos Narrow and Calibri at 11/16/20pt,
    the 514-pixel (385.5pt) cap, and saved <cols> XML with customWidth="1" and no bestFit."""
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    out = tmp_path / "table_widen.xlsx"
    app.add_module(
        f"""
Public Function Check() As String
    Dim wb As Workbook, ws As Worksheet, lo As ListObject, s As String
    Set wb = Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)
    ws.Columns("A:B").ColumnWidth = 0.5
    ws.Range("A1").Value = "MMMMMMMMMM": ws.Range("B1").Value = "Column1"
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B2"), , xlYes, , "TableStyleDark8")
    s = "dark8=" & ws.Columns(1).Width & "," & ws.Columns(2).Width
    wb.Close False

    Set wb = Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)
    ws.Columns("A:H").ColumnWidth = 0.5
    ws.Range("A1:H1").Value = "Column1"
    ws.Range("A1:D1").Font.Italic = True
    ws.Range("A1").Font.Size = 11: ws.Range("B1").Font.Size = 16: ws.Range("C1").Font.Size = 20
    ws.Range("D1").Font.Name = "Calibri": ws.Range("D1").Font.Size = 11
    ws.Range("E1").Font.Name = "Calibri": ws.Range("E1").Font.Size = 16: ws.Range("E1").Font.Italic = True
    ws.Range("F1").Font.Name = "Calibri": ws.Range("F1").Font.Size = 20: ws.Range("F1").Font.Italic = True
    ws.Range("G1").Font.Name = "Calibri": ws.Range("G1").Font.Size = 11
    ws.Range("H1").Value = String(60, "M")
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:H2"), , xlYes)
    Dim c As Long
    s = s & "|sizes="
    For c = 1 To 8
        s = s & IIf(c > 1, ",", "") & ws.Columns(c).Width
    Next
    wb.Close False

    Set wb = Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)
    ws.Range("A1").Value = String(260, "M")
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B2"), , xlYes)
    s = s & "|cap=" & ws.Columns(1).Width & "," & ws.Columns(2).Width
    wb.SaveAs "{out}", xlOpenXMLWorkbook
    wb.Close False
    Check = s
End Function
""",
        name="Probe",
    )
    assert app.run("Check") == "dark8=99,57.75|sizes=60.75,87.75,106.5,64.5,85.5,105,63,385.5|cap=385.5,59.25"
    with zipfile.ZipFile(out) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert 'customWidth="1"' in xml
    assert 'bestFit="1"' not in xml
