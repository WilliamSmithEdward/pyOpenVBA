"""Tests for the final 12 MISSING Excel members:
- Legacy drawing collection spread reads: Buttons.AutoSize, TextBoxes.AutoSize,
  DrawingObjects.AutoSize, Pictures.Formula
- Slicers._Default and Slicers.Add
- QueryTable.BeforeRefresh and QueryTable.AfterRefresh events
- WorksheetFunction.Forecast_ETS, Forecast_ETS_ConfInt, Forecast_ETS_Seasonality,
  Forecast_ETS_STAT (and their worksheet formula equivalents)
"""
from __future__ import annotations

import math
from collections.abc import Sequence
from pathlib import Path
from typing import cast

from pyopenvba.apps.excel import ExcelApplication


def test_legacy_collection_autosize_and_pictures_formula() -> None:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(
        '''Option Explicit
Public Function Check() As String
    Dim ws As Worksheet, b As Boolean, e1 As Long, e2 As Long
    Set ws = ActiveSheet
    ws.Buttons.Add 10, 10, 60, 20
    ws.TextBoxes.Add 10, 40, 60, 20
    b = ws.Buttons.AutoSize
    Dim tb As Boolean
    tb = ws.TextBoxes.AutoSize
    On Error Resume Next
    Err.Clear
    Dim p As String
    p = ws.Pictures.Formula
    e1 = Err.Number
    Err.Clear
    Dim d As Variant
    d = ws.DrawingObjects.AutoSize
    e2 = Err.Number
    Check = CStr(b) & "|" & CStr(tb) & "|" & e1 & "|" & e2
End Function
''',
        name="LegacyCheck",
    )
    assert app.run("LegacyCheck.Check") == "False|False|1004|1004"


def test_slicers_default_and_add() -> None:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(
        '''Option Explicit
Public Function Check() As String
    Dim ws As Worksheet, lo As ListObject, sls As Slicers, e1 As Long, e2 As Long
    Set ws = ActiveSheet
    ws.Range("A1").Value = "K": ws.Range("B1").Value = "V"
    ws.Range("A2").Value = "A": ws.Range("B2").Value = 1
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B2"), , xlYes)
    Set sls = lo.Slicers
    On Error Resume Next
    Err.Clear
    Dim s As Object
    Set s = sls(1)
    e1 = Err.Number
    Err.Clear
    Set s = sls.Add(ws)
    e2 = Err.Number
    Check = e1 & "|" & e2
End Function
''',
        name="SlicersCheck",
    )
    assert app.run("SlicersCheck.Check") == "9|5"


def test_query_table_before_and_after_refresh_events(tmp_path: Path) -> None:
    csv_file = tmp_path / "data.csv"
    csv_file.write_text("A,B\n1,2\n", encoding="utf-8")

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(
        '''Option Explicit
Public WithEvents QT As QueryTable
Public Log As String
Public ShouldCancel As Boolean

Private Sub QT_BeforeRefresh(Cancel As Boolean)
    Log = Log & "Before(" & CStr(Cancel) & ");"
    If ShouldCancel Then Cancel = True
End Sub

Private Sub QT_AfterRefresh(ByVal Success As Boolean)
    Log = Log & "After(" & CStr(Success) & ");"
End Sub
''',
        name="QTSink",
        kind="class",
    )
    app.add_module(
        f'''Option Explicit
Public Function Check() As String
    Dim ws As Worksheet, qt As QueryTable, sink As QTSink
    Set ws = ActiveSheet
    Set qt = ws.QueryTables.Add("TEXT;{csv_file}", ws.Range("A1"))
    qt.TextFileCommaDelimiter = True
    Set sink = New QTSink
    Set sink.QT = qt

    Dim r1 As Boolean, r2 As Boolean
    sink.ShouldCancel = False
    r1 = qt.Refresh(False)

    sink.ShouldCancel = True
    r2 = qt.Refresh(False)

    Check = CStr(r1) & "|" & CStr(r2) & "|" & sink.Log
End Function
''',
        name="QTCheck",
    )
    assert app.run("QTCheck.Check") == "True|False|Before(False);After(True);Before(False);"


def test_forecast_ets_worksheet_functions_and_formulas() -> None:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(
        '''Option Explicit
Public Function Check() As Variant
    Dim ws As Worksheet, wf As WorksheetFunction, i As Long, vals As Variant
    Set ws = ActiveSheet
    Set wf = Application.WorksheetFunction
    vals = Array(10, 20, 30, 15, 25, 35, 20, 30, 40, 25, 35, 45)
    For i = 1 To 12
        ws.Cells(i, 1).Value = i
        ws.Cells(i, 2).Value = vals(i - 1)
    Next i
    ws.Range("D1").Formula = "=FORECAST.ETS(13, B1:B12, A1:A12)"
    ws.Range("D2").Formula = "=FORECAST.ETS.SEASONALITY(B1:B12, A1:A12)"
    ws.Range("D3").Formula = "=FORECAST.ETS.CONFINT(13, B1:B12, A1:A12, 0.95, 3)"
    ws.Range("D4").Formula = "=FORECAST.ETS.STAT(B1:B12, A1:A12, 8, 3)"
    Check = Array( _
        wf.Forecast_ETS(13, ws.Range("B1:B12"), ws.Range("A1:A12")), _
        wf.Forecast_ETS(13, ws.Range("B1:B12"), ws.Range("A1:A12"), 3), _
        wf.Forecast_ETS_Seasonality(ws.Range("B1:B12"), ws.Range("A1:A12")), _
        wf.Forecast_ETS_ConfInt(13, ws.Range("B1:B12"), ws.Range("A1:A12"), 0.95, 3), _
        wf.Forecast_ETS_STAT(ws.Range("B1:B12"), ws.Range("A1:A12"), 8, 3), _
        ws.Range("D1").Value, _
        ws.Range("D2").Value, _
        ws.Range("D3").Value, _
        ws.Range("D4").Value _
    )
End Function
''',
        name="ETSCheck",
    )
    raw = app.run("ETSCheck.Check")
    assert isinstance(raw, (list, tuple))
    res: list[float] = []
    for item in cast(Sequence[object], raw):
        assert isinstance(item, (int, float))
        res.append(float(item))
    assert math.isclose(res[0], 30.0, abs_tol=1e-4)
    assert math.isclose(res[1], 30.0, abs_tol=1e-4)
    assert math.isclose(res[2], 3.0, abs_tol=1e-9)
    assert abs(res[3]) < 1e-4
    assert math.isclose(res[4], 1.0, abs_tol=1e-9)
    assert math.isclose(res[5], 30.0, abs_tol=1e-4)
    assert math.isclose(res[6], 3.0, abs_tol=1e-9)
    assert abs(res[7]) < 1e-4
    assert math.isclose(res[8], 1.0, abs_tol=1e-9)
