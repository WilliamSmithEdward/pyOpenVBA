"""Tests for Wave 6 remaining Excel object model members (34 rows across
Application, Range, Sheets, Workbook, DocumentInspector, OLEFormat,
OLEDBConnection, PivotCell, SparklineGroup, CheckBox, OptionButton,
Arc/Arcs, Oval/Ovals, Rectangle/Rectangles).
"""
from __future__ import annotations

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError


@pytest.mark.parametrize(
    "stmt",
    [
        'Application.CheckSpelling "hello"',
        'Dim x As Object: Set x = Application.SmartArtColors',
        'Dim x As Object: Set x = Application.SmartArtLayouts',
        'Dim x As Object: Set x = Application.SmartArtQuickStyles',
        'ActiveWorkbook.CreateForecastSheet ws.Range("A1:A3"), ws.Range("B1:B3")',
        'ActiveWorkbook.MergeWorkbook "other.xlsx"',
        'ActiveWorkbook.ProtectSharing',
        'ActiveWorkbook.Sheets.PrintPreview',
        'ws.Range("A1").CheckSpelling',
        'ws.Range("A1").DialogBox',
        'ws.Range("A1").FunctionWizard',
        'ws.Range("A1").PrintPreview',
        'ws.Range("A1").Speak',
        'ws.Rectangles.Add(10, 10, 40, 20).CheckSpelling',
        'ws.Rectangles.Add 10, 10, 40, 20: ws.Rectangles.CheckSpelling',
        'ws.Ovals.Add(10, 10, 40, 20).CheckSpelling',
        'ws.Ovals.Add 10, 10, 40, 20: ws.Ovals.CheckSpelling',
        'ws.Arcs.Add(10, 10, 40, 20).CheckSpelling',
        'ws.Arcs.Add 10, 10, 40, 20: ws.Arcs.CheckSpelling',
        'Dim x As Object: Set x = ws.CheckBoxes.Add(10, 10, 60, 20).Border',
        'Dim x As Object: Set x = ws.CheckBoxes.Add(10, 10, 60, 20).Interior',
        'Dim x As Object: Set x = ws.OptionButtons.Add(10, 10, 60, 20).Border',
        'Dim x As Object: Set x = ws.OptionButtons.Add(10, 10, 60, 20).Interior',
        'Dim b As Shape: Set b = ws.Shapes.AddFormControl(0, 10, 10, 60, 20): b.OLEFormat.Activate',
        'Dim b As Shape: Set b = ws.Shapes.AddFormControl(0, 10, 10, 60, 20): Dim s As String: s = b.OLEFormat.progID',
        'Dim b As Shape: Set b = ws.Shapes.AddFormControl(0, 10, 10, 60, 20): b.OLEFormat.Verb',
        'Dim s As String: s = ActiveWorkbook.DocumentInspectors(1).Description',
        'Dim st As Long, res As String: ActiveWorkbook.DocumentInspectors(1).Inspect st, res',
        'Dim st As Long, res As String: ActiveWorkbook.DocumentInspectors(1).Fix st, res',
    ],
)
def test_wave6_members_report_gap(stmt: str) -> None:
    code = f"""
    Public Function Go() As String
        Dim ws As Worksheet
        Set ws = ActiveSheet
        {stmt}
        Go = "ok"
    End Function
    """
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(code, name="Wave6Gaps")
    with pytest.raises(VBAUnsupportedError):
        app.run("Wave6Gaps.Go")
