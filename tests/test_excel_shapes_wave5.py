"""Tests for Wave 5 Shape, Shapes, ShapeRange, TextFrame2, TextRange2,
FillFormat, PictureEffects, and ThreeDFormat members (24 rows).
"""
from __future__ import annotations

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError


def test_shaperange_single_set_default_properties_delegates() -> None:
    code = """
    Public Function Go() As String
        Dim ws As Worksheet, s As Shape
        Set ws = ActiveSheet
        Set s = ws.Shapes.AddShape(1, 10, 10, 80, 40)
        ws.Shapes.Range(Array(s.Name)).SetShapesDefaultProperties
        Go = "ok"
    End Function
    """
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(code, name="Wave5Default")
    assert app.run("Wave5Default.Go") == "ok"


@pytest.mark.parametrize(
    "stmt",
    [
        'ws.Shapes.Add3DModel "x.glb"',
        'ws.Shapes.AddOLEObject "Word.Document"',
        'Dim lay As Object: ws.Shapes.AddSmartArt lay',
        'ws.Shapes.AddTextEffect 1, "Hi", "Arial", 12, 0, 0, 10, 10',
        'Dim x As Object: Set x = s.LinkFormat',
        'Dim x As Object: Set x = s.Model3D',
        'Dim x As Object: Set x = s.SmartArt',
        'Dim x As Object: Set x = s.TextEffect',
        'Dim x As Object: Set x = ws.Shapes.Range(Array(s.Name)).TextEffect',
        'Dim x As Object: Set x = s.TextFrame2.Ruler',
        'Dim x As Object: Set x = s.TextFrame2.ThreeD',
        'Dim x As Long: x = s.TextFrame2.WordArtformat',
        'Dim x As Single: x = s.TextFrame2.TextRange.BoundLeft',
        'Dim x As Single: x = s.TextFrame2.TextRange.BoundTop',
        'Dim x As Single: x = s.TextFrame2.TextRange.BoundWidth',
        'Dim x As Single: x = s.TextFrame2.TextRange.BoundHeight',
        's.TextFrame2.TextRange.RotatedBounds 0, 0, 0, 0, 0, 0, 0, 0',
        's.Fill.PresetTextured 1',
        's.Fill.PictureEffects.Insert 1',
        's.Fill.PictureEffects.Delete 1',
        's.ThreeD.IncrementRotationHorizontal 10',
        's.ThreeD.IncrementRotationVertical 10',
    ],
)
def test_wave5_unimplemented_members_report_gap(stmt: str) -> None:
    code = f"""
    Public Function Go() As String
        Dim ws As Worksheet, s As Shape
        Set ws = ActiveSheet
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 100, 40)
        {stmt}
        Go = "ok"
    End Function
    """
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(code, name="Wave5Gaps")
    with pytest.raises(VBAUnsupportedError):
        app.run("Wave5Gaps.Go")
