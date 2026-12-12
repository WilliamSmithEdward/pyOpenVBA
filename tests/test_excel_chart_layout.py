"""Chart layout geometry (PlotArea, Point, Chart.GetChartElement) argument validation and named refusals
(issues #660 and #665).

Excel's automatic chart layout depends on GDI font metrics, tick-label sizing, legend wrapping and display DPI.
These 13 members are registered with their VBA signatures and argument validation, and refuse by name with
VBAUnsupportedError rather than returning fabricated geometry.
"""
from __future__ import annotations

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBACompileError, VBARuntimeError, VBAUnsupportedError


def _run(body: str) -> object:
    app = ExcelApplication()
    app.add_workbook()
    app.add_module(
        f"""
Function Go() As Variant
    Dim ws As Worksheet, co As ChartObject, c As Chart, v As Variant
    Dim id As Long, a1 As Long, a2 As Long
    Set ws = ActiveSheet
    ws.Range("A1:C1").Value = Array("", "Rev", "Cost")
    ws.Range("A2:C2").Value = Array("a", 10, 4)
    ws.Range("A3:C3").Value = Array("b", 20, 6)
    Set co = ws.ChartObjects.Add(48, 96, 240, 144)
    Set c = co.Chart
    c.SetSourceData ws.Range("A1:C3")
    c.ChartType = xlColumnClustered
    {body}
End Function
""",
        name="P",
    )
    return app.run("P.Go")


@pytest.mark.parametrize("prop", ["Left", "Top", "Width", "Height", "InsideLeft", "InsideTop", "InsideWidth", "InsideHeight"])
def test_plot_area_geometry_refuses_by_name(prop: str) -> None:
    with pytest.raises(VBAUnsupportedError, match=rf"PlotArea\.{prop} needs Excel's chart layout engine"):
        _run(f"v = c.PlotArea.{prop}")
    with pytest.raises(VBAUnsupportedError, match=rf"PlotArea\.{prop} needs Excel's chart layout engine"):
        _run(f"c.PlotArea.{prop} = 20")


@pytest.mark.parametrize("prop", ["Left", "Top", "Width", "Height", "InsideLeft", "InsideTop", "InsideWidth", "InsideHeight"])
def test_plot_area_geometry_rejects_non_numeric_set(prop: str) -> None:
    with pytest.raises(VBARuntimeError) as raised:
        _run(f'c.PlotArea.{prop} = "bad"')
    assert raised.value.number == 13


@pytest.mark.parametrize("prop", ["Left", "Top", "Width", "Height"])
def test_point_geometry_refuses_by_name(prop: str) -> None:
    with pytest.raises(VBAUnsupportedError, match=rf"Point\.{prop} needs Excel's chart layout engine"):
        _run(f"v = c.SeriesCollection(1).Points(1).{prop}")


def test_get_chart_element_validates_arguments_and_refuses_by_name() -> None:
    with pytest.raises(VBAUnsupportedError, match=r"Chart\.GetChartElement needs Excel's chart layout engine"):
        _run("c.GetChartElement 10, 10, id, a1, a2")
    with pytest.raises(VBACompileError, match="Argument not optional"):
        _run("c.GetChartElement 10, 10")
    with pytest.raises(VBARuntimeError) as missing_arg:
        _run("Dim o As Object: Set o = c: o.GetChartElement 10, 10")
    assert missing_arg.value.number == 450
    with pytest.raises(VBARuntimeError) as bad_arg:
        _run('Dim o As Object: Set o = c: o.GetChartElement "bad", 10, id, a1, a2')
    assert bad_arg.value.number == 13
