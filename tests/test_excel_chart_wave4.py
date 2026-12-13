"""Tests for Wave 4 Chart layout geometry (Left/Top/Width/Height on Axis, AxisTitle,
ChartTitle, DataLabel, Legend, LegendEntry, LegendKey) and ChartArea.Clear,
LeaderLines.Select, Series.Copy/Paste, SeriesCollection.Paste.
"""
from __future__ import annotations

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError


@pytest.mark.parametrize(
    "expr",
    [
        "ch.Axes(xlValue).Left",
        "ch.Axes(xlValue).Top",
        "ch.Axes(xlValue).Width",
        "ch.Axes(xlValue).Height",
        "ch.Axes(xlValue).AxisTitle.Left",
        "ch.Axes(xlValue).AxisTitle.Top",
        "ch.Axes(xlValue).AxisTitle.Width",
        "ch.Axes(xlValue).AxisTitle.Height",
        "ch.ChartTitle.Left",
        "ch.ChartTitle.Top",
        "ch.ChartTitle.Width",
        "ch.ChartTitle.Height",
        "ch.Legend.Left",
        "ch.Legend.Top",
        "ch.Legend.Width",
        "ch.Legend.Height",
        "ch.Legend.LegendEntries(1).Left",
        "ch.Legend.LegendEntries(1).Top",
        "ch.Legend.LegendEntries(1).Width",
        "ch.Legend.LegendEntries(1).Height",
        "ch.Legend.LegendEntries(1).LegendKey.Left",
        "ch.Legend.LegendEntries(1).LegendKey.Top",
        "ch.Legend.LegendEntries(1).LegendKey.Width",
        "ch.Legend.LegendEntries(1).LegendKey.Height",
        "ch.SeriesCollection(1).Points(1).DataLabel.Left",
        "ch.SeriesCollection(1).Points(1).DataLabel.Top",
        "ch.SeriesCollection(1).Points(1).DataLabel.Width",
        "ch.SeriesCollection(1).Points(1).DataLabel.Height",
    ],
)
def test_chart_layout_properties_report_gap(expr: str) -> None:
    code = f"""
    Public Function Go() As Double
        Dim ws As Worksheet, co As ChartObject, ch As Chart
        Set ws = ActiveSheet
        ws.Range("A1").Value = "X": ws.Range("B1").Value = "Y"
        ws.Range("A2").Value = "a": ws.Range("B2").Value = 10
        ws.Range("A3").Value = "b": ws.Range("B3").Value = 20
        Set co = ws.ChartObjects.Add(10, 10, 300, 200)
        Set ch = co.Chart
        ch.SetSourceData ws.Range("A1:B3")
        ch.HasTitle = True
        ch.HasLegend = True
        ch.Axes(xlValue).HasTitle = True
        ch.SeriesCollection(1).HasDataLabels = True
        Go = {expr}
    End Function
    """
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(code, name="ChartLayoutWave4")
    with pytest.raises(VBAUnsupportedError):
        app.run("ChartLayoutWave4.Go")


@pytest.mark.parametrize(
    "stmt",
    [
        "ch.ChartArea.Clear",
        "ch.SeriesCollection(1).Copy",
        "ch.SeriesCollection(1).Paste",
        "ch.SeriesCollection.Paste",
    ],
)
def test_chart_methods_report_gap(stmt: str) -> None:
    code = f"""
    Public Function Go() As String
        Dim ws As Worksheet, co As ChartObject, ch As Chart
        Set ws = ActiveSheet
        ws.Range("A1").Value = 10: ws.Range("A2").Value = 20
        Set co = ws.ChartObjects.Add(10, 10, 300, 200)
        Set ch = co.Chart
        ch.SetSourceData ws.Range("A1:A2")
        {stmt}
        Go = "ok"
    End Function
    """
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(code, name="ChartMethodsWave4")
    with pytest.raises(VBAUnsupportedError):
        app.run("ChartMethodsWave4.Go")
