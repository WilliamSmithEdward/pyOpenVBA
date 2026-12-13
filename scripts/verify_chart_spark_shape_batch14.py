"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 14:
ChartGroup, Series, ErrorBars, LeaderLines, PlotArea, ChartFormat, DataLabel, DataTable, Chart, ChartObjects,
FullSeriesCollection, Axis, Point, TickLabels, CategoryCollection, Sparkline*, Shape, ShapeRange.
"""

from __future__ import annotations

import json
import struct
import tempfile
import zlib
from datetime import datetime, timezone
from pathlib import Path

from pyopenvba.apps.excel import ExcelApplication
from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

OUT = Path("tests/fixtures/chart_spark_shape_verify_batch14.json")


def _make_tiny_png(path: Path) -> None:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", 2, 2, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\xff\x00\x00" * 2 for _ in range(2))
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")
    path.write_bytes(png)


CLASSES: list[dict[str, object]] = [
    {
        "name": "ChartGroup_Pie",
        "checklist_class": "ChartGroup",
        "var_type": "ChartGroup",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlPie, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'Dim x As ChartGroup: Set x = shp.Chart.ChartGroups(1)\n'
        ),
        "cases": [
            ("FirstSliceAngle", "ans = CStr(x.FirstSliceAngle)", "x.FirstSliceAngle = 45: ans = CStr(x.FirstSliceAngle)"),
        ],
    },
    {
        "name": "ChartGroup_Doughnut",
        "checklist_class": "ChartGroup",
        "var_type": "ChartGroup",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlDoughnut, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'Dim x As ChartGroup: Set x = shp.Chart.ChartGroups(1)\n'
        ),
        "cases": [
            ("DoughnutHoleSize", "ans = CStr(x.DoughnutHoleSize)", "x.DoughnutHoleSize = 50: ans = CStr(x.DoughnutHoleSize)"),
        ],
    },
    {
        "name": "ChartGroup_Line",
        "checklist_class": "ChartGroup",
        "var_type": "ChartGroup",
        "setup": (
            'ws.Range("A1:C3").Value = Application.Transpose(Array(Array("Q1", "Q2", "Q3"), Array(10, 25, 15), Array(20, 15, 30)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlLine, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:C3")\n'
            'Dim x As ChartGroup: Set x = shp.Chart.ChartGroups(1)\n'
        ),
        "cases": [
            ("HasDropLines", "ans = CStr(x.HasDropLines)", "x.HasDropLines = True: ans = CStr(x.HasDropLines)"),
            ("DropLines", "x.HasDropLines = True: ans = TypeName(x.DropLines)", "x.HasDropLines = True: ans = CStr(x.DropLines.Creator)"),
            ("HasHiLoLines", "ans = CStr(x.HasHiLoLines)", "x.HasHiLoLines = True: ans = CStr(x.HasHiLoLines)"),
            ("HiLoLines", "x.HasHiLoLines = True: ans = TypeName(x.HiLoLines)", "x.HasHiLoLines = True: ans = CStr(x.HiLoLines.Creator)"),
            ("HasUpDownBars", "ans = CStr(x.HasUpDownBars)", "x.HasUpDownBars = True: ans = CStr(x.HasUpDownBars)"),
            ("UpBars", "x.HasUpDownBars = True: ans = TypeName(x.UpBars)", "x.HasUpDownBars = True: ans = CStr(x.UpBars.Creator)"),
            ("DownBars", "x.HasUpDownBars = True: ans = TypeName(x.DownBars)", "x.HasUpDownBars = True: ans = CStr(x.DownBars.Creator)"),
        ],
    },
    {
        "name": "ChartGroup_Stacked",
        "checklist_class": "ChartGroup",
        "var_type": "ChartGroup",
        "setup": (
            'ws.Range("A1:C3").Value = Application.Transpose(Array(Array("Q1", "Q2", "Q3"), Array(10, 25, 15), Array(20, 15, 30)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnStacked, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:C3")\n'
            'Dim x As ChartGroup: Set x = shp.Chart.ChartGroups(1)\n'
        ),
        "cases": [
            ("SeriesLines", "x.HasSeriesLines = True: ans = TypeName(x.SeriesLines)", "x.HasSeriesLines = True: ans = CStr(x.SeriesLines.Creator)"),
        ],
    },
    {
        "name": "Series_PieAndCol",
        "checklist_class": "Series",
        "var_type": "Series",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlPie, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'Dim x As Series: Set x = shp.Chart.SeriesCollection(1)\n'
        ),
        "cases": [
            ("Explosion", "ans = CStr(x.Explosion)", "x.Explosion = 15: ans = CStr(x.Explosion)"),
            ("HasLeaderLines", "x.HasDataLabels = True: ans = CStr(x.HasLeaderLines)", "x.HasDataLabels = True: x.HasLeaderLines = False: ans = CStr(x.HasLeaderLines)"),
            ("LeaderLines", "x.HasDataLabels = True: x.HasLeaderLines = True: ans = TypeName(x.LeaderLines)", "x.HasDataLabels = True: x.HasLeaderLines = True: ans = CStr(x.LeaderLines.Creator)"),
        ],
    },
    {
        "name": "Series_ErrorBars",
        "checklist_class": "Series",
        "var_type": "Series",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'Dim x As Series: Set x = shp.Chart.SeriesCollection(1)\n'
            'x.ErrorBar xlY, xlErrorBarIncludeBoth, xlErrorBarTypeFixedValue, 5\n'
        ),
        "cases": [
            ("ErrorBars", "ans = TypeName(x.ErrorBars)", "ans = CStr(x.ErrorBars.Creator)"),
        ],
    },
    {
        "name": "ErrorBars",
        "checklist_class": "ErrorBars",
        "var_type": "ErrorBars",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'shp.Chart.SeriesCollection(1).ErrorBar xlY, xlErrorBarIncludeBoth, xlErrorBarTypeFixedValue, 5\n'
            'Dim x As ErrorBars: Set x = shp.Chart.SeriesCollection(1).ErrorBars\n'
        ),
        "cases": [
            ("Border", "ans = TypeName(x.Border)", "ans = CStr(x.Border.Creator)"),
            ("EndStyle", "ans = CStr(x.EndStyle)", "x.EndStyle = xlNoCap: ans = CStr(x.EndStyle)"),
            ("Format", "ans = TypeName(x.Format)", "ans = CStr(x.Format.Creator)"),
            ("Name", "ans = x.Name", "ans = TypeName(x.Name)"),
            ("Select", "ans = CStr(x.Select)", "x.Select: ans = \"OK\""),
            ("Delete", "ans = CStr(x.Delete)", "x.Delete: ans = CStr(shp.Chart.SeriesCollection(1).HasErrorBars)"),
        ],
    },
    {
        "name": "LeaderLines",
        "checklist_class": "LeaderLines",
        "var_type": "LeaderLines",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlPie, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'shp.Chart.SeriesCollection(1).HasDataLabels = True\n'
            'shp.Chart.SeriesCollection(1).HasLeaderLines = True\n'
            'Dim x As LeaderLines: Set x = shp.Chart.SeriesCollection(1).LeaderLines\n'
        ),
        "cases": [
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Border", "ans = TypeName(x.Border)", "ans = CStr(x.Border.Creator)"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("Format", "ans = TypeName(x.Format)", "ans = CStr(x.Format.Creator)"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is shp.Chart.SeriesCollection(1))"),
            ("Delete", "x.Delete: ans = \"OK\"", "x.Delete: ans = CStr(shp.Chart.SeriesCollection(1).HasLeaderLines)"),
        ],
    },
    {
        "name": "ChartFormat",
        "checklist_class": "ChartFormat",
        "var_type": "ChartFormat",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'Dim x As ChartFormat: Set x = shp.Chart.ChartArea.Format\n'
        ),
        "cases": [
            ("Adjustments", "ans = TypeName(x.Adjustments)", "ans = CStr(x.Adjustments.Count)"),
            ("AutoShapeType", "ans = CStr(x.AutoShapeType)", "ans = TypeName(x.AutoShapeType)"),
            ("PictureFormat", "ans = TypeName(x.PictureFormat)", "ans = CStr(x.PictureFormat.Creator)"),
            ("TextFrame2", "ans = TypeName(x.TextFrame2)", "ans = CStr(x.TextFrame2.Creator)"),
        ],
    },
    {
        "name": "DataLabel",
        "checklist_class": "DataLabel",
        "var_type": "DataLabel",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'shp.Chart.SeriesCollection(1).HasDataLabels = True\n'
            'Dim x As DataLabel: Set x = shp.Chart.SeriesCollection(1).DataLabels(1)\n'
        ),
        "cases": [
            ("Border", "ans = TypeName(x.Border)", "ans = CStr(x.Border.Creator)"),
            ("Fill", "ans = TypeName(x.Fill)", "ans = CStr(x.Fill.Creator)"),
            ("Interior", "ans = TypeName(x.Interior)", "ans = CStr(x.Interior.Creator)"),
        ],
    },
    {
        "name": "DataTable",
        "checklist_class": "DataTable",
        "var_type": "DataTable",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'shp.Chart.HasDataTable = True\n'
            'Dim x As DataTable: Set x = shp.Chart.DataTable\n'
        ),
        "cases": [
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is shp.Chart)"),
        ],
    },
    {
        "name": "FullSeriesCollection",
        "checklist_class": "FullSeriesCollection",
        "var_type": "FullSeriesCollection",
        "setup": (
            'ws.Range("A1:C3").Value = Application.Transpose(Array(Array("A", "B", "C"), Array(10, 20, 30), Array(5, 15, 25)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B3")\n'
            'Dim x As FullSeriesCollection: Set x = shp.Chart.FullSeriesCollection\n'
        ),
        "cases": [
            ("Add", 'Dim s As Series: Set s = x.Add(ws.Range("C1:C3")): ans = CStr(x.Count)', 'x.Add ws.Range("C1:C3"): ans = TypeName(x(x.Count))'),
            ("NewSeries", 'Dim s As Series: Set s = x.NewSeries: ans = CStr(x.Count)', 'Dim s As Series: Set s = x.NewSeries: ans = TypeName(s)'),
            ("Extend", 'ws.Range("A4").Value = "D": ws.Range("B4").Value = 40: x.Extend ws.Range("A4:B4"): ans = "OK"', 'ws.Range("A4").Value = "D": ws.Range("B4").Value = 40: x.Extend ws.Range("A4:B4"): ans = CStr(x.Count)'),
        ],
    },
    {
        "name": "Axis_Misc",
        "checklist_class": "Axis",
        "var_type": "Axis",
        "setup": (
            'ws.Range("A1").Value = DateSerial(2025, 1, 1): ws.Range("B1").Value = 10\n'
            'ws.Range("A2").Value = DateSerial(2025, 1, 2): ws.Range("B2").Value = 20\n'
            'ws.Range("A3").Value = DateSerial(2025, 1, 3): ws.Range("B3").Value = 30\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlLine, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B3")\n'
            'Dim x As Axis: Set x = shp.Chart.Axes(xlCategory)\n'
            'x.CategoryType = xlTimeScale\n'
        ),
        "cases": [
            ("MinorUnitScale", "ans = CStr(x.MinorUnitScale)", "x.MinorUnitScale = xlMonths: ans = CStr(x.MinorUnitScale)"),
        ],
    },
    {
        "name": "Point_Misc",
        "checklist_class": "Point",
        "var_type": "Point",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'Dim x As Point: Set x = shp.Chart.SeriesCollection(1).Points(1)\n'
        ),
        "cases": [
            ("Interior", "ans = TypeName(x.Interior)", "ans = CStr(x.Interior.Creator)"),
        ],
    },
    {
        "name": "TickLabels_Misc",
        "checklist_class": "TickLabels",
        "var_type": "TickLabels",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'Dim x As TickLabels: Set x = shp.Chart.Axes(xlCategory).TickLabels\n'
        ),
        "cases": [
            ("Select", "ans = CStr(x.Select)", 'x.Select: ans = "OK"'),
        ],
    },
    {
        "name": "CategoryCollection_Misc",
        "checklist_class": "CategoryCollection",
        "var_type": "CategoryCollection",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'Dim x As CategoryCollection: Set x = shp.Chart.ChartGroups(1).CategoryCollection\n'
        ),
        "cases": [
            ("_Default", "ans = x(1).Name", "ans = TypeName(x(1))"),
        ],
    },
    {
        "name": "SparklineGroup",
        "checklist_class": "SparklineGroup",
        "var_type": "SparklineGroup",
        "setup": (
            'ws.Range("A1:A4").Value = Application.Transpose(Array(10, 20, 15, 30))\n'
            'Dim x As SparklineGroup: Set x = ws.Range("B1").SparklineGroups.Add(xlSparkLine, "A1:A4")\n'
        ),
        "cases": [
            ("_NewEnum", "Dim it As Object, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)", "Dim it As Object: For Each it In x: ans = TypeName(it): Next"),
            ("Axes", "ans = TypeName(x.Axes)", "ans = CStr(x.Axes.Creator)"),
            ("Count", "ans = CStr(x.Count)", "ans = TypeName(x.Count)"),
            ("Item", "ans = TypeName(x.Item(1))", "ans = x.Item(1).Location.Address(False, False)"),
            ("Location", "ans = x.Location.Address(False, False)", "ans = TypeName(x.Location)"),
            ("Points", "ans = TypeName(x.Points)", "ans = CStr(x.Points.Creator)"),
            ("SeriesColor", "ans = TypeName(x.SeriesColor)", "ans = CStr(x.SeriesColor.Creator)"),
        ],
    },
    {
        "name": "SparklineGroups",
        "checklist_class": "SparklineGroups",
        "var_type": "SparklineGroups",
        "setup": (
            'ws.Range("A1:A4").Value = Application.Transpose(Array(10, 20, 15, 30))\n'
            'ws.Range("B1").SparklineGroups.Add xlSparkLine, "A1:A4"\n'
            'Dim x As SparklineGroups: Set x = ws.Range("B1").SparklineGroups\n'
        ),
        "cases": [
            ("_NewEnum", "Dim it As Object, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)", "Dim it As Object: For Each it In x: ans = TypeName(it): Next"),
        ],
    },
    {
        "name": "SparkPoints",
        "checklist_class": "SparkPoints",
        "var_type": "SparkPoints",
        "setup": (
            'ws.Range("A1:A4").Value = Application.Transpose(Array(10, 20, 15, 30))\n'
            'Dim sg As SparklineGroup: Set sg = ws.Range("B1").SparklineGroups.Add(xlSparkLine, "A1:A4")\n'
            'Dim x As SparkPoints: Set x = sg.Points\n'
        ),
        "cases": [
            ("Firstpoint", "ans = TypeName(x.Firstpoint)", "ans = CStr(x.Firstpoint.Visible)"),
            ("Highpoint", "ans = TypeName(x.Highpoint)", "ans = CStr(x.Highpoint.Visible)"),
            ("Lastpoint", "ans = TypeName(x.Lastpoint)", "ans = CStr(x.Lastpoint.Visible)"),
            ("Lowpoint", "ans = TypeName(x.Lowpoint)", "ans = CStr(x.Lowpoint.Visible)"),
            ("Markers", "ans = TypeName(x.Markers)", "ans = CStr(x.Markers.Visible)"),
            ("Negative", "ans = TypeName(x.Negative)", "ans = CStr(x.Negative.Visible)"),
        ],
    },
    {
        "name": "SparkAxes",
        "checklist_class": "SparkAxes",
        "var_type": "SparkAxes",
        "setup": (
            'ws.Range("A1:A4").Value = Application.Transpose(Array(10, 20, 15, 30))\n'
            'Dim sg As SparklineGroup: Set sg = ws.Range("B1").SparklineGroups.Add(xlSparkLine, "A1:A4")\n'
            'Dim x As SparkAxes: Set x = sg.Axes\n'
        ),
        "cases": [
            ("Horizontal", "ans = TypeName(x.Horizontal)", "ans = CStr(x.Horizontal.Creator)"),
            ("Vertical", "ans = TypeName(x.Vertical)", "ans = CStr(x.Vertical.Creator)"),
        ],
    },
    {
        "name": "SparkHorizontalAxis",
        "checklist_class": "SparkHorizontalAxis",
        "var_type": "SparkHorizontalAxis",
        "setup": (
            'ws.Range("A1:A4").Value = Application.Transpose(Array(10, 20, 15, 30))\n'
            'Dim sg As SparklineGroup: Set sg = ws.Range("B1").SparklineGroups.Add(xlSparkLine, "A1:A4")\n'
            'Dim x As SparkHorizontalAxis: Set x = sg.Axes.Horizontal\n'
        ),
        "cases": [
            ("Axis", "ans = TypeName(x.Axis)", "ans = CStr(x.Axis.Visible)"),
            ("IsDateAxis", "ans = CStr(x.IsDateAxis)", "ans = TypeName(x.IsDateAxis)"),
            ("RightToLeft", "ans = CStr(x.RightToLeft)", "x.RightToLeft = True: ans = CStr(x.RightToLeft)"),
            ("RightToLeftPlotOrder", "ans = CStr(x.RightToLeftPlotOrder)", "x.RightToLeftPlotOrder = True: ans = CStr(x.RightToLeftPlotOrder)"),
        ],
    },
    {
        "name": "SparkVerticalAxis",
        "checklist_class": "SparkVerticalAxis",
        "var_type": "SparkVerticalAxis",
        "setup": (
            'ws.Range("A1:A4").Value = Application.Transpose(Array(10, 20, 15, 30))\n'
            'Dim sg As SparklineGroup: Set sg = ws.Range("B1").SparklineGroups.Add(xlSparkLine, "A1:A4")\n'
            'Dim x As SparkVerticalAxis: Set x = sg.Axes.Vertical\n'
        ),
        "cases": [
            ("CustomMaxScaleValue", "x.MaxScaleType = xlSparkScaleCustom: x.CustomMaxScaleValue = 50: ans = CStr(x.CustomMaxScaleValue)", "x.MaxScaleType = xlSparkScaleCustom: x.CustomMaxScaleValue = 100: ans = CStr(x.CustomMaxScaleValue)"),
            ("CustomMinScaleValue", "x.MinScaleType = xlSparkScaleCustom: x.CustomMinScaleValue = -10: ans = CStr(x.CustomMinScaleValue)", "x.MinScaleType = xlSparkScaleCustom: x.CustomMinScaleValue = 0: ans = CStr(x.CustomMinScaleValue)"),
        ],
    },
    {
        "name": "SparkColor",
        "checklist_class": "SparkColor",
        "var_type": "SparkColor",
        "setup": (
            'ws.Range("A1:A4").Value = Application.Transpose(Array(10, 20, 15, 30))\n'
            'Dim sg As SparklineGroup: Set sg = ws.Range("B1").SparklineGroups.Add(xlSparkLine, "A1:A4")\n'
            'Dim x As SparkColor: Set x = sg.Points.Highpoint\n'
        ),
        "cases": [
            ("Color", "ans = TypeName(x.Color)", "x.Color.Color = 255: ans = CStr(x.Color.Color)"),
            ("Visible", "ans = CStr(x.Visible)", "x.Visible = True: ans = CStr(x.Visible)"),
        ],
    },
    {
        "name": "Shape_Misc",
        "checklist_class": "Shape",
        "var_type": "Shape",
        "setup": (
            'Dim shpChart As Shape: Set shpChart = ws.Shapes.AddChart(xlColumnClustered, 10, 10, 150, 100)\n'
            'Dim shpBtn As Shape: Set shpBtn = ws.Shapes.AddFormControl(xlButtonControl, 200, 10, 80, 24)\n'
            'Dim shpA As Shape: Set shpA = ws.Shapes.AddShape(msoShapeRectangle, 10, 120, 40, 30)\n'
            'Dim shpB As Shape: Set shpB = ws.Shapes.AddShape(msoShapeOval, 60, 120, 40, 30)\n'
            'Dim shpGrp As Shape: Set shpGrp = ws.Shapes.Range(Array(shpA.Name, shpB.Name)).Group\n'
            'Dim fb As FreeformBuilder: Set fb = ws.Shapes.BuildFreeform(msoEditingAuto, 10, 180)\n'
            'fb.AddNodes msoSegmentLine, msoEditingAuto, 50, 180\n'
            'fb.AddNodes msoSegmentLine, msoEditingAuto, 30, 210\n'
            'Dim shpFree As Shape: Set shpFree = fb.ConvertToShape\n'
            'Dim shpPic As Shape: Set shpPic = ws.Shapes.AddPicture(pngPath, False, True, 200, 120, 40, 40)\n'
            'Dim x As Shape: Set x = shpChart\n'
        ),
        "cases": [
            ("Chart", "ans = TypeName(shpChart.Chart)", "ans = CStr(shpChart.Chart.Creator)"),
            ("ControlFormat", "ans = TypeName(shpBtn.ControlFormat)", "ans = CStr(shpBtn.ControlFormat.Creator)"),
            ("GroupItems", "ans = TypeName(shpGrp.GroupItems)", "ans = CStr(shpGrp.GroupItems.Count)"),
            ("ParentGroup", "ans = TypeName(shpGrp.GroupItems(1).ParentGroup)", "ans = CStr(shpGrp.GroupItems(1).ParentGroup.Name = shpGrp.Name)"),
            ("Nodes", "ans = TypeName(shpFree.Nodes)", "ans = CStr(shpFree.Nodes.Count)"),
            ("PictureFormat", "ans = TypeName(shpPic.PictureFormat)", "ans = CStr(shpPic.PictureFormat.Creator)"),
        ],
    },
    {
        "name": "ShapeRange_Misc",
        "checklist_class": "ShapeRange",
        "var_type": "ShapeRange",
        "setup": (
            'Dim shpA As Shape: Set shpA = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 40, 30)\n'
            'Dim shpB As Shape: Set shpB = ws.Shapes.AddShape(msoShapeOval, 80, 50, 40, 30)\n'
            'Dim shpC As Shape: Set shpC = ws.Shapes.AddShape(msoShapeRectangle, 150, 90, 40, 30)\n'
            'Dim x As ShapeRange: Set x = ws.Shapes.Range(Array(shpA.Name, shpB.Name, shpC.Name))\n'
        ),
        "cases": [
            ("Align", "x.Align msoAlignTops, False: ans = CStr(shpA.Top = shpB.Top)", "x.Align msoAlignLefts, False: ans = CStr(shpA.Left = shpB.Left)"),
            ("Distribute", 'x.Distribute msoDistributeHorizontally, False: ans = "OK"', 'x.Distribute msoDistributeVertically, False: ans = "OK"'),
            ("PickUp", 'shpA.Fill.ForeColor.RGB = 255: ws.Shapes.Range(Array(shpA.Name)).PickUp: ans = "OK"', 'ws.Shapes.Range(Array(shpA.Name)).PickUp: ws.Shapes.Range(Array(shpB.Name)).Apply: ans = "OK"'),
            ("Apply", 'shpA.Fill.ForeColor.RGB = 255: ws.Shapes.Range(Array(shpA.Name)).PickUp: ws.Shapes.Range(Array(shpB.Name)).Apply: ans = CStr(shpB.Fill.ForeColor.RGB)', 'shpA.Line.Weight = 3: ws.Shapes.Range(Array(shpA.Name)).PickUp: ws.Shapes.Range(Array(shpB.Name)).Apply: ans = CStr(shpB.Line.Weight)'),
            ("Name", "ans = TypeName(x.Name)", 'ws.Shapes.Range(Array(shpA.Name)).Name = "RenamedRect": ans = shpA.Name'),
            ("Ungroup", "Dim g As Shape: Set g = x.Group: Dim u As ShapeRange: Set u = ws.Shapes.Range(Array(g.Name)).Ungroup: ans = CStr(u.Count)", "Dim g As Shape: Set g = x.Group: Dim u As ShapeRange: Set u = ws.Shapes.Range(Array(g.Name)).Ungroup: ans = TypeName(u)"),
        ],
    },
    {
        "name": "ShapeRange_FreeAndPic",
        "checklist_class": "ShapeRange",
        "var_type": "ShapeRange",
        "setup": (
            'Dim fb As FreeformBuilder: Set fb = ws.Shapes.BuildFreeform(msoEditingAuto, 10, 10)\n'
            'fb.AddNodes msoSegmentLine, msoEditingAuto, 50, 10\n'
            'fb.AddNodes msoSegmentLine, msoEditingAuto, 30, 40\n'
            'Dim shpFree As Shape: Set shpFree = fb.ConvertToShape\n'
            'Dim shpPic As Shape: Set shpPic = ws.Shapes.AddPicture(pngPath, False, True, 100, 10, 40, 40)\n'
            'Dim x As ShapeRange: Set x = ws.Shapes.Range(Array(shpFree.Name))\n'
        ),
        "cases": [
            ("Nodes", "ans = TypeName(x.Nodes)", "ans = CStr(x.Nodes.Count)"),
            ("Vertices", "ans = CStr(IsArray(x.Vertices))", "ans = CStr(UBound(x.Vertices, 1))"),
            ("PictureFormat", "Dim srp As ShapeRange: Set srp = ws.Shapes.Range(Array(shpPic.Name)): ans = TypeName(srp.PictureFormat)", "Dim srp As ShapeRange: Set srp = ws.Shapes.Range(Array(shpPic.Name)): ans = CStr(srp.PictureFormat.Creator)"),
        ],
    },
]


def build_module(spec: dict[str, object]) -> str:
    var_type = str(spec["var_type"])
    setup = str(spec["setup"])
    cases: list[tuple[str, str, str]] = spec["cases"]  # type: ignore[assignment]
    lines: list[str] = ["Option Explicit", ""]
    for idx, (_mem, r1, r2) in enumerate(cases):
        for suffix, param_type in (("E", var_type), ("L", "Object")):
            for rnd, body in ((1, r1), (2, r2)):
                lines.append(
                    f"Private Function M_{idx}_{rnd}_{suffix}(ByVal wb As Workbook, ByVal ws As Worksheet, ByVal x As {param_type}, ByVal pngPath As String) As String"
                )
                lines.append("    Dim ans As String")
                lines.append("    On Error GoTo Failed")
                # If body uses local vars from setup, we actually need setup inside each helper when setup creates multiple shapes!
                # Wait: for Shape_Misc, ShapeRange_Misc, ShapeRange_FreeAndPic, bodies reference shpChart, shpA, etc.
                lines.append(f"    {body}")
                lines.append(f"    M_{idx}_{rnd}_{suffix} = ans")
                lines.append("    Exit Function")
                lines.append("Failed:")
                lines.append(f'    M_{idx}_{rnd}_{suffix} = "ERR " & Err.Number')
                lines.append("End Function")
                lines.append("")

    # Actually, let's check if any body references setup variables other than x, wb, ws, pngPath:
    # Let's build self-contained runner per member when needed!
    return "\n".join(lines)


def build_clean_module(spec: dict[str, object]) -> str:
    var_type = str(spec["var_type"])
    setup_lines = [ln for ln in str(spec["setup"]).strip().splitlines() if ln.strip()]
    cases: list[tuple[str, str, str]] = spec["cases"]  # type: ignore[assignment]
    lines: list[str] = ["Option Explicit", ""]
    for idx, (_mem, r1, r2) in enumerate(cases):
        for suffix, late in (("E", False), ("L", True)):
            for rnd, body in ((1, r1), (2, r2)):
                lines.append(f"Private Function M_{idx}_{rnd}_{suffix}(ByVal pngPath As String) As String")
                lines.append("    Dim wb As Workbook: Set wb = Application.Workbooks.Add")
                lines.append("    Dim ws As Worksheet: Set ws = wb.Worksheets(1)")
                lines.append("    Dim ans As String")
                lines.append("    On Error GoTo Failed")
                for sl in setup_lines:
                    if late and f"As {var_type}:" in sl:
                        sl = sl.replace(f"As {var_type}:", "As Object:")
                    lines.append(f"    {sl}")
                body_use = body.replace(f"As {var_type}:", "As Object:") if late else body
                lines.append(f"    {body_use}")
                lines.append(f"    M_{idx}_{rnd}_{suffix} = ans")
                lines.append("    wb.Close SaveChanges:=False")
                lines.append("    Exit Function")
                lines.append("Failed:")
                lines.append(f'    M_{idx}_{rnd}_{suffix} = "ERR " & Err.Number')
                lines.append("    On Error Resume Next")
                lines.append("    wb.Close SaveChanges:=False")
                lines.append("End Function")
                lines.append("")

    for fn_name, suffix in (("RunEarly", "E"), ("RunLate", "L")):
        lines.append(f"Public Function {fn_name}(ByVal rnd As Long, ByVal pngPath As String) As String")
        lines.append('    Dim out As String: out = ""')
        for idx, (mem, _r1, _r2) in enumerate(cases):
            lines.append(
                f'    If rnd = 1 Then out = out & "{mem}=" & M_{idx}_1_{suffix}(pngPath) & vbLf Else out = out & "{mem}=" & M_{idx}_2_{suffix}(pngPath) & vbLf'
            )
        lines.append(f"    {fn_name} = out")
        lines.append("End Function")
        lines.append("")
    return "\n".join(lines)


def parse_report(raw: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in raw.replace("\r\n", "\n").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        png_path = str(Path(tmp) / "tiny.png")
        _make_tiny_png(Path(png_path))

        sources: dict[str, str] = {}
        predicted: dict[str, dict[str, dict[str, str]]] = {}
        total_rows = 0

        print("Predicting in ExcelApplication...", flush=True)
        for spec in CLASSES:
            name = str(spec["name"])
            cases: list[tuple[str, str, str]] = spec["cases"]  # type: ignore[assignment]
            members = [c[0] for c in cases]
            total_rows += len(members)
            src = build_clean_module(spec)
            sources[name] = src
            reports: dict[str, dict[str, str]] = {}
            for tag, fn, rnd in (
                ("r1_early", "RunEarly", 1),
                ("r1_late", "RunLate", 1),
                ("r2_early", "RunEarly", 2),
                ("r2_late", "RunLate", 2),
            ):
                app = ExcelApplication(sandbox=False)
                app.add_workbook()
                app.add_module(src, name="Probe")
                res = str(app.run(f"Probe.{fn}", rnd, png_path))
                reports[tag] = parse_report(res)
            predicted[name] = {
                m: {tag: reports[tag].get(m, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
                for m in members
            }
            print(f"  predicted {name}: {len(members)} members", flush=True)

        measured: dict[str, dict[str, dict[str, str]]] = {}
        matches: list[list[str]] = []
        mismatches: list[dict[str, object]] = []

        print("\nMeasuring in live Excel...", flush=True)
        with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
            excel.new_document()
            for spec in CLASSES:
                name = str(spec["name"])
                checklist_cls = str(spec["checklist_class"])
                cases = spec["cases"]  # type: ignore[assignment]
                members = [c[0] for c in cases]
                src = sources[name]
                reports = {}
                for tag, fn, rnd in (
                    ("r1_early", "RunEarly", 1),
                    ("r1_late", "RunLate", 1),
                    ("r2_early", "RunEarly", 2),
                    ("r2_late", "RunLate", 2),
                ):
                    try:
                        done = excel.run_vba(src, fn, (rnd, png_path), timeout=90.0, line_numbers=False)
                        if done.ok and not done.dialogs:
                            reports[tag] = parse_report(str(done.value))
                        else:
                            reports[tag] = {m: f"STOPPED {done.outcome} {done.error}" for m in members}
                    except HarnessError as exc:
                        reports[tag] = {m: f"STOPPED {exc}" for m in members}
                cls_meas: dict[str, dict[str, str]] = {}
                cls_match = 0
                for m in members:
                    row = {tag: reports[tag].get(m, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
                    cls_meas[m] = row
                    if row == predicted[name][m]:
                        matches.append([checklist_cls, m])
                        cls_match += 1
                    else:
                        mismatches.append({
                            "group": name,
                            "object": checklist_cls,
                            "member": m,
                            "predicted": predicted[name][m],
                            "excel": row,
                        })
                measured[name] = cls_meas
                print(f"  {name} ({checklist_cls}): {cls_match}/{len(members)} exact matches", flush=True)

        print(f"\nTOTAL EXACT MATCHES (both rounds, early+late): {len(matches)}/{total_rows}")
        print(f"MISMATCHES: {len(mismatches)}")
        record = {
            "measured_at": datetime.now(timezone.utc).isoformat(),
            "sources": sources,
            "matches": matches,
            "mismatches": mismatches,
            "measured": measured,
        }
        OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
        print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
