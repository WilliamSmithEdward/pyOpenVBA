"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL Shape and Chart family members across 23 classes.

Every case is predicted by pyOpenVBA's ExcelApplication FIRST, then measured in
live Excel via pyvbaharness. Only members matching identically across both fresh
rounds (both early-bound and late-bound) qualify for VERIFIED.
"""
from __future__ import annotations

import json
import sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pyopenvba.apps.excel import ExcelApplication

OUT = ROOT / "tests/fixtures/shapes_charts_verify_batch5.json"

# Setup snippets that create `x` on a fresh `ws`.
SHAPE_SETUP = (
    '    Set x = ws.Shapes.AddShape(msoShapeRectangle, 20, 30, 120, 60)\n'
    '    x.TextFrame2.TextRange.Text = "Hello"\n'
)
SHAPERANGE_SETUP = (
    '    Dim sh1 As Shape\n'
    '    Set sh1 = ws.Shapes.AddShape(msoShapeRectangle, 20, 30, 120, 60)\n'
    '    Set x = ws.Shapes.Range(Array(sh1.Name))\n'
)
SHAPES_SETUP = (
    '    ws.Shapes.AddShape msoShapeRectangle, 20, 30, 120, 60\n'
    '    Set x = ws.Shapes\n'
)
TEXTFRAME_SETUP = (
    '    Dim sh1 As Shape\n'
    '    Set sh1 = ws.Shapes.AddShape(msoShapeRectangle, 20, 30, 120, 60)\n'
    '    sh1.TextFrame.Characters.Text = "Hello"\n'
    '    Set x = sh1.TextFrame\n'
)
TEXTFRAME2_SETUP = (
    '    Dim sh1 As Shape\n'
    '    Set sh1 = ws.Shapes.AddShape(msoShapeRectangle, 20, 30, 120, 60)\n'
    '    sh1.TextFrame2.TextRange.Text = "Hello"\n'
    '    Set x = sh1.TextFrame2\n'
)

CHART_BASE = (
    '    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "S1"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 25\n'
    '    ws.Range("A4").Value = "Z": ws.Range("B4").Value = 15\n'
    '    ws.Shapes.AddChart xlColumnClustered, 100, 10, 320, 220\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:B4")\n'
    '    co.Chart.HasTitle = True\n'
    '    co.Chart.HasLegend = True\n'
    '    co.Chart.Axes(xlValue, xlPrimary).HasTitle = True\n'
    '    co.Chart.SeriesCollection(1).HasDataLabels = True\n'
    '    co.Chart.SeriesCollection(1).Trendlines.Add\n'
)

# (cls_name, vba_type, setup_code, [(member, r1, r2), ...])
SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("Shape", "Shape", SHAPE_SETUP, [
        ("Adjustments", 'ans = TypeName(x.Adjustments)', 'ans = CStr(x.Adjustments.Count)'),
        ("AlternativeText", 'ans = x.AlternativeText', 'x.AlternativeText = "Alt1": ans = x.AlternativeText'),
        ("BottomRightCell", 'ans = TypeName(x.BottomRightCell)', 'ans = CStr(x.BottomRightCell.Row >= x.TopLeftCell.Row)'),
        ("Callout", 'ans = TypeName(x.Callout)', 'ans = CStr(x.Callout.Type >= 0)'),
        ("Child", 'ans = CStr(x.Child)', 'ans = TypeName(x.Child)'),
        ("Connector", 'ans = CStr(x.Connector)', 'ans = TypeName(x.Connector)'),
        ("ConnectorFormat", 'ans = TypeName(x.ConnectorFormat)', 'ans = TypeName(x.ConnectorFormat.Parent)'),
        ("Decorative", 'ans = CStr(x.Decorative)', 'x.Decorative = True: ans = CStr(x.Decorative)'),
        ("Fill", 'ans = TypeName(x.Fill)', 'ans = TypeName(x.Fill.ForeColor)'),
        ("Glow", 'ans = TypeName(x.Glow)', 'ans = CStr(x.Glow.Radius)'),
        ("HasChart", 'ans = CStr(x.HasChart)', 'ans = TypeName(x.HasChart)'),
        ("HasSmartArt", 'ans = CStr(x.HasSmartArt)', 'ans = TypeName(x.HasSmartArt)'),
        ("HorizontalFlip", 'ans = CStr(x.HorizontalFlip)', 'x.Flip msoFlipHorizontal: ans = CStr(x.HorizontalFlip)'),
        ("ID", 'ans = TypeName(x.ID)', 'ans = CStr(x.ID > 0)'),
        ("Line", 'ans = TypeName(x.Line)', 'ans = TypeName(x.Line.ForeColor)'),
        ("Locked", 'ans = CStr(x.Locked)', 'x.Locked = False: ans = CStr(x.Locked)'),
        ("Name", 'ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'x.Name = "RectA": ans = x.Name'),
        ("Reflection", 'ans = TypeName(x.Reflection)', 'ans = CStr(x.Reflection.Type)'),
        ("Rotation", 'ans = CStr(x.Rotation)', 'x.Rotation = 45: ans = CStr(x.Rotation)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = CStr(ws.Shapes.Count)'),
        ("Shadow", 'ans = TypeName(x.Shadow)', 'ans = TypeName(x.Shadow.Visible)'),
        ("SoftEdge", 'ans = TypeName(x.SoftEdge)', 'ans = CStr(x.SoftEdge.Radius)'),
        ("TextFrame", 'ans = TypeName(x.TextFrame)', 'ans = x.TextFrame.Characters.Text'),
        ("TextFrame2", 'ans = TypeName(x.TextFrame2)', 'ans = x.TextFrame2.TextRange.Text'),
        ("ThreeD", 'ans = TypeName(x.ThreeD)', 'ans = TypeName(x.ThreeD.Visible)'),
        ("Title", 'ans = x.Title', 'x.Title = "Title1": ans = x.Title'),
        ("TopLeftCell", 'ans = TypeName(x.TopLeftCell)', 'ans = CStr(x.TopLeftCell.Row >= 1)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = msoAutoShape)'),
        ("VerticalFlip", 'ans = CStr(x.VerticalFlip)', 'x.Flip msoFlipVertical: ans = CStr(x.VerticalFlip)'),
        ("Visible", 'ans = CStr(x.Visible)', 'x.Visible = msoFalse: ans = CStr(x.Visible)'),
        ("ZOrderPosition", 'ans = CStr(x.ZOrderPosition)', 'ans = TypeName(x.ZOrderPosition)'),
    ]),
    ("ShapeRange", "ShapeRange", SHAPERANGE_SETUP, [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Name'),
        ("_NewEnum", 'Dim s As Variant, c As Long: For Each s In x: c = c + 1: Next: ans = CStr(c)', 'Dim s As Variant, n As String: For Each s In x: n = s.Name: Next: ans = CStr(Len(n) > 0)'),
        ("Adjustments", 'ans = TypeName(x.Adjustments)', 'ans = CStr(x.Adjustments.Count)'),
        ("AutoShapeType", 'ans = CStr(x.AutoShapeType)', 'x.AutoShapeType = msoShapeOval: ans = CStr(x.AutoShapeType)'),
        ("Callout", 'ans = TypeName(x.Callout)', 'ans = CStr(x.Callout.Type >= 0)'),
        ("ConnectionSiteCount", 'ans = CStr(x.ConnectionSiteCount)', 'ans = TypeName(x.ConnectionSiteCount)'),
        ("ConnectorFormat", 'ans = TypeName(x.ConnectorFormat)', 'ans = TypeName(x.ConnectorFormat.Parent)'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Decorative", 'ans = CStr(x.Decorative)', 'x.Decorative = True: ans = CStr(x.Decorative)'),
        ("Delete", 'x.Delete: ans = CStr(ws.Shapes.Count)', 'x.Delete: ans = "OK"'),
        ("Fill", 'ans = TypeName(x.Fill)', 'ans = TypeName(x.Fill.ForeColor)'),
        ("Flip", 'x.Flip msoFlipHorizontal: ans = CStr(ws.Shapes(1).HorizontalFlip)', 'x.Flip msoFlipVertical: ans = CStr(ws.Shapes(1).VerticalFlip)'),
        ("Glow", 'ans = TypeName(x.Glow)', 'ans = CStr(x.Glow.Radius)'),
        ("ID", 'ans = TypeName(x.ID)', 'ans = CStr(x.ID > 0)'),
        ("IncrementLeft", 'x.IncrementLeft 15: ans = CStr(ws.Shapes(1).Left)', 'x.IncrementLeft -5: ans = CStr(ws.Shapes(1).Left)'),
        ("IncrementRotation", 'x.IncrementRotation 30: ans = CStr(ws.Shapes(1).Rotation)', 'x.IncrementRotation 90: ans = CStr(ws.Shapes(1).Rotation)'),
        ("IncrementTop", 'x.IncrementTop 10: ans = CStr(ws.Shapes(1).Top)', 'x.IncrementTop -10: ans = CStr(ws.Shapes(1).Top)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = CStr(Len(x.Item(1).Name) > 0)'),
        ("Line", 'ans = TypeName(x.Line)', 'ans = TypeName(x.Line.ForeColor)'),
        ("Name", 'ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'x.Name = "SR1": ans = x.Name'),
        ("Reflection", 'ans = TypeName(x.Reflection)', 'ans = CStr(x.Reflection.Type)'),
        ("ScaleHeight", 'x.ScaleHeight 1.5, msoFalse: ans = CStr(ws.Shapes(1).Height)', 'x.ScaleHeight 0.5, msoFalse: ans = CStr(ws.Shapes(1).Height)'),
        ("ScaleWidth", 'x.ScaleWidth 1.5, msoFalse: ans = CStr(ws.Shapes(1).Width)', 'x.ScaleWidth 0.5, msoFalse: ans = CStr(ws.Shapes(1).Width)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = CStr(x.Count)'),
        ("Shadow", 'ans = TypeName(x.Shadow)', 'ans = TypeName(x.Shadow.Visible)'),
        ("SoftEdge", 'ans = TypeName(x.SoftEdge)', 'ans = CStr(x.SoftEdge.Radius)'),
        ("ThreeD", 'ans = TypeName(x.ThreeD)', 'ans = TypeName(x.ThreeD.Visible)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = msoAutoShape)'),
        ("Visible", 'ans = CStr(x.Visible)', 'x.Visible = msoFalse: ans = CStr(x.Visible)'),
        ("ZOrder", 'x.ZOrder msoBringToFront: ans = "OK"', 'x.ZOrder msoSendToBack: ans = "OK"'),
        ("ZOrderPosition", 'ans = CStr(x.ZOrderPosition)', 'ans = TypeName(x.ZOrderPosition)'),
    ]),
    ("Shapes", "Shapes", SHAPES_SETUP, [
        ("_Default", 'ans = TypeName(x(1))', 'ans = CStr(Len(x(1).Name) > 0)'),
        ("_NewEnum", 'Dim s As Variant, c As Long: For Each s In x: c = c + 1: Next: ans = CStr(c)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Next: ans = t'),
        ("AddCallout", 'Dim s As Shape: Set s = x.AddCallout(msoCalloutTwo, 10, 10, 80, 40): ans = TypeName(s) & "|" & x.Count', 'Dim s As Shape: Set s = x.AddCallout(msoCalloutOne, 5, 5, 50, 30): ans = CStr(s.Left)'),
        ("AddLabel", 'Dim s As Shape: Set s = x.AddLabel(msoTextOrientationHorizontal, 10, 10, 80, 30): ans = TypeName(s) & "|" & x.Count', 'Dim s As Shape: Set s = x.AddLabel(msoTextOrientationHorizontal, 5, 15, 60, 20): ans = CStr(s.Top)'),
        ("AddShape", 'Dim s As Shape: Set s = x.AddShape(msoShapeOval, 10, 10, 50, 50): ans = TypeName(s) & "|" & x.Count', 'Dim s As Shape: Set s = x.AddShape(msoShapeRectangle, 15, 25, 40, 30): ans = CStr(s.Width)'),
        ("BuildFreeform", 'Dim fb As FreeformBuilder: Set fb = x.BuildFreeform(msoEditingAuto, 10, 10): ans = TypeName(fb)', 'Dim fb As FreeformBuilder: Set fb = x.BuildFreeform(msoEditingCorner, 0, 0): fb.AddNodes msoSegmentLine, msoEditingAuto, 50, 50: ans = TypeName(fb.ConvertToShape)'),
        ("Count", 'ans = CStr(x.Count)', 'x.AddShape msoShapeOval, 5, 5, 20, 20: ans = CStr(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = CStr(x.Item(1).Left)'),
        ("Range", 'ans = TypeName(x.Range(Array(1))) & "|" & x.Range(Array(1)).Count', 'ans = x.Range(1).Name'),
    ]),
    ("TextFrame", "TextFrame", TEXTFRAME_SETUP, [
        ("AutoMargins", 'ans = CStr(x.AutoMargins)', 'x.AutoMargins = False: ans = CStr(x.AutoMargins)'),
        ("Characters", 'ans = x.Characters.Text', 'ans = x.Characters(1, 3).Text'),
    ]),
    ("TextFrame2", "TextFrame2", TEXTFRAME2_SETUP, [
        ("Column", 'ans = TypeName(x.Column)', 'ans = CStr(x.Column.Number)'),
        ("HasText", 'ans = CStr(x.HasText)', 'x.TextRange.Text = "": ans = CStr(x.HasText)'),
        ("TextRange", 'ans = x.TextRange.Text', 'x.TextRange.Text = "World": ans = x.TextRange.Text'),
    ]),
    ("Chart", "Chart", CHART_BASE + "    Set x = co.Chart\n", [
        ("AreaGroups", 'ans = TypeName(x.AreaGroups) & "|" & x.AreaGroups.Count', 'ans = CStr(x.AreaGroups.Count)'),
        ("BarGroups", 'ans = TypeName(x.BarGroups) & "|" & x.BarGroups.Count', 'ans = CStr(x.BarGroups.Count)'),
        ("ChartGroups", 'ans = TypeName(x.ChartGroups) & "|" & x.ChartGroups.Count', 'ans = TypeName(x.ChartGroups(1))'),
        ("ColumnGroups", 'ans = TypeName(x.ColumnGroups) & "|" & x.ColumnGroups.Count', 'ans = TypeName(x.ColumnGroups(1))'),
        ("DoughnutGroups", 'ans = TypeName(x.DoughnutGroups) & "|" & x.DoughnutGroups.Count', 'ans = CStr(x.DoughnutGroups.Count)'),
        ("FullSeriesCollection", 'ans = TypeName(x.FullSeriesCollection) & "|" & x.FullSeriesCollection.Count', 'ans = TypeName(x.FullSeriesCollection(1))'),
        ("LineGroups", 'ans = TypeName(x.LineGroups) & "|" & x.LineGroups.Count', 'ans = CStr(x.LineGroups.Count)'),
        ("Name", 'ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'ans = CStr(InStr(x.Name, co.Name) > 0)'),
        ("PieGroups", 'ans = TypeName(x.PieGroups) & "|" & x.PieGroups.Count', 'ans = CStr(x.PieGroups.Count)'),
        ("SeriesCollection", 'ans = TypeName(x.SeriesCollection) & "|" & x.SeriesCollection.Count', 'ans = TypeName(x.SeriesCollection(1))'),
        ("XYGroups", 'ans = TypeName(x.XYGroups) & "|" & x.XYGroups.Count', 'ans = CStr(x.XYGroups.Count)'),
    ]),
    ("ChartObject", "ChartObject", CHART_BASE + "    Set x = co\n", [
        ("BottomRightCell", 'ans = TypeName(x.BottomRightCell)', 'ans = CStr(x.BottomRightCell.Row >= x.TopLeftCell.Row)'),
        ("BringToFront", 'x.BringToFront: ans = "OK"', 'x.BringToFront: ans = CStr(x.ZOrder >= 1)'),
        ("Chart", 'ans = TypeName(x.Chart)', 'ans = CStr(x.Chart.ChartType)'),
        ("Delete", 'x.Delete: ans = CStr(ws.ChartObjects.Count)', 'x.Delete: ans = "OK"'),
        ("Duplicate", 'Dim d As Object: Set d = x.Duplicate: ans = TypeName(d) & "|" & ws.ChartObjects.Count', 'x.Duplicate: ans = CStr(ws.ChartObjects.Count)'),
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("Name", 'ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'x.Name = "CO1": ans = x.Name'),
        ("RoundedCorners", 'ans = CStr(x.RoundedCorners)', 'x.RoundedCorners = True: ans = CStr(x.RoundedCorners)'),
        ("SendToBack", 'x.SendToBack: ans = "OK"', 'x.SendToBack: ans = CStr(x.ZOrder >= 1)'),
        ("Shadow", 'ans = CStr(x.Shadow)', 'x.Shadow = True: ans = CStr(x.Shadow)'),
        ("ShapeRange", 'ans = TypeName(x.ShapeRange)', 'ans = CStr(x.ShapeRange.Count)'),
        ("TopLeftCell", 'ans = TypeName(x.TopLeftCell)', 'ans = CStr(x.TopLeftCell.Row >= 1)'),
        ("ZOrder", 'ans = CStr(x.ZOrder)', 'ans = TypeName(x.ZOrder)'),
    ]),
    ("ChartObjects", "ChartObjects", CHART_BASE + "    Set x = ws.ChartObjects\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Name'),
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, t As String: For Each c In x: t = TypeName(c): Next: ans = t'),
        ("Count", 'ans = CStr(x.Count)', 'ws.Shapes.AddChart xlLine, 50, 50, 100, 100: ans = CStr(x.Count)'),
        ("Delete", 'x.Delete: ans = CStr(ws.ChartObjects.Count)', 'x.Delete: ans = "OK"'),
        ("Duplicate", 'x.Duplicate: ans = CStr(ws.ChartObjects.Count)', 'Dim d As Object: Set d = x.Duplicate: ans = CStr(ws.ChartObjects.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = x.Item(1).Name'),
        ("Locked", 'ans = CStr(x.Locked)', 'x.Locked = False: ans = CStr(x.Locked)'),
        ("Placement", 'ans = CStr(x.Placement)', 'x.Placement = xlFreeFloating: ans = CStr(x.Placement)'),
        ("PrintObject", 'ans = CStr(x.PrintObject)', 'x.PrintObject = False: ans = CStr(x.PrintObject)'),
        ("ShapeRange", 'ans = TypeName(x.ShapeRange)', 'ans = CStr(x.ShapeRange.Count)'),
    ]),
    ("SeriesCollection", "SeriesCollection", CHART_BASE + "    Set x = co.Chart.SeriesCollection\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Name'),
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Next: ans = t'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = x.Item(1).Name'),
        ("NewSeries", 'Dim s As Series: Set s = x.NewSeries: ans = TypeName(s) & "|" & x.Count', 'x.NewSeries: ans = CStr(x.Count)'),
    ]),
    ("Axis", "Axis", CHART_BASE + "    Set x = co.Chart.Axes(xlValue)\n", [
        ("AxisGroup", 'ans = CStr(x.AxisGroup)', 'ans = CStr(x.AxisGroup = xlPrimary)'),
        ("AxisTitle", 'ans = TypeName(x.AxisTitle)', 'x.AxisTitle.Text = "Val": ans = x.AxisTitle.Text'),
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Delete", 'x.Delete: ans = CStr(co.Chart.HasAxis(xlValue))', 'x.Delete: ans = "OK"'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Line)'),
        ("MajorGridlines", 'ans = TypeName(x.MajorGridlines)', 'ans = TypeName(x.MajorGridlines.Border)'),
        ("MinorGridlines", 'ans = TypeName(x.MinorGridlines)', 'ans = TypeName(x.MinorGridlines.Border)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("TickLabels", 'ans = TypeName(x.TickLabels)', 'ans = TypeName(x.TickLabels.Font)'),
    ]),
    ("AxisTitle", "AxisTitle", CHART_BASE + "    Set x = co.Chart.Axes(xlValue).AxisTitle\n", [
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Characters", 'x.Text = "Sales": ans = x.Characters.Text', 'x.Text = "Revenue": ans = x.Characters(1, 3).Text'),
        ("Delete", 'x.Delete: ans = CStr(co.Chart.Axes(xlValue).HasTitle)', 'x.Delete: ans = "OK"'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("IncludeInLayout", 'ans = CStr(x.IncludeInLayout)', 'x.IncludeInLayout = False: ans = CStr(x.IncludeInLayout)'),
        ("Orientation", 'ans = TypeName(x.Orientation)', 'x.Orientation = xlHorizontal: ans = CStr(x.Orientation)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("Shadow", 'ans = CStr(x.Shadow)', 'x.Shadow = True: ans = CStr(x.Shadow)'),
    ]),
    ("ChartTitle", "ChartTitle", CHART_BASE + "    Set x = co.Chart.ChartTitle\n", [
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Characters", 'x.Text = "Report": ans = x.Characters.Text', 'x.Text = "Summary": ans = x.Characters(1, 3).Text'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Italic = True: ans = CStr(x.Font.Italic)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("IncludeInLayout", 'ans = CStr(x.IncludeInLayout)', 'x.IncludeInLayout = False: ans = CStr(x.IncludeInLayout)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("Orientation", 'ans = TypeName(x.Orientation)', 'x.Orientation = xlHorizontal: ans = CStr(x.Orientation)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("Shadow", 'ans = CStr(x.Shadow)', 'x.Shadow = True: ans = CStr(x.Shadow)'),
    ]),
    ("DataLabel", "DataLabel", CHART_BASE + "    Set x = co.Chart.SeriesCollection(1).Points(1).DataLabel\n", [
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Characters", 'x.Text = "Ten": ans = x.Characters.Text', 'x.Text = "Twenty": ans = x.Characters(1, 3).Text'),
        ("Delete", 'x.Delete: ans = "OK"', 'x.Delete: ans = CStr(co.Chart.SeriesCollection(1).Points(1).HasDataLabel)'),
        ("Fill", 'ans = TypeName(x.Fill)', 'ans = TypeName(x.Fill.ForeColor)'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("NumberFormat", 'ans = TypeName(x.NumberFormat)', 'x.NumberFormat = "0.0": ans = x.NumberFormat'),
        ("NumberFormatLinked", 'ans = CStr(x.NumberFormatLinked)', 'x.NumberFormatLinked = False: ans = CStr(x.NumberFormatLinked)'),
        ("Orientation", 'ans = TypeName(x.Orientation)', 'x.Orientation = xlHorizontal: ans = CStr(x.Orientation)'),
        ("ReadingOrder", 'ans = CStr(x.ReadingOrder)', 'x.ReadingOrder = xlLTR: ans = CStr(x.ReadingOrder)'),
        ("Separator", 'ans = TypeName(x.Separator)', 'x.Separator = "; ": ans = CStr(x.Separator)'),
        ("Shadow", 'ans = CStr(x.Shadow)', 'x.Shadow = True: ans = CStr(x.Shadow)'),
        ("ShowCategoryName", 'ans = CStr(x.ShowCategoryName)', 'x.ShowCategoryName = True: ans = CStr(x.ShowCategoryName)'),
        ("ShowLegendKey", 'ans = CStr(x.ShowLegendKey)', 'x.ShowLegendKey = True: ans = CStr(x.ShowLegendKey)'),
        ("ShowRange", 'ans = CStr(x.ShowRange)', 'x.ShowRange = False: ans = CStr(x.ShowRange)'),
        ("ShowSeriesName", 'ans = CStr(x.ShowSeriesName)', 'x.ShowSeriesName = True: ans = CStr(x.ShowSeriesName)'),
        ("ShowValue", 'ans = CStr(x.ShowValue)', 'x.ShowValue = False: ans = CStr(x.ShowValue)'),
        ("VerticalAlignment", 'ans = CStr(x.VerticalAlignment)', 'x.VerticalAlignment = xlCenter: ans = CStr(x.VerticalAlignment)'),
    ]),
    ("DataLabels", "DataLabels", CHART_BASE + "    Set x = co.Chart.SeriesCollection(1).DataLabels\n", [
        ("_NewEnum", 'Dim d As Variant, n As Long: For Each d In x: n = n + 1: Next: ans = CStr(n)', 'Dim d As Variant, t As String: For Each d In x: t = TypeName(d): Next: ans = t'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
    ]),
    ("Legend", "Legend", CHART_BASE + "    Set x = co.Chart.Legend\n", [
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Clear", 'x.Clear: ans = CStr(co.Chart.HasLegend)', 'x.Clear: ans = "OK"'),
        ("Delete", 'x.Delete: ans = CStr(co.Chart.HasLegend)', 'x.Delete: ans = "OK"'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("IncludeInLayout", 'ans = CStr(x.IncludeInLayout)', 'x.IncludeInLayout = False: ans = CStr(x.IncludeInLayout)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("LegendEntries", 'ans = TypeName(x.LegendEntries) & "|" & x.LegendEntries.Count', 'ans = TypeName(x.LegendEntries(1))'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("Shadow", 'ans = CStr(x.Shadow)', 'x.Shadow = True: ans = CStr(x.Shadow)'),
    ]),
    ("LegendEntry", "LegendEntry", CHART_BASE + "    Set x = co.Chart.Legend.LegendEntries(1)\n", [
        ("Delete", 'x.Delete: ans = "OK"', 'x.Delete: ans = CStr(co.Chart.Legend.LegendEntries.Count)'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Italic = True: ans = CStr(x.Font.Italic)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
    ]),
    ("LegendKey", "LegendKey", CHART_BASE + "    Set x = co.Chart.Legend.LegendEntries(1).LegendKey\n", [
        ("ClearFormats", 'x.ClearFormats: ans = "OK"', 'x.Shadow = True: x.ClearFormats: ans = CStr(x.Shadow)'),
        ("Delete", 'x.Delete: ans = "OK"', 'x.Delete: ans = CStr(co.Chart.SeriesCollection.Count)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("Shadow", 'ans = CStr(x.Shadow)', 'x.Shadow = True: ans = CStr(x.Shadow)'),
    ]),
    ("PlotArea", "PlotArea", CHART_BASE + "    Set x = co.Chart.PlotArea\n", [
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("ClearFormats", 'x.ClearFormats: ans = "OK"', 'x.ClearFormats: ans = x.Name'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("Height", 'ans = TypeName(x.Height) & "|" & (x.Height > 0)', 'ans = CStr(x.Height <= co.Height)'),
        ("InsideHeight", 'ans = TypeName(x.InsideHeight) & "|" & (x.InsideHeight > 0)', 'ans = CStr(x.InsideHeight <= x.Height)'),
        ("InsideLeft", 'ans = TypeName(x.InsideLeft) & "|" & (x.InsideLeft >= 0)', 'ans = CStr(x.InsideLeft >= x.Left)'),
        ("InsideTop", 'ans = TypeName(x.InsideTop) & "|" & (x.InsideTop >= 0)', 'ans = CStr(x.InsideTop >= x.Top)'),
        ("InsideWidth", 'ans = TypeName(x.InsideWidth) & "|" & (x.InsideWidth > 0)', 'ans = CStr(x.InsideWidth <= x.Width)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("Left", 'ans = TypeName(x.Left) & "|" & (x.Left >= 0)', 'ans = CStr(x.Left < co.Width)'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("Top", 'ans = TypeName(x.Top) & "|" & (x.Top >= 0)', 'ans = CStr(x.Top < co.Height)'),
        ("Width", 'ans = TypeName(x.Width) & "|" & (x.Width > 0)', 'ans = CStr(x.Width <= co.Width)'),
    ]),
    ("ChartArea", "ChartArea", CHART_BASE + "    Set x = co.Chart.ChartArea\n", [
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("ClearContents", 'x.ClearContents: ans = "OK"', 'x.ClearContents: ans = CStr(co.Chart.SeriesCollection.Count)'),
        ("ClearFormats", 'x.ClearFormats: ans = "OK"', 'x.ClearFormats: ans = x.Name'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
    ]),
    ("Point", "Point", CHART_BASE + "    Set x = co.Chart.SeriesCollection(1).Points(1)\n", [
        ("ApplyPictToEnd", 'ans = CStr(x.ApplyPictToEnd)', 'x.ApplyPictToEnd = True: ans = CStr(x.ApplyPictToEnd)'),
        ("ApplyPictToFront", 'ans = CStr(x.ApplyPictToFront)', 'x.ApplyPictToFront = True: ans = CStr(x.ApplyPictToFront)'),
        ("ApplyPictToSides", 'ans = CStr(x.ApplyPictToSides)', 'x.ApplyPictToSides = True: ans = CStr(x.ApplyPictToSides)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("PictureType", 'ans = TypeName(x.PictureType)', 'x.PictureType = xlStretch: ans = CStr(x.PictureType)'),
        ("PictureUnit2", 'ans = TypeName(x.PictureUnit2)', 'ans = CStr(x.PictureUnit2 >= 0)'),
    ]),
    ("Points", "Points", CHART_BASE + "    Set x = co.Chart.SeriesCollection(1).Points\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Name'),
        ("_NewEnum", 'Dim p As Variant, n As Long: For Each p In x: n = n + 1: Next: ans = CStr(n)', 'Dim p As Variant, t As String: For Each p In x: t = TypeName(p): Next: ans = t'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(2))', 'ans = x.Item(2).Name'),
    ]),
    ("Trendline", "Trendline", CHART_BASE + "    Set x = co.Chart.SeriesCollection(1).Trendlines(1)\n", [
        ("Backward", 'ans = CStr(x.Backward)', 'x.Backward = 1: ans = CStr(x.Backward)'),
        ("Backward2", 'ans = CStr(x.Backward2)', 'x.Backward2 = 2: ans = CStr(x.Backward2)'),
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("ClearFormats", 'x.ClearFormats: ans = "OK"', 'x.ClearFormats: ans = CStr(x.Index)'),
        ("DataLabel", 'x.DisplayEquation = True: ans = TypeName(x.DataLabel)', 'x.DisplayRSquared = True: ans = TypeName(x.DataLabel)'),
        ("Delete", 'x.Delete: ans = CStr(co.Chart.SeriesCollection(1).Trendlines.Count)', 'x.Delete: ans = "OK"'),
        ("DisplayEquation", 'ans = CStr(x.DisplayEquation)', 'x.DisplayEquation = True: ans = CStr(x.DisplayEquation)'),
        ("DisplayRSquared", 'ans = CStr(x.DisplayRSquared)', 'x.DisplayRSquared = True: ans = CStr(x.DisplayRSquared)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Line)'),
        ("Forward", 'ans = CStr(x.Forward)', 'x.Forward = 1: ans = CStr(x.Forward)'),
        ("Forward2", 'ans = CStr(x.Forward2)', 'x.Forward2 = 2: ans = CStr(x.Forward2)'),
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("Name", 'ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'x.Name = "TL1": ans = x.Name'),
        ("Order", 'x.Type = xlPolynomial: ans = CStr(x.Order)', 'x.Type = xlPolynomial: x.Order = 3: ans = CStr(x.Order)'),
        ("Period", 'x.Type = xlMovingAvg: ans = CStr(x.Period)', 'x.Type = xlMovingAvg: x.Period = 3: ans = CStr(x.Period)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("Type", 'ans = CStr(x.Type)', 'x.Type = xlExponential: ans = CStr(x.Type)'),
    ]),
    ("Trendlines", "Trendlines", CHART_BASE + "    Set x = co.Chart.SeriesCollection(1).Trendlines\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = CStr(x(1).Index)'),
        ("_NewEnum", 'Dim t As Variant, n As Long: For Each t In x: n = n + 1: Next: ans = CStr(n)', 'Dim t As Variant, nm As String: For Each t In x: nm = TypeName(t): Next: ans = nm'),
    ]),
]


def build_class_source(cls_name: str, vba_type: str, setup_code: str, cases: list[tuple[str, str, str]]) -> str:
    helpers: list[str] = []
    early_cases: list[str] = []
    late_cases: list[str] = []
    early_calls: list[str] = []
    late_calls: list[str] = []
    uses_co = "co.Chart" in setup_code or "Set x = co" in setup_code
    extra_param = ", ByVal co As ChartObject" if uses_co else ""
    extra_arg = ", co" if uses_co else ""
    for idx, (member, r1, r2) in enumerate(cases):
        for suffix, sig in (
            ("E", f"ByVal ws As Worksheet, ByVal x As {vba_type}{extra_param}"),
            ("L", f"ByVal ws As Worksheet, ByVal x As Object{extra_param}"),
        ):
            for rnum, body in ((1, r1), (2, r2)):
                helpers.append(
                    f"Private Function M_{idx}_{rnum}_{suffix}({sig}) As String\n"
                    f"    Dim ans As String\n"
                    f"    On Error GoTo Failed\n"
                    f"    {body}\n"
                    f"    M_{idx}_{rnum}_{suffix} = ans\n"
                    f"    Exit Function\n"
                    f"Failed:\n"
                    f"    M_{idx}_{rnum}_{suffix} = \"ERR \" & Err.Number\n"
                    f"End Function"
                )
        early_cases.append(
            f"    Case {idx}\n"
            f"        If rnd = 1 Then ans = M_{idx}_1_E(ws, x{extra_arg}) Else ans = M_{idx}_2_E(ws, x{extra_arg})"
        )
        late_cases.append(
            f"    Case {idx}\n"
            f"        If rnd = 1 Then ans = M_{idx}_1_L(ws, x{extra_arg}) Else ans = M_{idx}_2_L(ws, x{extra_arg})"
        )
        early_calls.append(
            f"    out = out & \"{member}=\" & RunOneEarly({idx}, rnd) & vbLf"
        )
        late_calls.append(
            f"    out = out & \"{member}=\" & RunOneLate({idx}, rnd) & vbLf"
        )
    return (
        "Option Explicit\n\n"
        + "\n\n".join(helpers)
        + "\n\n"
        + f"Public Function RunOneEarly(ByVal which As Long, ByVal rnd As Long) As String\n"
        + f"    Dim wb As Workbook, ws As Worksheet, x As {vba_type}, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + setup_code
        + "    Select Case which\n"
        + "\n".join(early_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneEarly = ans\nEnd Function\n\n"
        + "Public Function RunOneLate(ByVal which As Long, ByVal rnd As Long) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, x As Object, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + setup_code
        + "    Select Case which\n"
        + "\n".join(late_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneLate = ans\nEnd Function\n\n"
        + "Public Function RunEarly(ByVal rnd As Long) As String\n"
        + "    Dim out As String\n"
        + "\n".join(early_calls)
        + "\n    RunEarly = out\nEnd Function\n\n"
        + "Public Function RunLate(ByVal rnd As Long) As String\n"
        + "    Dim out As String\n"
        + "\n".join(late_calls)
        + "\n    RunLate = out\nEnd Function\n"
    )


def parse_report(text: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in text.splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


def main() -> None:
    from pyopenvba.exceptions import VBAUnsupportedError
    from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

    sources: dict[str, str] = {}
    supported_cases: dict[str, list[tuple[str, str, str]]] = {}
    predicted: dict[str, dict[str, dict[str, str]]] = {}

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    total_rows = 0
    skipped = 0
    for cls_name, vba_type, setup_code, cases in SPECS:
        src = build_class_source(cls_name, vba_type, setup_code, cases)
        mod = f"SCVerify_{cls_name}"
        app.add_module(src, name=mod)
        kept: list[tuple[str, str, str]] = []
        cls_pred: dict[str, dict[str, str]] = {}
        for idx, (m, r1, r2) in enumerate(cases):
            try:
                cls_pred[m] = {
                    "r1_early": str(app.run(f"{mod}.RunOneEarly", idx, 1)),
                    "r1_late": str(app.run(f"{mod}.RunOneLate", idx, 1)),
                    "r2_early": str(app.run(f"{mod}.RunOneEarly", idx, 2)),
                    "r2_late": str(app.run(f"{mod}.RunOneLate", idx, 2)),
                }
                kept.append((m, r1, r2))
            except VBAUnsupportedError:
                skipped += 1
        supported_cases[cls_name] = kept
        sources[cls_name] = build_class_source(cls_name, vba_type, setup_code, kept)
        predicted[cls_name] = cls_pred
        total_rows += len(kept)
    print(
        f"Predicted {total_rows} rows across {len(SPECS)} classes x 2 rounds x 2 bindings "
        f"(skipped {skipped} hitting VBAUnsupportedError).",
        flush=True,
    )

    measured: dict[str, dict[str, dict[str, str]]] = {}
    matches: list[list[str]] = []
    mismatches: list[dict[str, object]] = []

    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for cls_name, _, _, _ in SPECS:
            cases = supported_cases[cls_name]
            members = [m for m, _, _ in cases]
            if not members:
                measured[cls_name] = {}
                continue
            src = sources[cls_name]
            reports: dict[str, dict[str, str]] = {}
            for tag, fn, rnd in (
                ("r1_early", "RunEarly", 1),
                ("r1_late", "RunLate", 1),
                ("r2_early", "RunEarly", 2),
                ("r2_late", "RunLate", 2),
            ):
                try:
                    done = excel.run_vba(src, fn, (rnd,), timeout=90.0, line_numbers=False)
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
                if row == predicted[cls_name][m]:
                    matches.append([cls_name, m])
                    cls_match += 1
                else:
                    mismatches.append({
                        "object": cls_name,
                        "member": m,
                        "predicted": predicted[cls_name][m],
                        "excel": row,
                    })
            measured[cls_name] = cls_meas
            print(f"  {cls_name}: {cls_match}/{len(members)} exact matches", flush=True)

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
