"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL sub-object and Application setting members across
25 classes (DisplayFormat, IconSetCondition, SparklineGroup, SparkPoints,
TableStyleElement/Elements, Font2, GradientStops, OfficeTheme, ThemeColorScheme,
TextColumn2, FullSeriesCollection, CategoryCollection, ErrorBars, Graphic, Page,
DrawingObjects, Dialogs, DocumentInspectors, SignatureSet, XmlMaps, CustomXMLParts,
QueryTables, Range, and Application settings).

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

OUT = ROOT / "tests/fixtures/subobjects_verify_batch8.json"

CHART_BASE = (
    '    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "S1"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 25\n'
    '    ws.Range("A4").Value = "Z": ws.Range("B4").Value = 15\n'
    '    ws.Shapes.AddChart xlColumnClustered, 100, 10, 320, 220\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:B4")\n'
)

SPARK_BASE = (
    '    ws.Range("A1").Value = 1: ws.Range("A2").Value = 4: ws.Range("A3").Value = 2\n'
    '    Dim sg As SparklineGroup\n'
    '    Set sg = ws.Range("B1").SparklineGroups.Add(Type:=xlSparkLine, SourceData:="A1:A3")\n'
)

SHAPE_BASE = (
    '    Dim sh As Shape\n'
    '    Set sh = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 100, 50)\n'
    '    sh.TextFrame2.TextRange.Text = "Hello"\n'
)

# (cls_name, vba_type, setup_code, [(member, r1, r2), ...])
SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("Application", "Application", "    Set x = Application\n", [
        ("DisplayAlerts", 'Dim old As Boolean: old = x.DisplayAlerts: x.DisplayAlerts = False: ans = CStr(x.DisplayAlerts): x.DisplayAlerts = old', 'Dim old As Boolean: old = x.DisplayAlerts: x.DisplayAlerts = True: ans = CStr(x.DisplayAlerts): x.DisplayAlerts = old'),
        ("EnableEvents", 'Dim old As Boolean: old = x.EnableEvents: x.EnableEvents = False: ans = CStr(x.EnableEvents): x.EnableEvents = old', 'Dim old As Boolean: old = x.EnableEvents: x.EnableEvents = True: ans = CStr(x.EnableEvents): x.EnableEvents = old'),
        ("FixedDecimal", 'Dim old As Boolean: old = x.FixedDecimal: x.FixedDecimal = True: ans = CStr(x.FixedDecimal): x.FixedDecimal = old', 'Dim old As Boolean: old = x.FixedDecimal: x.FixedDecimal = False: ans = CStr(x.FixedDecimal): x.FixedDecimal = old'),
        ("FixedDecimalPlaces", 'Dim old As Long: old = x.FixedDecimalPlaces: x.FixedDecimalPlaces = 3: ans = CStr(x.FixedDecimalPlaces): x.FixedDecimalPlaces = old', 'Dim old As Long: old = x.FixedDecimalPlaces: x.FixedDecimalPlaces = 2: ans = CStr(x.FixedDecimalPlaces): x.FixedDecimalPlaces = old'),
        ("Iteration", 'Dim old As Boolean: old = x.Iteration: x.Iteration = True: ans = CStr(x.Iteration): x.Iteration = old', 'Dim old As Boolean: old = x.Iteration: x.Iteration = False: ans = CStr(x.Iteration): x.Iteration = old'),
        ("MaxChange", 'Dim old As Double: old = x.MaxChange: x.MaxChange = 0.01: ans = CStr(x.MaxChange): x.MaxChange = old', 'Dim old As Double: old = x.MaxChange: x.MaxChange = 0.001: ans = CStr(x.MaxChange): x.MaxChange = old'),
        ("MaxIterations", 'Dim old As Long: old = x.MaxIterations: x.MaxIterations = 50: ans = CStr(x.MaxIterations): x.MaxIterations = old', 'Dim old As Long: old = x.MaxIterations: x.MaxIterations = 100: ans = CStr(x.MaxIterations): x.MaxIterations = old'),
        ("ReferenceStyle", 'Dim old As Long: old = x.ReferenceStyle: x.ReferenceStyle = xlR1C1: ans = CStr(x.ReferenceStyle): x.ReferenceStyle = old', 'Dim old As Long: old = x.ReferenceStyle: x.ReferenceStyle = xlA1: ans = CStr(x.ReferenceStyle): x.ReferenceStyle = old'),
        ("ScreenUpdating", 'Dim old As Boolean: old = x.ScreenUpdating: x.ScreenUpdating = False: ans = CStr(x.ScreenUpdating): x.ScreenUpdating = old', 'Dim old As Boolean: old = x.ScreenUpdating: x.ScreenUpdating = True: ans = CStr(x.ScreenUpdating): x.ScreenUpdating = old'),
        ("SheetsInNewWorkbook", 'Dim old As Long: old = x.SheetsInNewWorkbook: x.SheetsInNewWorkbook = 3: ans = CStr(x.SheetsInNewWorkbook): x.SheetsInNewWorkbook = old', 'Dim old As Long: old = x.SheetsInNewWorkbook: x.SheetsInNewWorkbook = 1: ans = CStr(x.SheetsInNewWorkbook): x.SheetsInNewWorkbook = old'),
        ("UseSystemSeparators", 'Dim old As Boolean: old = x.UseSystemSeparators: x.UseSystemSeparators = False: ans = CStr(x.UseSystemSeparators): x.UseSystemSeparators = old', 'Dim old As Boolean: old = x.UseSystemSeparators: x.UseSystemSeparators = True: ans = CStr(x.UseSystemSeparators): x.UseSystemSeparators = old'),
    ]),
    ("DisplayFormat", "DisplayFormat", '    ws.Range("A1").Value = "Hello": ws.Range("A1").NumberFormat = "0.00"\n    Set x = ws.Range("A1").DisplayFormat\n', [
        ("Borders", 'ans = TypeName(x.Borders)', 'ans = CStr(x.Borders.Count)'),
        ("Font", 'ans = TypeName(x.Font)', 'ans = CStr(x.Font.Bold)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("MergeCells", 'ans = CStr(x.MergeCells)', 'ws.Range("A1:B1").Merge: ans = CStr(ws.Range("A1").DisplayFormat.MergeCells)'),
        ("NumberFormat", 'ans = CStr(x.NumberFormat)', 'ws.Range("A1").NumberFormat = "@": ans = CStr(ws.Range("A1").DisplayFormat.NumberFormat)'),
        ("NumberFormatLocal", 'ans = CStr(x.NumberFormatLocal)', 'ws.Range("A1").NumberFormat = "General": ans = CStr(ws.Range("A1").DisplayFormat.NumberFormatLocal)'),
        ("Style", 'ans = TypeName(x.Style)', 'ans = x.Style.Name'),
    ]),
    ("IconSetCondition", "IconSetCondition", '    Set x = ws.Range("A1:A5").FormatConditions.AddIconSetCondition\n', [
        ("AppliesTo", 'ans = x.AppliesTo.Address(False, False)', 'ans = TypeName(x.AppliesTo)'),
        ("IconCriteria", 'ans = TypeName(x.IconCriteria) & "|" & x.IconCriteria.Count', 'ans = CStr(x.IconCriteria(2).Value)'),
        ("Priority", 'ans = CStr(x.Priority)', 'ans = TypeName(x.Priority)'),
        ("PTCondition", 'ans = CStr(x.PTCondition)', 'ans = TypeName(x.PTCondition)'),
        ("SetFirstPriority", 'x.SetFirstPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A5").FormatConditions.AddIconSetCondition: x.SetFirstPriority: ans = CStr(x.Priority)'),
        ("SetLastPriority", 'x.SetLastPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A5").FormatConditions.AddIconSetCondition: x.SetLastPriority: ans = CStr(x.Priority)'),
        ("StopIfTrue", 'ans = CStr(x.StopIfTrue)', 'ans = TypeName(x.StopIfTrue)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = xlIconSets)'),
    ]),
    ("SparklineGroup", "SparklineGroup", SPARK_BASE + "    Set x = sg\n", [
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Next: ans = t'),
        ("Axes", 'ans = TypeName(x.Axes)', 'ans = TypeName(x.Axes.Horizontal)'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = x.Item(1).Location.Address(False, False)'),
        ("Location", 'ans = x.Location.Address(False, False)', 'ans = TypeName(x.Location)'),
        ("Points", 'ans = TypeName(x.Points)', 'ans = TypeName(x.Points.Highpoint)'),
        ("SeriesColor", 'ans = TypeName(x.SeriesColor)', 'x.SeriesColor.Color = RGB(255, 0, 0): ans = CStr(x.SeriesColor.Color)'),
    ]),
    ("SparkPoints", "SparkPoints", SPARK_BASE + "    Set x = sg.Points\n", [
        ("Firstpoint", 'ans = TypeName(x.Firstpoint)', 'x.Firstpoint.Visible = True: ans = CStr(x.Firstpoint.Visible)'),
        ("Highpoint", 'ans = TypeName(x.Highpoint)', 'x.Highpoint.Visible = True: ans = CStr(x.Highpoint.Visible)'),
        ("Lastpoint", 'ans = TypeName(x.Lastpoint)', 'x.Lastpoint.Visible = True: ans = CStr(x.Lastpoint.Visible)'),
        ("Lowpoint", 'ans = TypeName(x.Lowpoint)', 'x.Lowpoint.Visible = True: ans = CStr(x.Lowpoint.Visible)'),
        ("Markers", 'ans = TypeName(x.Markers)', 'x.Markers.Visible = True: ans = CStr(x.Markers.Visible)'),
        ("Negative", 'ans = TypeName(x.Negative)', 'x.Negative.Visible = True: ans = CStr(x.Negative.Visible)'),
    ]),
    ("TableStyleElement", "TableStyleElement", '    Dim ts As TableStyle\n    Set ts = wb.TableStyles.Add("TS1")\n    Set x = ts.TableStyleElements(xlHeaderRow)\n', [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Borders", 'ans = TypeName(x.Borders)', 'ans = CStr(x.Borders.Count)'),
        ("Clear", 'x.Font.Bold = True: x.Clear: ans = CStr(x.HasFormat)', 'x.Clear: ans = CStr(x.HasFormat)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'x.Interior.Color = RGB(10, 20, 30): ans = CStr(x.Interior.Color)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("TableStyleElements", "TableStyleElements", '    Dim ts As TableStyle\n    Set ts = wb.TableStyles.Add("TS1")\n    Set x = ts.TableStyleElements\n', [
        ("_Default", 'ans = TypeName(x(xlHeaderRow))', 'ans = CStr(x(xlHeaderRow).HasFormat)'),
        ("_NewEnum", 'Dim e As Variant, n As Long: For Each e In x: n = n + 1: Next: ans = CStr(n > 0)', 'Dim e As Variant, t As String: For Each e In x: t = TypeName(e): Exit For: Next: ans = t'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count > 0)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Item", 'ans = TypeName(x.Item(xlHeaderRow))', 'ans = CStr(x.Item(xlTotalRow).HasFormat)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = x.Parent.Name'),
    ]),
    ("Font2", "Object", SHAPE_BASE + "    Set x = sh.TextFrame2.TextRange.Font\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Fill", 'ans = TypeName(x.Fill)', 'ans = TypeName(x.Fill.ForeColor)'),
        ("Glow", 'ans = TypeName(x.Glow)', 'ans = CStr(x.Glow.Radius)'),
        ("Line", 'ans = TypeName(x.Line)', 'ans = TypeName(x.Line.ForeColor)'),
        ("NameAscii", 'ans = TypeName(x.NameAscii)', 'x.NameAscii = "Arial": ans = x.NameAscii'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("GradientStops", "Object", SHAPE_BASE + "    sh.Fill.OneColorGradient msoGradientHorizontal, 1, 0.5\n    Set x = sh.Fill.GradientStops\n", [
        ("_NewEnum", 'Dim g As Variant, n As Long: For Each g In x: n = n + 1: Next: ans = CStr(n)', 'Dim g As Variant, t As String: For Each g In x: t = TypeName(g): Next: ans = t'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Delete", 'x.Insert RGB(255, 0, 0), 0.5: x.Delete 2: ans = CStr(x.Count)', 'x.Insert RGB(0, 255, 0), 0.3: x.Delete 2: ans = CStr(x.Count)'),
        ("Insert", 'x.Insert RGB(255, 0, 0), 0.5: ans = CStr(x.Count)', 'x.Insert RGB(0, 0, 255), 0.25: ans = CStr(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = TypeName(x.Item(1).Color)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("OfficeTheme", "Object", "    Set x = wb.Theme\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
        ("ThemeColorScheme", 'ans = TypeName(x.ThemeColorScheme)', 'ans = CStr(x.ThemeColorScheme.Count)'),
        ("ThemeEffectScheme", 'ans = TypeName(x.ThemeEffectScheme)', 'ans = TypeName(x.ThemeEffectScheme.Parent)'),
        ("ThemeFontScheme", 'ans = TypeName(x.ThemeFontScheme)', 'ans = TypeName(x.ThemeFontScheme.MajorFont)'),
    ]),
    ("ThemeColorScheme", "Object", "    Set x = wb.Theme.ThemeColorScheme\n", [
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, t As String: For Each c In x: t = TypeName(c): Exit For: Next: ans = t'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Colors", 'ans = TypeName(x.Colors(msoThemeAccent1))', 'ans = TypeName(x.Colors(msoThemeAccent1).RGB)'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("TextColumn2", "Object", SHAPE_BASE + "    Set x = sh.TextFrame2.Column\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Number", 'ans = CStr(x.Number)', 'x.Number = 2: ans = CStr(x.Number)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
        ("Spacing", 'ans = CStr(x.Spacing)', 'x.Spacing = 12: ans = CStr(x.Spacing)'),
        ("TextDirection", 'ans = CStr(x.TextDirection)', 'x.TextDirection = msoTextDirectionLeftToRight: ans = CStr(x.TextDirection)'),
    ]),
    ("FullSeriesCollection", "FullSeriesCollection", CHART_BASE + "    Set x = co.Chart.FullSeriesCollection\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Name'),
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Next: ans = t'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = x.Item(1).Name'),
    ]),
    ("CategoryCollection", "CategoryCollection", CHART_BASE + "    Set x = co.Chart.ChartGroups(1).CategoryCollection\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Name'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = x.Item(2).Name'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("ErrorBars", "ErrorBars", CHART_BASE + "    co.Chart.SeriesCollection(1).HasErrorBars = True\n    Set x = co.Chart.SeriesCollection(1).ErrorBars\n", [
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Delete", 'x.Delete: ans = CStr(co.Chart.SeriesCollection(1).HasErrorBars)', 'x.Delete: ans = "OK"'),
        ("EndStyle", 'ans = CStr(x.EndStyle)', 'x.EndStyle = xlNoCap: ans = CStr(x.EndStyle)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Line)'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
    ]),
    ("Graphic", "Graphic", "    Set x = ws.PageSetup.CenterHeaderPicture\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Brightness", 'ans = CStr(x.Brightness)', 'x.Brightness = 0.75: ans = CStr(x.Brightness)'),
        ("ColorType", 'ans = CStr(x.ColorType)', 'x.ColorType = msoPictureGrayscale: ans = CStr(x.ColorType)'),
        ("Contrast", 'ans = CStr(x.Contrast)', 'x.Contrast = 0.25: ans = CStr(x.Contrast)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("CropBottom", 'ans = CStr(x.CropBottom)', 'x.CropBottom = 5: ans = CStr(x.CropBottom)'),
        ("CropLeft", 'ans = CStr(x.CropLeft)', 'x.CropLeft = 3: ans = CStr(x.CropLeft)'),
        ("CropRight", 'ans = CStr(x.CropRight)', 'x.CropRight = 4: ans = CStr(x.CropRight)'),
        ("CropTop", 'ans = CStr(x.CropTop)', 'x.CropTop = 2: ans = CStr(x.CropTop)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("Page", "Page", "    Set x = ws.PageSetup.FirstPage\n", [
        ("CenterFooter", 'ans = TypeName(x.CenterFooter)', 'x.CenterFooter.Text = "CF": ans = x.CenterFooter.Text'),
        ("CenterHeader", 'ans = TypeName(x.CenterHeader)', 'x.CenterHeader.Text = "CH": ans = x.CenterHeader.Text'),
        ("LeftFooter", 'ans = TypeName(x.LeftFooter)', 'x.LeftFooter.Text = "LF": ans = x.LeftFooter.Text'),
        ("LeftHeader", 'ans = TypeName(x.LeftHeader)', 'x.LeftHeader.Text = "LH": ans = x.LeftHeader.Text'),
        ("RightFooter", 'ans = TypeName(x.RightFooter)', 'x.RightFooter.Text = "RF": ans = x.RightFooter.Text'),
        ("RightHeader", 'ans = TypeName(x.RightHeader)', 'x.RightHeader.Text = "RH": ans = x.RightHeader.Text'),
    ]),
    ("DrawingObjects", "DrawingObjects", "    ws.Buttons.Add 10, 10, 60, 20\n    Set x = ws.DrawingObjects\n", [
        ("_NewEnum", 'Dim d As Variant, n As Long: For Each d In x: n = n + 1: Next: ans = CStr(n)', 'Dim d As Variant, t As String: For Each d In x: t = TypeName(d): Next: ans = t'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("BringToFront", 'x.BringToFront: ans = "OK"', 'x.BringToFront: ans = CStr(x.Count)'),
        ("Delete", 'x.Delete: ans = CStr(ws.Shapes.Count)', 'x.Delete: ans = "OK"'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is ws)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = CStr(x.Count)'),
        ("SendToBack", 'x.SendToBack: ans = "OK"', 'x.SendToBack: ans = CStr(x.Count)'),
    ]),
    ("Dialogs", "Dialogs", "    Set x = Application.Dialogs\n", [
        ("_Default", 'ans = TypeName(x(xlDialogOpen))', 'ans = TypeName(x(xlDialogSaveAs))'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count > 100)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Item", 'ans = TypeName(x.Item(xlDialogOpen))', 'ans = TypeName(x.Item(xlDialogPrint))'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = x.Parent.Name'),
    ]),
    ("DocumentInspectors", "Object", "    Set x = wb.DocumentInspectors\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = TypeName(x.Count)', 'ans = CStr(x.Count >= 0)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
    ]),
    ("SignatureSet", "Object", "    Set x = wb.Signatures\n", [
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
    ]),
    ("XmlMaps", "XmlMaps", "    Set x = wb.XmlMaps\n", [
        ("_NewEnum", 'Dim m As Variant, n As Long: For Each m In x: n = n + 1: Next: ans = CStr(n)', 'Dim m As Variant, n As Long: For Each m In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
    ]),
    ("CustomXMLParts", "Object", "    Set x = wb.CustomXMLParts\n", [
        ("_NewEnum", 'Dim p As Variant, n As Long: For Each p In x: n = n + 1: Next: ans = CStr(n >= 0)', 'Dim p As Variant, n As Long: For Each p In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = TypeName(x.Count)', 'ans = CStr(x.Count >= 0)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
        ("SelectByID", 'ans = CStr(x.SelectByID("{00000000-0000-0000-0000-000000000000}") Is Nothing)', 'ans = TypeName(x.SelectByID("{00000000-0000-0000-0000-000000000000}"))'),
        ("SelectByNamespace", 'ans = TypeName(x.SelectByNamespace("urn:none")) & "|" & x.SelectByNamespace("urn:none").Count', 'ans = CStr(x.SelectByNamespace("urn:missing").Count)'),
    ]),
    ("QueryTables", "QueryTables", "    Set x = ws.QueryTables\n", [
        ("_NewEnum", 'Dim q As Variant, n As Long: For Each q In x: n = n + 1: Next: ans = CStr(n)', 'Dim q As Variant, n As Long: For Each q In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is ws)'),
    ]),
    ("Range", "Range", '    ws.Range("A1").Value = "Alpha": ws.Range("A2").Value = 10: ws.Range("B1").Value = "Beta": ws.Range("B2").Value = 20\n    Set x = ws.Range("A1:B2")\n', [
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, s As String: For Each c In x: s = s & CStr(c.Value) & ",": Next: ans = s'),
        ("AddCommentThreaded", 'Dim ct As CommentThreaded: Set ct = ws.Range("C1").AddCommentThreaded("Hi"): ans = ct.Text', 'ws.Range("C2").AddCommentThreaded "Note": ans = ws.Range("C2").CommentThreaded.Text'),
        ("BorderAround", 'x.BorderAround LineStyle:=xlContinuous: ans = CStr(x.Borders(xlEdgeTop).LineStyle)', 'x.BorderAround LineStyle:=xlDash, Weight:=xlThin: ans = CStr(x.Borders(xlEdgeBottom).LineStyle)'),
        ("CalculateRowMajorOrder", 'ws.Range("C1").Formula = "=A2+B2": ws.Range("C1").CalculateRowMajorOrder: ans = CStr(ws.Range("C1").Value)', 'ws.Range("C1").Formula = "=B2-A2": ws.Range("C1").CalculateRowMajorOrder: ans = CStr(ws.Range("C1").Value)'),
        ("CreateNames", 'x.CreateNames Top:=True, Left:=False, Bottom:=False, Right:=False: ans = CStr(wb.Names.Count)', 'x.CreateNames Top:=True: ans = wb.Names("Alpha").RefersTo'),
        ("ListNames", 'wb.Names.Add "MyVal", "=42": ws.Range("D1").ListNames: ans = CStr(ws.Range("D1").Value)', 'wb.Names.Add "MyVal", "=99": ws.Range("E1").ListNames: ans = CStr(ws.Range("E1").Value)'),
        ("Name", 'x.Name = "Box1": ans = x.Name.Name', 'ws.Range("C3").Name = "CellC3": ans = ws.Range("C3").Name.Name'),
        ("ShowDependents", 'ws.Range("C1").Formula = "=A2*2": ws.Range("A2").ShowDependents: ans = "OK"', 'ws.Range("A2").ShowDependents Remove:=True: ans = "OK"'),
        ("ShowPrecedents", 'ws.Range("C1").Formula = "=A2*2": ws.Range("C1").ShowPrecedents: ans = "OK"', 'ws.Range("C1").ShowPrecedents Remove:=True: ans = "OK"'),
    ]),
]


def build_class_source(cls_name: str, vba_type: str, setup_code: str, cases: list[tuple[str, str, str]]) -> str:
    helpers: list[str] = []
    early_cases: list[str] = []
    late_cases: list[str] = []
    early_calls: list[str] = []
    late_calls: list[str] = []
    extras: list[tuple[str, str]] = []
    if "Dim co As ChartObject" in setup_code:
        extras.append(("co", "ChartObject"))
    if "Dim sh As Shape" in setup_code:
        extras.append(("sh", "Shape"))
    if "Dim sg As SparklineGroup" in setup_code:
        extras.append(("sg", "SparklineGroup"))
    extra_params = "".join(f", ByVal {n} As {t}" for n, t in extras)
    extra_args = "".join(f", {n}" for n, _ in extras)

    for idx, (member, r1, r2) in enumerate(cases):
        for suffix, sig in (
            ("E", f"ByVal wb As Workbook, ByVal ws As Worksheet, ByVal x As {vba_type}{extra_params}"),
            ("L", f"ByVal wb As Workbook, ByVal ws As Worksheet, ByVal x As Object{extra_params}"),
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
            f"        If rnd = 1 Then ans = M_{idx}_1_E(wb, ws, x{extra_args}) Else ans = M_{idx}_2_E(wb, ws, x{extra_args})"
        )
        late_cases.append(
            f"    Case {idx}\n"
            f"        If rnd = 1 Then ans = M_{idx}_1_L(wb, ws, x{extra_args}) Else ans = M_{idx}_2_L(wb, ws, x{extra_args})"
        )
        early_calls.append(f"    out = out & \"{member}=\" & RunOneEarly({idx}, rnd) & vbLf")
        late_calls.append(f"    out = out & \"{member}=\" & RunOneLate({idx}, rnd) & vbLf")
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
        mod = f"SubVerify_{cls_name}"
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
