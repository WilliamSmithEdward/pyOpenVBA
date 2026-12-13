"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL ChartGroup, Series, DataTable, ChartFormat,
CalloutFormat, PivotTable/Field/Cache/Cell/Filter, ListObject/AutoFilter/Sort,
Hyperlink/Comment/Validation/PageBreak/Tab/AllowEditRange members across 39 classes.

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

OUT = ROOT / "tests/fixtures/pivots_charts2_tables_verify_batch7.json"

CHART_BASE = (
    '    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "S1"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 25\n'
    '    ws.Range("A4").Value = "Z": ws.Range("B4").Value = 15\n'
    '    ws.Shapes.AddChart xlColumnClustered, 100, 10, 320, 220\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:B4")\n'
    '    co.Chart.HasDataTable = True\n'
)

PIVOT_BASE = (
    '    ws.Range("A1").Value = "Region": ws.Range("B1").Value = "Item": ws.Range("C1").Value = "Sales"\n'
    '    ws.Range("A2").Value = "East": ws.Range("B2").Value = "Pen": ws.Range("C2").Value = 10\n'
    '    ws.Range("A3").Value = "West": ws.Range("B3").Value = "Pen": ws.Range("C3").Value = 20\n'
    '    ws.Range("A4").Value = "East": ws.Range("B4").Value = "Pad": ws.Range("C4").Value = 30\n'
    '    ws.Range("A5").Value = "West": ws.Range("B5").Value = "Pad": ws.Range("C5").Value = 40\n'
    '    Dim pc As PivotCache, pt As PivotTable\n'
    '    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=ws.Range("A1:C5"))\n'
    '    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("E1"), TableName:="PT1")\n'
    '    pt.PivotFields("Region").Orientation = xlRowField\n'
    '    pt.PivotFields("Item").Orientation = xlColumnField\n'
    '    pt.AddDataField pt.PivotFields("Sales"), "Sum of Sales", xlSum\n'
)

TABLE_BASE = (
    '    ws.Range("A1").Value = "Name": ws.Range("B1").Value = "Score"\n'
    '    ws.Range("A2").Value = "Alice": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "Bob": ws.Range("B3").Value = 25\n'
    '    ws.Range("A4").Value = "Cara": ws.Range("B4").Value = 15\n'
    '    Dim lo As ListObject\n'
    '    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B4"), , xlYes)\n'
)

AUTOFILTER_BASE = (
    '    ws.Range("A1").Value = "K": ws.Range("B1").Value = "V"\n'
    '    ws.Range("A2").Value = "A": ws.Range("B2").Value = 1\n'
    '    ws.Range("A3").Value = "B": ws.Range("B3").Value = 2\n'
    '    ws.Range("A1:B3").AutoFilter Field:=1, Criteria1:="A"\n'
)

# (cls_name, vba_type, setup_code, [(member, r1, r2), ...])
SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("ChartGroup", "ChartGroup", CHART_BASE + "    Set x = co.Chart.ChartGroups(1)\n", [
        ("CategoryCollection", 'ans = TypeName(x.CategoryCollection)', 'ans = CStr(x.CategoryCollection.Count)'),
        ("FullCategoryCollection", 'ans = TypeName(x.FullCategoryCollection)', 'ans = CStr(x.FullCategoryCollection.Count)'),
        ("GapWidth", 'ans = TypeName(x.GapWidth)', 'x.GapWidth = 100: ans = CStr(x.GapWidth)'),
        ("HasSeriesLines", 'ans = CStr(x.HasSeriesLines)', 'ans = TypeName(x.HasSeriesLines)'),
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("SeriesCollection", 'ans = TypeName(x.SeriesCollection) & "|" & x.SeriesCollection.Count', 'ans = TypeName(x.SeriesCollection(1))'),
        ("VaryByCategories", 'ans = CStr(x.VaryByCategories)', 'x.VaryByCategories = True: ans = CStr(x.VaryByCategories)'),
    ]),
    ("Series", "Series", CHART_BASE + "    Set x = co.Chart.SeriesCollection(1)\n", [
        ("ApplyPictToEnd", 'ans = CStr(x.ApplyPictToEnd)', 'x.ApplyPictToEnd = True: ans = CStr(x.ApplyPictToEnd)'),
        ("ApplyPictToFront", 'ans = CStr(x.ApplyPictToFront)', 'x.ApplyPictToFront = True: ans = CStr(x.ApplyPictToFront)'),
        ("ApplyPictToSides", 'ans = CStr(x.ApplyPictToSides)', 'x.ApplyPictToSides = True: ans = CStr(x.ApplyPictToSides)'),
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Delete", 'x.Delete: ans = CStr(co.Chart.SeriesCollection.Count)', 'x.Delete: ans = "OK"'),
        ("ErrorBars", 'x.HasErrorBars = True: ans = TypeName(x.ErrorBars)', 'x.HasErrorBars = True: ans = TypeName(x.ErrorBars.Border)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("InvertIfNegative", 'ans = CStr(x.InvertIfNegative)', 'x.InvertIfNegative = True: ans = CStr(x.InvertIfNegative)'),
        ("IsFiltered", 'ans = CStr(x.IsFiltered)', 'ans = TypeName(x.IsFiltered)'),
        ("PictureType", 'ans = TypeName(x.PictureType)', 'x.PictureType = xlStretch: ans = CStr(x.PictureType)'),
        ("PictureUnit2", 'ans = TypeName(x.PictureUnit2)', 'ans = CStr(x.PictureUnit2 >= 0)'),
        ("PlotColorIndex", 'ans = TypeName(x.PlotColorIndex)', 'ans = CStr(x.PlotColorIndex >= 0)'),
        ("Points", 'ans = TypeName(x.Points) & "|" & x.Points.Count', 'ans = TypeName(x.Points(1))'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("Shadow", 'ans = CStr(x.Shadow)', 'x.Shadow = True: ans = CStr(x.Shadow)'),
        ("Trendlines", 'ans = TypeName(x.Trendlines) & "|" & x.Trendlines.Count', 'x.Trendlines.Add: ans = CStr(x.Trendlines.Count)'),
    ]),
    ("DataTable", "DataTable", CHART_BASE + "    Set x = co.Chart.DataTable\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Delete", 'x.Delete: ans = CStr(co.Chart.HasDataTable)', 'x.Delete: ans = "OK"'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("HasBorderHorizontal", 'ans = CStr(x.HasBorderHorizontal)', 'x.HasBorderHorizontal = False: ans = CStr(x.HasBorderHorizontal)'),
        ("HasBorderOutline", 'ans = CStr(x.HasBorderOutline)', 'x.HasBorderOutline = False: ans = CStr(x.HasBorderOutline)'),
        ("HasBorderVertical", 'ans = CStr(x.HasBorderVertical)', 'x.HasBorderVertical = False: ans = CStr(x.HasBorderVertical)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is co.Chart)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
        ("ShowLegendKey", 'ans = CStr(x.ShowLegendKey)', 'x.ShowLegendKey = False: ans = CStr(x.ShowLegendKey)'),
    ]),
    ("ChartFormat", "ChartFormat", CHART_BASE + "    Set x = co.Chart.PlotArea.Format\n", [
        ("Fill", 'ans = TypeName(x.Fill)', 'ans = TypeName(x.Fill.ForeColor)'),
        ("Glow", 'ans = TypeName(x.Glow)', 'ans = CStr(x.Glow.Radius)'),
        ("Line", 'ans = TypeName(x.Line)', 'ans = TypeName(x.Line.ForeColor)'),
        ("Shadow", 'ans = TypeName(x.Shadow)', 'ans = TypeName(x.Shadow.Visible)'),
        ("SoftEdge", 'ans = TypeName(x.SoftEdge)', 'ans = CStr(x.SoftEdge.Radius)'),
        ("ThreeD", 'ans = TypeName(x.ThreeD)', 'ans = TypeName(x.ThreeD.Visible)'),
    ]),
    ("CalloutFormat", "CalloutFormat", '    Dim sh As Shape\n    Set sh = ws.Shapes.AddCallout(msoCalloutTwo, 20, 20, 100, 50)\n    Set x = sh.Callout\n', [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("AutoAttach", 'ans = CStr(x.AutoAttach)', 'x.AutoAttach = msoTrue: ans = CStr(x.AutoAttach)'),
        ("AutoLength", 'ans = CStr(x.AutoLength)', 'ans = TypeName(x.AutoLength)'),
        ("AutomaticLength", 'x.AutomaticLength: ans = CStr(x.AutoLength)', 'x.CustomLength 40: x.AutomaticLength: ans = CStr(x.AutoLength)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("CustomDrop", 'x.CustomDrop 12: ans = CStr(x.Drop)', 'x.CustomDrop 20: ans = CStr(x.DropType)'),
        ("Drop", 'ans = TypeName(x.Drop)', 'x.CustomDrop 15: ans = CStr(x.Drop)'),
        ("DropType", 'ans = CStr(x.DropType)', 'x.PresetDrop msoCalloutDropTop: ans = CStr(x.DropType)'),
        ("Gap", 'ans = TypeName(x.Gap)', 'x.Gap = 12: ans = CStr(x.Gap)'),
        ("Length", 'x.CustomLength 30: ans = CStr(x.Length)', 'x.CustomLength 50: ans = CStr(x.Length)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is sh)'),
        ("PresetDrop", 'x.PresetDrop msoCalloutDropBottom: ans = CStr(x.DropType)', 'x.PresetDrop msoCalloutDropCenter: ans = CStr(x.DropType)'),
    ]),
    ("PivotTable", "PivotTable", PIVOT_BASE + "    Set x = pt\n", [
        ("ActiveFilters", 'ans = TypeName(x.ActiveFilters) & "|" & x.ActiveFilters.Count', 'ans = CStr(x.ActiveFilters.Count)'),
        ("ApplyLayout", 'x.RowAxisLayout xlTabularRow: ans = "OK"', 'x.RowAxisLayout xlOutlineRow: ans = "OK"'),
        ("HiddenFields", 'ans = TypeName(x.HiddenFields) & "|" & x.HiddenFields.Count', 'ans = CStr(x.HiddenFields.Count)'),
        ("PivotCache", 'ans = TypeName(x.PivotCache)', 'ans = CStr(x.PivotCache.RecordCount)'),
        ("PivotFormulas", 'ans = TypeName(x.PivotFormulas) & "|" & x.PivotFormulas.Count', 'ans = CStr(x.PivotFormulas.Count)'),
        ("Slicers", 'ans = TypeName(x.Slicers) & "|" & x.Slicers.Count', 'ans = CStr(x.Slicers.Count)'),
        ("VisibleFields", 'ans = TypeName(x.VisibleFields) & "|" & x.VisibleFields.Count', 'ans = CStr(x.VisibleFields.Count > 0)'),
    ]),
    ("PivotField", "PivotField", PIVOT_BASE + '    Set x = pt.PivotFields("Region")\n', [
        ("AllItemsVisible", 'ans = CStr(x.AllItemsVisible)', 'ans = TypeName(x.AllItemsVisible)'),
        ("CalculatedItems", 'ans = TypeName(x.CalculatedItems) & "|" & x.CalculatedItems.Count', 'ans = CStr(x.CalculatedItems.Count)'),
        ("DataType", 'ans = CStr(x.DataType)', 'ans = TypeName(x.DataType)'),
        ("GroupLevel", 'ans = CStr(x.GroupLevel)', 'ans = TypeName(x.GroupLevel)'),
        ("HiddenItems", 'ans = TypeName(x.HiddenItems) & "|" & x.HiddenItems.Count', 'ans = CStr(x.HiddenItems.Count)'),
        ("IsCalculated", 'ans = CStr(x.IsCalculated)', 'ans = TypeName(x.IsCalculated)'),
        ("LayoutPageBreak", 'ans = CStr(x.LayoutPageBreak)', 'x.LayoutPageBreak = True: ans = CStr(x.LayoutPageBreak)'),
        ("PivotItems", 'ans = TypeName(x.PivotItems) & "|" & x.PivotItems.Count', 'ans = x.PivotItems(1).Name'),
        ("ShowingInAxis", 'ans = CStr(x.ShowingInAxis)', 'ans = TypeName(x.ShowingInAxis)'),
        ("SourceCaption", 'ans = x.SourceCaption', 'ans = TypeName(x.SourceCaption)'),
        ("SourceName", 'ans = x.SourceName', 'ans = TypeName(x.SourceName)'),
        ("TotalLevels", 'ans = CStr(x.TotalLevels)', 'ans = TypeName(x.TotalLevels)'),
        ("VisibleItems", 'ans = TypeName(x.VisibleItems) & "|" & x.VisibleItems.Count', 'ans = CStr(x.VisibleItems.Count)'),
    ]),
    ("PivotCache", "PivotCache", PIVOT_BASE + "    Set x = pc\n", [
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("OLAP", 'ans = CStr(x.OLAP)', 'ans = TypeName(x.OLAP)'),
        ("RecordCount", 'ans = CStr(x.RecordCount)', 'ans = TypeName(x.RecordCount)'),
        ("SourceType", 'ans = CStr(x.SourceType)', 'ans = CStr(x.SourceType = xlDatabase)'),
        ("Version", 'ans = TypeName(x.Version)', 'ans = CStr(x.Version >= 0)'),
    ]),
    ("PivotCell", "PivotCell", PIVOT_BASE + "    Set x = pt.DataBodyRange.Cells(1, 1).PivotCell\n", [
        ("ColumnItems", 'ans = TypeName(x.ColumnItems) & "|" & x.ColumnItems.Count', 'ans = x.ColumnItems(1).Name'),
        ("DataField", 'ans = TypeName(x.DataField)', 'ans = x.DataField.Name'),
        ("PivotCellType", 'ans = CStr(x.PivotCellType)', 'ans = CStr(x.PivotCellType = xlPivotCellValue)'),
        ("PivotField", 'ans = TypeName(x.PivotField)', 'ans = x.PivotField.Name'),
        ("PivotTable", 'ans = TypeName(x.PivotTable)', 'ans = x.PivotTable.Name'),
        ("Range", 'ans = TypeName(x.Range)', 'ans = CStr(x.Range.Count)'),
        ("RowItems", 'ans = TypeName(x.RowItems) & "|" & x.RowItems.Count', 'ans = x.RowItems(1).Name'),
    ]),
    ("PivotFilter", "PivotFilter", PIVOT_BASE + '    Set x = pt.PivotFields("Region").PivotFilters.Add2(Type:=xlCaptionEquals, Value1:="East")\n', [
        ("Active", 'ans = CStr(x.Active)', 'ans = TypeName(x.Active)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Description", 'ans = TypeName(x.Description)', 'ans = CStr(Len(x.Description) >= 0)'),
        ("FilterType", 'ans = CStr(x.FilterType)', 'ans = CStr(x.FilterType = xlCaptionEquals)'),
        ("IsMemberPropertyFilter", 'ans = CStr(x.IsMemberPropertyFilter)', 'ans = TypeName(x.IsMemberPropertyFilter)'),
        ("Name", 'ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'ans = CStr(Len(x.Name) > 0)'),
        ("Order", 'ans = CStr(x.Order)', 'ans = TypeName(x.Order)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is pt.PivotFields("Region"))'),
        ("PivotField", 'ans = TypeName(x.PivotField)', 'ans = x.PivotField.Name'),
        ("Value1", 'ans = CStr(x.Value1)', 'ans = TypeName(x.Value1)'),
    ]),
    ("ListObject", "ListObject", TABLE_BASE + "    Set x = lo\n", [
        ("_Default", 'ans = CStr(x)', 'ans = TypeName(x.[_Default])'),
        ("Sort", 'ans = TypeName(x.Sort)', 'ans = CStr(x.Sort.SortFields.Count)'),
        ("Unlink", 'x.Unlink: ans = "OK"', 'x.Unlink: ans = x.Name'),
    ]),
    ("ListColumn", "ListColumn", TABLE_BASE + "    Set x = lo.ListColumns(2)\n", [
        ("_Default", 'ans = CStr(x)', 'ans = TypeName(x.[_Default])'),
        ("Name", 'ans = x.Name', 'x.Name = "Points": ans = x.Name'),
        ("Total", 'lo.ShowTotals = True: ans = TypeName(x.Total)', 'lo.ShowTotals = False: ans = CStr(x.Total Is Nothing)'),
        ("TotalsCalculation", 'ans = CStr(x.TotalsCalculation)', 'lo.ShowTotals = True: x.TotalsCalculation = xlTotalsCalculationAverage: ans = CStr(x.TotalsCalculation)'),
    ]),
    ("ListColumns", "ListColumns", TABLE_BASE + "    Set x = lo.ListColumns\n", [
        ("_Default", 'ans = x(1).Name', 'ans = x("Score").Name'),
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, t As String: For Each c In x: t = TypeName(c): Next: ans = t'),
    ]),
    ("ListRows", "ListRows", TABLE_BASE + "    Set x = lo.ListRows\n", [
        ("_Default", 'ans = CStr(x(1).Index)', 'ans = CStr(x(2).Index)'),
        ("_NewEnum", 'Dim r As Variant, n As Long: For Each r In x: n = n + 1: Next: ans = CStr(n)', 'Dim r As Variant, t As String: For Each r In x: t = TypeName(r): Next: ans = t'),
    ]),
    ("AutoFilter", "AutoFilter", AUTOFILTER_BASE + "    Set x = ws.AutoFilter\n", [
        ("ApplyFilter", 'x.ApplyFilter: ans = CStr(x.FilterMode)', 'ws.Range("A2").Value = "B": x.ApplyFilter: ans = CStr(ws.Rows(2).Hidden)'),
        ("FilterMode", 'ans = CStr(x.FilterMode)', 'x.ShowAllData: ans = CStr(x.FilterMode)'),
        ("Filters", 'ans = TypeName(x.Filters) & "|" & x.Filters.Count', 'ans = CStr(x.Filters(1).On)'),
        ("Range", 'ans = x.Range.Address(False, False)', 'ans = TypeName(x.Range)'),
        ("ShowAllData", 'x.ShowAllData: ans = CStr(x.FilterMode)', 'x.ShowAllData: ans = CStr(x.Filters(1).On)'),
    ]),
    ("Filter", "Filter", AUTOFILTER_BASE + "    Set x = ws.AutoFilter.Filters(1)\n", [
        ("On", 'ans = CStr(x.On)', 'ans = CStr(ws.AutoFilter.Filters(2).On)'),
    ]),
    ("Filters", "Filters", AUTOFILTER_BASE + "    Set x = ws.AutoFilter.Filters\n", [
        ("_Default", 'ans = CStr(x(1).On)', 'ans = CStr(x(2).On)'),
        ("_NewEnum", 'Dim f As Variant, n As Long: For Each f In x: n = n + 1: Next: ans = CStr(n)', 'Dim f As Variant, t As String: For Each f In x: t = TypeName(f): Next: ans = t'),
        ("Item", 'ans = CStr(x.Item(1).On)', 'ans = CStr(x.Item(2).On)'),
    ]),
    ("Sort", "Sort", '    Set x = ws.Sort\n', [
        ("Header", 'ans = CStr(x.Header)', 'x.Header = xlYes: ans = CStr(x.Header)'),
        ("Rng", 'x.SetRange ws.Range("A1:B5"): ans = x.Rng.Address(False, False)', 'x.SetRange ws.Range("C2:D4"): ans = x.Rng.Address(False, False)'),
        ("SortMethod", 'ans = CStr(x.SortMethod)', 'x.SortMethod = xlStroke: ans = CStr(x.SortMethod)'),
    ]),
    ("SortField", "SortField", '    Set x = ws.Sort.SortFields.Add2(Key:=ws.Range("A1:A5"), SortOn:=xlSortOnValues, Order:=xlAscending)\n', [
        ("DataOption", 'ans = CStr(x.DataOption)', 'ans = TypeName(x.DataOption)'),
        ("ModifyKey", 'x.ModifyKey ws.Range("B1:B5"): ans = x.Key.Address(False, False)', 'x.ModifyKey ws.Range("C1:C5"): ans = x.Key.Address(False, False)'),
        ("SortOnValue", 'ans = TypeName(x.SortOnValue)', 'ans = CStr(x.SortOnValue Is Nothing)'),
    ]),
    ("Names", "Names", '    wb.Names.Add "MyName1", "=1": wb.Names.Add "MyName2", "=2"\n    Set x = wb.Names\n', [
        ("_NewEnum", 'Dim nm As Variant, n As Long: For Each nm In x: n = n + 1: Next: ans = CStr(n)', 'Dim nm As Variant, t As String: For Each nm In x: t = TypeName(nm): Next: ans = t'),
    ]),
    ("Hyperlink", "Hyperlink", '    Set x = ws.Hyperlinks.Add(Anchor:=ws.Range("A1"), Address:="https://example.com", SubAddress:="Sheet1!B2", ScreenTip:="Tip1", TextToDisplay:="Click")\n', [
        ("Address", 'ans = x.Address', 'x.Address = "https://example.org/": ans = x.Address'),
        ("ScreenTip", 'ans = x.ScreenTip', 'x.ScreenTip = "Tip2": ans = x.ScreenTip'),
        ("SubAddress", 'ans = x.SubAddress', 'x.SubAddress = "Sheet1!C3": ans = x.SubAddress'),
        ("TextToDisplay", 'ans = x.TextToDisplay', 'x.TextToDisplay = "Go": ans = x.TextToDisplay'),
        ("Type", 'ans = CStr(x.Type)', 'ans = TypeName(x.Type)'),
    ]),
    ("Hyperlinks", "Hyperlinks", '    ws.Hyperlinks.Add Anchor:=ws.Range("A1"), Address:="https://example.com"\n    Set x = ws.Hyperlinks\n', [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Address'),
        ("_NewEnum", 'Dim h As Variant, n As Long: For Each h In x: n = n + 1: Next: ans = CStr(n)', 'Dim h As Variant, t As String: For Each h In x: t = TypeName(h): Next: ans = t'),
    ]),
    ("Comment", "Comment", '    Set x = ws.Range("A1").AddComment("Hello")\n', [
        ("Shape", 'ans = TypeName(x.Shape)', 'ans = CStr(x.Shape.Width > 0)'),
        ("Visible", 'ans = CStr(x.Visible)', 'x.Visible = True: ans = CStr(x.Visible)'),
    ]),
    ("Comments", "Comments", '    ws.Range("A1").AddComment "Note1"\n    Set x = ws.Comments\n', [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Text'),
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, t As String: For Each c In x: t = TypeName(c): Next: ans = t'),
    ]),
    ("Validation", "Validation", '    ws.Range("A1").Value = 5\n    ws.Range("A1").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlBetween, Formula1:="1", Formula2:="10"\n    Set x = ws.Range("A1").Validation\n', [
        ("IMEMode", 'ans = CStr(x.IMEMode)', 'x.IMEMode = xlIMEModeNoControl: ans = CStr(x.IMEMode)'),
        ("Value", 'ans = CStr(x.Value)', 'ws.Range("A1").Value = 99: ans = CStr(x.Value)'),
    ]),
    ("Borders", "Borders", '    Set x = ws.Range("A1").Borders\n', [
        ("_Default", 'ans = TypeName(x(xlEdgeBottom))', 'ans = CStr(x(xlEdgeTop).LineStyle)'),
        ("_NewEnum", 'Dim b As Variant, n As Long: For Each b In x: n = n + 1: Next: ans = CStr(n)', 'Dim b As Variant, t As String: For Each b In x: t = TypeName(b): Next: ans = t'),
    ]),
    ("Interior", "Interior", '    Set x = ws.Range("A1").Interior\n', [
        ("Gradient", 'x.Pattern = xlPatternLinearGradient: ans = TypeName(x.Gradient)', 'x.Pattern = xlPatternLinearGradient: ans = CStr(x.Gradient.Degree)'),
    ]),
    ("HPageBreaks", "HPageBreaks", '    ws.HPageBreaks.Add Before:=ws.Range("A5")\n    Set x = ws.HPageBreaks\n', [
        ("_NewEnum", 'Dim pb As Variant, n As Long: For Each pb In x: n = n + 1: Next: ans = CStr(n)', 'Dim pb As Variant, t As String: For Each pb In x: t = TypeName(pb): Next: ans = t'),
    ]),
    ("VPageBreaks", "VPageBreaks", '    ws.VPageBreaks.Add Before:=ws.Range("D1")\n    Set x = ws.VPageBreaks\n', [
        ("_NewEnum", 'Dim pb As Variant, n As Long: For Each pb In x: n = n + 1: Next: ans = CStr(n)', 'Dim pb As Variant, t As String: For Each pb In x: t = TypeName(pb): Next: ans = t'),
    ]),
    ("HPageBreak", "HPageBreak", '    Set x = ws.HPageBreaks.Add(Before:=ws.Range("A5"))\n', [
        ("Extent", 'ans = CStr(x.Extent)', 'ans = CStr(x.Extent = xlPageBreakFull)'),
        ("Location", 'ans = x.Location.Address(False, False)', 'Set x.Location = ws.Range("A8"): ans = x.Location.Address(False, False)'),
    ]),
    ("VPageBreak", "VPageBreak", '    Set x = ws.VPageBreaks.Add(Before:=ws.Range("D1"))\n', [
        ("Extent", 'ans = CStr(x.Extent)', 'ans = CStr(x.Extent = xlPageBreakFull)'),
        ("Location", 'ans = x.Location.Address(False, False)', 'Set x.Location = ws.Range("F1"): ans = x.Location.Address(False, False)'),
    ]),
    ("Tab", "Tab", '    Set x = ws.Tab\n', [
        ("Color", 'x.Color = RGB(255, 128, 0): ans = CStr(x.Color)', 'x.Color = RGB(0, 64, 128): ans = CStr(x.Color)'),
        ("ColorIndex", 'ans = CStr(x.ColorIndex)', 'x.ColorIndex = 3: ans = CStr(x.ColorIndex)'),
        ("ThemeColor", 'x.ThemeColor = xlThemeColorAccent1: ans = CStr(x.ThemeColor)', 'x.ThemeColor = xlThemeColorAccent3: ans = CStr(x.ThemeColor)'),
        ("TintAndShade", 'x.ThemeColor = xlThemeColorAccent1: x.TintAndShade = 0.5: ans = CStr(x.TintAndShade)', 'x.ThemeColor = xlThemeColorAccent1: x.TintAndShade = -0.25: ans = CStr(x.TintAndShade)'),
    ]),
    ("Scenarios", "Scenarios", '    ws.Range("A1").Value = 1\n    ws.Scenarios.Add "S1", ws.Range("A1"), Array(10)\n    Set x = ws.Scenarios\n', [
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Next: ans = t'),
        ("Item", 'ans = x.Item(1).Name', 'ans = x.Item("S1").Name'),
    ]),
    ("AllowEditRange", "AllowEditRange", '    Set x = ws.Protection.AllowEditRanges.Add("R1", ws.Range("A1:B2"))\n', [
        ("Delete", 'x.Delete: ans = CStr(ws.Protection.AllowEditRanges.Count)', 'x.Delete: ans = "OK"'),
        ("Range", 'ans = x.Range.Address(False, False)', 'Set x.Range = ws.Range("C1:D2"): ans = x.Range.Address(False, False)'),
        ("Title", 'ans = x.Title', 'x.Title = "R2": ans = x.Title'),
        ("Users", 'ans = TypeName(x.Users) & "|" & x.Users.Count', 'ans = CStr(x.Users.Count)'),
    ]),
    ("AllowEditRanges", "AllowEditRanges", '    ws.Protection.AllowEditRanges.Add "R1", ws.Range("A1:B2")\n    Set x = ws.Protection.AllowEditRanges\n', [
        ("_Default", 'ans = x(1).Title', 'ans = x("R1").Title'),
        ("_NewEnum", 'Dim a As Variant, n As Long: For Each a In x: n = n + 1: Next: ans = CStr(n)', 'Dim a As Variant, t As String: For Each a In x: t = TypeName(a): Next: ans = t'),
        ("Count", 'ans = CStr(x.Count)', 'x.Add "R2", ws.Range("C1"): ans = CStr(x.Count)'),
        ("Item", 'ans = x.Item(1).Title', 'ans = x.Item("R1").Title'),
    ]),
    ("DocumentProperties", "Object", '    Set x = wb.BuiltinDocumentProperties\n', [
        ("_NewEnum", 'Dim p As Variant, n As Long: For Each p In x: n = n + 1: Next: ans = CStr(n > 0)', 'Dim p As Variant, t As String: For Each p In x: t = TypeName(p): Exit For: Next: ans = t'),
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
    if "Dim pc As PivotCache, pt As PivotTable" in setup_code:
        extras.append(("pc", "PivotCache"))
        extras.append(("pt", "PivotTable"))
    if "Dim lo As ListObject" in setup_code:
        extras.append(("lo", "ListObject"))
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
        mod = f"PCTVerify_{cls_name}"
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
