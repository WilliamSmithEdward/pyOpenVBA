"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL formatting, conditional formatting, window/pane,
protection, page setup, scenario, sheets, and legacy drawing collection members
across 25 classes.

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

OUT = ROOT / "tests/fixtures/formatting_collections_verify_batch6.json"


def _legacy_coll_cases(has_creator: bool) -> list[tuple[str, str, str]]:
    cases = [
        ("_NewEnum", 'Dim it As Variant, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)', 'Dim it As Variant, t As String: For Each it In x: t = TypeName(it): Next: ans = t'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("BringToFront", 'x.BringToFront: ans = "OK"', 'x.BringToFront: ans = CStr(x.Count)'),
        ("Delete", 'x.Delete: ans = CStr(x.Count)', 'x.Delete: ans = "OK"'),
        ("Duplicate", 'x.Duplicate: ans = CStr(x.Count)', 'Dim d As Object: Set d = x.Duplicate: ans = CStr(x.Count)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is ws)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = CStr(x.Count)'),
        ("SendToBack", 'x.SendToBack: ans = "OK"', 'x.SendToBack: ans = CStr(x.Count)'),
    ]
    if has_creator:
        cases.append(("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'))
    return cases


def _eco_case(prop: str) -> tuple[str, str, str]:
    r1 = f"Dim old As Boolean: old = x.{prop}: x.{prop} = False: ans = CStr(x.{prop}): x.{prop} = old"
    r2 = f"Dim old As Boolean: old = x.{prop}: x.{prop} = True: ans = CStr(x.{prop}): x.{prop} = old"
    return (prop, r1, r2)


# (cls_name, vba_type, setup_code, [(member, r1, r2), ...])
SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("Font", "Font", '    Set x = ws.Range("A1").Font\n', [
        ("Background", 'ans = CStr(x.Background)', 'x.Background = xlBackgroundOpaque: ans = CStr(x.Background)'),
        ("Bold", 'ans = CStr(x.Bold)', 'x.Bold = True: ans = CStr(x.Bold)'),
        ("Color", 'x.Color = RGB(10, 20, 30): ans = CStr(x.Color)', 'x.Color = RGB(255, 0, 128): ans = CStr(x.Color)'),
        ("FontStyle", 'ans = TypeName(x.FontStyle)', 'x.FontStyle = "Bold": ans = CStr(x.Bold)'),
        ("Italic", 'ans = CStr(x.Italic)', 'x.Italic = True: ans = CStr(x.Italic)'),
        ("Name", 'ans = TypeName(x.Name)', 'x.Name = "Arial": ans = x.Name'),
        ("OutlineFont", 'ans = CStr(x.OutlineFont)', 'x.OutlineFont = True: ans = CStr(x.OutlineFont)'),
        ("Shadow", 'ans = CStr(x.Shadow)', 'x.Shadow = True: ans = CStr(x.Shadow)'),
        ("Size", 'x.Size = 14: ans = CStr(x.Size)', 'x.Size = 18: ans = CStr(x.Size)'),
        ("Strikethrough", 'ans = CStr(x.Strikethrough)', 'x.Strikethrough = True: ans = CStr(x.Strikethrough)'),
        ("Subscript", 'ans = CStr(x.Subscript)', 'x.Subscript = True: ans = CStr(x.Subscript)'),
        ("Superscript", 'ans = CStr(x.Superscript)', 'x.Superscript = True: ans = CStr(x.Superscript)'),
        ("ThemeColor", 'x.ThemeColor = xlThemeColorAccent1: ans = CStr(x.ThemeColor)', 'x.ThemeColor = xlThemeColorAccent2: ans = CStr(x.ThemeColor)'),
        ("ThemeFont", 'x.ThemeFont = xlThemeFontMajor: ans = CStr(x.ThemeFont)', 'x.ThemeFont = xlThemeFontMinor: ans = CStr(x.ThemeFont)'),
        ("TintAndShade", 'x.TintAndShade = 0.5: ans = CStr(x.TintAndShade)', 'x.TintAndShade = -0.25: ans = CStr(x.TintAndShade)'),
        ("Underline", 'ans = CStr(x.Underline)', 'x.Underline = xlUnderlineStyleSingle: ans = CStr(x.Underline)'),
    ]),
    ("Style", "Style", '    Set x = wb.Styles("Normal")\n', [
        ("_Default", 'ans = CStr(x)', 'ans = TypeName(x.[_Default])'),
        ("Borders", 'ans = TypeName(x.Borders)', 'ans = CStr(x.Borders.Count)'),
        ("BuiltIn", 'ans = CStr(x.BuiltIn)', 'ans = TypeName(x.BuiltIn)'),
        ("Font", 'ans = TypeName(x.Font)', 'ans = TypeName(x.Font.Name)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("MergeCells", 'ans = CStr(x.MergeCells)', 'ans = TypeName(x.MergeCells)'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("NameLocal", 'ans = x.NameLocal', 'ans = TypeName(x.NameLocal)'),
        ("Value", 'ans = x.Value', 'ans = TypeName(x.Value)'),
    ]),
    ("CellFormat", "CellFormat", '    Application.FindFormat.Clear\n    Set x = Application.FindFormat\n', [
        ("Clear", 'x.Locked = True: x.Clear: ans = CStr(IsNull(x.Locked))', 'x.WrapText = True: x.Clear: ans = CStr(IsNull(x.WrapText))'),
        ("FormulaHidden", 'ans = CStr(IsNull(x.FormulaHidden))', 'x.FormulaHidden = True: ans = CStr(x.FormulaHidden): x.Clear'),
        ("HorizontalAlignment", 'ans = CStr(IsNull(x.HorizontalAlignment))', 'x.HorizontalAlignment = xlCenter: ans = CStr(x.HorizontalAlignment): x.Clear'),
        ("IndentLevel", 'ans = CStr(IsNull(x.IndentLevel))', 'x.IndentLevel = 2: ans = CStr(x.IndentLevel): x.Clear'),
        ("Locked", 'ans = CStr(IsNull(x.Locked))', 'x.Locked = False: ans = CStr(x.Locked): x.Clear'),
        ("NumberFormat", 'x.NumberFormat = "0.00": ans = x.NumberFormat: x.Clear', 'x.NumberFormat = "@": ans = x.NumberFormat: x.Clear'),
        ("NumberFormatLocal", 'x.NumberFormatLocal = "0.0": ans = x.NumberFormatLocal: x.Clear', 'x.NumberFormatLocal = "General": ans = x.NumberFormatLocal: x.Clear'),
        ("WrapText", 'ans = CStr(IsNull(x.WrapText))', 'x.WrapText = True: ans = CStr(x.WrapText): x.Clear'),
    ]),
    ("Protection", "Protection", '    Set x = ws.Protection\n', [
        ("AllowDeletingColumns", 'ans = CStr(x.AllowDeletingColumns)', 'ws.Protect AllowDeletingColumns:=True: ans = CStr(x.AllowDeletingColumns)'),
        ("AllowDeletingRows", 'ans = CStr(x.AllowDeletingRows)', 'ws.Protect AllowDeletingRows:=True: ans = CStr(x.AllowDeletingRows)'),
        ("AllowEditRanges", 'ans = TypeName(x.AllowEditRanges) & "|" & x.AllowEditRanges.Count', 'x.AllowEditRanges.Add "E1", ws.Range("A1"): ans = CStr(x.AllowEditRanges.Count)'),
        ("AllowFiltering", 'ans = CStr(x.AllowFiltering)', 'ws.Protect AllowFiltering:=True: ans = CStr(x.AllowFiltering)'),
        ("AllowFormattingCells", 'ans = CStr(x.AllowFormattingCells)', 'ws.Protect AllowFormattingCells:=True: ans = CStr(x.AllowFormattingCells)'),
        ("AllowFormattingColumns", 'ans = CStr(x.AllowFormattingColumns)', 'ws.Protect AllowFormattingColumns:=True: ans = CStr(x.AllowFormattingColumns)'),
        ("AllowFormattingRows", 'ans = CStr(x.AllowFormattingRows)', 'ws.Protect AllowFormattingRows:=True: ans = CStr(x.AllowFormattingRows)'),
        ("AllowInsertingColumns", 'ans = CStr(x.AllowInsertingColumns)', 'ws.Protect AllowInsertingColumns:=True: ans = CStr(x.AllowInsertingColumns)'),
        ("AllowInsertingHyperlinks", 'ans = CStr(x.AllowInsertingHyperlinks)', 'ws.Protect AllowInsertingHyperlinks:=True: ans = CStr(x.AllowInsertingHyperlinks)'),
        ("AllowInsertingRows", 'ans = CStr(x.AllowInsertingRows)', 'ws.Protect AllowInsertingRows:=True: ans = CStr(x.AllowInsertingRows)'),
        ("AllowSorting", 'ans = CStr(x.AllowSorting)', 'ws.Protect AllowSorting:=True: ans = CStr(x.AllowSorting)'),
        ("AllowUsingPivotTables", 'ans = CStr(x.AllowUsingPivotTables)', 'ws.Protect AllowUsingPivotTables:=True: ans = CStr(x.AllowUsingPivotTables)'),
    ]),
    ("ErrorCheckingOptions", "ErrorCheckingOptions", '    Set x = Application.ErrorCheckingOptions\n', [
        _eco_case("BackgroundChecking"),
        _eco_case("EmptyCellReferences"),
        _eco_case("EvaluateToError"),
        _eco_case("InconsistentFormula"),
        _eco_case("InconsistentTableFormula"),
        _eco_case("ListDataValidation"),
        _eco_case("MisleadingNumberFormats"),
        _eco_case("NumberAsText"),
        _eco_case("OmittedCells"),
        _eco_case("TextDate"),
        _eco_case("UnlockedFormulaCells"),
    ]),
    ("PageSetup", "PageSetup", '    Set x = ws.PageSetup\n', [
        ("CenterFooterPicture", 'ans = TypeName(x.CenterFooterPicture)', 'ans = CStr(x.CenterFooterPicture.Filename)'),
        ("CenterHeaderPicture", 'ans = TypeName(x.CenterHeaderPicture)', 'ans = CStr(x.CenterHeaderPicture.Filename)'),
        ("EvenPage", 'ans = TypeName(x.EvenPage)', 'ans = TypeName(x.EvenPage.CenterHeader)'),
        ("FirstPage", 'ans = TypeName(x.FirstPage)', 'ans = TypeName(x.FirstPage.CenterHeader)'),
        ("LeftFooterPicture", 'ans = TypeName(x.LeftFooterPicture)', 'ans = CStr(x.LeftFooterPicture.Filename)'),
        ("LeftHeaderPicture", 'ans = TypeName(x.LeftHeaderPicture)', 'ans = CStr(x.LeftHeaderPicture.Filename)'),
        ("Pages", 'ans = TypeName(x.Pages)', 'ans = TypeName(x.Pages.Count)'),
        ("RightFooterPicture", 'ans = TypeName(x.RightFooterPicture)', 'ans = CStr(x.RightFooterPicture.Filename)'),
        ("RightHeaderPicture", 'ans = TypeName(x.RightHeaderPicture)', 'ans = CStr(x.RightHeaderPicture.Filename)'),
    ]),
    ("Window", "Window", '    Set x = wb.Windows(1)\n', [
        ("ActiveChart", 'ans = CStr(x.ActiveChart Is Nothing)', 'ans = TypeName(x.ActiveChart)'),
        ("ActiveSheetView", 'ans = TypeName(x.ActiveSheetView)', 'ans = CStr(x.ActiveSheetView.Sheet Is ws)'),
        ("AutoFilterDateGrouping", 'ans = CStr(x.AutoFilterDateGrouping)', 'x.AutoFilterDateGrouping = False: ans = CStr(x.AutoFilterDateGrouping)'),
        ("DisplayHorizontalScrollBar", 'ans = CStr(x.DisplayHorizontalScrollBar)', 'x.DisplayHorizontalScrollBar = False: ans = CStr(x.DisplayHorizontalScrollBar)'),
        ("DisplayVerticalScrollBar", 'ans = CStr(x.DisplayVerticalScrollBar)', 'x.DisplayVerticalScrollBar = False: ans = CStr(x.DisplayVerticalScrollBar)'),
        ("DisplayWorkbookTabs", 'ans = CStr(x.DisplayWorkbookTabs)', 'x.DisplayWorkbookTabs = False: ans = CStr(x.DisplayWorkbookTabs)'),
        ("Height", 'ans = TypeName(x.Height) & "|" & (x.Height > 0)', 'ans = CStr(x.Height > 10)'),
        ("Left", 'ans = TypeName(x.Left)', 'ans = CStr(x.Left >= -10000)'),
        ("ScrollWorkbookTabs", 'x.ScrollWorkbookTabs Sheets:=1: ans = "OK"', 'x.ScrollWorkbookTabs Position:=xlFirst: ans = "OK"'),
        ("SelectedSheets", 'ans = TypeName(x.SelectedSheets) & "|" & x.SelectedSheets.Count', 'ans = x.SelectedSheets(1).Name'),
        ("SheetViews", 'ans = TypeName(x.SheetViews) & "|" & x.SheetViews.Count', 'ans = TypeName(x.SheetViews(1))'),
        ("TabRatio", 'ans = TypeName(x.TabRatio)', 'x.TabRatio = 0.5: ans = CStr(x.TabRatio)'),
        ("Top", 'ans = TypeName(x.Top)', 'ans = CStr(x.Top >= -10000)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = xlWorkbook)'),
        ("Width", 'ans = TypeName(x.Width) & "|" & (x.Width > 0)', 'ans = CStr(x.Width > 10)'),
        ("WindowNumber", 'ans = CStr(x.WindowNumber)', 'ans = TypeName(x.WindowNumber)'),
    ]),
    ("Pane", "Pane", '    Set x = wb.Windows(1).Panes(1)\n', [
        ("Activate", 'x.Activate: ans = CStr(wb.Windows(1).ActivePane.Index)', 'x.Activate: ans = "OK"'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("LargeScroll", 'x.LargeScroll Down:=1: ans = CStr(x.ScrollRow > 1)', 'x.LargeScroll ToRight:=1: ans = CStr(x.ScrollColumn > 1)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb.Windows(1))'),
        ("ScrollColumn", 'ans = CStr(x.ScrollColumn)', 'x.ScrollColumn = 5: ans = CStr(x.ScrollColumn)'),
        ("ScrollIntoView", 'x.ScrollIntoView 0, 0, 50, 50: ans = "OK"', 'x.ScrollIntoView 10, 10, 40, 40, True: ans = "OK"'),
        ("ScrollRow", 'ans = CStr(x.ScrollRow)', 'x.ScrollRow = 10: ans = CStr(x.ScrollRow)'),
        ("SmallScroll", 'x.SmallScroll Down:=2: ans = CStr(x.ScrollRow)', 'x.SmallScroll ToRight:=3: ans = CStr(x.ScrollColumn)'),
        ("VisibleRange", 'ans = TypeName(x.VisibleRange)', 'ans = CStr(x.VisibleRange.Row >= 1)'),
    ]),
    ("Sheets", "Sheets", '    wb.Worksheets.Add After:=ws\n    Set x = wb.Sheets\n', [
        ("_Default", 'ans = x(1).Name', 'ans = x(2).Name'),
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Next: ans = t'),
        ("Add2", 'Dim s As Object: Set s = x.Add2: ans = TypeName(s) & "|" & x.Count', 'x.Add2 After:=x(x.Count): ans = CStr(x.Count)'),
        ("Copy", 'x(1).Copy After:=x(2): ans = CStr(x.Count)', 'x(2).Copy Before:=x(1): ans = CStr(x.Count)'),
        ("HPageBreaks", 'ans = TypeName(x.HPageBreaks)', 'ans = CStr(x.HPageBreaks.Count)'),
        ("Move", 'Dim n1 As String: n1 = x(1).Name: x(1).Move After:=x(2): ans = CStr(x(2).Name = n1)', 'Dim n2 As String: n2 = x(2).Name: x(2).Move Before:=x(1): ans = CStr(x(1).Name = n2)'),
        ("Select", 'x.Select: ans = CStr(wb.Windows(1).SelectedSheets.Count)', 'x(1).Select: ans = ActiveSheet.Name'),
        ("VPageBreaks", 'ans = TypeName(x.VPageBreaks)', 'ans = CStr(x.VPageBreaks.Count)'),
    ]),
    ("Scenario", "Scenario", '    ws.Range("A1").Value = 10\n    Set x = ws.Scenarios.Add("Sc1", ws.Range("A1"), Array(42))\n', [
        ("ChangeScenario", 'x.ChangeScenario ws.Range("A1"), Array(99): ans = CStr(x.Values(1))', 'x.ChangeScenario ws.Range("A1:A2"), Array(7, 8): ans = CStr(x.Values(2))'),
        ("ChangingCells", 'ans = x.ChangingCells.Address(False, False)', 'ans = TypeName(x.ChangingCells)'),
        ("Comment", 'ans = TypeName(x.Comment)', 'x.Comment = "Note1": ans = x.Comment'),
        ("Delete", 'x.Delete: ans = CStr(ws.Scenarios.Count)', 'x.Delete: ans = "OK"'),
        ("Hidden", 'ans = CStr(x.Hidden)', 'x.Hidden = True: ans = CStr(x.Hidden)'),
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("Locked", 'ans = CStr(x.Locked)', 'x.Locked = False: ans = CStr(x.Locked)'),
        ("Name", 'ans = x.Name', 'x.Name = "Sc2": ans = x.Name'),
        ("Show", 'x.Show: ans = CStr(ws.Range("A1").Value)', 'ws.Range("A1").Value = 1: x.Show: ans = CStr(ws.Range("A1").Value)'),
        ("Values", 'ans = CStr(x.Values(1))', 'ans = CStr(IsArray(x.Values))'),
    ]),
    ("Top10", "Top10", '    Set x = ws.Range("A1:A10").FormatConditions.AddTop10\n', [
        ("AppliesTo", 'ans = x.AppliesTo.Address(False, False)', 'ans = TypeName(x.AppliesTo)'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'x.Interior.Color = RGB(255, 255, 0): ans = CStr(x.Interior.Color)'),
        ("NumberFormat", 'ans = TypeName(x.NumberFormat)', 'x.NumberFormat = "0.0": ans = CStr(x.NumberFormat)'),
        ("Percent", 'ans = CStr(x.Percent)', 'x.Percent = True: ans = CStr(x.Percent)'),
        ("Priority", 'ans = CStr(x.Priority)', 'ans = TypeName(x.Priority)'),
        ("PTCondition", 'ans = CStr(x.PTCondition)', 'ans = TypeName(x.PTCondition)'),
        ("Rank", 'ans = CStr(x.Rank)', 'x.Rank = 5: ans = CStr(x.Rank)'),
        ("ScopeType", 'ans = CStr(x.ScopeType)', 'ans = TypeName(x.ScopeType)'),
        ("SetFirstPriority", 'x.SetFirstPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddTop10: x.SetFirstPriority: ans = CStr(x.Priority)'),
        ("SetLastPriority", 'x.SetLastPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddTop10: x.SetLastPriority: ans = CStr(x.Priority)'),
        ("StopIfTrue", 'ans = CStr(x.StopIfTrue)', 'x.StopIfTrue = True: ans = CStr(x.StopIfTrue)'),
        ("TopBottom", 'ans = CStr(x.TopBottom)', 'x.TopBottom = xlTop10Bottom: ans = CStr(x.TopBottom)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = xlTop10)'),
    ]),
    ("AboveAverage", "AboveAverage", '    Set x = ws.Range("A1:A10").FormatConditions.AddAboveAverage\n', [
        ("AboveBelow", 'ans = CStr(x.AboveBelow)', 'x.AboveBelow = xlBelowAverage: ans = CStr(x.AboveBelow)'),
        ("AppliesTo", 'ans = x.AppliesTo.Address(False, False)', 'ans = TypeName(x.AppliesTo)'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Italic = True: ans = CStr(x.Font.Italic)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'x.Interior.Color = RGB(0, 255, 0): ans = CStr(x.Interior.Color)'),
        ("NumberFormat", 'ans = TypeName(x.NumberFormat)', 'x.NumberFormat = "0.00": ans = CStr(x.NumberFormat)'),
        ("NumStdDev", 'ans = CStr(x.NumStdDev)', 'x.AboveBelow = xlAboveStdDev: x.NumStdDev = 2: ans = CStr(x.NumStdDev)'),
        ("Priority", 'ans = CStr(x.Priority)', 'ans = TypeName(x.Priority)'),
        ("PTCondition", 'ans = CStr(x.PTCondition)', 'ans = TypeName(x.PTCondition)'),
        ("ScopeType", 'ans = CStr(x.ScopeType)', 'ans = TypeName(x.ScopeType)'),
        ("SetFirstPriority", 'x.SetFirstPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddAboveAverage: x.SetFirstPriority: ans = CStr(x.Priority)'),
        ("SetLastPriority", 'x.SetLastPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddAboveAverage: x.SetLastPriority: ans = CStr(x.Priority)'),
        ("StopIfTrue", 'ans = CStr(x.StopIfTrue)', 'x.StopIfTrue = True: ans = CStr(x.StopIfTrue)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = xlAboveAverageCondition)'),
    ]),
    ("UniqueValues", "UniqueValues", '    Set x = ws.Range("A1:A10").FormatConditions.AddUniqueValues\n', [
        ("AppliesTo", 'ans = x.AppliesTo.Address(False, False)', 'ans = TypeName(x.AppliesTo)'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'x.Interior.Color = RGB(200, 100, 50): ans = CStr(x.Interior.Color)'),
        ("NumberFormat", 'ans = TypeName(x.NumberFormat)', 'x.NumberFormat = "0": ans = CStr(x.NumberFormat)'),
        ("Priority", 'ans = CStr(x.Priority)', 'ans = TypeName(x.Priority)'),
        ("PTCondition", 'ans = CStr(x.PTCondition)', 'ans = TypeName(x.PTCondition)'),
        ("ScopeType", 'ans = CStr(x.ScopeType)', 'ans = TypeName(x.ScopeType)'),
        ("SetFirstPriority", 'x.SetFirstPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddUniqueValues: x.SetFirstPriority: ans = CStr(x.Priority)'),
        ("SetLastPriority", 'x.SetLastPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddUniqueValues: x.SetLastPriority: ans = CStr(x.Priority)'),
        ("StopIfTrue", 'ans = CStr(x.StopIfTrue)', 'x.StopIfTrue = True: ans = CStr(x.StopIfTrue)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = xlUniqueValues)'),
    ]),
    ("Databar", "Databar", '    Set x = ws.Range("A1:A10").FormatConditions.AddDatabar\n', [
        ("AppliesTo", 'ans = x.AppliesTo.Address(False, False)', 'ans = TypeName(x.AppliesTo)'),
        ("BarBorder", 'ans = TypeName(x.BarBorder)', 'ans = CStr(x.BarBorder.Type)'),
        ("MaxPoint", 'ans = TypeName(x.MaxPoint)', 'ans = CStr(x.MaxPoint.Type)'),
        ("MinPoint", 'ans = TypeName(x.MinPoint)', 'ans = CStr(x.MinPoint.Type)'),
        ("NegativeBarFormat", 'ans = TypeName(x.NegativeBarFormat)', 'ans = CStr(x.NegativeBarFormat.ColorType)'),
        ("Priority", 'ans = CStr(x.Priority)', 'ans = TypeName(x.Priority)'),
        ("PTCondition", 'ans = CStr(x.PTCondition)', 'ans = TypeName(x.PTCondition)'),
        ("SetFirstPriority", 'x.SetFirstPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddDatabar: x.SetFirstPriority: ans = CStr(x.Priority)'),
        ("SetLastPriority", 'x.SetLastPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddDatabar: x.SetLastPriority: ans = CStr(x.Priority)'),
        ("StopIfTrue", 'ans = CStr(x.StopIfTrue)', 'ans = TypeName(x.StopIfTrue)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = xlDatabar)'),
    ]),
    ("ColorScale", "ColorScale", '    Set x = ws.Range("A1:A10").FormatConditions.AddColorScale(ColorScaleType:=3)\n', [
        ("AppliesTo", 'ans = x.AppliesTo.Address(False, False)', 'ans = TypeName(x.AppliesTo)'),
        ("ColorScaleCriteria", 'ans = TypeName(x.ColorScaleCriteria) & "|" & x.ColorScaleCriteria.Count', 'ans = CStr(x.ColorScaleCriteria(1).Type)'),
        ("Formula", 'ans = TypeName(x.Formula)', 'ans = CStr(Len(x.Formula) >= 0)'),
        ("Priority", 'ans = CStr(x.Priority)', 'ans = TypeName(x.Priority)'),
        ("PTCondition", 'ans = CStr(x.PTCondition)', 'ans = TypeName(x.PTCondition)'),
        ("SetFirstPriority", 'x.SetFirstPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddColorScale 2: x.SetFirstPriority: ans = CStr(x.Priority)'),
        ("SetLastPriority", 'x.SetLastPriority: ans = CStr(x.Priority)', 'ws.Range("A1:A10").FormatConditions.AddColorScale 2: x.SetLastPriority: ans = CStr(x.Priority)'),
        ("StopIfTrue", 'ans = CStr(x.StopIfTrue)', 'ans = TypeName(x.StopIfTrue)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = xlColorScale)'),
    ]),
    ("Buttons", "Buttons", '    ws.Buttons.Add 10, 10, 60, 20\n    Set x = ws.Buttons\n', _legacy_coll_cases(True)),
    ("CheckBoxes", "CheckBoxes", '    ws.CheckBoxes.Add 10, 10, 60, 20\n    Set x = ws.CheckBoxes\n', _legacy_coll_cases(True)),
    ("DropDowns", "DropDowns", '    ws.DropDowns.Add 10, 10, 60, 20\n    Set x = ws.DropDowns\n', _legacy_coll_cases(True)),
    ("ListBoxes", "ListBoxes", '    ws.ListBoxes.Add 10, 10, 60, 40\n    Set x = ws.ListBoxes\n', _legacy_coll_cases(True)),
    ("OptionButtons", "OptionButtons", '    ws.OptionButtons.Add 10, 10, 60, 20\n    Set x = ws.OptionButtons\n', _legacy_coll_cases(True)),
    ("Arcs", "Arcs", '    ws.Arcs.Add 10, 10, 60, 40\n    Set x = ws.Arcs\n', _legacy_coll_cases(False)),
    ("Ovals", "Ovals", '    ws.Ovals.Add 10, 10, 60, 40\n    Set x = ws.Ovals\n', _legacy_coll_cases(False)),
    ("Rectangles", "Rectangles", '    ws.Rectangles.Add 10, 10, 60, 40\n    Set x = ws.Rectangles\n', _legacy_coll_cases(False)),
    ("TextBoxes", "TextBoxes", '    ws.TextBoxes.Add 10, 10, 60, 40\n    Set x = ws.TextBoxes\n', _legacy_coll_cases(False)),
    ("Lines", "Lines", '    ws.Lines.Add 10, 10, 60, 40\n    Set x = ws.Lines\n', _legacy_coll_cases(False)),
]


def build_class_source(cls_name: str, vba_type: str, setup_code: str, cases: list[tuple[str, str, str]]) -> str:
    helpers: list[str] = []
    early_cases: list[str] = []
    late_cases: list[str] = []
    early_calls: list[str] = []
    late_calls: list[str] = []
    for idx, (member, r1, r2) in enumerate(cases):
        for suffix, sig in (
            ("E", f"ByVal wb As Workbook, ByVal ws As Worksheet, ByVal x As {vba_type}"),
            ("L", "ByVal wb As Workbook, ByVal ws As Worksheet, ByVal x As Object"),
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
            f"        If rnd = 1 Then ans = M_{idx}_1_E(wb, ws, x) Else ans = M_{idx}_2_E(wb, ws, x)"
        )
        late_cases.append(
            f"    Case {idx}\n"
            f"        If rnd = 1 Then ans = M_{idx}_1_L(wb, ws, x) Else ans = M_{idx}_2_L(wb, ws, x)"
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
        mod = f"FCVerify_{cls_name}"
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
