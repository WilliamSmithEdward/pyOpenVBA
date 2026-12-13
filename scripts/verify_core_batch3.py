"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for 125 zero-gap PARTIAL Worksheet, Workbook, and Application members.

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

OUT = ROOT / "tests/fixtures/core_verify_batch3.json"

# (object_name, member_name, round1_body, round2_body)
# Each helper receives (app, wb, ws, rnd) where:
#   Early: app As Application, wb As Workbook, ws As Worksheet
#   Late:  app As Object, wb As Object, ws As Object
# Every Application global setting mutated in a case is restored before returning.
SPECS: list[tuple[str, str, str, str]] = [
    # --- Worksheet (50) ---
    ("Worksheet", "_Evaluate", 'ans = CStr(ws.[=2+3])', 'ws.Range("A1").Value = 7: ans = CStr(ws.[=A1*6])'),
    ("Worksheet", "Arcs", 'ans = TypeName(ws.Arcs) & "|" & ws.Arcs.Count', 'ans = CStr(ws.Arcs.Count)'),
    ("Worksheet", "AutoFilter", 'ans = CStr(ws.AutoFilter Is Nothing)', 'ws.Range("A1").Value = "K": ws.Range("A2").Value = 1: ws.Range("A1:A2").AutoFilter: ans = TypeName(ws.AutoFilter)'),
    ("Worksheet", "Buttons", 'ans = TypeName(ws.Buttons) & "|" & ws.Buttons.Count', 'ws.Buttons.Add 10, 10, 60, 20: ans = CStr(ws.Buttons.Count)'),
    ("Worksheet", "Cells", 'ans = ws.Cells(1, 1).Address(False, False)', 'ans = ws.Cells(3, 4).Address(False, False)'),
    ("Worksheet", "CheckBoxes", 'ans = TypeName(ws.CheckBoxes) & "|" & ws.CheckBoxes.Count', 'ws.CheckBoxes.Add 10, 10, 60, 20: ans = CStr(ws.CheckBoxes.Count)'),
    ("Worksheet", "CircleInvalid", 'ws.CircleInvalid: ans = "OK"', 'ws.Range("A1").Value = 5: ws.CircleInvalid: ans = "OK"'),
    ("Worksheet", "CircularReference", 'ans = CStr(ws.CircularReference Is Nothing)', 'ws.Range("A1").Value = 1: ans = CStr(ws.CircularReference Is Nothing)'),
    ("Worksheet", "ClearArrows", 'ws.ClearArrows: ans = "OK"', 'ws.Range("A1").Value = 1: ws.ClearArrows: ans = "OK"'),
    ("Worksheet", "ClearCircles", 'ws.ClearCircles: ans = "OK"', 'ws.CircleInvalid: ws.ClearCircles: ans = "OK"'),
    ("Worksheet", "Columns", 'ans = ws.Columns(1).Address(False, False)', 'ans = ws.Columns("C:D").Address(False, False)'),
    ("Worksheet", "ConsolidationFunction", 'ans = CStr(ws.ConsolidationFunction)', 'ans = TypeName(ws.ConsolidationFunction)'),
    ("Worksheet", "ConsolidationOptions", 'ans = CStr(IsArray(ws.ConsolidationOptions)) & "|" & UBound(ws.ConsolidationOptions)', 'Dim co As Variant: co = ws.ConsolidationOptions: ans = CStr(co(1)) & "|" & CStr(co(2)) & "|" & CStr(co(3))'),
    ("Worksheet", "ConsolidationSources", 'ans = CStr(IsEmpty(ws.ConsolidationSources))', 'ans = TypeName(ws.ConsolidationSources)'),
    ("Worksheet", "DrawingObjects", 'ans = TypeName(ws.DrawingObjects) & "|" & ws.DrawingObjects.Count', 'ws.Buttons.Add 10, 10, 60, 20: ans = CStr(ws.DrawingObjects.Count)'),
    ("Worksheet", "DropDowns", 'ans = TypeName(ws.DropDowns) & "|" & ws.DropDowns.Count', 'ws.DropDowns.Add 10, 10, 60, 20: ans = CStr(ws.DropDowns.Count)'),
    ("Worksheet", "HPageBreaks", 'ans = TypeName(ws.HPageBreaks) & "|" & ws.HPageBreaks.Count', 'ws.HPageBreaks.Add ws.Range("A5"): ans = CStr(ws.HPageBreaks.Count)'),
    ("Worksheet", "Lines", 'ans = TypeName(ws.Lines) & "|" & ws.Lines.Count', 'ws.Lines.Add 10, 10, 60, 60: ans = CStr(ws.Lines.Count)'),
    ("Worksheet", "ListBoxes", 'ans = TypeName(ws.ListBoxes) & "|" & ws.ListBoxes.Count', 'ws.ListBoxes.Add 10, 10, 60, 40: ans = CStr(ws.ListBoxes.Count)'),
    ("Worksheet", "Names", 'ans = TypeName(ws.Names) & "|" & ws.Names.Count', 'ws.Names.Add "LocalX", "=123": ans = CStr(ws.Names.Count)'),
    ("Worksheet", "Next", 'ans = CStr(ws.Next Is Nothing)', 'Dim ws2 As Worksheet: Set ws2 = wb.Worksheets.Add(After:=ws): ans = ws.Next.Name'),
    ("Worksheet", "OLEObjects", 'ans = TypeName(ws.OLEObjects) & "|" & ws.OLEObjects.Count', 'ans = CStr(ws.OLEObjects.Count)'),
    ("Worksheet", "OptionButtons", 'ans = TypeName(ws.OptionButtons) & "|" & ws.OptionButtons.Count', 'ws.OptionButtons.Add 10, 10, 60, 20: ans = CStr(ws.OptionButtons.Count)'),
    ("Worksheet", "Outline", 'ans = TypeName(ws.Outline)', 'ans = CStr(ws.Outline.SummaryRow)'),
    ("Worksheet", "Ovals", 'ans = TypeName(ws.Ovals) & "|" & ws.Ovals.Count', 'ws.Ovals.Add 10, 10, 40, 40: ans = CStr(ws.Ovals.Count)'),
    ("Worksheet", "PageSetup", 'ans = TypeName(ws.PageSetup)', 'ws.PageSetup.Orientation = xlLandscape: ans = CStr(ws.PageSetup.Orientation)'),
    ("Worksheet", "Pictures", 'ans = TypeName(ws.Pictures) & "|" & ws.Pictures.Count', 'ans = CStr(ws.Pictures.Count)'),
    ("Worksheet", "Previous", 'ans = CStr(ws.Previous Is Nothing)', 'Dim ws2 As Worksheet: Set ws2 = wb.Worksheets.Add(Before:=ws): ans = ws.Previous.Name'),
    ("Worksheet", "PrintedCommentPages", 'ans = CStr(ws.PrintedCommentPages)', 'ans = TypeName(ws.PrintedCommentPages)'),
    ("Worksheet", "ProtectDrawingObjects", 'ans = CStr(ws.ProtectDrawingObjects)', 'ws.Protect DrawingObjects:=True: ans = CStr(ws.ProtectDrawingObjects)'),
    ("Worksheet", "Protection", 'ans = TypeName(ws.Protection)', 'ans = CStr(ws.Protection.AllowFormattingCells)'),
    ("Worksheet", "ProtectionMode", 'ans = CStr(ws.ProtectionMode)', 'ws.Protect UserInterfaceOnly:=True: ans = CStr(ws.ProtectionMode)'),
    ("Worksheet", "ProtectScenarios", 'ans = CStr(ws.ProtectScenarios)', 'ws.Protect Scenarios:=True: ans = CStr(ws.ProtectScenarios)'),
    ("Worksheet", "QueryTables", 'ans = TypeName(ws.QueryTables) & "|" & ws.QueryTables.Count', 'ans = CStr(ws.QueryTables.Count)'),
    ("Worksheet", "Range", 'ans = ws.Range("B2:C4").Address(False, False)', 'ans = ws.Range(ws.Cells(1, 1), ws.Cells(2, 3)).Address(False, False)'),
    ("Worksheet", "Rectangles", 'ans = TypeName(ws.Rectangles) & "|" & ws.Rectangles.Count', 'ws.Rectangles.Add 10, 10, 40, 40: ans = CStr(ws.Rectangles.Count)'),
    ("Worksheet", "Rows", 'ans = ws.Rows(2).Address(False, False)', 'ans = ws.Rows("3:5").Address(False, False)'),
    ("Worksheet", "Scenarios", 'ans = TypeName(ws.Scenarios) & "|" & ws.Scenarios.Count', 'ws.Scenarios.Add "S1", ws.Range("A1"), Array(10): ans = CStr(ws.Scenarios.Count)'),
    ("Worksheet", "ScrollArea", 'ans = ws.ScrollArea', 'ws.ScrollArea = "A1:C5": ans = ws.ScrollArea'),
    ("Worksheet", "Select", 'ws.Select: ans = ActiveSheet.Name', 'Dim ws2 As Worksheet: Set ws2 = wb.Worksheets.Add(After:=ws): ws.Select: ans = ActiveSheet.Name'),
    ("Worksheet", "Shapes", 'ans = TypeName(ws.Shapes) & "|" & ws.Shapes.Count', 'ws.Shapes.AddShape msoShapeRectangle, 10, 10, 50, 30: ans = CStr(ws.Shapes.Count)'),
    ("Worksheet", "ShowAllData", 'ws.Range("A1").Value = "K": ws.Range("A2").Value = 1: ws.Range("A3").Value = 2: ws.Range("A1:A3").AutoFilter 1, "1": ws.ShowAllData: ans = CStr(ws.FilterMode)', 'ws.ShowAllData: ans = "NOERR"'),
    ("Worksheet", "StandardHeight", 'ans = TypeName(ws.StandardHeight) & "|" & (ws.StandardHeight > 0)', 'ans = CStr(ws.StandardHeight > 5 And ws.StandardHeight < 50)'),
    ("Worksheet", "StandardWidth", 'ans = TypeName(ws.StandardWidth) & "|" & (ws.StandardWidth > 0)', 'ans = CStr(ws.StandardWidth > 1 And ws.StandardWidth < 50)'),
    ("Worksheet", "Tab", 'ans = TypeName(ws.Tab)', 'ws.Tab.Color = RGB(0, 128, 255): ans = CStr(ws.Tab.Color)'),
    ("Worksheet", "TextBoxes", 'ans = TypeName(ws.TextBoxes) & "|" & ws.TextBoxes.Count', 'ws.TextBoxes.Add 10, 10, 60, 20: ans = CStr(ws.TextBoxes.Count)'),
    ("Worksheet", "TransitionExpEval", 'ans = CStr(ws.TransitionExpEval)', 'ws.TransitionExpEval = True: ans = CStr(ws.TransitionExpEval)'),
    ("Worksheet", "TransitionFormEntry", 'ans = CStr(ws.TransitionFormEntry)', 'ws.TransitionFormEntry = True: ans = CStr(ws.TransitionFormEntry)'),
    ("Worksheet", "Type", 'ans = CStr(ws.Type)', 'ans = CStr(ws.Type = xlWorksheet)'),
    ("Worksheet", "UsedRange", 'ws.Range("B2").Value = 1: ans = ws.UsedRange.Address(False, False)', 'ws.Range("C4").Value = 2: ws.Range("E6").Value = 3: ans = ws.UsedRange.Address(False, False)'),
    ("Worksheet", "Visible", 'ans = CStr(ws.Visible)', 'Dim ws2 As Worksheet: Set ws2 = wb.Worksheets.Add(After:=ws): ws2.Visible = xlSheetHidden: ans = CStr(ws2.Visible)'),
    ("Worksheet", "VPageBreaks", 'ans = TypeName(ws.VPageBreaks) & "|" & ws.VPageBreaks.Count', 'ws.VPageBreaks.Add ws.Range("D1"): ans = CStr(ws.VPageBreaks.Count)'),

    # --- Workbook (36) ---
    ("Workbook", "_CodeName", 'ans = TypeName(wb.[_CodeName])', 'ans = CStr(Len(wb.[_CodeName]) >= 0)'),
    ("Workbook", "ActiveSlicer", 'ans = CStr(wb.ActiveSlicer Is Nothing)', 'ans = TypeName(wb.ActiveSlicer)'),
    ("Workbook", "BuiltinDocumentProperties", 'ans = TypeName(wb.BuiltinDocumentProperties)', 'ans = CStr(wb.BuiltinDocumentProperties.Count > 0)'),
    ("Workbook", "CustomDocumentProperties", 'ans = TypeName(wb.CustomDocumentProperties) & "|" & wb.CustomDocumentProperties.Count', 'wb.CustomDocumentProperties.Add "Tag", False, 4, "Val": ans = CStr(wb.CustomDocumentProperties.Count)'),
    ("Workbook", "FileFormat", 'ans = TypeName(wb.FileFormat)', 'ans = CStr(wb.FileFormat > 0)'),
    ("Workbook", "Final", 'ans = CStr(wb.Final)', 'ans = TypeName(wb.Final)'),
    ("Workbook", "FullName", 'ans = CStr(wb.FullName = wb.Name)', 'ans = CStr(Len(wb.FullName) > 0)'),
    ("Workbook", "HasVBProject", 'ans = CStr(wb.HasVBProject)', 'ans = TypeName(wb.HasVBProject)'),
    ("Workbook", "IconSets", 'ans = TypeName(wb.IconSets) & "|" & wb.IconSets.Count', 'ans = CStr(wb.IconSets.Count)'),
    ("Workbook", "Names", 'ans = TypeName(wb.Names) & "|" & wb.Names.Count', 'wb.Names.Add "BookX", "=42": ans = CStr(wb.Names.Count)'),
    ("Workbook", "NewWindow", 'Dim w As Window: Set w = wb.NewWindow: ans = TypeName(w) & "|" & wb.Windows.Count: w.Close', 'Dim w As Window: Set w = wb.NewWindow: ans = CStr(wb.Windows.Count = 2): w.Close'),
    ("Workbook", "PasswordEncryptionAlgorithm", 'ans = wb.PasswordEncryptionAlgorithm', 'ans = TypeName(wb.PasswordEncryptionAlgorithm)'),
    ("Workbook", "PasswordEncryptionFileProperties", 'ans = CStr(wb.PasswordEncryptionFileProperties)', 'ans = TypeName(wb.PasswordEncryptionFileProperties)'),
    ("Workbook", "PasswordEncryptionKeyLength", 'ans = CStr(wb.PasswordEncryptionKeyLength)', 'ans = TypeName(wb.PasswordEncryptionKeyLength)'),
    ("Workbook", "PasswordEncryptionProvider", 'ans = wb.PasswordEncryptionProvider', 'ans = TypeName(wb.PasswordEncryptionProvider)'),
    ("Workbook", "Path", 'ans = wb.Path', 'ans = CStr(Len(wb.Path))'),
    ("Workbook", "PivotCaches", 'ans = TypeName(wb.PivotCaches) & "|" & wb.PivotCaches.Count', 'ans = CStr(wb.PivotCaches.Count)'),
    ("Workbook", "PrecisionAsDisplayed", 'ans = CStr(wb.PrecisionAsDisplayed)', 'wb.PrecisionAsDisplayed = True: ans = CStr(wb.PrecisionAsDisplayed)'),
    ("Workbook", "ProtectStructure", 'ans = CStr(wb.ProtectStructure)', 'wb.Protect Structure:=True: ans = CStr(wb.ProtectStructure)'),
    ("Workbook", "ProtectWindows", 'ans = CStr(wb.ProtectWindows)', 'wb.Protect Windows:=True: ans = CStr(wb.ProtectWindows)'),
    ("Workbook", "ReadOnly", 'ans = CStr(wb.ReadOnly)', 'ans = TypeName(wb.ReadOnly)'),
    ("Workbook", "ReadOnlyRecommended", 'ans = CStr(wb.ReadOnlyRecommended)', 'ans = TypeName(wb.ReadOnlyRecommended)'),
    ("Workbook", "RemovePersonalInformation", 'ans = CStr(wb.RemovePersonalInformation)', 'wb.RemovePersonalInformation = True: ans = CStr(wb.RemovePersonalInformation)'),
    ("Workbook", "ResetColors", 'wb.Colors(1) = RGB(12, 34, 56): wb.ResetColors: ans = CStr(wb.Colors(1))', 'wb.ResetColors: ans = CStr(wb.Colors(2))'),
    ("Workbook", "Saved", 'ans = CStr(wb.Saved)', 'ws.Range("A1").Value = 99: ans = CStr(wb.Saved)'),
    ("Workbook", "SaveLinkValues", 'ans = CStr(wb.SaveLinkValues)', 'wb.SaveLinkValues = False: ans = CStr(wb.SaveLinkValues)'),
    ("Workbook", "Sheets", 'ans = TypeName(wb.Sheets) & "|" & wb.Sheets.Count', 'wb.Worksheets.Add: ans = CStr(wb.Sheets.Count)'),
    ("Workbook", "SlicerCaches", 'ans = TypeName(wb.SlicerCaches) & "|" & wb.SlicerCaches.Count', 'ans = CStr(wb.SlicerCaches.Count)'),
    ("Workbook", "Styles", 'ans = TypeName(wb.Styles) & "|" & (wb.Styles.Count > 0)', 'ans = wb.Styles("Normal").Name'),
    ("Workbook", "TableStyles", 'ans = TypeName(wb.TableStyles) & "|" & (wb.TableStyles.Count > 0)', 'ans = wb.TableStyles("TableStyleMedium2").Name'),
    ("Workbook", "Theme", 'ans = TypeName(wb.Theme)', 'ans = TypeName(wb.Theme.ThemeColorScheme)'),
    ("Workbook", "UpdateRemoteReferences", 'ans = CStr(wb.UpdateRemoteReferences)', 'wb.UpdateRemoteReferences = False: ans = CStr(wb.UpdateRemoteReferences)'),
    ("Workbook", "UseWholeCellCriteria", 'ans = CStr(wb.UseWholeCellCriteria)', 'ans = TypeName(wb.UseWholeCellCriteria)'),
    ("Workbook", "UseWildcards", 'ans = CStr(wb.UseWildcards)', 'ans = TypeName(wb.UseWildcards)'),
    ("Workbook", "WebOptions", 'ans = TypeName(wb.WebOptions)', 'ans = CStr(wb.WebOptions.OrganizeInFolder)'),
    ("Workbook", "Worksheets", 'ans = TypeName(wb.Worksheets) & "|" & wb.Worksheets.Count', 'wb.Worksheets.Add: ans = CStr(wb.Worksheets.Count)'),
    ("Workbook", "WriteReservedBy", 'ans = wb.WriteReservedBy', 'ans = TypeName(wb.WriteReservedBy)'),
    ("Workbook", "XmlMaps", 'ans = TypeName(wb.XmlMaps) & "|" & wb.XmlMaps.Count', 'ans = CStr(wb.XmlMaps.Count)'),
    ("Workbook", "XmlNamespaces", 'ans = TypeName(wb.XmlNamespaces) & "|" & wb.XmlNamespaces.Count', 'ans = CStr(wb.XmlNamespaces.Count)'),

    # --- Application (36) ---
    ("Application", "Calculate", 'ws.Range("A1").Formula = "=3+4": app.Calculate: ans = CStr(ws.Range("A1").Value)', 'ws.Range("A1").Value = 5: ws.Range("B1").Formula = "=A1*3": app.Calculate: ans = CStr(ws.Range("B1").Value)'),
    ("Application", "CalculateFull", 'ws.Range("A1").Formula = "=10+20": app.CalculateFull: ans = CStr(ws.Range("A1").Value)', 'ws.Range("A1").Value = 8: ws.Range("B1").Formula = "=A1+2": app.CalculateFull: ans = CStr(ws.Range("B1").Value)'),
    ("Application", "CalculateFullRebuild", 'ws.Range("A1").Formula = "=6*7": app.CalculateFullRebuild: ans = CStr(ws.Range("A1").Value)', 'ws.Range("A1").Value = 9: ws.Range("B1").Formula = "=A1-4": app.CalculateFullRebuild: ans = CStr(ws.Range("B1").Value)'),
    ("Application", "Cells", 'ans = app.Cells(1, 1).Address(False, False)', 'ans = app.Cells(4, 2).Address(False, False)'),
    ("Application", "Charts", 'ans = TypeName(app.Charts) & "|" & app.Charts.Count', 'ans = CStr(app.Charts.Count)'),
    ("Application", "Columns", 'ans = app.Columns(1).Address(False, False)', 'ans = app.Columns("B:C").Address(False, False)'),
    ("Application", "CustomListCount", 'ans = CStr(app.CustomListCount >= 4)', 'ans = TypeName(app.CustomListCount)'),
    ("Application", "DefaultSaveFormat", 'ans = TypeName(app.DefaultSaveFormat)', 'ans = CStr(app.DefaultSaveFormat > 0)'),
    ("Application", "DefaultSheetDirection", 'ans = CStr(app.DefaultSheetDirection)', 'ans = CStr(app.DefaultSheetDirection = xlLTR Or app.DefaultSheetDirection = xlRTL)'),
    ("Application", "DisplayAlerts", 'Dim old As Boolean: old = app.DisplayAlerts: app.DisplayAlerts = False: ans = CStr(app.DisplayAlerts): app.DisplayAlerts = old', 'Dim old As Boolean: old = app.DisplayAlerts: app.DisplayAlerts = True: ans = CStr(app.DisplayAlerts): app.DisplayAlerts = old'),
    ("Application", "EnableEvents", 'Dim old As Boolean: old = app.EnableEvents: app.EnableEvents = False: ans = CStr(app.EnableEvents): app.EnableEvents = old', 'Dim old As Boolean: old = app.EnableEvents: app.EnableEvents = True: ans = CStr(app.EnableEvents): app.EnableEvents = old'),
    ("Application", "ErrorCheckingOptions", 'ans = TypeName(app.ErrorCheckingOptions)', 'ans = TypeName(app.ErrorCheckingOptions.BackgroundChecking)'),
    ("Application", "Excel4IntlMacroSheets", 'ans = TypeName(app.Excel4IntlMacroSheets) & "|" & app.Excel4IntlMacroSheets.Count', 'ans = CStr(app.Excel4IntlMacroSheets.Count)'),
    ("Application", "Excel4MacroSheets", 'ans = TypeName(app.Excel4MacroSheets) & "|" & app.Excel4MacroSheets.Count', 'ans = CStr(app.Excel4MacroSheets.Count)'),
    ("Application", "FindFormat", 'ans = TypeName(app.FindFormat)', 'app.FindFormat.Clear: ans = TypeName(app.FindFormat.Font)'),
    ("Application", "FixedDecimal", 'Dim old As Boolean: old = app.FixedDecimal: app.FixedDecimal = True: ans = CStr(app.FixedDecimal): app.FixedDecimal = old', 'Dim old As Boolean: old = app.FixedDecimal: app.FixedDecimal = False: ans = CStr(app.FixedDecimal): app.FixedDecimal = old'),
    ("Application", "FixedDecimalPlaces", 'Dim old As Long: old = app.FixedDecimalPlaces: app.FixedDecimalPlaces = 3: ans = CStr(app.FixedDecimalPlaces): app.FixedDecimalPlaces = old', 'Dim old As Long: old = app.FixedDecimalPlaces: app.FixedDecimalPlaces = 2: ans = CStr(app.FixedDecimalPlaces): app.FixedDecimalPlaces = old'),
    ("Application", "InchesToPoints", 'ans = CStr(app.InchesToPoints(1))', 'ans = CStr(app.InchesToPoints(2.5))'),
    ("Application", "Intersect", 'ans = app.Intersect(ws.Range("A1:C3"), ws.Range("B2:D4")).Address(False, False)', 'ans = CStr(app.Intersect(ws.Range("A1:A2"), ws.Range("C1:C2")) Is Nothing)'),
    ("Application", "Iteration", 'Dim old As Boolean: old = app.Iteration: app.Iteration = True: ans = CStr(app.Iteration): app.Iteration = old', 'Dim old As Boolean: old = app.Iteration: app.Iteration = False: ans = CStr(app.Iteration): app.Iteration = old'),
    ("Application", "MaxChange", 'Dim old As Double: old = app.MaxChange: app.MaxChange = 0.01: ans = CStr(app.MaxChange): app.MaxChange = old', 'Dim old As Double: old = app.MaxChange: app.MaxChange = 0.001: ans = CStr(app.MaxChange): app.MaxChange = old'),
    ("Application", "MaxIterations", 'Dim old As Long: old = app.MaxIterations: app.MaxIterations = 50: ans = CStr(app.MaxIterations): app.MaxIterations = old', 'Dim old As Long: old = app.MaxIterations: app.MaxIterations = 100: ans = CStr(app.MaxIterations): app.MaxIterations = old'),
    ("Application", "Name", 'ans = app.Name', 'ans = TypeName(app.Name)'),
    ("Application", "Names", 'ans = TypeName(app.Names) & "|" & app.Names.Count', 'wb.Names.Add "AppN", "=9": ans = CStr(app.Names.Count)'),
    ("Application", "Range", 'ans = app.Range("B2:D3").Address(False, False)', 'ans = app.Range(ws.Cells(2, 1), ws.Cells(3, 2)).Address(False, False)'),
    ("Application", "Ready", 'ans = CStr(app.Ready)', 'ans = TypeName(app.Ready)'),
    ("Application", "ReferenceStyle", 'Dim old As Long: old = app.ReferenceStyle: app.ReferenceStyle = xlR1C1: ans = CStr(app.ReferenceStyle): app.ReferenceStyle = old', 'Dim old As Long: old = app.ReferenceStyle: app.ReferenceStyle = xlA1: ans = CStr(app.ReferenceStyle): app.ReferenceStyle = old'),
    ("Application", "ReplaceFormat", 'ans = TypeName(app.ReplaceFormat)', 'app.ReplaceFormat.Clear: ans = TypeName(app.ReplaceFormat.Font)'),
    ("Application", "Rows", 'ans = app.Rows(1).Address(False, False)', 'ans = app.Rows("2:4").Address(False, False)'),
    ("Application", "ScreenUpdating", 'Dim old As Boolean: old = app.ScreenUpdating: app.ScreenUpdating = False: ans = CStr(app.ScreenUpdating): app.ScreenUpdating = old', 'Dim old As Boolean: old = app.ScreenUpdating: app.ScreenUpdating = True: ans = CStr(app.ScreenUpdating): app.ScreenUpdating = old'),
    ("Application", "Sheets", 'ans = TypeName(app.Sheets) & "|" & app.Sheets.Count', 'wb.Worksheets.Add: ans = CStr(app.Sheets.Count)'),
    ("Application", "SheetsInNewWorkbook", 'Dim old As Long: old = app.SheetsInNewWorkbook: app.SheetsInNewWorkbook = 3: ans = CStr(app.SheetsInNewWorkbook): app.SheetsInNewWorkbook = old', 'Dim old As Long: old = app.SheetsInNewWorkbook: app.SheetsInNewWorkbook = 1: ans = CStr(app.SheetsInNewWorkbook): app.SheetsInNewWorkbook = old'),
    ("Application", "Union", 'ans = app.Union(ws.Range("A1:A2"), ws.Range("C1:C2")).Address(False, False)', 'ans = CStr(app.Union(ws.Range("A1:B2"), ws.Range("D1:D2")).Areas.Count)'),
    ("Application", "UseSystemSeparators", 'Dim old As Boolean: old = app.UseSystemSeparators: app.UseSystemSeparators = False: ans = CStr(app.UseSystemSeparators): app.UseSystemSeparators = old', 'Dim old As Boolean: old = app.UseSystemSeparators: app.UseSystemSeparators = True: ans = CStr(app.UseSystemSeparators): app.UseSystemSeparators = old'),
    ("Application", "Workbooks", 'ans = TypeName(app.Workbooks) & "|" & (app.Workbooks.Count >= 1)', 'ans = CStr(app.Workbooks(wb.Name) Is wb)'),
    ("Application", "WorksheetFunction", 'ans = TypeName(app.WorksheetFunction)', 'ans = CStr(app.WorksheetFunction.Sum(1, 2, 3))'),
    ("Application", "Worksheets", 'ans = TypeName(app.Worksheets) & "|" & app.Worksheets.Count', 'wb.Worksheets.Add: ans = CStr(app.Worksheets.Count)'),
]

VBA_TEMPLATE = """Option Explicit

%(helpers)s

Public Function RunEarly(ByVal which As Long, ByVal rnd As Long) As String
    Dim app As Application, wb As Workbook, ws As Worksheet, ans As String
    Set app = Application
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    On Error GoTo Failed
    Select Case which
%(early_dispatch)s
    End Select
Done:
    On Error Resume Next
    wb.Close SaveChanges:=False
    RunEarly = ans
    Exit Function
Failed:
    ans = "ERR " & Err.Number
    Resume Done
End Function

Public Function RunLate(ByVal which As Long, ByVal rnd As Long) As String
    Dim app As Object, wb As Object, ws As Object, ans As String
    Set app = Application
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    On Error GoTo Failed
    Select Case which
%(late_dispatch)s
    End Select
Done:
    On Error Resume Next
    wb.Close SaveChanges:=False
    RunLate = ans
    Exit Function
Failed:
    ans = "ERR " & Err.Number
    Resume Done
End Function
"""


def build_source() -> str:
    helpers: list[str] = []
    early_dispatch: list[str] = []
    late_dispatch: list[str] = []
    for idx, (_, _, r1, r2) in enumerate(SPECS):
        for suffix, sig in (
            ("E", "ByVal app As Application, ByVal wb As Workbook, ByVal ws As Worksheet"),
            ("L", "ByVal app As Object, ByVal wb As Object, ByVal ws As Object"),
        ):
            helpers.append(
                f"Private Function Case_{idx}_{suffix}({sig}, ByVal rnd As Long) As String\n"
                f"    Dim ans As String\n"
                f"    If rnd = 1 Then\n"
                f"        {r1}\n"
                f"    Else\n"
                f"        {r2}\n"
                f"    End If\n"
                f"    Case_{idx}_{suffix} = ans\n"
                f"End Function"
            )
        early_dispatch.append(f"    Case {idx}\n        ans = Case_{idx}_E(app, wb, ws, rnd)")
        late_dispatch.append(f"    Case {idx}\n        ans = Case_{idx}_L(app, wb, ws, rnd)")
    return VBA_TEMPLATE % {
        "helpers": "\n\n".join(helpers),
        "early_dispatch": "\n".join(early_dispatch),
        "late_dispatch": "\n".join(late_dispatch),
    }


def main() -> None:
    from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

    source = build_source()

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(source, name="CoreVerify3")
    predicted: dict[str, dict[str, str]] = {}
    for idx, (obj, member, _, _) in enumerate(SPECS):
        key = f"{obj}.{member}"
        predicted[key] = {
            "r1_early": str(app.run("CoreVerify3.RunEarly", idx, 1)),
            "r1_late": str(app.run("CoreVerify3.RunLate", idx, 1)),
            "r2_early": str(app.run("CoreVerify3.RunEarly", idx, 2)),
            "r2_late": str(app.run("CoreVerify3.RunLate", idx, 2)),
        }
    print(f"Predicted {len(SPECS)} core members x 2 rounds x 2 bindings.", flush=True)

    measured: dict[str, dict[str, str]] = {}
    matches: list[list[str]] = []
    mismatches: list[dict[str, object]] = []
    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for idx, (obj, member, _, _) in enumerate(SPECS):
            key = f"{obj}.{member}"
            row: dict[str, str] = {}
            for tag, fn, rnd in (
                ("r1_early", "RunEarly", 1),
                ("r1_late", "RunLate", 1),
                ("r2_early", "RunEarly", 2),
                ("r2_late", "RunLate", 2),
            ):
                try:
                    done = excel.run_vba(source, fn, (idx, rnd), timeout=30.0, line_numbers=False)
                    row[tag] = (
                        str(done.value)
                        if done.ok and not done.dialogs
                        else f"STOPPED {done.outcome} {done.error}"
                    )
                except HarnessError as exc:
                    row[tag] = f"STOPPED {exc}"
            measured[key] = row
            if row == predicted[key]:
                matches.append([obj, member])
            else:
                mismatches.append({"object": obj, "member": member, "predicted": predicted[key], "excel": row})
                print(f"DIFF {key}: pred={predicted[key]} excel={row}", flush=True)

    print(f"\nEXACT MATCHES (both rounds, early+late): {len(matches)}/{len(SPECS)}")
    print(f"MISMATCHES: {len(mismatches)}")
    record = {
        "measured_at": datetime.now(timezone.utc).isoformat(),
        "source": source,
        "matches": matches,
        "mismatches": mismatches,
        "cases": [[obj, member, measured[f"{obj}.{member}"]] for obj, member, _, _ in SPECS],
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
