"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL QueryTable, TextConnection, WorkbookConnection,
FileDialog, FileDialogFilters, FileDialogSelectedItems, CustomXMLPart, Tab,
SparklineGroup, and SparkPoints members.

Every case is predicted by pyOpenVBA's ExcelApplication FIRST, then measured in
live Excel via pyvbaharness. Only members matching identically across both fresh
rounds (both early-bound and late-bound) qualify for VERIFIED.
"""
from __future__ import annotations

import json
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pyopenvba.apps.excel import ExcelApplication

OUT = ROOT / "tests/fixtures/qt_fd_xml_verify_batch9.json"

QT_SETUP = (
    '    Dim qt As QueryTable\n'
    '    Set qt = ws.QueryTables.Add("TEXT;" & csvPath, ws.Range("A1"))\n'
    '    qt.TextFileCommaDelimiter = True\n'
    '    qt.Refresh BackgroundQuery:=False\n'
)

FD_SETUP = (
    '    Dim fd As Object\n'
    '    Set fd = Application.FileDialog(msoFileDialogOpen)\n'
    '    fd.Filters.Clear\n'
    '    fd.Filters.Add "CSV Files", "*.csv"\n'
)

XML_SETUP = (
    '    Dim xp As Object\n'
    '    Set xp = wb.CustomXMLParts.Add("<root xmlns=\'urn:test\'><a>1</a></root>")\n'
)

SPARK_SETUP = (
    '    ws.Range("A1").Value = 1: ws.Range("A2").Value = 4: ws.Range("A3").Value = 2\n'
    '    Dim sg As SparklineGroup\n'
    '    Set sg = ws.Range("B1").SparklineGroups.Add(Type:=xlSparkLine, SourceData:="A1:A3")\n'
)

SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("QueryTable", "QueryTable", QT_SETUP + "    Set x = qt\n", [
        ("AdjustColumnWidth", 'ans = CStr(x.AdjustColumnWidth)', 'x.AdjustColumnWidth = False: ans = CStr(x.AdjustColumnWidth)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("BackgroundQuery", 'ans = CStr(x.BackgroundQuery)', 'x.BackgroundQuery = False: ans = CStr(x.BackgroundQuery)'),
        ("CancelRefresh", 'x.CancelRefresh: ans = "OK"', 'x.CancelRefresh: ans = "OK2"'),
        ("CommandType", 'ans = CStr(x.CommandType)', 'ans = TypeName(x.CommandType)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Destination", 'ans = x.Destination.Address(False, False)', 'ans = TypeName(x.Destination)'),
        ("EditWebPage", 'ans = TypeName(x.EditWebPage)', 'x.EditWebPage = "http://example.com": ans = CStr(x.EditWebPage)'),
        ("EnableEditing", 'ans = CStr(x.EnableEditing)', 'x.EnableEditing = False: ans = CStr(x.EnableEditing)'),
        ("EnableRefresh", 'ans = CStr(x.EnableRefresh)', 'x.EnableRefresh = False: ans = CStr(x.EnableRefresh)'),
        ("FetchedRowOverflow", 'ans = CStr(x.FetchedRowOverflow)', 'ans = TypeName(x.FetchedRowOverflow)'),
        ("FieldNames", 'ans = CStr(x.FieldNames)', 'x.FieldNames = False: ans = CStr(x.FieldNames)'),
        ("FillAdjacentFormulas", 'ans = CStr(x.FillAdjacentFormulas)', 'x.FillAdjacentFormulas = True: ans = CStr(x.FillAdjacentFormulas)'),
        ("ListObject", 'ans = CStr(x.ListObject Is Nothing)', 'ans = TypeName(x.ListObject)'),
        ("MaintainConnection", 'ans = CStr(x.MaintainConnection)', 'x.MaintainConnection = False: ans = CStr(x.MaintainConnection)'),
        ("Name", 'ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'x.Name = "MyQT1": ans = x.Name'),
        ("Parameters", 'ans = TypeName(x.Parameters) & "|" & x.Parameters.Count', 'ans = CStr(x.Parameters.Count)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is ws)'),
        ("PreserveColumnInfo", 'ans = CStr(x.PreserveColumnInfo)', 'x.PreserveColumnInfo = False: ans = CStr(x.PreserveColumnInfo)'),
        ("PreserveFormatting", 'ans = CStr(x.PreserveFormatting)', 'x.PreserveFormatting = False: ans = CStr(x.PreserveFormatting)'),
        ("QueryType", 'ans = CStr(x.QueryType)', 'ans = CStr(x.QueryType = xlTextImport)'),
        ("Refreshing", 'ans = CStr(x.Refreshing)', 'ans = TypeName(x.Refreshing)'),
        ("RefreshOnFileOpen", 'ans = CStr(x.RefreshOnFileOpen)', 'x.RefreshOnFileOpen = True: ans = CStr(x.RefreshOnFileOpen)'),
        ("RefreshPeriod", 'ans = CStr(x.RefreshPeriod)', 'x.RefreshPeriod = 15: ans = CStr(x.RefreshPeriod)'),
        ("RefreshStyle", 'ans = CStr(x.RefreshStyle)', 'x.RefreshStyle = xlOverwriteCells: ans = CStr(x.RefreshStyle)'),
        ("ResetTimer", 'x.ResetTimer: ans = "OK"', 'x.ResetTimer: ans = CStr(x.RefreshPeriod)'),
        ("ResultRange", 'ans = x.ResultRange.Address(False, False)', 'ans = CStr(x.ResultRange.Rows.Count)'),
        ("RobustConnect", 'ans = CStr(x.RobustConnect)', 'x.RobustConnect = xlAlways: ans = CStr(x.RobustConnect)'),
        ("RowNumbers", 'ans = CStr(x.RowNumbers)', 'x.RowNumbers = True: ans = CStr(x.RowNumbers)'),
        ("SaveData", 'ans = CStr(x.SaveData)', 'x.SaveData = False: ans = CStr(x.SaveData)'),
        ("SavePassword", 'ans = CStr(x.SavePassword)', 'x.SavePassword = True: ans = CStr(x.SavePassword)'),
        ("Sort", 'ans = TypeName(x.Sort)', 'ans = CStr(x.Sort.SortFields.Count)'),
        ("SourceConnectionFile", 'ans = x.SourceConnectionFile', 'ans = TypeName(x.SourceConnectionFile)'),
        ("SourceDataFile", 'ans = x.SourceDataFile', 'ans = TypeName(x.SourceDataFile)'),
        ("TextFileColumnDataTypes", 'ans = CStr(IsArray(x.TextFileColumnDataTypes))', 'x.TextFileColumnDataTypes = Array(1, 2): ans = CStr(UBound(x.TextFileColumnDataTypes))'),
        ("TextFileCommaDelimiter", 'ans = CStr(x.TextFileCommaDelimiter)', 'x.TextFileCommaDelimiter = False: ans = CStr(x.TextFileCommaDelimiter)'),
        ("TextFileConsecutiveDelimiter", 'ans = CStr(x.TextFileConsecutiveDelimiter)', 'x.TextFileConsecutiveDelimiter = True: ans = CStr(x.TextFileConsecutiveDelimiter)'),
        ("TextFileDecimalSeparator", 'ans = x.TextFileDecimalSeparator', 'x.TextFileDecimalSeparator = ",": ans = x.TextFileDecimalSeparator'),
        ("TextFileFixedColumnWidths", 'ans = TypeName(x.TextFileFixedColumnWidths)', 'x.TextFileFixedColumnWidths = Array(5, 10): ans = CStr(UBound(x.TextFileFixedColumnWidths))'),
        ("TextFileOtherDelimiter", 'ans = x.TextFileOtherDelimiter', 'x.TextFileOtherDelimiter = "|": ans = x.TextFileOtherDelimiter'),
        ("TextFileParseType", 'ans = CStr(x.TextFileParseType)', 'x.TextFileParseType = xlFixedWidth: ans = CStr(x.TextFileParseType)'),
        ("TextFilePlatform", 'ans = CStr(x.TextFilePlatform)', 'x.TextFilePlatform = 65001: ans = CStr(x.TextFilePlatform)'),
        ("TextFilePromptOnRefresh", 'ans = CStr(x.TextFilePromptOnRefresh)', 'x.TextFilePromptOnRefresh = True: ans = CStr(x.TextFilePromptOnRefresh)'),
        ("TextFileSemicolonDelimiter", 'ans = CStr(x.TextFileSemicolonDelimiter)', 'x.TextFileSemicolonDelimiter = True: ans = CStr(x.TextFileSemicolonDelimiter)'),
        ("TextFileSpaceDelimiter", 'ans = CStr(x.TextFileSpaceDelimiter)', 'x.TextFileSpaceDelimiter = True: ans = CStr(x.TextFileSpaceDelimiter)'),
        ("TextFileStartRow", 'ans = CStr(x.TextFileStartRow)', 'x.TextFileStartRow = 2: ans = CStr(x.TextFileStartRow)'),
        ("TextFileTabDelimiter", 'ans = CStr(x.TextFileTabDelimiter)', 'x.TextFileTabDelimiter = False: ans = CStr(x.TextFileTabDelimiter)'),
        ("TextFileTextQualifier", 'ans = CStr(x.TextFileTextQualifier)', 'x.TextFileTextQualifier = xlTextQualifierSingleQuote: ans = CStr(x.TextFileTextQualifier)'),
        ("TextFileThousandsSeparator", 'ans = x.TextFileThousandsSeparator', 'x.TextFileThousandsSeparator = ".": ans = x.TextFileThousandsSeparator'),
        ("TextFileTrailingMinusNumbers", 'ans = CStr(x.TextFileTrailingMinusNumbers)', 'x.TextFileTrailingMinusNumbers = True: ans = CStr(x.TextFileTrailingMinusNumbers)'),
        ("TextFileVisualLayout", 'ans = CStr(x.TextFileVisualLayout)', 'x.TextFileVisualLayout = True: ans = CStr(x.TextFileVisualLayout)'),
        ("WebConsecutiveDelimitersAsOne", 'ans = CStr(x.WebConsecutiveDelimitersAsOne)', 'x.WebConsecutiveDelimitersAsOne = False: ans = CStr(x.WebConsecutiveDelimitersAsOne)'),
        ("WebDisableDateRecognition", 'ans = CStr(x.WebDisableDateRecognition)', 'x.WebDisableDateRecognition = True: ans = CStr(x.WebDisableDateRecognition)'),
        ("WebDisableRedirections", 'ans = CStr(x.WebDisableRedirections)', 'x.WebDisableRedirections = True: ans = CStr(x.WebDisableRedirections)'),
        ("WebFormatting", 'ans = CStr(x.WebFormatting)', 'x.WebFormatting = xlWebFormattingAll: ans = CStr(x.WebFormatting)'),
        ("WebPreFormattedTextToColumns", 'ans = CStr(x.WebPreFormattedTextToColumns)', 'x.WebPreFormattedTextToColumns = False: ans = CStr(x.WebPreFormattedTextToColumns)'),
        ("WebSelectionType", 'ans = CStr(x.WebSelectionType)', 'x.WebSelectionType = xlEntirePage: ans = CStr(x.WebSelectionType)'),
        ("WebSingleBlockTextImport", 'ans = CStr(x.WebSingleBlockTextImport)', 'x.WebSingleBlockTextImport = True: ans = CStr(x.WebSingleBlockTextImport)'),
        ("WebTables", 'ans = x.WebTables', 'x.WebTables = "1,2": ans = x.WebTables'),
        ("WorkbookConnection", 'ans = TypeName(x.WorkbookConnection)', 'ans = CStr(x.WorkbookConnection.Type)'),
    ]),
    ("TextConnection", "TextConnection", QT_SETUP + "    Set x = qt.WorkbookConnection.TextConnection\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Connection", 'ans = CStr(Left(x.Connection, 5))', 'ans = TypeName(x.Connection)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
        ("TextFileColumnDataTypes", 'ans = CStr(IsArray(x.TextFileColumnDataTypes))', 'x.TextFileColumnDataTypes = Array(1, 2): ans = CStr(UBound(x.TextFileColumnDataTypes))'),
        ("TextFileConsecutiveDelimiter", 'ans = CStr(x.TextFileConsecutiveDelimiter)', 'x.TextFileConsecutiveDelimiter = True: ans = CStr(x.TextFileConsecutiveDelimiter)'),
        ("TextFileDecimalSeparator", 'ans = x.TextFileDecimalSeparator', 'x.TextFileDecimalSeparator = ",": ans = x.TextFileDecimalSeparator'),
        ("TextFileFixedColumnWidths", 'ans = TypeName(x.TextFileFixedColumnWidths)', 'x.TextFileFixedColumnWidths = Array(4, 8): ans = CStr(UBound(x.TextFileFixedColumnWidths))'),
        ("TextFileHeaderRow", 'ans = CStr(x.TextFileHeaderRow)', 'x.TextFileHeaderRow = True: ans = CStr(x.TextFileHeaderRow)'),
        ("TextFileOtherDelimiter", 'ans = x.TextFileOtherDelimiter', 'x.TextFileOtherDelimiter = ";": ans = x.TextFileOtherDelimiter'),
        ("TextFileParseType", 'ans = CStr(x.TextFileParseType)', 'x.TextFileParseType = xlFixedWidth: ans = CStr(x.TextFileParseType)'),
        ("TextFilePlatform", 'ans = CStr(x.TextFilePlatform)', 'x.TextFilePlatform = 65001: ans = CStr(x.TextFilePlatform)'),
        ("TextFilePromptOnRefresh", 'ans = CStr(x.TextFilePromptOnRefresh)', 'x.TextFilePromptOnRefresh = True: ans = CStr(x.TextFilePromptOnRefresh)'),
        ("TextFileStartRow", 'ans = CStr(x.TextFileStartRow)', 'x.TextFileStartRow = 2: ans = CStr(x.TextFileStartRow)'),
        ("TextFileTextQualifier", 'ans = CStr(x.TextFileTextQualifier)', 'x.TextFileTextQualifier = xlTextQualifierNone: ans = CStr(x.TextFileTextQualifier)'),
        ("TextFileThousandsSeparator", 'ans = x.TextFileThousandsSeparator', 'x.TextFileThousandsSeparator = ".": ans = x.TextFileThousandsSeparator'),
        ("TextFileTrailingMinusNumbers", 'ans = CStr(x.TextFileTrailingMinusNumbers)', 'x.TextFileTrailingMinusNumbers = True: ans = CStr(x.TextFileTrailingMinusNumbers)'),
        ("TextFileVisualLayout", 'ans = CStr(x.TextFileVisualLayout)', 'x.TextFileVisualLayout = True: ans = CStr(x.TextFileVisualLayout)'),
    ]),
    ("WorkbookConnection", "WorkbookConnection", QT_SETUP + "    Set x = qt.WorkbookConnection\n", [
        ("_Default", 'ans = CStr(x)', 'ans = TypeName(x.[_Default])'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Delete", 'x.Delete: ans = CStr(wb.Connections.Count)', 'x.Delete: ans = "OK"'),
        ("Description", 'ans = x.Description', 'x.Description = "Desc1": ans = x.Description'),
        ("InModel", 'ans = CStr(x.InModel)', 'ans = TypeName(x.InModel)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
        ("Ranges", 'ans = TypeName(x.Ranges) & "|" & x.Ranges.Count', 'ans = CStr(x.Ranges.Count)'),
        ("Refresh", 'x.Refresh: ans = "OK"', 'x.Refresh: ans = CStr(ws.Range("A1").Value)'),
        ("RefreshWithRefreshAll", 'ans = CStr(x.RefreshWithRefreshAll)', 'x.RefreshWithRefreshAll = False: ans = CStr(x.RefreshWithRefreshAll)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = CStr(x.Type = xlConnectionTypeTEXT)'),
    ]),
    ("FileDialog", "Object", FD_SETUP + "    Set x = fd\n", [
        ("AllowMultiSelect", 'ans = CStr(x.AllowMultiSelect)', 'x.AllowMultiSelect = False: ans = CStr(x.AllowMultiSelect)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("ButtonName", 'ans = TypeName(x.ButtonName)', 'x.ButtonName = "Pick": ans = x.ButtonName'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("DialogType", 'ans = CStr(x.DialogType)', 'ans = CStr(x.DialogType = msoFileDialogOpen)'),
        ("FilterIndex", 'ans = CStr(x.FilterIndex)', 'x.FilterIndex = 1: ans = CStr(x.FilterIndex)'),
        ("Filters", 'ans = TypeName(x.Filters) & "|" & x.Filters.Count', 'ans = x.Filters(1).Description'),
        ("InitialFileName", 'ans = TypeName(x.InitialFileName)', 'x.InitialFileName = "sample.csv": ans = x.InitialFileName'),
        ("InitialView", 'ans = TypeName(x.InitialView)', 'x.InitialView = msoFileDialogViewDetails: ans = CStr(x.InitialView)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = x.Parent.Name'),
        ("SelectedItems", 'ans = TypeName(x.SelectedItems) & "|" & x.SelectedItems.Count', 'ans = CStr(x.SelectedItems.Count)'),
        ("Title", 'ans = TypeName(x.Title)', 'x.Title = "Choose": ans = x.Title'),
    ]),
    ("FileDialogFilters", "Object", FD_SETUP + "    Set x = fd.Filters\n", [
        ("_NewEnum", 'Dim fl As Variant, n As Long: For Each fl In x: n = n + 1: Next: ans = CStr(n)', 'Dim fl As Variant, t As String: For Each fl In x: t = fl.Extensions: Next: ans = t'),
        ("Add", 'x.Add "Text", "*.txt": ans = CStr(x.Count)', 'x.Add "XML", "*.xml", 1: ans = x.Item(1).Description'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Clear", 'x.Clear: ans = CStr(x.Count)', 'x.Add "A", "*.a": x.Clear: ans = CStr(x.Count)'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Delete", 'x.Add "Text", "*.txt": x.Delete 1: ans = x.Item(1).Description', 'x.Delete 1: ans = CStr(x.Count)'),
        ("Item", 'ans = x.Item(1).Description', 'ans = x.Item(1).Extensions'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("FileDialogSelectedItems", "Object", FD_SETUP + "    Set x = fd.SelectedItems\n", [
        ("_NewEnum", 'Dim it As Variant, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)', 'Dim it As Variant, n As Long: For Each it In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("CustomXMLPart", "Object", XML_SETUP + "    Set x = xp\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("BuiltIn", 'ans = CStr(x.BuiltIn)', 'ans = TypeName(x.BuiltIn)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Delete", 'Dim c0 As Long: c0 = wb.CustomXMLParts.Count: x.Delete: ans = CStr(c0 - wb.CustomXMLParts.Count)', 'x.Delete: ans = "OK"'),
        ("Errors", 'ans = TypeName(x.Errors) & "|" & x.Errors.Count', 'ans = CStr(x.Errors.Count)'),
        ("Id", 'ans = TypeName(x.Id) & "|" & (Len(x.Id) > 0)', 'ans = CStr(Left(x.Id, 1) = "{")'),
        ("NamespaceURI", 'ans = x.NamespaceURI', 'ans = TypeName(x.NamespaceURI)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
    ]),
    ("Tab", "Excel.Tab", "    Set x = ws.Tab\n", [
        ("Color", 'x.Color = RGB(255, 128, 0): ans = CStr(x.Color)', 'x.Color = RGB(0, 64, 128): ans = CStr(x.Color)'),
        ("ColorIndex", 'ans = CStr(x.ColorIndex)', 'x.ColorIndex = 3: ans = CStr(x.ColorIndex)'),
        ("ThemeColor", 'x.ThemeColor = xlThemeColorAccent1: ans = CStr(x.ThemeColor)', 'x.ThemeColor = xlThemeColorAccent3: ans = CStr(x.ThemeColor)'),
        ("TintAndShade", 'x.ThemeColor = xlThemeColorAccent1: x.TintAndShade = 0.5: ans = CStr(x.TintAndShade)', 'x.ThemeColor = xlThemeColorAccent1: x.TintAndShade = -0.25: ans = CStr(x.TintAndShade)'),
    ]),
    ("SparklineGroup", "SparklineGroup", SPARK_SETUP + "    Set x = sg\n", [
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Next: ans = t'),
        ("Axes", 'ans = TypeName(x.Axes)', 'ans = TypeName(x.Axes.Horizontal)'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = x.Item(1).Location.Address(False, False)'),
        ("Location", 'ans = x.Location.Address(False, False)', 'ans = TypeName(x.Location)'),
        ("Points", 'ans = TypeName(x.Points)', 'ans = TypeName(x.Points.Highpoint)'),
        ("SeriesColor", 'ans = TypeName(x.SeriesColor)', 'x.SeriesColor.Color = RGB(255, 0, 0): ans = CStr(x.SeriesColor.Color)'),
    ]),
    ("SparkPoints", "SparkPoints", SPARK_SETUP + "    Set x = sg.Points\n", [
        ("Firstpoint", 'ans = TypeName(x.Firstpoint)', 'x.Firstpoint.Visible = True: ans = CStr(x.Firstpoint.Visible)'),
        ("Highpoint", 'ans = TypeName(x.Highpoint)', 'x.Highpoint.Visible = True: ans = CStr(x.Highpoint.Visible)'),
        ("Lastpoint", 'ans = TypeName(x.Lastpoint)', 'x.Lastpoint.Visible = True: ans = CStr(x.Lastpoint.Visible)'),
        ("Lowpoint", 'ans = TypeName(x.Lowpoint)', 'x.Lowpoint.Visible = True: ans = CStr(x.Lowpoint.Visible)'),
        ("Markers", 'ans = TypeName(x.Markers)', 'x.Markers.Visible = True: ans = CStr(x.Markers.Visible)'),
        ("Negative", 'ans = TypeName(x.Negative)', 'x.Negative.Visible = True: ans = CStr(x.Negative.Visible)'),
    ]),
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
        early_calls.append(f"    out = out & \"{member}=\" & RunOneEarly({idx}, rnd, csvPath) & vbLf")
        late_calls.append(f"    out = out & \"{member}=\" & RunOneLate({idx}, rnd, csvPath) & vbLf")
    return (
        "Option Explicit\n\n"
        + "\n\n".join(helpers)
        + "\n\n"
        + f"Public Function RunOneEarly(ByVal which As Long, ByVal rnd As Long, ByVal csvPath As String) As String\n"
        + f"    Dim wb As Workbook, ws As Worksheet, x As {vba_type}, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + setup_code
        + "    Select Case which\n"
        + "\n".join(early_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneEarly = ans\nEnd Function\n\n"
        + "Public Function RunOneLate(ByVal which As Long, ByVal rnd As Long, ByVal csvPath As String) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, x As Object, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + setup_code
        + "    Select Case which\n"
        + "\n".join(late_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneLate = ans\nEnd Function\n\n"
        + "Public Function RunEarly(ByVal rnd As Long, ByVal csvPath As String) As String\n"
        + "    Dim out As String\n"
        + "\n".join(early_calls)
        + "\n    RunEarly = out\nEnd Function\n\n"
        + "Public Function RunLate(ByVal rnd As Long, ByVal csvPath As String) As String\n"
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

    with tempfile.TemporaryDirectory() as tmp:
        csv_file = Path(tmp) / "sample.csv"
        csv_file.write_text("Col1,Col2\n10,20\n30,40\n", encoding="utf-8")
        csv_path = str(csv_file)

        sources: dict[str, str] = {}
        supported_cases: dict[str, list[tuple[str, str, str]]] = {}
        predicted: dict[str, dict[str, dict[str, str]]] = {}

        app = ExcelApplication(sandbox=False)
        app.add_workbook()
        total_rows = 0
        skipped = 0
        for cls_name, vba_type, setup_code, cases in SPECS:
            src = build_class_source(cls_name, vba_type, setup_code, cases)
            mod = f"B9Verify_{cls_name}"
            app.add_module(src, name=mod)
            kept: list[tuple[str, str, str]] = []
            cls_pred: dict[str, dict[str, str]] = {}
            for idx, (m, r1, r2) in enumerate(cases):
                try:
                    cls_pred[m] = {
                        "r1_early": str(app.run(f"{mod}.RunOneEarly", idx, 1, csv_path)),
                        "r1_late": str(app.run(f"{mod}.RunOneLate", idx, 1, csv_path)),
                        "r2_early": str(app.run(f"{mod}.RunOneEarly", idx, 2, csv_path)),
                        "r2_late": str(app.run(f"{mod}.RunOneLate", idx, 2, csv_path)),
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
                        done = excel.run_vba(src, fn, (rnd, csv_path), timeout=90.0, line_numbers=False)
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
