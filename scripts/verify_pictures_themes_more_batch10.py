"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL Picture, Pictures, PictureFormat, PictureEffects,
LegendKey (line markers), ChartCategory, Theme*, WebOptions, FileDialogFilter,
IconCriterion, RectangularGradient, Slicers, Model*, CalculatedFields/Items,
Windows, and Range members across 22 classes.

Every case is predicted by pyOpenVBA's ExcelApplication FIRST, then measured in
live Excel via pyvbaharness. Only members matching identically across both fresh
rounds (both early-bound and late-bound) qualify for VERIFIED.
"""
from __future__ import annotations

import json
import struct
import sys
import tempfile
import zlib
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pyopenvba.apps.excel import ExcelApplication

OUT = ROOT / "tests/fixtures/pictures_themes_more_verify_batch10.json"


def make_1x1_png() -> bytes:
    """Return a minimal valid 1x1 red RGB PNG."""
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    raw = zlib.compress(b"\x00\xff\x00\x00")
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", raw) + chunk(b"IEND", b"")


PIC_SETUP = (
    '    Dim pic As Picture\n'
    '    Set pic = ws.Pictures.Insert(pngPath)\n'
)

LINE_CHART_SETUP = (
    '    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "S1"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 25\n'
    '    ws.Range("A4").Value = "Z": ws.Range("B4").Value = 15\n'
    '    ws.Shapes.AddChart xlLineMarkers, 100, 10, 320, 220\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:B4")\n'
    '    co.Chart.HasLegend = True\n'
)

PIVOT_SETUP = (
    '    ws.Range("A1").Value = "Region": ws.Range("B1").Value = "Sales"\n'
    '    ws.Range("A2").Value = "East": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "West": ws.Range("B3").Value = 20\n'
    '    Dim pc As PivotCache, pt As PivotTable\n'
    '    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=ws.Range("A1:B3"))\n'
    '    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("E1"), TableName:="PT1")\n'
    '    pt.PivotFields("Region").Orientation = xlRowField\n'
    '    pt.AddDataField pt.PivotFields("Sales"), "Sum of Sales", xlSum\n'
)

SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("Picture", "Picture", PIC_SETUP + "    Set x = pic\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("BottomRightCell", 'ans = TypeName(x.BottomRightCell)', 'ans = CStr(x.BottomRightCell.Row >= x.TopLeftCell.Row)'),
        ("BringToFront", 'x.BringToFront: ans = "OK"', 'x.BringToFront: ans = CStr(x.ZOrder >= 1)'),
        ("Delete", 'x.Delete: ans = CStr(ws.Pictures.Count)', 'x.Delete: ans = "OK"'),
        ("Enabled", 'ans = CStr(x.Enabled)', 'x.Enabled = False: ans = CStr(x.Enabled)'),
        ("Height", 'ans = TypeName(x.Height) & "|" & (x.Height > 0)', 'x.Height = 50: ans = CStr(x.Height)'),
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("Interior", 'ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
        ("Left", 'ans = TypeName(x.Left)', 'x.Left = 20: ans = CStr(x.Left)'),
        ("Locked", 'ans = CStr(x.Locked)', 'x.Locked = False: ans = CStr(x.Locked)'),
        ("Name", 'ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'x.Name = "MyPic1": ans = x.Name'),
        ("OnAction", 'ans = x.OnAction', 'x.OnAction = "RunMe": ans = x.OnAction'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is ws)'),
        ("Placement", 'ans = CStr(x.Placement)', 'x.Placement = xlFreeFloating: ans = CStr(x.Placement)'),
        ("PrintObject", 'ans = CStr(x.PrintObject)', 'x.PrintObject = False: ans = CStr(x.PrintObject)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = CStr(ws.Pictures.Count)'),
        ("SendToBack", 'x.SendToBack: ans = "OK"', 'x.SendToBack: ans = CStr(x.ZOrder >= 1)'),
        ("ShapeRange", 'ans = TypeName(x.ShapeRange)', 'ans = CStr(x.ShapeRange.Count)'),
        ("Top", 'ans = TypeName(x.Top)', 'x.Top = 30: ans = CStr(x.Top)'),
        ("TopLeftCell", 'ans = TypeName(x.TopLeftCell)', 'ans = CStr(x.TopLeftCell.Row >= 1)'),
        ("Visible", 'ans = CStr(x.Visible)', 'x.Visible = False: ans = CStr(x.Visible)'),
        ("Width", 'ans = TypeName(x.Width) & "|" & (x.Width > 0)', 'x.Width = 60: ans = CStr(x.Width)'),
        ("ZOrder", 'ans = CStr(x.ZOrder)', 'ans = TypeName(x.ZOrder)'),
    ]),
    ("Pictures", "Pictures", PIC_SETUP + "    Set x = ws.Pictures\n", [
        ("_NewEnum", 'Dim p As Variant, n As Long: For Each p In x: n = n + 1: Next: ans = CStr(n)', 'Dim p As Variant, t As String: For Each p In x: t = TypeName(p): Next: ans = t'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("BringToFront", 'x.BringToFront: ans = "OK"', 'x.BringToFront: ans = CStr(x.Count)'),
        ("Delete", 'x.Delete: ans = CStr(x.Count)', 'x.Delete: ans = "OK"'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is ws)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = CStr(x.Count)'),
        ("SendToBack", 'x.SendToBack: ans = "OK"', 'x.SendToBack: ans = CStr(x.Count)'),
    ]),
    ("PictureFormat", "Object", '    Dim sh As Shape\n    Set sh = ws.Shapes.AddPicture(pngPath, msoFalse, msoTrue, 10, 10, 50, 50)\n    Set x = sh.PictureFormat\n', [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Brightness", 'ans = CStr(x.Brightness)', 'x.Brightness = 0.75: ans = CStr(x.Brightness)'),
        ("ColorType", 'ans = CStr(x.ColorType)', 'x.ColorType = msoPictureGrayscale: ans = CStr(x.ColorType)'),
        ("Contrast", 'ans = CStr(x.Contrast)', 'x.Contrast = 0.25: ans = CStr(x.Contrast)'),
        ("Crop", 'ans = TypeName(x.Crop)', 'ans = CStr(x.Crop.PictureWidth > 0)'),
        ("IncrementBrightness", 'x.IncrementBrightness 0.1: ans = CStr(Round(x.Brightness, 2))', 'x.IncrementBrightness -0.1: ans = CStr(Round(x.Brightness, 2))'),
        ("IncrementContrast", 'x.IncrementContrast 0.1: ans = CStr(Round(x.Contrast, 2))', 'x.IncrementContrast -0.1: ans = CStr(Round(x.Contrast, 2))'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is sh)'),
        ("TransparencyColor", 'x.TransparentBackground = msoTrue: x.TransparencyColor = RGB(255, 0, 0): ans = CStr(x.TransparencyColor)', 'x.TransparentBackground = msoTrue: x.TransparencyColor = RGB(0, 255, 0): ans = CStr(x.TransparencyColor)'),
        ("TransparentBackground", 'ans = CStr(x.TransparentBackground)', 'x.TransparentBackground = msoTrue: ans = CStr(x.TransparentBackground)'),
    ]),
    ("PictureEffects", "Object", '    Dim sh As Shape\n    Set sh = ws.Shapes.AddPicture(pngPath, msoFalse, msoTrue, 10, 10, 50, 50)\n    Set x = sh.Fill.PictureEffects\n', [
        ("_NewEnum", 'Dim e As Variant, n As Long: For Each e In x: n = n + 1: Next: ans = CStr(n)', 'Dim e As Variant, n As Long: For Each e In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("LegendKey", "LegendKey", LINE_CHART_SETUP + "    Set x = co.Chart.Legend.LegendEntries(1).LegendKey\n", [
        ("MarkerBackgroundColor", 'x.MarkerBackgroundColor = RGB(255, 0, 0): ans = CStr(x.MarkerBackgroundColor)', 'x.MarkerBackgroundColor = RGB(0, 0, 255): ans = CStr(x.MarkerBackgroundColor)'),
        ("MarkerBackgroundColorIndex", 'x.MarkerBackgroundColorIndex = 3: ans = CStr(x.MarkerBackgroundColorIndex)', 'x.MarkerBackgroundColorIndex = xlColorIndexAutomatic: ans = CStr(x.MarkerBackgroundColorIndex)'),
        ("MarkerForegroundColor", 'x.MarkerForegroundColor = RGB(0, 128, 0): ans = CStr(x.MarkerForegroundColor)', 'x.MarkerForegroundColor = RGB(128, 0, 128): ans = CStr(x.MarkerForegroundColor)'),
        ("MarkerForegroundColorIndex", 'x.MarkerForegroundColorIndex = 5: ans = CStr(x.MarkerForegroundColorIndex)', 'x.MarkerForegroundColorIndex = xlColorIndexAutomatic: ans = CStr(x.MarkerForegroundColorIndex)'),
        ("MarkerSize", 'x.MarkerSize = 7: ans = CStr(x.MarkerSize)', 'x.MarkerSize = 9: ans = CStr(x.MarkerSize)'),
        ("Smooth", 'ans = CStr(x.Smooth)', 'x.Smooth = True: ans = CStr(x.Smooth)'),
    ]),
    ("ChartCategory", "ChartCategory", LINE_CHART_SETUP + "    Set x = co.Chart.ChartGroups(1).CategoryCollection(1)\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("ThemeFontScheme", "Object", "    Set x = wb.Theme.ThemeFontScheme\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("MajorFont", 'ans = TypeName(x.MajorFont)', 'ans = CStr(x.MajorFont.Count)'),
        ("MinorFont", 'ans = TypeName(x.MinorFont)', 'ans = CStr(x.MinorFont.Count)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("ThemeFonts", "Object", "    Set x = wb.Theme.ThemeFontScheme.MajorFont\n", [
        ("_NewEnum", 'Dim f As Variant, n As Long: For Each f In x: n = n + 1: Next: ans = CStr(n)', 'Dim f As Variant, t As String: For Each f In x: t = TypeName(f): Exit For: Next: ans = t'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = TypeName(x.Item(1).Name)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("ThemeColor", "Object", "    Set x = wb.Theme.ThemeColorScheme.Colors(msoThemeAccent1)\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
        ("RGB", 'ans = TypeName(x.RGB)', 'x.RGB = RGB(10, 20, 30): ans = CStr(x.RGB)'),
        ("ThemeColorSchemeIndex", 'ans = CStr(x.ThemeColorSchemeIndex)', 'ans = CStr(x.ThemeColorSchemeIndex = msoThemeAccent1)'),
    ]),
    ("WebOptions", "WebOptions", "    Set x = wb.WebOptions\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("FolderSuffix", 'ans = x.FolderSuffix', 'ans = TypeName(x.FolderSuffix)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
        ("UseDefaultFolderSuffix", 'x.UseDefaultFolderSuffix: ans = x.FolderSuffix', 'x.UseDefaultFolderSuffix: ans = "OK"'),
    ]),
    ("FileDialogFilter", "Object", '    Dim fd As Object\n    Set fd = Application.FileDialog(msoFileDialogOpen)\n    fd.Filters.Clear\n    fd.Filters.Add "CSV Files", "*.csv"\n    Set x = fd.Filters(1)\n', [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Description", 'ans = x.Description', 'ans = TypeName(x.Description)'),
        ("Extensions", 'ans = x.Extensions', 'ans = TypeName(x.Extensions)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("IconCriterion", "IconCriterion", '    Dim ic As IconSetCondition\n    Set ic = ws.Range("A1:A5").FormatConditions.AddIconSetCondition\n    Set x = ic.IconCriteria(2)\n', [
        ("Icon", 'ans = TypeName(x.Icon)', 'ans = CStr(x.Icon >= 0)'),
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
        ("Operator", 'ans = CStr(x.Operator)', 'x.Operator = xlGreater: ans = CStr(x.Operator)'),
        ("Type", 'ans = CStr(x.Type)', 'x.Type = xlConditionValueNumber: ans = CStr(x.Type)'),
        ("Value", 'ans = CStr(x.Value)', 'x.Value = 50: ans = CStr(x.Value)'),
    ]),
    ("RectangularGradient", "RectangularGradient", '    ws.Range("A1").Interior.Pattern = xlPatternRectangularGradient\n    Set x = ws.Range("A1").Interior.Gradient\n', [
        ("ColorStops", 'ans = TypeName(x.ColorStops) & "|" & x.ColorStops.Count', 'ans = TypeName(x.ColorStops(1))'),
        ("RectangleBottom", 'ans = CStr(x.RectangleBottom)', 'x.RectangleBottom = 0.8: ans = CStr(x.RectangleBottom)'),
        ("RectangleLeft", 'ans = CStr(x.RectangleLeft)', 'x.RectangleLeft = 0.2: ans = CStr(x.RectangleLeft)'),
        ("RectangleRight", 'ans = CStr(x.RectangleRight)', 'x.RectangleRight = 0.9: ans = CStr(x.RectangleRight)'),
        ("RectangleTop", 'ans = CStr(x.RectangleTop)', 'x.RectangleTop = 0.1: ans = CStr(x.RectangleTop)'),
    ]),
    ("Slicers", "Slicers", '    ws.Range("A1").Value = "K": ws.Range("B1").Value = "V"\n    ws.Range("A2").Value = "A": ws.Range("B2").Value = 1\n    Dim lo As ListObject\n    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B2"), , xlYes)\n    Set x = lo.Slicers\n', [
        ("_Default", 'ans = TypeName(x(1))', 'ans = TypeName(x("none"))'),
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Add", 'ans = TypeName(x.Add(ws))', 'x.Add ws: ans = "OK"'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = TypeName(x.Item("none"))'),
    ]),
    ("Model", "Model", "    Set x = wb.Model\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("ModelRelationships", 'ans = TypeName(x.ModelRelationships) & "|" & x.ModelRelationships.Count', 'ans = CStr(x.ModelRelationships.Count)'),
        ("ModelTables", 'ans = TypeName(x.ModelTables) & "|" & x.ModelTables.Count', 'ans = CStr(x.ModelTables.Count)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
    ]),
    ("ModelRelationships", "ModelRelationships", "    Set x = wb.Model.ModelRelationships\n", [
        ("_NewEnum", 'Dim r As Variant, n As Long: For Each r In x: n = n + 1: Next: ans = CStr(n)', 'Dim r As Variant, n As Long: For Each r In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("ModelTables", "ModelTables", "    Set x = wb.Model.ModelTables\n", [
        ("_NewEnum", 'Dim t As Variant, n As Long: For Each t In x: n = n + 1: Next: ans = CStr(n)', 'Dim t As Variant, n As Long: For Each t In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("CalculatedFields", "CalculatedFields", PIVOT_SETUP + "    Set x = pt.CalculatedFields\n", [
        ("_Default", 'pt.CalculatedFields.Add "CF1", "=Sales*2": ans = x(1).Name', 'pt.CalculatedFields.Add "CF1", "=Sales*2": ans = x("CF1").Name'),
        ("_NewEnum", 'pt.CalculatedFields.Add "CF1", "=Sales*2": Dim f As Variant, n As Long: For Each f In x: n = n + 1: Next: ans = CStr(n)', 'Dim f As Variant, n As Long: For Each f In x: n = n + 1: Next: ans = CStr(n)'),
        ("Count", 'ans = CStr(x.Count)', 'pt.CalculatedFields.Add "CF1", "=Sales*2": ans = CStr(x.Count)'),
        ("Item", 'pt.CalculatedFields.Add "CF1", "=Sales*2": ans = x.Item(1).Name', 'pt.CalculatedFields.Add "CF1", "=Sales*2": ans = x.Item("CF1").Name'),
    ]),
    ("CalculatedItems", "CalculatedItems", PIVOT_SETUP + '    Set x = pt.PivotFields("Region").CalculatedItems\n', [
        ("_NewEnum", 'Dim it As Variant, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)', 'Dim it As Variant, n As Long: For Each it In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
    ]),
    ("Windows", "Windows", "    Set x = wb.Windows\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = CStr(x(1).WindowNumber)'),
        ("_NewEnum", 'Dim w As Variant, n As Long: For Each w In x: n = n + 1: Next: ans = CStr(n)', 'Dim w As Variant, t As String: For Each w In x: t = TypeName(w): Next: ans = t'),
        ("Arrange", 'x.Arrange xlArrangeStyleTiled: ans = "OK"', 'x.Arrange xlArrangeStyleHorizontal: ans = "OK"'),
    ]),
]


def build_class_source(cls_name: str, vba_type: str, setup_code: str, cases: list[tuple[str, str, str]]) -> str:
    helpers: list[str] = []
    early_cases: list[str] = []
    late_cases: list[str] = []
    early_calls: list[str] = []
    late_calls: list[str] = []
    extras: list[tuple[str, str]] = []
    if "Dim sh As Shape" in setup_code:
        extras.append(("sh", "Shape"))
    if "Dim pc As PivotCache, pt As PivotTable" in setup_code:
        extras.append(("pt", "PivotTable"))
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
        early_calls.append(f"    out = out & \"{member}=\" & RunOneEarly({idx}, rnd, pngPath) & vbLf")
        late_calls.append(f"    out = out & \"{member}=\" & RunOneLate({idx}, rnd, pngPath) & vbLf")
    return (
        "Option Explicit\n\n"
        + "\n\n".join(helpers)
        + "\n\n"
        + f"Public Function RunOneEarly(ByVal which As Long, ByVal rnd As Long, ByVal pngPath As String) As String\n"
        + f"    Dim wb As Workbook, ws As Worksheet, x As {vba_type}, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + setup_code
        + "    Select Case which\n"
        + "\n".join(early_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneEarly = ans\nEnd Function\n\n"
        + "Public Function RunOneLate(ByVal which As Long, ByVal rnd As Long, ByVal pngPath As String) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, x As Object, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + setup_code
        + "    Select Case which\n"
        + "\n".join(late_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneLate = ans\nEnd Function\n\n"
        + "Public Function RunEarly(ByVal rnd As Long, ByVal pngPath As String) As String\n"
        + "    Dim out As String\n"
        + "\n".join(early_calls)
        + "\n    RunEarly = out\nEnd Function\n\n"
        + "Public Function RunLate(ByVal rnd As Long, ByVal pngPath As String) As String\n"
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
        png_file = Path(tmp) / "pixel.png"
        png_file.write_bytes(make_1x1_png())
        png_path = str(png_file)

        sources: dict[str, str] = {}
        supported_cases: dict[str, list[tuple[str, str, str]]] = {}
        predicted: dict[str, dict[str, dict[str, str]]] = {}

        app = ExcelApplication(sandbox=False)
        app.add_workbook()
        total_rows = 0
        skipped = 0
        for cls_name, vba_type, setup_code, cases in SPECS:
            src = build_class_source(cls_name, vba_type, setup_code, cases)
            mod = f"B10Verify_{cls_name}"
            app.add_module(src, name=mod)
            kept: list[tuple[str, str, str]] = []
            cls_pred: dict[str, dict[str, str]] = {}
            for idx, (m, r1, r2) in enumerate(cases):
                try:
                    cls_pred[m] = {
                        "r1_early": str(app.run(f"{mod}.RunOneEarly", idx, 1, png_path)),
                        "r1_late": str(app.run(f"{mod}.RunOneLate", idx, 1, png_path)),
                        "r2_early": str(app.run(f"{mod}.RunOneEarly", idx, 2, png_path)),
                        "r2_late": str(app.run(f"{mod}.RunOneLate", idx, 2, png_path)),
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
