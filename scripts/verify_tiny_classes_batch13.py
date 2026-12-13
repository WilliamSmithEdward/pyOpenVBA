"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL 1- to 6-member classes across 42 Excel/Office
classes (chart bars/lines, collections, gradients, icon sets, pivot collections,
styles, headers/footers, allow-edit ranges, and shape sub-objects).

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

OUT = ROOT / "tests/fixtures/tiny_classes_verify_batch13.json"


def make_1x1_png() -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    raw = zlib.compress(b"\x00\xff\x00\x00")
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", raw) + chunk(b"IEND", b"")


LINE2_CHART = (
    '    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "S1": ws.Range("C1").Value = "S2"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10: ws.Range("C2").Value = 15\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 25: ws.Range("C3").Value = 18\n'
    '    ws.Shapes.AddChart xlLine, 100, 10, 320, 220\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:C3")\n'
    '    co.Chart.HasLegend = True\n'
    '    co.Chart.ChartGroups(1).HasUpDownBars = True\n'
    '    co.Chart.ChartGroups(1).HasDropLines = True\n'
    '    co.Chart.ChartGroups(1).HasHiLoLines = True\n'
)

STACKED_CHART = (
    '    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "S1": ws.Range("C1").Value = "S2"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10: ws.Range("C2").Value = 15\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 25: ws.Range("C3").Value = 18\n'
    '    ws.Shapes.AddChart xlColumnStacked, 100, 10, 320, 220\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:C3")\n'
    '    co.Chart.ChartGroups(1).HasSeriesLines = True\n'
)

PIVOT_BASE = (
    '    ws.Range("A1").Value = "Region": ws.Range("B1").Value = "Sales"\n'
    '    ws.Range("A2").Value = "East": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "West": ws.Range("B3").Value = 20\n'
    '    Dim pc As PivotCache, pt As PivotTable\n'
    '    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=ws.Range("A1:B3"))\n'
    '    Set pt = pc.CreatePivotTable(TableDestination:=ws.Range("E1"), TableName:="PT1")\n'
    '    pt.PivotFields("Region").Orientation = xlRowField\n'
    '    pt.AddDataField pt.PivotFields("Sales"), "Sum of Sales", xlSum\n'
    '    pt.PivotFields("Region").PivotFilters.Add2 Type:=xlCaptionEquals, Value1:="East"\n'
)

TABLE_BASE = (
    '    ws.Range("A1").Value = "K": ws.Range("B1").Value = "V"\n'
    '    ws.Range("A2").Value = "A": ws.Range("B2").Value = 1\n'
    '    ws.ListObjects.Add xlSrcRange, ws.Range("A1:B2"), , xlYes\n'
)

DEL_NAME_SEL = [
    ("Delete", 'x.Delete: ans = "OK"', 'x.Delete: ans = "OK2"'),
    ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
    ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
]

SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("DownBars", "DownBars", LINE2_CHART + "    Set x = co.Chart.ChartGroups(1).DownBars\n", DEL_NAME_SEL),
    ("UpBars", "UpBars", LINE2_CHART + "    Set x = co.Chart.ChartGroups(1).UpBars\n", DEL_NAME_SEL),
    ("DropLines", "DropLines", LINE2_CHART + "    Set x = co.Chart.ChartGroups(1).DropLines\n", DEL_NAME_SEL),
    ("HiLoLines", "HiLoLines", LINE2_CHART + "    Set x = co.Chart.ChartGroups(1).HiLoLines\n", DEL_NAME_SEL),
    ("SeriesLines", "SeriesLines", STACKED_CHART + "    Set x = co.Chart.ChartGroups(1).SeriesLines\n", DEL_NAME_SEL),
    ("ChartGroups", "ChartGroups", LINE2_CHART + "    Set x = co.Chart.ChartGroups\n", [
        ("_NewEnum", 'Dim g As Variant, n As Long: For Each g In x: n = n + 1: Next: ans = CStr(n)', 'Dim g As Variant, t As String: For Each g In x: t = TypeName(g): Next: ans = t'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = CStr(x.Item(1).Index)'),
    ]),
    ("Gridlines", "Gridlines", LINE2_CHART + "    Set x = co.Chart.Axes(xlValue).MajorGridlines\n", [
        ("Border", 'ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
    ]),
    ("LegendEntries", "LegendEntries", LINE2_CHART + "    Set x = co.Chart.Legend.LegendEntries\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = CStr(x(2).Index)'),
        ("_NewEnum", 'Dim e As Variant, n As Long: For Each e In x: n = n + 1: Next: ans = CStr(n)', 'Dim e As Variant, t As String: For Each e In x: t = TypeName(e): Next: ans = t'),
    ]),
    ("Axes", "Axes", LINE2_CHART + "    Set x = co.Chart.Axes\n", [
        ("_NewEnum", 'Dim a As Variant, n As Long: For Each a In x: n = n + 1: Next: ans = CStr(n)', 'Dim a As Variant, t As String: For Each a In x: t = TypeName(a): Next: ans = t'),
    ]),
    ("ConnectorFormat", "ConnectorFormat", '    Dim sh As Shape: Set sh = ws.Shapes.AddConnector(msoConnectorStraight, 10, 10, 80, 80)\n    Set x = sh.ConnectorFormat\n', [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is sh)'),
    ]),
    ("Crop", "Object", '    Dim sh As Shape: Set sh = ws.Shapes.AddPicture(pngPath, msoFalse, msoTrue, 10, 10, 50, 50)\n    Set x = sh.PictureFormat.Crop\n', [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
    ]),
    ("CustomProperties", "CustomProperties", '    ws.CustomProperties.Add "K1", "V1"\n    Set x = ws.CustomProperties\n', [
        ("_Default", 'ans = x(1).Name', 'ans = CStr(x(1).Value)'),
        ("_NewEnum", 'Dim p As Variant, n As Long: For Each p In x: n = n + 1: Next: ans = CStr(n)', 'Dim p As Variant, t As String: For Each p In x: t = TypeName(p): Next: ans = t'),
    ]),
    ("DataBarBorder", "DataBarBorder", '    Dim db As Databar: Set db = ws.Range("A1:A5").FormatConditions.AddDatabar\n    Set x = db.BarBorder\n', [
        ("Color", 'x.Type = xlDataBarBorderSolid: x.Color.Color = RGB(10, 20, 30): ans = CStr(x.Color.Color)', 'ans = TypeName(x.Color)'),
        ("Type", 'ans = CStr(x.Type)', 'x.Type = xlDataBarBorderNone: ans = CStr(x.Type)'),
    ]),
    ("IconCriteria", "IconCriteria", '    Dim ic As IconSetCondition: Set ic = ws.Range("A1:A5").FormatConditions.AddIconSetCondition\n    Set x = ic.IconCriteria\n', [
        ("_Default", 'ans = CStr(x(2).Index)', 'ans = CStr(x(3).Index)'),
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, t As String: For Each c In x: t = TypeName(c): Next: ans = t'),
    ]),
    ("IconSets", "IconSets", "    Set x = wb.IconSets\n", [
        ("_Default", 'ans = TypeName(x(xl3Arrows))', 'ans = CStr(x(xl3Arrows).ID)'),
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Exit For: Next: ans = t'),
    ]),
    ("LinearGradient", "LinearGradient", '    ws.Range("A1").Interior.Pattern = xlPatternLinearGradient\n    Set x = ws.Range("A1").Interior.Gradient\n', [
        ("ColorStops", 'ans = TypeName(x.ColorStops) & "|" & x.ColorStops.Count', 'ans = TypeName(x.ColorStops(1))'),
        ("Degree", 'ans = CStr(x.Degree)', 'x.Degree = 45: ans = CStr(x.Degree)'),
    ]),
    ("ListObjects", "ListObjects", TABLE_BASE + "    Set x = ws.ListObjects\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Name'),
        ("_NewEnum", 'Dim lo As Variant, n As Long: For Each lo In x: n = n + 1: Next: ans = CStr(n)', 'Dim lo As Variant, t As String: For Each lo In x: t = TypeName(lo): Next: ans = t'),
    ]),
    ("PivotCaches", "PivotCaches", PIVOT_BASE + "    Set x = wb.PivotCaches\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = CStr(x(1).Index)'),
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, t As String: For Each c In x: t = TypeName(c): Next: ans = t'),
    ]),
    ("PivotTables", "PivotTables", PIVOT_BASE + "    Set x = ws.PivotTables\n", [
        ("_NewEnum", 'Dim t As Variant, n As Long: For Each t In x: n = n + 1: Next: ans = CStr(n)', 'Dim t As Variant, nm As String: For Each t In x: nm = t.Name: Next: ans = nm'),
    ]),
    ("PivotItemList", "PivotItemList", PIVOT_BASE + "    Set x = pt.DataBodyRange.Cells(1, 1).PivotCell.RowItems\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(1).Name'),
        ("_NewEnum", 'Dim it As Variant, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)', 'Dim it As Variant, t As String: For Each it In x: t = TypeName(it): Next: ans = t'),
    ]),
    ("PivotAxis", "PivotAxis", PIVOT_BASE + "    Set x = pt.PivotRowAxis\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is pt)'),
    ]),
    ("SheetViews", "SheetViews", "    Set x = wb.Windows(1).SheetViews\n", [
        ("_NewEnum", 'Dim v As Variant, n As Long: For Each v In x: n = n + 1: Next: ans = CStr(n)', 'Dim v As Variant, t As String: For Each v In x: t = TypeName(v): Next: ans = t'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
    ]),
    ("TableStyle", "TableStyle", '    Set x = wb.TableStyles("TableStyleMedium2")\n', [
        ("_Default", 'ans = CStr(x)', 'ans = TypeName(x.[_Default])'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
    ]),
    ("AllowEditRange", "AllowEditRange", '    Set x = ws.Protection.AllowEditRanges.Add("R1", ws.Range("A1"))\n', [
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
    ]),
    ("AllowEditRanges", "AllowEditRanges", "    Set x = ws.Protection.AllowEditRanges\n", [
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
    ]),
    ("ColorFormat", "ColorFormat", '    Dim sh As Shape: Set sh = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 50, 50)\n    Set x = sh.Fill.ForeColor\n', [
        ("Type", 'ans = CStr(x.Type)', 'ans = TypeName(x.Type)'),
    ]),
    ("ColorScaleCriteria", "ColorScaleCriteria", '    Dim cs As ColorScale: Set cs = ws.Range("A1:A5").FormatConditions.AddColorScale(2)\n    Set x = cs.ColorScaleCriteria\n', [
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, t As String: For Each c In x: t = TypeName(c): Next: ans = t'),
    ]),
    ("ColorScaleCriterion", "ColorScaleCriterion", '    Dim cs As ColorScale: Set cs = ws.Range("A1:A5").FormatConditions.AddColorScale(2)\n    Set x = cs.ColorScaleCriteria(1)\n', [
        ("Index", 'ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
    ]),
    ("ColorStop", "ColorStop", '    ws.Range("A1").Interior.Pattern = xlPatternLinearGradient\n    ws.Range("A1").Interior.Gradient.ColorStops.Add 0.5\n    Set x = ws.Range("A1").Interior.Gradient.ColorStops(2)\n', [
        ("Delete", 'x.Delete: ans = CStr(ws.Range("A1").Interior.Gradient.ColorStops.Count)', 'x.Delete: ans = "OK"'),
    ]),
    ("FillFormat", "FillFormat", '    Dim sh As Shape: Set sh = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 50, 50)\n    sh.Fill.OneColorGradient msoGradientHorizontal, 1, 0.5\n    Set x = sh.Fill\n', [
        ("GradientStops", 'ans = TypeName(x.GradientStops) & "|" & x.GradientStops.Count', 'ans = CStr(x.GradientStops.Count)'),
    ]),
    ("HeaderFooter", "HeaderFooter", "    Set x = ws.PageSetup.FirstPage.CenterHeader\n", [
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
    ]),
    ("Page", "Page", "    Set x = ws.PageSetup.FirstPage\n", [
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
    ]),
    ("Panes", "Panes", "    Set x = wb.Windows(1).Panes\n", [
        ("_NewEnum", 'Dim p As Variant, n As Long: For Each p In x: n = n + 1: Next: ans = CStr(n)', 'Dim p As Variant, t As String: For Each p In x: t = TypeName(p): Next: ans = t'),
    ]),
    ("PivotFields", "PivotFields", PIVOT_BASE + "    Set x = pt.PivotFields\n", [
        ("_NewEnum", 'Dim f As Variant, n As Long: For Each f In x: n = n + 1: Next: ans = CStr(n)', 'Dim f As Variant, t As String: For Each f In x: t = TypeName(f): Exit For: Next: ans = t'),
    ]),
    ("PivotFilters", "PivotFilters", PIVOT_BASE + '    Set x = pt.PivotFields("Region").PivotFilters\n', [
        ("_NewEnum", 'Dim f As Variant, n As Long: For Each f In x: n = n + 1: Next: ans = CStr(n)', 'Dim f As Variant, t As String: For Each f In x: t = TypeName(f): Next: ans = t'),
    ]),
    ("PivotItems", "PivotItems", PIVOT_BASE + '    Set x = pt.PivotFields("Region").PivotItems\n', [
        ("_NewEnum", 'Dim it As Variant, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)', 'Dim it As Variant, t As String: For Each it In x: t = TypeName(it): Next: ans = t'),
    ]),
    ("Styles", "Styles", "    Set x = wb.Styles\n", [
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n > 0)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Exit For: Next: ans = t'),
    ]),
    ("TableStyles", "TableStyles", "    Set x = wb.TableStyles\n", [
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n > 0)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Exit For: Next: ans = t'),
    ]),
    ("UniqueValues", "UniqueValues", '    Set x = ws.Range("A1:A5").FormatConditions.AddUniqueValues\n', [
        ("CalcFor", 'ans = CStr(x.CalcFor)', 'ans = TypeName(x.CalcFor)'),
    ]),
    ("SmartDocument", "Object", "    Set x = wb.SmartDocument\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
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
            mod = f"B13Verify_{cls_name}"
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
