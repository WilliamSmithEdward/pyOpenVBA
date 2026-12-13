"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL tail classes across 36 Excel/Office classes.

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

OUT = ROOT / "tests/fixtures/tail_verify_batch12.json"

SHAPE_BASE = (
    '    Dim sh As Shape\n'
    '    Set sh = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 100, 50)\n'
    '    sh.TextFrame2.TextRange.Text = "Hello"\n'
)

CHART_BASE = (
    '    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "S1"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 25\n'
    '    ws.Shapes.AddChart xlColumnClustered, 100, 10, 300, 200\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:B3")\n'
)

FREEFORM_BASE = (
    '    Dim fb As FreeformBuilder\n'
    '    Set fb = ws.Shapes.BuildFreeform(msoEditingCorner, 10, 10)\n'
    '    fb.AddNodes msoSegmentLine, msoEditingAuto, 60, 10\n'
    '    fb.AddNodes msoSegmentLine, msoEditingAuto, 60, 60\n'
)

APP_CREATOR_PARENT = [
    ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
    ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
    ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
]

SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("Range", "Range", '    ws.Range("A1").Value = "Alpha": ws.Range("A2").Value = 10: ws.Range("B1").Value = "Beta": ws.Range("B2").Value = 20\n    Set x = ws.Range("A1:B2")\n', [
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, s As String: For Each c In x: s = s & CStr(c.Value) & ",": Next: ans = s'),
        ("BorderAround", 'x.BorderAround LineStyle:=xlContinuous: ans = CStr(x.Borders(xlEdgeTop).LineStyle)', 'x.BorderAround LineStyle:=xlDash, Weight:=xlThin: ans = CStr(x.Borders(xlEdgeBottom).LineStyle)'),
        ("CalculateRowMajorOrder", 'ws.Range("C1").Formula = "=A2+B2": ws.Range("C1").CalculateRowMajorOrder: ans = CStr(ws.Range("C1").Value)', 'ws.Range("C1").Formula = "=B2-A2": ws.Range("C1").CalculateRowMajorOrder: ans = CStr(ws.Range("C1").Value)'),
        ("CreateNames", 'x.CreateNames Top:=True, Left:=False, Bottom:=False, Right:=False: ans = CStr(wb.Names.Count)', 'x.CreateNames Top:=True: ans = wb.Names("Alpha").RefersTo'),
        ("ListNames", 'wb.Names.Add "MyVal", "=42": ws.Range("D1").ListNames: ans = CStr(ws.Range("D1").Value)', 'wb.Names.Add "MyVal", "=99": ws.Range("E1").ListNames: ans = CStr(ws.Range("E1").Value)'),
        ("Name", 'x.Name = "Box1": ans = x.Name.Name', 'ws.Range("C3").Name = "CellC3": ans = ws.Range("C3").Name.Name'),
        ("ShowDependents", 'ws.Range("C1").Formula = "=A2*2": ws.Range("A2").ShowDependents: ans = "OK"', 'ws.Range("A2").ShowDependents Remove:=True: ans = "OK"'),
        ("ShowPrecedents", 'ws.Range("C1").Formula = "=A2*2": ws.Range("C1").ShowPrecedents: ans = "OK"', 'ws.Range("C1").ShowPrecedents Remove:=True: ans = "OK"'),
    ]),
    ("Chart", "Chart", CHART_BASE + "    Set x = co.Chart\n", [
        ("BackWall", 'ans = TypeName(x.BackWall)', 'ans = CStr(x.BackWall.Creator)'),
        ("Floor", 'ans = TypeName(x.Floor)', 'ans = CStr(x.Floor.Creator)'),
        ("SideWall", 'ans = TypeName(x.SideWall)', 'ans = CStr(x.SideWall.Creator)'),
        ("Walls", 'ans = TypeName(x.Walls)', 'ans = CStr(x.Walls.Creator)'),
    ]),
    ("TickLabels", "TickLabels", CHART_BASE + "    Set x = co.Chart.Axes(xlValue).TickLabels\n", [
        ("Delete", 'x.Delete: ans = "OK"', 'x.Delete: ans = "OK2"'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
        ("Format", 'ans = TypeName(x.Format)', 'ans = TypeName(x.Format.Fill)'),
        ("Select", 'x.Select: ans = "OK"', 'x.Select: ans = TypeName(Selection)'),
    ]),
    ("ColorStops", "ColorStops", '    ws.Range("A1").Interior.Pattern = xlPatternLinearGradient\n    Set x = ws.Range("A1").Interior.Gradient.ColorStops\n', [
        ("_Default", 'ans = TypeName(x(1))', 'ans = CStr(x(1).Position)'),
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, t As String: For Each c In x: t = TypeName(c): Next: ans = t'),
        ("Add", 'x.Add 0.5: ans = CStr(x.Count)', 'Dim cs As ColorStop: Set cs = x.Add(0.25): ans = CStr(cs.Position)'),
        ("Clear", 'x.Clear: ans = CStr(x.Count)', 'x.Add 0.5: x.Clear: ans = CStr(x.Count)'),
    ]),
    ("Connections", "Connections", "    Set x = wb.Connections\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = TypeName(x("none"))'),
        ("_NewEnum", 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = CStr(n)', 'Dim c As Variant, n As Long: For Each c In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Item", 'ans = TypeName(x.Item(1))', 'ans = TypeName(x.Item("none"))'),
    ]),
    ("Errors", "Errors", '    Set x = ws.Range("A1").Errors\n', [
        ("_Default", 'ans = TypeName(x(xlEvaluateToError))', 'ans = CStr(x(xlEvaluateToError).Value)'),
        ("Item", 'ans = TypeName(x.Item(xlEvaluateToError))', 'ans = CStr(x.Item(xlNumberAsText).Value)'),
    ]),
    ("FreeformBuilder", "FreeformBuilder", FREEFORM_BASE + "    Set x = fb\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("ConvertToShape", 'Dim s As Shape: Set s = x.ConvertToShape: ans = TypeName(s) & "|" & ws.Shapes.Count', 'x.ConvertToShape: ans = CStr(ws.Shapes.Count)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is ws)'),
    ]),
    ("GlowFormat", "Object", SHAPE_BASE + "    Set x = sh.Glow\n", [
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Color", 'ans = TypeName(x.Color)', 'x.Radius = 5: x.Color.RGB = RGB(255, 0, 0): ans = CStr(x.Color.RGB)'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("NegativeBarFormat", "NegativeBarFormat", '    Dim db As Databar\n    Set db = ws.Range("A1:A5").FormatConditions.AddDatabar\n    Set x = db.NegativeBarFormat\n', [
        ("BorderColor", 'ans = TypeName(x.BorderColor)', 'x.BorderColorType = xlDataBarColor: x.BorderColor.Color = RGB(255, 0, 0): ans = CStr(x.BorderColor.Color)'),
        ("BorderColorType", 'ans = CStr(x.BorderColorType)', 'x.BorderColorType = xlDataBarSameAsPositive: ans = CStr(x.BorderColorType)'),
        ("Color", 'ans = TypeName(x.Color)', 'x.ColorType = xlDataBarColor: x.Color.Color = RGB(0, 128, 0): ans = CStr(x.Color.Color)'),
        ("ColorType", 'ans = CStr(x.ColorType)', 'x.ColorType = xlDataBarSameAsPositive: ans = CStr(x.ColorType)'),
    ]),
    ("Queries", "Object", "    Set x = wb.Queries\n", [
        ("_NewEnum", 'Dim q As Variant, n As Long: For Each q In x: n = n + 1: Next: ans = CStr(n)', 'Dim q As Variant, n As Long: For Each q In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
    ]),
    ("ShapeNodes", "ShapeNodes", FREEFORM_BASE + "    Dim fsh As Shape: Set fsh = fb.ConvertToShape\n    Set x = fsh.Nodes\n", [
        ("_NewEnum", 'Dim nd As Variant, n As Long: For Each nd In x: n = n + 1: Next: ans = CStr(n)', 'Dim nd As Variant, t As String: For Each nd In x: t = TypeName(nd): Next: ans = t'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("ShapeNode", "ShapeNode", FREEFORM_BASE + "    Dim fsh As Shape: Set fsh = fb.ConvertToShape\n    Set x = fsh.Nodes(1)\n", APP_CREATOR_PARENT),
    ("TextRange2", "Object", SHAPE_BASE + "    Set x = sh.TextFrame2.TextRange\n", [
        ("_NewEnum", 'Dim r As Variant, n As Long: For Each r In x: n = n + 1: Next: ans = CStr(n >= 1)', 'Dim r As Variant, t As String: For Each r In x: t = TypeName(r): Exit For: Next: ans = t'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("ParagraphFormat", 'ans = TypeName(x.ParagraphFormat)', 'ans = TypeName(x.ParagraphFormat.Alignment)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = TypeName(x.Parent)'),
    ]),
    ("XmlNamespaces", "XmlNamespaces", "    Set x = wb.XmlNamespaces\n", [
        ("_NewEnum", 'Dim ns As Variant, n As Long: For Each ns In x: n = n + 1: Next: ans = CStr(n)', 'Dim ns As Variant, n As Long: For Each ns In x: n = n + 1: Next: ans = TypeName(n)'),
        ("Application", 'ans = TypeName(x.Application)', 'ans = x.Application.Name'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Parent", 'ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is wb)'),
    ]),
    ("Adjustments", "Adjustments", SHAPE_BASE + "    Set x = sh.Adjustments\n", APP_CREATOR_PARENT),
    ("Areas", "Areas", '    Dim u As Range: Set u = Application.Union(ws.Range("A1:A2"), ws.Range("C1:C2"))\n    Set x = u.Areas\n', [
        ("_Default", 'ans = x(1).Address(False, False)', 'ans = x(2).Address(False, False)'),
        ("_NewEnum", 'Dim a As Variant, n As Long: For Each a In x: n = n + 1: Next: ans = CStr(n)', 'Dim a As Variant, s As String: For Each a In x: s = s & a.Address(False, False) & "|": Next: ans = s'),
        ("Item", 'ans = x.Item(1).Address(False, False)', 'ans = x.Item(2).Address(False, False)'),
    ]),
    ("Characters", "Characters", '    ws.Range("A1").Value = "Hello World"\n    Set x = ws.Range("A1").Characters(1, 5)\n', [
        ("Count", 'ans = CStr(x.Count)', 'ans = TypeName(x.Count)'),
        ("Font", 'ans = TypeName(x.Font)', 'x.Font.Bold = True: ans = CStr(x.Font.Bold)'),
    ]),
    ("ConditionValue", "ConditionValue", '    Dim db As Databar\n    Set db = ws.Range("A1:A5").FormatConditions.AddDatabar\n    Set x = db.MinPoint\n', [
        ("Modify", 'x.Modify xlConditionValueNumber, 5: ans = CStr(x.Type) & "|" & CStr(x.Value)', 'x.Modify xlConditionValueLowestValue: ans = CStr(x.Type)'),
        ("Type", 'ans = CStr(x.Type)', 'ans = TypeName(x.Type)'),
        ("Value", 'x.Modify xlConditionValueNumber, 10: ans = CStr(x.Value)', 'x.Modify xlConditionValuePercent, 25: ans = CStr(x.Value)'),
    ]),
    ("ControlFormat", "ControlFormat", '    Dim sh As Shape\n    Set sh = ws.Shapes.AddFormControl(xlButtonControl, 10, 10, 60, 20)\n    Set x = sh.ControlFormat\n', APP_CREATOR_PARENT),
    ("CustomProperty", "CustomProperty", '    Set x = ws.CustomProperties.Add("K1", "V1")\n', [
        ("_Default", 'ans = CStr(x)', 'ans = TypeName(x.[_Default])'),
        ("Delete", 'x.Delete: ans = CStr(ws.CustomProperties.Count)', 'x.Delete: ans = "OK"'),
        ("Value", 'ans = CStr(x.Value)', 'x.Value = "V2": ans = CStr(x.Value)'),
    ]),
    ("Dialog", "Dialog", "    Set x = Application.Dialogs(xlDialogOpen)\n", APP_CREATOR_PARENT),
    ("FormatConditions", "FormatConditions", '    ws.Range("A1:A5").FormatConditions.Add xlCellValue, xlGreater, 10\n    Set x = ws.Range("A1:A5").FormatConditions\n', [
        ("_Default", 'ans = TypeName(x(1))', 'ans = CStr(x(1).Type)'),
        ("_NewEnum", 'Dim fc As Variant, n As Long: For Each fc In x: n = n + 1: Next: ans = CStr(n)', 'Dim fc As Variant, t As String: For Each fc In x: t = TypeName(fc): Next: ans = t'),
        ("AddColorScale", 'Dim cs As ColorScale: Set cs = x.AddColorScale(2): ans = TypeName(cs) & "|" & x.Count', 'x.AddColorScale 3: ans = CStr(x.Count)'),
    ]),
    ("GradientStop", "Object", SHAPE_BASE + "    sh.Fill.OneColorGradient msoGradientHorizontal, 1, 0.5\n    Set x = sh.Fill.GradientStops(1)\n", [
        ("Color", 'ans = TypeName(x.Color)', 'x.Color.RGB = RGB(10, 20, 30): ans = CStr(x.Color.RGB)'),
        ("Position", 'ans = TypeName(x.Position)', 'x.Position = 0.25: ans = CStr(x.Position)'),
        ("Transparency", 'ans = TypeName(x.Transparency)', 'x.Transparency = 0.5: ans = CStr(x.Transparency)'),
    ]),
    ("GroupShapes", "GroupShapes", '    Dim s1 As Shape, s2 As Shape, g As Shape\n    Set s1 = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 40, 40)\n    Set s2 = ws.Shapes.AddShape(msoShapeOval, 60, 10, 40, 40)\n    Set g = ws.Shapes.Range(Array(s1.Name, s2.Name)).Group\n    Set x = g.GroupItems\n', [
        ("_Default", 'ans = TypeName(x(1))', 'ans = x(2).Name'),
        ("_NewEnum", 'Dim s As Variant, n As Long: For Each s In x: n = n + 1: Next: ans = CStr(n)', 'Dim s As Variant, t As String: For Each s In x: t = TypeName(s): Next: ans = t'),
        ("Range", 'ans = TypeName(x.Range(1)) & "|" & x.Range(1).Count', 'ans = CStr(x.Range(Array(1, 2)).Count)'),
    ]),
    ("IconSet", "IconSet", "    Set x = wb.IconSets(xl3Arrows)\n", [
        ("_Default", 'ans = TypeName(x(1))', 'ans = CStr(x(1).Index)'),
        ("_NewEnum", 'Dim ic As Variant, n As Long: For Each ic In x: n = n + 1: Next: ans = CStr(n)', 'Dim ic As Variant, t As String: For Each ic In x: t = TypeName(ic): Next: ans = t'),
        ("ID", 'ans = CStr(x.ID)', 'ans = CStr(x.ID = xl3Arrows)'),
    ]),
    ("ReflectionFormat", "Object", SHAPE_BASE + "    Set x = sh.Reflection\n", APP_CREATOR_PARENT),
    ("ShadowFormat", "Object", SHAPE_BASE + "    Set x = sh.Shadow\n", APP_CREATOR_PARENT),
    ("SoftEdgeFormat", "Object", SHAPE_BASE + "    Set x = sh.SoftEdge\n", APP_CREATOR_PARENT),
    ("ThreeDFormat", "Object", SHAPE_BASE + "    Set x = sh.ThreeD\n", APP_CREATOR_PARENT),
    ("ThemeEffectScheme", "Object", "    Set x = wb.Theme.ThemeEffectScheme\n", APP_CREATOR_PARENT),
    ("ThemeFont", "Object", "    Set x = wb.Theme.ThemeFontScheme.MajorFont(msoThemeLatin)\n", APP_CREATOR_PARENT),
    ("UserAccess", "UserAccess", '    Dim r As AllowEditRange: Set r = ws.Protection.AllowEditRanges.Add("E1", ws.Range("A1"))\n    Set x = r.Users.Add("Everyone", True)\n', [
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("Delete", 'x.Delete: ans = CStr(ws.Protection.AllowEditRanges(1).Users.Count)', 'x.Delete: ans = "OK"'),
        ("Name", 'ans = x.Name', 'ans = TypeName(x.Name)'),
    ]),
    ("UserAccessList", "UserAccessList", '    Dim r As AllowEditRange: Set r = ws.Protection.AllowEditRanges.Add("E1", ws.Range("A1"))\n    r.Users.Add "Everyone", True\n    Set x = r.Users\n', [
        ("_NewEnum", 'Dim u As Variant, n As Long: For Each u In x: n = n + 1: Next: ans = CStr(n)', 'Dim u As Variant, t As String: For Each u In x: t = TypeName(u): Next: ans = t'),
        ("Creator", 'ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
        ("DeleteAll", 'x.DeleteAll: ans = CStr(x.Count)', 'x.DeleteAll: ans = "OK"'),
    ]),
    ("Workbooks", "Workbooks", "    Set x = Application.Workbooks\n", [
        ("_Default", 'ans = TypeName(x(wb.Name))', 'ans = CStr(x(wb.Name) Is wb)'),
        ("_NewEnum", 'Dim b As Variant, n As Long: For Each b In x: n = n + 1: Next: ans = CStr(n >= 1)', 'Dim b As Variant, t As String: For Each b In x: t = TypeName(b): Exit For: Next: ans = t'),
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
        mod = f"B12Verify_{cls_name}"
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
