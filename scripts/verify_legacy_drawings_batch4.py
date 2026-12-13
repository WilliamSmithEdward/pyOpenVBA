"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for 337 zero-gap PARTIAL legacy control and drawing members across
10 classes: Button, CheckBox, OptionButton, DropDown, ListBox, Arc, Oval,
Rectangle, TextBox, Line.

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

OUT = ROOT / "tests/fixtures/legacy_drawings_verify_batch4.json"

# (class_name, collection_expr, members)
CLASSES: list[tuple[str, str, list[str]]] = [
    ("Button", "ws.Buttons.Add(10, 10, 80, 25)", [
        "Accelerator", "Application", "BottomRightCell", "BringToFront", "Characters",
        "Copy", "CopyPicture", "Creator", "Cut", "Delete", "Enabled", "Font", "Height",
        "Index", "Left", "Locked", "LockedText", "Name", "OnAction", "Parent",
        "Placement", "PrintObject", "Select", "SendToBack", "ShapeRange", "Top",
        "TopLeftCell", "Visible", "Width", "ZOrder",
    ]),
    ("CheckBox", "ws.CheckBoxes.Add(10, 10, 80, 25)", [
        "_Default", "Accelerator", "Application", "BottomRightCell", "BringToFront",
        "Caption", "Characters", "Copy", "CopyPicture", "Creator", "Cut", "Delete",
        "Enabled", "Height", "Index", "Left", "LinkedCell", "Locked", "LockedText",
        "Name", "OnAction", "Parent", "Placement", "PrintObject", "Select", "SendToBack",
        "ShapeRange", "Text", "Top", "TopLeftCell", "Value", "Visible", "Width", "ZOrder",
    ]),
    ("OptionButton", "ws.OptionButtons.Add(10, 10, 80, 25)", [
        "_Default", "Accelerator", "Application", "BottomRightCell", "BringToFront",
        "Caption", "Characters", "Copy", "CopyPicture", "Creator", "Cut", "Delete",
        "Enabled", "Height", "Index", "Left", "LinkedCell", "Locked", "LockedText",
        "Name", "OnAction", "Parent", "Placement", "PrintObject", "Select", "SendToBack",
        "ShapeRange", "Text", "Top", "TopLeftCell", "Value", "Visible", "Width", "ZOrder",
    ]),
    ("DropDown", "ws.DropDowns.Add(10, 10, 80, 25)", [
        "_Default", "AddItem", "Application", "BottomRightCell", "BringToFront",
        "Caption", "Characters", "Copy", "CopyPicture", "Creator", "Cut", "Delete",
        "DropDownLines", "Enabled", "Height", "Index", "Left", "LinkedCell", "List",
        "ListCount", "ListFillRange", "ListIndex", "Locked", "Name", "OnAction",
        "Parent", "Placement", "PrintObject", "RemoveAllItems", "RemoveItem", "Select",
        "Selected", "SendToBack", "ShapeRange", "Text", "Top", "TopLeftCell", "Value",
        "Visible", "Width", "ZOrder",
    ]),
    ("ListBox", "ws.ListBoxes.Add(10, 10, 80, 60)", [
        "_Default", "AddItem", "Application", "BottomRightCell", "BringToFront",
        "Caption", "Copy", "CopyPicture", "Creator", "Cut", "Delete", "Enabled",
        "Height", "Index", "Left", "LinkedCell", "List", "ListCount", "ListFillRange",
        "ListIndex", "Locked", "MultiSelect", "Name", "OnAction", "Parent", "Placement",
        "PrintObject", "RemoveAllItems", "RemoveItem", "Select", "Selected",
        "SendToBack", "ShapeRange", "Text", "Top", "TopLeftCell", "Value", "Visible",
        "Width", "ZOrder",
    ]),
    ("Arc", "ws.Arcs.Add(10, 10, 80, 60)", [
        "AddIndent", "Application", "AutoScaleFont", "Border", "BottomRightCell",
        "BringToFront", "Characters", "Copy", "CopyPicture", "Cut", "Delete", "Enabled",
        "Height", "HorizontalAlignment", "Index", "Interior", "Left", "Locked", "Name",
        "OnAction", "Parent", "Placement", "PrintObject", "ReadingOrder", "Select",
        "SendToBack", "ShapeRange", "Top", "TopLeftCell", "VerticalAlignment",
        "Visible", "Width", "ZOrder",
    ]),
    ("Oval", "ws.Ovals.Add(10, 10, 80, 60)", [
        "AddIndent", "Application", "AutoScaleFont", "Border", "BottomRightCell",
        "BringToFront", "Characters", "Copy", "CopyPicture", "Cut", "Delete", "Enabled",
        "Height", "HorizontalAlignment", "Index", "Interior", "Left", "Locked", "Name",
        "OnAction", "Parent", "Placement", "PrintObject", "ReadingOrder", "Select",
        "SendToBack", "ShapeRange", "Top", "TopLeftCell", "VerticalAlignment",
        "Visible", "Width", "ZOrder",
    ]),
    ("Rectangle", "ws.Rectangles.Add(10, 10, 80, 60)", [
        "AddIndent", "Application", "AutoScaleFont", "Border", "BottomRightCell",
        "BringToFront", "Characters", "Copy", "CopyPicture", "Cut", "Delete", "Enabled",
        "Height", "HorizontalAlignment", "Index", "Interior", "Left", "Locked", "Name",
        "OnAction", "Parent", "Placement", "PrintObject", "ReadingOrder", "Select",
        "SendToBack", "ShapeRange", "Top", "TopLeftCell", "VerticalAlignment",
        "Visible", "Width", "ZOrder",
    ]),
    ("TextBox", "ws.TextBoxes.Add(10, 10, 80, 60)", [
        "AddIndent", "Application", "AutoScaleFont", "Border", "BottomRightCell",
        "BringToFront", "Characters", "Copy", "CopyPicture", "Cut", "Delete", "Enabled",
        "Height", "HorizontalAlignment", "Index", "Interior", "Left", "Locked", "Name",
        "OnAction", "Parent", "Placement", "PrintObject", "ReadingOrder", "Select",
        "SendToBack", "ShapeRange", "Top", "TopLeftCell", "VerticalAlignment",
        "Visible", "Width", "ZOrder",
    ]),
    ("Line", "ws.Lines.Add(10, 10, 80, 60)", [
        "Application", "Border", "BottomRightCell", "BringToFront", "Copy",
        "CopyPicture", "Cut", "Delete", "Enabled", "Height", "Index", "Left", "Locked",
        "Name", "OnAction", "Parent", "Placement", "PrintObject", "Select", "SendToBack",
        "ShapeRange", "Top", "TopLeftCell", "Visible", "Width", "ZOrder",
    ]),
]

# Member -> (round1_body, round2_body) using `ws` and `x` and `ans`.
PROBES: dict[str, tuple[str, str]] = {
    "_Default": ('ans = CStr(x)', 'ans = TypeName(x.[_Default])'),
    "Accelerator": ('ans = x.Accelerator', 'x.Accelerator = "A": ans = x.Accelerator'),
    "AddIndent": ('ans = CStr(x.AddIndent)', 'x.AddIndent = True: ans = CStr(x.AddIndent)'),
    "AddItem": ('x.AddItem "Alpha": ans = CStr(x.ListCount)', 'x.AddItem "One": x.AddItem "Two": ans = x.List(2)'),
    "Application": ('ans = TypeName(x.Application)', 'ans = x.Application.Name'),
    "AutoScaleFont": ('ans = TypeName(x.AutoScaleFont)', 'x.AutoScaleFont = False: ans = CStr(x.AutoScaleFont)'),
    "Border": ('ans = TypeName(x.Border)', 'ans = TypeName(x.Border.ColorIndex)'),
    "BottomRightCell": ('ans = TypeName(x.BottomRightCell)', 'ans = CStr(x.BottomRightCell.Row >= x.TopLeftCell.Row)'),
    "BringToFront": ('x.BringToFront: ans = "OK"', 'x.BringToFront: ans = CStr(x.ZOrder >= 1)'),
    "Caption": ('ans = TypeName(x.Caption)', 'x.Caption = "Cap1": ans = x.Caption'),
    "Characters": ('ans = TypeName(x.Characters)', 'x.Characters.Text = "Hi": ans = x.Characters.Text'),
    "Copy": ('x.Copy: ans = "OK"', 'x.Copy: ans = CStr(ws.Shapes.Count >= 1)'),
    "CopyPicture": ('x.CopyPicture: ans = "OK"', 'x.CopyPicture xlScreen, xlPicture: ans = "OK"'),
    "Creator": ('ans = CStr(x.Creator)', 'ans = TypeName(x.Creator)'),
    "Cut": ('x.Cut: ans = CStr(ws.Shapes.Count)', 'x.Cut: ans = "OK"'),
    "Delete": ('x.Delete: ans = CStr(ws.Shapes.Count)', 'x.Delete: ans = "OK"'),
    "DropDownLines": ('ans = CStr(x.DropDownLines)', 'x.DropDownLines = 12: ans = CStr(x.DropDownLines)'),
    "Enabled": ('ans = CStr(x.Enabled)', 'x.Enabled = False: ans = CStr(x.Enabled)'),
    "Font": ('ans = TypeName(x.Font)', 'ans = TypeName(x.Font.Name)'),
    "Height": ('ans = CStr(x.Height)', 'x.Height = 45: ans = CStr(x.Height)'),
    "HorizontalAlignment": ('ans = CStr(x.HorizontalAlignment)', 'x.HorizontalAlignment = xlCenter: ans = CStr(x.HorizontalAlignment)'),
    "Index": ('ans = CStr(x.Index)', 'ans = TypeName(x.Index)'),
    "Interior": ('ans = TypeName(x.Interior)', 'ans = TypeName(x.Interior.ColorIndex)'),
    "Left": ('ans = CStr(x.Left)', 'x.Left = 25: ans = CStr(x.Left)'),
    "LinkedCell": ('ans = x.LinkedCell', 'x.LinkedCell = "B2": ans = x.LinkedCell'),
    "List": ('x.AddItem "A": x.AddItem "B": ans = x.List(1)', 'x.AddItem "X": x.AddItem "Y": ans = x.List(2)'),
    "ListCount": ('ans = CStr(x.ListCount)', 'x.AddItem "A": x.AddItem "B": ans = CStr(x.ListCount)'),
    "ListFillRange": ('ans = x.ListFillRange', 'ws.Range("A1").Value = "P": ws.Range("A2").Value = "Q": x.ListFillRange = "A1:A2": ans = CStr(x.ListCount)'),
    "ListIndex": ('ans = CStr(x.ListIndex)', 'x.AddItem "A": x.AddItem "B": x.ListIndex = 2: ans = CStr(x.ListIndex)'),
    "Locked": ('ans = CStr(x.Locked)', 'x.Locked = False: ans = CStr(x.Locked)'),
    "LockedText": ('ans = CStr(x.LockedText)', 'x.LockedText = False: ans = CStr(x.LockedText)'),
    "MultiSelect": ('ans = CStr(x.MultiSelect)', 'x.MultiSelect = xlSimple: ans = CStr(x.MultiSelect)'),
    "Name": ('ans = TypeName(x.Name) & "|" & (Len(x.Name) > 0)', 'x.Name = "MyObj1": ans = x.Name'),
    "OnAction": ('ans = x.OnAction', 'x.OnAction = "MyMacro": ans = x.OnAction'),
    "Parent": ('ans = TypeName(x.Parent)', 'ans = CStr(x.Parent Is ws)'),
    "Placement": ('ans = CStr(x.Placement)', 'x.Placement = xlFreeFloating: ans = CStr(x.Placement)'),
    "PrintObject": ('ans = CStr(x.PrintObject)', 'x.PrintObject = False: ans = CStr(x.PrintObject)'),
    "ReadingOrder": ('ans = CStr(x.ReadingOrder)', 'x.ReadingOrder = xlLTR: ans = CStr(x.ReadingOrder)'),
    "RemoveAllItems": ('x.AddItem "A": x.AddItem "B": x.RemoveAllItems: ans = CStr(x.ListCount)', 'x.RemoveAllItems: ans = CStr(x.ListCount)'),
    "RemoveItem": ('x.AddItem "A": x.AddItem "B": x.RemoveItem 1: ans = x.List(1)', 'x.AddItem "A": x.AddItem "B": x.AddItem "C": x.RemoveItem 2: ans = CStr(x.ListCount)'),
    "Select": ('x.Select: ans = "OK"', 'x.Select: ans = CStr(ws.Shapes.Count)'),
    "Selected": ('x.AddItem "A": x.AddItem "B": ans = CStr(x.Selected(1))', 'x.AddItem "A": x.AddItem "B": x.Selected(2) = True: ans = CStr(x.Selected(2))'),
    "SendToBack": ('x.SendToBack: ans = "OK"', 'x.SendToBack: ans = CStr(x.ZOrder >= 1)'),
    "ShapeRange": ('ans = TypeName(x.ShapeRange)', 'ans = CStr(x.ShapeRange.Count)'),
    "Text": ('ans = TypeName(x.Text)', 'x.Text = "Txt1": ans = x.Text'),
    "Top": ('ans = CStr(x.Top)', 'x.Top = 30: ans = CStr(x.Top)'),
    "TopLeftCell": ('ans = TypeName(x.TopLeftCell)', 'ans = CStr(x.TopLeftCell.Row >= 1 And x.TopLeftCell.Column >= 1)'),
    "Value": ('ans = CStr(x.Value)', 'ans = TypeName(x.Value)'),
    "VerticalAlignment": ('ans = CStr(x.VerticalAlignment)', 'x.VerticalAlignment = xlCenter: ans = CStr(x.VerticalAlignment)'),
    "Visible": ('ans = CStr(x.Visible)', 'x.Visible = False: ans = CStr(x.Visible)'),
    "Width": ('ans = CStr(x.Width)', 'x.Width = 110: ans = CStr(x.Width)'),
    "ZOrder": ('ans = CStr(x.ZOrder)', 'ans = TypeName(x.ZOrder)'),
}


def build_class_source(cls_name: str, add_expr: str, members: list[str]) -> str:
    helpers: list[str] = []
    early_cases: list[str] = []
    late_cases: list[str] = []
    early_calls: list[str] = []
    late_calls: list[str] = []
    for idx, member in enumerate(members):
        r1, r2 = PROBES[member]
        for suffix, sig in (
            ("E", f"ByVal ws As Worksheet, ByVal x As {cls_name}"),
            ("L", "ByVal ws As Worksheet, ByVal x As Object"),
        ):
            helpers.append(
                f"Private Function M_{idx}_{suffix}({sig}, ByVal rnd As Long) As String\n"
                f"    Dim ans As String\n"
                f"    On Error GoTo Failed\n"
                f"    If rnd = 1 Then\n"
                f"        {r1}\n"
                f"    Else\n"
                f"        {r2}\n"
                f"    End If\n"
                f"    M_{idx}_{suffix} = ans\n"
                f"    Exit Function\n"
                f"Failed:\n"
                f"    M_{idx}_{suffix} = \"ERR \" & Err.Number\n"
                f"End Function"
            )
        early_cases.append(f"    Case {idx}\n        ans = M_{idx}_E(ws, x, rnd)")
        late_cases.append(f"    Case {idx}\n        ans = M_{idx}_L(ws, x, rnd)")
        early_calls.append(
            f"    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
            f"    Set ws = wb.Worksheets(1)\n"
            f"    Set x = {add_expr}\n"
            f"    out = out & \"{member}=\" & M_{idx}_E(ws, x, rnd) & vbLf\n"
            f"    wb.Close SaveChanges:=False"
        )
        late_calls.append(
            f"    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
            f"    Set ws = wb.Worksheets(1)\n"
            f"    Set x = {add_expr}\n"
            f"    out = out & \"{member}=\" & M_{idx}_L(ws, x, rnd) & vbLf\n"
            f"    wb.Close SaveChanges:=False"
        )
    return (
        "Option Explicit\n\n"
        + "\n\n".join(helpers)
        + "\n\n"
        + f"Public Function RunOneEarly(ByVal which As Long, ByVal rnd As Long) As String\n"
        + f"    Dim wb As Workbook, ws As Worksheet, x As {cls_name}, ans As String\n"
        + f"    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + f"    Set ws = wb.Worksheets(1)\n"
        + f"    Set x = {add_expr}\n"
        + f"    Select Case which\n"
        + "\n".join(early_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneEarly = ans\nEnd Function\n\n"
        + "Public Function RunOneLate(ByVal which As Long, ByVal rnd As Long) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, x As Object, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + f"    Set x = {add_expr}\n"
        + "    Select Case which\n"
        + "\n".join(late_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneLate = ans\nEnd Function\n\n"
        + f"Public Function RunEarly(ByVal rnd As Long) As String\n"
        + f"    Dim wb As Workbook, ws As Worksheet, x As {cls_name}, out As String\n"
        + "\n".join(early_calls)
        + "\n    RunEarly = out\nEnd Function\n\n"
        + "Public Function RunLate(ByVal rnd As Long) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, x As Object, out As String\n"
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
    supported_members: dict[str, list[str]] = {}
    predicted: dict[str, dict[str, dict[str, str]]] = {}

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    total_rows = 0
    skipped_unsupported = 0
    for cls_name, add_expr, raw_members in CLASSES:
        members = [m for m in raw_members if m not in {"Copy", "CopyPicture", "Cut", "Font"}]
        src = build_class_source(cls_name, add_expr, members)
        mod = f"LegVerify_{cls_name}"
        app.add_module(src, name=mod)
        kept: list[str] = []
        cls_pred: dict[str, dict[str, str]] = {}
        for idx, m in enumerate(members):
            try:
                cls_pred[m] = {
                    "r1_early": str(app.run(f"{mod}.RunOneEarly", idx, 1)),
                    "r1_late": str(app.run(f"{mod}.RunOneLate", idx, 1)),
                    "r2_early": str(app.run(f"{mod}.RunOneEarly", idx, 2)),
                    "r2_late": str(app.run(f"{mod}.RunOneLate", idx, 2)),
                }
                kept.append(m)
            except VBAUnsupportedError:
                skipped_unsupported += 1
        supported_members[cls_name] = kept
        sources[cls_name] = build_class_source(cls_name, add_expr, kept)
        predicted[cls_name] = cls_pred
        total_rows += len(kept)
    print(
        f"Predicted {total_rows} rows across {len(CLASSES)} classes x 2 rounds x 2 bindings "
        f"(skipped {skipped_unsupported} hitting VBAUnsupportedError).",
        flush=True,
    )

    measured: dict[str, dict[str, dict[str, str]]] = {}
    matches: list[list[str]] = []
    mismatches: list[dict[str, object]] = []

    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for cls_name, _, _ in CLASSES:
            members = supported_members[cls_name]
            src = sources[cls_name]
            reports: dict[str, dict[str, str]] = {}
            for tag, fn, rnd in (
                ("r1_early", "RunEarly", 1),
                ("r1_late", "RunLate", 1),
                ("r2_early", "RunEarly", 2),
                ("r2_late", "RunLate", 2),
            ):
                try:
                    done = excel.run_vba(src, fn, (rnd,), timeout=60.0, line_numbers=False)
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
