"""Live Excel VBA measurements for Shapes.AddLabel, TextRange2._NewEnum, and the
eight previously unassessed Shape/Office object-trio members:
ShapeNode.Application, TextRange2.Application, ThreeDFormat.Application,
PictureEffects.Creator, Shape.OLEFormat, and OLEFormat.{Creator,Object,Parent}.
"""
from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

OUT = Path(__file__).resolve().parents[1] / "tests/fixtures/shapes_label_and_trio.json"

CASES: list[tuple[str, str]] = [
    # --- Shapes.AddLabel ---
    (
        "addlabel_horizontal_defaults",
        """
        Dim s As Shape
        Set s = ws.Shapes.AddLabel(1, 20, 30, 120, 40)
        ans = s.Name & "|" & s.Type & "|" & s.AutoShapeType & "|" & s.Left & "|" & s.Top & "|" & s.Width & "|" & s.Height & "|" & s.Fill.Visible & "|" & s.Line.Visible & "|" & s.TextFrame2.AutoSize & "|" & s.TextFrame2.WordWrap & "|" & s.TextFrame2.Orientation
        """,
    ),
    (
        "addlabel_shares_textbox_naming",
        """
        Dim a As Shape, b As Shape
        Set a = ws.Shapes.AddTextbox(1, 10, 10, 80, 30)
        Set b = ws.Shapes.AddLabel(1, 10, 50, 80, 30)
        ans = a.Name & "|" & b.Name
        """,
    ),
    (
        "addlabel_orientations_1_to_6",
        """
        Dim i As Long, s As Shape, parts As String
        For i = 1 To 6
            Set s = ws.Shapes.AddLabel(i, 10, i * 40, 80, 30)
            If i > 1 Then parts = parts & ","
            parts = parts & i & ":" & s.TextFrame2.Orientation
        Next i
        ans = parts
        """,
    ),
    (
        "addlabel_invalid_orientation_0",
        """
        Dim s As Shape
        Set s = ws.Shapes.AddLabel(0, 10, 10, 80, 30)
        ans = "ok|" & s.TextFrame2.Orientation
        """,
    ),
    (
        "addlabel_invalid_orientation_7",
        """
        Dim s As Shape
        Set s = ws.Shapes.AddLabel(7, 10, 10, 80, 30)
        ans = "ok|" & s.TextFrame2.Orientation
        """,
    ),
    (
        "addlabel_text_roundtrip",
        """
        Dim s As Shape
        Set s = ws.Shapes.AddLabel(1, 20, 30, 120, 40)
        s.TextFrame2.TextRange.Text = "Label Text"
        ans = s.TextFrame2.TextRange.Text & "|" & s.TextFrame.Characters.Text & "|" & s.Fill.Visible & "|" & s.Line.Visible
        """,
    ),
    (
        "addlabel_protected_sheet",
        """
        ws.Protect DrawingObjects:=True
        Dim s As Shape
        Set s = ws.Shapes.AddLabel(1, 10, 10, 80, 30)
        ans = "ok|" & s.Name
        """,
    ),
    # --- TextRange2._NewEnum ---
    (
        "textrange2_foreach_self_and_words",
        """
        Dim s As Shape, tr As TextRange2, item As Variant, a As String, b As String
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 120, 40)
        Set tr = s.TextFrame2.TextRange
        tr.Text = "one two"
        For Each item In tr
            a = a & "[" & item.Text & "]"
        Next item
        For Each item In tr.Words
            b = b & "[" & item.Text & "]"
        Next item
        ans = a & "|" & b
        """,
    ),
    (
        "textrange2_newenum_typed",
        """
        Dim s As Shape, tr As TextRange2, e As Variant
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 120, 40)
        Set tr = s.TextFrame2.TextRange
        tr.Text = "ab"
        Set e = tr.[_NewEnum]
        ans = TypeName(e)
        """,
    ),
    (
        "textrange2_newenum_late",
        """
        Dim s As Shape, tr As Object, e As Object
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 120, 40)
        Set tr = s.TextFrame2.TextRange
        tr.Text = "ab"
        Set e = tr.[_NewEnum]
        ans = TypeName(e)
        """,
    ),
    # --- 8 UNASSESSED object-trio / OLEFormat members ---
    (
        "shapenode_application",
        """
        Dim ff As FreeformBuilder, poly As Shape, n As ShapeNode, o As Object
        Set ff = ws.Shapes.BuildFreeform(0, 10, 10)
        ff.AddNodes 0, 0, 100, 10
        ff.AddNodes 0, 0, 100, 100
        Set poly = ff.ConvertToShape
        Set n = poly.Nodes(1)
        Set o = n
        ans = (n.Application Is Application) & "|" & (o.Application Is Application) & "|" & n.Application.Name
        """,
    ),
    (
        "textrange2_application",
        """
        Dim s As Shape, tr As TextRange2, o As Object
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 100, 40)
        Set tr = s.TextFrame2.TextRange
        Set o = tr
        ans = (tr.Application Is Application) & "|" & (o.Application Is Application) & "|" & tr.Application.Name
        """,
    ),
    (
        "threedformat_application",
        """
        Dim s As Shape, td As ThreeDFormat, o As Object
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 100, 40)
        Set td = s.ThreeD
        Set o = td
        ans = (td.Application Is Application) & "|" & (o.Application Is Application) & "|" & td.Application.Name
        """,
    ),
    (
        "pictureeffects_creator",
        """
        Dim s As Shape, pe As PictureEffects, o As Object
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 100, 40)
        Set pe = s.Fill.PictureEffects
        Set o = pe
        ans = pe.Creator & "|" & o.Creator
        """,
    ),
    (
        "shape_oleformat_formcontrol_typed",
        """
        Dim s As Shape, f As OLEFormat
        Set s = ws.Shapes.AddFormControl(0, 10, 10, 80, 25)
        Set f = s.OLEFormat
        ans = TypeName(f) & "|" & TypeName(f.Parent) & "|" & (f.Parent.Name = s.Name) & "|" & TypeName(f.Object) & "|" & f.Object.Name
        """,
    ),
    (
        "oleformat_creator_typed",
        """
        Dim s As Shape, f As OLEFormat
        Set s = ws.Shapes.AddFormControl(0, 10, 10, 80, 25)
        Set f = s.OLEFormat
        ans = CStr(f.Creator)
        """,
    ),
    (
        "oleformat_creator_late",
        """
        Dim s As Shape, f As Object
        Set s = ws.Shapes.AddFormControl(0, 10, 10, 80, 25)
        Set f = s.OLEFormat
        ans = CStr(f.Creator)
        """,
    ),
    (
        "oleformat_parent_late",
        """
        Dim s As Shape, f As Object
        Set s = ws.Shapes.AddFormControl(0, 10, 10, 80, 25)
        Set f = s.OLEFormat
        ans = TypeName(f.Parent) & "|" & (f.Parent.Name = s.Name)
        """,
    ),
    (
        "oleformat_object_late",
        """
        Dim s As Shape, f As Object
        Set s = ws.Shapes.AddFormControl(0, 10, 10, 80, 25)
        Set f = s.OLEFormat
        ans = TypeName(f.Object) & "|" & f.Object.Name
        """,
    ),
    (
        "shape_oleformat_on_textbox",
        """
        Dim s As Shape, f As OLEFormat
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 80, 30)
        Set f = s.OLEFormat
        ans = TypeName(f)
        """,
    ),
]

PROBE_TEMPLATE = """Option Explicit

%(helpers)s

Public Function Probe(ByVal which As Long) As String
    Dim wb As Workbook, ws As Worksheet, ans As String
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    On Error GoTo Failed
    Select Case which
%(cases)s
    End Select
Done:
    On Error Resume Next
    wb.Close SaveChanges:=False
    Probe = ans
    Exit Function
Failed:
    ans = "ERR " & Err.Number
    Resume Done
End Function
"""


def build_source() -> str:
    helpers = []
    dispatch = []
    for idx, (_, body) in enumerate(CASES):
        lines = [f"    {line.strip()}" for line in body.strip().splitlines() if line.strip()]
        helper = (
            f"Private Function Case_{idx}(ByVal ws As Worksheet) As String\n"
            f"    Dim ans As String\n"
            + "\n".join(lines)
            + f"\n    Case_{idx} = ans\nEnd Function"
        )
        helpers.append(helper)
        dispatch.append(f"    Case {idx}\n        ans = Case_{idx}(ws)")
    return PROBE_TEMPLATE % {"helpers": "\n\n".join(helpers), "cases": "\n".join(dispatch)}


def main() -> None:
    source = build_source()
    answers: list[list[str]] = []
    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for idx, (name, _) in enumerate(CASES):
            try:
                done = excel.run_vba(source, "Probe", (idx,), timeout=60.0, line_numbers=False)
                val = (
                    str(done.value)
                    if done.ok and not done.dialogs
                    else f"STOPPED {done.outcome} {done.error} {done.message} {done.dialogs}"
                )
            except HarnessError as exc:
                val = f"STOPPED {exc}"
            answers.append([name, val])
            print(f"{idx:2d} {name:38s} => {val}", flush=True)
    record = {
        "measured_at": datetime.now(timezone.utc).isoformat(),
        "source": source,
        "cases": answers,
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
