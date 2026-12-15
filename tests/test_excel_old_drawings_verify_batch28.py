"""Replay Batch 28 live-Excel verification fixture for 53 legacy drawing collection members."""

from __future__ import annotations

import base64
import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "old_drawings_collections_verify_batch28.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
RECORDS: list[dict[str, object]] = DATA["records"]
MATCHED_RECORDS = [r for r in RECORDS if r["match"]]

PNG_BYTES = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)


def _vba_str(s: str) -> str:
    return '"' + s.replace('"', '""') + '"'


def _build_case(obj: str, label: str, png_path: str) -> tuple[list[str], str]:
    png_lit = _vba_str(png_path)
    table: dict[str, tuple[list[str], str]] = {
        "add_arc": ([], 'TypeName(ws.Arcs.Add(10, 20, 80, 50)) & "|" & ws.Arcs.Count'),
        "count_arcs": (["ws.Arcs.Add 10, 20, 80, 50", "ws.Arcs.Add 100, 20, 170, 50"], "ws.Arcs.Count"),
        "item_arc": (["ws.Arcs.Add 10, 20, 80, 50"], 'TypeName(ws.Arcs.Item(1)) & "|" & Round(ws.Arcs.Item(1).Left, 0)'),
        "border_arc_one": (["ws.Arcs.Add 10, 20, 80, 50"], "TypeName(ws.Arcs.Border)"),
        "chars_arc_one": (["ws.Arcs.Add 10, 20, 80, 50"], "TypeName(ws.Arcs.Characters)"),
        "font_arc_one": (["ws.Arcs.Add 10, 20, 80, 50"], "TypeName(ws.Arcs.Font)"),
        "interior_arc_one": (["ws.Arcs.Add 10, 20, 80, 50"], "TypeName(ws.Arcs.Interior)"),
        "dup_arc": (["ws.Arcs.Add 10, 20, 80, 50", "Dim d As Object", "Set d = ws.Arcs.Duplicate"], 'TypeName(d) & "|" & ws.Arcs.Count'),
        "shaperange_arc": (["ws.Arcs.Add 10, 20, 80, 50"], 'TypeName(ws.Arcs.ShapeRange) & "|" & ws.Arcs.ShapeRange.Count'),
        "zorder_arc": (["ws.Arcs.Add 10, 20, 80, 50"], "ws.Arcs.ZOrder"),
        "add_line": ([], 'TypeName(ws.Lines.Add(10, 20, 90, 60)) & "|" & ws.Lines.Count'),
        "count_lines": (["ws.Lines.Add 10, 20, 90, 60", "ws.Lines.Add 15, 25, 95, 65"], "ws.Lines.Count"),
        "item_line": (["ws.Lines.Add 10, 20, 90, 60"], 'TypeName(ws.Lines.Item(1)) & "|" & Round(ws.Lines.Item(1).Left, 0)'),
        "border_line_one": (["ws.Lines.Add 10, 20, 90, 60"], "TypeName(ws.Lines.Border)"),
        "shaperange_line": (["ws.Lines.Add 10, 20, 90, 60"], 'TypeName(ws.Lines.ShapeRange) & "|" & ws.Lines.ShapeRange.Count'),
        "zorder_line": (["ws.Lines.Add 10, 20, 90, 60"], "ws.Lines.ZOrder"),
        "add_oval": ([], 'TypeName(ws.Ovals.Add(10, 20, 80, 50)) & "|" & ws.Ovals.Count'),
        "count_ovals": (["ws.Ovals.Add 10, 20, 80, 50", "ws.Ovals.Add 100, 20, 80, 50"], "ws.Ovals.Count"),
        "item_oval": (["ws.Ovals.Add 10, 20, 80, 50"], 'TypeName(ws.Ovals.Item(1)) & "|" & Round(ws.Ovals.Item(1).Left, 0)'),
        "border_oval_one": (["ws.Ovals.Add 10, 20, 80, 50"], "TypeName(ws.Ovals.Border)"),
        "chars_oval_one": (["ws.Ovals.Add 10, 20, 80, 50"], "TypeName(ws.Ovals.Characters)"),
        "font_oval_one": (["ws.Ovals.Add 10, 20, 80, 50"], "TypeName(ws.Ovals.Font)"),
        "interior_oval_one": (["ws.Ovals.Add 10, 20, 80, 50"], "TypeName(ws.Ovals.Interior)"),
        "dup_oval": (["ws.Ovals.Add 10, 20, 80, 50", "Dim d As Object", "Set d = ws.Ovals.Duplicate"], 'TypeName(d) & "|" & ws.Ovals.Count'),
        "shaperange_oval": (["ws.Ovals.Add 10, 20, 80, 50"], 'TypeName(ws.Ovals.ShapeRange) & "|" & ws.Ovals.ShapeRange.Count'),
        "zorder_oval": (["ws.Ovals.Add 10, 20, 80, 50"], "ws.Ovals.ZOrder"),
        "count_pics": ([f"ws.Shapes.AddPicture {png_lit}, False, True, 10, 20, 40, 40", f"ws.Shapes.AddPicture {png_lit}, False, True, 60, 20, 40, 40"], "ws.Pictures.Count"),
        "item_pic": ([f"ws.Shapes.AddPicture {png_lit}, False, True, 10, 20, 40, 40"], 'TypeName(ws.Pictures.Item(1)) & "|" & Round(ws.Pictures.Item(1).Left, 0)'),
        "border_pic_one": ([f"ws.Shapes.AddPicture {png_lit}, False, True, 10, 20, 40, 40"], "TypeName(ws.Pictures.Border)"),
        "interior_pic_one": ([f"ws.Shapes.AddPicture {png_lit}, False, True, 10, 20, 40, 40"], "TypeName(ws.Pictures.Interior)"),
        "dup_pic": ([f"ws.Shapes.AddPicture {png_lit}, False, True, 10, 20, 40, 40", "Dim d As Object", "Set d = ws.Pictures.Duplicate"], 'TypeName(d) & "|" & ws.Pictures.Count'),
        "shaperange_pic": ([f"ws.Shapes.AddPicture {png_lit}, False, True, 10, 20, 40, 40"], 'TypeName(ws.Pictures.ShapeRange) & "|" & ws.Pictures.ShapeRange.Count'),
        "zorder_pic": ([f"ws.Shapes.AddPicture {png_lit}, False, True, 10, 20, 40, 40"], "ws.Pictures.ZOrder"),
        "add_rect": ([], 'TypeName(ws.Rectangles.Add(10, 20, 80, 50)) & "|" & ws.Rectangles.Count'),
        "count_rects": (["ws.Rectangles.Add 10, 20, 80, 50", "ws.Rectangles.Add 100, 20, 80, 50"], "ws.Rectangles.Count"),
        "item_rect": (["ws.Rectangles.Add 10, 20, 80, 50"], 'TypeName(ws.Rectangles.Item(1)) & "|" & Round(ws.Rectangles.Item(1).Left, 0)'),
        "border_rect_one": (["ws.Rectangles.Add 10, 20, 80, 50"], "TypeName(ws.Rectangles.Border)"),
        "chars_rect_one": (["ws.Rectangles.Add 10, 20, 80, 50"], "TypeName(ws.Rectangles.Characters)"),
        "font_rect_one": (["ws.Rectangles.Add 10, 20, 80, 50"], "TypeName(ws.Rectangles.Font)"),
        "interior_rect_one": (["ws.Rectangles.Add 10, 20, 80, 50"], "TypeName(ws.Rectangles.Interior)"),
        "dup_rect": (["ws.Rectangles.Add 10, 20, 80, 50", "Dim d As Object", "Set d = ws.Rectangles.Duplicate"], 'TypeName(d) & "|" & ws.Rectangles.Count'),
        "shaperange_rect": (["ws.Rectangles.Add 10, 20, 80, 50"], 'TypeName(ws.Rectangles.ShapeRange) & "|" & ws.Rectangles.ShapeRange.Count'),
        "zorder_rect": (["ws.Rectangles.Add 10, 20, 80, 50"], "ws.Rectangles.ZOrder"),
        "add_tb": ([], 'TypeName(ws.TextBoxes.Add(10, 20, 80, 50)) & "|" & ws.TextBoxes.Count'),
        "count_tbs": (["ws.TextBoxes.Add 10, 20, 80, 50", "ws.TextBoxes.Add 100, 20, 80, 50"], "ws.TextBoxes.Count"),
        "item_tb": (["ws.TextBoxes.Add 10, 20, 80, 50"], 'TypeName(ws.TextBoxes.Item(1)) & "|" & Round(ws.TextBoxes.Item(1).Left, 0)'),
        "border_tb_one": (["ws.TextBoxes.Add 10, 20, 80, 50"], "TypeName(ws.TextBoxes.Border)"),
        "chars_tb_one": (["ws.TextBoxes.Add 10, 20, 80, 50"], "TypeName(ws.TextBoxes.Characters)"),
        "font_tb_one": (["ws.TextBoxes.Add 10, 20, 80, 50"], "TypeName(ws.TextBoxes.Font)"),
        "interior_tb_one": (["ws.TextBoxes.Add 10, 20, 80, 50"], "TypeName(ws.TextBoxes.Interior)"),
        "dup_tb": (["ws.TextBoxes.Add 10, 20, 80, 50", "Dim d As Object", "Set d = ws.TextBoxes.Duplicate"], 'TypeName(d) & "|" & ws.TextBoxes.Count'),
        "shaperange_tb": (["ws.TextBoxes.Add 10, 20, 80, 50"], 'TypeName(ws.TextBoxes.ShapeRange) & "|" & ws.TextBoxes.ShapeRange.Count'),
        "zorder_tb": (["ws.TextBoxes.Add 10, 20, 80, 50"], "ws.TextBoxes.ZOrder"),
    }
    del obj
    return table[label]


@pytest.mark.parametrize("early", [True, False], ids=["early", "late"])
def test_batch28_old_drawing_collections(tmp_path: Path, early: bool) -> None:
    png = tmp_path / "dot.png"
    png.write_bytes(PNG_BYTES)
    ws_decl = "Dim ws As Worksheet" if early else "Dim ws As Object"

    lines: list[str] = []
    for idx, rec in enumerate(MATCHED_RECORDS):
        setup, expr = _build_case(str(rec["object"]), str(rec["label"]), str(png))
        lines.append(f"Public Function Case_{idx}() As String")
        lines.append(f"    {ws_decl}")
        lines.append("    Dim res As Variant")
        lines.append("    On Error GoTo Fail")
        lines.append("    Set ws = ThisWorkbook.Worksheets.Add")
        for s in setup:
            lines.append(f"    {s}")
        lines.append(f"    res = {expr}")
        lines.append(f'    Case_{idx} = "OK:" & CStr(res)')
        lines.append("    Application.DisplayAlerts = False")
        lines.append("    ws.Delete")
        lines.append("    Exit Function")
        lines.append("Fail:")
        lines.append(f'    Case_{idx} = "ERR:" & CStr(Err.Number)')
        lines.append("    On Error Resume Next")
        lines.append("    Application.DisplayAlerts = False")
        lines.append("    If Not ws Is Nothing Then ws.Delete")
        lines.append("End Function")

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module("\n".join(lines), name="ProbeMod")

    key = "live_r1_early" if early else "live_r1_late"
    key2 = "live_r2_early" if early else "live_r2_late"
    for idx, rec in enumerate(MATCHED_RECORDS):
        got = str(app.run(f"ProbeMod.Case_{idx}"))
        assert got == rec[key] == rec[key2], f"{rec['object']}.{rec['member']} ({rec['label']}): got {got!r}, expected {rec[key]!r}"
