"""Replay Batch 29 live-Excel verification fixture for 12 TextRange2 and Font2 members."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "textrange2_font2_verify_batch29.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
RECORDS: list[dict[str, object]] = DATA["records"]


@pytest.mark.parametrize("early", [True, False], ids=["early", "late"])
def test_batch29_textrange2_and_font2(early: bool) -> None:
    ws_decl = "Dim ws As Worksheet" if early else "Dim ws As Object"
    lines: list[str] = []
    for idx, rec in enumerate(RECORDS):
        assert rec["match"] is True
        lines.append(f"Public Function Case_{idx}() As String")
        lines.append(f"    {ws_decl}")
        lines.append("    Dim res As Variant")
        lines.append("    On Error GoTo Fail")
        lines.append("    Set ws = ThisWorkbook.Worksheets.Add")
        for s in rec["setup"]:  # type: ignore[union-attr]
            if not early and s == "Dim s As Shape":
                lines.append("    Dim s As Object")
            else:
                lines.append(f"    {s}")
        lines.append(f"    res = {rec['expr']}")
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

    key1 = "live_r1_early" if early else "live_r1_late"
    key2 = "live_r2_early" if early else "live_r2_late"
    for idx, rec in enumerate(RECORDS):
        got = str(app.run(f"ProbeMod.Case_{idx}"))
        assert got == rec[key1] == rec[key2], f"{rec['object']}.{rec['member']} ({rec['label']}): got {got!r}, expected {rec[key1]!r}"
