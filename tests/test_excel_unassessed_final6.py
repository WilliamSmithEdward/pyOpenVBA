"""Replay live-Excel measurements and local assessments for the final 6
previously UNASSESSED Excel checklist rows:
- ChartArea.Copy (VERIFIED)
- ChartSurface.Creator (VERIFIED)
- ChartSurface.Name (PARTIAL: 2-D matches live Excel; 3-D charts not modeled)
- Application.UserName (PARTIAL: read-only live verified; setter tested locally)
- Application.Visible (PARTIAL: read-only live verified; setter is headless no-op)
- Application.Quit (PARTIAL: tested locally; terminates COM host in live Excel)
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "unassessed_final6.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
CASES: list[tuple[int, str, str, dict[str, str]]] = [
    (idx, obj, member, expected)
    for idx, (obj, member, expected) in enumerate(DATA["cases"])
]


@pytest.fixture(scope="module")
def excel_app() -> ExcelApplication:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(DATA["source"], name="UnassessedFinal6")
    return app


@pytest.mark.parametrize(
    ("idx", "obj", "member", "expected"),
    CASES,
    ids=[f"{obj}.{member}" for _, obj, member, _ in CASES],
)
def test_unassessed_final6_live_replay(
    excel_app: ExcelApplication,
    idx: int,
    obj: str,
    member: str,
    expected: dict[str, str],
) -> None:
    actual = {
        "r1_early": str(excel_app.run("UnassessedFinal6.RunEarly", idx, 1)),
        "r1_late": str(excel_app.run("UnassessedFinal6.RunLate", idx, 1)),
        "r2_early": str(excel_app.run("UnassessedFinal6.RunEarly", idx, 2)),
        "r2_late": str(excel_app.run("UnassessedFinal6.RunLate", idx, 2)),
    }
    assert actual == expected, f"{obj}.{member}: {actual} != {expected}"


def test_application_quit_and_username_and_visible_local() -> None:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(
        '''Option Explicit
Public Function CheckLocal() As String
    Dim orig As String
    orig = Application.UserName
    Application.UserName = "TestUser"
    Dim afterName As String
    afterName = Application.UserName
    Application.UserName = orig

    Application.Visible = True
    Dim vis As Boolean
    vis = Application.Visible

    Application.Quit
    CheckLocal = afterName & "|" & CStr(vis) & "|" & CStr(Application.Workbooks.Count)
End Function
''',
        name="LocalCheck",
    )
    assert app.run("LocalCheck.CheckLocal") == "TestUser|False|0"
