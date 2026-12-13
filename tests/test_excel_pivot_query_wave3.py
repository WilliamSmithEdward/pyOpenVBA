"""Tests for Wave 3 PivotTable, PivotField, PivotCache, PivotAxis, and QueryTable members
(scripts/measure_pivot_and_query_wave3.py, tests/fixtures/pivot_query_ets_wave3.json).
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError

ROOT = Path(__file__).resolve().parents[1]
RECORD = json.loads((ROOT / "tests/fixtures/pivot_query_ets_wave3.json").read_text(encoding="utf-8"))

LIVE_CASES = [
    (idx, case[0], case[1])
    for idx, case in enumerate(RECORD["cases"])
    if not case[0].startswith("forecast_ets")
]


@pytest.fixture(scope="module")
def app() -> ExcelApplication:
    made = ExcelApplication(sandbox=False)
    made.add_workbook()
    made.add_module(RECORD["source"], name="PivotQueryWave3")
    return made


@pytest.mark.parametrize(
    ("index", "name", "expected"),
    LIVE_CASES,
    ids=[case[1] for case in LIVE_CASES],
)
def test_live_excel_case(app: ExcelApplication, index: int, name: str, expected: str) -> None:
    del name
    actual = str(app.run("PivotQueryWave3.Probe", index))
    assert actual == expected


@pytest.mark.parametrize(
    "snippet",
    [
        "pt.PivotSelect \"Cat\"",
        "pt.PivotTableWizard",
        "Dim x As Variant: Set x = pt.PivotValueCell(1, 1)",
        "pf.AutoGroup",
        "pf.AutoShow 1, 1, 1, \"Val\"",
        "Dim x As Variant: x = pf.AutoSortCustomSubtotal",
        "Dim x As Variant: Set x = pf.AutoSortPivotLine",
        "Dim x As Variant: Set x = pt.PivotRowAxis.PivotLines",
        "pc.CreatePivotChart ws",
        "pc.SaveAsODC \"x.odc\"",
    ],
)
def test_unimplemented_pivot_members_report_gap(snippet: str) -> None:
    code = f"""
    Public Function Go() As String
        Dim wb As Workbook, ws As Worksheet, pc As PivotCache, pt As PivotTable, pf As PivotField
        Set wb = ActiveWorkbook
        Set ws = wb.Worksheets(1)
        ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "Val"
        ws.Range("A2").Value = "X": ws.Range("B2").Value = 10
        Set pc = wb.PivotCaches.Create(xlDatabase, ws.Range("A1:B2"))
        Set pt = pc.CreatePivotTable(ws.Range("E1"), "PT1")
        Set pf = pt.PivotFields("Cat")
        {snippet}
        Go = "ok"
    End Function
    """
    made = ExcelApplication(sandbox=False)
    made.add_workbook()
    made.add_module(code, name="PivotGaps")
    with pytest.raises(VBAUnsupportedError):
        made.run("PivotGaps.Go")
