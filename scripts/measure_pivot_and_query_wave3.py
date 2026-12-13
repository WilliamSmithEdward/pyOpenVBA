"""Live Excel VBA measurements for Wave 3 PivotTable/PivotField/QueryTable gaps:
- PivotTable.ApplyLayout, PivotTable.PivotSelect, PivotTable.PivotValueCell
- PivotField.AutoShow, PivotField.MemoryUsed, PivotCache.MemoryUsed
- QueryTable.Sort, QueryTable.Parameters, QueryTable.EditWebPage
- Forecast_ETS, Forecast_ETS_ConfInt, Forecast_ETS_Seasonality, Forecast_ETS_STAT
"""
from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

OUT = Path(__file__).resolve().parents[1] / "tests/fixtures/pivot_query_ets_wave3.json"

CASES: list[tuple[str, str]] = [
    (
        "pivottable_applylayout",
        """
        Dim pc As PivotCache, pt As PivotTable, pf As PivotField
        ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "Val"
        ws.Range("A2").Value = "X": ws.Range("B2").Value = 10
        Set pc = wb.PivotCaches.Create(xlDatabase, ws.Range("A1:B2"))
        Set pt = pc.CreatePivotTable(ws.Range("E1"), "PT1")
        Set pf = pt.PivotFields("Cat")
        pf.Orientation = xlRowField
        pt.AddDataField pt.PivotFields("Val"), "Sum of Val", xlSum
        pt.ApplyLayout
        ans = "ok|" & pt.TableRange1.Address(False, False)
        """,
    ),
    (
        "pivot_memoryused",
        """
        Dim pc As PivotCache, pt As PivotTable, pf As PivotField
        ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "Val"
        ws.Range("A2").Value = "X": ws.Range("B2").Value = 10
        Set pc = wb.PivotCaches.Create(xlDatabase, ws.Range("A1:B2"))
        Set pt = pc.CreatePivotTable(ws.Range("E1"), "PT1")
        Set pf = pt.PivotFields("Cat")
        ans = TypeName(pc.MemoryUsed) & "|" & (pc.MemoryUsed >= 0) & "|" & TypeName(pf.MemoryUsed) & "|" & (pf.MemoryUsed >= 0)
        """,
    ),
    (
        "querytable_sort_and_editwebpage_and_parameters",
        """
        Dim qt As QueryTable, s As String, p As String, e As String
        Set qt = ws.QueryTables.Add("TEXT;C:\\nonexistent.txt", ws.Range("A1"))
        s = TypeName(qt.Sort)
        On Error Resume Next
        p = TypeName(qt.Parameters)
        If Err.Number <> 0 Then p = "ERR " & Err.Number: Err.Clear
        e = CStr(qt.EditWebPage)
        If Err.Number <> 0 Then e = "ERR " & Err.Number: Err.Clear
        On Error GoTo 0
        ans = s & "|" & p & "|" & e
        """,
    ),
    (
        "forecast_ets_linear_series",
        """
        Dim i As Long, f As Double, c As Double, s As Double
        For i = 1 To 12
            ws.Cells(i, 1).Value = i
            ws.Cells(i, 2).Value = 10 + 2 * i
        Next i
        f = Application.WorksheetFunction.Forecast_ETS(13, ws.Range("B1:B12"), ws.Range("A1:A12"), 0, 1, 1)
        c = Application.WorksheetFunction.Forecast_ETS_ConfInt(13, ws.Range("B1:B12"), ws.Range("A1:A12"), 0.95, 0, 1, 1)
        s = Application.WorksheetFunction.Forecast_ETS_Seasonality(ws.Range("B1:B12"), ws.Range("A1:A12"), 1, 1)
        ans = Round(f, 4) & "|" & Round(c, 4) & "|" & s
        """,
    ),
    (
        "forecast_ets_stat_types",
        """
        Dim i As Long, k As Long, parts As String
        For i = 1 To 12
            ws.Cells(i, 1).Value = i
            ws.Cells(i, 2).Value = 10 + 2 * i
        Next i
        For k = 1 To 8
            If k > 1 Then parts = parts & ","
            parts = parts & k & ":" & Round(Application.WorksheetFunction.Forecast_ETS_STAT(ws.Range("B1:B12"), ws.Range("A1:A12"), k, 0, 1, 1), 4)
        Next k
        ans = parts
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
            f"Private Function Case_{idx}(ByVal wb As Workbook, ByVal ws As Worksheet) As String\n"
            f"    Dim ans As String\n"
            + "\n".join(lines)
            + f"\n    Case_{idx} = ans\nEnd Function"
        )
        helpers.append(helper)
        dispatch.append(f"    Case {idx}\n        ans = Case_{idx}(wb, ws)")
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
            print(f"{idx:2d} {name:46s} => {val}", flush=True)
    record = {
        "measured_at": datetime.now(timezone.utc).isoformat(),
        "source": source,
        "cases": answers,
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
