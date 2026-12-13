"""Two consecutive fresh held-out live Excel verification rounds for 41 remaining
zero-gap PARTIAL WorksheetFunction methods (database, conditional, lookup,
regression, ranking, dynamic-array, and bond functions), both early and late bound.

Every case is predicted by pyOpenVBA's ExcelApplication FIRST, then measured in
live Excel via pyvbaharness. Only methods matching identically across both fresh
rounds (early and late bound) are promoted to VERIFIED.
"""
from __future__ import annotations

import json
import sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pyopenvba.apps.excel import ExcelApplication

OUT = ROOT / "tests/fixtures/worksheet_function_verify_batch2.json"

# Sheet setup (populated once per call):
# A1:C6 = Database table (Cat, Score, Weight)
#   Row 1: Cat, Score, Weight
#   Row 2: "A", 10, 2
#   Row 3: "B", 20, 4
#   Row 4: "A", 30, 6
#   Row 5: "B", 40, 8
#   Row 6: "C", 50, 10
# E1:E2 = Criteria 1: Cat = "A"
# F1:F2 = Criteria 2: Cat = "B"
# H1:H5 = X values: 1, 2, 3, 4, 5
# I1:I5 = Y values: 2, 4, 5, 4, 5
# J1:J5 = Probabilities: 0.1, 0.2, 0.4, 0.2, 0.1
# K1:K5 = Y2 values: 3, 5, 7, 9, 11
# L1:L5 = Exp Y values: 2, 4, 8, 16, 32

SPECS: list[tuple[str, str, str]] = [
    ("Aggregate", 'wf.Aggregate(9, 4, ws.Range("B2:B6"))', 'wf.Aggregate(1, 4, ws.Range("C2:C6"))'),
    ("AverageIf", 'wf.AverageIf(ws.Range("A2:A6"), "A", ws.Range("B2:B6"))', 'wf.AverageIf(ws.Range("A2:A6"), "B", ws.Range("C2:C6"))'),
    ("AverageIfs", 'wf.AverageIfs(ws.Range("B2:B6"), ws.Range("A2:A6"), "A")', 'wf.AverageIfs(ws.Range("C2:C6"), ws.Range("A2:A6"), "B", ws.Range("B2:B6"), ">15")'),
    ("CountIf", 'wf.CountIf(ws.Range("A2:A6"), "A")', 'wf.CountIf(ws.Range("B2:B6"), ">=30")'),
    ("SumIf", 'wf.SumIf(ws.Range("A2:A6"), "A", ws.Range("B2:B6"))', 'wf.SumIf(ws.Range("B2:B6"), ">25")'),
    ("SumIfs", 'wf.SumIfs(ws.Range("B2:B6"), ws.Range("A2:A6"), "B")', 'wf.SumIfs(ws.Range("C2:C6"), ws.Range("A2:A6"), "A", ws.Range("B2:B6"), ">=10")'),
    ("MaxIfs", 'wf.MaxIfs(ws.Range("B2:B6"), ws.Range("A2:A6"), "A")', 'wf.MaxIfs(ws.Range("C2:C6"), ws.Range("A2:A6"), "B")'),
    ("MinIfs", 'wf.MinIfs(ws.Range("B2:B6"), ws.Range("A2:A6"), "A")', 'wf.MinIfs(ws.Range("C2:C6"), ws.Range("A2:A6"), "B")'),
    ("Subtotal", 'wf.Subtotal(9, ws.Range("B2:B6"))', 'wf.Subtotal(1, ws.Range("C2:C6"))'),
    ("DAverage", 'wf.DAverage(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DAverage(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("DCount", 'wf.DCount(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DCount(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("DCountA", 'wf.DCountA(ws.Range("A1:C6"), "Cat", ws.Range("E1:E2"))', 'wf.DCountA(ws.Range("A1:C6"), "Score", ws.Range("F1:F2"))'),
    ("DGet", 'wf.DGet(ws.Range("A1:C6"), "Score", ws.Range("G1:G2"))', 'wf.DGet(ws.Range("A1:C6"), "Weight", ws.Range("G1:G2"))'),
    ("DMax", 'wf.DMax(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DMax(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("DMin", 'wf.DMin(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DMin(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("DStDev", 'wf.DStDev(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DStDev(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("DStDevP", 'wf.DStDevP(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DStDevP(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("DSum", 'wf.DSum(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DSum(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("DVar", 'wf.DVar(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DVar(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("DVarP", 'wf.DVarP(ws.Range("A1:C6"), "Score", ws.Range("E1:E2"))', 'wf.DVarP(ws.Range("A1:C6"), "Weight", ws.Range("F1:F2"))'),
    ("Forecast_Linear", 'wf.Forecast_Linear(6, ws.Range("I1:I5"), ws.Range("H1:H5"))', 'wf.Forecast_Linear(10, ws.Range("K1:K5"), ws.Range("H1:H5"))'),
    ("Prob", 'wf.Prob(ws.Range("H1:H5"), ws.Range("J1:J5"), 2, 4)', 'wf.Prob(ws.Range("H1:H5"), ws.Range("J1:J5"), 3)'),
    ("Rank_Avg", 'wf.Rank_Avg(30, ws.Range("B2:B6"), 0)', 'wf.Rank_Avg(4, ws.Range("I1:I5"), 1)'),
    ("Rank_Eq", 'wf.Rank_Eq(30, ws.Range("B2:B6"), 0)', 'wf.Rank_Eq(4, ws.Range("I1:I5"), 1)'),
    ("Match", 'wf.Match(30, ws.Range("B2:B6"), 0)', 'wf.Match("C", ws.Range("A2:A6"), 0)'),
    ("VLookup", 'wf.VLookup("B", ws.Range("A2:C6"), 2, False)', 'wf.VLookup("C", ws.Range("A2:C6"), 3, False)'),
    ("HLookup", 'wf.HLookup("Score", ws.Range("A1:C6"), 3, False)', 'wf.HLookup("Weight", ws.Range("A1:C6"), 5, False)'),
    ("Index", 'wf.Index(ws.Range("A2:C6"), 3, 2).Value', 'wf.Index(ws.Range("B2:B6"), 4).Value'),
    ("XLookup", 'wf.XLookup("C", ws.Range("A2:A6"), ws.Range("B2:B6")).Value', 'wf.XLookup("Z", ws.Range("A2:A6"), ws.Range("B2:B6"), "missing")'),
    ("T_Test", 'wf.T_Test(ws.Range("I1:I5"), ws.Range("K1:K5"), 2, 1)', 'wf.T_Test(ws.Range("I1:I5"), ws.Range("K1:K5"), 1, 2)'),
    ("TTest", 'wf.TTest(ws.Range("I1:I5"), ws.Range("K1:K5"), 2, 1)', 'wf.TTest(ws.Range("I1:I5"), ws.Range("K1:K5"), 2, 3)'),
    ("ZTest", 'wf.ZTest(ws.Range("B2:B6"), 25)', 'wf.ZTest(ws.Range("I1:I5"), 3.5, 1.2)'),
    ("Sequence", "JoinArr(wf.Sequence(2, 3, 1, 2))", "JoinArr(wf.Sequence(3, 1, 10, -3))"),
    ("Unique", 'JoinArr(wf.Unique(ws.Range("A2:A6")))', 'JoinArr(wf.Unique(ws.Range("I1:I5")))'),
    ("SortBy", 'JoinArr(wf.SortBy(ws.Range("A2:A6"), ws.Range("B2:B6"), -1))', 'JoinArr(wf.SortBy(ws.Range("H1:H5"), ws.Range("I1:I5"), 1))'),
    ("Filter", 'JoinArr(wf.Filter(ws.Range("B2:B6"), ws.Range("M2:M6")))', 'JoinArr(wf.Filter(ws.Range("C2:C6"), ws.Range("N2:N6")))'),
    ("LinEst", 'JoinArr(wf.LinEst(ws.Range("I1:I5"), ws.Range("H1:H5")))', 'JoinArr(wf.LinEst(ws.Range("K1:K5"), ws.Range("H1:H5")))'),
    ("LogEst", 'JoinArr(wf.LogEst(ws.Range("L1:L5"), ws.Range("H1:H5")))', 'JoinArr(wf.LogEst(ws.Range("K1:K5"), ws.Range("H1:H5")))'),
    ("Trend", 'JoinArr(wf.Trend(ws.Range("I1:I5"), ws.Range("H1:H5")))', 'JoinArr(wf.Trend(ws.Range("K1:K5"), ws.Range("H1:H5"), ws.Range("H1:H3")))'),
    ("Growth", 'JoinArr(wf.Growth(ws.Range("L1:L5"), ws.Range("H1:H5")))', 'JoinArr(wf.Growth(ws.Range("L1:L5"), ws.Range("H1:H5"), ws.Range("H1:H3")))'),
    ("AmorLinc", "wf.AmorLinc(2400, DateSerial(2024, 8, 19), DateSerial(2024, 12, 31), 300, 1, 0.15, 1)", "wf.AmorLinc(5000, DateSerial(2025, 3, 1), DateSerial(2025, 12, 31), 500, 2, 0.2, 0)"),
]

VBA_TEMPLATE = """Option Explicit

Private Function Fmt(ByVal v As Variant) As String
    If VarType(v) = vbDouble Or VarType(v) = vbSingle Then
        Fmt = Format(CDbl(v), "0.0000000E+00")
    Else
        Fmt = CStr(v)
    End If
End Function

Private Function JoinArr(ByVal a As Variant) As String
    Dim i As Long, j As Long, s As String, dims As Long
    On Error Resume Next
    j = UBound(a, 2)
    If Err.Number = 0 Then dims = 2 Else dims = 1
    Err.Clear
    On Error GoTo 0
    If dims = 1 Then
        For i = LBound(a) To UBound(a)
            If Len(s) > 0 Then s = s & ","
            s = s & Fmt(a(i))
        Next i
    Else
        For i = LBound(a, 1) To UBound(a, 1)
            If i > LBound(a, 1) Then s = s & ";"
            For j = LBound(a, 2) To UBound(a, 2)
                If j > LBound(a, 2) Then s = s & ","
                s = s & Fmt(a(i, j))
            Next j
        Next i
    End If
    JoinArr = s
End Function

Public Sub SeedSheet(ByVal ws As Worksheet)
    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "Score": ws.Range("C1").Value = "Weight"
    ws.Range("A2").Value = "A": ws.Range("B2").Value = 10: ws.Range("C2").Value = 2
    ws.Range("A3").Value = "B": ws.Range("B3").Value = 20: ws.Range("C3").Value = 4
    ws.Range("A4").Value = "A": ws.Range("B4").Value = 30: ws.Range("C4").Value = 6
    ws.Range("A5").Value = "B": ws.Range("B5").Value = 40: ws.Range("C5").Value = 8
    ws.Range("A6").Value = "C": ws.Range("B6").Value = 50: ws.Range("C6").Value = 10
    ws.Range("E1").Value = "Cat": ws.Range("E2").Value = "A"
    ws.Range("F1").Value = "Cat": ws.Range("F2").Value = "B"
    ws.Range("G1").Value = "Cat": ws.Range("G2").Value = "C"
    ws.Range("H1").Value = 1: ws.Range("H2").Value = 2: ws.Range("H3").Value = 3: ws.Range("H4").Value = 4: ws.Range("H5").Value = 5
    ws.Range("I1").Value = 2: ws.Range("I2").Value = 4: ws.Range("I3").Value = 5: ws.Range("I4").Value = 4: ws.Range("I5").Value = 5
    ws.Range("J1").Value = 0.1: ws.Range("J2").Value = 0.2: ws.Range("J3").Value = 0.4: ws.Range("J4").Value = 0.2: ws.Range("J5").Value = 0.1
    ws.Range("K1").Value = 3: ws.Range("K2").Value = 5: ws.Range("K3").Value = 7: ws.Range("K4").Value = 9: ws.Range("K5").Value = 11
    ws.Range("L1").Value = 2: ws.Range("L2").Value = 4: ws.Range("L3").Value = 8: ws.Range("L4").Value = 16: ws.Range("L5").Value = 32
    ws.Range("M2").Value = True: ws.Range("M3").Value = False: ws.Range("M4").Value = True: ws.Range("M5").Value = False: ws.Range("M6").Value = True
    ws.Range("N2").Value = False: ws.Range("N3").Value = True: ws.Range("N4").Value = False: ws.Range("N5").Value = True: ws.Range("N6").Value = False
End Sub

Public Function RunEarly(ByVal which As Long, ByVal rnd As Long) As String
    Dim ws As Worksheet, wf As WorksheetFunction
    Set ws = ActiveSheet
    If ws.Range("A1").Value <> "Cat" Then SeedSheet ws
    Set wf = Application.WorksheetFunction
    On Error GoTo Failed
    RunEarly = EvalOne(ws, wf, which, rnd)
    Exit Function
Failed:
    RunEarly = "ERR " & Err.Number
End Function

Public Function RunLate(ByVal which As Long, ByVal rnd As Long) As String
    Dim ws As Worksheet, wf As Object
    Set ws = ActiveSheet
    If ws.Range("A1").Value <> "Cat" Then SeedSheet ws
    Set wf = Application.WorksheetFunction
    On Error GoTo Failed
    RunLate = EvalOne(ws, wf, which, rnd)
    Exit Function
Failed:
    RunLate = "ERR " & Err.Number
End Function

Private Function EvalOne(ByVal ws As Worksheet, ByVal wf As Object, ByVal which As Long, ByVal rnd As Long) As String
    Select Case which
%(cases)s
    End Select
End Function
"""


def build_source() -> str:
    blocks = []
    for idx, (_, r1, r2) in enumerate(SPECS):
        blocks.append(
            f"    Case {idx}\n"
            f"        If rnd = 1 Then\n"
            f"            EvalOne = Fmt({r1})\n"
            f"        Else\n"
            f"            EvalOne = Fmt({r2})\n"
            f"        End If"
        )
    return VBA_TEMPLATE % {"cases": "\n".join(blocks)}


def main() -> None:
    from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

    source = build_source()

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(source, name="WFVerify2")
    predicted: dict[str, dict[str, str]] = {}
    for idx, (name, _, _) in enumerate(SPECS):
        predicted[name] = {
            "r1_early": str(app.run("WFVerify2.RunEarly", idx, 1)),
            "r1_late": str(app.run("WFVerify2.RunLate", idx, 1)),
            "r2_early": str(app.run("WFVerify2.RunEarly", idx, 2)),
            "r2_late": str(app.run("WFVerify2.RunLate", idx, 2)),
        }
    print(f"Predicted {len(SPECS)} WorksheetFunction methods x 2 rounds x 2 bindings.", flush=True)

    measured: dict[str, dict[str, str]] = {}
    matches: list[str] = []
    mismatches: list[tuple[str, dict[str, str], dict[str, str]]] = []
    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for idx, (name, _, _) in enumerate(SPECS):
            row: dict[str, str] = {}
            for key, fn, rnd in (
                ("r1_early", "RunEarly", 1),
                ("r1_late", "RunLate", 1),
                ("r2_early", "RunEarly", 2),
                ("r2_late", "RunLate", 2),
            ):
                try:
                    done = excel.run_vba(source, fn, (idx, rnd), timeout=30.0, line_numbers=False)
                    row[key] = (
                        str(done.value)
                        if done.ok and not done.dialogs
                        else f"STOPPED {done.outcome} {done.error}"
                    )
                except HarnessError as exc:
                    row[key] = f"STOPPED {exc}"
            measured[name] = row
            if row == predicted[name]:
                matches.append(name)
            else:
                mismatches.append((name, predicted[name], row))
                print(f"DIFF {name}: pred={predicted[name]} excel={row}", flush=True)

    print(f"\nEXACT MATCHES (both rounds, early+late): {len(matches)}/{len(SPECS)}")
    print(f"MISMATCHES: {len(mismatches)}")
    record = {
        "measured_at": datetime.now(timezone.utc).isoformat(),
        "source": source,
        "methods": [name for name, _, _ in SPECS],
        "matches": matches,
        "mismatches": [{"name": n, "predicted": p, "excel": e} for n, p, e in mismatches],
        "cases": [[name, measured[name]] for name, _, _ in SPECS],
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
