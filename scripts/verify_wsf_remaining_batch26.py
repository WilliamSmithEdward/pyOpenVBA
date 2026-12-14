"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 26:
Remaining zero-gap PARTIAL WorksheetFunction members (80+ functions).
"""

from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

from pyopenvba.apps.excel import ExcelApplication

OUT = Path("tests/fixtures/wsf_remaining_verify_batch26.json")

# Setup puts sample ranges on ws:
# A1:A5 = 10, 20, 30, 40, 50
# B1:B5 = "a", "b", "a", "c", "b"
# C1:C5 = 1, 2, 3, 4, 5
# D1:D5 = 2, 4, 5, 4, 5
# E1:E5 = DateSerial(2024,1,1)..DateSerial(2024,5,1) (monthly)
# F1:F5 = 100, 110, 120, 130, 140
# G1:H3 = 1, "one"; 2, "two"; 3, "three"
WSF_SETUP = (
    'ws.Range("A1:A5").Value = Application.Transpose(Array(10, 20, 30, 40, 50))\n'
    'ws.Range("B1:B5").Value = Application.Transpose(Array("a", "b", "a", "c", "b"))\n'
    'ws.Range("C1:C5").Value = Application.Transpose(Array(1, 2, 3, 4, 5))\n'
    'ws.Range("D1:D5").Value = Application.Transpose(Array(2, 4, 5, 4, 5))\n'
    'ws.Range("E1").Value = DateSerial(2024, 1, 1): ws.Range("E2").Value = DateSerial(2024, 2, 1)\n'
    'ws.Range("E3").Value = DateSerial(2024, 3, 1): ws.Range("E4").Value = DateSerial(2024, 4, 1)\n'
    'ws.Range("E5").Value = DateSerial(2024, 5, 1)\n'
    'ws.Range("F1:F5").Value = Application.Transpose(Array(100, 110, 120, 130, 140))\n'
    'ws.Range("G1").Value = 1: ws.Range("H1").Value = "one"\n'
    'ws.Range("G2").Value = 2: ws.Range("H2").Value = "two"\n'
    'ws.Range("G3").Value = 3: ws.Range("H3").Value = "three"\n'
    'ws.Range("I1:K2").Value = Array(Array(1, 2, 3), Array("x", "y", "z"))\n'
    'Dim x As WorksheetFunction: Set x = Application.WorksheetFunction\n'
)

WSF_CASES: list[tuple[str, str, str]] = [
    ("Aggregate", 'ans = CStr(x.Aggregate(9, 4, ws.Range("A1:A5")))', 'ans = CStr(x.Aggregate(1, 4, ws.Range("A1:A5")))'),
    ("AverageIf", 'ans = CStr(x.AverageIf(ws.Range("B1:B5"), "a", ws.Range("A1:A5")))', 'ans = CStr(x.AverageIf(ws.Range("A1:A5"), ">20"))'),
    ("BesselI", "ans = CStr(Round(x.BesselI(1.5, 1), 8))", "ans = CStr(Round(x.BesselI(2, 0), 8))"),
    ("BesselJ", "ans = CStr(Round(x.BesselJ(1.9, 2), 8))", "ans = CStr(Round(x.BesselJ(1, 0), 8))"),
    ("BesselK", "ans = CStr(Round(x.BesselK(1.5, 1), 8))", "ans = CStr(Round(x.BesselK(2, 0), 8))"),
    ("BesselY", "ans = CStr(Round(x.BesselY(2.5, 1), 8))", "ans = CStr(Round(x.BesselY(2, 0), 8))"),
    ("Beta_Dist", "ans = CStr(Round(x.Beta_Dist(2, 8, 10, True, 1, 3), 8))", "ans = CStr(Round(x.Beta_Dist(2, 8, 10, False, 1, 3), 8))"),
    ("BetaDist", "ans = CStr(Round(x.BetaDist(2, 8, 10, 1, 3), 8))", "ans = CStr(Round(x.BetaDist(0.5, 2, 3), 8))"),
    ("Bin2Hex", 'ans = x.Bin2Hex("11111011", 4)', 'ans = x.Bin2Hex("1110")'),
    ("Binom_Dist", "ans = CStr(Round(x.Binom_Dist(6, 10, 0.5, False), 8))", "ans = CStr(Round(x.Binom_Dist(6, 10, 0.5, True), 8))"),
    ("BinomDist", "ans = CStr(Round(x.BinomDist(6, 10, 0.5, False), 8))", "ans = CStr(Round(x.BinomDist(6, 10, 0.5, True), 8))"),
    ("ChiDist", "ans = CStr(Round(x.ChiDist(18.307, 10), 8))", "ans = CStr(Round(x.ChiDist(5, 3), 8))"),
    ("ChiInv", "ans = CStr(Round(x.ChiInv(0.05, 10), 6))", "ans = CStr(Round(x.ChiInv(0.1, 5), 6))"),
    ("ChiSq_Dist", "ans = CStr(Round(x.ChiSq_Dist(0.5, 1, True), 8))", "ans = CStr(Round(x.ChiSq_Dist(2, 3, False), 8))"),
    ("ChiSq_Dist_RT", "ans = CStr(Round(x.ChiSq_Dist_RT(18.307, 10), 8))", "ans = CStr(Round(x.ChiSq_Dist_RT(5, 3), 8))"),
    ("ChiSq_Inv", "ans = CStr(Round(x.ChiSq_Inv(0.93, 1), 6))", "ans = CStr(Round(x.ChiSq_Inv(0.5, 4), 6))"),
    ("Choose", 'ans = CStr(x.Choose(2, "a", "b", "c"))', 'ans = CStr(x.Choose(3, 10, 20, 30))'),
    ("Complex", 'ans = x.Complex(3, 4)', 'ans = x.Complex(3, -4, "j")'),
    ("Confidence", "ans = CStr(Round(x.Confidence(0.05, 2.5, 50), 8))", "ans = CStr(Round(x.Confidence(0.01, 1.2, 25), 8))"),
    ("Confidence_Norm", "ans = CStr(Round(x.Confidence_Norm(0.05, 2.5, 50), 8))", "ans = CStr(Round(x.Confidence_Norm(0.01, 1.2, 25), 8))"),
    ("Confidence_T", "ans = CStr(Round(x.Confidence_T(0.05, 1, 50), 8))", "ans = CStr(Round(x.Confidence_T(0.1, 2, 10), 8))"),
    ("CountIf", 'ans = CStr(x.CountIf(ws.Range("B1:B5"), "a"))', 'ans = CStr(x.CountIf(ws.Range("A1:A5"), ">=30"))'),
    ("Dec2Bin", "ans = x.Dec2Bin(9, 4)", "ans = x.Dec2Bin(15)"),
    ("Dec2Hex", "ans = x.Dec2Hex(100, 4)", "ans = x.Dec2Hex(255)"),
    ("Disc", "ans = CStr(Round(x.Disc(DateSerial(2024, 1, 25), DateSerial(2024, 6, 15), 97.975, 100, 2), 8))", "ans = CStr(Round(x.Disc(DateSerial(2024, 1, 1), DateSerial(2024, 7, 1), 95, 100, 0), 8))"),
    ("ErfC", "ans = CStr(Round(x.ErfC(1), 8))", "ans = CStr(Round(x.ErfC(0.5), 8))"),
    ("ErfC_Precise", "ans = CStr(Round(x.ErfC_Precise(1), 8))", "ans = CStr(Round(x.ErfC_Precise(0.5), 8))"),
    ("F_Dist_RT", "ans = CStr(Round(x.F_Dist_RT(15.20686486, 6, 4), 8))", "ans = CStr(Round(x.F_Dist_RT(3, 5, 10), 8))"),
    ("F_Inv", "ans = CStr(Round(x.F_Inv(0.99, 6, 4), 6))", "ans = CStr(Round(x.F_Inv(0.5, 5, 10), 6))"),
    ("FDist", "ans = CStr(Round(x.FDist(15.20686486, 6, 4), 8))", "ans = CStr(Round(x.FDist(3, 5, 10), 8))"),
    ("Forecast_Linear", 'ans = CStr(Round(x.Forecast_Linear(6, ws.Range("D1:D5"), ws.Range("C1:C5")), 8))', 'ans = CStr(Round(x.Forecast_Linear(0, ws.Range("A1:A5"), ws.Range("C1:C5")), 8))'),
    ("Forecast_ETS", 'ans = CStr(Round(x.Forecast_ETS(DateSerial(2024, 6, 1), ws.Range("F1:F5"), ws.Range("E1:E5")), 4))', 'ans = CStr(Round(x.Forecast_ETS(DateSerial(2024, 7, 1), ws.Range("F1:F5"), ws.Range("E1:E5")), 4))'),
    ("Forecast_ETS_ConfInt", 'ans = CStr(Round(x.Forecast_ETS_ConfInt(DateSerial(2024, 6, 1), ws.Range("F1:F5"), ws.Range("E1:E5")), 4))', 'ans = CStr(Round(x.Forecast_ETS_ConfInt(DateSerial(2024, 7, 1), ws.Range("F1:F5"), ws.Range("E1:E5"), 0.9), 4))'),
    ("Forecast_ETS_Seasonality", 'ans = CStr(x.Forecast_ETS_Seasonality(ws.Range("F1:F5"), ws.Range("E1:E5")))', 'ans = CStr(x.Forecast_ETS_Seasonality(ws.Range("A1:A5"), ws.Range("C1:C5")))'),
    ("Forecast_ETS_STAT", 'ans = CStr(Round(x.Forecast_ETS_STAT(ws.Range("F1:F5"), ws.Range("E1:E5"), 1), 4))', 'ans = CStr(Round(x.Forecast_ETS_STAT(ws.Range("F1:F5"), ws.Range("E1:E5"), 8), 4))'),
    ("Gamma_Dist", "ans = CStr(Round(x.Gamma_Dist(10, 9, 2, False), 8))", "ans = CStr(Round(x.Gamma_Dist(10, 9, 2, True), 8))"),
    ("Gcd", "ans = CStr(x.Gcd(24, 36))", "ans = CStr(x.Gcd(7, 1))"),
    ("HLookup", 'ans = CStr(x.HLookup(2, ws.Range("I1:K2"), 2, False))', 'ans = CStr(x.HLookup(3, ws.Range("I1:K2"), 2, False))'),
    ("ImPower", 'ans = x.ImPower("2+3i", 2)', 'ans = x.ImPower("1+i", 3)'),
    ("ImSec", 'ans = Left(x.ImSec("4+3i"), 8)', 'ans = Left(x.ImSec("1"), 8)'),
    ("ImSub", 'ans = x.ImSub("13+4i", "5+3i")', 'ans = x.ImSub("3+2i", "1-i")'),
    ("Index", 'ans = CStr(x.Index(ws.Range("A1:A5"), 3))', 'ans = CStr(x.Index(ws.Range("G1:H3"), 2, 2))'),
    ("Lcm", "ans = CStr(x.Lcm(5, 2))", "ans = CStr(x.Lcm(24, 36))"),
    ("Lookup", 'ans = CStr(x.Lookup(2, ws.Range("G1:G3"), ws.Range("H1:H3")))', 'ans = CStr(x.Lookup(3, ws.Range("G1:H3")))'),
    ("Match", 'ans = CStr(x.Match(30, ws.Range("A1:A5"), 0))', 'ans = CStr(x.Match("b", ws.Range("B1:B5"), 0))'),
    ("MaxIfs", 'ans = CStr(x.MaxIfs(ws.Range("A1:A5"), ws.Range("B1:B5"), "b"))', 'ans = CStr(x.MaxIfs(ws.Range("A1:A5"), ws.Range("B1:B5"), "a"))'),
    ("MinIfs", 'ans = CStr(x.MinIfs(ws.Range("A1:A5"), ws.Range("B1:B5"), "b"))', 'ans = CStr(x.MinIfs(ws.Range("A1:A5"), ws.Range("B1:B5"), "a"))'),
    ("MultiNomial", "ans = CStr(x.MultiNomial(2, 3, 4))", "ans = CStr(x.MultiNomial(1, 2, 3))"),
    ("Oct2Bin", 'ans = x.Oct2Bin("3", 3)', 'ans = x.Oct2Bin("7")'),
    ("Oct2Hex", 'ans = x.Oct2Hex("100", 4)', 'ans = x.Oct2Hex("77")'),
    ("PercentRank_Exc", 'ans = CStr(Round(x.PercentRank_Exc(ws.Range("A1:A5"), 30), 6))', 'ans = CStr(Round(x.PercentRank_Exc(ws.Range("A1:A5"), 20), 6))'),
    ("Permutationa", "ans = CStr(x.Permutationa(3, 2))", "ans = CStr(x.Permutationa(4, 3))"),
    ("Pi", "ans = CStr(Round(x.Pi, 10))", "ans = TypeName(x.Pi)"),
    ("Prob", 'ws.Range("L1:L3").Value = Application.Transpose(Array(0.2, 0.3, 0.5)): ans = CStr(Round(x.Prob(ws.Range("G1:G3"), ws.Range("L1:L3"), 1, 2), 8))', 'ws.Range("L1:L3").Value = Application.Transpose(Array(0.2, 0.3, 0.5)): ans = CStr(Round(x.Prob(ws.Range("G1:G3"), ws.Range("L1:L3"), 2), 8))'),
    ("RandBetween", "ans = CStr(x.RandBetween(7, 7))", "ans = CStr(x.RandBetween(-3, -3))"),
    ("Rank_Avg", 'ans = CStr(x.Rank_Avg(30, ws.Range("A1:A5")))', 'ans = CStr(x.Rank_Avg(4, ws.Range("D1:D5"), 1))'),
    ("Rank_Eq", 'ans = CStr(x.Rank_Eq(30, ws.Range("A1:A5")))', 'ans = CStr(x.Rank_Eq(4, ws.Range("D1:D5"), 1))'),
    ("Rate", "ans = CStr(Round(x.Rate(48, -200, 8000), 8))", "ans = CStr(Round(x.Rate(12, -100, 1000), 8))"),
    ("Rri", "ans = CStr(Round(x.Rri(96, 10000, 11000), 8))", "ans = CStr(Round(x.Rri(10, 100, 200), 8))"),
    ("Sequence", "Dim a As Variant: a = x.Sequence(2, 3, 1, 2): ans = CStr(a(1, 1)) & \",\" & CStr(a(2, 3))", "Dim a As Variant: a = x.Sequence(3): ans = CStr(UBound(a, 1))"),
    ("SeriesSum", "ans = CStr(Round(x.SeriesSum(2, 0, 1, Array(1, 2, 3)), 8))", "ans = CStr(Round(x.SeriesSum(3, 1, 2, Array(1, 1)), 8))"),
    ("Subtotal", 'ans = CStr(x.Subtotal(9, ws.Range("A1:A5")))', 'ans = CStr(x.Subtotal(1, ws.Range("A1:A5")))'),
    ("SumIf", 'ans = CStr(x.SumIf(ws.Range("B1:B5"), "a", ws.Range("A1:A5")))', 'ans = CStr(x.SumIf(ws.Range("A1:A5"), ">20"))'),
    ("T_Dist_2T", "ans = CStr(Round(x.T_Dist_2T(1.959999998, 60), 8))", "ans = CStr(Round(x.T_Dist_2T(2, 10), 8))"),
    ("T_Dist_RT", "ans = CStr(Round(x.T_Dist_RT(1.959999998, 60), 8))", "ans = CStr(Round(x.T_Dist_RT(2, 10), 8))"),
    ("T_Inv", "ans = CStr(Round(x.T_Inv(0.75, 2), 6))", "ans = CStr(Round(x.T_Inv(0.95, 10), 6))"),
    ("T_Inv_2T", "ans = CStr(Round(x.T_Inv_2T(0.546449, 60), 6))", "ans = CStr(Round(x.T_Inv_2T(0.05, 10), 6))"),
    ("T_Test", 'ans = CStr(Round(x.T_Test(ws.Range("C1:C5"), ws.Range("D1:D5"), 2, 1), 8))', 'ans = CStr(Round(x.T_Test(ws.Range("C1:C5"), ws.Range("D1:D5"), 1, 2), 8))'),
    ("TDist", "ans = CStr(Round(x.TDist(1.959999998, 60, 2), 8))", "ans = CStr(Round(x.TDist(2, 10, 1), 8))"),
    ("TInv", "ans = CStr(Round(x.TInv(0.546449, 60), 6))", "ans = CStr(Round(x.TInv(0.05, 10), 6))"),
    ("VLookup", 'ans = CStr(x.VLookup(2, ws.Range("G1:H3"), 2, False))', 'ans = CStr(x.VLookup(3, ws.Range("G1:H3"), 2, False))'),
    ("WeekNum", "ans = CStr(x.WeekNum(DateSerial(2024, 3, 9)))", "ans = CStr(x.WeekNum(DateSerial(2024, 3, 9), 2))"),
    ("XLookup", 'ans = CStr(x.XLookup(2, ws.Range("G1:G3"), ws.Range("H1:H3")))', 'ans = CStr(x.XLookup(99, ws.Range("G1:G3"), ws.Range("H1:H3"), "NF"))'),
    ("Z_Test", 'ans = CStr(Round(x.Z_Test(ws.Range("A1:A5"), 25), 8))', 'ans = CStr(Round(x.Z_Test(ws.Range("A1:A5"), 25, 10), 8))'),
    ("ZTest", 'ans = CStr(Round(x.ZTest(ws.Range("A1:A5"), 25), 8))', 'ans = CStr(Round(x.ZTest(ws.Range("A1:A5"), 25, 10), 8))'),
    ("Unique", 'Dim a As Variant: a = x.Unique(ws.Range("B1:B5")): ans = CStr(UBound(a, 1))', 'Dim a As Variant: a = x.Unique(ws.Range("B1:B5")): ans = CStr(a(1, 1))'),
    ("Filter", 'Dim a As Variant: a = x.Filter(ws.Range("A1:A5"), Array(True, False, True, False, False)): ans = CStr(UBound(a, 1))', 'Dim a As Variant: a = x.Filter(ws.Range("A1:A5"), Array(False, False, False, False, False), "none"): ans = CStr(a)'),
    ("SortBy", 'Dim a As Variant: a = x.SortBy(ws.Range("B1:B5"), ws.Range("A1:A5"), -1): ans = CStr(a(1, 1))', 'Dim a As Variant: a = x.SortBy(ws.Range("A1:A5"), ws.Range("C1:C5"), -1): ans = CStr(a(1, 1))'),
    ("LinEst", 'Dim a As Variant: a = x.LinEst(ws.Range("A1:A5"), ws.Range("C1:C5")): ans = CStr(Round(a(1), 6))', 'Dim a As Variant: a = x.LinEst(ws.Range("A1:A5"), ws.Range("C1:C5")): ans = CStr(Round(a(2), 6))'),
    ("LogEst", 'Dim a As Variant: a = x.LogEst(ws.Range("A1:A5"), ws.Range("C1:C5")): ans = CStr(Round(a(1), 6))', 'Dim a As Variant: a = x.LogEst(ws.Range("A1:A5"), ws.Range("C1:C5")): ans = CStr(Round(a(2), 6))'),
    ("Trend", 'Dim a As Variant: a = x.Trend(ws.Range("A1:A5"), ws.Range("C1:C5"), Array(6)): ans = CStr(Round(a(1), 6))', 'Dim a As Variant: a = x.Trend(ws.Range("A1:A5"), ws.Range("C1:C5"), Array(0)): ans = CStr(Round(a(1), 6))'),
    ("Growth", 'Dim a As Variant: a = x.Growth(ws.Range("A1:A5"), ws.Range("C1:C5"), Array(6)): ans = CStr(Round(a(1), 4))', 'Dim a As Variant: a = x.Growth(ws.Range("A1:A5"), ws.Range("C1:C5"), Array(1)): ans = CStr(Round(a(1), 4))'),
    ("RandArray", "Dim a As Variant: a = x.RandArray(2, 3): ans = CStr(UBound(a, 1)) & \",\" & CStr(UBound(a, 2))", "Dim a As Variant: a = x.RandArray(2, 2, 5, 5, True): ans = CStr(a(1, 1))"),
]


def build_module(cases: list[tuple[str, str, str]]) -> str:
    setup_lines = [ln for ln in WSF_SETUP.strip().splitlines() if ln.strip()]
    lines: list[str] = ["Option Explicit", ""]
    for idx, (_mem, r1, r2) in enumerate(cases):
        for suffix, late in (("E", False), ("L", True)):
            for rnd, body in ((1, r1), (2, r2)):
                lines.append(f"Private Function M_{idx}_{rnd}_{suffix}(ByVal ws As Worksheet) As String")
                lines.append("    Dim ans As String")
                lines.append("    On Error GoTo Failed")
                if late:
                    lines.append("    Dim x As Object: Set x = Application.WorksheetFunction")
                else:
                    lines.append("    Dim x As WorksheetFunction: Set x = Application.WorksheetFunction")
                lines.append(f"    {body}")
                lines.append(f"    M_{idx}_{rnd}_{suffix} = ans")
                lines.append("    Exit Function")
                lines.append("Failed:")
                lines.append(f'    M_{idx}_{rnd}_{suffix} = "ERR " & Err.Number')
                lines.append("End Function")
                lines.append("")

    for fn_name, suffix in (("RunEarly", "E"), ("RunLate", "L")):
        lines.append(f"Public Function {fn_name}(ByVal rnd As Long) As String")
        lines.append("    Dim wb As Workbook: Set wb = Application.Workbooks.Add")
        lines.append("    Dim ws As Worksheet: Set ws = wb.Worksheets(1)")
        for sl in setup_lines[:-1]:
            lines.append(f"    {sl}")
        lines.append('    Dim out As String: out = ""')
        for idx, (mem, _r1, _r2) in enumerate(cases):
            lines.append(
                f'    If rnd = 1 Then out = out & "{mem}=" & M_{idx}_1_{suffix}(ws) & vbLf Else out = out & "{mem}=" & M_{idx}_2_{suffix}(ws) & vbLf'
            )
        lines.append("    wb.Close SaveChanges:=False")
        lines.append(f"    {fn_name} = out")
        lines.append("End Function")
        lines.append("")
    return "\n".join(lines)


def parse_report(raw: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in raw.replace("\r\n", "\n").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


def main() -> None:
    # Split into 2 chunks of ~42 so VBA module size stays compact
    chunks = [
        ("WSF_Part1", WSF_CASES[:42]),
        ("WSF_Part2", WSF_CASES[42:]),
    ]
    sources: dict[str, str] = {}
    predicted: dict[str, dict[str, dict[str, str]]] = {}
    total_rows = 0

    print("Predicting in ExcelApplication...", flush=True)
    for name, cases in chunks:
        members = [c[0] for c in cases]
        total_rows += len(members)
        src = build_module(cases)
        sources[name] = src
        reports: dict[str, dict[str, str]] = {}
        for tag, fn, rnd in (
            ("r1_early", "RunEarly", 1),
            ("r1_late", "RunLate", 1),
            ("r2_early", "RunEarly", 2),
            ("r2_late", "RunLate", 2),
        ):
            app = ExcelApplication(sandbox=False)
            app.add_workbook()
            app.add_module(src, name="Probe")
            res = str(app.run(f"Probe.{fn}", rnd))
            reports[tag] = parse_report(res)
        predicted[name] = {
            m: {tag: reports[tag].get(m, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
            for m in members
        }
        print(f"  predicted {name}: {len(members)} members", flush=True)

    measured: dict[str, dict[str, dict[str, str]]] = {}
    matches: list[list[str]] = []
    mismatches: list[dict[str, object]] = []

    print("\nMeasuring in live Excel...", flush=True)
    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for name, cases in chunks:
            members = [c[0] for c in cases]
            src = sources[name]
            reports = {}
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
                if row == predicted[name][m]:
                    matches.append(["WorksheetFunction", m])
                    cls_match += 1
                else:
                    mismatches.append({
                        "group": name,
                        "object": "WorksheetFunction",
                        "member": m,
                        "predicted": predicted[name][m],
                        "excel": row,
                    })
            measured[name] = cls_meas
            print(f"  {name} (WorksheetFunction): {cls_match}/{len(members)} exact matches", flush=True)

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
