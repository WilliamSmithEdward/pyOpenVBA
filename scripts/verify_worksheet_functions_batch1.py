"""Two consecutive fresh held-out live Excel verification rounds for 60 zero-gap
PARTIAL WorksheetFunction methods (both early-bound and late-bound).

Every case is predicted by pyOpenVBA's ExcelApplication FIRST, then measured in
live Excel via pyvbaharness. Only methods that match live Excel identically
across both fresh rounds (both early-bound and late-bound) qualify for VERIFIED.
"""
from __future__ import annotations

import json
import sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pyopenvba.apps.excel import ExcelApplication

OUT = ROOT / "tests/fixtures/worksheet_function_verify_batch1.json"

# (member_name, round1_expr, round2_expr) -- each expression uses `wf` (early or late bound)
# and evaluates to a formatted string via Fmt(...) so floats compare to 9 significant digits.
SPECS: list[tuple[str, str, str]] = [
    ("Pi", "wf.Pi()", "wf.Pi() * 2"),
    ("Quotient", "wf.Quotient(17, 5)", "wf.Quotient(-23, 4)"),
    ("MultiNomial", "wf.MultiNomial(2, 3, 4)", "wf.MultiNomial(1, 5, 2)"),
    ("Permutationa", "wf.Permutationa(3, 2)", "wf.Permutationa(5, 3)"),
    ("Delta", "wf.Delta(5, 5) & \",\" & wf.Delta(5, 4)", "wf.Delta(0) & \",\" & wf.Delta(-3, -3)"),
    ("GeStep", "wf.GeStep(5, 4) & \",\" & wf.GeStep(3, 4)", "wf.GeStep(-1) & \",\" & wf.GeStep(0, 0)"),
    ("Bin2Hex", 'wf.Bin2Hex("1111011")', 'wf.Bin2Hex("101010", 4)'),
    ("Dec2Bin", "wf.Dec2Bin(42)", "wf.Dec2Bin(19, 8)"),
    ("Dec2Hex", "wf.Dec2Hex(255)", "wf.Dec2Hex(4095, 4)"),
    ("Oct2Bin", 'wf.Oct2Bin("73")', 'wf.Oct2Bin("17", 8)'),
    ("Oct2Hex", 'wf.Oct2Hex("77")', 'wf.Oct2Hex("123", 4)'),
    ("EDate", "wf.EDate(DateSerial(2024, 1, 31), 1)", "wf.EDate(DateSerial(2025, 6, 15), -4)"),
    ("EoMonth", "wf.EoMonth(DateSerial(2024, 2, 10), 0)", "wf.EoMonth(DateSerial(2025, 1, 15), 3)"),
    ("WeekNum", "wf.WeekNum(DateSerial(2025, 3, 15), 1)", "wf.WeekNum(DateSerial(2026, 7, 4), 2)"),
    ("NetworkDays_Intl", "wf.NetworkDays_Intl(DateSerial(2025, 1, 1), DateSerial(2025, 1, 31), 1)", "wf.NetworkDays_Intl(DateSerial(2025, 3, 1), DateSerial(2025, 3, 20), 7)"),
    ("WorkDay_Intl", "wf.WorkDay_Intl(DateSerial(2025, 1, 2), 10, 1)", "wf.WorkDay_Intl(DateSerial(2025, 4, 1), -7, 11)"),
    ("Erf", "wf.Erf(0.75)", "wf.Erf(0.25, 1.25)"),
    ("ErfC", "wf.ErfC(0.5)", "wf.ErfC(1.5)"),
    ("ErfC_Precise", "wf.ErfC_Precise(0.8)", "wf.ErfC_Precise(1.2)"),
    ("BesselI", "wf.BesselI(1.5, 1)", "wf.BesselI(2.2, 2)"),
    ("BesselJ", "wf.BesselJ(1.9, 2)", "wf.BesselJ(0.7, 0)"),
    ("BesselK", "wf.BesselK(1.5, 1)", "wf.BesselK(2.5, 2)"),
    ("BesselY", "wf.BesselY(2.5, 1)", "wf.BesselY(1.2, 0)"),
    ("Nominal", "wf.Nominal(0.053543, 4)", "wf.Nominal(0.0825, 12)"),
    ("Rri", "wf.Rri(8, 10000, 11000)", "wf.Rri(12, 5000, 9500)"),
    ("Rate", "wf.Rate(48, -200, 8000)", "wf.Rate(60, -350, 18000, 0, 1)"),
    ("CumIPmt", "wf.CumIPmt(0.09 / 12, 360, 125000, 13, 24, 0)", "wf.CumIPmt(0.06 / 12, 180, 200000, 1, 12, 0)"),
    ("CumPrinc", "wf.CumPrinc(0.09 / 12, 360, 125000, 13, 24, 0)", "wf.CumPrinc(0.06 / 12, 180, 200000, 1, 12, 0)"),
    ("Disc", "wf.Disc(DateSerial(2025, 1, 25), DateSerial(2025, 6, 15), 97.975, 100, 2)", "wf.Disc(DateSerial(2024, 3, 1), DateSerial(2024, 9, 1), 96.5, 100, 0)"),
    ("IntRate", "wf.IntRate(DateSerial(2025, 2, 15), DateSerial(2025, 5, 15), 1000000, 1014420, 2)", "wf.IntRate(DateSerial(2024, 1, 1), DateSerial(2024, 7, 1), 50000, 51800, 0)"),
    ("Price", "wf.Price(DateSerial(2025, 2, 15), DateSerial(2034, 11, 15), 0.0575, 0.065, 100, 2, 0)", "wf.Price(DateSerial(2024, 6, 1), DateSerial(2030, 6, 1), 0.04, 0.05, 100, 4, 1)"),
    ("PriceDisc", "wf.PriceDisc(DateSerial(2025, 2, 16), DateSerial(2025, 3, 1), 0.0525, 100, 2)", "wf.PriceDisc(DateSerial(2024, 4, 1), DateSerial(2024, 10, 1), 0.04, 100, 0)"),
    ("PriceMat", "wf.PriceMat(DateSerial(2025, 2, 15), DateSerial(2025, 4, 13), DateSerial(2024, 11, 11), 0.061, 0.061, 0)", "wf.PriceMat(DateSerial(2025, 3, 1), DateSerial(2025, 9, 1), DateSerial(2024, 9, 1), 0.05, 0.055, 2)"),
    ("TBillYield", "wf.TBillYield(DateSerial(2025, 3, 31), DateSerial(2025, 6, 1), 98.45)", "wf.TBillYield(DateSerial(2024, 1, 15), DateSerial(2024, 4, 15), 99.1)"),
    ("YieldDisc", "wf.YieldDisc(DateSerial(2025, 2, 16), DateSerial(2025, 3, 1), 99.795, 100, 2)", "wf.YieldDisc(DateSerial(2024, 5, 1), DateSerial(2024, 11, 1), 97.5, 100, 0)"),
    ("YieldMat", "wf.YieldMat(DateSerial(2025, 3, 15), DateSerial(2025, 11, 3), DateSerial(2024, 11, 8), 0.0625, 100.0123, 0)", "wf.YieldMat(DateSerial(2025, 1, 10), DateSerial(2025, 7, 10), DateSerial(2024, 7, 10), 0.045, 99.5, 2)"),
    ("Duration", "wf.Duration(DateSerial(2025, 7, 1), DateSerial(2033, 1, 1), 0.08, 0.09, 2, 1)", "wf.Duration(DateSerial(2024, 1, 1), DateSerial(2029, 1, 1), 0.05, 0.06, 4, 0)"),
    ("AccrInt", "wf.AccrInt(DateSerial(2024, 3, 1), DateSerial(2024, 8, 31), DateSerial(2024, 5, 1), 0.1, 1000, 2, 0)", "wf.AccrInt(DateSerial(2025, 1, 1), DateSerial(2025, 7, 1), DateSerial(2025, 4, 1), 0.06, 5000, 4, 1)"),
    ("DollarFr", "wf.DollarFr(1.125, 16)", "wf.DollarFr(2.75, 8)"),
    ("CoupDayBs", "wf.CoupDayBs(DateSerial(2025, 1, 25), DateSerial(2026, 11, 15), 2, 1)", "wf.CoupDayBs(DateSerial(2024, 4, 10), DateSerial(2027, 10, 10), 4, 0)"),
    ("CoupDays", "wf.CoupDays(DateSerial(2025, 1, 25), DateSerial(2026, 11, 15), 2, 1)", "wf.CoupDays(DateSerial(2024, 4, 10), DateSerial(2027, 10, 10), 4, 0)"),
    ("CoupDaysNc", "wf.CoupDaysNc(DateSerial(2025, 1, 25), DateSerial(2026, 11, 15), 2, 1)", "wf.CoupDaysNc(DateSerial(2024, 4, 10), DateSerial(2027, 10, 10), 4, 0)"),
    ("CoupNcd", "wf.CoupNcd(DateSerial(2025, 1, 25), DateSerial(2026, 11, 15), 2, 1)", "wf.CoupNcd(DateSerial(2024, 4, 10), DateSerial(2027, 10, 10), 4, 0)"),
    ("CoupNum", "wf.CoupNum(DateSerial(2025, 1, 25), DateSerial(2026, 11, 15), 2, 1)", "wf.CoupNum(DateSerial(2024, 4, 10), DateSerial(2027, 10, 10), 4, 0)"),
    ("CoupPcd", "wf.CoupPcd(DateSerial(2025, 1, 25), DateSerial(2026, 11, 15), 2, 1)", "wf.CoupPcd(DateSerial(2024, 4, 10), DateSerial(2027, 10, 10), 4, 0)"),
    ("Beta_Dist", "wf.Beta_Dist(2, 8, 10, True, 1, 3)", "wf.Beta_Dist(0.4, 2, 5, False)"),
    ("BetaDist", "wf.BetaDist(2, 8, 10, 1, 3)", "wf.BetaDist(0.6, 3, 4)"),
    ("BinomDist", "wf.BinomDist(6, 10, 0.5, False)", "wf.BinomDist(4, 12, 0.3, True)"),
    ("ChiDist", "wf.ChiDist(18.307, 10)", "wf.ChiDist(5.5, 4)"),
    ("ChiInv", "wf.ChiInv(0.05, 10)", "wf.ChiInv(0.25, 6)"),
    ("ChiSq_Dist_RT", "wf.ChiSq_Dist_RT(18.307, 10)", "wf.ChiSq_Dist_RT(7.2, 5)"),
    ("ChiSq_Inv", "wf.ChiSq_Inv(0.93, 1)", "wf.ChiSq_Inv(0.5, 8)"),
    ("Confidence", "wf.Confidence(0.05, 2.5, 50)", "wf.Confidence(0.01, 4.2, 100)"),
    ("Confidence_Norm", "wf.Confidence_Norm(0.05, 2.5, 50)", "wf.Confidence_Norm(0.1, 1.8, 36)"),
    ("Confidence_T", "wf.Confidence_T(0.05, 2.5, 50)", "wf.Confidence_T(0.01, 3.1, 25)"),
    ("F_Dist_RT", "wf.F_Dist_RT(15.20686, 6, 4)", "wf.F_Dist_RT(3.2, 5, 10)"),
    ("F_Inv_RT", "wf.F_Inv_RT(0.01, 6, 4)", "wf.F_Inv_RT(0.05, 3, 12)"),
    ("Gamma_Dist", "wf.Gamma_Dist(10, 9, 2, False)", "wf.Gamma_Dist(6, 4, 1.5, True)"),
    ("LogInv", "wf.LogInv(0.039084, 3.5, 1.2)", "wf.LogInv(0.5, 2, 0.8)"),
    ("LogNorm_Inv", "wf.LogNorm_Inv(0.039084, 3.5, 1.2)", "wf.LogNorm_Inv(0.75, 1.5, 0.5)"),
    ("NegBinomDist", "wf.NegBinomDist(10, 5, 0.25)", "wf.NegBinomDist(3, 4, 0.4)"),
    ("Poisson", "wf.Poisson(2, 5, True)", "wf.Poisson(3, 4, False)"),
    ("Poisson_Dist", "wf.Poisson_Dist(2, 5, True)", "wf.Poisson_Dist(4, 6, False)"),
    ("T_Dist_2T", "wf.T_Dist_2T(1.959999998, 60)", "wf.T_Dist_2T(2.5, 15)"),
    ("T_Dist_RT", "wf.T_Dist_RT(1.959999998, 60)", "wf.T_Dist_RT(1.8, 20)"),
    ("T_Inv", "wf.T_Inv(0.75, 2)", "wf.T_Inv(0.95, 10)"),
    ("T_Inv_2T", "wf.T_Inv_2T(0.054645, 60)", "wf.T_Inv_2T(0.05, 15)"),
    ("TDist", "wf.TDist(1.959999998, 60, 2)", "wf.TDist(2.1, 12, 1)"),
    ("TInv", "wf.TInv(0.054645, 60)", "wf.TInv(0.01, 20)"),
    ("ImSec", 'wf.ImSec("4+3i")', 'wf.ImSec("1-2i")'),
    ("Choose", 'wf.Choose(2, "a", "b", "c")', "wf.Choose(3, 10, 20, 30, 40)"),
    ("TextJoin", 'wf.TextJoin("-", True, "a", "", "b", "c")', 'wf.TextJoin(", ", False, "x", "", "y")'),
]

VBA_TEMPLATE = """Option Explicit

Private Function Fmt(ByVal v As Variant) As String
    If VarType(v) = vbDouble Or VarType(v) = vbSingle Then
        Fmt = Format(CDbl(v), "0.0000000E+00")
    Else
        Fmt = CStr(v)
    End If
End Function

Public Function RunEarly(ByVal which As Long, ByVal rnd As Long) As String
    Dim wf As WorksheetFunction
    Set wf = Application.WorksheetFunction
    On Error GoTo Failed
    RunEarly = EvalOne(wf, which, rnd)
    Exit Function
Failed:
    RunEarly = "ERR " & Err.Number
End Function

Public Function RunLate(ByVal which As Long, ByVal rnd As Long) As String
    Dim wf As Object
    Set wf = Application.WorksheetFunction
    On Error GoTo Failed
    RunLate = EvalOne(wf, which, rnd)
    Exit Function
Failed:
    RunLate = "ERR " & Err.Number
End Function

Private Function EvalOne(ByVal wf As Object, ByVal which As Long, ByVal rnd As Long) As String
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

    # 1. Predict ALL 72 methods x 2 rounds x (early + late) in pyOpenVBA FIRST!
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(source, name="WFVerify")
    predicted: dict[str, dict[str, str]] = {}
    for idx, (name, _, _) in enumerate(SPECS):
        predicted[name] = {
            "r1_early": str(app.run("WFVerify.RunEarly", idx, 1)),
            "r1_late": str(app.run("WFVerify.RunLate", idx, 1)),
            "r2_early": str(app.run("WFVerify.RunEarly", idx, 2)),
            "r2_late": str(app.run("WFVerify.RunLate", idx, 2)),
        }
    print(f"Predicted {len(SPECS)} WorksheetFunction methods x 2 rounds x 2 bindings.", flush=True)

    # 2. Measure ALL 72 methods in live Excel via pyvbaharness!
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
