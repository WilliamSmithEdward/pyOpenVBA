"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for the 5 safely measurable UNASSESSED rows:
- ChartArea.Copy
- ChartSurface.Creator (2-D Walls and Floor)
- ChartSurface.Name (2-D Walls and Floor)
- Application.UserName (read-only; never mutates the user's Office profile)
- Application.Visible (read-only; never displays Excel on screen)

Every case is predicted by pyOpenVBA's ExcelApplication FIRST, then measured in
live Excel via pyvbaharness.
"""
from __future__ import annotations

import json
import sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pyopenvba.apps.excel import ExcelApplication

OUT = ROOT / "tests/fixtures/unassessed_final6.json"

CHART_BASE = (
    '    ws.Range("A1").Value = "K": ws.Range("B1").Value = "V"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 20\n'
    '    ws.Shapes.AddChart xlColumnClustered, 100, 10, 300, 200\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:B3")\n'
)

# (object_name, member_name, vba_type, setup, round1, round2)
SPECS: list[tuple[str, str, str, str, str, str]] = [
    (
        "Application", "UserName", "Application", "    Set x = Application\n",
        'ans = TypeName(x.UserName)',
        'ans = CStr(Len(x.UserName) > 0)',
    ),
    (
        "Application", "Visible", "Application", "    Set x = Application\n",
        'ans = TypeName(x.Visible)',
        'ans = CStr(x.Visible)',
    ),
    (
        "ChartArea", "Copy", "ChartArea", CHART_BASE + "    Set x = co.Chart.ChartArea\n",
        'Dim v As Variant: v = x.Copy: ans = TypeName(v)',
        'x.Copy: ans = TypeName(Selection)',
    ),
    (
        "ChartSurface", "Creator", "Walls", CHART_BASE + "    Set x = co.Chart.Walls\n",
        'ans = CStr(x.Creator)',
        'ans = CStr(co.Chart.Floor.Creator)',
    ),
    (
        "ChartSurface", "Name", "Walls", CHART_BASE + "    Set x = co.Chart.Walls\n",
        'ans = x.Name',
        'ans = co.Chart.Floor.Name',
    ),
]


def build_source() -> str:
    helpers: list[str] = []
    early_cases: list[str] = []
    late_cases: list[str] = []
    for idx, (_, _, vba_type, setup, r1, r2) in enumerate(SPECS):
        for suffix, sig in (
            ("E", f"ByVal x As {vba_type}"),
            ("L", "ByVal x As Object"),
        ):
            extra_p = ", ByVal co As ChartObject" if "Dim co As ChartObject" in setup else ""
            for rnum, body in ((1, r1), (2, r2)):
                helpers.append(
                    f"Private Function M_{idx}_{rnum}_{suffix}({sig}{extra_p}) As String\n"
                    f"    Dim ans As String\n"
                    f"    On Error GoTo Failed\n"
                    f"    {body}\n"
                    f"    M_{idx}_{rnum}_{suffix} = ans\n"
                    f"    Exit Function\n"
                    f"Failed:\n"
                    f"    M_{idx}_{rnum}_{suffix} = \"ERR \" & Err.Number\n"
                    f"End Function"
                )
        extra_a = ", co" if "Dim co As ChartObject" in setup else ""
        early_cases.append(
            f"    Case {idx}\n"
            f"        Dim xE_{idx} As {vba_type}\n"
            f"{setup.replace('Set x =', f'Set xE_{idx} =')}"
            f"        If rnd = 1 Then ans = M_{idx}_1_E(xE_{idx}{extra_a}) Else ans = M_{idx}_2_E(xE_{idx}{extra_a})"
        )
        late_cases.append(
            f"    Case {idx}\n"
            f"        Dim xL_{idx} As Object\n"
            f"{setup.replace('Set x =', f'Set xL_{idx} =')}"
            f"        If rnd = 1 Then ans = M_{idx}_1_L(xL_{idx}{extra_a}) Else ans = M_{idx}_2_L(xL_{idx}{extra_a})"
        )
    # Note: put `Dim co As ChartObject` once per Run function instead of inside Case blocks.
    early_body = "\n".join(early_cases).replace("    Dim co As ChartObject\n", "")
    late_body = "\n".join(late_cases).replace("    Dim co As ChartObject\n", "")
    return (
        "Option Explicit\n\n"
        + "\n\n".join(helpers)
        + "\n\n"
        + "Public Function RunEarly(ByVal which As Long, ByVal rnd As Long) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, co As ChartObject, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + "    Select Case which\n"
        + early_body
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunEarly = ans\nEnd Function\n\n"
        + "Public Function RunLate(ByVal which As Long, ByVal rnd As Long) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, co As ChartObject, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + "    Select Case which\n"
        + late_body
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunLate = ans\nEnd Function\n"
    )


def main() -> None:
    from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

    source = build_source()
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(source, name="UnassessedFinal6")
    predicted: dict[str, dict[str, str]] = {}
    for idx, (obj, member, _, _, _, _) in enumerate(SPECS):
        key = f"{obj}.{member}"
        predicted[key] = {
            "r1_early": str(app.run("UnassessedFinal6.RunEarly", idx, 1)),
            "r1_late": str(app.run("UnassessedFinal6.RunLate", idx, 1)),
            "r2_early": str(app.run("UnassessedFinal6.RunEarly", idx, 2)),
            "r2_late": str(app.run("UnassessedFinal6.RunLate", idx, 2)),
        }
    print(f"Predicted {len(SPECS)} rows x 2 rounds x 2 bindings.", flush=True)

    measured: dict[str, dict[str, str]] = {}
    matches: list[list[str]] = []
    mismatches: list[dict[str, object]] = []
    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for idx, (obj, member, _, _, _, _) in enumerate(SPECS):
            key = f"{obj}.{member}"
            row: dict[str, str] = {}
            for tag, fn, rnd in (
                ("r1_early", "RunEarly", 1),
                ("r1_late", "RunLate", 1),
                ("r2_early", "RunEarly", 2),
                ("r2_late", "RunLate", 2),
            ):
                try:
                    done = excel.run_vba(source, fn, (idx, rnd), timeout=30.0, line_numbers=False)
                    row[tag] = (
                        str(done.value)
                        if done.ok and not done.dialogs
                        else f"STOPPED {done.outcome} {done.error}"
                    )
                except HarnessError as exc:
                    row[tag] = f"STOPPED {exc}"
            measured[key] = row
            if row == predicted[key]:
                matches.append([obj, member])
                print(f"MATCH {key}: {row}", flush=True)
            else:
                mismatches.append({"object": obj, "member": member, "predicted": predicted[key], "excel": row})
                print(f"DIFF  {key}: pred={predicted[key]} excel={row}", flush=True)

    record = {
        "measured_at": datetime.now(timezone.utc).isoformat(),
        "source": source,
        "matches": matches,
        "mismatches": mismatches,
        "cases": [[obj, member, measured[f"{obj}.{member}"]] for obj, member, _, _, _, _ in SPECS],
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
