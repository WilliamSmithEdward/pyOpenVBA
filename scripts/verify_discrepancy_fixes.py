"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for 7 live-Excel discrepancies fixed in _old_controls.py,
_chart_data_labels.py, and _formats.py:
- DropDown._Default, DropDown.Selected
- ListBox._Default, ListBox.Selected
- DataLabel.Characters
- Font.OutlineFont, Font.Shadow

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

OUT = ROOT / "tests/fixtures/discrepancy_fixes_verify.json"

CHART_BASE = (
    '    ws.Range("A1").Value = "Cat": ws.Range("B1").Value = "S1"\n'
    '    ws.Range("A2").Value = "X": ws.Range("B2").Value = 10\n'
    '    ws.Range("A3").Value = "Y": ws.Range("B3").Value = 25\n'
    '    ws.Shapes.AddChart xlColumnClustered, 100, 10, 320, 220\n'
    '    Dim co As ChartObject\n'
    '    Set co = ws.ChartObjects(1)\n'
    '    co.Chart.SetSourceData Source:=ws.Range("A1:B3")\n'
    '    co.Chart.SeriesCollection(1).HasDataLabels = True\n'
)

SPECS: list[tuple[str, str, str, str, str, str]] = [
    (
        "DropDown", "_Default", "DropDown", "    Set x = ws.DropDowns.Add(10, 10, 80, 25)\n",
        'ans = CStr(x)',
        'x.AddItem "A": x.AddItem "B": x.ListIndex = 2: ans = CStr(x)',
    ),
    (
        "DropDown", "Selected", "DropDown", "    Set x = ws.DropDowns.Add(10, 10, 80, 25)\n",
        'x.AddItem "A": ans = CStr(x.Selected(1))',
        'x.AddItem "A": x.AddItem "B": x.Selected(2) = True: ans = CStr(x.Selected(2))',
    ),
    (
        "ListBox", "_Default", "ListBox", "    Set x = ws.ListBoxes.Add(10, 10, 80, 60)\n",
        'ans = CStr(x)',
        'x.AddItem "A": x.AddItem "B": x.ListIndex = 2: ans = CStr(x)',
    ),
    (
        "ListBox", "Selected", "ListBox", "    Set x = ws.ListBoxes.Add(10, 10, 80, 60)\n",
        'x.AddItem "A": x.AddItem "B": ans = CStr(x.Selected(1))',
        'x.AddItem "A": x.AddItem "B": x.Selected(2) = True: ans = CStr(x.Selected(2))',
    ),
    (
        "DataLabel", "Characters", "DataLabel", CHART_BASE + "    Set x = co.Chart.SeriesCollection(1).Points(1).DataLabel\n",
        'x.Text = "Alpha": ans = x.Characters.Text & "|" & x.Characters(2, 3).Text',
        'x.Text = "Twenty": ans = x.Characters(1, 3).Text & "|" & x.Characters(4).Text',
    ),
    (
        "Font", "OutlineFont", "Font", '    Set x = ws.Range("A1").Font\n',
        'ans = CStr(x.OutlineFont)',
        'x.OutlineFont = True: ans = CStr(x.OutlineFont)',
    ),
    (
        "Font", "Shadow", "Font", '    Set x = ws.Range("A1").Font\n',
        'ans = CStr(x.Shadow)',
        'x.Shadow = True: ans = CStr(x.Shadow)',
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
            for rnum, body in ((1, r1), (2, r2)):
                helpers.append(
                    f"Private Function M_{idx}_{rnum}_{suffix}({sig}) As String\n"
                    f"    Dim ans As String\n"
                    f"    On Error GoTo Failed\n"
                    f"    {body}\n"
                    f"    M_{idx}_{rnum}_{suffix} = ans\n"
                    f"    Exit Function\n"
                    f"Failed:\n"
                    f"    M_{idx}_{rnum}_{suffix} = \"ERR \" & Err.Number\n"
                    f"End Function"
                )
        clean_setup = setup.replace("    Dim co As ChartObject\n", "")
        early_cases.append(
            f"    Case {idx}\n"
            f"        Dim xE_{idx} As {vba_type}\n"
            f"{clean_setup.replace('Set x =', f'Set xE_{idx} =')}"
            f"        If rnd = 1 Then ans = M_{idx}_1_E(xE_{idx}) Else ans = M_{idx}_2_E(xE_{idx})"
        )
        late_cases.append(
            f"    Case {idx}\n"
            f"        Dim xL_{idx} As Object\n"
            f"{clean_setup.replace('Set x =', f'Set xL_{idx} =')}"
            f"        If rnd = 1 Then ans = M_{idx}_1_L(xL_{idx}) Else ans = M_{idx}_2_L(xL_{idx})"
        )
    return (
        "Option Explicit\n\n"
        + "\n\n".join(helpers)
        + "\n\n"
        + "Public Function RunEarly(ByVal which As Long, ByVal rnd As Long) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, co As ChartObject, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + "    Select Case which\n"
        + "\n".join(early_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunEarly = ans\nEnd Function\n\n"
        + "Public Function RunLate(ByVal which As Long, ByVal rnd As Long) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, co As ChartObject, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + "    Select Case which\n"
        + "\n".join(late_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunLate = ans\nEnd Function\n"
    )


def main() -> None:
    from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

    source = build_source()
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(source, name="DiscFix")
    predicted: dict[str, dict[str, str]] = {}
    for idx, (obj, member, _, _, _, _) in enumerate(SPECS):
        key = f"{obj}.{member}"
        predicted[key] = {
            "r1_early": str(app.run("DiscFix.RunEarly", idx, 1)),
            "r1_late": str(app.run("DiscFix.RunLate", idx, 1)),
            "r2_early": str(app.run("DiscFix.RunEarly", idx, 2)),
            "r2_late": str(app.run("DiscFix.RunLate", idx, 2)),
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
    print(f"EXACT MATCHES: {len(matches)}/{len(SPECS)}")


if __name__ == "__main__":
    main()
