"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 21:
13 unlocked ShapeRange mixed-read members + 5 unlocked CellFormat setter members.
"""

from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

from pyopenvba.apps.excel import ExcelApplication

OUT = Path("tests/fixtures/shaperange_cellformat_verify_batch21.json")

CLASSES: list[dict[str, object]] = [
    {
        "name": "ShapeRange_Unlocked",
        "checklist_class": "ShapeRange",
        "var_type": "ShapeRange",
        "setup": (
            'Dim s1 As Shape: Set s1 = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 40, 30)\n'
            'Dim s2 As Shape: Set s2 = ws.Shapes.AddShape(msoShapeOval, 80, 50, 60, 50)\n'
            'Dim x As ShapeRange: Set x = ws.Shapes.Range(Array(s1.Name, s2.Name))\n'
        ),
        "cases": [
            ("AlternativeText", 's1.AlternativeText = "Same": s2.AlternativeText = "Same": ans = x.AlternativeText', 's1.AlternativeText = "A": s2.AlternativeText = "B": ans = x.AlternativeText'),
            ("Title", 's1.Title = "Same": s2.Title = "Same": ans = x.Title', 's1.Title = "A": s2.Title = "B": ans = x.Title'),
            ("LockAspectRatio", "s1.LockAspectRatio = msoTrue: s2.LockAspectRatio = msoTrue: ans = CStr(x.LockAspectRatio)", "s1.LockAspectRatio = msoTrue: s2.LockAspectRatio = msoFalse: ans = CStr(x.LockAspectRatio)"),
            ("HorizontalFlip", "ans = CStr(x.HorizontalFlip)", "s1.Flip msoFlipHorizontal: ans = CStr(x.HorizontalFlip)"),
            ("VerticalFlip", "ans = CStr(x.VerticalFlip)", "s2.Flip msoFlipVertical: ans = CStr(x.VerticalFlip)"),
            ("Child", "ans = CStr(x.Child)", "ans = TypeName(x.Child)"),
            ("Left", "s1.Left = 20: s2.Left = 20: ans = CStr(x.Left)", "s1.Left = 10: s2.Left = 80: ans = CStr(x.Left)"),
            ("Top", "s1.Top = 25: s2.Top = 25: ans = CStr(x.Top)", "s1.Top = 10: s2.Top = 50: ans = CStr(x.Top)"),
            ("Width", "s1.Width = 50: s2.Width = 50: ans = CStr(x.Width)", "s1.Width = 40: s2.Width = 60: ans = CStr(x.Width)"),
            ("Height", "s1.Height = 35: s2.Height = 35: ans = CStr(x.Height)", "s1.Height = 30: s2.Height = 50: ans = CStr(x.Height)"),
            ("Rotation", "s1.Rotation = 15: s2.Rotation = 15: ans = CStr(x.Rotation)", "s1.Rotation = 15: s2.Rotation = 45: ans = CStr(x.Rotation)"),
        ],
    },
    {
        "name": "ShapeRange_ChartAndConn",
        "checklist_class": "ShapeRange",
        "var_type": "ShapeRange",
        "setup": (
            'Dim s1 As Shape: Set s1 = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 40, 30)\n'
            'Dim sChart As Shape: Set sChart = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 150, 100)\n'
            'Dim sConn As Shape: Set sConn = ws.Shapes.AddConnector(msoConnectorStraight, 10, 100, 80, 100)\n'
            'Dim x As ShapeRange: Set x = ws.Shapes.Range(Array(s1.Name, sChart.Name))\n'
        ),
        "cases": [
            ("HasChart", "ans = CStr(x.HasChart)", "Dim sr1 As ShapeRange: Set sr1 = ws.Shapes.Range(Array(sChart.Name)): ans = CStr(sr1.HasChart)"),
            ("Connector", "Dim sr2 As ShapeRange: Set sr2 = ws.Shapes.Range(Array(s1.Name, sConn.Name)): ans = CStr(sr2.Connector)", "Dim sr3 As ShapeRange: Set sr3 = ws.Shapes.Range(Array(sConn.Name)): ans = CStr(sr3.Connector)"),
        ],
    },
    {
        "name": "CellFormat_Unlocked",
        "checklist_class": "CellFormat",
        "var_type": "CellFormat",
        "setup": "Dim x As CellFormat: Set x = Application.FindFormat\nx.Clear\n",
        "cases": [
            ("VerticalAlignment", "ans = CStr(IsNull(x.VerticalAlignment))", "x.VerticalAlignment = xlCenter: ans = CStr(x.VerticalAlignment)"),
            ("Orientation", "ans = CStr(IsNull(x.Orientation))", "x.Orientation = 45: ans = CStr(x.Orientation)"),
            ("ShrinkToFit", "ans = CStr(IsNull(x.ShrinkToFit))", "x.ShrinkToFit = True: ans = CStr(x.ShrinkToFit)"),
            ("MergeCells", "ans = CStr(IsNull(x.MergeCells))", "x.MergeCells = True: ans = CStr(x.MergeCells)"),
            ("AddIndent", "ans = CStr(IsNull(x.AddIndent))", "x.AddIndent = True: ans = CStr(x.AddIndent)"),
        ],
    },
]


def build_clean_module(spec: dict[str, object]) -> str:
    var_type = str(spec["var_type"])
    setup_lines = [ln for ln in str(spec["setup"]).strip().splitlines() if ln.strip()]
    cases: list[tuple[str, str, str]] = spec["cases"]  # type: ignore[assignment]
    lines: list[str] = ["Option Explicit", ""]
    for idx, (_mem, r1, r2) in enumerate(cases):
        for suffix, late in (("E", False), ("L", True)):
            for rnd, body in ((1, r1), (2, r2)):
                lines.append(f"Private Function M_{idx}_{rnd}_{suffix}() As String")
                lines.append("    Dim wb As Workbook: Set wb = Application.Workbooks.Add")
                lines.append("    Dim ws As Worksheet: Set ws = wb.Worksheets(1)")
                lines.append("    Dim ans As String")
                lines.append("    On Error GoTo Failed")
                for sl in setup_lines:
                    if late and f"As {var_type}:" in sl:
                        sl = sl.replace(f"As {var_type}:", "As Object:")
                    lines.append(f"    {sl}")
                body_use = body.replace(f"As {var_type}:", "As Object:") if late else body
                lines.append(f"    {body_use}")
                lines.append(f"    M_{idx}_{rnd}_{suffix} = ans")
                lines.append("    wb.Close SaveChanges:=False")
                lines.append("    Exit Function")
                lines.append("Failed:")
                lines.append(f'    M_{idx}_{rnd}_{suffix} = "ERR " & Err.Number')
                lines.append("    On Error Resume Next")
                lines.append("    wb.Close SaveChanges:=False")
                lines.append("End Function")
                lines.append("")

    for fn_name, suffix in (("RunEarly", "E"), ("RunLate", "L")):
        lines.append(f"Public Function {fn_name}(ByVal rnd As Long) As String")
        lines.append('    Dim out As String: out = ""')
        for idx, (mem, _r1, _r2) in enumerate(cases):
            lines.append(
                f'    If rnd = 1 Then out = out & "{mem}=" & M_{idx}_1_{suffix}() & vbLf Else out = out & "{mem}=" & M_{idx}_2_{suffix}() & vbLf'
            )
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
    sources: dict[str, str] = {}
    predicted: dict[str, dict[str, dict[str, str]]] = {}
    total_rows = 0

    print("Predicting in ExcelApplication...", flush=True)
    for spec in CLASSES:
        name = str(spec["name"])
        cases: list[tuple[str, str, str]] = spec["cases"]  # type: ignore[assignment]
        members = [c[0] for c in cases]
        total_rows += len(members)
        src = build_clean_module(spec)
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
        for spec in CLASSES:
            name = str(spec["name"])
            checklist_cls = str(spec["checklist_class"])
            cases = spec["cases"]  # type: ignore[assignment]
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
                    matches.append([checklist_cls, m])
                    cls_match += 1
                else:
                    mismatches.append({
                        "group": name,
                        "object": checklist_cls,
                        "member": m,
                        "predicted": predicted[name][m],
                        "excel": row,
                    })
            measured[name] = cls_meas
            print(f"  {name} ({checklist_cls}): {cls_match}/{len(members)} exact matches", flush=True)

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
