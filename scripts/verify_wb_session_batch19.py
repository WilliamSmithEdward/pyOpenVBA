"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 19:
20 unlocked Workbook session properties (13 writable + 7 read-only).
"""

from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

from pyopenvba.apps.excel import ExcelApplication

OUT = Path("tests/fixtures/wb_session_verify_batch19.json")

CLASSES: list[dict[str, object]] = [
    {
        "name": "Workbook_Session",
        "checklist_class": "Workbook",
        "var_type": "Workbook",
        "setup": "Dim x As Workbook: Set x = wb\n",
        "cases": [
            ("AutoSaveOn", "ans = CStr(x.AutoSaveOn)", "x.AutoSaveOn = True: ans = CStr(x.AutoSaveOn)"),
            ("AutoUpdateFrequency", "ans = CStr(x.AutoUpdateFrequency)", "x.AutoUpdateFrequency = 10: ans = CStr(x.AutoUpdateFrequency)"),
            ("ChangeHistoryDuration", "ans = CStr(x.ChangeHistoryDuration)", "x.ChangeHistoryDuration = 15: ans = CStr(x.ChangeHistoryDuration)"),
            ("ConflictResolution", "ans = CStr(x.ConflictResolution)", "x.ConflictResolution = xlLocalSessionChanges: ans = CStr(x.ConflictResolution)"),
            ("ConnectionsDisabled", "ans = CStr(x.ConnectionsDisabled)", "ans = TypeName(x.ConnectionsDisabled)"),
            ("DoNotPromptForConvert", "ans = CStr(x.DoNotPromptForConvert)", "x.DoNotPromptForConvert = False: ans = CStr(x.DoNotPromptForConvert)"),
            ("Excel8CompatibilityMode", "ans = CStr(x.Excel8CompatibilityMode)", "ans = TypeName(x.Excel8CompatibilityMode)"),
            ("HighlightChangesOnScreen", "ans = CStr(x.HighlightChangesOnScreen)", "x.HighlightChangesOnScreen = True: ans = CStr(x.HighlightChangesOnScreen)"),
            ("IsAddin", "ans = CStr(x.IsAddin)", "x.IsAddin = True: ans = CStr(x.IsAddin): x.IsAddin = False"),
            ("IsInplace", "ans = CStr(x.IsInplace)", "ans = TypeName(x.IsInplace)"),
            ("KeepChangeHistory", "ans = CStr(x.KeepChangeHistory)", "x.KeepChangeHistory = False: ans = CStr(x.KeepChangeHistory)"),
            ("ListChangesOnNewSheet", "ans = CStr(x.ListChangesOnNewSheet)", "x.ListChangesOnNewSheet = True: ans = CStr(x.ListChangesOnNewSheet)"),
            ("MultiUserEditing", "ans = CStr(x.MultiUserEditing)", "ans = TypeName(x.MultiUserEditing)"),
            ("PersonalViewListSettings", "ans = CStr(x.PersonalViewListSettings)", "x.PersonalViewListSettings = False: ans = CStr(x.PersonalViewListSettings)"),
            ("PersonalViewPrintSettings", "ans = CStr(x.PersonalViewPrintSettings)", "x.PersonalViewPrintSettings = False: ans = CStr(x.PersonalViewPrintSettings)"),
            ("RevisionNumber", "ans = CStr(x.RevisionNumber)", "ans = TypeName(x.RevisionNumber)"),
            ("ShowConflictHistory", "ans = CStr(x.ShowConflictHistory)", "x.ShowConflictHistory = True: ans = CStr(x.ShowConflictHistory)"),
            ("TemplateRemoveExtData", "ans = CStr(x.TemplateRemoveExtData)", "x.TemplateRemoveExtData = True: ans = CStr(x.TemplateRemoveExtData)"),
            ("VBASigned", "ans = CStr(x.VBASigned)", "ans = TypeName(x.VBASigned)"),
            ("WriteReserved", "ans = CStr(x.WriteReserved)", "ans = TypeName(x.WriteReserved)"),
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
