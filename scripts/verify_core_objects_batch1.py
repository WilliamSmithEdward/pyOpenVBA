"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for 50 zero-gap PARTIAL core members on Application, Workbook, and
Worksheet.

Every case is predicted by pyOpenVBA's ExcelApplication FIRST, then measured in
live Excel via pyvbaharness. Only members matching identically across both fresh
rounds (both early-bound and late-bound) qualify for VERIFIED.
"""
from __future__ import annotations

import json
import sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pyopenvba.apps.excel import ExcelApplication

OUT = ROOT / "tests/fixtures/core_objects_verify_batch1.json"

# (object_class, member_name, round1_body, round2_body)
# Each body receives (appObj, wbObj, wsObj) typed either strongly (RunEarly) or As Object (RunLate)
# and assigns `ans = ...`.
SPECS: list[tuple[str, str, str, str]] = [
    # --- Application (16) ---
    ("Application", "_Default", "ans = CStr(appObj.[_Default])", "ans = TypeName(appObj.[_Default]) & \"|\" & CStr(appObj.[_Default])"),
    ("Application", "ActiveCell", 'wsObj.Range("B3").Select: ans = appObj.ActiveCell.Address(False, False)', 'wsObj.Range("D5").Select: ans = appObj.ActiveCell.Address(False, False)'),
    ("Application", "ActiveChart", "ans = CStr(appObj.ActiveChart Is Nothing)", "ans = TypeName(appObj.ActiveChart)"),
    ("Application", "ActiveSheet", "ans = appObj.ActiveSheet.Name", 'wsObj.Name = "Renamed1": ans = appObj.ActiveSheet.Name'),
    ("Application", "ActiveWindow", "ans = TypeName(appObj.ActiveWindow)", "ans = CStr(Not (appObj.ActiveWindow Is Nothing))"),
    ("Application", "ActiveWorkbook", "ans = CStr(appObj.ActiveWorkbook Is wbObj)", "ans = TypeName(appObj.ActiveWorkbook)"),
    ("Application", "AlertBeforeOverwriting", "ans = CStr(appObj.AlertBeforeOverwriting)", "Dim oldV As Boolean: oldV = appObj.AlertBeforeOverwriting: appObj.AlertBeforeOverwriting = False: ans = CStr(appObj.AlertBeforeOverwriting): appObj.AlertBeforeOverwriting = oldV"),
    ("Application", "ArbitraryXMLSupportAvailable", "ans = CStr(appObj.ArbitraryXMLSupportAvailable)", "ans = TypeName(appObj.ArbitraryXMLSupportAvailable)"),
    ("Application", "AskToUpdateLinks", "ans = CStr(appObj.AskToUpdateLinks)", "Dim oldV As Boolean: oldV = appObj.AskToUpdateLinks: appObj.AskToUpdateLinks = False: ans = CStr(appObj.AskToUpdateLinks): appObj.AskToUpdateLinks = oldV"),
    ("Application", "AutoPercentEntry", "ans = CStr(appObj.AutoPercentEntry)", "Dim oldV As Boolean: oldV = appObj.AutoPercentEntry: appObj.AutoPercentEntry = False: ans = CStr(appObj.AutoPercentEntry): appObj.AutoPercentEntry = oldV"),
    ("Application", "CalculateBeforeSave", "ans = CStr(appObj.CalculateBeforeSave)", "Dim oldV As Boolean: oldV = appObj.CalculateBeforeSave: appObj.CalculateBeforeSave = False: ans = CStr(appObj.CalculateBeforeSave): appObj.CalculateBeforeSave = oldV"),
    ("Application", "Calculation", "ans = CStr(appObj.Calculation)", "Dim oldC As Long: oldC = appObj.Calculation: appObj.Calculation = xlCalculationManual: ans = CStr(appObj.Calculation): appObj.Calculation = oldC"),
    ("Application", "CanPlaySounds", "ans = TypeName(appObj.CanPlaySounds)", "ans = CStr(appObj.CanPlaySounds)"),
    ("Application", "CanRecordSounds", "ans = TypeName(appObj.CanRecordSounds)", "ans = CStr(appObj.CanRecordSounds)"),
    ("Application", "CellDragAndDrop", "ans = CStr(appObj.CellDragAndDrop)", "Dim oldV As Boolean: oldV = appObj.CellDragAndDrop: appObj.CellDragAndDrop = False: ans = CStr(appObj.CellDragAndDrop): appObj.CellDragAndDrop = oldV"),
    ("Application", "CentimetersToPoints", 'ans = Format(appObj.CentimetersToPoints(2.54), "0.0000")', 'ans = Format(appObj.CentimetersToPoints(10), "0.0000")'),
    # --- Workbook (16) ---
    ("Workbook", "ActiveChart", "ans = CStr(wbObj.ActiveChart Is Nothing)", "ans = TypeName(wbObj.ActiveChart)"),
    ("Workbook", "ActiveSheet", "ans = wbObj.ActiveSheet.Name", 'wsObj.Name = "WBSheet": ans = wbObj.ActiveSheet.Name'),
    ("Workbook", "AutoUpdateSaveChanges", "ans = CStr(wbObj.AutoUpdateSaveChanges)", "ans = TypeName(wbObj.AutoUpdateSaveChanges)"),
    ("Workbook", "CanCheckIn", "ans = CStr(wbObj.CanCheckIn)", "ans = TypeName(wbObj.CanCheckIn)"),
    ("Workbook", "CaseSensitive", "ans = CStr(wbObj.CaseSensitive)", "ans = TypeName(wbObj.CaseSensitive)"),
    ("Workbook", "Charts", "ans = TypeName(wbObj.Charts) & \"|\" & wbObj.Charts.Count", "ans = CStr(wbObj.Charts.Count)"),
    ("Workbook", "CodeName", "ans = wbObj.CodeName", "ans = TypeName(wbObj.CodeName) & \"|\" & wbObj.CodeName"),
    ("Workbook", "Connections", "ans = TypeName(wbObj.Connections) & \"|\" & wbObj.Connections.Count", "ans = CStr(wbObj.Connections.Count)"),
    ("Workbook", "CreateBackup", "ans = CStr(wbObj.CreateBackup)", "ans = TypeName(wbObj.CreateBackup)"),
    ("Workbook", "CustomViews", "ans = TypeName(wbObj.CustomViews) & \"|\" & wbObj.CustomViews.Count", "ans = CStr(wbObj.CustomViews.Count)"),
    ("Workbook", "DisplayDrawingObjects", "ans = CStr(wbObj.DisplayDrawingObjects)", "wbObj.DisplayDrawingObjects = xlHide: ans = CStr(wbObj.DisplayDrawingObjects)"),
    ("Workbook", "DocumentInspectors", "ans = TypeName(wbObj.DocumentInspectors) & \"|\" & wbObj.DocumentInspectors.Count", "ans = CStr(wbObj.DocumentInspectors.Count)"),
    ("Workbook", "Excel4IntlMacroSheets", "ans = TypeName(wbObj.Excel4IntlMacroSheets) & \"|\" & wbObj.Excel4IntlMacroSheets.Count", "ans = CStr(wbObj.Excel4IntlMacroSheets.Count)"),
    ("Workbook", "Excel4MacroSheets", "ans = TypeName(wbObj.Excel4MacroSheets) & \"|\" & wbObj.Excel4MacroSheets.Count", "ans = CStr(wbObj.Excel4MacroSheets.Count)"),
    ("Workbook", "HasPassword", "ans = CStr(wbObj.HasPassword)", "ans = TypeName(wbObj.HasPassword)"),
    ("Workbook", "Name", "ans = TypeName(wbObj.Name) & \"|\" & (Len(wbObj.Name) > 0)", "ans = CStr(Left(wbObj.Name, 4))"),
    # --- Worksheet (18) ---
    ("Worksheet", "_CodeName", "ans = wsObj.[_CodeName]", "ans = TypeName(wsObj.[_CodeName]) & \"|\" & wsObj.[_CodeName]"),
    ("Worksheet", "AutoFilterMode", "ans = CStr(wsObj.AutoFilterMode)", 'wsObj.Range("A1").Value = "H": wsObj.Range("A2").Value = 1: wsObj.Range("A1:A2").AutoFilter: ans = CStr(wsObj.AutoFilterMode)'),
    ("Worksheet", "ChartObjects", "ans = TypeName(wsObj.ChartObjects) & \"|\" & wsObj.ChartObjects.Count", "wsObj.ChartObjects.Add 10, 10, 100, 80: ans = CStr(wsObj.ChartObjects.Count)"),
    ("Worksheet", "CodeName", "ans = wsObj.CodeName", "ans = TypeName(wsObj.CodeName) & \"|\" & wsObj.CodeName"),
    ("Worksheet", "CommentsThreaded", "ans = TypeName(wsObj.CommentsThreaded) & \"|\" & wsObj.CommentsThreaded.Count", "ans = CStr(wsObj.CommentsThreaded.Count)"),
    ("Worksheet", "CustomProperties", "ans = TypeName(wsObj.CustomProperties) & \"|\" & wsObj.CustomProperties.Count", 'wsObj.CustomProperties.Add "K1", "V1": ans = CStr(wsObj.CustomProperties.Count)'),
    ("Worksheet", "DisplayPageBreaks", "ans = CStr(wsObj.DisplayPageBreaks)", "wsObj.DisplayPageBreaks = True: ans = CStr(wsObj.DisplayPageBreaks)"),
    ("Worksheet", "EnableAutoFilter", "ans = CStr(wsObj.EnableAutoFilter)", "wsObj.EnableAutoFilter = True: ans = CStr(wsObj.EnableAutoFilter)"),
    ("Worksheet", "EnableCalculation", "ans = CStr(wsObj.EnableCalculation)", "wsObj.EnableCalculation = False: ans = CStr(wsObj.EnableCalculation)"),
    ("Worksheet", "EnableFormatConditionsCalculation", "ans = CStr(wsObj.EnableFormatConditionsCalculation)", "wsObj.EnableFormatConditionsCalculation = False: ans = CStr(wsObj.EnableFormatConditionsCalculation)"),
    ("Worksheet", "EnableOutlining", "ans = CStr(wsObj.EnableOutlining)", "wsObj.EnableOutlining = True: ans = CStr(wsObj.EnableOutlining)"),
    ("Worksheet", "EnablePivotTable", "ans = CStr(wsObj.EnablePivotTable)", "wsObj.EnablePivotTable = True: ans = CStr(wsObj.EnablePivotTable)"),
    ("Worksheet", "EnableSelection", "ans = CStr(wsObj.EnableSelection)", "wsObj.EnableSelection = xlUnlockedCells: ans = CStr(wsObj.EnableSelection)"),
    ("Worksheet", "FilterMode", "ans = CStr(wsObj.FilterMode)", 'wsObj.Range("A1").Value = "H": wsObj.Range("A2").Value = 1: wsObj.Range("A3").Value = 2: wsObj.Range("A1:A3").AutoFilter 1, "1": ans = CStr(wsObj.FilterMode)'),
    ("Worksheet", "Index", "ans = CStr(wsObj.Index)", "Dim s2 As Worksheet: Set s2 = wbObj.Worksheets.Add(After:=wsObj): ans = wsObj.Index & \"|\" & s2.Index"),
    ("Worksheet", "ListObjects", "ans = TypeName(wsObj.ListObjects) & \"|\" & wsObj.ListObjects.Count", 'wsObj.Range("A1").Value = "H": wsObj.Range("A2").Value = 1: wsObj.ListObjects.Add xlSrcRange, wsObj.Range("A1:A2"), , xlYes: ans = CStr(wsObj.ListObjects.Count)'),
    ("Worksheet", "PivotTables", "ans = TypeName(wsObj.PivotTables) & \"|\" & wsObj.PivotTables.Count", "ans = CStr(wsObj.PivotTables.Count)"),
    ("Worksheet", "ProtectContents", "ans = CStr(wsObj.ProtectContents)", "wsObj.Protect: ans = CStr(wsObj.ProtectContents)"),
]

VBA_TEMPLATE = """Option Explicit

%(helpers)s

Public Function RunEarly(ByVal which As Long, ByVal rnd As Long) As String
    Dim wb As Workbook, ws As Worksheet, ans As String
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    On Error GoTo Failed
    Select Case which
%(early_dispatch)s
    End Select
Done:
    On Error Resume Next
    wb.Close SaveChanges:=False
    RunEarly = ans
    Exit Function
Failed:
    ans = "ERR " & Err.Number
    Resume Done
End Function

Public Function RunLate(ByVal which As Long, ByVal rnd As Long) As String
    Dim wb As Workbook, ws As Worksheet, appO As Object, wbO As Object, wsO As Object, ans As String
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    Set appO = Application
    Set wbO = wb
    Set wsO = ws
    On Error GoTo Failed
    Select Case which
%(late_dispatch)s
    End Select
Done:
    On Error Resume Next
    wb.Close SaveChanges:=False
    RunLate = ans
    Exit Function
Failed:
    ans = "ERR " & Err.Number
    Resume Done
End Function
"""


def build_source() -> str:
    helpers: list[str] = []
    early_dispatch: list[str] = []
    late_dispatch: list[str] = []
    for idx, (_, _, r1, r2) in enumerate(SPECS):
        for suffix, sig in (
            ("E", "ByVal appObj As Application, ByVal wbObj As Workbook, ByVal wsObj As Worksheet"),
            ("L", "ByVal appObj As Object, ByVal wbObj As Object, ByVal wsObj As Object"),
        ):
            helpers.append(
                f"Private Function Case_{idx}_{suffix}({sig}, ByVal rnd As Long) As String\n"
                f"    Dim ans As String\n"
                f"    If rnd = 1 Then\n"
                f"        {r1}\n"
                f"    Else\n"
                f"        {r2}\n"
                f"    End If\n"
                f"    Case_{idx}_{suffix} = ans\n"
                f"End Function"
            )
        early_dispatch.append(f"    Case {idx}\n        ans = Case_{idx}_E(Application, wb, ws, rnd)")
        late_dispatch.append(f"    Case {idx}\n        ans = Case_{idx}_L(appO, wbO, wsO, rnd)")
    return VBA_TEMPLATE % {
        "helpers": "\n\n".join(helpers),
        "early_dispatch": "\n".join(early_dispatch),
        "late_dispatch": "\n".join(late_dispatch),
    }


def main() -> None:
    from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

    source = build_source()

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(source, name="CoreVerify1")
    predicted: dict[str, dict[str, str]] = {}
    for idx, (cls, member, _, _) in enumerate(SPECS):
        key_name = f"{cls}.{member}"
        predicted[key_name] = {
            "r1_early": str(app.run("CoreVerify1.RunEarly", idx, 1)),
            "r1_late": str(app.run("CoreVerify1.RunLate", idx, 1)),
            "r2_early": str(app.run("CoreVerify1.RunEarly", idx, 2)),
            "r2_late": str(app.run("CoreVerify1.RunLate", idx, 2)),
        }
    print(f"Predicted {len(SPECS)} core members x 2 rounds x 2 bindings.", flush=True)

    measured: dict[str, dict[str, str]] = {}
    matches: list[list[str]] = []
    mismatches: list[dict[str, object]] = []
    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for idx, (cls, member, _, _) in enumerate(SPECS):
            key_name = f"{cls}.{member}"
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
            measured[key_name] = row
            if row == predicted[key_name]:
                matches.append([cls, member])
            else:
                mismatches.append({"member": key_name, "predicted": predicted[key_name], "excel": row})
                print(f"DIFF {key_name}: pred={predicted[key_name]} excel={row}", flush=True)

    print(f"\nEXACT MATCHES (both rounds, early+late): {len(matches)}/{len(SPECS)}")
    print(f"MISMATCHES: {len(mismatches)}")
    record = {
        "measured_at": datetime.now(timezone.utc).isoformat(),
        "source": source,
        "matches": matches,
        "mismatches": mismatches,
        "cases": [[f"{cls}.{member}", measured[f"{cls}.{member}"]] for cls, member, _, _ in SPECS],
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
