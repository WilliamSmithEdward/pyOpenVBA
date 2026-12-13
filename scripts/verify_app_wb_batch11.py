"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for zero-gap PARTIAL Application and Workbook members.

Every case is predicted by pyOpenVBA's ExcelApplication FIRST, then measured in
live Excel via pyvbaharness. Every Application setting mutated during a probe is
restored before returning. Only members matching identically across both fresh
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

OUT = ROOT / "tests/fixtures/app_wb_verify_batch11.json"


def _app_bool(prop: str) -> tuple[str, str, str]:
    return (
        prop,
        f"Dim old As Boolean: old = x.{prop}: x.{prop} = False: ans = CStr(x.{prop}): x.{prop} = old",
        f"Dim old As Boolean: old = x.{prop}: x.{prop} = True: ans = CStr(x.{prop}): x.{prop} = old",
    )


def _app_ro_bool(prop: str) -> tuple[str, str, str]:
    return (prop, f"ans = TypeName(x.{prop})", f"ans = CStr(x.{prop})")


SPECS: list[tuple[str, str, str, list[tuple[str, str, str]]]] = [
    ("Application", "Application", "    Set x = Application\n", [
        ("ActiveEncryptionSession", 'ans = CStr(x.ActiveEncryptionSession)', 'ans = TypeName(x.ActiveEncryptionSession)'),
        ("ActiveProtectedViewWindow", 'ans = CStr(x.ActiveProtectedViewWindow Is Nothing)', 'ans = TypeName(x.ActiveProtectedViewWindow)'),
        ("AddIns", 'ans = TypeName(x.AddIns)', 'ans = CStr(x.AddIns.Count >= 0)'),
        ("AddIns2", 'ans = TypeName(x.AddIns2)', 'ans = CStr(x.AddIns2.Count >= 0)'),
        ("AutoCorrect", 'ans = TypeName(x.AutoCorrect)', 'ans = TypeName(x.AutoCorrect.TwoInitialCapitals)'),
        _app_bool("AutoFormatAsYouTypeReplaceHyperlinks"),
        ("AutoRecover", 'ans = TypeName(x.AutoRecover)', 'ans = TypeName(x.AutoRecover.Enabled)'),
        ("Build", 'ans = TypeName(x.Build)', 'ans = CStr(x.Build > 0)'),
        ("CalculateUntilAsyncQueriesDone", 'x.CalculateUntilAsyncQueriesDone: ans = "OK"', 'x.CalculateUntilAsyncQueriesDone: ans = "OK2"'),
        ("CalculationInterruptKey", 'Dim old As Long: old = x.CalculationInterruptKey: x.CalculationInterruptKey = xlAnyKey: ans = CStr(x.CalculationInterruptKey): x.CalculationInterruptKey = old', 'Dim old As Long: old = x.CalculationInterruptKey: x.CalculationInterruptKey = xlEscKey: ans = CStr(x.CalculationInterruptKey): x.CalculationInterruptKey = old'),
        ("Caller", 'ans = TypeName(x.Caller)', 'ans = CStr(IsError(x.Caller))'),
        ("Caption", 'Dim old As Variant: old = x.Caption: x.Caption = "PyTest": ans = CStr(x.Caption): x.Caption = Empty', 'ans = TypeName(x.Caption)'),
        _app_bool("ChartDataPointTrack"),
        ("CheckAbort", 'x.CheckAbort: ans = "OK"', 'x.CheckAbort ws.Range("A1"): ans = "OK"'),
        ("COMAddIns", 'ans = TypeName(x.COMAddIns)', 'ans = CStr(x.COMAddIns.Count >= 0)'),
        _app_bool("ConstrainNumeric"),
        _app_bool("ControlCharacters"),
        _app_bool("CopyObjectsWithCells"),
        ("Cursor", 'Dim old As Long: old = x.Cursor: x.Cursor = xlWait: ans = CStr(x.Cursor): x.Cursor = old', 'Dim old As Long: old = x.Cursor: x.Cursor = xlDefault: ans = CStr(x.Cursor): x.Cursor = old'),
        ("CursorMovement", 'Dim old As Long: old = x.CursorMovement: x.CursorMovement = xlLogicalCursor: ans = CStr(x.CursorMovement): x.CursorMovement = old', 'Dim old As Long: old = x.CursorMovement: x.CursorMovement = xlVisualCursor: ans = CStr(x.CursorMovement): x.CursorMovement = old'),
        ("DDEAppReturnCode", 'ans = CStr(x.DDEAppReturnCode)', 'ans = TypeName(x.DDEAppReturnCode)'),
        ("DefaultWebOptions", 'ans = TypeName(x.DefaultWebOptions)', 'ans = TypeName(x.DefaultWebOptions.OrganizeInFolder)'),
        _app_bool("DeferAsyncQueries"),
        ("Dialogs", 'ans = TypeName(x.Dialogs)', 'ans = CStr(x.Dialogs.Count > 100)'),
        ("DisplayCommentIndicator", 'Dim old As Long: old = x.DisplayCommentIndicator: x.DisplayCommentIndicator = xlNoIndicator: ans = CStr(x.DisplayCommentIndicator): x.DisplayCommentIndicator = old', 'Dim old As Long: old = x.DisplayCommentIndicator: x.DisplayCommentIndicator = xlCommentIndicatorOnly: ans = CStr(x.DisplayCommentIndicator): x.DisplayCommentIndicator = old'),
        _app_bool("DisplayFormulaAutoComplete"),
        _app_bool("DisplayFormulaBar"),
        _app_bool("DisplayFunctionToolTips"),
        _app_bool("DisplayInsertOptions"),
        _app_bool("DisplayNoteIndicator"),
        _app_bool("DisplayPasteOptions"),
        _app_bool("DisplayScrollBars"),
        _app_bool("DisplayStatusBar"),
        _app_bool("EditDirectlyInCell"),
        _app_bool("EnableAnimations"),
        _app_bool("EnableAutoComplete"),
        ("EnableCancelKey", 'Dim old As Long: old = x.EnableCancelKey: x.EnableCancelKey = xlErrorHandler: ans = CStr(x.EnableCancelKey): x.EnableCancelKey = old', 'Dim old As Long: old = x.EnableCancelKey: x.EnableCancelKey = xlInterrupt: ans = CStr(x.EnableCancelKey): x.EnableCancelKey = old'),
        _app_bool("EnableCheckFileExtensions"),
        _app_bool("EnableLargeOperationAlert"),
        _app_bool("EnableLivePreview"),
        _app_bool("EnableMacroAnimations"),
        _app_bool("EnableSound"),
        _app_bool("ExtendList"),
        ("FileDialog", 'ans = TypeName(x.FileDialog(msoFileDialogOpen))', 'ans = CStr(x.FileDialog(msoFileDialogSaveAs).DialogType)'),
        _app_bool("FlashFill"),
        _app_bool("FlashFillMode"),
        _app_bool("GenerateGetPivotData"),
        ("GenerateTableRefs", 'Dim old As Long: old = x.GenerateTableRefs: x.GenerateTableRefs = xlGenerateTableRefA1: ans = CStr(x.GenerateTableRefs): x.GenerateTableRefs = old', 'Dim old As Long: old = x.GenerateTableRefs: x.GenerateTableRefs = xlGenerateTableRefStruct: ans = CStr(x.GenerateTableRefs): x.GenerateTableRefs = old'),
        ("GetCustomListContents", 'Dim c As Variant: c = x.GetCustomListContents(1): ans = CStr(IsArray(c)) & "|" & CStr(UBound(c))', 'Dim c As Variant: c = x.GetCustomListContents(2): ans = CStr(c(1))'),
        ("Height", 'ans = TypeName(x.Height)', 'ans = CStr(x.Height > 0)'),
        _app_bool("HighQualityModeForGraphics"),
        _app_ro_bool("IsSandboxed"),
        ("LargeOperationCellThousandCount", 'Dim old As Long: old = x.LargeOperationCellThousandCount: x.LargeOperationCellThousandCount = 64: ans = CStr(x.LargeOperationCellThousandCount): x.LargeOperationCellThousandCount = old', 'Dim old As Long: old = x.LargeOperationCellThousandCount: x.LargeOperationCellThousandCount = 32: ans = CStr(x.LargeOperationCellThousandCount): x.LargeOperationCellThousandCount = old'),
        ("Left", 'ans = TypeName(x.Left)', 'ans = CStr(x.Left >= -10000)'),
        ("MailSession", 'ans = TypeName(x.MailSession)', 'ans = CStr(IsNull(x.MailSession) Or VarType(x.MailSession) = vbBoolean Or VarType(x.MailSession) = vbString)'),
        ("MailSystem", 'ans = TypeName(x.MailSystem)', 'ans = CStr(x.MailSystem >= 0)'),
        _app_bool("MapPaperSize"),
        _app_ro_bool("MathCoprocessorAvailable"),
        ("MaxSupportedCompatibilityVersion", 'ans = TypeName(x.MaxSupportedCompatibilityVersion)', 'ans = CStr(x.MaxSupportedCompatibilityVersion > 0)'),
        _app_bool("MergeInstances"),
        _app_ro_bool("MouseAvailable"),
        _app_bool("MoveAfterReturn"),
        ("MoveAfterReturnDirection", 'Dim old As Long: old = x.MoveAfterReturnDirection: x.MoveAfterReturnDirection = xlToRight: ans = CStr(x.MoveAfterReturnDirection): x.MoveAfterReturnDirection = old', 'Dim old As Long: old = x.MoveAfterReturnDirection: x.MoveAfterReturnDirection = xlDown: ans = CStr(x.MoveAfterReturnDirection): x.MoveAfterReturnDirection = old'),
        ("MultiThreadedCalculation", 'ans = TypeName(x.MultiThreadedCalculation)', 'ans = TypeName(x.MultiThreadedCalculation.Enabled)'),
        ("ODBCErrors", 'ans = TypeName(x.ODBCErrors) & "|" & x.ODBCErrors.Count', 'ans = CStr(x.ODBCErrors.Count)'),
        ("ODBCTimeout", 'Dim old As Long: old = x.ODBCTimeout: x.ODBCTimeout = 60: ans = CStr(x.ODBCTimeout): x.ODBCTimeout = old', 'Dim old As Long: old = x.ODBCTimeout: x.ODBCTimeout = 45: ans = CStr(x.ODBCTimeout): x.ODBCTimeout = old'),
        ("OLEDBErrors", 'ans = TypeName(x.OLEDBErrors) & "|" & x.OLEDBErrors.Count', 'ans = CStr(x.OLEDBErrors.Count)'),
        ("OnKey", 'x.OnKey "^k": ans = "OK"', 'x.OnKey "^k", "": ans = "OK"'),
        ("OnRepeat", 'x.OnRepeat "", "": ans = "OK"', 'x.OnRepeat "Again", "": ans = "OK"'),
        ("OnUndo", 'x.OnUndo "", "": ans = "OK"', 'x.OnUndo "Back", "": ans = "OK"'),
        _app_bool("PivotTableSelection"),
        ("PreviousSelections", 'ans = TypeName(x.PreviousSelections)', 'ans = CStr(IsNull(x.PreviousSelections) Or IsArray(x.PreviousSelections))'),
        _app_bool("PrintCommunication"),
        _app_bool("PromptForSummaryInfo"),
        ("ProtectedViewWindows", 'ans = TypeName(x.ProtectedViewWindows) & "|" & x.ProtectedViewWindows.Count', 'ans = CStr(x.ProtectedViewWindows.Count)'),
        ("RecentFiles", 'ans = TypeName(x.RecentFiles)', 'ans = CStr(x.RecentFiles.Count >= 0)'),
        _app_ro_bool("RecordRelative"),
        ("RegisteredFunctions", 'ans = TypeName(x.RegisteredFunctions)', 'ans = CStr(IsNull(x.RegisteredFunctions) Or IsArray(x.RegisteredFunctions))'),
        _app_bool("RollZoom"),
        _app_bool("ShowChartTipNames"),
        _app_bool("ShowChartTipValues"),
        _app_bool("ShowQuickAnalysis"),
        _app_bool("ShowToolTips"),
        ("SpellingOptions", 'ans = TypeName(x.SpellingOptions)', 'ans = TypeName(x.SpellingOptions.IgnoreCaps)'),
        ("StatusBar", 'x.StatusBar = "Working": ans = CStr(x.StatusBar): x.StatusBar = False', 'x.StatusBar = False: ans = CStr(x.StatusBar)'),
        ("ThisWorkbook", 'ans = TypeName(x.ThisWorkbook)', 'ans = CStr(Len(x.ThisWorkbook.Name) > 0)'),
        ("Top", 'ans = TypeName(x.Top)', 'ans = CStr(x.Top >= -10000)'),
        _app_bool("TransitionNavigKeys"),
        ("UsableHeight", 'ans = TypeName(x.UsableHeight)', 'ans = CStr(x.UsableHeight > 0)'),
        ("UsableWidth", 'ans = TypeName(x.UsableWidth)', 'ans = CStr(x.UsableWidth > 0)'),
        ("UsedObjects", 'ans = TypeName(x.UsedObjects)', 'ans = CStr(x.UsedObjects.Count >= 0)'),
        _app_ro_bool("UserControl"),
        ("Version", 'ans = TypeName(x.Version)', 'ans = CStr(Val(x.Version) >= 12)'),
        ("Volatile", 'x.Volatile True: ans = "OK"', 'x.Volatile False: ans = "OK"'),
        _app_bool("WarnOnFunctionNameConflict"),
        ("Watches", 'ans = TypeName(x.Watches) & "|" & x.Watches.Count', 'ans = CStr(x.Watches.Count)'),
        ("Width", 'ans = TypeName(x.Width)', 'ans = CStr(x.Width > 0)'),
        _app_ro_bool("WindowsForPens"),
    ]),
    ("Workbook", "Workbook", "    Set x = wb\n", [
        ("CustomXMLParts", 'ans = TypeName(x.CustomXMLParts)', 'ans = CStr(x.CustomXMLParts.Count >= 0)'),
        ("FullNameURLEncoded", 'ans = CStr(Len(x.FullNameURLEncoded) > 0)', 'ans = TypeName(x.FullNameURLEncoded)'),
        ("Model", 'ans = TypeName(x.Model)', 'ans = CStr(x.Model.ModelTables.Count)'),
        ("PublishObjects", 'ans = TypeName(x.PublishObjects) & "|" & x.PublishObjects.Count', 'ans = CStr(x.PublishObjects.Count)'),
        ("Queries", 'ans = TypeName(x.Queries) & "|" & x.Queries.Count', 'ans = CStr(x.Queries.Count)'),
        ("Research", 'ans = TypeName(x.Research)', 'ans = TypeName(x.Research.Parent)'),
        ("RunAutoMacros", 'x.RunAutoMacros xlAutoOpen: ans = "OK"', 'x.RunAutoMacros xlAutoClose: ans = "OK"'),
        ("Signatures", 'ans = TypeName(x.Signatures) & "|" & x.Signatures.Count', 'ans = CStr(x.Signatures.Count)'),
        ("UserStatus", 'ans = CStr(IsArray(x.UserStatus))', 'ans = CStr(UBound(x.UserStatus, 2))'),
        ("VBProject", 'ans = TypeName(x.VBProject)', 'ans = CStr(x.VBProject.VBComponents.Count >= 1)'),
    ]),
]


def build_class_source(cls_name: str, vba_type: str, setup_code: str, cases: list[tuple[str, str, str]]) -> str:
    helpers: list[str] = []
    early_cases: list[str] = []
    late_cases: list[str] = []
    early_calls: list[str] = []
    late_calls: list[str] = []
    for idx, (member, r1, r2) in enumerate(cases):
        for suffix, sig in (
            ("E", f"ByVal wb As Workbook, ByVal ws As Worksheet, ByVal x As {vba_type}"),
            ("L", "ByVal wb As Workbook, ByVal ws As Worksheet, ByVal x As Object"),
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
        early_cases.append(
            f"    Case {idx}\n"
            f"        If rnd = 1 Then ans = M_{idx}_1_E(wb, ws, x) Else ans = M_{idx}_2_E(wb, ws, x)"
        )
        late_cases.append(
            f"    Case {idx}\n"
            f"        If rnd = 1 Then ans = M_{idx}_1_L(wb, ws, x) Else ans = M_{idx}_2_L(wb, ws, x)"
        )
        early_calls.append(f"    out = out & \"{member}=\" & RunOneEarly({idx}, rnd) & vbLf")
        late_calls.append(f"    out = out & \"{member}=\" & RunOneLate({idx}, rnd) & vbLf")
    return (
        "Option Explicit\n\n"
        + "\n\n".join(helpers)
        + "\n\n"
        + f"Public Function RunOneEarly(ByVal which As Long, ByVal rnd As Long) As String\n"
        + f"    Dim wb As Workbook, ws As Worksheet, x As {vba_type}, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + setup_code
        + "    Select Case which\n"
        + "\n".join(early_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneEarly = ans\nEnd Function\n\n"
        + "Public Function RunOneLate(ByVal which As Long, ByVal rnd As Long) As String\n"
        + "    Dim wb As Workbook, ws As Worksheet, x As Object, ans As String\n"
        + "    Set wb = Workbooks.Add(xlWBATWorksheet)\n"
        + "    Set ws = wb.Worksheets(1)\n"
        + setup_code
        + "    Select Case which\n"
        + "\n".join(late_cases)
        + "\n    End Select\n"
        + "    wb.Close SaveChanges:=False\n"
        + "    RunOneLate = ans\nEnd Function\n\n"
        + "Public Function RunEarly(ByVal rnd As Long) As String\n"
        + "    Dim out As String\n"
        + "\n".join(early_calls)
        + "\n    RunEarly = out\nEnd Function\n\n"
        + "Public Function RunLate(ByVal rnd As Long) As String\n"
        + "    Dim out As String\n"
        + "\n".join(late_calls)
        + "\n    RunLate = out\nEnd Function\n"
    )


def parse_report(text: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in text.splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


def main() -> None:
    from pyopenvba.exceptions import VBAUnsupportedError
    from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

    sources: dict[str, str] = {}
    supported_cases: dict[str, list[tuple[str, str, str]]] = {}
    predicted: dict[str, dict[str, dict[str, str]]] = {}

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    total_rows = 0
    skipped = 0
    for cls_name, vba_type, setup_code, cases in SPECS:
        src = build_class_source(cls_name, vba_type, setup_code, cases)
        mod = f"B11Verify_{cls_name}"
        app.add_module(src, name=mod)
        kept: list[tuple[str, str, str]] = []
        cls_pred: dict[str, dict[str, str]] = {}
        for idx, (m, r1, r2) in enumerate(cases):
            try:
                cls_pred[m] = {
                    "r1_early": str(app.run(f"{mod}.RunOneEarly", idx, 1)),
                    "r1_late": str(app.run(f"{mod}.RunOneLate", idx, 1)),
                    "r2_early": str(app.run(f"{mod}.RunOneEarly", idx, 2)),
                    "r2_late": str(app.run(f"{mod}.RunOneLate", idx, 2)),
                }
                kept.append((m, r1, r2))
            except VBAUnsupportedError:
                skipped += 1
        supported_cases[cls_name] = kept
        sources[cls_name] = build_class_source(cls_name, vba_type, setup_code, kept)
        predicted[cls_name] = cls_pred
        total_rows += len(kept)
    print(
        f"Predicted {total_rows} rows across {len(SPECS)} classes x 2 rounds x 2 bindings "
        f"(skipped {skipped} hitting VBAUnsupportedError).",
        flush=True,
    )

    measured: dict[str, dict[str, dict[str, str]]] = {}
    matches: list[list[str]] = []
    mismatches: list[dict[str, object]] = []

    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for cls_name, _, _, _ in SPECS:
            cases = supported_cases[cls_name]
            members = [m for m, _, _ in cases]
            if not members:
                measured[cls_name] = {}
                continue
            src = sources[cls_name]
            reports: dict[str, dict[str, str]] = {}
            for tag, fn, rnd in (
                ("r1_early", "RunEarly", 1),
                ("r1_late", "RunLate", 1),
                ("r2_early", "RunEarly", 2),
                ("r2_late", "RunLate", 2),
            ):
                try:
                    done = excel.run_vba(src, fn, (rnd,), timeout=120.0, line_numbers=False)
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
                if row == predicted[cls_name][m]:
                    matches.append([cls_name, m])
                    cls_match += 1
                else:
                    mismatches.append({
                        "object": cls_name,
                        "member": m,
                        "predicted": predicted[cls_name][m],
                        "excel": row,
                    })
            measured[cls_name] = cls_meas
            print(f"  {cls_name}: {cls_match}/{len(members)} exact matches", flush=True)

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
