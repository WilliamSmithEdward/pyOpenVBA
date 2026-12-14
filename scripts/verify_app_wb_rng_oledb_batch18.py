"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 18:
Remaining safe zero-gap members across Application, Workbook, Range, OLEDBConnection, CalculatedItems, Errors,
ConditionValue, WebOptions, SmartDocument, SortField, CustomXMLParts, SignatureSet, ModelRelationships, ModelTables,
and Workbooks.
"""

from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError

OUT = Path("tests/fixtures/app_wb_rng_oledb_verify_batch18.json")

CLASSES: list[dict[str, object]] = [
    {
        "name": "Application_Safe",
        "checklist_class": "Application",
        "var_type": "Application",
        "setup": "Dim x As Application: Set x = Application\n",
        "cases": [
            ("AskToUpdateLinks", "ans = TypeName(x.AskToUpdateLinks)", "Dim old As Boolean: old = x.AskToUpdateLinks: x.AskToUpdateLinks = Not old: ans = CStr(x.AskToUpdateLinks = (Not old)): x.AskToUpdateLinks = old"),
            ("Build", "ans = TypeName(x.Build)", "ans = CStr(x.Build > 0)"),
            ("CanPlaySounds", "ans = TypeName(x.CanPlaySounds)", "ans = CStr(x.CanPlaySounds = True Or x.CanPlaySounds = False)"),
            ("Caption", "ans = TypeName(x.Caption)", "ans = CStr(Len(x.Caption) >= 0)"),
            ("ControlCharacters", "ans = TypeName(x.ControlCharacters)", "Dim old As Boolean: old = x.ControlCharacters: x.ControlCharacters = Not old: ans = CStr(x.ControlCharacters = (Not old)): x.ControlCharacters = old"),
            ("CustomListCount", "ans = TypeName(x.CustomListCount)", "ans = CStr(x.CustomListCount >= 4)"),
            ("DDEAppReturnCode", "ans = TypeName(x.DDEAppReturnCode)", "ans = CStr(x.DDEAppReturnCode)"),
            ("DefaultPivotTableLayoutOptions", "ans = TypeName(x.DefaultPivotTableLayoutOptions)", "ans = CStr(x.DefaultPivotTableLayoutOptions.Creator)"),
            ("FeatureInstall", "ans = TypeName(x.FeatureInstall)", "ans = CStr(x.FeatureInstall >= 0)"),
            ("FileConverters", "ans = TypeName(x.FileConverters)", "ans = CStr(IsEmpty(x.FileConverters) Or IsArray(x.FileConverters))"),
            ("FileExportConverters", "ans = TypeName(x.FileExportConverters)", "ans = CStr(x.FileExportConverters.Count >= 0)"),
            ("GetPhonetic", 'ans = x.GetPhonetic("abc")', 'ans = TypeName(x.GetPhonetic("abc"))'),
            ("LanguageSettings", "ans = TypeName(x.LanguageSettings)", "ans = CStr(x.LanguageSettings.LanguageID(2) > 0)"),
            ("MailSystem", "ans = TypeName(x.MailSystem)", "ans = CStr(x.MailSystem >= 0)"),
            ("OnRepeat", 'x.OnRepeat "R", "M": x.OnRepeat "", "": ans = "OK"', 'x.OnRepeat "", "": ans = "OK2"'),
            ("OnUndo", 'x.OnUndo "U", "M": x.OnUndo "", "": ans = "OK"', 'x.OnUndo "", "": ans = "OK2"'),
            ("OnWindow", "ans = TypeName(x.OnWindow)", 'Dim old As String: old = x.OnWindow: x.OnWindow = "MyWin": ans = CStr(Len(x.OnWindow) > 0): x.OnWindow = old'),
            ("OrganizationName", "ans = TypeName(x.OrganizationName)", "ans = CStr(Len(x.OrganizationName) >= 0)"),
            ("ProductCode", "ans = TypeName(x.ProductCode)", "ans = CStr(Len(x.ProductCode) >= 0)"),
            ("SharePointVersion", 'ans = CStr(x.SharePointVersion("http://invalid.local"))', 'ans = TypeName(x.SharePointVersion("http://invalid.local"))'),
        ],
    },
    {
        "name": "Workbook_Safe",
        "checklist_class": "Workbook",
        "var_type": "Workbook",
        "setup": "Dim x As Workbook: Set x = wb\n",
        "cases": [
            ("Activate", "x.Activate: ans = CStr(Application.ActiveWorkbook Is x)", "x.Activate: ans = TypeName(Application.ActiveWorkbook)"),
            ("NewWindow", "Dim w2 As Window: Set w2 = x.NewWindow: ans = CStr(x.Windows.Count): w2.Close", "Dim w2 As Window: Set w2 = x.NewWindow: ans = TypeName(w2): w2.Close"),
            ("EnableConnections", 'x.EnableConnections: ans = "OK"', 'x.EnableConnections: ans = "OK2"'),
            ("AcceptAllChanges", 'x.AcceptAllChanges: ans = "OK"', 'x.AcceptAllChanges: ans = "OK2"'),
            ("RejectAllChanges", 'x.RejectAllChanges: ans = "OK"', 'x.RejectAllChanges: ans = "OK2"'),
            ("HighlightChangesOptions", 'x.HighlightChangesOptions: ans = "OK"', 'x.HighlightChangesOptions xlAllChanges: ans = "OK"'),
            ("PurgeChangeHistoryNow", 'x.PurgeChangeHistoryNow 30: ans = "OK"', 'x.PurgeChangeHistoryNow 1: ans = "OK"'),
            ("ExclusiveAccess", "ans = CStr(x.ExclusiveAccess)", "ans = TypeName(x.ExclusiveAccess)"),
            ("UnprotectSharing", 'x.UnprotectSharing: ans = "OK"', 'x.UnprotectSharing "pw": ans = "OK"'),
            ("EndReview", 'x.EndReview: ans = "OK"', 'x.EndReview: ans = "OK2"'),
            ("RemoveUser", 'x.RemoveUser 1: ans = "OK"', 'x.RemoveUser 2: ans = "OK"'),
            ("LockServerFile", 'x.LockServerFile: ans = "OK"', 'x.LockServerFile: ans = "OK2"'),
            ("UpdateFromFile", 'x.UpdateFromFile: ans = "OK"', 'x.UpdateFromFile: ans = "OK2"'),
            ("SetLinkOnData", 'x.SetLinkOnData "MissingLink", "Proc": ans = "OK"', 'x.SetLinkOnData "MissingLink": ans = "OK"'),
            ("WriteReservedBy", "ans = TypeName(x.WriteReservedBy)", "ans = CStr(Len(x.WriteReservedBy) >= 0)"),
            ("CommandBars", "ans = TypeName(x.CommandBars)", "ans = CStr(x.CommandBars.Count >= 0)"),
            ("Container", "ans = TypeName(x.Container)", "ans = CStr(x.Container Is Nothing)"),
            ("ContentTypeProperties", "ans = TypeName(x.ContentTypeProperties)", "ans = CStr(x.ContentTypeProperties.Count)"),
            ("DocumentLibraryVersions", "ans = TypeName(x.DocumentLibraryVersions)", "ans = CStr(x.DocumentLibraryVersions.Count)"),
            ("GetWorkflowTasks", "ans = TypeName(x.GetWorkflowTasks)", "ans = CStr(x.GetWorkflowTasks.Count)"),
            ("GetWorkflowTemplates", "ans = TypeName(x.GetWorkflowTemplates)", "ans = CStr(x.GetWorkflowTemplates.Count)"),
            ("Mailer", "ans = TypeName(x.Mailer)", "ans = CStr(x.Mailer.Creator)"),
            ("Permission", "ans = TypeName(x.Permission)", "ans = CStr(x.Permission.Enabled)"),
            ("Research", "ans = TypeName(x.Research)", "ans = CStr(x.Research.Creator)"),
            ("ServerPolicy", "ans = TypeName(x.ServerPolicy)", "ans = CStr(x.ServerPolicy.Count)"),
            ("ServerViewableItems", "ans = TypeName(x.ServerViewableItems)", "ans = CStr(x.ServerViewableItems.Count)"),
            ("SharedWorkspace", "ans = TypeName(x.SharedWorkspace)", "ans = CStr(x.SharedWorkspace.Connected)"),
            ("SmartDocument", "ans = TypeName(x.SmartDocument)", "ans = CStr(x.SmartDocument.Creator)"),
        ],
    },
    {
        "name": "Range_Misc",
        "checklist_class": "Range",
        "var_type": "Range",
        "setup": 'ws.Range("A1").Value = "Hello"\nDim x As Range: Set x = ws.Range("A1")\n',
        "cases": [
            ("AllocateChanges", 'x.AllocateChanges: ans = "OK"', 'x.AllocateChanges: ans = "OK2"'),
            ("CellControl", "ans = TypeName(x.CellControl)", "ans = CStr(x.CellControl.Creator)"),
            ("DataTypeToText", 'x.DataTypeToText: ans = "OK"', 'x.DataTypeToText: ans = "OK2"'),
            ("DiscardChanges", 'x.DiscardChanges: ans = "OK"', 'x.DiscardChanges: ans = "OK2"'),
            ("EditionOptions", 'ans = CStr(x.EditionOptions(xlPublisher, xlAutomaticUpdate))', 'ans = CStr(x.EditionOptions(xlSubscriber, xlManualUpdate))'),
            ("Phonetic", "ans = TypeName(x.Phonetic)", "ans = x.Phonetic.Text"),
            ("Phonetics", "ans = TypeName(x.Phonetics)", "ans = CStr(x.Phonetics.Count)"),
            ("RemoveControls", 'x.RemoveControls: ans = "OK"', 'x.RemoveControls: ans = "OK2"'),
            ("ServerActions", "ans = TypeName(x.ServerActions)", "ans = CStr(x.ServerActions.Count)"),
            ("SetPhonetic", 'x.SetPhonetic: ans = "OK"', 'x.SetPhonetic: ans = CStr(x.Phonetics.Count)'),
            ("SoundNote", "ans = TypeName(x.SoundNote)", "ans = CStr(x.SoundNote.Creator)"),
        ],
    },
    {
        "name": "OLEDBConnection",
        "checklist_class": "OLEDBConnection",
        "var_type": "OLEDBConnection",
        "setup": (
            'Dim wc As WorkbookConnection: Set wc = wb.Connections.Add2("Conn1", "", "OLEDB;Provider=SQLOLEDB;", "SELECT 1", 2)\n'
            'Dim x As OLEDBConnection: Set x = wc.OLEDBConnection\n'
        ),
        "cases": [
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is wc)"),
            ("OLAP", "ans = CStr(x.OLAP)", "ans = TypeName(x.OLAP)"),
            ("IsConnected", "ans = CStr(x.IsConnected)", "ans = TypeName(x.IsConnected)"),
            ("Refreshing", "ans = CStr(x.Refreshing)", "ans = TypeName(x.Refreshing)"),
            ("RefreshDate", "ans = TypeName(x.RefreshDate)", "ans = CStr(IsDate(x.RefreshDate))"),
            ("CancelRefresh", 'x.CancelRefresh: ans = "OK"', 'x.CancelRefresh: ans = "OK2"'),
            ("ADOConnection", "ans = TypeName(x.ADOConnection)", "ans = CStr(x.ADOConnection Is Nothing)"),
            ("CalculatedMembers", "ans = TypeName(x.CalculatedMembers)", "ans = CStr(x.CalculatedMembers.Count)"),
            ("MakeConnection", 'x.MakeConnection: ans = "OK"', 'x.MakeConnection: ans = "OK2"'),
            ("Reconnect", 'x.Reconnect: ans = "OK"', 'x.Reconnect: ans = "OK2"'),
        ],
    },
    {
        "name": "CalculatedItems_Misc",
        "checklist_class": "CalculatedItems",
        "var_type": "CalculatedItems",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("Cat", "A", "B", "A"), Array("Val", 10, 20, 30)))\n'
            'Dim pc As PivotCache: Set pc = wb.PivotCaches.Create(xlDatabase, ws.Range("A1:B4"))\n'
            'Dim pt As PivotTable: Set pt = pc.CreatePivotTable(ws.Range("D1"), "PT1")\n'
            'pt.PivotFields("Cat").Orientation = xlRowField\n'
            'pt.AddDataField pt.PivotFields("Val"), "SumVal", xlSum\n'
            'pt.PivotFields("Cat").CalculatedItems.Add "C1", "=A+B"\n'
            'Dim x As CalculatedItems: Set x = pt.PivotFields("Cat").CalculatedItems\n'
        ),
        "cases": [
            ("_Default", "ans = TypeName(x(1))", "ans = x(1).Name"),
            ("Item", "ans = TypeName(x.Item(1))", "ans = x.Item(1).Name"),
        ],
    },
    {
        "name": "Errors_Misc",
        "checklist_class": "Errors",
        "var_type": "Errors",
        "setup": 'ws.Range("A1").Value = "123"\nDim x As Errors: Set x = ws.Range("A1").Errors\n',
        "cases": [
            ("Count", "ans = CStr(x.Count)", "ans = TypeName(x.Count)"),
            ("_NewEnum", "Dim it As Object, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)", "Dim it As Object: For Each it In x: ans = TypeName(it): Exit For: Next"),
        ],
    },
    {
        "name": "ConditionValue_Misc",
        "checklist_class": "ConditionValue",
        "var_type": "ConditionValue",
        "setup": (
            'ws.Range("A1:A3").Value = Application.Transpose(Array(1, 2, 3))\n'
            'Dim db As Databar: Set db = ws.Range("A1:A3").FormatConditions.AddDatabar\n'
            'Dim x As ConditionValue: Set x = db.MinPoint\n'
        ),
        "cases": [
            ("Value", "ans = TypeName(x.Value)", "ans = CStr(x.Value)"),
            ("Modify", "x.Modify xlConditionValueNumber, 0: ans = CStr(x.Type)", "x.Modify xlConditionValuePercent, 10: ans = CStr(x.Value)"),
        ],
    },
    {
        "name": "SortField_Misc",
        "checklist_class": "SortField",
        "var_type": "SortField",
        "setup": (
            'ws.Range("A1:A3").Value = Application.Transpose(Array(3, 1, 2))\n'
            'Dim x As SortField: Set x = ws.Sort.SortFields.Add(ws.Range("A1:A3"))\n'
        ),
        "cases": [
            ("SubField", "ans = TypeName(x.SubField)", "ans = CStr(x.SubField)"),
        ],
    },
    {
        "name": "CustomXMLParts_Misc",
        "checklist_class": "CustomXMLParts",
        "var_type": "CustomXMLParts",
        "setup": (
            'wb.CustomXMLParts.Add "<root><a/></root>"\n'
            'Dim x As CustomXMLParts: Set x = wb.CustomXMLParts\n'
        ),
        "cases": [
            ("Item", "ans = TypeName(x.Item(x.Count))", "ans = CStr(x.Item(x.Count).BuiltIn)"),
        ],
    },
    {
        "name": "WebOptions_Misc",
        "checklist_class": "WebOptions",
        "var_type": "WebOptions",
        "setup": "Dim x As WebOptions: Set x = wb.WebOptions\n",
        "cases": [
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
        ],
    },
    {
        "name": "Workbooks_Misc",
        "checklist_class": "Workbooks",
        "var_type": "Workbooks",
        "setup": "Dim x As Workbooks: Set x = Application.Workbooks\n",
        "cases": [
            ("CheckOut", 'x.CheckOut "http://invalid.local/book.xlsx": ans = "OK"', 'x.CheckOut "": ans = "OK"'),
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
    skipped_groups: set[str] = set()
    total_rows = 0

    print("Predicting in ExcelApplication...", flush=True)
    for spec in CLASSES:
        name = str(spec["name"])
        cases: list[tuple[str, str, str]] = spec["cases"]  # type: ignore[assignment]
        members = [c[0] for c in cases]
        src = build_clean_module(spec)
        sources[name] = src
        reports: dict[str, dict[str, str]] = {}
        try:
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
        except VBAUnsupportedError as exc:
            print(f"  SKIPPED {name} (VBAUnsupportedError: {exc})", flush=True)
            skipped_groups.add(name)
            continue
        total_rows += len(members)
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
            if name in skipped_groups:
                continue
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
        "sources": {k: v for k, v in sources.items() if k not in skipped_groups},
        "matches": matches,
        "mismatches": mismatches,
        "measured": measured,
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
