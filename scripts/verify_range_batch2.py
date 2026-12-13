"""Two consecutive fresh held-out live Excel verification rounds (early-bound and
late-bound) for 41 zero-gap PARTIAL core Range members.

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

OUT = ROOT / "tests/fixtures/range_verify_batch2.json"

# (member_name, round1_body, round2_body)
# Each body receives (ws, r1, r2) where r1 = ws.Range("B2:D5") and r2 = ws.Range("C3")
# typed either As Range (RunEarly) or As Object (RunLate).
SPECS: list[tuple[str, str, str]] = [
    ("Activate", "r2.Activate: ans = ActiveCell.Address(False, False)", 'ws.Range("E7").Activate: ans = ActiveCell.Address(False, False)'),
    ("Address", "ans = r1.Address & \"|\" & r1.Address(False, False)", "ans = r2.Address(True, False) & \"|\" & r2.Address(False, True)"),
    ("AddressLocal", "ans = r1.AddressLocal", "ans = r2.AddressLocal(False, False)"),
    ("AllowEdit", "ans = CStr(r1.AllowEdit)", "ans = CStr(r2.AllowEdit)"),
    ("Areas", "ans = TypeName(r1.Areas) & \"|\" & r1.Areas.Count", 'Dim u As Range: Set u = Application.Union(r1, ws.Range("F1:G2")): ans = CStr(u.Areas.Count)'),
    ("AutoComplete", 'ws.Range("C1").Value = "Apple": ws.Range("C2").Value = "Apricot": ans = r2.AutoComplete("Ap")', 'ws.Range("C1").Value = "Banana": ws.Range("C2").Value = "Berry": ans = r2.AutoComplete("Ba")'),
    ("Calculate", 'r2.Formula = "=2+3": r2.Calculate: ans = CStr(r2.Value)', 'ws.Range("A1").Value = 10: r2.Formula = "=A1*4": r2.Calculate: ans = CStr(r2.Value)'),
    ("Cells", "ans = r1.Cells(1, 1).Address(False, False) & \"|\" & r1.Cells(2, 3).Address(False, False)", "ans = r2.Cells(1, 1).Address(False, False) & \"|\" & r1.Cells(4, 2).Address(False, False)"),
    ("Characters", 'r2.Value = "Hello World": ans = r2.Characters(1, 5).Text', 'r2.Value = "Excel VBA": ans = r2.Characters(7, 3).Text'),
    ("Column", "ans = CStr(r1.Column)", "ans = CStr(r2.Column)"),
    ("CommentThreaded", "ans = CStr(r2.CommentThreaded Is Nothing)", "ans = TypeName(r2.CommentThreaded)"),
    ("Count", "ans = CStr(r1.Count)", "ans = CStr(r2.Count)"),
    ("CountLarge", "ans = CStr(r1.CountLarge)", "ans = CStr(ws.Columns(1).CountLarge)"),
    ("DisplayFormat", "ans = TypeName(r2.DisplayFormat)", 'r2.Font.Bold = True: ans = CStr(r2.DisplayFormat.Font.Bold)'),
    ("End", 'ws.Range("C3").Value = 1: ws.Range("C4").Value = 2: ws.Range("C5").Value = 3: ans = r2.End(xlDown).Address(False, False)', 'ws.Range("C3").Value = 1: ws.Range("D3").Value = 2: ws.Range("E3").Value = 3: ans = r2.End(xlToRight).Address(False, False)'),
    ("EntireColumn", "ans = r2.EntireColumn.Address(False, False)", "ans = r1.EntireColumn.Address(False, False)"),
    ("EntireRow", "ans = r2.EntireRow.Address(False, False)", "ans = r1.EntireRow.Address(False, False)"),
    ("Errors", "ans = TypeName(r2.Errors)", "ans = CStr(r2.Errors.Item(xlEvaluateToError).Value)"),
    ("Font", "ans = TypeName(r2.Font)", "r2.Font.Italic = True: ans = CStr(r2.Font.Italic)"),
    ("FormatConditions", "ans = TypeName(r1.FormatConditions) & \"|\" & r1.FormatConditions.Count", "r1.FormatConditions.Add xlCellValue, xlGreater, 5: ans = CStr(r1.FormatConditions.Count)"),
    ("HasFormula", 'r2.Value = 42: ans = CStr(r2.HasFormula)', 'r2.Formula = "=1+2": ans = CStr(r2.HasFormula)'),
    ("HasRichDataType", "ans = CStr(r2.HasRichDataType)", "ans = CStr(r1.HasRichDataType)"),
    ("Height", "ans = TypeName(r2.Height) & \"|\" & (r2.Height > 0)", "ans = CStr(r1.Height > r2.Height)"),
    ("ID", 'ans = r2.ID', 'r2.ID = "tag1": ans = r2.ID'),
    ("Interior", "ans = TypeName(r2.Interior)", "r2.Interior.Color = RGB(255, 0, 0): ans = CStr(r2.Interior.Color)"),
    ("Left", "ans = TypeName(r2.Left) & \"|\" & (r2.Left > 0)", "ans = CStr(r2.Left > r1.Left)"),
    ("LinkedDataTypeState", "ans = CStr(r2.LinkedDataTypeState)", "ans = CStr(r1.LinkedDataTypeState)"),
    ("ListHeaderRows", 'ws.Range("B2").Value = "Name": ws.Range("B3").Value = "Alice": ws.Range("C2").Value = "Val": ws.Range("C3").Value = 10: ans = CStr(ws.Range("B2:C3").ListHeaderRows)', 'ws.Range("B2").Value = 1: ws.Range("B3").Value = 2: ans = CStr(ws.Range("B2:B3").ListHeaderRows)'),
    ("MergeArea", "ans = r2.MergeArea.Address(False, False)", 'ws.Range("C3:D4").Merge: ans = r2.MergeArea.Address(False, False)'),
    ("Offset", "ans = r2.Offset(2, 3).Address(False, False)", "ans = r1.Offset(-1, 1).Address(False, False)"),
    ("PrefixCharacter", 'r2.Value = "abc": ans = r2.PrefixCharacter', 'r2.Value = "\'123": ans = r2.PrefixCharacter'),
    ("QueryTable", "ans = CStr(r2.QueryTable Is Nothing)", "ans = TypeName(r2.QueryTable)"),
    ("Resize", "ans = r2.Resize(3, 2).Address(False, False)", "ans = r1.Resize(1, 4).Address(False, False)"),
    ("Row", "ans = CStr(r1.Row)", "ans = CStr(r2.Row)"),
    ("Select", "r1.Select: ans = Selection.Address(False, False)", "r2.Select: ans = Selection.Address(False, False)"),
    ("Show", "r2.Show: ans = r2.Address(False, False)", "r1.Show: ans = r1.Address(False, False)"),
    ("SparklineGroups", "ans = TypeName(r2.SparklineGroups) & \"|\" & r2.SparklineGroups.Count", "ans = CStr(r1.SparklineGroups.Count)"),
    ("Summary", "ans = CStr(r2.Summary)", "ans = CStr(r1.Summary)"),
    ("Top", "ans = TypeName(r2.Top) & \"|\" & (r2.Top > 0)", "ans = CStr(r2.Top > r1.Top)"),
    ("Width", "ans = TypeName(r2.Width) & \"|\" & (r2.Width > 0)", "ans = CStr(r1.Width > r2.Width)"),
    ("Worksheet", "ans = CStr(r1.Worksheet Is ws)", "ans = r2.Worksheet.Name"),
]

VBA_TEMPLATE = """Option Explicit

%(helpers)s

Public Function RunEarly(ByVal which As Long, ByVal rnd As Long) As String
    Dim wb As Workbook, ws As Worksheet, r1 As Range, r2 As Range, ans As String
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    Set r1 = ws.Range("B2:D5")
    Set r2 = ws.Range("C3")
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
    Dim wb As Workbook, ws As Worksheet, r1 As Object, r2 As Object, ans As String
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    Set r1 = ws.Range("B2:D5")
    Set r2 = ws.Range("C3")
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
    for idx, (_, r1, r2) in enumerate(SPECS):
        for suffix, sig in (
            ("E", "ByVal ws As Worksheet, ByVal r1 As Range, ByVal r2 As Range"),
            ("L", "ByVal ws As Worksheet, ByVal r1 As Object, ByVal r2 As Object"),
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
        early_dispatch.append(f"    Case {idx}\n        ans = Case_{idx}_E(ws, r1, r2, rnd)")
        late_dispatch.append(f"    Case {idx}\n        ans = Case_{idx}_L(ws, r1, r2, rnd)")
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
    app.add_module(source, name="RangeVerify2")
    predicted: dict[str, dict[str, str]] = {}
    for idx, (member, _, _) in enumerate(SPECS):
        predicted[member] = {
            "r1_early": str(app.run("RangeVerify2.RunEarly", idx, 1)),
            "r1_late": str(app.run("RangeVerify2.RunLate", idx, 1)),
            "r2_early": str(app.run("RangeVerify2.RunEarly", idx, 2)),
            "r2_late": str(app.run("RangeVerify2.RunLate", idx, 2)),
        }
    print(f"Predicted {len(SPECS)} Range members x 2 rounds x 2 bindings.", flush=True)

    measured: dict[str, dict[str, str]] = {}
    matches: list[str] = []
    mismatches: list[dict[str, object]] = []
    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for idx, (member, _, _) in enumerate(SPECS):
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
            measured[member] = row
            if row == predicted[member]:
                matches.append(member)
            else:
                mismatches.append({"member": member, "predicted": predicted[member], "excel": row})
                print(f"DIFF Range.{member}: pred={predicted[member]} excel={row}", flush=True)

    print(f"\nEXACT MATCHES (both rounds, early+late): {len(matches)}/{len(SPECS)}")
    print(f"MISMATCHES: {len(mismatches)}")
    record = {
        "measured_at": datetime.now(timezone.utc).isoformat(),
        "source": source,
        "matches": matches,
        "mismatches": mismatches,
        "cases": [[member, measured[member]] for member, _, _ in SPECS],
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
