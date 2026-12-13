"""Live Excel VBA measurements for Wave 1 single-member MISSING Excel APIs:
- UserAccess.Delete, UserAccessList.DeleteAll
- WebOptions.UseDefaultFolderSuffix
- TextColumn2.TextDirection
- PageSetup.PrintQuality
- Windows.Arrange
"""
from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

OUT = Path(__file__).resolve().parents[1] / "tests/fixtures/quick_wins_wave1.json"

CASES: list[tuple[str, str]] = [
    (
        "useraccess_delete",
        """
        Dim aer As AllowEditRange, ua As UserAccess, c1 As Long, c2 As Long
        Set aer = ws.Protection.AllowEditRanges.Add("R1", ws.Range("A1:B2"))
        Set ua = aer.Users.Add("Everyone", True)
        c1 = aer.Users.Count
        ua.Delete
        c2 = aer.Users.Count
        ans = c1 & "|" & c2
        """,
    ),
    (
        "useraccesslist_deleteall",
        """
        Dim aer As AllowEditRange, c1 As Long, c2 As Long
        Set aer = ws.Protection.AllowEditRanges.Add("R1", ws.Range("A1:B2"))
        aer.Users.Add "Everyone", True
        c1 = aer.Users.Count
        aer.Users.DeleteAll
        c2 = aer.Users.Count
        ans = c1 & "|" & c2
        """,
    ),
    (
        "useraccesslist_deleteall_empty",
        """
        Dim aer As AllowEditRange
        Set aer = ws.Protection.AllowEditRanges.Add("R1", ws.Range("A1:B2"))
        aer.Users.DeleteAll
        ans = CStr(aer.Users.Count)
        """,
    ),
    (
        "weboptions_usedefaultfoldersuffix",
        """
        Dim wo As WebOptions, before1 As String, after1 As String
        Set wo = wb.WebOptions
        before1 = wo.FolderSuffix
        wo.UseDefaultFolderSuffix
        after1 = wo.FolderSuffix
        ans = before1 & "|" & after1
        """,
    ),
    (
        "textcolumn2_textdirection_default_and_set",
        """
        Dim s As Shape, tc As TextColumn2, d0 As Long, d1 As Long, d2 As Long
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 100, 40)
        Set tc = s.TextFrame2.Column
        d0 = tc.TextDirection
        tc.TextDirection = 2
        d1 = tc.TextDirection
        tc.TextDirection = 1
        d2 = tc.TextDirection
        ans = d0 & "|" & d1 & "|" & d2
        """,
    ),
    (
        "textcolumn2_textdirection_invalid",
        """
        Dim s As Shape
        Set s = ws.Shapes.AddTextbox(1, 10, 10, 100, 40)
        s.TextFrame2.Column.TextDirection = 99
        ans = "ok|" & s.TextFrame2.Column.TextDirection
        """,
    ),
    (
        "textcolumn2_textdirection_on_line",
        """
        Dim s As Shape
        Set s = ws.Shapes.AddLine(10, 10, 80, 40)
        ans = CStr(s.TextFrame2.Column.TextDirection)
        """,
    ),
    (
        "pagesetup_printquality_default",
        """
        Dim pq As Variant
        pq = ws.PageSetup.PrintQuality
        If IsArray(pq) Then
            ans = "arr|" & LBound(pq) & ".." & UBound(pq) & "|" & pq(1) & "|" & pq(2)
        Else
            ans = TypeName(pq) & "|" & CStr(pq)
        End If
        """,
    ),
    (
        "pagesetup_printquality_indexed",
        """
        ans = ws.PageSetup.PrintQuality(1) & "|" & ws.PageSetup.PrintQuality(2)
        """,
    ),
    (
        "pagesetup_printquality_bad_index",
        """
        ans = CStr(ws.PageSetup.PrintQuality(3))
        """,
    ),
    (
        "windows_arrange_styles",
        """
        Dim r1 As Variant, r2 As Variant, r3 As Variant
        r1 = Application.Windows.Arrange(xlArrangeStyleTiled)
        r2 = Application.Windows.Arrange(xlArrangeStyleHorizontal)
        r3 = Application.Windows.Arrange
        ans = TypeName(r1) & "|" & CStr(r1) & "|" & CStr(r2) & "|" & CStr(r3)
        """,
    ),
]

PROBE_TEMPLATE = """Option Explicit

%(helpers)s

Public Function Probe(ByVal which As Long) As String
    Dim wb As Workbook, ws As Worksheet, ans As String
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    On Error GoTo Failed
    Select Case which
%(cases)s
    End Select
Done:
    On Error Resume Next
    wb.Close SaveChanges:=False
    Probe = ans
    Exit Function
Failed:
    ans = "ERR " & Err.Number
    Resume Done
End Function
"""


def build_source() -> str:
    helpers = []
    dispatch = []
    for idx, (_, body) in enumerate(CASES):
        lines = [f"    {line.strip()}" for line in body.strip().splitlines() if line.strip()]
        helper = (
            f"Private Function Case_{idx}(ByVal wb As Workbook, ByVal ws As Worksheet) As String\n"
            f"    Dim ans As String\n"
            + "\n".join(lines)
            + f"\n    Case_{idx} = ans\nEnd Function"
        )
        helpers.append(helper)
        dispatch.append(f"    Case {idx}\n        ans = Case_{idx}(wb, ws)")
    return PROBE_TEMPLATE % {"helpers": "\n\n".join(helpers), "cases": "\n".join(dispatch)}


def main() -> None:
    source = build_source()
    answers: list[list[str]] = []
    with ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        for idx, (name, _) in enumerate(CASES):
            try:
                done = excel.run_vba(source, "Probe", (idx,), timeout=60.0, line_numbers=False)
                val = (
                    str(done.value)
                    if done.ok and not done.dialogs
                    else f"STOPPED {done.outcome} {done.error} {done.message} {done.dialogs}"
                )
            except HarnessError as exc:
                val = f"STOPPED {exc}"
            answers.append([name, val])
            print(f"{idx:2d} {name:46s} => {val}", flush=True)
    record = {
        "measured_at": datetime.now(timezone.utc).isoformat(),
        "source": source,
        "cases": answers,
    }
    OUT.write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
