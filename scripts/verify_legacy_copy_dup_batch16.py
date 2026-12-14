"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 16:
Legacy collections Duplicate (Arcs, Buttons, CheckBoxes, DropDowns, Lines, ListBoxes, OptionButtons, Ovals,
Pictures, Rectangles, TextBoxes, DrawingObjects), Button.Font, ListBox.Height, ListObject, Worksheet, and Pivot*
remaining zero-gap members (PivotCache, PivotTable, PivotTables, PivotField, PivotItem, PivotCell, PivotFilter).
"""

from __future__ import annotations

import json
import struct
import tempfile
import zlib
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError

OUT = Path("tests/fixtures/legacy_dup_pivot_verify_batch16.json")


def _make_tiny_png(path: Path) -> None:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", 2, 2, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\xff\x00\x00" * 2 for _ in range(2))
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")
    path.write_bytes(png)


def _dup_case() -> list[tuple[str, str, str]]:
    return [
        ("Duplicate", "Dim d As Object: Set d = x.Duplicate: ans = CStr(x.Count)", "Dim d As Object: Set d = x.Duplicate: ans = TypeName(d)"),
    ]


PIVOT_SETUP = (
    'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("Cat", "A", "B", "A"), Array("Val", 10, 20, 30)))\n'
    'Dim pc As PivotCache: Set pc = wb.PivotCaches.Create(xlDatabase, ws.Range("A1:B4"))\n'
    'Dim pt As PivotTable: Set pt = pc.CreatePivotTable(ws.Range("D1"), "PT1")\n'
    'pt.PivotFields("Cat").Orientation = xlRowField\n'
    'pt.AddDataField pt.PivotFields("Val"), "SumVal", xlSum\n'
)

CLASSES: list[dict[str, object]] = [
    {
        "name": "Button_Misc",
        "checklist_class": "Button",
        "var_type": "Button",
        "setup": "Dim x As Button: Set x = ws.Buttons.Add(10, 10, 60, 20)\n",
        "cases": [
            ("Font", "ans = TypeName(x.Font)", "ans = CStr(x.Font.Creator)"),
        ],
    },
    {
        "name": "ListBox_Misc",
        "checklist_class": "ListBox",
        "var_type": "ListBox",
        "setup": "Dim x As ListBox: Set x = ws.ListBoxes.Add(10, 10, 60, 40)\n",
        "cases": [
            ("Height", "ans = TypeName(x.Height)", "x.Height = 60: ans = CStr(x.Height > 0)"),
        ],
    },
    {
        "name": "Arcs_Dup",
        "checklist_class": "Arcs",
        "var_type": "Arcs",
        "setup": "ws.Arcs.Add 10, 10, 60, 40\nDim x As Arcs: Set x = ws.Arcs\n",
        "cases": _dup_case(),
    },
    {
        "name": "Buttons_Dup",
        "checklist_class": "Buttons",
        "var_type": "Buttons",
        "setup": "ws.Buttons.Add 10, 10, 60, 20\nDim x As Buttons: Set x = ws.Buttons\n",
        "cases": _dup_case(),
    },
    {
        "name": "CheckBoxes_Dup",
        "checklist_class": "CheckBoxes",
        "var_type": "CheckBoxes",
        "setup": "ws.CheckBoxes.Add 10, 10, 60, 20\nDim x As CheckBoxes: Set x = ws.CheckBoxes\n",
        "cases": _dup_case(),
    },
    {
        "name": "DropDowns_Dup",
        "checklist_class": "DropDowns",
        "var_type": "DropDowns",
        "setup": "ws.DropDowns.Add 10, 10, 60, 20\nDim x As DropDowns: Set x = ws.DropDowns\n",
        "cases": _dup_case(),
    },
    {
        "name": "Lines_Dup",
        "checklist_class": "Lines",
        "var_type": "Lines",
        "setup": "ws.Lines.Add 10, 10, 60, 40\nDim x As Lines: Set x = ws.Lines\n",
        "cases": _dup_case(),
    },
    {
        "name": "ListBoxes_Dup",
        "checklist_class": "ListBoxes",
        "var_type": "ListBoxes",
        "setup": "ws.ListBoxes.Add 10, 10, 60, 40\nDim x As ListBoxes: Set x = ws.ListBoxes\n",
        "cases": _dup_case(),
    },
    {
        "name": "OptionButtons_Dup",
        "checklist_class": "OptionButtons",
        "var_type": "OptionButtons",
        "setup": "ws.OptionButtons.Add 10, 10, 60, 20\nDim x As OptionButtons: Set x = ws.OptionButtons\n",
        "cases": _dup_case(),
    },
    {
        "name": "Ovals_Dup",
        "checklist_class": "Ovals",
        "var_type": "Ovals",
        "setup": "ws.Ovals.Add 10, 10, 60, 40\nDim x As Ovals: Set x = ws.Ovals\n",
        "cases": _dup_case(),
    },
    {
        "name": "Pictures_Dup",
        "checklist_class": "Pictures",
        "var_type": "Pictures",
        "setup": "ws.Pictures.Insert pngPath\nDim x As Pictures: Set x = ws.Pictures\n",
        "cases": _dup_case(),
    },
    {
        "name": "Rectangles_Dup",
        "checklist_class": "Rectangles",
        "var_type": "Rectangles",
        "setup": "ws.Rectangles.Add 10, 10, 60, 40\nDim x As Rectangles: Set x = ws.Rectangles\n",
        "cases": _dup_case(),
    },
    {
        "name": "TextBoxes_Dup",
        "checklist_class": "TextBoxes",
        "var_type": "TextBoxes",
        "setup": "ws.TextBoxes.Add 10, 10, 60, 40\nDim x As TextBoxes: Set x = ws.TextBoxes\n",
        "cases": _dup_case(),
    },
    {
        "name": "DrawingObjects_Dup",
        "checklist_class": "DrawingObjects",
        "var_type": "DrawingObjects",
        "setup": "ws.Rectangles.Add 10, 10, 60, 40\nDim x As DrawingObjects: Set x = ws.DrawingObjects\n",
        "cases": _dup_case(),
    },
    {
        "name": "ListObject_Misc",
        "checklist_class": "ListObject",
        "var_type": "ListObject",
        "setup": (
            'ws.Range("A1:B2").Value = Array("H1", "H2")\n'
            'ws.Range("A2:B2").Value = Array(1, 2)\n'
            'Dim x As ListObject: Set x = ws.ListObjects.Add(xlSrcRange, ws.Range("A1:B2"), , xlYes)\n'
        ),
        "cases": [
            ("SharePointURL", "ans = x.SharePointURL", "ans = TypeName(x.SharePointURL)"),
            ("Refresh", 'x.Refresh: ans = "OK"', "ans = CStr(x.ListRows.Count)"),
            ("ExportToVisio", 'x.ExportToVisio: ans = "OK"', 'x.ExportToVisio: ans = "OK2"'),
            ("Publish", 'ans = CStr(x.Publish(Array("http://invalid", "L1"), False))', 'ans = CStr(x.Publish(Array("http://invalid", "L1"), True))'),
        ],
    },
    {
        "name": "Worksheet_Misc",
        "checklist_class": "Worksheet",
        "var_type": "Worksheet",
        "setup": "Dim x As Worksheet: Set x = ws\n",
        "cases": [
            ("Activate", "x.Activate: ans = CStr(wb.ActiveSheet Is x)", "x.Activate: ans = wb.ActiveSheet.Name"),
            ("Calculate", 'x.Range("A1").Formula = "=2+3": x.Calculate: ans = CStr(x.Range("A1").Value)', 'x.Range("A1").Formula = "=10*4": x.Calculate: ans = CStr(x.Range("A1").Value)'),
            ("ChartObjects", "ans = TypeName(x.ChartObjects)", "ans = CStr(x.ChartObjects.Count)"),
        ],
    },
    {
        "name": "PivotCache_Misc",
        "checklist_class": "PivotCache",
        "var_type": "PivotCache",
        "setup": PIVOT_SETUP + "Dim x As PivotCache: Set x = pc\n",
        "cases": [
            ("MakeConnection", 'x.MakeConnection: ans = "OK"', 'x.MakeConnection: ans = "OK2"'),
            ("MemoryUsed", "ans = TypeName(x.MemoryUsed)", "ans = CStr(x.MemoryUsed >= 0)"),
            ("RefreshDate", "ans = TypeName(x.RefreshDate)", "ans = CStr(IsDate(x.RefreshDate))"),
            ("RefreshName", "ans = TypeName(x.RefreshName)", "ans = CStr(Len(x.RefreshName) >= 0)"),
            ("ResetTimer", 'x.ResetTimer: ans = "OK"', 'x.ResetTimer: ans = "OK2"'),
        ],
    },
    {
        "name": "PivotTable_Misc",
        "checklist_class": "PivotTable",
        "var_type": "PivotTable",
        "setup": PIVOT_SETUP + "Dim x As PivotTable: Set x = pt\n",
        "cases": [
            ("AllocateChanges", 'x.AllocateChanges: ans = "OK"', 'x.AllocateChanges: ans = "OK2"'),
            ("RefreshDate", "ans = TypeName(x.RefreshDate)", "ans = CStr(IsDate(x.RefreshDate))"),
            ("RefreshName", "ans = TypeName(x.RefreshName)", "ans = CStr(Len(x.RefreshName) >= 0)"),
        ],
    },
    {
        "name": "PivotTables_Misc",
        "checklist_class": "PivotTables",
        "var_type": "PivotTables",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("Cat", "A", "B", "A"), Array("Val", 10, 20, 30)))\n'
            'Dim pc As PivotCache: Set pc = wb.PivotCaches.Create(xlDatabase, ws.Range("A1:B4"))\n'
            'Dim x As PivotTables: Set x = ws.PivotTables\n'
        ),
        "cases": [
            ("Add", 'Dim p As PivotTable: Set p = x.Add(pc, ws.Range("D1"), "PTNew"): ans = p.Name', 'Dim p As PivotTable: Set p = x.Add(pc, ws.Range("D1"), "PTNew2"): ans = CStr(x.Count)'),
        ],
    },
    {
        "name": "PivotField_Misc",
        "checklist_class": "PivotField",
        "var_type": "PivotField",
        "setup": PIVOT_SETUP + 'Dim x As PivotField: Set x = pt.PivotFields("Cat")\n',
        "cases": [
            ("AddPageItem", 'x.AddPageItem "A": ans = "OK"', 'x.AddPageItem "B", True: ans = "OK"'),
            ("ChildField", "ans = TypeName(x.ChildField)", "ans = CStr(x.ChildField Is Nothing)"),
            ("ChildItems", "ans = TypeName(x.ChildItems)", "ans = CStr(x.ChildItems.Count)"),
            ("DrillTo", 'x.DrillTo "Val": ans = "OK"', 'x.DrillTo "Cat": ans = "OK"'),
            ("MemoryUsed", "ans = TypeName(x.MemoryUsed)", "ans = CStr(x.MemoryUsed >= 0)"),
            ("ParentField", "ans = TypeName(x.ParentField)", "ans = CStr(x.ParentField Is Nothing)"),
            ("ParentItems", "ans = TypeName(x.ParentItems)", "ans = CStr(x.ParentItems.Count)"),
        ],
    },
    {
        "name": "PivotItem_Misc",
        "checklist_class": "PivotItem",
        "var_type": "PivotItem",
        "setup": PIVOT_SETUP + 'Dim x As PivotItem: Set x = pt.PivotFields("Cat").PivotItems("A")\n',
        "cases": [
            ("ChildItems", "ans = TypeName(x.ChildItems)", "ans = CStr(x.ChildItems.Count)"),
            ("DrillTo", 'x.DrillTo "Val": ans = "OK"', 'x.DrillTo "Cat": ans = "OK"'),
            ("IsCalculated", "ans = CStr(x.IsCalculated)", "ans = TypeName(x.IsCalculated)"),
            ("ParentItem", "ans = TypeName(x.ParentItem)", "ans = CStr(x.ParentItem Is Nothing)"),
        ],
    },
    {
        "name": "PivotCell_Misc",
        "checklist_class": "PivotCell",
        "var_type": "PivotCell",
        "setup": PIVOT_SETUP + 'Dim x As PivotCell: Set x = ws.Range("E2").PivotCell\n',
        "cases": [
            ("AllocateChange", 'x.AllocateChange: ans = "OK"', 'x.AllocateChange: ans = "OK2"'),
            ("CellChanged", "ans = CStr(x.CellChanged)", "ans = TypeName(x.CellChanged)"),
            ("CustomSubtotalFunction", "ans = CStr(x.CustomSubtotalFunction)", "ans = TypeName(x.CustomSubtotalFunction)"),
            ("DataSourceValue", "ans = CStr(x.DataSourceValue)", "ans = TypeName(x.DataSourceValue)"),
            ("DiscardChange", 'x.DiscardChange: ans = "OK"', 'x.DiscardChange: ans = "OK2"'),
            ("PivotItem", "ans = TypeName(x.PivotItem)", "ans = CStr(x.PivotItem Is Nothing)"),
            ("ServerActions", "ans = TypeName(x.ServerActions)", "ans = CStr(x.ServerActions.Count)"),
        ],
    },
    {
        "name": "PivotFilter_Misc",
        "checklist_class": "PivotFilter",
        "var_type": "PivotFilter",
        "setup": (
            PIVOT_SETUP
            + 'Dim x As PivotFilter: Set x = pt.PivotFields("Cat").PivotFilters.Add2(xlValueIsBetween, pt.PivotFields("SumVal"), 5, 50)\n'
        ),
        "cases": [
            ("DataField", "ans = TypeName(x.DataField)", "ans = x.DataField.Name"),
            ("Value2", "ans = CStr(x.Value2)", "ans = TypeName(x.Value2)"),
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
                lines.append(f"Private Function M_{idx}_{rnd}_{suffix}(ByVal pngPath As String) As String")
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
        lines.append(f"Public Function {fn_name}(ByVal rnd As Long, ByVal pngPath As String) As String")
        lines.append('    Dim out As String: out = ""')
        for idx, (mem, _r1, _r2) in enumerate(cases):
            lines.append(
                f'    If rnd = 1 Then out = out & "{mem}=" & M_{idx}_1_{suffix}(pngPath) & vbLf Else out = out & "{mem}=" & M_{idx}_2_{suffix}(pngPath) & vbLf'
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
    with tempfile.TemporaryDirectory() as tmp:
        png_path = str(Path(tmp) / "tiny.png")
        _make_tiny_png(Path(png_path))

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
                    res = str(app.run(f"Probe.{fn}", rnd, png_path))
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
                        done = excel.run_vba(src, fn, (rnd, png_path), timeout=90.0, line_numbers=False)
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
