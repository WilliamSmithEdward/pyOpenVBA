"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 15:
XmlMap, XmlMaps, XmlSchemas, XmlSchema, XmlNamespace, XPath, XmlDataBinding, Window, Windows, Pane,
DocumentInspector, DocumentInspectors, TableStyle, TableStyleElement, Sheets, Queries, WorkbookQuery,
QueryTables, Author, CommentThreaded, CommentsThreaded, CellFormat, DisplayFormat, Scenarios.
"""

from __future__ import annotations

import json
import tempfile
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

from pyopenvba.apps.excel import ExcelApplication

OUT = Path("tests/fixtures/xml_win_misc_verify_batch15.json")

SAMPLE_XSD = (
    '<?xml version="1.0" encoding="UTF-8"?>\n'
    '<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:test:ns" elementFormDefault="qualified">\n'
    '  <xs:element name="Root">\n'
    '    <xs:complexType>\n'
    '      <xs:sequence>\n'
    '        <xs:element name="Item" type="xs:string" maxOccurs="unbounded"/>\n'
    '      </xs:sequence>\n'
    '    </xs:complexType>\n'
    '  </xs:element>\n'
    '</xs:schema>\n'
)

CLASSES: list[dict[str, object]] = [
    {
        "name": "XmlMap",
        "checklist_class": "XmlMap",
        "var_type": "XmlMap",
        "setup": (
            'Dim x As XmlMap: Set x = wb.XmlMaps.Add(xsdPath, "Root")\n'
        ),
        "cases": [
            ("_Default", "ans = CStr(x)", "ans = TypeName(CStr(x))"),
            ("AdjustColumnWidth", "ans = CStr(x.AdjustColumnWidth)", "x.AdjustColumnWidth = False: ans = CStr(x.AdjustColumnWidth)"),
            ("AppendOnImport", "ans = CStr(x.AppendOnImport)", "x.AppendOnImport = True: ans = CStr(x.AppendOnImport)"),
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("DataBinding", "ans = TypeName(x.DataBinding)", "ans = CStr(x.DataBinding.Creator)"),
            ("IsExportable", "ans = CStr(x.IsExportable)", "ans = TypeName(x.IsExportable)"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is wb)"),
            ("PreserveColumnFilter", "ans = CStr(x.PreserveColumnFilter)", "x.PreserveColumnFilter = False: ans = CStr(x.PreserveColumnFilter)"),
            ("PreserveNumberFormatting", "ans = CStr(x.PreserveNumberFormatting)", "x.PreserveNumberFormatting = False: ans = CStr(x.PreserveNumberFormatting)"),
            ("RootElementName", "ans = x.RootElementName", "ans = TypeName(x.RootElementName)"),
            ("RootElementNamespace", "ans = TypeName(x.RootElementNamespace)", "ans = x.RootElementNamespace.Uri"),
            ("Schemas", "ans = TypeName(x.Schemas)", "ans = CStr(x.Schemas.Count)"),
        ],
    },
    {
        "name": "XmlMaps",
        "checklist_class": "XmlMaps",
        "var_type": "XmlMaps",
        "setup": (
            'wb.XmlMaps.Add xsdPath, "Root"\n'
            'Dim x As XmlMaps: Set x = wb.XmlMaps\n'
        ),
        "cases": [
            ("_Default", "ans = TypeName(x(1))", "ans = x(1).RootElementName"),
            ("Item", "ans = TypeName(x.Item(1))", "ans = x.Item(1).RootElementName"),
        ],
    },
    {
        "name": "XmlSchemas",
        "checklist_class": "XmlSchemas",
        "var_type": "XmlSchemas",
        "setup": (
            'Dim xm As XmlMap: Set xm = wb.XmlMaps.Add(xsdPath, "Root")\n'
            'Dim x As XmlSchemas: Set x = xm.Schemas\n'
        ),
        "cases": [
            ("_Default", "ans = TypeName(x(1))", "ans = CStr(x(1).Creator)"),
            ("_NewEnum", "Dim it As Object, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)", "Dim it As Object: For Each it In x: ans = TypeName(it): Next"),
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Count", "ans = CStr(x.Count)", "ans = TypeName(x.Count)"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("Item", "ans = TypeName(x.Item(1))", "ans = CStr(x.Item(1).Creator)"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is xm)"),
        ],
    },
    {
        "name": "XmlSchema",
        "checklist_class": "XmlSchema",
        "var_type": "XmlSchema",
        "setup": (
            'Dim xm As XmlMap: Set xm = wb.XmlMaps.Add(xsdPath, "Root")\n'
            'Dim x As XmlSchema: Set x = xm.Schemas(1)\n'
        ),
        "cases": [
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("Name", "ans = TypeName(x.Name)", "ans = CStr(Len(x.Name) > 0)"),
            ("Namespace", "ans = TypeName(x.Namespace)", "ans = x.Namespace.Uri"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is xm)"),
            ("XML", "ans = TypeName(x.XML)", 'ans = CStr(InStr(x.XML, "Root") > 0)'),
        ],
    },
    {
        "name": "XmlNamespace",
        "checklist_class": "XmlNamespace",
        "var_type": "XmlNamespace",
        "setup": (
            'Dim xm As XmlMap: Set xm = wb.XmlMaps.Add(xsdPath, "Root")\n'
            'Dim x As XmlNamespace: Set x = xm.RootElementNamespace\n'
        ),
        "cases": [
            ("_Default", "ans = CStr(x)", "ans = TypeName(CStr(x))"),
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is wb)"),
            ("Prefix", "ans = TypeName(x.Prefix)", "ans = CStr(Len(x.Prefix) >= 0)"),
            ("Uri", "ans = x.Uri", "ans = TypeName(x.Uri)"),
            ("Value", "ans = x.Value", "ans = TypeName(x.Value)"),
        ],
    },
    {
        "name": "XPath",
        "checklist_class": "XPath",
        "var_type": "XPath",
        "setup": (
            'Dim xm As XmlMap: Set xm = wb.XmlMaps.Add(xsdPath, "Root")\n'
            'Dim x As XPath: Set x = ws.Range("A1").XPath\n'
        ),
        "cases": [
            ("_Default", "ans = CStr(x)", "ans = TypeName(CStr(x))"),
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("Map", "ans = CStr(x.Map Is Nothing)", "ans = TypeName(x.Map)"),
            ("Parent", "ans = TypeName(x.Parent)", 'ans = CStr(x.Parent.Address(False, False))'),
            ("Repeating", "ans = CStr(x.Repeating)", "ans = TypeName(x.Repeating)"),
            ("Value", "ans = x.Value", "ans = TypeName(x.Value)"),
        ],
    },
    {
        "name": "XmlDataBinding",
        "checklist_class": "XmlDataBinding",
        "var_type": "XmlDataBinding",
        "setup": (
            'Dim xm As XmlMap: Set xm = wb.XmlMaps.Add(xsdPath, "Root")\n'
            'Dim x As XmlDataBinding: Set x = xm.DataBinding\n'
        ),
        "cases": [
            ("_Default", "ans = TypeName(CStr(x))", "ans = CStr(Len(CStr(x)) >= 0)"),
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is xm)"),
            ("SourceUrl", "ans = TypeName(x.SourceUrl)", "ans = CStr(Len(x.SourceUrl) >= 0)"),
        ],
    },
    {
        "name": "Window_Misc",
        "checklist_class": "Window",
        "var_type": "Window",
        "setup": (
            'Dim x As Window: Set x = wb.Windows(1)\n'
        ),
        "cases": [
            ("WindowNumber", "ans = CStr(x.WindowNumber)", "ans = TypeName(x.WindowNumber)"),
            ("NewWindow", "Dim w2 As Window: Set w2 = x.NewWindow: ans = CStr(wb.Windows.Count): w2.Close", "Dim w2 As Window: Set w2 = x.NewWindow: ans = CStr(w2.WindowNumber): w2.Close"),
            ("ActivateNext", "Dim w2 As Window: Set w2 = x.NewWindow: ans = TypeName(x.ActivateNext): w2.Close", "Dim w2 As Window: Set w2 = x.NewWindow: x.ActivateNext: ans = CStr(wb.Windows.Count): w2.Close"),
            ("ActivatePrevious", "Dim w2 As Window: Set w2 = x.NewWindow: ans = TypeName(x.ActivatePrevious): w2.Close", "Dim w2 As Window: Set w2 = x.NewWindow: x.ActivatePrevious: ans = CStr(wb.Windows.Count): w2.Close"),
            ("OnWindow", "ans = x.OnWindow", 'x.OnWindow = "MyMacro": ans = CStr(Right(x.OnWindow, 8) = "!MyMacro")'),
        ],
    },
    {
        "name": "Windows_SideBySide",
        "checklist_class": "Windows",
        "var_type": "Windows",
        "setup": (
            'Dim x As Windows: Set x = Application.Windows\n'
        ),
        "cases": [
            ("CompareSideBySideWith", "Dim w2 As Window: Set w2 = wb.Windows(1).NewWindow: ans = CStr(x.CompareSideBySideWith(w2.Caption)): x.BreakSideBySide: w2.Close", "Dim w2 As Window: Set w2 = wb.Windows(1).NewWindow: x.CompareSideBySideWith w2.Caption: ans = CStr(x.SyncScrollingSideBySide): x.BreakSideBySide: w2.Close"),
            ("BreakSideBySide", "Dim w2 As Window: Set w2 = wb.Windows(1).NewWindow: x.CompareSideBySideWith w2.Caption: ans = CStr(x.BreakSideBySide): w2.Close", "ans = CStr(x.BreakSideBySide)"),
            ("ResetPositionsSideBySide", 'Dim w2 As Window: Set w2 = wb.Windows(1).NewWindow: x.CompareSideBySideWith w2.Caption: x.ResetPositionsSideBySide: ans = "OK": x.BreakSideBySide: w2.Close', 'Dim w2 As Window: Set w2 = wb.Windows(1).NewWindow: x.CompareSideBySideWith w2.Caption: x.ResetPositionsSideBySide: ans = CStr(x.SyncScrollingSideBySide): x.BreakSideBySide: w2.Close'),
        ],
    },
    {
        "name": "Pane_Misc",
        "checklist_class": "Pane",
        "var_type": "Pane",
        "setup": (
            'Dim x As Pane: Set x = wb.Windows(1).Panes(1)\n'
        ),
        "cases": [
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is wb.Windows(1))"),
        ],
    },
    {
        "name": "DocumentInspector",
        "checklist_class": "DocumentInspector",
        "var_type": "DocumentInspector",
        "setup": (
            'Dim x As DocumentInspector: Set x = wb.DocumentInspectors(1)\n'
        ),
        "cases": [
            ("Application", "ans = TypeName(x.Application)", "ans = x.Application.Name"),
            ("Creator", "ans = CStr(x.Creator)", "ans = TypeName(x.Creator)"),
            ("Name", "ans = TypeName(x.Name)", "ans = CStr(Len(x.Name) > 0)"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is wb)"),
        ],
    },
    {
        "name": "DocumentInspectors",
        "checklist_class": "DocumentInspectors",
        "var_type": "DocumentInspectors",
        "setup": (
            'Dim x As DocumentInspectors: Set x = wb.DocumentInspectors\n'
        ),
        "cases": [
            ("_NewEnum", "Dim it As Object, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n > 0)", "Dim it As Object: For Each it In x: ans = TypeName(it): Exit For: Next"),
            ("Item", "ans = TypeName(x.Item(1))", "ans = CStr(x.Item(1).Creator)"),
        ],
    },
    {
        "name": "TableStyle_Misc",
        "checklist_class": "TableStyle",
        "var_type": "TableStyle",
        "setup": (
            'Dim x As TableStyle: Set x = wb.TableStyles("TableStyleMedium2")\n'
        ),
        "cases": [
            ("BuiltIn", "ans = CStr(x.BuiltIn)", "ans = TypeName(x.BuiltIn)"),
            ("NameLocal", "ans = TypeName(x.NameLocal)", "ans = CStr(Len(x.NameLocal) > 0)"),
            ("TableStyleElements", "ans = TypeName(x.TableStyleElements)", "ans = CStr(x.TableStyleElements.Count > 0)"),
        ],
    },
    {
        "name": "TableStyleElement_Misc",
        "checklist_class": "TableStyleElement",
        "var_type": "TableStyleElement",
        "setup": (
            'Dim x As TableStyleElement: Set x = wb.TableStyles("TableStyleMedium2").TableStyleElements(xlWholeTable)\n'
        ),
        "cases": [
            ("Borders", "ans = TypeName(x.Borders)", "ans = CStr(x.Borders.Creator)"),
        ],
    },
    {
        "name": "Sheets_Misc",
        "checklist_class": "Sheets",
        "var_type": "Sheets",
        "setup": (
            'wb.Worksheets.Add\n'
            'Dim x As Sheets: Set x = wb.Sheets(Array(1, 2))\n'
        ),
        "cases": [
            ("Visible", "ans = CStr(x.Visible)", "ans = TypeName(x.Visible)"),
            ("Delete", 'Application.DisplayAlerts = False: wb.Worksheets.Add: wb.Sheets(Array(1, 2)).Delete: Application.DisplayAlerts = True: ans = CStr(wb.Sheets.Count)', 'Application.DisplayAlerts = False: wb.Worksheets.Add: wb.Sheets(Array(2, 3)).Delete: Application.DisplayAlerts = True: ans = CStr(wb.Sheets.Count)'),
        ],
    },
    {
        "name": "Queries_Misc",
        "checklist_class": "Queries",
        "var_type": "Queries",
        "setup": (
            'Dim x As Queries: Set x = wb.Queries\n'
        ),
        "cases": [
            ("Add", 'Dim q As WorkbookQuery: Set q = x.Add("Q1", "let a = 1 in a"): ans = q.Name', 'Dim q As WorkbookQuery: Set q = x.Add("Q2", "let b = 2 in b", "desc"): ans = CStr(x.Count)'),
            ("_Default", 'x.Add "Q1", "let a = 1 in a": ans = TypeName(x(1))', 'x.Add "Q1", "let a = 1 in a": ans = x("Q1").Name'),
        ],
    },
    {
        "name": "WorkbookQuery_Misc",
        "checklist_class": "WorkbookQuery",
        "var_type": "WorkbookQuery",
        "setup": (
            'Dim x As WorkbookQuery: Set x = wb.Queries.Add("Q1", "let a = 1 in a")\n'
        ),
        "cases": [
            ("Formula", "ans = x.Formula", 'x.Formula = "let a = 2 in a": ans = x.Formula'),
        ],
    },
    {
        "name": "QueryTables_Misc",
        "checklist_class": "QueryTables",
        "var_type": "QueryTables",
        "setup": (
            'Dim qt As QueryTable: Set qt = ws.QueryTables.Add("TEXT;" & xsdPath, ws.Range("A1"))\n'
            'Dim x As QueryTables: Set x = ws.QueryTables\n'
        ),
        "cases": [
            ("_Default", "ans = TypeName(x(1))", "ans = CStr(x(1).Creator)"),
            ("Item", "ans = TypeName(x.Item(1))", "ans = CStr(x.Item(1).Creator)"),
        ],
    },
    {
        "name": "CellFormat_Misc",
        "checklist_class": "CellFormat",
        "var_type": "CellFormat",
        "setup": (
            'Dim x As CellFormat: Set x = Application.FindFormat\n'
            'x.Clear\n'
        ),
        "cases": [
            ("NumberFormatLocal", 'x.NumberFormatLocal = "0.00": ans = x.NumberFormatLocal', 'x.NumberFormatLocal = "@": ans = x.NumberFormatLocal'),
        ],
    },
    {
        "name": "DisplayFormat_Misc",
        "checklist_class": "DisplayFormat",
        "var_type": "DisplayFormat",
        "setup": (
            'ws.Range("A1").Value = "Hello"\n'
            'Dim x As DisplayFormat: Set x = ws.Range("A1").DisplayFormat\n'
        ),
        "cases": [
            ("Characters", "ans = TypeName(x.Characters(1, 2))", "ans = CStr(x.Characters(1, 2).Count)"),
        ],
    },
    {
        "name": "Scenarios_Misc",
        "checklist_class": "Scenarios",
        "var_type": "Scenarios",
        "setup": (
            'Dim ws2 As Worksheet: Set ws2 = wb.Worksheets.Add\n'
            'ws2.Range("A1").Value = 10\n'
            'ws2.Scenarios.Add "S1", ws2.Range("A1"), Array(99)\n'
            'Dim x As Scenarios: Set x = ws.Scenarios\n'
        ),
        "cases": [
            ("Merge", 'x.Merge ws2: ans = CStr(x.Count)', 'x.Merge ws2.Name: ans = x(1).Name'),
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
                lines.append(f"Private Function M_{idx}_{rnd}_{suffix}(ByVal xsdPath As String) As String")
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
        lines.append(f"Public Function {fn_name}(ByVal rnd As Long, ByVal xsdPath As String) As String")
        lines.append('    Dim out As String: out = ""')
        for idx, (mem, _r1, _r2) in enumerate(cases):
            lines.append(
                f'    If rnd = 1 Then out = out & "{mem}=" & M_{idx}_1_{suffix}(xsdPath) & vbLf Else out = out & "{mem}=" & M_{idx}_2_{suffix}(xsdPath) & vbLf'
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
        xsd_path = str(Path(tmp) / "sample.xsd")
        Path(xsd_path).write_text(SAMPLE_XSD, encoding="utf-8")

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
                res = str(app.run(f"Probe.{fn}", rnd, xsd_path))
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
                        done = excel.run_vba(src, fn, (rnd, xsd_path), timeout=90.0, line_numbers=False)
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
