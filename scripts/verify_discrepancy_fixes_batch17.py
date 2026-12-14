"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 17
discrepancy fixes: SparklineGroup._NewEnum, DataTable.Parent, XmlSchemas.Parent, XmlSchema.Parent,
XmlDataBinding.Parent, XmlDataBinding._Default, and PivotTables.Add.
"""

from __future__ import annotations

import json
import tempfile
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

from pyopenvba.apps.excel import ExcelApplication

OUT = Path("tests/fixtures/discrepancy_fixes_verify_batch17.json")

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
        "name": "SparklineGroup_Fix",
        "checklist_class": "SparklineGroup",
        "var_type": "SparklineGroup",
        "setup": (
            'ws.Range("A1:A4").Value = Application.Transpose(Array(10, 20, 15, 30))\n'
            'Dim x As SparklineGroup: Set x = ws.Range("B1").SparklineGroups.Add(xlSparkLine, "A1:A4")\n'
        ),
        "cases": [
            ("_NewEnum", "Dim it As Object, n As Long: For Each it In x: n = n + 1: Next: ans = CStr(n)", "Dim it As Object: For Each it In x: ans = TypeName(it): Next"),
        ],
    },
    {
        "name": "DataTable_Fix",
        "checklist_class": "DataTable",
        "var_type": "DataTable",
        "setup": (
            'ws.Range("A1:B4").Value = Application.Transpose(Array(Array("A", "B", "C", "D"), Array(10, 20, 30, 40)))\n'
            'Dim shp As Shape: Set shp = ws.Shapes.AddChart(xlColumnClustered, 100, 10, 320, 220)\n'
            'shp.Chart.SetSourceData ws.Range("A1:B4")\n'
            'shp.Chart.HasDataTable = True\n'
            'Dim x As DataTable: Set x = shp.Chart.DataTable\n'
        ),
        "cases": [
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is shp.Chart)"),
        ],
    },
    {
        "name": "XmlSchemas_Fix",
        "checklist_class": "XmlSchemas",
        "var_type": "XmlSchemas",
        "setup": (
            'Dim xm As XmlMap: Set xm = wb.XmlMaps.Add(xsdPath, "Root")\n'
            'Dim x As XmlSchemas: Set x = xm.Schemas\n'
        ),
        "cases": [
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is xm)"),
        ],
    },
    {
        "name": "XmlSchema_Fix",
        "checklist_class": "XmlSchema",
        "var_type": "XmlSchema",
        "setup": (
            'Dim xm As XmlMap: Set xm = wb.XmlMaps.Add(xsdPath, "Root")\n'
            'Dim x As XmlSchema: Set x = xm.Schemas(1)\n'
        ),
        "cases": [
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is xm)"),
        ],
    },
    {
        "name": "XmlDataBinding_Fix",
        "checklist_class": "XmlDataBinding",
        "var_type": "XmlDataBinding",
        "setup": (
            'Dim xm As XmlMap: Set xm = wb.XmlMaps.Add(xsdPath, "Root")\n'
            'Dim x As XmlDataBinding: Set x = xm.DataBinding\n'
        ),
        "cases": [
            ("_Default", "ans = TypeName(CStr(x))", "ans = CStr(Len(CStr(x)) >= 0)"),
            ("Parent", "ans = TypeName(x.Parent)", "ans = CStr(x.Parent Is xm)"),
        ],
    },
    {
        "name": "PivotTables_Fix",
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
