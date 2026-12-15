"""Predict in ExcelApplication and measure against live Excel (2 fresh held-out rounds, early + late) for Batch 27:
4 unlocked TableStyle gallery properties, 4 unlocked XmlNamespaces members (including multi-namespace workbooks),
and 2 unlocked Workbook session properties (CompatibilityVersion, EncryptionProvider).
"""

from __future__ import annotations

import json
import tempfile
from datetime import datetime, timezone
from pathlib import Path

from pyvbaharness import ExcelSession, HarnessConfig, HarnessError

from pyopenvba.apps.excel import ExcelApplication

OUT = Path("tests/fixtures/ts_xns_wb_verify_batch27.json")

XSD_A = (
    '<?xml version="1.0" encoding="UTF-8"?>\n'
    '<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:ns:a" elementFormDefault="qualified">\n'
    '  <xs:element name="A" type="xs:string"/>\n'
    '</xs:schema>\n'
)
XSD_B = (
    '<?xml version="1.0" encoding="UTF-8"?>\n'
    '<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:ns:b" elementFormDefault="qualified">\n'
    '  <xs:element name="B" type="xs:string"/>\n'
    '</xs:schema>\n'
)

CLASSES: list[dict[str, object]] = [
    {
        "name": "TableStyle_Gallery",
        "checklist_class": "TableStyle",
        "var_type": "TableStyle",
        "setup": 'Dim x As TableStyle: Set x = wb.TableStyles("TableStyleMedium2")\n',
        "cases": [
            ("ShowAsAvailableTableStyle", "ans = CStr(x.ShowAsAvailableTableStyle)", "x.ShowAsAvailableTableStyle = True: ans = CStr(x.ShowAsAvailableTableStyle)"),
            ("ShowAsAvailablePivotTableStyle", "ans = CStr(x.ShowAsAvailablePivotTableStyle)", "x.ShowAsAvailablePivotTableStyle = False: ans = CStr(x.ShowAsAvailablePivotTableStyle)"),
            ("ShowAsAvailableSlicerStyle", "ans = CStr(x.ShowAsAvailableSlicerStyle)", "x.ShowAsAvailableSlicerStyle = False: ans = CStr(x.ShowAsAvailableSlicerStyle)"),
            ("ShowAsAvailableTimelineStyle", "ans = CStr(x.ShowAsAvailableTimelineStyle)", "x.ShowAsAvailableTimelineStyle = False: ans = CStr(x.ShowAsAvailableTimelineStyle)"),
        ],
    },
    {
        "name": "XmlNamespaces_Multi",
        "checklist_class": "XmlNamespaces",
        "var_type": "XmlNamespaces",
        "setup": (
            'wb.XmlMaps.Add xsdA, "A"\n'
            'wb.XmlMaps.Add xsdB, "B"\n'
            'Dim x As XmlNamespaces: Set x = wb.XmlNamespaces\n'
        ),
        "cases": [
            ("Count", "ans = CStr(x.Count)", "ans = TypeName(x.Count)"),
            ("_Default", "ans = x(1).Uri", "ans = x(2).Uri"),
            ("Item", "ans = x.Item(1).Uri", "ans = x.Item(2).Uri"),
            ("Value", "ans = TypeName(x.Value)", 'ans = CStr(InStr(x.Value, "urn:ns:a") > 0 And InStr(x.Value, "urn:ns:b") > 0)'),
        ],
    },
    {
        "name": "Workbook_CompatEnc",
        "checklist_class": "Workbook",
        "var_type": "Workbook",
        "setup": "Dim x As Workbook: Set x = wb\n",
        "cases": [
            ("CompatibilityVersion", "ans = CStr(x.CompatibilityVersion)", "x.CompatibilityVersion = 2: ans = CStr(x.CompatibilityVersion)"),
            ("EncryptionProvider", "ans = x.EncryptionProvider", 'x.EncryptionProvider = "test": ans = x.EncryptionProvider'),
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
                lines.append(f"Private Function M_{idx}_{rnd}_{suffix}(ByVal xsdA As String, ByVal xsdB As String) As String")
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
        lines.append(f"Public Function {fn_name}(ByVal rnd As Long, ByVal xsdA As String, ByVal xsdB As String) As String")
        lines.append('    Dim out As String: out = ""')
        for idx, (mem, _r1, _r2) in enumerate(cases):
            lines.append(
                f'    If rnd = 1 Then out = out & "{mem}=" & M_{idx}_1_{suffix}(xsdA, xsdB) & vbLf Else out = out & "{mem}=" & M_{idx}_2_{suffix}(xsdA, xsdB) & vbLf'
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
        pa = str(Path(tmp) / "a.xsd")
        pb = str(Path(tmp) / "b.xsd")
        Path(pa).write_text(XSD_A, encoding="utf-8")
        Path(pb).write_text(XSD_B, encoding="utf-8")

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
                res = str(app.run(f"Probe.{fn}", rnd, pa, pb))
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
                        done = excel.run_vba(src, fn, (rnd, pa, pb), timeout=90.0, line_numbers=False)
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
