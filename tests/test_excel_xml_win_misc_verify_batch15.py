"""Replay Batch 15 live-Excel verification fixture (XmlMap*, XmlSchema*, XmlNamespace, XPath,
XmlDataBinding, Window, Windows, DocumentInspector*, TableStyle*, Sheets, Queries, WorkbookQuery,
QueryTables, CellFormat, DisplayFormat, Scenarios)."""

from __future__ import annotations

import json
import tempfile
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "xml_win_misc_verify_batch15.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
SOURCES: dict[str, str] = DATA["sources"]
MEASURED: dict[str, dict[str, dict[str, str]]] = DATA["measured"]
MATCH_SET: set[tuple[str, str]] = {(obj, mem) for obj, mem in DATA["matches"]}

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

GROUP_TO_CLASS: dict[str, str] = {
    "XmlMap": "XmlMap",
    "XmlMaps": "XmlMaps",
    "XmlSchemas": "XmlSchemas",
    "XmlSchema": "XmlSchema",
    "XmlNamespace": "XmlNamespace",
    "XPath": "XPath",
    "XmlDataBinding": "XmlDataBinding",
    "Window_Misc": "Window",
    "Windows_SideBySide": "Windows",
    "Pane_Misc": "Pane",
    "DocumentInspector": "DocumentInspector",
    "DocumentInspectors": "DocumentInspectors",
    "TableStyle_Misc": "TableStyle",
    "TableStyleElement_Misc": "TableStyleElement",
    "Sheets_Misc": "Sheets",
    "Queries_Misc": "Queries",
    "WorkbookQuery_Misc": "WorkbookQuery",
    "QueryTables_Misc": "QueryTables",
    "CellFormat_Misc": "CellFormat",
    "DisplayFormat_Misc": "DisplayFormat",
    "Scenarios_Misc": "Scenarios",
}


def _parse(raw: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in raw.replace("\r\n", "\n").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


GROUPS_WITH_MATCHES = [
    g for g, cls_name in GROUP_TO_CLASS.items()
    if g in SOURCES and any((cls_name, m) in MATCH_SET for m in MEASURED.get(g, {}))
]


@pytest.mark.parametrize("group", GROUPS_WITH_MATCHES)
def test_batch15_live_excel_matches(group: str) -> None:
    cls_name = GROUP_TO_CLASS[group]
    src = SOURCES[group]
    expected_map = MEASURED[group]
    with tempfile.TemporaryDirectory() as tmp:
        xsd_path = str(Path(tmp) / "sample.xsd")
        Path(xsd_path).write_text(SAMPLE_XSD, encoding="utf-8")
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
            reports[tag] = _parse(str(app.run(f"Probe.{fn}", rnd, xsd_path)))

        for member, exp in expected_map.items():
            if (cls_name, member) not in MATCH_SET:
                continue
            got = {tag: reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
            assert got == exp, f"{cls_name}.{member}: got {got!r}, expected {exp!r}"
