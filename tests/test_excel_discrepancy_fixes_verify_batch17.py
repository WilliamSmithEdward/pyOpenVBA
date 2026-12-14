"""Replay Batch 17 live-Excel verification fixture for 7 fixed discrepancies:
SparklineGroup._NewEnum, DataTable.Parent, XmlSchemas.Parent, XmlSchema.Parent,
XmlDataBinding.Parent, XmlDataBinding._Default, and PivotTables.Add."""

from __future__ import annotations

import json
import tempfile
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "discrepancy_fixes_verify_batch17.json"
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
    "SparklineGroup_Fix": "SparklineGroup",
    "DataTable_Fix": "DataTable",
    "XmlSchemas_Fix": "XmlSchemas",
    "XmlSchema_Fix": "XmlSchema",
    "XmlDataBinding_Fix": "XmlDataBinding",
    "PivotTables_Fix": "PivotTables",
}


def _parse(raw: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in raw.replace("\r\n", "\n").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


@pytest.mark.parametrize("group", list(GROUP_TO_CLASS.keys()))
def test_batch17_discrepancy_fixes(group: str) -> None:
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
