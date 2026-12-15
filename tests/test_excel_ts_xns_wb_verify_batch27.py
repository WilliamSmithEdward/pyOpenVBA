"""Replay Batch 27 live-Excel verification fixture for 4 unlocked TableStyle gallery properties,
4 unlocked XmlNamespaces members (including multi-namespace workbooks), and 2 unlocked Workbook
session properties (CompatibilityVersion, EncryptionProvider)."""

from __future__ import annotations

import json
import tempfile
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "ts_xns_wb_verify_batch27.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
SOURCES: dict[str, str] = DATA["sources"]
MEASURED: dict[str, dict[str, dict[str, str]]] = DATA["measured"]
MATCH_SET: set[tuple[str, str]] = {(obj, mem) for obj, mem in DATA["matches"]}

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

GROUP_TO_CLASS: dict[str, str] = {
    "TableStyle_Gallery": "TableStyle",
    "XmlNamespaces_Multi": "XmlNamespaces",
    "Workbook_CompatEnc": "Workbook",
}


def _parse(raw: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in raw.replace("\r\n", "\n").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


@pytest.mark.parametrize("group", list(GROUP_TO_CLASS.keys()))
def test_batch27_tablestyle_xmlnamespaces_workbook(group: str) -> None:
    cls_name = GROUP_TO_CLASS[group]
    src = SOURCES[group]
    expected_map = MEASURED[group]
    with tempfile.TemporaryDirectory() as tmp:
        pa = str(Path(tmp) / "a.xsd")
        pb = str(Path(tmp) / "b.xsd")
        Path(pa).write_text(XSD_A, encoding="utf-8")
        Path(pb).write_text(XSD_B, encoding="utf-8")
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
            reports[tag] = _parse(str(app.run(f"Probe.{fn}", rnd, pa, pb)))

        for member, exp in expected_map.items():
            assert (cls_name, member) in MATCH_SET
            got = {tag: reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
            assert got == exp, f"{cls_name}.{member}: got {got!r}, expected {exp!r}"
