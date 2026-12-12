"""A format on more than half the sheet's rows down to its last row, short of row 1, replayed against Excel (issue #661).

Each case's answer and its saved sheet (column ranges, row records and cells, with what each style sets) must be Excel's.
Borders there still refuse. The targeted probes and the held-out rounds are replayed too. A case down from row 524288
or 524289 writes half a million row records and takes about half a minute here, so only a few of those are replayed;
`python scripts/measure_rows_side.py score` replays them all.
"""
from __future__ import annotations

import importlib.util
import json
from pathlib import Path
from typing import Any

import pytest

ROOT = Path(__file__).resolve().parents[1]
_SPEC = importlib.util.spec_from_file_location("measure_rows_side", ROOT / "scripts/measure_rows_side.py")
assert _SPEC is not None and _SPEC.loader is not None
MEASURE: Any = importlib.util.module_from_spec(_SPEC)
_SPEC.loader.exec_module(MEASURE)

FIXTURES = ["rows_side.json", "rows_side_blocks.json", "rows_side_pairs.json", "rows_side_probes.json",
            *sorted(path.name for path in (ROOT / "tests" / "fixtures").glob("rows_side_round_*.json"))]
HEAVY = ("524288:", "524289:")
#: The heavy cases replayed: one format over each of the two heaviest setups.
HEAVY_KEPT = {("empty", 'ws.Rows("524288:1048576")', "fill"), ("column", 'ws.Rows("524288:1048576")', "bold"),
              ("cells", 'ws.Rows("524289:1048576")', "number"), ("row above", 'ws.Rows("524288:1048576")', "centre")}
#: Measured cases the model still gets wrong, each with what differs.
KNOWN: dict[tuple[str, int], str] = {
    ("rows_side_round_66109.json", 38): "Excel writes cells on row 1 (which already holds G1) and row formats on "
                                        "rows 2-7; the model writes row formats on rows 1-7. VBA answers match.",
}


def _cases() -> list[Any]:
    found: list[Any] = []
    for name in FIXTURES:
        record = json.loads((ROOT / "tests" / "fixtures" / name).read_text(encoding="utf-8"))
        for at, case in enumerate(record["cases"]):
            key = (case["setup"], case["target"], case["format"])
            if any(mark in case["target"] for mark in HEAVY) and key not in HEAVY_KEPT:
                continue
            marks = [pytest.mark.xfail(strict=True, reason=KNOWN[(name, at)])] if (name, at) in KNOWN else []
            found.append(pytest.param(case, id=f"{name[:-5]}-{at}", marks=marks))
    return found


@pytest.mark.parametrize("case", _cases())
def test_it_formats_as_excel_did(case: dict[str, Any], tmp_path: Path) -> None:
    found = MEASURE.model(case, str(tmp_path / "book.xlsx"))
    assert found["answer"] == case["excel"]["answer"]
    assert found["file"] == case["excel"]["file"]


BORDER_DOWN_CASES = [
    ('ws.Rows("3:1048576")', "Borders(5).LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-16384 border[diagonal:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Rows("3:1048576")', "Borders(6).LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-16384 border[diagonal:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Rows("3:1048576")', "Borders(7).LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-1 border[left:thin/indexed=64]\ncol 2-16384 plain\nrow 1-2 plain"),
    ('ws.Rows("3:1048576")', "Borders(8).LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-16384 plain\nrow 1-2 plain"),
    ('ws.Rows("3:1048576")', "Borders(9).LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-16384 plain\nrow 1-2 plain"),
    ('ws.Rows("3:1048576")', "Borders(10).LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-16384 plain\nrow 1-2 plain"),
    ('ws.Rows("3:1048576")', "Borders(11).LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-16384 border[left:thin/indexed=64 right:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Rows("3:1048576")', "Borders(12).LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-16384 border[top:thin/indexed=64 bottom:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Rows("3:1048576")', "Borders.LineStyle = xlContinuous",
     "dim A1:A2\ncol 1-16384 border[left:thin/indexed=64 right:thin/indexed=64 top:thin/indexed=64 bottom:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders(5).LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-4 border[diagonal:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders(6).LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-4 border[diagonal:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders(7).LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-2 border[left:thin/indexed=64]\ncol 3-4 plain\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders(8).LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-4 plain\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders(9).LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-4 plain\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders(10).LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-3 plain\ncol 4-4 border[right:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders(11).LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-2 border[right:thin/indexed=64]\ncol 3-3 border[left:thin/indexed=64 right:thin/indexed=64]\ncol 4-4 border[left:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders(12).LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-4 border[top:thin/indexed=64 bottom:thin/indexed=64]\nrow 1-2 plain"),
    ('ws.Range("B3:D1048576")', "Borders.LineStyle = xlContinuous",
     "dim B1:D2\ncol 2-4 border[left:thin/indexed=64 right:thin/indexed=64 top:thin/indexed=64 bottom:thin/indexed=64]\nrow 1-2 plain"),
]


@pytest.mark.parametrize("target, statement, expected", BORDER_DOWN_CASES)
def test_borders_on_more_than_half_the_rows(target: str, statement: str, expected: str, tmp_path: Path) -> None:
    from pyopenvba.apps.excel import ExcelApplication

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    out = tmp_path / "borders_down.xlsx"
    app.add_module(
        f'Sub Go()\n    Dim ws As Worksheet\n    Set ws = ActiveSheet\n    {target}.{statement}\n'
        f'    ActiveWorkbook.SaveAs "{out}", xlOpenXMLWorkbook\nEnd Sub\n',
        name="M",
    )
    app.run("Go")
    assert MEASURE.summary(str(out)) == expected
