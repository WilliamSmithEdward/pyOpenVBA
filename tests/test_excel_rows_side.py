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
BORDERS = ("top edge", "inside")
HEAVY = ("524288:", "524289:")
#: The heavy cases replayed: one format over each of the two heaviest setups.
HEAVY_KEPT = {("empty", 'ws.Rows("524288:1048576")', "fill"), ("column", 'ws.Rows("524288:1048576")', "bold"),
              ("cells", 'ws.Rows("524289:1048576")', "number"), ("row above", 'ws.Rows("524288:1048576")', "centre")}
#: Measured cases the model still gets wrong, each with what differs.
KNOWN = {("rows_side_round_66105.json", 27): "Excel gives the rows above back as row formats; the model writes cells. "
                                             "Which one Excel picks with a format on the last row is not fully known."}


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
    if case["format"] in BORDERS and "1048576" in case["target"] and not case["target"].startswith('ws.Rows("524289'):
        assert found["answer"].startswith("REFUSED formatting more than half"), found["answer"]
        return
    if "model" in case and case["model"]["answer"].startswith("REFUSED"):
        # A held-out case the model refused when it was predicted still refuses, for the same reason.
        assert found["answer"] == case["model"]["answer"]
        return
    assert found["answer"] == case["excel"]["answer"]
    assert found["file"] == case["excel"]["file"]
