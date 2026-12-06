"""ThemeColorScheme.Load, Save and GetCustomColor, ThemeFontScheme.Load and Save, and ThemeEffectScheme.Load, against live
Excel's answers (scripts/measure_theme_files.py): each case's answers, the scheme files it saved byte for byte, and the
theme part and workbookPr of the workbook it saved. A case Excel completes in a way the model does not follow is refused by
name, and the test holds the model to that refusal."""
from __future__ import annotations

import importlib.util
import json
from pathlib import Path
from typing import Any

import pytest

ROOT = Path(__file__).resolve().parents[1]
_SPEC = importlib.util.spec_from_file_location("measure_theme_files", ROOT / "scripts/measure_theme_files.py")
assert _SPEC is not None and _SPEC.loader is not None
MEASURE: Any = importlib.util.module_from_spec(_SPEC)
_SPEC.loader.exec_module(MEASURE)
FILES = [ROOT / "tests/fixtures/theme_files.json", *sorted((ROOT / "tests/fixtures/theme_files_heldout").glob("round*.json"))]
CASES = [(file, name) for file in FILES for name in json.loads(file.read_text(encoding="utf-8"))["excel"]]


@pytest.mark.parametrize(("file", "name"), CASES, ids=[f"{file.stem}-{name}" for file, name in CASES])
def test_the_model_answers_and_writes_as_excel_did(file: Path, name: str) -> None:
    record = json.loads(file.read_text(encoding="utf-8"))
    variant = int(record.get("variant", 0))
    case = next(one for one in MEASURE.cases(variant) if one["name"] == name)
    found = MEASURE.model(case, variant)
    if case.get("refused"):
        assert "refused" in found, found
    else:
        assert found == record["excel"][name]


def test_a_held_out_round_kept_the_predictions_it_was_scored_on() -> None:
    import hashlib

    for file in FILES[1:]:
        record = json.loads(file.read_text(encoding="utf-8"))
        text = json.dumps(record["predictions"], indent=1, ensure_ascii=False, sort_keys=True)
        assert hashlib.sha256(text.encode("utf-8")).hexdigest() == record["predictions_sha256"]
