"""Table styles a macro makes, copies, formats and deletes, replayed against live Excel
(scripts/measure_table_style_custom.py, tests/fixtures/table_style_custom/).

Each case's answers, bound late and typed, and what its save wrote of styles.xml's dxfs and tableStyles, the root's
namespaces and each table's style must be Excel's, every GUID written as {GUID}. What the model refuses reports
itself, each for the reason REFUSED names.
"""
from __future__ import annotations

import importlib.util
import json
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

ROOT = Path(__file__).resolve().parents[1]
_SPEC = importlib.util.spec_from_file_location("measure_table_style_custom",
                                               ROOT / "scripts/measure_table_style_custom.py")
assert _SPEC is not None and _SPEC.loader is not None
MEASURE: Any = importlib.util.module_from_spec(_SPEC)
_SPEC.loader.exec_module(MEASURE)

#: Cases the model refuses, by fixture and case name, and the words its report holds.
REFUSED = {
    # With DisplayAlerts False, Excel ends when a workbook whose style was deleted closes.
    ("deletes.json", "d open"): "DisplayAlerts False", ("deletes.json", "d only"): "DisplayAlerts False",
    ("deletes.json", "d var"): "DisplayAlerts False", ("deletes.json", "d count"): "DisplayAlerts False",
    # Duplicate of a built-in style given a name: error 7 or 1004 from one run to the next.
    ("dupes.json", "dup named"): "given a name", ("dupes.json", "dup call"): "given a name",
    ("dupes.json", "dup var"): "given a name", ("dupes2.json", "dup light1"): "given a name",
    ("dupes2.json", "dup by index"): "given a name", ("explore.json", "duplicate builtin"): "given a name",
    ("look3.json", "dup builtin first"): "given a name",
    # Duplicate of a built-in style once a font or border was set, which Excel copies with the built-in's formats.
    ("heldout3.json", "copy unnamed save"): "Excel copies it",
    # Duplicate of a style with a format made before the workbook's first font or border set, or held by the file.
    ("heldout4.json", "gate border save"): "copies some", ("heldout4.json", "gate reopen save"): "copies some",
    ("heldout5.json", "fresh order save"): "copies some", ("heldout7.json", "other touched"): "copies some",
    ("heldout7.json", "reopen two save"): "copies some", ("heldout7.json", "touched later save"): "copies some",
    # A style named as a built-in one changes that built-in style for the rest of the Excel session.
    ("dupes.json", "add descr"): "named as a built-in", ("dupes2.json", "same name"): "named as a built-in",
    ("explore.json", "add names"): "named as a built-in",
    ("samename.json", "same name use save"): "named as a built-in",
    # Slicer and timeline elements, which a save keeps in x14 and x15 dxfs of their own.
    ("look3.json", "types save"): "slicer or timeline element",
    ("look3.json", "font reads"): "set to Null",
}
#: A later workbook of a session where a style was named as a built-in one: that built-in reads BuiltIn False, which
#: no model of one workbook follows.
SESSION = {("samename.json", "later book save")}


def _cases() -> list[Any]:
    found: list[Any] = []
    for path in sorted(MEASURE.FOLDER.glob("*.json")):
        record = json.loads(path.read_text(encoding="utf-8"))
        for at, case in enumerate(record["cases"]):
            key = (path.name, case["name"])
            marks = [pytest.mark.xfail(strict=True, reason="Excel's session state")] if key in SESSION else []
            found.append(pytest.param(path.name, at, case, id=f"{path.stem}-{at}-{case['name']}-{case['typed']}",
                                      marks=marks))
    return found


@pytest.mark.parametrize(("fixture", "at", "case"), _cases())
def test_it_answers_and_saves_as_excel_did(fixture: str, at: int, case: dict[str, Any], tmp_path: Path) -> None:
    found = MEASURE.model_answer(case, tmp_path, at)
    reason = REFUSED.get((fixture, case["name"]))
    if reason is not None:
        assert found["answer"].startswith("model VBAUnsupportedError") and reason in found["answer"], found["answer"]
        return
    assert found["answer"] == case["excel"]["answer"]
    assert found["file"] == case["excel"]["file"]


def test_a_new_style_takes_a_guid_of_its_own(tmp_path: Path) -> None:
    from pyopenvba.apps.excel import ExcelApplication

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module('Sub Go(ByVal path As String)\n    ActiveWorkbook.TableStyles.Add "One"\n'
                   '    ActiveWorkbook.TableStyles.Add "Two"\n    ActiveWorkbook.SaveAs path, 51\nEnd Sub\n',
                   name='Made')
    app.run('Made.Go', str(tmp_path / 'made.xlsx'))
    with zipfile.ZipFile(tmp_path / 'made.xlsx') as package:
        styles = package.read('xl/styles.xml').decode('utf-8')
    guids = re.findall(r'xr9:uid="(\{[0-9A-F-]{36}\})"', styles)
    assert len(guids) == 2 and guids[0] != guids[1]
