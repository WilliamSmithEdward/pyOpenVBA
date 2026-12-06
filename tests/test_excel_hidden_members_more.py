"""More hidden _Default and _NewEnum members, and the Application and Parent of objects the model has, replayed from live
Excel bound early and late (scripts/measure_hidden_members_more.py, tests/fixtures/hidden_members_more.json)."""
from __future__ import annotations

import base64
import json
from pathlib import Path
from typing import Any

import pytest

from pyopenvba.apps.excel import ExcelApplication

RECORD: dict[str, Any] = json.loads((Path(__file__).parent / 'fixtures/hidden_members_more.json').read_text(encoding='utf-8'))
#: Slicers come from SlicerCaches.Add2, which the model does not build yet and which reports itself.
LEFT_OUT = ('Slicers._Default',)
KEPT = [(index, binding) for index, case in enumerate(RECORD['cases']) if case['row'] not in LEFT_OUT
        for binding in ('early', 'late')]


@pytest.fixture(scope='module')
def folder(tmp_path_factory: pytest.TempPathFactory) -> Path:
    found = tmp_path_factory.mktemp('hidden_more')
    (found / 'a.png').write_bytes(base64.b64decode(RECORD['picture']))
    return found


@pytest.mark.parametrize(('index', 'binding'), KEPT, ids=[f'{index}-{RECORD["cases"][index]["row"]}-{binding}' for index, binding in KEPT])
def test_each_case_as_excel_answered(folder: Path, index: int, binding: str) -> None:
    case = RECORD['cases'][index]
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(case['source'], name='HiddenMore')
    assert str(app.run('HiddenMore.Probe', binding == 'late', str(folder))) == case[binding]
