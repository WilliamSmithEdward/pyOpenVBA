"""The old collections' last members a macro reaches, replayed from live Excel (scripts/measure_old_collection_rest.py,
tests/fixtures/old_collection_rest.json): a check box's and an option button's hidden _Default, a button's Formula, a text box's file link
changed and taken off, and Pictures.Paste with nothing to paste. Each answer must be Excel's, and what the save changed in the drawing and
the VML must be what Excel's save changed, a new control's random creationId aside."""
from __future__ import annotations

import importlib.util
import json
import re
import sys
from pathlib import Path
from typing import Any

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError

FIXTURES = Path(__file__).parent / 'fixtures'
RECORD: dict[str, Any] = json.loads((FIXTURES / 'old_collection_rest.json').read_text(encoding='utf-8'))
sys.path.insert(0, str(Path(__file__).parents[1] / 'scripts'))
_spec = importlib.util.spec_from_file_location('measure_old_collection_rest', Path(__file__).parents[1] / 'scripts/measure_old_collection_rest.py')
assert _spec is not None and _spec.loader is not None
_script = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(_script)
diffed: Any = getattr(_script, 'diffed')
tiny_png: Any = getattr(_script, 'tiny_png')

#: Measured and not built, each with why. The model reports each unsupported.
NOT_YET: dict[str, str] = {
    'AutoSize = True': "fitting a button's or a text box's text needs Excel's text metrics",
    'collection AutoSize = True': "fitting a button's or a text box's text needs Excel's text metrics",
    'Formula = =$B$2 Pictures': 'a picture linked to cells is a camera picture of them, which the model does not draw',
    'collection Formula = =$B$2 Pictures': 'set on Pictures, Excel puts the formula in the active cell, which is not worked out further',
    'collection AutoSize = True DrawingObjects': "fitting a button's or a text box's text needs Excel's text metrics",
}
#: Answers the model gets wrong for reasons outside these members, each with why: strict, so each says so once it is fixed.
KNOWN: dict[tuple[str, bool, str], str] = {
    ('Pictures', True, 'none'): 'Excel numbers a new picture from the count of drawings (Picture 13), the model from the shape ids (Picture 24)',
    ('TextBoxes', True, 'none'): 'Excel numbers a new text box from the count of drawings (TextBox 6), the model from the shape ids (TextBox 23)',
    ('DrawingObjects', False, 'none'): 'an arc from the file reads a Width off its whole points (60.0001564025879), which the model reads as 60',
}
CREATION = re.compile(r'<a16:creationId\b[^>]*/>')
#: A TxLink field's id, new and random each time a text is linked, in Excel and in the model alike.
FIELD_ID = re.compile(r'(<a:fld id=")\{[0-9A-F-]{36}\}(" type="TxLink">)')


def not_yet(case: dict[str, Any]) -> str | None:
    return NOT_YET.get(case['change']) or NOT_YET.get(f"{case['change']} {case['kind']}")


def comparable(changes: dict[str, Any], fresh: bool) -> dict[str, Any]:
    """The drawing and VML changes, a replaced creationId left out, as a new control's is random in Excel's saves and the model's. For a
    control made in the session only the VML is compared, without the line breaks Excel's writer puts between its elements: the model
    writes its own controls' VML on one line, and their DrawingML without the caption Excel writes there, a gap of new controls that
    this change does not touch."""
    kept: dict[str, Any] = {}
    for name, found in changes.items():
        if 'drawings/' not in name or '_rels' in name or fresh and 'vmlDrawing' not in name:
            continue
        steps = [[step[0], [FIELD_ID.sub(r'\1{ID}\2', part) for part in step[1]], [FIELD_ID.sub(r'\1{ID}\2', part) for part in step[2]]]
                 for step in found if not (step[0] == 'replace' and all(CREATION.fullmatch(part) for part in step[1] + step[2]))]
        steps = [step for step in steps if step[1] != step[2]]
        if fresh:
            steps = [[step[0], [part for part in step[1] if part.strip()], [part for part in step[2] if part.strip()]] for step in steps]
        if steps:
            kept[name] = steps
    return kept


def _app(source: str) -> ExcelApplication:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(source, name='Probe')
    return app


TEXTS = RECORD['texts']


@pytest.mark.parametrize('case', TEXTS, ids=[f"{one['kind']} {'new' if one['fresh'] else 'file'} {one['change']}" for one in TEXTS])
def test_each_text_case_as_excel_answered(case: dict[str, Any], tmp_path: Path) -> None:
    book, picture = tmp_path / 'in.xlsx', tmp_path / 'dot.png'
    picture.write_bytes(tiny_png())

    def run(change: str, out: Path) -> str:
        book.write_bytes((FIXTURES / 'old_collections.xlsx').read_bytes())
        return str(_app(RECORD['texts_source']).run('Probe.Row', str(book), str(out), str(picture), case['kind'], case['fresh'], change))

    if not_yet(case):
        with pytest.raises(VBAUnsupportedError):
            run(case['change'], tmp_path / 'out.xlsx')
        return
    known = KNOWN.get((case['kind'], case['fresh'], case['change']))
    if known:
        pytest.xfail(known) if run(case['change'], tmp_path / 'out.xlsx') != case['excel'] else pytest.fail(f'fixed now: {known}')
    out = tmp_path / 'out.xlsx'
    assert run(case['change'], out) == case['excel']
    if case['change'] == 'none' or 'parts' not in case:
        return
    if case['change'].startswith('relink '):
        base = Path(f'{out}.linked.xlsx')
    else:
        base = tmp_path / 'base.xlsx'
        run('none', base)
    assert comparable(diffed(base, out), case['fresh']) == comparable(case['parts'], case['fresh'])


PASTES = RECORD['pastes']


@pytest.mark.parametrize('case', PASTES, ids=[one['clip'] for one in PASTES])
def test_pictures_paste_as_excel_answered(case: dict[str, Any], tmp_path: Path) -> None:
    book = tmp_path / 'in.xlsx'
    book.write_bytes((FIXTURES / 'old_collections.xlsx').read_bytes())
    app = _app(RECORD['paste_source'])
    if case['clip'] != 'given up':
        with pytest.raises(VBAUnsupportedError):
            app.run('Probe.Row', str(book), str(tmp_path / 'out.xlsx'), case['clip'])
        return
    assert str(app.run('Probe.Row', str(book), str(tmp_path / 'out.xlsx'), case['clip'])) == case['excel']


#: A control case's reads, in the probe's order; Border and Interior are not built, so the rest are checked one at a time.
READS = ['Border', 'Border.ColorIndex', 'Border.Color', 'Border.LineStyle', 'Border.Weight', 'Interior', 'Interior.ColorIndex', 'Interior.Color',
         'Interior.Pattern', '_Default', 'v = o', 'Value']
DEFAULT_SOURCE = '''Public Function Row(ByVal path As String, ByVal kind As String, ByVal fresh As Boolean, ByVal change As String) As String
    Dim wb As Workbook, ws As Object, o As {declared}, v As Variant, s As String
    Set wb = Workbooks.Open(path, 0)
    Set ws = wb.Worksheets(1)
    If fresh Then Set o = CallByName(ws, kind, VbGet).Add(400, 400, 90, 18) Else Set o = CallByName(ws, kind, VbMethod, 1)
    If change = "_Default = 1" Then o.[_Default] = 1
    If change = "Let = 1" Then o = 1
    s = TypeName(o.[_Default]) & " " & CStr(o.[_Default])
    v = o
    s = s & ";" & TypeName(v) & " " & CStr(v) & ";" & TypeName(o.Value) & " " & CStr(o.Value)
    wb.Close False
    Row = s
End Function
'''
DEFAULTS = [one for one in RECORD['controls'] if one['binding'] == 'Typed' and one['change'] in ('none', '_Default = 1', 'Let = 1')]


@pytest.mark.parametrize('case', DEFAULTS, ids=[f"{one['kind']} {'new' if one['fresh'] else 'file'} {one['change']}" for one in DEFAULTS])
def test_a_ticked_controls_default_as_excel_answered_typed(case: dict[str, Any], tmp_path: Path) -> None:
    """Typed, _Default reads Value as a Long and a set sets Value; read where a value is wanted, the control is Value. Late bound
    Excel answers 438 for _Default, which the model does not follow."""
    book = tmp_path / 'in.xlsx'
    book.write_bytes((FIXTURES / 'old_collections.xlsx').read_bytes())
    declared = {'CheckBoxes': 'Excel.CheckBox', 'OptionButtons': 'Excel.OptionButton'}[case['kind']]
    after = case['excel'].split('|')[3].split(';')
    got = _app(DEFAULT_SOURCE.replace('{declared}', declared)).run('Probe.Row', str(book), case['kind'], case['fresh'], case['change'])
    assert str(got) == ';'.join(after[READS.index(name)] for name in ('_Default', 'v = o', 'Value'))


def test_the_look_ran_at_96_dpi() -> None:
    """Every case read StandardHeight 15, the model's own display."""
    for section in ('controls', 'texts', 'pastes'):
        assert all(one['excel'].startswith('SH 15|') for one in RECORD[section]), section


_rounds_spec = importlib.util.spec_from_file_location('measure_old_collection_rest_rounds', Path(__file__).parents[1] / 'scripts/measure_old_collection_rest_rounds.py')
assert _rounds_spec is not None and _rounds_spec.loader is not None
_rounds = importlib.util.module_from_spec(_rounds_spec)
_rounds_spec.loader.exec_module(_rounds)
ROUND_CASES = [(path.stem.rsplit('_', 1)[1], at, case) for path in sorted(FIXTURES.glob('old_collection_rest_?.json'))
               for at, case in enumerate(json.loads(path.read_text(encoding='utf-8'))['cases'])]
#: Held-out cases the model reports unsupported since they were measured, each with why.
ROUND_REFUSED = {('b', 5): "over a first text box whose file links its text, Excel's 1004 still leaves an empty pPr, by a rule one case does not pin"}


@pytest.mark.parametrize('name, at, case', ROUND_CASES, ids=[f'{name} {at}' for name, at, _ in ROUND_CASES])
def test_each_held_out_case_as_excel_answered(name: str, at: int, case: dict[str, Any], tmp_path: Path) -> None:
    """The held-out rounds (scripts/measure_old_collection_rest_rounds.py): each answer Excel's, and each save's drawing and VML changes."""
    assert case['excel'].startswith('SH 15|')

    def run(source: str, arguments: tuple[Any, ...]) -> str:
        return str(_app(source).run('Probe.Row', *arguments))

    book = tmp_path / 'in.xlsx'
    book.write_bytes((FIXTURES / 'old_collections.xlsx').read_bytes())
    section, arguments = case['section'], tuple(case['arguments'])
    out = tmp_path / 'out.xlsx'
    if (name, at) in ROUND_REFUSED:
        with pytest.raises(VBAUnsupportedError):
            run(getattr(_rounds, 'LINKS'), (str(book), str(out), *arguments))
        return
    if section == 'defaults':
        assert run(getattr(_rounds, '_defaults_source')(arguments[0]), (str(book), *arguments)) == case['excel']
        return
    if section == 'pastes':
        assert run(getattr(_rounds, 'PASTE'), (str(book), *arguments)) == case['excel']
        return
    assert run(getattr(_rounds, 'LINKS'), (str(book), str(out), *arguments)) == case['excel']
    if arguments[2]:
        base = Path(f'{out}.linked.xlsx')
    else:
        base = tmp_path / 'base.xlsx'
        book.write_bytes((FIXTURES / 'old_collections.xlsx').read_bytes())
        run(getattr(_rounds, 'LINKS'), (str(book), str(base), arguments[0], arguments[1], '', '-', False, '', ''))
    assert comparable(diffed(base, out), arguments[1]) == comparable(case['parts'], arguments[1])
