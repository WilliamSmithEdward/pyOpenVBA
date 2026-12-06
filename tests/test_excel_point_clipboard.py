"""Point.Copy and Point.Paste, replayed against live Excel at StandardHeight 15 (scripts/measure_point_clipboard.py,
tests/fixtures/point_clipboard.json): each case was run five times in Excel and the model runs it once more, comparing
the error, CutCopyMode, ClipboardFormats, the sheet's shapes and the selection. The fill types are left out: they
are Format.Fill's, not these members'.
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError

RECORD = json.loads((Path(__file__).parent / 'fixtures/point_clipboard.json').read_text('utf-8'))
CASES = {statement: answers for statement, answers in RECORD['cases']}
#: A chart area copied: Excel pasted it as the point's picture in the one run of five where its ChartArea.Copy worked.
CHART_AREA = 'c.Chart.ChartArea.Copy: v = p.Paste'

SOURCE = '''Function Go() As String
    Dim ws As Worksheet, c As Object, s As Object, p As Object, v As Variant, t As String, f As Variant, i As Long
    Set ws = ActiveWorkbook.Worksheets(1)
    ws.Range("A1:B1").Value = Array("x", "y")
    ws.Range("A2:A4").Value = Application.Transpose(Array("a", "b", "c"))
    ws.Range("B2:B4").Value = Application.Transpose(Array(1, 2, 3))
    Set c = ws.Shapes.AddChart2(201, xlColumnClustered, 100, 100, 300, 200).Chart.Parent
    c.Chart.SetSourceData ws.Range("A1:B4")
    Set s = c.Chart.SeriesCollection(1)
    Set p = s.Points(2)
    v = "unset"
    t = "ok"
    On Error GoTo Failed
    {statement}
Answered:
    On Error GoTo 0
    f = Application.ClipboardFormats
    t = t & "|" & TypeName(v) & "|" & Application.CutCopyMode & "|"
    For i = LBound(f) To UBound(f)
        t = t & IIf(i > LBound(f), " ", "") & f(i)
    Next
    Go = t & "|-|-|-|" & ws.Shapes.Count & "|" & TypeName(Selection)
    Exit Function
Failed:
    t = "Err " & Err.Number & " " & Err.Description
    Resume Answered
End Function
'''


def _drawn(*_: object) -> None:
    """The picture CopyPicture would draw, which these cases never look at."""


def _run(statement: str) -> str:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.set_hook('CopyPicture', _drawn)
    app.add_module(SOURCE.replace('{statement}', statement), name='P')
    return str(app.run('P.Go'))


def _compared(answer: str) -> list[str]:
    """The error, the answer's type, CutCopyMode, ClipboardFormats, the shapes and the selection."""
    parts = answer.split('|')
    return parts[:4] + parts[7:]


#: Cases that copy a drawn shape, which the model refuses before the point is reached; a chart object copied, which it
#: does copy, stands for them in 'c.Copy: v = p.Paste'.
SHAPE_COPIED = [one for one in CASES if '50, 50).Copy:' in one]


@pytest.mark.parametrize('statement', [one for one in CASES if one != CHART_AREA and one not in SHAPE_COPIED])
def test_the_model_answers_as_excel_did_in_every_run(statement: str) -> None:
    answers = set(CASES[statement])
    assert len(answers) == 1, answers
    assert RECORD['standard_height'] == '15'
    assert _compared(_run(statement)) == _compared(answers.pop())


@pytest.mark.parametrize('statement', SHAPE_COPIED)
def test_the_cases_that_copy_a_drawn_shape_are_refused_at_the_copy(statement: str) -> None:
    assert len(set(CASES[statement])) == 1
    with pytest.raises(VBAUnsupportedError, match='copying a shape'):
        _run(statement)


def test_a_chart_area_pasted_into_a_point_is_refused() -> None:
    """One run of five pasted it as the point's picture; the other four failed at ChartArea.Copy itself."""
    answers = CASES[CHART_AREA]
    assert answers.count('ok|Boolean|0|2 9 14 17 19 22 23 31 32 45 51 52 53 61 62 66 71 72|-2|6|-2|1|ChartArea') == 1
    assert sum(one.startswith('STOPPED') for one in answers) == 4
    with pytest.raises(VBAUnsupportedError, match='Point.Paste'):
        _run(CHART_AREA)
