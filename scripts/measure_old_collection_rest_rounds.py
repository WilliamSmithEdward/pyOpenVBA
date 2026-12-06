"""Held-out rounds for what scripts/measure_old_collection_rest.py measured and the model builds: a button's Formula, a text box's file link
changed and taken off, Formula set on Buttons and TextBoxes, Pictures.Paste with nothing to paste, and a check box's and an option
button's _Default, typed. Each round's cases are new combinations of those; the model's answers are written and hashed before Excel runs.

    python scripts/measure_old_collection_rest_rounds.py predict <round> <out.json>   (the model, no Excel)
    python scripts/measure_old_collection_rest_rounds.py <round>                      (live Excel, through live.lock)

writes tests/fixtures/old_collection_rest_<round>.json. Safety (the Supervisor's rules): one Excel, no window touched, StandardHeight
recorded in every case.
"""
from __future__ import annotations

import hashlib
import json
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from measure_loaded_control_edits import BOOK  # noqa: E402
from measure_old_collection_rest import COMMON, diffed, tiny_png  # noqa: E402

LINKS = COMMON + r'''Private Function Said(o As Object) As String
    Dim s As String
    On Error Resume Next
    Err.Clear: s = "F[" & o.Formula & "]": If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & " T[" & o.Text & "]": If Err.Number Then s = s & "E" & Err.Number
    Said = s
End Function

Private Function Items(ws As Object, ByVal kind As String) As String
    Dim x As Object, s As String
    For Each x In CallByName(ws, kind, VbGet)
        s = s & ";" & x.Name & " " & Said(x)
    Next
    Items = Mid(s, 2)
End Function

Public Function Row(ByVal path As String, ByVal saved As String, ByVal kind As String, ByVal fresh As Boolean, ByVal first As String, _
                    ByVal formula As String, ByVal whole As Boolean, ByVal later As String, ByVal value As String) As String
    Dim wb As Workbook, ws As Object, o As Object, s As String, e As Long, place As Long
    Application.DisplayAlerts = False
    Set wb = Workbooks.Open(path, 0)
    Set ws = wb.Worksheets(1)
    ws.Range("B2").Value = "hello": ws.Range("C3").Value = "other": ws.Range("D4").Value = 7.5: ws.Range("E5").Value = "fifth"
    If first <> "" Then
        ' Linked first and saved, so the link comes from the file.
        CallByName(ws, kind, VbMethod, 1).Formula = first
        Set wb = Reopened(wb, saved & ".linked.xlsx")
        Set ws = wb.Worksheets(1)
    End If
    If Not fresh Then
        Set o = CallByName(ws, kind, VbMethod, 1)
    ElseIf kind = "Buttons" Then
        Set o = ws.Buttons.Add(420, 310, 70, 24)
    Else
        Set o = ws.TextBoxes.Add(420, 310, 70, 24)
        o.Text = "Fresh words"
    End If
    place = CallByName(ws, kind, VbGet).Count
    If Not fresh Then place = 1
    s = "SH " & ws.StandardHeight & "|" & Said(o)
    On Error Resume Next
    If formula = "-" Then
    ElseIf whole Then
        CallByName(ws, kind, VbGet).Formula = formula
    Else
        o.Formula = formula
    End If
    e = Err.Number: Err.Clear
    If later <> "" Then ws.Range(later).Value = value
    On Error GoTo 0
    s = s & "|E" & e & "|" & Said(o) & "|" & Items(ws, kind)
    Set wb = Reopened(wb, saved)
    Set ws = wb.Worksheets(1)
    s = s & "|" & Said(CallByName(ws, kind, VbMethod, place)) & "|" & Items(ws, kind)
    wb.Close False
    Row = s
End Function
'''

DEFAULTS = r'''Public Function Row(ByVal path As String, ByVal kind As String, ByVal fresh As Boolean, ByVal how As String, ByVal value As Variant) As String
    Dim wb As Workbook, ws As Object, o As {declared}, v As Variant, s As String
    Application.DisplayAlerts = False
    Set wb = Workbooks.Open(path, 0)
    Set ws = wb.Worksheets(1)
    If fresh Then Set o = CallByName(ws, kind, VbGet).Add(400, 400, 90, 18) Else Set o = CallByName(ws, kind, VbMethod, 1)
    s = "SH " & ws.StandardHeight & "|"
    On Error Resume Next
    If how = "_Default" Then o.[_Default] = value Else o = value
    s = s & "E" & Err.Number & "|"
    Err.Clear
    s = s & TypeName(o.[_Default]) & " " & CStr(o.[_Default])
    If Err.Number Then s = s & "E" & Err.Number
    Err.Clear
    v = o
    s = s & ";" & TypeName(v) & " " & CStr(v) & ";" & TypeName(o.Value) & " " & CStr(o.Value)
    wb.Close False
    Row = s
End Function
'''

PASTE = COMMON + r'''Public Function Row(ByVal path As String, ByVal copied As String, ByVal link As Boolean) As String
    Dim wb As Workbook, ws As Object, r As Object, s As String
    Application.DisplayAlerts = False
    Set wb = Workbooks.Open(path, 0)
    Set ws = wb.Worksheets(1)
    ws.Range(copied).Value = "x"
    ws.Range(copied).Copy
    Application.CutCopyMode = False
    s = "SH " & ws.StandardHeight & "|" & ws.Pictures.Count
    On Error Resume Next
    If link Then Set r = ws.Pictures.Paste(Link:=True) Else Set r = ws.Pictures.Paste
    s = s & "|E" & Err.Number & "|" & ws.Pictures.Count & "|" & TypeName(r)
    wb.Close False
    Row = s
End Function
'''

#: Each case: (section, arguments). Links: kind, fresh, first link from the file, formula, on the whole collection, a cell changed after
#: and its value. Defaults: kind, fresh, how, value. Pastes: the range copied and given up, Link.
ROUNDS: dict[str, list[tuple[str, tuple[Any, ...]]]] = {
    'a': [
        ('links', ('Buttons', False, '', '=$C$3', False, 'C3', 'again')),
        ('links', ('Buttons', True, '', '=$E$5', False, '', '')),
        ('links', ('Buttons', False, '', '=D4', False, '', '')),
        ('links', ('Buttons', False, '', '=$C$3', True, '', '')),
        ('links', ('TextBoxes', False, '=$C$3', '=$E$5', False, '', '')),
        ('links', ('TextBoxes', False, '=$E$5', '', False, '', '')),
        ('links', ('TextBoxes', False, '', '=$E$5', True, '', '')),
        ('defaults', ('CheckBoxes', False, 'Let', 0)),
        ('defaults', ('OptionButtons', True, '_Default', 1)),
        ('pastes', ('F6:G7', False)),
    ],
    'b': [
        ('links', ('Buttons', True, '', '=$B$2', False, 'B2', 'later words')),
        ('links', ('Buttons', False, '', '=E5', False, 'E5', 'changed')),
        ('links', ('Buttons', True, '', '=$D$4', True, '', '')),
        ('links', ('TextBoxes', False, '=$B$2', '=D4', False, '', '')),
        ('links', ('TextBoxes', False, '=$C$3', '', False, 'C3', 'after')),
        ('links', ('TextBoxes', False, '=$B$2', '=$C$3', True, '', '')),
        ('defaults', ('CheckBoxes', True, '_Default', -4146)),
        ('defaults', ('OptionButtons', False, 'Let', -4146)),
        ('defaults', ('CheckBoxes', False, '_Default', 2)),
        ('pastes', ('A30', True)),
    ],
    'c': [
        ('links', ('Buttons', False, '', '=$E$5', False, 'E5', 'third')),
        ('links', ('Buttons', True, '', '=C3', False, 'C3', 'new c')),
        ('links', ('Buttons', False, '', '=$B$2', True, '', '')),
        ('links', ('TextBoxes', False, '=$D$4', '=$B$2', False, 'B2', 'moved')),
        ('links', ('TextBoxes', False, '=E5', '', False, '', '')),
        ('links', ('TextBoxes', False, '', '=$D$4', True, '', '')),
        ('defaults', ('OptionButtons', False, '_Default', 1)),
        ('defaults', ('CheckBoxes', True, 'Let', 1)),
        ('defaults', ('OptionButtons', True, 'Let', 0)),
        ('pastes', ('H8', False)),
    ],
    'd': [
        ('links', ('Buttons', True, '', '=$C$3', False, '', '')),
        ('links', ('Buttons', False, '', '=B2', False, 'B2', 'bee')),
        ('links', ('Buttons', True, '', '=$E$5', True, '', '')),
        ('links', ('TextBoxes', False, '=$E$5', '=C3', False, 'C3', 'sea')),
        ('links', ('TextBoxes', False, '=$D$4', '', False, 'D4', '9')),
        ('links', ('TextBoxes', False, '', '=$B$2', True, 'B2', 'x')),
        ('defaults', ('CheckBoxes', False, '_Default', 0)),
        ('defaults', ('OptionButtons', False, '_Default', -4146)),
        ('defaults', ('CheckBoxes', True, '_Default', 1)),
        ('pastes', ('B40:C41', True)),
    ],
}


def _defaults_source(kind: str) -> str:
    return DEFAULTS.replace('{declared}', {'CheckBoxes': 'Excel.CheckBox', 'OptionButtons': 'Excel.OptionButton'}[kind])


def _cases(round_name: str, run: Any, folder: Path) -> list[dict[str, Any]]:
    book = folder / 'in.xlsx'
    found: list[dict[str, Any]] = []
    for at, (section, arguments) in enumerate(ROUNDS[round_name]):
        book.write_bytes(BOOK.read_bytes())
        case: dict[str, Any] = {'section': section, 'arguments': list(arguments)}
        if section == 'links':
            out = folder / f'out_{at}.xlsx'
            case['excel'] = run(LINKS, (str(book), str(out), *arguments))
            if out.exists():
                if arguments[2]:
                    case['parts'] = diffed(Path(f'{out}.linked.xlsx'), out)
                else:
                    base = folder / f'base_{at}.xlsx'
                    book.write_bytes(BOOK.read_bytes())
                    run(LINKS, (str(book), str(base), arguments[0], arguments[1], '', '-', False, '', ''))
                    case['parts'] = diffed(base, out) if base.exists() else {}
        elif section == 'defaults':
            case['excel'] = run(_defaults_source(arguments[0]), (str(book), *arguments))
        else:
            case['excel'] = run(PASTE, (str(book), *arguments))
        print(round_name, at, section, arguments, case['excel'][:200], flush=True)
        found.append(case)
    return found


def predict(round_name: str, out: Path) -> None:
    from pyopenvba.apps.excel import ExcelApplication
    from pyopenvba.exceptions import VBAUnsupportedError

    def run(source: str, arguments: tuple[Any, ...]) -> str:
        app = ExcelApplication(sandbox=False)
        app.add_workbook()
        app.add_module(source, name='Probe')
        try:
            return str(app.run('Probe.Row', *arguments))
        except VBAUnsupportedError as exc:
            return f'unsupported {exc}'

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as held:
        cases = _cases(round_name, run, Path(held))
    text = json.dumps({'round': round_name, 'cases': cases}, indent=1) + '\n'
    out.write_text(text, encoding='utf-8')
    print('sha256', hashlib.sha256(text.encode('utf-8')).hexdigest()[:16])


def main(round_name: str) -> None:
    from pyvbaharness import ExcelSession, HarnessConfig

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as held, ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()

        def run(source: str, arguments: tuple[Any, ...]) -> str:
            ran = excel.run_vba(source, 'Row', arguments, timeout=90.0, line_numbers=False)
            return str(ran.value) if ran.ok and not ran.dialogs else f'failed {ran.outcome} {ran.dialogs}'

        cases = _cases(round_name, run, Path(held))
    out = ROOT / f'tests/fixtures/old_collection_rest_{round_name}.json'
    out.write_text(json.dumps({'measured_at': datetime.now(timezone.utc).isoformat(), 'links_source': LINKS, 'defaults_source': DEFAULTS,
                               'paste_source': PASTE, 'cases': cases}, indent=1) + '\n', encoding='utf-8')
    print('wrote', out.name, flush=True)


if __name__ == '__main__':
    if sys.argv[1] == 'predict':
        predict(sys.argv[2], Path(sys.argv[3]))
    else:
        main(sys.argv[1])
