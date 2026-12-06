"""Point.Copy and Point.Paste: what Excel answers, what the clipboard holds after a point is copied, and what a point
takes when something is pasted into it.

Each case empties the clipboard, makes a workbook with labels in A2:A4 and numbers in B2:B4 and an embedded chart of them
(a clustered column chart unless the case says otherwise), runs its statements and reads the error, the answer's type,
CutCopyMode, ClipboardFormats, the fill type of the series and of its second and third points, how many shapes the sheet
holds and what is selected. The clipboard and chart rendering fail at random now and then
(see the note on chart pastes), so each case is run several times, one case per call, and tallied.

The rivals, written before measuring: Copy (C1) copies the chart as a picture or object, as ChartArea.Copy does, (C2)
copies nothing and answers True, or (C3) fails; Paste (P1) takes a picture or shape on the clipboard as the point's
picture fill, (P2) pastes cells as data, or (P3) fails whatever is copied.

    python scripts/measure_point_clipboard.py [repeats]

writes tests/fixtures/point_clipboard.json. The clipboard is shared between Excel instances, so this runs under the
live lock in the main checkout's .git/excel-coordination.
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'tests/fixtures/point_clipboard.json'

SHAPE = 'ws.Shapes.AddShape(1, 400, 10, 50, 50)'
CASES: list[str] = [
    'v = p.Copy',
    'p.Copy: ws.Paste',
    'p.Copy: ws.Paste ws.Range("H1")',
    'p.Copy: v = s.Points(3).Paste',
    'p.Copy: c.Chart.Paste',
    'v = p.Paste',
    'ws.Range("A1").Copy: v = p.Paste',
    SHAPE + '.Copy: v = p.Paste',
    SHAPE + '.CopyPicture: v = p.Paste',
    'ws.Range("A1:B2").CopyPicture: v = p.Paste',
    'c.Chart.ChartArea.Copy: v = p.Paste',
    'c.Copy: v = p.Paste',
    SHAPE + '.Copy: p.Paste: v = p.Copy: s.Points(3).Paste',
    SHAPE + '.Copy: v = s.Paste',
    'c.Chart.ChartType = xlPie: v = p.Copy',
    'c.Chart.ChartType = xlLineMarkers: ' + SHAPE + '.Copy: v = p.Paste',
    'c.Chart.ChartType = xlLineMarkers: v = p.Copy',
    'p.Copy: ws.Range("A1").Copy',
]
READS = '''Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long

Private Sub Emptied()
    If OpenClipboard(0) <> 0 Then
        EmptyClipboard
        CloseClipboard
    End If
End Sub

Private Function Formats() As String
    Dim v As Variant, s As String, i As Long
    On Error GoTo Bad
    v = Application.ClipboardFormats
    For i = LBound(v) To UBound(v)
        s = s & " " & v(i)
    Next
    Formats = Trim(s)
    Exit Function
Bad:
    Formats = "E" & Err.Number
End Function

Private Function Filled(o As Object) As String
    On Error GoTo Bad
    Filled = CStr(o.Format.Fill.Type)
    Exit Function
Bad:
    Filled = "E" & Err.Number
End Function

Private Function Picked() As String
    On Error GoTo Bad
    Picked = TypeName(Selection)
    Exit Function
Bad:
    Picked = "E" & Err.Number
End Function
'''


def probe() -> str:
    lines = [READS, 'Private Sub Act(ByVal which As Long, ws As Worksheet, c As Object, s As Object, p As Object, '
             'v As Variant)', '    Select Case which']
    for index, statement in enumerate(CASES):
        lines += [f'    Case {index}', f'        {statement}']
    lines += ['    End Select', 'End Sub', '',
              'Public Function Probe(ByVal which As Long) As String',
              '    Dim wb As Workbook, ws As Worksheet, c As Object, sr As Object, pt As Object, v As Variant, t As String',
              '    Application.DisplayAlerts = False',
              '    Emptied',
              '    Set wb = Workbooks.Add(xlWBATWorksheet)',
              '    Set ws = wb.Worksheets(1)',
              '    ws.Range("A1:B1").Value = Array("x", "y")',
              '    ws.Range("A2:A4").Value = Application.Transpose(Array("a", "b", "c"))',
              '    ws.Range("B2:B4").Value = Application.Transpose(Array(1, 2, 3))',
              '    Set c = ws.Shapes.AddChart2(201, xlColumnClustered, 100, 100, 300, 200).Chart.Parent',
              '    c.Chart.SetSourceData ws.Range("A1:B4")',
              '    Set sr = c.Chart.SeriesCollection(1)',
              '    Set pt = sr.Points(2)',
              '    v = "unset"',
              '    t = "ok"',
              '    On Error GoTo Failed',
              '    Act which, ws, c, sr, pt, v',
              'Answered:',
              '    On Error GoTo 0',
              '    t = t & "|" & TypeName(v) & "|" & Application.CutCopyMode & "|" & Formats() & "|" & Filled(sr) & "|" & _',
              '        Filled(sr.Points(2)) & "|" & Filled(sr.Points(3)) & "|" & ws.Shapes.Count & "|" & Picked()',
              '    Application.CutCopyMode = False',
              '    wb.Close False',
              '    Emptied',
              '    Application.DisplayAlerts = True',
              '    Probe = t',
              '    Exit Function',
              'Failed:',
              '    t = "Err " & Err.Number & " " & Err.Description',
              '    Resume Answered',
              'End Function']
    return '\n'.join(lines) + '\n'


LOCK = Path(subprocess.run(['git', 'rev-parse', '--git-common-dir'], cwd=ROOT, capture_output=True, text=True,
                           check=True).stdout.strip())
LOCK = (LOCK if LOCK.is_absolute() else ROOT / LOCK).resolve() / 'excel-coordination/live.lock'
OWNER = f'measure_point_clipboard {os.getpid()}'


def _lock() -> None:
    while True:
        try:
            os.mkdir(LOCK)
            break
        except FileExistsError:
            time.sleep(5)
    (LOCK / 'owner').write_text(f"{time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())} {OWNER}\n", encoding='utf-8')


def _unlock() -> None:
    owner = LOCK / 'owner'
    if owner.exists() and OWNER in owner.read_text(encoding='utf-8'):
        owner.unlink()
        os.rmdir(LOCK)


def main() -> None:
    from pyvbaharness import ExcelSession, HarnessConfig
    from pyvbaharness.results import HarnessError

    repeats = int(sys.argv[1]) if len(sys.argv) > 1 else 5
    source = probe()
    answers: list[list[str]] = [[] for _ in CASES]
    height = ''
    _lock()
    try:
        for _round in range(repeats):
            for index in range(len(CASES)):
                try:
                    with ExcelSession(HarnessConfig(lock_wait_s=600.0, exclusive=False)) as excel:
                        excel.new_document()
                        if not height:
                            dpi = excel.run_vba('Public Function Dpi() As Double\n    Dpi = ActiveSheet.StandardHeight\n'
                                                'End Function\n', 'Dpi', (), timeout=60.0, line_numbers=False)
                            height = str(dpi.value)
                        done = excel.run_vba(source, 'Probe', (index,), timeout=120.0, line_numbers=False)
                        answers[index].append(str(done.value) if done.ok and not done.dialogs
                                              else f'STOPPED {done.outcome} {done.dialogs}')
                except HarnessError as failure:
                    answers[index].append(f'STOPPED {failure}'[:200])
                print(index, CASES[index], '=>', answers[index][-1], flush=True)
    finally:
        _unlock()
    record = {'measured_at': datetime.now(timezone.utc).isoformat(), 'standard_height': height, 'source': source,
              'cases': [[statement, found] for statement, found in zip(CASES, answers, strict=True)]}
    OUT.write_text(json.dumps(record, indent=1) + '\n', encoding='utf-8')


if __name__ == '__main__':
    main()
