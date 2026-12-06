"""Pane geometry: Pane.VisibleRange, LargeScroll, ScrollIntoView and PointsToScreenPixelsX/Y, read beside the window's
own in a window with no split, with frozen panes and with a split, with Excel shown at a known size.

Each case runs as scripts/measure_window_geometry.py runs its cases, through its source(): a new workbook, Excel shown
with ScreenUpdating on, the application window 800 by 600 points at (20, 20), the workbook's window 700 by 500 at
(0, 0); then the case's statements and reads, and the window put back as it was. StandardHeight is read at the start
and end of every case. The run takes the live lock in the main checkout's .git/excel-coordination.

    python scripts/measure_pane_geometry.py [_a]   # a development look

writes tests/fixtures/pane_geometry<look>.json.
"""
from __future__ import annotations

import importlib.util
import json
import os
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from types import ModuleType

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / 'tests/fixtures'


def _window_script() -> ModuleType:
    spec = importlib.util.spec_from_file_location('measure_window_geometry', ROOT / 'scripts/measure_window_geometry.py')
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


WINDOW = _window_script()


def _pane(n: int) -> list[str]:
    """What one pane reads: what it shows, where it is scrolled to, and where A1 falls on the screen through it."""
    p = f'w.Panes({n})'
    return [f'{p}.VisibleRange.Address(False, False)', f'{p}.ScrollRow', f'{p}.ScrollColumn',
            f'{p}.PointsToScreenPixelsX(0)', f'{p}.PointsToScreenPixelsY(0)', f'{p}.PointsToScreenPixelsX(100)',
            f'{p}.PointsToScreenPixelsY(100)']


WHOLE = ['w.Panes.Count', 'w.VisibleRange.Address(False, False)', 'w.ScrollRow', 'w.ScrollColumn',
         'w.PointsToScreenPixelsX(0)', 'w.PointsToScreenPixelsY(0)', 'w.PointsToScreenPixelsX(100)',
         'w.PointsToScreenPixelsY(100)', 'w.Width', 'w.Height', 'w.UsableWidth', 'w.UsableHeight']
ONE = WHOLE + _pane(1)
FOUR = WHOLE + _pane(1) + _pane(2) + _pane(3) + _pane(4)
TWO = WHOLE + _pane(1) + _pane(2)
FROZEN = ['ActiveSheet.Range("C4").Select', 'w.FreezePanes = True']
SPLIT = ['w.SplitRow = 5', 'w.SplitColumn = 2']

CASES_A: list[tuple[str, list[str], list[str]]] = [
    ('one pane', [], ONE),
    ('one pane scrolled', ['w.ScrollRow = 10', 'w.ScrollColumn = 3'], ONE),
    ('one pane large scroll down', ['w.Panes(1).LargeScroll Down:=1'], ONE),
    ('one pane large scroll down 2 right 1', ['w.Panes(1).LargeScroll Down:=2, ToRight:=1'], ONE),
    ('one pane large scroll up', ['w.ScrollRow = 60', 'w.Panes(1).LargeScroll Up:=1'], ONE),
    ('one pane large scroll answer', ['v = w.Panes(1).LargeScroll(Down:=1)'], ['TypeName(v)', 'CStr(v)'] + ONE),
    ('one pane into view far', ['w.Panes(1).ScrollIntoView 0, 1000, 10, 10'], ONE),
    ('one pane into view right', ['w.Panes(1).ScrollIntoView 1500, 0, 10, 10'], ONE),
    ('one pane into view far end', ['w.Panes(1).ScrollIntoView 0, 1000, 10, 10, False'], ONE),
    ('one pane into view answer', ['v = w.Panes(1).ScrollIntoView(0, 1000, 10, 10)'], ['TypeName(v)'] + ONE),
    ('one pane zoom 50', ['w.Zoom = 50'], ONE),
    ('one pane pixels fractions', [], ['w.Panes(1).PointsToScreenPixelsX(2.5)', 'w.Panes(1).PointsToScreenPixelsX(3.5)',
                                       'w.Panes(1).PointsToScreenPixelsY(-7)', 'TypeName(w.Panes(1).PointsToScreenPixelsX(1))',
                                       'w.Panes(1).PointsToScreenPixelsX("a")', 'w.Panes(1).PointsToScreenPixelsX()']),
    ('one pane bad arguments', [], ['w.Panes(1).LargeScroll("a")', 'w.Panes(1).ScrollIntoView("a", 0, 1, 1)',
                                    'w.Panes(1).ScrollIntoView(0, 0, 1)', 'w.ScrollRow']),
    ('frozen', FROZEN, FOUR),
    ('frozen scrolled', FROZEN + ['w.ScrollRow = 20', 'w.ScrollColumn = 6'], FOUR),
    ('frozen large scroll pane 4', FROZEN + ['w.Panes(4).LargeScroll Down:=1, ToRight:=1'], FOUR),
    ('frozen large scroll pane 1', FROZEN + ['w.Panes(1).LargeScroll Down:=1, ToRight:=1'], FOUR),
    ('frozen large scroll pane 2', FROZEN + ['w.Panes(2).LargeScroll Down:=1, ToRight:=1'], FOUR),
    ('frozen large scroll pane 3', FROZEN + ['w.Panes(3).LargeScroll Down:=1, ToRight:=1'], FOUR),
    ('frozen into view pane 4', FROZEN + ['w.Panes(4).ScrollIntoView 2000, 1000, 10, 10'], FOUR),
    ('frozen into view pane 1', FROZEN + ['w.Panes(1).ScrollIntoView 2000, 1000, 10, 10'], FOUR),
    ('frozen rows only', ['ActiveSheet.Range("A6").Select', 'w.FreezePanes = True'], TWO),
    ('frozen rows large scroll pane 2', ['ActiveSheet.Range("A6").Select', 'w.FreezePanes = True',
                                         'w.Panes(2).LargeScroll Down:=1'], TWO),
    ('frozen rows large scroll pane 1', ['ActiveSheet.Range("A6").Select', 'w.FreezePanes = True',
                                         'w.Panes(1).LargeScroll Down:=1'], TWO),
    ('split', SPLIT, FOUR),
    ('split large scroll pane 4', SPLIT + ['w.Panes(4).LargeScroll Down:=1, ToRight:=1'], FOUR),
    ('split large scroll pane 1', SPLIT + ['w.Panes(1).LargeScroll Down:=1, ToRight:=1'], FOUR),
    ('split into view pane 4', SPLIT + ['w.Panes(4).ScrollIntoView 2000, 1000, 10, 10'], FOUR),
    ('split into view pane 1', SPLIT + ['w.Panes(1).ScrollIntoView 2000, 1000, 10, 10'], FOUR),
    ('split rows only', ['w.SplitRow = 8'], TWO),
    ('frozen columns only', ['ActiveSheet.Range("D1").Select', 'w.FreezePanes = True', 'w.ScrollColumn = 7'], TWO),
    ('split columns only', ['w.SplitColumn = 3', 'w.Panes(2).ScrollColumn = 9'], TWO),
    ('split scrolled', SPLIT + ['w.Panes(4).ScrollRow = 30', 'w.Panes(4).ScrollColumn = 12'], FOUR),
    ('split large scroll pane 2', SPLIT + ['w.Panes(2).LargeScroll Down:=1, ToRight:=1'], FOUR),
    ('split large scroll pane 3', SPLIT + ['w.Panes(3).LargeScroll Down:=1, ToRight:=1'], FOUR),
    ('split window large scroll', SPLIT + ['w.LargeScroll Down:=1, ToRight:=1'], FOUR),
    # The grid's size in pixels: with rows a pixel high, the last row shown is the pixel the grid ends on.
    ('one-pixel rows', ['ActiveSheet.Rows("1:3000").RowHeight = 0.75'],
     ['ActiveSheet.Rows(1).Height', 'w.UsableWidth', 'w.UsableHeight'] + ONE),
    ('one-pixel columns', ['ActiveSheet.Columns("A:CZ").ColumnWidth = 0.08'],
     ['ActiveSheet.Columns(1).Width', 'w.UsableWidth', 'w.UsableHeight'] + ONE),
]

#: The live lock every session that drives Excel shares, in the main checkout's .git.
LOCK = Path(subprocess.run(['git', 'rev-parse', '--git-common-dir'], cwd=ROOT, capture_output=True, text=True,
                           check=True).stdout.strip())
LOCK = (LOCK if LOCK.is_absolute() else ROOT / LOCK).resolve() / 'excel-coordination/live.lock'
OWNER = f'measure_pane_geometry {os.getpid()}'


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

    look = sys.argv[1] if len(sys.argv) > 1 else '_a'
    predictions = FIXTURES / f'pane_geometry{look}_predictions.json'
    expected = json.loads(predictions.read_text('utf-8'))['cases'] if predictions.exists() else None
    cases = [tuple(one['call']) for one in expected] if expected is not None else {'_a': CASES_A}[look]
    text = WINDOW.source(cases)
    answers: list[str] = []
    _lock()
    try:
        before = WINDOW.placement()
        with ExcelSession(HarnessConfig(lock_wait_s=600.0, exclusive=False)) as excel:
            excel.new_document()
            for number in range(len(cases)):
                result = excel.run_vba(text, 'Go', (number,), timeout=120.0, line_numbers=False)
                answers.append(str(result.value) if result.ok and not result.dialogs
                               else f'ERROR {result.ok} dialogs={len(result.dialogs)} {str(result)[:300]}')
        after = WINDOW.placement()
        if before != after:
            after = WINDOW.repaired(before, after)
    finally:
        _unlock()
    (FIXTURES / f'pane_geometry{look}.json').write_text(json.dumps({
        'measured_at': datetime.now(timezone.utc).isoformat(), 'source': text,
        'cases': [[*case, answer] for case, answer in zip(cases, answers, strict=True)]},
        indent=1) + '\n', encoding='utf-8', newline='\n')
    print(len(answers), 'asked,', sum(answer.startswith('ERROR') for answer in answers), 'errors')
    print('placement before', before, 'after', after)
    if expected is not None:
        wrong = [(one['call'][0], one['model'], answer) for one, answer in zip(expected, answers, strict=True)
                 if one['model'] != answer]
        print(f'{len(answers) - len(wrong)} right, {len(wrong)} wrong of {len(answers)}')
        for one in wrong[:12]:
            print(one)
    if before != after:
        print('PLACEMENT STILL MOVED: put it back through ActiveWindow before anyone else runs', file=sys.stderr)
        sys.exit(2)


if __name__ == '__main__':
    main()
