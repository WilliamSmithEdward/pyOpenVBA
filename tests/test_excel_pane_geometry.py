"""Pane geometry's rules, replayed against live Excel at 96 DPI, StandardHeight 15 (scripts/measure_pane_geometry.py,
tests/fixtures/pane_geometry_a.json).

The window's grid is not worked out from a display entry, as there is none for 96 DPI yet. Its height in pixels is
what Excel showed with rows a pixel high (the case 'one-pixel rows': 186). Its width is UsableWidth's 610 pixels less
row headings of 26 pixels, 40 at 144 DPI scaled, which also puts A1 at x = 32 as 6 pixels of frame and the headings;
the case 'one-pixel columns' bounds it and is checked below. A1's corner on the screen is where the case 'one pane'
read it. Rows are 20 pixels and columns 64. From those the rules give each pane's VisibleRange, ScrollRow and
ScrollColumn, the screen pixels of its points, and where LargeScroll and ScrollIntoView through it leave every pane.
The model lays sheets out at 96 DPI but has no display entry for it, so its Pane members report themselves.
"""
from __future__ import annotations

import json
from dataclasses import dataclass, replace
from pathlib import Path

import pytest

from pyopenvba._a1 import column_letter, column_number
from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.apps.excel._window_geometry import (Grid, Layout, brought_into_view, frozen_pane_cells, paged,
                                                   pane_regions, pane_screen_pixel, pane_start)
from pyopenvba.exceptions import VBARuntimeError, VBAUnsupportedError

FIXTURE = Path(__file__).parent / 'fixtures/pane_geometry_a.json'
RECORD = json.loads(FIXTURE.read_text('utf-8'))
PIXELS = 4 / 3
SIZES = (20, 64)
#: The bar between a split window's panes, in pixels at 96 DPI, alike on both axes.
BAR = 4


def _values(name: str) -> dict[str, str]:
    for found, _statements, reads, answer in RECORD['cases']:
        if found == name:
            assert answer.startswith('dpi=15|') and answer.endswith(' dpi=15'), answer
            values = answer.removeprefix('dpi=15|').removesuffix(' dpi=15').split('|')
            assert len(values) == len(reads), name
            return dict(zip(reads, values, strict=True))
    raise KeyError(name)


def _value(text: str) -> str:
    return text.split(':', 1)[1]


def _corners(address: str) -> tuple[int, int, int, int]:
    found: list[int] = []
    for corner in address.split(':'):
        letters = corner.rstrip('0123456789')
        found += [int(corner[len(letters):]), column_number(letters)]
    return found[0], found[1], found[2], found[3]


def _address(top: int, left: int, bottom: int, right: int) -> str:
    return f'{column_letter(left)}{top}:{column_letter(right)}{bottom}'


ONE = _values('one pane')
#: A1's corner on the screen, (y, x), in the window at 100% scrolled to A1.
BASE = (int(_value(ONE['w.PointsToScreenPixelsY(0)'])), int(_value(ONE['w.PointsToScreenPixelsX(0)'])))
#: The grid's size in pixels, down and across.
SPACE = (_corners(_value(_values('one-pixel rows')['w.VisibleRange.Address(False, False)']))[2],
         int(float(_value(ONE['w.UsableWidth'])) * PIXELS) - 26)


def test_the_grid_s_size_is_what_excel_showed() -> None:
    """186 rows a pixel high; and with A:CZ a pixel wide, the columns after them at 64 pixels end at DH."""
    narrow = _values('one-pixel columns')
    assert _value(_values('one-pixel rows')['ActiveSheet.Rows(1).Height']) == '0.75'
    assert _value(narrow['ActiveSheet.Columns(1).Width']) == '0.75'
    rows = Grid.spanning(Layout(0, 0, row_pixels=lambda _row: 1, column_pixels=lambda _column: 64), SPACE)
    assert _address(1, 1, rows.last(0, 1), rows.last(1, 1)) == 'A1:J186'
    columns = Grid.spanning(Layout(0, 0, row_pixels=lambda _row: 20, column_pixels=lambda c: 1 if c <= 104 else 64), SPACE)
    assert _value(narrow['w.VisibleRange.Address(False, False)']) == _address(1, 1, columns.last(0, 1), columns.last(1, 1))


@dataclass(frozen=True)
class Case:
    """How a case set its window up: frozen or split after so many rows and columns (0 for neither), its sides'
    scrolls before the action as (top, bottom) rows and (left, right) columns, and the action, ('large', pane, down,
    right) or ('into', pane, rectangle)."""

    count: int = 1
    frozen: tuple[int, int] = (0, 0)
    split: tuple[int, int] = (0, 0)
    rows: tuple[int, int] = (1, 1)
    columns: tuple[int, int] = (1, 1)
    action: tuple[object, ...] = ()


FROZEN = Case(count=4, frozen=(3, 2), rows=(1, 4), columns=(1, 3))
SPLIT = Case(count=4, split=(5, 2), rows=(1, 6), columns=(1, 3))
CASES: dict[str, Case] = {
    'one pane': Case(),
    'one pane scrolled': Case(rows=(10, 1), columns=(3, 1)),
    'one pane large scroll down': Case(action=('large', 1, 1, 0)),
    'one pane large scroll down 2 right 1': Case(action=('large', 1, 2, 1)),
    'one pane large scroll up': Case(rows=(60, 1), action=('large', 1, -1, 0)),
    'one pane large scroll answer': Case(action=('large', 1, 1, 0)),
    'one pane into view far': Case(action=('into', 1, (0, 1000, 10, 10))),
    'one pane into view right': Case(action=('into', 1, (1500, 0, 10, 10))),
    'one pane into view answer': Case(action=('into', 1, (0, 1000, 10, 10))),
    'frozen': FROZEN,
    'frozen scrolled': replace(FROZEN, rows=(1, 20), columns=(1, 6)),
    **{f'frozen large scroll pane {pane}': replace(FROZEN, action=('large', pane, 1, 1)) for pane in (1, 2, 3, 4)},
    'frozen into view pane 4': replace(FROZEN, action=('into', 4, (2000, 1000, 10, 10))),
    'frozen rows only': Case(count=2, frozen=(5, 0), rows=(1, 6)),
    **{f'frozen rows large scroll pane {pane}': Case(count=2, frozen=(5, 0), rows=(1, 6), action=('large', pane, 1, 0))
       for pane in (1, 2)},
    'frozen columns only': Case(count=2, frozen=(0, 3), columns=(1, 7)),
    'split': SPLIT,
    **{f'split large scroll pane {pane}': replace(SPLIT, action=('large', pane, 1, 1)) for pane in (1, 2, 3, 4)},
    'split window large scroll': replace(SPLIT, action=('large', 1, 1, 1)),
    **{f'split into view pane {pane}': replace(SPLIT, action=('into', pane, (2000, 1000, 10, 10))) for pane in (1, 4)},
    'split scrolled': replace(SPLIT, rows=(1, 30), columns=(1, 12)),
    'split rows only': Case(count=2, split=(8, 0), rows=(1, 9)),
    'split columns only': Case(count=2, split=(0, 3), columns=(1, 9)),
}


def _offset(axis: int, index: int) -> int:
    return (index - 1) * SIZES[axis]


class Window:
    """The rules' view of a case's window: each side's grid, and each pane's sides."""

    def __init__(self, case: Case) -> None:
        self.case = case
        self.scrolls = [list(case.rows), list(case.columns)]

    def cut(self, axis: int) -> tuple[int, int, bool]:
        """Where the far side starts in pixels, its bar, and whether it is split rather than frozen."""
        frozen, split = self.case.frozen[axis], self.case.split[axis]
        if split:
            return _offset(axis, split + 1), BAR, True
        return _offset(axis, frozen + 1), 0, False

    def space(self, axis: int, side: int) -> int:
        at, bar, split = self.cut(axis)
        if not self.case.frozen[axis] and not split:
            return SPACE[axis]
        return at if side == 0 else SPACE[axis] - at - bar

    def grid(self, sides: tuple[int, int]) -> Grid:
        layout = Layout(0, 0, scroll=(self.scrolls[0][sides[0]], self.scrolls[1][sides[1]]),
                        frozen=tuple(self.case.frozen[axis] if sides[axis] else 0 for axis in (0, 1)),  # type: ignore[arg-type]
                        row_pixels=lambda _row: SIZES[0], column_pixels=lambda _column: SIZES[1])
        return Grid.spanning(layout, (self.space(0, sides[0]), self.space(1, sides[1])))

    def sides(self, pane: int, scrolls: bool = False) -> tuple[int, int]:
        """A pane's sides as its cells, pixels and scrolling go, or as its ScrollRow and ScrollColumn read."""
        case = self.case
        split = any(case.split) and not (scrolls and case.count == 4)
        sides = pane_regions(pane, case.count, bool(case.frozen[0] or case.split[0]), split)
        # Through a frozen window every pane scrolls the scrolling pane.
        if any(case.frozen) and not scrolls:
            return (1 if case.frozen[0] else 0, 1 if case.frozen[1] else 0)
        return sides

    def act(self) -> None:
        action = self.case.action
        if not action:
            return
        sides = self.sides(int(action[1]))  # type: ignore[arg-type]
        grid = self.grid(sides)
        if action[0] == 'large':
            moved = paged(grid, int(action[2]), int(action[3]))  # type: ignore[arg-type]
        else:
            moved = brought_into_view(grid, action[2], True)  # type: ignore[arg-type]
        for axis in (0, 1):
            self.scrolls[axis][sides[axis]] = moved[axis]

    def reads(self, pane: int) -> dict[str, str]:
        case = self.case
        cells = pane_regions(pane, case.count, bool(case.frozen[0] or case.split[0]), any(case.split))
        grid = self.grid(cells)
        top, left = grid.layout.scroll
        shown = (top, left, grid.last(0, top), grid.last(1, left))
        if any(case.frozen):
            scrolling = self.grid(self.sides(pane))
            first = scrolling.layout.scroll
            shown = frozen_pane_cells(cells, case.frozen, (*first, scrolling.last(0, first[0]),
                                                           scrolling.last(1, first[1])))
        held = self.sides(pane, scrolls=True)
        start = [pane_start(BASE[axis], cells[axis], self.scrolls[axis][cells[axis]], lambda i, a=axis: _offset(a, i),
                            *self.cut(axis)[:2]) for axis in (0, 1)]
        name = f'w.Panes({pane}).'
        return {name + 'VisibleRange.Address(False, False)': _address(*shown),
                name + 'ScrollRow': str(self.scrolls[0][held[0]]), name + 'ScrollColumn': str(self.scrolls[1][held[1]]),
                name + 'PointsToScreenPixelsX(0)': str(start[1]), name + 'PointsToScreenPixelsY(0)': str(start[0]),
                name + 'PointsToScreenPixelsX(100)': str(pane_screen_pixel(PIXELS, 100, start[1], 100)),
                name + 'PointsToScreenPixelsY(100)': str(pane_screen_pixel(PIXELS, 100, start[0], 100))}


@pytest.mark.parametrize('name', list(CASES))
def test_each_pane_reads_as_excel_answered(name: str) -> None:
    case = CASES[name]
    window = Window(case)
    window.act()
    answers = _values(name)
    assert _value(answers['w.Panes.Count']) == str(case.count)
    for pane in range(1, case.count + 1):
        for read, want in window.reads(pane).items():
            assert _value(answers[read]) == want, (pane, read)
    # The window answers as its scrolling pane, or a split window's first.
    last = window.reads(case.count if any(case.frozen) else 1)
    for read in ('VisibleRange.Address(False, False)', 'ScrollRow', 'ScrollColumn'):
        assert _value(answers['w.' + read]) == last[f'w.Panes({case.count if any(case.frozen) else 1}).{read}']


def test_the_cases_left_out_are_named() -> None:
    """Left out: 'one pane zoom 50', whose headings shrink by a rule not measured at 96 DPI (its points are checked
    below); 'one pane into view far end', Start False, whose first row the window's rules do not know; and 'frozen
    into view pane 1', after which Excel reported the scrolling pane as AF51:J10 and the other panes unscrolled, a
    state the model refuses rather than copies. The rest read the grid's size or arguments."""
    left_out = {'one pane zoom 50', 'one pane into view far end', 'frozen into view pane 1', 'one pane pixels fractions',
                'one pane bad arguments', 'one-pixel rows', 'one-pixel columns'}
    assert {name for name, *_ in RECORD['cases']} - set(CASES) == left_out


def test_a_pane_s_points_are_display_pixels_at_its_zoom() -> None:
    """Through a pane a point is 4/3 of a pixel at 96 DPI times the zoom, rounded, the argument a Long first; through
    the window it is a pixel at any zoom."""
    zoomed = _values('one pane zoom 50')
    start = int(_value(zoomed['w.Panes(1).PointsToScreenPixelsX(0)']))
    assert _value(zoomed['w.Panes(1).PointsToScreenPixelsX(100)']) == str(pane_screen_pixel(PIXELS, 50, start, 100))
    assert int(_value(zoomed['w.PointsToScreenPixelsX(100)'])) - int(_value(zoomed['w.PointsToScreenPixelsX(0)'])) == 100
    odd = _values('one pane pixels fractions')
    for read, points in (('PointsToScreenPixelsX(2.5)', 2.5), ('PointsToScreenPixelsX(3.5)', 3.5)):
        assert _value(odd[f'w.Panes(1).{read}']) == str(pane_screen_pixel(PIXELS, 100, BASE[1], points))
    assert _value(odd['w.Panes(1).PointsToScreenPixelsY(-7)']) == str(pane_screen_pixel(PIXELS, 100, BASE[0], -7))
    assert odd['TypeName(w.Panes(1).PointsToScreenPixelsX(1))'] == 'String:Long'


@pytest.mark.parametrize('name', ['one pane large scroll answer', 'one pane into view answer'])
def test_large_scroll_and_scroll_into_view_answer_empty(name: str) -> None:
    assert _values(name)['TypeName(v)'] == 'String:Empty'


def _run(statement: str) -> None:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module('Function Go() As Variant\n    Dim p As Object, v As Variant\n    Set p = ActiveWindow.Panes(1)\n'
                   f'    {statement}\nEnd Function\n', name='P')
    app.run('P.Go')


@pytest.mark.parametrize('statement', ['Set v = p.VisibleRange', 'p.LargeScroll Down:=1', 'v = p.LargeScroll(1)',
                                       'p.ScrollIntoView 0, 0, 10, 10', 'v = p.PointsToScreenPixelsX(0)',
                                       'v = p.PointsToScreenPixelsY(10)'])
def test_the_model_reports_without_a_window_size(statement: str) -> None:
    """Before a macro sets the window's size, Pane geometry refuses as Window.Width/Height do."""
    with pytest.raises(VBAUnsupportedError, match=r"window's size before a macro sets it"):
        _run(statement)


def test_pane_geometry_in_the_model_at_96_dpi() -> None:
    """Pane.VisibleRange, LargeScroll, ScrollIntoView and PointsToScreenPixelsX/Y answer in the model at 96 DPI
    once the window's size and position are set, matching pane_geometry_a.json."""
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module("""
Function Go() As String
    Dim w As Object, p As Object, v As Variant, s As String
    Set w = ActiveWindow: Set p = w.Panes(1)
    w.Width = 486: w.Height = 366: w.Left = 0: w.Top = 0
    s = p.VisibleRange.Address(False, False) & "|" & p.PointsToScreenPixelsX(0) & "," & p.PointsToScreenPixelsY(0)
    s = s & "|" & p.PointsToScreenPixelsX(100) & "," & p.PointsToScreenPixelsY(100)
    v = p.LargeScroll(Down:=1)
    s = s & "|" & TypeName(v) & ":" & p.ScrollRow & ":" & p.VisibleRange.Address(False, False)
    v = p.ScrollIntoView(0, 600, 10, 10, True)
    s = s & "|" & TypeName(v) & ":" & p.ScrollRow & "," & p.ScrollColumn
    Go = s
End Function
""", name='P')
    assert app.run('P.Go') == 'A1:J10|32,238|165,371|Empty:10:A10:J19|Empty:31,1'


@pytest.mark.parametrize('statement, number', [('v = p.PointsToScreenPixelsX("a")', 13),
                                               ('v = p.PointsToScreenPixelsX()', 450),
                                               ('v = p.ScrollIntoView("a", 0, 1, 1)', 13),
                                               ('v = p.ScrollIntoView(0, 0, 1)', 450)])
def test_their_argument_errors_are_excel_s(statement: str, number: int) -> None:
    """As the case 'one pane pixels fractions' and 'one pane bad arguments' answered."""
    with pytest.raises(VBARuntimeError) as raised:
        _run(statement)
    assert raised.value.number == number
