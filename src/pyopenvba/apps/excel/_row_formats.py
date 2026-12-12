"""Formats a whole row, a whole column or the whole sheet carries.

Besides each cell's own format, Excel keeps one for a row (the row
element's ``s`` with ``customFormat``) and one for a column (the col
element's ``style``). A position with no cell shows its row's format if
the row has one, else its column's, else the default. Every rule here
was measured in live Excel (scripts/measure_row_formats.py):

- Formatting a range that spans every column formats its rows, one that
  spans every row its columns, and one that spans both every column.
  Each cell in them changes from its own format, and the row or column
  format from its own, or from the sheet's where it had none: the sheet's
  format is whatever column XFD has.
- A position whose row or column format would no longer show what the
  change made of it gets a cell of its own: a formatted row across a
  formatted column, in either order. A cell with nothing in it goes the
  moment its format is the one its row or column would give it.
- ClearFormats takes the row's or column's format away and puts every
  cell in it back to the default, giving one to each position that would
  otherwise show a column's or row's format. Clearing whole rows across
  three formatted columns or more gives each row a format of the default
  instead, and rows cleared to the sheet's last row take the columns'
  formats away, the rows above keeping them by row formats or cells
  (scripts/measure_clear_rows_formats.py).
- Borders on whole rows go on the row format, except that the left edge
  goes on the cells of column A and the right edge only marks the format
  as setting borders; on whole columns the top and bottom edges only mark
  it, bar the cells already in row 1, and on the whole sheet every edge
  only marks it.
"""

from __future__ import annotations

import contextlib
import functools
from collections.abc import Callable, Generator, Iterable
from dataclasses import replace
from typing import TYPE_CHECKING, Any, TypeVar, cast

from pyopenvba._a1 import MAX_COLUMNS, MAX_ROWS, Area
from pyopenvba.apps.excel import _styles as S
from pyopenvba.exceptions import VBAUnsupportedError
from pyopenvba.interpreter._values import EMPTY

if TYPE_CHECKING:
    from pyopenvba.apps.excel._model import Cell, Worksheet

Change = Callable[[S.Style], S.Style]


def whole(area: Area) -> str:
    """"sheet", "rows" or "columns" for a range spanning every column, every row or both; else ""."""
    rows = area.left == 1 and area.right == MAX_COLUMNS
    columns = area.top == 1 and area.bottom == MAX_ROWS
    return "sheet" if rows and columns else "rows" if rows else "columns" if columns else ""


def sheet_format(sheet: Worksheet) -> S.Style:
    """The format a row takes a change from when it has none of its own: the sheet's, which is column XFD's once a
    format went on more than half the columns to it or on the whole sheet, or the one XFD had when the file was opened
    (see SheetDimensions.formatted_columns)."""
    dims, default = sheet.dims, sheet.book.stylesheet.default
    if dims.wide_left is not None:
        return dims.wide_format() or default
    if dims.opened and dims.opened_base is not None:
        return dims.opened_base
    return default


def _cells_by_row(sheet: Worksheet, top: int, bottom: int) -> dict[int, dict[int, Cell]]:
    found: dict[int, dict[int, Cell]] = {}
    for (row, column), cell in sheet.cells_.items():
        if top <= row <= bottom:
            found.setdefault(row, {})[column] = cell
    return found


def _cells_by_column(sheet: Worksheet, left: int, right: int) -> dict[int, dict[int, Cell]]:
    found: dict[int, dict[int, Cell]] = {}
    for (row, column), cell in sheet.cells_.items():
        if left <= column <= right:
            found.setdefault(column, {})[row] = cell
    return found


def shared(change: Change) -> Change:
    """The change, made once for each format object it meets.

    The columns a macro formats together, or the cells one row format
    gave, go on sharing one format object, which keeps comparing them
    cheap.
    """
    made: dict[int, tuple[S.Style, S.Style]] = {}

    def changed(style: S.Style) -> S.Style:
        found = made.get(id(style))
        if found is None or found[0] is not style:
            found = made[id(style)] = (style, change(style))
        return found[1]

    return changed


def _put(sheet: Worksheet, row: int, column: int, style: S.Style) -> None:
    """A cell of its own for a position, in a format."""
    from pyopenvba.apps.excel._model import Cell

    default = sheet.book.stylesheet.default
    sheet.cells_[(row, column)] = Cell(style=None if style == default else style)
    sheet.book.stylesheet.meet(style)


def _restyle_cell(sheet: Worksheet, row: int, column: int, cell: Cell, style: S.Style) -> None:
    cell.style, cell.xf = (None if style == sheet.book.stylesheet.default else style), -1
    sheet.book.stylesheet.meet(cell.style)


def _set_row(sheet: Worksheet, row: int, style: S.Style | None) -> None:
    dims = sheet.dims
    record = dims.rows.get(row)
    if record is None and style is None:
        return
    record = dims.touch_row(row)
    record.style, record.xf = style, -1
    sheet.book.stylesheet.meet(style)
    dims.fonts_changed(row)
    dims.settle_row(row)


def _set_column(sheet: Worksheet, column: int, style: S.Style | None) -> None:
    dims = sheet.dims
    record = dims.columns.get(column)
    if record is None and style is None:
        return
    record = dims.touch_column(column)
    if dims.wide_left is not None and column >= dims.wide_left and not dims.widening:
        # A column formatted apart after a format went on more than half the columns (see formatted_columns).
        dims.since_wide.add(column)
    record.style, record.xf = (None if style == sheet.book.stylesheet.default else style), -1
    sheet.book.stylesheet.meet(record.style)
    dims.settle_column(column)


# --- formatting ------------------------------------------------------------------------------


def keep_shown(sheet: Worksheet, area: Area, *, vertical: bool, delete: bool) -> None:
    """Before cells shift: a position with no cell of its own whose inherited format differs from the one where it lands
    gets a cell in its format, so the format moves along with the cells."""
    dims = sheet.dims
    lines = dims.rows if vertical else dims.columns
    styled = [line for line, record in lines.items() if record.style is not None]
    if not styled:
        return
    start, count = (area.top, area.rows) if vertical else (area.left, area.columns)
    if delete:
        start += count
    step = -count if delete else count
    across = range(area.left, area.right + 1) if vertical else range(area.top, area.bottom + 1)
    limit = MAX_ROWS if vertical else MAX_COLUMNS
    sources = {line for one in styled for line in (one, one - step) if start <= line <= limit and 1 <= line + step <= limit}
    for line in sorted(sources):
        for other in across:
            row, column = (line, other) if vertical else (other, line)
            to_row, to_column = (line + step, other) if vertical else (other, line + step)
            if (row, column) in sheet.cells_:
                continue
            shown = sheet.inherited_style(row, column)
            if shown != sheet.inherited_style(to_row, to_column):
                cell = sheet.cell(row, column, create=True)
                assert cell is not None
                cell.style = shown


_Formatter = TypeVar("_Formatter", bound=Callable[..., None])


@contextlib.contextmanager
def one_statement(sheet: Worksheet) -> Generator[None, None, None]:
    """One change a macro makes: the cells standing before it are the ones Excel has (see Worksheet.unread_dropped).
    Nested calls keep the outermost snapshot."""
    if sheet.statement_cells is not None:
        yield
        return
    sheet.statement_cells = frozenset(sheet.cells_)
    try:
        yield
    finally:
        sheet.statement_cells = None


def _formats_whole(function: _Formatter) -> _Formatter:
    """Mark the sheet as taking a format on whole rows, columns or itself while the function runs, so the cells it leaves
    saying nothing are remembered until UsedRange is read (see Worksheet.unread_dropped)."""
    @functools.wraps(function)
    def run(sheet: Worksheet, *args: Any, **kwargs: Any) -> None:
        with one_statement(sheet):
            sheet.formatting_whole += 1
            try:
                function(sheet, *args, **kwargs)
            finally:
                sheet.formatting_whole -= 1
    return cast("_Formatter", run)


@_formats_whole
def format_rows(sheet: Worksheet, top: int, bottom: int, change: Change, *, crossings: bool = True) -> None:
    """Whole rows formatted: each row's format and each of its cells change from what they show; with crossings False,
    the places where a formatted column crosses a row with no format of its own keep what they show."""
    change = shared(change)
    default = sheet.book.stylesheet.default
    base = sheet_format(sheet)
    # Where a row with no format of its own shows something besides the sheet's format.
    apart = sheet.dims.formatted_columns() if crossings else []
    cells = _cells_by_row(sheet, top, bottom)
    for row in range(top, bottom + 1):
        mine = cells.get(row, {})
        record = sheet.dims.rows.get(row)
        old = record.style if record is not None else None
        new = change(old if old is not None else base)
        if old is None:
            shown_by_row = new if new != base else None
            for column in apart:
                if column in mine:
                    continue
                shown = sheet.dims.column_style(column) or default
                wanted = change(shown)
                if wanted != (shown_by_row if shown_by_row is not None else shown):
                    _put(sheet, row, column, wanted)
            if shown_by_row is not None:
                _set_row(sheet, row, new)
        else:
            _set_row(sheet, row, new)
        for column, cell in mine.items():
            _restyle_cell(sheet, row, column, cell, change(cell.style or default))
            sheet.settle(row, column)
        sheet.dims.fonts_changed(row)


@_formats_whole
def format_columns(sheet: Worksheet, left: int, right: int, change: Change, *, crossings: bool = True) -> None:
    """Whole columns formatted: a formatted row across one keeps its format there only in a cell; with crossings False,
    those places keep what they show."""
    change = shared(change)
    default = sheet.book.stylesheet.default
    styled_rows = [(row, record.style) for row, record in sheet.dims.rows.items() if record.style is not None] if crossings else []
    cells = _cells_by_column(sheet, left, right)
    dims = sheet.dims
    wide = right == MAX_COLUMNS and right - left + 1 > MAX_COLUMNS // 2
    if wide:
        dims.went_wide(left)
    for column in range(left, right + 1):
        mine = cells.get(column, {})
        for row, style in styled_rows if not wide else []:
            if row not in mine and change(style) != style:
                _put(sheet, row, column, change(style))
        _set_column(sheet, column, change(sheet.dims.column_style(column) or default))
        for row, cell in mine.items():
            _restyle_cell(sheet, row, column, cell, change(cell.style or default))
            sheet.settle(row, column)
            sheet.dims.fonts_changed(row)
    if wide:
        # Across more than half the columns Excel formats the whole sheet, rows with formats of their own too, and gives
        # the columns before the set back what those rows showed there, as cells (tests/fixtures/used_range.json).
        for row, style in styled_rows:
            _set_row(sheet, row, change(style))
            for column in range(1, left):
                if (row, column) not in sheet.cells_ and change(style) != style:
                    _put(sheet, row, column, style)
    dims.widening = False
    sheet.dims.column_fonts_changed()


@_formats_whole
def format_sheet(sheet: Worksheet, change: Change) -> None:
    """The whole sheet formatted: every column, every formatted row and every cell."""
    change = shared(change)
    default = sheet.book.stylesheet.default
    sheet.dims.went_wide(1)
    for column in range(1, MAX_COLUMNS + 1):
        _set_column(sheet, column, change(sheet.dims.column_style(column) or default))
    sheet.dims.widening = False
    for row, record in list(sheet.dims.rows.items()):
        if record.style is not None:
            _set_row(sheet, row, change(record.style))
    for (row, column), cell in list(sheet.cells_.items()):
        _restyle_cell(sheet, row, column, cell, change(cell.style or default))
        sheet.settle(row, column)
        sheet.dims.fonts_changed(row)
    sheet.dims.column_fonts_changed()


def down_past_half(area: Area) -> bool:
    """More than half the sheet's rows, down to its last, short of row 1."""
    return area.bottom == MAX_ROWS and 1 < area.top and area.rows > MAX_ROWS // 2


def format_down(sheet: Worksheet, area: Area, change: Change, *, allow_wide: bool = False) -> bool:
    """A format on more than half the sheet's rows down to its last one, short of row 1: Excel formats the columns the
    area spans, whole, and gives the rows above back what they showed. False for any other area.

    Whole rows give every row above with no format of its own one of the sheet's, with cells where a formatted column
    crossed it. A block of columns does that too, unless something stands in the rows it formats short of the last, the
    sheet's used rows run from above it into it (not out to column XFD, for more than one column), or, for one column, a
    cell or a column format stands in that column above it: then each position above it in its columns gets a cell
    instead (tests/fixtures/rows_side.json, rows_side_blocks.json and rows_side_pairs.json)."""
    if not down_past_half(area):
        return False
    dims = sheet.dims
    if not allow_wide and (dims.wide_left is not None or dims.opened_base is not None):
        raise VBAUnsupportedError("formatting more than half the sheet's rows down to its last row, on a sheet whose "
                                  "columns were formatted wide, is not implemented")
    if area.left == 1 and area.right == MAX_COLUMNS:
        _format_rows_down(sheet, area.top, change)
    else:
        _format_block_down(sheet, area, change)
    sheet.touched()
    return True


def _rows_above_plain(sheet: Worksheet, top: int, base: S.Style, columns: dict[int, S.Style]) -> None:
    """Each row above top with no format of its own takes the sheet's, and a formatted column it crosses keeps showing
    there through a cell."""
    dims = sheet.dims
    crossing = {column: style for column, style in columns.items() if style != base}
    for row in range(1, top):
        record = dims.rows.get(row)
        if record is not None and record.style is not None:
            continue
        _set_row(sheet, row, base)
        for column, style in crossing.items():
            if (row, column) not in sheet.cells_:
                _put(sheet, row, column, style)


def _column_styles(sheet: Worksheet) -> dict[int, S.Style]:
    return {column: record.style for column, record in sheet.dims.columns.items() if record.style is not None}


@_formats_whole
def _format_rows_down(sheet: Worksheet, top: int, change: Change) -> None:
    change = shared(change)
    default = sheet.book.stylesheet.default
    base = sheet_format(sheet)
    columns = _column_styles(sheet)
    dims = sheet.dims
    dims.went_wide(1)
    for column in range(1, MAX_COLUMNS + 1):
        _set_column(sheet, column, change(dims.column_style(column) or default))
    dims.widening = False
    new_base = change(base)
    for row, record in list(dims.rows.items()):
        if row >= top and record.style is not None:
            updated = change(record.style)
            _set_row(sheet, row, None if updated == new_base else updated)
    for (row, column), cell in list(sheet.cells_.items()):
        if row >= top:
            _restyle_cell(sheet, row, column, cell, change(cell.style or default))
            sheet.settle(row, column)
            dims.fonts_changed(row)
    _rows_above_plain(sheet, top, base, columns)
    dims.column_fonts_changed()


def _block_takes_cells(sheet: Worksheet, area: Area, change: Change) -> bool:
    """Whether a block's rows above come back as cells rather than row formats (see format_down).

    Cells, when Excel holds a cell or a formatted row (past one column, one the change alters) from the block's top
    down short of the last row, counting the cells it keeps until UsedRange is read (Worksheet.unread_dropped and
    unread_made), here and in the used block, and not an empty one of the block the change leaves with its column's
    new format; when the used block starts above the top and reaches it; or when the cells above the top and the formatted columns stand on both sides of the
    block's columns, short of the last column. A one-column block over a formatted column takes cells too
    (tests/fixtures/rows_side_blocks.json, rows_side_probes.json, rows_side_round_*.json). One measured mix still
    differs, with a format on the last row (rows_side_round_66105.json #27).
    """
    top, left, right = area.top, area.left, area.right
    default = sheet.book.stylesheet.default
    dims = sheet.dims
    if any(top <= row < MAX_ROWS and (left == right or change(record.style) != record.style)
           for row, record in dims.rows.items() if record.style is not None):
        return True
    kept = (set(sheet.unread_dropped) | sheet.unread_made) - set(sheet.cells_)
    held = set(kept)
    for (row, column), cell in sheet.cells_.items():
        if (top <= row < MAX_ROWS and left <= column <= right and cell.value is EMPTY and not cell.formula
                and not cell.html_id and not cell.ignored_errors
                and change(cell.style or default) == change(dims.column_style(column) or default)):
            continue
        held.add((row, column))
    if any(top <= row < MAX_ROWS for row, _ in held):
        return True
    bounds = sheet.used_bounds(kept)
    if bounds is not None:
        first, first_column, last, last_column = bounds
        last_row = dims.rows.get(MAX_ROWS)
        has_last_row = last == MAX_ROWS and last_row is not None and last_row.style is not None
        above = any(row < top and record.style is not None for row, record in dims.rows.items())
        inside_last_row = has_last_row and not above and left <= first_column and last_column <= right
        if first < top <= last and (left == right or (has_last_row and not inside_last_row)
                                    or (last_column < MAX_COLUMNS and not inside_last_row)):
            return True
    columns = [column for row, column in held if row < top] + dims.formatted_columns()
    if columns and min(columns) <= left and any(right <= column < MAX_COLUMNS for column in columns):
        return True
    return left == right and dims.column_style(left) is not None


@_formats_whole
def _format_block_down(sheet: Worksheet, area: Area, change: Change) -> None:
    top, left, right = area.top, area.left, area.right
    change = shared(change)
    default = sheet.book.stylesheet.default
    dims = sheet.dims
    base = sheet_format(sheet)
    columns = _column_styles(sheet)
    cells = _block_takes_cells(sheet, area, change)
    above = {row for row, record in dims.rows.items() if record.style is not None and row < top}
    if cells and (top - 1 - len(above)) * area.columns > 1048576:
        raise VBAUnsupportedError("formatting more than 1,048,576 cells at once, short of whole rows or columns, is "
                                  "not implemented")
    shown_above = ({(row, column): sheet.style_at(row, column) for row in range(1, top) if row not in above
                    for column in range(left, right + 1)} if cells else {})
    styled_rows = [(row, record.style) for row, record in dims.rows.items() if record.style is not None and row >= top]
    by_column = _cells_by_column(sheet, left, right)
    for column in range(left, right + 1):
        mine = by_column.get(column, {})
        for row, style in styled_rows:
            if row not in mine and change(style) != style:
                _put(sheet, row, column, change(style))
        _set_column(sheet, column, change(dims.column_style(column) or default))
        for row, cell in mine.items():
            if row >= top:
                _restyle_cell(sheet, row, column, cell, change(cell.style or default))
                sheet.settle(row, column)
                dims.fonts_changed(row)
    if cells:
        for (row, column), style in shown_above.items():
            if (row, column) not in sheet.cells_:
                _put(sheet, row, column, style)
    else:
        crossing = {column: style for column, style in columns.items() if style != base}
        last_row = dims.rows.get(MAX_ROWS)
        has_last_row = last_row is not None and last_row.style is not None
        if has_last_row and not crossing:
            for row in range(1, top):
                record = dims.rows.get(row)
                if record is not None and record.style is not None:
                    continue
                if any((row, column) in sheet.cells_ and sheet.cells_[(row, column)].style is not None
                       for column in range(left, right + 1)):
                    for column in range(left, right + 1):
                        if (row, column) not in sheet.cells_:
                            _put(sheet, row, column, base)
                else:
                    _set_row(sheet, row, base)
        else:
            _rows_above_plain(sheet, top, base, columns)
    for column in range(left, right + 1):
        for row in list(by_column.get(column, {})):
            if row < top:
                sheet.settle(row, column)
    dims.column_fonts_changed()


def format_area(sheet: Worksheet, area: Area, change: Change) -> bool:
    """Format an area that spans whole rows, whole columns or the sheet; False for any other."""
    kind = whole(area)
    if kind == "sheet":
        format_sheet(sheet, change)
    elif kind == "rows":
        format_rows(sheet, area.top, area.bottom, change)
    elif kind == "columns":
        format_columns(sheet, area.left, area.right, change)
    else:
        return False
    sheet.touched()
    return True


# --- clearing ----------------------------------------------------------------------------------


def clear_area(sheet: Worksheet, area: Area) -> bool:
    """ClearFormats on whole rows, whole columns or the sheet; False for any other area."""
    kind = whole(area)
    if not kind:
        return False
    default = sheet.book.stylesheet.default
    if kind == "sheet":
        for column in list(sheet.dims.columns):
            _set_column(sheet, column, None)
        for row in list(sheet.dims.rows):
            _set_row(sheet, row, None)
        sheet.dims.column_fonts_changed()
    elif kind == "rows":
        styled = {column: record.style for column, record in sheet.dims.columns.items() if record.style is not None}
        if area.bottom == MAX_ROWS and styled:
            _lift_column_formats(sheet, area.top, styled)
            styled = {}
        cells = _cells_by_row(sheet, area.top, area.bottom)
        # Three formatted columns or more give each row a format of the default; fewer, a cell at each
        # (tests/fixtures/clear_rows_formats.json).
        by_row = len(styled) >= _ROWS_FROM
        rows = range(area.top, area.bottom + 1) if by_row or styled else \
            sorted(row for row in sheet.dims.rows if area.top <= row <= area.bottom)
        for row in rows:
            _set_row(sheet, row, default if by_row else None)
            for column in () if by_row else styled:
                if column not in cells.get(row, {}):
                    _put(sheet, row, column, default)
    else:
        styled_rows = [row for row, record in sheet.dims.rows.items()
                       if record.style is not None and record.style != default]
        cells = _cells_by_column(sheet, area.left, area.right)
        for column in range(area.left, area.right + 1):
            _set_column(sheet, column, None)
            for row in styled_rows:
                if row not in cells.get(column, {}):
                    _put(sheet, row, column, default)
        sheet.dims.column_fonts_changed()
    for (row, column), cell in list(sheet.cells_.items()):
        if area.contains(row, column):
            _restyle_cell(sheet, row, column, cell, default)
            sheet.settle(row, column)
            sheet.dims.fonts_changed(row)
    sheet.touched()
    return True


#: How many formatted columns make Excel clear whole rows with a row format rather than a cell at each
#: (tests/fixtures/clear_rows_formats.json: one and two make cells, three and more a row format).
_ROWS_FROM = 3


def _lift_column_formats(sheet: Worksheet, top: int, styled: dict[int, S.Style]) -> None:
    """Rows cleared to the sheet's last row take the columns' formats away: the rows above keep showing them. Where most of
    the columns share the last's format, 8,193 of 16,384, a row format shows that and a cell each of the others; else a cell
    at each formatted column. And where the first column and the last are formatted differently they are all simply gone
    (tests/fixtures/clear_rows_formats.json, tests/fixtures/value_gaps.json; where most starts, by binary search on a run
    of columns up to the last)."""
    last = styled.get(MAX_COLUMNS)
    if last is not None and styled.get(1, last) != last:
        pass
    elif last is not None and sum(style == last for style in styled.values()) > MAX_COLUMNS // 2:
        default = sheet.book.stylesheet.default
        others = {column: styled.get(column, default) for column in range(1, MAX_COLUMNS + 1) if styled.get(column) != last}
        for row in range(1, top):
            record = sheet.dims.rows.get(row)
            if record is None or record.style is None:
                _set_row(sheet, row, last)
                for column, style in others.items():
                    _put(sheet, row, column, style)
    else:
        for row in range(1, top):
            record = sheet.dims.rows.get(row)
            if record is not None and record.style is not None:
                continue
            for column, style in styled.items():
                if (row, column) not in sheet.cells_:
                    _put(sheet, row, column, style)
    for column in styled:
        _set_column(sheet, column, None)
    sheet.dims.column_fonts_changed()


# --- copying ----------------------------------------------------------------------------------------


def shown_formats(source: Worksheet, area: Area, destination: Worksheet, top: int, left: int,
                  cells: dict[tuple[int, int], Cell], *, rows_follow: bool, columns_follow: bool,
                  ) -> list[tuple[tuple[int, int], S.Style]]:
    """What the positions of a copied area without a cell showed, where the destination may show another.

    A position shows its row's format, else its column's; where the rows
    or columns go along with the copy, their formats do too. Taken before
    anything is written, since the source and the destination can overlap.
    """
    down, across = top - area.top, left - area.left
    rows: set[int] = set()
    if not rows_follow:
        rows = {row for row in range(area.top, area.bottom + 1)
                if _row_style(source, row) != _row_style(destination, row + down)} \
            if area.rows <= 4096 else _differing_rows(source, destination, area, down)
    columns: set[int] = set()
    if not columns_follow:
        columns = {column for column in range(area.left, area.right + 1)
                   if source.dims.column_style(column) != destination.dims.column_style(column + across)}
    out: list[tuple[tuple[int, int], S.Style]] = []
    for row in sorted(rows):
        out.extend(((row + down, column + across), source.inherited_style(row, column))
                   for column in range(area.left, area.right + 1)
                   if (row - area.top, column - area.left) not in cells)
    for column in sorted(columns):
        out.extend(((row + down, column + across), source.inherited_style(row, column))
                   for row in range(area.top, area.bottom + 1)
                   if row not in rows and (row - area.top, column - area.left) not in cells)
    return out


def _row_style(sheet: Worksheet, row: int) -> S.Style | None:
    record = sheet.dims.rows.get(row)
    return record.style if record is not None else None


def _differing_rows(source: Worksheet, destination: Worksheet, area: Area, down: int) -> set[int]:
    """The rows of a tall area whose format differs between the source and where it lands."""
    candidates = {row for row, record in source.dims.rows.items() if record.style is not None}
    candidates.update(row - down for row, record in destination.dims.rows.items() if record.style is not None)
    return {row for row in candidates if area.top <= row <= area.bottom
            and _row_style(source, row) != _row_style(destination, row + down)}


# --- reading --------------------------------------------------------------------------------------


def distinct_styles(sheet: Worksheet, area: Area) -> set[S.Style]:
    """Every format some position of a large area shows, without visiting each position.

    A row with a format shows it wherever it has no cell; a row without
    one shows each column's format wherever one of those columns has no
    cell in it; and a row with neither cells nor a format shows every
    column format in the area.
    """
    default = sheet.book.stylesheet.default
    top, left = area.top, area.left
    bottom, right = min(area.bottom, MAX_ROWS), min(area.right, MAX_COLUMNS)
    width = right - left + 1
    groups = sheet.dims.column_groups(left, right)
    unstyled = width - sum(groups.values())
    if unstyled:
        groups[default] = groups.get(default, 0) + unstyled
    by_row: dict[int, list[tuple[int, Cell]]] = {}
    for (row, column), cell in sheet.cells_.items():
        if top <= row <= bottom and left <= column <= right:
            by_row.setdefault(row, []).append((column, cell))
    styled_rows = {row: record.style for row, record in sheet.dims.rows.items()
                   if top <= row <= bottom and record.style is not None}
    # Kept by identity first: many rows share one format object, and a format hashes slowly.
    found: dict[int, S.Style] = {}
    for row in set(by_row) | set(styled_rows):
        cells = by_row.get(row, [])
        for _, cell in cells:
            style = cell.style or default
            found.setdefault(id(style), style)
        if len(cells) == width:
            continue
        own = styled_rows.get(row)
        if own is not None:
            found.setdefault(id(own), own)
            continue
        covered: dict[S.Style, int] = {}
        for column, _ in cells:
            shown = sheet.dims.column_style(column) or default
            covered[shown] = covered.get(shown, 0) + 1
        for style, count in groups.items():
            if count > covered.get(style, 0):
                found.setdefault(id(style), style)
    if bottom - top + 1 > len(set(by_row) | set(styled_rows)):
        for style in groups:
            found.setdefault(id(style), style)
    return set(found.values())


def sample_rows(sheet: Worksheet, top: int, bottom: int, left: int, right: int) -> list[int]:
    """Rows of a tall area that stand for all of them along a border.

    Those with cells or formats, their neighbours, and one row with neither.
    """
    special: set[int] = {row for (row, column) in sheet.cells_ if left - 1 <= column <= right + 1}
    special.update(row for row, record in sheet.dims.rows.items() if record.style is not None)
    special = {one for row in special for one in (row - 1, row, row + 1) if top <= one <= bottom}
    plain = next((row for row in range(top, bottom + 1) if row not in special), None)
    return sorted(special) + ([plain] if plain is not None else [])


def sample_columns(sheet: Worksheet, left: int, right: int, top: int, bottom: int) -> list[int]:
    """Columns of a wide area that stand for all of them along a border."""
    special: set[int] = {column for (row, column) in sheet.cells_ if top - 1 <= row <= bottom + 1}
    special.update(sheet.dims.formatted_columns())
    special = {one for column in special for one in (column - 1, column, column + 1) if left <= one <= right}
    plain = next((column for column in range(left, right + 1) if column not in special), None)
    return sorted(special) + ([plain] if plain is not None else [])


# --- borders ------------------------------------------------------------------------------------


def _sides(style: S.Style, **sides: S.Side) -> S.Style:
    return S.applying(style, "border", border=replace(style.border, **sides))


def _touch(style: S.Style) -> S.Style:
    return S.applying(style, "border")


def current_side(found: Iterable[S.Side], *, last: bool = False) -> S.Side:
    """What a border along many cells is before a change.

    The line they share; where they show different ones, the first one's, or
    the last one's for a bottom or right edge, which is where such an edge
    reads from, or a thin one if that shows none, in the automatic colour
    (tests/fixtures/border_gaps.json).
    """
    sides = list(found)
    if len(set(sides)) == 1:
        return sides[0]
    return S.Side(sides[-1 if last else 0].style or "thin", S.Color("auto"))


def edge_past_half(sheet: Worksheet, area: Area, index: int) -> bool:
    """A left or right edge set alone on more than half the sheet's columns, whole, to its last one, draws nothing while
    no cell and no column format stands in them short of the last one: True once the columns are touched as Excel touches
    them, through their own formats (tests/fixtures/used_range.json)."""
    if index not in (7, 10) or not wide_columns(area) or holds_content(sheet, area):
        return False
    format_columns(sheet, area.left, area.right, _touch)
    return True


def wide_columns(area: Area) -> bool:
    """More than half the sheet's columns, whole, to its last one, short of column A."""
    return (area.top == 1 and area.bottom == MAX_ROWS and 1 < area.left and area.right == MAX_COLUMNS
            and area.columns > MAX_COLUMNS // 2)


def holds_content(sheet: Worksheet, area: Area) -> bool:
    """Whether a cell or a column formatted apart stands in an area's columns short of the last one. After a format on
    more than half the columns, only those formatted apart since count."""
    dims = sheet.dims
    apart = (dims.since_wide if dims.wide_left is not None and dims.wide_left <= area.left
             else {column for column, record in dims.columns.items() if record.style is not None})
    return (any(area.left <= column < MAX_COLUMNS for _, column in sheet.cells_)
            or any(area.left <= column < MAX_COLUMNS for column in apart))


def refuse_wide_border(sheet: Worksheet, areas: Iterable[Area], index: int, *, alone: bool) -> None:
    """Refuse a border set on more than half the sheet's columns where Excel's lines are not yet worked out
    (tests/fixtures/border_rounds.json, rounds 16001 and 16002): a top edge on such whole columns short of
    B:XFD's shape, which Excel draws over A:XFC and not over B:XFD; and, set alone to the last column over cells or columns
    formatted apart, an inside border or a right edge, or a left edge while a cell stands in the last row or the last
    column has a format of its own. BorderAround's
    edges there are measured (tests/fixtures/used_range.json)."""
    for area in areas:
        whole_wide = area.top == 1 and area.bottom == MAX_ROWS and area.columns > MAX_COLUMNS // 2
        if whole_wide and index == 8 and area.columns < MAX_COLUMNS and not wide_columns(area):
            raise VBAUnsupportedError("a top edge on more than half the columns, short of the whole sheet, "
                                      "is not implemented")
        # A left edge there while the last column has a format of its own gives every plain row that column's lines
        # (round 16006 #72), the rows side of the whole-sheet rule.
        if alone and wide_columns(area) and index == 7 and sheet.dims.column_style(MAX_COLUMNS) is not None:
            raise VBAUnsupportedError("a left edge on more than half the columns, to a last column formatted apart, "
                                      "is not implemented")
        if not alone or not wide_columns(area) or not holds_content(sheet, area):
            continue
        if index in (10, 11, 12) or (index == 7 and any(row == MAX_ROWS for row, _ in sheet.cells_)):
            raise VBAUnsupportedError("a border set alone on more than half the columns, to the last column, over cells "
                                      "or formatted columns there, is not implemented")


def refuse_past_half(areas: Iterable[Area]) -> None:
    """Refuse a format set on more than half the sheet's rows down to its last one, short of row 1, or on more than half
    its columns to its last one short of whole columns. Excel formats the whole sheet then and gives the rest back what
    it had, each part its own; the model does that only for whole columns (tests/fixtures/used_range.json)."""
    for area in areas:
        down = area.bottom == MAX_ROWS and 1 < area.top and area.rows > MAX_ROWS // 2
        across = (area.right == MAX_COLUMNS and 1 < area.left and area.columns > MAX_COLUMNS // 2
                  and not (area.top == 1 and area.bottom == MAX_ROWS))
        if down or across:
            raise VBAUnsupportedError("formatting more than half the sheet's rows down to its last row, or more than "
                                      "half its columns to its last column short of whole columns, is not implemented")


def border_down(sheet: Worksheet, area: Area, index: int, change: Callable[[S.Side], S.Side], *,
                together: bool = False) -> bool:
    """A border set on more than half the sheet's rows down to its last one, short of row 1: Excel formats the columns
    the area spans (giving the rows above back what they showed) as for whole columns, with ``area.top`` playing the
    role of row 1 (tests/fixtures/rows_side.json, issue #661). False for any other area."""
    from pyopenvba.apps.excel._formats import change_side, effective_side, own_side, with_diagonal

    if not down_past_half(area):
        return False
    dims = sheet.dims
    if dims.opened_base is not None or (dims.wide_left is not None and not (together and index != 7)):
        raise VBAUnsupportedError("formatting more than half the sheet's rows down to its last row, on a sheet whose "
                                  "columns were formatted wide, is not implemented")
    if index in (5, 6):
        format_down(sheet, area, lambda style: S.applying(style, "border",
                                                          border=with_diagonal(style.border, index, change)),
                    allow_wide=True)
        return True
    whole_rows = area.left == 1 and area.right == MAX_COLUMNS
    rows = sample_rows(sheet, area.top, MAX_ROWS, area.left - 1, area.right + 1)
    if index == 10 and area.right == MAX_COLUMNS and area.columns > MAX_COLUMNS // 2:
        format_down(sheet, area, _touch, allow_wide=True)
    elif index in (7, 10):
        format_down(sheet, area, _touch, allow_wide=True)
        column = area.left if index == 7 else area.right
        name, opposite, beyond = ("left", "right", column - 1) if index == 7 else ("right", "left", column + 1)
        new = change(current_side((effective_side(sheet, row, column, name) for row in rows), last=index == 10))
        format_down(sheet, Area(area.top, column, MAX_ROWS, column), lambda style: _sides(style, **{name: new}),
                    allow_wide=True)
        if 1 <= beyond <= MAX_COLUMNS and not together:
            col_style = dims.column_style(beyond)
            has_beyond = (col_style is not None and bool(getattr(col_style.border, opposite).style)) or any(
                c == beyond and r >= area.top and bool(getattr((cell.style or sheet.book.stylesheet.default).border, opposite).style)
                for (r, c), cell in sheet.cells_.items())
            if has_beyond:
                format_down(sheet, Area(area.top, beyond, MAX_ROWS, beyond),
                            lambda style: _sides(style, **{opposite: S.NO_SIDE})
                            if getattr(style.border, opposite).style and getattr(style.border, opposite) != new else style,
                            allow_wide=True)
    elif index == 11:
        if area.left == area.right:
            format_down(sheet, area, _touch, allow_wide=True)
        elif area.right == MAX_COLUMNS and area.columns > MAX_COLUMNS // 2:
            new = change(_current_pair(sheet, [(row, area.left, row, area.left + 1) for row in rows], "right", "left"))
            format_down(sheet, area, lambda style: _sides(style, left=new, right=new), allow_wide=True)
        else:
            new = change(_current_pair(sheet, [(row, area.left, row, area.left + 1) for row in rows], "right", "left"))
            format_down(sheet, area, _touch, allow_wide=True)
            for column in range(area.left, area.right):
                format_down(sheet, Area(area.top, column, MAX_ROWS, column),
                            lambda style: _sides(style, right=new), allow_wide=True)  # noqa: B023
                format_down(sheet, Area(area.top, column + 1, MAX_ROWS, column + 1),
                            lambda style: _sides(style, left=new), allow_wide=True)  # noqa: B023
    elif index == 12:
        cols = (sample_columns(sheet, 1, MAX_COLUMNS, area.top - 1, MAX_ROWS) if whole_rows
                else list(range(area.left, area.right + 1)))
        pairs = [(row, column, row + 1, column) for column in cols for row in rows if row < MAX_ROWS]
        new = change(_column_side(sheet, area.left, "bottom") if together
                     else _current_pair(sheet, pairs, "bottom", "top"))
        top_record = dims.rows.get(area.top)
        along = (top_record is not None and top_record.style is not None) or any(row == area.top for row, _ in sheet.cells_)
        kept_row_top = ((top_record.style.border.top if top_record is not None and top_record.style is not None
                         else S.NO_SIDE) if whole_rows and along and not together else None)
        kept = ({column: own_side(sheet, area.top, column, "top") for column in range(area.left, area.right + 1)}
                if along and not together and not whole_rows else {})
        format_down(sheet, area, lambda style: _sides(style, top=new, bottom=new), allow_wide=True)
        if kept_row_top is not None:
            format_rows(sheet, area.top, area.top, lambda style: _sides(style, top=kept_row_top))
        for column, side in kept.items():
            change_side(sheet, area.top, column, 8, lambda _: side, clear_neighbour=False)  # noqa: B023
    else:
        edge_row = area.top if index == 8 else MAX_ROWS
        record = dims.rows.get(edge_row)
        along = (record is not None and record.style is not None) or any(row == edge_row for row, _ in sheet.cells_)
        format_down(sheet, area, _touch, allow_wide=True)
        if along and index == 8:
            if whole_rows:
                cols = sample_columns(sheet, 1, MAX_COLUMNS, area.top - 1, area.top + 1)
                new = change(current_side(own_side(sheet, edge_row, column, "top") for column in cols))
                format_rows(sheet, edge_row, edge_row, lambda style: _sides(style, top=new))
            else:
                new = change(current_side(own_side(sheet, edge_row, column, "top")
                                          for column in range(area.left, area.right + 1)))
                for column in range(area.left, area.right + 1):
                    change_side(sheet, edge_row, column, index, lambda _: new)  # noqa: B023
        elif index == 9:
            _past_the_edge(sheet, 9, area.left, area.right, records=whole_rows)
    sheet.touched()
    return True


def border_area(sheet: Worksheet, area: Area, index: int, change: Callable[[S.Side], S.Side], *,
                together: bool = False) -> bool:
    """A border set on whole rows, whole columns or the sheet; False for any other area. On more than half the columns
    to the last one, every column the border reaches is part of that one format, none of them formatted apart
    (tests/fixtures/used_range.json)."""
    wide = whole(area) == "columns" and area.right == MAX_COLUMNS and area.columns > MAX_COLUMNS // 2
    done = _border_area(sheet, area, index, change, together=together)
    if wide and sheet.dims.wide_left == area.left:
        sheet.dims.since_wide -= set(range(area.left, MAX_COLUMNS + 1)) - sheet.dims.own_before_wide
    return done


def _column_side(sheet: Worksheet, column: int, name: str) -> S.Side:
    """Where the Borders collection's inside line on whole columns starts from: the column's own format, whatever its
    cells hold (probe 24)."""
    style = sheet.dims.column_style(column)
    return getattr(style.border, name) if style is not None else S.NO_SIDE


def _past_the_edge(sheet: Worksheet, index: int, first: int, last: int, *, records: bool) -> None:
    """A bottom edge reaching the last row, or a right edge the last column, draws nothing there, and takes away the
    bottom or right line a cell there has of its own, from column or row first to last, unless the cell also has a top or
    left line, which keeps both as they were. A cell left with nothing goes. With records, the last row's or column's own
    format is treated the same, and stops counting toward UsedRange once it equals the sheet's
    (tests/fixtures/used_range.json, probes 24 and 25)."""
    name, facing = ("bottom", "top") if index == 9 else ("right", "left")

    def loses(style: S.Style) -> bool:
        return bool(getattr(style.border, name).style) and not getattr(style.border, facing).style

    on_edge = [place for place in sheet.cells_
               if (place[0] == MAX_ROWS and first <= place[1] <= last if index == 9
                   else place[1] == MAX_COLUMNS and first <= place[0] <= last)]
    default = sheet.book.stylesheet.default
    for row, column in on_edge:
        cell = sheet.cells_[(row, column)]
        style = cell.style or default
        if loses(style):
            _restyle_cell(sheet, row, column, cell, _sides(style, **{name: S.NO_SIDE}))
            sheet.settle(row, column)
    if index == 9 and not records:
        # Whole columns across a last row that has the line of its own: each column's cell there keeps the row's format
        # without it, and the row keeps its own (probes 24 and 25).
        record = sheet.dims.rows.get(MAX_ROWS)
        if record is not None and record.style is not None and loses(record.style):
            plain = _sides(record.style, bottom=S.NO_SIDE)
            for column in range(first, last + 1):
                if (MAX_ROWS, column) not in sheet.cells_:
                    _put(sheet, MAX_ROWS, column, plain)
    if not records:
        return
    if index == 9:
        record = sheet.dims.rows.get(MAX_ROWS)
        if record is not None and record.style is not None and loses(record.style):
            plain = _sides(record.style, bottom=S.NO_SIDE)
            _set_row(sheet, MAX_ROWS, None if plain == sheet_format(sheet) else plain)
    else:
        style = sheet.dims.column_style(MAX_COLUMNS)
        if style is not None and loses(style):
            _set_column(sheet, MAX_COLUMNS, _sides(style, right=S.NO_SIDE))


def _border_area(sheet: Worksheet, area: Area, index: int, change: Callable[[S.Side], S.Side], *,
                 together: bool = False) -> bool:
    """A border set on whole rows, whole columns or the sheet; False for any other area.

    An edge set alone clears the side facing it beyond, unless that side already has the line the edge now has: a bottom
    or right edge only on that row's or column's own format and its cells, not where a formatted column or row crosses
    it (tests/fixtures/used_range.json). Set together, as the Borders collection and
    BorderAround set them, edges leave every side beyond alone, and the stronger line shows
    (tests/fixtures/border_neighbours.json)."""
    from pyopenvba.apps.excel._formats import change_side, effective_side, own_side, with_diagonal

    kind = whole(area)
    if not kind:
        return False
    if index in (5, 6):
        format_area(sheet, area, lambda style: S.applying(style, "border",
                                                          border=with_diagonal(style.border, index, change)))
        return True
    # A border along whole rows or columns gives each of them the border part, which then counts toward UsedRange; a
    # right edge along whole rows gives it only to their cells in the last column (tests/fixtures/used_range.json,
    # tests/fixtures/border_gaps.json).
    if kind == "rows" and index == 10:
        for row in range(area.top, area.bottom + 1):
            sheet.restyle(row, MAX_COLUMNS, _touch(sheet.style_at(row, MAX_COLUMNS)))
    elif kind == "rows":
        format_rows(sheet, area.top, area.bottom, _touch)
    elif kind == "columns":
        format_columns(sheet, area.left, area.right, _touch)
    if kind == "rows":
        columns = sample_columns(sheet, 1, MAX_COLUMNS, area.top - 1, area.bottom + 1)
        if index in (8, 9):
            row = area.top if index == 8 else area.bottom
            name, opposite, beyond = ("top", "bottom", row - 1) if index == 8 else ("bottom", "top", row + 1)
            new = change(current_side((effective_side(sheet, row, column, name) for column in columns), last=index == 9))
            format_rows(sheet, row, row, lambda style: _sides(style, **{name: new}))
            if 1 <= beyond <= MAX_ROWS and not together:
                format_rows(sheet, beyond, beyond, lambda style: _sides(style, **{opposite: S.NO_SIDE})
                            if getattr(style.border, opposite).style and getattr(style.border, opposite) != new else style,
                            crossings=index == 8)
        elif index == 12:
            for row in range(area.top, area.bottom):
                new = change(_current_pair(sheet, [(row, column, row + 1, column) for column in columns],
                                           "bottom", "top"))
                format_rows(sheet, row, row, lambda style: _sides(style, bottom=new))  # noqa: B023
                format_rows(sheet, row + 1, row + 1, lambda style: _sides(style, top=new))  # noqa: B023
        elif index == 11:
            pairs = [(row, column, row, column + 1) for row in range(area.top, area.bottom + 1)
                     for column in columns if column < MAX_COLUMNS]
            new = change(_current_pair(sheet, pairs, "right", "left"))
            # A cell in the first column keeps what it has on its left (tests/fixtures/border_gaps.json). Where another
            # column has a format and the first has none, that holds only in the blocks of 16 rows with a cell in the
            # first column (tests/fixtures/border_neighbours.json).
            # Set with the Borders collection, the first column takes the line too (tests/fixtures/used_range.json).
            kept = {row: own_side(sheet, row, 1, "left") for row in _first_column_rows(sheet, area.top, area.bottom)} \
                if _along_first_column(sheet) and not together else {}
            format_rows(sheet, area.top, area.bottom, lambda style: _sides(style, left=new, right=new))
            for row, side in kept.items():
                change_side(sheet, row, 1, 7, lambda _: side, clear_neighbour=False)  # noqa: B023
        else:
            format_rows(sheet, area.top, area.bottom, _touch)
            if index == 7:
                # A colour on the left edge of the sheet shows only with something in the first column; a line or a weight
                # always does (tests/fixtures/border_gaps.json).
                if area.top == MAX_ROWS and _along_first_column(sheet) and not changes_line(change):
                    # On the last row, with something in the first column, a colour alone gives every cell the left line,
                    # each cell's right showing its neighbour's (probe 29).
                    new = change(current_side([effective_side(sheet, MAX_ROWS, 1, "left")]))
                    format_rows(sheet, MAX_ROWS, MAX_ROWS, lambda style: _sides(style, left=new))
                elif _along_first_column(sheet) or changes_line(change):
                    new = change(current_side(effective_side(sheet, row, 1, "left") for row in range(area.top, area.bottom + 1)))
                    for row in range(area.top, area.bottom + 1):
                        change_side(sheet, row, 1, 7, lambda _: new)  # noqa: B023
            else:
                # Past the last column nothing shows (tests/fixtures/border_gaps.json).
                _past_the_edge(sheet, 10, area.top, area.bottom, records=False)
    elif kind == "columns":
        rows = sample_rows(sheet, 1, MAX_ROWS, area.left - 1, area.right + 1)
        if index == 10 and area.right == MAX_COLUMNS and area.columns > MAX_COLUMNS // 2:
            # Across more than half the columns to the last one, Excel stores no right edge on the last column
            # (tests/fixtures/used_range.json).
            pass
        elif index in (7, 10):
            column = area.left if index == 7 else area.right
            name, opposite, beyond = ("left", "right", column - 1) if index == 7 else ("right", "left", column + 1)
            new = change(current_side((effective_side(sheet, row, column, name) for row in rows), last=index == 10))
            format_columns(sheet, column, column, lambda style: _sides(style, **{name: new}))
            if 1 <= beyond <= MAX_COLUMNS and not together:
                format_columns(sheet, beyond, beyond, lambda style: _sides(style, **{opposite: S.NO_SIDE})
                               if getattr(style.border, opposite).style and getattr(style.border, opposite) != new else style,
                               crossings=index == 7)
        elif index == 11 and area.right == MAX_COLUMNS and area.columns > MAX_COLUMNS // 2:
            # Across more than half the columns to the last one, every column takes the line on both sides, the first
            # and the last too, as on the whole sheet (tests/fixtures/used_range.json).
            new = change(_current_pair(sheet, [(row, area.left, row, area.left + 1) for row in rows], "right", "left"))
            format_columns(sheet, area.left, area.right, lambda style: _sides(style, left=new, right=new))
        elif index == 11:
            # One line, from the first pair of columns, goes between every pair, whatever the others held (probe 26).
            new = change(_current_pair(sheet, [(row, area.left, row, area.left + 1) for row in rows], "right", "left"))
            for column in range(area.left, area.right):
                format_columns(sheet, column, column, lambda style: _sides(style, right=new))  # noqa: B023
                format_columns(sheet, column + 1, column + 1, lambda style: _sides(style, left=new))  # noqa: B023
        elif index == 12:
            pairs = [(row, column, row + 1, column) for column in range(area.left, area.right + 1)
                     for row in rows if row < MAX_ROWS]
            # Set with the Borders collection, the line starts from the column's own format, whatever its cells hold
            # (probe 24).
            new = change(_column_side(sheet, area.left, "bottom") if together
                         else _current_pair(sheet, pairs, "bottom", "top"))
            # What stands in the first row keeps what it has above it (tests/fixtures/border_gaps.json).
            # Set with the Borders collection, the first row takes the line too (tests/fixtures/border_rounds.json).
            kept = {column: own_side(sheet, 1, column, "top") for column in range(area.left, area.right + 1)} \
                if _along_first_row(sheet) and not together else {}
            format_columns(sheet, area.left, area.right, lambda style: _sides(style, top=new, bottom=new))
            for column, side in kept.items():
                change_side(sheet, 1, column, 8, lambda _: side, clear_neighbour=False)  # noqa: B023
        else:
            edge_row = 1 if index == 8 else MAX_ROWS
            record = sheet.dims.rows.get(edge_row)
            along = (record is not None and record.style is not None) or any(row == edge_row for row, _ in sheet.cells_)
            format_columns(sheet, area.left, area.right, _touch)
            if along and index == 8:
                # A cell or a format along that row brings the border to every column's cell there
                # (tests/fixtures/border_gaps.json).
                new = change(current_side(own_side(sheet, edge_row, column, "top") for column in range(area.left, area.right + 1)))
                for column in range(area.left, area.right + 1):
                    change_side(sheet, edge_row, column, index, lambda _: new)  # noqa: B023
            elif index == 9:
                # Past the last row nothing shows (tests/fixtures/border_gaps.json).
                _past_the_edge(sheet, 9, area.left, area.right, records=False)
    else:
        if index in (7, 8, 9, 10):
            along = any(_on_edge(index, row, column) for row, column in sheet.cells_)
            format_sheet(sheet, _touch)
            if along and index == 7:
                # With a cell along it the first column takes the sheet's left edge, and the first row its top. Past the last
                # column or row nothing shows (tests/fixtures/border_gaps.json).
                new = change(current_side(effective_side(sheet, row, 1, "left") for row in sample_rows(sheet, 1, MAX_ROWS, 0, 2)))
                format_columns(sheet, 1, 1, lambda style: _sides(style, left=new))
            elif along and index == 8:
                new = change(current_side(effective_side(sheet, 1, column, "top") for column in sample_columns(sheet, 1, MAX_COLUMNS, 0, 2)))
                format_rows(sheet, 1, 1, lambda style: _sides(style, top=new))
            if index in (9, 10):
                # Past the last row or column nothing shows (tests/fixtures/border_rounds.json).
                _past_the_edge(sheet, index, 1, MAX_COLUMNS if index == 9 else MAX_ROWS, records=True)
        else:
            styles = _shown_styles(sheet)
            first, second = ("bottom", "top") if index == 12 else ("right", "left")
            # The first cell's line leads, the rest being in no order.
            lead = [own_side(sheet, 1, 1, first)]
            new = change(current_side(lead + [side for style in styles
                                              for side in (getattr(style.border, first), getattr(style.border, second))]))
            along = _along_first_row(sheet) if index == 12 else _along_first_column(sheet)
            # What stands along the first row or column keeps what it has there, and the rest of that row or column shows none.
            kept = {place: own_side(sheet, *place, "top" if index == 12 else "left") for place in sheet.cells_ if place[0 if index == 12 else 1] == 1}
            # The first row or column keeps the line its own format had there: none, unless the sheet's edge gave one.
            default = sheet.book.stylesheet.default
            first_row = sheet.dims.rows.get(1)
            row_top = (first_row.style if first_row is not None and first_row.style is not None else default).border.top
            column_left = (sheet.dims.column_style(1) or default).border.left
            format_sheet(sheet, lambda style: _sides(style, **{first: new, second: new}))
            if along and index == 12:
                format_rows(sheet, 1, 1, lambda style: _sides(style, top=row_top))
            elif along:
                format_columns(sheet, 1, 1, lambda style: _sides(style, left=column_left))
            if along:
                for (row, column), side in kept.items():
                    change_side(sheet, row, column, 8 if index == 12 else 7, lambda _: side, clear_neighbour=False)  # noqa: B023
    sheet.touched()
    return True


def changes_line(change: Callable[[S.Side], S.Side]) -> bool:
    """Whether a change is to a line or its weight, rather than its colour or nothing."""
    return any(change(S.Side(style, S.Color("auto"))).style != style for style in ("thin", "medium", "dashDot"))


def _formats_differently(sheet: Worksheet, style: S.Style | None) -> bool:
    """Whether a row's or column's format differs from the sheet's default in more than the parts a macro touched."""
    default = sheet.book.stylesheet.default
    return style is not None and replace(style, applied=default.applied) != default


def _along_first_column(sheet: Worksheet) -> bool:
    return _formats_differently(sheet, sheet.dims.column_style(1)) or any(column == 1 for _, column in sheet.cells_)


def _first_column_rows(sheet: Worksheet, top: int, bottom: int) -> range | list[int]:
    """The rows from top to bottom whose cell in the first column keeps its left under an inside vertical border."""
    if _formats_differently(sheet, sheet.dims.column_style(1)) or not any(
            column > 1 for column in sheet.dims.formatted_columns()):
        return range(top, bottom + 1)
    blocks = {(row - 1) // 16 for row, column in sheet.cells_ if column == 1}
    return [row for block in sorted(blocks) for row in range(max(top, block * 16 + 1), min(bottom, block * 16 + 16) + 1)]


def _along_first_row(sheet: Worksheet) -> bool:
    record = sheet.dims.rows.get(1)
    return _formats_differently(sheet, record.style if record is not None else None) or any(row == 1 for row, _ in sheet.cells_)


def _on_edge(index: int, row: int, column: int) -> bool:
    """Whether a position lies along the sheet's left (7), top (8), bottom (9) or right (10) edge."""
    return {7: column == 1, 8: row == 1, 9: row == MAX_ROWS, 10: column == MAX_COLUMNS}[index]


def _current_pair(sheet: Worksheet, pairs: Iterable[tuple[int, int, int, int]], first: str, second: str) -> S.Side:
    """What an inside border is along many pairs of cells: each pair's line, which must agree."""
    from pyopenvba.apps.excel._formats import own_side

    return pairs_current([(own_side(sheet, row, column, first), own_side(sheet, other_row, other_column, second))
                          for row, column, other_row, other_column in pairs])


def pairs_current(pairs: list[tuple[S.Side, S.Side]]) -> S.Side:
    """What an inside border is before a change, from what each pair of cells stores. Along more than one pair it starts
    from the first cell's own, as it reads (tests/fixtures/border_gaps.json)."""
    from pyopenvba.apps.excel._formats import inside_current

    if len(pairs) > 1 and not pairs[0][0].style:
        return S.NO_SIDE
    return current_side(inside_current(upper, lower) for upper, lower in pairs)


def _shown_styles(sheet: Worksheet) -> set[S.Style]:
    """Every format anywhere on the sheet."""
    default = sheet.book.stylesheet.default
    groups = sheet.dims.column_groups()
    found = set(groups)
    if sum(groups.values()) < MAX_COLUMNS:
        found.add(default)
    found.update(record.style for record in sheet.dims.rows.values() if record.style is not None)
    found.update(cell.style or default for cell in sheet.cells_.values())
    return found
