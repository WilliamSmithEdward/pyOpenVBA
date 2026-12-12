"""Where a window's grid ends and what it shows: Window.UsableWidth, UsableHeight, VisibleRange, LargeScroll and
ScrollIntoView, as Excel lays them out in screen pixels (scripts/measure_window_geometry.py,
tests/fixtures/window_geometry_*.json).

Excel lays the grid out in whole pixels of the display. A row or column at a zoom is its size at 100% times the zoom,
rounded half up to a pixel, and the headings scale the same way. UsableWidth and UsableHeight are the window's size less
its frame and bars, never below 0. The rows the grid shows are those that start inside it, a row cut off at the bottom
included and at least one, and the columns the same. With frozen panes, VisibleRange is the scrolling pane's, from its
first cell to the window's last. LargeScroll moves a page at a time: down, the row holding the
second pixel past the grid's end becomes the first, so a row cut off there comes first, unless only its last pixel is
cut off, and when the rows end flush with the grid the row after them comes first (tests/fixtures/window_geometry6.json
and 7); up, the reverse, the old first row becoming the one just past the end; a page is a row or
column at least, when the grid shows less than one whole; kept on the sheet (tests/fixtures/window_geometry5.json). ScrollIntoView takes a rectangle in screen pixels of the zoomed sheet,
measured from A1: with Start True or left out, the row and column holding its top left come first; with Start False,
the first column is the least that shows all of it in whole columns. Which first row Start False takes is not known:
of eight measured cases, five took the least that shows all of it in whole rows and three the least that shows it with a
row cut off at the bottom, and nothing in the window or the sheet told them apart (tests/fixtures/window_geometry1.json,
window_geometry2.json); the rule below is the first.

A pane follows the same rules on its own side of a split (scripts/measure_pane_geometry.py, measured at 96 DPI only):
pane_regions, pane_start, pane_screen_pixel and frozen_pane_cells say which side, where A1 falls through it, and what
its points come to on the screen.

All of it depends on the display's DPI, through the pixels a point makes and the sizes of Excel's own frame, bars and
headings. DISPLAYS holds those for each display they were measured on, by the StandardHeight its rows have: 14.5 at
144 DPI and 15.0 at 96 DPI (tests/fixtures/window_geometry_a96.json, _b96 and _c96), which is the display the model
lays sheets out at.
"""
from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

from pyopenvba._a1 import MAX_COLUMNS, MAX_ROWS


@dataclass(frozen=True)
class Display:
    """One display's measures: pixels per point, Excel's headings at 100% in pixels, and in points what the window's
    frame, the vertical scroll bar, the row of sheet tabs and the horizontal scroll bar, the ribbon and its frame, the
    formula bar and the status bar take from the window's size."""

    pixels: float
    row_heading: int
    column_heading: int
    frame_width: float
    vertical_bar: float
    frame_height: float
    tab_row: float
    formula_bar: float
    status_bar: float
    #: The rows the row headings were measured for: more digits make them wider, which was not measured.
    heading_rows: int
    #: The zooms the rules held at. At 100% they matched every case, row numbers of one to three digits; at other
    #: zooms the headings are not their size at 100% times the zoom (wider at 50% and 60%, and wider again for row
    #: numbers of three digits), which one look does not pin (tests/fixtures/window_geometry1.json).
    zooms: frozenset[int]
    #: Screen pixels from a window's left edge to its grid's, headings left out, and from its top edge to the
    #: grid's with the formula bar shown (tests/fixtures/window_geometry_c.json).
    frame_left: int
    frame_top: int


#: By StandardHeight: 14.5 at 144 DPI (tests/fixtures/window_geometry_a.json and _b), and 15.0 at 96 DPI
#: (tests/fixtures/window_geometry_a96.json, _b96 and _c96).
DISPLAYS: dict[float, Display] = {
    14.5: Display(pixels=2.0, row_heading=40, column_heading=29, frame_width=11.0, vertical_bar=15.5,
                  frame_height=140.0, tab_row=24.0, formula_bar=28.5, status_bar=16.5, heading_rows=999,
                  zooms=frozenset({100}), frame_left=9, frame_top=324),
    15.0: Display(pixels=4 / 3, row_heading=26, column_heading=20, frame_width=12.0, vertical_bar=16.5,
                  frame_height=140.25, tab_row=24.0, formula_bar=30.75, status_bar=16.5, heading_rows=999,
                  zooms=frozenset({100}), frame_left=6, frame_top=218),
}


@dataclass(frozen=True)
class Layout:
    """A window and the sheet it shows: its size in points, its settings, where it is scrolled to, and each row's and
    column's size in pixels at 100% on the display, 0 for one hidden."""

    width: float
    height: float
    zoom: int = 100
    headings: bool = True
    vertical_bar: bool = True
    horizontal_bar: bool = True
    tabs: bool = True
    formula_bar: bool = True
    status_bar: bool = True
    scroll: tuple[int, int] = (1, 1)
    #: Frozen rows and columns above and left of the scrolling pane.
    frozen: tuple[int, int] = (0, 0)
    row_pixels: Callable[[int], int] = lambda _row: 29
    column_pixels: Callable[[int], int] = lambda _column: 96


def zoomed(pixels: int, zoom: int) -> int:
    """A size at 100% in pixels, at a zoom: rounded half up to a whole pixel."""
    return int(pixels * zoom / 100 + 0.5)


def usable(display: Display, layout: Layout) -> tuple[float, float]:
    """UsableWidth and UsableHeight in points, from the window's size as it reads back, down to a whole pixel."""
    width = snapped(display, layout.width) - display.frame_width - (display.vertical_bar if layout.vertical_bar else 0)
    height = (snapped(display, layout.height) - display.frame_height - (display.tab_row if layout.tabs or layout.horizontal_bar else 0)
              - (display.formula_bar if layout.formula_bar else 0) - (display.status_bar if layout.status_bar else 0))
    return max(width, 0.0), max(height, 0.0)


class Unmeasured(ValueError):
    """A layout the rules were not measured for: frozen panes that leave the scrolling pane less than its first row or
    column, where Excel showed one row of the pane in one case, two in two others and four in another
    (tests/fixtures/window_geometry1.json, 3 and 8)."""


class Grid:
    """The cells a window's grid shows, in pixels."""

    def __init__(self, display: Display, layout: Layout) -> None:
        self.display, self.layout = display, layout
        width, height = usable(display, layout)
        headings = layout.headings
        across = width * display.pixels - (zoomed(display.row_heading, layout.zoom) if headings else 0)
        down = height * display.pixels - (zoomed(display.column_heading, layout.zoom) if headings else 0)
        self.space = (down - sum(self.size(0, row) for row in range(1, layout.frozen[0] + 1)),
                      across - sum(self.size(1, column) for column in range(1, layout.frozen[1] + 1)))
        for axis in (0, 1):
            if layout.frozen[axis] and self.space[axis] < self.size(axis, layout.scroll[axis]):
                raise Unmeasured('frozen panes that leave the scrolling pane less than a row or column')

    @classmethod
    def spanning(cls, layout: Layout, space: tuple[float, float]) -> Grid:
        """A grid ``space`` pixels high and wide, rows and columns as ``layout`` sizes them: one pane of a split
        window, or a window whose grid was measured rather than worked out from its display."""
        grid = cls.__new__(cls)
        grid.layout, grid.space = layout, space
        return grid

    def size(self, axis: int, index: int) -> int:
        layout = self.layout
        return zoomed(layout.row_pixels(index) if axis == 0 else layout.column_pixels(index), layout.zoom)

    def first(self, axis: int) -> int:
        """The first row or column a scrolling pane may show."""
        return self.layout.frozen[axis] + 1

    def last(self, axis: int, start: int) -> int:
        """The last row or column shown from ``start``: each that starts inside the grid, at least one."""
        limit = MAX_ROWS if axis == 0 else MAX_COLUMNS
        index, used = start, 0
        while index < limit:
            used += self.size(axis, index)
            if used >= self.space[axis]:
                break
            index += 1
        return index

    def beyond(self, axis: int, start: int) -> int:
        """The row or column holding the second pixel past the grid's end, scrolled to ``start``: the next page's
        first, a row shown but for its last pixel counting as shown."""
        target = int(self.space[axis]) + 1
        if target <= 0:
            return self.holding(axis, self.offset(axis, start) + target)
        limit = MAX_ROWS if axis == 0 else MAX_COLUMNS
        index, used = start, 0
        while index < limit:
            used += self.size(axis, index)
            if target < used:
                break
            index += 1
        return index

    def whole(self, axis: int, start: int) -> int:
        """The pixel, from A1, where the last row or column wholly shown from ``start`` ends."""
        limit = MAX_ROWS if axis == 0 else MAX_COLUMNS
        offset, used, index = self.offset(axis, start), 0, start
        while index <= limit and used + self.size(axis, index) <= self.space[axis]:
            used += self.size(axis, index)
            index += 1
        return offset + used

    def offset(self, axis: int, index: int) -> int:
        """Where a row or column starts, in pixels from A1."""
        return sum(self.size(axis, one) for one in range(1, index))

    def holding(self, axis: int, pixel: int) -> int:
        """The row or column holding a pixel from A1; the first for one before it."""
        limit = MAX_ROWS if axis == 0 else MAX_COLUMNS
        index, used = 1, 0
        while index < limit:
            used += self.size(axis, index)
            if pixel < used:
                break
            index += 1
        return index


def visible(display: Display, layout: Layout) -> tuple[int, int, int, int]:
    """VisibleRange as top, left, bottom, right."""
    grid = Grid(display, layout)
    top, left = layout.scroll
    return top, left, grid.last(0, top), grid.last(1, left)


def large_scroll(display: Display, layout: Layout, down: int, right: int) -> tuple[int, int]:
    """ScrollRow and ScrollColumn after LargeScroll moves ``down`` pages (up when below 0) and ``right`` pages."""
    return paged(Grid(display, layout), down, right)


def paged(grid: Grid, down: int, right: int) -> tuple[int, int]:
    """LargeScroll on a grid: through a window, or through any of its panes. A frozen window's panes all page its
    scrolling pane; a split window's page their own side of the split, each side the size it is on the screen
    (tests/fixtures/pane_geometry_a.json)."""
    layout = grid.layout
    places = list(layout.scroll)
    for axis, pages in ((0, down), (1, right)):
        limit = MAX_ROWS if axis == 0 else MAX_COLUMNS
        for _ in range(abs(pages)):
            here = places[axis]
            if pages > 0:
                places[axis] = min(max(grid.beyond(axis, here), here + 1), limit)
            else:
                start = here
                target = int(grid.space[axis]) + 1
                if target > 0:
                    used = 0
                    first = grid.first(axis)
                    while start > first:
                        used += grid.size(axis, start - 1)
                        if used > target:
                            break
                        start -= 1
                else:
                    while start > grid.first(axis) and grid.beyond(axis, start - 1) >= here:
                        start -= 1
                places[axis] = max(min(start, here - 1), grid.first(axis))
    return places[0], places[1]


def scroll_into_view(display: Display, layout: Layout, rectangle: tuple[int, int, int, int],
                     start: bool) -> tuple[int, int]:
    """ScrollRow and ScrollColumn after ScrollIntoView of (left, top, width, height) in pixels from A1."""
    return brought_into_view(Grid(display, layout), rectangle, start)


def brought_into_view(grid: Grid, rectangle: tuple[int, int, int, int], start: bool) -> tuple[int, int]:
    """ScrollIntoView on a grid, through a window or one of its panes."""
    left, top, width, height = rectangle
    places = [0, 0]
    for axis, (near, extent) in ((0, (top, height)), (1, (left, width))):
        if start:
            place = grid.holding(axis, near)
        else:
            place = grid.first(axis)
            while grid.whole(axis, place) < near + extent:
                place += 1
        places[axis] = max(place, grid.first(axis))
    return places[0], places[1]


# -- Application's frame, and screen pixels


def snapped(display: Display, points: float) -> float:
    """A size Application.Width or Height is set to, as it reads back: down to a whole pixel."""
    return int(points * display.pixels) / display.pixels


def application_usable(display: Display, width: float, height: float, formula_bar: bool,
                       status_bar: bool) -> tuple[float, float]:
    """Application.UsableWidth and UsableHeight for a frame set to ``width`` by ``height``: its size as it reads back,
    less the window's frame, and the ribbon, formula bar and status bar, never below 0. Unlike a window's, the row of
    sheet tabs and the vertical scroll bar take nothing from it."""
    width, height = snapped(display, width), snapped(display, height)
    return (max(width - display.frame_width, 0.0),
            max(height - display.frame_height - (display.formula_bar if formula_bar else 0)
                - (display.status_bar if status_bar else 0), 0.0))


def _placed(display: Display, points: float, across: bool) -> int:
    """The screen pixel a window's Left (``across``) or Top in points puts its edge at. Measured for whole points
    only: at 144 DPI a Left that is a whole multiple of 3 points, past 0, lands a pixel further right than the others
    (tests/fixtures/window_geometryp1.json and p2); at 96 DPI (4/3 pixels per point) it rounds up to a whole pixel
    (tests/fixtures/window_geometry_a96.json and _c96)."""
    if points != int(points):
        raise Unmeasured('a window placed at a point that is not whole')
    whole = int(points)
    if display.pixels == 2.0:
        return int(whole * display.pixels) + (1 if across and whole > 0 and whole % 3 == 0 else 0)
    return (whole * 4 + 2) // 3


def origin(display: Display, layout: Layout, left: float, top: float) -> tuple[int, int]:
    """The screen pixel A1's top left corner falls on, for a window at ``left`` and ``top`` in points: the window's
    place in pixels, its frame, the ribbon and formula bar, and the headings, less the rows and columns scrolled past.
    It was measured at 100% only, without frozen panes, and for windows at whole points."""
    if layout.zoom not in display.zooms or layout.frozen != (0, 0):
        raise Unmeasured('screen pixels at another zoom or with frozen panes')
    grid = Grid(display, layout)
    across = (_placed(display, left, True) + display.frame_left
              + (zoomed(display.row_heading, layout.zoom) if layout.headings else 0) - grid.offset(1, layout.scroll[1]))
    down = (_placed(display, top, False) + display.frame_top
            - (0 if layout.formula_bar else int(display.formula_bar * display.pixels))
            + (zoomed(display.column_heading, layout.zoom) if layout.headings else 0) - grid.offset(0, layout.scroll[0]))
    return across, down


def screen_pixel(start: int, points: float) -> int:
    """PointsToScreenPixelsX or Y: a pixel for each point from A1, at any zoom. The argument is a Long, so a fraction
    rounds as VBA rounds it to a Long, half to even."""
    return start + round(points)


def pane_screen_pixel(pixels: float, zoom: int, start: int, points: float) -> int:
    """Pane.PointsToScreenPixelsX or Y, from the screen pixel ``start`` that A1's corner falls on through the pane.
    Unlike the window's, which adds a pixel a point, a pane turns the points into the display's pixels at the zoom,
    rounded to the nearest; the argument is a Long first, rounding half to even (tests/fixtures/pane_geometry_a.json,
    at 96 DPI, where no product ends in a half)."""
    return start + round(round(points) * pixels * zoom / 100)


def pane_regions(pane: int, count: int, split_rows: bool, split: bool) -> tuple[int, int]:
    """Which side of the split a pane's cells lie on, (0 top or 1 bottom, 0 left or 1 right), for Pane.VisibleRange,
    PointsToScreenPixels, LargeScroll and ScrollIntoView. Frozen panes and two panes number as read, top left first; but a window split four ways
    (not frozen) answers pane 2 with the bottom left pane's cells and pane 3 with the top right's, while its ScrollRow
    and ScrollColumn still read pane 2 as the top right (tests/fixtures/pane_geometry_a.json)."""
    if count == 1:
        return 0, 0
    if count == 2:
        return (pane - 1, 0) if split_rows else (0, pane - 1)
    if split and pane in (2, 3):
        pane = 5 - pane
    return (pane - 1) // 2, (pane - 1) % 2


def pane_start(base: int, region: int, scroll: int, offset: Callable[[int], int], split_at: int, bar: int) -> int:
    """The screen pixel A1's corner falls on through a pane, along one axis: the unsplit window's (``base``, for a
    window scrolled to A1) less the pixels its own side has scrolled past. The far side starts ``split_at`` pixels into
    the grid, after ``bar`` pixels of split bar: for frozen panes the split is where the frozen cells end and there is
    no bar; a split window's bar was 4 pixels at 96 DPI."""
    if region == 0:
        return base - offset(scroll)
    return base + split_at + bar - offset(scroll)


def frozen_pane_cells(regions: tuple[int, int], frozen: tuple[int, int],
                      scrolling: tuple[int, int, int, int]) -> tuple[int, int, int, int]:
    """A frozen window's pane's VisibleRange as top, left, bottom, right, from the scrolling pane's (the window's own
    VisibleRange): the frozen rows or columns on the near side, the scrolling pane's on the far side."""
    top, left, bottom, right = scrolling
    if regions[0] == 0 and frozen[0]:
        top, bottom = 1, frozen[0]
    if regions[1] == 0 and frozen[1]:
        left, right = 1, frozen[1]
    return top, left, bottom, right


def range_from_point(display: Display, layout: Layout, left: float, top: float, x: int,
                     y: int) -> tuple[int, int] | None:
    """The row and column under screen pixel (x, y), or None for one outside the grid: over the headings, past its end
    or before the cells scrolled to. A shape over the cell does not change it (tests/fixtures/window_geometry_c.json)."""
    across, down = origin(display, layout, left, top)
    grid = Grid(display, layout)
    found: list[int] = []
    for axis, pixel in ((0, y - down), (1, x - across)):
        start = grid.offset(axis, layout.scroll[axis])
        if not start <= pixel < start + grid.space[axis]:
            return None
        found.append(grid.holding(axis, pixel))
    return found[0], found[1]
