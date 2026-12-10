"""Column AutoFit: how wide Excel makes a column for the text its cells show, on a 96-DPI display.

Measured in live Excel (scripts/measure_column_autofit.py,
tests/fixtures/column_autofit.json at 11pt; scripts/measure_autofit_sizes.py,
tests/fixtures/autofit_sizes.json from 6 to 72pt):

- A text is as wide as its characters, each as wide as GDI makes it in
  the cell's font at its size (see _font_widths), whole pixels that add
  up along the text for ASCII and Latin-1.
- Italic reaches 57m/29 + 1/50 pixels further, m being a fifth of the
  font's ascent, whole: 5.92 in Aptos Narrow 11 and 3.95 in Calibri 11.
  The line is fitted, not derived: it falls inside every one of the 134
  ranges of reaches the italic texts measured allow, at every size and in
  both fonts.
- A number in General is measured a digit wide for each digit, decimal
  point and exponent sign, its leading minus and its E as wide as they
  are; in any other format, as text, booleans and errors are, character
  by character, a ``*`` fill as nothing, the space an ``_x`` leaves as wide
  as ``x`` and the one a ``?`` leaves for a digit as wide as a 0.
- A text ``t`` pixels wide makes the column ceil(t) + 7 pixels, or
  floor(t * 29 / 28 + 5) where that is wider; then 2 pixels more for
  every 4 the font's digits are wider than 5 (none to 12pt, 2 from 13pt,
  22 at 72pt), and at most 1790 pixels, 255 characters.
- Every cell of the column counts, those in hidden and filtered rows
  among them; a merged cell does not, nor one that shows nothing, and a
  column with no other keeps its width. A hidden column is shown. A file
  keeps the width as the column's own, bestFit="1" beside it; but a width
  the column shows already changes nothing, so a standard column stays
  standard (scripts/measure_autofit_unchanged.py).
- Text in runs of fonts (Range.Characters) is as wide as each run in its
  own font. Past it an italic first run reaches as its font does alone,
  and every later run in italic a fifth of its font's ascent, whole; a big
  first run adds its pad, a later one nothing
  (scripts/measure_rich_text_fit.py, tests/fixtures/rich_text_fit.json).
- Range.Columns.AutoFit fits each column to the range's own cells.
- A number format or style a macro sets widens a column the same way
  wherever that makes it wider (see widen).

Text that wraps, is indented or turned, a font other than Aptos Narrow and
Calibri, a size below 8pt, which Excel draws in another font, or past 72pt,
and characters past Latin-1 are not measured, and AutoFit over them reports
itself unsupported.

What a cell shows in a column too narrow for it, Range.Text, is here too
(see narrowed): it rests on the same widths.
"""
from __future__ import annotations

import math
from fractions import Fraction
from typing import TYPE_CHECKING

from pyopenvba._a1 import MAX_ROWS, Area
from pyopenvba.exceptions import VBAUnsupportedError
from pyopenvba.interpreter._values import EMPTY

if TYPE_CHECKING:
    from pyopenvba.apps.excel._model import Cell, Worksheet
    from pyopenvba.apps.excel._rich_text import Run
    from pyopenvba.apps.excel._styles import Font
    from pyopenvba.formula._display import Display

#: The widest column AutoFit makes, in pixels: 255 characters.
WIDEST = 1790
#: Pixels ListObjects.Add adds beside a header's text (padding and dropdown), and its cap, at 96 DPI
#: (tests/fixtures/table_widen_96.json).
_TABLE_WIDEN_EXTRA = 22
_TABLE_WIDEN_CAP = 514
#: Pixels AutoFit adds for a table header's dropdown button at 96 DPI (tests/fixtures/table_widen_96.json, case 21).
_TABLE_DROPDOWN = 16
#: Alignments that wrap or repeat a cell's text, which AutoFit was not measured over.
_UNMEASURED_ALIGNMENTS = ("justify", "distributed", "fill", "centerContinuous")
#: How far italic reaches past a text for AutoFit, for each of its steps and beside them (see the module's notes).
_ITALIC_STEP, _ITALIC_BASE = Fraction(57, 29), Fraction(1, 50)


def column_pixels(text: Fraction, pad: int = 0) -> int:
    """The width AutoFit makes a column for a text this many pixels wide, in a font that adds ``pad``."""
    return min(WIDEST, max(math.ceil(text) + 7, math.floor(text * Fraction(29, 28) + 5)) + pad)


def _table(font: Font) -> dict[str, int] | None:
    """The widths a cell's font is measured by; None where it was not measured."""
    from pyopenvba.apps.excel._font_widths import widths

    return None if font.vert_align else widths(font.name, font.bold, font.italic, float(font.size))


def font_pad(table: dict[str, int]) -> int:
    """The pixels a big font adds to what a cell keeps beside its text: 2 for every 4 its digits are wider than
    5, none to 12pt (tests/fixtures/autofit_sizes.json)."""
    return 2 * max(0, (table["0"] - 5) // 4)


def _steps(font: Font) -> int:
    """How many steps italic reaches past a text: a fifth of the font's ascent, whole; none upright."""
    from pyopenvba.apps.excel._font_widths import ascent

    if not font.italic:
        return 0
    found = ascent(font.name, font.bold, True, float(font.size))
    assert found is not None
    return found // 5


# --- what a cell shows in a column too narrow for it --------------------------------------------------------------

#: The pixels an indent level takes from what a cell has to show its text in.
_INDENT = 9
#: Scientific notation needs this many characters: 1E+05.
_SHORTEST_SCIENTIFIC = 5
#: Range.Text holds at most this many characters, a fill's among them.
_LONGEST = 255


def narrowed(sheet: Worksheet, row: int, column: int, cell: Cell) -> str:
    """What Range.Text shows of a cell: its value through its number format, in a column perhaps too narrow for it
    (tests/fixtures/narrow_text.json, and tests/fixtures/autofit_sizes.json at other sizes).

    A value its format cannot show, a date before 1900 say, fills the column with #. A number shown by General
    loses decimals, then goes to scientific notation, then shows 0 where it rounds to that, as the column narrows,
    the format's other text kept; any other number, a date, a logical or an error fills the column with # once it
    no longer fits, as does a General number nothing else fits, one typed under General one # however narrow the column. Text shows whole, unless a section with a ``*``
    fill lays it out, and then fills with # as a number would. A fill repeats its character as often as it fits,
    to 255 characters in all, each ``_x`` and ``?`` counted a space wide. What a cell has to show its text in is
    its column's width but 5 pixels and the pad a big font adds, an indent level's 9 and, for italic, a pixel for
    each of its steps; a merged cell's is its columns'; a cell that shrinks its text shows it all, and its fill
    not at all."""
    from pyopenvba.apps.excel import _merges
    from pyopenvba.apps.excel._dimensions import characters_read
    from pyopenvba.formula._values import ExcelError
    from pyopenvba.interpreter._values import to_text

    value, shown, undisplayable = _laid_out(sheet, cell.value, cell.number_format)
    if value is EMPTY:
        return ""
    if shown is not None and shown.fill and sheet.book.application.locale.builtin_formats:
        # Japanese Excel repeats a fill about two thirds as often in the same column (tests/fixtures/
        # excel_locale_live.json): its default font, which the model has no widths for, is another.
        raise VBAUnsupportedError("Range.Text of a format with a * fill under a Regional format other than en-US is "
                                  "not implemented")
    if shown is not None:
        text = shown.text
    elif undisplayable:
        # As many # as the column is characters wide where nothing below measures it (measured at 40 and 60).
        text = "#" * int(characters_read(sheet.dims.column_shown_pixels(column)))
    else:
        text = value.name if isinstance(value, ExcelError) else to_text(value)
    if isinstance(value, str) and (shown is None or not shown.fill):
        return text
    style = cell.style or sheet.book.stylesheet.default
    font, alignment = style.font, style.alignment
    if alignment.shrink:
        return text
    merged = _merges.at(sheet, row, column) if sheet.merged_areas else None
    dims = sheet.dims
    if merged is not None:
        if (row, column) != (merged.top, merged.left):
            return text
        pixels = sum(dims.column_shown_pixels(one) for one in range(merged.left, merged.right + 1))
    elif dims.column_hidden(column):
        raise VBAUnsupportedError("Range.Text of a value in a hidden column is not implemented: what Excel shows "
                                  "there depends on what it drew there before")
    else:
        pixels = dims.column_shown_pixels(column)
    fill = shown.fill if shown is not None else ""
    table = _table(font)
    if table is None or alignment.text_rotation or any(char not in table for char in text + fill):
        # Not measured, but wide enough for any font's characters an em and a quarter wide.
        em = round(float(font.size) * 4 / 3)
        if not fill and len(text) * em * 5 / 4 + 5 + _INDENT * alignment.indent + em <= pixels:
            return text
        raise VBAUnsupportedError(f"Range.Text of a value in {font.name} {font.size:g}, which may not fit its column "
                                  f"or fills it, is not implemented: Excel measures Aptos Narrow and Calibri from "
                                  f"8 to 72pt")
    room = pixels - 5 - font_pad(table) - _steps(font)
    space = room - _INDENT * alignment.indent
    # Too narrow for one, a number typed under General still shows one; a formula, another format, a logical or text shows nothing, whatever widths came before
    # (tests/fixtures/font_round_arial.json, tests/fixtures/font_round_arial2.json, tests/fixtures/narrow_history.json).
    general = shown is not None and shown.general is not None and isinstance(value, (int, float)) and not isinstance(value, bool)
    hashes = "#" * max(1 if general and not cell.formula else 0, room // table["#"])
    if shown is None:
        return hashes if undisplayable or _glyphs(table, text) > space else text
    laid, fill_at = shown.text, shown.fill_at
    if shown.general is not None and isinstance(value, (int, float)) and not isinstance(value, bool):
        start, end = shown.general
        piece = laid[start:end]
        spare = space - _glyphs(table, laid[:start] + laid[end:])
        if _shown_width(table, piece) > spare:
            found = _general_within(shown.general_value, piece, spare, table, bool(cell.formula))
            if found is None:
                return hashes
            if fill_at >= end:
                fill_at += len(found) - len(piece)
            laid = laid[:start] + found + laid[end:]
    elif _glyphs(table, laid) > space:
        return hashes
    if fill:
        count = max(0, min((space - _glyphs(table, laid)) // table[fill], _LONGEST - len(laid)))
        laid = laid[:fill_at] + fill * count + laid[fill_at:]
    return laid


def _laid_out(sheet: Worksheet, value: object, code: str) -> tuple[object, Display | None, bool]:
    """A cell's value, a date as its serial; how its format lays it out, None for a value it does not lay out; and
    whether that is because the format cannot show it."""
    from pyopenvba.formula._display import UndisplayableError, displayed
    from pyopenvba.interpreter._values import VBADate

    if isinstance(value, VBADate):
        value = value.serial
    if value is EMPTY or not isinstance(value, (bool, str, int, float)):
        return value, None, False
    try:
        return value, displayed(value, code, epoch_1904=sheet.book.epoch_1904,
                                locale=sheet.book.application.locale), False
    except UndisplayableError:
        return value, None, True


def _glyphs(table: dict[str, int], text: str) -> int:
    """How wide a text is, its characters side by side."""
    return sum(table[char] for char in text)


def _shown_width(table: dict[str, int], text: str) -> int:
    """How wide a number in General is where a cell shows it: as wide as its characters, but one with a decimal
    point at least its sign and a digit's width for every other character. So -2E-100 fits where its characters
    do, two pixels before -1.5E-100's digits' widths would (tests/fixtures/narrow_text.json), and 1E+20 in Calibri,
    whose E and + are narrower than its digits from 8pt up but at 11pt, fits by them (autofit_sizes.json)."""
    glyphs = sum(table[char] for char in text)
    if "." not in text:
        return glyphs
    signed = text.startswith("-")
    return max(glyphs, (table["-"] if signed else 0) + table["0"] * (len(text) - signed))


def _significant(text: str) -> int:
    """How many significant digits a General number shows: from its first digit that is not 0 to its last."""
    digits = text.partition("E")[0].replace("-", "").replace(".", "").strip("0")
    return len(digits)


def _general_within(value: float, full: str, space: int, table: dict[str, int], formula: bool) -> str | None:
    """The General number that fits ``space`` pixels: of the most decimals of it that keep a digit that is not 0,
    and the most digits of it in scientific notation, the one showing more digits, the decimals where they show as
    many; but 0 where no decimals fit, it rounds to 0 and there is no room for five digits, however narrow a
    scientific one's characters, a formula's or a negative's only with room for its digit (tests/fixtures/autofit_sizes.json, 1E-04, tests/fixtures/font_round_arial2.json);
    None where nothing fits."""
    fixed = None
    if "E" not in full:
        decimals = len(full.partition(".")[2])
        fixed = next((shown for places in range(decimals, -1, -1) for shown in [_fixed(value, places)]
                      if _significant(shown) and _shown_width(table, shown) <= space), None)
    zero = _fixed(value, 0)
    room = (space - (table["-"] if value < 0 else 0)) // table["0"]
    if fixed is None and zero.lstrip("-") == "0" and (1 if formula or zero.startswith("-") else room) <= room < _SHORTEST_SCIENTIFIC:
        return zero
    scientific = next((shown for places in range(9, -1, -1) for shown in [_scientific(value, places)]
                       if _shown_width(table, shown) <= space), None)
    if fixed is not None and (scientific is None or _significant(fixed) >= _significant(scientific)):
        return fixed
    return scientific


def _fixed(value: float, places: int) -> str:
    """``value`` to ``places`` decimals, halves away from 0, as General spells it: no trailing 0s, a sign kept on a
    negative that rounds to 0 (-0)."""
    from decimal import ROUND_HALF_UP, Decimal, localcontext

    with localcontext() as context:
        # Room for every digit of a double's largest, 1.8E+308, and its decimals.
        context.prec = 400
        rounded = Decimal(f"{value:.15g}").quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    shown = f"{abs(rounded):f}"
    if "." in shown:
        shown = shown.rstrip("0").rstrip(".")
    return ("-" if value < 0 else "") + shown


def _scientific(value: float, places: int) -> str:
    """``value`` in scientific notation with ``places`` decimals, halves away from 0, as General spells it."""
    from decimal import ROUND_HALF_UP, Decimal, localcontext

    number = abs(Decimal(f"{value:.15g}"))
    if not number:
        return "0"
    exponent = number.adjusted()
    with localcontext() as context:
        context.prec = 400
        mantissa = number.scaleb(-exponent).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
        if mantissa >= 10:
            exponent += 1
            mantissa = number.scaleb(-exponent).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    digits = f"{mantissa:f}"
    if "." in digits:
        digits = digits.rstrip("0").rstrip(".")
    sign = "-" if value < 0 else ""
    return f"{sign}{digits}E{'+' if exponent >= 0 else '-'}{abs(exponent):02d}"


def fit(sheet: Worksheet, area: Area) -> None:
    """AutoFit of the columns of ``area``, each fitted to its cells in the area's rows."""
    if not sheet.dims.normal_known():
        normal = sheet.book.stylesheet.default.font
        raise VBAUnsupportedError(f"AutoFit of a column in a workbook whose Normal font is {normal.name} "
                                  f"{normal.size:g} is not implemented")
    whole = area.top == 1 and area.bottom == MAX_ROWS
    widest: dict[int, int] = {}
    from pyopenvba.apps.excel import _merges

    for (row, column), cell in list(sheet.cells_.items()):
        if not area.left <= column <= area.right or not (whole or area.top <= row <= area.bottom):
            continue
        if sheet.merged_areas and _merges.at(sheet, row, column) is not None:
            continue
        pixels = _fitted(sheet, row, column, cell)
        if pixels is not None:
            widest[column] = max(widest.get(column, 0), pixels)
    for column, pixels in widest.items():
        # The width a column already shows changes nothing: a standard column stays standard, one of its own
        # width takes no best fit (tests/fixtures/autofit_unchanged.json).
        if pixels != sheet.dims.column_shown_pixels(column):
            sheet.dims.fit_column(column, pixels)
    if widest:
        sheet.touched()


def shown_value(sheet: Worksheet, row: int, column: int, cell: Cell) -> tuple[object, Display] | None:
    """A cell's value, a date as its serial, and how its format lays it out; None for a cell that shows nothing."""
    from pyopenvba.formula._display import Display
    from pyopenvba.formula._values import ExcelError
    from pyopenvba.interpreter._values import to_text

    value = sheet.book.calculator.value_of(sheet.name, row, column) if cell.formula else cell.value
    code = sheet.style_at(row, column).number_format
    if sheet.conditional_formats:
        from pyopenvba.apps.excel._conditional_eval import conditional_number_format

        code = conditional_number_format(sheet, row, column)
    number, shown, undisplayable = _laid_out(sheet, value, code)
    if undisplayable:
        raise VBAUnsupportedError("measuring a value its format cannot show is not implemented")
    if number is EMPTY:
        return None
    if shown is None:
        shown = Display(number.name if isinstance(number, ExcelError) else to_text(number))
    return (number, shown) if shown.text else None


def measured_width(table: dict[str, int], shown: Display) -> int:
    """How wide AutoFit measures a text a format laid out: each space an _ leaves as wide as the character it
    stands for and a fill as nothing (tests/fixtures/narrow_text.json, cell_style), and what General shows of a
    number a digit wide for each digit, point and exponent sign, its sign and E as they are."""
    total = _glyphs(table, shown.text) + sum(table[pad] - table[" "] for pad in shown.pads)
    if shown.general is not None:
        piece = shown.text[shown.general[0]:shown.general[1]]
        signed = piece.startswith("-")
        total += (table["-"] if signed else 0) - _glyphs(table, piece) + sum(
            table[char] if char == "E" else table["0"] for char in piece[1 if signed else 0:])
    return total


def _fitted(sheet: Worksheet, row: int, column: int, cell: Cell, *, formatted: bool = False) -> int | None:
    """How wide AutoFit makes a column for the text a cell shows, in pixels; None for a cell that shows nothing.
    ``formatted`` measures only what a format set on the cell widens its column for: a number General does not
    show, wrapped or not, as numbers do not wrap."""
    found = shown_value(sheet, row, column, cell)
    if found is None:
        return None
    number, shown = found
    if formatted and (not isinstance(number, (int, float)) or isinstance(number, bool) or shown.general is not None):
        return None
    style = sheet.style_at(row, column)
    font, alignment = style.font, style.alignment
    header = None if formatted else _table_header_at(sheet, row, column)
    if header is not None and ((header[0] and not font.bold) or (header[1] and not font.italic)):
        from dataclasses import replace

        font = replace(font, bold=font.bold or header[0], italic=font.italic or header[1])
    wraps = alignment.wrap and not formatted
    if wraps or alignment.indent or alignment.text_rotation or alignment.horizontal in _UNMEASURED_ALIGNMENTS:
        raise VBAUnsupportedError("AutoFit of a column whose text wraps, is indented or is turned is not implemented")
    table = _table(font)
    if table is None:
        raise VBAUnsupportedError(f"AutoFit of text in {font.name} {font.size:g} is not implemented: AutoFit measures "
                                  f"Aptos Narrow and Calibri from 8 to 72pt")
    if "\n" in shown.text or "\r" in shown.text:
        raise VBAUnsupportedError("AutoFit of text holding a line break is not implemented")
    if any(char not in table for char in shown.text + shown.pads):
        raise VBAUnsupportedError("AutoFit of text holding characters past Latin-1 is not implemented: GDI's widths "
                                  "for them depend on the characters beside them")
    from pyopenvba.apps.excel._rich_text import runs_of

    runs = runs_of(cell)
    if runs is not None:
        pixels = _rich_width(runs, font, table, shown)
    else:
        steps = _steps(font)
        reach = _ITALIC_STEP * steps + _ITALIC_BASE if steps else Fraction(0)
        pixels = column_pixels(Fraction(measured_width(table, shown)) + reach, font_pad(table))
    if header is not None and header[2]:
        pixels = min(WIDEST, pixels + _TABLE_DROPDOWN)
    return pixels


def _rich_width(runs: tuple[Run, ...], own: Font, table: dict[str, int], shown: Display) -> int:
    """How wide AutoFit makes a column for text in runs of fonts (tests/fixtures/rich_text_fit.json): each run as
    wide as its characters in its own font; past them, an italic first run's reach, as the font's alone, and a
    fifth of its ascent, whole, for every later run in italic; and what a big first run adds beside the text."""
    if shown.text != "".join(run.text for run in runs) or shown.pads:
        raise VBAUnsupportedError("AutoFit of rich text a number format adds to is not implemented")
    total, reach = 0, Fraction(0)
    for index, run in enumerate(runs):
        font = run.font or own
        found = table if run.font is None else _table(font)
        if found is None:
            raise VBAUnsupportedError(f"AutoFit of text in {font.name} {font.size:g} is not implemented: AutoFit "
                                      f"measures Aptos Narrow and Calibri from 8 to 72pt")
        if any(char not in found for char in run.text):
            raise VBAUnsupportedError("AutoFit of text holding characters past Latin-1 is not implemented: GDI's "
                                      "widths for them depend on the characters beside them")
        total += _glyphs(found, run.text)
        steps = _steps(font)
        if steps:
            reach += _ITALIC_STEP * steps + _ITALIC_BASE if index == 0 else steps
    return column_pixels(Fraction(total) + reach, font_pad(table))


def widen(sheet: Worksheet, areas: list[Area]) -> None:
    """A macro gave the cells of ``areas`` a number format or a style: where AutoFit would make a column wider for
    a number one of them now shows, Excel widens the column to that, even where the number shows whole already;
    not a column sized by hand or hidden, nor for a merged cell, and never narrower. Text, logicals and errors
    widen nothing (tests/fixtures/narrow_text.json, widening; tests/fixtures/autofit_sizes.json at other sizes).

    A number General shows widens its column too, when General is set on it or its font changes, but to a width of
    its own that the model does not work out yet (tests/fixtures/autofit_sizes.json, general_widening), so it is
    left as it is. So is a number AutoFit does not measure: in a font other than Aptos Narrow and Calibri or a size
    past 8 to 72pt, indented or turned, or holding characters past Latin-1."""
    from pyopenvba.apps.excel import _merges

    if not sheet.dims.normal_known():
        return
    dims = sheet.dims
    widest: dict[int, int] = {}
    for row, column, cell in _cells_in(sheet, areas):
        if dims.column_hidden(column):
            continue
        record = dims.columns.get(column)
        if record is not None and record.custom and record.extra.get("bestFit") != "1":
            continue
        if sheet.merged_areas and _merges.at(sheet, row, column) is not None:
            continue
        try:
            pixels = _fitted(sheet, row, column, cell, formatted=True)
        except VBAUnsupportedError:
            continue
        if pixels is not None:
            widest[column] = max(widest.get(column, 0), pixels)
    for column, pixels in widest.items():
        if pixels > dims.column_shown_pixels(column):
            dims.fit_column(column, pixels)
            sheet.touched()


def _table_header_style(sheet: Worksheet, style_name: str) -> tuple[bool, bool]:
    """Whether ``style_name`` draws a table's header row bold and/or italic."""
    from pyopenvba.apps.excel._pivot_fit import BOLD, HEADER_ROW

    key = style_name.casefold()
    if key in BOLD:
        return (HEADER_ROW in BOLD[key], False)
    own = sheet.book.stylesheet.own_styles or []
    for style in own:
        if style.name.casefold() == key:
            element = style.elements.get(HEADER_ROW)
            if element is not None and element.dxf is not None and 0 <= element.dxf < sheet.book.stylesheet.dxf_count:
                from pyopenvba.apps.excel._pivots import NS

                dxf = sheet.book.stylesheet.dxf(element.dxf)
                font = dxf.find(NS + "font")
                if font is not None:
                    bold = font.find(NS + "b")
                    italic = font.find(NS + "i")
                    return (
                        bold is not None and bold.get("val") not in ("0", "false"),
                        italic is not None and italic.get("val") not in ("0", "false"),
                    )
            return (False, False)
    return (False, False)


def _table_header_at(sheet: Worksheet, row: int, column: int) -> tuple[bool, bool, bool] | None:
    """If ``(row, column)`` is a table's header cell, return ``(style_bold, style_italic, has_dropdown)``."""
    for table in sheet.tables:
        if table.headers and row == table.area.top and table.area.left <= column <= table.area.right:
            bold, italic = _table_header_style(sheet, table.style)
            return (bold, italic, bool(table.auto_filter and table.drop_downs))
    return None


def widen_table_headers(sheet: Worksheet, row: int, left: int, right: int, style_name: str) -> None:
    """ListObjects.Add widens each non-hidden header column to fit its header text plus its dropdown at 96 DPI,
    never narrower and capped at 514 pixels (tests/fixtures/table_widen_96.json).

    A header whose font or characters AutoFit does not measure is left as it is."""
    from pyopenvba.apps.excel._font_widths import ascent, widths

    if not sheet.dims.normal_known():
        return
    dims = sheet.dims
    style_bold, style_italic = _table_header_style(sheet, style_name)
    changed = False
    for column in range(left, right + 1):
        if dims.column_hidden(column):
            continue
        cell = sheet.cell(row, column)
        if cell is None or not isinstance(cell.value, str) or not cell.value:
            continue
        text = cell.value
        if "\n" in text or "\r" in text:
            continue
        font = sheet.style_at(row, column).font
        if font.vert_align:
            continue
        bold = bool(font.bold or style_bold)
        italic = bool(font.italic or style_italic)
        glyphs = widths(font.name, bold, italic, float(font.size))
        if glyphs is None or any(char not in glyphs for char in text):
            continue
        total = sum(glyphs[char] for char in text)
        steps = 0
        if italic:
            found = ascent(font.name, bold, True, float(font.size))
            if found is not None:
                steps = found // 5
        pixels = min(_TABLE_WIDEN_CAP, total + _TABLE_WIDEN_EXTRA + steps)
        if pixels > dims.column_shown_pixels(column):
            dims.set_column_width(column, pixels)
            changed = True
    if changed:
        sheet.touched()


def _cells_in(sheet: Worksheet, areas: list[Area]) -> list[tuple[int, int, Cell]]:
    """The cells of ``areas`` that hold something, each once: looked up where the areas are smaller than the sheet's
    cells, and picked from them where they are not."""
    cells = sheet.cells_
    if sum(area.rows * area.columns for area in areas) > len(cells):
        return [(row, column, cell) for (row, column), cell in cells.items()
                if any(area.contains(row, column) for area in areas)]
    found: dict[tuple[int, int], Cell] = {}
    for area in areas:
        for row in range(area.top, area.bottom + 1):
            for column in range(area.left, area.right + 1):
                cell = cells.get((row, column))
                if cell is not None:
                    found[row, column] = cell
    return [(row, column, cell) for (row, column), cell in found.items()]
