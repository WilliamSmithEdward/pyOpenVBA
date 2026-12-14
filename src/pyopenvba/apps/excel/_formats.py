"""What a macro reads and sets on a range's format: Font, Interior, Borders, alignment, protection.

Every answer here is Excel's own, replayed from tests/fixtures/range_format.json:

* A property read over several cells answers the shared value, or Null
  when the cells differ. Colours are compared as colours: when two cells
  differ in colour, their ``Color``, ``ColorIndex``, ``ThemeColor`` and
  ``TintAndShade`` are all Null, except that a mixed ``Interior.Color``
  answers 0.
* A border between two cells is stored on one of them. Reading an edge
  looks at the cell's own side first and then at the neighbour's
  opposite side. Setting an edge writes it on the cell, first copying
  in whatever the cell showed from its neighbours, and clears the
  neighbour's copy; an inside border is written on both cells. A range's
  edge answers for its first cell along that edge.
* ``LineStyle`` and ``Weight`` pair up into the file's thirteen styles.
  A style keeps the current weight when the pair exists and otherwise
  takes its own default; a weight the style cannot take turns the line
  continuous.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterable
from dataclasses import dataclass, field, replace
from typing import TYPE_CHECKING, Final, cast

from pyopenvba._a1 import MAX_COLUMNS, MAX_ROWS, Area
from pyopenvba.apps.excel import _row_formats
from pyopenvba.apps.excel import _styles as S
from pyopenvba.apps.excel._creator import ItemDefault
from pyopenvba.apps.excel._model import ExcelObject
from pyopenvba.apps.excel._visible import visible_areas
from pyopenvba.exceptions import VBARuntimeError, VBAUnsupportedError
from pyopenvba.interpreter._objects import VBACollection, member, method, setter
from pyopenvba.interpreter._values import (
    EMPTY,
    MISSING,
    NOTHING,
    NULL,
    VBAInt,
    error,
    to_bool,
    to_integer,
    to_number,
    to_text,
)

if TYPE_CHECKING:
    from pyopenvba.apps.excel._model import Range, Worksheet

# --- the constants Excel answers with ---------------------------------------------------------

UNDERLINES = {"": -4142, "single": 2, "double": -4119, "singleAccounting": 4, "doubleAccounting": 5}
#: True is -1, and 3 is double, as Excel reads them.
_UNDERLINE_OF = {-4142: "", 2: "single", -1: "single", -4119: "double", 3: "double", 4: "singleAccounting",
                 5: "doubleAccounting", 1: ""}
PATTERNS = {"none": -4142, "solid": 1, "darkGray": -4126, "mediumGray": -4125, "lightGray": -4124,
            "gray125": 17, "gray0625": 18, "darkHorizontal": -4128, "darkVertical": -4166, "darkDown": -4121,
            "darkUp": -4162, "darkGrid": 9, "darkTrellis": 10, "lightHorizontal": 11, "lightVertical": 12,
            "lightDown": 13, "lightUp": 14, "lightGrid": 15, "lightTrellis": 16}
_PATTERN_OF = {value: name for name, value in PATTERNS.items()}
HORIZONTAL = {"": 1, "general": 1, "left": -4131, "center": -4108, "right": -4152, "fill": 5, "justify": -4130,
              "centerContinuous": 7, "distributed": -4117}
_HORIZONTAL_OF = {1: "", -4131: "left", -4108: "center", -4152: "right", 5: "fill", -4130: "justify",
                  7: "centerContinuous", -4117: "distributed"}
VERTICAL = {"": -4107, "bottom": -4107, "top": -4160, "center": -4108, "justify": -4130, "distributed": -4117}
_VERTICAL_OF = {-4107: "", -4160: "top", -4108: "center", -4130: "justify", -4117: "distributed"}
_READING = {0: -5002, 1: -5003, 2: -5004}
_READING_OF = {value: key for key, value in _READING.items()}
#: (LineStyle, Weight) for each of the file's border styles.
LINES = {"hair": (1, 1), "thin": (1, 2), "medium": (1, -4138), "thick": (1, 4), "dashed": (-4115, 2),
         "mediumDashed": (-4115, -4138), "dashDot": (4, 2), "mediumDashDot": (4, -4138), "dashDotDot": (5, 2),
         "mediumDashDotDot": (5, -4138), "dotted": (-4118, 2), "double": (-4119, 4), "slantDashDot": (13, -4138)}
_STYLE_OF = {value: name for name, value in LINES.items()}
#: The weight a line style takes when the current weight does not pair with it.
_DEFAULT_WEIGHT = {1: 2, -4115: 2, 4: 2, 5: 2, -4118: 2, -4119: 4, 13: -4138}
_WEIGHTS = (1, 2, -4138, 4)
XL_NONE = -4142
XL_AUTOMATIC = -4105
#: Borders(1) to Borders(4) are the old names for the four edges.
_INDEX = {1: 7, 2: 10, 3: 8, 4: 9, 5: 5, 6: 6, 7: 7, 8: 8, 9: 9, 10: 10, 11: 11, 12: 12}
EDGES = {7: "left", 8: "top", 9: "bottom", 10: "right"}
_INDEX_OF_EDGE = {name: index for index, name in EDGES.items()}
_OPPOSITE = {"left": ("right", 0, -1), "right": ("left", 0, 1), "top": ("bottom", -1, 0), "bottom": ("top", 1, 0)}


# --- reading and writing a range's styles ------------------------------------------------------


def styles_of(target: Range) -> list[S.Style]:
    """Every distinct format the range's positions show, without walking positions nobody has touched."""
    sheet = target.sheet
    found: dict[S.Style, None] = {}
    for area in target.areas:
        bottom, right = min(area.bottom, MAX_ROWS), min(area.right, MAX_COLUMNS)
        size = (bottom - area.top + 1) * (right - area.left + 1)
        if size <= 4096:
            for row in range(area.top, bottom + 1):
                for column in range(area.left, right + 1):
                    found[sheet.style_at(row, column)] = None
            continue
        found.update(dict.fromkeys(_row_formats.distinct_styles(sheet, area)))
    return list(found)


def uniform(values: Iterable[object]) -> object:
    """The one value every cell shares, or Null."""
    distinct: list[object] = []
    for value in values:
        if not any(value == seen and type(value) is type(seen) for seen in distinct):
            distinct.append(value)
    return distinct[0] if len(distinct) == 1 else NULL


def restyle(target: Range, change: Callable[[S.Style], S.Style]) -> None:
    """Change the format every position of the range shows: whole rows and columns through their own formats.

    On a filtered sheet only the visible cells change, as _visible has it.
    """
    sheet = target.sheet
    visible = visible_areas(target)
    areas = visible or target.areas
    # One area down to the sheet's last row past half of it: Excel's whole-column rule with the rows above given back.
    if not visible and len(areas) == 1 and _row_formats.format_down(sheet, areas[0], change):
        return
    _row_formats.refuse_past_half(areas)
    parts = [area for area in areas if not _row_formats.format_area(sheet, area, change)]
    for row, column in _positions(parts):
        sheet.restyle(row, column, change(sheet.style_at(row, column)))


def _within_limit(areas: list[Area]) -> None:
    """Formatting more than 1,048,576 positions one by one reports itself; whole rows and columns go another way."""
    if any(area.rows * area.columns > 1048576 for area in areas):
        raise VBAUnsupportedError("formatting more than 1,048,576 cells at once, short of whole rows or "
                                  "columns, is not implemented")


def _positions(areas: list[Area]) -> list[tuple[int, int]]:
    """Every position of areas that are not whole rows or columns, which a format change visits one by one."""
    _within_limit(areas)
    return [(row, column) for area in areas for row in range(area.top, area.bottom + 1)
            for column in range(area.left, area.right + 1)]


def _long(value: int) -> VBAInt:
    return VBAInt(value, "Long")


def _colors(target: Range) -> S.Colors:
    return target.sheet.book.stylesheet.colors


def _color_answer(colors: S.Colors, color: S.Color | None, automatic: str, what: str) -> object:
    """One colour's Color, ColorIndex, ThemeColor or TintAndShade."""
    if what == "Color":
        return float(S.bgr(colors.rrggbb(color, automatic)))
    if what == "ColorIndex":
        return _long(colors.color_index(color, automatic))
    if what == "ThemeColor":
        if color is None or color.kind != "theme":
            raise error(5)
        return _long(int(color.value) + 1)
    return (color.tint / S.TINT_SCALE) if color is not None else 0.0


def _palette_color(value: object) -> S.Color | None:
    """ColorIndex n as a colour; None for automatic. xlColorIndexNone changes nothing."""
    index = int(to_integer(value, "Long"))
    if index == XL_AUTOMATIC:
        return None
    if not 1 <= index <= 56:
        raise error(9)
    return S.Color("indexed", index + 7)


def _theme_color(value: object) -> S.Color:
    index = int(to_integer(value, "Long"))
    if not 1 <= index <= 12:
        raise error(9)
    return S.Color("theme", index - 1)


def _tint(value: object) -> int:
    tint = float(to_number(value))
    if not -1 <= tint <= 1:
        raise error(5)
    return S.tint_of(tint)


def _number_tint(value: object) -> int:
    """A fill's or border's tint, which takes a number and nothing else: not text of one, True or Empty
    (tests/fixtures/format_properties.json)."""
    if isinstance(value, (str, bool)) or value is EMPTY or value is NULL:
        raise error(5)
    return _tint(value)


def _font_switch(value: object, what: str) -> bool:
    """A Font's True or False property's value, and error 1004 for text that is neither
    (tests/fixtures/format_properties.json)."""
    try:
        return bool(to_bool(value))
    except VBARuntimeError as failed:
        raise error(1004, f"Unable to set the {what} property of the Font class") from failed


def _whole(value: object) -> int:
    """A format's code as a Long: True is -1 and Null 0."""
    if value is NULL:
        return 0
    return -1 if value is True else int(to_integer(value, "Long"))


def _refused(value: object, what: str, read: Callable[[object], object] = lambda value: to_integer(value, "Long")) -> object:
    """A number from text or a number, and error 1004 for text that is none (tests/fixtures/format_properties.json)."""
    try:
        return read(value)
    except VBARuntimeError as failed:
        raise error(1004, f"Unable to set the {what}") from failed


# --- Font -----------------------------------------------------------------------------------------


class Font(ExcelObject):
    """A range's font, read over every cell of it and written to each."""

    vba_type_name = "Font"

    def __init__(self, target: Range) -> None:
        self.target = target

    def guard_set(self, member: str) -> None:
        from pyopenvba.apps.excel._protection import check_format_set

        check_format_set(self.target.sheet, self.vba_type_name, member)

    def after_set(self, member: str) -> None:
        self.target.note_formatted()

    @member
    def Background(self) -> object:
        """A chart text's: on cells Null, and a set is passed over (tests/fixtures/object_members.json)."""
        return NULL

    @setter("Background")
    def _set_background(self, value: object) -> None:
        if value is not NULL and int(cast("int", _refused(value, "Background property of the Font class"))) == 0:
            raise error(1004, "Unable to set the Background property of the Font class")

    def _fonts(self) -> list[S.Font]:
        """Every font the range shows: each position's format's, and that of each run of a cell's text in a font
        of its own (see _rich_text)."""
        from pyopenvba.apps.excel._rich_text import run_fonts

        return [style.font for style in styles_of(self.target)] + run_fonts(self.target)

    def _read(self, get: Callable[[S.Font], object]) -> object:
        return uniform(get(font) for font in self._fonts())

    def _write(self, change: Callable[[S.Font], S.Font]) -> None:
        from pyopenvba.apps.excel._rich_text import refont

        restyle(self.target, lambda style: S.applying(style, "font", font=change(style.font)))
        refont(self.target, change)

    def _color(self, what: str) -> object:
        colors = {font.color for font in self._fonts()}
        if len(colors) != 1:
            return NULL
        return _color_answer(_colors(self.target), next(iter(colors)), "000000", what)

    @member
    def Name(self) -> object:
        return self._read(lambda font: font.name)

    @setter("Name")
    def _set_name(self, value: object) -> None:
        """Null changes nothing; empty text keeps the name, which is then no longer the theme's
        (tests/fixtures/format_properties.json)."""
        if value is NULL:
            return
        name = str(value).upper() if isinstance(value, bool) else to_text(value)
        if not name:
            self._write(lambda font: replace(font, scheme=""))
            return
        self._write(lambda font: font if font.name == name else replace(
            font, name=name, scheme="", family=S.font_family(name, font.family)))

    @member
    def Size(self) -> object:
        return self._read(lambda font: font.size)

    @setter("Size")
    def _set_size(self, value: object) -> None:
        if value is NULL:
            return
        size = 1.0 if value is True else float(cast("float", _refused(value, "Size property of the Font class", to_number)))
        if not 1 <= size <= 409.5:
            raise error(1004, "Unable to set the Size property of the Font class")
        self._write(lambda font: replace(font, size=size))
        self._resized()

    def _resized(self) -> None:
        """A new size widens a column a number no longer fits, as a format does; bold does not
        (tests/fixtures/general_widening.json)."""
        from pyopenvba.apps.excel._column_fit import widen

        widen(self.target.sheet, list(self.target.areas))

    @member
    def Bold(self) -> object:
        return self._read(lambda font: font.bold)

    @setter("Bold")
    def _set_bold(self, value: object) -> None:
        if value is NULL:
            return
        bold = _font_switch(value, "Bold")
        self._write(lambda font: replace(font, bold=bold))

    @member
    def Italic(self) -> object:
        return self._read(lambda font: font.italic)

    @setter("Italic")
    def _set_italic(self, value: object) -> None:
        if value is NULL:
            return
        italic = _font_switch(value, "Italic")
        self._write(lambda font: replace(font, italic=italic))

    @member
    def Strikethrough(self) -> object:
        return self._read(lambda font: font.strike)

    @setter("Strikethrough")
    def _set_strikethrough(self, value: object) -> None:
        if value is NULL:
            return
        strike = _font_switch(value, "Strikethrough")
        self._write(lambda font: replace(font, strike=strike))

    @member
    def OutlineFont(self) -> object:
        return self._read(lambda font: font.outline)

    @setter("OutlineFont")
    def _set_outline_font(self, value: object) -> None:
        if value is NULL:
            return
        outline = _font_switch(value, "OutlineFont")
        self._write(lambda font: replace(font, outline=outline))

    @member
    def Shadow(self) -> object:
        return self._read(lambda font: font.shadow)

    @setter("Shadow")
    def _set_shadow(self, value: object) -> None:
        if value is NULL:
            return
        shadow = _font_switch(value, "Shadow")
        self._write(lambda font: replace(font, shadow=shadow))

    @member
    def Superscript(self) -> object:
        return self._read(lambda font: font.vert_align == "superscript")

    @setter("Superscript")
    def _set_superscript(self, value: object) -> None:
        if value is NULL:
            return
        on = _font_switch(value, "Superscript")
        self._write(lambda font: replace(font, vert_align="superscript" if on else (
            "" if font.vert_align == "superscript" else font.vert_align)))

    @member
    def Subscript(self) -> object:
        return self._read(lambda font: font.vert_align == "subscript")

    @setter("Subscript")
    def _set_subscript(self, value: object) -> None:
        if value is NULL:
            return
        on = _font_switch(value, "Subscript")
        self._write(lambda font: replace(font, vert_align="subscript" if on else (
            "" if font.vert_align == "subscript" else font.vert_align)))

    @member
    def Underline(self) -> object:
        return self._read(lambda font: _long(UNDERLINES.get(font.underline, 2)))

    @setter("Underline")
    def _set_underline(self, value: object) -> None:
        if value is NULL:
            return
        wanted = (-1 if value else -4142) if isinstance(value, bool) else int(
            cast("int", _refused(value, "Underline property of the Font class")))
        if wanted not in _UNDERLINE_OF:
            raise error(1004, "Unable to set the Underline property of the Font class")
        underline = _UNDERLINE_OF[wanted]
        self._write(lambda font: replace(font, underline=underline))

    @member
    def FontStyle(self) -> object:
        return self._read(lambda font: {(False, False): "Regular", (True, False): "Bold", (False, True): "Italic",
                                        (True, True): "Bold Italic"}[(font.bold, font.italic)])

    @setter("FontStyle")
    def _set_font_style(self, value: object) -> None:
        if value is NULL:
            return
        wanted = to_text(value).strip().lower()
        known = {"regular": (False, False), "bold": (True, False), "italic": (False, True),
                 "bold italic": (True, True)}
        if wanted not in known:
            return
        bold, italic = known[wanted]
        self._write(lambda font: replace(font, bold=bold, italic=italic))

    @member
    def Color(self) -> object:
        return self._color("Color")

    @setter("Color")
    def _set_color(self, value: object) -> None:
        """-1 is automatic, Null changes nothing and True is 1004 (tests/fixtures/format_properties.json)."""
        if value is NULL:
            return
        if value is True:
            raise error(1004, "Unable to set the Color property of the Font class")
        number = int(to_integer(value, "Long"))
        color = None if number == -1 else S.Color.from_bgr(number)
        self._write(lambda font: replace(font, color=color))

    @member
    def ColorIndex(self) -> object:
        return self._color("ColorIndex")

    @setter("ColorIndex")
    def _set_color_index(self, value: object) -> None:
        if value is NULL:
            return
        index = _whole(value)
        if index in (XL_NONE, -1):
            return
        color = None if index == 0 else _palette_color(index)
        self._write(lambda font: replace(font, color=color))

    @member
    def ThemeColor(self) -> object:
        return self._color("ThemeColor")

    @setter("ThemeColor")
    def _set_theme_color(self, value: object) -> None:
        if value is NULL:
            return
        color = _theme_color(value)
        self._write(lambda font: replace(font, color=color))

    @member
    def TintAndShade(self) -> object:
        return self._color("TintAndShade")

    @setter("TintAndShade")
    def _set_tint(self, value: object) -> None:
        tint = _number_tint(value)

        def change(font: S.Font) -> S.Font:
            # An automatic colour takes the tint for as long as the workbook is open;
            # the file has nowhere to keep it, so a save drops it.
            color = font.color if font.color is not None else S.Color("auto")
            return replace(font, color=replace(color, tint=tint))

        self._write(change)

    @member
    def ThemeFont(self) -> object:
        """xlThemeFontMajor (1) for the theme's heading font, xlThemeFontMinor (2) for its body font, else 0."""
        found = self._read(lambda font: _long({"major": 1, "minor": 2}.get(font.scheme, 0)))
        return _long(0) if found is NULL else found

    @setter("ThemeFont")
    def _set_theme_font(self, value: object) -> None:
        """The theme's heading or body font by name, or 0 to keep the name apart from the theme; text that is no number
        is 13 and, bound early, Null 94 (tests/fixtures/format_properties.json)."""
        if value is NULL:
            raise error(94)
        wanted = int(to_integer(value, "Long"))
        if wanted == 0:
            self._write(lambda font: replace(font, scheme=""))
            return
        if wanted not in (1, 2):
            raise error(1004, "Unable to set the ThemeFont property of the Font class")
        name = self.target.sheet.book.stylesheet.theme_fonts[wanted - 1]
        scheme = "major" if wanted == 1 else "minor"
        self._write(lambda font: replace(font, name=name, scheme=scheme, family=S.font_family(name, font.family)))

    @member
    def Parent(self) -> object:
        return self.target

    @member
    def Application(self) -> object:
        return self.target.sheet.book.application


# --- Interior -------------------------------------------------------------------------------------


def cell_color(fill: S.Fill) -> S.Color:
    """The colour a macro calls Interior.Color: a solid fill's foreground, any other's background."""
    return fill.foreground if fill.pattern == "solid" else fill.background


def pattern_color(fill: S.Fill) -> S.Color:
    return fill.background if fill.pattern == "solid" else fill.foreground


def with_cell_color(fill: S.Fill, color: S.Color) -> S.Fill:
    if fill.pattern == "none":
        return S.Fill("solid", foreground=color, background=S.FOREGROUND)
    if fill.pattern == "solid":
        # A cell style's fill keeps its automatic pattern colour as the system background, which a macro's
        # colour turns into the foreground, as every fill a macro makes has it (tests/fixtures/cell_styles).
        lines = S.FOREGROUND if fill.background == S.BACKGROUND else fill.background
        return replace(fill, foreground=color, background=lines, bare=False)
    return replace(fill, background=color)


def with_pattern(fill: S.Fill, pattern: str) -> S.Fill:
    """A new pattern keeps the cell colour and the pattern colour, whichever side each lives on."""
    if pattern == "none":
        return S.Fill()
    if fill.pattern == "none":
        cell, lines = S.BACKGROUND, S.FOREGROUND
    else:
        cell, lines = cell_color(fill), pattern_color(fill)
        if lines == S.BACKGROUND:
            # A cell style's automatic pattern colour, which a macro's pattern writes as a fill of its own would.
            lines = S.FOREGROUND
    if pattern == "solid":
        return S.Fill(pattern, foreground=cell, background=lines)
    return S.Fill(pattern, foreground=lines, background=cell)


# --- gradient fills (tests/fixtures/interior_gradient.json, scripts/measure_interior_gradient.py) ---------------

LINEAR_GRADIENT, RECTANGULAR_GRADIENT = 4000, 4001
_GRADIENT_ATTRIBUTE = re.compile(r'\s([A-Za-z]+)="([^"]*)"')


@dataclass
class GradientFill:
    """A gradient fill as styles.xml writes it: a linear one at a degree, or a path one with its rectangle's edges,
    and its colour stops in order."""

    path: bool = False
    degree: float = 0.0
    edges: dict[str, float] = field(default_factory=dict[str, float])
    stops: list[tuple[float, S.Color]] = field(default_factory=list[tuple[float, S.Color]])

    @classmethod
    def new(cls, path: bool) -> GradientFill:
        """What Pattern = xlPatternLinearGradient or xlPatternRectangularGradient makes: Dark 1 to Accent 1."""
        return cls(path, stops=[(0.0, S.Color("theme", 0)), (1.0, S.Color("theme", 4))])

    @classmethod
    def parsed(cls, xml: str) -> GradientFill:
        opening = re.search(r"<gradientFill\b[^>]*>", xml)
        fields = dict(_GRADIENT_ATTRIBUTE.findall(opening.group(0))) if opening else {}
        made = cls(fields.get("type") == "path", float(fields.get("degree", "0")),
                   {edge: float(fields[edge]) for edge in ("left", "right", "top", "bottom") if edge in fields})
        for position, inner in re.findall(r'<stop\b[^>]*position="([^"]*)"[^>]*>(.*?)</stop>', xml, re.DOTALL):
            color = S.parse_color(inner)
            made.stops.append((float(position), color if color is not None else S.Color("theme", 0)))
        return made

    def xml(self) -> str:
        attributes = ' type="path"' if self.path else ""
        if not self.path and self.degree:
            attributes += f' degree="{S.excel_number(self.degree)}"'
        for edge in ("left", "right", "top", "bottom"):
            if self.edges.get(edge):
                attributes += f' {edge}="{S.excel_number(self.edges[edge])}"'
        stops = "".join(f'<stop position="{S.excel_number(position)}">{S.color_xml("color", color)}</stop>'
                        for position, color in self.stops)
        body = f"<gradientFill{attributes}>{stops}</gradientFill>" if stops else f"<gradientFill{attributes}/>"
        return f"<fill>{body}</fill>"

    def fill(self) -> S.Fill:
        return S.Fill(pattern="gradient", gradient=self.xml())


def _position(value: object) -> float:
    position = float(to_number(value))
    if not 0 <= position <= 1:
        raise error(1004)
    return position


class _Gradient(ExcelObject):
    """Interior.Gradient: the gradient every cell of the range has."""

    vba_type_name = ""

    def __init__(self, interior: Interior) -> None:
        self.interior = interior

    def read(self) -> GradientFill:
        return self.interior.gradient()

    def write(self, gradient: GradientFill) -> None:
        self.interior.write_fill(gradient.fill())

    @member
    def ColorStops(self) -> object:
        return ColorStops(self)

    @member
    def Parent(self) -> object:
        return self.interior

    @member
    def Application(self) -> object:
        return self.interior.target.sheet.book.application

    @member
    def Creator(self) -> object:
        return _long(1480803660)


class LinearGradient(_Gradient):
    vba_type_name = "LinearGradient"

    @member
    def Degree(self) -> object:
        return self.read().degree

    @setter("Degree")
    def _set_degree(self, value: object) -> None:
        gradient = self.read()
        gradient.degree = float(to_number(value))
        self.write(gradient)


def _edge(name: str) -> tuple[Callable[..., object], Callable[..., None]]:
    """The getter and setter of one edge of a rectangular gradient's rectangle, 0 to 1."""

    def read(self: RectangularGradient) -> object:
        return self.read().edges.get(name, 0.0)

    def write(self: RectangularGradient, value: object) -> None:
        gradient = self.read()
        gradient.edges[name] = _position(value)
        self.write(gradient)

    read.__name__ = "Rectangle" + name.title()
    return member(read), setter("Rectangle" + name.title())(write)


class RectangularGradient(_Gradient):
    vba_type_name = "RectangularGradient"

    RectangleLeft, _set_left = _edge("left")
    RectangleRight, _set_right = _edge("right")
    RectangleTop, _set_top = _edge("top")
    RectangleBottom, _set_bottom = _edge("bottom")


class ColorStops(VBACollection, ItemDefault, ExcelObject):
    """A gradient's colour stops, in the order of their positions."""

    vba_type_name = "ColorStops"

    def __init__(self, gradient: _Gradient) -> None:
        self.gradient = gradient

    def vba_items(self) -> list[object]:
        return [ColorStop(self, at) for at in range(len(self.gradient.read().stops))]

    @method
    def Add(self, Position: object = MISSING) -> object:
        """A stop at Position, 0 to 1, before any already there; Dark 1 until coloured."""
        if Position is MISSING:
            raise error(449)
        position = _position(Position)
        gradient = self.gradient.read()
        at = next((index for index, (other, _) in enumerate(gradient.stops) if other >= position),
                  len(gradient.stops))
        gradient.stops.insert(at, (position, S.Color("theme", 0)))
        self.gradient.write(gradient)
        return ColorStop(self, at)

    @method
    def Clear(self) -> object:
        gradient = self.gradient.read()
        gradient.stops.clear()
        self.gradient.write(gradient)
        return EMPTY

    @member
    def Parent(self) -> object:
        return self.gradient

    @member
    def Application(self) -> object:
        return self.gradient.Application()

    @member
    def Creator(self) -> object:
        return _long(1480803660)


class ColorStop(ExcelObject):
    """One colour stop of a gradient."""

    vba_type_name = "ColorStop"

    def __init__(self, stops: ColorStops, at: int) -> None:
        self.stops = stops
        self.at = at

    def _stop(self) -> tuple[float, S.Color]:
        found = self.stops.gradient.read().stops
        if self.at >= len(found):
            raise error(1004)
        return found[self.at]

    def _change(self, position: float | None = None, color: S.Color | None = None) -> None:
        gradient = self.stops.gradient.read()
        old_position, old_color = gradient.stops[self.at]
        updated = (old_position if position is None else position,
                   old_color if color is None else color)
        indexed = list(enumerate(gradient.stops))
        indexed[self.at] = (self.at, updated)
        indexed.sort(key=lambda pair: pair[1][0])
        gradient.stops = [stop for _, stop in indexed]
        self.at = next(i for i, (orig, _) in enumerate(indexed) if orig == self.at)
        self.stops.gradient.write(gradient)

    @member
    def Position(self) -> object:
        return self._stop()[0]

    @setter("Position")
    def _set_position(self, value: object) -> None:
        self._change(position=_position(value))

    @member
    def Color(self) -> object:
        return float(S.bgr(_colors(self.stops.gradient.interior.target).rrggbb(self._stop()[1], "FFFFFF")))

    @setter("Color")
    def _set_color(self, value: object) -> None:
        self._change(color=S.Color.from_bgr(int(to_integer(value, "Long"))))

    @member
    def ThemeColor(self) -> object:
        color = self._stop()[1]
        return _long(int(color.value) + 1 if color.kind == "theme" else 0)

    @setter("ThemeColor")
    def _set_theme_color(self, value: object) -> None:
        self._change(color=replace(_theme_color(value), tint=self._stop()[1].tint))

    @member
    def TintAndShade(self) -> object:
        return self._stop()[1].tint / S.TINT_SCALE

    @setter("TintAndShade")
    def _set_tint(self, value: object) -> None:
        self._change(color=replace(self._stop()[1], tint=_tint(value)))

    @method
    def Delete(self) -> object:
        gradient = self.stops.gradient.read()
        self._stop()
        del gradient.stops[self.at]
        self.stops.gradient.write(gradient)
        return EMPTY

    @member
    def Parent(self) -> object:
        """The gradient, not the collection that handed it out (tests/fixtures/object_trio.json)."""
        return self.stops.gradient

    @member
    def Application(self) -> object:
        return self.stops.Application()

    @member
    def Creator(self) -> object:
        return _long(1480803660)


class Interior(ExcelObject):
    """A range's fill."""

    vba_type_name = "Interior"

    def __init__(self, target: Range) -> None:
        self.target = target

    def guard_set(self, member: str) -> None:
        from pyopenvba.apps.excel._protection import check_format_set

        check_format_set(self.target.sheet, self.vba_type_name, member)

    def after_set(self, member: str) -> None:
        self.target.note_formatted()

    @member
    def InvertIfNegative(self) -> object:
        """A chart series' fill's: on cells error 1004, read or set (tests/fixtures/object_members.json)."""
        raise error(1004, "Unable to get the InvertIfNegative property of the Interior class")

    @setter("InvertIfNegative")
    def _set_invert_if_negative(self, value: object) -> None:
        raise error(1004, "Unable to set the InvertIfNegative property of the Interior class")

    def _fills(self) -> list[S.Fill]:
        """The range's different fills. Over several, a gradient reads as no fill, having no colours of the cell's own, and
        beside only other gradients or no fill at all it reads as a gradient does (tests/fixtures/mixed_fills.json)."""
        fills = list({style.fill: None for style in styles_of(self.target)})
        if len(fills) > 1 and any(fill.gradient for fill in fills):
            plain = list({(S.Fill() if fill.gradient else fill): None for fill in fills})
            return [next(fill for fill in fills if fill.gradient)] if plain == [S.Fill()] else plain
        return fills

    def _mixes_gradient(self) -> bool:
        fills = {style.fill for style in styles_of(self.target)}
        return len(fills) > 1 and any(fill.gradient for fill in fills)

    def _write(self, change: Callable[[S.Fill], S.Fill], *, gradient: S.Fill | None = None) -> None:
        def apply(style: S.Style) -> S.Style:
            # A colour or pattern given to a gradient takes the place of it, as one given to no fill would.
            return S.applying(style, "fill", fill=change((gradient or S.Fill()) if style.fill.gradient else style.fill))

        restyle(self.target, apply)

    def gradient(self) -> GradientFill:
        """The gradient every cell of the range has. A range without one has no Gradient to ask."""
        fills = self._fills()
        if self._mixes_gradient() or len(fills) != 1 or not fills[0].gradient:
            raise error(91)
        return GradientFill.parsed(fills[0].gradient)

    def write_fill(self, fill: S.Fill) -> None:
        restyle(self.target, lambda style: S.applying(style, "fill", fill=fill))

    @member
    def Gradient(self) -> object:
        """The range's gradient, Nothing for a fill that is none (tests/fixtures/interior_gradient.json)."""
        fills = self._fills()
        if self._mixes_gradient() or not any(fill.gradient for fill in fills):
            return NOTHING
        return (RectangularGradient if self.gradient().path else LinearGradient)(self)

    def _colored(self, fill: S.Fill, color: S.Color) -> S.Fill:
        """The fill with a new cell colour, as a cell takes one."""
        return with_cell_color(fill, color)

    def _patterned(self, fill: S.Fill, pattern: str) -> S.Fill:
        """The fill with a new pattern, as a cell takes one."""
        return with_pattern(fill, pattern)

    def _answer(self, pick: Callable[[S.Fill], S.Color], what: str, mixed: object) -> object:
        fills = self._fills()
        if fills and fills[0].gradient:
            # A gradient's Interior answers black, automatic, no theme colour (tests/fixtures/interior_gradient.json).
            return {"Color": 0.0, "ColorIndex": _long(XL_AUTOMATIC), "ThemeColor": _long(0)}.get(what, 0.0)
        # A style's automatic pattern colour and a macro's are the one colour, though they are stored apart.
        colors = {S.FOREGROUND if pick is not cell_color and pick(fill) == S.BACKGROUND else pick(fill) for fill in fills}
        if len(colors) != 1:
            return mixed
        color: S.Color | None = next(iter(colors))
        automatic = "FFFFFF" if pick is cell_color else "000000"
        if pick is not cell_color and color == S.BACKGROUND:
            # A cell style's solid fill keeps its pattern colour as the system background: automatic, black.
            color = None
        if what in ("ColorIndex", "ThemeColor") and all(fill.pattern == "none" for fill in fills):
            return _long(XL_NONE)
        if what == "ThemeColor":
            return _long(int(color.value) + 1 if color is not None and color.kind == "theme" else 0)
        return _color_answer(_colors(self.target), color, automatic, what)

    @member
    def Color(self) -> object:
        if self._mixes_gradient() and len(self._fills()) == 1:
            # Gradients beside each other or no fill read as no fill's white.
            return 16777215.0
        return self._answer(cell_color, "Color", 0.0)

    @setter("Color")
    def _set_color(self, value: object) -> None:
        color = S.Color.from_bgr(1 if value is True else _whole(value))
        self._write(lambda fill: self._colored(fill, color))

    @member
    def ColorIndex(self) -> object:
        return self._answer(cell_color, "ColorIndex", NULL)

    @setter("ColorIndex")
    def _set_color_index(self, value: object) -> None:
        wanted = _whole(value)
        if wanted in (XL_NONE, 0):
            self._write(lambda _: S.Fill())
            return
        color = _palette_color(XL_AUTOMATIC if wanted == -1 else wanted) or S.BACKGROUND
        self._write(lambda fill: self._colored(fill, color))

    @member
    def ThemeColor(self) -> object:
        return self._answer(cell_color, "ThemeColor", NULL)

    @setter("ThemeColor")
    def _set_theme_color(self, value: object) -> None:
        if value is NULL:
            self._write(lambda _: S.Fill())
            return
        color = _theme_color(1 if value is True else value)
        self._write(lambda fill: self._colored(fill, color))

    @member
    def TintAndShade(self) -> object:
        return self._answer(cell_color, "TintAndShade", NULL)

    @setter("TintAndShade")
    def _set_tint(self, value: object) -> None:
        tint = _number_tint(value)

        def change(fill: S.Fill) -> S.Fill:
            if fill.pattern == "none":
                return fill
            # An automatic colour keeps its shade and shows no change (tests/fixtures/mixed_fills.json).
            return self._colored(fill, replace(cell_color(fill), tint=tint))

        # A shade given to a gradient leaves a solid fill of the automatic colour.
        self._write(change, gradient=S.Fill(pattern="solid"))

    @member
    def Pattern(self) -> object:
        if self._mixes_gradient():
            return NULL
        fills = self._fills()
        if fills and fills[0].gradient:
            return _long(RECTANGULAR_GRADIENT if self.gradient().path else LINEAR_GRADIENT)
        found = uniform(fill.pattern for fill in fills)
        return found if found is NULL else _long(PATTERNS.get(str(found), 1))

    @setter("Pattern")
    def _set_pattern(self, value: object) -> None:
        if value is NULL:
            return
        wanted = 1 if value is True else int(to_integer(value, "Long"))
        if wanted == 0:
            wanted = XL_NONE
        elif wanted == 2:
            wanted = -4125  # Excel reads 2 as xlGray50
        elif wanted > 18 and wanted not in (LINEAR_GRADIENT, RECTANGULAR_GRADIENT):
            raise error(9)
        if wanted in (LINEAR_GRADIENT, RECTANGULAR_GRADIENT):
            self.write_fill(GradientFill.new(wanted == RECTANGULAR_GRADIENT).fill())
            return
        if wanted == XL_AUTOMATIC:
            wanted = 1  # xlPatternAutomatic is a solid fill
        if wanted not in _PATTERN_OF:
            raise error(9)
        pattern = _PATTERN_OF[wanted]
        self._write(lambda fill: self._patterned(fill, pattern))

    @member
    def PatternColor(self) -> object:
        found = self._answer(pattern_color, "Color", NULL)
        return _long(int(found)) if isinstance(found, float) else found

    @setter("PatternColor")
    def _set_pattern_color(self, value: object) -> None:
        if value is NULL:
            return
        color = S.Color.from_bgr(1 if value is True else _whole(value))
        self._write(lambda fill: self._with_pattern_color(fill, color))

    @staticmethod
    def _with_pattern_color(fill: S.Fill, color: S.Color) -> S.Fill:
        if fill.pattern == "none":
            # A pattern colour given to a cell with no fill makes it solid.
            return S.Fill("solid", foreground=S.BACKGROUND, background=color)
        if fill.pattern == "solid":
            return replace(fill, background=color)
        return replace(fill, foreground=color)

    @member
    def PatternColorIndex(self) -> object:
        return self._answer(pattern_color, "ColorIndex", NULL)

    @setter("PatternColorIndex")
    def _set_pattern_color_index(self, value: object) -> None:
        if value is NULL:
            return
        wanted = _whole(value)
        if wanted in (XL_NONE, 0):
            self._write(lambda _: S.Fill())
            return
        color = _palette_color(XL_AUTOMATIC if wanted == -1 else wanted) or S.FOREGROUND
        self._write(lambda fill: self._with_pattern_color(fill, color))

    @member
    def PatternThemeColor(self) -> object:
        return self._answer(pattern_color, "ThemeColor", _long(-1))

    @setter("PatternThemeColor")
    def _set_pattern_theme_color(self, value: object) -> None:
        if value is NULL:
            return
        color = _theme_color(1 if value is True else value)
        self._write(lambda fill: self._with_pattern_color(fill, color))

    @member
    def PatternTintAndShade(self) -> object:
        return self._answer(pattern_color, "TintAndShade", NULL)

    @setter("PatternTintAndShade")
    def _set_pattern_tint(self, value: object) -> None:
        tint = _number_tint(value)

        def change(fill: S.Fill) -> S.Fill:
            if fill.pattern == "none":
                return fill
            return self._with_pattern_color(fill, replace(pattern_color(fill), tint=tint))

        self._write(change, gradient=S.Fill(pattern="solid"))

    @member
    def Parent(self) -> object:
        return self.target

    @member
    def Application(self) -> object:
        return self.target.sheet.book.application


# --- borders ------------------------------------------------------------------------------------------


def own_side(sheet: Worksheet, row: int, column: int, side: str) -> S.Side:
    side_of: S.Side = getattr(sheet.style_at(row, column).border, side)
    return side_of


def effective_side(sheet: Worksheet, row: int, column: int, side: str) -> S.Side:
    """The edge a cell shows: its own side, else its neighbour's side facing it.

    Two cells can both draw the edge between them where their cell styles
    give it -- a macro's border clears the neighbour's -- and then the
    stronger line shows, and between two of one line style the darker
    colour (tests/fixtures/cell_styles/shared_edges.json).
    """
    mine = own_side(sheet, row, column, side)
    opposite, down, across = _OPPOSITE[side]
    row, column = row + down, column + across
    theirs = own_side(sheet, row, column, opposite) if 1 <= row <= MAX_ROWS and 1 <= column <= MAX_COLUMNS \
        else S.NO_SIDE
    if mine.style and theirs.style and mine != theirs:
        return _stronger(sheet.book.stylesheet.colors, mine, theirs)
    return mine if mine.style else theirs if theirs.style else S.NO_SIDE


#: The file's line styles from the weakest to the one that shows over every other on an edge two cells draw.
_LINE_STRENGTH: Final = ("hair", "dashDotDot", "dashDot", "dotted", "dashed", "thin", "mediumDashDotDot",
                         "slantDashDot", "mediumDashDot", "mediumDashed", "medium", "thick", "double")


def _stronger(colors: S.Colors, one: S.Side, other: S.Side) -> S.Side:
    """Which of two sides shows on an edge: the stronger line style, then the darker colour, 2R + 5G + B, then the one with
    more blue, then more red (tests/fixtures/border_gaps.json)."""

    def strength(side: S.Side) -> tuple[int, int, int, int]:
        rrggbb = colors.rrggbb(side.color, "000000")
        red, green, blue = (int(rrggbb[index:index + 2], 16) for index in (0, 2, 4))
        return _LINE_STRENGTH.index(side.style) if side.style in _LINE_STRENGTH else -1, -(2 * red + 5 * green + blue), blue, red

    return one if strength(one) >= strength(other) else other


def _diagonal(border: S.Border, index: int) -> S.Side:
    shown = border.diagonal_down if index == 5 else border.diagonal_up
    return border.diagonal if shown else S.NO_SIDE


def _row_style(sheet: Worksheet, row: int) -> S.Style | None:
    record = sheet.dims.rows.get(row)
    return record.style if record is not None else None


def _edge_places(area: Area, name: str) -> list[tuple[int, int]]:
    """The cells along one edge of an area."""
    if name in ("top", "bottom"):
        row = area.top if name == "top" else area.bottom
        return [(row, column) for column in range(area.left, area.right + 1)]
    column = area.left if name == "left" else area.right
    return [(row, column) for row in range(area.top, area.bottom + 1)]


def _held_rows_and_columns(sheet: Worksheet) -> tuple[set[int], int, int]:
    """The rows holding a cell or a row record, and the first and last columns holding a cell, as an edge set on
    several areas sees them: a cell with a line holds the cells to its left, its right and below it too."""
    rows = set(sheet.dims.rows)
    for row, record in sheet.dims.rows.items():
        border = record.style.border if record.style is not None else None
        if border is not None and row < MAX_ROWS and any(side.style for side in (border.left, border.top, border.bottom, border.right)):
            rows.add(row + 1)
    columns: list[int] = []
    for column, record in sheet.dims.columns.items():
        # A formatted column holds the columns beside it, with a line or none (tests/fixtures/border_neighbours.json).
        if record.style is not None:
            columns += [max(column - 1, 1), column, min(column + 1, MAX_COLUMNS)]
    # Cells dropped since UsedRange was last read still hold, as Excel keeps them until then (probe 28).
    held = [((row, column), sheet.style_at(row, column)) for row, column in sheet.cells_]
    held += [(place, style) for place, style in sheet.unread_dropped.items() if place not in sheet.cells_]
    for (row, column), style in held:
        rows.add(row)
        columns.append(column)
        border = style.border
        if any(side.style for side in (border.left, border.top, border.bottom, border.right)):
            if row < MAX_ROWS:
                rows.add(row + 1)
            columns += [max(column - 1, 1), min(column + 1, MAX_COLUMNS)]
    if not columns:
        return rows, MAX_COLUMNS + 1, 0
    return rows, min(columns), max(columns)


def _every_column_formatted(sheet: Worksheet) -> bool:
    """Whether every column of the sheet has a format of its own, as a whole sheet's format gives them."""
    return sum(sheet.dims.column_groups().values()) >= MAX_COLUMNS


def _one_line(sides: list[S.Side]) -> S.Side:
    """The line every place along an edge shows, or none where they differ."""
    return sides[0] if len(set(sides)) == 1 else S.NO_SIDE


def _leaves_lines(change: Callable[[S.Side], S.Side]) -> bool:
    """Whether a change leaves a line and no line alone, as no colour does."""
    sample = S.Side("mediumDashDot", S.Color("auto"))
    return change(sample) == sample and change(S.NO_SIDE) == S.NO_SIDE


def _only_colour(change: Callable[[S.Side], S.Side]) -> bool:
    """Whether a change leaves a line's style alone."""
    return not _row_formats.changes_line(change) and change(S.NO_SIDE) != S.NO_SIDE


def _shared_diagonal(border: S.Border) -> S.Side:
    """The one line a cell's two diagonals share, if either shows it."""
    return border.diagonal if border.diagonal_up or border.diagonal_down else S.NO_SIDE


def with_diagonal(border: S.Border, index: int, change: Callable[[S.Side], S.Side]) -> S.Border:
    """A border with one diagonal changed.

    Both diagonals share one line: xlDiagonalDown (5) and xlDiagonalUp (6)
    only say which of them show it.
    """
    # A colour changes the line the two share; a line or a weight starts from this diagonal's own.
    side = change(_shared_diagonal(border) if _only_colour(change) else _diagonal(border, index))
    up, down = border.diagonal_up, border.diagonal_down
    if index == 6:
        up = bool(side.style)
    else:
        down = bool(side.style)
    shared = side if side.style else (border.diagonal if up or down else S.NO_SIDE)
    return replace(border, diagonal=shared, diagonal_up=up, diagonal_down=down)


def _many_diagonals(first: S.Border, shown: Iterable[S.Side], index: int, change: Callable[[S.Side], S.Side]) -> Callable[[S.Border], S.Border] | None:
    """What a diagonal set on several cells does to each: they take one line, from what they show together, each keeping
    its other diagonal, which then shows that line too. A colour also brings whichever the first cell shows. A change that
    leaves a line and no line alone, no colour, does nothing where the first cell has a line, and else takes that diagonal off
    them all (tests/fixtures/border_gaps.json)."""
    if _leaves_lines(change):
        if _diagonal(first, index).style:
            return None
        line = S.NO_SIDE
    else:
        sides = list(shown)
        line = change(sides[0] if len(set(sides)) == 1 else S.Side(sides[0].style or "thin", S.Color("auto")))
    colour_only = _only_colour(change)

    def applied(border: S.Border) -> S.Border:
        up, down = border.diagonal_up, border.diagonal_down
        if colour_only:
            up, down = up or first.diagonal_up, down or first.diagonal_down
        if index == 6:
            up = bool(line.style)
        else:
            down = bool(line.style)
        shared = line if line.style else (border.diagonal if up or down else S.NO_SIDE)
        return replace(border, diagonal=shared, diagonal_up=up, diagonal_down=down)

    return applied



def _touch_cells(sheet: Worksheet, area: Area) -> None:
    """Each cell of an area given the border part as it stands: changed in nothing, but a cell of its own."""
    for row in range(area.top, area.bottom + 1):
        for column in range(area.left, area.right + 1):
            style = sheet.style_at(row, column)
            sheet.restyle(row, column, S.applying(style, "border"))


def change_side(sheet: Worksheet, row: int, column: int, index: int, change: Callable[[S.Side], S.Side],
                *, clear_neighbour: bool = True) -> None:
    """Set one edge of one cell the way Excel does it."""
    style = sheet.style_at(row, column)
    sides = {name: effective_side(sheet, row, column, name) for name in ("left", "right", "top", "bottom")}
    border = replace(style.border, **sides)
    if index in (5, 6):
        sheet.restyle(row, column, S.applying(style, "border", border=with_diagonal(border, index, change)))
        return
    name = EDGES[index]
    border = replace(border, **{name: change(getattr(border, name))})
    sheet.restyle(row, column, S.applying(style, "border", border=border))
    if not clear_neighbour:
        return
    opposite, down, across = _OPPOSITE[name]
    row, column = row + down, column + across
    # The cell above is cleared where it is a cell or its column has a format, short of a format on every column, as a
    # whole sheet's is (tests/fixtures/border_union.json).
    if 1 <= row <= MAX_ROWS and 1 <= column <= MAX_COLUMNS and own_side(sheet, row, column, opposite).style and (
            (row, column) in sheet.cells_ or (sheet.dims.column_style(column) is not None and not _every_column_formatted(sheet)
                                              if down < 0 else across < 0 and _row_style(sheet, row) is not None)):
        theirs = sheet.style_at(row, column)
        cleared = replace(theirs.border, **{opposite: S.NO_SIDE})
        sheet.restyle(row, column, S.applying(theirs, "border", border=cleared))


def _coloured(side: S.Side) -> bool:
    """A line with a colour of its own, not the automatic one however it is spelled."""
    return bool(side.style) and side.color is not None and side.color.kind != "auto" and side.color != S.FOREGROUND


def _automatic(side: S.Side) -> S.Side:
    """A line in the automatic colour, which Excel writes ``indexed="64"`` here; no line stays none
    (tests/fixtures/row_formats/row_formats.json)."""
    return S.Side(side.style, S.FOREGROUND) if side.style else side


def inside_current(upper: S.Side, lower: S.Side) -> S.Side:
    """What an inside border between two cells is before a change, from the sides each one stores.

    When only one of them stores it, Excel keeps its line and weight but
    not its colour, which becomes automatic and is written ``auto="1"``.
    When they store different lines it does the same with the first's
    (tests/fixtures/border_gaps.json).
    """
    if upper == lower:
        return upper
    found = upper if upper.style else lower
    return S.Side(found.style, S.Color("auto"))


def with_line_style(side: S.Side, line_style: int) -> S.Side:
    if line_style == XL_NONE:
        return S.NO_SIDE
    if line_style not in _DEFAULT_WEIGHT:
        raise error(1004, "Unable to set the LineStyle property of the Border class")
    weight = LINES.get(side.style, (1, 2))[1] if side.style else 2
    if (line_style, weight) not in _STYLE_OF:
        weight = _DEFAULT_WEIGHT[line_style]
    return S.Side(_STYLE_OF[(line_style, weight)], side.color or S.FOREGROUND)


def with_weight(side: S.Side, weight: int) -> S.Side:
    if weight == 3:
        weight = -4138  # Excel reads 3 as xlMedium
    if weight not in _WEIGHTS:
        raise error(1004, "Unable to set the Weight property of the Border class")
    line = LINES.get(side.style, (1, 2))[0] if side.style else 1
    if (line, weight) not in _STYLE_OF:
        line = 1
    return S.Side(_STYLE_OF[(line, weight)], side.color or S.FOREGROUND)


def with_side_color(side: S.Side, color: S.Color) -> S.Side:
    return S.Side(side.style or "thin", color)


def side_answer(colors: S.Colors, side: S.Side, what: str) -> object:
    if what == "LineStyle":
        return _long(LINES.get(side.style, (1, 2))[0] if side.style else XL_NONE)
    if what == "Weight":
        return _long(LINES.get(side.style, (1, 2))[1] if side.style else 2)
    if not side.style:
        return {"Color": 0.0, "ColorIndex": _long(XL_NONE)}.get(what, NULL)
    return _color_answer(colors, side.color, "000000", what)


def side_change(what: str, value: object) -> Callable[[S.Side], S.Side]:
    """How setting one Border property changes a side. Null changes nothing (tests/fixtures/format_properties.json),
    though Excel ends on Weight or LineStyle = Null, so those two are not measured."""
    if value is NULL:
        return lambda side: side
    if what == "LineStyle":
        line_style = 1 if value is True else int(cast(int, _refused(value, "LineStyle property of the Border class")))
        line_style = {0: XL_NONE, 2: -4115}.get(line_style, line_style)
        return lambda side: with_line_style(side, line_style)
    if what == "Weight":
        weight = 1 if value is True else int(cast("int", _refused(value, "Weight property of the Border class")))
        return lambda side: with_weight(side, weight)
    if what == "Color":
        if value is True:
            raise error(1004, "Unable to set the Color property of the Border class")
        number = int(to_integer(value, "Long"))
        if number == -1:
            return lambda side: side
        color = S.Color.from_bgr(number)
        return lambda side: with_side_color(side, color)
    if what == "ColorIndex":
        # Null, True and -1 change nothing on one border; 0 and Empty are automatic
        # (tests/fixtures/format_properties.json).
        wanted = _whole(value)
        if wanted in (XL_NONE, -1):
            return lambda side: side
        palette = _palette_color(XL_AUTOMATIC if wanted == 0 else wanted) or S.FOREGROUND
        return lambda side: with_side_color(side, palette)
    if what == "ThemeColor":
        theme = _theme_color(value)
        return lambda side: with_side_color(side, theme)
    tint = _number_tint(value)

    def tinted(side: S.Side) -> S.Side:
        # A tint draws a missing border, but only an RGB or theme colour takes it.
        if not side.style:
            return S.Side("thin", S.FOREGROUND)
        if side.color is None or side.color.kind not in ("rgb", "theme"):
            return side
        return S.Side(side.style, replace(side.color, tint=tint))

    return tinted


def _exactly(side: S.Side) -> Callable[[S.Side], S.Side]:
    return lambda _: side


def _inside_pairs(area: Area, index: int) -> list[tuple[tuple[int, int], tuple[int, int]]]:
    """The cells either side of each inside edge: above and below for xlInsideHorizontal, else left and right."""
    if index == 12:
        return [((row, column), (row + 1, column)) for row in range(area.top, area.bottom)
                for column in range(area.left, area.right + 1)]
    return [((row, column), (row, column + 1)) for row in range(area.top, area.bottom + 1)
            for column in range(area.left, area.right)]


class Border(ExcelObject):
    """One edge, one inside edge or one diagonal of a range."""

    vba_type_name = "Border"

    def __init__(self, target: Range, index: int, *, together: bool = False, collection: bool = False) -> None:
        self.target = target
        self.index = index
        # Set as one of the Borders collection's or BorderAround's edges, which on whole rows or columns leave the
        # neighbours' facing sides alone.
        self.together = together
        # Set as one of the Borders collection's, which draws even where an edge set alone draws nothing (_wide).
        self.collection = collection

    def guard_set(self, member: str) -> None:
        from pyopenvba.apps.excel._protection import check_format_set

        check_format_set(self.target.sheet, self.vba_type_name, member)

    def after_set(self, member: str) -> None:
        self.target.note_formatted()

    def side(self) -> S.Side:
        """What the range answers for this border: its first cell along a top or left edge, its last along a bottom or
        right one (tests/fixtures/format_properties.json)."""
        sheet, area = self.target.sheet, self.target.first
        if self.index in EDGES:
            name = EDGES[self.index]
            last = name in ("bottom", "right")
            kind = _row_formats.whole(area)
            # Whole rows read their right edge in their first row's first column, whole columns their bottom edge in their
            # first column's first row, and the sheet both in A1 (tests/fixtures/border_gaps.json,
            # tests/fixtures/used_range.json, tests/fixtures/border_rounds.json).
            first = ((kind == "rows" and name == "right") or (kind == "columns" and name == "bottom")
                     or (kind == "sheet" and last))
            if first:
                # What that cell stores, not a neighbour's line showing there.
                return own_side(sheet, area.top, area.left, name)
            row = area.top if not last else area.bottom
            column = area.left if not last else area.right
            return effective_side(sheet, row, column, name)
        if self.index in (11, 12):
            # What the first cell stores on that side, whatever the next cell's shows (tests/fixtures/border_gaps.json).
            name = "right" if self.index == 11 else "bottom"
            if (area.columns if self.index == 11 else area.rows) <= 1:
                return S.NO_SIDE
            return own_side(sheet, area.top, area.left, name)
        return _diagonal(sheet.style_at(area.top, area.left).border, self.index)

    def _many_diagonals(self, areas: list[Area], change: Callable[[S.Side], S.Side]) -> None:
        sheet = self.target.sheet
        index = self.index

        def read(border: S.Border) -> S.Side:
            return _shared_diagonal(border) if _only_colour(change) else _diagonal(border, index)

        shown = [read(sheet.style_at(areas[0].top, areas[0].left).border)]
        shown += [read(style.border) for area in areas for style in _row_formats.distinct_styles(sheet, area)]
        apply = _many_diagonals(sheet.style_at(areas[0].top, areas[0].left).border, shown, self.index, change)
        if apply is None:
            return
        def restyled(style: S.Style) -> S.Style:
            return S.applying(style, "border", border=apply(style.border))

        for area in areas:
            if not _row_formats.format_area(sheet, area, restyled):
                for row in range(area.top, area.bottom + 1):
                    for column in range(area.left, area.right + 1):
                        sheet.restyle(row, column, restyled(sheet.style_at(row, column)))

    def answer(self, what: str) -> object:
        if self.index in (5, 6) and self.target.first.rows * self.target.first.columns > 1:
            # On several cells a diagonal's colour reads as none, whatever they hold (tests/fixtures/border_gaps.json).
            if what == "Color":
                return 0.0
            if what == "ColorIndex":
                return VBAInt(-4142, "Long")
            if what in ("ThemeColor", "TintAndShade"):
                return NULL
        first = self.target.first
        side = self.side()
        along_whole = self.index in EDGES and _row_formats.whole(first)
        inside = self.index in (11, 12) and not _row_formats.whole(first) and first.rows * first.columns > 2
        if (along_whole or inside) and not side.style:
            # The automatic colour is one colour however it is spelled (see S.same_automatic).
            shown = {S.Side(each.style, S.FOREGROUND) if each.color is not None and each.color.kind == "auto" else each
                     for each in self.sides()}
            if len(shown) > 1:
                # Along whole rows or columns, or an inside border, whose lines differ, where the first shows none
                # (tests/fixtures/border_gaps.json, tests/fixtures/border_rounds.json).
                answers: dict[str, object] = {"LineStyle": VBAInt(-4142, "Long"), "Weight": VBAInt(2, "Long"), "Color": 0.0, "ColorIndex": VBAInt(-4142, "Long")}
                return answers.get(what, NULL)
        return side_answer(_colors(self.target), side, what)

    def assign(self, what: str, value: object) -> None:
        self.apply(side_change(what, value))

    def apply(self, change: Callable[[S.Side], S.Side]) -> None:
        """Set the border on each area -- each visible area, on a filtered sheet, measured for the bottom edge."""
        with _row_formats.one_statement(self.target.sheet):
            self._apply(change)

    def _apply(self, change: Callable[[S.Side], S.Side]) -> None:
        sheet = self.target.sheet
        visible = visible_areas(self.target)
        areas = visible or self.target.areas
        if not visible and len(areas) == 1 and _row_formats.border_down(sheet, areas[0], self.index, change,
                                                                        together=self.together):
            return
        _row_formats.refuse_past_half(areas)
        if not self.collection:
            _row_formats.refuse_wide_border(sheet, areas, self.index, alone=not self.together)
        if self.index not in (5, 6) and _leaves_lines(change) and all(_row_formats.whole(area) for area in areas):
            # No colour along whole rows or columns changes nothing where the border reads a line, and otherwise takes
            # every line along it away (tests/fixtures/border_gaps.json, tests/fixtures/border_rounds.json).
            if self.side().style:
                return
            change = _exactly(S.NO_SIDE)
        elif self.index in EDGES and _leaves_lines(change) and len(areas) == 1:
            # Along several cells no colour changes nothing, not even which cells hold a format, where the edge reads a
            # line: from its last cell for a bottom or right edge, else from its first (tests/fixtures/used_range.json).
            name = EDGES[self.index]
            places = _edge_places(areas[0], name)
            if len(places) > 1:
                row, column = places[-1] if name in ("bottom", "right") else places[0]
                if effective_side(sheet, row, column, name).style:
                    return
        elif (self.index in (11, 12) and _leaves_lines(change) and len(areas) == 1 and not self.collection
              and not _row_formats.whole(areas[0]) and (areas[0].columns if self.index == 11 else areas[0].rows) > 2):
            # Across several pairs, no colour on an inside border changes nothing where its first pair shows a line, and
            # takes every line between the cells away where it shows none (probe 26).
            if self.side().style:
                return
            change = _exactly(S.NO_SIDE)
        if self.index in EDGES and not self.collection:
            # An edge set alone across more than half the sheet to its last column or row can draw nothing
            # (tests/fixtures/used_range.json).
            areas = [area for area in areas if not _row_formats.edge_past_half(sheet, area, self.index)]
            if not areas:
                return
        if self.index in (5, 6) and (len(areas) > 1 or areas[0].rows * areas[0].columns > 1):
            # A diagonal on a union first copies outlines to its later areas as an edge does, whatever it sets
            # (tests/fixtures/border_union.json).
            block = sheet.used_bounds()
            self._copy_outlines(areas)
            self._many_diagonals(areas, change)
            last = areas[0]
            if (len(areas) == 1 and _row_formats.whole(last) == "columns" and last.left == MAX_COLUMNS
                    and block is not None and block[1] == 1 and block[3] == MAX_COLUMNS):
                # On the last column, with the used block across every column, the column loses its left line, in
                # its format and its cells (probe 29).
                _row_formats.format_columns(sheet, MAX_COLUMNS, MAX_COLUMNS,
                                            lambda style: S.applying(style, "border", border=replace(style.border, left=S.NO_SIDE)))
            return
        parts = [area for area in areas if not _row_formats.border_area(sheet, area, self.index, change, together=self.together)]
        _within_limit(parts)
        if self.index in EDGES and len(parts) > 1:
            self._across_areas(parts, change)
            return
        # A bottom or right edge on several rows of cells, with the used block reaching below them, gives each of the rows
        # the left line the first cell has of its own (probe 29).
        block = sheet.used_bounds() if self.index in (9, 10) and len(parts) == 1 and parts[0].rows > 1 else None
        first_left = own_side(sheet, parts[0].top, parts[0].left, "left") if block is not None else S.NO_SIDE
        if self.index in EDGES or self.index in (11, 12):
            self._touch(parts)
        if block is not None and block[2] > parts[0].bottom and first_left.style:
            for row in range(parts[0].top + 1, parts[0].bottom + 1):
                change_side(sheet, row, parts[0].left, 7, _exactly(first_left), clear_neighbour=False)
        for area in parts:
            if self.index in (5, 6):
                for row in range(area.top, area.bottom + 1):
                    for column in range(area.left, area.right + 1):
                        change_side(sheet, row, column, self.index, change)
            elif self.index in EDGES:
                name = EDGES[self.index]
                places = _edge_places(area, name)
                # Along several cells one line goes on all, from what they show together (tests/fixtures/border_gaps.json).
                one = change if len(places) == 1 or _leaves_lines(change) else _exactly(change(_row_formats.current_side(
                    (effective_side(sheet, row, column, name) for row, column in places), last=name in ("bottom", "right"))))
                for row, column in places:
                    change_side(sheet, row, column, self.index, one)
            else:
                # An inside border is written on both of the cells it separates, one line on all of them.
                pairs = _inside_pairs(area, self.index)
                first, second = (9, 8) if self.index == 12 else (10, 7)
                if _leaves_lines(change):
                    continue
                wanted = change(_row_formats.pairs_current(
                    [(own_side(sheet, row, column, EDGES[first]), own_side(sheet, other_row, other_column, EDGES[second]))
                     for (row, column), (other_row, other_column) in pairs])) if pairs else S.NO_SIDE
                for (row, column), (other_row, other_column) in pairs:
                    change_side(sheet, row, column, first, _exactly(wanted), clear_neighbour=False)
                    change_side(sheet, other_row, other_column, second, _exactly(wanted), clear_neighbour=False)

    def _across_areas(self, parts: list[Area], change: Callable[[S.Side], S.Side]) -> None:
        """An edge set on several areas (tests/fixtures/border_gaps.json).

        One line goes along every area, from the first area's line where they differ. No colour does nothing at all
        where the first place stores a line, and otherwise takes every line away.

        Before that, each later area takes the edges of the area before it that show one line all along, on its own
        outline (tests/fixtures/border_union.json): its top and bottom where all its columns lie outside the columns
        the sheet holds cells in, and its left and right where none of its rows holds a cell or a row record. A cell
        with a line holds its neighbours to the left, to the right and below as well."""
        sheet, name = self.target.sheet, EDGES[self.index]
        places = [place for area in parts for place in _edge_places(area, name)]
        # The first area's edge reads from its first place, or its last for a bottom or right edge.
        first_places = _edge_places(parts[0], name)
        reads = first_places[-1] if name in ("bottom", "right") else first_places[0]
        if _leaves_lines(change) and effective_side(sheet, *reads, name).style:
            self._touch(parts)
            return
        # The later areas copy from the sheet as it stood, before the set made cells of them.
        self._copy_outlines(parts)
        self._touch(parts)
        found = [effective_side(sheet, row, column, name) for row, column in places]
        current = found[0] if len(set(found)) == 1 else S.Side(effective_side(sheet, *reads, name).style or "thin", S.Color("auto"))
        new = S.NO_SIDE if _leaves_lines(change) else change(current)
        for row, column in places:
            change_side(sheet, row, column, self.index, _exactly(new))

    def _touch(self, parts: list[Area]) -> None:
        """Every cell of the range takes the border part, along the border or not, so each counts toward UsedRange until
        a save (tests/fixtures/used_range.json)."""
        for area in parts:
            _touch_cells(self.target.sheet, area)

    def _copy_outlines(self, parts: list[Area]) -> None:
        """Each later area of a union takes the edges of the area before it that show one line all along, as
        _across_areas tells."""
        sheet = self.target.sheet
        for before, area in zip(parts, parts[1:]):
            outline = {edge: _one_line([effective_side(sheet, row, column, edge) for row, column in _edge_places(before, edge)])
                       for edge in ("left", "top", "bottom", "right")}
            rows, left, right = _held_rows_and_columns(sheet)
            across = area.right < left or area.left > right
            down = not any(area.top <= row <= area.bottom for row in rows)
            for edge, taken in (("top", across), ("bottom", across), ("left", down), ("right", down)):
                if taken:
                    for row, column in _edge_places(area, edge):
                        change_side(sheet, row, column, _INDEX_OF_EDGE[edge], _exactly(outline[edge]))

    def sides(self) -> list[S.Side]:
        """Every side along this border, which a property of the whole collection answers over."""
        sheet, area = self.target.sheet, self.target.first
        # Along a whole row or column most positions stand for each other: a sample of them answers.
        columns = (range(area.left, area.right + 1) if area.columns <= 4096 else
                   _row_formats.sample_columns(sheet, area.left, area.right, area.top, area.bottom))
        rows = (range(area.top, area.bottom + 1) if area.rows <= 4096 else
                _row_formats.sample_rows(sheet, area.top, area.bottom, area.left, area.right))
        if self.index in EDGES:
            name = EDGES[self.index]
            if name in ("top", "bottom"):
                row = area.top if name == "top" else area.bottom
                return [effective_side(sheet, row, column, name) for column in columns]
            column = area.left if name == "left" else area.right
            return [effective_side(sheet, row, column, name) for row in rows]
        if self.index == 12:
            return [effective_side(sheet, row, column, "bottom") for row in rows if row < area.bottom
                    for column in columns]
        return [effective_side(sheet, row, column, "right") for row in rows for column in columns
                if column < area.right]

    @member
    def LineStyle(self) -> object:
        return self.answer("LineStyle")

    @setter("LineStyle")
    def _set_line_style(self, value: object) -> None:
        self.assign("LineStyle", value)

    @member
    def Weight(self) -> object:
        return self.answer("Weight")

    @setter("Weight")
    def _set_weight(self, value: object) -> None:
        self.assign("Weight", value)

    @member
    def Color(self) -> object:
        return self.answer("Color")

    @setter("Color")
    def _set_color(self, value: object) -> None:
        self.assign("Color", value)

    @member
    def ColorIndex(self) -> object:
        return self.answer("ColorIndex")

    @setter("ColorIndex")
    def _set_color_index(self, value: object) -> None:
        self.assign("ColorIndex", value)

    @member
    def ThemeColor(self) -> object:
        return self.answer("ThemeColor")

    @setter("ThemeColor")
    def _set_theme_color(self, value: object) -> None:
        self.assign("ThemeColor", value)

    @member
    def TintAndShade(self) -> object:
        return self.answer("TintAndShade")

    @setter("TintAndShade")
    def _set_tint(self, value: object) -> None:
        self.assign("TintAndShade", value)

    @member
    def Parent(self) -> object:
        return self.target

    @member
    def Application(self) -> object:
        return self.target.sheet.book.application


class Borders(VBACollection, ItemDefault, ExcelObject):
    """A range's borders: Borders(xlEdgeTop) is one, a property set here sets the edges and insides."""

    vba_type_name = "Borders"

    def __init__(self, target: Range) -> None:
        self.target = target

    def guard_set(self, member: str) -> None:
        from pyopenvba.apps.excel._protection import check_format_set

        check_format_set(self.target.sheet, self.vba_type_name, member)

    def after_set(self, member: str) -> None:
        self.target.note_formatted()

    def vba_items(self) -> list[object]:
        return [Border(self.target, index) for index in (7, 8, 9, 10, 5, 6)]

    def vba_lookup(self, index: object, items: list[object]) -> object:
        number = int(to_integer(index, "Long"))
        if number not in _INDEX:
            raise error(1004, "Unable to get the Item property of the Borders class")
        return Border(self.target, _INDEX[number])

    def _indexes(self) -> list[int]:
        """The borders a property of the collection covers: the edges, and the insides a range has."""
        area = self.target.first
        found = [7, 8, 9, 10]
        if area.columns > 1:
            found.append(11)
        if area.rows > 1:
            found.append(12)
        return found

    def _all(self, what: str) -> object:
        """Every cell along every edge and inside edge; mixed is Null, and a mixed Color is 0."""
        colors = _colors(self.target)
        sides = self._record_sides() or [side for index in self._indexes() for side in Border(self.target, index).sides()]
        if what in ("ColorIndex", "ThemeColor", "TintAndShade"):
            # These answer the first edge when the edges differ (tests/fixtures/format_properties.json).
            return side_answer(colors, sides[0], what)
        if what == "Weight" and any(side.style for side in sides) and not all(side.style for side in sides):
            return NULL
        found = uniform(side_answer(colors, side, what) for side in sides)
        return 0.0 if found is NULL and what == "Color" else found

    def _record_sides(self) -> list[S.Side]:
        """Over whole rows or whole columns, the sides their own formats give, which the collection answers over whatever
        cells across them show (tests/fixtures/border_neighbours.json); none for any other range."""
        sheet, area = self.target.sheet, self.target.first
        kind = _row_formats.whole(area)
        if kind not in ("rows", "columns"):
            return []
        base = _row_formats.sheet_format(sheet)
        if kind == "columns":
            styles = [sheet.dims.column_style(column) or base for column in range(area.left, area.right + 1)]
        else:
            def row_style(row: int) -> S.Style:
                record = sheet.dims.rows.get(row)
                return record.style if record is not None and record.style is not None else base

            # The first and last rows in place, the rows between them standing for each other by their formats.
            between = [record.style for row, record in sorted(sheet.dims.rows.items())
                       if area.top < row < area.bottom and record.style is not None]
            styles = [row_style(area.top)] + between + ([base] if len(between) < area.rows - 2 else []) + (
                [row_style(area.bottom)] if area.rows > 1 else [])
        borders = [style.border for style in styles]
        found: dict[int, list[S.Side]] = {
            7: [borders[0].left] if kind == "columns" else [b.left for b in borders],
            10: [borders[-1].right] if kind == "columns" else [b.right for b in borders],
            8: [b.top for b in borders] if kind == "columns" else [borders[0].top],
            9: [b.bottom for b in borders] if kind == "columns" else [borders[-1].bottom],
            11: [side for b in borders for side in (b.left, b.right)],
            12: [side for b in borders for side in (b.top, b.bottom)]}
        return [side for index in self._indexes() for side in found[index]]

    def _set_all(self, what: str, value: object) -> None:
        with _row_formats.one_statement(self.target.sheet):
            self._set_each(what, value)

    def _set_each(self, what: str, value: object) -> None:
        # A colour set over the whole collection, whatever the colour, marks the fill applied as well: an invisible
        # difference that keeps a cell apart from a row or column format otherwise equal to its own, and that Excel
        # writes as applyFill (tests/fixtures/used_range.json).
        colour = what in ("Color", "ColorIndex")
        if what == "ColorIndex" and value is not NULL and _whole(value) in (XL_NONE, -1):
            # Over the whole collection these take the lines away (tests/fixtures/format_properties.json).
            what, value = "LineStyle", XL_NONE
        elif what == "Color" and value is not NULL and value is not True and int(to_integer(value, "Long")) == -1:
            what, value = "ColorIndex", XL_AUTOMATIC
        # A line style or weight set through the collection draws a horizontal line in the automatic colour, whatever colour
        # it had, where the range spans more than one row, and a vertical line where it spans more than one column
        # (tests/fixtures/used_range.json, tests/fixtures/border_rounds.json).
        restyling = what in ("LineStyle", "Weight")
        for index in self._indexes():
            border = Border(self.target, index, together=True, collection=True)
            horizontal = index in (8, 9, 12)
            # The colour stays where the lines run across every row (horizontal) or every column (vertical): a column's
            # inside horizontals, a row's inside verticals (probe 27); two rows' inside horizontal goes automatic
            # (round 16002 #109).
            keeps = all((area.rows == MAX_ROWS) if horizontal else (area.columns == MAX_COLUMNS) for area in self.target.areas)
            if restyling and any((area.rows if horizontal else area.columns) > 1 for area in self.target.areas):
                change = side_change(what, value)
                border.apply(lambda side, change=change, keeps=keeps: change(side)  # type: ignore[misc]
                             if keeps and _coloured(side) else _automatic(change(side)))
            else:
                border.assign(what, value)
        if colour:
            restyle(self.target, lambda style: S.applying(style, "fill"))

    @member
    def LineStyle(self) -> object:
        return self._all("LineStyle")

    @setter("LineStyle")
    def _set_line_style(self, value: object) -> None:
        self._set_all("LineStyle", value)

    @member
    def Value(self) -> object:
        return self._all("LineStyle")

    @setter("Value")
    def _set_value(self, value: object) -> None:
        self._set_all("LineStyle", value)

    @member
    def Weight(self) -> object:
        return self._all("Weight")

    @setter("Weight")
    def _set_weight(self, value: object) -> None:
        self._set_all("Weight", value)

    @member
    def Color(self) -> object:
        return self._all("Color")

    @setter("Color")
    def _set_color(self, value: object) -> None:
        self._set_all("Color", value)

    @member
    def ColorIndex(self) -> object:
        return self._all("ColorIndex")

    @setter("ColorIndex")
    def _set_color_index(self, value: object) -> None:
        self._set_all("ColorIndex", value)

    @member
    def ThemeColor(self) -> object:
        return self._all("ThemeColor")

    @setter("ThemeColor")
    def _set_theme_color(self, value: object) -> None:
        self._set_all("ThemeColor", value)

    @member
    def TintAndShade(self) -> object:
        return self._all("TintAndShade")

    @setter("TintAndShade")
    def _set_tint(self, value: object) -> None:
        self._set_all("TintAndShade", value)

    @member
    def Parent(self) -> object:
        return self.target

    @member
    def Application(self) -> object:
        return self.target.sheet.book.application


def border_around(target: Range, line_style: object, weight: object, color_index: object, color: object,
                  theme_color: object) -> None:
    """Range.BorderAround: the four edges, each set to the line, weight and colour given."""
    for index in (7, 8, 9, 10):
        border = Border(target, index, together=True)
        border.assign("LineStyle", 1 if line_style is MISSING else line_style)
        for what, given in (("Weight", weight), ("ColorIndex", color_index), ("Color", color),
                            ("ThemeColor", theme_color)):
            if given is not MISSING:
                border.assign(what, given)


# --- alignment and protection -------------------------------------------------------------------------


def read_alignment(target: Range, what: str) -> object:
    values = [alignment_answer(style, what) for style in styles_of(target)]
    # A range that differs answers Null, but its first cell for ReadingOrder (tests/fixtures/format_properties.json).
    return values[0] if what == "ReadingOrder" and values else uniform(values)


def alignment_answer(style: S.Style, what: str) -> object:
    alignment = style.alignment
    if what == "HorizontalAlignment":
        return _long(HORIZONTAL.get(alignment.horizontal, 1))
    if what == "VerticalAlignment":
        return _long(VERTICAL.get(alignment.vertical, -4107))
    if what == "WrapText":
        return alignment.wrap
    if what == "ShrinkToFit":
        return alignment.shrink
    if what == "AddIndent":
        return alignment.justify_last_line
    if what == "IndentLevel":
        return _long(alignment.indent)
    if what == "ReadingOrder":
        return _long(_READING.get(alignment.reading_order, -5002))
    if what == "Orientation":
        rotation = alignment.text_rotation
        special = {0: -4128, 255: -4166, 90: -4171, 180: -4170}
        return _long(special.get(rotation, rotation if rotation <= 90 else 90 - rotation))
    if what == "Locked":
        return style.protection.locked
    return style.protection.hidden


def write_alignment(target: Range, what: str, value: object) -> None:
    if what in ("Locked", "FormulaHidden"):
        on = _switch(value, what)
        field_name = "locked" if what == "Locked" else "hidden"
        restyle(target, lambda style: S.applying(style, "protection",
                                                 protection=replace(style.protection, **{field_name: on})))
        return
    change = alignment_change(what, value)

    def changed(alignment: S.Alignment) -> S.Alignment:
        # A cell cannot be both indented and turned, where a style can: indenting straightens it, and turning an
        # indented cell does nothing (tests/fixtures/excel_everyday_4.json).
        made = change(alignment)
        if what == "Orientation" and alignment.indent and made.text_rotation != 255:
            return alignment
        return replace(made, text_rotation=0) if what == "IndentLevel" and made.indent else made

    restyle(target, lambda style: S.applying(style, "alignment", alignment=changed(style.alignment)))


def _switch(value: object, what: str) -> bool:
    """A True or False property's value, and error 1004 for text that is neither
    (tests/fixtures/format_properties.json)."""
    try:
        return bool(to_bool(value))
    except VBARuntimeError as failed:
        raise error(1004, f"Unable to set the {what} property of the Range class") from failed


def _reading_order(value: object) -> Callable[[S.Alignment], S.Alignment]:
    """Declared As Long, so bound early VBA converts first: Null is 94, text that is no number 13, and True, -1, is no
    code (tests/fixtures/format_properties.json)."""
    number = int(to_integer(value, "Long"))
    if number == 1:
        return lambda alignment: alignment
    if number not in _READING_OF:
        raise error(1004, "Unable to set the ReadingOrder property of the Range class")
    order = _READING_OF[number]
    return lambda alignment: replace(alignment, reading_order=order)


def alignment_change(what: str, value: object) -> Callable[[S.Alignment], S.Alignment]:
    """Null changes nothing and True is 1; a code taken from a list refuses even text of a number, and a count or angle
    takes such text and drops a fraction (tests/fixtures/format_properties.json)."""
    if what == "ReadingOrder":
        return _reading_order(value)
    if value is NULL:
        return lambda alignment: alignment
    if what in ("WrapText", "ShrinkToFit", "AddIndent"):
        on = _switch(value, what)
        name = {"WrapText": "wrap", "ShrinkToFit": "shrink", "AddIndent": "justify_last_line"}[what]
        return lambda alignment: replace(alignment, **{name: on})
    refusal = f"{what} property of the Range class"
    if isinstance(value, str) and what in ("HorizontalAlignment", "VerticalAlignment"):
        raise error(1004, f"Unable to set the {refusal}")
    number = 1 if value is True else int(cast(float, _refused(value, refusal, to_number)))
    if what == "HorizontalAlignment":
        if number not in _HORIZONTAL_OF:
            raise error(1004, "Unable to set the HorizontalAlignment property of the Range class")
        horizontal = _HORIZONTAL_OF[number]
        keeps_indent = horizontal in ("left", "right", "distributed")
        return lambda alignment: replace(alignment, horizontal=horizontal,
                                         indent=alignment.indent if keeps_indent else 0)
    if what == "VerticalAlignment":
        if number == 1:
            number = -4160  # Excel reads 1 as xlTop
        if number not in _VERTICAL_OF:
            raise error(1004, "Unable to set the VerticalAlignment property of the Range class")
        vertical = _VERTICAL_OF[number]
        return lambda alignment: replace(alignment, vertical=vertical)
    if what == "IndentLevel":
        if number == -1:
            return lambda alignment: alignment
        if not 0 <= number <= 250:
            raise error(1004, "Unable to set the IndentLevel property of the Range class")

        def indent(alignment: S.Alignment) -> S.Alignment:
            horizontal = alignment.horizontal
            if number and horizontal not in ("left", "right", "distributed"):
                horizontal = "left"
            return replace(alignment, indent=number, horizontal=horizontal)

        return indent
    # Orientation
    special = {-4128: 0, -4166: 255, 255: 255, -4171: 90, -4170: 180}
    if number in special:
        rotation = special[number]
    elif -90 <= number <= 90:
        rotation = number if number >= 0 else 90 - number
    else:
        raise error(1004, "Unable to set the Orientation property of the Range class")
    return lambda alignment: replace(alignment, text_rotation=rotation)


def clear_formats(target: Range) -> None:
    """Range.ClearFormats: every cell back to the default format, and merged cells unmerged.

    On a filtered sheet only the visible cells, as _visible has it.
    """
    from pyopenvba.apps.excel import _merges
    from pyopenvba.apps.excel._visible import visible

    target = visible(target)
    if target.sheet.conditional_formats:
        from pyopenvba.apps.excel._conditional import remove

        remove(target.sheet, list(target.areas))
    _merges.unmerge(target)
    sheet = target.sheet
    parts = [area for area in target.areas if not _row_formats.clear_area(sheet, area)]
    default = sheet.book.stylesheet.default
    for row, column in _positions(parts):
        # A position a row or column format reaches keeps a cell in the default format.
        sheet.restyle(row, column, default)
    sheet.touched()
