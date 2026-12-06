"""A workbook's own table styles: TableStyles.Add, TableStyle.Duplicate and Delete, and the elements a macro formats,
measured in live Excel (scripts/measure_table_style_custom.py, tests/fixtures/table_style_custom/).

- Add takes any text up to 255 characters that no style of the workbook's own has in any case (error 5); "" or
  Empty is error 7 and Null 94. A new style shows in no gallery, ShowAsAvailableTableStyle and
  ShowAsAvailablePivotTableStyle False, and TableStyles lists the workbook's own after the 170 built in, in Excel's
  text order. A name finds the workbook's own style before a built-in one.
- An element has a format once a macro gives it one: Font Bold, Italic, Strikethrough, Underline and colour,
  Interior colour and pattern, Borders by edge and inside. Bold or Italic set the other False where it was not
  set. A first format is a new dxf, which a save writes ahead of those made before it; a later change changes it
  where it stands. Clear takes the format and keeps StripeSize, 0 to 9.
- A save writes each style as Excel does: name, pivot="0" and table="0" for a gallery it does not show in, count,
  and xr9:uid, a GUID Excel makes for each style; then each element with a format or a stripe size other than 1, in
  the elements' order, size before dxfId. The stylesheet declares xr9 once a macro made a style, if only to delete
  it.
- Delete, with DisplayAlerts True, puts a table in the style the workbook's default table style, which goes back
  to TableStyleMedium2 where it was the one deleted, and DefaultPivotTableStyle to PivotStyleLight16. With
  DisplayAlerts False Excel ends when the workbook closes, which reports itself.
- Duplicate copies a style, its galleries, stripe sizes and formats, each a new dxf in the elements' order, once a
  macro set a font or a border of any of the workbook's own styles since it opened, and before that is 1004. A
  style with a format made before that set, or held by the file and not changed by such a set, Excel copies in
  some workbooks and not others, which reports itself. Given no name, "" or Null, Excel names it "Name 2", the
  first number free, and still
  raises error 7; a name taken in any case is 1004; over 255 characters is 13. Duplicate of a built-in style makes
  nothing before such a set: error 7 with no name, and 7 or 1004 with one, which reports itself, as does one
  after, which Excel copies.
- Borders.LineStyle colours each new edge indexed 64 where Border.LineStyle writes automatic; Borders.Weight
  reports itself.
- A style named as a built-in one changes that built-in style for every later workbook of the Excel session, which
  writes it as a style of its own (samename.json): naming one so reports itself, as do the slicer and timeline
  elements, which a save does not keep.
"""
from __future__ import annotations

import re
import uuid
from dataclasses import dataclass, field
from collections.abc import Callable
from typing import TYPE_CHECKING, Any, Final

from pyopenvba._xml import escape, unescape
from pyopenvba.apps.excel import _styles as styles
from pyopenvba.apps.excel._charts_file import XmlElement
from pyopenvba.apps.excel._creator import ItemDefault
from pyopenvba.apps.excel._differential import NS, child, read_color, write_color
from pyopenvba.apps.excel._formats import LINES, PATTERNS, uniform, with_line_style, with_weight
from pyopenvba.apps.excel._model import ExcelObject
from pyopenvba.exceptions import VBAUnsupportedError
from pyopenvba.interpreter._objects import VBACollection, member, method, setter
from pyopenvba.interpreter._values import MISSING, NULL, VBAInt, error, to_bool, to_integer, to_text

if TYPE_CHECKING:
    from pyopenvba.apps.excel._model import Workbook

#: XlTableStyleElementType's table and pivot table elements, as styles.xml names them; 28 on are slicer and timeline
#: elements.
TYPES: Final = ("wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe",
                "secondRowStripe", "firstColumnStripe", "secondColumnStripe", "firstHeaderCell", "lastHeaderCell",
                "firstTotalCell", "lastTotalCell", "firstSubtotalColumn", "secondSubtotalColumn",
                "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "blankRow",
                "firstColumnSubheading", "secondColumnSubheading", "thirdColumnSubheading", "firstRowSubheading",
                "secondRowSubheading", "thirdRowSubheading", "pageFieldLabels", "pageFieldValues")
_TYPE_NUMBER: Final = {name: number for number, name in enumerate(TYPES)}
XR9: Final = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision9"
DEFAULT_TABLE: Final = "TableStyleMedium2"
DEFAULT_PIVOT: Final = "PivotStyleLight16"
_EDGES: Final = {7: "left", 10: "right", 8: "top", 9: "bottom", 11: "vertical", 12: "horizontal"}


@dataclass
class Element:
    """An element of a workbook's own style: the dxf giving its format, and its stripe size, None where unset.
    ``fresh`` is whether a font or border set gave it its format, or the format was first made once such a set had
    been made in the workbook since it opened (see duplicate)."""

    dxf: int | None = None
    size: int | None = None
    fresh: bool = False


@dataclass(eq=False)
class OwnStyle:
    name: str
    pivot: bool = False
    table: bool = False
    uid: str = ""
    elements: dict[int, Element] = field(default_factory=lambda: {})
    deleted: bool = False

    def formatted(self) -> list[int]:
        """The elements with a format, in their order."""
        return [number for number in sorted(self.elements) if self.elements[number].dxf is not None]


def _guid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


def _sort_key(name: str) -> bytes:
    from pyopenvba.apps.excel._sort import text_key

    return text_key(name, False)


def _attribute(head: str, name: str) -> str | None:
    found = re.search(rf'\s{name}="([^"]*)"', head)
    return None if found is None else unescape(found.group(1))


def _section(xml: str) -> re.Match[str] | None:
    return re.search(r"<(?P<tag>(?:[\w.-]+:)?tableStyles)\b(?P<attrs>[^>]*?)(?:/>|>(?P<body>.*?)</(?P=tag)>)", xml,
                     re.DOTALL)


def _read(xml: str) -> list[OwnStyle]:
    """The table styles a stylesheet holds of its own."""
    section = _section(xml)
    if section is None or not section["body"]:
        return []
    out: list[OwnStyle] = []
    for found in re.finditer(r"<(?:[\w.-]+:)?tableStyle\b([^>]*?)(?:/>|>(.*?)</(?:[\w.-]+:)?tableStyle>)",
                             section["body"], re.DOTALL):
        head = found.group(1)
        uid = re.search(r'\s[\w.-]+:uid="([^"]*)"', head)
        style = OwnStyle(_attribute(head, "name") or "", _attribute(head, "pivot") not in ("0", "false"),
                         _attribute(head, "table") not in ("0", "false"), uid.group(1) if uid else "")
        for element in re.finditer(r"<(?:[\w.-]+:)?tableStyleElement\b([^>]*?)/?>", found.group(2) or ""):
            number = _TYPE_NUMBER.get(_attribute(element.group(1), "type") or "")
            if number is None:
                raise VBAUnsupportedError("a table style element of a kind Excel's tables do not use is not "
                                          "implemented")
            size, dxf = _attribute(element.group(1), "size"), _attribute(element.group(1), "dxfId")
            style.elements[number] = Element(None if dxf is None else int(dxf), None if size is None else int(size))
        out.append(style)
    return out


def own_styles(book: Workbook) -> list[OwnStyle]:
    """The workbook's own table styles in the order TableStyles lists them."""
    stylesheet = book.stylesheet
    if stylesheet.own_styles is None:
        if re.search(r"<(?:[\w.-]+:)?(?:slicerStyle|timelineStyle)\b", stylesheet.xml):
            raise VBAUnsupportedError("TableStyles of a workbook with slicer or timeline styles of its own is not "
                                      "implemented")
        stylesheet.own_styles = sorted(_read(stylesheet.xml), key=lambda style: _sort_key(style.name))
    return stylesheet.own_styles


def find(book: Workbook, name: str) -> OwnStyle | None:
    return next((style for style in own_styles(book) if style.name.lower() == name.lower()), None)


def changed(book: Workbook) -> None:
    book.stylesheet.own_styles_changed = True
    book.saved = False


def named_dxfs(stylesheet: styles.Stylesheet) -> list[int]:
    """The dxfs the workbook's own styles name, in the order a save writes them."""
    return [style.elements[number].dxf for style in stylesheet.own_styles or [] for number in style.formatted()]


def renamed_dxfs(stylesheet: styles.Stylesheet, places: list[int]) -> None:
    """Each element's dxf where the save put it, ``places`` in the order named_dxfs gave them."""
    given = iter(places)
    for style in stylesheet.own_styles or []:
        for number in style.formatted():
            style.elements[number].dxf = next(given, style.elements[number].dxf)


def _style_markup(style: OwnStyle) -> str:
    elements: list[str] = []
    for number in sorted(style.elements):
        element = style.elements[number]
        size = element.size if element.size not in (None, 1) else None
        if element.dxf is None and size is None:
            continue
        elements.append(f'<tableStyleElement type="{TYPES[number]}"' + ("" if size is None else f' size="{size}"')
                        + ("" if element.dxf is None else f' dxfId="{element.dxf}"') + "/>")
    head = (f'<tableStyle name="{escape(style.name)}"' + ("" if style.pivot else ' pivot="0"')
            + ("" if style.table else ' table="0"') + f' count="{len(elements)}"'
            + (f' xr9:uid="{style.uid}"' if style.uid else ""))
    return head + (">" + "".join(elements) + "</tableStyle>" if elements else "/>")


def with_own_styles(text: str, stylesheet: styles.Stylesheet) -> str:
    """The stylesheet with tableStyles holding the workbook's own styles, and xr9 declared once a macro made one."""
    if stylesheet.declares_xr9:
        text = _declared(text)
    found = _section(text)
    owned = stylesheet.own_styles or []
    body = "".join(_style_markup(style) for style in owned)
    attrs = re.sub(r'\scount="[^"]*"', "", found["attrs"] if found else "")
    opening = f'<tableStyles count="{len(owned)}"{attrs}'
    written = opening + (f">{body}</tableStyles>" if body else "/>")
    if found is None:
        anchor = re.search(r"<(?:colors|extLst)\b|</styleSheet>", text)
        position = anchor.start() if anchor else len(text)
        return text[:position] + written + text[position:]
    return text[:found.start()] + written + text[found.end():]


def _declared(text: str) -> str:
    root = re.search(r"<styleSheet\b[^>]*>", text)
    if root is None or "xmlns:xr9=" in root.group():
        return text
    head = root.group()
    ignorable = re.search(r'mc:Ignorable="([^"]*)"', head)
    if ignorable is not None and "xr9" not in ignorable.group(1).split():
        head = head[:ignorable.end(1)] + " xr9" + head[ignorable.end(1):]
    head = head[:-1].rstrip("/") + f' xmlns:xr9="{XR9}"' + (">" if not head.endswith("/>") else "/>")
    return text[:root.start()] + head + text[root.end():]


# --- making, copying and deleting ---------------------------------------------------------------------------------

def _refuse_built_in_name(name: str) -> None:
    from pyopenvba.apps.excel._workbook_settings import BUILT_IN_STYLES

    if name.lower() in {built_in.lower() for built_in in BUILT_IN_STYLES}:
        raise VBAUnsupportedError("a table style of the workbook's own named as a built-in style is not implemented: "
                                  "Excel then writes the built-in style as changed in every later workbook")


def _placed(book: Workbook, style: OwnStyle) -> None:
    styles_ = own_styles(book)
    styles_.append(style)
    styles_.sort(key=lambda one: _sort_key(one.name))
    book.stylesheet.declares_xr9 = True
    changed(book)


def add(book: Workbook, value: object) -> OwnStyle:
    """TableStyles.Add."""
    if value is NULL:
        raise error(94, "Invalid use of Null")
    name = to_text(value)
    if not name:
        # Excel still makes a style, "Table Style 1" or the first number free (look4.json).
        number = 1
        while find(book, f"Table Style {number}") is not None:
            number += 1
        _placed(book, OwnStyle(f"Table Style {number}", uid=_guid()))
        raise error(7, "Out of memory")
    if len(name) > 255:
        # Excel still makes a style, the name cut to 255 characters (look4.json).
        if find(book, name[:255]) is not None:
            raise VBAUnsupportedError("TableStyles.Add of a name over 255 characters whose first 255 a style has is "
                                      "not implemented")
        _placed(book, OwnStyle(name[:255], uid=_guid()))
        raise error(7, "Out of memory")
    if find(book, name) is not None:
        raise error(5, "Invalid procedure call or argument")
    _refuse_built_in_name(name)
    style = OwnStyle(name, uid=_guid())
    _placed(book, style)
    return style


def duplicate(book: Workbook, source: OwnStyle, value: object) -> OwnStyle:
    """TableStyle.Duplicate of a style of the workbook's own."""
    given = "" if value is MISSING or value is NULL else to_text(value)
    if len(given) > 255:
        raise error(13, "Type mismatch")
    # Excel copies nothing until a macro set a font or border of some style of the workbook's own since it opened,
    # cleared since or not (dupes3.json, dupes4.json). After that it copies a style each of whose formats such a set
    # gave or was first made after one. One with a format made before, or held by the file and not so changed since,
    # it copies in some workbooks and not others, by a rule not found (heldout4/5/7.json).
    if not book.stylesheet.own_styles_copyable or (given and find(book, given) is not None):
        raise error(1004, "Application-defined or object-defined error")
    if not all(element.fresh for element in source.elements.values() if element.dxf is not None):
        raise VBAUnsupportedError("TableStyle.Duplicate of a style with a format made before a macro's first font or "
                                  "border set, or held by the file, is not implemented: Excel copies some and not "
                                  "others")
    name = given
    if not name:
        number = 2
        while find(book, f"{source.name} {number}") is not None:
            number += 1
        name = f"{source.name} {number}"
        if len(name) > 255:
            raise error(1004, "Application-defined or object-defined error")
    _refuse_built_in_name(name)
    stylesheet = book.stylesheet
    copy = OwnStyle(name, source.pivot, source.table, _guid())
    for number in sorted(source.elements):
        element = source.elements[number]
        dxf = None if element.dxf is None else stylesheet.add_dxf(stylesheet.dxf(element.dxf))
        copy.elements[number] = Element(dxf, element.size, fresh=True)
    _placed(book, copy)
    if not given:
        raise error(7, "Out of memory")
    return copy


def delete(book: Workbook, style: OwnStyle) -> None:
    """TableStyle.Delete of a style of the workbook's own."""
    if not book.application.display_alerts:
        raise VBAUnsupportedError("TableStyle.Delete of a workbook's own style with DisplayAlerts False is not "
                                  "implemented: Excel ends when the workbook closes")
    stylesheet = book.stylesheet
    using = [(sheet, table) for sheet in book.sheets_ for table in getattr(sheet, "tables", [])
             if table.style.lower() == style.name.lower()]
    if any(_pivot_style(pivot).lower() == style.name.lower()
           for sheet in book.sheets_ for pivot in getattr(sheet, "pivot_tables", [])):
        raise VBAUnsupportedError("deleting a table style a pivot table uses is not implemented")
    defaults = {kind: stylesheet.table_style_default(kind) for kind in ("table", "pivot")}
    for kind, fallback in (("table", DEFAULT_TABLE), ("pivot", DEFAULT_PIVOT)):
        named = defaults[kind]
        if named is not None and named.lower() == style.name.lower():
            defaults[kind] = fallback
    if using and defaults["table"] is None:
        raise VBAUnsupportedError("deleting a table's style where the workbook has no default table style is not "
                                  "implemented")
    for kind, name in defaults.items():
        if name != stylesheet.table_style_default(kind):
            stylesheet.set_table_style_default(kind, name)
    for sheet, table in using:
        # A table in the deleted style takes the workbook's default table style (look2.json, delete fallback save).
        table.style = defaults["table"]
        table.changed = True
        sheet.touched()
    own_styles(book).remove(style)
    style.deleted = True
    changed(book)


def _pivot_style(pivot: Any) -> str:
    info = pivot.root.find(NS + "pivotTableStyleInfo")
    return "" if info is None else unescape(info.get("name", ""))


# --- elements -------------------------------------------------------------------------------------------------------

class OwnElement(ExcelObject):
    """An element of a workbook's own style."""

    vba_type_name = "TableStyleElement"

    def __init__(self, owner: Any, number: int) -> None:
        self.owner, self.number = owner, number

    @property
    def style(self) -> OwnStyle:
        found = self.owner.style.own
        if found.deleted:
            raise VBAUnsupportedError("a deleted table style's elements are not implemented")
        if not 0 <= self.number < len(TYPES):
            raise VBAUnsupportedError("a slicer or timeline element of a table style is not implemented")
        return found

    @property
    def book(self) -> Workbook:
        return self.owner.style.book

    def entry(self) -> Element:
        return self.style.elements.setdefault(self.number, Element())

    def dxf(self) -> XmlElement | None:
        found = self.style.elements.get(self.number)
        return None if found is None or found.dxf is None else self.book.stylesheet.dxf(found.dxf)

    def change(self, edit: Callable[[XmlElement], object], copyable: bool = False) -> None:
        """Give the element's format the change ``edit`` makes to its dxf: a new dxf for its first. A font or border
        change, ``copyable``, lets Duplicate copy the workbook's own styles (see duplicate)."""
        entry = self.entry()
        stylesheet = self.book.stylesheet
        root = XmlElement(NS + "dxf") if entry.dxf is None else stylesheet.dxf(entry.dxf)
        edit(root)
        if copyable:
            stylesheet.own_styles_copyable = entry.fresh = True
        elif entry.dxf is None and stylesheet.own_styles_copyable:
            entry.fresh = True
        if entry.dxf is None:
            entry.dxf = stylesheet.add_dxf(root)
        else:
            stylesheet.replace_dxf(entry.dxf, root)
        changed(self.book)

    def answer(self, color: styles.Color, index: bool = False) -> object:
        colors = self.book.stylesheet.colors
        return (VBAInt(colors.color_index(color, "000000"), "Long") if index
                else float(styles.bgr(colors.rrggbb(color, "000000"))))

    @member
    def Parent(self) -> object:
        return self.owner

    @member
    def Application(self) -> object:
        return self.book.application

    @member
    def HasFormat(self) -> object:
        return self.dxf() is not None

    @member
    def Font(self) -> object:
        self.style  # noqa: B018 - a slicer element reports itself here
        return OwnFont(self)

    @member
    def Interior(self) -> object:
        self.style  # noqa: B018
        return OwnInterior(self)

    @member
    def Borders(self, Index: object = MISSING) -> object:
        found = OwnBorders(self)
        return found if Index is MISSING else found.vba_get("Item", [Index])

    @member
    def StripeSize(self) -> object:
        found = self.style.elements.get(self.number)
        if found is not None and found.size is not None:
            return VBAInt(found.size, "Long")
        if found is None or found.dxf is None:
            raise error(438, "Object doesn't support this property or method")
        return VBAInt(1, "Long")

    @setter("StripeSize")
    def _set_stripe_size(self, value: object) -> None:
        if value is NULL:
            raise VBAUnsupportedError("TableStyleElement.StripeSize set to Null is not implemented")
        size = int(to_integer(value, "Long"))
        if not 0 <= size <= 9:
            raise error(5, "Invalid procedure call or argument")
        self.entry().size = size
        changed(self.book)

    @method
    def Clear(self) -> object:
        found = self.style.elements.get(self.number)
        if found is not None and found.dxf is not None:
            found.dxf = None
            changed(self.book)
        return None


def _theme(value: object) -> styles.Color:
    number = int(to_integer(value, "Long"))
    if not 1 <= number <= 12:
        raise VBAUnsupportedError("a theme colour outside xlThemeColorDark1 to xlThemeColorFollowedHyperlink is not "
                                  "implemented")
    return styles.Color("theme", number - 1)


def _tinted(color: styles.Color, value: object) -> styles.Color:
    shade = float(to_integer(value, "Double")) if not isinstance(value, (int, float)) else float(value)
    if not -1 <= shade <= 1:
        raise VBAUnsupportedError("TintAndShade outside -1 to 1 is not implemented")
    return styles.Color(color.kind, color.value, tint=int(shade * styles.TINT_SCALE))


def _palette(value: object) -> styles.Color:
    number = int(to_integer(value, "Long"))
    if not 1 <= number <= 56:
        raise VBAUnsupportedError("ColorIndex outside 1 to 56 is not implemented")
    return styles.Color("indexed", number + 7)


class _Part(ExcelObject):
    def __init__(self, element: OwnElement) -> None:
        self.element = element

    @member
    def Parent(self) -> object:
        return self.element

    @member
    def Application(self) -> object:
        return self.element.book.application

    def held(self, number: int, name: str, kind: str) -> XmlElement:
        found = self.element.dxf()
        if found is None:
            if number == 1004:
                raise error(1004, f"Unable to get the {name} property of the {kind} class")
            raise error(438, "Object doesn't support this property or method")
        return found


class OwnFont(_Part):
    """An element's font: Size and Name are 1004 to set, and read Null once the element has a format."""

    vba_type_name = "Font"

    def _flag(self, name: str, member_name: str) -> object:
        entry = self.held(1004, member_name, "Font").find(NS + "font/" + NS + name)
        return NULL if entry is None else entry.get("val", "1") in ("1", "true")

    def _set_flag(self, name: str, value: object) -> None:
        if value is NULL:
            raise VBAUnsupportedError("a table style element's font flag set to Null is not implemented")
        selected = to_bool(value)

        def edit(root: XmlElement) -> None:
            font = child(root, "font")
            flag = child(font, name)
            if selected:
                flag.attrib.pop("val", None)
            else:
                flag.set("val", "0")
            if name in ("b", "i"):
                other = "i" if name == "b" else "b"
                if font.find(NS + other) is None:
                    child(font, other).set("val", "0")

        self.element.change(edit, copyable=True)

    def _color(self) -> styles.Color | None:
        return read_color(self.held(438, "Color", "Font").find(NS + "font/" + NS + "color"))

    def _set_color(self, color: styles.Color) -> None:
        self.element.change(lambda root: write_color(child(root, "font"), "color", color), copyable=True)

    @member
    def Bold(self) -> object:
        return self._flag("b", "Bold")

    @setter("Bold")
    def _bold(self, value: object) -> None:
        self._set_flag("b", value)

    @member
    def Italic(self) -> object:
        return self._flag("i", "Italic")

    @setter("Italic")
    def _italic(self, value: object) -> None:
        self._set_flag("i", value)

    @member
    def Strikethrough(self) -> object:
        return self._flag("strike", "Strikethrough")

    @setter("Strikethrough")
    def _strike(self, value: object) -> None:
        if value is not True and to_bool(value) is not True:
            raise VBAUnsupportedError("TableStyleElement.Font.Strikethrough set False is not implemented")
        self._set_flag("strike", value)

    @member
    def Underline(self) -> object:
        entry = self.held(1004, "Underline", "Font").find(NS + "font/" + NS + "u")
        if entry is None:
            return NULL
        if entry.get("val", "single") != "single":
            raise VBAUnsupportedError("a table style element's underline other than single is not implemented")
        return VBAInt(2, "Long")

    @setter("Underline")
    def _underline(self, value: object) -> None:
        if int(to_integer(value, "Long")) != 2:
            raise VBAUnsupportedError("TableStyleElement.Font.Underline set other than xlUnderlineStyleSingle is not "
                                      "implemented")

        def edit(root: XmlElement) -> None:
            child(child(root, "font"), "u").attrib.pop("val", None)

        self.element.change(edit, copyable=True)

    @member
    def Size(self) -> object:
        self.held(1004, "Size", "Font")
        return NULL

    @setter("Size")
    def _size(self, value: object) -> None:
        raise error(1004, "Unable to set the Size property of the Font class")

    @member
    def Name(self) -> object:
        self.held(1004, "Name", "Font")
        return NULL

    @setter("Name")
    def _name(self, value: object) -> None:
        raise error(1004, "Unable to set the Name property of the Font class")

    @member
    def Color(self) -> object:
        color = self._color()
        return NULL if color is None else self.element.answer(color)

    @setter("Color")
    def _set_rgb(self, value: object) -> None:
        self._set_color(styles.Color.from_bgr(int(to_integer(value, "Long"))))

    @member
    def ColorIndex(self) -> object:
        color = self._color()
        return NULL if color is None else self.element.answer(color, True)

    @setter("ColorIndex")
    def _set_index(self, value: object) -> None:
        if int(to_integer(value, "Long")) == styles.XL_NONE:
            def edit(root: XmlElement) -> None:
                font = root.find(NS + "font")
                found = None if font is None else font.find(NS + "color")
                if font is not None and found is not None:
                    font.remove(found)

            self.element.change(edit, copyable=True)
            return
        self._set_color(_palette(value))

    @member
    def ThemeColor(self) -> object:
        color = self._color()
        if color is None:
            return NULL
        if color.kind != "theme":
            raise error(5, "Invalid procedure call or argument")
        return VBAInt(int(color.value) + 1, "Long")

    @setter("ThemeColor")
    def _set_theme(self, value: object) -> None:
        self._set_color(_theme(value))

    @member
    def TintAndShade(self) -> object:
        color = self._color()
        return NULL if color is None else color.tint / styles.TINT_SCALE

    @setter("TintAndShade")
    def _set_tint(self, value: object) -> None:
        color = self._color()
        if color is None:
            raise VBAUnsupportedError("TintAndShade set on a table style element's font with no colour is not "
                                      "implemented")
        self._set_color(_tinted(color, value))


class OwnInterior(_Part):
    vba_type_name = "Interior"

    def _pattern(self) -> XmlElement | None:
        found = self.element.dxf()
        if found is None:
            return None
        fill = found.find(NS + "fill")
        if fill is not None and fill.find(NS + "gradientFill") is not None:
            raise VBAUnsupportedError("a table style element's gradient fill is not implemented")
        return None if fill is None else fill.find(NS + "patternFill")

    def _color(self, foreground: bool = False) -> styles.Color | None:
        pattern = self._pattern()
        return read_color(None if pattern is None else pattern.find(NS + ("fgColor" if foreground else "bgColor")))

    def _set(self, color: styles.Color, foreground: bool = False) -> None:
        self.element.change(lambda root: write_color(child(child(root, "fill"), "patternFill"),
                                                     "fgColor" if foreground else "bgColor", color))

    @member
    def Color(self) -> object:
        color = self._color()
        return 0.0 if color is None else self.element.answer(color)

    @setter("Color")
    def _set_rgb(self, value: object) -> None:
        self._set(styles.Color.from_bgr(int(to_integer(value, "Long"))))

    @member
    def ColorIndex(self) -> object:
        color = self._color()
        return NULL if color is None else self.element.answer(color, True)

    @setter("ColorIndex")
    def _set_index(self, value: object) -> None:
        self._set(_palette(value))

    @member
    def ThemeColor(self) -> object:
        color = self._color()
        if color is None:
            return NULL
        return VBAInt(int(color.value) + 1 if color.kind == "theme" else 0, "Long")

    @setter("ThemeColor")
    def _set_theme(self, value: object) -> None:
        self._set(_theme(value))

    @member
    def TintAndShade(self) -> object:
        color = self._color()
        return NULL if color is None else color.tint / styles.TINT_SCALE

    @setter("TintAndShade")
    def _set_tint(self, value: object) -> None:
        color = self._color()
        if color is None:
            raise VBAUnsupportedError("TintAndShade set on a table style element's fill with no colour is not "
                                      "implemented")
        self._set(_tinted(color, value))

    @member
    def Pattern(self) -> object:
        pattern = self._pattern()
        chosen = None if pattern is None else pattern.get("patternType")
        return NULL if chosen is None else VBAInt(PATTERNS.get(chosen, styles.XL_NONE), "Long")

    @setter("Pattern")
    def _set_pattern(self, value: object) -> None:
        chosen = int(to_integer(value, "Long"))
        names = {number: name for name, number in PATTERNS.items()}
        if chosen not in names or chosen in (styles.XL_NONE, 1):
            raise VBAUnsupportedError("TableStyleElement.Interior.Pattern set to none, solid or an unknown pattern is "
                                      "not implemented")
        self.element.change(lambda root: child(child(root, "fill"), "patternFill").set("patternType", names[chosen]))

    @member
    def PatternColor(self) -> object:
        color = self._color(True)
        return NULL if color is None else VBAInt(int(self.element.answer(color)), "Long")  # type: ignore[call-overload]

    @setter("PatternColor")
    def _set_pattern_color(self, value: object) -> None:
        self._set(styles.Color.from_bgr(int(to_integer(value, "Long"))), True)

    @member
    def PatternColorIndex(self) -> object:
        color = self._color(True)
        return NULL if color is None else self.element.answer(color, True)


class OwnBorder(_Part):
    vba_type_name = "Border"

    def __init__(self, element: OwnElement, edge: int) -> None:
        super().__init__(element)
        self.edge = edge

    def side(self, root: XmlElement | None = None) -> XmlElement | None:
        found = self.element.dxf() if root is None else root
        border = None if found is None else found.find(NS + "border")
        return None if border is None else border.find(NS + _EDGES[self.edge])

    def _line(self, what: str) -> object:
        self.held(1004, what, "Border")
        if self.edge in (5, 6):
            if what == "LineStyle":
                return VBAInt(styles.XL_NONE, "Long")
            raise VBAUnsupportedError(f"a table style element's diagonal Border.{what} is not implemented")
        side = self.side()
        style = "" if side is None else side.get("style", "")
        return VBAInt(LINES[style][what == "Weight"] if style else styles.XL_NONE if what == "LineStyle" else 2, "Long")

    def _color(self, what: str) -> styles.Color | None:
        self.held(438, what, "Border")
        if self.edge in (5, 6):
            raise VBAUnsupportedError(f"a table style element's diagonal Border.{what} is not implemented")
        side = self.side()
        return read_color(None if side is None else side.find(NS + "color"))

    def _assign(self, change: Any) -> None:
        if self.edge in (5, 6):
            raise VBAUnsupportedError("a colour set on a table style element's diagonal border is not implemented")

        def edit(root: XmlElement) -> None:
            side = child(child(root, "border"), _EDGES[self.edge])
            change(side)

        self.element.change(edit, copyable=True)

    def restyle(self, chosen: styles.Side, blank: styles.Color = styles.Color("auto", 1)) -> None:
        """Give the side the line ``chosen``, coloured ``blank`` where it has no colour: automatic for a Border,
        indexed 64 for the four a Borders set (heldout3.json, whole lines save)."""
        def change(side: XmlElement) -> None:
            if not chosen.style:
                for entry in list(side):
                    side.remove(entry)
                side.attrib.pop("style", None)
                return
            side.set("style", chosen.style)
            if side.find(NS + "color") is None:
                write_color(side, "color", blank)

        self._assign(change)

    def current(self) -> styles.Side:
        side = self.side()
        return styles.Side("" if side is None else side.get("style", ""))

    @member
    def LineStyle(self) -> object:
        return self._line("LineStyle")

    @setter("LineStyle")
    def _set_line_style(self, value: object) -> None:
        if self.edge in (5, 6):
            raise error(1004, "Unable to set the LineStyle property of the Border class")
        self.restyle(with_line_style(self.current(), int(to_integer(value, "Long"))))

    @member
    def Weight(self) -> object:
        return self._line("Weight")

    @setter("Weight")
    def _set_weight(self, value: object) -> None:
        if self.edge in (5, 6):
            raise error(1004, "Unable to set the Weight property of the Border class")
        self.restyle(with_weight(self.current(), int(to_integer(value, "Long"))))

    def _set_color(self, color: styles.Color) -> None:
        def change(side: XmlElement) -> None:
            if not side.get("style"):
                side.set("style", "thin")
            write_color(side, "color", color)

        self._assign(change)

    @member
    def Color(self) -> object:
        color = self._color("Color")
        return 0.0 if color is None else self.element.answer(color)

    @setter("Color")
    def _set_rgb(self, value: object) -> None:
        self._set_color(styles.Color.from_bgr(int(to_integer(value, "Long"))))

    @member
    def ColorIndex(self) -> object:
        color = self._color("ColorIndex")
        if color is None:
            return VBAInt(styles.XL_NONE, "Long")
        return self.element.answer(color, True)

    @member
    def ThemeColor(self) -> object:
        color = self._color("ThemeColor")
        if color is None:
            return NULL
        if color.kind != "theme":
            raise VBAUnsupportedError("ThemeColor of a table style element's border in another colour is not "
                                      "implemented")
        return VBAInt(int(color.value) + 1, "Long")

    @setter("ThemeColor")
    def _set_theme(self, value: object) -> None:
        self._set_color(_theme(value))

    @member
    def TintAndShade(self) -> object:
        color = self._color("TintAndShade")
        return NULL if color is None else color.tint / styles.TINT_SCALE


class OwnBorders(VBACollection, ItemDefault, _Part):
    vba_type_name = "Borders"

    def vba_items(self) -> list[object]:
        return [OwnBorder(self.element, edge) for edge in (7, 8, 9, 10)]

    def vba_lookup(self, index: object, items: list[object]) -> object:
        edge = int(to_integer(index, "Long"))
        if edge not in (*_EDGES, 5, 6):
            raise VBAUnsupportedError("a table style element's border other than xlDiagonalDown to xlInsideHorizontal "
                                      "is not implemented")
        return OwnBorder(self.element, edge)

    def _edges(self) -> list[OwnBorder]:
        return [OwnBorder(self.element, edge) for edge in (7, 10, 8, 9)]

    @member
    def LineStyle(self) -> object:
        self.held(1004, "LineStyle", "Borders")
        found = [border.side() for border in self._edges()]
        styles_ = [None if side is None or not side.get("style") else side.get("style") for side in found]
        if any(style is None for style in styles_):
            return NULL
        return uniform(VBAInt(LINES[str(style)][0], "Long") for style in styles_)

    @setter("LineStyle")
    def _set_line_style(self, value: object) -> None:
        line_style = int(to_integer(value, "Long"))
        for border in self._edges():
            border.restyle(with_line_style(border.current(), line_style), styles.FOREGROUND)

    @member
    def Weight(self) -> object:
        return uniform(border.vba_get("Weight", []) for border in self._edges())

    @setter("Weight")
    def _set_weight(self, value: object) -> None:
        # Borders.LineStyle colours its new lines unlike Border.LineStyle; what Borders.Weight writes is not measured.
        raise VBAUnsupportedError("Borders.Weight of a table style element is not implemented")

    @member
    def Color(self) -> object:
        return uniform(border.vba_get("Color", []) for border in self._edges())

    @setter("Color")
    def _set_color(self, value: object) -> None:
        for border in self._edges():
            border.vba_set("Color", value)
