"""Workbook settings a macro reads and sets, measured in live Excel (tests/fixtures/workbook_settings.json,
scripts/measure_workbook_settings.py):

- DefaultTableStyle and DefaultPivotTableStyle are TableStyle objects, set by one or by a built-in style's name in
  any case; a name Excel does not know, "" or a number leaves no default, which reads as the text "None". A save
  writes them as styles.xml's tableStyles defaultTableStyle and defaultPivotStyle, and leaves a missing one out. A
  table ListObjects.Add makes takes the default table style.
- DefaultSlicerStyle and DefaultTimelineStyle are SlicerStyleLight1 and TimeSlicerStyleLight1; a name Excel does
  not know is error 450. Setting a known one, which a save writes outside the parts measured, reports itself
  unsupported.
- ShowPivotTableFieldList, ShowPivotChartActiveFields and InactiveListBorderVisible are workbookPr's
  hidePivotFieldList, showPivotChartFilter and showBorderUnselectedTables, the first turned round;
  text is error 13.
- CreateBackup and HasPassword are False and error 1004 to set; CaseSensitive, UseWholeCellCriteria and
  UseWildcards are False, True and True and error 450 to set; Final is False.
- UpdateRemoteReferences and ChartDataPointTrack are True and AccuracyVersion 0; text is error 1004 to the first
  and 13 to the second. Setting them, which a save writes outside the parts measured, reports itself unsupported.
"""
from __future__ import annotations

import re
from typing import TYPE_CHECKING, Any, Final

from pyopenvba.apps.excel._creator import ItemDefault
from pyopenvba.apps.excel._model import ExcelObject
from pyopenvba.exceptions import VBARuntimeError, VBAUnsupportedError
from pyopenvba.interpreter._objects import VBACollection, member, method, setter
from pyopenvba.interpreter._values import MISSING, NULL, VBAInt, error, to_bool, to_integer, to_text

if TYPE_CHECKING:
    from pyopenvba.apps.excel._model import Workbook


def _names(prefix: str, groups: tuple[tuple[str, int], ...]) -> tuple[str, ...]:
    return tuple(f"{prefix}{group}{number}" for group, count in groups for number in range(1, count + 1))


TABLE_STYLES: Final = _names("TableStyle", (("Light", 21), ("Medium", 28), ("Dark", 11)))
PIVOT_STYLES: Final = _names("PivotStyle", (("Light", 28), ("Medium", 28), ("Dark", 28)))
SLICER_STYLES: Final = _names("SlicerStyle", (("Light", 6), ("Other", 2), ("Dark", 6)))
#: A timeline has no Other styles (tests/fixtures/table_styles.json).
TIMELINE_STYLES: Final = _names("TimeSlicerStyle", (("Light", 6), ("Dark", 6)))
#: Every built-in style in the order TableStyles lists them, 170 in all.
BUILT_IN_STYLES: Final = TABLE_STYLES + PIVOT_STYLES + SLICER_STYLES + TIMELINE_STYLES
_BUILT_IN: Final = {name.lower(): name for name in BUILT_IN_STYLES}
#: Each family's prefix, the gallery member that shows it, and its name in English Excel's own words.
_FAMILIES: Final = (("TimeSlicerStyle", "ShowAsAvailableTimelineStyle", "Timeline Style"),
                    ("TableStyle", "ShowAsAvailableTableStyle", "Table Style"),
                    ("PivotStyle", "ShowAsAvailablePivotTableStyle", "Pivot Style"),
                    ("SlicerStyle", "ShowAsAvailableSlicerStyle", "Slicer Style"))


def table_style_named(book: Workbook, name: str) -> TableStyle | None:
    """The workbook's own style of this name in any case, spelt as the book keeps it, else the built-in one, a style
    it marks for pivot tables only among them; else None (tests/fixtures/table_style_own.json,
    tests/fixtures/table_style_custom/)."""
    from pyopenvba.apps.excel._table_style_own import find

    own = find(book, name) if name else None
    if own is not None:
        return TableStyle(book, own.name, own)
    found = _BUILT_IN.get(name.lower())
    return None if found is None else TableStyle(book, found)


class TableStyles(VBACollection, ItemDefault, ExcelObject):
    """The workbook's table styles: the 170 built in, in Excel's order, then its own in Excel's text order
    (tests/fixtures/table_styles.json, tests/fixtures/table_style_custom/)."""

    vba_type_name = "TableStyles"

    def __init__(self, book: Workbook) -> None:
        self.book = book

    def vba_items(self) -> list[object]:
        from pyopenvba.apps.excel._table_style_own import own_styles

        return [*(TableStyle(self.book, name) for name in BUILT_IN_STYLES),
                *(TableStyle(self.book, own.name, own) for own in own_styles(self.book))]

    def vba_lookup(self, index: object, items: list[object]) -> object:
        if isinstance(index, str) and not index.strip().isdigit():
            found = table_style_named(self.book, index)
            if found is None:
                raise error(9, "Subscript out of range")
            return found
        place = int(to_integer(index, "Long"))
        if not 1 <= place <= len(items):
            raise error(9, "Subscript out of range")
        return items[place - 1]

    @method
    def Add(self, TableStyleName: object) -> object:
        from pyopenvba.apps.excel._table_style_own import add

        made = add(self.book, TableStyleName)
        return TableStyle(self.book, made.name, made)

    @member
    def Parent(self) -> object:
        return self.book

    @member
    def Application(self) -> object:
        return self.book.application


class TableStyle(ExcelObject):
    """A built-in table, pivot, slicer or timeline style, by its name."""

    vba_type_name = "TableStyle"

    def __init__(self, book: Workbook, name: str, own: Any = None) -> None:
        self.book = book
        self.name = name
        #: The workbook's own style this is (_table_style_own.OwnStyle), None for a built-in one.
        self.own = own

    def live(self) -> None:
        """Refuse what a deleted style of the workbook's own answers: only its Name was measured."""
        if self.own is not None and self.own.deleted:
            raise VBAUnsupportedError("a deleted table style's members other than Name are not implemented")

    def family(self) -> tuple[str, str, str]:
        return next(family for family in _FAMILIES if self.name.startswith(family[0]))

    @method(name="_Default")
    def hidden_default(self) -> object:
        return self.name

    @member(default=True)
    def Name(self) -> object:
        return self.name

    @member
    def NameLocal(self) -> object:
        """The name in English Excel's own words: TableStyleMedium2 reads Table Style Medium 2; a style of the
        workbook's own reads its name."""
        if self.own is not None:
            self.live()
            return self.name
        prefix, _, words = self.family()
        found = re.fullmatch(r"([A-Za-z]+?)(\d+)", self.name[len(prefix):])
        assert found is not None
        return f"{words} {found[1]} {found[2]}"

    @member
    def TableStyleElements(self) -> object:
        self.live()
        return TableStyleElements(self)

    @member
    def BuiltIn(self) -> object:
        self.live()
        return self.own is None

    @member
    def Parent(self) -> object:
        self.live()
        return TableStyles(self.book)

    @member
    def Application(self) -> object:
        return self.book.application

    def shown_in(self, gallery: str) -> object:
        if self.own is not None:
            self.live()
            return {"ShowAsAvailableTableStyle": self.own.table,
                    "ShowAsAvailablePivotTableStyle": self.own.pivot}.get(gallery, False)
        return self.family()[1] == gallery

    def set_shown(self, gallery: str, value: object) -> None:
        if self.own is not None:
            self._set_own_shown(gallery, value)
            return
        # A built-in style keeps the gallery it shows in: setting it is always error 5.
        to_bool(value)
        raise error(5, "Invalid procedure call or argument")

    @member
    def ShowAsAvailableTableStyle(self) -> object:
        return self.shown_in("ShowAsAvailableTableStyle")

    @setter("ShowAsAvailableTableStyle")
    def _show_table(self, value: object) -> None:
        self.set_shown("ShowAsAvailableTableStyle", value)

    @member
    def ShowAsAvailablePivotTableStyle(self) -> object:
        return self.shown_in("ShowAsAvailablePivotTableStyle")

    @setter("ShowAsAvailablePivotTableStyle")
    def _show_pivot(self, value: object) -> None:
        self.set_shown("ShowAsAvailablePivotTableStyle", value)

    @member
    def ShowAsAvailableSlicerStyle(self) -> object:
        return self.shown_in("ShowAsAvailableSlicerStyle")

    @setter("ShowAsAvailableSlicerStyle")
    def _show_slicer(self, value: object) -> None:
        self.set_shown("ShowAsAvailableSlicerStyle", value)

    @member
    def ShowAsAvailableTimelineStyle(self) -> object:
        return self.shown_in("ShowAsAvailableTimelineStyle")

    @setter("ShowAsAvailableTimelineStyle")
    def _show_timeline(self, value: object) -> None:
        self.set_shown("ShowAsAvailableTimelineStyle", value)

    def _set_own_shown(self, gallery: str, value: object) -> None:
        """A style of the workbook's own shows in the table and pivot table galleries as a macro says; True for the
        slicer or timeline gallery is error 5."""
        from pyopenvba.apps.excel._table_style_own import changed
        from pyopenvba.interpreter._objects import BINDING

        self.live()
        if value is NULL:
            # Typed, VBA's conversion refuses Null with 94; bound late, Excel refuses it with 13.
            raise error(13 if BINDING.late else 94, "Type mismatch" if BINDING.late else "Invalid use of Null")
        wanted = to_bool(value)
        if gallery in ("ShowAsAvailableSlicerStyle", "ShowAsAvailableTimelineStyle"):
            if wanted:
                raise error(5, "Invalid procedure call or argument")
            return
        if gallery == "ShowAsAvailableTableStyle":
            self.own.table = wanted
        else:
            self.own.pivot = wanted
        changed(self.book)

    @method
    def Delete(self) -> object:
        if self.own is not None:
            from pyopenvba.apps.excel._table_style_own import delete

            self.live()
            delete(self.book, self.own)
            return None
        # A built-in style cannot be deleted (tests/fixtures/table_styles.json, table_style_custom/deletes2.json).
        raise error(1004, "Application-defined or object-defined error")

    @method
    def Duplicate(self, NewTableStyleName: object = MISSING) -> object:
        """A copy of a style of the workbook's own (tests/fixtures/table_style_custom/). A built-in style makes none
        until a macro set a font or border of one of the workbook's own styles: error 7 given no name; given one,
        Excel answers 7 or 1004 from one run to the next. After such a set Excel copies the built-in style
        (heldout3.json). Both of those report themselves."""
        if self.own is None:
            if self.book.stylesheet.own_styles_copyable:
                raise VBAUnsupportedError("TableStyle.Duplicate of a built-in style once a macro set a font or border "
                                          "of the workbook's own table styles is not implemented: Excel copies it")
            if NewTableStyleName is MISSING or NewTableStyleName is NULL or NewTableStyleName == "":
                raise error(7, "Out of memory")
            raise VBAUnsupportedError("TableStyle.Duplicate of a built-in style given a name is not implemented: Excel "
                                      "makes nothing and answers error 7 or 1004 from one run to the next")
        from pyopenvba.apps.excel._table_style_own import duplicate

        self.live()
        made = duplicate(self.book, self.own, NewTableStyleName)
        return TableStyle(self.book, made.name, made)


def table_style(book: Workbook, name: object) -> TableStyle:
    """Workbook.TableStyles(name): a built-in style, by its name in any case or by number."""
    found = TableStyles(book).vba_get("Item", [name])
    assert isinstance(found, TableStyle)
    return found


def _style_name(book: Workbook, value: object) -> tuple[str | None, bool]:
    """The style a value names and whether it is one of the workbook's own; None for anything else."""
    if isinstance(value, TableStyle):
        return value.name, value.own is not None
    if isinstance(value, str):
        found = table_style_named(book, value) if value else None
        return (None, False) if found is None else (found.name, found.own is not None)
    return None, False


def default_style(book: Workbook, kind: str) -> object:
    """DefaultTableStyle ("table") or DefaultPivotTableStyle ("pivot")."""
    name = book.stylesheet.table_style_default(kind)
    if name is None:
        return "None"
    return table_style_named(book, name) or TableStyle(book, name)


def set_default_style(book: Workbook, kind: str, value: object) -> None:
    """A built-in style of the kind, or any of the workbook's own whatever galleries it shows in
    (tests/fixtures/table_style_custom/look3.json, defaults save)."""
    name, own = _style_name(book, value)
    allowed = TABLE_STYLES if kind == "table" else PIVOT_STYLES
    book.stylesheet.set_table_style_default(kind, name if own or name in allowed else None)
    book.saved = False


def set_slicer_default(value: object, styles: tuple[str, ...], name: str) -> None:
    found = value.name if isinstance(value, TableStyle) else _BUILT_IN.get(value.lower()) if isinstance(value, str) else None
    if found not in styles:
        raise error(5, "Invalid procedure call or argument")  # Bound early (tests/fixtures/settable_audit.json).
    raise VBAUnsupportedError(f"Workbook.{name} set to another style is not implemented")


#: The workbookPr flags: the setting, the attribute, whether the setting is the attribute turned round, and the
#: setting a workbook has where the file leaves the attribute out.
FLAGS: Final = {
    "ShowPivotTableFieldList": ("hidePivotFieldList", True, True),
    "ShowPivotChartActiveFields": ("showPivotChartFilter", False, False),
    "InactiveListBorderVisible": ("showBorderUnselectedTables", False, True),
}


def flag(book: Workbook, name: str) -> object:
    attribute, inverted, default = FLAGS[name]
    found = book.workbook_pr.get(attribute)
    if found is None:
        return default
    on = found in ("1", "true")
    return not on if inverted else on


def set_flag(book: Workbook, name: str, value: object) -> None:
    from pyopenvba.interpreter._objects import BINDING

    if value is NULL:
        # Typed, VBA's conversion refuses Null with 94; bound late, the workbook refuses it with 13
        # (tests/fixtures/workbook_setters_heldout/round1_excel.json).
        raise error(13 if BINDING.late else 94, "Type mismatch" if BINDING.late else "Invalid use of Null")
    wanted = to_bool(value)
    if wanted == flag(book, name):
        return
    attribute, inverted, _default = FLAGS[name]
    book.workbook_pr[attribute] = "1" if wanted != inverted else "0"
    book.workbook_pr_changed.add(attribute)
    book.saved = False


def file_flag(name: str, value: object) -> bool | None:
    """The Boolean that Date1904, PrecisionAsDisplayed and SaveLinkValues take, or None for a set that changes nothing. Bound late, these
    take a number or a Boolean only: text, even "1", a Currency, a Date or an object is 1004, and Null is no change. Typed, VBA converts
    first, so text is 13 and Null 94 (tests/fixtures/workbook_setters_heldout/round1_excel.json)."""
    from datetime import date

    from pyopenvba.interpreter._objects import BINDING, VBAObject
    from pyopenvba.interpreter._values import VBACurrency, VBADate

    if BINDING.late:
        if value is NULL:
            return None
        if isinstance(value, (str, VBACurrency, VBADate, date, VBAObject)):
            raise error(1004, f"Unable to set the {name} property of the Workbook class")
    elif value is NULL:
        raise error(94, "Invalid use of Null")
    return to_bool(value)


def refused(name: str, number: int) -> None:
    """A setting Excel will not take: error 1004 or 450."""
    if number == 1004:
        raise error(1004, f"Unable to set the {name} property of the Workbook class")
    raise error(450, "Wrong number of arguments or invalid property assignment")


def unmeasured_set(name: str, value: object, text_error: int) -> None:
    """A setting whose place in a saved file was not measured: text is the error Excel gives, anything else
    reports itself unsupported."""
    if isinstance(value, str):
        try:
            to_bool(value)
        except VBARuntimeError:
            if text_error == 1004:
                refused(name, 1004)
            raise
    raise VBAUnsupportedError(f"Workbook.{name} set is not implemented")


ACCURACY_VERSION: Final = VBAInt(0, "Long")

#: Workbook properties as a new workbook, and one saved and opened again, read them
#: (tests/fixtures/workbook_properties.json); those a macro may set it sets for the session, nothing of them
#: reaching the file.
SESSION: Final[dict[str, object]] = {
    "AutoSaveOn": False, "AutoUpdateFrequency": 0, "ChangeHistoryDuration": 0, "CompatibilityVersion": 2,
    "ConflictResolution": 1, "ConnectionsDisabled": False, "DoNotPromptForConvert": True, "EncryptionProvider": "",
    "Excel8CompatibilityMode": False, "HighlightChangesOnScreen": False, "IsAddin": False, "IsInplace": False,
    "KeepChangeHistory": True, "ListChangesOnNewSheet": False, "MultiUserEditing": False,
    "PersonalViewListSettings": True, "PersonalViewPrintSettings": True, "RevisionNumber": 0,
    "ShowConflictHistory": False, "TemplateRemoveExtData": False, "VBASigned": False, "WriteReserved": False,
    "EnvelopeVisible": False,
}
#: Those a set changes: a Boolean, or a Long.
SETTABLE: Final = {"PersonalViewListSettings": bool, "PersonalViewPrintSettings": bool, "TemplateRemoveExtData": bool,
                   "DoNotPromptForConvert": bool, "KeepChangeHistory": bool, "ConflictResolution": int, "IsAddin": bool,
                   "CompatibilityVersion": int}
#: Those a set leaves as they are: ChangeHistoryDuration, which belongs to a shared workbook.
IGNORED_SET: Final = frozenset({"ChangeHistoryDuration"})
#: Those Excel refuses to set with error 5.
REFUSED_ERR5: Final = frozenset({"EncryptionProvider"})
#: Those Excel refuses to set on a workbook not shared, and the message it gives.
REFUSED_SET: Final = {"HighlightChangesOnScreen": "", "ListChangesOnNewSheet": "", "AutoUpdateFrequency": "",
                      "AutoSaveOn": "", "ShowConflictHistory": "Unable to set the ShowConflictHistory property of the "
                                                               "Workbook class"}


def session_value(book: Workbook, name: str) -> object:
    value = book.session_properties.get(name, SESSION[name])
    return VBAInt(value, "Long") if isinstance(value, int) and not isinstance(value, bool) else value


def set_refused_session_value(name: str, value: object) -> None:
    # Bound early VBA converts first, so text is 13 and Null 94 (tests/fixtures/settable_audit.json).
    to_integer(value) if name == "AutoUpdateFrequency" else to_bool(value)
    raise error(1004, REFUSED_SET[name] or "Application-defined or object-defined error")


def set_ignored_session_value(value: object) -> None:
    if value is True or not 1 <= int(to_integer(value)) <= 32767:
        raise error(1004, "Application-defined or object-defined error")


def set_settable_session_value(book: Workbook, name: str, value: object) -> None:
    kind = SETTABLE[name]
    answer = to_bool(value) if kind is bool else int(to_integer(value))
    if name == "ConflictResolution" and answer not in (1, 2):
        # 3 too, on a workbook that is not shared (tests/fixtures/settable_audit.json).
        raise error(1004, "Application-defined or object-defined error")
    book.session_properties[name] = answer


def set_err5_session_value(value: object) -> None:
    to_text(value)
    raise error(5, "Invalid procedure call or argument")


def set_unmeasured_session_value(name: str) -> None:
    raise VBAUnsupportedError(f"Workbook.{name} set is not implemented")


def set_session_value(book: Workbook, name: str, value: object) -> None:
    if name in REFUSED_SET:
        set_refused_session_value(name, value)
        return
    if name in IGNORED_SET:
        set_ignored_session_value(value)
        return
    if name in SETTABLE:
        set_settable_session_value(book, name, value)
        return
    set_unmeasured_session_value(name)


#: xlBordersIndex by the side a style's element names, and each line's LineStyle and Weight.
_SIDES = {8: "top", 9: "bottom", 7: "left", 10: "right", 11: "vertical", 12: "horizontal"}
_LINES = {"thin": (1, 2), "medium": (1, -4138), "double": (-4119, 4), "thick": (1, 4)}


class TableStyleElements(VBACollection, ItemDefault, ExcelObject):
    """A style's 43 elements, numbered from xlWholeTable, 0. Any whole number finds an element
    (tests/fixtures/table_style_elements.json)."""

    vba_type_name = "TableStyleElements"

    def __init__(self, style: TableStyle) -> None:
        self.style = style

    def vba_items(self) -> list[object]:
        return [self.element(number) for number in range(43)]

    def element(self, number: int) -> object:
        if self.style.own is not None:
            from pyopenvba.apps.excel._table_style_own import OwnElement

            return OwnElement(self, number)
        return TableStyleElement(self, number)

    def vba_lookup(self, index: object, items: list[object]) -> object:
        if isinstance(index, str):
            raise error(13, "Type mismatch")
        return self.element(int(to_integer(index, "Long")))

    @member
    def Parent(self) -> object:
        return self.style

    @member
    def Application(self) -> object:
        return self.style.book.application


class TableStyleElement(ExcelObject):
    vba_type_name = "TableStyleElement"

    def __init__(self, owner: TableStyleElements, number: int) -> None:
        self.owner, self.number = owner, number

    def held(self) -> list[Any] | None:
        """The element's bold, italic, font colour, fill colour and sides, or None where it has no format."""
        from pyopenvba.apps.excel._table_style_table import table_styles

        found = table_styles().get(self.owner.style.name)
        if found is None:
            raise VBAUnsupportedError("the elements of a pivot, slicer or timeline style are not implemented")
        return found.get(str(self.number))

    def colour(self, spelled: list[Any] | None) -> object:
        """A colour as Color reads it, as Excel's black where the element gives none."""
        from pyopenvba.apps.excel._styles import Color, bgr

        if spelled is None:
            return 0.0
        colors = self.owner.style.book.stylesheet.colors
        return float(bgr(colors.rrggbb(Color(spelled[0], spelled[1], tint=spelled[2]), "000000")))

    @member
    def Parent(self) -> object:
        return self.owner

    @member
    def Application(self) -> object:
        return self.owner.style.book.application

    @member
    def HasFormat(self) -> object:
        return self.held() is not None

    @member
    def Font(self) -> object:
        return TableStyleFont(self)

    @member
    def Interior(self) -> object:
        return TableStyleInterior(self)

    @member
    def Borders(self, Index: object = MISSING) -> object:
        found = TableStyleBorders(self)
        return found if Index is MISSING else TableStyleBorder(self, int(to_integer(Index, "Long")))

    @member
    def StripeSize(self) -> object:
        if self.held() is None:
            raise error(438, "Object doesn't support this property or method")
        return VBAInt(1, "Long")

    @setter("StripeSize")
    def _set_stripe_size(self, value: object) -> None:
        raise error(5, "Invalid procedure call or argument")

    @method
    def Clear(self) -> object:
        raise error(5, "Invalid procedure call or argument")


def _tint(colour: list[Any]) -> float:
    """A colour's TintAndShade, which the style table keeps out of 32767."""
    return colour[2] / 32767 if abs(colour[2]) > 1 else float(colour[2])


class _ElementPart(ExcelObject):
    def __init__(self, element: TableStyleElement) -> None:
        self.element = element

    @member
    def Parent(self) -> object:
        return self.element

    @member
    def Application(self) -> object:
        return self.element.owner.style.book.application


class TableStyleFont(_ElementPart):
    """An element's font. A built-in style's fonts take no change the model follows."""

    vba_type_name = "Font"

    def _read(self, place: int, name: str) -> object:
        held = self.element.held()
        if held is None:
            raise error(1004, f"Unable to get the {name} property of the Font class")
        return NULL if held[place] is None else held[place]

    def _colour(self) -> list[Any] | None:
        held = self.element.held()
        if held is None:
            raise error(438, "Object doesn't support this property or method")
        return held[2]

    @member
    def Bold(self) -> object:
        return self._read(0, "Bold")

    @member
    def Italic(self) -> object:
        return self._read(1, "Italic")

    @member
    def Color(self) -> object:
        colour = self._colour()
        return NULL if colour is None else self.element.colour(colour)

    @member
    def ThemeColor(self) -> object:
        colour = self._colour()
        return NULL if colour is None or colour[0] != "theme" else VBAInt(colour[1] + 1, "Long")

    @member
    def TintAndShade(self) -> object:
        colour = self._colour()
        return NULL if colour is None else _tint(colour)


class TableStyleInterior(_ElementPart):
    vba_type_name = "Interior"

    def _colour(self) -> list[Any] | None:
        held = self.element.held()
        return None if held is None else held[3]

    @member
    def Color(self) -> object:
        return self.element.colour(self._colour())

    @setter("Color")
    def _set_color(self, value: object) -> None:
        raise error(5, "Invalid procedure call or argument")

    @member
    def ThemeColor(self) -> object:
        colour = self._colour()
        return NULL if colour is None or colour[0] != "theme" else VBAInt(colour[1] + 1, "Long")

    @member
    def TintAndShade(self) -> object:
        colour = self._colour()
        return NULL if colour is None else _tint(colour)


class TableStyleBorders(_ElementPart):
    vba_type_name = "Borders"

    @member(default=True)
    def Item(self, Index: object = MISSING) -> object:
        return TableStyleBorder(self.element, int(to_integer(Index, "Long")))


class TableStyleBorder(_ElementPart):
    vba_type_name = "Border"

    def __init__(self, element: TableStyleElement, edge: int) -> None:
        super().__init__(element)
        self.edge = edge

    def _side(self, name: str) -> list[Any] | None:
        held = self.element.held()
        if held is None:
            raise error(1004, f"Unable to get the {name} property of the Border class")
        return held[4].get(_SIDES.get(self.edge, ""))

    @member
    def LineStyle(self) -> object:
        side = self._side("LineStyle")
        return VBAInt(-4142 if side is None else _LINES[side[0]][0], "Long")

    @member
    def Weight(self) -> object:
        side = self._side("Weight")
        return VBAInt(2 if side is None else _LINES[side[0]][1], "Long")

    @member
    def Color(self) -> object:
        if self.element.held() is None:
            raise error(438, "Object doesn't support this property or method")
        side = self._side("Color")
        return self.element.colour(None if side is None else side[1])
