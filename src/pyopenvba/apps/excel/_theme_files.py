"""A workbook theme's colour and font schemes read from and written to their own files: ThemeColorScheme.Load and Save,
ThemeFontScheme.Load and Save, and the ThemeEffectScheme.Load the model refuses.

Measured in live Excel (scripts/measure_theme_files.py, tests/fixtures/theme_files.json). Save writes the scheme as Excel
spells it in the theme part, one element per colour or font with nothing between, under the XML declaration and a CRLF,
named after the file without its extension. Load takes a scheme file in the same shape: Excel accepts spaces between the
elements, other prefixes and lowercase hex, and writes the scheme back in its own spelling, under the file's own name, into
the theme part at the next save, where the workbook part drops its defaultThemeVersion. A colour set through
ThemeColor.RGB is written as an srgbClr even where it equals the system colour it replaces.

What the model refuses by name, rather than guess: a colour Excel works out (a preset colour, an srgbClr with modifiers, a
hex spelling shorter than six digits, a system colour other than windowText, window and highlight, which answer this
machine's Windows colours); a font scheme whose Latin heading or body typeface differs from the theme's, since Excel then
renames every cell style's font and resizes rows and columns; and every effect scheme, which Excel rewrites on loading
(an image fill becomes a gradient) by rules not measured.
"""
from __future__ import annotations

import os
import re
from pathlib import Path
from typing import TYPE_CHECKING
from xml.etree import ElementTree as ET

from pyopenvba.exceptions import VBAUnsupportedError
from pyopenvba.interpreter._files import native_path, on_disk
from pyopenvba.interpreter._values import MISSING, error, to_text

if TYPE_CHECKING:
    from pyopenvba.apps.excel._model import Workbook
    from pyopenvba.powerquery._opc import OpcFile

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
#: The places of a clrScheme in the order the file must give them, msoThemeColorSchemeIndex from 1.
#: Where each place's colour sits in Colors.theme, which starts with the lights.
THEME_PLACE = (1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11)
PLACES = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
#: The system colours a sysClr names that were measured, as Windows answers them here; Excel writes them as lastClr.
_SYSTEM = {"windowText": "000000", "window": "FFFFFF", "highlight": "0078D7"}
_CONTENTS = "The file cannot be opened due to problems with the contents."
#: Characters Windows refuses in a file name, which make Save fail as a method.
_REFUSED = set('<>:"|?*')


def _contents() -> Exception:
    return error(-2147024809, _CONTENTS)


def _escape(value: str) -> str:
    return value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def _qualified(name: str) -> str:
    if name.startswith("{" + _A + "}"):
        return "a:" + name[len(_A) + 2:]
    if name.startswith("{"):
        raise VBAUnsupportedError("a theme scheme with elements or attributes of another namespace is not implemented")
    return name


def spelled(element: ET.Element) -> str:
    """An element as Excel writes it into a scheme: the drawing namespace as a:, attributes in the file's order, nothing
    between elements, an empty one closed with />."""
    if (element.text or "").strip() or any((child.tail or "").strip() for child in element):
        raise VBAUnsupportedError("a theme scheme with text inside its elements is not implemented")
    tag = _qualified(element.tag)
    attributes = "".join(f' {_qualified(key)}="{_escape(value)}"' for key, value in element.attrib.items()
                         if not key.startswith("xmlns"))
    if not len(element):
        return f"<{tag}{attributes}/>"
    return f"<{tag}{attributes}>{''.join(spelled(child) for child in element)}</{tag}>"


def _tree(data: bytes) -> ET.Element:
    from pyopenvba.apps.excel._charts_file import xml_tree

    try:
        return xml_tree(data)
    except Exception:  # noqa: BLE001 - expat's errors and the refused DTD both mean a file Excel cannot read
        raise _contents() from None


def _theme_part(book: Workbook) -> str | None:
    """The theme part the workbook was read from, or the one a new workbook has."""
    package = book.package
    if package is None:
        from pyopenvba._templates import EMPTY_XLSM_BYTES
        from pyopenvba.powerquery._opc import OpcFile

        return OpcFile.parse(EMPTY_XLSM_BYTES).read("xl/theme/theme1.xml").decode("utf-8")
    for name in package.names():
        if re.fullmatch(r"xl/theme/theme\d+\.xml", name):
            return package.read(name).decode("utf-8", errors="replace")
    return None


def _from_part(book: Workbook, kind: str) -> tuple[str, str]:
    text = _theme_part(book)
    if text is None:
        raise VBAUnsupportedError("the theme schemes of a workbook with no theme part are not implemented")
    found = _tree(text.encode("utf-8")).find(f"{{{_A}}}themeElements/{{{_A}}}{kind}")
    if found is None:
        raise VBAUnsupportedError(f"a theme part with no {kind} is not implemented")
    return found.get("name", ""), "".join(spelled(child) for child in found)


def current(book: Workbook, kind: str) -> tuple[str, str]:
    """A scheme as it stands, ``clrScheme`` or ``fontScheme``: its name and its children as Excel spells them, with the
    colours a macro set as srgbClr."""
    name, inner = book.theme_loaded[kind] if kind in book.theme_loaded else _from_part(book, kind)
    if kind == "clrScheme":
        for place in sorted(book.theme_colours_set):
            value = book.stylesheet.colors.theme[THEME_PLACE[place - 1]]
            tag = PLACES[place - 1]
            inner = re.sub(rf"<a:{tag}>.*?</a:{tag}>", f'<a:{tag}><a:srgbClr val="{value}"/></a:{tag}>', inner, count=1)
    return name, inner


def typeface(book: Workbook, which: int, place: int) -> str:
    """ThemeFont.Name past the Latin one: msoThemeComplexScript (2) is the cs typeface, msoThemeEastAsian (3) the ea."""
    group = ("majorFont", "minorFont")[which]
    script = {2: "cs", 3: "ea"}[place]
    found = re.search(rf'<a:{group}>.*?<a:{script} typeface="([^"]*)"', current(book, "fontScheme")[1])
    if found is None:
        return ""
    text = found.group(1)
    for entity, character in (("&lt;", "<"), ("&gt;", ">"), ("&quot;", '"'), ("&apos;", "'"), ("&amp;", "&")):
        text = text.replace(entity, character)
    return text


def _class(kind: str) -> str:
    return {"clrScheme": "ThemeColorScheme", "fontScheme": "ThemeFontScheme"}[kind]


def save(book: Workbook, kind: str, file_name: object) -> None:
    """ThemeColorScheme.Save and ThemeFontScheme.Save: the scheme as it stands, named after the file. Saved stays as it is."""
    if file_name is MISSING:
        raise error(450, "Wrong number of arguments or invalid property assignment")
    book.application.outside(f"{_class(kind)}.Save")
    text = to_text(file_name)
    if not text:
        raise error(76, "Path not found")
    name = os.path.basename(native_path(text))
    if _REFUSED & set(name):
        raise error(-2147286917, f"Method 'Save' of object '{_class(kind)}' failed")
    path = Path(on_disk(text))
    if path.is_dir():
        raise error(70, "Permission denied")
    if not path.parent.is_dir():
        raise error(76, "Path not found")
    _, inner = current(book, kind)
    stem = name.rsplit(".", 1)[0] if "." in name else name
    written = f'{_HEAD}<a:{kind} xmlns:a="{_A}" name="{_escape(stem)}">{inner}</a:{kind}>'
    try:
        path.write_bytes(written.encode("utf-8"))
    except PermissionError:
        raise error(70, "Permission denied") from None


def _read(book: Workbook, kind: str, file_name: object) -> ET.Element:
    if file_name is MISSING:
        raise error(450, "Wrong number of arguments or invalid property assignment")
    book.application.outside(f"{_class(kind)}.Load")
    text = to_text(file_name)
    if not text:
        raise error(-2147024809, "The specified value is out of range.")
    path = Path(on_disk(text))
    if path.is_dir():
        raise error(70, "Permission denied")
    if not path.parent.is_dir():
        raise error(76, "Path not found")
    if not path.is_file():
        raise error(432, "File name or class name not found during Automation operation")
    root = _tree(path.read_bytes())
    if root.tag != f"{{{_A}}}{kind}" or "name" not in root.attrib:
        raise _contents()
    return root


def _colour(place: ET.Element) -> tuple[str, str]:
    """A place's colour as RRGGBB, and the element Excel writes for it."""
    if len(place) != 1:
        raise VBAUnsupportedError("a scheme colour with no colour or several is not implemented")
    found = place[0]
    kind = found.tag.rsplit("}", 1)[-1]
    if kind == "schemeClr":
        raise _contents()
    if len(found):
        raise VBAUnsupportedError("a scheme colour with modifiers is not implemented")
    if kind == "srgbClr":
        value = found.get("val", "")
        if not re.fullmatch(r"[0-9A-Fa-f]+", value) or len(value) > 6:
            raise _contents()
        if len(value) < 6:
            raise VBAUnsupportedError("a scheme colour of fewer than six hex digits is not implemented")
        return value.upper(), f'<a:srgbClr val="{value.upper()}"/>'
    if kind == "sysClr":
        system = found.get("val", "")
        if system not in _SYSTEM:
            raise VBAUnsupportedError(f"a scheme's system colour {system!r} is not implemented")
        return _SYSTEM[system], f'<a:sysClr val="{system}" lastClr="{_SYSTEM[system]}"/>'
    raise VBAUnsupportedError(f"a scheme colour given as {kind} is not implemented")


def load_colours(book: Workbook, file_name: object) -> None:
    """ThemeColorScheme.Load: the twelve colours in order, then an extLst Excel keeps; anything else after them it drops."""
    root = _read(book, "clrScheme", file_name)
    children = list(root)
    if [child.tag for child in children[:len(PLACES)]] != [f"{{{_A}}}{place}" for place in PLACES]:
        raise _contents()
    values: list[str] = []
    inner = ""
    for tag, child in zip(PLACES, children):
        value, element = _colour(child)
        values.append(value)
        inner += f"<a:{tag}>{element}</a:{tag}>"
    inner += "".join(spelled(child) for child in children[len(PLACES):] if child.tag == f"{{{_A}}}extLst")
    theme = list(book.stylesheet.colors.theme)
    for place, value in enumerate(values):
        theme[THEME_PLACE[place]] = value
    book.stylesheet.colors.theme = tuple(theme)
    book.theme_loaded["clrScheme"] = (root.attrib["name"], inner)
    book.theme_colours_set.clear()
    book.saved = False


def load_fonts(book: Workbook, file_name: object) -> None:
    """ThemeFontScheme.Load of a scheme whose Latin heading and body typefaces are the theme's."""
    root = _read(book, "fontScheme", file_name)
    faces: list[str] = []
    for group in ("majorFont", "minorFont"):
        found = root.find(f"{{{_A}}}{group}")
        if found is None:
            raise _contents()
        latin = found.find(f"{{{_A}}}latin")
        faces.append(latin.get("typeface", "") if latin is not None else "")
    if tuple(faces) != book.stylesheet.theme_fonts:
        raise VBAUnsupportedError("ThemeFontScheme.Load of a scheme with other Latin typefaces is not implemented: Excel "
                                  "renames the cell styles' fonts and resizes rows and columns")
    book.theme_loaded["fontScheme"] = (root.attrib["name"], "".join(spelled(child) for child in root))
    book.saved = False


def load_effects(book: Workbook, file_name: object) -> None:
    """ThemeEffectScheme.Load: Excel's errors, then a refusal, since Excel rewrites the scheme it loads."""
    from pyopenvba.exceptions import PowerQueryError
    from pyopenvba.powerquery._opc import OpcFile

    if file_name is MISSING:
        raise error(450, "Wrong number of arguments or invalid property assignment")
    book.application.outside("ThemeEffectScheme.Load")
    text = to_text(file_name)
    if not text:
        raise error(-2147024809, "The specified value is out of range.")
    path = Path(on_disk(text))
    if not path.is_file():
        raise _contents()
    try:
        package = OpcFile.parse(path.read_bytes())
    except PowerQueryError:
        raise _contents() from None
    if not any(re.search(r"(^|/)theme\d+\.xml$", name) and b"<a:fmtScheme" in package.read(name) for name in package.names()):
        raise _contents()
    raise VBAUnsupportedError("ThemeEffectScheme.Load is not implemented: Excel rewrites the effect scheme it loads")


def write(book: Workbook, package: OpcFile) -> None:
    """The schemes a macro loaded or changed, written into the theme part; the workbook part then drops its
    defaultThemeVersion."""
    if not book.theme_colours_set and not book.theme_loaded:
        return
    part = next((name for name in package.names() if re.fullmatch(r"xl/theme/theme\d+\.xml", name)), None)
    if part is None:
        raise VBAUnsupportedError("saving a changed theme into a workbook with no theme part is not implemented")
    text = package.read(part).decode("utf-8")
    for kind in ("clrScheme", "fontScheme"):
        if kind in book.theme_loaded or (kind == "clrScheme" and book.theme_colours_set):
            name, inner = current(book, kind)
            element = f'<a:{kind} name="{_escape(name)}">{inner}</a:{kind}>'
            text = re.sub(rf"<a:{kind}\b[^>]*>.*?</a:{kind}>", lambda _: element, text, count=1, flags=re.DOTALL)
    package.write(part, text.encode("utf-8"))
    if package.has("xl/workbook.xml"):
        workbook = package.read("xl/workbook.xml").decode("utf-8")
        package.write("xl/workbook.xml", re.sub(r'(<workbookPr\b[^>]*?) defaultThemeVersion="[^"]*"', r"\1", workbook,
                                                count=1).encode("utf-8"))
    book.theme_colours_set.clear()
    book.theme_loaded.clear()
