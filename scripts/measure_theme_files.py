"""A theme's colour and font schemes read from and written to files, in live Excel: ThemeColorScheme.Load, Save and
GetCustomColor, ThemeFontScheme.Load and Save, and ThemeEffectScheme.Load. Each case runs its own procedure on a new
workbook (or on a book the script wrote), in a folder under TEMP holding the scheme files below, and answers each
statement as TypeName:value or e<number>. Beside the answers are the scheme files the case saved, byte for byte, and,
where the case saves its workbook, the theme part's clrScheme and fontScheme and the workbook part's workbookPr.

    python scripts/measure_theme_files.py live [FILE]           Excel's answers, under live.lock
    python scripts/measure_theme_files.py predict ROUND          the model's answers for a held-out round, with a digest
    python scripts/measure_theme_files.py score [FILE]           the model against a fixture

The fixture is tests/fixtures/theme_files.json unless FILE names another. A held-out round is
tests/fixtures/theme_files_heldout/roundN.json: predict writes the model's answers and their digest there first, then
live measures Excel into the same file.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
FIXTURE = ROOT / "tests" / "fixtures" / "theme_files.json"
HELDOUT = ROOT / "tests" / "fixtures" / "theme_files_heldout"
A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
PLACES = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]


def _shared_git() -> Path:
    git = ROOT / ".git"
    if git.is_file():
        return Path(git.read_text(encoding="utf-8").split(":", 1)[1].strip()).parents[1]
    return git


LOCK = _shared_git() / "excel-coordination" / "live.lock"
TAG = f"measure_theme_files {os.getpid()}"


# --- the files the cases load ------------------------------------------------------------------------------------------

def _body(colour: dict[str, str] | None = None, skip: str = "", swap: bool = False, step: int = 1) -> str:
    places = list(PLACES)
    if swap:
        places[4], places[5] = places[5], places[4]
    out = ""
    for at, place in enumerate(places):
        if place == skip:
            continue
        value = f"{(at + 1) * step % 256:02X}"
        inner = (colour or {}).get(place, f'<a:srgbClr val="{value}{value}{value}"/>')
        out += f"<a:{place}>{inner}</a:{place}>"
    return out


def _scheme(name: str | None, body: str) -> str:
    named = "" if name is None else f' name="{name}"'
    return f"{HEAD}<a:clrScheme {A}{named}>{body}</a:clrScheme>"


def _template_theme() -> str:
    from pyopenvba.apps.excel._io import _template_style_parts

    return _template_style_parts()[1]


def _fonts(name: str | None = "f", major: str = "Aptos Display", minor: str = "Aptos Narrow", ea: str = "",
           jpan: str = "") -> str:
    """A font scheme as Excel saves a new workbook's, with the faces given."""
    found = re.search(r'<a:fontScheme name="Office">(.*?)</a:fontScheme>', _template_theme(), re.S)
    assert found is not None
    inner = found.group(1)
    inner = inner.replace('<a:majorFont><a:latin typeface="Aptos Display"', f'<a:majorFont><a:latin typeface="{major}"', 1)
    inner = inner.replace('<a:minorFont><a:latin typeface="Aptos Narrow" panose="02110004020202020204"/><a:ea typeface=""/>',
                          f'<a:minorFont><a:latin typeface="{minor}" panose="02110004020202020204"/><a:ea typeface="{ea}"/>', 1)
    if jpan:
        inner = inner.replace('<a:font script="Jpan" typeface="游ゴシック"/>', f'<a:font script="Jpan" typeface="{jpan}"/>', 1)
    named = "" if name is None else f' name="{name}"'
    return f"{HEAD}<a:fontScheme {A}{named}>{inner}</a:fontScheme>"


def _effects() -> bytes:
    """An effect file of the script's own: a package whose theme part is a new workbook's."""
    import io

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/theme/theme/themeManager.xml" ContentType="application/vnd.openxmlformats-officedocument.themeManager+xml"/><Override PartName="/theme/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>')
        package.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="theme/theme/themeManager.xml"/></Relationships>')
        package.writestr("theme/theme/themeManager.xml", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a:themeManager {A}/>')
        package.writestr("theme/theme/_rels/themeManager.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme1.xml"/></Relationships>')
        package.writestr("theme/theme/theme1.xml", _template_theme().replace('<a:fmtScheme name="Office">', '<a:fmtScheme name="Made">', 1))
    return buffer.getvalue()


def _book(theme_change: Any) -> bytes:
    """A new workbook as the model saves it, with its theme part changed."""
    from pyopenvba.apps.excel import ExcelApplication

    folder = Path(tempfile.mkdtemp(prefix="theme_book_"))
    try:
        app = ExcelApplication()
        book = app.add_workbook()
        book.save_as(str(folder / "b.xlsx"))
        out = folder / "out.xlsx"
        with zipfile.ZipFile(folder / "b.xlsx") as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if re.fullmatch(r"xl/theme/theme\d+\.xml", item.filename):
                    data = theme_change(data.decode("utf-8")).encode("utf-8")
                target.writestr(item, data)
        return out.read_bytes()
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def _custom(text: str) -> str:
    custom = ('<a:custClrLst><a:custClr name="Brand"><a:srgbClr val="123456"/></a:custClr><a:custClr name="Sys">'
              '<a:sysClr val="windowText" lastClr="000000"/></a:custClr></a:custClrLst>')
    changed = text.replace("<a:extraClrSchemeLst/>", "<a:extraClrSchemeLst/>" + custom, 1)
    assert custom in changed
    return changed


def _pretty(text: str) -> str:
    return re.sub(r'<a:clrScheme name="Office">.*?</a:clrScheme>', lambda m: m.group(0).replace("><", ">\n  <"), text, flags=re.S)


def inputs(variant: int = 0) -> dict[str, bytes]:
    """The files a round loads; variant moves the colours and names of a held-out round."""
    step = 1 + variant * 7
    tag = "" if not variant else f"{variant}"
    texts = {
        "changed.xml": _scheme(f"Changed{tag}", _body(step=step, colour={"dk1": '<a:sysClr val="windowText" lastClr="000000"/>'})),
        "pretty.xml": _scheme(f"Zed{tag}", "\n  " + _body(step=step).replace("</a:", "\n  </a:").replace("><a:", ">\n    <a:") + "\n")
        .replace('val="05', 'val="0a'),
        "attrs.xml": f'{HEAD}<a:clrScheme name="At{tag}" {A}>' + _body(step=step, colour={"accent1": '<a:srgbClr val="abcdef" />'})
        + "</a:clrScheme>",
        "defns.xml": HEAD + f'<clrScheme xmlns="http://schemas.openxmlformats.org/drawingml/2006/main" name="D{tag}">'
        + _body(step=step).replace("a:", "") + "</clrScheme>",
        "bom.xml": "﻿" + _scheme(f"B{tag}", _body(step=step)),
        "amp.xml": _scheme(f"R&amp;D &lt;{tag}&gt; &quot;q&quot;", _body(step=step)),
        "ext.xml": _scheme(f"E{tag}", _body(step=step) + '<a:extLst><a:ext uri="{X}"/></a:extLst>'),
        "extra.xml": _scheme(f"X{tag}", _body(step=step) + '<a:dk1><a:srgbClr val="FFFFFF"/></a:dk1>'),
        "sysother.xml": _scheme(f"Y{tag}", _body(step=step, colour={"dk2": '<a:sysClr val="highlight" lastClr="0078D7"/>',
                                                                     "dk1": '<a:sysClr val="windowText"/>'})),
        "syslower.xml": _scheme(f"SL{tag}", _body(step=step, colour={"lt1": '<a:sysClr val="window" lastClr="0a0b0c"/>'})),
        "garbage.xml": "this is not xml at all",
        "noname.xml": _scheme(None, _body(step=step)),
        "short.xml": _scheme("S", _body(step=step, skip="folHlink")),
        "swapped.xml": _scheme("W", _body(step=step, swap=True)),
        "scheme.xml": _scheme("K", _body(step=step, colour={"accent1": '<a:schemeClr val="accent2"/>'})),
        "hex7.xml": _scheme("H7", _body(step=step, colour={"accent1": '<a:srgbClr val="1234567"/>'})),
        "hexbad.xml": _scheme("HG", _body(step=step, colour={"accent1": '<a:srgbClr val="GG0000"/>'})),
        "theme_root.xml": f'{HEAD}<a:theme {A} name="T"><a:themeElements><a:clrScheme name="T">{_body(step=step)}'
        "</a:clrScheme></a:themeElements></a:theme>",
        "prst.xml": _scheme("P", _body(step=step, colour={"accent1": '<a:prstClr val="red"/>'})),
        "mods.xml": _scheme("M", _body(step=step, colour={"accent1": '<a:srgbClr val="808080"><a:lumMod val="50000"/></a:srgbClr>'})),
        "hex4.xml": _scheme("H4", _body(step=step, colour={"accent1": '<a:srgbClr val="1234"/>'})),
        "hex5.xml": _scheme("H5", _body(step=step, colour={"accent1": '<a:srgbClr val="12345"/>'})),
        "fonts_same.xml": _fonts(f"Same &amp; X{tag}", ea="MS Gothic" if not variant else "Meiryo UI",
                                 jpan="Meiryo" if not variant else "Yu Gothic"),
        "fonts_pretty.xml": _fonts(f"Pretty{tag}").replace("><", ">\n    <"),
        "fonts_other.xml": _fonts("Other", major="Georgia", minor="Arial"),
        "fonts_noname.xml": _fonts(None),
        "fonts_nomajor.xml": re.sub(r"<a:majorFont>.*?</a:majorFont>", "", _fonts("NM"), flags=re.S),
    }
    files = {name: text.encode("utf-8") for name, text in texts.items()}
    files["notzip.eftx"] = b"not a zip"
    files["made.eftx"] = _effects()
    import io

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as empty:
        empty.writestr("a.txt", "x")
    files["empty.eftx"] = buffer.getvalue()
    files["custom.xlsx"] = _book(_custom)
    files["pretty.xlsx"] = _book(_pretty)
    return files


# --- the cases ----------------------------------------------------------------------------------------------------------

def _loads(name: str, statements: list[str]) -> dict[str, Any]:
    return {"name": name, "statements": statements, "files": [f"out_{name}.xml"], "book": True}


COLOUR_LOADS = ["changed", "pretty", "attrs", "defns", "bom", "amp", "ext", "extra", "sysother", "syslower"]
COLOUR_REFUSED = ["prst", "mods", "hex4", "hex5"]
BAD_COLOURS = ["garbage", "noname", "short", "swapped", "scheme", "hex7", "hexbad", "theme_root"]


def cases(variant: int = 0) -> list[dict[str, Any]]:
    """The cases of a round. A case whose Excel answer the model refuses by name says so in ``refused``."""
    k = variant
    rgb = f"RGB({1 + k}, {2 + k}, {3 + k})"
    found: list[dict[str, Any]] = [
        {"name": "save_new", "statements": ['S.Save P & "c.xml"', "v = wb.Saved"], "files": ["c.xml"]},
        {"name": "font_save_new", "statements": ['FS.Save P & "f.xml"', "v = wb.Saved"], "files": ["f.xml"]},
        {"name": "save_names", "statements": ['S.Save P & "a.b.xml"', 'S.Save P & "noext"', 'S.Save P & "x&y.xml"',
                                              'FS.Save P & "f.g.txt"'],
         "files": ["a.b.xml", "noext", "x&y.xml", "f.g.txt"]},
        {"name": "save_set", "statements": [f"S.Colors(5).RGB = {rgb}", "S.Colors(1).RGB = RGB(10, 20, 30)", 'S.Save P & "c2.xml"',
                                            "v = wb.Saved"], "files": ["c2.xml"], "book": True},
        {"name": "save_same", "statements": ["S.Colors(1).RGB = 0", "S.Colors(2).RGB = &HFFFFFF", "S.Colors(6).RGB = &H3271E9",
                                             'S.Save P & "same.xml"'], "files": ["same.xml"], "book": True},
        {"name": "save_over", "statements": ['S.Save P & "over.xml"', f"S.Colors(3).RGB = {rgb}", 'S.Save P & "over.xml"',
                                             "v = wb.Saved"], "files": ["over.xml"]},
        {"name": "save_errors", "statements": ['S.Save P & "nodir\\c.xml"', 'S.Save ""', 'S.Save P & "q<.xml"', 'S.Save P & "q?.xml"',
                                               "S.Save Left(P, Len(P) - 1)", 'FS.Save P & "nodir\\f.xml"', 'FS.Save ""',
                                               'FS.Save P & "q|.xml"', "FS.Save Left(P, Len(P) - 1)", "v = wb.Saved"]},
        {"name": "late_no_arguments", "statements": ["o.Load", "o.Save", "v = o.GetCustomColor()", "o.Load 5", "f.Load", "f.Save",
                                                     "e.Load", "v = wb.Saved"]},
        {"name": "custom_new", "statements": ['v = S.GetCustomColor("x")', 'v = S.GetCustomColor("")',
                                              'v = S.GetCustomColor("Accent 1")', "v = S.GetCustomColor(5)", f'v = S.GetCustomColor("Name{k}")']},
        {"name": "custom_file", "open": "custom.xlsx",
         "statements": ['v = S.GetCustomColor("Brand")', 'v = S.GetCustomColor("brand")', 'v = S.GetCustomColor("Sys")',
                        'S.Load P & "attrs.xml"', 'v = S.GetCustomColor("Brand")']},
        {"name": "load_cells", "statements": ["wb.Sheets(1).Range(\"A1\").Interior.ThemeColor = xlThemeColorAccent1",
                                              "wb.Sheets(1).Range(\"A2\").Font.ThemeColor = xlThemeColorDark1",
                                              'S.Load P & "changed.xml"', "v = Colours(wb)",
                                              'v = Hex(wb.Sheets(1).Range("A1").Interior.Color)',
                                              'v = Hex(wb.Sheets(1).Range("A2").Font.Color)', "v = wb.Saved",
                                              'S.Save P & "out_load_cells.xml"'],
         "files": ["out_load_cells.xml"], "book": True},
        *[_loads(f"load_{name}", [f'S.Load P & "{name}.xml"', "v = Colours(wb)", "v = wb.Saved", f'S.Save P & "out_load_{name}.xml"'])
          for name in COLOUR_LOADS],
        *[{**_loads(f"refused_{name}", [f'S.Load P & "{name}.xml"', "v = Colours(wb)", f'S.Save P & "out_refused_{name}.xml"']),
           "refused": True} for name in COLOUR_REFUSED],
        {"name": "load_bad", "statements": [*(f'S.Load P & "{name}.xml"' for name in BAD_COLOURS), 'S.Load P & "missing.xml"',
                                            'S.Load P & "nodir\\x.xml"', "S.Load Left(P, Len(P) - 1)", 'S.Load ""',
                                            'S.Load P & "fonts_same.xml"', "v = Colours(wb)", "v = wb.Saved"], "book": True},
        {"name": "load_over_set", "statements": [f"S.Colors(3).RGB = {rgb}", 'S.Load P & "attrs.xml"', "v = Colours(wb)",
                                                 "S.Colors(12).RGB = RGB(7, 7, 7)", "v = Colours(wb)", 'S.Save P & "out_over_set.xml"'],
         "files": ["out_over_set.xml"], "book": True},
        {"name": "pretty_book", "open": "pretty.xlsx", "statements": ["v = Colours(wb)", 'S.Save P & "out_pretty_book.xml"',
                                                                      "S.Colors(6).RGB = RGB(4, 4, 4)"],
         "files": ["out_pretty_book.xml"], "book": True},
        {"name": "font_same", "statements": ['FS.Load P & "fonts_same.xml"', "v = Faces(wb)", "v = wb.Saved",
                                             'FS.Save P & "out_font_same.xml"'], "files": ["out_font_same.xml"], "book": True},
        {"name": "font_pretty", "statements": ['FS.Load P & "fonts_pretty.xml"', "v = Faces(wb)", 'FS.Save P & "out_font_pretty.xml"'],
         "files": ["out_font_pretty.xml"], "book": True},
        {"name": "font_bad", "statements": ['FS.Load P & "missing.xml"', 'FS.Load P & "nodir\\f.xml"', "FS.Load Left(P, Len(P) - 1)",
                                            'FS.Load ""', 'FS.Load P & "garbage.xml"', 'FS.Load P & "changed.xml"',
                                            'FS.Load P & "fonts_nomajor.xml"', 'FS.Load P & "fonts_noname.xml"',
                                            'FS.Load P & "theme_root.xml"', "v = Faces(wb)", "v = wb.Saved"], "book": True},
        {"name": "refused_font_other", "statements": ["v = wb.Sheets(1).StandardHeight", 'FS.Load P & "fonts_other.xml"', "v = Faces(wb)",
                                                      'v = wb.Sheets(1).Range("A1").Font.Name', "v = wb.Sheets(1).StandardHeight",
                                                      'FS.Save P & "out_font_other.xml"'],
         "files": ["out_font_other.xml"], "book": True, "refused": True},
        {"name": "effect_bad", "statements": ['ES.Load ""', 'ES.Load P & "missing.eftx"', 'ES.Load P & "nodir\\x.eftx"',
                                              "ES.Load Left(P, Len(P) - 1)", 'ES.Load P & "notzip.eftx"', 'ES.Load P & "empty.eftx"',
                                              'ES.Load P & "changed.xml"', "v = wb.Saved"], "book": True},
        {"name": "refused_effect_made", "statements": ['ES.Load P & "made.eftx"', "v = wb.Saved"], "book": True, "refused": True},
    ]
    return found


SEPARATOR = "%%"


def macro(case: dict[str, Any]) -> str:
    body = "".join(f"""    Err.Clear: v = Empty
    {statement}
    out = out & "{SEPARATOR}" & IIf(Err.Number, "e" & Err.Number, TypeName(v) & ":" & CStr(v))
""" for statement in case["statements"])
    opened = f'Workbooks.Open(P & "{case["open"]}")' if case.get("open") else "Workbooks.Add"
    book = f'    wb.SaveAs P & "{case["name"]}.xlsx", 51\n' if case.get("book") else ""
    return f"""Function Colours(wb As Workbook) As String
    Dim i As Long, s As String
    For i = 1 To 12
        s = s & " " & Hex(wb.Theme.ThemeColorScheme.Colors(i).RGB)
    Next
    Colours = Mid(s, 2)
End Function

Function Faces(wb As Workbook) As String
    Dim s As String, i As Long
    For i = 1 To 3
        s = s & "/" & wb.Theme.ThemeFontScheme.MajorFont.Item(i).Name
    Next
    For i = 1 To 3
        s = s & "/" & wb.Theme.ThemeFontScheme.MinorFont.Item(i).Name
    Next
    Faces = Mid(s, 2)
End Function

Function Probe(folder As String) As String
    Dim wb As Workbook, out As String, v As Variant, P As String
    Dim S As ThemeColorScheme, FS As ThemeFontScheme, ES As ThemeEffectScheme, o As Object, f As Object, e As Object
    P = folder & "\\"
    Set wb = {opened}
    Set S = wb.Theme.ThemeColorScheme: Set o = S
    Set FS = wb.Theme.ThemeFontScheme: Set f = FS
    Set ES = wb.Theme.ThemeEffectScheme: Set e = ES
    On Error Resume Next
{body}    On Error GoTo 0
{book}    wb.Close SaveChanges:=False
    Probe = Mid(out, {len(SEPARATOR) + 1})
End Function
"""


def _element(text: str, kind: str) -> str:
    found = re.search(rf"<a:{kind}\b.*?</a:{kind}>", text, re.S)
    return found.group(0) if found else ""


def outcome(case: dict[str, Any], folder: Path, answer: str) -> dict[str, Any]:
    """A case's answers, the scheme files it wrote and its saved workbook's theme schemes."""
    found: dict[str, Any] = {"answers": answer.split(SEPARATOR)}
    found["files"] = {name: (folder / name).read_bytes().decode("utf-8") if (folder / name).is_file() else None
                      for name in case.get("files", [])}
    book = folder / f"{case['name']}.xlsx"
    if case.get("book") and book.is_file():
        with zipfile.ZipFile(book) as package:
            theme = next(package.read(n).decode("utf-8") for n in package.namelist() if re.fullmatch(r"xl/theme/theme\d+\.xml", n))
            workbook = package.read("xl/workbook.xml").decode("utf-8")
        properties = re.search(r"<workbookPr\b[^>]*>", workbook)
        found["book"] = {"clrScheme": _element(theme, "clrScheme"), "fontScheme": _element(theme, "fontScheme"),
                         "workbookPr": properties.group(0) if properties else ""}
    return found


def _folder(variant: int) -> Path:
    folder = Path(tempfile.mkdtemp(prefix="theme_files_"))
    for name, data in inputs(variant).items():
        (folder / name).write_bytes(data)
    return folder


def model(case: dict[str, Any], variant: int) -> dict[str, Any]:
    """The model's outcome for a case, or the refusal it gives."""
    from pyopenvba.apps.excel import ExcelApplication
    from pyopenvba.exceptions import VBAUnsupportedError

    folder = _folder(variant)
    try:
        app = ExcelApplication(sandbox=False)
        app.add_workbook()
        app.add_module(macro(case), name="H")
        try:
            answer = str(app.run("H.Probe", str(folder)))
        except VBAUnsupportedError as refusal:
            return {"refused": str(refusal)}
        return outcome(case, folder, answer)
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def _lock() -> None:
    while True:
        try:
            os.mkdir(LOCK)
            break
        except FileExistsError:
            time.sleep(5)
    (LOCK / "owner").write_text(f"{time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())} {TAG}\n", encoding="utf-8")


def _unlock() -> None:
    owner = LOCK / "owner"
    if owner.exists() and TAG in owner.read_text(encoding="utf-8"):
        owner.unlink()
        os.rmdir(LOCK)


def live(file: Path) -> None:
    from pyvbaharness import ExcelSession, HarnessConfig

    record = json.loads(file.read_text(encoding="utf-8")) if file.exists() else {"about": __doc__.split("\n\n")[0].replace("\n", " ")}
    variant = int(record.get("variant", 0))
    record["variant"] = variant
    measured: dict[str, Any] = {}
    _lock()
    try:
        with ExcelSession(HarnessConfig(lock_wait_s=600.0, exclusive=False)) as excel:
            excel.new_document()
            for case in cases(variant):
                folder = _folder(variant)
                try:
                    answer = excel.run_vba(macro(case), "Probe", (str(folder),), timeout=180.0, line_numbers=False)
                    text = str(answer.value) if answer.ok else f"no answer {answer.outcome}"
                    measured[case["name"]] = outcome(case, folder, text)
                finally:
                    shutil.rmtree(folder, ignore_errors=True)
    finally:
        _unlock()
    record["measured_at"] = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())
    record["excel"] = measured
    file.write_text(json.dumps(record, indent=1, ensure_ascii=False) + "\n", encoding="utf-8", newline="\n")
    if "predictions" in record:
        _compare(record["predictions"], measured, {case["name"]: case for case in cases(variant)})


def predict(round_number: int) -> None:
    file = HELDOUT / f"round{round_number}.json"
    if file.exists():
        raise SystemExit(f"{file.name} exists: a held-out round is predicted once")
    variant = round_number
    predictions = {case["name"]: model(case, variant) for case in cases(variant)}
    text = json.dumps(predictions, indent=1, ensure_ascii=False, sort_keys=True)
    HELDOUT.mkdir(parents=True, exist_ok=True)
    record = {"about": f"Held-out round {round_number}: the model's predictions, written before Excel ran.", "variant": variant,
              "predictions_sha256": hashlib.sha256(text.encode("utf-8")).hexdigest(), "predictions": predictions}
    file.write_text(json.dumps(record, indent=1, ensure_ascii=False) + "\n", encoding="utf-8", newline="\n")
    print(file, record["predictions_sha256"])


def _compare(model_found: dict[str, Any], excel: dict[str, Any], by_name: dict[str, dict[str, Any]]) -> int:
    wrong = 0
    for name, found in excel.items():
        mine = model_found.get(name)
        if by_name[name].get("refused"):
            ok = mine is not None and "refused" in mine
        else:
            ok = mine == found
        if not ok:
            wrong += 1
            print("DIFFERS", name)
            print("  excel", json.dumps(found, ensure_ascii=False)[:1500])
            print("  model", json.dumps(mine, ensure_ascii=False)[:1500])
    print(f"{len(excel) - wrong} of {len(excel)} cases match")
    return wrong


def score(file: Path) -> None:
    record = json.loads(file.read_text(encoding="utf-8"))
    variant = int(record.get("variant", 0))
    by_name = {case["name"]: case for case in cases(variant)}
    _compare({name: model(by_name[name], variant) for name in record["excel"]}, record["excel"], by_name)


if __name__ == "__main__":
    command = sys.argv[1]
    if command == "predict":
        predict(int(sys.argv[2]))
    else:
        target = Path(sys.argv[2]) if len(sys.argv) > 2 else FIXTURE
        {"live": live, "score": score}[command](target)
