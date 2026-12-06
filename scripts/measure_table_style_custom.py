"""Table styles a macro makes: TableStyles.Add, TableStyle.Duplicate and Delete, a custom style's reads, its elements'
reads and changes, and what a save writes of it in styles.xml.

Each case runs in a new one-sheet workbook, typed (TableStyle variables) and bound late (Object), one statement at a
time under On Error Resume Next: a statement records ok or its error number, a "? expr" line records what the
expression reads. A case named with "save" is saved as .xlsx and its styles.xml's dxfs and tableStyles, and each table
part's tableStyleInfo, are kept beside the answers, every GUID written as {GUID}.

    python scripts/measure_table_style_custom.py live FILE      Excel's answers for every case FILE lacks, under live.lock
    python scripts/measure_table_style_custom.py score FILE     the model against FILE's cases
    python scripts/measure_table_style_custom.py predict FILE   the model's answers written in as predictions, with a digest

FILE is a fixture in tests/fixtures/table_style_custom/; a new one takes the cases of the round it names (ROUNDS).
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
FOLDER = ROOT / "tests" / "fixtures" / "table_style_custom"


def _shared_git() -> Path:
    """The repository's git folder, which a worktree's .git file points into."""
    git = ROOT / ".git"
    if git.is_file():
        return Path(git.read_text(encoding="utf-8").split(":", 1)[1].strip()).parents[1]
    return git


LOCK = _shared_git() / "excel-coordination" / "live.lock"
TS = 'wb.TableStyles'
E = "ts.TableStyleElements"
#: The custom styles TableStyles lists, each after its place.
NAMES_AFTER = ("i = 0: For Each x In wb.TableStyles: i = i + 1: r = r & IIf(x.BuiltIn, \"\", \"@\" & i & x.Name): Next")
#: With DisplayAlerts False, a workbook whose custom style was deleted ends Excel when it closes (deletes.json);
#: with it True, nothing asks and nothing ends.
ALERTS = "Application.DisplayAlerts = True"

#: The explore round: what Excel does, before any model.
EXPLORE: dict[str, list[str]] = {
    "add reads": ['Set ts = wb.TableStyles.Add("Mine")', "? TypeName(ts)", "? ts.Name", "? ts.NameLocal", "? ts.BuiltIn",
                  "? ts.ShowAsAvailableTableStyle", "? ts.ShowAsAvailablePivotTableStyle",
                  "? ts.ShowAsAvailableSlicerStyle", "? ts.ShowAsAvailableTimelineStyle", f"? {TS}.Count",
                  f"? {TS}(1).Name", f"? {TS}(170).Name", f"? {TS}(171).Name", f'? {TS}("mine").Name',
                  f'? {TS}("MINE").Name', "? TypeName(ts.Parent)", f"? {E}.Count", "? ts"],
    "add place": ['Set ts = wb.TableStyles.Add("Zed")', 'Set ts = wb.TableStyles.Add("Alpha")',
                  'Set ts = wb.TableStyles.Add("mid")', f"? {TS}.Count", f"? {TS}(1).Name", f"? {TS}(2).Name",
                  f"? {TS}(3).Name", f"? {TS}(4).Name", f"? {TS}(61).Name", f"? {TS}(62).Name", f"? {TS}(171).Name",
                  f"? {TS}(172).Name", f"? {TS}(173).Name", f"? {TS}(174).Name",
                  "For Each x In wb.TableStyles: i = i + 1: r = r & IIf(x.BuiltIn, \"\", \"@\" & i & x.Name): Next"],
    "add names": ['Set ts = wb.TableStyles.Add("Mine")', 'Set ts = wb.TableStyles.Add("Mine")', "? ts.Name",
                  'Set ts = wb.TableStyles.Add("MINE")', "? ts.Name", 'Set ts = wb.TableStyles.Add("")', "? ts.Name",
                  'Set ts = wb.TableStyles.Add(" ")', "? ts.Name", 'Set ts = wb.TableStyles.Add("TableStyleMedium2")',
                  "? ts.Name", 'Set ts = wb.TableStyles.Add("tablestylemedium2")', "? ts.Name",
                  'Set ts = wb.TableStyles.Add("PivotStyleLight16")', "? ts.Name", 'Set ts = wb.TableStyles.Add(5)',
                  "? ts.Name", 'Set ts = wb.TableStyles.Add("Normal")', "? ts.Name",
                  'Set ts = wb.TableStyles.Add("a/b [c] \'d\' <e> & f")', "? ts.Name",
                  'Set ts = wb.TableStyles.Add(String(255, "x"))', "? Len(ts.Name)",
                  'Set ts = wb.TableStyles.Add(String(256, "y"))', "? Len(ts.Name)",
                  'Set ts = wb.TableStyles.Add(" lead")', "? ts.Name", 'Set ts = wb.TableStyles.Add("trail ")',
                  "? ts.Name", f"? {TS}.Count"],
    "add odd": ['Set ts = wb.TableStyles.Add(Null)',
                "? TypeName(ts)", 'Set ts = wb.TableStyles.Add(True)', "? ts.Name",
                'Set ts = wb.TableStyles.Add(Empty)', "? TypeName(ts)", 'Set ts = wb.TableStyles.Add(1.5)', "? ts.Name",
                'Set ts = wb.TableStyles.Add(vbTab)', "? ts.Name", f"? {TS}.Count"],
    "custom shows": ['Set ts = wb.TableStyles.Add("Mine")', "ts.ShowAsAvailableTableStyle = False",
                     "? ts.ShowAsAvailableTableStyle", "ts.ShowAsAvailablePivotTableStyle = True",
                     "? ts.ShowAsAvailablePivotTableStyle", "ts.ShowAsAvailableSlicerStyle = True",
                     "? ts.ShowAsAvailableSlicerStyle", "ts.ShowAsAvailableTimelineStyle = True",
                     "? ts.ShowAsAvailableTimelineStyle", "ts.ShowAsAvailableTableStyle = True",
                     "? ts.ShowAsAvailableTableStyle", "ts.ShowAsAvailablePivotTableStyle = \"x\""],
    "element reads": ['Set ts = wb.TableStyles.Add("Mine")', f"? {E}(0).HasFormat", f"? {E}(1).HasFormat",
                      f"? {E}(1).Font.Bold", f"? {E}(1).Font.Italic", f"? {E}(1).Font.Color", f"? {E}(1).Font.ThemeColor",
                      f"? {E}(1).Font.TintAndShade", f"? {E}(1).Font.ColorIndex", f"? {E}(1).Interior.Color",
                      f"? {E}(1).Interior.ThemeColor", f"? {E}(1).Interior.TintAndShade", f"? {E}(1).Interior.Pattern",
                      f"? {E}(1).Interior.ColorIndex", f"? {E}(1).Borders(xlEdgeTop).LineStyle",
                      f"? {E}(1).Borders(xlEdgeTop).Weight", f"? {E}(1).Borders(xlEdgeTop).Color",
                      f"? {E}(1).StripeSize", f"? {E}(5).StripeSize", f"? {E}(0).StripeSize", f"? {E}(7).StripeSize"],
    "element bold": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", f"? {E}(1).HasFormat",
                     f"? {E}(1).Font.Bold", f"? {E}(1).Font.Italic", f"? {E}(1).Font.Color", f"? {E}(1).Font.ThemeColor",
                     f"? {E}(1).Interior.Color", f"? {E}(1).Interior.Pattern", f"? {E}(1).Borders(xlEdgeTop).LineStyle",
                     f"? {E}(1).Borders(xlEdgeTop).Color", f"? {E}(1).StripeSize", f"? {E}(0).HasFormat"],
    "element fill": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(0).Interior.Color = 255", f"? {E}(0).HasFormat",
                     f"? {E}(0).Interior.Color", f"? {E}(0).Interior.ThemeColor", f"? {E}(0).Interior.TintAndShade",
                     f"? {E}(0).Interior.Pattern", f"? {E}(0).Font.Bold", f"? {E}(0).Font.Color",
                     f"{E}(0).Interior.ThemeColor = xlThemeColorAccent2", f"? {E}(0).Interior.Color",
                     f"? {E}(0).Interior.ThemeColor", f"{E}(0).Interior.TintAndShade = 0.4",
                     f"? {E}(0).Interior.TintAndShade", f"? {E}(0).Interior.Color"],
    "element border": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(0).Borders(xlEdgeTop).LineStyle = xlContinuous",
                       f"? {E}(0).HasFormat", f"? {E}(0).Borders(xlEdgeTop).LineStyle", f"? {E}(0).Borders(xlEdgeTop).Weight",
                       f"? {E}(0).Borders(xlEdgeTop).Color", f"? {E}(0).Borders(xlEdgeBottom).LineStyle",
                       f"{E}(0).Borders(xlEdgeBottom).Weight = xlMedium", f"? {E}(0).Borders(xlEdgeBottom).LineStyle",
                       f"{E}(0).Borders(xlInsideHorizontal).Color = 255", f"? {E}(0).Borders(xlInsideHorizontal).LineStyle",
                       f"? {E}(0).Borders(xlInsideHorizontal).Color", f"{E}(0).Borders.LineStyle = xlDash",
                       f"? {E}(0).Borders(xlEdgeLeft).LineStyle", f"? {E}(0).Borders(xlEdgeTop).LineStyle",
                       f"? {E}(0).Borders(xlDiagonalDown).LineStyle"],
    "element stripe": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(5).StripeSize = 2", f"? {E}(5).StripeSize",
                       f"? {E}(5).HasFormat", f"{E}(5).StripeSize = 9", f"? {E}(5).StripeSize", f"{E}(5).StripeSize = 10",
                       f"? {E}(5).StripeSize", f"{E}(5).StripeSize = 0", f"? {E}(5).StripeSize", f"{E}(1).StripeSize = 2",
                       f"? {E}(1).StripeSize", f"{E}(7).StripeSize = 3", f"? {E}(7).StripeSize", f"? {E}(7).HasFormat"],
    "element clear": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", f"{E}(1).Interior.Color = 255",
                      f"{E}(1).Clear", f"? {E}(1).HasFormat", f"? {E}(1).Font.Bold", f"{E}(2).Clear", f"? {E}(2).HasFormat",
                      f"{E}(5).StripeSize = 2", f"{E}(5).Clear", f"? {E}(5).StripeSize"],
    "duplicate builtin": [f'Set ts = {TS}("TableStyleMedium2").Duplicate', "? ts.Name", "? ts.NameLocal", "? ts.BuiltIn",
                          f"? {TS}.Count", f"? {E}(1).HasFormat", f"? {E}(1).Font.Bold", f"? {E}(1).Font.ThemeColor",
                          f"? {E}(1).Interior.ThemeColor", f"? {E}(0).Borders(xlEdgeTop).LineStyle", f"? {E}(5).StripeSize",
                          f'Set ts = {TS}("TableStyleMedium2").Duplicate', "? ts.Name",
                          f'Set ts = {TS}("TableStyleMedium2").Duplicate("Copy")', "? ts.Name",
                          f'Set ts = {TS}("TableStyleMedium2").Duplicate("Copy")', "? ts.Name",
                          f'Set ts = {TS}("TableStyleMedium2").Duplicate("")', "? ts.Name", f"? {TS}.Count"],
    "duplicate custom": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Italic = True", f"{E}(5).StripeSize = 3",
                         "ts.ShowAsAvailablePivotTableStyle = True", "Set t2 = ts.Duplicate", "? t2.Name",
                         "? t2.TableStyleElements(1).Font.Italic", "? t2.TableStyleElements(5).StripeSize",
                         "? t2.ShowAsAvailablePivotTableStyle", "? t2.ShowAsAvailableTableStyle",
                         "Set t2 = ts.Duplicate", "? t2.Name", 'Set t2 = ts.Duplicate("Mine")', "? t2.Name",
                         f"? {TS}.Count"],
    "duplicate pivot": [f'Set ts = {TS}("PivotStyleLight16").Duplicate', "? ts.Name", "? ts.ShowAsAvailableTableStyle",
                        "? ts.ShowAsAvailablePivotTableStyle", f'Set ts = {TS}("SlicerStyleLight1").Duplicate',
                        "? ts.Name", "? ts.ShowAsAvailableSlicerStyle", "? ts.ShowAsAvailableTableStyle",
                        f'Set ts = {TS}("TimeSlicerStyleLight1").Duplicate', "? ts.Name",
                        "? ts.ShowAsAvailableTimelineStyle", f"? {TS}.Count"],
    "add save": ['Set ts = wb.TableStyles.Add("Mine")'],
    "bold save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", f"{E}(0).Interior.Color = 255",
                  f"{E}(0).Borders(xlEdgeTop).LineStyle = xlContinuous", f"{E}(5).StripeSize = 2"],
    "two save": ['Set ts = wb.TableStyles.Add("Zed")', f"{E}(1).Font.Bold = True", 'Set ts = wb.TableStyles.Add("Alpha")',
                 f"{E}(2).Font.Italic = True", "ts.ShowAsAvailablePivotTableStyle = True"],
    "duplicate save": [f'Set ts = {TS}("TableStyleLight1").Duplicate'],
    "used save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", 'wb.Worksheets(1).Range("A1:B3").Value = 1',
                  'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("A1:B3"), , xlYes)',
                  "lo.TableStyle = ts", "wb.DefaultTableStyle = ts", "? wb.Worksheets(1).Range(\"A1\").Font.Bold"],
}

#: Deleting a custom style: reading a deleted style's members ended Excel, so each step stands alone.
DELETES: dict[str, list[str]] = {
    "d open": ["KEEP OPEN", 'wb.TableStyles.Add "Mine"', f'! {TS}("Mine").Delete', f"? {TS}.Count"],
    "d alerts": ['wb.TableStyles.Add "Mine"', "Application.DisplayAlerts = True", f'! {TS}("Mine").Delete'],
    "d only": ['wb.TableStyles.Add "Mine"', f'{TS}("Mine").Delete'],
    "d var": ['Set ts = wb.TableStyles.Add("Mine")', "ts.Delete"],
    "d count": ['wb.TableStyles.Add "Mine"', f'{TS}("Mine").Delete', f"? {TS}.Count", f'? {TS}("Mine").Name'],
    "delete custom": ['Set ts = wb.TableStyles.Add("Mine")', "ts.Delete", f"? {TS}.Count",
                      f'? {TS}("Mine").Name', 'Set ts = wb.TableStyles.Add("Mine")', "? ts.Name", f"? {TS}.Count"],
    "delete used save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True",
                         'wb.Worksheets(1).Range("A1:B3").Value = 1',
                         'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("A1:B3"), , xlYes)',
                         "lo.TableStyle = ts", "? lo.TableStyle.Name", "ts.Delete", f"? {TS}.Count", "? lo.TableStyle",
                         "? TypeName(lo.TableStyle)", "? wb.Worksheets(1).Range(\"A1\").Font.Bold"],
    "delete default save": ['Set ts = wb.TableStyles.Add("Mine")', "wb.DefaultTableStyle = ts",
                            "? wb.DefaultTableStyle.Name", "ts.Delete", f"? {TS}.Count", "? wb.DefaultTableStyle"],
}

#: The second look: the order a save writes dxfs and styles, every part an element's font, fill and borders take,
#: and what a book read back holds.
LOOK2: dict[str, list[str]] = {
    "order whole first save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(0).Interior.Color = 255",
                               f"{E}(1).Font.Bold = True"],
    "order changed again save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True",
                                 f"{E}(0).Interior.Color = 255", f"{E}(1).Font.Italic = True"],
    "order styles save": ['Set ts = wb.TableStyles.Add("Alpha")', f"{E}(1).Font.Bold = True",
                          'Set ts = wb.TableStyles.Add("Zed")', f"{E}(1).Font.Italic = True"],
    "order rule save": ['wb.Worksheets(1).Range("A1").FormatConditions.Add(xlCellValue, xlGreater, "1").Font.Bold = True',
                        'Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Italic = True",
                        'wb.Worksheets(1).Range("A2").FormatConditions.Add(xlCellValue, xlGreater, "2").Font.Italic = True'],
    "sort names save": ['wb.TableStyles.Add "b"', 'wb.TableStyles.Add "A"', 'wb.TableStyles.Add "a2"',
                        'wb.TableStyles.Add "_x"', 'wb.TableStyles.Add "1"', 'wb.TableStyles.Add "co-op"',
                        'wb.TableStyles.Add "coop"', 'wb.TableStyles.Add "B b"', 'wb.TableStyles.Add "<&>"',
                        NAMES_AFTER],
    "font save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Color = 255", f"? {E}(1).Font.Color",
                  f"? {E}(1).Font.ThemeColor", f"? {E}(1).Font.TintAndShade", f"? {E}(1).Font.Bold",
                  f"? {E}(1).Font.Italic", f"{E}(2).Font.ThemeColor = xlThemeColorAccent1", f"? {E}(2).Font.Color",
                  f"{E}(2).Font.TintAndShade = -0.25", f"? {E}(2).Font.TintAndShade", f"? {E}(2).Font.Color",
                  f"{E}(3).Font.Strikethrough = True", f"? {E}(3).Font.Strikethrough", f"{E}(3).Font.Underline = xlUnderlineStyleSingle",
                  f"? {E}(3).Font.Underline", f"{E}(4).Font.Size = 14", f"? {E}(4).Font.Size", f"{E}(4).Font.Name = \"Arial\"",
                  f"? {E}(4).Font.Name", f"{E}(4).Font.ColorIndex = 3", f"? {E}(4).Font.ColorIndex", f"? {E}(4).Font.Color",
                  f"{E}(5).Font.Bold = False", f"? {E}(5).Font.Bold", f"? {E}(5).HasFormat", f"{E}(6).Font.Italic = True",
                  f"{E}(6).Font.Bold = True"],
    "fill save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Interior.ThemeColor = xlThemeColorDark1",
                  f"? {E}(1).Interior.Color", f"? {E}(1).Interior.Pattern", f"{E}(2).Interior.Pattern = xlGray16",
                  f"? {E}(2).Interior.Pattern", f"? {E}(2).HasFormat", f"{E}(3).Interior.Color = 255",
                  f"{E}(3).Interior.PatternColor = 65535", f"? {E}(3).Interior.PatternColor", f"{E}(4).Interior.ColorIndex = 6",
                  f"? {E}(4).Interior.Color", f"? {E}(4).Interior.ColorIndex", f"{E}(5).Interior.Color = 255",
                  f"{E}(5).Interior.Color = 65280", f"? {E}(5).Interior.Color", f"{E}(6).Interior.ThemeColor = xlThemeColorAccent3",
                  f"{E}(6).Interior.TintAndShade = 0.5", f"? {E}(6).Interior.TintAndShade",
                  f"{E}(7).Interior.Color = 16777215", f"? {E}(7).Interior.Color", f"{E}(8).Interior.Color = 0",
                  f"? {E}(8).Interior.Color", f"? {E}(8).Interior.ThemeColor"],
    "border save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(0).Borders(xlEdgeLeft).LineStyle = xlDot",
                    f"{E}(0).Borders(xlEdgeRight).LineStyle = xlDouble", f"? {E}(0).Borders(xlEdgeRight).Weight",
                    f"{E}(0).Borders(xlEdgeTop).LineStyle = xlDashDot", f"{E}(0).Borders(xlEdgeBottom).LineStyle = xlDashDotDot",
                    f"{E}(0).Borders(xlInsideVertical).LineStyle = xlSlantDashDot",
                    f"? {E}(0).Borders(xlInsideVertical).LineStyle", f"? {E}(0).Borders(xlInsideVertical).Weight",
                    f"{E}(0).Borders(xlInsideHorizontal).Weight = xlThick", f"? {E}(0).Borders(xlInsideHorizontal).LineStyle",
                    f"{E}(1).Borders(xlEdgeTop).Weight = xlHairline", f"? {E}(1).Borders(xlEdgeTop).LineStyle",
                    f"{E}(1).Borders(xlEdgeBottom).LineStyle = xlDash", f"{E}(1).Borders(xlEdgeBottom).Weight = xlMedium",
                    f"? {E}(1).Borders(xlEdgeBottom).LineStyle", f"{E}(1).Borders(xlDiagonalDown).LineStyle = xlContinuous",
                    f"? {E}(1).Borders(xlDiagonalDown).LineStyle", f"{E}(2).Borders(xlEdgeTop).ThemeColor = xlThemeColorAccent1",
                    f"? {E}(2).Borders(xlEdgeTop).Color", f"? {E}(2).Borders(xlEdgeTop).LineStyle",
                    f"{E}(2).Borders(xlEdgeTop).LineStyle = xlNone", f"? {E}(2).HasFormat", f"? {E}(2).Borders(xlEdgeTop).Color",
                    f"{E}(3).Borders.Color = 255", f"? {E}(3).Borders(xlEdgeLeft).LineStyle",
                    f"{E}(4).Borders(xlEdgeTop).LineStyle = xlContinuous", f"{E}(4).Borders(xlEdgeTop).Weight = xlThick",
                    f"? {E}(4).Borders(xlEdgeTop).LineStyle", f"{E}(4).Borders(xlEdgeTop).LineStyle = xlDash",
                    f"? {E}(4).Borders(xlEdgeTop).Weight"],
    "stripe save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(5).StripeSize = 2", f"{E}(6).StripeSize = 0",
                    f"{E}(1).StripeSize = 3", f"{E}(7).StripeSize = 9", f"{E}(7).Font.Bold = True", f"{E}(8).StripeSize = 1",
                    f"? {E}(1).HasFormat", f"{E}(5).StripeSize = -1", f"? {E}(5).StripeSize", f"{E}(5).StripeSize = \"x\""],
    "clear save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", f"{E}(1).Clear",
                   f"{E}(5).StripeSize = 2", f"{E}(5).Font.Bold = True", f"{E}(5).Clear", f"{E}(0).Interior.Color = 255"],
    "shown save": ['Set ts = wb.TableStyles.Add("Both")', "ts.ShowAsAvailableTableStyle = True",
                   "ts.ShowAsAvailablePivotTableStyle = True", 'Set ts = wb.TableStyles.Add("Table")',
                   "ts.ShowAsAvailableTableStyle = True", 'Set ts = wb.TableStyles.Add("Pivot")',
                   "ts.ShowAsAvailablePivotTableStyle = True", 'Set ts = wb.TableStyles.Add("None")',
                   "ts.ShowAsAvailableTableStyle = 1", "ts.ShowAsAvailableTableStyle = 0", "? ts.ShowAsAvailableTableStyle"],
    "name chars save": ['wb.TableStyles.Add "a/b [c] \'d\' <e> & f"', 'wb.TableStyles.Add "TableStyleMedium2"'],
    "reopen save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", f"{E}(0).Interior.Color = 255",
                    f"{E}(5).StripeSize = 2", "ts.ShowAsAvailablePivotTableStyle = True", "REOPEN",
                    f"? {TS}.Count", f'Set ts = {TS}("Mine")', "? ts.Name", "? ts.BuiltIn", "? ts.ShowAsAvailablePivotTableStyle",
                    "? ts.ShowAsAvailableTableStyle", f"? {E}(1).Font.Bold", f"? {E}(1).Font.Italic", f"? {E}(0).Interior.Color",
                    f"? {E}(5).StripeSize", f"? {E}(1).HasFormat", f"? {E}(2).HasFormat", f"{E}(2).Font.Italic = True",
                    'wb.TableStyles.Add "Another"', "RESAVE"],
    "reopen untouched save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", "REOPEN", "RESAVE"],
    "delete fallback save": [ALERTS, 'wb.DefaultTableStyle = "TableStyleLight9"', 'Set ts = wb.TableStyles.Add("Mine")',
                             f"{E}(1).Font.Bold = True", 'wb.Worksheets(1).Range("A1:B3").Value = 1',
                             'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("A1:B3"), , xlYes)',
                             "? lo.TableStyle", "lo.TableStyle = ts", "ts.Delete", "? lo.TableStyle", "? wb.DefaultTableStyle"],
    "delete add save": [ALERTS, 'Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", "ts.Delete",
                        'Set ts = wb.TableStyles.Add("Mine")', f"{E}(2).Font.Italic = True"],
    "same name use save": ['Set ts = wb.TableStyles.Add("TableStyleMedium2")', f"{E}(1).Font.Italic = True",
                           'wb.Worksheets(1).Range("A1:B3").Value = 1',
                           'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("A1:B3"), , xlYes)',
                           "? lo.TableStyle.BuiltIn", 'lo.TableStyle = "TableStyleMedium2"', "? lo.TableStyle.BuiltIn"],
    "dup copy save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", f"{E}(5).StripeSize = 2",
                      f"{E}(0).Interior.Color = 255", "ts.ShowAsAvailablePivotTableStyle = True", '! Set t2 = ts.Duplicate("Two")',
                      "? t2.Name", "? t2.ShowAsAvailablePivotTableStyle", "? t2.TableStyleElements(1).Font.Bold",
                      "? t2.TableStyleElements(5).StripeSize", "? t2.TableStyleElements(0).Interior.Color",
                      "t2.TableStyleElements(1).Font.Italic = True", f"? {E}(1).Font.Italic", '! Set t2 = ts.Duplicate("mine")',
                      '! Set t2 = ts.Duplicate("TWO")', '! Set t2 = ts.Duplicate("")', '! Set t2 = ts.Duplicate(Null)',
                      "! Set t2 = ts.Duplicate", "? TypeName(t2)", NAMES_AFTER, "! Set t2 = ts.Duplicate", NAMES_AFTER],
    "dup stripe only": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(5).StripeSize = 2", '! Set t2 = ts.Duplicate("Two")',
                        "? TypeName(t2)", NAMES_AFTER],
    "dup shown only": ['Set ts = wb.TableStyles.Add("Mine")', "ts.ShowAsAvailableTableStyle = True",
                       '! Set t2 = ts.Duplicate("Two")', "? TypeName(t2)", NAMES_AFTER],
    "dup numbered": ['Set ts = wb.TableStyles.Add("Mine 2")', f"{E}(1).Font.Bold = True", "! Set t2 = ts.Duplicate",
                     NAMES_AFTER, 'Set ts = wb.TableStyles.Add("X")', f"{E}(1).Font.Bold = True",
                     'wb.TableStyles.Add "X 2"', "! Set t2 = ts.Duplicate", NAMES_AFTER],
}

#: Duplicate, with Excel's descriptions and the names it leaves.
DELETES2: dict[str, list[str]] = {
    "del reads": [ALERTS, 'Set ts = wb.TableStyles.Add("Mine")', "! ts.Delete", f"? {TS}.Count", f'? {TS}("Mine").Name',
                  NAMES_AFTER, 'Set ts = wb.TableStyles.Add("Mine")', "? ts.Name", f"? {TS}.Count"],
    "del middle": [ALERTS, 'wb.TableStyles.Add "Zed"', 'wb.TableStyles.Add "Mine"', 'wb.TableStyles.Add "Alpha"',
                   f'! {TS}("Mine").Delete', NAMES_AFTER, f'! {TS}(171).Delete', NAMES_AFTER],
    "del used save": [ALERTS, 'Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True",
                      'wb.Worksheets(1).Range("A1:B3").Value = 1',
                      'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("A1:B3"), , xlYes)',
                      "lo.TableStyle = ts", "? lo.TableStyle.Name", "! ts.Delete", f"? {TS}.Count", "? lo.TableStyle",
                      "? TypeName(lo.TableStyle)", "? lo.ShowTableStyleRowStripes"],
    "del default save": [ALERTS, 'Set ts = wb.TableStyles.Add("Mine")', "wb.DefaultTableStyle = ts",
                         "? wb.DefaultTableStyle.Name", "! ts.Delete", f"? {TS}.Count", "? wb.DefaultTableStyle",
                         "? TypeName(wb.DefaultTableStyle)"],
    "del pivot default save": [ALERTS, 'Set ts = wb.TableStyles.Add("Mine")', "ts.ShowAsAvailablePivotTableStyle = True",
                               "! wb.DefaultPivotTableStyle = ts", "? wb.DefaultPivotTableStyle", "! ts.Delete",
                               "? wb.DefaultPivotTableStyle"],
    "del builtin": [ALERTS, f'! {TS}("TableStyleLight1").Delete', f"? {TS}.Count"],
}
DUPES: dict[str, list[str]] = {
    "dup none": [f'! Set ts = {TS}("TableStyleMedium2").Duplicate', "? TypeName(ts)", f"? {TS}.Count", NAMES_AFTER],
    "dup named": [f'! Set ts = {TS}("TableStyleMedium2").Duplicate("Copy")', "? TypeName(ts)", f"? {TS}.Count",
                  NAMES_AFTER],
    "dup call": [f'! {TS}("TableStyleMedium2").Duplicate "Copy"', f"? {TS}.Count", NAMES_AFTER],
    "dup custom": ['Set t2 = wb.TableStyles.Add("Mine")', '! Set ts = t2.Duplicate', "? TypeName(ts)", f"? {TS}.Count",
                   NAMES_AFTER],
    "dup custom named": ['Set t2 = wb.TableStyles.Add("Mine")', '! Set ts = t2.Duplicate("Two")', "? TypeName(ts)",
                         f"? {TS}.Count", NAMES_AFTER],
    "dup var": [f'Set t2 = {TS}("TableStyleMedium2")', '! Set ts = t2.Duplicate("Copy")', "? TypeName(ts)",
                f"? {TS}.Count", NAMES_AFTER],
    "add descr": ['! wb.TableStyles.Add "Mine"', '! wb.TableStyles.Add "Mine"', '! wb.TableStyles.Add ""',
                  '! wb.TableStyles.Add String(256, "y")', '! wb.TableStyles.Add Null', '! wb.TableStyles.Add Empty',
                  '! wb.TableStyles.Add "tablestylemedium2"'],
}

#: Duplicate of a custom style that holds formats.
DUPES2: dict[str, list[str]] = {
    "dup italic": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Italic = True", '! Set t2 = ts.Duplicate',
                   "? TypeName(t2)", f"? {TS}.Count", NAMES_AFTER],
    "dup italic named": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Italic = True",
                         '! Set t2 = ts.Duplicate("Two")', "? TypeName(t2)", f"? {TS}.Count", NAMES_AFTER],
    "dup explore": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Italic = True", f"{E}(5).StripeSize = 3",
                    "ts.ShowAsAvailablePivotTableStyle = True", "! Set t2 = ts.Duplicate", "? TypeName(t2)",
                    f"? {TS}.Count", NAMES_AFTER],
    "dup none again": [f'! Set ts = {TS}("TableStyleMedium2").Duplicate', "? TypeName(ts)", f"? {TS}.Count", NAMES_AFTER],
    "dup light1": [f'! Set ts = {TS}("TableStyleLight1").Duplicate("Copy")', "? TypeName(ts)", f"? {TS}.Count",
                   NAMES_AFTER],
    "dup by index": [f'! Set ts = {TS}(2).Duplicate("Copy")', "? TypeName(ts)", f"? {TS}.Count", NAMES_AFTER],
    "same name": ['! Set ts = wb.TableStyles.Add("TableStyleMedium2")', f'? {TS}("TableStyleMedium2").BuiltIn',
                  f'? {TS}("tablestylemedium2").BuiltIn', f"? {TS}(171).Name", f"? {TS}(171).BuiltIn",
                  f"? {TS}(16).Name", f"? {TS}(16).BuiltIn", f'? {TS}("TableStyleMedium2").NameLocal',
                  "? ts.NameLocal", 'wb.DefaultTableStyle = "TableStyleMedium2"', "? wb.DefaultTableStyle.BuiltIn"],
}

#: The third look, in a fresh Excel: a style Added with a built-in's name changes that built-in for every later
#: workbook of the session (look2.json from "name chars save" on), so no case here does that.
LOOK3: dict[str, list[str]] = {
    "dup builtin first": [f'! Set ts = {TS}("TableStyleMedium2").Duplicate("Copy")', "? TypeName(ts)",
                          f'! Set ts = {TS}("TableStyleLight1").Duplicate', "? TypeName(ts)", f"? {TS}.Count", NAMES_AFTER],
    "types save": ['Set ts = wb.TableStyles.Add("Mine")', *[f"! {E}({n}).Font.Bold = True" for n in range(9, 28)],
                   f"! {E}(28).Font.Bold = True", f"! {E}(42).Font.Bold = True", f"? {E}(13).HasFormat", f"? {E}(28).HasFormat"],
    "shows false": ['Set ts = wb.TableStyles.Add("Mine")', "! ts.ShowAsAvailableSlicerStyle = False",
                    "! ts.ShowAsAvailableTimelineStyle = False", "! ts.ShowAsAvailableTableStyle = Null",
                    "? ts.ShowAsAvailableTableStyle"],
    "font reads": ['Set ts = wb.TableStyles.Add("Mine")', f"? {E}(1).Font.Strikethrough", f"? {E}(1).Font.Underline",
                   f"? {E}(1).Font.Size", f"? {E}(1).Font.Name", f"{E}(1).Font.Color = 255", f"? {E}(1).Font.ColorIndex",
                   f"? {E}(1).Font.TintAndShade", f"? {E}(1).Font.Strikethrough", f"? {E}(1).Font.Underline",
                   f"? {E}(1).Font.Size", f"? {E}(1).Font.Name", f"{E}(2).Font.Bold = True", f"? {E}(2).Font.Color",
                   f"? {E}(2).Font.ColorIndex", f"? {E}(2).Font.TintAndShade", f"? {E}(2).Font.ThemeColor",
                   f"? {E}(2).Interior.Color", f"? {E}(2).Interior.ColorIndex", f"? {E}(2).Interior.PatternColor",
                   f"? {E}(2).Interior.ThemeColor", f"? {E}(2).Interior.TintAndShade", f"? {E}(2).Interior.Pattern",
                   f"? {E}(1).Interior.PatternColor", f"? {E}(1).Interior.PatternColorIndex",
                   f"? {E}(2).Borders(xlEdgeLeft).ColorIndex", f"? {E}(2).Borders(xlEdgeLeft).ThemeColor",
                   f"? {E}(2).Borders(xlEdgeLeft).TintAndShade", f"? {E}(2).Borders.LineStyle", f"? {E}(2).Borders.Color",
                   f"? {E}(3).Font.Strikethrough", f"? {E}(3).Font.Underline", f"? {E}(3).Interior.ColorIndex",
                   f"? {E}(3).Interior.PatternColor", f"? {E}(3).Borders(xlEdgeLeft).ColorIndex",
                   f"{E}(2).Font.Color = 16711680", f"? {E}(2).Font.ThemeColor", f"{E}(2).Font.ThemeColor = 5",
                   f"? {E}(2).Font.Color", f"? {E}(2).Font.TintAndShade", f"{E}(2).Font.ColorIndex = xlNone",
                   f"? {E}(2).Font.Color", f"{E}(2).Font.Bold = Null", f"? {E}(2).Font.Bold"],
    "reopen change save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", f"{E}(0).Interior.Color = 255",
                           "REOPEN", f'Set ts = {TS}("Mine")', f"{E}(1).Font.Italic = True", f"{E}(2).Font.Italic = True",
                           "RESAVE"],
    "reopen clear save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", f"{E}(0).Interior.Color = 255",
                          "REOPEN", f'Set ts = {TS}("Mine")', f"{E}(0).Clear", "ts.ShowAsAvailableTableStyle = True",
                          "RESAVE"],
    "defaults save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", "! wb.DefaultPivotTableStyle = ts",
                      "? wb.DefaultPivotTableStyle", '! wb.DefaultTableStyle = "mine"', "? wb.DefaultTableStyle",
                      'Set t2 = wb.TableStyles.Add("Other")', "t2.ShowAsAvailablePivotTableStyle = True",
                      '! wb.DefaultPivotTableStyle = "OTHER"', "? wb.DefaultPivotTableStyle"],
    "table name save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True",
                        'wb.Worksheets(1).Range("A1:B3").Value = 1',
                        'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("A1:B3"), , xlYes)',
                        '! lo.TableStyle = "MINE"', "? lo.TableStyle", "? lo.TableStyle.BuiltIn", "! lo.TableStyle = ts",
                        "? lo.TableStyle"],
    "delete both save": [ALERTS, 'Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True",
                         'wb.DefaultTableStyle = "TableStyleLight9"', 'wb.Worksheets(1).Range("A1:B3").Value = 1',
                         'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("A1:B3"), , xlYes)',
                         "lo.TableStyle = ts", "wb.DefaultTableStyle = ts", "! ts.Delete", "? lo.TableStyle",
                         "? wb.DefaultTableStyle"],
    "dup long": ['Set ts = wb.TableStyles.Add(String(255, "m"))', f"{E}(1).Font.Bold = True", "! Set t2 = ts.Duplicate",
                 NAMES_AFTER, '! Set t2 = ts.Duplicate(String(256, "n"))', f"? {TS}.Count"],
    "delete reads": [ALERTS, 'Set ts = wb.TableStyles.Add("Mine")', f"{E}(1).Font.Bold = True", "Set t2 = ts",
                     "! ts.Delete", "? t2.Name"],
    "redo look2 dup copy save": LOOK2["dup copy save"],
    "redo look2 dup numbered": LOOK2["dup numbered"],
    "redo look2 reopen save": LOOK2["reopen save"],
    "redo look2 reopen untouched save": LOOK2["reopen untouched save"],
    "redo look2 delete fallback save": LOOK2["delete fallback save"],
    "redo look2 delete add save": LOOK2["delete add save"],
}

#: Adding a style with a built-in's name, alone in its Excel session: what it does to the session's later workbooks.
SAME_NAME: dict[str, list[str]] = {
    "same name use save": LOOK2["same name use save"],
    "later book save": [f'? {TS}("TableStyleMedium2").BuiltIn', f"? {TS}(23).BuiltIn", NAMES_AFTER],
}

#: Add's error 7 left one more style than it made in explore.json: what it leaves.
LOOK4: dict[str, list[str]] = {
    "add empty save": ['! wb.TableStyles.Add ""', f"? {TS}.Count", NAMES_AFTER, f"? Len({TS}(171).Name)"],
    "add long save": ['! wb.TableStyles.Add String(256, "y")', f"? {TS}.Count", f"? Len({TS}(171).Name)",
                      f"? Left({TS}(171).Name, 3)"],
    "add empty value save": ["! Set ts = wb.TableStyles.Add(Empty)", "? TypeName(ts)", f"? {TS}.Count",
                             f"? Len({TS}(171).Name)"],
    "add empty twice": ['! wb.TableStyles.Add ""', '! wb.TableStyles.Add ""', f"? {TS}.Count",
                        f'! wb.TableStyles.Add "Mine"', f"? {TS}.Count", NAMES_AFTER],
    "add empty then use": ['! wb.TableStyles.Add ""', f'? TypeName({TS}(""))', f"? {TS}(171).BuiltIn",
                           f"? {TS}(171).ShowAsAvailableTableStyle", f"? {TS}(171).TableStyleElements(1).HasFormat"],
}

#: A held-out round: what was measured, in other names, elements, values and orders; the model's predictions are
#: written in before Excel runs.
HELDOUT1: dict[str, list[str]] = {
    "names save": ['Set ts = wb.TableStyles.Add("Zeta")', 'wb.TableStyles.Add "alpha"', 'wb.TableStyles.Add "Beta 2"',
                   'wb.TableStyles.Add "beta"', f"? {TS}.Count", NAMES_AFTER, f'? {TS}("BETA 2").Name',
                   f'? {TS}("beta").NameLocal', "? ts.BuiltIn", "? ts.ShowAsAvailableTableStyle", '! wb.TableStyles.Add "ZETA"'],
    "first column save": ['Set ts = wb.TableStyles.Add("Mine")', f"{E}(3).Font.Italic = True",
                          f"{E}(3).Font.Color = RGB(0, 128, 0)", f"{E}(3).Interior.ThemeColor = xlThemeColorAccent4",
                          f"{E}(3).Interior.TintAndShade = -0.5", f"? {E}(3).Font.Bold", f"? {E}(3).Font.Color",
                          f"? {E}(3).Interior.Color", f"? {E}(3).Interior.ThemeColor", f"? {E}(3).Interior.TintAndShade",
                          f"? {E}(3).StripeSize", f"? {E}(3).HasFormat", f"? {E}(4).HasFormat"],
    "lines save": ['Set ts = wb.TableStyles.Add("Lines")', f"{E}(4).Borders(xlEdgeBottom).LineStyle = xlDouble",
                   f"{E}(4).Borders(xlInsideVertical).Color = 65535", f"{E}(4).Borders(xlEdgeLeft).Weight = xlMedium",
                   f"{E}(4).Borders(xlEdgeLeft).LineStyle = xlDot", f"? {E}(4).Borders(xlEdgeLeft).Weight",
                   f"? {E}(4).Borders(xlEdgeBottom).Weight", f"? {E}(4).Borders(xlInsideVertical).LineStyle",
                   f"? {E}(4).Borders(xlInsideVertical).Color", f"? {E}(4).Borders(xlEdgeTop).LineStyle",
                   f"{E}(0).Borders.Color = 16711680", f"? {E}(0).Borders(xlEdgeBottom).Color",
                   f"? {E}(0).Borders(xlInsideHorizontal).LineStyle", f"! {E}(0).Borders(xlDiagonalUp).LineStyle = xlContinuous"],
    "copy save": ['Set ts = wb.TableStyles.Add("Base")', f"{E}(6).Font.Bold = True", f"{E}(0).Interior.Color = 13421772",
                  f"{E}(7).StripeSize = 4", "ts.ShowAsAvailableTableStyle = True", '! Set t2 = ts.Duplicate("Copy B")',
                  "? t2.Name", "? t2.ShowAsAvailableTableStyle", "? t2.ShowAsAvailablePivotTableStyle",
                  "? t2.TableStyleElements(7).StripeSize", "? t2.TableStyleElements(6).Font.Italic",
                  "! Set t2 = ts.Duplicate", NAMES_AFTER, '! Set t2 = ts.Duplicate("base 2")', f"? {TS}.Count"],
    "delete middle save": [ALERTS, 'wb.DefaultTableStyle = "TableStyleLight15"', 'wb.TableStyles.Add "A"',
                           'Set ts = wb.TableStyles.Add("B")', f"{E}(2).Font.Bold = True", 'wb.TableStyles.Add "C"',
                           'wb.Worksheets(1).Range("C3:D6").Value = 2',
                           'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("C3:D6"), , xlYes)',
                           'lo.TableStyle = "b"', "? lo.TableStyle", "! ts.Delete", "? lo.TableStyle", NAMES_AFTER,
                           "? wb.DefaultTableStyle"],
    "reopen save": ['Set ts = wb.TableStyles.Add("Kept")', f"{E}(5).Font.Bold = True", f"{E}(2).Interior.Color = 255",
                    'wb.TableStyles.Add "Other"', "REOPEN", f'Set ts = {TS}("kept")', f"? {E}(5).Font.Bold",
                    f"? {E}(2).Interior.Color", f"{E}(5).Font.Color = 255", f"{E}(1).Borders(xlEdgeTop).LineStyle = xlContinuous",
                    'Set t2 = wb.TableStyles.Add("New")', "t2.TableStyleElements(0).Font.Italic = True", "RESAVE"],
    "empty names save": ['! wb.TableStyles.Add Empty', '! wb.TableStyles.Add "Table Style 2"', '! wb.TableStyles.Add ""',
                         NAMES_AFTER, f'! wb.TableStyles.Add String(300, "q")', f"? Len({TS}({TS}.Count).Name)"],
    "stripes save": ['Set ts = wb.TableStyles.Add("S")', f"{E}(8).StripeSize = 5", f"! {E}(8).StripeSize = 10",
                     f"{E}(8).Font.Bold = True", f"{E}(8).Clear", f"? {E}(8).StripeSize", f"? {E}(8).HasFormat",
                     f"{E}(6).StripeSize = 3", f"{E}(6).StripeSize = 1", f"? {E}(6).StripeSize", f"! {E}(9).StripeSize = -2"],
    "defaults again save": ['Set ts = wb.TableStyles.Add("P")', 'wb.DefaultPivotTableStyle = "p"',
                            "wb.DefaultTableStyle = ts", "? wb.DefaultPivotTableStyle", "? wb.DefaultTableStyle",
                            "? wb.DefaultTableStyle.BuiltIn"],
}

#: Held-out rounds 2 and 3, made after round 1's one difference (a diagonal border's error text) was fixed.
HELDOUT2: dict[str, list[str]] = {
    "order save": ['wb.TableStyles.Add "m"', 'wb.TableStyles.Add "M2"', 'wb.TableStyles.Add "_a"',
                   'wb.TableStyles.Add "z-1"', 'wb.TableStyles.Add "z1"', NAMES_AFTER, f"? {TS}(172).Name",
                   f'? {TS}("Z1").Name', f"? {TS}(176).Name"],
    "total save": ['Set ts = wb.TableStyles.Add("T")', f"{E}(2).Font.Bold = False", f"{E}(2).Font.ThemeColor = 6",
                   f"{E}(2).Font.TintAndShade = 0.25", f"{E}(2).Interior.Pattern = xlGray8", f"? {E}(2).Font.Italic",
                   f"? {E}(2).Font.Color", f"? {E}(2).Font.TintAndShade", f"? {E}(2).Interior.Pattern",
                   f"? {E}(2).Interior.Color"],
    "cell borders save": ['Set ts = wb.TableStyles.Add("Cells")', f"{E}(9).Borders(xlEdgeRight).LineStyle = xlDashDotDot",
                          f"{E}(9).Borders(xlEdgeRight).Weight = xlMedium", f"{E}(9).Borders(xlEdgeTop).ThemeColor = 7",
                          f"? {E}(9).Borders(xlEdgeRight).LineStyle", f"? {E}(9).Borders(xlEdgeTop).LineStyle",
                          f"? {E}(9).Borders(xlEdgeTop).Color", f"? {E}(10).Borders(xlEdgeTop).Color"],
    "chain save": ['Set ts = wb.TableStyles.Add("Q")', f"{E}(1).Interior.Color = 255", '! Set t2 = ts.Duplicate("R")',
                   "t2.TableStyleElements(1).Interior.Color = 65280", "! Set t2 = t2.Duplicate", NAMES_AFTER,
                   f"? {E}(1).Interior.Color", f'? {TS}("R").TableStyleElements(1).Interior.Color',
                   f'? {TS}("R 2").TableStyleElements(1).Interior.Color'],
    "delete default save": [ALERTS, 'Set ts = wb.TableStyles.Add("D")', f"{E}(0).Font.Bold = True",
                            'wb.DefaultTableStyle = "d"', 'wb.DefaultPivotTableStyle = "D"',
                            'wb.Worksheets(1).Range("A1:A4").Value = 3',
                            'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("A1:A4"), , xlYes)',
                            "? lo.TableStyle", "! ts.Delete", "? lo.TableStyle", "? wb.DefaultTableStyle",
                            "? wb.DefaultPivotTableStyle", f"? {TS}.Count"],
    "reopen copy save": ['Set ts = wb.TableStyles.Add("W")', f"{E}(3).Font.Italic = True", "REOPEN", f'Set ts = {TS}("w")',
                         '! Set t2 = ts.Duplicate("W copy")', "t2.TableStyleElements(3).Font.Bold = True",
                         f"? {E}(3).Font.Bold", "? t2.TableStyleElements(3).Font.Bold", "RESAVE"],
    "clear all save": ['Set ts = wb.TableStyles.Add("C")', f"{E}(0).Font.Bold = True", f"{E}(1).Interior.Color = 255",
                       f"{E}(0).Clear", f"{E}(1).Clear", f"{E}(5).StripeSize = 0", f"? {E}(0).HasFormat",
                       f"? {E}(5).StripeSize", '! Set t2 = ts.Duplicate("x")', f"? {TS}.Count"],
    "flags save": ['Set ts = wb.TableStyles.Add("F")', "ts.ShowAsAvailablePivotTableStyle = True",
                   "ts.ShowAsAvailableTableStyle = True", "ts.ShowAsAvailablePivotTableStyle = False",
                   "? ts.ShowAsAvailablePivotTableStyle", "? ts.ShowAsAvailableTableStyle",
                   "! ts.ShowAsAvailableSlicerStyle = False", "! ts.ShowAsAvailableTimelineStyle = True"],
}
HELDOUT3: dict[str, list[str]] = {
    "order save": ['wb.TableStyles.Add "beta"', 'wb.TableStyles.Add "Alpha 10"', 'wb.TableStyles.Add "alpha 9"',
                   'wb.TableStyles.Add "(x)"', NAMES_AFTER, f'! wb.TableStyles.Add "ALPHA 10"', f"? {TS}.Count"],
    "stripe two save": ['Set ts = wb.TableStyles.Add("Stripes")', f"{E}(7).Interior.ThemeColor = xlThemeColorAccent6",
                        f"{E}(8).Interior.Color = 12632256", f"{E}(7).StripeSize = 2", f"{E}(8).StripeSize = 3",
                        f"? {E}(7).Interior.Color", f"? {E}(8).Interior.ThemeColor", f"? {E}(7).StripeSize"],
    "header font save": ['Set ts = wb.TableStyles.Add("H")', f"{E}(1).Font.Underline = xlUnderlineStyleSingle",
                         f"{E}(1).Font.ColorIndex = 5", f"{E}(1).Font.Strikethrough = True", f"? {E}(1).Font.Color",
                         f"? {E}(1).Font.Bold", f"? {E}(1).Font.Underline", f"! {E}(1).Font.Size = 12"],
    "whole lines save": ['Set ts = wb.TableStyles.Add("Lines")', f"{E}(0).Borders.LineStyle = xlContinuous",
                         f"{E}(0).Borders(xlInsideHorizontal).LineStyle = xlDash", f"? {E}(0).Borders.LineStyle",
                         f"? {E}(0).Borders(xlInsideHorizontal).Weight", f"{E}(0).Borders(xlEdgeTop).LineStyle = xlNone",
                         f"? {E}(0).Borders(xlEdgeTop).LineStyle"],
    "copy unnamed save": ['Set ts = wb.TableStyles.Add("Src")', f"{E}(4).Font.Bold = True", f"{E}(0).Font.Italic = True",
                          "! Set t2 = ts.Duplicate", "! Set t2 = ts.Duplicate(\"\")", NAMES_AFTER,
                          f'! Set t2 = {TS}("TableStyleDark3").Duplicate'],
    "delete two save": [ALERTS, 'Set ts = wb.TableStyles.Add("One")', f"{E}(1).Font.Bold = True",
                        'Set t2 = wb.TableStyles.Add("Two")', "t2.TableStyleElements(2).Font.Bold = True", "! ts.Delete",
                        "! t2.Delete", f"? {TS}.Count", 'wb.TableStyles.Add "Three"'],
    "reopen order save": ['Set ts = wb.TableStyles.Add("A")', f"{E}(0).Font.Bold = True", f"{E}(1).Font.Bold = True",
                          'Set ts = wb.TableStyles.Add("B")', f"{E}(0).Interior.Color = 255", "REOPEN",
                          f'Set ts = {TS}("A")', f"{E}(1).Interior.Color = 65535", f'Set ts = {TS}("b")',
                          f"{E}(2).Font.Italic = True", "RESAVE"],
    "table default save": ['Set ts = wb.TableStyles.Add("Def")', f"{E}(1).Font.Bold = True", "wb.DefaultTableStyle = ts",
                           'wb.Worksheets(1).Range("B2:C4").Value = 1',
                           'Set lo = wb.Worksheets(1).ListObjects.Add(xlSrcRange, wb.Worksheets(1).Range("B2:C4"), , xlYes)',
                           "? lo.TableStyle", "? lo.TableStyle.BuiltIn"],
}
#: Held-out round 4, on the same code as round 3, with Duplicate's font-or-border rule (dupes3.json, dupes4.json).
HELDOUT4: dict[str, list[str]] = {
    "gate border save": ['Set ts = wb.TableStyles.Add("P")', f"{E}(2).Interior.Color = 65535",
                         'Set t2 = wb.TableStyles.Add("S")', "t2.TableStyleElements(4).Borders(xlEdgeLeft).Color = 255",
                         '! Set t2 = ts.Duplicate("P2")', "? t2.TableStyleElements(2).Interior.Color", NAMES_AFTER],
    "gate none": ['Set ts = wb.TableStyles.Add("N")', '! Set t2 = ts.Duplicate("M")',
                  f"{E}(0).Font.Underline = xlUnderlineStyleSingle", '! Set t2 = ts.Duplicate("M")', "? TypeName(t2)",
                  NAMES_AFTER],
    "gate reopen save": ['Set ts = wb.TableStyles.Add("K")', f"{E}(0).Borders(xlEdgeBottom).LineStyle = xlContinuous",
                         '! Set t2 = ts.Duplicate("K1")', "REOPEN", f'Set ts = {TS}("k")', '! Set t2 = ts.Duplicate("K2")',
                         f"{E}(1).Font.Color = 255", '! Set t2 = ts.Duplicate("K2")', NAMES_AFTER, "RESAVE"],
    "pattern stripe save": ['Set ts = wb.TableStyles.Add("I")', f"{E}(5).StripeSize = 4", f"{E}(5).Interior.Pattern = 9",
                            f"? {E}(5).Interior.Pattern", f"? {E}(5).StripeSize", f"? {E}(6).StripeSize",
                            f"? {E}(5).HasFormat"],
    "font theme save": ['Set ts = wb.TableStyles.Add("Th")', f"{E}(6).Font.ThemeColor = xlThemeColorDark2",
                        f"{E}(6).Font.TintAndShade = -0.1", f"? {E}(6).Font.ThemeColor", f"? {E}(6).Font.Color",
                        f"? {E}(6).Font.TintAndShade", f"? {E}(6).Font.Italic"],
    "add numbers save": ["wb.TableStyles.Add 12", "wb.TableStyles.Add True", '! wb.TableStyles.Add "12"', NAMES_AFTER,
                         f'? {TS}("TRUE").Name', f"? {TS}.Count"],
    "pivot default save": ['Set ts = wb.TableStyles.Add("PV")', f"{E}(0).Font.Bold = True",
                           'wb.DefaultPivotTableStyle = "pv"', "? wb.DefaultPivotTableStyle", "? wb.DefaultTableStyle"],
    "copy flags save": ['Set ts = wb.TableStyles.Add("G")', "ts.ShowAsAvailableTableStyle = True",
                        f"{E}(1).Font.Bold = True", f"{E}(7).StripeSize = 5", '! Set t2 = ts.Duplicate("H")',
                        "? t2.ShowAsAvailableTableStyle", "? t2.ShowAsAvailablePivotTableStyle",
                        "? t2.TableStyleElements(7).StripeSize", "? t2.TableStyleElements(1).Font.Bold"],
}
#: Held-out rounds 5 and 6, on one code, after round 3 (Borders.LineStyle's colour) and round 4 (which formats
#: Duplicate copies).
HELDOUT5: dict[str, list[str]] = {
    "fresh order save": ['Set ts = wb.TableStyles.Add("A1")', f"{E}(2).Interior.Color = 255", f"{E}(3).Font.Bold = True",
                         f"{E}(4).Interior.Color = 65535", '! Set t2 = ts.Duplicate("B1")',
                         f"{E}(2).Borders(xlEdgeTop).Color = 255", '! Set t2 = ts.Duplicate("B1")', NAMES_AFTER],
    "copy of copy save": ['Set ts = wb.TableStyles.Add("X")', f"{E}(0).Font.Italic = True", '! Set t2 = ts.Duplicate("Y")',
                          '! Set t2 = t2.Duplicate("Z")', NAMES_AFTER, f'? {TS}("z").TableStyleElements(0).Font.Italic'],
    "collection lines save": ['Set ts = wb.TableStyles.Add("Dots")', f"{E}(3).Borders.LineStyle = xlDot",
                              f"? {E}(3).Borders(xlEdgeLeft).Color", f"? {E}(3).Borders(xlEdgeRight).LineStyle",
                              f"? {E}(3).Borders(xlInsideVertical).LineStyle"],
    "names case save": ['wb.TableStyles.Add "abc"', '! wb.TableStyles.Add "ABC"', 'wb.TableStyles.Add "abc d"',
                        f'? {TS}("ABC D").Name', NAMES_AFTER],
    "interior tint save": ['Set ts = wb.TableStyles.Add("Tint")', f"{E}(1).Interior.ThemeColor = xlThemeColorAccent2",
                           f"{E}(1).Interior.TintAndShade = 0.4", f"? {E}(1).Interior.Color",
                           f"? {E}(1).Interior.TintAndShade", f"? {E}(1).Interior.Pattern"],
    "delete then add save": [ALERTS, 'Set ts = wb.TableStyles.Add("Del")', f"{E}(0).Font.Bold = True", "! ts.Delete",
                             'wb.TableStyles.Add "Del"', f"? {TS}.Count", NAMES_AFTER],
    "stripe errors": ['Set ts = wb.TableStyles.Add("St")', f"! {E}(5).StripeSize = 10", f"! {E}(6).StripeSize = -1",
                      f"{E}(8).StripeSize = 9", f"? {E}(8).StripeSize", f"? {E}(8).HasFormat"],
    "font rgb save": ['Set ts = wb.TableStyles.Add("Rgb")', f"{E}(2).Font.Color = RGB(10, 20, 30)",
                      f"? {E}(2).Font.ColorIndex", f"? {E}(2).Font.ThemeColor", f"? {E}(2).Font.Color"],
}
HELDOUT6: dict[str, list[str]] = {
    "reopen fresh save": ['Set ts = wb.TableStyles.Add("R1")', f"{E}(0).Interior.Color = 255", "REOPEN",
                          f'Set ts = {TS}("R1")', f"{E}(1).Font.Bold = True", f"{E}(0).Font.Italic = True",
                          '! Set t2 = ts.Duplicate("R2")', NAMES_AFTER, "RESAVE"],
    "unnamed twice save": ['Set ts = wb.TableStyles.Add("U")', f"{E}(2).Borders(xlEdgeBottom).Weight = xlThick",
                           "! Set t2 = ts.Duplicate", "! Set t2 = ts.Duplicate", NAMES_AFTER],
    "cleared then interior": ['Set ts = wb.TableStyles.Add("V")', f"{E}(0).Font.Bold = True", f"{E}(0).Clear",
                              f"{E}(1).Interior.Color = 255", '! Set t2 = ts.Duplicate("W")', "? TypeName(t2)"],
    "two styles order save": ['wb.TableStyles.Add "Zed"', 'Set ts = wb.TableStyles.Add("Ab")', f"{E}(0).Font.Bold = True",
                              f'Set ts = {TS}("Zed")', f"{E}(0).Font.Italic = True", f"{E}(9).Font.Bold = True"],
    "default deleted save": [ALERTS, 'Set ts = wb.TableStyles.Add("DT")', 'wb.DefaultTableStyle = "dt"',
                             "? wb.DefaultTableStyle", "! ts.Delete", "? wb.DefaultTableStyle", f"? {TS}.Count"],
    "pattern color save": ['Set ts = wb.TableStyles.Add("Pat")', f"{E}(4).Interior.PatternColor = 255",
                           f"{E}(4).Interior.Pattern = xlGray16", f"? {E}(4).Interior.Pattern",
                           f"? {E}(4).Interior.PatternColor", f"? {E}(4).Interior.Color"],
    "pivot flag copy save": ['Set ts = wb.TableStyles.Add("F")', "ts.ShowAsAvailablePivotTableStyle = True",
                             f"{E}(1).Font.Bold = True", '! Set t2 = ts.Duplicate("F2")',
                             "? t2.ShowAsAvailablePivotTableStyle", "? t2.ShowAsAvailableTableStyle"],
}
#: Held-out rounds 7 and 8, on one code, after round 5 found a style's own font or border set lets Duplicate copy
#: its formats made before.
HELDOUT7: dict[str, list[str]] = {
    "touched later save": ['Set ts = wb.TableStyles.Add("M")', f"{E}(0).Interior.Color = 255",
                           f"{E}(5).Interior.Color = 65535", f"{E}(2).Font.Underline = xlUnderlineStyleSingle",
                           '! Set t2 = ts.Duplicate("M2")', NAMES_AFTER],
    "other touched": ['Set ts = wb.TableStyles.Add("O")', f"{E}(0).Interior.Color = 255", 'Set t2 = wb.TableStyles.Add("P")',
                      "t2.TableStyleElements(0).Borders(xlEdgeTop).LineStyle = xlContinuous",
                      '! Set t2 = ts.Duplicate("O2")', NAMES_AFTER],
    "after first": ['Set ts = wb.TableStyles.Add("O")', 'Set t2 = wb.TableStyles.Add("P")',
                    "t2.TableStyleElements(3).Font.Italic = True", f"{E}(6).Interior.Color = 255",
                    '! Set t2 = ts.Duplicate("O2")', NAMES_AFTER],
    "reopen two save": ['Set ts = wb.TableStyles.Add("L")', f"{E}(1).Font.Bold = True", f"{E}(2).Interior.Color = 255",
                        "REOPEN", f'Set ts = {TS}("L")', f"{E}(1).Font.Italic = True", '! Set t2 = ts.Duplicate("L2")',
                        f"{E}(2).Borders(xlEdgeLeft).Color = 255", '! Set t2 = ts.Duplicate("L2")', NAMES_AFTER, "RESAVE"],
    "unnamed numbers save": ['wb.TableStyles.Add "N 2"', 'Set ts = wb.TableStyles.Add("N")', f"{E}(0).Font.Bold = True",
                             "! Set t2 = ts.Duplicate", NAMES_AFTER],
    "hairline save": ['Set ts = wb.TableStyles.Add("Hair")', f"{E}(7).Borders(xlEdgeLeft).Weight = xlHairline",
                      f"? {E}(7).Borders(xlEdgeLeft).LineStyle", f"? {E}(7).Borders(xlEdgeLeft).Weight",
                      f"? {E}(7).Borders(xlEdgeLeft).Color"],
}
HELDOUT8: dict[str, list[str]] = {
    "copy then format save": ['Set ts = wb.TableStyles.Add("S")', f"{E}(0).Font.Bold = True", '! Set t2 = ts.Duplicate("T")',
                              "t2.TableStyleElements(0).Interior.Color = 255", f"? {E}(0).Interior.Color", NAMES_AFTER],
    "builtin before": [f'! Set ts = {TS}("TableStyleLight9").Duplicate', f"? {TS}.Count"],
    "interior only twice": ['Set ts = wb.TableStyles.Add("I")', f"{E}(0).Interior.Color = 255",
                            'Set t2 = wb.TableStyles.Add("J")', "t2.TableStyleElements(1).Interior.Color = 255",
                            '! Set t2 = ts.Duplicate("K")', f"? {TS}.Count"],
    "clear then copy save": ['Set ts = wb.TableStyles.Add("C")', f"{E}(0).Borders(xlEdgeTop).LineStyle = xlContinuous",
                             f"{E}(0).Clear", f"{E}(3).Interior.Color = 255", '! Set t2 = ts.Duplicate("D")',
                             "? t2.TableStyleElements(3).Interior.Color", "? t2.TableStyleElements(0).HasFormat"],
    "font flags read": ['Set ts = wb.TableStyles.Add("Fl")', f"{E}(0).Font.Strikethrough = True", f"? {E}(0).Font.Bold",
                        f"? {E}(0).Font.Italic", f"? {E}(0).Font.Underline", f"? {E}(0).Font.Strikethrough"],
    "three less one save": [ALERTS, 'wb.TableStyles.Add "c3"', 'Set ts = wb.TableStyles.Add("b3")',
                            'wb.TableStyles.Add "a3"', "! ts.Delete", f"? {TS}.Count", NAMES_AFTER],
}

def _copy(name: str, formats: list[str], new: str) -> list[str]:
    return [f'Set ts = wb.TableStyles.Add("{name}")', *formats, f'! Set t2 = ts.Duplicate("{new}")', "? TypeName(t2)",
            f"? {TS}.Count", NAMES_AFTER]


#: Held-out round 2 found a named Duplicate of a custom style answering 1004 where one of the same shape had worked:
#: which of the source's formats, its name and the new name decide it, each shape run more than once.
DUPES3: dict[str, list[str]] = {
    "q interior r 1": _copy("Q", [f"{E}(1).Interior.Color = 255"], "R"),
    "q interior r 2": _copy("Q", [f"{E}(1).Interior.Color = 255"], "R"),
    "mine italic two 1": _copy("Mine", [f"{E}(1).Font.Italic = True"], "Two"),
    "mine italic two 2": _copy("Mine", [f"{E}(1).Font.Italic = True"], "Two"),
    "q italic r": _copy("Q", [f"{E}(1).Font.Italic = True"], "R"),
    "mine interior two": _copy("Mine", [f"{E}(1).Interior.Color = 255"], "Two"),
    "q interior two": _copy("Q", [f"{E}(1).Interior.Color = 255"], "Two"),
    "mine italic r": _copy("Mine", [f"{E}(1).Font.Italic = True"], "R"),
    "w italic copy": _copy("W", [f"{E}(3).Font.Italic = True"], "W copy"),
    "mine italic three": _copy("Mine", [f"{E}(3).Font.Italic = True"], "Two"),
    "c size x": _copy("C", [f"{E}(5).StripeSize = 0"], "x"),
    "c none x": _copy("C", [], "x"),
    "mine none two": _copy("Mine", [], "Two"),
    "mine size two": _copy("Mine", [f"{E}(5).StripeSize = 2"], "Two"),
    "mine both two": _copy("Mine", [f"{E}(1).Font.Italic = True", f"{E}(1).Interior.Color = 255"], "Two"),
    "mine border two": _copy("Mine", [f"{E}(1).Borders(xlEdgeTop).LineStyle = xlContinuous"], "Two"),
}

#: dupes3.json: a copy is made once a source has a font or border format, not an interior or a stripe size alone. But
#: a cleared font counted and a font loaded from the file did not: whether touching an element's Font or Borders is
#: what counts.
REOPENED = ['Set ts = wb.TableStyles.Add("W")', f"{E}(3).Font.Italic = True", "REOPEN", f'Set ts = {TS}("W")']
DUPES4: dict[str, list[str]] = {
    "interior font read": _copy("Mine", [f"{E}(1).Interior.Color = 255", f"? {E}(1).Font.Bold"], "Two"),
    "interior other font read": _copy("Mine", [f"{E}(1).Interior.Color = 255", f"? {E}(2).Font.Bold"], "Two"),
    "none font read": _copy("Mine", [f"? {E}(1).Font.Bold"], "Two"),
    "none font object": _copy("Mine", [f"Set x = {E}(1).Font"], "Two"),
    "none border read": _copy("Mine", [f"? {E}(1).Borders(xlEdgeTop).LineStyle"], "Two"),
    "none borders object": _copy("Mine", [f"Set x = {E}(1).Borders"], "Two"),
    "font cleared": _copy("Mine", [f"{E}(1).Font.Bold = True", f"{E}(1).Clear"], "Two"),
    "border cleared": _copy("Mine", [f"{E}(1).Borders(xlEdgeTop).LineStyle = xlContinuous", f"{E}(1).Clear"], "Two"),
    "strike only": _copy("Mine", [f"{E}(1).Font.Strikethrough = True"], "Two"),
    "other style font": _copy("Mine", ['Set t2 = wb.TableStyles.Add("A")', "t2.TableStyleElements(1).Font.Bold = True",
                                       f"{E}(1).Interior.Color = 255"], "Two"),
    "reopen plain save": REOPENED + ['! Set t2 = ts.Duplicate("W copy")', f"? {TS}.Count", NAMES_AFTER],
    "reopen read save": REOPENED + [f"? {E}(3).Font.Italic", '! Set t2 = ts.Duplicate("W copy")', f"? {TS}.Count",
                                    NAMES_AFTER, "RESAVE"],
    "reopen set save": REOPENED + [f"{E}(3).Font.Italic = True", '! Set t2 = ts.Duplicate("W copy")', f"? {TS}.Count",
                                   NAMES_AFTER, "RESAVE"],
    "reopen interior save": REOPENED + [f"{E}(2).Interior.Color = 255", '! Set t2 = ts.Duplicate("W copy")',
                                        f"? {TS}.Count", NAMES_AFTER],
}

ROUNDS = {"heldout1": HELDOUT1, "heldout2": HELDOUT2, "heldout3": HELDOUT3, "heldout4": HELDOUT4, "heldout5": HELDOUT5, "heldout6": HELDOUT6, "heldout7": HELDOUT7, "heldout8": HELDOUT8, "dupes3": DUPES3, "dupes4": DUPES4,
          "explore": EXPLORE, "deletes": DELETES, "dupes": DUPES, "dupes2": DUPES2, "deletes2": DELETES2, "look2": LOOK2,
          "look3": LOOK3, "samename": SAME_NAME, "look4": LOOK4}

MODULE = r'''Option Explicit

Private Function Shown(ByVal v As Variant) As String
    On Error Resume Next
    If IsObject(v) Then
        Shown = "obj"
    ElseIf IsError(v) Then
        Shown = CStr(v)
    ElseIf IsNull(v) Then
        Shown = "Null"
    ElseIf IsArray(v) Then
        Shown = "array"
    Else
        Shown = TypeName(v) & ":" & CStr(v)
    End If
End Function

Public Function Probe(ByVal path As String) As String
    Dim wb As Workbook, r As String, v As Variant, i As Long, x As Object, lo As ListObject
    Dim ts As {kind}, t2 As {kind}
    Application.DisplayAlerts = False
    Set wb = Workbooks.Add(xlWBATWorksheet)
    On Error Resume Next
{body}
    On Error GoTo 0
    If Len(path) > 0 Then wb.SaveAs path, 51
    {close}
    Probe = Mid(r, 2)
End Function
'''


def _line(statement: str) -> list[str]:
    if statement.startswith("? "):
        return ["    Err.Clear: v = Empty", f"    v = {statement[2:]}",
                '    If Err.Number <> 0 Then r = r & "|E" & Err.Number Else r = r & "|" & Shown(v)']
    if statement.startswith("! "):
        # A statement whose error is recorded with Excel's description.
        return ["    Err.Clear", f"    {statement[2:]}",
                '    r = r & "|" & IIf(Err.Number <> 0, "E" & Err.Number & " " & Err.Description, "ok")']
    return ["    Err.Clear", f"    {statement}", '    r = r & "|" & IIf(Err.Number <> 0, "E" & Err.Number, "ok")']


def source(lines: list[str], typed: bool) -> str:
    # A case listing KEEP OPEN leaves its workbook open, to tell a failing statement from a failing close. One listing
    # REOPEN saves there, opens the saved file and runs what follows on it; RESAVE then saves it again.
    marks = ("KEEP OPEN", "REOPEN", "RESAVE")
    before = lines[:lines.index("REOPEN")] if "REOPEN" in lines else lines
    after = lines[lines.index("REOPEN") + 1:] if "REOPEN" in lines else []
    body = "\n".join(part for line in before if line not in marks for part in _line(line))
    if "REOPEN" in lines:
        body += ("\n    On Error GoTo 0\n    wb.SaveAs path, 51\n    wb.Close False\n    Set wb = Workbooks.Open(path)\n"
                 "    On Error Resume Next\n" + "\n".join(part for line in after if line not in marks for part in _line(line))
                 + ("\n    wb.Save" if "RESAVE" in lines else "") + "\n    path = \"\"")
    close = "" if "KEEP OPEN" in lines else "wb.Close False"
    return (MODULE.replace("{kind}", "TableStyle" if typed else "Object").replace("{body}", body)
            .replace("{close}", close))


def _masked(text: str) -> str:
    return re.sub(r"\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}", "{GUID}", text)


def summary(path: str) -> dict[str, Any]:
    """What a saved book holds of its table styles: styles.xml's dxfs and tableStyles, and each table's style info."""
    out: dict[str, Any] = {}
    with zipfile.ZipFile(path) as package:
        styles = package.read("xl/styles.xml").decode("utf-8")
        for tag in ("dxfs", "tableStyles"):
            found = re.search(rf"<{tag}\b[^>]*?(?:/>|>.*?</{tag}>)", styles, re.DOTALL)
            out[tag] = _masked(found.group()) if found else ""
        ext = re.search(r"<extLst>.*</extLst>", styles, re.DOTALL)
        out["extLst"] = _masked(ext.group()) if ext else ""
        head = re.search(r"<styleSheet\b[^>]*>", styles)
        out["root"] = head.group() if head else ""
        for name in package.namelist():
            if name.startswith("xl/tables/"):
                text = package.read(name).decode("utf-8")
                info = re.search(r"<tableStyleInfo\b[^>]*/>", text)
                out[name] = info.group() if info else ""
    return out


def _cases(round_name: str) -> list[dict[str, Any]]:
    return [{"name": name, "typed": typed, "lines": lines}
            for name, lines in ROUNDS[round_name].items() for typed in (False, True)]


def _load(file: Path) -> dict[str, Any]:
    if file.exists():
        return json.loads(file.read_text(encoding="utf-8"))
    return {"about": __doc__.split("\n\n")[0].replace("\n", " "), "cases": _cases(file.stem.split("_")[0])}


def _save(file: Path, record: dict[str, Any]) -> None:
    file.parent.mkdir(parents=True, exist_ok=True)
    file.write_text(json.dumps(record, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")


def _lock() -> None:
    while True:
        try:
            os.mkdir(LOCK)
            break
        except FileExistsError:
            time.sleep(5)
    (LOCK / "owner").write_text(f"{time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())} measure_table_style_custom "
                                f"{os.getpid()}\n", encoding="utf-8")


def _unlock() -> None:
    owner = LOCK / "owner"
    if owner.exists() and f"measure_table_style_custom {os.getpid()}" in owner.read_text(encoding="utf-8"):
        owner.unlink()
        os.rmdir(LOCK)


def live(file: Path) -> None:
    from pyvbaharness import ExcelSession, HarnessConfig

    record = _load(file)
    folder = Path(tempfile.mkdtemp(prefix="table_style_custom_"))
    todo = [at for at, case in enumerate(record["cases"]) if "excel" not in case]
    _lock()
    try:
        with ExcelSession(HarnessConfig(lock_wait_s=600.0, exclusive=False)) as excel:
            excel.new_document()
            for at in todo:
                case = record["cases"][at]
                path = str(folder / f"{at}.xlsx") if "save" in case["name"] else ""
                answer = excel.run_vba(source(case["lines"], case["typed"]), "Probe", (path,), timeout=120.0,
                                       line_numbers=False)
                text = str(answer.value) if answer.ok else f"no answer {answer.outcome}: {str(answer)[:200]}"
                case["excel"] = {"answer": text, "file": summary(path) if path and os.path.exists(path) else {}}
                _save(file, record)
                print(at, case["name"], case["typed"], text, flush=True)
                if not answer.ok:
                    break  # The session may not survive what stopped it: run again for the rest.
    finally:
        _unlock()


def model_answer(case: dict[str, Any], folder: Path, at: int) -> dict[str, Any]:
    from pyopenvba.apps.excel import ExcelApplication
    from pyopenvba.exceptions import VBAError

    path = str(folder / f"{at}.xlsx") if "save" in case["name"] else ""
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(source(case["lines"], case["typed"]), name="Probe")
    try:
        text = str(app.run("Probe.Probe", path))
    except VBAError as failed:
        return {"answer": f"model {type(failed).__name__}: {str(failed)[:160]}", "file": {}}
    return {"answer": text, "file": summary(path) if path and os.path.exists(path) else {}}


def score(file: Path) -> int:
    record = _load(file)
    folder = Path(tempfile.mkdtemp(prefix="table_style_custom_model_"))
    wrong = 0
    for at, case in enumerate(record["cases"]):
        if "excel" not in case:
            continue
        got = model_answer(case, folder, at)
        if got != case["excel"]:
            wrong += 1
            print(f"#{at} {case['name']} typed={case['typed']}")
            if got["answer"] != case["excel"]["answer"]:
                print("  excel", case["excel"]["answer"])
                print("  model", got["answer"])
            for key in sorted(set(got["file"]) | set(case["excel"]["file"])):
                if got["file"].get(key) != case["excel"]["file"].get(key):
                    print(f"  {key} excel", case["excel"]["file"].get(key))
                    print(f"  {key} model", got["file"].get(key))
    print(wrong, "of", len(record["cases"]), "differ")
    return wrong


def predict(file: Path) -> None:
    """The model's answers written in before Excel runs, with a digest of them."""
    record = _load(file)
    folder = Path(tempfile.mkdtemp(prefix="table_style_custom_predict_"))
    for at, case in enumerate(record["cases"]):
        case["prediction"] = model_answer(case, folder, at)
    record["prediction_digest"] = hashlib.sha256(json.dumps(
        [case["prediction"] for case in record["cases"]], sort_keys=True).encode("utf-8")).hexdigest()
    _save(file, record)


if __name__ == "__main__":
    command, name = sys.argv[1], sys.argv[2]
    target = FOLDER / name
    if command == "live":
        live(target)
    elif command == "predict":
        predict(target)
    else:
        sys.exit(1 if score(target) else 0)
