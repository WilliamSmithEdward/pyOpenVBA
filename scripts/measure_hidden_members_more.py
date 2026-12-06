"""More hidden members, _Default and _NewEnum, and the Application and Parent of objects the model has, each read both
ways: on a variable of the object's own type, bound early, and on an Object, bound late.

Each case is its own module, so a member the type library lacks fails only its own case. Probe(late, folder) builds a
workbook with what the case needs (a list in A1:C4, a pivot table, a chart with a legend, a table, a slicer, a range
that allows edits, a connection, a query, a gradient cell, shapes, a group, a callout, a check box and a picture from
folder), sets x to the case's object and answers the case's read, or "Err n".

    python scripts/measure_hidden_members_more.py

writes tests/fixtures/hidden_members_more.json, which tests/test_excel_hidden_members_more.py replays. It takes the
live lock in the main checkout's .git/excel-coordination for the run.
"""
from __future__ import annotations

import base64
import json
import os
import struct
import tempfile
import time
import zlib
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'tests/fixtures/hidden_members_more.json'


def _shared_git() -> Path:
    git = ROOT / '.git'
    if git.is_file():
        return Path(git.read_text(encoding='utf-8').split(':', 1)[1].strip()).parents[1]
    return git


LOCK = _shared_git() / 'excel-coordination' / 'live.lock'


def png(width: int, height: int) -> bytes:
    """A small opaque red PNG."""
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack('>I', len(data)) + tag + data + struct.pack('>I', zlib.crc32(tag + data))
    rows = b''.join(b'\x00' + b'\xff\x00\x00' * width for _ in range(height))
    return b''.join([b'\x89PNG\r\n\x1a\n', chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0)),
                     chunk(b'IDAT', zlib.compress(rows, 9)), chunk(b'IEND', b'')])


SETUPS = {
    'pivot': ['Set pt = wb.PivotCaches.Create(xlDatabase, "data!R1C1:R4C3").CreatePivotTable(wb.Worksheets.Add.Range("A3"), "P")',
              'pt.PivotFields("Product").Orientation = xlRowField',
              'pt.AddDataField pt.PivotFields("Amount"), "Sum of Amount", xlSum'],
    'item': ['pt.PivotFields("Product").CalculatedItems.Add "PenInk", "=Pen+Ink"'],
    'chart': ['Set ch = ws.Shapes.AddChart(xlColumnClustered, 300, 10, 200, 100).Chart', 'ch.SetSourceData ws.Range("C1:C4")',
              'ch.HasLegend = True'],
    'table': ['ws.Range("E1:F1").Value = Array("x", "y"): ws.Range("E2:F3").Value = 1',
              'ws.ListObjects.Add xlSrcRange, ws.Range("E1:F3"), , xlYes'],
    'slicer': ['wb.SlicerCaches.Add2(ws.ListObjects(1), "x").Slicers.Add ws, , "sx", "Cap", 10, 300, 100, 100'],
    'edit': ['ws.Protection.AllowEditRanges.Add "T", ws.Range("H1")'],
    'users': ['ws.Protection.AllowEditRanges(1).Users.Add "Everyone", True'],
    'connection': ['wb.Connections.Add2 "c1", "d", "OLEDB;Provider=x", "select 1", xlCmdSql'],
    'query': ['wb.Queries.Add "q1", "let x = 1 in x"'],
    'gradient': ['ws.Range("H5").Interior.Pattern = xlPatternLinearGradient'],
    'shapes': ['ws.Shapes.AddShape(1, 10, 10, 20, 20).Name = "a"', 'ws.Shapes.AddShape(1, 40, 10, 20, 20).Name = "b"'],
    'group': ['ws.Shapes.Range(Array("a", "b")).Group.Name = "g"'],
    'stops': ['ws.Shapes("a").Fill.TwoColorGradient 1, 1'],
    'callout': ['ws.Shapes.AddCallout(msoCalloutTwo, 10, 60, 50, 50).Name = "co"'],
    'check': ['ws.Shapes.AddFormControl(xlCheckBox, 10, 120, 50, 20).Name = "cb"'],
    'picture': ['ws.Shapes.AddPicture(folder & "\\a.png", msoFalse, msoTrue, 100, 100, 16, 8).Name = "pic"'],
}

# (row, type, setups, what x is, the read); each read runs on x typed and on x as Object.
ENUM = 'TypeName(x.[_NewEnum])'
WALK = 'For Each e In x: n = n + 1: s = s & TypeName(e) & ",": Next: s = n & " " & s'
TRIO = 'TypeName(x.Application) & "|" & (x.Application Is Application)'
CASES: list[tuple[str, str, list[str], str, str]] = [
    ('AllowEditRanges._Default', 'AllowEditRanges', ['edit'], 'ws.Protection.AllowEditRanges', 'TypeName(x.[_Default](1)) & "|" & x.[_Default](1).Title & "|" & x.[_Default]("t").Title'),
    ('AllowEditRanges._Default', 'AllowEditRanges', ['edit'], 'ws.Protection.AllowEditRanges', 'TypeName(x.[_Default](2))'),
    ('AllowEditRanges._Default', 'AllowEditRanges', ['edit'], 'ws.Protection.AllowEditRanges', 'TypeName(x.[_Default]("none"))'),
    ('CalculatedItems._Default', 'CalculatedItems', ['pivot', 'item'], 'pt.PivotFields("Product").CalculatedItems', 'x.[_Default](1).Name & "|" & x.[_Default]("penink").Formula'),
    ('CalculatedItems._Default', 'CalculatedItems', ['pivot', 'item'], 'pt.PivotFields("Product").CalculatedItems', 'TypeName(x.[_Default](2))'),
    ('CalculatedItems._Default', 'CalculatedItems', ['pivot', 'item'], 'pt.PivotFields("Product").CalculatedItems', 'TypeName(x.[_Default]("Pen"))'),
    ('CalculatedItems._Default', 'CalculatedItems', ['pivot', 'item'], 'pt.PivotFields("Product").CalculatedItems', 'TypeName(x.Item("Pen"))'),
    ('CalculatedItems._Default', 'CalculatedItems', ['pivot', 'item'], 'pt.PivotFields("Product").CalculatedItems', 'TypeName(x.Item(2))'),
    ('ColorStops._Default', 'ColorStops', ['gradient'], 'ws.Range("H5").Interior.Gradient.ColorStops', 'TypeName(x.[_Default](1)) & "|" & x.[_Default](1).Position & "|" & x.[_Default](2).Position'),
    ('ColorStops._Default', 'ColorStops', ['gradient'], 'ws.Range("H5").Interior.Gradient.ColorStops', 'TypeName(x.[_Default](3))'),
    ('ColorStops._Default', 'ColorStops', ['gradient'], 'ws.Range("H5").Interior.Gradient.ColorStops', 'TypeName(x.[_Default](0))'),
    ('Connections._Default', 'Connections', ['connection'], 'wb.Connections', 'x.[_Default](1).Name & "|" & x.[_Default]("C1").Description'),
    ('Connections._Default', 'Connections', ['connection'], 'wb.Connections', 'TypeName(x.[_Default](2))'),
    ('Connections._Default', 'Connections', ['connection'], 'wb.Connections', 'TypeName(x.[_Default]("none"))'),
    ('WorkbookConnection._Default', 'WorkbookConnection', ['connection'], 'wb.Connections(1)', 'x.[_Default] & "|" & x'),
    ('WorkbookConnection._Default', 'WorkbookConnection', ['connection'], 'wb.Connections(1)', 'x.[_Default] = "c2": s = x.Name & "|" & wb.Connections(1).Name'),
    ('WorkbookConnection._Default', 'WorkbookConnection', ['connection'], 'wb.Connections(1)', 'x = "c3": s = x.Name'),
    ('GroupShapes._Default', 'GroupShapes', ['shapes', 'group'], 'ws.Shapes("g").GroupItems', 'TypeName(x.[_Default](1)) & "|" & x.[_Default](1).Name & "|" & x.[_Default]("b").Name'),
    ('GroupShapes._Default', 'GroupShapes', ['shapes', 'group'], 'ws.Shapes("g").GroupItems', 'TypeName(x.[_Default](3))'),
    ('GroupShapes._Default', 'GroupShapes', ['shapes', 'group'], 'ws.Shapes("g").GroupItems', 'TypeName(x.[_Default]("zz"))'),
    ('GroupShapes._Default', 'GroupShapes', ['shapes', 'group'], 'ws.Shapes("g").GroupItems', 'TypeName(x.Item(3))'),
    ('GroupShapes._Default', 'GroupShapes', ['shapes', 'group'], 'ws.Shapes("g").GroupItems', 'TypeName(x.Item("zz"))'),
    ('LegendEntries._Default', 'LegendEntries', ['chart'], 'ch.Legend.LegendEntries', 'TypeName(x.[_Default](1)) & "|" & x.Count'),
    ('LegendEntries._Default', 'LegendEntries', ['chart'], 'ch.Legend.LegendEntries', 'TypeName(x.[_Default](2))'),
    ('LegendEntries._Default', 'LegendEntries', ['chart'], 'ch.Legend.LegendEntries', 'TypeName(x.[_Default]("Amount"))'),
    ('LegendEntries._Default', 'LegendEntries', ['chart'], 'ch.Legend.LegendEntries', 'TypeName(x.Item("Amount"))'),
    ('LegendEntries._Default', 'LegendEntries', ['chart'], 'ch.Legend.LegendEntries', 'TypeName(x.[_Default]("1"))'),
    ('PivotItemList._Default', 'PivotItemList', ['pivot'], 'pt.TableRange1.Cells(2, 2).PivotCell.RowItems', 'TypeName(x.[_Default](1)) & "|" & x.[_Default](1).Name & "|" & x.Count'),
    ('PivotItemList._Default', 'PivotItemList', ['pivot'], 'pt.TableRange1.Cells(2, 2).PivotCell.RowItems', 'TypeName(x.[_Default](2))'),
    ('PivotItemList._Default', 'PivotItemList', ['pivot'], 'pt.TableRange1.Cells(2, 2).PivotCell.RowItems', 'TypeName(x.[_Default]("Ink"))'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'TypeName(x.[_Default](1)) & "|" & x.[_Default](1).Name & "|" & x.[_Default]("Q1").Formula'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'TypeName(x.[_Default](2))'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'TypeName(x.[_Default]("none"))'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'TypeName(x.[_Default](1))'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'TypeName(x.[_Default]("q1"))'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'x(1).Name & "|" & x.Item("Q1").Name & "|" & x.Count'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'TypeName(x.[_Default](0))'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'x.Item("q1").Name & "|" & x(1).Name'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'TypeName(x.Item("Q1"))'),
    ('Queries._Default', 'Queries', ['query'], 'wb.Queries', 'TypeName(x("none"))'),
    ('Slicers._Default', 'Slicers', ['table', 'slicer'], 'wb.SlicerCaches(1).Slicers', 'TypeName(x.[_Default](1)) & "|" & x.[_Default](1).Name & "|" & x.[_Default]("SX").Caption'),
    ('Slicers._Default', 'Slicers', ['table', 'slicer'], 'wb.SlicerCaches(1).Slicers', 'TypeName(x.[_Default](2))'),
    ('Slicers._Default', 'Slicers', ['table', 'slicer'], 'wb.SlicerCaches(1).Slicers', 'TypeName(x.[_Default]("none"))'),
    ('UserAccessList._Default', 'UserAccessList', ['edit', 'users'], 'ws.Protection.AllowEditRanges(1).Users', 'TypeName(x.[_Default](1)) & "|" & x.[_Default](1).Name & "|" & x.[_Default](1).AllowEdit'),
    ('UserAccessList._Default', 'UserAccessList', ['edit', 'users'], 'ws.Protection.AllowEditRanges(1).Users', 'TypeName(x.[_Default](2))'),
    ('UserAccessList._Default', 'UserAccessList', ['edit', 'users'], 'ws.Protection.AllowEditRanges(1).Users', 'TypeName(x.[_Default]("Everyone"))'),
    ('UserAccessList._Default', 'UserAccessList', ['edit', 'users'], 'ws.Protection.AllowEditRanges(1).Users', 'TypeName(x.Item(2))'),
    ('UserAccessList._Default', 'UserAccessList', ['edit', 'users'], 'ws.Protection.AllowEditRanges(1).Users', 'TypeName(x.Item("Everyone"))'),
    ('UserAccessList._Default', 'UserAccessList', ['edit', 'users'], 'ws.Protection.AllowEditRanges(1).Users', 'TypeName(x.[_Default]("nobody"))'),
    ('Range._NewEnum', 'Range', [], 'ws.Range("A1:B2")', ENUM),
    ('Range._NewEnum', 'Range', [], 'ws.Range("A1:B2")', WALK),
    ('GradientStops._NewEnum', 'GradientStops', ['shapes', 'stops'], 'ws.Shapes("a").Fill.GradientStops', ENUM),
    ('GradientStops._NewEnum', 'GradientStops', ['shapes', 'stops'], 'ws.Shapes("a").Fill.GradientStops', WALK),
    ('GradientStops._NewEnum', 'GradientStops', ['shapes'], 'ws.Shapes("b").Fill.GradientStops', ENUM),
    ('PictureEffects._NewEnum', 'PictureEffects', ['picture'], 'ws.Shapes("pic").Fill.PictureEffects', ENUM),
    ('PictureEffects._NewEnum', 'PictureEffects', ['picture'], 'ws.Shapes("pic").Fill.PictureEffects', WALK),
    ('PictureEffects._NewEnum', 'PictureEffects', ['picture'], 'ws.Shapes("pic").Fill.PictureEffects', 'x.Count'),
    ('PictureEffects._NewEnum', 'PictureEffects', ['shapes'], 'ws.Shapes("a").Fill.PictureEffects', ENUM),
    ('PictureEffects._NewEnum', 'PictureEffects', ['shapes'], 'ws.Shapes("a").Fill.PictureEffects', WALK),
    ('PictureEffects.Application', 'PictureEffects', ['shapes'], 'ws.Shapes("a").Fill.PictureEffects', TRIO),
    ('PictureEffects.Application', 'PictureEffects', ['picture'], 'ws.Shapes("pic").Fill.PictureEffects', TRIO),
    ('ThemeColorScheme._NewEnum', 'ThemeColorScheme', [], 'wb.Theme.ThemeColorScheme', ENUM),
    ('ThemeColorScheme._NewEnum', 'ThemeColorScheme', [], 'wb.Theme.ThemeColorScheme', WALK),
    ('ThemeFonts._NewEnum', 'ThemeFonts', [], 'wb.Theme.ThemeFontScheme.MajorFont', ENUM),
    ('ThemeFonts._NewEnum', 'ThemeFonts', [], 'wb.Theme.ThemeFontScheme.MajorFont', WALK),
    ('DocumentInspectors._NewEnum', 'DocumentInspectors', [], 'wb.DocumentInspectors', ENUM),
    ('DocumentInspectors._NewEnum', 'DocumentInspectors', [], 'wb.DocumentInspectors', WALK),
    ('DocumentInspectors.Item', 'DocumentInspectors', [], 'wb.DocumentInspectors', 'TypeName(x.Item(1)) & "|" & x.Count'),
    ('DocumentInspectors.Item', 'DocumentInspectors', [], 'wb.DocumentInspectors', 'x.Item(1).Name & "|" & x.Item(2).Name & "|" & x.Item(3).Name & "|" & x.Item(4).Name & "|" & x.Item(5).Name'),
    ('DocumentInspectors.Item', 'DocumentInspectors', [], 'wb.DocumentInspectors', 'x(1).Name & "|" & x(5).Name'),
    ('DocumentInspectors.Item', 'DocumentInspectors', [], 'wb.DocumentInspectors', 'TypeName(x.Item(0))'),
    ('DocumentInspectors.Item', 'DocumentInspectors', [], 'wb.DocumentInspectors', 'TypeName(x.Item(6))'),
    ('DocumentInspectors.Item', 'DocumentInspectors', [], 'wb.DocumentInspectors', 'TypeName(x.Item("Comments"))'),
    ('DocumentInspectors.Item', 'DocumentInspectors', [], 'wb.DocumentInspectors', 'TypeName(x.Item(2).Parent) & "|" & TypeName(x.Item(2).Application) & "|" & x.Item(2).Creator'),
    ('DocumentInspectors.Item', 'DocumentInspectors', [], 'wb.DocumentInspectors', 'TypeName(x.Item("1"))'),
    ('CalloutFormat.Application', 'CalloutFormat', ['callout'], 'ws.Shapes("co").Callout', TRIO),
    ('ControlFormat.Application', 'ControlFormat', ['check'], 'ws.Shapes("cb").ControlFormat', TRIO),
    ('ControlFormat.Parent', 'ControlFormat', ['check'], 'ws.Shapes("cb").ControlFormat', 'TypeName(x.Parent) & "|" & x.Parent.Name'),
    ('Crop.Application', 'Crop', ['picture'], 'ws.Shapes("pic").PictureFormat.Crop', TRIO),
    ('Crop.Application', 'Crop', ['shapes'], 'ws.Shapes("a").PictureFormat.Crop', TRIO),
    ('OLEFormat.Application', 'OLEFormat', ['check'], 'ws.Shapes("cb").OLEFormat', TRIO),
    ('PictureFormat.Application', 'PictureFormat', ['picture'], 'ws.Shapes("pic").PictureFormat', TRIO),
    ('PictureFormat.Application', 'PictureFormat', ['shapes'], 'ws.Shapes("a").PictureFormat', TRIO),
    ('TextColumn2.Application', 'TextColumn2', ['shapes'], 'ws.Shapes("a").TextFrame2.Column', TRIO),
    ('ThemeColor.ThemeColorSchemeIndex', 'ThemeColor', [], 'wb.Theme.ThemeColorScheme.Colors(1)', 'x.ThemeColorSchemeIndex'),
    ('ThemeColor.ThemeColorSchemeIndex', 'ThemeColor', [], 'wb.Theme.ThemeColorScheme.Colors(5)', 'x.ThemeColorSchemeIndex'),
    ('ThemeColor.ThemeColorSchemeIndex', 'ThemeColor', [], 'wb.Theme.ThemeColorScheme.Colors(12)', 'x.ThemeColorSchemeIndex'),
    ('ThemeColor.ThemeColorSchemeIndex', 'ThemeColor', [], 'wb.Theme.ThemeColorScheme(7)', 'x.ThemeColorSchemeIndex & "|" & TypeName(x.ThemeColorSchemeIndex)'),
]


def source(case: tuple[str, str, list[str], str, str]) -> str:
    """The case's module: Probe(late, folder) answers the read on x, typed or an Object."""
    _row, kind, setups, what, read = case
    body = read if ': s = ' in read else f's = {read}'
    lines = ['Public Function Probe(ByVal late As Boolean, ByVal folder As String) As String',
             '    Dim wb As Workbook, ws As Worksheet, pt As PivotTable, ch As Chart, s As String, n As Long, e As Variant',
             f'    Dim t As {kind}, o As Object',
             '    Set wb = Workbooks.Add(xlWBATWorksheet)', '    Set ws = wb.Worksheets(1)', '    ws.Name = "data"',
             '    ws.Range("A1:C1").Value = Array("Region", "Product", "Amount")',
             '    ws.Range("A2:C2").Value = Array("East", "Pen", 10)',
             '    ws.Range("A3:C3").Value = Array("West", "Ink", 20)',
             '    ws.Range("A4:C4").Value = Array("East", "Pad", 30)']
    for name in setups:
        lines += [f'    {line}' for line in SETUPS[name]]
    lines += ['    On Error GoTo Failed', '    If late Then', f'        Set o = {what}',
              f'        {_bind(body, "o")}', '    Else',
              f'        Set t = {what}', f'        {_bind(body, "t")}', '    End If',
              '    Probe = "ok " & s', 'Done:', '    wb.Close False', '    Exit Function', 'Failed:',
              '    Probe = "Err " & Err.Number', '    Resume Done', 'End Function']
    return '\n'.join(lines) + '\n'


def _bind(body: str, name: str) -> str:
    """The read with the case's variable x spelled as name."""
    import re
    return re.sub(r'\bx\b', name, body)


def _lock() -> None:
    while True:
        try:
            os.mkdir(LOCK)
            break
        except FileExistsError:
            time.sleep(5)
    (LOCK / 'owner').write_text(f"{time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())} measure_hidden_members_more {os.getpid()}\n",
                                encoding='utf-8')


def _unlock() -> None:
    owner = LOCK / 'owner'
    if owner.exists() and f'measure_hidden_members_more {os.getpid()}' in owner.read_text(encoding='utf-8'):
        owner.unlink()
        os.rmdir(LOCK)


def main() -> None:
    from pyvbaharness import ExcelSession, HarnessConfig

    folder = Path(tempfile.mkdtemp(prefix='hidden_more_'))
    picture = png(16, 8)
    (folder / 'a.png').write_bytes(picture)
    answers: list[dict[str, str]] = []
    _lock()
    try:
        with ExcelSession(HarnessConfig(lock_wait_s=600.0, exclusive=False)) as excel:
            excel.new_document()
            for case in CASES:
                found: dict[str, str] = {}
                for late in (False, True):
                    result = excel.run_vba(source(case), 'Probe', (late, str(folder)), timeout=60.0, line_numbers=False)
                    text = str(result.value) if result.ok and not result.dialogs else f'no answer {result.outcome}: {result.error}'
                    found['late' if late else 'early'] = text
                print(case[0], case[4][:50], '->', found, flush=True)
                answers.append(found)
    finally:
        _unlock()
    record = {'measured_at': datetime.now(timezone.utc).isoformat(), 'picture': base64.b64encode(picture).decode('ascii'),
              'cases': [{'row': case[0], 'source': source(case), **found} for case, found in zip(CASES, answers, strict=True)]}
    OUT.write_text(json.dumps(record, indent=1) + '\n', encoding='utf-8')


if __name__ == '__main__':
    main()
