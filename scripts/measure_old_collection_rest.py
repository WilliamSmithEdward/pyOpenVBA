"""The old collections' last members a macro reaches, on the workbook Excel saved for tests/fixtures/old_collection_members.json:

1. Border, Interior and the hidden _Default on a check box and an option button, the file's first and one .Add makes, typed and late:
   what each reads, what a set answers and reads after, what the save changed against the same book saved untouched, and what the
   reopened book reads. Rival rules, written before measuring: Border and Interior are objects whose ColorIndex reads xlNone (-4142)
   and whose sets are taken and kept nowhere, reading back what was set in the session and xlNone after a reopen (rival: the set is
   written to the VML's fill or stroke and reads back after a reopen; rival: 1004 on every set). _Default reads Value, a Double 1 or
   the Long xlOff, and a set sets Value (rival: 438, as the collection's late _Default).
2. Formula on a button set to a cell: Excel's VML gets FmlaTxbx and the caption shows the cell (tests/fixtures/old_collection_odds.json).
   Here: whether the caption follows the cell when it changes (rival: it keeps the text it had when linked), what "=B2" reads back
   (rival: "$B$2"; rival: "B2"), what Formula = "" leaves, and Buttons.Formula set on the whole collection (rival: each button linked,
   as the collection's other sets reach every item; rival: 1004 as its read is).
3. Formula on a picture, the file's and one Pictures.Insert adds: rival rules, it is taken and links the picture to the cell, writing a
   picture of the cell into the file (rival: 1004; rival: taken and kept nowhere, reading "" again).
4. Formula on a text box whose file links its text: linked to another cell (rival: the textlink and the TxLink field are rewritten for
   the new cell; rival: 1004) and taken off with "" (rival: the text stays in a plain run).
5. AutoSize = True on a button and a text box, the file's and a new one, and on Buttons, TextBoxes and DrawingObjects: rival rules, the
   item fits its text, changing Width and Height, AutoSize reads True after, and the file keeps the new size (rival: AutoSize reads True
   and nothing moves until the text changes; rival: 1004 on the collections, as their reads are).
6. Pictures.Paste with Excel's copy given up, with cells copied, with cells copied and Link:=True, and with a picture copied by
   CopyPicture: rival rules, nothing to paste is 1004, cells paste as a picture of them, Link:=True gives a picture whose Formula is
   the range, and a copied picture pastes as a Picture (rival: cells paste as a table of OLE data, 1004 for Link).

Nothing is sized. Safety (the Supervisor's rules): one Excel through live.lock, no mail, print, export, encryption, signing,
certificate, IRM, sensitivity-label or identity member, and no window touched. Each run records StandardHeight.

    python scripts/measure_old_collection_rest.py

writes tests/fixtures/old_collection_rest.json.
"""
from __future__ import annotations

import json
import sys
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from measure_loaded_control_edits import BOOK  # noqa: E402
from measure_loaded_drawing_edits import changes  # noqa: E402
from measure_old_collection_reads import tiny_png  # noqa: E402

OUT = ROOT / 'tests/fixtures/old_collection_rest.json'

#: Shared helpers: Q names a value by its type, and each read is its own statement so a failing one appends its error alone.
COMMON = r'''Private Function Q(ByVal v As Variant) As String
    Q = TypeName(v) & " " & CStr(v)
End Function

Private Function Reopened(wb As Workbook, ByVal saved As String) As Workbook
    Application.DisplayAlerts = False
    wb.SaveAs saved, xlOpenXMLWorkbook
    wb.Close False
    Set Reopened = Workbooks.Open(saved, 0)
End Function
'''

CONTROL = COMMON + r'''Private Function Reads(o As {declared}) As String
    Dim s As String, v As Variant
    On Error Resume Next
    Err.Clear: s = s & ";" & TypeName(o.Border): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.Border.ColorIndex): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.Border.Color): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.Border.LineStyle): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.Border.Weight): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & TypeName(o.Interior): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.Interior.ColorIndex): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.Interior.Color): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.Interior.Pattern): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.[_Default]): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: v = Empty: v = o: s = s & ";" & Q(v): If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & ";" & Q(o.Value): If Err.Number Then s = s & "E" & Err.Number
    Reads = Mid(s, 2)
End Function

Private Function Changed(o As {declared}, ByVal change As String) As Long
    On Error Resume Next
    Select Case change
        Case "Border.ColorIndex = 3": o.Border.ColorIndex = 3
        Case "Border.Color = 16711680": o.Border.Color = 16711680
        Case "Border.LineStyle = xlDash": o.Border.LineStyle = xlDash
        Case "Border.Weight = xlThick": o.Border.Weight = xlThick
        Case "Interior.ColorIndex = 6": o.Interior.ColorIndex = 6
        Case "Interior.Color = 255": o.Interior.Color = 255
        Case "Interior.Pattern = xlGray50": o.Interior.Pattern = xlGray50
        Case "_Default = 1": o.[_Default] = 1
        Case "Let = 1": o = 1
    End Select
    Changed = Err.Number
End Function

Public Function Row(ByVal path As String, ByVal saved As String, ByVal kind As String, ByVal fresh As Boolean, ByVal change As String) As String
    Dim wb As Workbook, ws As Object, o As {declared}, s As String, place As Long
    Application.DisplayAlerts = False
    Set wb = Workbooks.Open(path, 0)
    Set ws = wb.Worksheets(1)
    If fresh Then
        Set o = CallByName(ws, kind, VbGet).Add(400, 400, 90, 18)
        place = CallByName(ws, kind, VbGet).Count
    Else
        Set o = CallByName(ws, kind, VbMethod, 1)
        place = 1
    End If
    s = "SH " & ws.StandardHeight & "|" & Reads(o)
    s = s & "|E" & Changed(o, change) & "|" & Reads(o)
    Set wb = Reopened(wb, saved)
    Set o = CallByName(wb.Worksheets(1), kind, VbMethod, place)
    s = s & "|" & Reads(o)
    wb.Close False
    Row = s
End Function
'''

TEXTS = COMMON + r'''Private Function Said(o As Object) As String
    Dim s As String
    On Error Resume Next
    Err.Clear: s = "F[" & o.Formula & "]": If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & " C[" & o.Caption & "]": If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & " T[" & o.Text & "]": If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & " W" & o.Width & " H" & o.Height: If Err.Number Then s = s & "E" & Err.Number
    Err.Clear: s = s & " A" & o.AutoSize: If Err.Number Then s = s & "E" & Err.Number
    Said = s
End Function

Private Function Items(ws As Object, ByVal kind As String) As String
    Dim x As Object, s As String
    For Each x In CallByName(ws, kind, VbGet)
        s = s & ";" & x.Name & " " & Said(x)
    Next
    Items = Mid(s, 2)
End Function

Private Function Picked(ws As Object, ByVal kind As String, ByVal fresh As Boolean, ByVal picture As String) As Object
    If Not fresh Then
        Set Picked = CallByName(ws, kind, VbMethod, 1)
    ElseIf kind = "Buttons" Then
        Set Picked = ws.Buttons.Add(400, 300, 60, 30)
    ElseIf kind = "TextBoxes" Then
        Set Picked = ws.TextBoxes.Add(400, 300, 60, 30)
        Picked.Text = "Some words"
    Else
        Set Picked = ws.Pictures.Insert(picture)
    End If
End Function

Public Function Row(ByVal path As String, ByVal saved As String, ByVal picture As String, ByVal kind As String, ByVal fresh As Boolean, ByVal change As String) As String
    Dim wb As Workbook, ws As Object, o As Object, s As String, e As Long, place As Long
    Application.DisplayAlerts = False
    Set wb = Workbooks.Open(path, 0)
    Set ws = wb.Worksheets(1)
    ws.Range("B2").Value = "hello"
    ws.Range("C3").Value = "other"
    If kind = "TextBoxes" And Left(change, 7) = "relink " Then
        ' The text box's link comes from the file: linked, saved and opened again before the change.
        ws.TextBoxes(1).Formula = "=$B$2"
        Set wb = Reopened(wb, saved & ".linked.xlsx")
        Set ws = wb.Worksheets(1)
    End If
    Set o = Picked(ws, kind, fresh, picture)
    place = CallByName(ws, kind, VbGet).Count
    If Not fresh Then place = 1
    s = "SH " & ws.StandardHeight & "|" & Said(o)
    On Error Resume Next
    Select Case change
        Case "Formula = =$B$2": o.Formula = "=$B$2"
        Case "Formula = =B2": o.Formula = "=B2"
        Case "Formula = =$B$2 then B2 bye": o.Formula = "=$B$2": e = Err.Number: ws.Range("B2").Value = "bye"
        Case "Formula = =$B$2 then empty": o.Formula = "=$B$2": e = Err.Number: o.Formula = ""
        Case "relink =$C$3": o.Formula = "=$C$3"
        Case "relink empty": o.Formula = ""
        Case "AutoSize = True": o.AutoSize = True
        Case "collection Formula = =$B$2": CallByName(ws, kind, VbGet).Formula = "=$B$2"
        Case "collection AutoSize = True": CallByName(ws, kind, VbGet).AutoSize = True
    End Select
    If e = 0 Then e = Err.Number
    Err.Clear
    On Error GoTo 0
    s = s & "|E" & e & "|" & Said(o) & "|" & Items(ws, kind)
    Set wb = Reopened(wb, saved)
    Set ws = wb.Worksheets(1)
    s = s & "|" & Said(CallByName(ws, kind, VbMethod, place)) & "|" & Items(ws, kind)
    wb.Close False
    Row = s
End Function
'''

PASTE = COMMON + r'''Public Function Row(ByVal path As String, ByVal saved As String, ByVal clip As String) As String
    Dim wb As Workbook, ws As Object, r As Object, s As String, e As Long
    Application.DisplayAlerts = False
    Set wb = Workbooks.Open(path, 0)
    Set ws = wb.Worksheets(1)
    ws.Range("D4").Value = 1: ws.Range("E5").Value = "two"
    Select Case clip
        Case "given up": ws.Range("D4:E5").Copy: Application.CutCopyMode = False
        Case "cells", "cells linked": ws.Range("D4:E5").Copy
        Case "picture": ws.Pictures(1).CopyPicture
    End Select
    s = "SH " & ws.StandardHeight & "|" & ws.Pictures.Count & "|" & Application.CutCopyMode
    On Error Resume Next
    If clip = "cells linked" Then Set r = ws.Pictures.Paste(Link:=True) Else Set r = ws.Pictures.Paste
    e = Err.Number: Err.Clear
    s = s & "|E" & e & "|" & ws.Pictures.Count & "|" & TypeName(r)
    If Not r Is Nothing Then
        s = s & " " & r.Name & " L" & r.Left & " T" & r.Top & " W" & r.Width & " H" & r.Height
        s = s & " F[" & r.Formula & "]": If Err.Number Then s = s & "E" & Err.Number
        Err.Clear
        s = s & " " & TypeName(ws.Shapes(ws.Shapes.Count)) & " " & ws.Shapes(ws.Shapes.Count).Type
    End If
    On Error GoTo 0
    Application.CutCopyMode = False
    Set wb = Reopened(wb, saved)
    s = s & "|" & wb.Worksheets(1).Pictures.Count
    wb.Close False
    Row = s
End Function
'''

CHANGES = ('none', 'Border.ColorIndex = 3', 'Border.Color = 16711680', 'Border.LineStyle = xlDash', 'Border.Weight = xlThick',
           'Interior.ColorIndex = 6', 'Interior.Color = 255', 'Interior.Pattern = xlGray50', '_Default = 1', 'Let = 1')
TEXT_CASES = (
    *(('Buttons', fresh, change) for fresh in (False, True) for change in (
        'none', 'Formula = =$B$2 then B2 bye', 'Formula = =B2', 'Formula = =$B$2 then empty', 'AutoSize = True')),
    ('Buttons', False, 'collection Formula = =$B$2'), ('Buttons', False, 'collection AutoSize = True'),
    *(('Pictures', fresh, change) for fresh in (False, True) for change in ('none', 'Formula = =$B$2')),
    ('Pictures', False, 'collection Formula = =$B$2'),
    *(('TextBoxes', False, change) for change in ('none', 'relink =$C$3', 'relink empty')),
    *(('TextBoxes', fresh, change) for fresh in (False, True) for change in ('AutoSize = True',)),
    ('TextBoxes', True, 'none'), ('TextBoxes', False, 'collection AutoSize = True'), ('TextBoxes', False, 'collection Formula = =$B$2'),
    ('DrawingObjects', False, 'none'), ('DrawingObjects', False, 'collection AutoSize = True'),
)
CLIPS = ('given up', 'cells', 'cells linked', 'picture')


def control_source(kind: str, binding: str) -> str:
    declared = {'CheckBoxes': 'Excel.CheckBox', 'OptionButtons': 'Excel.OptionButton'}[kind] if binding == 'Typed' else 'Object'
    return CONTROL.replace('{declared}', declared)


def parts(path: Path) -> dict[str, str]:
    """The drawing, VML, control and sheet parts, and the package's names, so a new picture's media and rels show."""
    with zipfile.ZipFile(path) as package:
        found = {name: package.read(name).decode('utf-8', 'replace') for name in package.namelist()
                 if any(key in name for key in ('ctrlProp', 'vmlDrawing', 'drawings/drawing', 'worksheets/sheet', '_rels/drawing'))}
        found['[names]'] = '\n'.join(sorted(name for name in package.namelist() if not name.startswith('customXml')))
        return found


def diffed(base: Path, out: Path) -> dict[str, object]:
    before, after = parts(base), parts(out) if out.exists() else {}
    return {name: changes(before.get(name, ''), text) for name, text in after.items() if before.get(name) != text}


def main() -> None:
    from pyvbaharness import ExcelSession, HarnessConfig

    record: dict[str, object] = {'control_source': CONTROL, 'texts_source': TEXTS, 'paste_source': PASTE}
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as held, ExcelSession(HarnessConfig(lock_wait_s=600.0)) as excel:
        excel.new_document()
        folder = Path(held)
        book = folder / 'in.xlsx'
        picture = folder / 'dot.png'
        picture.write_bytes(tiny_png())

        def run(source: str, args: tuple[object, ...]) -> str:
            ran = excel.run_vba(source, 'Row', args, timeout=90.0, line_numbers=False)
            return str(ran.value) if ran.ok and not ran.dialogs else f'failed {ran.outcome} {ran.dialogs}'

        controls: list[dict[str, object]] = []
        for kind in ('CheckBoxes', 'OptionButtons'):
            for fresh in (False, True):
                for binding in ('Typed', 'Late'):
                    base = folder / f'base_{kind}_{fresh}_{binding}.xlsx'
                    for at, change in enumerate(CHANGES):
                        book.write_bytes(BOOK.read_bytes())
                        out = base if change == 'none' else folder / f'out_{kind}_{fresh}_{binding}_{at}.xlsx'
                        answer = run(control_source(kind, binding), (str(book), str(out), kind, fresh, change))
                        controls.append({'kind': kind, 'fresh': fresh, 'binding': binding, 'change': change, 'excel': answer,
                                         'parts': {} if change == 'none' else diffed(base, out)})
                        print(kind, fresh, binding, change, answer[:160], flush=True)
        record['controls'] = controls
        texts: list[dict[str, object]] = []
        for at, (kind, fresh, change) in enumerate(TEXT_CASES):
            book.write_bytes(BOOK.read_bytes())
            out = folder / f'text_{at}.xlsx'
            answer = run(TEXTS, (str(book), str(out), str(picture), kind, fresh, change))
            texts.append({'kind': kind, 'fresh': fresh, 'change': change, 'excel': answer})
            print(kind, fresh, change, answer[:200], flush=True)
        for one, (kind, fresh, change) in zip(texts, TEXT_CASES, strict=True):
            if change == 'none':
                continue
            matching = [at for at, case in enumerate(TEXT_CASES) if case[0] == kind and case[1] == fresh and case[2] == 'none']
            relinked = change.startswith('relink ')
            if relinked:
                one['parts'] = diffed(folder / f'text_{TEXT_CASES.index((kind, fresh, change))}.xlsx.linked.xlsx',
                                      folder / f'text_{TEXT_CASES.index((kind, fresh, change))}.xlsx')
            elif matching:
                one['parts'] = diffed(folder / f'text_{matching[0]}.xlsx', folder / f'text_{TEXT_CASES.index((kind, fresh, change))}.xlsx')
        record['texts'] = texts
        pastes: list[dict[str, object]] = []
        base = folder / 'paste_base.xlsx'
        book.write_bytes(BOOK.read_bytes())
        excel.run_vba(COMMON + 'Public Function Row(ByVal path As String, ByVal saved As String) As String\n    Dim wb As Workbook\n'
                      '    Set wb = Workbooks.Open(path, 0)\n    wb.Worksheets(1).Range("D4").Value = 1: wb.Worksheets(1).Range("E5").Value = "two"\n'
                      '    Set wb = Reopened(wb, saved)\n    wb.Close False\n    Row = "ok"\nEnd Function\n', 'Row', (str(book), str(base)),
                      timeout=90.0, line_numbers=False)
        for at, clip in enumerate(CLIPS):
            book.write_bytes(BOOK.read_bytes())
            out = folder / f'paste_{at}.xlsx'
            answer = run(PASTE, (str(book), str(out), clip))
            pastes.append({'clip': clip, 'excel': answer, 'parts': diffed(base, out)})
            print('paste', clip, answer, flush=True)
        record['pastes'] = pastes
    OUT.write_text(json.dumps({'measured_at': datetime.now(timezone.utc).isoformat(), **record}, indent=1) + '\n', encoding='utf-8')
    print('wrote', OUT.name, flush=True)


if __name__ == '__main__':
    main()
