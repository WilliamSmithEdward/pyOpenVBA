"""The rows side of Excel's whole-sheet format rule (issue #661): a format set on more than half the sheet's rows, down to
its last row and short of row 1, on whole rows or on a block of columns. Each case sets up a new sheet, makes one format
change, reads the format back at cells, rows and columns with UsedRange, saves as .xlsx and reads the same after reopening.
Beside the reads the saved sheet is summarised: its column ranges, row records and cells, each with what its style sets.

    python scripts/measure_rows_side.py live [N [FILE]] up to N more of Excel's answers, under live.lock
    python scripts/measure_rows_side.py score [N [ONLY [FILE]]]  the model against a fixture, N differences printed;
                                                   ONLY keeps cases naming it, -ONLY drops them

The fixture is tests/fixtures/rows_side.json unless FILE names another (a held-out round).
"""
from __future__ import annotations

import json
import os
import re
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
FIXTURE = ROOT / "tests" / "fixtures" / "rows_side.json"
BLOCKS = ROOT / "tests" / "fixtures" / "rows_side_blocks.json"
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _shared_git() -> Path:
    """The repository's git folder, which a worktree's .git file points into."""
    git = ROOT / ".git"
    if git.is_file():
        return Path(git.read_text(encoding="utf-8").split(":", 1)[1].strip()).parents[1]
    return git


LOCK = _shared_git() / "excel-coordination" / "live.lock"

SETUPS = {
    "empty": [],
    "header": ['ws.Range("A1").Value = "h"'],
    "cells": ['ws.Range("A1").Value = "h"', "ws.Range(\"B1\").Font.Bold = True", 'ws.Range("C3").Value = 5'],
    "row above": ["ws.Rows(1).Interior.Color = 65535"],
    "column": ["ws.Columns(2).Font.Italic = True"],
    "row inside": ['ws.Range("A1").Value = "h"', "ws.Rows(3).Font.Size = 14"],
    "far cells": ['ws.Range("XFD1").Value = 1', 'ws.Range("A1048576").Value = 1'],
}
TARGETS = ['ws.Rows("2:1048576")', 'ws.Rows("3:1048576")', 'ws.Rows("524288:1048576")', 'ws.Rows("524289:1048576")',
           'ws.Range("A2:C1048576")', 'ws.Range("B2:B1048576")', 'ws.Range("B3:D1048576")']
# Each format: the statement's tail, and what is read back.
FORMATS = {
    "fill": ("Interior.Color = 255", "Interior.Color"),
    "bold": ("Font.Bold = True", "Font.Bold"),
    "number": ('NumberFormat = "0.00"', "NumberFormat"),
    "centre": ("HorizontalAlignment = xlCenter", "HorizontalAlignment"),
    "unlocked": ("Locked = False", "Locked"),
    "indent": ("IndentLevel = 1", "IndentLevel"),
    "turned": ("Orientation = 45", "Orientation"),
    "shrink": ("ShrinkToFit = True", "ShrinkToFit"),
    "hidden": ("FormulaHidden = True", "FormulaHidden"),
    "top edge": ("Borders(xlEdgeTop).LineStyle = xlContinuous", "Borders(xlEdgeTop).LineStyle"),
    "inside": ("Borders(xlInsideHorizontal).LineStyle = xlContinuous", "Borders(xlInsideHorizontal).LineStyle"),
}
PLACES = ['ws.Range("A1")', 'ws.Range("B1")', 'ws.Range("A2")', 'ws.Range("B2")', 'ws.Range("D1")', 'ws.Range("D2")',
          'ws.Range("E3")', 'ws.Range("XFD1")', 'ws.Range("XFD2")', 'ws.Range("A1048576")', "ws.Rows(1)", "ws.Rows(2)",
          "ws.Columns(1)", "ws.Columns(5)"]


#: For a block of columns, where one cell stands decides whether Excel gives the rows above back as row records or as
#: cells: one value, or one format with no value, at each place in turn (tests/fixtures/rows_side_blocks.json).
BLOCK_PLACES = ["B1", "A1", "C1", "E1", "XFD1", "B2", "B5", "A5", "E5", "B1048576", "A1048576", "E1048576", "A2", "C3"]
BLOCK_TARGETS = ['ws.Range("B2:B1048576")', 'ws.Range("B3:D1048576")', 'ws.Range("A2:C1048576")', 'ws.Range("C2:C1048576")']
for _place in BLOCK_PLACES:
    SETUPS[f"value {_place}"] = [f'ws.Range("{_place}").Value = 1']
    SETUPS[f"bold {_place}"] = [f'ws.Range("{_place}").Font.Bold = True']
#: Two values at once, for the case where each alone gives row records and both together give cells.
PAIRS = [("XFD1", "A1048576"), ("XFD1", "B1048576"), ("XFD1", "E1048576"), ("A1", "A1048576"), ("E1", "E1048576"),
         ("A1", "XFD1"), ("XFD1", "XFD1048576"), ("E1", "A1048576"), ("XFD2", "A1048576"), ("A1048576", "XFD1048576")]
for _first, _second in PAIRS:
    SETUPS[f"pair {_first} {_second}"] = [f'ws.Range("{_first}").Value = 1', f'ws.Range("{_second}").Value = 1']
SETUPS["row 5"] = ["ws.Rows(5).Font.Italic = True"]
SETUPS["row 1048576"] = ["ws.Rows(1048576).Font.Italic = True"]
BASE_SETUPS = ["empty", "header", "cells", "row above", "column", "row inside", "far cells"]


def cases() -> list[dict[str, str]]:
    return [{"setup": setup, "target": target, "format": name}
            for setup in BASE_SETUPS for target in TARGETS for name in FORMATS]


def block_cases() -> list[dict[str, str]]:
    return [{"setup": setup, "target": target, "format": "fill"}
            for setup in SETUPS if setup not in BASE_SETUPS and not setup.startswith("pair") for target in BLOCK_TARGETS]


def _cases_for(file: Path) -> list[dict[str, str]]:
    """The cases a fixture holds, by its name: rows_side_blocks.json, rows_side_pairs.json, or the main matrix."""
    if "pairs" in file.name:
        return pair_cases()
    return block_cases() if "blocks" in file.name else cases()


def pair_cases() -> list[dict[str, str]]:
    return [{"setup": setup, "target": target, "format": "fill"}
            for setup in SETUPS if setup.startswith("pair") for target in BLOCK_TARGETS]


#: Held-out rounds: every format kind of the checklist rows this rule reaches, bar borders, each as statement and read.
ROUND_FORMATS = [
    ("Interior.Color = {colour}", "Interior.Color"), ("Interior.Pattern = xlGray16", "Interior.Pattern"),
    ("Interior.ThemeColor = 5", "Interior.ThemeColor"), ("AddIndent = True", "AddIndent"),
    ("FormulaHidden = True", "FormulaHidden"), ("HorizontalAlignment = xlRight", "HorizontalAlignment"),
    ("VerticalAlignment = xlTop", "VerticalAlignment"), ("IndentLevel = 2", "IndentLevel"), ("Locked = False", "Locked"),
    ("Orientation = xlUpward", "Orientation"), ("ShrinkToFit = True", "ShrinkToFit"), ("WrapText = True", "WrapText"),
    ('NumberFormat = "0%"', "NumberFormat"), ("Font.Italic = True", "Font.Italic"),
]
_LETTERS = "ABCDEFGH"


def round_cases(seed: int, count: int) -> list[dict[str, Any]]:
    """Seeded cases none of the measured ones repeat: a few cells, row formats and column formats about a random top,
    then one format down to the last row on whole rows or a block, read at random places."""
    import random

    r = random.Random(seed)
    found: list[dict[str, Any]] = []
    for _ in range(count):
        top = r.randint(2, 12)
        if r.random() < 0.3:
            target, left, right = f'ws.Rows("{top}:1048576")', 1, 8
        else:
            left = r.randint(1, 6)
            right = min(8, left + r.choice([0, 0, 1, 2, 4]))
            if r.random() < 0.1:
                right = 26
            name = (lambda n: _LETTERS[n - 1] if n <= 8 else "Z")
            target = f'ws.Range("{name(left)}{top}:{name(right)}1048576")'
        setup: list[str] = []
        for _ in range(r.randint(0, 4)):
            row = r.choice([1, max(1, top - 1), top, top + r.randint(0, 5), 1048576, r.randint(1, 15)])
            column = r.choice(_LETTERS + "X")
            place = f"{column if column != 'X' else 'XFD'}{row}"
            setup.append(r.choice([f'ws.Range("{place}").Value = {r.randint(1, 99)}', f'ws.Range("{place}").Font.Bold = True',
                                   f"ws.Rows({row}).Font.Italic = True", f'ws.Columns("{r.choice(_LETTERS)}").Font.Bold = True',
                                   f'ws.Range("{place}").Interior.Color = 65535']))
        statement, read = r.choice(ROUND_FORMATS)
        statement = statement.replace("{colour}", str(r.choice([255, 5287936, 15773696, 49407])))
        places = [f'ws.Range("{r.choice(_LETTERS)}{r.choice([1, 2, top - 1, top, top + 1, 20, 1048576])}")'
                  for _ in range(6)] + [f"ws.Rows({r.randint(1, top)})", f'ws.Columns("{r.choice(_LETTERS)}")']
        found.append({"setup": "round", "setup_lines": setup, "target": target, "format": read,
                      "statement": statement, "read": read, "places": places})
    return found


def case_source(case: dict[str, Any]) -> str:
    statement, read = (case["statement"], case["read"]) if "statement" in case else FORMATS[case["format"]]
    reads = " & \"|\" & ".join(f"Shown({place}.{read})" for place in case.get("places", PLACES))
    reads = f's = s & {reads} & "|" & ws.UsedRange.Address'
    lines = ["Private Function Shown(ByVal v As Variant) As String",
             "If IsNull(v) Then Shown = \"Null\" Else Shown = CStr(v)", "End Function", "",
             "Public Function Probe(ByVal path As String) As String", "Dim wb, ws As Worksheet, s",
             "Application.DisplayAlerts = False", "On Error Resume Next",
             "Set wb = Workbooks.Add(xlWBATWorksheet): Set ws = wb.Worksheets(1)", 's = ""']
    lines += case["setup_lines"] if "setup_lines" in case else SETUPS[case["setup"]]
    lines += [f"{case['target']}.{statement}", 's = s & Err.Number & ";": Err.Clear', reads,
              's = s & ";" & Err.Number & ";": Err.Clear', "wb.SaveAs path, 51", "wb.Close False",
              "Set wb = Workbooks.Open(path): Set ws = wb.Worksheets(1)", reads, 's = s & ";" & Err.Number',
              "wb.Close False", "Probe = s", "End Function", ""]
    return "\n".join(lines)


# --- the saved file -------------------------------------------------------------------------------------------------


def _attrs(node: ET.Element | None, skip: tuple[str, ...] = ()) -> str:
    if node is None:
        return ""
    return ",".join(f"{key}={value}" for key, value in sorted(node.attrib.items()) if key not in skip)


def _side(node: ET.Element | None) -> str:
    if node is None or not node.get("style"):
        return ""
    colour = node.find("m:color", NS)
    return node.get("style", "") + ("/" + _attrs(colour) if colour is not None else "")


def _styles(book: zipfile.ZipFile) -> list[str]:
    """Each cell format as what it sets that the first one does not, its font, fill, border, number format, alignment
    and protection resolved."""
    root = ET.fromstring(book.read("xl/styles.xml"))
    formats = {node.get("numFmtId"): node.get("formatCode") for node in root.iterfind("m:numFmts/m:numFmt", NS)}
    fonts = [ET.tostring(node).decode() for node in root.iterfind("m:fonts/m:font", NS)]
    fonts = [re.sub(r' xmlns(:\w+)?="[^"]*"|ns\d+:|<font>|</font>| />', "", font) for font in fonts]
    fills = [_attrs(node.find("m:patternFill", NS)) + ";" + _attrs(node.find("m:patternFill/m:fgColor", NS))
             for node in root.iterfind("m:fills/m:fill", NS)]
    borders = []
    for node in root.iterfind("m:borders/m:border", NS):
        sides = [f"{name}:{_side(node.find('m:' + name, NS))}" for name in ("left", "right", "top", "bottom", "diagonal")]
        borders.append(" ".join(side for side in sides if not side.endswith(":")))
    described: list[dict[str, str]] = []
    for xf in root.iterfind("m:cellXfs/m:xf", NS):
        number = xf.get("numFmtId", "0")
        described.append({
            "font": fonts[int(xf.get("fontId", "0"))], "fill": fills[int(xf.get("fillId", "0"))],
            "border": borders[int(xf.get("borderId", "0"))], "number": formats.get(number, number),
            "alignment": _attrs(xf.find("m:alignment", NS)), "protection": _attrs(xf.find("m:protection", NS))})
    first = described[0]
    return [" ".join(f"{key}[{value}]" for key, value in one.items() if value != first[key]) or "plain" for one in described]


def summary(path: str) -> str:
    """The saved sheet: column ranges with their styles, row records run together where alike, and cells."""
    with zipfile.ZipFile(path) as book:
        styles = _styles(book)
        root = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
    parts: list[str] = []
    dimension = root.find("m:dimension", NS)
    parts.append("dim " + (dimension.get("ref", "") if dimension is not None else ""))
    for col in root.iterfind("m:cols/m:col", NS):
        extra = ",".join(f"{key}={col.get(key)}" for key in ("hidden", "customWidth") if col.get(key))
        parts.append(f"col {col.get('min')}-{col.get('max')} {styles[int(col.get('style', '0'))]} {extra}".rstrip())
    runs: list[list[Any]] = []
    for row in root.iterfind("m:sheetData/m:row", NS):
        number = int(row.get("r", "0"))
        style = styles[int(row.get("s", "0"))] if row.get("customFormat") == "1" else "-"
        height = row.get("ht", "") if row.get("customHeight") == "1" else ""
        cells = [f"{cell.get('r')}:{styles[int(cell.get('s', '0'))]}" for cell in row.iterfind("m:c", NS)]
        key = (style, height)
        if not cells and runs and runs[-1][2] == key and not runs[-1][3] and runs[-1][1] == number - 1:
            runs[-1][1] = number
            continue
        runs.append([number, number, key, cells])
    for start, end, (style, height), cells in runs:
        span = str(start) if start == end else f"{start}-{end}"
        parts.append(f"row {span} {style}" + (f" ht={height}" if height else "") + ("" if not cells else " " + " ".join(cells)))
    return runs_together("\n".join(parts))


_ROW_LINE = re.compile(r"row (\d+) (.*)")


def runs_together(text: str) -> str:
    """Run together consecutive one-row lines that differ only by their row number, the row written {row} in their cells:
    "row 2-6 - A{row}:plain". Half a million crossing cells otherwise take a line each. Nothing is lost."""
    out: list[str] = []
    run: list[Any] = []  # [first, last, pattern]

    def flush() -> None:
        if run:
            first, last, pattern = run
            out.append(f"row {first} " + pattern.replace("{row}", str(first)) if first == last
                       else f"row {first}-{last} {pattern}")
            run.clear()

    for line in text.split("\n"):
        found = _ROW_LINE.fullmatch(line)
        if found is None:
            flush()
            out.append(line)
            continue
        number, rest = int(found.group(1)), found.group(2)
        pattern = re.sub(rf"(?<=[A-Z]){number}(?=:)", "{row}", rest)
        if run and run[1] == number - 1 and run[2] == pattern:
            run[1] = number
            continue
        flush()
        run.extend([number, number, pattern])
    flush()
    return "\n".join(out)


# --- running --------------------------------------------------------------------------------------------------------


def model(case: dict[str, str], path: str) -> dict[str, str]:
    from pyopenvba.apps.excel import ExcelApplication
    from pyopenvba.exceptions import VBAUnsupportedError

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(case_source(case), name="M")
    try:
        answer = str(app.run("M.Probe", path))
    except VBAUnsupportedError as exc:
        return {"answer": f"REFUSED {exc}", "file": ""}
    return {"answer": answer, "file": summary(path)}


def _standard_height(excel: Any) -> str:
    """A new sheet's StandardHeight, which reads the display: 15 at 96 DPI, 14.5 at 144."""
    source = ("Public Function Height() As String\nDim wb: Set wb = Workbooks.Add(xlWBATWorksheet)\n"
              "Height = CStr(wb.Worksheets(1).StandardHeight)\nwb.Close False\nEnd Function\n")
    answer = excel.run_vba(source, "Height", (), timeout=60.0, line_numbers=False)
    return str(answer.value) if answer.ok else "no answer"


def _lock() -> None:
    """Take the live lock, one Excel at a time, and say who holds it in its owner file."""
    while True:
        try:
            os.mkdir(LOCK)
            break
        except FileExistsError:
            time.sleep(5)
    (LOCK / "owner").write_text(f"{time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime())} measure_rows_side {os.getpid()}\n",
                                encoding="utf-8")


def _unlock() -> None:
    """Give back the lock this run took, and only that one."""
    owner = LOCK / "owner"
    if owner.exists() and f"measure_rows_side {os.getpid()}" in owner.read_text(encoding="utf-8"):
        owner.unlink()
        os.rmdir(LOCK)


def _load(file: Path, all_cases: list[dict[str, str]]) -> dict[str, Any]:
    if file.exists():
        return json.loads(file.read_text(encoding="utf-8"))
    return {"about": __doc__.split("\n\n")[0].replace("\n", " "), "cases": all_cases}


def _save(file: Path, record: dict[str, Any]) -> None:
    file.write_text(json.dumps(record, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")


def live(file: Path, limit: int) -> None:
    """Measure up to limit cases not yet measured, keeping each batch as it is done."""
    from pyvbaharness import ExcelSession, HarnessConfig

    record = _load(file, _cases_for(file))
    folder = Path(tempfile.mkdtemp(prefix="rows_side_"))
    todo = [at for at, case in enumerate(record["cases"]) if "excel" not in case][:limit]
    while todo:
        _lock()
        try:
            with ExcelSession(HarnessConfig(lock_wait_s=600.0, exclusive=False)) as excel:
                excel.new_document()
                height = _standard_height(excel)
                measured: dict[int, dict[str, str]] = {}
                for at in list(todo)[:30]:
                    path = str(folder / f"{at}.xlsx")
                    answer = excel.run_vba(case_source(record["cases"][at]), "Probe", (path,), timeout=120.0,
                                           line_numbers=False)
                    text = str(answer.value) if answer.ok else f"no answer {answer.outcome}"
                    measured[at] = {"answer": text, "file": summary(path) if answer.ok and os.path.exists(path) else ""}
                if _standard_height(excel) != height:
                    raise SystemExit("StandardHeight moved during the run: its answers are not kept")
                for at, found in measured.items():
                    record["cases"][at]["excel"] = found
                    record["cases"][at]["standard_height"] = height
                    todo.remove(at)
        except SystemExit:
            raise
        except Exception as failure:  # noqa: BLE001 - a case that ends Excel is recorded, and the rest go on
            record["cases"][todo[0]]["excel"] = {"answer": f"no answer, Excel ended: {str(failure)[:80]}", "file": ""}
            todo.pop(0)
        finally:
            _unlock()
        _save(file, record)
        print(len(record["cases"]) - len(todo), "of", len(record["cases"]), flush=True)


def score(file: Path, show: int, only: str = "") -> None:
    """The model against a fixture's cases whose setup, target and format all hold `only` somewhere ("" for all), or,
    with `only` starting "-", against those that do not."""
    record = _load(file, _cases_for(file))
    folder = Path(tempfile.mkdtemp(prefix="rows_side_model_"))
    wrong = refused = 0
    for at, case in enumerate(record["cases"]):
        if "excel" not in case:
            continue
        text = f"{case['setup']}|{case['target']}|{case['format']}"
        if only and ((only[1:] in text) if only.startswith("-") else (only not in text)):
            continue
        # A held-out round is scored on the answers predicted before Excel answered.
        found = case["model"] if "model" in case else model(case, str(folder / f"{at}.xlsx"))
        # Predictions written before the summaries ran rows together are compared run together.
        found = {**found, "file": runs_together(found["file"])}
        if found["answer"].startswith("REFUSED"):
            refused += 1
            continue
        if found != case["excel"]:
            wrong += 1
            if wrong <= show:
                print("==", at, case.get("setup_lines", case["setup"]), "|", case["target"], "|",
                      case.get("statement", case["format"]))
                print("  E", case["excel"]["answer"])
                print("  M", found["answer"])
                if found["file"] != case["excel"]["file"]:
                    print("  E file:\n    " + case["excel"]["file"].replace("\n", "\n    "))
                    print("  M file:\n    " + found["file"].replace("\n", "\n    "))
    print("cases", len(record["cases"]), "wrong", wrong, "refused", refused)


def predict(seed: int, count: int) -> None:
    """A held-out round: the model's answers and their digest, written down before Excel answers."""
    import hashlib

    file = ROOT / "tests" / "fixtures" / f"rows_side_round_{seed}.json"
    if file.exists():
        raise SystemExit(f"{file.name} exists: a round is predicted once")
    folder = Path(tempfile.mkdtemp(prefix="rows_side_round_"))
    found = round_cases(seed, count)
    for at, case in enumerate(found):
        case["model"] = model(case, str(folder / f"{at}.xlsx"))
    digest = hashlib.sha256(json.dumps([case["model"] for case in found]).encode()).hexdigest()[:16]
    _save(file, {"about": f"Held-out round {seed} for the rows side: the model's answers (digest {digest}) were written "
                          "before Excel's.", "digest": digest, "cases": found})
    print(file.name, len(found), "digest", digest, "refused",
          sum(case["model"]["answer"].startswith("REFUSED") for case in found))


def main() -> None:
    step = sys.argv[1]
    if step == "predict":
        predict(int(sys.argv[2]), int(sys.argv[3]) if len(sys.argv) > 3 else 50)
        return
    if step == "live":
        live(Path(sys.argv[3]) if len(sys.argv) > 3 else FIXTURE, int(sys.argv[2]) if len(sys.argv) > 2 else 10**6)
    elif step == "score":
        file = Path(sys.argv[4]) if len(sys.argv) > 4 else FIXTURE
        score(file, int(sys.argv[2]) if len(sys.argv) > 2 else 5, sys.argv[3] if len(sys.argv) > 3 else "")


if __name__ == "__main__":
    main()
