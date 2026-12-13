"""Tests for Wave 2 legacy drawing & chart-collection members:
Copy, Cut, CopyPicture on OldObject (11 classes), OldControls (12 classes),
and ChartObjects; and _Default on DropDown and ListBox.
"""
from __future__ import annotations

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError


def _run(code: str) -> object:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(code, name="Wave2")
    return app.run("Wave2.Go")


@pytest.mark.parametrize("method_name", ["Copy", "Cut"])
def test_old_object_copy_and_cut_report_gap(method_name: str) -> None:
    code = f"""
    Public Function Go() As String
        Dim ws As Worksheet, b As Button
        Set ws = ActiveSheet
        Set b = ws.Buttons.Add(10, 10, 60, 25)
        b.{method_name}
        Go = "ok"
    End Function
    """
    with pytest.raises(VBAUnsupportedError):
        _run(code)


@pytest.mark.parametrize("method_name", ["Copy", "Cut"])
def test_old_controls_copy_and_cut_report_gap(method_name: str) -> None:
    code = f"""
    Public Function Go() As String
        Dim ws As Worksheet
        Set ws = ActiveSheet
        ws.Buttons.Add 10, 10, 60, 25
        ws.Buttons.{method_name}
        Go = "ok"
    End Function
    """
    with pytest.raises(VBAUnsupportedError):
        _run(code)


def test_old_object_and_collection_copypicture_registered() -> None:
    code = """
    Public Function Go() As String
        Dim ws As Worksheet, r As Rectangle
        Set ws = ActiveSheet
        Set r = ws.Rectangles.Add(10, 10, 80, 40)
        r.CopyPicture
        Go = "ok"
    End Function
    """
    with pytest.raises(VBAUnsupportedError):
        _run(code)


def test_chartobjects_single_copy_and_cut() -> None:
    code = """
    Public Function Go() As String
        Dim ws As Worksheet
        Set ws = ActiveSheet
        ws.ChartObjects.Add 10, 10, 200, 150
        ws.ChartObjects.Copy
        ws.ChartObjects.Cut
        Go = CStr(ws.ChartObjects.Count)
    End Function
    """
    assert _run(code) == "0"


def test_dropdown_and_listbox_default_aliases_value() -> None:
    code = """
    Public Function Go() As String
        Dim ws As Worksheet, dd As DropDown, lb As ListBox
        Set ws = ActiveSheet
        Set dd = ws.DropDowns.Add(10, 10, 80, 20)
        dd.AddItem "A"
        dd.AddItem "B"
        dd.[_Default] = 2
        Set lb = ws.ListBoxes.Add(10, 40, 80, 50)
        lb.AddItem "X"
        lb.AddItem "Y"
        lb.[_Default] = 1
        Go = dd.[_Default] & "|" & dd.Value & "|" & lb.[_Default] & "|" & lb.Value
    End Function
    """
    assert _run(code) == "2|2|1|1"
