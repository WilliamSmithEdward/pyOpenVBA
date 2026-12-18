"""Regression tests for 4-host binary VBA writer and header-parsing fixes."""

from __future__ import annotations

import shutil
from pathlib import Path

from pyopenvba import ExcelFile, PowerPointFile
from pyopenvba.access import AccessDatabase
from pyopenvba.access._storage import add_to_dir_data, dir_data_entries, remove_from_dir_data, rename_dir_data
from pyopenvba.access._vba import (
    MODULEPRIVATE,
    dir_block,
    project_wm_entry,
    records,
    remove_from_dir,
    remove_from_project,
    remove_from_project_wm,
    rename_attribute,
    rename_in_dir,
    rename_project,
    rename_project_wm,
)
from pyopenvba.vba import (
    VBAModuleKind,
    decompress,
    normalize_class_source,
    serialize_dir_modules_section,
    serialize_project_stream,
    split_attribute_header,
)

ACCESS_TEMPLATE = Path(__file__).parent / "fixtures" / "access_compiled_blank.accdb"


def test_dir_stream_terminator_is_exact_6_bytes(tmp_path: Path) -> None:
    """[MS-OVBA] 2.3.4.2.3.1: dir terminator is 0x0010 + u32(0) (6 bytes, no extra zeros)."""
    path = tmp_path / "term.xlsm"
    file = ExcelFile.create_new(path)
    section = serialize_dir_modules_section(file.vba_project())
    assert section.endswith(b"\x2b\x00\x00\x00\x00\x00\x10\x00\x00\x00\x00\x00")
    assert not section.endswith(b"\x10\x00\x00\x00\x00\x00\x00\x00\x00\x00")


def test_serialize_project_stream_anchors_after_id_when_no_declarations() -> None:
    """Empty VBA projects (e.g. PowerPoint) anchor new declarations right after ID=."""
    raw = (
        'ID="{11111111-2222-3333-4444-555555555555}"\r\n'
        'Name="VBAProject"\r\n'
        'HelpContextID="0"\r\n'
        'VersionCompatible32="393222000"\r\n'
        'CMG="00"\r\n'
        'DPB="00"\r\n'
        'GC="00"\r\n'
        "\r\n"
        "[Workspace]\r\n"
    ).encode("cp1252")
    out = serialize_project_stream(
        raw,
        {},
        add_modules=[("ModA", "Module"), ("ClsB", "Class")],
    ).decode("cp1252")
    lines = out.splitlines()
    id_idx = lines.index('ID="{11111111-2222-3333-4444-555555555555}"')
    assert lines[id_idx + 1] == "Module=ModA"
    assert lines[id_idx + 2] == "Class=ClsB"
    assert lines[id_idx + 3] == 'Name="VBAProject"'


def test_cfb_moduleprivate_synced_with_vb_exposed_and_heals_polluted_header(tmp_path: Path) -> None:
    """0x0028 MODULEPRIVATE tracks Attribute VB_Exposed across add_module and set_module."""
    path = tmp_path / "exposed.xlsm"
    file = ExcelFile.create_new(path)
    proj = file.vba_project()

    # Default class module has VB_Exposed = False -> is_private = True (0x0028 emitted).
    m_priv = proj.add_module("PrivClass", "Option Explicit\r\n", kind=VBAModuleKind.other)
    assert m_priv.is_private is True

    # Exposed class module has VB_Exposed = True -> is_private = False (no 0x0028).
    exposed_src = (
        'VERSION 1.0 CLASS\r\n'
        'BEGIN\r\n'
        "  MultiUse = -1  'True\r\n"
        'END\r\n'
        'Attribute VB_Name = "PubClass"\r\n'
        'Attribute VB_GlobalNameSpace = False\r\n'
        'Attribute VB_Creatable = False\r\n'
        'Attribute VB_PredeclaredId = False\r\n'
        'Attribute VB_Exposed = True\r\n'
        'Option Explicit\r\n'
    )
    m_pub = proj.add_module("PubClass", exposed_src, kind=VBAModuleKind.other)
    assert m_pub.is_private is False
    file.save(path)

    # Reopen and verify persisted 0x0028 flags.
    with ExcelFile(path) as reopened:
        by_name = {m.name: m for m in reopened.vba_project().modules}
        assert by_name["PrivClass"].is_private is True
        assert by_name["PubClass"].is_private is False

        # Flip PrivClass VB_Exposed False -> True via set_module.
        flipped = by_name["PrivClass"].source.replace("Attribute VB_Exposed = False", "Attribute VB_Exposed = True")
        reopened.set_module("PrivClass", flipped)
        assert by_name["PrivClass"].is_private is False
        assert reopened.vba_project().dir_structure_dirty is True

        # Simulate a polluted binary class header and verify bare-body set_module heals it.
        by_name["PubClass"].attribute_header = (
            "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n"
            + by_name["PubClass"].attribute_header
        )
        reopened.set_module("PubClass", "Option Explicit\r\nPublic X As Long\r\n")
        assert not by_name["PubClass"].source.startswith("VERSION ")
        assert "Attribute VB_Base = " in by_name["PubClass"].attribute_header
        reopened.save(path)

    with ExcelFile(path) as final:
        by_name = {m.name: m for m in final.vba_project().modules}
        assert by_name["PrivClass"].is_private is False
        assert not by_name["PubClass"].source.startswith("VERSION ")


def test_access_dir_block_emits_moduleprivate_for_classes(tmp_path: Path) -> None:
    """Access class dir_block emits 0x0028 MODULEPRIVATE by default; standard modules do not."""
    cls_block = dir_block("Widget", "Widget", b"\xff\xff", "class", "cp1252")
    mod_block = dir_block("Helpers", "Helpers", b"\xff\xff", "module", "cp1252")
    pub_block = dir_block("PubWidget", "PubWidget", b"\xff\xff", "class", "cp1252", private=False)

    assert MODULEPRIVATE in {ident for _, ident, _, _ in records(cls_block)}
    assert MODULEPRIVATE not in {ident for _, ident, _, _ in records(mod_block)}
    assert MODULEPRIVATE not in {ident for _, ident, _, _ in records(pub_block)}

    target = tmp_path / "cls_private.accdb"
    shutil.copyfile(ACCESS_TEMPLATE, target)
    db = AccessDatabase(target)
    db.create_module("Widget", "Option Compare Database", kind="class")
    db.save()

    dir_row = next(
        row["Lv"]
        for row in AccessDatabase(target).table("MSysAccessStorage").rows()
        if str(row["Name"]) == "dir" and isinstance(row["Lv"], bytes)
    )
    dir_raw = decompress(dir_row)
    assert MODULEPRIVATE in {ident for _, ident, _, _ in records(dir_raw)}


def test_access_helpers_match_case_insensitively() -> None:
    """Access dir, PROJECTwm, PROJECT, attribute, and DirData helpers match case-insensitively."""
    # 1. dir stream remove & rename
    stream = (
        b"\x0f\x00\x02\x00\x00\x00\x01\x00"
        + dir_block("Basket", "Stream0", b"\xff\xff", "class", "cp1252")
        + b"\x10\x00\x00\x00\x00\x00"
    )
    renamed = rename_in_dir(stream, "basket", "Cart")
    assert b"Cart" in renamed and b"Basket" not in renamed
    removed = remove_from_dir(stream, "BASKET")
    assert b"Basket" not in removed

    # 2. attribute rename
    attr = rename_attribute('Attribute VB_Name = "Basket"\r\nOption Explicit\r\n', "basket", "Cart")
    assert attr.startswith('Attribute VB_Name = "Cart"\r\n')

    # 3. PROJECTwm remove & rename
    wm = project_wm_entry("Basket", "cp1252") + project_wm_entry("Other", "cp1252") + b"\x00\x00"
    wm_renamed = rename_project_wm(wm, "basket", "Cart", "cp1252")
    assert project_wm_entry("Cart", "cp1252") in wm_renamed
    assert project_wm_entry("Basket", "cp1252") not in wm_renamed
    wm_removed = remove_from_project_wm(wm, "BASKET", "cp1252")
    assert project_wm_entry("Basket", "cp1252") not in wm_removed
    assert project_wm_entry("Other", "cp1252") in wm_removed

    # 4. PROJECT remove & rename
    proj = (
        'ID="{00000000-0000-0000-0000-000000000000}"\r\n'
        "Class=Basket\r\n"
        "DocClass=Form_Orders/&H00000000\r\n"
        "[Workspace]\r\n"
        "Basket=0, 0, 100, 100, \r\n"
        "Form_Orders=0, 0, 100, 100, \r\n"
    )
    proj_renamed = rename_project(proj, "basket", "Cart")
    assert "Class=Cart\r\n" in proj_renamed
    assert "Cart=0, 0, 100, 100, \r\n" in proj_renamed
    assert "Basket" not in proj_renamed
    proj_removed = remove_from_project(proj, "BASKET")
    assert "Basket" not in proj_removed
    assert "Form_Orders" in proj_removed

    # 5. DirData remove & rename
    empty_dd = b"\x00" * 12
    dd = add_to_dir_data(empty_dd, "Basket", "0")
    dd_renamed = rename_dir_data(dd, "basket", "Cart")
    assert dict(dir_data_entries(dd_renamed)) == {"Cart": "0"}
    dd_removed = remove_from_dir_data(dd, "BASKET")
    assert dir_data_entries(dd_removed) == []


def test_split_and_normalize_handle_object_lines_and_mixed_case_begin_end() -> None:
    """VERSION preambles with Object = lines and Begin/End casing parse and strip cleanly."""
    src = (
        "VERSION 5.00\r\n"
        'Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"\r\n'
        "Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 \r\n"
        "   Caption         =   \"UserForm1\"\r\n"
        "   Begin MSForms.CommandButton CommandButton1 \r\n"
        "      Caption         =   \"OK\"\r\n"
        "   End\r\n"
        "End\r\n"
        'Attribute VB_Name = "UserForm1"\r\n'
        "Attribute VB_GlobalNameSpace = False\r\n"
        "Option Explicit\r\n"
    )
    header, body = split_attribute_header(src)
    assert header.startswith("VERSION 5.00\r\n")
    assert 'Attribute VB_Name = "UserForm1"\r\n' in header
    assert body == "Option Explicit\r\n"

    normalized = normalize_class_source(src)
    assert not normalized.startswith("VERSION ")
    assert normalized.startswith('Attribute VB_Name = "UserForm1"\r\n')
    assert "Attribute VB_Base = " in normalized
    assert normalized.endswith("Option Explicit\r\n")


def test_powerpoint_add_module_into_empty_project(tmp_path: Path) -> None:
    """PowerPointFile.create_new -> add_module anchors cleanly and round-trips."""
    path = tmp_path / "empty_ppt.pptm"
    prs = PowerPointFile.create_new(path)
    prs.vba_project().add_module("SlideHelper", "Option Explicit\r\nPublic Sub Run()\r\nEnd Sub\r\n")
    prs.save(path)
    with PowerPointFile(path) as reopened:
        assert "SlideHelper" in reopened.module_names()
        assert "Public Sub Run()" in reopened.get_module("SlideHelper")
