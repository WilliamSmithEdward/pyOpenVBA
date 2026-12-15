"""Shared reference edits across file containers, including reference-only saves."""
from pathlib import Path

import pytest

from pyopenvba import ExcelFile, WordFile, PowerPointFile
from pyopenvba.access import AccessDatabase
from pyopenvba._references import ReferenceManager, reference_spans
from pyopenvba.exceptions import VBAProjectError


@pytest.mark.parametrize("kind,suffix,library", [
    (ExcelFile, ".xlsm", "Word"), (WordFile, ".docm", "Excel"),
    (PowerPointFile, ".pptm", "Excel"), (AccessDatabase, ".accdb", "Excel"),
])
def test_shared_reference_surface(kind: type[ExcelFile] | type[WordFile] | type[PowerPointFile] | type[AccessDatabase],
                                  suffix: str, library: str, tmp_path: Path) -> None:
    path = tmp_path / ("references" + suffix)
    file = kind.create_new(path)
    before = [(r.name, r.libid) for r in file.references()]
    added = file.add_reference(library)
    assert added.kind == "registered"
    assert file.add_reference(library.lower()).guid == added.guid
    assert len(file.references()) == len(before) + 1
    file.save(path)
    file = kind(path)
    assert file.references()[-1].guid == added.guid
    assert file.remove_reference(added.guid.strip("{}"))
    assert not file.remove_reference(library)
    file.save(path)
    assert [(r.name, r.libid) for r in kind(path).references()] == before
    assert kind.add_reference is ReferenceManager.add_reference
    assert kind.remove_reference is ReferenceManager.remove_reference


def test_reference_only_write_invalidates_cache_and_preserves_modules(tmp_path: Path) -> None:
    path = tmp_path / "references.xlsm"
    file = ExcelFile.create_new(path)
    before = file.vba_modules()
    raw = file.vba_project().dir_raw
    at = file.vba_project().dir_modules_offset
    file.add_reference("Word")
    file.save(path)
    with ExcelFile(path) as reopened:
        assert reopened.vba_modules() == before
        project = reopened.vba_project()
        assert project.dir_raw[project.dir_modules_offset:] == raw[at:]
        # The existing cache invalidator clears compiled state.
        from pyopenvba.cfb import CFB
        cfb = CFB.from_bytes(reopened.vba_project_bytes())
        assert not any(cfb.get_stream_in_storage("VBA", "_VBA_PROJECT")[5:])


def test_alternating_module_and_reference_saves(tmp_path: Path) -> None:
    path = tmp_path / "mixed.xlsm"
    file = ExcelFile.create_new(path)
    file.add_reference("Word")
    file.vba_project().add_module("Extra", "Public Function Answer() As Long\nAnswer = 42\nEnd Function")
    file.save(path)
    file.remove_reference("Word")
    file.save(path)
    with ExcelFile(path) as reopened:
        assert "Extra" in reopened.module_names()
        assert "42" in reopened.get_module("Extra")
        assert all(r.name != "Word" for r in reopened.references())


def test_word_removal_preserves_normal_and_other_bytes(tmp_path: Path) -> None:
    source = Path(__file__).parent / "fixtures/WordExcelInteropFixture.docm"
    file = WordFile(source)
    raw = file.vba_project().dir_raw
    spans = reference_spans(raw)
    normal = next(s for s in spans if s.reference.kind == "project")
    target = next(s for s in spans if s.reference.name == "Excel")
    assert file.remove_reference("Excel")
    expected = raw[:target.start] + raw[target.end:]
    assert file.vba_project().dir_raw == expected
    path = tmp_path / "removed.docm"
    file.save(path)
    with WordFile(path) as reopened:
        assert reopened.vba_project().dir_raw == expected
        assert any(r.name == normal.reference.name for r in reopened.references())


def test_msforms_removal_protects_designer() -> None:
    source = Path(__file__).parent / "live_excel_testing/nested_form.xlsm"
    with ExcelFile(source) as file:
        original = file.vba_project().dir_raw
        with pytest.raises(VBAProjectError, match="UserForms"):
            file.remove_reference("MSForms")
        assert file.vba_project().dir_raw == original


def test_control_reference_span_includes_embedded_names() -> None:
    source = Path(__file__).parent / "live_excel_testing/nested_form.xlsm"
    with ExcelFile(source) as file:
        raw = file.vba_project().dir_raw
        span = next(s for s in reference_spans(raw) if s.reference.name == "MSForms")
        assert span.reference.kind == "control"
        remaining = raw[:span.start] + raw[span.end:]
        assert all(s.reference.name != "MSForms" for s in reference_spans(remaining))
        assert len(reference_spans(remaining)) == len(reference_spans(raw)) - 1


def test_invalid_and_implicit_edits_are_atomic(tmp_path: Path) -> None:
    file = ExcelFile.create_new(tmp_path / "invalid.xlsm")
    raw = file.vba_project().dir_raw
    for name in ("Excel", "VBA", "Unknown"):
        with pytest.raises(VBAProjectError):
            file.add_reference(name)
    with pytest.raises(VBAProjectError):
        file.add_reference("Custom", "not-a-guid")
    with pytest.raises(VBAProjectError):
        file.remove_reference("")
    assert file.vba_project().dir_raw == raw
    assert not file.vba_project().dir_references_dirty


def test_remove_complete_control_group_without_a_designer(tmp_path: Path) -> None:
    fixture = Path(__file__).parent / "live_excel_testing/nested_form.xlsm"
    with ExcelFile(fixture) as source:
        raw = source.vba_project().dir_raw
        span = next(s for s in reference_spans(raw) if s.reference.name == "MSForms")
        block = raw[span.start:span.end]
    path = tmp_path / "control_reference.xlsm"
    file = ExcelFile.create_new(path)
    project = file.vba_project()
    original = project.dir_raw
    at = project.dir_modules_offset
    project.dir_raw = original[:at] + block + original[at:]
    project.dir_modules_offset += len(block)
    assert file.remove_reference("MSForms")
    assert project.dir_raw == original
    file.save()
    with ExcelFile(path) as reopened:
        assert reopened.vba_project().dir_raw == original


def test_reference_only_edits_honor_project_protection(tmp_path: Path) -> None:
    fixture = Path(__file__).parent / "live_excel_testing/workbook_with_password_protected_vba_modules.xlsm"
    with ExcelFile(fixture) as file:
        file.add_reference("Word")
        with pytest.raises(VBAProjectError, match="password-protected"):
            file.save(tmp_path / "protected.xlsm")
        assert file.vba_project().dir_references_dirty


def _japanese_reference_project_block(code_page: int = 932) -> tuple[bytes, str, str]:
    """Build a REFERENCENAME + REFERENCEPROJECT (0x000E) block where Excel writes
    the outer Size field as a character count (shorter than the MBCS byte length),
    reproducing issue #716."""
    import struct

    enc = f"cp{code_page}"
    name = "TestAddinJ"
    libid_abs = "*\\CC:\\test\\日本語フォルダ\\TestAddinJ.xlam"
    libid_rel = "*\\C..\\日本語フォルダ\\TestAddinJ.xlam"
    abs_bytes = libid_abs.encode(enc)
    rel_bytes = libid_rel.encode(enc)
    # Excel writes outer Size using character counts instead of MBCS byte counts
    # (14 bytes short here: 7 Japanese chars * 2 bytes each in both paths).
    char_count_size = 4 + len(libid_abs) + 4 + len(libid_rel) + 4 + 2
    payload = (
        struct.pack("<I", len(abs_bytes))
        + abs_bytes
        + struct.pack("<I", len(rel_bytes))
        + rel_bytes
        + struct.pack("<IH", 0, 0)
    )
    assert char_count_size < len(payload)
    name_bytes = name.encode(enc)
    name_u16 = name.encode("utf-16-le")
    block = (
        struct.pack("<HI", 0x0016, len(name_bytes))
        + name_bytes
        + struct.pack("<HI", 0x003E, len(name_u16))
        + name_u16
        + struct.pack("<HI", 0x000E, char_count_size)
        + payload
    )
    return block, libid_abs, libid_rel


def test_reference_project_non_ascii_outer_size_ignored(tmp_path: Path) -> None:
    """Issue #716: REFERENCEPROJECT (0x000E) outer Size MUST be ignored on read."""
    import struct

    from pyopenvba._references import module_offset
    from pyopenvba.access._vba import PROJECTMODULES, REFERENCEPROJECT, records as access_records
    from pyopenvba.vba import parse_dir_stream

    block, libid_abs, libid_rel = _japanese_reference_project_block(932)

    path = tmp_path / "jp_ref.xlsm"
    file = ExcelFile.create_new(path)
    file.vba_project().add_module("ModMain", "Public Function Ping() As Long\nPing = 7\nEnd Function")
    file.save(path)

    # Inject code page 932 and the Japanese REFERENCEPROJECT block into dir_raw.
    with ExcelFile(path) as loaded:
        project = loaded.vba_project()
        raw = project.dir_raw
        # Replace PROJECTCODEPAGE (0x0003, size=2) payload with 932 (cp932).
        cp_marker = struct.pack("<HI", 0x0003, 2)
        cp_pos = raw.index(cp_marker)
        raw = raw[: cp_pos + 6] + struct.pack("<H", 932) + raw[cp_pos + 8 :]
        at = project.dir_modules_offset
        patched_dir = raw[:at] + block + raw[at:]

        # 1. parse_dir_stream reaches PROJECTMODULES, decodes cp932 libids, and keeps all modules.
        dir_info, mod_infos = parse_dir_stream(patched_dir)
        assert dir_info.code_page == 932
        assert dir_info.modules_section_offset == at + len(block)
        assert any(m.name == "ModMain" for m in mod_infos)
        proj_ref = next(r for r in dir_info.references if r.kind == "project")
        assert proj_ref.name == "TestAddinJ"
        assert proj_ref.libid == libid_abs
        assert proj_ref.libid_secondary == libid_rel

        # 2. reference_spans and module_offset align cleanly across 0x000E.
        spans = reference_spans(patched_dir)
        jp_span = next(s for s in spans if s.reference.kind == "project")
        assert jp_span.reference.name == "TestAddinJ"
        assert jp_span.reference.libid == libid_abs
        assert jp_span.reference.libid_secondary == libid_rel
        assert jp_span.end - jp_span.start == len(block)
        assert module_offset(patched_dir) == at + len(block)

        # 3. access._vba.records walks past 0x000E and reaches PROJECTMODULES.
        seen_ids = [ident for _, ident, _, _ in access_records(patched_dir)]
        assert REFERENCEPROJECT in seen_ids
        assert PROJECTMODULES in seen_ids

        # 4. End-to-end save/reopen and reference edit round-trip through ExcelFile.
        project.dir_raw = patched_dir
        project.dir_modules_offset = at + len(block)
        project.dir_references_dirty = True
        loaded.save(path)

    with ExcelFile(path) as reopened:
        refs = reopened.references()
        jp_ref = next(r for r in refs if r.kind == "project")
        assert jp_ref.name == "TestAddinJ"
        assert jp_ref.libid == libid_abs
        assert jp_ref.libid_secondary == libid_rel
        assert "ModMain" in reopened.module_names()
        assert "Ping = 7" in reopened.get_module("ModMain")

        # Removing the Japanese project reference preserves modules cleanly.
        assert reopened.remove_reference("TestAddinJ")
        reopened.save(path)

    with ExcelFile(path) as cleaned:
        assert all(r.name != "TestAddinJ" for r in cleaned.references())
        assert "ModMain" in cleaned.module_names()


def test_reference_project_truncated_raises_project_error() -> None:
    """Truncated REFERENCEPROJECT (0x000E) payloads raise VBAProjectError."""
    import struct

    from pyopenvba.vba import parse_dir_stream

    # Outer Size claims 0, but inner SizeOfLibidAbsolute claims 100 bytes.
    header = struct.pack("<HI", 0x0003, 2) + struct.pack("<H", 932)
    truncated_abs = header + struct.pack("<HI", 0x000E, 0) + struct.pack("<I", 100) + b"short"
    with pytest.raises(VBAProjectError, match="truncated reference section"):
        reference_spans(truncated_abs)
    # _parse_dir_stream stops cleanly without crashing.
    dir_info, mod_infos = parse_dir_stream(truncated_abs)
    assert mod_infos == []
    assert dir_info.references == []

    # Truncated before trailing MajorVersion(4) + MinorVersion(2).
    truncated_ver = (
        header
        + struct.pack("<HI", 0x000E, 0)
        + struct.pack("<I", 3)
        + b"abc"
        + struct.pack("<I", 2)
        + b"de"
        + b"\x00\x00"  # only 2 of 6 version bytes
    )
    with pytest.raises(VBAProjectError, match="truncated reference section"):
        reference_spans(truncated_ver)
