from __future__ import annotations

import datetime as dt
import struct

import pytest

from pyopenvba._a1 import parse_area, parse_reference
from pyopenvba.apps.excel import _io as excel_io
from pyopenvba.apps.excel._window_geometry import DISPLAYS, Grid, Layout, paged
from pyopenvba.cfb import CFB, DirEntry
from pyopenvba.exceptions import PowerQueryError, VBAError, VBAProjectError
from pyopenvba.formula._calc.reference import CellRef, RangeRef
from pyopenvba.interpreter._values import VBAArray
from pyopenvba.powerquery._metadata import KIND_TIME, Entry, unescape_path_part
from pyopenvba.powerquery._section import Section
from pyopenvba.vba import decompress


def test_powerquery_timestamp_parses_nonzero_seventh_fractional_digit() -> None:
    entry = Entry("FillLastUpdated", f"{KIND_TIME}2026-12-12T15:07:54.1234567Z")
    assert entry.value == dt.datetime(2026, 12, 12, 15, 7, 54, 123456, tzinfo=dt.timezone.utc)


def test_powerquery_timestamp_parses_whole_second_and_short_fraction() -> None:
    whole = Entry("t", f"{KIND_TIME}2026-12-12T15:07:54Z")
    assert whole.value == dt.datetime(2026, 12, 12, 15, 7, 54, 0, tzinfo=dt.timezone.utc)
    short = Entry("t", f"{KIND_TIME}2026-12-12T15:07:54.5Z")
    assert short.value == dt.datetime(2026, 12, 12, 15, 7, 54, 500000, tzinfo=dt.timezone.utc)


def test_powerquery_unescape_rejects_truncated_percent_escape() -> None:
    with pytest.raises(PowerQueryError):
        unescape_path_part("abc%A")
    with pytest.raises(PowerQueryError):
        unescape_path_part("abc%")
    assert unescape_path_part("a%20b") == "a b"


def test_ovba_decompress_rejects_copy_token_crossing_chunk_boundary() -> None:
    # Chunk 1 claims 2 bytes of compressed data (flag byte 0x01 + 1 trailing byte),
    # followed by a second chunk header. A copy token needs 2 bytes inside chunk 1.
    chunk1_header = struct.pack("<H", 0xB000 | (2 - 1))
    chunk1_body = bytes([0x01, 0x00])
    chunk2_header = struct.pack("<H", 0xB000 | (2 - 1))
    chunk2_body = bytes([0x00, 0x41])
    payload = b"\x01" + chunk1_header + chunk1_body + chunk2_header + chunk2_body
    with pytest.raises(VBAProjectError):
        decompress(payload)


def test_ovba_decompress_enforces_4096_byte_chunk_limit() -> None:
    # Single compressed chunk whose copy token would expand past 4096 bytes.
    body = bytearray()
    body.append(0x02)  # bit 0 = literal 'A', bit 1 = copy token
    body.append(ord("A"))
    # At output len 1..16 bit_count=4, length_mask=0x0FFF -> 0x0FFF gives length 4098 > 4096.
    body.extend(struct.pack("<H", 0x0FFF))
    header = struct.pack("<H", 0xB000 | (len(body) - 1))
    payload = b"\x01" + header + bytes(body)
    with pytest.raises(VBAProjectError):
        decompress(payload)


def test_range_ref_normalized_swaps_absolute_markers_with_corners() -> None:
    ref = RangeRef(
        CellRef(3, 3, absolute_row=True, absolute_column=True),
        CellRef(1, 1, absolute_row=False, absolute_column=False),
    )
    norm = ref.normalized
    assert norm.start == CellRef(1, 1, absolute_row=False, absolute_column=False)
    assert norm.end == CellRef(3, 3, absolute_row=True, absolute_column=True)

    mixed = RangeRef(
        CellRef(3, 1, absolute_row=True, absolute_column=False),
        CellRef(1, 3, absolute_row=False, absolute_column=True),
    )
    norm_mixed = mixed.normalized
    assert norm_mixed.start == CellRef(1, 1, absolute_row=False, absolute_column=False)
    assert norm_mixed.end == CellRef(3, 3, absolute_row=True, absolute_column=True)


def test_cfb_read_stream_returns_empty_bytes_for_zero_size_stream_with_sector_zero() -> None:
    cfb = CFB.__new__(CFB)
    cfb._directory = []  # pyright: ignore[reportPrivateUsage]
    cfb._stream_overrides = {}  # pyright: ignore[reportPrivateUsage]
    cfb.mini_stream_cutoff = 4096
    entry = DirEntry(
        name="EmptyStream",
        obj_type=2,
        child_id=0xFFFFFFFF,
        left_sibling_id=0xFFFFFFFF,
        right_sibling_id=0xFFFFFFFF,
        start_sector=0,
        size=0,
        raw=b"\x00" * 128,
        color=1,
    )
    assert cfb._read_stream(entry) == b""  # pyright: ignore[reportPrivateUsage]


def test_ooxml_boolean_false_text_decodes_as_false() -> None:
    cell_value = excel_io._cell_value  # pyright: ignore[reportPrivateUsage]
    assert cell_value('<c r="A1" t="b"><v>false</v></c>', "b", []) is False
    assert cell_value('<c r="A1" t="b"><v>FALSE</v></c>', "b", []) is False
    assert cell_value('<c r="A1" t="b"><v>0</v></c>', "b", []) is False
    assert cell_value('<c r="A1" t="b"><v>1</v></c>', "b", []) is True
    assert cell_value('<c r="A1" t="b"><v>true</v></c>', "b", []) is True


def test_vba_array_resized_validates_before_allocating_and_preserves_prefix() -> None:
    calls = 0

    def factory() -> int:
        nonlocal calls
        calls += 1
        return calls

    arr = VBAArray([(1, 2), (1, 2)], element_type="Long", element_factory=factory)
    assert calls == 4
    arr.items[:] = [10, 20, 30, 40]

    # Invalid ReDim Preserve (changing first dimension) must fail before invoking factory.
    with pytest.raises(VBAError):
        arr.resized([(1, 3), (1, 2)], preserve=True)
    assert calls == 4

    # Valid ReDim Preserve grows last dimension and preserves contiguous prefix.
    grown = arr.resized([(1, 2), (1, 3)], preserve=True)
    assert grown.items[:4] == [10, 20, 30, 40]
    shrunk = grown.resized([(1, 2), (1, 1)], preserve=True)
    assert shrunk.items == [10, 20]


def test_window_geometry_beyond_and_paged_match_far_scroll() -> None:
    display = DISPLAYS[15.0]
    layout = Layout(width=800.0, height=500.0, scroll=(50000, 100))
    grid = Grid(display, layout)
    # Page down then page up should move cleanly without scanning from row 1.
    down_row, down_col = paged(grid, 2, 1)
    assert down_row > 50000
    assert down_col > 100
    back_grid = Grid(display, Layout(width=800.0, height=500.0, scroll=(down_row, down_col)))
    up_row, up_col = paged(back_grid, -2, -1)
    assert up_row <= 50000
    assert up_col <= 100


def test_section_set_description_preserves_other_attributes() -> None:
    src = (
        "section Section1;\n"
        '[ Description = "old", Documentation.Name = "Query1" ]\n'
        "shared Query1 = 1;\n"
    )
    section = Section(src)
    section.set_description("Query1", "updated")
    assert section.description("Query1") == "updated"
    assert 'Documentation.Name = "Query1"' in section.text

    section.set_description("Query1", None)
    assert section.description("Query1") is None
    assert 'Documentation.Name = "Query1"' in section.text
    assert "Description" not in section.text


def test_a1_parse_area_rejects_mixed_corners_and_parse_reference_keeps_outer_parens() -> None:
    with pytest.raises(ValueError):
        parse_area("A:1")
    with pytest.raises(ValueError):
        parse_area("A1:B")
    with pytest.raises(ValueError):
        parse_area("1:A1")

    # Wrapping parens around a whole union still strip cleanly.
    areas = parse_reference("(A1:B2,C3:D4)")
    assert len(areas) == 2
    assert (areas[0].top, areas[0].left, areas[0].bottom, areas[0].right) == (1, 1, 2, 2)
    assert (areas[1].top, areas[1].left, areas[1].bottom, areas[1].right) == (3, 3, 4, 4)

    # Separate parenthesized pieces must not have their outer parens stripped across the comma.
    with pytest.raises(ValueError):
        parse_reference("(A1:B2),(C3:D4)")
