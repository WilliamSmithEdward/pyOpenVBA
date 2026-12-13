"""Replay live-Excel verification measurements for 117 Picture, Pictures,
PictureFormat, PictureEffects, LegendKey, ChartCategory, Theme*, WebOptions,
FileDialogFilter, IconCriterion, RectangularGradient, Slicers, Model*,
CalculatedFields/Items, and Windows members across 20 classes over two fresh
held-out rounds (early-bound and late-bound).
"""
from __future__ import annotations

import json
import struct
import zlib
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "pictures_themes_more_verify_batch10.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
MATCHES_BY_CLASS: dict[str, list[str]] = {}
for obj, member in DATA["matches"]:
    MATCHES_BY_CLASS.setdefault(obj, []).append(member)


def _make_1x1_png() -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)
    raw = zlib.compress(b"\x00\xff\x00\x00")
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", raw) + chunk(b"IEND", b"")


def _parse_report(text: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in text.splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


@pytest.mark.parametrize("cls_name", sorted(MATCHES_BY_CLASS))
def test_pictures_themes_more_verify_batch10(cls_name: str, tmp_path: Path) -> None:
    png_file = tmp_path / "pixel.png"
    png_file.write_bytes(_make_1x1_png())
    png_path = str(png_file)

    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    mod = f"B10Verify_{cls_name}"
    app.add_module(DATA["sources"][cls_name], name=mod)

    actual_reports = {
        "r1_early": _parse_report(str(app.run(f"{mod}.RunEarly", 1, png_path))),
        "r1_late": _parse_report(str(app.run(f"{mod}.RunLate", 1, png_path))),
        "r2_early": _parse_report(str(app.run(f"{mod}.RunEarly", 2, png_path))),
        "r2_late": _parse_report(str(app.run(f"{mod}.RunLate", 2, png_path))),
    }
    measured_cls = DATA["measured"][cls_name]
    for member in MATCHES_BY_CLASS[cls_name]:
        actual = {tag: actual_reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
        assert actual == measured_cls[member], f"{cls_name}.{member}: {actual} != {measured_cls[member]}"
