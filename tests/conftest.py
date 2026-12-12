from __future__ import annotations

import os
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    import pytest


_SHARD_BLOCK = 64


def pytest_collection_modifyitems(items: list[pytest.Item]) -> None:
    """Optionally select one deterministic shard of collected tests.

    Set ``PYTEST_SHARD_COUNT`` (total shards, >= 1) and ``PYTEST_SHARD_INDEX``
    (0-based shard index) to split the full suite evenly across CI runners.
    Block round-robin keeps small modules together (avoiding duplicate
    module-level fixture setup across shards) while still spreading huge
    parameterized suites evenly across all shards.
    """
    raw_count = os.environ.get("PYTEST_SHARD_COUNT", "").strip()
    if not raw_count:
        return
    count = int(raw_count)
    index = int(os.environ.get("PYTEST_SHARD_INDEX", "0").strip() or "0")
    if count < 1 or not (0 <= index < count):
        raise ValueError(
            f"Invalid pytest shard settings: index={index}, count={count}"
        )
    if count == 1:
        return
    items[:] = [
        item
        for i, item in enumerate(items)
        if (i // _SHARD_BLOCK) % count == index
    ]
