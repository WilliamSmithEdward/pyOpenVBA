"""Prove a YARA-X scan ran before its clean result counts.

This file is the same in every repository that has it; the canonical copy
lives in WilliamSmithEdward/repo-standards (templates/yara/yara_check.py) and
the rescan checks each copy against it.

`yr scan` says little about itself. A clean file prints nothing, and a file it
cannot read, a timeout and a missing directory all exit 0 (seen with YARA-X
1.24.0), so a scan that read nothing looks like a clean one. Three things show
otherwise:

- The canary: the same rules must detect the EICAR test file, the harmless
  file scanners are tested with.
- The witness: one extra rule matches every file, so YARA-X names each file it
  read. Those must be as many as the files on disk.
- stderr: anything there is a file YARA-X could not scan.

Usage, around the scan:

    python .github/security/yara_check.py prepare DIR
    yr compile RULES DIR/witness.yar --output rules.yarc
    yr scan --compiled-rules --recursive --output-format=ndjson rules.yarc DIR/canary > canary.ndjson
    yr scan --compiled-rules --recursive --output-format=ndjson rules.yarc ROOT > scan.ndjson 2> scan.err
    python .github/security/yara_check.py check --scan scan.ndjson --errors scan.err --exit N
        --canary canary.ndjson --root ROOT [--root ROOT]... --out matches.ndjson [--count FILE]

`check` exits 1 when the scan cannot be trusted. It writes the scan's real
matches, without the witness, to --out in the same format, and the number of
files scanned to --count.
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

WITNESS = "REPO_STANDARDS_SCAN_WITNESS"
WITNESS_RULE = f"rule {WITNESS} {{ condition: filesize >= 0 }}\n"
# In two parts, so this file is not a test file itself.
EICAR = ("X5O!P%@AP[4\\PZX54(P^)7CC)7}$EICAR-STANDARD-", "ANTIVIRUS-TEST-FILE!$H+H*")


def prepare(directory: Path) -> None:
    """Write the witness rule and the canary file."""
    (directory / "canary").mkdir(parents=True, exist_ok=True)
    (directory / "witness.yar").write_text(WITNESS_RULE, encoding="ascii", newline="\n")
    (directory / "canary" / "eicar.com").write_bytes("".join(EICAR).encode("ascii"))


def count_files(root: Path) -> int:
    """The files under root. YARA-X follows no symbolic links, so neither does this."""
    if not root.is_dir():
        raise NotADirectoryError(f"nothing to scan at {root}")
    total = 0
    for folder, _, names in os.walk(root):
        for name in names:
            path = Path(folder, name)
            total += path.is_file() and not path.is_symlink()
    return total


def read_ndjson(text: str) -> tuple[list[str], set[str], list[str]]:
    """The lines with real matches, the files the witness saw, and unreadable lines."""
    matches: list[str] = []
    seen: set[str] = set()
    problems: list[str] = []
    for line in text.splitlines():
        if not line.strip():
            continue
        try:
            record = json.loads(line)
            path, rules = record["path"], record["rules"]
            kept = [rule for rule in rules if rule["identifier"] != WITNESS]
        except (ValueError, KeyError, TypeError):
            problems.append(f"unreadable YARA-X output: {line[:200]}")
            continue
        if len(kept) < len(rules):
            seen.add(path)
        if kept:
            matches.append(json.dumps({**record, "rules": kept}))
    return matches, seen, problems


def judge(scan: str, errors: str, code: int, canary: str, expected: int) -> tuple[list[str], int, list[str]]:
    """The scan's matches, the number of files it read, and why it cannot be trusted."""
    matches, seen, problems = read_ndjson(scan)
    problems += [f"YARA-X reported: {line.strip()}" for line in errors.splitlines() if line.strip()]
    if code != 0:
        problems.append(f"YARA-X exited {code}")
    caught, _, unreadable = read_ndjson(canary)
    problems += unreadable
    found = {rule["identifier"] for line in caught for rule in json.loads(line)["rules"]}
    if not any("eicar" in rule.lower() for rule in found):
        problems.append("YARA-X did not detect the EICAR test file")
    if expected == 0:
        problems.append("there were no files to scan")
    if len(seen) != expected:
        problems.append(f"YARA-X scanned {len(seen)} of {expected} files")
    return matches, len(seen), problems


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Prove a YARA-X scan ran before its clean result counts.")
    commands = parser.add_subparsers(dest="command", required=True)
    first = commands.add_parser("prepare")
    first.add_argument("directory", type=Path)
    then = commands.add_parser("check")
    for name in ("--scan", "--errors", "--canary", "--out"):
        then.add_argument(name, type=Path, required=True)
    then.add_argument("--exit", type=int, required=True)
    then.add_argument("--root", type=Path, action="append", required=True)
    then.add_argument("--count", type=Path)
    args = parser.parse_args(argv)

    if args.command == "prepare":
        prepare(args.directory)
        return 0
    matches, files, problems = judge(
        args.scan.read_text(encoding="utf-8"),
        args.errors.read_text(encoding="utf-8", errors="replace"),
        args.exit,
        args.canary.read_text(encoding="utf-8"),
        sum(count_files(root) for root in args.root),
    )
    args.out.write_text("".join(line + "\n" for line in matches), encoding="utf-8", newline="\n")
    if args.count:
        args.count.write_text(f"{files}\n", encoding="ascii", newline="\n")
    print(f"YARA-X detected the test file and scanned {files} files, {len(matches)} with matches"
          if not problems else f"YARA-X scanned {files} files, but the scan cannot be trusted:")
    for problem in problems:
        print(f"::error::{problem}")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
