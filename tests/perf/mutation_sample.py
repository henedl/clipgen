"""Sampled mutation check: would the suite notice a covered line breaking?

Coverage says a line ran; it does not say a test would fail if the line were
wrong. This flips a few covered lines per module (comparisons, ``and``/``or``,
booleans, integer constants, a dropped ``not``), runs the suite on each, and
lists the edits that passed. Each survivor is a named line with no assertion
behind it, or an edit that changes nothing; sorting the two is manual.

Everything runs in a throwaway copy of the repo, so the checkout is never
edited. Opt-in and slow (one suite run per mutant); never part of ``/check``.
A mutant that makes the suite hang is stopped after three times the clean
run's duration and counted as killed.

Usage (from the repo root):

    uv run --extra dev --with pytest-cov --with pytest-xdist \\
        python tests/perf/mutation_sample.py --modules pipeline,video
    ... --per-module 10 --seed 3 --workers 8
"""

from __future__ import annotations

import argparse
import ast
import contextlib
import json
import os
import random
import shutil
import signal
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import NamedTuple

ROOT = Path(__file__).resolve().parents[2]

_SKIP_DIRS = shutil.ignore_patterns(
    ".git",
    ".venv",
    ".context",
    "__pycache__",
    ".pytest_cache",
    ".ruff_cache",
    "dist",
    "node_modules",
)

# Operator -> (its source text, the swap).
_COMPARE_SWAPS: dict[type[ast.cmpop], tuple[str, str]] = {
    ast.Eq: ("==", "!="),
    ast.NotEq: ("!=", "=="),
    ast.Lt: ("<", "<="),
    ast.LtE: ("<=", "<"),
    ast.Gt: (">", ">="),
    ast.GtE: (">=", ">"),
    ast.In: ("in", "not in"),
    ast.NotIn: ("not in", "in"),
    ast.Is: ("is", "is not"),
    ast.IsNot: ("is not", "is"),
}

# A hung mutant gets this many clean-run durations, and never less than the floor.
_TIMEOUT_FACTOR = 3
_TIMEOUT_FLOOR_SECONDS = 60.0


class Site(NamedTuple):
    """One single-line edit: replace ``[start, end)`` on *line* with *text*."""

    line: int
    start: int
    end: int
    text: str
    label: str


def _swap_site(
    text: str, line: int, start: int, end: int, old: str, new: str
) -> Site | None:
    """Swap *old* for *new* inside ``text[start:end]``, leaving parentheses alone."""
    at = text.find(old, start, end)
    if at < 0:
        return None
    return Site(line, at, at + len(old), new, f"{old} -> {new}")


def find_sites(source: str, covered: set[int]) -> list[Site]:
    """Every supported edit on a covered, ASCII-only line of *source*.

    Each edit replaces the operator or constant alone. The gap between two
    operands can hold parentheses ("(a) > (b)", "not (a or b)"), and replacing
    the whole gap would delete them.
    """
    lines = source.splitlines()
    found: list[Site | None] = []
    for node in ast.walk(ast.parse(source)):
        line = getattr(node, "lineno", None)
        if line is None or line not in covered or not lines[line - 1].isascii():
            continue
        text = lines[line - 1]
        if isinstance(node, ast.Compare) and len(node.ops) == 1:
            left, right = node.left, node.comparators[0]
            swap = _COMPARE_SWAPS.get(type(node.ops[0]))
            if swap and left.end_lineno == line == right.lineno:
                gap = (left.end_col_offset or 0, right.col_offset)
                found.append(_swap_site(text, line, *gap, *swap))
        elif isinstance(node, ast.BoolOp):
            first, second = node.values[0], node.values[1]
            if first.end_lineno == line == second.lineno:
                gap = (first.end_col_offset or 0, second.col_offset)
                old, new = (
                    ("and", "or") if isinstance(node.op, ast.And) else ("or", "and")
                )
                found.append(_swap_site(text, line, *gap, old, new))
        elif isinstance(node, ast.Constant) and node.end_lineno == line:
            start, end = node.col_offset, node.end_col_offset or 0
            if isinstance(node.value, bool):
                new = str(not node.value)
                found.append(Site(line, start, end, new, f"{node.value} -> {new}"))
            elif isinstance(node.value, int) and text[start:end].isdigit():
                new = str(node.value + 1)
                found.append(Site(line, start, end, new, f"{node.value} -> {new}"))
        elif (
            isinstance(node, ast.UnaryOp)
            and isinstance(node.op, ast.Not)
            and text.startswith("not", node.col_offset)
        ):
            start = node.col_offset
            found.append(Site(line, start, start + len("not"), "", "drop not"))
    return [site for site in found if site is not None]


def apply_site(source: str, site: Site) -> str:
    """*source* with *site*'s edit applied."""
    lines = source.splitlines(keepends=True)
    text = lines[site.line - 1]
    lines[site.line - 1] = text[: site.start] + site.text + text[site.end :]
    return "".join(lines)


def _parses(source: str) -> bool:
    try:
        ast.parse(source)
    except SyntaxError:
        return False
    return True


def pick_sites(
    source: str, sites: list[Site], count: int, rng: random.Random
) -> list[Site]:
    """Up to *count* sites, at most one per line, each leaving *source* parseable.

    A mutant that does not parse fails the suite on ``SyntaxError`` and would
    read as killed although no assertion looked at the line.
    """
    shuffled = sites[:]
    rng.shuffle(shuffled)
    picked: dict[int, Site] = {}
    for site in shuffled:
        if len(picked) == count:
            break
        if site.line not in picked and _parses(apply_site(source, site)):
            picked[site.line] = site
    return list(picked.values())


def _kill_tree(process: subprocess.Popen[str]) -> None:
    """Stop *process* and its descendants; xdist workers are grandchildren."""
    if sys.platform == "win32":
        command = ["taskkill", "/F", "/T", "/PID", str(process.pid)]
        subprocess.run(command, capture_output=True, check=False)
    else:
        # start_new_session made the child a group leader: pid == pgid.
        with contextlib.suppress(ProcessLookupError):
            os.killpg(process.pid, signal.SIGKILL)


def run_bounded(
    command: list[str], cwd: Path, timeout: float | None
) -> subprocess.CompletedProcess[str] | None:
    """Run *command* in its own process group; ``None`` if it outlives *timeout*.

    ``subprocess.run(timeout=...)`` kills only the direct child, which would
    leave a looping xdist worker running after pytest itself is gone.
    """
    process = subprocess.Popen(
        command,
        cwd=cwd,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        start_new_session=True,
        # A stale ``.pyc`` must never stand in for a mutant.
        env={**os.environ, "PYTHONDONTWRITEBYTECODE": "1"},
    )
    try:
        output, _ = process.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        _kill_tree(process)
        process.communicate()
        return None
    except BaseException:
        # Ctrl-C does not reach a child in another session.
        _kill_tree(process)
        raise
    return subprocess.CompletedProcess(command, process.returncode, output)


def _pytest(
    copy: Path, workers: int, *extra: str, timeout: float | None = None
) -> subprocess.CompletedProcess[str] | None:
    """Run the copy's suite; ``None`` when it ran past *timeout*."""
    command = [sys.executable, "-m", "pytest", "-c", "tests/pytest.ini"]
    command += ["-p", "no:randomly", "-p", "no:cacheprovider", "-q", *extra]
    if workers > 1:
        command += ["-n", str(workers)]
    return run_bounded(command, copy, timeout)


def _covered_lines(copy: Path, workers: int) -> dict[str, set[int]]:
    """Executed lines per ``source/`` file, from one clean run of the copy."""
    # Outside the copy: its conftest fails a run that writes into the repo root.
    report = copy.parent / "coverage.json"
    run = _pytest(copy, workers, "--cov=source", f"--cov-report=json:{report}")
    assert run is not None, "the clean run has no timeout"
    if run.returncode != 0:
        sys.exit(f"The suite must pass before mutating:\n{run.stdout[-2000:]}")
    files = json.loads(report.read_text(encoding="utf-8"))["files"]
    return {name: set(data["executed_lines"]) for name, data in files.items()}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    parser.add_argument("--modules", required=True, help="comma-separated, e.g. utils")
    parser.add_argument("--per-module", type=int, default=6)
    parser.add_argument("--seed", type=int, default=7)
    parser.add_argument("--workers", type=int, default=min(8, os.cpu_count() or 1))
    args = parser.parse_args()

    rng = random.Random(args.seed)
    survivors = timeouts = total = 0
    with tempfile.TemporaryDirectory(prefix="clipgen-mutation-") as tmp:
        copy = Path(tmp) / "repo"
        shutil.copytree(ROOT, copy, ignore=_SKIP_DIRS)
        started = time.monotonic()
        covered = _covered_lines(copy, args.workers)
        # The clean run carries coverage, so it is already the slow case.
        clean_seconds = time.monotonic() - started
        limit = max(_TIMEOUT_FLOOR_SECONDS, _TIMEOUT_FACTOR * clean_seconds)
        for module in args.modules.split(","):
            relative = f"source/{module.strip()}.py"
            path = copy / relative
            original = path.read_text(encoding="utf-8")
            sites = find_sites(original, covered.get(relative, set()))
            for site in pick_sites(original, sites, args.per_module, rng):
                path.write_text(apply_site(original, site), encoding="utf-8")
                try:
                    run = _pytest(copy, args.workers, "-x", timeout=limit)
                finally:
                    path.write_text(original, encoding="utf-8")
                total += 1
                if run is None:
                    # A hang is a failure the suite would not let through.
                    timeouts += 1
                    verdict = "timeout"
                elif run.returncode == 0:
                    survivors += 1
                    verdict = "SURVIVED"
                else:
                    verdict = "killed"
                code = original.splitlines()[site.line - 1].strip()
                print(f"{verdict:8} {relative}:{site.line}  {site.label}  | {code}")
    print(f"\n{survivors} of {total} mutants survived ({timeouts} timed out)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
