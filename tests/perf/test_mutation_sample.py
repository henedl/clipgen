"""Unit tests for mutation_sample's site finder and edit application.

The driver copies the repo and runs the suite per mutant (never collected);
the finder is the part that silently produces no-op or unparseable mutants.
"""

import ast
import os
import random
import sys
import time

import pytest

import mutation_sample as ms

SOURCE = """\
def pick(items, limit):
    if not items or limit <= 0:
        return None
    ready = True
    return items[0] if ready and limit > 1 else None
"""


def _labels(covered: set[int]) -> dict[int, list[str]]:
    by_line: dict[int, list[str]] = {}
    for site in ms.find_sites(SOURCE, covered):
        by_line.setdefault(site.line, []).append(site.label)
    return {line: sorted(labels) for line, labels in by_line.items()}


def test_find_sites_covers_each_edit_kind():
    assert _labels({1, 2, 3, 4, 5}) == {
        2: ["0 -> 1", "<= -> <", "drop not", "or -> and"],
        4: ["True -> False"],
        5: ["0 -> 1", "1 -> 2", "> -> >=", "and -> or"],
    }


def test_find_sites_skips_uncovered_lines():
    assert set(_labels({4})) == {4}


def test_every_edit_changes_the_code_and_still_parses():
    for site in ms.find_sites(SOURCE, {1, 2, 3, 4, 5}):
        mutated = ms.apply_site(SOURCE, site)
        assert ast.dump(ast.parse(mutated)) != ast.dump(ast.parse(SOURCE)), site


def test_apply_site_rewrites_only_its_span():
    site = next(s for s in ms.find_sites(SOURCE, {2}) if s.label == "<= -> <")
    assert ms.apply_site(SOURCE, site).splitlines()[1] == (
        "    if not items or limit < 0:"
    )


def test_pick_sites_takes_one_edit_per_line():
    sites = ms.find_sites(SOURCE, {1, 2, 3, 4, 5})
    picked = ms.pick_sites(SOURCE, sites, 10, random.Random(1))
    assert sorted(site.line for site in picked) == [2, 4, 5]
    assert len(ms.pick_sites(SOURCE, sites, 2, random.Random(1))) == 2


PARENTHESIZED = """\
def check(a, b):
    if not (a or b):
        return (a) > (b)
    return (a) and (b) is not (None)
"""


def test_edits_keep_the_parentheses_around_operands():
    """Replacing the whole gap between operands deleted a parenthesis."""
    mutants = {
        site.label: ms.apply_site(PARENTHESIZED, site).splitlines()[site.line - 1]
        for site in ms.find_sites(PARENTHESIZED, {1, 2, 3, 4})
    }
    assert mutants == {
        "drop not": "    if  (a or b):",
        "or -> and": "    if not (a and b):",
        "> -> >=": "        return (a) >= (b)",
        "and -> or": "    return (a) or (b) is not (None)",
        "is not -> is": "    return (a) and (b) is (None)",
    }


def test_pick_sites_skips_an_edit_that_does_not_parse():
    broken = ms.Site(line=2, start=7, end=12, text="", label="drop not, old span")
    assert ms.apply_site(PARENTHESIZED, broken).splitlines()[1] == "    if a or b):"
    good = ms.Site(line=3, start=19, end=20, text=">=", label="> -> >=")

    picked = ms.pick_sites(PARENTHESIZED, [broken, good], 5, random.Random(0))

    assert picked == [good]


def test_run_bounded_returns_the_result_of_a_run_that_finishes(tmp_path):
    run = ms.run_bounded([sys.executable, "-c", "print('done')"], tmp_path, 30)
    assert run is not None
    assert (run.returncode, run.stdout.strip()) == (0, "done")


@pytest.mark.skipif(sys.platform == "win32", reason="checks a POSIX process group")
def test_run_bounded_stops_a_hung_run_and_its_children(tmp_path):
    """A looping xdist worker is a grandchild; killing pytest alone orphans it."""
    pid_file = tmp_path / "child.pid"
    parent = (
        "import subprocess, sys, time\n"
        "child = subprocess.Popen([sys.executable, '-c', 'import time; time.sleep(60)'])\n"
        f"open({str(pid_file)!r}, 'w').write(str(child.pid))\n"
        "time.sleep(60)\n"
    )

    started = time.monotonic()
    run = ms.run_bounded([sys.executable, "-c", parent], tmp_path, 1.0)

    assert run is None
    assert time.monotonic() - started < 10
    child_pid = int(pid_file.read_text())
    # SIGKILL is not instant; poll briefly rather than race the reaper.
    deadline = time.monotonic() + 5
    alive = True
    while alive and time.monotonic() < deadline:
        try:
            os.kill(child_pid, 0)
        except ProcessLookupError:
            alive = False
        else:
            time.sleep(0.02)
    assert not alive, f"grandchild {child_pid} survived the timeout"
