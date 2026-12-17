"""Comment threads: the store, its routes, anchors, redaction and export."""

from pathlib import Path
from typing import Any

import pytest

import collab
import collab_comments
import config
import data_export
import manifest
import redact
import server
from server_utils import ApiError

ANNA = {"id": "00000000000000aa", "name": "Anna", "hue": 200}
BEN = {"id": "00000000000000bb", "name": "Ben", "hue": 40}
ANNA_COOKIE = "00000000000000aa.200.Anna"
BEN_COOKIE = "00000000000000bb.40.Ben"

LINE = {"kind": "transcript-segment", "id": "P01:1", "participant": "P01"}
SCAN = {"kind": "screenspace-task", "id": "ss_1a2b3c4d"}


@pytest.fixture
def study(monkeypatch, tmp_path):
    """A tmp output dir and fake lines, tasks and placeholders."""
    monkeypatch.setattr(config, "OUTPUT_DIR", str(tmp_path), raising=False)
    state: dict[str, Any] = {
        "stamp": "2026-01-01T00:00:00",
        "lines": {
            "P01:0": (0.0, 2.0, "Hello there."),
            "P01:1": (2.0, 5.0, "Anna is lost."),
        },
        "tasks": {"ss_1a2b3c4d": {"participant": "P02", "name": "color: toolbar"}},
        "results": {"ss_1a2b3c4d": [12.5, 30.0]},
        "stashes": {"stash_ab12": {"name": "Best bits", "list": "reels"}},
        "cuts": {
            "cut_ab12": {
                "participant": "P01",
                "start": 1.0,
                "end": 4.5,
                "label": "export hunt",
            }
        },
        "nodes": {("bp_1", "n_1"): {"name": "Video source"}},
        "placeholders": {},
        "segment_calls": 0,
    }

    def segments(pid):
        state["segment_calls"] += 1
        if pid != "P01":
            return {}
        return {
            seg_id: {
                "start": line[0],
                "end": line[1],
                "text": line[2],
                "transcribed_at": state["stamp"],
            }
            for seg_id, line in state["lines"].items()
        }

    def task(task_id, result_index=None):
        found = state["tasks"].get(task_id)
        if found is None or result_index is None:
            return found
        times = state["results"].get(task_id, [])
        if result_index >= len(times):
            return None
        return {**found, "start": times[result_index]}

    collab_comments.configure(
        segments=segments,
        task=task,
        stash=lambda stash_id: state["stashes"].get(stash_id),
        cut=lambda cut_id: state["cuts"].get(cut_id),
        node=lambda bp_id, node_id: state["nodes"].get((bp_id, node_id)),
        placeholders=lambda _pid: state["placeholders"],
    )
    yield state
    monkeypatch.setattr(collab_comments, "_segment_lookup", None)
    monkeypatch.setattr(collab_comments, "_task_lookup", None)
    monkeypatch.setattr(collab_comments, "_stash_lookup", None)
    monkeypatch.setattr(collab_comments, "_cut_lookup", None)
    monkeypatch.setattr(collab_comments, "_node_lookup", None)
    monkeypatch.setattr(collab_comments, "_placeholders", None)


# ---- Store ----


def test_a_thread_starts_on_a_line_with_the_servers_own_anchor(study):
    comment = collab_comments.add_comment(ANNA, LINE, "  Why here?  ")
    assert comment["id"].startswith("cmt_")
    assert comment["root"] == comment["id"]
    assert comment["body"] == "Why here?"
    assert comment["created_by"] == "user:00000000000000aa"
    assert comment["author"] == "Anna"
    # The client names the line; start, end, quote and stamp come from the server.
    assert comment["target"] == {
        "kind": "transcript-segment",
        "id": "P01:1",
        "participant": "P01",
        "start": 2.0,
        "end": 5.0,
        "quote": "Anna is lost.",
        "transcribed_at": "2026-01-01T00:00:00",
    }
    assert manifest.load_manifest_section("comments") == {"items": [comment]}


def test_a_thread_starts_on_a_scan(study):
    comment = collab_comments.add_comment(BEN, SCAN, "Threshold looks low.")
    assert comment["target"] == {
        "kind": "screenspace-task",
        "id": "ss_1a2b3c4d",
        "participant": "P02",
        "name": "color: toolbar",
    }


def test_a_result_row_takes_its_time_from_the_scan(study):
    target = {"kind": "screenspace-result", "id": "ss_1a2b3c4d#1"}
    comment = collab_comments.add_comment(ANNA, target, "Missed one here.")
    assert comment["target"] == {
        "kind": "screenspace-result",
        "id": "ss_1a2b3c4d#1",
        "task": "ss_1a2b3c4d",
        "participant": "P02",
        "name": "color: toolbar",
        "start": 30.0,
    }


def test_a_heatmap_names_its_view(study):
    target = {"kind": "screenspace-heatmap", "id": "ss_1a2b3c4d:heatmap_gif"}
    comment = collab_comments.add_comment(ANNA, target, "Hot corner.")
    assert comment["target"]["task"] == "ss_1a2b3c4d"
    assert comment["target"]["view"] == "heatmap_gif"
    assert comment["target"]["participant"] == "P02"


def test_a_moment_gets_a_server_id_and_a_clamped_point(study):
    plain = collab_comments.add_comment(
        ANNA, {"kind": "screenspace-moment", "participant": "P02", "start": 4}, "Here."
    )
    assert plain["target"]["id"].startswith("mo_")
    assert plain["target"]["start"] == 4.0
    assert "x" not in plain["target"]
    point = collab_comments.add_comment(
        ANNA,
        {
            "kind": "screenspace-moment",
            "participant": "P02",
            "start": 4.25,
            "x": 1.4,
            "y": 0.5,
        },
        "This button.",
    )
    assert (point["target"]["x"], point["target"]["y"]) == (1.0, 0.5)
    assert point["target"]["id"] != plain["target"]["id"]


def test_a_studio_clip_keeps_the_clients_description(study):
    target = {
        "kind": "studio-clip",
        "id": "sheet:12:P07:0",
        "participant": "P07",
        "start": 81,
        "end": 89.5,
        "label": "P07.12 " + "x" * 400,
    }
    comment = collab_comments.add_comment(ANNA, target, "Cut tighter.")
    stored = comment["target"]
    assert stored["id"] == "sheet:12:P07:0"
    assert (stored["start"], stored["end"]) == (81.0, 89.5)
    assert len(stored["quote"]) == 300
    # The same clip from an intake card is keyed by its event.
    intake = {**target, "id": "screenspace:ev_1a2b3c4d"}
    assert collab_comments.add_comment(ANNA, intake, "Ok.")["target"]["id"] == (
        "screenspace:ev_1a2b3c4d"
    )
    # A Composer trim is keyed by the marker it trims, colons and all.
    trim = {**target, "id": "composer:sheet:12:P07:0"}
    assert collab_comments.add_comment(ANNA, trim, "Ok.")["target"]["id"] == (
        "composer:sheet:12:P07:0"
    )


def test_a_stash_is_named_from_the_store_and_orphaned_when_deleted(study):
    comment = collab_comments.add_comment(
        BEN, {"kind": "studio-stash", "id": "stash_ab12", "name": "lies"}, "Nice."
    )
    assert comment["target"] == {
        "kind": "studio-stash",
        "id": "stash_ab12",
        "list": "reels",
        "name": "Best bits",
    }
    assert (
        collab_comments.read_view(collab_comments.load_comments())[0]["orphan"] is False
    )
    study["stashes"].clear()
    assert (
        collab_comments.read_view(collab_comments.load_comments())[0]["orphan"] is True
    )


def test_a_composer_cut_is_read_from_the_store_and_orphaned_when_deleted(study):
    comment = collab_comments.add_comment(
        ANNA, {"kind": "composer-cut", "id": "cut_ab12", "start": 99}, "Trim it."
    )
    assert comment["target"] == {
        "kind": "composer-cut",
        "id": "cut_ab12",
        "participant": "P01",
        "start": 1.0,
        "end": 4.5,
        "quote": "export hunt",
    }
    study["cuts"].clear()
    shown = collab_comments.read_view(collab_comments.load_comments())
    assert shown[0]["orphan"] is True


def test_a_composer_moment_mints_its_own_id(study):
    point = collab_comments.add_comment(
        ANNA,
        {"kind": "composer-moment", "participant": "P01", "start": 2, "x": 0.5, "y": 2},
        "This corner.",
    )
    stored = point["target"]
    assert stored["kind"] == "composer-moment"
    assert stored["id"].startswith("mo_")
    assert (stored["x"], stored["y"]) == (0.5, 1.0)


def test_a_workflow_node_is_named_by_blueprint_and_node(study):
    comment = collab_comments.add_comment(
        BEN, {"kind": "workflow-node", "id": "bp_1:n_1", "name": "lies"}, "Why?"
    )
    assert comment["target"] == {
        "kind": "workflow-node",
        "id": "bp_1:n_1",
        "blueprint": "bp_1",
        "name": "Video source",
    }
    study["nodes"].clear()
    shown = collab_comments.read_view(collab_comments.load_comments())
    assert shown[0]["orphan"] is True


def test_results_and_heatmaps_follow_their_scan(study):
    collab_comments.add_comment(
        ANNA, {"kind": "screenspace-result", "id": "ss_1a2b3c4d#0"}, "a"
    )
    collab_comments.add_comment(
        ANNA, {"kind": "screenspace-heatmap", "id": "ss_1a2b3c4d:static"}, "b"
    )
    collab_comments.add_comment(
        ANNA, {"kind": "screenspace-moment", "participant": "P02", "start": 1}, "c"
    )
    study["tasks"].clear()
    shown = collab_comments.read_view(collab_comments.load_comments())
    assert [c["orphan"] for c in shown] == [True, True, False]


_MOMENT = {"kind": "screenspace-moment", "participant": "P02", "start": 3.0}
_CLIP = {
    "kind": "studio-clip",
    "id": "sheet:1:P01:0",
    "participant": "P01",
    "start": 1.0,
    "end": 2.0,
}


@pytest.mark.parametrize(
    ("target", "code"),
    [
        ({"kind": "screenspace-result", "id": "ss_1a2b3c4d#9"}, 404),
        ({"kind": "screenspace-result", "id": "ss_1a2b3c4d#-1"}, 400),
        ({"kind": "screenspace-result", "id": "ss_gone#0"}, 404),
        ({"kind": "screenspace-heatmap", "id": "ss_1a2b3c4d:huge"}, 400),
        ({**_MOMENT, "start": -1}, 400),
        ({**_MOMENT, "start": True}, 400),
        ({**_MOMENT, "start": float("nan")}, 400),
        ({**_MOMENT, "x": 0.5}, 400),
        ({**_MOMENT, "participant": "../P01"}, 400),
        ({**_CLIP, "id": "anything"}, 400),
        ({**_CLIP, "end": 0.5}, 400),
        ({"kind": "studio-stash", "id": "stash_gone"}, 404),
        ({"kind": "studio-stash", "id": "../stash"}, 404),
        ({"kind": "composer-cut", "id": "cut_gone"}, 404),
        ({"kind": "composer-cut"}, 404),
        ({**_MOMENT, "kind": "composer-moment", "y": 0.5}, 400),
        ({"kind": "workflow-node", "id": "bp_1"}, 400),
        ({"kind": "workflow-node", "id": "bp_1:n_gone"}, 404),
    ],
)
def test_bad_new_targets_are_refused(study, target, code):
    with pytest.raises(ApiError) as caught:
        collab_comments.add_comment(ANNA, target, "hm")
    assert caught.value.code == code
    assert manifest.load_manifest_section("comments") is None


@pytest.mark.parametrize(
    ("target", "body", "code"),
    [
        (LINE, "   ", 400),
        (LINE, "x" * (collab_comments.MAX_BODY + 1), 400),
        ({"kind": "clip", "id": "c1"}, "hm", 400),
        ({**LINE, "id": "P01:99"}, "hm", 404),
        ({**SCAN, "id": "ss_gone"}, "hm", 404),
        (None, "hm", 400),
    ],
)
def test_bad_comments_are_refused(study, target, body, code):
    with pytest.raises(ApiError) as caught:
        collab_comments.add_comment(ANNA, target, body)
    assert caught.value.code == code
    assert manifest.load_manifest_section("comments") is None


def test_replies_share_the_target_and_reopen_the_thread(study):
    first = collab_comments.add_comment(ANNA, LINE, "Why here?")
    collab_comments.set_resolved(first["id"], BEN, True)
    reply = collab_comments.add_comment(BEN, None, "Wrong page.", root=first["id"])
    assert reply["root"] == first["id"]
    assert reply["target"] == first["target"]
    stored = collab_comments.load_comments()
    assert "resolved" not in stored[0]
    # Threads are one level deep.
    with pytest.raises(ApiError):
        collab_comments.add_comment(ANNA, None, "Nested.", root=reply["id"])


def test_only_the_author_edits_or_deletes(study):
    comment = collab_comments.add_comment(ANNA, LINE, "Why here?")
    with pytest.raises(ApiError) as caught:
        collab_comments.edit_comment(comment["id"], BEN, "Hijacked")
    assert caught.value.code == 403
    with pytest.raises(ApiError):
        collab_comments.delete_comment(comment["id"], BEN)
    edited = collab_comments.edit_comment(comment["id"], ANNA, "Why at this point?")
    assert edited["body"] == "Why at this point?"
    assert edited["edited"]
    collab_comments.delete_comment(comment["id"], ANNA)
    # The section disappears with its last comment.
    assert manifest.load_manifest_section("comments") is None


def test_a_thread_with_replies_cannot_lose_its_first_comment(study):
    first = collab_comments.add_comment(ANNA, LINE, "Why here?")
    reply = collab_comments.add_comment(BEN, None, "Wrong page.", root=first["id"])
    with pytest.raises(ApiError) as caught:
        collab_comments.delete_comment(first["id"], ANNA)
    assert caught.value.code == 409
    collab_comments.delete_comment(reply["id"], BEN)
    collab_comments.delete_comment(first["id"], ANNA)


def test_anyone_resolves_a_thread_on_its_first_comment(study):
    first = collab_comments.add_comment(ANNA, LINE, "Why here?")
    reply = collab_comments.add_comment(BEN, None, "Wrong page.", root=first["id"])
    resolved = collab_comments.set_resolved(first["id"], BEN, True)
    assert resolved["resolved"]["by"] == "Ben"
    assert "resolved" not in collab_comments.set_resolved(first["id"], ANNA, False)
    with pytest.raises(ApiError):
        collab_comments.set_resolved(reply["id"], BEN, True)


def test_mentions_keep_only_user_ids(study):
    comment = collab_comments.add_comment(
        ANNA, LINE, "@Ben look", mentions=[BEN["id"], BEN["id"], "nope", 7]
    )
    assert comment["mentions"] == [BEN["id"]]


# ---- Anchors ----


def test_reanchor_moves_a_line_comment_by_time_overlap(study):
    comment = collab_comments.add_comment(ANNA, LINE, "Why here?")
    # The new transcription split the speech differently: 2.0-5.0 is now line 3.
    fresh = [
        ("P01:0", 0.0, 1.0),
        ("P01:1", 1.0, 1.9),
        ("P01:2", 1.9, 2.2),
        ("P01:3", 2.2, 5.5),
    ]
    assert collab_comments.reanchor_segments("P01", fresh, "2026-02-02T00:00:00") == 1
    target = collab_comments.load_comments()[0]["target"]
    assert target["id"] == "P01:3"
    assert target["transcribed_at"] == "2026-02-02T00:00:00"
    # Same stamp again: nothing to move.
    assert collab_comments.reanchor_segments("P01", fresh, "2026-02-02T00:00:00") == 0
    assert comment["target"]["quote"] == target["quote"]


def test_reanchor_leaves_an_unmatched_comment_as_an_orphan(study):
    collab_comments.add_comment(ANNA, LINE, "Why here?")
    fresh = [("P01:0", 0.0, 2.1), ("P01:1", 9.0, 12.0)]
    assert collab_comments.reanchor_segments("P01", fresh, "2026-02-02T00:00:00") == 0
    target = collab_comments.load_comments()[0]["target"]
    # The old stamp stays, so the id never resolves to the wrong new line.
    assert target["id"] == "P01:1"
    assert target["transcribed_at"] == "2026-01-01T00:00:00"
    study["stamp"] = "2026-02-02T00:00:00"
    shown = collab_comments.read_view(collab_comments.load_comments())[0]
    assert shown["orphan"] is True
    assert shown["target"]["quote"] == "Anna is lost."


def test_reanchor_ignores_other_participants_and_scans(study):
    collab_comments.add_comment(BEN, SCAN, "Threshold looks low.")
    assert collab_comments.reanchor_segments("P02", [("P02:0", 0.0, 9.0)], "x") == 0


def test_a_dismissed_scan_keeps_its_thread_as_an_orphan(study):
    collab_comments.add_comment(BEN, SCAN, "Threshold looks low.")
    study["tasks"].clear()
    shown = collab_comments.read_view(collab_comments.load_comments())[0]
    assert shown["orphan"] is True
    assert shown["target"]["name"] == "color: toolbar"


# ---- Redaction ----


def test_read_view_applies_placeholders_and_flags_the_change(study):
    collab_comments.add_comment(ANNA, LINE, "Anna hesitates here.")
    collab_comments.add_comment(ANNA, {**LINE, "id": "P01:0"}, "Fine.")
    plain = collab_comments.read_view(collab_comments.load_comments())
    assert plain[0]["body"] == "Anna hesitates here."
    assert "redacted" not in plain[0]
    study["placeholders"] = {"anna": "[GIVEN_NAME_1]"}
    shown = collab_comments.read_view(collab_comments.load_comments())
    assert shown[0]["body"] == "[GIVEN_NAME_1] hesitates here."
    assert shown[0]["target"]["quote"] == "[GIVEN_NAME_1] is lost."
    assert shown[0]["redacted"] is True
    assert shown[1]["redacted"] is False
    # The stored text is untouched; authorship is never a placeholder.
    assert collab_comments.load_comments()[0]["body"] == "Anna hesitates here."
    assert shown[0]["author"] == "Anna"


def test_permanent_redaction_rewrites_text_but_keeps_authorship(study):
    collab_comments.add_comment(ANNA, LINE, "Anna hesitates here.")
    changed = collab_comments.scrub_strings(lambda text: text.replace("Anna", "[X]"))
    assert changed == 2
    stored = collab_comments.load_comments()[0]
    assert stored["body"] == "[X] hesitates here."
    assert stored["target"]["quote"] == "[X] is lost."
    assert stored["author"] == "Anna"
    assert stored["created_by"] == "user:00000000000000aa"


def test_scrub_in_place_skips_authorship_keys_everywhere():
    record = {
        "author": "Anna",
        "created_by": "agent:anna",
        "label": "Anna",
        "n": [{"author": "Anna"}],
    }
    assert redact.scrub_in_place(record, lambda text: text.replace("Anna", "[X]")) == 1
    assert record == {
        "author": "Anna",
        "created_by": "agent:anna",
        "label": "[X]",
        "n": [{"author": "Anna"}],
    }


def test_the_scrub_hook_and_lookups_are_wired():
    source = Path(server.__file__).read_text(encoding="utf-8")
    assert "collab_comments.scrub_strings," in source
    assert "segments=transcripts_server.comment_segments" in source
    assert "task=screenspace_server.task_for_comment" in source
    assert "stash=_stash_for_comment" in source
    assert "cut=composer_server.cut_for_comment" in source
    assert "node=workflows_server.node_for_comment" in source


def test_read_view_fetches_lines_once_per_participant(study):
    for seg_id in ("P01:0", "P01:1", "P01:0", "P01:1"):
        collab_comments.add_comment(ANNA, {**LINE, "id": seg_id}, "Note.")
    comments = collab_comments.load_comments()
    study["segment_calls"] = 0
    shown = collab_comments.read_view(comments)
    assert study["segment_calls"] == 1
    assert [c["orphan"] for c in shown] == [False] * 4
    # The feed never shows the flag, so it skips the lookup.
    study["segment_calls"] = 0
    assert "orphan" not in collab_comments.read_view(comments, orphans=False)[0]
    assert study["segment_calls"] == 0


def test_the_feed_scrubs_only_the_rows_it_shows(client, study, monkeypatch):
    import collab_server

    monkeypatch.setattr(collab_server, "_FEED_LIMIT", 2)
    study["placeholders"] = {"anna": "[GIVEN_NAME_1]"}
    for n in range(5):
        collab_comments.add_comment(ANNA, LINE, f"Anna note {n}")
    seen = []
    real = collab_comments.read_view
    monkeypatch.setattr(
        collab_comments,
        "read_view",
        lambda comments, **kw: seen.append(len(comments)) or real(comments, **kw),
    )
    items = client.get("/collab/api/activity").get_json()["items"]
    assert seen == [2]
    assert [item["text"] for item in items] == [
        "[GIVEN_NAME_1] note 4",
        "[GIVEN_NAME_1] note 3",
    ]
    assert items[0]["target"]["quote"] == "[GIVEN_NAME_1] is lost."


# ---- Export ----


def test_export_lists_every_comment_with_its_thread(study):
    first = collab_comments.add_comment(ANNA, LINE, "Why here?")
    collab_comments.add_comment(BEN, None, "Wrong page.", root=first["id"])
    collab_comments.set_resolved(first["id"], BEN, True)
    collab_comments.add_comment(BEN, SCAN, "Threshold looks low.")
    rows = data_export.build_comments(manifest.load_manifest_section("comments"))
    assert [r["body"] for r in rows] == [
        "Why here?",
        "Wrong page.",
        "Threshold looks low.",
    ]
    assert rows[0]["thread"] == rows[1]["thread"] == first["id"]
    assert rows[0]["quote"] == "Anna is lost."
    assert rows[1]["resolved_by"] == "Ben"
    assert rows[2]["target_kind"] == "screenspace-task"
    assert rows[2]["quote"] == "color: toolbar"
    assert set(rows[0]) == set(data_export.COMMENT_COLUMNS)
    assert (
        "comments",
        data_export.build_comments,
        "comments",
        data_export.COMMENT_COLUMNS,
    ) in (data_export._SURFACES)


# ---- Routes ----


@pytest.fixture(scope="module")
def combined_app():
    return server.build_combined_app(worksheet=None, default_page="studio")


@pytest.fixture
def client(combined_app, study, monkeypatch):
    monkeypatch.setattr(config, "COLLAB_ENABLED", True)
    monkeypatch.setattr(config, "INPUT_DIR", config.OUTPUT_DIR, raising=False)
    client = combined_app.test_client()
    client.set_cookie(collab.COOKIE, ANNA_COOKIE)
    return client


def test_routes_run_a_whole_thread(client, monkeypatch):
    bumped = []
    monkeypatch.setattr(collab, "bump", lambda topic: bumped.append(topic) or 1)
    created = client.post(
        "/collab/api/comments", json={"target": LINE, "body": "Why here?"}
    )
    assert created.status_code == 200
    comment = created.get_json()["comment"]
    assert comment["author"] == "Anna"
    assert comment["orphan"] is False

    client.set_cookie(collab.COOKIE, BEN_COOKIE)
    reply = client.post(
        "/collab/api/comments", json={"root": comment["id"], "body": "Wrong page."}
    )
    assert reply.get_json()["comment"]["author"] == "Ben"
    refused = client.patch(
        f"/collab/api/comments/{comment['id']}", json={"body": "Mine now"}
    )
    assert refused.status_code == 403
    resolved = client.post(
        f"/collab/api/comments/{comment['id']}/resolve", json={"resolved": True}
    )
    assert resolved.get_json()["comment"]["resolved"]["by"] == "Ben"

    listed = client.get(
        "/collab/api/comments", query_string={"participant": "P01"}
    ).get_json()
    assert [c["body"] for c in listed["comments"]] == ["Why here?", "Wrong page."]
    assert (
        client.get("/collab/api/comments?kind=screenspace-task").get_json()["comments"]
        == []
    )

    client.set_cookie(collab.COOKIE, ANNA_COOKIE)
    blocked = client.delete(f"/collab/api/comments/{comment['id']}")
    assert blocked.status_code == 409
    # Every successful write announced the topic; refusals did not.
    assert bumped == ["comments", "comments", "comments"]


def test_writes_need_an_identity(client):
    client.delete_cookie(collab.COOKIE)
    reply = client.post(
        "/collab/api/comments", json={"target": LINE, "body": "Anonymous"}
    )
    assert reply.status_code == 400
    assert reply.get_json()["reason"] == "no_identity"


def test_routes_are_absent_while_off(client, monkeypatch):
    monkeypatch.setattr(config, "COLLAB_ENABLED", False)
    assert client.get("/collab/api/comments").status_code == 404
    assert (
        client.post(
            "/collab/api/comments", json={"target": LINE, "body": "x"}
        ).status_code
        == 404
    )


# ---- Attribution and ownership ----


def test_author_fields_follow_the_actor():
    assert collab.author_fields() == {}
    collab.set_actor(ANNA)
    assert collab.author_fields() == {
        "created_by": "user:00000000000000aa",
        "author": "Anna",
    }


def test_a_persons_mark_carries_their_name_and_agents_leave_it_alone():
    import transcripts

    marks: list[dict[str, Any]] = []
    collab.set_actor(ANNA)
    transcripts.upsert_marks(marks, ["P01:1"], "quote", None)
    assert marks[0]["created_by"] == "user:00000000000000aa"
    assert marks[0]["author"] == "Anna"
    # An agent never touches a mark it did not make.
    touched, created = transcripts.upsert_marks(
        marks, ["P01:1", "P01:2"], "insight", None, created_by="agent:probe"
    )
    assert created == 1
    assert [m["segment_id"] for m in touched] == ["P01:2"]
    assert marks[0]["category"] == "quote"
    assert marks[1]["created_by"] == "agent:probe"
    assert "author" not in marks[1]
    # Another person may still change it: people stay last-write-wins.
    collab.set_actor(BEN)
    transcripts.upsert_marks(marks, ["P01:1"], "pain_point", None)
    assert marks[0]["category"] == "pain_point"
    assert marks[0]["author"] == "Anna"


def test_solo_marks_carry_no_author():
    import transcripts

    marks: list[dict[str, Any]] = []
    transcripts.upsert_marks(marks, ["P01:1"], "quote", None)
    assert "created_by" not in marks[0]
    assert "author" not in marks[0]


def test_owner_refusal_names_only_another_person():
    theirs = {"created_by": "user:00000000000000bb", "author": "Ben"}
    assert collab.owner_refusal(theirs) == ""
    collab.set_actor(ANNA)
    assert collab.owner_refusal(theirs) == "Ben"
    assert (
        collab.owner_refusal({"created_by": "user:00000000000000aa", "author": "Anna"})
        == ""
    )
    # Agent-made and unsigned records have no person to ask.
    assert collab.owner_refusal({"created_by": "agent:probe"}) == ""
    assert collab.owner_refusal({}) == ""


def test_a_busy_slot_names_who_started_the_job(monkeypatch):
    monkeypatch.setitem(server._busy_slots, "reel", False)
    collab.set_actor(BEN)
    token = server._try_claim_busy("reel")
    try:
        assert server._busy_message("reel", "A reel build is already in progress") == (
            "A reel build is already in progress (started by Ben)"
        )
    finally:
        server._release_busy("reel", token)
    collab.set_actor(None)
    token = server._try_claim_busy("reel")
    try:
        assert server._busy_message("reel", "Busy") == "Busy"
    finally:
        server._release_busy("reel", token)


def test_creation_sites_stamp_the_author():
    root = Path(server.__file__).parent
    for name, count in (
        # A new mark, and a person taking over an agent's mark.
        ("transcripts.py", 2),
        ("transcripts_server.py", 1),
        ("screenspace_server.py", 3),
        ("composer_server.py", 2),
    ):
        source = (root / name).read_text(encoding="utf-8")
        assert source.count("collab.author_fields()") == count, name
    screenspace = (root / "screenspace_server.py").read_text(encoding="utf-8")
    assert 'reason="not_owner", owner=owner' in screenspace
    assert 'request.args.get("force") != "1"' in screenspace


def test_maker_badge_and_forced_dismiss_are_wired():
    web = Path(server.__file__).parent.parent / "assets" / "web"
    utils_js = (web / "utils.js").read_text(encoding="utf-8")
    assert "return window.ClipgenCollab.makerEl(by.slice(5), author);" in utils_js
    tasks = (web / "screenspace-tasks.js").read_text(encoding="utf-8")
    assert "agentBadge(task.created_by, task.author)" in tasks
    assert '"&force=1"' in tasks
    assert 'err.body.reason === "not_owner"' in tasks
    assert "agentBadge(markObj.created_by, markObj.author)" in (
        web / "transcripts.js"
    ).read_text(encoding="utf-8")


# ---- Activity feed ----


def test_feed_merges_comments_resolves_jobs_and_agent_calls(client, monkeypatch):
    import agent_tools

    first = collab_comments.add_comment(
        ANNA, LINE, "Why here? @Ben", mentions=[BEN["id"]]
    )
    collab_comments.add_comment(BEN, None, "Wrong page.", root=first["id"])
    collab_comments.set_resolved(first["id"], BEN, True)
    collab.add_activity(
        "scan",
        "color: toolbar finished",
        owner="Ben",
        target={"kind": "screenspace-task", "id": "ss_1"},
    )
    monkeypatch.setattr(
        agent_tools,
        "recent_activity",
        lambda _since=0: [
            {
                "seq": 4,
                "at": "2000-01-01T00:00:00+00:00",
                "actor": "agent:probe",
                "tool": "start_scan",
                "ok": False,
            }
        ],
    )
    items = client.get("/collab/api/activity").get_json()["items"]
    kinds = [item["kind"] for item in items]
    assert sorted(kinds) == ["agent", "comment", "reply", "resolve", "scan"]
    # Newest first; the old agent call sinks to the bottom.
    assert kinds[-1] == "agent"
    assert [item["ts"] for item in items] == sorted(
        (i["ts"] for i in items), reverse=True
    )
    comment = next(item for item in items if item["kind"] == "comment")
    assert comment["actor"] == "Anna"
    assert comment["actor_id"] == ANNA["id"]
    assert comment["mentions"] == [BEN["id"]]
    assert comment["target"]["id"] == "P01:1"
    resolve = next(item for item in items if item["kind"] == "resolve")
    assert resolve["actor"] == "Ben"
    agent = items[-1]
    assert (
        agent["actor"] == "probe"
        and agent["text"] == "start_scan"
        and agent["failed"] is True
    )


def test_activity_is_kept_only_while_sharing_is_on(monkeypatch):
    collab.add_activity("scan", "ignored")
    assert collab.recent_activity() == []
    monkeypatch.setattr(config, "COLLAB_ENABLED", True)
    collab.set_actor(ANNA)
    collab.add_activity("scan", "color: toolbar finished")
    entry = collab.recent_activity()[0]
    assert (
        entry["kind"] == "scan"
        and entry["actor"] == "Anna"
        and entry["id"].startswith("act_")
    )
    assert collab.versions()["activity"] == 1
    # A study switch is news too.
    collab.announce_study()
    assert [e["kind"] for e in collab.recent_activity()] == ["scan", "study"]


def test_known_users_are_remembered_for_mentions(client):
    import collab_server

    collab_server._remember_user(ANNA)
    collab_server._remember_user(BEN)
    conn = collab.join(BEN, "tabben01", lambda _m: None)
    try:
        users = {
            u["name"]: u for u in client.get("/collab/api/users").get_json()["users"]
        }
    finally:
        collab.leave(conn)
    assert users["Anna"]["online"] is False
    assert users["Ben"]["online"] is True
    assert users["Ben"]["hue"] == 40


def test_feed_replaces_the_agent_chip_and_keeps_its_contracts():
    web = Path(server.__file__).parent.parent / "assets" / "web"
    topnav = (web / "topnav.js").read_text(encoding="utf-8")
    assert (
        'if (agentAccess && !document.documentElement.hasAttribute("data-collab")) {'
        in topnav
    )
    feed = (web / "collab-feed.js").read_text(encoding="utf-8")
    code = feed[feed.index("(function () {") :]
    assert "innerHTML" not in code
    assert 'register([{ id: "collab.activity", handler: toggle }])' in code
    assert 'document.addEventListener("keydown"' not in code
    comments = (web / "collab-comments.js").read_text(encoding="utf-8")
    assert "mentions: mentionIds(text)" in comments


# ---- Conflict protection ----


def test_revisions_follow_saves_and_name_the_last_editor(monkeypatch):
    # Solo: no revision moves and nothing is ever stale.
    assert collab.revise("workflows/b1") == 0
    assert collab.stale("workflows/b1", 0) is None
    monkeypatch.setattr(config, "COLLAB_ENABLED", True)
    assert collab.stale("workflows/b1", 0) is None
    collab.set_actor(BEN)
    assert collab.revise("workflows/b1") == 1
    assert collab.revision("workflows/b1") == 1
    assert collab.stale("workflows/b1", 1) is None
    assert collab.stale("workflows/b1", 0) == {"rev": 1, "by": "Ben"}
    # A save that names no revision (the CLI, an old tab) is never refused.
    assert collab.stale("workflows/b1", None) is None
    assert collab.stale("workflows/b1", True) is None


def test_a_stale_blueprint_save_is_refused_but_a_pan_is_not(client):
    created = client.post("/workflows/api/blueprints", json={"name": "Flow"}).get_json()
    bp_id = created["blueprint"]["id"]
    listed = client.get("/workflows/api/blueprints").get_json()["blueprints"]
    assert next(b for b in listed if b["id"] == bp_id)["rev"] == 0

    node = {"id": "n1", "type": "note", "params": {}, "position": {"x": 0, "y": 0}}
    first = client.put(
        f"/workflows/api/blueprints/{bp_id}",
        json={"nodes": [node], "edges": [], "base_rev": 0},
    )
    assert first.status_code == 200
    assert first.get_json()["rev"] == 1

    # Ben still holds revision 0 and saves a different graph.
    client.set_cookie(collab.COOKIE, BEN_COOKIE)
    stale = client.put(
        f"/workflows/api/blueprints/{bp_id}",
        json={"nodes": [], "edges": [], "base_rev": 0},
    )
    assert stale.status_code == 409
    body = stale.get_json()
    assert body["reason"] == "stale" and body["rev"] == 1 and body["by"] == "Anna"
    kept = client.get("/workflows/api/blueprints").get_json()["blueprints"]
    assert next(b for b in kept if b["id"] == bp_id)["nodes"] == [node]

    # A viewport-only save changes no graph, so it cannot conflict.
    pan = client.put(
        f"/workflows/api/blueprints/{bp_id}",
        json={"viewport": {"x": 5, "y": 5, "zoom": 1}, "base_rev": 0},
    )
    assert pan.status_code == 200
    assert pan.get_json()["rev"] == 1
    # "Keep mine": the same save, naming the revision the refusal reported.
    forced = client.put(
        f"/workflows/api/blueprints/{bp_id}",
        json={"nodes": [], "edges": [], "base_rev": 1},
    )
    assert forced.status_code == 200
    assert forced.get_json()["rev"] == 2


def test_a_solo_blueprint_save_ignores_revisions(client, monkeypatch):
    monkeypatch.setattr(config, "COLLAB_ENABLED", False)
    created = client.post("/workflows/api/blueprints", json={"name": "Flow"}).get_json()
    bp_id = created["blueprint"]["id"]
    reply = client.put(
        f"/workflows/api/blueprints/{bp_id}",
        json={"nodes": [], "edges": [], "base_rev": 9},
    )
    assert reply.status_code == 200


def test_stale_notes_are_refused(client, monkeypatch):
    import screenspace_server

    monkeypatch.setattr(screenspace_server, "_participant_exists", lambda _pid: True)
    monkeypatch.setattr(screenspace_server, "_do_persist", lambda **_kw: None)
    assert client.get("/screenspace/api/participants/P01/notes").get_json()["rev"] == 0
    saved = client.put(
        "/screenspace/api/participants/P01/notes",
        json={"notes": "Anna's", "base_rev": 0},
    )
    assert saved.get_json()["rev"] == 1
    client.set_cookie(collab.COOKIE, BEN_COOKIE)
    stale = client.put(
        "/screenspace/api/participants/P01/notes",
        json={"notes": "Ben's", "base_rev": 0},
    )
    assert stale.status_code == 409
    assert stale.get_json()["by"] == "Anna"
    assert (
        client.get("/screenspace/api/participants/P01/notes").get_json()["notes"]
        == "Anna's"
    )


def test_offsets_merge_only_the_participants_a_client_changed(client):
    full = client.put(
        "/overview/api/convergence/offsets",
        json={"offsets": {"P01": {"sheet": 3.0}, "P02": {"sheet": 4.0}}},
    )
    assert full.get_json()["offsets"] == {"P01": {"sheet": 3.0}, "P02": {"sheet": 4.0}}
    # Ben's map still has the old P01, but he only touched P02.
    partial = client.put(
        "/overview/api/convergence/offsets",
        json={
            "offsets": {"P01": {"sheet": 99.0}, "P02": {"sheet": 7.0}},
            "participants": ["P02"],
        },
    )
    assert partial.get_json()["offsets"] == {
        "P01": {"sheet": 3.0},
        "P02": {"sheet": 7.0},
    }
    # Clearing a touched participant removes just theirs.
    cleared = client.put(
        "/overview/api/convergence/offsets",
        json={"offsets": {}, "participants": ["P02"]},
    )
    assert cleared.get_json()["offsets"] == {"P01": {"sheet": 3.0}}


def test_conflict_protection_is_wired_in_the_browser():
    web = Path(server.__file__).parent.parent / "assets" / "web"
    workflows = (web / "workflows.js").read_text(encoding="utf-8")
    assert 'if (bp && typeof bp.rev === "number") body.base_rev = bp.rev;' in workflows
    assert 'err.body.reason === "stale"' in workflows
    # A shared blueprint never carries one person's pan to the others.
    assert (
        'setStoredUIMapEntry("workflows", "viewports", state.activeBlueprintId, state.viewport);'
        in workflows
    )
    assert "body.viewport = state.viewport;" in workflows
    notes = (web / "screenspace.js").read_text(encoding="utf-8")
    assert "body.base_rev = state.notesRev;" in notes
    convergence = (web / "overview-convergence.js").read_text(encoding="utf-8")
    assert "body.participants = Object.keys(cvState.dirtyPids);" in convergence
