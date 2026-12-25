"""Workflows node catalog: declarative registry + typed-port adapters.

``NodeContext`` (the run-wide context handed to every executor), ``NODE_TYPES``
(the node registry of typed ports + param schema, fed to ``/api/catalog`` by
``serialize_catalog``), ``BUILTIN_STASHES``, the source-descriptor helpers, and
the pure ``ADAPTERS`` coercion table.

**Wiring caveat:** the detector and collection-algebra node types and every node's
``execute`` key are attached by ``workflows.py`` at import time, which mutates the
``NODE_TYPES`` dict imported from here. Import ``workflows``, not this module,
before running graphs — on its own this is an unwired catalog.
"""

from __future__ import annotations

import threading
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, NotRequired, TypedDict, cast

import config
import utils

# ---------------------------------------------------------------------------
# Execution context
# ---------------------------------------------------------------------------


@dataclass
class NodeContext:
    """Run-wide context handed to every node executor.

    Carries launch context (output dir + optional sheet) plus the uniform
    progress and cancellation seams. Executors forward ``cancel_flag`` to
    scan/clip callees and ``cancel_event`` to thinking-agent callees — the dual
    contract the backend functions already expose (see
    ``plans/archive/WORKFLOWS-PLAN.md`` and AGENTS.md). ``WorkflowRunner`` builds
    one ``NodeContext`` per run; tests construct it directly.
    """

    input_dir: Path
    output_dir: Path
    sheet_context: Any = None
    worksheet: Any = None
    on_progress: Callable[[float], None] = lambda _fraction: None
    cancel_event: threading.Event = field(default_factory=threading.Event)

    def cancel_flag(self) -> bool:
        """Predicate form of the cancel signal (scan/clip callees want this)."""
        return self.cancel_event.is_set()

    def resolve_videos(self, participant: str) -> list[str]:
        """Return a participant's ordered source video path(s), or ``[]`` if none.

        Honours ``config.FILENAME_OVERRIDES``. Multi-part participants return all
        parts in timeline order.
        """
        import files

        record = files.find_participant_record(None, participant)
        return list(record["video_paths"]) if record and record.get("has_video") else []


# ---------------------------------------------------------------------------
# Node catalog: modelled on ``thinking_agents.AGENTS``; adding a node needs no
# frontend edits
# ---------------------------------------------------------------------------


class Port(TypedDict):
    """A typed input/output socket on a node. ``optional`` inputs may be unwired."""

    name: str
    type: str
    optional: NotRequired[bool]


class ParamSpec(TypedDict):
    """A node parameter the frontend renders an editor for."""

    name: str
    type: str  # number | string | enum | bool | participant | region | ...
    default: Any
    label: NotRequired[str]
    choices: NotRequired[list[Any]]
    min: NotRequired[float]
    max: NotRequired[float]
    # Empty means a guaranteed no-op; the validation panel errors and disables Run.
    required: NotRequired[bool]
    # {"param": <sibling>, "equals": v} or {"param": <sibling>, "not": v}; hides
    # the row, executor still defaults.
    showIf: NotRequired[dict[str, Any]]
    # Field-enum choices that compare numerically; the paired value editor and
    # validation constrain to numbers.
    numericChoices: NotRequired[list[str]]
    # Sibling enum whose numericChoices decide whether this string input
    # constrains to numbers.
    numericFor: NotRequired[str]
    # Static completion suggestions (rendered as a datalist; input stays free).
    suggestions: NotRequired[list[str]]
    # Dynamic completion source the frontend resolves ("llm-models" → GET
    # ../api/models); input stays free.
    datalist: NotRequired[str]


class NodeType(TypedDict):
    """One node in the catalog. ``execute`` is bound in the executors section below."""

    id: str
    label: str
    description: str  # one-line palette tooltip / on-card help text
    domain: str  # artifact | screenspace | transcript | thinking | control
    category: str  # human-facing palette group label
    inputs: list[Port]
    outputs: list[Port]
    params: list[ParamSpec]
    requires: list[str]  # subset of {"sheet", "videoDir"}
    execute: NotRequired[Callable[..., dict[str, Any]]]
    # Hidden from the palette, kept in the catalog (the per-detector ss_<tool>
    # nodes).
    hidden: NotRequired[bool]
    # Detector usable as a Multitool step; the frontend's step list derives from this.
    multitoolStep: NotRequired[bool]
    # AI switch that blocks the node: "ai" or "transcription".
    ai: NotRequired[str]
    # Narrows ``ai`` to some values of one param: {param, values, default}.
    aiWhen: NotRequired[dict[str, Any]]


# Thinking nodes' model override; a string, not an enum, since installed models
# vary per machine.
_LLM_MODEL_PARAM: ParamSpec = {
    "name": "model",
    "type": "string",
    "default": "",
    "label": "AI model (blank = default)",
    "datalist": "llm-models",
}


# Pads omit "min" so negatives (trim inward) are accepted; max_duration 0 = no cap.
_PAD_PARAMS: list[ParamSpec] = [
    {"name": "pad_start", "type": "number", "default": 0, "label": "Pad start (s)"},
    {"name": "pad_end", "type": "number", "default": 0, "label": "Pad end (s)"},
    {
        "name": "max_duration",
        "type": "number",
        "default": 0,
        "min": 0,
        "label": "Max duration (s, 0 = none)",
    },
]

_GATE_OP_PARAM: ParamSpec = {
    "name": "op",
    "type": "enum",
    "default": ">=",
    "choices": [">=", ">", "<=", "<", "==", "!="],
    "label": "Comparison",
}


# Keyed by id so the frontend can iterate the palette and look up placed nodes.
NODE_TYPES: dict[str, NodeType] = {
    # ---- Sources ----
    "video_source": {
        "id": "video_source",
        "label": "Video Source",
        "description": "A participant's source video, picked from the video directory.",
        "domain": "artifact",
        "category": "Source",
        "inputs": [],
        "outputs": [
            {"name": "video", "type": "video"},
            {"name": "participant", "type": "participant"},
        ],
        "params": [
            {
                "name": "participant",
                "type": "participant",
                "default": "",
                "label": "Participant",
                "required": True,
            },
        ],
        "requires": ["videoDir"],
    },
    "sheet_selection": {
        "id": "sheet_selection",
        "label": "Sheet Selection",
        "description": "Clip records pulled from the spreadsheet by a cell, line, or category selector.",
        "domain": "artifact",
        "category": "Source",
        "inputs": [],
        "outputs": [{"name": "clips", "type": "clipRecords"}],
        "params": [
            {
                "name": "selector",
                "type": "string",
                "default": "",
                "label": "Selector (cells/lines/category)",
            },
        ],
        "requires": ["sheet"],
    },
    "time_range": {
        "id": "time_range",
        "label": "Time Range",
        "description": "Manually entered start–end time ranges to drive downstream clips.",
        "domain": "artifact",
        "category": "Source",
        "inputs": [],
        "outputs": [{"name": "timeRange", "type": "timeRange"}],
        "params": [
            {
                "name": "ranges",
                "type": "string",
                "default": "",
                "label": "Ranges (e.g. 1:23-1:45, 2:00-2:30)",
                "required": True,
            },
        ],
        "requires": [],
    },
    "region": {
        "id": "region",
        "label": "Region",
        "description": "A named screen region that scopes Screenspace detection to part of the frame.",
        "domain": "screenspace",
        "category": "Source",
        "inputs": [],
        "outputs": [{"name": "region", "type": "region"}],
        "params": [
            {"name": "name", "type": "region", "default": "", "label": "Region name"},
        ],
        "requires": ["videoDir"],
    },
    # ---- Transcript ----
    "transcribe": {
        "id": "transcribe",
        "ai": "transcription",
        "label": "Transcribe",
        "description": "Transcribe a video's audio into a timestamped transcript and segments.",
        "domain": "transcript",
        "category": "Transcript",
        "inputs": [{"name": "video", "type": "video"}],
        "outputs": [
            {"name": "transcript", "type": "transcript"},
            {"name": "segments", "type": "segments"},
        ],
        "params": [
            {
                "name": "model",
                "type": "enum",
                "default": config.TRANSCRIBE_MODEL,
                "choices": [
                    "tiny",
                    "base",
                    "small",
                    "medium",
                    "large-v3-turbo",
                    "distil-large-v3",
                    "large-v3",
                ],
                "label": "Whisper model",
            },
            {
                "name": "language",
                "type": "string",
                "default": "auto",
                "label": "Language",
                # ISO 639-1 codes for the common cases; free text covers the rest.
                "suggestions": [
                    "auto",
                    "en",
                    "sv",
                    "da",
                    "no",
                    "fi",
                    "de",
                    "fr",
                    "es",
                    "it",
                    "pt",
                    "nl",
                    "pl",
                    "ja",
                    "zh",
                ],
            },
            {
                "name": "speakers",
                "type": "enum",
                "default": "default",
                "choices": ["default", "on", "off"],
                # default follows TRANSCRIBE_SPEAKERS; on/off force it per node.
                "label": "Speakers",
            },
        ],
        "requires": ["videoDir"],
    },
    "find_word": {
        "id": "find_word",
        "label": "Find Word",
        "description": "Find a word or phrase in transcript segments and emit its time ranges.",
        "domain": "transcript",
        "category": "Transcript",
        "inputs": [{"name": "segments", "type": "segments"}],
        "outputs": [
            {"name": "timeRange", "type": "timeRange"},
            {"name": "timestamps", "type": "timestamps"},
        ],
        "params": [
            {
                "name": "word",
                "type": "string",
                "default": "",
                "label": "Word or phrase",
                "required": True,
            },
            {
                "name": "pad",
                "type": "number",
                "default": 2,
                "min": 0,
                "max": 30,
                "label": "Pad (seconds)",
            },
        ],
        "requires": [],
    },
    "transcript_marks": {
        "id": "transcript_marks",
        "label": "Transcript Marks",
        "description": "Read the participant's marked transcript lines (from the Transcripts page) as time ranges.",
        "domain": "transcript",
        "category": "Transcript",
        "inputs": [{"name": "video", "type": "video"}],
        "outputs": [
            {"name": "timeRange", "type": "timeRange"},
            {"name": "timestamps", "type": "timestamps"},
        ],
        "params": [
            {
                "name": "category",
                "type": "enum",
                "default": "",
                "choices": [""] + sorted(config.MARK_CATEGORIES),
                "label": "Category (blank = all)",
            },
            {
                "name": "pad",
                "type": "number",
                "default": 2,
                "min": 0,
                "max": 30,
                "label": "Pad (seconds)",
            },
        ],
        "requires": ["videoDir"],
    },
    "transcript_export": {
        "id": "transcript_export",
        "label": "Transcript Export",
        "description": "Write a transcript file (Markdown, SRT, or VTT) from a transcript or segments.",
        "domain": "transcript",
        "category": "Transcript",
        "inputs": [
            {"name": "transcript", "type": "transcript", "optional": True},
            {"name": "segments", "type": "segments", "optional": True},
        ],
        "outputs": [{"name": "artifacts", "type": "artifacts"}],
        "params": [
            {
                "name": "format",
                "type": "enum",
                "default": "md",
                "choices": ["md", "srt", "vtt"],
                "label": "Format",
            },
        ],
        "requires": [],
    },
    # ---- Thinking (local LLM) ----
    "summarize": {
        "id": "summarize",
        "ai": "ai",
        "label": "Summarize",
        "description": "Summarize a transcript into a paragraph and key bullet points.",
        "domain": "thinking",
        "category": "Thinking",
        "inputs": [{"name": "transcript", "type": "transcript"}],
        "outputs": [{"name": "summary", "type": "summary"}],
        "params": [_LLM_MODEL_PARAM],
        "requires": [],
    },
    "citations": {
        "id": "citations",
        "ai": "ai",
        "label": "Citations",
        "description": "Link summary claims back to the transcript segments that support them.",
        "domain": "thinking",
        "category": "Thinking",
        "inputs": [
            {"name": "summary", "type": "summary"},
            {"name": "segments", "type": "segments"},
        ],
        "outputs": [{"name": "citations", "type": "citations"}],
        "params": [_LLM_MODEL_PARAM],
        "requires": [],
    },
    "friction": {
        "id": "friction",
        "ai": "ai",
        "label": "Friction",
        "description": "Score transcript segments for usability friction and surface the rough moments.",
        "domain": "thinking",
        "category": "Thinking",
        "inputs": [
            {"name": "segments", "type": "segments"},
            {"name": "summary", "type": "summary", "optional": True},
        ],
        "outputs": [{"name": "friction", "type": "friction"}],
        "params": [_LLM_MODEL_PARAM],
        "requires": [],
    },
    "report": {
        "id": "report",
        "ai": "ai",
        "label": "Report",
        "description": "Synthesize a per-participant mini-report from the summary plus sheet observations and transcript marks.",
        "domain": "thinking",
        "category": "Thinking",
        "inputs": [
            {"name": "summary", "type": "summary"},
            # Supplies the participant id that scopes cited observations/marks;
            # without it, summary only.
            {"name": "video", "type": "video", "optional": True},
        ],
        "outputs": [{"name": "report", "type": "report"}],
        "params": [_LLM_MODEL_PARAM],
        "requires": [],
    },
    # ---- Screenspace ----
    # ``workflows`` adds the ss_<tool> nodes, built from ``_DETECTOR_FIELDS``.
    "multitool": {
        "id": "multitool",
        "label": "Multitool",
        "description": "Chain two or more per-frame detectors, matching frames where all of them fire.",
        "domain": "screenspace",
        "category": "Screenspace",
        "inputs": [
            {"name": "video", "type": "video"},
            {"name": "region", "type": "region", "optional": True},
        ],
        "outputs": [{"name": "events", "type": "events"}],
        "params": [
            {
                "name": "steps",
                "type": "step-list",
                "default": [],
                "label": "Steps (≥2, chained per frame)",
            },
        ],
        "requires": ["videoDir"],
    },
    "timelapse": {
        "id": "timelapse",
        "label": "Timelapse",
        "description": "Condense a video into a sped-up timelapse clip or GIF.",
        "domain": "screenspace",
        "category": "Screenspace",
        "inputs": [
            {"name": "video", "type": "video"},
            {"name": "region", "type": "region", "optional": True},
        ],
        "outputs": [{"name": "artifacts", "type": "artifacts"}],
        "params": [
            {
                "name": "speedup_factor",
                "type": "number",
                "default": 10.0,
                "min": 1,
                "label": "Speed-up ×",
            },
            {
                "name": "output_format",
                "type": "enum",
                "default": "mp4",
                "choices": ["mp4", "gif"],
                "label": "Format",
            },
            {
                "name": "sample_interval",
                "type": "number",
                "default": 0.0,
                "min": 0,
                "label": "Sample interval (s)",
            },
        ],
        "requires": ["videoDir"],
    },
    "heatmap": {
        "id": "heatmap",
        "label": "Heatmap",
        "description": "Render a heatmap image from detector events (match the upstream detector style).",
        "domain": "screenspace",
        "category": "Screenspace",
        "inputs": [{"name": "events", "type": "events"}],
        "outputs": [{"name": "artifacts", "type": "artifacts"}],
        "params": [
            {
                "name": "style",
                "type": "enum",
                "default": "auto",
                "choices": ["auto", "template", "flow", "change", "attention"],
                "label": "Style (auto = match upstream detector)",
            },
            {
                "name": "output",
                "type": "enum",
                "default": "image",
                "choices": ["image", "gif", "rolling_gif"],
                "label": "Output",
            },
            {
                "name": "frames",
                "type": "number",
                "default": 24,
                "min": 2,
                "label": "GIF frames",
                "showIf": {"param": "output", "not": "image"},
            },
            {
                "name": "window",
                "type": "number",
                "default": 6,
                "min": 1,
                "label": "Rolling window (frames)",
                "showIf": {"param": "output", "equals": "rolling_gif"},
            },
        ],
        "requires": ["videoDir"],
    },
    # ---- Artifact ----
    "highlights": {
        "id": "highlights",
        "label": "Highlights",
        "description": "Score clips by severity, uniqueness, and annotations, keeping the best within a time budget.",
        "domain": "artifact",
        "category": "Artifact",
        "inputs": [{"name": "clips", "type": "clipRecords"}],
        "outputs": [{"name": "clips", "type": "clipRecords"}],
        "params": [
            {
                "name": "budget",
                "type": "number",
                "default": config.HIGHLIGHTS_REEL_DURATION_SECONDS,
                "min": 1,
                "label": "Budget (seconds)",
            },
        ],
        "requires": [],
    },
    "make_clips": {
        "id": "make_clips",
        "label": "Make Clips",
        "description": "Cut clips, screenshots, or GIFs from clip records, a video, or time ranges.",
        "domain": "artifact",
        "category": "Artifact",
        "inputs": [
            {"name": "clips", "type": "clipRecords", "optional": True},
            {"name": "video", "type": "video", "optional": True},
            {"name": "timeRange", "type": "timeRange", "optional": True},
        ],
        "outputs": [{"name": "artifacts", "type": "artifacts"}],
        "params": [
            {
                "name": "description",
                "type": "string",
                "default": "",
                "label": "Description",
            },
            {
                "name": "output_format",
                "type": "enum",
                "default": "clip",
                "choices": ["clip", "screen", "gif"],
                "label": "Output format",
            },
            {
                "name": "titlecards",
                "type": "bool",
                "default": False,
                "label": "Titlecards",
            },
            {
                "name": "titlecard_duration",
                "type": "number",
                "default": config.TITLECARD_DURATION_SECONDS,
                "min": 1,
                "max": 30,
                "label": "Titlecard duration (s)",
                "showIf": {"param": "titlecards", "equals": True},
            },
            *_PAD_PARAMS,
        ],
        "requires": ["videoDir"],
    },
    "interval_captures": {
        "id": "interval_captures",
        "label": "Interval Captures",
        "description": "Sample a screenshot or GIF at a fixed interval across the video (or each input time range).",
        "domain": "artifact",
        "category": "Artifact",
        "inputs": [
            {"name": "video", "type": "video"},
            {"name": "timeRange", "type": "timeRange", "optional": True},
        ],
        "outputs": [{"name": "artifacts", "type": "artifacts"}],
        "params": [
            {
                "name": "interval",
                "type": "number",
                "default": config.GALLERY_INTERVAL_SECONDS,
                "min": 0.2,
                "label": "Interval (s)",
                "required": True,
            },
            {
                "name": "output_format",
                "type": "enum",
                "default": "screen",
                "choices": ["screen", "gif"],
                "label": "Output format",
            },
            {
                "name": "gif_duration",
                "type": "number",
                "default": config.GALLERY_GIF_DURATION_SECONDS,
                "min": 1,
                "label": "GIF duration (s)",
                "showIf": {"param": "output_format", "equals": "gif"},
            },
        ],
        "requires": ["videoDir"],
    },
    "build_reel": {
        "id": "build_reel",
        "label": "Build Reel",
        "description": "Concatenate clips into a single reel video plus a manifest.",
        "domain": "artifact",
        "category": "Artifact",
        "inputs": [{"name": "clips", "type": "clipRecords"}],
        "outputs": [
            {"name": "artifacts", "type": "artifacts"},
            {"name": "manifest", "type": "manifest"},
        ],
        "params": [
            {"name": "name", "type": "string", "default": "reel", "label": "Reel name"},
            {
                "name": "chronological",
                "type": "bool",
                "default": False,
                "label": "Chronological order",
            },
            *_PAD_PARAMS,
        ],
        "requires": ["videoDir"],
    },
    "post_process": {
        "id": "post_process",
        "label": "Post-process Video",
        "description": "Embed subtitles, normalize audio, remux for browser seeking, or write a size-capped copy of the source video.",
        "domain": "artifact",
        "category": "Artifact",
        "inputs": [
            {"name": "video", "type": "video"},
            # Embed-subtitles takes its cues from a wired transcript; the other
            # operations ignore this port.
            {"name": "transcript", "type": "transcript", "optional": True},
        ],
        "outputs": [
            # Pass-through video (repointed at copies) lets post-processing chain
            # ahead of transcription or cutting.
            {"name": "video", "type": "video"},
            {"name": "artifacts", "type": "artifacts"},
        ],
        "params": [
            {
                "name": "operation",
                "type": "enum",
                "default": "embed_subtitles",
                "choices": [
                    "embed_subtitles",
                    "normalize_audio",
                    "remux_faststart",
                    "compress",
                ],
                "label": "Operation",
            },
            {
                "name": "default_track",
                "type": "bool",
                "default": True,
                "label": "Default subtitle track",
                "showIf": {"param": "operation", "equals": "embed_subtitles"},
            },
            {
                "name": "target_mb",
                "type": "number",
                "default": 100,
                "min": 1,
                "label": "Target size (MB)",
                "showIf": {"param": "operation", "equals": "compress"},
            },
        ],
        "requires": ["videoDir"],
    },
    "data_export": {
        "id": "data_export",
        "label": "Data Export",
        "description": "Export events and segments as analysis-ready JSON/CSV tables (plus optional pins/friction tables from the app manifests).",
        "domain": "artifact",
        "category": "Artifact",
        "inputs": [
            {"name": "events", "type": "events", "optional": True},
            {"name": "segments", "type": "segments", "optional": True},
        ],
        "outputs": [{"name": "artifacts", "type": "artifacts"}],
        "params": [
            {
                "name": "format",
                "type": "enum",
                "default": "both",
                "choices": ["both", "json", "csv"],
                "label": "Format",
            },
            # These tables read the on-disk Screenspace/Transcripts manifests, not
            # wires; opt-in so defaults follow wiring.
            {
                "name": "include_pins",
                "type": "bool",
                "default": False,
                "label": "Include calibration pins",
            },
            {
                "name": "include_friction",
                "type": "bool",
                "default": False,
                "label": "Include friction tables",
            },
        ],
        "requires": [],
    },
    "timeline_viewer": {
        "id": "timeline_viewer",
        "label": "Timeline Viewer",
        "description": "Bundle artifacts, events, and segments into a standalone timeline HTML viewer.",
        "domain": "artifact",
        "category": "Artifact",
        "inputs": [
            {"name": "artifacts", "type": "artifacts", "optional": True},
            {"name": "events", "type": "events", "optional": True},
            {"name": "segments", "type": "segments", "optional": True},
        ],
        "outputs": [{"name": "viewer", "type": "viewerHtml"}],
        "params": [],
        "requires": [],
    },
    "gallery_viewer": {
        "id": "gallery_viewer",
        "label": "Gallery Viewer",
        "description": "Bundle screenshot/GIF artifacts into a standalone gallery HTML viewer.",
        "domain": "artifact",
        "category": "Artifact",
        "inputs": [{"name": "artifacts", "type": "artifacts"}],
        "outputs": [{"name": "viewer", "type": "viewerHtml"}],
        "params": [],
        "requires": [],
    },
    # ---- Control ----
    # No standalone measure node: gates fuse measure+compare; nothing else
    # consumes a measurement.
    "gate": {
        "id": "gate",
        "label": "Gate",
        "description": "Compare a scalar (e.g. a video's duration via the adapter) to a threshold to allow or skip downstream nodes.",
        "domain": "control",
        "category": "Control",
        "inputs": [{"name": "value", "type": "scalar"}],
        # ``pass`` carries no data; it wires into any node's universal ``__gate__``
        # control input.
        "outputs": [{"name": "pass", "type": "control"}],
        "params": [
            _GATE_OP_PARAM,
            {"name": "threshold", "type": "number", "default": 0, "label": "Threshold"},
        ],
        "requires": [],
    },
    "gate_collection": {
        "id": "gate_collection",
        "label": "Threshold Gate",
        "description": "Measure events, clips, or segments and gate downstream nodes on the result (Measure + Gate in one node).",
        "domain": "control",
        "category": "Control",
        "inputs": [
            {"name": "events", "type": "events", "optional": True},
            {"name": "clips", "type": "clipRecords", "optional": True},
            {"name": "segments", "type": "segments", "optional": True},
        ],
        # ``pass`` gates exactly like the plain Gate's output (see that node).
        "outputs": [{"name": "pass", "type": "control"}],
        "params": [
            {
                "name": "metric",
                "type": "enum",
                "default": "count",
                "choices": ["count", "max_confidence", "total_duration"],
                "label": "Metric",
            },
            _GATE_OP_PARAM,
            {"name": "threshold", "type": "number", "default": 0, "label": "Threshold"},
        ],
        "requires": [],
    },
}


_DETECTOR_DESCRIPTIONS: dict[str, str] = {
    "text": "Detect when target text appears in the region via OCR.",
    "color": "Detect when a target color appears or covers enough of the region.",
    "change": "Detect visual change between frames in the region.",
    "similarity": "Detect frames matching a reference image sampled from the region.",
    "numbers": "Read numbers in the region via OCR and compare them to a target.",
    "template": "Detect a reference template (sampled from the region) appearing in the frame.",
    "shape": "Detect a reference shape's outline (sampled from the region) via scale-swept edge matching.",
    "flow": "Detect motion in the region via optical flow.",
    "scene": "Tag each frame with the captured reference screen it most resembles.",
    "inactivity": "Detect stretches of inactivity (no change) in the region.",
    "boundary": "Mark where the whole screen moves to a new period. Full-frame.",
    "attention": "Track predicted visual attention (saliency) and detect focus shifts. Full-frame.",
}

_AUTO: dict[str, Any] = {"default": 0, "min": 0}
_INTERVAL: dict[str, Any] = {"label": "Interval (s, 0=auto)"}
_AUTO_INTERVAL = {**_INTERVAL, "default": 0}
_REFERENCE: dict[str, Any] = {
    "type": "number",
    "default": 0,
    "min": 0,
    "label": "Reference time (s)",
}
_MATCH_RANGE: dict[str, dict[str, Any]] = {
    "min_matches": {},
    "max_matches": {"label": "Max matches (0=any)"},
}
_RANGE_ONLY = {"default": 0, "showIf": {"param": "operator", "equals": "range"}}


def _hsv_field(label: str, default: int, top: int) -> dict[str, Any]:
    return {"type": "number", "default": default, "min": 0, "max": top, "label": label}


# Each field's changes to the tool's schema; None drops a limit.
_DETECTOR_FIELDS: dict[str, dict[str, dict[str, Any]]] = {
    "text": {
        "search_string": {"default": "", "required": True},
        "fuzzy_threshold": {"default": 80, "max": 100},
        "interval": _INTERVAL,
    },
    "color": {
        "color_h": _hsv_field("Hue", 0, 179),
        "color_s": _hsv_field("Saturation", 0, 255),
        "color_v": _hsv_field("Value", 0, 255),
        "tol_h": _hsv_field("Hue tol", 10, 179),
        "tol_s": _hsv_field("Sat tol", 50, 255),
        "tol_v": _hsv_field("Val tol", 50, 255),
        "color_mode": {},
        "min_coverage": {},
        "interval": _AUTO_INTERVAL,
    },
    "change": {
        "threshold": {},
        "noise_threshold": {"max": None},
        "min_hold": {"max": None},
        "interval": _AUTO_INTERVAL,
    },
    "similarity": {
        "reference_seconds": _REFERENCE,
        "threshold": {},
        "interval": _AUTO_INTERVAL,
    },
    "numbers": {
        "operator": {
            "default": "gt",
            "choices": ["gt", "lt", "gte", "lte", "eq", "range"],
        },
        "target_value": {"showIf": {"param": "operator", "not": "range"}},
        "range_min": {**_RANGE_ONLY, "label": "Range min"},
        "range_max": {**_RANGE_ONLY, "label": "Range max"},
        "integers_only": {},
        "interval": _INTERVAL,
    },
    "template": {
        "reference_seconds": _REFERENCE,
        "threshold": {},
        "template_scale": {"min": 0, "max": None},
        **_MATCH_RANGE,
        "interval": _AUTO_INTERVAL,
    },
    "shape": {
        "reference_seconds": _REFERENCE,
        "threshold": {},
        "scale_min": {},
        "scale_max": {},
        "scale_steps": {},
        "scale_y_min": _AUTO,
        "scale_y_max": _AUTO,
        "scale_y_steps": _AUTO,
        **_MATCH_RANGE,
        "interval": _AUTO_INTERVAL,
    },
    "flow": {
        "magnitude_threshold": {},
        "min_hold": {"max": None},
        "interval": _AUTO_INTERVAL,
    },
    "scene": {
        "reference_seconds": _REFERENCE,
        "threshold": {"label": "Scene threshold"},
        "interval": _AUTO_INTERVAL,
    },
    "inactivity": {
        "threshold": {},
        "min_duration": _AUTO,
        "interval": _AUTO_INTERVAL,
    },
    "boundary": {
        "threshold": _AUTO,
        "min_gap": _AUTO,
        "metric": {"choices": ["hybrid", "phash", "scene"]},
        "interval": _AUTO_INTERVAL,
    },
    "attention": {
        "shift_threshold": {**_AUTO, "max": None},
        "ema_alpha": _AUTO,
        "interval": _AUTO_INTERVAL,
    },
}

# Labels that differ from Screenspace's; delete an entry to use Screenspace's.
_FIELD_LABELS: dict[str, str] = {
    "text.fuzzy_threshold": "Fuzzy match %",
    "color.min_coverage": "Min coverage",
    "change.threshold": "Change ratio",
    "change.noise_threshold": "Noise threshold",
    "similarity.threshold": "SSIM threshold",
    "numbers.integers_only": "Integers only",
    "template.threshold": "Match threshold",
    "template.template_scale": "Template scale",
    "shape.threshold": "Match threshold",
    "shape.scale_min": "Scale min",
    "shape.scale_max": "Scale max",
    "shape.scale_steps": "Scale steps",
    "shape.scale_y_min": "V scale min (0=linked)",
    "shape.scale_y_max": "V scale max (0=linked)",
    "shape.scale_y_steps": "V scale steps",
    "flow.magnitude_threshold": "Magnitude threshold",
    "inactivity.threshold": "Phash threshold",
    "boundary.threshold": "Threshold (0=auto)",
    "attention.shift_threshold": "Shift threshold (0=auto)",
    "attention.ema_alpha": "Smoothing α (0=auto)",
}


def node_ai_kind(node_type: str, params: dict[str, Any]) -> str | None:
    """The AI switch (``ai`` / ``transcription``) gating a node, or None."""
    spec = NODE_TYPES.get(node_type) or {}
    when = spec.get("aiWhen")
    if when:
        chosen = str(params.get(when["param"]) or when["default"])
        if chosen not in when["values"]:
            return None
    return spec.get("ai")


def serialize_catalog() -> list[dict[str, Any]]:
    """Return ``NODE_TYPES`` as ordered JSON-safe dicts (without ``execute``).

    Drives ``GET /workflows/api/catalog``. Deliberately *not* routed through
    ``utils.get_frontend_config`` — the catalog is large and Workflows-specific,
    and bolting it onto the shared config would pollute the
    ``tests/test_shared_constants`` contract.
    """
    return [
        {k: v for k, v in node.items() if k != "execute"}
        for node in NODE_TYPES.values()
    ]


def serialize_adapters() -> list[list[str]]:
    """Return the ``ADAPTERS`` keys as JSON-safe ``[src, dst, description]`` rows.

    Drives the ``adapters`` field of ``GET /workflows/api/catalog`` so the
    frontend's ``canConnect`` can accept the same coercions the runner applies
    (``_gather_inputs``), and so a coerced wire's tooltip can explain the
    transformation. Serving the table — rather than duplicating it in JS — keeps
    UI wire-validity in lockstep with the runner (``ADAPTERS`` defined below is the
    single source of truth; ``tests/test_workflows_api`` guards parity).
    """
    return [
        [src, dst, _ADAPTER_DESCRIPTIONS.get((src, dst), "")] for src, dst in ADAPTERS
    ]


# ---------------------------------------------------------------------------
# Built-in recipes: read-only stashes prepended by ``GET /api/stashes``, never
# persisted
# ---------------------------------------------------------------------------

BUILTIN_STASHES: list[dict[str, Any]] = [
    {
        "id": "builtin_clip_word",
        "name": "Transcribe → Find Word → Make Clips → Viewer",
        "builtin": True,
        "createdAt": "",
        "nodes": [
            {
                "id": "s1",
                "type": "video_source",
                "params": {"participant": ""},
                "position": {"x": 40, "y": 160},
            },
            {
                "id": "s2",
                "type": "transcribe",
                "params": {"language": "auto"},
                "position": {"x": 340, "y": 80},
            },
            {
                "id": "s3",
                "type": "find_word",
                "params": {"word": "", "pad": 2},
                "position": {"x": 640, "y": 80},
            },
            {
                "id": "s4",
                "type": "make_clips",
                "params": {
                    "description": "",
                    "output_format": "clip",
                    "titlecards": False,
                    "titlecard_duration": config.TITLECARD_DURATION_SECONDS,
                },
                "position": {"x": 940, "y": 160},
            },
            {
                "id": "s5",
                "type": "timeline_viewer",
                "params": {},
                "position": {"x": 1240, "y": 160},
            },
        ],
        "edges": [
            {
                "id": "se1",
                "from": "s1",
                "fromPort": "video",
                "to": "s2",
                "toPort": "video",
            },
            {
                "id": "se2",
                "from": "s2",
                "fromPort": "segments",
                "to": "s3",
                "toPort": "segments",
            },
            {
                "id": "se3",
                "from": "s3",
                "fromPort": "timeRange",
                "to": "s4",
                "toPort": "timeRange",
            },
            {
                "id": "se4",
                "from": "s1",
                "fromPort": "video",
                "to": "s4",
                "toPort": "video",
            },
            {
                "id": "se5",
                "from": "s4",
                "fromPort": "artifacts",
                "to": "s5",
                "toPort": "artifacts",
            },
        ],
    },
    {
        "id": "builtin_highlights_reel",
        "name": "Sheet Selection → Highlights → Build Reel → Viewer",
        "builtin": True,
        "createdAt": "",
        "nodes": [
            {
                "id": "s1",
                "type": "sheet_selection",
                "params": {"selector": ""},
                "position": {"x": 40, "y": 160},
            },
            {
                "id": "s2",
                "type": "highlights",
                "params": {"budget": config.HIGHLIGHTS_REEL_DURATION_SECONDS},
                "position": {"x": 340, "y": 160},
            },
            {
                "id": "s3",
                "type": "build_reel",
                "params": {"name": "reel"},
                "position": {"x": 640, "y": 160},
            },
            {
                "id": "s4",
                "type": "timeline_viewer",
                "params": {},
                "position": {"x": 940, "y": 160},
            },
        ],
        "edges": [
            {
                "id": "se1",
                "from": "s1",
                "fromPort": "clips",
                "to": "s2",
                "toPort": "clips",
            },
            {
                "id": "se2",
                "from": "s2",
                "fromPort": "clips",
                "to": "s3",
                "toPort": "clips",
            },
            {
                "id": "se3",
                "from": "s3",
                "fromPort": "artifacts",
                "to": "s4",
                "toPort": "artifacts",
            },
        ],
    },
    {
        # Demonstrates the collection-algebra family (limit_events): keep only the
        # top-N most confident detections before cutting clips.
        "id": "builtin_top_detections",
        "name": "Detect → Top Events → Make Clips → Viewer",
        "builtin": True,
        "createdAt": "",
        "nodes": [
            {
                "id": "s1",
                "type": "video_source",
                "params": {"participant": ""},
                "position": {"x": 40, "y": 160},
            },
            {
                "id": "s2",
                "type": "detect",
                "params": {"detector": "text"},
                "position": {"x": 340, "y": 80},
            },
            {
                "id": "s3",
                "type": "limit_events",
                "params": {"sort_by": "confidence", "order": "desc", "take": 10},
                "position": {"x": 640, "y": 80},
            },
            {
                "id": "s4",
                "type": "make_clips",
                "params": {
                    "description": "",
                    "output_format": "clip",
                    "titlecards": False,
                    "titlecard_duration": config.TITLECARD_DURATION_SECONDS,
                },
                "position": {"x": 940, "y": 160},
            },
            {
                "id": "s5",
                "type": "timeline_viewer",
                "params": {},
                "position": {"x": 1240, "y": 160},
            },
        ],
        "edges": [
            {
                "id": "se1",
                "from": "s1",
                "fromPort": "video",
                "to": "s2",
                "toPort": "video",
            },
            {
                "id": "se2",
                "from": "s2",
                "fromPort": "events",
                "to": "s3",
                "toPort": "in",
            },
            {
                "id": "se3",
                "from": "s3",
                "fromPort": "out",
                "to": "s4",
                "toPort": "clips",
            },
            {
                "id": "se4",
                "from": "s1",
                "fromPort": "video",
                "to": "s4",
                "toPort": "video",
            },
            {
                "id": "se5",
                "from": "s4",
                "fromPort": "artifacts",
                "to": "s5",
                "toPort": "artifacts",
            },
        ],
    },
    {
        "id": "builtin_transcript_exports",
        "name": "Transcribe → Transcript + Data Export",
        "builtin": True,
        "createdAt": "",
        "nodes": [
            {
                "id": "s1",
                "type": "video_source",
                "params": {"participant": ""},
                "position": {"x": 40, "y": 160},
            },
            {
                "id": "s2",
                "type": "transcribe",
                "params": {"language": "auto"},
                "position": {"x": 340, "y": 160},
            },
            {
                "id": "s3",
                "type": "transcript_export",
                "params": {"format": "md"},
                "position": {"x": 640, "y": 80},
            },
            {
                "id": "s4",
                "type": "data_export",
                "params": {"format": "both"},
                "position": {"x": 640, "y": 240},
            },
        ],
        "edges": [
            {
                "id": "se1",
                "from": "s1",
                "fromPort": "video",
                "to": "s2",
                "toPort": "video",
            },
            {
                "id": "se2",
                "from": "s2",
                "fromPort": "transcript",
                "to": "s3",
                "toPort": "transcript",
            },
            {
                "id": "se3",
                "from": "s2",
                "fromPort": "segments",
                "to": "s4",
                "toPort": "segments",
            },
        ],
    },
]


# ---------------------------------------------------------------------------
# Source descriptors: embedded in every domain value; keeps the adapters pure
# ---------------------------------------------------------------------------


def _study_from_filename(filename: str) -> str:
    """Derive the study name from a patterned source basename ('' when absent)."""
    parsed = utils.parse_source_video_name(filename)
    return parsed[0] if parsed else ""


def _source_descriptor(participant: str, video_paths: list[str]) -> dict[str, Any]:
    """Build the source descriptor embedded in every domain value."""
    first = Path(video_paths[0]).name if video_paths else ""
    return {
        "participant": participant,
        "study": _study_from_filename(first),
        "source_filename": first,
        "video_paths": list(video_paths),
    }


def _source_from_events(events: list[dict[str, Any]]) -> dict[str, Any]:
    """Best-effort source descriptor derived from a screenspace event list."""
    if not events:
        return {}
    first = events[0]
    source_video = str(first.get("source_video", "") or "")
    return {
        "participant": str(first.get("participant", "") or ""),
        "study": _study_from_filename(source_video),
        "source_filename": source_video,
        "video_paths": [source_video] if source_video else [],
    }


def _clip_source_filename(source: dict[str, Any]) -> str:
    """Source-video override for clip cutting (``+``-joined for multi-part).

    ``pipeline._check_source_video`` resolves a ``" + "``-joined override into all
    parts (building the clip's ``source_timeline``); a single basename resolves by
    exact match. So a multi-video participant flows through clip cutting with the
    right global-time mapping without any timeline code here.
    """
    paths = source.get("video_paths") or []
    if len(paths) >= 2:
        return " + ".join(Path(p).name for p in paths)
    return str(source.get("source_filename", "") or "")


# ---------------------------------------------------------------------------
# Typed-port adapters: pure value -> value coercions the runner applies across
# port types
# ---------------------------------------------------------------------------


def _adapt_transcript_to_segments(value: dict[str, Any]) -> dict[str, Any]:
    return {
        "segments": value.get("segments", []),
        "source": value.get("source", {}),
    }


def _adapt_segments_to_timerange(value: dict[str, Any]) -> dict[str, Any]:
    """Project every segment to a ``(start, end)`` window (no text filter).

    Distinct from the ``find_word`` node, which filters segments by a search term;
    this is the default coercion when ``segments`` is wired straight into a
    ``timeRange`` input.
    """
    ranges: list[tuple[float, float]] = []
    for seg in value.get("segments") or []:
        start = float(seg.get("start", 0.0) or 0.0)
        end = float(seg.get("end", start) or start)
        ranges.append((start, max(start, end)))
    return {"ranges": ranges, "source": value.get("source", {})}


def _adapt_timerange_to_cliprecords(value: dict[str, Any]) -> dict[str, Any]:
    import files

    source = value.get("source") or {}
    ranges = [(float(s), float(e)) for s, e in (value.get("ranges") or [])]
    records = files.build_clip_records(
        participant=str(source.get("participant", "") or ""),
        source_filename=_clip_source_filename(source),
        time_ranges=ranges,
        description="workflow",
        study=str(source.get("study", "") or ""),
    )
    return {"records": records, "study": str(source.get("study", "") or "")}


def _adapt_events_to_timerange(value: dict[str, Any]) -> dict[str, Any]:
    events = value.get("events") or []
    ranges: list[tuple[float, float]] = []
    for ev in events:
        t_in = float(ev.get("time_in", 0.0) or 0.0)
        t_out = float(ev.get("time_out", t_in) or t_in)
        ranges.append((t_in, max(t_in, t_out)))
    source = value.get("source") or _source_from_events(events)
    return {"ranges": ranges, "source": source}


def _adapt_cliprecords_to_timerange(value: dict[str, Any]) -> dict[str, Any]:
    """Project clip records to ``(start, end)`` windows — e.g. *sheet cells →
    SS scan windows*. Each record's resolved ``times`` (via ``files.prepare_clip``
    when not pre-filled) are converted to seconds; the inverse of
    :func:`_adapt_timerange_to_cliprecords`.
    """
    import files

    ranges: list[tuple[float, float]] = []
    source: dict[str, Any] = {}
    for rec in value.get("records") or []:
        prepared = (
            rec
            if rec.get("times")
            else files.prepare_clip(cast(utils.ClipRecord, dict(rec)))
        )
        ranges.extend(utils.times_to_spans(prepared.get("times") or []))
        if not source and rec.get("participant"):
            source = {
                "participant": str(rec.get("participant", "") or ""),
                "study": str(rec.get("study", value.get("study", "")) or ""),
                "source_filename": "",
                "video_paths": [],
            }
    return {"ranges": ranges, "source": source}


def _adapt_events_to_cliprecords(value: dict[str, Any]) -> dict[str, Any]:
    import files

    projected = _adapt_events_to_timerange(value)
    source = projected["source"]
    records = files.build_clip_records(
        participant=str(source.get("participant", "") or ""),
        source_filename=_clip_source_filename(source),
        time_ranges=projected["ranges"],
        description="event",
        category="workflow",
        study=str(source.get("study", "") or ""),
        cluster_gap=config.EVENT_CLUSTER_GAP_SECONDS,
    )
    return {"records": records, "study": str(source.get("study", "") or "")}


def _adapt_video_to_scalar(value: dict[str, Any]) -> float:
    import video

    paths = value.get("video_paths") or []
    if not paths:
        return 0.0
    # A multi-part participant's duration is the sum of its parts.
    return float(
        sum(
            (video.probe_video_properties(path) or {}).get("duration", 0.0) or 0.0
            for path in paths
        )
    )


ADAPTERS: dict[tuple[str, str], Callable[[Any], Any]] = {
    ("transcript", "segments"): _adapt_transcript_to_segments,
    ("segments", "timeRange"): _adapt_segments_to_timerange,
    ("timeRange", "clipRecords"): _adapt_timerange_to_cliprecords,
    ("clipRecords", "timeRange"): _adapt_cliprecords_to_timerange,
    ("events", "timeRange"): _adapt_events_to_timerange,
    ("events", "clipRecords"): _adapt_events_to_cliprecords,
    ("video", "scalar"): _adapt_video_to_scalar,
}

# Tooltip text per ADAPTERS key (see serialize_adapters); tests/test_workflows_api
# checks coverage.
_ADAPTER_DESCRIPTIONS: dict[tuple[str, str], str] = {
    ("transcript", "segments"): "use the transcript's segments",
    ("segments", "timeRange"): "use each segment's time span",
    ("timeRange", "clipRecords"): "make a clip from each time range",
    ("clipRecords", "timeRange"): "use each clip's time span",
    ("events", "timeRange"): "use each event's time span",
    ("events", "clipRecords"): "make a clip from each event (clustered)",
    ("video", "scalar"): "use the video's duration",
}
