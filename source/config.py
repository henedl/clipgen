"""Configuration constants for clipgen.

Sections
--------
  Core Runtime         Feature toggles, version, verbosity, debugging
  Directories          Input/output path overrides
  Spreadsheet          Column headers, participant prefixes, severity maps, annotations
  Files & Durations    Clip limits, gallery, manifests, server port, workers
  Screenspace          Analysis thresholds, sampling, matching, performance
  Highlights Reel      Duration budget and scoring weights
  Browse Mode          Interactive table display settings
  Spreadsheet Commands Special command keywords for document selection
  Display / Preview    Text truncation limits
  Timestamps           Format constants for timestamp parsing
  FFmpeg               Encoding parameters, compression
  Source Video          Filename pattern for participant videos
  Transcription        faster-whisper model and format settings
  Rich Output          Terminal color/panel/progress settings
  Settings Metadata    Descriptions and Studio UI metadata
"""

import importlib
import threading
from typing import Any

# ── Core Runtime ─────────────────────────────────────────────────────
# Project home, shown in /api/status and credited in every exported viewer.
REPO_URL: str = "https://github.com/henedl/clipgen"
# About-tab credits, shipped in /api/status.
AUTHOR: str = "Henrik Edlund"
LICENSE: str = "MIT"
REENCODING: bool = False
AUDIO_NORMALIZE: bool = False
FILEFORMAT: str = ".mp4"
TITLECARDS_ENABLED: bool = False  # --set TITLECARDS_ENABLED=... overrides it per run
FILMSTRIP_ENABLED: bool = False  # --set FILMSTRIP_ENABLED=true overrides it per run
TITLECARD_DURATION_SECONDS: int = (
    2  # duration in seconds; falls back to color fill when no source frame available
)
# Empty = bundled default; sentinels below = solid fill or no card; else uploaded filename.
TITLECARD_IMAGE: str = ""
ENDCARD_IMAGE: str = ""
CARD_IMAGE_COLOR: str = "__color__"  # solid color fill, no background image
CARD_IMAGE_NONE: str = "__none__"  # endcard only: append no endcard
TITLECARD_IMAGES_DIRNAME: str = "titlecard_images"  # upload pool under the output dir
# Fill colors (#rrggbb) used when the corresponding card is set to a solid color.
TITLECARD_COLOR: str = "#000000"
ENDCARD_COLOR: str = "#000000"
WORKSHEET_PRIORITY: list[str] = [  # tried in order before falling back to first sheet
    "Sheet1",
    "Data",
    "data",
    "Observations",
    "Data set",
    "data set",
    "dataset",
    "Dataset",
]
DEBUGGING: bool = (
    False  # enables icecream output, skips ffmpeg execution, returns stub transcripts
)
PROFILING: bool = False  # opt-in perf instrumentation (--profile); never changes behavior, only measures
PROFILE_DEEP: str = (
    ""  # --profile-deep LABEL: cProfile spans whose label contains this substring
)
PROFILE_OUTPUT: str = ""  # --profile-output PATH: write the exit report as JSON
PROFILE_SAMPLE: int = 0  # --profile-sample HZ: stack sampler rate, 0 is off
QUIET: int = 0
STANDARD: int = 1
VERBOSE: int = 2
VERBOSITY: int = STANDARD

_ICECREAM_IC: Any | None = None


def debug_ic(*args: Any, **kwargs: Any) -> Any:
    """Lazy icecream debug printer; no import cost unless DEBUGGING is enabled."""
    if not DEBUGGING:
        return None
    global _ICECREAM_IC
    if _ICECREAM_IC is None:
        _ICECREAM_IC = importlib.import_module("icecream").ic
        _ICECREAM_IC.configureOutput(prefix="! DEBUG ic| ", includeContext=False)
    return _ICECREAM_IC(*args, **kwargs)


# Request-thread writers of this module hold it; readers snapshot attributes.
SETTINGS_LOCK = threading.RLock()


# ── AI switches ──────────────────────────────────────────────────────
# Off blocks agents, speakers, PII detection, OCR and their model downloads.
AI_ENABLED: bool = True
# Off blocks Whisper transcription and Whisper downloads.
AI_TRANSCRIPTION_ENABLED: bool = True
# Import-time values: the CLI loads the saved switches before server.py snapshots defaults.
AI_SWITCH_DEFAULTS: dict[str, bool] = {
    "AI_ENABLED": AI_ENABLED,
    "AI_TRANSCRIPTION_ENABLED": AI_TRANSCRIPTION_ENABLED,
}
# Set once the Start overlay's first-run question is answered.
AI_CHOICE_MADE: bool = False
# On serves the /agent/ tool routes behind a bearer token (Settings → General).
AGENT_ACCESS_ENABLED: bool = False
# --serve and --mcp turn access on for one run, whatever the setting says.
AGENT_ACCESS_FORCED: bool = False
# On: agents read only transcripts a redaction pass or study terms checked.
REQUIRE_REDACTION_FOR_AGENTS: bool = True
# On shares this server on the network, with the collaboration features.
COLLAB_ENABLED: bool = False
# A network --host turns collaboration on for one run; never saved.
COLLAB_FORCED: bool = False
# Settings an explicit CLI flag set for this run, mapped to the value it replaced.
CLI_PINNED: dict[str, Any] = {}
# Folders a remote browser may open; the host's own browser is unrestricted.
COLLAB_SHARED_FOLDERS: list[str] = []
# Address the server binds: --host, else the saved switch, else loopback.
BIND_HOST: str = "127.0.0.1"
# Longest display name a collaborator may pick.
COLLAB_NAME_MAX_LEN: int = 32
# A closed socket keeps its avatar this long; page navigations reconnect sooner.
COLLAB_LEAVE_GRACE_SECONDS: float = 8.0
# Settings only a browser on the host machine may change.
HOST_ONLY_SETTINGS: frozenset[str] = frozenset(
    {
        "AI_ENABLED",
        "AI_TRANSCRIPTION_ENABLED",
        "COLLAB_ENABLED",
        "COLLAB_SHARED_FOLDERS",
        "AGENT_ACCESS_ENABLED",
        "REQUIRE_REDACTION_FOR_AGENTS",
    }
)
# Shown wherever a switch refuses work; keyed by switch kind.
AI_OFF_MESSAGES: dict[str, str] = {
    "ai": "AI features are off in Settings.",
    "transcription": "Transcription is off in Settings.",
}


# ── Directories ──────────────────────────────────────────────────────
# Empty means the current working directory.
INPUT_DIR: str = ""
OUTPUT_DIR: str = ""

# ── Spreadsheet ──────────────────────────────────────────────────────
ID_HEADER: str = "ID"
OBSERVATION_HEADER: str = "Observation"
CATEGORY_HEADER: str = "Category"
FILENAME_HEADER: str = "Filename"
# Runtime state, not a setting: per-participant filename overrides seeded from start.json;
# beat the Filename row.
FILENAME_OVERRIDES: dict[str, str] = {}
SEVERITY_HEADER: str = (
    "Severity"  # optional column; when present adds severity metadata to clips
)
PARTICIPANT_PREFIXES: tuple[str, ...] = ("P", "G")  # 'P' for individual, 'G' for group
SEVERITY_NUMERIC_TO_LABEL: dict[str, str] = {
    "-4": "Critical",
    "-3": "High",
    "-2": "Medium",
    "-1": "Low",
    "0": "N/A",
    "1": "Positive",
    "2": "Very Positive",
}
SEVERITY_LABEL_TO_NUMERIC: dict[str, int] = {
    label.lower(): int(num) for num, label in SEVERITY_NUMERIC_TO_LABEL.items()
}
ANNOTATION_KEYPHRASES: dict[
    str, str
] = {  # cell token → annotation name; stripped before timestamp parsing
    "!key": "key",
}
IGNORED_TIMESTAMP_TOKENS: set[str] = {
    "x"
}  # tokens skipped silently during timestamp parsing

# ── Files & Durations ────────────────────────────────────────────────
MAX_FILENAME_LENGTH: int = 255
MAX_CLIP_DURATION_SECONDS: int = 600  # 10 min; the CLI asks before cutting longer clips
DEFAULT_DURATION_SECONDS: int = 60  # clip length when only a start time is given
EVENT_CLUSTER_GAP_SECONDS: float = 5.0  # events this close merge into one clip
DEFAULT_GIF_DURATION_SECONDS: int = (
    5  # GIF extraction length when only a start time is given
)
GALLERY_INTERVAL_SECONDS: int = 10  # Default interval between gallery captures
GALLERY_GIF_DURATION_SECONDS: int = 3  # Default per-GIF duration in gallery mode
GALLERY_PARALLEL_WORKERS: int = 4  # Max concurrent ffmpeg processes per gallery
GALLERY_BUNDLE_ENABLED: bool = False  # embed images as base64 data URIs in gallery HTML
CLIP_PARALLEL_WORKERS: int = 0  # Max concurrent ffmpeg processes for clip/screenshot/GIF generation; 0 = auto (min(4, cpu_count))
MAX_FILESIZE_MB: int = 0  # Maximum output file size in MB (0 = disabled)
MIN_SOURCE_VIDEO_SIZE_MB: int = 100  # Minimum file size (MB) to consider as a source video candidate during fuzzy matching
MANIFEST_FILENAME: str = "clipgen.json"  # one sectioned state file per output dir; see manifest.load_manifest_section
SERVER_PORT: int = (
    8089  # port for the combined Studio/Screenspace/Transcripts Flask server
)
# Pages `--open PAGE` can land on; the first is the default.
WEB_PAGES: tuple[str, ...] = (
    "studio",
    "screenspace",
    "transcripts",
    "workflows",
    "composer",
    "overview",
)
# Desktop chrome (desktop_chrome.py): AppKit and CSS share these via render_index_html() custom properties.
DESKTOP_CHROME_BAR_HEIGHT: int = 48  # titlebar band height; drives --topnav-height
# Traffic lights span 16 + 40 + 14 = 70px; remainder is gap before brand.
DESKTOP_TRAFFIC_LIGHT_INSET: int = 87
# Lives in the per-user config dir beside start.json: preferences, not project data.
STUDIO_SETTINGS_FILENAME: str = "studio_settings.json"
# Prefix for scratch temp files so sweep_stale_temp_artifacts() reclaims orphans without touching user files.
TEMP_ARTIFACT_PREFIX: str = "clipgen_tmp_"
# New-video trigger poll interval; a file must stat identically across two polls. Server-only.
WORKFLOWS_WATCH_POLL_SECONDS: float = 5.0
# Parallel participants per whole-study batch; clamped to [1, 4]. Rarely helps past 2. Server-only.
WORKFLOWS_BATCH_WORKERS: int = 1
# Composer annotation defaults, frame-normalized so preview and PIL burn-in agree. Mirrored to JS.
COMPOSER_ANNOTATION_COLOR: str = "#f05a3c"
# Inactive half of the primary/secondary swap (X); never written onto an annotation record.
COMPOSER_ANNOTATION_COLOR_SECONDARY: str = "#f8fafc"
COMPOSER_ANNOTATION_STROKE_WIDTH: float = 0.004  # fraction of frame width
COMPOSER_ANNOTATION_STROKE_STYLE: str = "solid"  # solid | dashed | dotted
COMPOSER_ANNOTATION_FONT_SIZE: float = 0.035  # fraction of frame height
COMPOSER_ANNOTATION_SPAN_SECONDS: float = 10.0  # default visibility span
# Timeline double-click sets the in point, then the out point. Mirrored to JS.
COMPOSER_DOUBLE_CLICK_CUTS: bool = True
# Warn about fragmented MP4s the browser cannot seek and offer the remux. Mirrored to JS.
MEDIA_CONTAINER_WARNING: bool = True
# Desktop app asks GitHub Releases for a newer build once per launch. Server-only.
UPDATE_CHECK_ON_LAUNCH: bool = True
# Cap on Composer's scrub WAV; the client skips longer spans. Mirrored to JS.
COMPOSER_SCRUB_MAX_AUDIO_SECONDS: float = 180.0
# Convergence Browser lanes, in order; mirrored to JS so lane layout and offset keys agree.
CONVERGENCE_SOURCES: tuple[str, ...] = (
    "sheet",
    "screenspace",
    "transcript",
    "composer",
)
STUDIO_CELL_EXPAND_HOVER: bool = True
GOOGLE_API_MAX_RETRIES: int = 3  # Retries for transient Google API errors (429, 5xx)

STUDIO_THUMBNAIL_WIDTH: int = 200

# Opt-in hover-to-scrub on queue cards; JS derives frameCount and interval from the grid dims.
STUDIO_CARD_SCRUBBER: bool = False
STUDIO_SCRUBBER_SPRITE_COLS: int = 5
STUDIO_SCRUBBER_SPRITE_ROWS: int = 5
# Seek per frame past this span; shorter clips decode faster in one pass.
STUDIO_SCRUBBER_SEEK_SECONDS: float = 120.0

# Cross-reference badges on Studio, Transcripts, and Overview.
# Mirrored to JS via get_frontend_config() (never hardcode).
CROSS_REFERENCES_ENABLED: bool = True

# Metadata tab counts Screenspace clusters, not raw events. Boot-embedded into
# /api/sheet, not get_frontend_config.
STUDIO_METADATA_CLUSTER_SCREENSPACE: bool = True

# ── Screenspace ──────────────────────────────────────────────────────
SCREENSPACE_DEFAULT_INTERVAL: float = (
    1.0  # default frame sampling interval (seconds) for analysis tasks
)
SCREENSPACE_NOISE_THRESHOLD: int = 30  # image preprocessing tuning for change detection
SCREENSPACE_BLUR_KERNEL: int = 5  # image preprocessing tuning for change detection
SCREENSPACE_SSIM_THRESHOLD: float = 0.90  # min SSIM score for Similarity tool matches
SCREENSPACE_CHANGE_RATIO_THRESHOLD: float = (
    0.03  # min changed-pixel fraction for Change tool matches
)
SCREENSPACE_MORPH_KERNEL: int = 3  # image preprocessing tuning for change detection
SCREENSPACE_OCR_FUZZY_THRESHOLD: float = (
    0.75  # min fuzzy match score for Text/Numbers tool matches
)
SCREENSPACE_OCR_MIN_CONFIDENCE: float = 0.6  # min OCR confidence for Text/Numbers; calibrated on easyocr, unchecked against RapidOCR
SCREENSPACE_OCR_MIN_HEIGHT: int = (
    60  # target px height for upscaling small ROIs in opt-in OCR preprocessing
)
SCREENSPACE_OCR_POOL_SIZE: int = 0  # RapidOCR engines per rec model (0 = SCREENSPACE_PARALLEL_WORKERS); each holds ONNX sessions, so RAM scales
SCREENSPACE_MASK_FALLBACK_TOOLS: tuple[str, ...] = (
    "similarity",
    "inactivity",
    "boundary",
    "timelapse",
    "attention",
)  # tools that use a shaped region's bounding rect, not its polygon
SCREENSPACE_PHASH_THRESHOLD: int = 15
SCREENSPACE_STATIC_FRAME_SKIP_THRESHOLD: float = 2.0  # mean-abs-diff cutoff for skipping near-identical frames (Similarity/Text/Numbers/Scene scans)
SCREENSPACE_TEMPLATE_MATCH_THRESHOLD: float = 0.70
SCREENSPACE_TEMPLATE_NMS_OVERLAP: float = 0.50
SCREENSPACE_TEMPLATE_SCALE_MIN: float = 0.25
SCREENSPACE_TEMPLATE_SCALE_MAX: float = 2.0
SCREENSPACE_SHAPE_MATCH_THRESHOLD: float = (
    0.55  # edge correlations peak lower than intensity correlations
)
SCREENSPACE_SHAPE_SCALE_MIN: float = 0.5
SCREENSPACE_SHAPE_SCALE_MAX: float = 2.0
SCREENSPACE_SHAPE_SCALE_STEPS: int = 7
# Server clamps for user-supplied shape ladders and consecutive-frame counts.
SCREENSPACE_SHAPE_SCALE_LIMIT_MIN: float = 0.1
SCREENSPACE_SHAPE_SCALE_LIMIT_MAX: float = 4.0
SCREENSPACE_SHAPE_SCALE_STEPS_MAX: int = 12
SCREENSPACE_REQUIRE_CONSECUTIVE_MAX: int = 10
SCREENSPACE_EDGE_CANNY_LOW: int = 100
SCREENSPACE_EDGE_CANNY_HIGH: int = 200
SCREENSPACE_FLOW_MAGNITUDE_THRESHOLD: float = 2.0
SCREENSPACE_FLOW_PYR_SCALE: float = 0.5
SCREENSPACE_SCENE_SIMILARITY_THRESHOLD: float = 0.75
SCREENSPACE_SCENE_HISTOGRAM_BINS: int = 64
SCREENSPACE_FLOW_GRID_SIZE: int = 8
SCREENSPACE_FLOW_GRID_MIN_MAG: float = 0.5
SCREENSPACE_HEATMAP_ROLLING_WINDOW: int = (
    6  # GIF buckets (of 24) inside the rolling-window heatmap's sliding window
)
SCREENSPACE_HEATMAP_SPRITE_COLS: int = (
    6  # columns in the hover-scrub sprite sheet written alongside each heatmap GIF
)
SCREENSPACE_HEATMAP_SPRITE_FRAME_WIDTH: int = (
    320  # per-frame width in that sprite sheet (downscale only; never upscales)
)
SCREENSPACE_CHANGE_HEATMAP_GRID: int = (
    16  # cells per axis for the Change heatmap's downsampled per-frame change grid
)
SCREENSPACE_CHANGE_HEATMAP_MIN_FRAC: float = (
    0.1  # min fraction of changed pixels for a change-grid cell to be recorded
)
SCREENSPACE_FAST_SCAN_INTERVAL_MULTIPLIER: float = 3.0
SCREENSPACE_FAST_SCAN_PHASH_THRESHOLD: int = 12  # tighter than general 15
SCREENSPACE_FAST_SCAN_SKIP_NONKEY: bool = True  # fast-scan decodes keyframes only; auto-off per video when the probed keyframe gap is too long
SCREENSPACE_REFERENCE_FRAMES_ONLY: bool = True  # scans skip decoding frames nothing else references (bit-identical frames, large CPU saving)
SCREENSPACE_REFERENCE_GAP_MARGIN: float = (
    0.1  # reference-only decode needs max reference gap <= interval * this
)
SCREENSPACE_KEYFRAME_PROBE_SECONDS: float = 20.0  # window (seconds from start) the keyframe-gap probe inspects to find the worst-case (max) GOP length
SCREENSPACE_KEYFRAME_SKIP_MARGIN: float = 1.0  # keyframe-only decode needs max gap <= interval * this; lower = denser keyframes required
SCREENSPACE_PARALLEL_WORKERS: int = (
    2  # max concurrent analysis tasks in ScreenspaceWorker
)
SCREENSPACE_INACTIVITY_PHASH_THRESHOLD: int = (
    10  # max Hamming distance for "same frame" in Inactivity tool
)
SCREENSPACE_INACTIVITY_MIN_DURATION: float = (
    2.0  # min seconds to report an inactivity span
)
SCREENSPACE_BOUNDARY_PHASH_THRESHOLD: int = (
    14  # min Hamming distance to call a scene boundary (above inactivity/static-skip)
)
SCREENSPACE_BOUNDARY_MIN_GAP_SECONDS: float = (
    3.0  # debounce: suppress further boundaries this long after one fires
)
SCREENSPACE_BOUNDARY_INTERVAL: float = (
    1.0  # default frame sampling interval for boundaries
)
SCREENSPACE_BOUNDARY_HASH_DIM: int = (
    64  # downscale max-dim for cheap full-frame hashing (pushed to the ffmpeg pipe)
)
SCREENSPACE_BOUNDARY_CONFIDENCE_EPSILON: float = (
    0.05  # confidence floor for a boundary that just crosses threshold
)
# phash: consecutive-frame spike; scene: fingerprint vs period reference (motion-robust);
# hybrid: both must agree.
SCREENSPACE_BOUNDARY_METRIC: str = "hybrid"
SCREENSPACE_BOUNDARY_SCENE_THRESHOLD: float = 0.25  # fingerprint distance (1 − similarity) to call a scene shift; mirrors scene's 0.75 sim
SCREENSPACE_BOUNDARY_CONFIRM_WINDOW: int = 2  # samples a scene shift must persist before it counts (suppresses one-frame blips)
SCREENSPACE_BOUNDARY_SCENE_HASH_DIM: int = 128  # pipe downscale for fingerprinting (coarser 64px phash dim is too sparse for the HSV histogram)
SCREENSPACE_BOUNDARY_MERGE_THRESHOLD: float = 0.15  # post-run: merge adjacent periods whose fingerprints are at least this similar (below firing threshold)
SCREENSPACE_BOUNDARY_TYPE_THRESHOLD: float = 0.35  # scene labeling: group distinct scenes this close into one "type" (Scene A1/A2); looser than merge
SCREENSPACE_BOUNDARY_SHORT_PERIOD_SECONDS: float = (
    3.0  # post-run: only periods shorter than this are transient-dissolve candidates
)
SCREENSPACE_BOUNDARY_RELATIVE_PRUNE_ENABLED: bool = True  # post-run: drop boundaries far below the session-median strength (threshold-portability mitigation)
SCREENSPACE_BOUNDARY_RELATIVE_PRUNE_FACTOR: float = 0.5  # prune boundaries with entry distance below this fraction of the session median
# Saliency composite (spectral residual, Lab contrast, motion, optional Haar faces),
# center-biased, EMA-smoothed. Full-frame only.
SCREENSPACE_ATTENTION_INTERVAL: float = (
    0.5  # default frame sampling interval for attention; also the heatmap's dwell unit
)
SCREENSPACE_ATTENTION_WORKING_DIM: int = (
    256  # pipe downscale max-dim for saliency math (pushed to the ffmpeg pipe)
)
SCREENSPACE_ATTENTION_GRID: int = (
    16  # cells per axis for the per-frame saliency_grid (mirrors CHANGE_HEATMAP_GRID)
)
SCREENSPACE_ATTENTION_GRID_MIN_MAG: float = (
    0.15  # min normalized saliency for a grid cell to be recorded
)
SCREENSPACE_ATTENTION_SHIFT_THRESHOLD: float = (
    0.15  # normalized distance the attention peak must jump to count as a shift
)
SCREENSPACE_ATTENTION_SHIFT_CONFIRM: int = (
    2  # consecutive samples a jumped peak must persist before a shift event fires
)
SCREENSPACE_ATTENTION_EMA_ALPHA: float = (
    0.6  # temporal smoothing of the saliency map (1.0 = no smoothing)
)
SCREENSPACE_ATTENTION_WEIGHT_SPECTRAL: float = 1.0  # spectral-residual channel weight
SCREENSPACE_ATTENTION_WEIGHT_CONTRAST: float = (
    0.7  # Lab center-surround contrast weight
)
SCREENSPACE_ATTENTION_WEIGHT_MOTION: float = (
    1.2  # frame-diff motion weight (motion dominates attention on screens)
)
SCREENSPACE_ATTENTION_WEIGHT_FACE: float = (
    0.8  # face-blob channel weight (when enabled)
)
SCREENSPACE_ATTENTION_FACE_CHANNEL: bool = False  # opt-in Haar face channel: false-positives on UI avatars/icons; slowest channel
SCREENSPACE_ATTENTION_CENTER_BIAS: float = 0.25  # strength of the center-weighted prior (screens are less center-biased than photos)
SCREENSPACE_CV_RESOLUTION_SCALE: float = (
    1.0  # multiplier applied to extracted region frames before CV analysis
    # (1.0 = no change; >1 sharper but slower and more memory; <1 faster but coarser)
)
SCREENSPACE_RESTORE_MARKERS_ON_EDIT: bool = (
    True  # restore In/Out timeline markers when editing a task
)
SCREENSPACE_SHOW_CONFIDENCE_HISTOGRAM: bool = False  # show the per-detection confidence-distribution histogram in the Results panel
SCREENSPACE_GROUPED_TOOL_NAV: bool = (
    True  # group the analysis tools into category dropdowns instead of a flat tab row
)
SCREENSPACE_GENERATE_TEMPLATE_HEATMAP: bool = (
    True  # generate detection heatmaps for Template tasks
)
SCREENSPACE_GENERATE_SHAPE_HEATMAP: bool = (
    True  # generate detection heatmaps for Shape tasks
)
SCREENSPACE_GENERATE_FLOW_HEATMAP: bool = (
    True  # generate motion heatmaps for Flow tasks
)
SCREENSPACE_GENERATE_CHANGE_HEATMAP: bool = (
    True  # generate change heatmaps for Change tasks
)
SCREENSPACE_GENERATE_ATTENTION_HEATMAP: bool = (
    True  # generate attention heatmaps for Attention tasks
)
SCREENSPACE_MAX_PINS: int = 12  # soft cap on calibration pins per participant — keeps synchronous calibration interactive
SCREENSPACE_MULTITOOL_MAX_OFFSET_SECONDS: float = 30.0  # bound (±) for a multitool step's offset window relative to the previous step's matched frame

# ── Highlights Reel ──────────────────────────────────────────────────
HIGHLIGHTS_REEL_DURATION_SECONDS: int = 180  # 3-minute budget for highlights reel
HIGHLIGHTS_WEIGHT_SEVERITY: float = (
    1.0  # scoring weight for severity in highlights reel ranking
)
HIGHLIGHTS_WEIGHT_UNIQUENESS: float = 0.5  # scoring weight for participant uniqueness
HIGHLIGHTS_WEIGHT_KEYWORD: float = 0.3  # scoring weight for !key annotation

# ── Browse Mode ──────────────────────────────────────────────────────
BROWSE_LINES_TO_DISPLAY: int = 5  # Number of rows to show at once when browsing
BROWSE_LINES_TO_SCROLL: int = 5  # Number of rows to move when scrolling up/down
BROWSE_DESCRIPTION_MAX_WIDTH: int = 40  # Max width for description column in table
BROWSE_TIMESTAMP_MAX_WIDTH: int = 15  # Max width for each timestamp column

# ── Spreadsheet Commands ─────────────────────────────────────────────
COMMAND_LIST_ALL: str = "all"
COMMAND_LIST_NEW: str = "new"
COMMAND_OPEN_LAST: str = "last"
COMMAND_SETTINGS: str = "settings"
COMMAND_HTTP_PREFIX: str = "http"
COMMAND_EXCEL: str = "excel"
NUM_NEWEST_DOCS_TO_SHOW: int = (
    3  # Number of newest documents to show when using 'new' command
)

# ── Display / Preview ────────────────────────────────────────────────
DESCRIPTION_PREVIEW_LENGTH: int = 50  # Max chars for description in previews
PROGRESS_DESCRIPTION_LENGTH: int = 30  # Max chars for description in progress bar
REEL_PREVIEW_CLIP_COUNT: int = 10  # Number of clips to show in reel mode preview
MAX_SKIPPED_TIMESTAMPS_TO_SHOW: int = (
    3  # Max skipped timestamps to list in parse_timestamps warning
)

# ── Timestamps ───────────────────────────────────────────────────────
SECONDS_PER_HOUR: int = 3600
SECONDS_PER_MINUTE: int = 60

# ── FFmpeg ────────────────────────────────────────────────────────────
FFMPEG_LOGLEVEL: str = "16"  # ffmpeg -loglevel value (16 = error)
# "auto" = VideoToolbox when listed and unfailed this session, else libx264.
# See video.resolve_video_encoder.
FFMPEG_VIDEO_ENCODER: str = "auto"  # "auto" | "libx264" | "h264_videotoolbox"
FFMPEG_SCREENSHOT_QUALITY: str = "2"  # -q:v value for screenshots (1=best, 31=worst)
# x264 settings for the ~2s cards; copy-safe bodies stream-copy
# (titlecards._body_is_copy_safe). Lower CRF raises quality.
TITLECARD_ENCODE_PRESET: str = "veryfast"
TITLECARD_ENCODE_CRF: int = 20
SCREENSHOT_FORMAT: str = ".png"  # ".png" | ".jpg" | ".webp"
GIF_FORMAT: str = ".gif"  # ".gif" | ".webp" | ".webm" (WebM uses VP9 silent-loop video)
WEBP_QUALITY: int = 80  # 0-100, used by libwebp when output is .webp
GIF_FPS: int = 10
GIF_SCALE_WIDTH: int = 480
AUDIO_BITRATE_KBPS: int = 128
COMPRESSION_SIZE_FACTOR: float = 0.95  # Target 95% of max to leave headroom
MIN_VIDEO_BITRATE_KBPS: int = 100

# ── Source Video ──────────────────────────────────────────────────────
# Stem template; see utils.format_source_video_stem() and utils.compile_source_video_regex().
# {study} is optional.
SOURCE_FILENAME_PATTERN: str = "{study}_{participant}"

# ── Transcription ────────────────────────────────────────────────────
TRANSCRIBE_ENABLED: bool = False  # use --transcribe CLI flag to enable per run
TRANSCRIBE_MODEL: str = "base"  # tiny, base, small, medium, large-v3
TRANSCRIBE_LANGUAGE: str | None = None  # None = auto-detect
TRANSCRIBE_COMPUTE_TYPE: str = "int8"  # int8 (fastest), float16, float32
# Device: auto, cpu, cuda. Frozen builds ship no CUDA, so auto means CPU
# (transcripts._resolve_transcribe_device).
TRANSCRIBE_DEVICE: str = "auto"
TRANSCRIBE_FORMAT: str = "md"  # md, srt, vtt
TRANSCRIBE_INITIAL_PROMPT: str = "This is a recorded user experience research session."  # biases Whisper toward UX research terminology
TRANSCRIBE_BEAM_SIZE: int = (
    2  # beam search width (1 = greedy; higher = slower, marginally better)
)
# CTranslate2 CPU threads for the Whisper model; 0 = auto (os.cpu_count()).
TRANSCRIBE_CPU_THREADS: int = 0
TRANSCRIBE_VAD_FILTER: bool = True  # Silero VAD: transcribe speech spans only
# VAD tuning, applied only when TRANSCRIBE_VAD_FILTER is on; recall-safe defaults keep quiet speech.
TRANSCRIBE_VAD_THRESHOLD: float = 0.2  # Silero speech-probability cutoff (lower = more permissive; 0.3 missed quiet speech in testing)
TRANSCRIBE_VAD_SPEECH_PAD_MS: int = (
    400  # padding added to each speech span so word edges aren't clipped
)
TRANSCRIBE_VAD_MIN_SILENCE_MS: int = 2000  # minimum silence gap before splitting a span
TRANSCRIBE_NO_SPEECH_THRESHOLD: float = (
    0.6  # drop segments with high no-speech probability
)
TRANSCRIBE_LOG_PROB_THRESHOLD: float = -1.0  # drop low-confidence segments
TRANSCRIBE_COMPRESSION_RATIO_THRESHOLD: float = 2.4  # drop repetitive / looped text
# Surrounding silence for hallucination skip; 0 = off, > 0 requires word_timestamps
TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD: float = 0.0
# DTW per-word timing: tightens segment bounds to first/last word and powers word highlight; slower.
TRANSCRIBE_WORD_TIMESTAMPS: bool = True
# Snap segment edges to speech energy, trimming Whisper's silence overshoot. One envelope pass per file.
TRANSCRIBE_EDGE_SNAP: bool = True
TRANSCRIBE_CONDITION_ON_PREVIOUS_TEXT: bool = (
    True  # False reduces chained hallucinations
)
# Pre-load faster-whisper in Transcripts UI: off | queue_open | page_load.
TRANSCRIBE_PREWARM: str = "queue_open"
# Longer spans transcribe in windows; features cost ~1 MB per audio-second.
TRANSCRIBE_WINDOW_SECONDS: int = 900
# Speaker attribution: label segments by detected speaker after transcription.
TRANSCRIBE_SPEAKERS: bool = False
TRANSCRIBE_SPEAKER_MAX: int = 4  # cluster cap, 2..8
SPEAKER_LABEL_MAX_LEN: int = 40  # speaker rename length; mirrored to JS
# PII redaction: tag names, contacts and ids after transcription (opt-in download).
TRANSCRIBE_REDACT: bool = False
TRANSCRIBE_REDACT_MIN_SCORE: float = 0.6  # detector confidence floor, 0.3..0.95
TRANSCRIBE_REDACT_ORG: bool = False  # also tag organisation names
# Mark popover categories, {label, color}. "friction" is one bucket; type lives in each label.
MARK_CATEGORIES: dict[str, dict[str, str]] = {
    "pain_point": {"label": "Pain Point", "color": "#dc2626"},
    "delight": {"label": "Delight", "color": "#16a34a"},
    "quote": {"label": "Quote", "color": "#2563eb"},
    "insight": {"label": "Insight", "color": "#f97316"},
    "task": {"label": "Task Issue", "color": "#8b5cf6"},
    "bookmark": {"label": "Bookmark", "color": "#0891b2"},
    "friction": {"label": "Friction", "color": "#ea580c"},
}

# ── Hotkeys ─────────────────────────────────────────────────────────
# Per-action overrides (ids in assets/web/hotkeys.js); space-separated combos, empty disables.
# Server only validates.
HOTKEY_OVERRIDES: dict[str, str] = {}

# ── Local AI (llama.cpp) ────────────────────────────────────────────
LLM_SUMMARY_ENABLED: bool = (
    True  # auto-generate transcript summaries after transcription completes
)
LLM_CITATIONS_ENABLED: bool = (
    True  # auto-generate citation links after the summary completes
)
LLM_FRICTION_ENABLED: bool = (
    False  # auto-detect friction moments after the summary completes
)
LLM_SUMMARY_MODEL: str = (
    # HF ref (user/repo:QUANT) or a local GGUF stem; see llm_client.model_name().
    "unsloth/Qwen3.5-9B-GGUF:Q4_K_M"  # model for summaries, citations, and friction
)
LLM_FRICTION_MODEL: str = (
    ""  # friction agent model; blank → use LLM_SUMMARY_MODEL, set to override
)
LLM_REPORT_ENABLED: bool = False  # mini-report is manual-only (Overview → Summary); True adds it to the auto-chain
LLM_REPORT_MODEL: str = (
    ""  # report agent model; blank → use LLM_SUMMARY_MODEL, set to override
)
LLM_INVESTIGATE_MODEL: str = (
    ""  # investigation agent model; blank → use LLM_SUMMARY_MODEL, set to override
)
# Off: no model is sent video frames and no vision projector is loaded.
LLM_VISION_ENABLED: bool = True
LLM_BASE_URL: str = "http://127.0.0.1:8790"  # llama-server router address
LLM_UNLOAD_DELAY_SECONDS: float = 15.0  # after Stop, evict the model from memory if no new run starts within this delay

# ── Thinking-agent prompts ───────────────────────────────────────────
# thinking_agents.py reads these per run. User prompts .format(); *_SYSTEM sent verbatim.
LLM_SUMMARY_PROMPT: str = """\
Summarize this user research session transcript. Write a concise paragraph \
(2-4 sentences) describing what happened in the session. Then list the key \
topics or themes as bullet points (prefix each with "- ").

Transcript:
{text}"""
LLM_CITATIONS_SYSTEM: str = (
    "You match transcript segments to summary claims. "
    "For each claim, select only the 1-3 most relevant and representative "
    "segments. Prefer segments that most clearly and directly support the claim. "
    "Use the exact format shown."
)
LLM_CITATIONS_PROMPT: str = """\
Claims:
{claims}

Transcript:
{transcript}

For each claim, pick the 1-3 BEST supporting timestamps — the clearest, \
most direct evidence. Do not list every vaguely related segment.
Format your response exactly as:
1: 0:45, 1:02
2: NONE
Write NONE if no segments clearly support a claim."""
LLM_FRICTION_SYSTEM: str = (
    "You analyze UX research session transcripts for moments of friction: "
    "points where the participant struggled, hesitated, got confused, or showed "
    "frustration. You respond with a JSON array only."
)
LLM_FRICTION_PROMPT: str = """\
Session summary:
{summary}

Candidate segments (pre-filtered by automated heuristics; each line is \
"[segment_id] (timestamp) text"):
{segments}

Friction categories: hesitation, confusion, frustration, surprise, \
self_correction, help_seeking.

Return EXACTLY {limit} moments where the participant most clearly shows friction.
Each moment may span 1-3 contiguous segment IDs taken from the candidate list above.

Output a JSON array only — no prose, no markdown fences, no <think> blocks:
[
  {{"segment_ids": ["P01:7", "P01:8"], "category": "frustration",
    "rationale": "Participant repeatedly tried to find the save button", "score": 0.85}}
]"""
LLM_REPORT_SYSTEM: str = (
    "You are a UX research assistant writing a short per-participant session "
    "report. Ground every statement in the provided data. Never invent quotes, "
    "observations, or timestamps; if the data does not support a claim, leave "
    "it out."
)
LLM_INVESTIGATE_SYSTEM: str = (
    "You are a research assistant inside clipgen, a tool for user-research "
    "studies. A study has participants (P01, P02, ...). Each has a session "
    "video, a transcript, and the researcher's sheet observations. Answer the "
    "researcher's question with the tools. Never guess what a participant did "
    "or said.\n"
    "How to work:\n"
    "- Call get_project first to see the participants and what data exists.\n"
    "- get_analysis returns a participant's stored summary and friction "
    "moments. Read it before searching.\n"
    "- search_transcript finds what was said.\n"
    "- find_evidence shows everything known about one participant's time "
    "window: events on screen, transcript lines, marks and observations.\n"
    "- To find something on screen: describe_detector, then read_frame on a "
    "few frames to tune the parameters, then start_scan and get_scan. To scan "
    "part of the screen, save_region first and pass its name.\n"
    "- All times are seconds into the video.\n"
    "- exclude_events hides a scan's false positives; cancel_scan stops a scan "
    "that is going wrong.\n"
    "- If a participant has no transcript, say so in finish.\n"
    "- If the researcher asks for clips, screenshots, GIFs or a reel, list "
    "the moments as evidence and name them in finish's make.\n"
    "Use few tool calls. When you know enough, call finish with a short answer "
    "and the moments that support it. If the data cannot answer the question, "
    "say so in finish."
)
# Added to LLM_INVESTIGATE_SYSTEM only when the model can see frames.
LLM_INVESTIGATE_VISION: str = (
    "You can see the video. For any question about what is on screen, call "
    "get_frame first: it shows you one frame. Look before you scan, and look "
    "at a scan's hits to check them. Small text is unreadable in a whole "
    "frame: pass rect to zoom in on that part."
)
LLM_REPORT_PROMPT: str = """\
Write a concise research mini-report for participant {participant}, using only \
the data below.

Session summary:
{summary}

Sheet observations (researcher notes, "- text (category, severity)"):
{observations}

Marked transcript moments ("[M:SS] (Category) text"):
{bookmarks}

Structure the report as short markdown sections:
## Overview
2-3 sentences on what happened in the session.
## Key findings
3-5 bullet points, most important first.
## What went well
Positives: things that worked smoothly, delights, favorable reactions. Omit \
this section entirely if the data shows none.
## Pain points & friction
Bullet points grounded in the observations and marked moments above; include \
the timestamp when one is given.
## Notable moments
Quotes or delight moments worth sharing, with timestamps.

Keep the whole report under 300 words. If a section has no supporting data, \
write "No data." under it instead of inventing content."""

# ── Friction detection ───────────────────────────────────────────────
# Keys → labels, mirrored to JS; friction.py patterns share the keys.
FRICTION_CATEGORIES: dict[str, str] = {
    "hesitation": "Hesitation",
    "confusion": "Confusion",
    "frustration": "Frustration",
    "surprise": "Surprise",
    "self_correction": "Self-correction",
    "help_seeking": "Help-seeking",
}
FRICTION_CANDIDATE_LIMIT: int = 15  # top-N scored segments fed to the LLM stage
FRICTION_MOMENT_LIMIT: int = 5  # number of moments the LLM returns

# ── Rich Output ──────────────────────────────────────────────────────
RICH_OUTPUT: bool = (
    True  # Colors, panels and progress bars (set False for piped output)
)

# ── Settings Metadata ────────────────────────────────────────────────
# CLI-only settings; STUDIO_SETTINGS entries carry their own description.
CLI_SETTING_DESCRIPTIONS: dict[str, str] = {
    "DEBUGGING": "Enable debug output via icecream and skip ffmpeg execution.",
    "VERBOSITY": "Verbosity level: 0=quiet (CLI default), 1=standard (interactive default), 2=verbose (most detail).",
    "FILMSTRIP_ENABLED": "Show thumbnail images on timeline markers instead of solid colors (in the HTML viewer).",
    "GALLERY_BUNDLE_ENABLED": "Embed gallery images as base64 data URIs in the HTML file, making it fully self-contained.",
    "SCREENSPACE_OCR_MIN_CONFIDENCE": "Default minimum OCR per-detection confidence for Text/Numbers tasks. Raise to suppress noisy OCR misreads; lower if real hits are being dropped. Per-task slider overrides this default.",
}

# Studio settings by page (`tab`). `advanced` rows fold away; `terminal` rows hide in desktop.
STUDIO_SETTINGS: dict[str, dict[str, Any]] = {
    # ── General ──
    "AI_ENABLED": {
        "tab": "General",
        "group": "AI",
        "label": "AI features",
        "type": "ai_switch",
        "kind": "ai",
        "description": "Local models for summaries, reports, Investigate, vision, speakers, redaction and Screenspace Text and Numbers. Off blocks them and their downloads; results stay.",
    },
    "AI_TRANSCRIPTION_ENABLED": {
        "tab": "General",
        "group": "AI",
        "label": "Transcription",
        "type": "ai_switch",
        "kind": "transcription",
        "description": "Runs Whisper locally to turn speech into text. Off stops it and blocks its downloads.",
    },
    # Persisted only; the Start overlay's first-run question sets it.
    "AI_CHOICE_MADE": {
        "tab": "General",
        "group": "AI",
        "label": "First-run AI choice",
        "type": "hidden",
        "description": "Whether the first-run AI question has been answered.",
    },
    "AGENT_ACCESS_ENABLED": {
        "tab": "General",
        "group": "Agents",
        "label": "Agent access",
        "type": "agent_switch",
        "description": "Lets an AI agent you connect read this study and add scans, regions, marks, clips and summaries. It sees video frames, on-screen text, your sheet and transcripts. Transcripts hide detected personal data; frames and sheet text arrive unchanged. Its work carries its name.",
    },
    "REQUIRE_REDACTION_FOR_AGENTS": {
        "tab": "General",
        "group": "Agents",
        "label": "Require redaction for agents",
        "type": "bool",
        "description": "Agents read only transcripts that redaction or study terms checked. Off sends unchecked ones too.",
    },
    "UPDATE_CHECK_ON_LAUNCH": {
        "tab": "General",
        "group": "System",
        "label": "Check for updates on launch",
        "type": "bool",
        "description": "Checks GitHub for new releases when the desktop app starts. Start → About checks anytime.",
    },
    "RICH_OUTPUT": {
        "tab": "General",
        "group": "System",
        "label": "Rich terminal output",
        "type": "bool",
        "terminal": True,
        "description": "Use colors, panels and progress bars in the terminal.",
    },
    # ── Display ──
    "CROSS_REFERENCES_ENABLED": {
        "tab": "Display",
        "group": "All pages",
        "label": "Cross-reference badges",
        "type": "bool",
        "description": "Show badges that link sheet rows, Screenspace events, transcript lines and Composer cuts.",
    },
    "STUDIO_CELL_EXPAND_HOVER": {
        "tab": "Display",
        "group": "Studio",
        "label": "Expand cells on hover",
        "type": "bool",
        "description": "Show a long timestamp cell in full when you hover it in the sheet preview.",
    },
    "STUDIO_CARD_SCRUBBER": {
        "tab": "Display",
        "group": "Studio",
        "label": "Scrub queue cards",
        "type": "bool",
        "description": "Hover a queue card's thumbnail to scrub frames, hear its audio and see a waveform.",
    },
    "STUDIO_METADATA_CLUSTER_SCREENSPACE": {
        "tab": "Display",
        "group": "Overview",
        "label": "Cluster Screenspace events",
        "type": "bool",
        "description": "Count nearby Screenspace events as one in the Metadata tab, so dense scans don't dominate.",
    },
    # ── Collaboration ──
    "COLLAB_ENABLED": {
        "tab": "Collaboration",
        "group": "Sharing",
        "label": "Share on your network",
        "type": "collab_switch",
        "description": "Lets colleagues on your network open clipgen in a browser and work in this study. There are no passwords: anyone who can reach this computer gets full access. Sharing starts after a restart; turning it off is immediate.",
    },
    "COLLAB_SHARED_FOLDERS": {
        "tab": "Collaboration",
        "group": "Sharing",
        "label": "Shared folders",
        "type": "folder_list",
        "description": "Folders other computers may open for input, output or spreadsheets. This computer has no limit.",
    },
    # ── Video & Clips ──
    "SOURCE_FILENAME_PATTERN": {
        "tab": "Video & Clips",
        "group": "Source videos",
        "label": "Source filename pattern",
        "type": "str",
        "description": "Needs {study} and {participant}. {study}_{participant} matches mystudy_P01.mp4; multi-part recordings add -1, -2.",
    },
    "MEDIA_CONTAINER_WARNING": {
        "tab": "Video & Clips",
        "group": "Source videos",
        "label": "Warn about fragmented MP4s",
        "type": "bool",
        "description": "Warn about fragmented MP4s (an OBS option) that browsers can't seek, and offer a fix.",
    },
    "FILEFORMAT": {
        "tab": "Video & Clips",
        "group": "Video output",
        "label": "Video format",
        "type": "select",
        "options": [".mp4", ".webm", ".mkv"],
        "option_labels": {".mp4": "MP4", ".webm": "WebM", ".mkv": "MKV"},
        "description": "File format for generated video clips.",
    },
    "REENCODING": {
        "tab": "Video & Clips",
        "group": "Video output",
        "label": "Re-encode clips",
        "type": "bool",
        "description": "Re-encode with ffmpeg instead of copying streams. Slower, but fixes some codec issues.",
    },
    "FFMPEG_VIDEO_ENCODER": {
        "tab": "Video & Clips",
        "group": "Video output",
        "label": "Video encoder",
        "type": "select",
        "options": ["auto", "libx264", "h264_videotoolbox"],
        "option_labels": {
            "auto": "Automatic",
            "libx264": "Software (libx264)",
            "h264_videotoolbox": "Apple hardware (VideoToolbox)",
        },
        "description": "Encodes reels, re-encodes and burn-ins. Automatic uses Apple hardware when present: faster, larger files.",
    },
    "AUDIO_NORMALIZE": {
        "tab": "Video & Clips",
        "group": "Video output",
        "label": "Normalize audio",
        "type": "bool",
        "description": "Even out the volume across generated clips.",
    },
    "MAX_FILESIZE_MB": {
        "tab": "Video & Clips",
        "group": "Video output",
        "label": "Max file size (MB)",
        "type": "int",
        "min": 0,
        "step": 1,
        "description": "Compress each output to stay under this size. 0 turns it off.",
    },
    "CLIP_PARALLEL_WORKERS": {
        "tab": "Video & Clips",
        "group": "Video output",
        "label": "Parallel clip jobs",
        "type": "int",
        "min": 0,
        "step": 1,
        "description": "ffmpeg processes that cut clips at once. 0 picks automatically; 1 runs them in turn.",
    },
    "SCREENSHOT_FORMAT": {
        "tab": "Video & Clips",
        "group": "Image output",
        "label": "Screenshot format",
        "type": "select",
        "options": [".png", ".jpg", ".webp"],
        "option_labels": {".png": "PNG", ".jpg": "JPEG", ".webp": "WebP"},
        "description": "File format for screenshots. WebP is smaller and needs Safari 16 or later.",
    },
    "GIF_FORMAT": {
        "tab": "Video & Clips",
        "group": "Image output",
        "label": "Animation format",
        "type": "select",
        "options": [".gif", ".webp", ".webm"],
        "option_labels": {
            ".gif": "GIF",
            ".webp": "Animated WebP",
            ".webm": "WebM video",
        },
        "description": "File format for animations. WebM is smallest; GIF plays everywhere but is large.",
    },
    "WEBP_QUALITY": {
        "tab": "Video & Clips",
        "group": "Image output",
        "label": "WebP quality",
        "type": "int",
        "min": 0,
        "max": 100,
        "step": 1,
        "description": "Quality for WebP images, 0 to 100. Higher looks better and makes larger files.",
    },
    "DEFAULT_DURATION_SECONDS": {
        "tab": "Video & Clips",
        "group": "Clip length",
        "label": "Default clip length (s)",
        "type": "int",
        "min": 1,
        "step": 1,
        "description": "Clip length when a cell gives only a start time.",
    },
    "MAX_CLIP_DURATION_SECONDS": {
        "tab": "Video & Clips",
        "group": "Clip length",
        "label": "Max clip length (s)",
        "type": "int",
        "min": 1,
        "step": 1,
        "description": "Longer clips need a yes in the terminal. Web tools cut them with a warning.",
    },
    "HIGHLIGHTS_REEL_DURATION_SECONDS": {
        "tab": "Video & Clips",
        "group": "Clip length",
        "label": "Highlights reel length (s)",
        "type": "int",
        "min": 10,
        "step": 10,
        "description": "Time budget for the highlights reel.",
    },
    "TITLECARDS_ENABLED": {
        "tab": "Video & Clips",
        "group": "Titlecards",
        "label": "Add titlecards",
        "type": "bool",
        "description": "Add a titlecard before each video clip.",
    },
    "TITLECARD_DURATION_SECONDS": {
        "tab": "Video & Clips",
        "group": "Titlecards",
        "label": "Titlecard length (s)",
        "type": "int",
        "min": 1,
        "step": 1,
        "description": "How long the titlecard shows.",
    },
    "TITLECARD_IMAGE": {
        "tab": "Video & Clips",
        "group": "Titlecards",
        "label": "Titlecard background",
        "type": "card_picker",
        "kind": "title",
        "description": "The default, a solid color or your own image. The clip description goes on top.",
    },
    "ENDCARD_IMAGE": {
        "tab": "Video & Clips",
        "group": "Titlecards",
        "label": "Endcard background",
        "type": "card_picker",
        "kind": "end",
        "description": "The default, no endcard, a solid color or your own image.",
    },
    # Persisted and sent to the frontend; edited inline by card_picker, not as rows.
    "TITLECARD_COLOR": {
        "tab": "Video & Clips",
        "group": "Titlecards",
        "label": "Titlecard color",
        "type": "hidden",
        "description": "Fill color for a solid-color titlecard.",
    },
    "ENDCARD_COLOR": {
        "tab": "Video & Clips",
        "group": "Titlecards",
        "label": "Endcard color",
        "type": "hidden",
        "description": "Fill color for a solid-color endcard.",
    },
    "COMPOSER_DOUBLE_CLICK_CUTS": {
        "tab": "Video & Clips",
        "group": "Composer",
        "label": "Double-click to cut",
        "type": "bool",
        "description": "Double-click the Composer timeline to set an in point, then again for the out point.",
    },
    # ── Screenspace ──
    "SCREENSPACE_CV_RESOLUTION_SCALE": {
        "tab": "Screenspace",
        "group": "Analysis quality",
        "label": "Analysis scale",
        "type": "float",
        "min": 0.25,
        "max": 4.0,
        "step": 0.25,
        "description": "Scale region frames before analysis. Higher helps noisy video but runs slower. 1.0 is unchanged.",
    },
    "SCREENSPACE_FAST_SCAN_SKIP_NONKEY": {
        "tab": "Screenspace",
        "group": "Analysis quality",
        "label": "Keyframes only in fast scans",
        "type": "bool",
        "description": "Fast scans decode only H.264 and HEVC keyframes when that loses no samples.",
    },
    "SCREENSPACE_REFERENCE_FRAMES_ONLY": {
        "tab": "Screenspace",
        "group": "Analysis quality",
        "label": "Skip B-frames",
        "type": "bool",
        "description": "Decode only frames others depend on. Halves scan CPU; samples may land slightly late.",
    },
    "SCREENSPACE_STATIC_FRAME_SKIP_THRESHOLD": {
        "tab": "Screenspace",
        "group": "Analysis quality",
        "label": "Static frame threshold",
        "type": "float",
        "min": 0.5,
        "max": 10.0,
        "step": 0.5,
        "description": "Similarity, Text, Numbers and Scene skip frames changed less than this. Lower catches subtler changes.",
    },
    "SCREENSPACE_GROUPED_TOOL_NAV": {
        "tab": "Screenspace",
        "group": "Interface",
        "label": "Group tools in menus",
        "type": "bool",
        "description": "Show the tools as category menus instead of one row of tabs.",
    },
    "SCREENSPACE_RESTORE_MARKERS_ON_EDIT": {
        "tab": "Screenspace",
        "group": "Interface",
        "label": "Restore markers on edit",
        "type": "bool",
        "description": "Editing a task moves the In and Out markers back to its original range.",
    },
    "SCREENSPACE_SHOW_CONFIDENCE_HISTOGRAM": {
        "tab": "Screenspace",
        "group": "Interface",
        "label": "Confidence histogram",
        "type": "bool",
        "description": "Show where detections cluster above the Results list, for tools that score confidence.",
    },
    "SCREENSPACE_GENERATE_TEMPLATE_HEATMAP": {
        "tab": "Screenspace",
        "group": "Heatmaps",
        "label": "Template heatmaps",
        "type": "bool",
        "description": "Make heatmap images and animations for Template tasks. Off saves time on long videos.",
    },
    "SCREENSPACE_GENERATE_SHAPE_HEATMAP": {
        "tab": "Screenspace",
        "group": "Heatmaps",
        "label": "Shape heatmaps",
        "type": "bool",
        "description": "Make heatmap images and animations for Shape tasks. Off saves time on long videos.",
    },
    "SCREENSPACE_GENERATE_FLOW_HEATMAP": {
        "tab": "Screenspace",
        "group": "Heatmaps",
        "label": "Flow heatmaps",
        "type": "bool",
        "description": "Make motion heatmap images and animations for Flow tasks.",
    },
    "SCREENSPACE_GENERATE_CHANGE_HEATMAP": {
        "tab": "Screenspace",
        "group": "Heatmaps",
        "label": "Change heatmaps",
        "type": "bool",
        "description": "Make heatmap images and animations for Change tasks. Off saves time on long videos.",
    },
    "SCREENSPACE_GENERATE_ATTENTION_HEATMAP": {
        "tab": "Screenspace",
        "group": "Heatmaps",
        "label": "Attention heatmaps",
        "type": "bool",
        "description": "Make heatmap images and animations for Attention tasks. The rolling animation resembles a gaze replay.",
    },
    "SCREENSPACE_BOUNDARY_MERGE_THRESHOLD": {
        "tab": "Screenspace",
        "group": "Boundaries",
        "label": "Merge threshold",
        "type": "float",
        "min": 0.0,
        "max": 1.0,
        "step": 0.01,
        "description": "Scene and Hybrid metrics merge neighboring periods at least this similar. Higher means fewer boundaries.",
    },
    "SCREENSPACE_BOUNDARY_TYPE_THRESHOLD": {
        "tab": "Screenspace",
        "group": "Boundaries",
        "label": "Scene type threshold",
        "type": "float",
        "min": 0.0,
        "max": 1.0,
        "step": 0.01,
        "description": "Scenes closer than this share a type letter (A1, A2). Higher means fewer types.",
    },
    "SCREENSPACE_BOUNDARY_RELATIVE_PRUNE_ENABLED": {
        "tab": "Screenspace",
        "group": "Boundaries",
        "label": "Drop weak boundaries",
        "type": "bool",
        "description": "Drop boundaries much weaker than the recording's typical scene change. Off keeps every boundary.",
    },
    # ── Transcription ──
    "TRANSCRIBE_ENABLED": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription",
        "label": "Transcribe clips",
        "type": "bool",
        "description": "Write a transcript for each generated clip.",
    },
    "TRANSCRIBE_MODEL": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription",
        "label": "Whisper model",
        "type": "model_select",
        "provider": "whisper",
        "description": "Larger models are more accurate and slower.",
    },
    "TRANSCRIBE_FORMAT": {
        "tab": "Transcription",
        "group": "Transcription",
        "label": "Transcript format",
        "type": "select",
        "options": ["md", "srt", "vtt"],
        "option_labels": {"md": "Markdown", "srt": "SRT", "vtt": "WebVTT"},
        "description": "File format for clip transcripts.",
    },
    "TRANSCRIBE_PREWARM": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription",
        "label": "Preload Whisper",
        "type": "select",
        "options": ["off", "queue_open", "page_load"],
        "option_labels": {
            "off": "Never",
            "queue_open": "When a pill needs it",
            "page_load": "When the page opens",
        },
        "description": "When the Transcripts page loads Whisper early. A pill needs it on hover or open.",
    },
    "TRANSCRIBE_CPU_THREADS": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription",
        "label": "CPU threads",
        "type": "int",
        "min": 0,
        "max": 64,
        "step": 1,
        "description": "CPU threads for Whisper. 0 uses all cores.",
    },
    "TRANSCRIBE_DEVICE": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription",
        "label": "Compute device",
        "type": "select",
        "options": ["auto", "cpu", "cuda"],
        "option_labels": {
            "auto": "Automatic",
            "cpu": "CPU",
            "cuda": "NVIDIA GPU (CUDA)",
        },
        "description": "Automatic uses CUDA only where you installed it. The desktop app always uses the CPU.",
    },
    "TRANSCRIBE_SPEAKERS": {
        "tab": "Transcription",
        "ai": "ai",
        "group": "Speakers",
        "label": "Label speakers",
        "type": "bool",
        "description": "Label each line with who speaks. Each participant pill can override this.",
    },
    "TRANSCRIBE_SPEAKER_MAX": {
        "tab": "Transcription",
        "ai": "ai",
        "group": "Speakers",
        "label": "Max speakers",
        "type": "int",
        "min": 2,
        "max": 8,
        "step": 1,
        "description": "Most speakers to tell apart per session, 2 to 8.",
    },
    "MARK_CATEGORIES": {
        "tab": "Transcription",
        "group": "Marks",
        "label": "Mark categories",
        "type": "mark_categories",
        "description": "Categories for marking transcript lines, each with a label and color.",
    },
    "TRANSCRIBE_REDACT": {
        "tab": "Transcription",
        "group": "Redaction",
        "label": "Redact personal data",
        "type": "bool",
        "description": "Replace names, emails, phones, addresses and ids with placeholders. Needs the Redact model below.",
    },
    "TRANSCRIBE_REDACT_MIN_SCORE": {
        "tab": "Transcription",
        "group": "Redaction",
        "label": "Detection confidence",
        "type": "float",
        "min": 0.3,
        "max": 0.95,
        "step": 0.05,
        "ai": "ai",
        "description": "Confidence a find needs before it is redacted. Lower catches more, with more false positives.",
    },
    "TRANSCRIBE_REDACT_ORG": {
        "tab": "Transcription",
        "group": "Redaction",
        "label": "Redact organizations",
        "type": "bool",
        "ai": "ai",
        "description": "Also redact organization and company names.",
    },
    "TRANSCRIBE_BEAM_SIZE": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "Beam size",
        "type": "int",
        "min": 1,
        "max": 5,
        "step": 1,
        "description": "1 is fastest. Higher is slower and slightly more accurate.",
    },
    "TRANSCRIBE_VAD_FILTER": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "Skip silence (VAD)",
        "type": "bool",
        "description": "Transcribe only the speech Silero VAD finds. Cuts invented text during long silences.",
    },
    "TRANSCRIBE_VAD_THRESHOLD": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "VAD threshold",
        "type": "float",
        "min": 0.0,
        "max": 1.0,
        "step": 0.05,
        "description": "Speech probability VAD needs. Lower catches quieter speech and drops fewer words.",
    },
    "TRANSCRIBE_VAD_SPEECH_PAD_MS": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "VAD padding (ms)",
        "type": "int",
        "min": 0,
        "max": 1000,
        "step": 50,
        "description": "Padding around each speech span, so VAD doesn't clip the first or last word.",
    },
    "TRANSCRIBE_VAD_MIN_SILENCE_MS": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "VAD minimum silence (ms)",
        "type": "int",
        "min": 0,
        "max": 10000,
        "step": 250,
        "description": "Shortest silence that splits speech. Higher gives fewer, longer spans.",
    },
    "TRANSCRIBE_NO_SPEECH_THRESHOLD": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "No-speech threshold",
        "type": "float",
        "min": 0.0,
        "max": 1.0,
        "step": 0.05,
        "description": "Drop segments whose no-speech probability is above this.",
    },
    "TRANSCRIBE_LOG_PROB_THRESHOLD": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "Log-probability threshold",
        "type": "float",
        "min": -2.0,
        "max": 0.0,
        "step": 0.1,
        "description": "Drop segments whose average log probability is below this. Higher drops more.",
    },
    "TRANSCRIBE_COMPRESSION_RATIO_THRESHOLD": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "Compression ratio threshold",
        "type": "float",
        "min": 1.0,
        "max": 10.0,
        "step": 0.1,
        "description": "Drop segments whose compression ratio is above this. Catches repeating loops.",
    },
    "TRANSCRIBE_HALLUCINATION_SILENCE_THRESHOLD": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "Hallucination silence (s)",
        "type": "float",
        "min": 0.0,
        "max": 10.0,
        "step": 0.5,
        "description": "Skip likely invented text near this much silence. 0 is off; on adds word timing.",
    },
    "TRANSCRIBE_CONDITION_ON_PREVIOUS_TEXT": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "Use previous text",
        "type": "bool",
        "description": "Give Whisper the previous line as context. Off stops one invented line causing the next.",
    },
    "TRANSCRIBE_WORD_TIMESTAMPS": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "Word timestamps",
        "type": "bool",
        "description": "Time each word for tighter lines and playback highlights. Adds 10 to 30% decode time.",
    },
    "TRANSCRIBE_EDGE_SNAP": {
        "tab": "Transcription",
        "ai": "transcription",
        "group": "Transcription quality",
        "advanced": True,
        "label": "Snap line edges",
        "type": "bool",
        "description": "Trim silence at line edges using the audio's speech energy. Costs almost nothing.",
    },
    # ── Hotkeys ──
    "HOTKEY_OVERRIDES": {
        "tab": "Hotkeys",
        "group": "",
        "label": "Keyboard shortcuts",
        "type": "hotkeys",
        "description": "Click a shortcut to rebind it. An empty shortcut is turned off.",
    },
    # ── Summaries ──
    "LLM_SUMMARY_ENABLED": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "Automatic runs",
        "label": "Summaries",
        "type": "bool",
        "description": "Summarize each transcript when transcription finishes. Off leaves it to the Regenerate button.",
    },
    "LLM_CITATIONS_ENABLED": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "Automatic runs",
        "label": "Citations",
        "type": "bool",
        "description": "Link summary claims to transcript lines after each summary. Off leaves it to Regenerate.",
    },
    "LLM_FRICTION_ENABLED": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "Automatic runs",
        "label": "Friction moments",
        "type": "bool",
        "description": "Find friction moments after each summary. Off leaves it to the Run button.",
    },
    "LLM_REPORT_ENABLED": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "Automatic runs",
        "label": "Reports",
        "type": "bool",
        "description": "Write a mini-report after each summary. Off by default; use Overview → Reports instead.",
    },
    "LLM_SUMMARY_PROMPT": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "AI prompts",
        "advanced": True,
        "label": "Summary prompt",
        "type": "prompt",
        "placeholders": ["text"],
        "description": "Writes each summary. The transcript goes where {text} is.",
    },
    "LLM_CITATIONS_SYSTEM": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "AI prompts",
        "advanced": True,
        "label": "Citations instruction",
        "type": "prompt",
        "placeholders": [],
        "description": "System instruction for the citations pass.",
    },
    "LLM_CITATIONS_PROMPT": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "AI prompts",
        "advanced": True,
        "label": "Citations prompt",
        "type": "prompt",
        "placeholders": ["claims", "transcript"],
        "description": "Links summary claims to transcript lines.",
    },
    "LLM_FRICTION_SYSTEM": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "AI prompts",
        "advanced": True,
        "label": "Friction instruction",
        "type": "prompt",
        "placeholders": [],
        "description": "System instruction for the friction pass.",
    },
    "LLM_FRICTION_PROMPT": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "AI prompts",
        "advanced": True,
        "label": "Friction prompt",
        "type": "prompt",
        "placeholders": ["summary", "segments", "limit"],
        "description": "Picks friction moments from the scored lines.",
    },
    "LLM_REPORT_SYSTEM": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "AI prompts",
        "advanced": True,
        "label": "Report instruction",
        "type": "prompt",
        "placeholders": [],
        "description": "System instruction for the report pass.",
    },
    "LLM_REPORT_PROMPT": {
        "tab": "Summaries",
        "ai": "ai",
        "group": "AI prompts",
        "advanced": True,
        "label": "Report prompt",
        "type": "prompt",
        "placeholders": ["participant", "summary", "observations", "bookmarks"],
        "description": "Writes each participant's mini-report.",
    },
    # ── Models ──
    # model_slot entries render as role tiles in Settings → Models.
    "LLM_SUMMARY_MODEL": {
        "tab": "Models",
        "ai": "ai",
        "group": "Models",
        "label": "Summary",
        "type": "model_slot",
        "provider": "llm",
        "description": "Model for summaries and citations.",
    },
    "LLM_FRICTION_MODEL": {
        "tab": "Models",
        "ai": "ai",
        "group": "Models",
        "label": "Friction",
        "type": "model_slot",
        "provider": "llm",
        # Blank value inherits LLM_SUMMARY_MODEL; the tile shows this label.
        "emptyLabel": "Same as Summary",
        "description": "Model for friction moments.",
    },
    "LLM_REPORT_MODEL": {
        "tab": "Models",
        "ai": "ai",
        "group": "Models",
        "label": "Report",
        "type": "model_slot",
        "provider": "llm",
        # Blank value inherits LLM_SUMMARY_MODEL; the tile shows this label.
        "emptyLabel": "Same as Summary",
        "description": "Model for mini-reports.",
    },
    "LLM_INVESTIGATE_MODEL": {
        "tab": "Models",
        "ai": "ai",
        "group": "Models",
        "label": "Investigate",
        "type": "model_slot",
        "provider": "llm",
        # Blank value inherits LLM_SUMMARY_MODEL; the tile shows this label.
        "emptyLabel": "Same as Summary",
        "description": "Model for Overview → Investigate. Larger models use tools more reliably.",
    },
    "LLM_VISION_ENABLED": {
        "tab": "Models",
        "ai": "ai",
        "group": "Vision",
        "label": "Let Investigate see frames",
        "type": "bool",
        "description": "Sends video frames to Investigate. Add vision with a model's eye icon. Off saves memory.",
    },
    "LLM_BASE_URL": {
        "tab": "Models",
        "ai": "ai",
        "group": "Server",
        "advanced": True,
        "label": "LLM server URL",
        "type": "str",
        # Checked as an http(s) address on save.
        "format": "url",
        "description": "Address of the local llama-server router.",
    },
    "LLM_INVESTIGATE_SYSTEM": {
        "tab": "Models",
        "ai": "ai",
        "group": "Investigate prompts",
        "advanced": True,
        "label": "Investigate instruction",
        "type": "prompt",
        "placeholders": [],
        "description": "Tells the Investigate model how to use its tools and when to finish.",
    },
    "LLM_INVESTIGATE_VISION": {
        "tab": "Models",
        "ai": "ai",
        "group": "Investigate prompts",
        "advanced": True,
        "label": "Vision instruction",
        "type": "prompt",
        "placeholders": [],
        "description": "Added to the Investigate instruction when the model can see frames.",
    },
}
