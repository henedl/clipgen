/* clipgen Transcripts page.
 *
 * Editor for per-participant Whisper transcripts, plus cross-references into
 * Screenspace events and the source spreadsheet. Two long-running side flows
 * piggyback on the same `state`:
 *
 *   - Transcription warmup: a single `tryPostTranscriptionWarmup()` post that
 *     asks the backend to preload the Whisper model. `_transcriptionWarmupPosted`
 *     guards it so we never double-post per page load.
 *   - Summary / citations: LLM-generated; the agents satellite polls the
 *     backend until the result lands or the user navigates away.
 */

(function () {
  "use strict";

  var state = {
    participants: [],
    // "<pid>/<agent>" -> the failure reason already toasted for that run.
    agentErrorsSeen: {},
    selectedParticipant: null,
    segments: [],
    // {enabled, labels, count} from api/transcript; null until loaded.
    speakers: null,
    // False when the bundled speaker model is missing; the pill switch disables.
    speakerModel: true,
    // {enabled, count, detected} from api/transcript; null until loaded.
    redaction: null,
    // False until the Redact model is downloaded; the pill switch disables.
    redactModel: true,
    corrections: [],
    knownTerms: [],
    redactTerms: [],
    tasks: [],
    // Task id -> { at, progress } for cancels in flight; server still reports "running".
    cancellingTasks: {},
    // Transcribe-range markers in global-timeline seconds; null = unset. Video satellite owns.
    inMarker: null,
    outMarker: null,
    searchQuery: "",
    searchResults: null,
    activeSegmentIndex: -1,
    editingTextEl: null,
    lastMarkCategory: "bookmark",
    streamingParticipant: null,
    ssEvents: [],
    ssEventsVersion: null, // events_version cursor; unchanged ticks skip the payload
    sheetVersion: null, // sheet_version cursor, same idea for ../studio/api/sheet
    sheetRows: [],
    sheetBaselines: {}, // ../studio/api/sheet/baseline values by participant
    sheetLoaded: false,
    // Whether a spreadsheet is loaded at all — gates the per-pill off-sheet badge.
    hasSheet: false,
    xrefPoller: null,
    xrefEligible: false,
    xrefIndex: { eventsByParticipant: {}, sheetByParticipant: {} },
    // A #tab= deep link; the first tab restore takes it once.
    pendingTab: null,
    // Seconds from a #t= deep link, used once when the video loads.
    pendingSeek: null,
    summaryEditing: false,
    summaryText: "",
    summaryCitations: null,
    citationsGenerating: false,
    frictionData: null,
    // Owner of frictionData; loadFriction blanks the pane only when this changes.
    frictionPid: null,
    frictionBySegId: {},
    frictionGenerating: false,
    // Server-recorded run start (epoch ms); survives navigation. Null while idle.
    frictionStartedAt: null,
    // "off" | "highlight" | "isolate". Persisted; owned by transcripts-agents.js.
    frictionMode: "off",
    // Score band the filter keeps; starts fully open so the histogram shows everything.
    frictionMin: 0,
    frictionMax: 1,
    // Separate filters per evidence source (scorer vs agent); both persist.
    frictionCategoryFilter: null,
    frictionMomentFilter: null,
    // Outputs of _recomputeFrictionMatches; every friction consumer reads these.
    frictionMatchBySegId: {},
    // Union of both sources, strongest score per line; the timeline band draws this.
    frictionBandBySegId: {},
    frictionVisibleMoments: [],
    frictionCitedBySegId: {},
    // Filtered moments citing segment ids no longer in state.segments.
    frictionUnsourcedMoments: 0,
    frictionMomentIndex: -1,
    transcribePrewarm: "queue_open",
    modelStatus: null,
    videoPlaying: false,
    videoMuted: false,
    // From /api/audio-info; feeds the volume popover's track caption and mixer.
    audioTracks: [],
    audioPanel: null, // ClipgenVideoControls audio-popover controller
    videoPlaybackRate: 1,
    ccEnabled: false,
    videoCollapsed: false,
    // Lazy .segment-row cache, invalidated on re-render. frictionTooltipShown arbitrates #trTooltip.
    cachedSegmentRows: null,
    frictionTooltipShown: false,
    // Bumped per participant switch; late-resolving fetches compare and bail.
    participantReqVer: 0,
    // Keyboard cursor into the participant-options dropdown (-1 = none); see pillNav*.
    pillOptionsCursor: -1,
  };

  var _transcriptionWarmupPosted = false;
  // Prewarm confirms downloads; a declined model is not re-asked until it changes.
  var _prewarmDownloadPrompting = false;
  var _prewarmDeclinedModel = null;
  // Last-known TRANSCRIBE_MODEL; a change resets the prewarm guards.
  var _lastTranscribeModel = null;
  var _modelHintPoller = null;
  var _hadActiveTranscriptionLastPoll = false;

  // ---- Helpers (showToast: 2500ms hide; shared default in utils.js is 3000ms) ----

  var _utilsShowToast = window.showToast;
  function showToast(msg) {
    _utilsShowToast(msg, { durationMs: 2500 });
  }

  // ---- Nav links ----

  function checkNavLinks() {
    apiGet("../api/status").then(function () {
      state.xrefEligible = true;
      startXrefPolling();
    }).catch(function () {});
  }

  // ---- Cross-reference data ----

  function startXrefPolling() {
    if (!state.xrefEligible || state.xrefPoller) return;
    // Re-arm the sheet leg; a sheet may have opened from another tab since.
    _sheetXrefIdle = false;
    state.xrefPoller = createPoller(loadCrossRefData, 30000, { label: "transcripts.xref" });
    state.xrefPoller.start();
  }

  function stopXrefPolling() {
    if (state.xrefPoller) {
      state.xrefPoller.stop();
      state.xrefPoller = null;
    }
  }

  // Per-source unreachable flag for the status tooltip; a good poll clears it.
  function _markXrefSource(source, failed) {
    var prev = !!(state.xrefErrors && (state.xrefErrors.screenspace || state.xrefErrors.studio));
    if (!state.xrefErrors) state.xrefErrors = { screenspace: false, studio: false };
    state.xrefErrors[source] = failed;
    var now = state.xrefErrors.screenspace || state.xrefErrors.studio;
    if (now && !prev && !state.xrefErrorToastShown) {
      state.xrefErrorToastShown = true;
      showToast("Cross-references unavailable. Is Screenspace/Studio running?");
    }
    if (!now) state.xrefErrorToastShown = false;
    updateStatusIndicator();
  }

  // Set after sheet_loaded: false; stops polling the sheet until tab focus re-arms.
  var _sheetXrefIdle = false;

  // The config _buildSheetIndex parses with; a change invalidates the index.
  function _sheetParseConfigKey() {
    return JSON.stringify([
      CLIPGEN_CONFIG.defaultDuration,
      CLIPGEN_CONFIG.annotationKeyphrases,
      CLIPGEN_CONFIG.ignoredTimestampTokens,
    ]);
  }

  // Both legs echo a version cursor; an unchanged tick skips payload and index rebuild.
  function loadCrossRefData() {
    var eventsUrl = "../screenspace/api/events?excluded=false";
    if (state.ssEventsVersion != null) eventsUrl += "&events_version=" + state.ssEventsVersion;
    apiGet(eventsUrl)
      .then(function (data) {
        _markXrefSource("screenspace", false);
        if (!data.ok) return;
        if (data.events_version != null) state.ssEventsVersion = data.events_version;
        if (data.events_unchanged) return;
        state.ssEvents = data.events || [];
        _buildEventsIndex();
      })
      .catch(function () { _markXrefSource("screenspace", true); });

    if (_sheetXrefIdle) return;
    var sheetUrl = "../studio/api/sheet";
    if (state.sheetVersion != null) sheetUrl += "?sheet_version=" + state.sheetVersion;
    apiGet(sheetUrl)
      .then(function (data) {
        _markXrefSource("studio", false);
        if (data.ok && data.sheet_loaded === false) _sheetXrefIdle = true;
        if (!data.ok) return;
        var parseBefore = _sheetParseConfigKey();
        clipgenApplyConfig(data.config);
        if (data.sheet_version != null) state.sheetVersion = data.sheet_version;
        if (data.sheet_unchanged) {
          // Same rows, new parse rules: the index is stale even though the sheet is not.
          if (state.sheetLoaded && _sheetParseConfigKey() !== parseBefore) _buildSheetIndex();
          return;
        }
        state.sheetRows = data.rows || [];
        // A baseline column holds clock times; without it the index is misplaced.
        return apiGet("../studio/api/sheet/baseline")
          .then(function (b) { state.sheetBaselines = (b && b.baselines) || {}; })
          // Forget the cursor too, or sheet_unchanged skips this fetch for good.
          .catch(function () { state.sheetBaselines = {}; state.sheetVersion = null; })
          .then(function () {
            state.sheetLoaded = true;
            _buildSheetIndex();
          });
      })
      .catch(function () { _markXrefSource("studio", true); });
  }

  function parseSheetTimestamps(raw, pid) {
    var segs = parseClipSegmentsForCell(raw, state.sheetBaselines[pid], CLIPGEN_CONFIG.defaultDuration);
    return segs.map(function (s) {
      return { start: s.startSeconds, duration: s.duration };
    });
  }

  // Per-participant indexes sorted by start so findOverlapsForSearch can binary-search.

  function _buildEventsIndex() {
    var byP = {};
    for (var i = 0; i < state.ssEvents.length; i++) {
      var ev = state.ssEvents[i];
      var p = ev.participant;
      if (!byP[p]) byP[p] = [];
      byP[p].push({ in: ev.time_in, out: ev.time_out, ev: ev });
    }
    for (var k in byP) {
      byP[k].sort(function (a, b) { return a.in - b.in; });
    }
    state.xrefIndex.eventsByParticipant = byP;
  }

  function _buildSheetIndex() {
    var byP = {};
    for (var j = 0; j < state.sheetRows.length; j++) {
      var row = state.sheetRows[j];
      if (!row.cells) continue;
      for (var p in row.cells) {
        var cell = row.cells[p];
        if (!cell || !cell.valid) continue;
        var segs = parseSheetTimestamps(cell.value, p);
        if (segs.length === 0) continue;
        if (!byP[p]) byP[p] = [];
        for (var k = 0; k < segs.length; k++) {
          byP[p].push({
            start: segs[k].start,
            end: segs[k].start + segs[k].duration,
            observation: row.observation,
            category: row.category,
            rowIdx: j,
          });
        }
      }
    }
    for (var pp in byP) {
      byP[pp].sort(function (a, b) { return a.start - b.start; });
    }
    state.xrefIndex.sheetByParticipant = byP;
  }

  // First index where keyFn(arr[i]) >= value.
  function _lowerBound(arr, value, keyFn) {
    var lo = 0;
    var hi = arr.length;
    while (lo < hi) {
      var mid = (lo + hi) >>> 1;
      if (keyFn(arr[mid]) < value) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  }

  function findOverlapsForSearch(participant, start, end) {
    var result = { screenspaceEvents: [], sheetObservations: [] };

    var events = state.xrefIndex.eventsByParticipant[participant];
    if (events && events.length > 0) {
      // Sorted by `in`, so lower-bound on `end` is the exclusive upper cursor.
      var upper = _lowerBound(events, end, function (e) { return e.in; });
      for (var i = 0; i < upper; i++) {
        if (events[i].out > start) result.screenspaceEvents.push(events[i].ev);
      }
    }

    var segs = state.xrefIndex.sheetByParticipant[participant];
    if (segs && segs.length > 0) {
      var upper2 = _lowerBound(segs, end, function (s) { return s.start; });
      // One observation per row, in sheet row order.
      var seenRow = {};
      var matches = [];
      for (var m = 0; m < upper2; m++) {
        if (segs[m].end <= start) continue;
        var rid = segs[m].rowIdx;
        if (seenRow[rid]) continue;
        seenRow[rid] = true;
        matches.push(segs[m]);
      }
      matches.sort(function (a, b) { return a.rowIdx - b.rowIdx; });
      for (var n = 0; n < matches.length; n++) {
        result.sheetObservations.push({
          observation: matches[n].observation,
          category: matches[n].category,
        });
      }
    }

    return result;
  }

  // ---- Participants ----

  function needsTranscription() {
    for (var i = 0; i < state.participants.length; i++) {
      var p = state.participants[i];
      if (p.has_video && !p.has_transcript) return true;
    }
    return false;
  }

  function applyTranscriptionModelHint(data) {
    if (!data || !data.ok) return;
    state.modelStatus = data;
    // Seed once; only settings saves update it afterwards.
    if (data.model && _lastTranscribeModel === null) _lastTranscribeModel = data.model;
    updateStatusIndicator();
  }

  // ---- Status indicator ----

  function _taskForSelectedParticipant() {
    var pid = state.selectedParticipant;
    if (!pid) return null;
    var latest = null;
    // Running beats queued beats finished; among finished tasks the newest wins.
    var order = { running: 2, queued: 1 };
    for (var i = 0; i < state.tasks.length; i++) {
      var t = state.tasks[i];
      if (t.participant !== pid || _isSpeakerTask(t) || _isRedactTask(t)) continue;
      if (!latest) { latest = t; continue; }
      var rank = order[t.status] || 0, latestRank = order[latest.status] || 0;
      if (rank > latestRank || (rank === latestRank && t.created_at > latest.created_at)) latest = t;
    }
    return latest;
  }

  // Diarization rides the same task list; streaming and ETA paths must skip it.
  function _isSpeakerTask(t) {
    return !!t && t.kind === "speakers";
  }

  // The redact pass rides the same list too.
  function _isRedactTask(t) {
    return !!t && t.kind === "redact";
  }

  // Newest task of `kind` for `pid`; null if none.
  function latestTask(pid, kind) {
    if (!pid) return null;
    var latest = null;
    for (var i = 0; i < state.tasks.length; i++) {
      var t = state.tasks[i];
      if (t.participant !== pid || t.kind !== kind) continue;
      if (!latest || t.created_at > latest.created_at) latest = t;
    }
    return latest;
  }

  // Every surface that words task progress asks this, so they agree.
  function _cancelPending(task) {
    return !!(task && state.cancellingTasks[task.id]);
  }

  function participantById(pid) {
    if (!pid) return null;
    for (var i = 0; i < state.participants.length; i++) {
      if (state.participants[i].id === pid) return state.participants[i];
    }
    return null;
  }

  function _selectedParticipantRow() {
    return participantById(state.selectedParticipant);
  }

  // Whole percent of a running download, "" until its size is known.
  function _downloadPercent(d) {
    return d.total ? Math.min(100, Math.floor(100 * d.completed / d.total)) + "%" : "";
  }

  function _modelLine() {
    var ms = state.modelStatus;
    if (!ms) return "Model: loading\u2026";
    if (ms.loaded) return "Model: ready" + (ms.model ? " \u00B7 " + ms.model : "");
    if (ms.download) return "Model: downloading\u2026 " + _downloadPercent(ms.download);
    if (ms.warming) return "Model: loading\u2026";
    if (ms.error) return ms.error;
    if (ms.prewarm === "off") return "Model: idle (loads on demand)";
    return "Model: not loaded";
  }

  function _modelHasFailed() {
    var ms = state.modelStatus;
    return !!(ms && ms.error && !ms.loaded && !ms.warming);
  }

  function computeIndicatorState() {
    var pid = state.selectedParticipant;
    var task = _taskForSelectedParticipant();
    var spk = latestTask(pid, "speakers");
    var red = latestTask(pid, "redact");
    var row = _selectedParticipantRow();
    var cls = "status-indicator--ready";
    var taskLine;

    if (!pid) {
      taskLine = "No participant selected";
    } else if (_cancelPending(task)) {
      // Still --working: the worker is winding down.
      cls = "status-indicator--working";
      taskLine = pid + ": cancelling…";
    } else if (task && task.status === "running" && task.phase === "downloading_model") {
      cls = "status-indicator--working";
      taskLine = pid + ": downloading model\u2026 " + Math.floor((task.download_progress || 0) * 100) + "%";
    } else if (task && task.status === "running" && task.phase === "loading_model") {
      cls = "status-indicator--working";
      taskLine = pid + ": loading transcription model\u2026";
    } else if (task && task.status === "running" && task.phase === "diarizing") {
      cls = "status-indicator--working";
      taskLine = pid + ": detecting speakers\u2026 " + Math.round((task.progress || 0) * 100) + "%";
    } else if (task && task.status === "running") {
      cls = "status-indicator--working";
      var pct = Math.round((task.progress || 0) * 100);
      taskLine = pid + ": transcribing\u2026 " + pct + "%" + _txEtaSuffix(pid, task);
    } else if (task && task.status === "queued") {
      cls = "status-indicator--working";
      taskLine = pid + ": queued";
    } else if (task && task.status === "failed") {
      cls = "status-indicator--error";
      taskLine = pid + ": transcription failed" + (task.error ? " (" + task.error + ")" : "");
    } else if (spk && spk.status === "running") {
      cls = "status-indicator--working";
      taskLine = pid + ": detecting speakers\u2026 " + Math.round((spk.progress || 0) * 100) + "%";
    } else if (spk && spk.status === "queued") {
      cls = "status-indicator--working";
      taskLine = pid + ": speaker detection queued";
    } else if (spk && spk.status === "failed" && speakersOn()) {
      cls = "status-indicator--error";
      taskLine = pid + ": speaker detection failed" + (spk.error ? " (" + spk.error + ")" : "");
    } else if (red && red.status === "running") {
      cls = "status-indicator--working";
      taskLine = pid + ": redacting… " + Math.round((red.progress || 0) * 100) + "%";
    } else if (red && red.status === "queued") {
      cls = "status-indicator--working";
      taskLine = pid + ": redaction queued";
    } else if (red && red.status === "failed" && state.redaction && state.redaction.enabled) {
      cls = "status-indicator--error";
      taskLine = pid + ": redaction failed" + (red.error ? " (" + red.error + ")" : "") +
        (red.holds_summary ? " \u00B7 summary not started" : "");
    } else if (row && row.has_transcript) {
      taskLine = pid + ": " + (row.segment_count || 0) + " segments";
      if (row.has_stale_artifacts) taskLine += " \u00B7 artifacts outdated";
    } else if (row && row.has_video) {
      taskLine = pid + ": not transcribed";
    } else {
      taskLine = pid + ": no source video";
    }

    // Model failure overrides every state except an active task.
    if (cls !== "status-indicator--working" && _modelHasFailed()) {
      cls = "status-indicator--error";
    }

    var lines = [_modelLine(), taskLine];
    if (state.xrefErrors && (state.xrefErrors.screenspace || state.xrefErrors.studio)) {
      var down = [];
      if (state.xrefErrors.screenspace) down.push("Screenspace");
      if (state.xrefErrors.studio) down.push("Studio");
      lines.push("Cross-references unavailable (" + down.join(", ") + ")");
    }
    var ariaLabel;
    if (cls === "status-indicator--working") ariaLabel = taskLine;
    else if (cls === "status-indicator--error") ariaLabel = lines.join(" \u2014 ");
    else ariaLabel = "Ready \u2014 " + taskLine;

    return { cls: cls, ariaLabel: ariaLabel, lines: lines };
  }

  function updateStatusIndicator() {
    var indicator = qs("#trStatusIndicator");
    if (!indicator) return;
    var s = computeIndicatorState();
    indicator.classList.remove(
      "status-indicator--ready",
      "status-indicator--error",
      "status-indicator--working"
    );
    indicator.classList.add(s.cls);
    indicator.setAttribute("aria-label", s.ariaLabel);
    var sr = qs("#trStatusSr");
    if (sr) sr.textContent = s.lines.join(" \u2014 ");
  }

  function initStatusIndicatorTooltip() {
    var indicator = qs("#trStatusIndicator");
    if (!indicator) return;
    attachHoverTooltip(indicator, function () {
      return computeIndicatorState().lines.join("\n");
    }, { multiline: true, align: "center" });
    updateStatusIndicator();
  }

  // Repaint task wording now, without waiting for the poll. Keep out of _txEtaTicker.
  function refreshTranscribeWording() {
    updateStatusIndicator();
    var task = _taskForSelectedParticipant();
    _setTranscriptEmptyText(task);
    var txt = document.querySelector("#segmentList .streaming-text");
    if (txt && task) txt.textContent = _streamingTextStr(task.progress || 0);
  }

  function refreshTranscriptionModelHintOnce() {
    apiGet("api/transcribe/model-status")
      .then(function (data) {
        applyTranscriptionModelHint(data);
      })
      .catch(function () {});
  }

  function stopModelHintPoll() {
    if (_modelHintPoller) {
      _modelHintPoller.stop();
      _modelHintPoller = null;
    }
  }

  // Drop the cached models reply; never mid-download (would re-prompt).
  function _invalidateModelsCache() {
    _trModelsCache = null;
    _trModelsCachePromise = null;
  }

  function startModelHintPoll() {
    stopModelHintPoll();
    var ticks = 0;
    var poll = function () {
      ticks++;
      if (ticks > 120) {
        stopModelHintPoll();
        return;
      }
      apiGet("api/transcribe/model-status")
        .then(function (data) {
          if (!data.ok) return;
          applyTranscriptionModelHint(data);
          // The limit is for loads; a large download takes longer.
          if (data.download) ticks = 0;
          // Loaded, or warmup ended without loading; the next attempt re-confirms.
          if (data.loaded || !data.warming) {
            stopModelHintPoll();
            _invalidateModelsCache();
          }
        })
        .catch(function () {});
    };
    _modelHintPoller = createPoller(poll, 1500, { label: "transcripts.modelHint" });
    _modelHintPoller.start();
  }

  function maybeWarmOnPillHover(p, s) {
    if (state.transcribePrewarm !== "queue_open") return;
    if (!s || s.status === "completed") return;
    tryPostTranscriptionWarmup();
  }

  // Preload the Whisper model once per page load; the flag resets unless a load began.
  function tryPostTranscriptionWarmup() {
    if (_transcriptionWarmupPosted) return;
    if (clipgenAiOff("transcription")) return;
    if (state.transcribePrewarm === "off") return;
    if (!needsTranscription()) return;
    _transcriptionWarmupPosted = true;
    apiPost("api/transcribe/warmup", {})
      .then(function (data) {
        if (data.ok && data.skipped) {
          if (data.reason === "model_not_cached") {
            _confirmPrewarmDownload(data);
            return;
          }
          _transcriptionWarmupPosted = false;
          refreshTranscriptionModelHintOnce();
          return;
        }
        _handleWarmupReply(data);
      })
      .catch(function () {
        _transcriptionWarmupPosted = false;
      });
  }

  // Poll a running warmup, repaint when loaded, else allow a retry.
  function _handleWarmupReply(d) {
    if (d.ok && (d.started || d.already_warming)) {
      startModelHintPoll();
    } else if (d.ok && d.already_loaded) {
      refreshTranscriptionModelHintOnce();
    } else {
      _transcriptionWarmupPosted = false;
    }
  }

  // Confirm before downloading; confirm re-posts with force=true, decline stops re-asking.
  function _confirmPrewarmDownload(data) {
    if (_prewarmDownloadPrompting) return;
    // A guest cannot download onto the host; treat it as declined.
    var guest = document.documentElement.hasAttribute("data-collab-guest");
    if (guest || _prewarmDeclinedModel === data.model) {
      _transcriptionWarmupPosted = true;
      refreshTranscriptionModelHintOnce();
      return;
    }
    _prewarmDownloadPrompting = true;
    confirmModelInstall({
      kind: "whisper",
      prewarm: true,
      model: data.model,
      sizeMb: data.size_mb,
    }).then(function (ok) {
      _prewarmDownloadPrompting = false;
      if (!ok) {
        _prewarmDeclinedModel = data.model;
        _transcriptionWarmupPosted = true;
        refreshTranscriptionModelHintOnce();
        return;
      }
      apiPost("api/transcribe/warmup", { force: true })
        .then(_handleWarmupReply)
        .catch(function () {
          _transcriptionWarmupPosted = false;
        });
    });
  }

  // The #P07 deep link applies once; later refreshes must not re-hijack selection.
  var _hashPidApplied = false;

  // hashchange: jump to the linked participant, tab and time without a reload.
  function _applyHashLink() {
    var link = clipgenParseHash();
    var known = link.participant && findById(state.participants, link.participant);
    if (known && link.participant !== state.selectedParticipant) {
      state.pendingTab = link.tab || null;
      state.pendingSeek = link.t;
      selectParticipant(link.participant);
      return;
    }
    if (link.tab && TS.selectTab) TS.selectTab(link.tab);
    if (link.t != null) seekVideo(link.t);
  }

  // A failed boot fetch must replace the skeleton placeholders with real empty states.
  function _clearBootPlaceholders() {
    if (state.participants.length) return;
    renderPills();
    renderEmptyState();
  }

  // Toast failed AI runs for every participant, deduped per pid/agent until cleared.
  function _reportAgentErrors(participants) {
    var live = {};
    for (var i = 0; i < participants.length; i++) {
      var pid = participants[i].id;
      var errors = participants[i].agent_errors || {};
      for (var agent in errors) {
        if (!Object.prototype.hasOwnProperty.call(errors, agent)) continue;
        live[pid + "/" + agent] = true;
        reportAgentError(pid, agent, errors[agent]);
      }
    }
    var seen = state.agentErrorsSeen;
    for (var known in seen) {
      if (!Object.prototype.hasOwnProperty.call(live, known)) delete seen[known];
    }
  }

  // Shared with the per-agent panel polls; first caller wins, the rest dedupe.
  function reportAgentError(pid, agentKey, message) {
    if (!message) return;
    var key = pid + "/" + agentKey;
    if (state.agentErrorsSeen[key] === message) return;
    state.agentErrorsSeen[key] = message;
    showToast(pid + " " + agentKey + ": " + message);
  }

  function loadParticipants() {
    return apiGet("api/participants").then(function (data) {
      if (!data.ok) {
        _clearBootPlaceholders();
        return;
      }
      // Primary config channel; the xref sheet leg only refreshes it later.
      if (data.config) clipgenApplyConfig(data.config);
      state.participants = data.participants;
      _reportAgentErrors(data.participants);
      state.hasSheet = !!data.has_sheet;
      state.speakerModel = data.speaker_model !== false;
      state.redactModel = data.redact_model !== false;
      state.redactTerms = data.redact_terms || [];
      state.transcribePrewarm = data.transcribe_prewarm || "queue_open";
      renderPills();
      refreshTopNavActions();

      if (!needsTranscription()) {
        _transcriptionWarmupPosted = false;
      } else if (state.transcribePrewarm === "page_load") {
        tryPostTranscriptionWarmup();
      }
      refreshTranscriptionModelHintOnce();

      // Precedence: #P07 deep link (once) > in-memory selection > localStorage.
      var hashPid = _hashPidApplied ? "" : clipgenHashParticipant();
      if (hashPid && state.participants.length) _hashPidApplied = true;
      var pick = clipgenPickParticipant(state.participants, {
        hashPid: hashPid,
        currentId: state.selectedParticipant,
        storedId: getStoredUIState("transcripts").selectedParticipant,
      });
      if (pick) {
        if (pick !== state.selectedParticipant) selectParticipant(pick);
        return;
      }

      // Auto-select first participant with a transcript, or just the first
      var first = null;
      for (var k = 0; k < state.participants.length; k++) {
        if (state.participants[k].has_transcript) { first = state.participants[k]; break; }
      }
      if (!first && state.participants.length > 0) first = state.participants[0];
      if (first) selectParticipant(first.id);
      else renderEmptyState();
    }).catch(function () {
      _clearBootPlaceholders();
    });
  }


  // Previous/next participant, wrapping. Bound to Z / X in transcripts-video.js.
  function cycleParticipant(delta) {
    var list = state.participants;
    if (!list || list.length < 2) return;
    var idx = -1;
    for (var i = 0; i < list.length; i++) {
      if (list[i].id === state.selectedParticipant) { idx = i; break; }
    }
    if (idx === -1) idx = 0;
    var next = list[(idx + delta + list.length) % list.length];
    if (next && next.id !== state.selectedParticipant) selectParticipant(next.id);
  }

  function selectParticipant(pid) {
    // Tell collaborators which participant this tab shows.
    if (window.ClipgenCollab) window.ClipgenCollab.setContext({ pid: pid });
    state.participantReqVer++;
    _stopSummaryPoll();
    _stopCitationsPoll();
    _stopFrictionPoll();
    hideMarkPopover();
    hideSpeakerPopover();
    state.selectedParticipant = pid;
    state.activeSegmentIndex = -1;
    setStoredUIStateField("transcripts", "selectedParticipant", pid);
    // The URL names the shown participant, so a same-hash link or follow still fires.
    if (clipgenParseHash().participant !== pid) {
      var loc = window.location;
      window.history.replaceState(null, "", loc.pathname + loc.search + clipgenBuildHash({ participant: pid }));
    }
    // A #t= deep link is for this pick only, video or not.
    var linkedSeek = state.pendingSeek;
    state.pendingSeek = null;
    // Restore transcribe-range markers; loadedmetadata clamps them later.
    if (TS.restoreMarkers) {
      TS.restoreMarkers(pid);
      TS.updateMarkerInfo();
      renderTimeline();
    }
    renderPills();
    refreshTopNavActions();

    var p = participantById(pid);
    if (!p) return;

    // Fragmented-MP4 warning + remux action, above the player.
    if (window.clipgenMediaBanner) {
      window.clipgenMediaBanner.show(qs("#videoSection"), p);
    }

    // Clean up previous video state
    var video = qs("#videoPlayer");
    var videoEmpty = qs("#videoEmpty");
    video.pause();
    cancelPendingSeek();

    // Reset the mix even without video, or orphaned <audio> elements keep playing.
    state.audioTracks = [];
    if (state.audioPanel) state.audioPanel.refresh();

    if (p.has_video) {
      // Probe audio layout for the volume popover; participantReqVer drops stale replies.
      (function (ver) {
        _trFetchAudioInfo(pid, p.video_version)
          .then(function (info) {
            if (ver !== state.participantReqVer) return;
            if (info) state.audioTracks = info.tracks;
            if (state.audioPanel) state.audioPanel.refresh();
          })
          .catch(function () {});
      })(state.participantReqVer);

      // Multi-part participants play part-by-part with client-side source switching.
      state.videoTimeline = p.timeline && p.timeline.length > 1 ? p.timeline : null;
      state.videoVersion = p.video_version != null ? p.video_version : null;
      state.videoActivePart = 0;
      state.videoOffset = 0;
      video.classList.remove("hidden");
      videoEmpty.classList.add("hidden");

      // VTT cues use global time, so multi-part participants get no native track.
      var track = qs("#subtitleTrack");
      if (state.videoTimeline) {
        track.removeAttribute("src");
      } else {
        track.src = "api/vtt/" + pid;
      }
      applyCaptionMode();

      // Restore saved global time, else 0.001s so preload="metadata" paints a frame.
      var storedMap = getStoredUIState("transcripts").videoTimeByParticipant;
      var savedTime =
        storedMap && typeof storedMap[pid] === "number" ? storedMap[pid] : 0.001;
      // A #t= deep link beats the remembered position, once.
      if (linkedSeek != null) savedTime = Math.max(0.001, linkedSeek);
      if (state.videoTimeline) {
        var pi = clipgenPartForGlobal(state.videoTimeline, savedTime);
        state.videoActivePart = pi;
        state.videoOffset = state.videoTimeline[pi].cumulativeStart;
        var localStart = savedTime - state.videoOffset;
        video.src = _partMediaUrl(pi);
      } else {
        var mediaUrl = "media/" + p.video_filename;
        if (p.video_version != null) {
          mediaUrl += "?v=" + encodeURIComponent(p.video_version);
        }
        video.src = mediaUrl;
      }
      var restoreTime = function () {
        video.removeEventListener("loadedmetadata", restoreTime);
        if (state.selectedParticipant !== pid) return;
        video.currentTime = state.videoTimeline ? localStart : savedTime;
      };
      video.addEventListener("loadedmetadata", restoreTime);
    } else {
      state.videoTimeline = null;
      state.videoOffset = 0;
      state.videoActivePart = 0;
      video.removeAttribute("src");
      video.load();
      video.classList.add("hidden");
      videoEmpty.classList.remove("hidden");
    }

    var taskForPid = null;
    state.tasks.forEach(function (t) {
      if (_isSpeakerTask(t)) return;
      if (t.participant === pid && (t.status === "running" || t.status === "queued")) {
        taskForPid = t;
      }
    });

    updateStatusIndicator();

    // Load transcript
    if (p.has_transcript) {
      state.streamingParticipant = null;
      loadTranscript(pid);
      _loadAnalysis(pid);
    } else if (taskForPid && taskForPid.status === "running" && taskForPid.partial_count > 0) {
      state.streamingParticipant = pid;
      clearAnalysisPanel();
      var streamVer = state.participantReqVer;
      _syncStreamSegs(taskForPid, function (segs) {
        if (streamVer !== state.participantReqVer) return;
        if (segs.length > 0) renderPartialSegments(segs, taskForPid.progress);
      });
    } else {
      state.segments = [];
      state.speakers = null;
      state.streamingParticipant = null;
      // Rewords the empty pane with the indicator's task pick, not taskForPid.
      renderSegments();
      renderTimeline();
      clearAnalysisPanel();
    }

    // Draw or clear the transcribe band now, not at the next poll.
    updateTranscribeFill();
  }

  // #transcriptEmpty copy for the selected participant's task; null restores defaults.
  function _setTranscriptEmptyText(task) {
    var empty = qs("#transcriptEmpty");
    if (!empty) return;
    var main = empty.querySelector("p");
    var hint = empty.querySelector(".empty-hint");
    var btn = qs("#transcriptEmptyBtn");
    // Only in-flight states shimmer.
    var waiting = !!(task && (task.status === "running" || task.status === "queued"));
    main.classList.toggle("cg-shimmer", waiting);
    var canStart = false;
    if (_cancelPending(task)) {
      main.textContent = "Cancelling…";
      // Not "finishing the current segment": a cancel may wait on the model load.
      hint.textContent = "Waiting for the transcription worker to stop";
    } else if (task && task.status === "running" && task.phase === "downloading_model") {
      main.textContent = "Downloading model… " + Math.floor((task.download_progress || 0) * 100) + "%";
      hint.textContent = "Needed once; transcription starts when it finishes";
    } else if (task && task.status === "running" && task.phase === "loading_model") {
      main.textContent = "Loading transcription model…";
      hint.textContent = "The first transcription after a restart takes a few extra seconds";
    } else if (task && task.status === "running" && task.phase === "diarizing") {
      main.textContent = "Detecting speakers…";
      hint.textContent = "The transcript is done; labels land when the pass finishes";
    } else if (task && task.status === "running") {
      main.textContent = "Starting transcription…";
      hint.textContent = "Lines appear here as they are transcribed";
    } else if (task && task.status === "queued") {
      main.textContent = "Queued for transcription…";
      hint.textContent = "Waiting for the current task to finish";
    } else {
      var row = _selectedParticipantRow();
      var failed = !!(task && task.status === "failed");
      canStart = _canStartTranscribe();
      main.textContent = failed ? "Transcription failed" : "No transcript available";
      if (failed) hint.textContent = task.error || "";
      else if (canStart) hint.textContent = "Runs on this machine. Lines appear here as they are transcribed.";
      else if (row && !row.has_video) hint.textContent = "No source video for this participant";
      else hint.textContent = "";
      btn.querySelector(".transcript-empty-label").textContent = failed ? "Retry" : "Transcribe";
    }
    hint.classList.toggle("hidden", !hint.textContent);
    btn.classList.toggle("hidden", !canStart);
  }

  // Selected participant has a video, no transcript, and no live transcription task.
  function _canStartTranscribe() {
    var row = _selectedParticipantRow();
    if (!row || !row.has_video || row.has_transcript) return false;
    var task = _taskForSelectedParticipant();
    return !(task && (task.status === "running" || task.status === "queued"));
  }

  // Rechecks at click: the pane can outlive its participant during a switch.
  function initTranscriptEmptyBtn() {
    qs("#transcriptEmptyBtn").addEventListener("click", function () {
      if (_canStartTranscribe()) transcribeParticipants([state.selectedParticipant], false);
    });
  }

  function renderEmptyState() {
    qs("#videoPlayer").classList.add("hidden");
    qs("#videoEmpty").classList.remove("hidden");
    qs("#segmentList").innerHTML = "";
    _setTranscriptEmptyText(null);
    qs("#transcriptEmpty").classList.remove("hidden");
    clearAnalysisPanel();
    clearTimelineMarkers();
    updateTranscribeFill(); // clear any lingering transcribe band
    renderTimeline();
  }

  // ---- Transcript loading ----

  function loadTranscript(pid) {
    var ver = state.participantReqVer;
    return apiGet("api/transcript/" + pid).then(function (data) {
      if (ver !== state.participantReqVer) return;
      _applyTranscript(data.ok ? data : { segments: [] });
    });
  }

  // Someone else changed this study: refetch what moved, never mid-edit.
  if (window.ClipgenCollab) {
    window.ClipgenCollab.onTopic(
      ["marks", "transcripts", "transcripts.analysis", "transcripts.tasks", "screenspace.events", "sheet"],
      function (changed) {
        var pid = state.selectedParticipant;
        if (changed["transcripts.tasks"]) { pollTaskStatus(); startPolling(); }
        if (changed["screenspace.events"] || changed.sheet) loadCrossRefData();
        if (changed.transcripts) loadParticipants();
        if (!pid) return;
        if (changed.marks || changed.transcripts) loadTranscript(pid);
        if (changed["transcripts.analysis"]) {
          loadSummary(pid);
          loadFriction(pid);
        }
      },
      {
        busy: function () {
          var popover = qs("#markPopover");
          return !!state.editingTextEl ||
            state.streamingParticipant === state.selectedParticipant ||
            !!(popover && !popover.classList.contains("hidden"));
        },
      }
    );
  }

  // An outside agent marked lines or wrote an analysis for the open participant.
  document.addEventListener("clipgen:agent-write", function (e) {
    // The collaboration channel carries agent writes as topics.
    if (window.ClipgenCollab) return;
    var pid = state.selectedParticipant;
    // A streaming transcript repaints itself; a reload would fight it.
    if (!pid || state.streamingParticipant === pid) return;
    var kinds = e.detail.kinds;
    if (kinds.mark && kinds.mark[pid]) loadTranscript(pid);
    if (kinds.analysis && kinds.analysis[pid]) {
      loadSummary(pid);
      loadFriction(pid);
    }
  });

  function _applyTranscript(data) {
    state.segments = data.segments;
    state.speakers = data.speakers || null;
    state.redaction = data.redaction || null;
    // A same-participant reload keeps the J/K cursor; selectParticipant resets it.
    if (state.activeSegmentIndex >= state.segments.length) state.activeSegmentIndex = -1;
    renderSegments();
    renderTimeline();
    renderRedactPanel();
  }

  // Show the analysis panel and fetch its summary and friction.
  function _loadAnalysis(pid) {
    _setAnalysisReady(true);
    _restoreActiveTab(pid);
    loadSummary(pid);
    loadFriction(pid);
  }

  // ---- Redaction delegators; implementation in transcripts-redact.js ----
  function redactOn() { return !!(TS.redactOn && TS.redactOn()); }
  function redactedTextHtml() { return (TS.redactedTextHtml && TS.redactedTextHtml.apply(null, arguments)) || ""; }
  function redactedPlainText() { return TS.redactedPlainText && TS.redactedPlainText.apply(null, arguments); }
  function renderRedactPanel() { return TS.renderRedactPanel && TS.renderRedactPanel(); }
  function initRedact() { return TS.initRedact && TS.initRedact(); }

  // ---- Speaker delegators; implementation in transcripts-speakers.js ----
  function speakersOn() { return !!(TS.speakersOn && TS.speakersOn()); }
  function speakerName() { return TS.speakerName && TS.speakerName.apply(null, arguments); }
  function speakerChipHtml() { return (TS.speakerChipHtml && TS.speakerChipHtml.apply(null, arguments)) || ""; }
  function showSpeakerPopover() { return TS.showSpeakerPopover && TS.showSpeakerPopover.apply(null, arguments); }
  function hideSpeakerPopover() { return TS.hideSpeakerPopover && TS.hideSpeakerPopover(); }
  function initSpeakers() { return TS.initSpeakers && TS.initSpeakers(); }

  // ---- Analysis panel delegators; implementation in transcripts-agents.js ----
  function loadSummary() { return TS.loadSummary && TS.loadSummary.apply(null, arguments); }
  function loadFriction() { return TS.loadFriction && TS.loadFriction.apply(null, arguments); }
  function clearAnalysisPanel() { return TS.clearAnalysisPanel && TS.clearAnalysisPanel(); }
  function _setAnalysisReady() { return TS._setAnalysisReady && TS._setAnalysisReady.apply(null, arguments); }
  function _restoreActiveTab() { return TS._restoreActiveTab && TS._restoreActiveTab.apply(null, arguments); }
  function initPanelTabs() { return TS.initPanelTabs && TS.initPanelTabs(); }
  function initSummaryActions() { return TS.initSummaryActions && TS.initSummaryActions(); }
  function initFriction() { return TS.initFriction && TS.initFriction(); }
  function initFrictionMode() { return TS.initFrictionMode && TS.initFrictionMode(); }
  function applyFrictionDecorations() { return TS.applyFrictionDecorations && TS.applyFrictionDecorations(); }
  function cycleFrictionMode() { return TS.cycleFrictionMode && TS.cycleFrictionMode(); }
  function _stopSummaryPoll() { return TS._stopSummaryPoll && TS._stopSummaryPoll(); }
  function _stopCitationsPoll() { return TS._stopCitationsPoll && TS._stopCitationsPoll(); }
  function _stopFrictionPoll() { return TS._stopFrictionPoll && TS._stopFrictionPoll(); }
  function _frictionDepMet() { return TS._frictionDepMet && TS._frictionDepMet(); }
  function _showFrictionTooltip() { return TS._showFrictionTooltip && TS._showFrictionTooltip.apply(null, arguments); }
  function _hideFrictionTooltip() { return TS._hideFrictionTooltip && TS._hideFrictionTooltip(); }

  // ---- Segment rendering ----

  // Perf span decides whether >2000-segment lists ever need virtualizing.
  function renderSegments() {
    return clipgenPerf.span("transcripts.renderSegments", renderSegmentsImpl);
  }

  function renderSegmentsImpl() {
    var container = qs("#segmentList");
    var empty = qs("#transcriptEmpty");
    state.editingTextEl = null;
    state.cachedSegmentRows = null;
    // Drop any queued streaming indicator before the final render.
    _cancelStreamingIndicator();

    // Scroll lives on #transcriptSection. Same-participant rebuilds keep the offset; switches reset.
    var scrollHost = qs("#transcriptSection") || container;
    var samePid = _renderedSegmentsPid === state.selectedParticipant;
    var restoreTop = samePid ? scrollHost.scrollTop : 0;
    _renderedSegmentsPid = state.selectedParticipant;

    if (state.segments.length === 0) {
      container.innerHTML = "";
      // Every reveal rewords the pane, so the Transcribe button never shows stale.
      _setTranscriptEmptyText(_taskForSelectedParticipant());
      empty.classList.remove("hidden");
      return;
    }
    empty.classList.add("hidden");

    var html = "";
    var spkOn = speakersOn();
    var redOn = redactOn();
    for (var i = 0; i < state.segments.length; i++) {
      var seg = state.segments[i];
      var activeClass = i === state.activeSegmentIndex ? " active" : "";
      var correctedClass = seg.corrected ? " segment-corrected" : "";
      var markObj = seg.marks && seg.marks.length > 0 ? seg.marks[0] : null;
      var markCat = markObj ? (MARK_CATEGORIES[markObj.category] || MARK_CATEGORIES.bookmark) : null;
      var markColor = markCat ? markCat.color : null;
      var markClass = markObj ? "segment-mark marked" : "segment-mark";
      var markStyle = markColor ? ' style="' + _markStyle(markColor, markObj.category) + '"' : "";
      // escapeHtml leaves quotes alone; a quote would end the attribute.
      var markLabel = markObj && markObj.label ? ' data-tooltip="' + escapeHtml(markObj.label).replace(/"/g, "&quot;") + '"' : "";
      var annoBadgeHtml = _sevWordHtml(markObj && markObj.severity);
      if (markObj && markObj.label && markColor) {
        annoBadgeHtml += '<span class="segment-anno-badge" style="--anno-badge-fg:' + markColor + '">' + escapeHtml(markObj.label) + '</span>';
      }

      // No friction markup here; applyFrictionDecorations() owns it all.
      html += '<div class="segment-row' + activeClass + correctedClass + '" data-index="' + i + '" data-start="' + seg.start + '">';
      html += '<span class="' + markClass + '" data-segment-id="' + escapeHtml(seg.id) + '"' + markStyle + markLabel + _rowButton(markObj ? "Edit mark" : "Mark line") + '></span>';
      html += '<span class="segment-timestamp"' + _rowButton() + '>' + formatTime(seg.start);
      // Gutter badges sit inside the timestamp, at its right edge.
      var gutterHtml = "";
      var madeBy = markObj ? agentBadge(markObj.created_by, markObj.author) : null;
      if (madeBy) gutterHtml += madeBy.outerHTML;
      if (CLIPGEN_CONFIG.crossReferences) {
        var xref = findOverlapsForSearch(state.selectedParticipant, seg.start, seg.end);
        if (xref.screenspaceEvents.length > 0 || xref.sheetObservations.length > 0) {
          if (xref.screenspaceEvents.length > 0) {
            var evTypes = [];
            var evSeen = {};
            for (var ei = 0; ei < xref.screenspaceEvents.length; ei++) {
              var et = xref.screenspaceEvents[ei].event_type || xref.screenspaceEvents[ei].detector;
              if (!evSeen[et]) { evSeen[et] = true; evTypes.push(et); }
            }
            gutterHtml += '<span class="segment-xref-badge" style="background:' + XREF_BADGES.screenspace.color + '" data-tooltip="' + escapeHtml(evTypes.join(", ")) + '"><span class="xref-badge-icon" style="' + iconMaskStyle(XREF_BADGES.screenspace.icon) + '"></span></span>';
          }
          if (xref.sheetObservations.length > 0) {
            var obsTitle = escapeHtml(xref.sheetObservations[0].observation).replace(/"/g, "&quot;");
            gutterHtml += '<span class="segment-xref-badge" style="background:' + XREF_BADGES.sheet.color + '" data-tooltip="' + obsTitle + '"><span class="xref-badge-icon" style="' + iconMaskStyle(XREF_BADGES.sheet.icon) + '"></span></span>';
          }
        }
      }
      if (gutterHtml) html += '<span class="segment-xref-badges">' + gutterHtml + '</span>';
      html += '</span>';
      if (spkOn) {
        var prevSpk = i > 0 ? state.segments[i - 1].speaker : null;
        html += speakerChipHtml(seg.speaker, { repeat: !!seg.speaker && seg.speaker === prevSpk });
      }
      // Word spans carry data-ws/data-we for the karaoke sweep; count mismatch leaves them untimed.
      var wordHtml = "";
      if (redOn && seg.pii && seg.pii.length) {
        wordHtml = redactedTextHtml(seg);
      } else {
        var runs = _tokenRuns(seg.text);
        var segWords = segWordTiming(seg, runs);
        var wi = 0;
        for (var w = 0; w < runs.length; w++) {
          if (runs[w].space) {
            wordHtml += runs[w].text;
          } else {
            var timing = segWords ? ' data-ws="' + segWords[wi].start + '" data-we="' + segWords[wi].end + '"' : "";
            wordHtml += '<span class="segment-word"' + timing + '>' + escapeHtml(runs[w].text) + '</span>';
            wi++;
          }
        }
      }
      html += '<span class="segment-text" data-id="' + escapeHtml(seg.id) + '">' + annoBadgeHtml + wordHtml + '</span>';
      html += '<span class="segment-copy" data-tooltip="Copy text"' + _rowButton("Copy text") + '><span class="segment-copy-icon"></span></span>';
      html += '</div>';
    }
    // Only for the keyboard: a refocused clicked time would take Space from play/pause.
    var focused = document.activeElement;
    var focusedRow = container.contains(focused) && keyboardFocused(focused) && focused.closest(".segment-row");
    container.innerHTML = html;
    // Decorate before the scroll restore; isolate mode changes scrollHeight.
    applyFrictionDecorations();
    if (focusedRow) _focusRowButton(container.querySelector('[data-index="' + focusedRow.getAttribute("data-index") + '"]'), focused);
    // Always write, even 0, or the outgoing offset survives a participant switch.
    ignoreNextScroll();
    scrollHost.scrollTop = restoreTop;

    _ensureSegmentListDelegation();
    _partialRender.count = 0;
    _partialRender.pid = null;
    _partialRender.segments = null;
    _partialRender.marksVersion = _streamingMarksVersion;
  }

  // Whitespace-split tokens with UTF-16 ranges; redact maps PII spans onto them.
  function _tokenRuns(text) {
    var tokens = text.split(/(\s+)/);
    var runs = [];
    var pos = 0;
    for (var i = 0; i < tokens.length; i++) {
      var tok = tokens[i];
      if (!tok) continue;
      runs.push({ text: tok, start: pos, end: pos + tok.length, space: /^\s+$/.test(tok) });
      pos += tok.length;
    }
    return runs;
  }

  // Word timings when uncorrected and word counts match; else null.
  function segWordTiming(seg, runs) {
    var wordCount = 0;
    for (var i = 0; i < runs.length; i++) if (!runs[i].space) wordCount++;
    return (!seg.corrected && seg.words && seg.words.length === wordCount) ? seg.words : null;
  }

  // Participant #segmentList shows; renderPartialSegments keeps it current too.
  var _renderedSegmentsPid = null;

  // Append cursor for renderPartialSegments; full rebuild on pid change, count drop, or marks change.

  var _partialRender = {
    pid: null,
    count: 0,
    segments: null,
    marksVersion: 0,
  };

  // Streaming accumulator; partial_segments is append-only server-side, so count is the cursor.
  var _streamSegs = { taskId: null, segments: [], fetching: false };

  function _syncStreamSegs(task, cb) {
    if (_streamSegs.taskId !== task.id) {
      _streamSegs.taskId = task.id;
      _streamSegs.segments = [];
      _streamSegs.fetching = false;
    }
    var count = task.partial_count || 0;
    var have = _streamSegs.segments.length;
    if (count <= have || _streamSegs.fetching) {
      cb(_streamSegs.segments);
      return;
    }
    _streamSegs.fetching = true;
    var reqTaskId = task.id;
    var since = have;
    apiGet(
      "api/transcribe/" + encodeURIComponent(task.id) + "/segments?since=" + since
    ).then(
      function (data) {
        _streamSegs.fetching = false;
        // Reject if the streamed task changed or our cursor moved under us.
        if (!data.ok || _streamSegs.taskId !== reqTaskId) return;
        if (since === _streamSegs.segments.length && data.segments && data.segments.length) {
          _streamSegs.segments = _streamSegs.segments.concat(data.segments);
        }
        cb(_streamSegs.segments);
      },
      function () {
        _streamSegs.fetching = false;
      }
    );
  }

  function _markStyle(color, category) {
    return "--mark-color:" + color + ";--mark-shape:" + glyphClipPath(markGlyph(category));
  }

  function _sevWordHtml(sev) {
    if (!sev) return "";
    return '<span class="segment-anno-badge segment-sev-word ' + severityClass(sev) + '">' + escapeHtml(sev) + '</span>';
  }

  // ---- Row buttons: one row holds the Tab stops, Up and Down change it ----

  var ROW_BUTTONS = "[role=button], button";
  var _stopRow = null;

  function _rowButton(label) {
    return ' role="button" tabindex="-1"' + (label ? ' aria-label="' + label + '"' : "");
  }

  function _setRowStop(row) {
    [[_stopRow, -1], [row, 0]].forEach(function (pair) {
      if (!pair[0]) return;
      var buttons = pair[0].querySelectorAll(ROW_BUTTONS);
      for (var i = 0; i < buttons.length; i++) buttons[i].tabIndex = pair[1];
    });
    _stopRow = row;
  }

  // The active row, or the first one friction Isolate left visible.
  function _resetRowStop() {
    var list = qs("#segmentList");
    if (list.contains(document.activeElement)) return;
    _setRowStop(list.querySelector(".segment-row.active:not(.segment-hidden)") ||
      list.querySelector(".segment-row:not(.segment-hidden)"));
  }

  // Focus the row's button of the same kind as `like`, else its time.
  function _focusRowButton(row, like) {
    var button = row && (row.querySelector("." + like.classList[0] + "[tabindex]") ||
      row.querySelector(".segment-timestamp"));
    if (button) button.focus();
  }

  function _onRowArrow(e) {
    var step = { ArrowUp: "previousElementSibling", ArrowDown: "nextElementSibling" }[e.key];
    if (!step || state.editingTextEl || !keyboardFocused(e.target)) return;
    var row = e.target.closest(".segment-row");
    do { row = row && row[step]; } while (row && !row.matches(".segment-row:not(.segment-hidden)"));
    e.preventDefault();
    _focusRowButton(row, e.target);
  }

  // The focused line, else the active one.
  function editSegment() {
    var list = qs("#segmentList");
    var focused = document.activeElement;
    var row = list.contains(focused) ? focused.closest(".segment-row") : list.querySelector(".segment-row.active");
    if (row) _editSegmentText(row.querySelector(".segment-text"));
  }

  function _renderPartialSegmentRow(seg, i, pid) {
    var segId = pid + ":" + i;
    var cachedMark = _streamingMarks[segId];
    var cachedColor = cachedMark ? cachedMark.color : null;
    var markClass = "segment-mark" + (cachedColor ? " marked" : "");
    var markStyle = cachedColor ? ' style="' + _markStyle(cachedColor, cachedMark.category) + '"' : "";
    var html = '<div class="segment-row segment-streaming" data-index="' + i + '" data-start="' + seg.start + '">';
    html += '<span class="' + markClass + '" data-segment-id="' + escapeHtml(segId) + '"' + markStyle + _rowButton(cachedMark ? "Edit mark" : "Mark line") + '></span>';
    html += '<span class="segment-timestamp"' + _rowButton() + '>' + formatTime(seg.start) + '</span>';
    html += '<span class="segment-text">' + _sevWordHtml(cachedMark && cachedMark.severity) + escapeHtml(seg.text) + '</span>';
    html += '<span class="segment-copy" data-tooltip="Copy text"' + _rowButton("Copy text") + '><span class="segment-copy-icon"></span></span>';
    html += '</div>';
    return html;
  }

  // ---- Elapsed / ETA tracking ----
  // Transcription gets an ETA; thinking agents show elapsed only.
  var _txEtaTrackers = {};
  var _summaryEtaTracker = createEtaTracker();
  var _citationsEtaTracker = createEtaTracker();
  var _frictionEtaTracker = createEtaTracker();
  var _txEtaTicker = createIntervalTicker(_tickTxEta, {
    isActive: _anyTxEtaActive,
  });

  // " \u00b7 0:42 \u00b7 ~1:20 left" or "". Keyed by created_at; seeded from transcribe_started_at.
  function _txEtaSuffix(pid, task) {
    if (!pid || !task || task.status !== "running") return "";
    // The speaker pass restarts progress at 0; its ETA is not the transcript's.
    if (/^(downloading_model|loading_model|diarizing)$/.test(task.phase)) return "";
    var entry = _txEtaTrackers[pid];
    if (!entry || entry.createdAt !== task.created_at) {
      var t = createEtaTracker();
      var seedIso = task.transcribe_started_at || task.created_at;
      var seed = seedIso ? Date.parse(seedIso) : NaN;
      t.start(isNaN(seed) ? undefined : seed);
      entry = { tracker: t, createdAt: task.created_at };
      _txEtaTrackers[pid] = entry;
    }
    var e = entry.tracker.update(task.progress);
    var s = " \u00b7 " + formatDuration(e.elapsedSec);
    var eta = formatEtaLabel(e.remainingSec);
    if (eta) s += " \u00b7 " + eta;
    return s;
  }

  function _streamingTextStr(progress) {
    var pid = state.streamingParticipant || state.selectedParticipant;
    var task = _taskForSelectedParticipant();
    // Every footer writer renders through here, so one branch covers cancel.
    if (_cancelPending(task)) return "Cancelling\u2026";
    if (task && task.phase === "diarizing") {
      return "Detecting speakers\u2026 " + Math.round((task.progress || 0) * 100) + "%";
    }
    if (task && task.phase === "downloading_model") {
      return "Downloading model\u2026 " + Math.floor((task.download_progress || 0) * 100) + "%";
    }
    return "Transcribing\u2026 " + Math.round(progress * 100) + "%" + _txEtaSuffix(pid, task);
  }

  // Paint a thinking-agent's elapsed clock (elapsed only \u2014 no progress signal).
  function _updateAgentElapsed(spanId, tracker) {
    var sp = document.getElementById(spanId);
    if (!sp) return;
    var e = tracker.update();
    sp.textContent = formatDuration(e.elapsedSec);
  }

  function _anyTxEtaActive() {
    if (_anyAgentActive()) return true;
    for (var i = 0; i < state.tasks.length; i++) {
      if (state.tasks[i].status === "running") return true;
    }
    return false;
  }

  function _tickTxEta() {
    // Runs only while something is active (_anyTxEtaActive). Prune idle trackers.
    var runningPids = {};
    for (var r = 0; r < state.tasks.length; r++) {
      if (state.tasks[r].status === "running") runningPids[state.tasks[r].participant] = true;
    }
    Object.keys(_txEtaTrackers).forEach(function (p) {
      if (!runningPids[p]) delete _txEtaTrackers[p];
    });
    // Transcription: status-indicator tooltip + the streaming "Transcribing\u2026" line.
    updateStatusIndicator();
    var txt = document.querySelector("#segmentList .streaming-text");
    if (txt) {
      var task = _taskForSelectedParticipant();
      if (task && task.status === "running") txt.textContent = _streamingTextStr(task.progress || 0);
    }
    // Thinking agents: elapsed-only clocks (spans present only while generating).
    _updateAgentElapsed("summaryElapsed", _summaryEtaTracker);
    _updateAgentElapsed("citationsElapsed", _citationsEtaTracker);
    _updateAgentElapsed("frictionElapsed", _frictionEtaTracker);
  }

  function _streamingIndicatorHtml(progress) {
    return '<div class="streaming-indicator">' +
      '<span class="streaming-dot"></span>' +
      '<span class="streaming-text cg-shimmer">' + _streamingTextStr(progress) + '</span>' +
      '</div>';
  }

  var _streamIndicatorRaf = null;
  var _streamIndicatorPending = null;

  // A RAF paused in a background tab could re-insert a stale indicator after finalize.
  function _cancelStreamingIndicator() {
    if (_streamIndicatorRaf) {
      cancelAnimationFrame(_streamIndicatorRaf);
      _streamIndicatorRaf = null;
    }
    _streamIndicatorPending = null;
  }

  function _updateStreamingIndicator(container, progress) {
    _streamIndicatorPending = { container: container, progress: progress };
    if (_streamIndicatorRaf) return;
    _streamIndicatorRaf = requestAnimationFrame(function () {
      _streamIndicatorRaf = null;
      var pending = _streamIndicatorPending;
      _streamIndicatorPending = null;
      if (!pending || !pending.container || !pending.container.isConnected) return;
      var ind = pending.container.querySelector(".streaming-indicator");
      if (ind) ind.parentNode.removeChild(ind);
      pending.container.insertAdjacentHTML(
        "beforeend",
        _streamingIndicatorHtml(pending.progress)
      );
    });
  }

  // Fires per poll tick while streaming; the likelier jank source.
  function renderPartialSegments(segments, progress) {
    return clipgenPerf.span("transcripts.renderPartialSegments", function () {
      return renderPartialSegmentsImpl(segments, progress);
    });
  }

  function renderPartialSegmentsImpl(segments, progress) {
    var container = qs("#segmentList");
    var empty = qs("#transcriptEmpty");
    var pid = state.streamingParticipant || state.selectedParticipant;
    empty.classList.add("hidden");

    // If user is actively editing a segment, skip DOM mutation to preserve edit state
    if (state.editingTextEl && state.editingTextEl.isConnected) return;

    // Row list changes shape on both append and rebuild paths.
    state.cachedSegmentRows = null;

    // Scroll lives on #transcriptSection, not #segmentList.
    var scrollHost = qs("#transcriptSection") || container;
    var nearBottom = scrollHost.scrollHeight - scrollHost.scrollTop - scrollHost.clientHeight < 100;

    var canAppend =
      _partialRender.pid === pid &&
      _partialRender.marksVersion === _streamingMarksVersion &&
      segments.length >= _partialRender.count &&
      container.querySelector(".segment-streaming") !== null;
    var indicatorOnly =
      canAppend && segments.length === _partialRender.count;

    if (canAppend && segments.length > _partialRender.count) {
      // Append only the new trailing rows, then move/refresh the indicator.
      var indicator = container.querySelector(".streaming-indicator");
      if (indicator) indicator.parentNode.removeChild(indicator);
      var tmp = document.createElement("div");
      var fragHtml = "";
      for (var a = _partialRender.count; a < segments.length; a++) {
        fragHtml += _renderPartialSegmentRow(segments[a], a, pid);
      }
      tmp.innerHTML = fragHtml;
      var frag = document.createDocumentFragment();
      while (tmp.firstChild) frag.appendChild(tmp.firstChild);
      container.appendChild(frag);
      container.insertAdjacentHTML("beforeend", _streamingIndicatorHtml(progress));
    } else if (canAppend && segments.length === _partialRender.count) {
      // Same segment count - only refresh the progress indicator (coalesced).
      _updateStreamingIndicator(container, progress);
    } else {
      // Full rebuild: pid change, restart, or marks cache changed.
      var html = "";
      for (var i = 0; i < segments.length; i++) {
        html += _renderPartialSegmentRow(segments[i], i, pid);
      }
      html += _streamingIndicatorHtml(progress);
      container.innerHTML = html;
      _ensureSegmentListDelegation();
    }

    _partialRender.pid = pid;
    _partialRender.count = segments.length;
    _partialRender.segments = segments;
    _partialRender.marksVersion = _streamingMarksVersion;
    // So the finalized render counts as a same-participant rebuild and keeps scroll.
    _renderedSegmentsPid = pid;

    if (nearBottom) {
      scrollHost.scrollTop = scrollHost.scrollHeight;
    }

    // Mirror into state.segments for the marker timeline; ids are "<pid>:<index>".
    var mirrored = [];
    for (var mi = 0; mi < segments.length; mi++) {
      var s = segments[mi];
      mirrored.push({
        id: pid + ":" + mi,
        start: s.start,
        end: s.end,
        text: s.text,
        speaker: s.speaker,
        // Shared with the cache so hotkeys and J/K see streaming marks.
        marks: _streamingMarks[pid + ":" + mi] ? [_streamingMarks[pid + ":" + mi]] : [],
      });
    }
    state.segments = mirrored;
    if (!indicatorOnly) {
      _resetRowStop();
      renderTimeline();
    }
  }

  // ---- Segment list event delegation ----

  var _segmentListDelegated = false;
  // RAF handle coalescing the friction-tooltip mousemove below.
  var _segTooltipRaf = 0;

  function _ensureSegmentListDelegation() {
    if (_segmentListDelegated) return;
    var container = qs("#segmentList");
    if (!container) return;
    _segmentListDelegated = true;

    // No stopPropagation: document outside-click closers must see these clicks.
    container.addEventListener("click", function (e) {
      var row = e.target.closest(".segment-row");
      if (!row) return;
      var isStreaming = row.classList.contains("segment-streaming");
      var idx = parseInt(row.getAttribute("data-index"), 10);
      var start = parseFloat(row.getAttribute("data-start"));

      var markEl = e.target.closest(".segment-mark");
      if (markEl && row.contains(markEl)) {
        var segId = markEl.getAttribute("data-segment-id");
        if (isStreaming) {
          var existing = _streamingMarks[segId];
          if (existing) showMarkPopover(markEl, segId, existing);
          else toggleMarkStreaming(segId, markEl);
        } else {
          var seg = state.segments[idx];
          var mark = seg && seg.marks && seg.marks.length > 0 ? seg.marks[0] : null;
          if (mark) showMarkPopover(markEl, segId, mark);
          else toggleMark(segId);
        }
        return;
      }

      var copyEl = e.target.closest(".segment-copy");
      if (copyEl && row.contains(copyEl)) {
        var src = isStreaming ? (_partialRender.segments || []) : state.segments;
        var segCopy = src[idx];
        if (!segCopy) return;
        var copyText = (!isStreaming && redactOn() && segCopy.pii && segCopy.pii.length)
          ? redactedPlainText(segCopy)
          : segCopy.text;
        if (!isStreaming && segCopy.speaker && speakersOn()) {
          copyText = speakerName(segCopy.speaker) + ": " + copyText;
        }
        clipgenCopyText(copyText).then(function () {
          showToast("Copied to clipboard");
        }).catch(function () { showToast("Copy failed"); });
        return;
      }

      var spkEl = e.target.closest(".segment-speaker");
      if (spkEl && row.contains(spkEl) && spkEl.hasAttribute("data-speaker")) {
        showSpeakerPopover(spkEl, spkEl.getAttribute("data-speaker"), idx);
        return;
      }

      var tsEl = e.target.closest(".segment-timestamp");
      if (tsEl && row.contains(tsEl)) {
        seekVideo(start);
        return;
      }

      var textEl = e.target.closest(".segment-text");
      if (textEl && row.contains(textEl)) {
        if (state.editingTextEl === textEl) return;
        // A placeholder chip opens the Redact tab, where it can be restored.
        if (e.target.closest(".segment-pii") && TS.selectTab) {
          TS.selectTab("redact");
          return;
        }
        seekVideo(start);
        return;
      }
    });

    container.addEventListener("dblclick", function (e) {
      var row = e.target.closest(".segment-row");
      if (!row) return;
      var textEl = e.target.closest(".segment-text");
      if (!textEl || !row.contains(textEl)) return;
      e.stopPropagation();
      _editSegmentText(textEl);
    });

    container.addEventListener("keydown", _onRowArrow);
    container.addEventListener("focusin", function (e) {
      var row = e.target.closest(".segment-row");
      if (row && row !== _stopRow) _setRowStop(row);
    });

    // Friction tooltip on hot segments; RAF-coalesced like the timeline canvas.
    container.addEventListener("mousemove", function (e) {
      if (_segTooltipRaf) return;
      var cx = e.clientX, cy = e.clientY, tgt = e.target;
      _segTooltipRaf = requestAnimationFrame(function () {
        _segTooltipRaf = 0;
        if (state.frictionMode === "off") { _hideFrictionTooltip(); return; }
        var row = tgt.closest && tgt.closest(".segment-row");
        if (!row) { _hideFrictionTooltip(); return; }
        var idx = parseInt(row.getAttribute("data-index"), 10);
        var seg = state.segments[idx];
        var frow = seg ? state.frictionBySegId[seg.id] : null;
        if (!frow || !(frow.score > 0)) { _hideFrictionTooltip(); return; }
        _showFrictionTooltip(frow, seg, cx, cy);
      });
    });
    container.addEventListener("mouseleave", function () { _hideFrictionTooltip(); });
  }

  // Streaming marks: id -> { color, id, category, label, severity }; version bumps on write.
  var _streamingMarks = {};
  var _streamingMarksVersion = 0;
  // Per participant, or the first stream's load would swallow later ones.
  var _streamingMarksLoadedByPid = {};

  function _bumpStreamingMarksVersion() {
    _streamingMarksVersion++;
    renderTimeline();
  }

  function _loadStreamingMarks(pid) {
    if (_streamingMarksLoadedByPid[pid]) return;
    _streamingMarksLoadedByPid[pid] = true;
    apiGet("api/marks").then(function (data) {
      if (!data.ok) return;
      if (data.categories) setMarkCategories(data.categories);
      var added = false;
      data.marks.forEach(function (m) {
        if (!m.valid || m.participant !== pid) return;
        if (_streamingMarks[m.segment_id]) return; // don't overwrite fresh marks
        var cat = MARK_CATEGORIES[m.category] || MARK_CATEGORIES.bookmark;
        _streamingMarks[m.segment_id] = {
          color: cat.color,
          id: m.id,
          category: m.category,
          label: m.label || "",
          severity: m.severity || "",
        };
        added = true;
      });
      if (added) _bumpStreamingMarksVersion();
    });
  }

  // Persisted seg.marks[0], else the streaming cache. Video satellite reads via TS.
  function getMarkForSegment(seg) {
    if (seg.marks && seg.marks.length > 0) return seg.marks[0];
    var streaming = _streamingMarks[seg.id];
    return streaming || null;
  }

  // ---- Video player + timeline delegators; implementation in transcripts-video.js ----
  function initVideoPlayer() { return TS.initVideoPlayer && TS.initVideoPlayer(); }
  function initTimelineCanvas() { return TS.initTimelineCanvas && TS.initTimelineCanvas(); }
  function initVideoSync() { return TS.initVideoSync && TS.initVideoSync(); }
  function initPlayerKeyboard() { return TS.initPlayerKeyboard && TS.initPlayerKeyboard(); }
  function renderTimeline() { return TS.renderTimeline && TS.renderTimeline(); }
  function updateTranscribeFill() { return TS.updateTranscribeFill && TS.updateTranscribeFill(); }
  function seekVideo() { return TS.seekVideo && TS.seekVideo.apply(null, arguments); }
  function scrollToSegment() { return TS.scrollToSegment && TS.scrollToSegment.apply(null, arguments); }
  function ignoreNextScroll() { return TS.ignoreNextScroll && TS.ignoreNextScroll(); }
  function applyCaptionMode() { return TS.applyCaptionMode && TS.applyCaptionMode(); }
  function _partMediaUrl() { return TS._partMediaUrl && TS._partMediaUrl.apply(null, arguments); }
  function cancelPendingSeek() { return TS.cancelPendingSeek && TS.cancelPendingSeek(); }
  function clearTimelineMarkers() { return TS.clearTimelineMarkers && TS.clearTimelineMarkers(); }

  // ---- Inline segment editing ----

  function _removeBadges(textEl) {
    textEl.querySelectorAll(".segment-anno-badge").forEach(function (badge) { badge.remove(); });
  }

  // Line text without the badges, which render inside .segment-text.
  function _segmentEditText(textEl) {
    var copy = textEl.cloneNode(true);
    _removeBadges(copy);
    return copy.textContent;
  }

  function _editSegmentText(textEl) {
    // The editor seeds from the rendered text; placeholders must not become corrections.
    if (redactOn() && textEl.querySelector(".segment-pii")) {
      showToast("Turn off redaction to edit this line");
      return;
    }
    var focused = document.activeElement;
    startSegmentEditing(textEl, keyboardFocused(focused) ? focused : null);
    textEl.focus();
  }

  // Enter and Escape hand the focus to `back`, the control the keyboard came from.
  function startSegmentEditing(textEl, back) {
    if (state.editingTextEl === textEl) return;
    if (state.editingTextEl) finishSegmentEditing(state.editingTextEl, false);

    state.editingTextEl = textEl;
    textEl.setAttribute("data-original-text", _segmentEditText(textEl));
    textEl.setAttribute("contenteditable", "true");
    textEl.setAttribute("spellcheck", "false");
    textEl.classList.add("segment-text-editing");

    function onBlur() {
      textEl.removeEventListener("blur", onBlur);
      textEl.removeEventListener("keydown", onKeydown);
      textEl.removeEventListener("paste", onPaste);
      finishSegmentEditing(textEl, false);
    }

    function onKeydown(e) {
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        textEl.blur();
        if (back) back.focus();
      }
      if (e.key === "Escape") {
        e.preventDefault();
        textEl.removeEventListener("blur", onBlur);
        textEl.removeEventListener("keydown", onKeydown);
        textEl.removeEventListener("paste", onPaste);
        finishSegmentEditing(textEl, true);
        if (back) back.focus();
      }
    }

    function onPaste(e) {
      e.preventDefault();
      var text = (e.clipboardData || window.clipboardData).getData("text/plain");
      text = text.replace(/[\r\n]+/g, " ").trim();
      document.execCommand("insertText", false, text);
    }

    textEl.addEventListener("blur", onBlur);
    textEl.addEventListener("keydown", onKeydown);
    textEl.addEventListener("paste", onPaste);
  }

  function finishSegmentEditing(textEl, cancel) {
    var originalText = textEl.getAttribute("data-original-text") || "";
    var newText = _segmentEditText(textEl).trim();

    textEl.removeAttribute("contenteditable");
    textEl.removeAttribute("data-original-text");
    textEl.classList.remove("segment-text-editing");
    if (state.editingTextEl === textEl) state.editingTextEl = null;

    if (cancel || !newText || newText === originalText) {
      // During streaming, skip reload — next poll will re-render
      if (state.streamingParticipant) return;
      // Reload to restore clean word spans
      var pid = state.selectedParticipant;
      if (pid) loadTranscript(pid);
      return;
    }

    var corrections = extractCorrections(originalText, newText);
    var partial = corrections.some(function (c) { return !c.from || !c.to; });
    if (corrections.length && !partial) {
      saveCorrections(corrections);
      return;
    }
    // Insertions and deletions have no from→to rule form; save the whole segment.
    saveSegmentText(textEl.getAttribute("data-id"), newText);
  }

  function saveSegmentText(segId, text) {
    var pid = state.selectedParticipant;
    if (!pid || !segId) return;
    apiPut("api/transcript/" + encodeURIComponent(pid) + "/segment", { segment_id: segId, text: text })
      .then(function () {
        showToast("Segment saved");
        // A changed segment may requeue the redact pass.
        pollTaskStatus();
      }, function (e) {
        showToast(e.serverMessage || "Failed to save segment");
      })
      .then(function () {
        if (state.streamingParticipant) return;
        loadTranscript(pid);
        loadCorrections();
      });
  }

  function extractCorrections(oldText, newText) {
    var oldWords = oldText.trim().split(/\s+/).filter(Boolean);
    var newWords = newText.trim().split(/\s+/).filter(Boolean);
    if (oldWords.join(" ") === newWords.join(" ")) return [];

    // LCS table for word-level alignment
    var m = oldWords.length, n = newWords.length;
    var dp = [];
    for (var i = 0; i <= m; i++) {
      dp[i] = [];
      for (var j = 0; j <= n; j++) {
        if (i === 0 || j === 0) dp[i][j] = 0;
        else if (oldWords[i - 1] === newWords[j - 1]) dp[i][j] = dp[i - 1][j - 1] + 1;
        else dp[i][j] = Math.max(dp[i - 1][j], dp[i][j - 1]);
      }
    }

    // Backtrack to get edit operations
    var ops = [];
    i = m; j = n;
    while (i > 0 || j > 0) {
      if (i > 0 && j > 0 && oldWords[i - 1] === newWords[j - 1]) {
        ops.unshift({ type: "eq" });
        i--; j--;
      } else if (j > 0 && (i === 0 || dp[i][j - 1] >= dp[i - 1][j])) {
        ops.unshift({ type: "ins", word: newWords[j - 1] });
        j--;
      } else {
        ops.unshift({ type: "del", word: oldWords[i - 1] });
        i--;
      }
    }

    // Group non-equal runs into from→to pairs; pure insert/delete leaves one side empty.
    var corrections = [];
    var k = 0;
    while (k < ops.length) {
      if (ops[k].type !== "eq") {
        var fromParts = [];
        var toParts = [];
        while (k < ops.length && ops[k].type !== "eq") {
          if (ops[k].type === "del") fromParts.push(ops[k].word);
          else toParts.push(ops[k].word);
          k++;
        }
        corrections.push({ from: fromParts.join(" "), to: toParts.join(" ") });
      } else {
        k++;
      }
    }
    return corrections;
  }

  function saveCorrections(corrections) {
    var updated = 0, removed = 0;
    var chain = Promise.resolve();
    corrections.forEach(function (c) {
      chain = chain.then(function () {
        return apiPost("api/corrections", { from: c.from, to: c.to }).then(function (data) {
          if (data.ok) {
            removed += (data.removed || []).length;
            updated += (data.updated || []).length + (data.correction ? 1 : 0);
          }
        });
      });
    });
    chain.then(function () {
      var parts = [];
      if (updated) parts.push(updated === 1 ? "1 correction saved" : updated + " corrections saved");
      if (removed) parts.push(removed === 1 ? "1 reverted" : removed + " reverted");
      showToast(parts.join(", ") || "No changes");
      // No reload during streaming; corrections apply on completion.
      if (state.streamingParticipant) return;
      var pid = state.selectedParticipant;
      if (pid) {
        loadTranscript(pid);
        loadCorrections();
      }
      pollTaskStatus();
    }).catch(function () {
      showToast("Failed to save correction");
      // Drop the unsaved edit from the DOM rather than leave it looking saved.
      if (!state.streamingParticipant && state.selectedParticipant) loadTranscript(state.selectedParticipant);
    });
  }

  // ---- Marks ----

  // id->index map, rebuilt when segments are replaced; the per-frame drag recompute needs dict hits.
  var _segIndexMap = null;
  var _segIndexMapFor = null;

  // Loaded (non-streaming) segment index for an id; -1 if absent.
  function _segmentIndexById(id) {
    if (_segIndexMapFor !== state.segments) {
      _segIndexMap = {};
      for (var i = 0; i < state.segments.length; i++) {
        // First occurrence wins, matching the scan this replaced.
        if (!(state.segments[i].id in _segIndexMap)) {
          _segIndexMap[state.segments[i].id] = i;
        }
      }
      _segIndexMapFor = state.segments;
    }
    var idx = _segIndexMap[id];
    return idx === undefined ? -1 : idx;
  }

  // Find the loaded segment carrying a mark id; null if absent.
  function _findSegmentByMarkId(markId) {
    for (var i = 0; i < state.segments.length; i++) {
      var marks = state.segments[i].marks || [];
      for (var j = 0; j < marks.length; j++) {
        if (marks[j].id === markId) return { idx: i, seg: state.segments[i], mark: marks[j] };
      }
    }
    return null;
  }

  // Repaint one row's mark dot and badge in place; mirrors renderSegments. Null clears.
  function _paintSegmentMark(idx, markObj) {
    var list = qs("#segmentList");
    if (!list) return;
    var row = list.querySelector('.segment-row[data-index="' + idx + '"]');
    if (!row) return;
    var dot = row.querySelector(".segment-mark");
    var textEl = row.querySelector(".segment-text");
    if (textEl) _removeBadges(textEl);
    if (!dot) return;
    dot.setAttribute("aria-label", markObj ? "Edit mark" : "Mark line");
    if (markObj) {
      var cat = MARK_CATEGORIES[markObj.category] || MARK_CATEGORIES.bookmark;
      dot.classList.add("marked");
      dot.style.cssText = _markStyle(cat.color, markObj.category);
      if (markObj.label) {
        dot.setAttribute("data-tooltip", markObj.label);
        if (textEl) {
          var badge = document.createElement("span");
          badge.className = "segment-anno-badge";
          badge.style.setProperty("--anno-badge-fg", cat.color);
          badge.textContent = markObj.label;
          textEl.insertBefore(badge, textEl.firstChild);
        }
      } else {
        dot.removeAttribute("data-tooltip");
      }
      if (textEl) textEl.insertAdjacentHTML("afterbegin", _sevWordHtml(markObj.severity));
    } else {
      dot.classList.remove("marked");
      dot.style.cssText = "";
      dot.removeAttribute("data-tooltip");
    }
  }

  function toggleMark(segmentId) {
    // Mirrored streaming rows are rebuilt each poll; marks live in _streamingMarks.
    if (state.streamingParticipant) {
      var dot = qs('#segmentList .segment-mark[data-segment-id="' + segmentId + '"]');
      if (dot) toggleMarkStreaming(segmentId, dot);
      return;
    }
    var idx = _segmentIndexById(segmentId);
    var seg = idx >= 0 ? state.segments[idx] : null;
    if (!seg) {
      // No loaded row; reload so the new mark still appears.
      apiPost("api/marks", { segment_ids: [segmentId], category: state.lastMarkCategory }).then(function (data) {
        if (data.ok && state.selectedParticipant) loadTranscript(state.selectedParticipant);
      }).catch(toastError("Could not add mark"));
      return;
    }
    // Optimistic: fill the dot now, reconcile the real id on success, revert on failure.
    var prevMarks = seg.marks || [];
    var provisional = { id: null, category: state.lastMarkCategory, label: "" };
    seg.marks = [provisional];
    _paintSegmentMark(idx, provisional);
    function revert() {
      seg.marks = prevMarks;
      _paintSegmentMark(idx, prevMarks[0] || null);
      showToast("Failed to mark");
    }
    apiPost("api/marks", { segment_ids: [segmentId], category: state.lastMarkCategory })
      .then(function (data) {
        if (data.ok && data.marks && data.marks.length > 0) {
          seg.marks = [data.marks[0]];
          showToast("Marked");
        } else {
          revert();
        }
      })
      .catch(revert);
  }

  function toggleMarkStreaming(segmentId, markEl) {
    var cat = MARK_CATEGORIES[state.lastMarkCategory] || MARK_CATEGORIES.bookmark;
    apiPost("api/marks", {
      segment_ids: [segmentId],
      category: state.lastMarkCategory,
    }).then(function (data) {
      if (data.ok && data.marks && data.marks.length > 0) {
        var m = data.marks[0];
        showToast("Marked");
        markEl.classList.add("marked");
        markEl.style.cssText = _markStyle(cat.color, state.lastMarkCategory);
        _streamingMarks[segmentId] = {
          color: cat.color,
          id: m.id,
          category: m.category,
          label: m.label || "",
          severity: m.severity || "",
        };
        var mi = _segmentIndexById(segmentId);
        if (mi >= 0) state.segments[mi].marks = [_streamingMarks[segmentId]];
        _bumpStreamingMarksVersion();
      }
    }).catch(toastError("Could not add mark"));
  }

  // Key of the streaming-cache mark with this id; null if absent.
  function _streamingMarkKey(markId) {
    for (var key in _streamingMarks) {
      if (_streamingMarks[key].id === markId) return key;
    }
    return null;
  }

  // Set a loaded mark's field and repaint now; PUT it and restore on failure.
  function _optimisticMarkPut(found, field, value, sent) {
    var prev = found.mark[field];
    found.mark[field] = value;
    _paintSegmentMark(found.idx, found.mark);
    var body = {};
    body[field] = sent === undefined ? value : sent;
    apiPut("api/marks/" + found.mark.id, body).catch(function () {
      found.mark[field] = prev;
      _paintSegmentMark(found.idx, found.mark);
      showToast("Failed to update mark");
    });
  }

  function removeMark(markId) {
    hideMarkPopover();
    // Streaming participant: keep the existing reload-on-success path.
    if (state.streamingParticipant) {
      apiDelete("api/marks/" + markId).then(function (data) {
        if (data.ok) {
          showToast("Mark removed");
          var key = _streamingMarkKey(markId);
          if (key !== null) {
            delete _streamingMarks[key];
            _bumpStreamingMarksVersion();
          }
          pollTaskStatus();
        }
      }).catch(toastError("Could not remove mark"));
      return;
    }
    // Optimistic: clear the dot now, restore on failure.
    var found = _findSegmentByMarkId(markId);
    if (!found) {
      apiDelete("api/marks/" + markId).then(function (data) {
        if (data.ok && state.selectedParticipant) loadTranscript(state.selectedParticipant);
      }).catch(toastError("Could not remove mark"));
      return;
    }
    var prevMarks = found.seg.marks;
    found.seg.marks = [];
    _paintSegmentMark(found.idx, null);
    apiDelete("api/marks/" + markId)
      .then(function (data) {
        if (data.ok) {
          showToast("Mark removed");
        } else {
          found.seg.marks = prevMarks;
          _paintSegmentMark(found.idx, prevMarks[0] || null);
          showToast("Failed to remove mark");
        }
      })
      .catch(function () {
        found.seg.marks = prevMarks;
        _paintSegmentMark(found.idx, prevMarks[0] || null);
        showToast("Failed to remove mark");
      });
  }

  function updateMarkCategory(markId, category) {
    state.lastMarkCategory = category;
    hideMarkPopover();
    // Streaming participant: keep the existing reload-on-success path.
    if (state.streamingParticipant) {
      apiPut("api/marks/" + markId, { category: category }).then(function (data) {
        if (data.ok) {
          var key = _streamingMarkKey(markId);
          if (key !== null) {
            _streamingMarks[key].category = category;
            _streamingMarks[key].color = (MARK_CATEGORIES[category] || MARK_CATEGORIES.bookmark).color;
            _bumpStreamingMarksVersion();
          }
          pollTaskStatus();
        }
      }).catch(toastError("Could not change category"));
      return;
    }
    // Optimistic: recolor the dot now, restore on failure.
    var found = _findSegmentByMarkId(markId);
    if (!found) {
      apiPut("api/marks/" + markId, { category: category }).then(function (data) {
        if (data.ok && state.selectedParticipant) loadTranscript(state.selectedParticipant);
      }).catch(toastError("Could not change category"));
      return;
    }
    _optimisticMarkPut(found, "category", category);
  }

  function updateMarkLabel(markId, label) {
    if (state.streamingParticipant) {
      apiPut("api/marks/" + markId, { label: label || null }).catch(function () {
        showToast("Failed to update mark");
      });
      var key = _streamingMarkKey(markId);
      if (key !== null) _streamingMarks[key].label = label || "";
      return;
    }
    // Write state and repaint optimistically, like updateMarkCategory; restore on failure.
    var found = _findSegmentByMarkId(markId);
    if (!found) {
      apiPut("api/marks/" + markId, { label: label || null }).catch(function () {
        showToast("Failed to update mark");
      });
      return;
    }
    _optimisticMarkPut(found, "label", label || "", label || null);
  }

  function updateMarkSeverity(markId, severity) {
    var sev = severity || null;
    // Streaming: update the cache, then pollTaskStatus re-renders the dot now.
    if (state.streamingParticipant) {
      apiPut("api/marks/" + markId, { severity: sev }).then(function (data) {
        if (data.ok) {
          var key = _streamingMarkKey(markId);
          if (key !== null) {
            _streamingMarks[key].severity = severity || "";
            _bumpStreamingMarksVersion();
          }
          pollTaskStatus();
        }
      }).catch(toastError("Could not change severity"));
      return;
    }
    // Loaded: optimistic repaint, restore on failure (mirrors updateMarkCategory).
    var found = _findSegmentByMarkId(markId);
    if (!found) {
      apiPut("api/marks/" + markId, { severity: sev }).then(function (data) {
        if (data.ok && state.selectedParticipant) loadTranscript(state.selectedParticipant);
      }).catch(toastError("Could not change severity"));
      return;
    }
    _optimisticMarkPut(found, "severity", sev);
  }

  function showMarkPopover(anchorEl, segmentId, markObj) {
    // A provisional mark has no id yet; actions would hit api/marks/null.
    if (markObj && markObj.id == null) return;
    var popover = qs("#markPopover");
    hideMarkPopover();

    // Build category pills
    var catContainer = popover.querySelector(".mark-popover-categories");
    catContainer.innerHTML = "";
    var cats = Object.keys(MARK_CATEGORIES);
    var pills = [];
    var activeIdx = 0;
    for (var i = 0; i < cats.length; i++) {
      (function (key, idx) {
        var cat = MARK_CATEGORIES[key];
        var pill = document.createElement("button");
        pill.type = "button";
        pill.className = "mark-cat-pill" + (markObj.category === key ? " active" : "");
        if (markObj.category === key) activeIdx = idx;
        var shape = el("span", "mark-cat-glyph");
        shape.style.background = cat.color;
        shape.style.clipPath = glyphClipPath(markGlyph(key));
        pill.appendChild(shape);
        pill.setAttribute("data-tooltip", cat.label);
        pill.setAttribute("aria-label", cat.label);
        pill.addEventListener("click", function (e) {
          e.stopPropagation();
          updateMarkCategory(markObj.id, key);
        });
        pills.push(pill);
        catContainer.appendChild(pill);
      })(cats[i], i);
    }

    // Label input
    var labelInput = popover.querySelector(".mark-popover-label");
    labelInput.value = markObj.label || "";
    labelInput.onblur = function () {
      var val = labelInput.value.trim();
      if (val !== (markObj.label || "")) {
        updateMarkLabel(markObj.id, val);
      }
    };
    labelInput.onkeydown = function (e) {
      if (e.key === "Enter") { e.preventDefault(); hideMarkPopover(); labelInput.blur(); }
      if (e.key === "Escape") { e.preventDefault(); hideMarkPopover(); }
    };

    // Severity options from CLIPGEN_CONFIG.severity; blank first option = none.
    var sevSelect = popover.querySelector(".mark-popover-severity");
    if (!sevSelect.options.length) {
      var blankOpt = document.createElement("option");
      blankOpt.value = "";
      blankOpt.textContent = "No severity";
      sevSelect.appendChild(blankOpt);
      var levels = CLIPGEN_CONFIG.severity || [];
      for (var s = 0; s < levels.length; s++) {
        var opt = document.createElement("option");
        opt.value = levels[s].label;
        opt.textContent = levels[s].label;
        sevSelect.appendChild(opt);
      }
    }
    sevSelect.value = markObj.severity || "";
    sevSelect.onchange = function () {
      // updateMarkSeverity owns the mutation so it can roll back on failure.
      updateMarkSeverity(markObj.id, sevSelect.value);
    };

    // Remove button
    var removeBtn = popover.querySelector(".mark-popover-remove");
    removeBtn.onclick = function (e) {
      e.stopPropagation();
      removeMark(markObj.id);
    };

    // Arrows rove the pills, Enter clicks, Esc dismisses; inputs keep their own keys.
    popover.onkeydown = function (e) {
      if (e.key === "Escape") { e.preventDefault(); hideMarkPopover(); return; }
      if (document.activeElement === labelInput || document.activeElement === sevSelect) return;
      var idx = pills.indexOf(document.activeElement);
      if (e.key === "ArrowRight" || e.key === "ArrowDown") {
        e.preventDefault();
        pills[idx < 0 ? 0 : (idx + 1) % pills.length].focus();
      } else if (e.key === "ArrowLeft" || e.key === "ArrowUp") {
        e.preventDefault();
        pills[idx < 0 ? pills.length - 1 : (idx - 1 + pills.length) % pills.length].focus();
      }
    };

    _popoverReturn = keyboardFocused(anchorEl) ? anchorEl : null;
    // Position below anchor
    var rect = anchorEl.getBoundingClientRect();
    popover.style.top = (rect.bottom + window.scrollY + 4) + "px";
    popover.style.left = (rect.left + window.scrollX - 4) + "px";
    popover.classList.remove("hidden");

    // Focus the current category; preventScroll keeps the list from jumping.
    if (pills.length) {
      try { pills[activeIdx].focus({ preventScroll: true }); }
      catch (err) { pills[activeIdx].focus(); }
    }

    // Deferred outside-click close; the timer lets hideMarkPopover cancel the attach.
    if (_popoverAttachTimer) clearTimeout(_popoverAttachTimer);
    document.removeEventListener("click", _popoverOutsideClick);
    _popoverAttachTimer = setTimeout(function () {
      _popoverAttachTimer = null;
      document.addEventListener("click", _popoverOutsideClick);
    }, 0);
  }

  function _popoverOutsideClick(e) {
    var popover = qs("#markPopover");
    if (popover && !popover.contains(e.target)) {
      hideMarkPopover();
    }
  }

  var _popoverAttachTimer = null;
  // The mark that gets focus back when the keyboard opened its popover.
  var _popoverReturn = null;

  function hideMarkPopover() {
    var popover = qs("#markPopover");
    var held = popover && popover.contains(document.activeElement);
    if (popover) popover.classList.add("hidden");
    if (held && _popoverReturn) _popoverReturn.focus();
    _popoverReturn = null;
    if (_popoverAttachTimer) {
      clearTimeout(_popoverAttachTimer);
      _popoverAttachTimer = null;
    }
    document.removeEventListener("click", _popoverOutsideClick);
  }

  // ---- Search delegator; implementation in transcripts-search.js ----
  function initSearch() {
    return TS.initSearch && TS.initSearch();
  }

  // ---- Participant pill delegators; implementation in transcripts-pills.js ----
  function renderPills() { return TS.renderPills && TS.renderPills(); }
  function transcribeParticipants() { return TS.transcribeParticipants && TS.transcribeParticipants.apply(null, arguments); }
  function initPillOutsideClick() { return TS.initPillOutsideClick && TS.initPillOutsideClick(); }
  function initPillWheelScroll() { return TS.initPillWheelScroll && TS.initPillWheelScroll(); }

  // Confirm each uncached Whisper model in turn; any cancel aborts. Pills reach via TS.
  function _confirmUncachedWhisperModels(uncached) {
    return uncached.reduce(function (chain, m) {
      return chain.then(function (okSoFar) {
        if (!okSoFar) return false;
        return confirmModelInstall({
          kind: "whisper",
          model: m.model,
          sizeMb: m.size_mb,
        }).then(function (ok) {
          if (ok) {
            _invalidateModelsCache();
          }
          return ok;
        });
      });
    }, Promise.resolve(true));
  }

  // ---- Task polling ----
  // Whisper jobs only; summary/citations have their own pollers (see file header).

  // First poll after POLL_INTERVAL, not immediately.
  var _taskPoller = createManagedPoller(pollTaskStatus, POLL_INTERVAL, {
    runImmediately: false,
    label: "transcripts.tasks",
  });

  function startPolling() {
    _taskPoller.start();
  }

  function stopPolling() {
    _taskPoller.stop();
  }

  // Keyed by task id, not participant: old completed tasks linger and would suppress new runs.
  var _refreshedCompletedTaskIds = {};

  // Forget only tasks the server dropped; clearing replays every old completion.
  function _pruneSeenTasks(tasks) {
    var kept = {};
    tasks.forEach(function (t) {
      if (_refreshedCompletedTaskIds[t.id]) kept[t.id] = true;
    });
    _refreshedCompletedTaskIds = kept;
  }
  // Poll cycles kept alive after completion so the agent "Generating…" state surfaces.
  var _postCompletionGrace = 0;
  var POST_COMPLETION_GRACE_CYCLES = 4; // ~12s at POLL_INTERVAL=3000ms

  // "Cancelling…" ceiling; only a wedged worker gets near it. Hands the stop button back.
  var CANCEL_PENDING_MAX_MS = 30000;

  // Drop pending-cancel flags for tasks no longer active or past the ceiling.
  function _sweepCancellingTasks() {
    var active = {};
    for (var i = 0; i < state.tasks.length; i++) {
      var t = state.tasks[i];
      if (t.status === "running" || t.status === "queued") active[t.id] = true;
    }
    var now = Date.now();
    for (var id in state.cancellingTasks) {
      if (!active[id] || now - state.cancellingTasks[id].at > CANCEL_PENDING_MAX_MS) {
        delete state.cancellingTasks[id];
      }
    }
  }

  function _anyAgentActive() {
    for (var i = 0; i < state.participants.length; i++) {
      var ag = state.participants[i].agents;
      if (ag && (ag.summary === "running" || ag.citations === "running" || ag.friction === "running")) return true;
    }
    return false;
  }

  // Agents may register as running a cycle after completion; reload panels without stomping armed ones.
  function _rearmSelectedAgentPanels() {
    var pid = state.selectedParticipant;
    if (!pid) return;
    var p = _selectedParticipantRow();
    var summaryRunning = !!(p && p.agents && p.agents.summary === "running");
    // The agents satellite owns the summary poll; ask it via TS.isSummaryPolling.
    if (summaryRunning && !(TS.isSummaryPolling && TS.isSummaryPolling()) && !state.summaryText) loadSummary(pid);
    // Also reload when only deterministic scores show and the agent has since run.
    var frictionActive = !!(p && p.agents && (p.agents.friction === "running" || p.agents.friction === "done"));
    var showingDeterministic = !!(state.frictionData && state.frictionData.deterministic);
    if (!state.frictionGenerating && _frictionDepMet() &&
        (!state.frictionData || (showingDeterministic && frictionActive))) {
      loadFriction(pid);
    }
  }

  // After a pill agent start/stop: reload pills now and kick the poll loop.
  function _refreshAgentStateNow() {
    loadParticipants().then(function () {
      if (_anyAgentActive()) startPolling();
    });
  }

  // Swap the streaming view for the final transcript; retried each poll until rendered.
  function _finalizeStreamingIfComplete(pid) {
    var running = false;
    var completed = false;
    for (var i = 0; i < state.tasks.length; i++) {
      var t = state.tasks[i];
      if (t.participant !== pid || _isSpeakerTask(t) || _isRedactTask(t)) continue;
      if (t.status === "running" || t.status === "queued") running = true;
      else if (t.status === "completed") completed = true;
    }
    if (running) return;
    // Failed/cancelled/dismissed: drop the flag so normal rendering takes over.
    if (!completed) {
      state.streamingParticipant = null;
      // Keep the partial rows, drop the footer; cancel the queued RAF insert first.
      _cancelStreamingIndicator();
      var ind = document.querySelector("#segmentList .streaming-indicator");
      if (ind) ind.parentNode.removeChild(ind);
      return;
    }
    var ver = state.participantReqVer;
    apiGet("api/transcript/" + pid).then(function (data) {
      if (ver !== state.participantReqVer || state.selectedParticipant !== pid) return;
      // Not merged yet: keep the flag so the next poll retries.
      if (!(data.ok && data.segments && data.segments.length > 0)) return;
      state.streamingParticipant = null;
      _applyTranscript(data);
      _loadAnalysis(pid);
    });
  }

  function pollTaskStatus() {
    apiGet("api/transcribe/status").then(function (data) {
      if (!data.ok) return;
      state.tasks = data.tasks;
      // Sweep first; the fill, indicator and pills below all read the flag.
      _sweepCancellingTasks();
      if (_anyTxEtaActive()) _txEtaTicker.ensure();

      updateTranscribeFill();

      // Snapshot before _finalizeStreamingIfComplete clears it asynchronously.
      var wasStreamingSelected =
        state.streamingParticipant === state.selectedParticipant;

      // Now, not after the async chain, or the indicator freezes at "95%".
      updateStatusIndicator();
      renderRedactPanel();

      // Stream partial segments for the selected participant's running task
      var selectedRunningTask = null;
      if (state.selectedParticipant) {
        data.tasks.forEach(function (t) {
          if (_isSpeakerTask(t) || _isRedactTask(t)) return;
          if (t.participant === state.selectedParticipant && t.status === "running" && t.partial_count) {
            selectedRunningTask = t;
          }
        });
        // Keep the wait text current; same task pick as the status indicator.
        _setTranscriptEmptyText(_taskForSelectedParticipant());
      }
      if (selectedRunningTask) {
        state.streamingParticipant = state.selectedParticipant;
        _loadStreamingMarks(state.selectedParticipant);
        // The segments fetch can outlive a participant switch.
        var streamVer = state.participantReqVer;
        _syncStreamSegs(selectedRunningTask, function (segs) {
          if (streamVer !== state.participantReqVer) return;
          if (segs.length > 0) renderPartialSegments(segs, selectedRunningTask.progress);
        });
      } else if (state.streamingParticipant) {
        // Streaming view up with no running task; finalize once the transcript is ready.
        _finalizeStreamingIfComplete(state.streamingParticipant);
      }

      var hasActive = false;
      var newlyCompleted = [];
      var newlySpeakers = [];
      var newlyRedacted = [];
      data.tasks.forEach(function (t) {
        if (t.status === "queued" || t.status === "running") hasActive = true;
        if (t.status === "completed" && !_refreshedCompletedTaskIds[t.id]) {
          // Speaker and redact passes reload the transcript; redact also re-reads agent output.
          ((_isSpeakerTask(t) || _isRedactTask(t)) ? newlySpeakers : newlyCompleted).push(t.participant);
          if (_isRedactTask(t)) newlyRedacted.push(t.participant);
          _refreshedCompletedTaskIds[t.id] = true;
        }
      });

      // Refresh on completion, while any agent runs, and through the grace window.
      var needsRefresh =
        newlyCompleted.length > 0 || newlySpeakers.length > 0 ||
        _anyAgentActive() || _postCompletionGrace > 0;
      if (newlyCompleted.length > 0) {
        // Re-arm per completion so a queue keeps extending the window.
        _postCompletionGrace = POST_COMPLETION_GRACE_CYCLES;
        _streamingMarks = {};
        _streamingMarksLoadedByPid = {};
        _bumpStreamingMarksVersion();
      }
      if (needsRefresh) {
        loadParticipants().then(function () {
          if (newlyCompleted.length > 0 && state.selectedParticipant &&
              newlyCompleted.indexOf(state.selectedParticipant) >= 0 &&
              !wasStreamingSelected) {
            // Completed while not streaming; the streaming case belongs to _finalizeStreamingIfComplete.
            loadTranscript(state.selectedParticipant);
            _loadAnalysis(state.selectedParticipant);
          } else if (state.selectedParticipant &&
              newlySpeakers.indexOf(state.selectedParticipant) >= 0) {
            loadTranscript(state.selectedParticipant);
            if (newlyRedacted.indexOf(state.selectedParticipant) >= 0) {
              loadSummary(state.selectedParticipant);
              loadFriction(state.selectedParticipant);
            }
          } else if (state.selectedParticipant) {
            // Agents may be chaining server-side; surface the running state.
            _rearmSelectedAgentPanels();
          }
          updateStatusIndicator();
          // Stay alive through the grace window and while a stream awaits finalizing.
          if (_anyAgentActive() || _postCompletionGrace > 0 || state.streamingParticipant) startPolling();
          else if (!hasActive) {
            stopPolling();
            _pruneSeenTasks(data.tasks);
          }
        });
      }

      if (hasActive || _anyAgentActive() || _postCompletionGrace > 0 || state.streamingParticipant) {
        startPolling();
      } else if (!needsRefresh) {
        stopPolling();
        _pruneSeenTasks(data.tasks);
      }

      if (!hasActive && _hadActiveTranscriptionLastPoll) {
        refreshTranscriptionModelHintOnce();
        // Transcription finished; re-read real cache state before the next gate.
        _invalidateModelsCache();
      }
      _hadActiveTranscriptionLastPoll = hasActive;

      // Count down last so this cycle still counts as in grace.
      if (_postCompletionGrace > 0) _postCompletionGrace--;

      renderPills();
    });
  }

  // ---- Corrections modal delegators; implementation in transcripts-corrections.js ----
  function initCorrectionsModal() {
    return TS.initCorrectionsModal && TS.initCorrectionsModal();
  }
  function loadCorrections() {
    return TS.loadCorrections && TS.loadCorrections();
  }

  // ---- Settings (shared modal lives in settings-modal.js) ----

  // Cached models fetch for per-pill overrides; the shared modal has its own cache.
  var _trModelsCache = null;
  var _trModelsCachePromise = null;
  // Serializes confirmModelInstall(); there is one shared modal element.
  var _modelInstallChain = Promise.resolve();

  function _trFetchModels() {
    if (_trModelsCache) return Promise.resolve(_trModelsCache);
    if (_trModelsCachePromise) return _trModelsCachePromise;
    _trModelsCachePromise = apiGet("/api/models")
      .then(function (data) {
        // Never cache an unreachable-AI-server result; re-fetch next call.
        if (data && data.ok && !(data.llm && data.llm.available === false)) {
          _trModelsCache = data;
        } else {
          _trModelsCachePromise = null;
        }
        return data;
      })
      .catch(function () { _trModelsCachePromise = null; return null; });
    return _trModelsCachePromise;
  }

  // One /api/audio-info cache for mixer and pill picker; keyed by pid + video_version.
  var _trAudioInfoCache = {};
  var _trAudioInfoPromises = {};

  function _trAudioInfoKey(pid, videoVersion) {
    return pid + ":" + (videoVersion == null ? "" : videoVersion);
  }

  // Synchronous peek so the pill popover's track row doesn't strobe per poll.
  function audioInfoCached(pid, videoVersion) {
    return _trAudioInfoCache[_trAudioInfoKey(pid, videoVersion)] || null;
  }

  function _trFetchAudioInfo(pid, videoVersion) {
    var key = _trAudioInfoKey(pid, videoVersion);
    if (_trAudioInfoCache[key]) return Promise.resolve(_trAudioInfoCache[key]);
    if (_trAudioInfoPromises[key]) return _trAudioInfoPromises[key];
    _trAudioInfoPromises[key] = apiGet("api/audio-info/" + encodeURIComponent(pid))
      .then(function (data) {
        if (!data || !data.ok) {
          delete _trAudioInfoPromises[key];
          return null;
        }
        var info = {
          tracks: data.audio_tracks || [],
          count: data.audio_track_count || 0,
          auto: data.auto_index || 0
        };
        _trAudioInfoCache[key] = info;
        return info;
      })
      .catch(function () { delete _trAudioInfoPromises[key]; return null; });
    return _trAudioInfoPromises[key];
  }

  // ---- Local-model install confirmation ----
  // confirmModelInstall() gates every Whisper and GGUF download behind a dialog.

  // Resolves true on success. Dismissal stops the poll only; the server download continues.
  function downloadLlmModel(model, onProgress, isCancelled) {
    return apiPost("api/models/llm/download", { model: model }).then(function (data) {
      if (!data || !data.ok) return false;
      return pollDownloadStatus("api/models/llm/download-status?model=" + encodeURIComponent(model), onProgress,
        { isCancelled: isCancelled, label: "transcripts.llmDownload" })
        .then(function (st) { return !!(st && st.succeeded); });
    }).catch(function () { return false; });
  }

  // Resolves true when usable (whisper: agreed; llm: downloaded). Serialized via _modelInstallChain.
  function confirmModelInstall(opts) {
    var run = function () { return _confirmModelInstallNow(opts); };
    var result = _modelInstallChain.then(run, run);
    // Swallow the outcome so a failed dialog doesn't break the queue.
    _modelInstallChain = result.then(function () {}, function () {});
    return result;
  }

  function _confirmModelInstallNow(opts) {
    return new Promise(function (resolve) {
      var cancelled = false;
      var modal = qs("#modelInstallModal");
      var titleEl = qs("#modelInstallTitle");
      var msgEl = qs("#modelInstallMessage");
      var progress = qs("#modelInstallProgress");
      var barFill = qs("#modelInstallBarFill");
      var progressText = qs("#modelInstallProgressText");
      var cancelBtn = qs("#modelInstallCancel");
      var confirmBtn = qs("#modelInstallConfirm");
      var hintEl = qs("#modelInstallHint");
      var licenseEl = qs("#modelInstallLicense");
      var licenseLink = qs("#modelInstallLicenseLink");
      var licenseName = qs("#modelInstallLicenseName");
      // Catalog models name their license; anything else shows no line.
      function showLicense(name, url) {
        if (!url) return;
        licenseName.textContent = name || "model license";
        licenseLink.href = url;
        licenseEl.classList.remove("hidden");
      }

      // Shimmer only while moving; pass working=false for terminal states.
      function setProgressText(text, working) {
        progressText.classList.toggle("cg-shimmer", working !== false);
        progressText.textContent = text;
      }

      progress.classList.add("hidden");
      barFill.style.width = "0%";
      setProgressText("", false);
      hintEl.classList.add("hidden");
      hintEl.textContent = "";
      licenseEl.classList.add("hidden");
      licenseLink.removeAttribute("href");
      cancelBtn.disabled = false;
      cancelBtn.textContent = "Cancel";
      confirmBtn.disabled = false;
      confirmBtn.classList.remove("hidden");

      if (opts.kind === "llm-runtime") {
        // Source-tree runs only (frozen builds bundle llama-server). Not status.message: its "then Refresh" misleads here.
        titleEl.textContent = "AI runtime isn't installed";
        msgEl.textContent = "clipgen couldn't find llama-server on this machine. " +
          "The AI summaries, citations and reports need it — everything else works without it.";
        confirmBtn.textContent = "I've installed it — retry";
        if (opts.hint && opts.hint.length) {
          hintEl.textContent = opts.hint.join("\n");
          hintEl.classList.remove("hidden");
        }
      } else if (opts.kind === "whisper") {
        titleEl.textContent = "Download transcription model?";
        var size = opts.sizeMb ? " (~" + formatModelSize(opts.sizeMb) + ")" : "";
        if (opts.prewarm) {
          msgEl.textContent = 'The "' + opts.model + '" transcription model' + size +
            " isn't downloaded yet. Download it now so transcription is ready to start? It will be stored locally.";
        } else {
          msgEl.textContent = 'The "' + opts.model + '" transcription model' + size +
            " isn't downloaded yet. It will be downloaded and stored locally before transcription begins.";
        }
        confirmBtn.textContent = "Download";
        // The catalog entry carries the license; a custom model name has none.
        _trFetchModels().then(function (data) {
          if (cancelled) return;
          var list = (data && data.whisper && data.whisper.models) || [];
          for (var i = 0; i < list.length; i++) {
            if (list[i].name === opts.model) showLicense(list[i].license, list[i].license_url);
          }
        });
      } else {
        titleEl.textContent = "Download AI model?";
        msgEl.textContent = 'The AI model "' + (opts.label || opts.model) +
          '" used by the ' + (opts.agentKey || "analysis") +
          " agent isn't downloaded. Download it now? The model is stored locally and may take several minutes.";
        // Curated models only; shows whose terms a multi-GB download accepts.
        showLicense(opts.license, opts.licenseUrl);
        confirmBtn.textContent = "Download";
      }

      function cleanup() {
        cancelBtn.removeEventListener("click", onCancel);
        confirmBtn.removeEventListener("click", onConfirm);
        closeBlockingModal(modal);
      }
      function close(result) {
        cancelled = true; // stop any in-flight pull poll and its late callbacks
        cleanup();
        modal.classList.add("hidden");
        resolve(result);
      }
      function onCancel() { close(false); }

      // Re-fetch rather than trust the user; a runtime still off PATH fails.
      function onRuntimeConfirm() {
        confirmBtn.disabled = true;
        progress.classList.remove("hidden");
        setProgressText("Checking…");
        // Must run on every ending, or the dialog sticks mid-check with dead buttons.
        function stillUnavailable(text) {
          if (cancelled) return;
          setProgressText(text, false);
          confirmBtn.disabled = false;
          cancelBtn.textContent = "Close";
        }

        _invalidateModelsCache();
        _trFetchModels().then(function (data) {
          if (cancelled) return;
          // clipgenLlmStatus(null) reads "ok"; here a failed check is not a yes.
          if (!data || !data.ok) {
            stillUnavailable("Couldn't check — clipgen didn't answer. Try again.");
            return;
          }
          // "stopped" counts; a fresh install is never running yet.
          if (clipgenLlmStatus(data.llm).state !== "missing") {
            showToast("AI runtime found");
            close(true);
            return;
          }
          stillUnavailable(
            "Still not finding it. Open a new terminal and check `llama-server --version`.");
        }).catch(function () {
          stillUnavailable("Couldn't check — clipgen didn't answer. Try again.");
        });
      }

      function onConfirm() {
        if (opts.kind === "llm-runtime") {
          onRuntimeConfirm();
          return;
        }
        if (opts.kind === "whisper") { close(true); return; }
        // llm: download with progress in place; Cancel stays enabled.
        confirmBtn.classList.add("hidden");
        progress.classList.remove("hidden");
        setProgressText("Starting…");
        downloadLlmModel(opts.model, function (st) {
          if (st.total > 0) {
            var pct = Math.max(0, Math.min(100, Math.round((st.completed / st.total) * 100)));
            barFill.style.width = pct + "%";
            setProgressText((st.status || "Downloading") + ": " + pct + "%");
          } else {
            setProgressText(st.status || "Working…");
          }
        }, function () { return cancelled; }).then(function (ok) {
          if (cancelled) return; // dismissed mid-download: no toast, no re-close
          if (ok) {
            _invalidateModelsCache();
            showToast("Model downloaded");
            close(true);
          } else {
            // Stay open so the failure is readable; Cancel now resolves false.
            setProgressText("Download failed. Check the model name and connection.", false);
            cancelBtn.textContent = "Close";
          }
        });
      }

      cancelBtn.addEventListener("click", onCancel);
      confirmBtn.addEventListener("click", onConfirm);
      modal.classList.remove("hidden");
      // Not the license link, which comes first when the model has one.
      openBlockingModal(modal, { onEscape: onCancel, onBackdropClick: onCancel, initialFocus: cancelBtn });
    });
  }

  // Gate an agent run: start a stopped runtime, ask about a missing one.
  function ensureAgentModelInstalled(agentKey) {
    return _trFetchModels().then(function (data) {
      var llm = data && data.llm;
      if (!llm) return true;
      var status = clipgenLlmStatus(llm);
      if (status.state === "stopped") {
        return _startAiServer().then(function (fresh) {
          if (!fresh) return false;
          // Server up says nothing about the agent's model yet.
          return _ensureModelFromPayload(fresh, agentKey);
        });
      }
      if (status.state === "missing") {
        return confirmModelInstall({
          kind: "llm-runtime",
          baseUrl: status.baseUrl,
          hint: status.hint,
        }).then(function (recovered) {
          if (!recovered) return false;
          // Installed now, but never already running — same path as stopped.
          return _startAiServer().then(function (fresh) {
            if (!fresh) return false;
            return _ensureModelFromPayload(fresh, agentKey);
          });
        });
      }
      return _ensureModelFromPayload(data, agentKey);
    }).catch(function () { return true; });
  }

  // Resolves the refreshed /api/models payload, or null. The toast covers the ~2 s boot.
  function _startAiServer() {
    showToast("Starting AI server…");
    return apiPost("api/models/llm/start", {})
      .then(function () {
        _invalidateModelsCache();
        return _trFetchModels();
      })
      .then(function (fresh) {
        if (fresh && fresh.ok && clipgenLlmStatus(fresh.llm).state === "ok") {
          return fresh;
        }
        showToast("The AI server did not start");
        return null;
      })
      .catch(function (e) {
        showToast((e && (e.serverMessage || e.message)) || "The AI server did not start");
        return null;
      });
  }

  // Model-downloaded half of the gate, against a fetched /api/models payload.
  function _ensureModelFromPayload(data, agentKey) {
    var llm = data && data.llm;
    if (!llm) return true;
    var agents = llm.agents || [];
    var info = null;
    for (var i = 0; i < agents.length; i++) {
      if (agents[i].key === agentKey) { info = agents[i]; break; }
    }
    if (!info || info.installed || !info.model) return true;
    return confirmModelInstall({
      kind: "llm",
      agentKey: agentKey,
      model: info.model,
      label: info.label,
      license: info.license,
      licenseUrl: info.license_url,
    });
  }

  // Swap in mark categories; a vanished last-used category falls back to the first.
  function _adoptMarkCategories(cats) {
    setMarkCategories(cats);
    if (!MARK_CATEGORIES[state.lastMarkCategory]) {
      state.lastMarkCategory = Object.keys(MARK_CATEGORIES)[0] || "bookmark";
    }
  }

  function _applySettingsSnapshot(applied, settings) {
    var nextCats = _settingValue(applied, settings, "MARK_CATEGORIES");
    if (nextCats) {
      _adoptMarkCategories(nextCats);
      // Refresh streaming mark colors and re-render the visible transcript.
      for (var sid in _streamingMarks) {
        var sm = _streamingMarks[sid];
        var cat = MARK_CATEGORIES[sm.category];
        if (cat) sm.color = cat.color;
      }
      _bumpStreamingMarksVersion();
      hideMarkPopover();
      if (state.selectedParticipant) loadTranscript(state.selectedParticipant);
    }
    if (applyCrossRefSetting(applied, settings)) rerenderCrossRefs();
    var spk = _settingValue(applied, settings, "TRANSCRIBE_SPEAKERS");
    if (spk !== undefined && !!spk !== CLIPGEN_CONFIG.transcribeSpeakers) {
      CLIPGEN_CONFIG.transcribeSpeakers = !!spk;
      // Unset pill switches follow the global; the transcript re-reads chip visibility.
      renderPills();
      if (state.selectedParticipant) loadTranscript(state.selectedParticipant);
    }
    var red = _settingValue(applied, settings, "TRANSCRIBE_REDACT");
    if (red !== undefined && !!red !== CLIPGEN_CONFIG.transcribeRedact) {
      CLIPGEN_CONFIG.transcribeRedact = !!red;
      renderPills();
      if (state.selectedParticipant) loadTranscript(state.selectedParticipant);
    }
    // A model download or removal in Settings flips the pill switches.
    loadParticipants();
  }

  // Shared by the settings modal and the command palette's cross-ref command.
  function rerenderCrossRefs() {
    if (state.segments.length > 0) renderSegments();
  }
  window.clipgenRerenderCrossRefs = rerenderCrossRefs;

  // A model change resets the prewarm guards so the new model gets its own prompt.
  function _onTranscribeModelMaybeChanged(newModel) {
    if (newModel === undefined || newModel === null) return;
    if (newModel !== _lastTranscribeModel) {
      _transcriptionWarmupPosted = false;
      _prewarmDownloadPrompting = false;
      _prewarmDeclinedModel = null;
    }
    _lastTranscribeModel = newModel;
  }

  // applied[name] when present, else the value from the settings records.
  function _settingValue(applied, settings, name) {
    if (applied && applied[name] !== undefined) return applied[name];
    if (!settings) return undefined;
    for (var i = 0; i < settings.length; i++) {
      if (settings[i].name === name) return settings[i].value;
    }
    return undefined;
  }

  function initTranscriptSettings() {
    if (!window.wireSettingsButton) return;
    window.wireSettingsButton({
      initialTab: "Transcription",
      onApply: function (applied, settings) {
        _invalidateModelsCache();
        _onTranscribeModelMaybeChanged(_settingValue(applied, settings, "TRANSCRIBE_MODEL"));
        _applySettingsSnapshot(applied, settings);
      },
    });
  }

  // ---- Batch-job modal delegators; implementation in transcripts-batch.js ----
  function openClipMarksModal() { return TS.openClipMarksModal && TS.openClipMarksModal(); }
  function openEmbedSubsModal() { return TS.openEmbedSubsModal && TS.openEmbedSubsModal(); }
  function openNormalizeAudioModal() { return TS.openNormalizeAudioModal && TS.openNormalizeAudioModal(); }
  function initBatchModals() { return TS.initBatchModals && TS.initBatchModals(); }

  // ---- Boot ----

  // Video, no transcript, nothing queued/running: /api/transcribe has no in-flight guard.
  function _untranscribedParticipants() {
    var ps = state.participants || [];
    var tasks = state.tasks || [];
    var busy = {};
    for (var t = 0; t < tasks.length; t++) {
      if (tasks[t].status === "queued" || tasks[t].status === "running") busy[tasks[t].participant] = true;
    }
    var pids = [];
    for (var i = 0; i < ps.length; i++) {
      if (ps[i].has_video && !ps[i].has_transcript && !busy[ps[i].id]) pids.push(ps[i].id);
    }
    return pids;
  }

  // One POST for the list; _postTranscribe owns toast, poll restart and model confirm.
  function runTranscribeAll() {
    var pids = _untranscribedParticipants();
    if (!pids.length) return;
    transcribeParticipants(pids, false);
  }

  var _rebuildTopNavActions = function () {};

  // Published on TS; transcripts-agents.js gates panel refreshes on it.
  function _currentParticipantHasTranscript() {
    var p = _selectedParticipantRow();
    return !!(p && p.has_transcript);
  }

  function refreshTopNavActions() {
    _rebuildTopNavActions();
  }

  // Rebuilt on open so Transcribe All re-counts against in-flight tasks.
  function initTopNavActions() {
    if (!window.ClipgenTopNav) return;
    _rebuildTopNavActions = window.ClipgenTopNav.installQuickActions(function () {
      var pending = _untranscribedParticipants().length;
      return [
        {
          icon: "microphone",
          label: "Transcribe All",
          action: runTranscribeAll,
          disabled: pending === 0 || clipgenAiOff("transcription"),
          title: clipgenAiOff("transcription")
            ? CLIPGEN_CONFIG.aiOffMessages.transcription
            : pending
              ? "Queue transcription for the " + clipgenPluralUnit(pending, "participant", "participants") + " without a transcript"
              : "Every participant with a video already has a transcript or is queued.",
        },
        {
          icon: "language",
          label: "Embed Subtitles…",
          action: openEmbedSubsModal,
          // Never gated: the modal reports counts and disables its own button.
          title: "Write a subtitled copy of each source video into the output folder; the originals are never modified",
        },
        {
          icon: "speaker-wave",
          label: "Normalize Audio…",
          action: openNormalizeAudioModal,
          // Never gated, same as the neighbours.
          title: "Rewrite source videos in place with loudness-normalized audio; the original is kept beside each file until you delete it",
        },
        {
          icon: "scissors",
          label: "Clip Marked Lines…",
          action: openClipMarksModal,
          // Never gated; keeps the menu free of an async mark fetch.
          title: "Cut a clip for every manually marked line",
        },
        window.ClipgenExportActions.exportQuickAction(),
      ];
    }, { rebuildOnOpen: true });
  }

  // Palette commands beyond the auto-ingested quick actions; provider runs per open.
  function initCommandPalette() {
    if (!window.ClipgenCommandPalette) return;
    var palette = window.ClipgenCommandPalette;
    function clickCommand(id, title, icon, keywords, elId) {
      return palette.buttonCommand("Transcripts", id, title, icon, keywords, elId, "visible");
    }
    window.ClipgenCommandPalette.setParticipants(function () {
      return (state.participants || []).map(function (p) { return p.id; });
    });
    window.ClipgenCommandPalette.register("transcripts", function () {
      var cmds = [
        {
          id: "transcripts:search",
          title: "Focus transcript search",
          icon: "magnifying-glass",
          keywords: "find text query",
          section: "Transcripts",
          visible: function () { return !!document.getElementById("searchInput"); },
          // Runs after the palette restores focus, so this call wins.
          run: function () { document.getElementById("searchInput").focus(); },
        },
        clickCommand("transcripts:shortcuts", "Keyboard shortcuts", "command-line",
          "cheatsheet keys help", "shortcutsBtn"),
        clickCommand("transcripts:tab-summary", "Show Summary tab", "table-cells",
          "panel agents", "tabBtnSummary"),
        clickCommand("transcripts:tab-friction", "Show Friction tab", "table-cells",
          "panel analysis moments", "tabBtnFriction"),
        clickCommand("transcripts:tab-redact", "Show Redact tab", "table-cells",
          "panel pii privacy anonymise names", "tabBtnRedact"),
        clickCommand("transcripts:toggle-video", "Toggle video panel", "video-camera",
          "hide show collapse drawer player", "videoCollapseBtn"),
        clickCommand("transcripts:toggle-captions", "Toggle captions", "language",
          "subtitles cc text", "videoCcBtn"),
        {
          id: "transcripts:cycle-friction-mode",
          title: "Cycle friction mode (off / highlight / isolate)",
          icon: "fire",
          keywords: "friction analysis overlay heatmap filter isolate highlight timeline",
          section: "Transcripts",
          // Gated on data: the mode means nothing without friction scores.
          enabled: function () {
            var fd = state.frictionData;
            return !!(fd && fd.segments && fd.segments.length);
          },
          run: function () { cycleFrictionMode(); },
        },
      ];
      return cmds.concat(palette.participantJumps("transcripts:p:", "Transcripts",
        "participant select transcript", (state.participants || []).map(function (p) { return p.id; }),
        selectParticipant));
    });
  }

  // ---- Pane divider ----
  // Drags the video/transcript split; the percent persists, dblclick resets.
  var PANE_LEFT_MIN_PX = 320;
  var PANE_RIGHT_MIN_PX = 360;
  var PANE_DEFAULT_PCT = 50;

  function initPaneDivider() {
    var main = qs("#trMain");
    var left = qs("#trLeft");
    if (!main || !left) return;
    var startWidth = 0;
    var mainWidth = 0;
    var pct = getStoredUIState("transcripts").leftPanePct;

    function apply(value) {
      pct = value;
      main.style.setProperty("--tr-left-width", value + "%");
    }
    if (typeof pct === "number" && isFinite(pct)) apply(pct);

    initDragHandle(qs("#trDivider"), "x", {
      onStart: function () {
        startWidth = left.getBoundingClientRect().width;
        mainWidth = main.clientWidth;
        return mainWidth > 0;
      },
      onDelta: function (delta) {
        var max = Math.max(PANE_LEFT_MIN_PX, mainWidth - PANE_RIGHT_MIN_PX);
        var px = Math.max(PANE_LEFT_MIN_PX, Math.min(max, startWidth + delta));
        apply(Math.round((px / mainWidth) * 1000) / 10);
      },
      onEnd: function () {
        setStoredUIStateField("transcripts", "leftPanePct", pct);
      },
      onToggle: function () {
        apply(PANE_DEFAULT_PCT);
        setStoredUIStateField("transcripts", "leftPanePct", pct);
      },
    });
  }

  document.addEventListener("DOMContentLoaded", function () {
    initThemeToggle(renderTimeline);
    initStatusIndicatorTooltip();
    checkNavLinks();
    initSearch();
    initPillOutsideClick();
    initPillWheelScroll();
    initTranscriptEmptyBtn();
    initCorrectionsModal();
    initBatchModals();
    initVideoPlayer();
    initVideoSync();
    initTimelineCanvas();
    initPaneDivider();
    initPlayerKeyboard();
    initPanelTabs();
    // #tab=friction deep links; the #P07 form is handled in loadParticipants.
    state.pendingTab = clipgenHashTab() || null;
    state.pendingSeek = clipgenParseHash().t;
    // A deep link opened while the page is already up (same-page chip, pasted URL).
    window.addEventListener("hashchange", _applyHashLink);
    initSummaryActions();
    initFriction();
    initFrictionMode();
    initSpeakers();
    initRedact();
    initTranscriptSettings();
    initTopNavActions();
    initCommandPalette();

    // Pause every poller while hidden; resume what was active on focus.
    document.addEventListener("visibilitychange", function () {
      if (document.hidden) {
        stopPolling();
        stopXrefPolling();
        stopModelHintPoll();
        _stopSummaryPoll();
        _stopCitationsPoll();
        _stopFrictionPoll();
        _txEtaTicker.stop();
      } else {
        pollTaskStatus();
        startXrefPolling();
        if (_anyTxEtaActive()) _txEtaTicker.ensure();
        // Agents finish silently in the background; reload and re-arm their polls.
        if (state.selectedParticipant) {
          loadSummary(state.selectedParticipant);
          loadFriction(state.selectedParticipant);
        }
      }
    });

    // Cmd-Tab keeps document.hidden false yet Safari throttles timers; re-poll on focus.
    window.addEventListener("focus", function () {
      if (document.hidden) return;
      pollTaskStatus();
      if (_anyTxEtaActive()) _txEtaTicker.ensure();
    });

    // Load initial data
    loadParticipants();

    // Fetch live mark categories so the popover/pill renders match overrides.
    apiGet("api/marks").then(function (data) {
      if (data && data.ok && data.categories) _adoptMarkCategories(data.categories);
    });

    // Check for active tasks on load
    pollTaskStatus();
  });

  // ---- Satellite interface (window.ClipgenTranscripts) ----
  // Assigned synchronously so satellites see it; see agents/skills/carve-satellite/SKILL.md.
  var TS = (window.ClipgenTranscripts = window.ClipgenTranscripts || {});
  TS.state = state;
  TS.showToast = showToast;
  TS.reportAgentError = reportAgentError;
  // Hub helpers the satellites call outward.
  TS.loadTranscript = loadTranscript; // corrections, search, agents, speakers
  TS.loadParticipants = loadParticipants; // speakers
  TS.hideMarkPopover = hideMarkPopover; // speakers (one popover at a time)
  TS._isSpeakerTask = _isSpeakerTask; // video, pills
  TS._isRedactTask = _isRedactTask; // pills
  TS.selectParticipant = selectParticipant; // search, pills
  TS.cycleParticipant = cycleParticipant; // video (Z/X participant cycle)
  // Streaming segments for the streamed participant; search reads them here.
  TS.streamingSegmentsFor = function (pid) {
    return pid && pid === state.streamingParticipant ? _streamSegs.segments : [];
  }; // search
  TS.getMarkForSegment = getMarkForSegment; // video (timeline markers + tooltip)
  TS.toggleMark = toggleMark; // video (keyboard marking)
  TS.editSegment = editSegment; // video (edit shortcut)
  TS.resetRowStop = _resetRowStop; // video, agents (rows shown or hidden)
  TS.updateMarkCategory = updateMarkCategory; // video (keyboard category set)
  TS.showMarkPopover = showMarkPopover; // video (keyboard marking on already-marked segment)
  TS.maybeWarmOnPillHover = maybeWarmOnPillHover; // pills
  TS.tryPostTranscriptionWarmup = tryPostTranscriptionWarmup; // pills
  TS.latestTask = latestTask; // redact
  TS.participantById = participantById; // pills
  TS._selectedParticipantRow = _selectedParticipantRow; // agents, redact
  TS.pollTaskStatus = pollTaskStatus; // pills
  TS.refreshTranscribeWording = refreshTranscribeWording; // pills (cancel repaints before the next poll)
  TS.startPolling = startPolling; // pills
  TS._refreshAgentStateNow = _refreshAgentStateNow; // pills
  TS._trFetchModels = _trFetchModels; // pills
  TS._trFetchAudioInfo = _trFetchAudioInfo; // pills (audio-track picker)
  TS.audioInfoCached = audioInfoCached; // pills (synchronous warm-cache peek)
  TS.ensureAgentModelInstalled = ensureAgentModelInstalled; // pills, agents
  TS.confirmModelInstall = confirmModelInstall; // shot.py state probing; future satellites
  TS._confirmUncachedWhisperModels = _confirmUncachedWhisperModels; // pills (model-install kept in hub)
  // Hub helpers the agents satellite calls outward.
  TS.renderSegments = renderSegments; // agents (heatmap toggle, friction mark-all)
  TS._txEtaTicker = _txEtaTicker; // agents (summary/citations/friction elapsed)
  TS._summaryEtaTracker = _summaryEtaTracker; // agents
  TS._citationsEtaTracker = _citationsEtaTracker; // agents
  TS._frictionEtaTracker = _frictionEtaTracker; // agents
  TS._updateAgentElapsed = _updateAgentElapsed; // agents
  TS._currentParticipantHasTranscript = _currentParticipantHasTranscript; // agents (panel-visible guard)
  TS._segmentIndexById = _segmentIndexById; // agents (friction moments)
  TS._tokenRuns = _tokenRuns; // redact (PII chips)
  TS.segWordTiming = segWordTiming; // redact

})();
