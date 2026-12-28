/* clipgen Screenspace — timeline satellite.
 *
 * Carved out of screenspace.js (the hub) following the hub+satellite convention
 * (see screenspace-overlay/tasks/results). Owns the timeline canvas: the ruler,
 * zoom/pan, scrubbing, in/out markers, boundary-flag rail, playhead overlay,
 * result tooltips, and the type legend.
 *
 * Reaches hub helpers through window.ClipgenScreenspace (SS): loadFrame /
 * seekPlayhead (frame viewer, stay in the hub), taskTypeColor, getThemeColors.
 * findTask / focusedTaskId live in screenspace-tasks.js, which loads AFTER this
 * file, so they are called late-bound as SS.findTask(...) / SS.focusedTaskId(...)
 * rather than destructured. formatTime/formatDuration/clamp/hexToRgba/el/qs and
 * the drawTimelineRuler/niceTimeInterval canvas helpers are
 * ambient utils.js globals (scope chain); sizeCanvasToDisplay comes from
 * screenspace-utils.js the same way.
 *
 * The hub keeps same-named delegators (initTimeline/renderTimeline/renderPlayhead)
 * for the entry points its own code calls; the tasks and results satellites
 * destructure SS.renderTimeline / SS.updateMarkerInfo at load, so this file is
 * loaded by screenspace.html after screenspace.js and BEFORE those two.
 */

(function () {
  "use strict";

  var SS = window.ClipgenScreenspace;
  var state = SS.state;
  // Hub helpers (published during the hub's load, before this file runs).
  var loadFrame = SS.loadFrame,
    seekPlayhead = SS.seekPlayhead,
    taskTypeColor = SS.taskTypeColor,
    getThemeColors = SS.getThemeColors,
    buildTypeIcon = SS.buildTypeIcon,
    iconSpan = SS.iconSpan,
    invalidateOverlayRect = SS.invalidateOverlayRect;

  var _timelineHitRects = [];
  var _cachedTimelineRect = null;
  // CSS-pixel canvas size (set by sizeTimelineCanvas); the backing store is dpr× larger.
  var _timelineCss = { w: 0, h: 0, dpr: 1 };

  // Cached results (filled by _syncTaskResults) for this participant's live tasks, else null.
  function _visibleResults(task) {
    if (task.status === "cancelled") return null;
    if (task.participant && task.participant !== state.selectedParticipant) return null;
    var r = state.taskResults[task.id];
    return Array.isArray(r) ? r : null;
  }

  function getTimelineRect(canvas) {
    if (!_cachedTimelineRect) _cachedTimelineRect = canvas.getBoundingClientRect();
    return _cachedTimelineRect;
  }

  function initTimeline() {
    qs("#zoomInBtn").appendChild(iconSpan("plus", "ss-icon--sm"));
    qs("#zoomOutBtn").appendChild(iconSpan("minus", "ss-icon--sm"));

    var storedTimeline = getStoredUIState("screenspace");
    if (storedTimeline.amplitudeGraphEnabled === true) {
      state.amplitudeGraphEnabled = true;
      qs("#amplitudeGraphBtn").classList.add("active");
    }
    var canvas = qs("#timelineCanvas");
    sizeTimelineCanvas();
    // The observer sees layout shifts the window never reports; the window listener covers dpr changes.
    var onWindowResize = function () {
      invalidateOverlayRect();
      sizeTimelineCanvas();
    };
    if (typeof ResizeObserver === "function") {
      var obs = new ResizeObserver(function () { sizeTimelineCanvas(); });
      obs.observe(qs("#timelineCanvasWrapper"));
      window.addEventListener("pagehide", function () { obs.disconnect(); });
    }
    window.addEventListener("resize", onWindowResize);
    window.addEventListener("scroll", function () {
      invalidateOverlayRect();
      _cachedTimelineRect = null;
    }, true);

    canvas.addEventListener("click", function (e) {
      if (state.timelineDragging) return;
      var ts = timelineXToTime(e);
      if (ts !== null) {
        state.resultOverlay = null;
        loadFrame(ts);
      }
    });

    canvas.addEventListener("wheel", function (e) {
      e.preventDefault();
      if (!state.videoInfo) return;
      var dur = state.videoInfo.duration;
      var zoomFactor = e.deltaY < 0 ? 1.3 : 1 / 1.3;
      var mouseTs = timelineXToTime(e);
      var oldZoom = state.timelineZoom;
      state.timelineZoom = clamp(oldZoom * zoomFactor, 1, 200);
      if (mouseTs !== null && state.timelineZoom > 1) {
        var rect = canvas.getBoundingClientRect();
        var frac = (e.clientX - rect.left) / rect.width;
        var visLen = dur / state.timelineZoom;
        state.timelineOffset = clamp(mouseTs - frac * visLen, 0, dur - visLen);
      }
      if (state.timelineZoom <= 1) state.timelineOffset = 0;
      renderTimeline();
    }, { passive: false });

    var dragStart = null;
    var scrubbing = false;
    var scrubRaf = 0;
    canvas.addEventListener("mousedown", function (e) {
      hideSsTooltip();
      _lastTimelineHit = null;
      if (state.timelineZoom > 1) {
        // Zoomed in: drag to pan
        dragStart = { x: e.clientX, offset: state.timelineOffset };
        state.timelineDragging = false;
      } else {
        // Not zoomed: drag to scrub
        scrubbing = true;
        var ts = timelineXToTime(e);
        if (ts !== null) loadFrame(ts);
      }
    });
    document.addEventListener("mousemove", function (e) {
      if (scrubbing) {
        var ts = timelineXToTime(e);
        if (ts !== null) {
          seekPlayhead(ts);
          if (!scrubRaf) {
            scrubRaf = requestAnimationFrame(function () {
              scrubRaf = 0;
              loadFrame(state.currentTimestamp);
            });
          }
        }
        return;
      }
      if (!dragStart) return;
      var dx = e.clientX - dragStart.x;
      if (Math.abs(dx) > 3) state.timelineDragging = true;
      if (!state.videoInfo) return;
      var dur = state.videoInfo.duration;
      var visLen = dur / state.timelineZoom;
      var rect = canvas.getBoundingClientRect();
      var dtSec = -(dx / rect.width) * visLen;
      state.timelineOffset = clamp(dragStart.offset + dtSec, 0, dur - visLen);
      renderTimeline();
    });
    document.addEventListener("mouseup", function () {
      if (scrubbing) {
        scrubbing = false;
        if (scrubRaf) { cancelAnimationFrame(scrubRaf); scrubRaf = 0; }
        loadFrame(state.currentTimestamp);
      }
      if (dragStart) {
        setTimeout(function () { state.timelineDragging = false; }, 50);
        dragStart = null;
      }
    });

    var _ssTooltipRaf = 0;
    var _lastTimelineHit = null;
    canvas.addEventListener("mousemove", function (e) {
      if (scrubbing || dragStart) {
        hideSsTooltip();
        _lastTimelineHit = null;
        return;
      }
      if (_ssTooltipRaf) return;
      var cx = e.clientX;
      var cy = e.clientY;
      _ssTooltipRaf = requestAnimationFrame(function () {
        _ssTooltipRaf = 0;
        var hit = hitTestTimeline(cx, cy);
        if (hit) {
          _lastTimelineHit = hit;
          showSsTooltip(hit, cx, cy);
        } else if (_lastTimelineHit) {
          _lastTimelineHit = null;
          hideSsTooltip();
        }
      });
    });
    canvas.addEventListener("mouseleave", function () {
      _lastTimelineHit = null;
      hideSsTooltip();
    });

    qs("#zoomInBtn").addEventListener("click", function () {
      if (!state.videoInfo) return;
      state.timelineZoom = clamp(state.timelineZoom * 1.5, 1, 200);
      clampTimelineOffset();
      renderTimeline();
    });
    qs("#zoomOutBtn").addEventListener("click", function () {
      state.timelineZoom = clamp(state.timelineZoom / 1.5, 1, 200);
      if (state.timelineZoom <= 1) state.timelineOffset = 0;
      clampTimelineOffset();
      renderTimeline();
    });
    qs("#setInBtn").addEventListener("click", setInMark);
    qs("#setOutBtn").addEventListener("click", setOutMark);
    qs("#clearMarkersBtn").addEventListener("click", function () {
      state.inMarker = null;
      state.outMarker = null;
      _commitMarkers();
    });
    qs("#amplitudeGraphBtn").addEventListener("click", function () {
      state.amplitudeGraphEnabled = !state.amplitudeGraphEnabled;
      this.classList.toggle("active", state.amplitudeGraphEnabled);
      setStoredUIStateField("screenspace", "amplitudeGraphEnabled", state.amplitudeGraphEnabled);
      renderTimeline();
    });
  }

  function clampTimelineOffset() {
    if (!state.videoInfo) return;
    var dur = state.videoInfo.duration;
    var visLen = dur / state.timelineZoom;
    state.timelineOffset = clamp(state.timelineOffset, 0, Math.max(0, dur - visLen));
  }

  // Stale sizing stretches the ruler text, so this reruns on every ResizeObserver callback.
  function sizeTimelineCanvas() {
    var canvas = qs("#timelineCanvas");
    _cachedTimelineRect = null;
    var size = sizeCanvasToDisplay(canvas);
    if (!size.w) return; // page hidden — measure again when it comes back
    sizeCanvasToDisplay(qs("#playheadCanvas"));
    _timelineCss = { w: size.w / size.dpr, h: size.h / size.dpr, dpr: size.dpr };
    renderTimeline();
    renderPlayhead();
  }

  function timelineXToTime(event) {
    if (!state.videoInfo) return null;
    var canvas = qs("#timelineCanvas");
    var rect = getTimelineRect(canvas);
    var frac = (event.clientX - rect.left) / rect.width;
    frac = clamp(frac, 0, 1);
    var dur = state.videoInfo.duration;
    var visLen = dur / state.timelineZoom;
    return state.timelineOffset + frac * visLen;
  }

  // In/out markers, kept per participant in sessionStorage: TopNav tabs are full page loads.
  var MARKERS_STORAGE_KEY = "ss_markers";

  function _readStoredMarkers() {
    try {
      var raw = sessionStorage.getItem(MARKERS_STORAGE_KEY);
      var all = raw ? JSON.parse(raw) : null;
      return (all && typeof all === "object") ? all : {};
    } catch (_) { return {}; }
  }

  // Studies reuse participant IDs, so the video path is part of the key.
  function _markersKey(pid) {
    var p = state.participants.find(function (x) { return x.id === pid; });
    return pid + "|" + ((p && p.video_paths && p.video_paths[0]) || "");
  }

  function persistMarkers() {
    var pid = state.selectedParticipant;
    if (!pid) return;
    var all = _readStoredMarkers();
    var key = _markersKey(pid);
    if (state.inMarker === null && state.outMarker === null) delete all[key];
    else all[key] = { in: state.inMarker, out: state.outMarker };
    try {
      sessionStorage.setItem(MARKERS_STORAGE_KEY, JSON.stringify(all));
    } catch (_) { /* sessionStorage may be unavailable */ }
  }

  function _commitMarkers() {
    persistMarkers();
    updateMarkerInfo();
    renderTimeline();
  }

  // Load `pid`'s markers into state (nulls when it has none). Callers repaint.
  function restoreMarkers(pid) {
    var entry = pid ? _readStoredMarkers()[_markersKey(pid)] : null;
    var inTs = entry && typeof entry.in === "number" ? entry.in : null;
    var outTs = entry && typeof entry.out === "number" ? entry.out : null;
    state.inMarker = inTs;
    state.outMarker = outTs;
  }

  // Drop markers past the video end; a stale one reaches the scan as out-of-range seconds.
  function clampMarkersToDuration(duration) {
    if (!(duration > 0)) return;
    var changed = false;
    if (state.inMarker !== null && state.inMarker > duration) { state.inMarker = null; changed = true; }
    if (state.outMarker !== null && state.outMarker > duration) { state.outMarker = null; changed = true; }
    if (changed) {
      _commitMarkers();
    }
  }

  function setInMark() {
    state.inMarker = state.currentTimestamp;
    if (state.outMarker !== null && state.inMarker > state.outMarker) state.outMarker = null;
    _commitMarkers();
  }

  function setOutMark() {
    state.outMarker = state.currentTimestamp;
    if (state.inMarker !== null && state.outMarker < state.inMarker) state.inMarker = null;
    _commitMarkers();
  }

  function updateMarkerInfo() {
    var info = qs("#markerInfo");
    var clearBtn = qs("#clearMarkersBtn");
    if (state.inMarker === null && state.outMarker === null) {
      info.textContent = "";
      clearBtn.classList.add("hidden");
      return;
    }
    clearBtn.classList.remove("hidden");
    var parts = [];
    if (state.inMarker !== null) parts.push("In: " + formatTime(state.inMarker, { decimals: 1 }));
    if (state.outMarker !== null) parts.push("Out: " + formatTime(state.outMarker, { decimals: 1 }));
    info.textContent = parts.join("  ");
  }

  function renderTimeline() {
    return clipgenPerf.span("screenspace.renderTimeline", renderTimelineImpl);
  }

  function renderTimelineImpl() {
    var canvas = qs("#timelineCanvas");
    var ctx = canvas.getContext("2d");
    // Draw in CSS pixels: hit rects and boundary-flag offsets are DOM units.
    ctx.setTransform(_timelineCss.dpr, 0, 0, _timelineCss.dpr, 0, 0);
    var w = _timelineCss.w;
    var h = _timelineCss.h;
    var dur = state.videoInfo ? state.videoInfo.duration : 0;

    var tc = getThemeColors();

    ctx.clearRect(0, 0, w, h);

    // Background
    ctx.fillStyle = tc.surfaceAlt;
    ctx.fillRect(0, 0, w, h);

    if (dur <= 0) {
      ctx.fillStyle = tc.textDim;
      ctx.font = 12 * canvasTextScale() + "px -apple-system, sans-serif";
      ctx.textAlign = "center";
      ctx.fillText("No video loaded", w / 2, h / 2 + 4);
      ctx.textAlign = "start";
      return;
    }

    var visLen = dur / state.timelineZoom;
    var visStart = state.timelineOffset;
    var visEnd = visStart + visLen;

    function timeToX(t) {
      return ((t - visStart) / visLen) * w;
    }

    // Time ruler ticks
    drawTimelineRuler(ctx, {
      visStart: visStart,
      visEnd: visEnd,
      interval: niceTimeInterval(visLen, { maxTicks: 20 / canvasTextScale() }),
      timeToX: timeToX,
      colors: { border: tc.border, textDim: tc.textDim, fontMono: tc.fontMono },
      tickHeight: 8,
      labelY: 18,
      format: formatDuration,
    });

    // Scrim outside the in/out range; fg lightens in dark theme and darkens in light.
    if (state.inMarker !== null || state.outMarker !== null) {
      ctx.fillStyle = hexToRgba(tc.fg, 0.12);
      if (state.inMarker !== null) {
        var inX = timeToX(state.inMarker);
        ctx.fillRect(0, 0, Math.max(0, inX), h);
      }
      if (state.outMarker !== null) {
        var outX = timeToX(state.outMarker);
        ctx.fillRect(outX, 0, w - outX, h);
      }
      // Marker lines
      ctx.strokeStyle = tc.positive;
      ctx.lineWidth = 2;
      if (state.inMarker !== null) {
        var ix = timeToX(state.inMarker);
        ctx.beginPath(); ctx.moveTo(ix, 0); ctx.lineTo(ix, h); ctx.stroke();
      }
      if (state.outMarker !== null) {
        var ox = timeToX(state.outMarker);
        ctx.beginPath(); ctx.moveTo(ox, 0); ctx.lineTo(ox, h); ctx.stroke();
      }
    }

    // Optional amplitude band: event density per task type, drawn under the markers.
    var ampOn = state.amplitudeGraphEnabled;
    var AMP_BAND_H = 22;
    var AMP_BAND_GAP = 2;
    var rulerH = 24 * canvasTextScale();
    var resultY = ampOn ? rulerH + AMP_BAND_H + AMP_BAND_GAP : rulerH;
    var resultH = h - resultY - 6;
    var focused = SS.focusedTaskId();
    _timelineHitRects = [];

    if (ampOn) {
      var seriesByType = {};
      state.tasks.forEach(function (task) {
        var ampRes = _visibleResults(task);
        if (!ampRes) return;
        if (task.type === "timelapse") return;
        // Boundaries are orientation scaffolding, not events; they render as flags instead.
        if (task.type === "boundary") return;
        if (!seriesByType[task.type]) {
          seriesByType[task.type] = { key: task.type, color: taskTypeColor(task.type), timestamps: [] };
        }
        var dst = seriesByType[task.type].timestamps;
        var results = ampRes;
        for (var ri = 0; ri < results.length; ri++) {
          var r = results[ri];
          var ts = resultTime(r);
          if (ts !== undefined) dst.push(ts);
        }
      });
      var seriesList = Object.keys(seriesByType).map(function (k) { return seriesByType[k]; });
      var focusedTask = focused ? SS.findTask(focused) : null;
      var dimKey = focusedTask ? focusedTask.type : null;
      drawAmplitudeBands(ctx, {
        x: 0,
        y: rulerH,
        w: w,
        h: AMP_BAND_H,
        visStart: visStart,
        visEnd: visEnd,
        series: seriesList,
        binPx: 2,
        dimKey: dimKey,
      });
    }

    // Build excluded-timestamp lookup per task from cached events
    var excludedByTask = {};
    Object.keys(state.taskEvents).forEach(function (tid) {
      var exSet = {};
      (state.taskEvents[tid] || []).forEach(function (ev) {
        if (ev.excluded) exSet[ev.time_in.toFixed(2)] = true;
      });
      excludedByTask[tid] = exSet;
    });

    // Detectors take turns at up to three heights, so close shapes overlap less.
    var GLYPH_PX = 10;
    var glyphRows = Math.max(1, Math.floor(resultH / (GLYPH_PX + 1)));

    state.tasks.forEach(function (task) {
      var taskRes = _visibleResults(task);
      if (!taskRes) return;
      var color = taskTypeColor(task.type);
      var glyph = DETECTOR_GLYPHS[task.type];
      var glyphRow = _DETECTOR_TYPES.indexOf(task.type) % glyphRows;
      var glyphY = resultY + GLYPH_PX / 2 + 1 + glyphRow * (GLYPH_PX + 1);
      var lastGlyphX = -Infinity;
      var dimmed = focused && task.id !== focused;
      var taskExcluded = excludedByTask[task.id] || {};
      if ((task.type === "color" || task.type === "inactivity") && task.status === "completed") {
        // Completed color: merged spans
        taskRes.forEach(function (span) {
          var isExcluded = taskExcluded[span.start.toFixed(2)];
          ctx.fillStyle = hexToRgba(color, isExcluded ? 0.05 : (dimmed ? 0.10 : 0.35));
          var x1 = timeToX(span.start);
          var x2 = timeToX(span.end);
          var rw = Math.max(x2 - x1, 2);
          ctx.fillRect(x1, resultY, rw, resultH);
          // A span that starts off screen keeps its shape at the left edge.
          var glyphX = Math.max(x1, 0);
          if (x1 + rw > 0 && Math.abs(glyphX - lastGlyphX) >= GLYPH_PX) {
            ctx.fillStyle = isExcluded || dimmed ? hexToRgba(color, 0.3) : color;
            drawGlyph(ctx, glyph, glyphX + GLYPH_PX / 2 + 1, glyphY, GLYPH_PX);
            lastGlyphX = glyphX;
          }
          _timelineHitRects.push({ x1: x1, x2: x1 + rw, y: resultY, h: resultH, task: task, result: span });
        });
      } else if (task.type === "timelapse") {
        // No timeline markers for timelapse
      } else if (task.type === "boundary") {
        // Boundaries render as flags above the timeline (renderBoundaryFlags), not ticks.
      } else {
        // Point markers (change, similarity, text, numbers, template, flow, scene, running color)
        ctx.lineWidth = 1.5;
        var results = taskRes;
        results.forEach(function (r) {
          var ts = resultTime(r);
          if (ts === undefined) return;
          var isExcluded = taskExcluded[ts.toFixed(2)];
          var sceneDimmed = task.type === "scene" && state.hoveredResultSceneName !== null
            && r.scene_name !== state.hoveredResultSceneName;
          if (isExcluded) {
            ctx.strokeStyle = hexToRgba(color, 0.15);
            ctx.setLineDash([3, 3]);
          } else if (dimmed || sceneDimmed) {
            ctx.strokeStyle = hexToRgba(color, 0.15);
            ctx.setLineDash([]);
          } else {
            ctx.strokeStyle = color;
            ctx.setLineDash([]);
          }
          var x = timeToX(ts);
          ctx.beginPath();
          ctx.moveTo(x, resultY);
          ctx.lineTo(x, resultY + resultH);
          ctx.stroke();
          ctx.setLineDash([]);
          // Crowded results share one shape, drawn on a visible one.
          if (x >= 0 && Math.abs(x - lastGlyphX) >= GLYPH_PX) {
            ctx.fillStyle = ctx.strokeStyle;
            drawGlyph(ctx, glyph, x, glyphY, GLYPH_PX);
            lastGlyphX = x;
          }
          _timelineHitRects.push({ x1: x - 3, x2: x + 3, y: resultY, h: resultH, task: task, result: r });
        });
      }
    });

    drawPins(ctx, timeToX, w, resultY, resultH);
    renderBoundaryFlags(visStart, visLen, w, excludedByTask, focused);
    renderTimelineLegend();
    renderPlayhead();
  }

  // Pins sit above the results as plus or minus discs; hovering adds a line.
  function drawPins(ctx, timeToX, w, resultY, resultH) {
    if (!state.pins || !state.pins.length) return;
    var bodyStyle = getComputedStyle(document.body);
    var pinColors = {
      positive: bodyStyle.getPropertyValue("--color-pin-positive").trim() || "#4ade80",
      negative: bodyStyle.getPropertyValue("--color-pin-negative").trim() || "#ef4444",
    };
    var signColor = bodyStyle.getPropertyValue("--on-severity").trim();
    var PIN_R = 5.5;
    var pinY = resultY - PIN_R - 1;
    state.pins.forEach(function (pin) {
      var px = timeToX(pin.timestamp);
      if (px < 0 || px > w) return;
      var color = pinColors[pin.polarity] || "#888";
      var hovered = state.hoveredPinId === pin.id;
      ctx.fillStyle = color;
      ctx.beginPath();
      ctx.arc(px, pinY, PIN_R, 0, 2 * Math.PI);
      ctx.fill();
      ctx.fillStyle = signColor;
      ctx.fillRect(px - 3.5, pinY - 0.75, 7, 1.5);
      if (pin.polarity === "positive") ctx.fillRect(px - 0.75, pinY - 3.5, 1.5, 7);
      if (hovered) {
        ctx.strokeStyle = color;
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(px, pinY + PIN_R);
        ctx.lineTo(px, resultY + resultH);
        ctx.stroke();
      }
    });
  }

  // Stacked per-series bands normalized to their own peaks; dimKey paints last; colors are #rrggbb.
  function drawAmplitudeBands(ctx, opts) {
    var x = opts.x, y = opts.y, w = opts.w, h = opts.h;
    var visStart = opts.visStart, visEnd = opts.visEnd;
    var series = opts.series || [];
    var binPx = opts.binPx || 2;
    var dimKey = opts.dimKey;

    if (w <= 0 || h <= 0 || series.length === 0) return;
    var visLen = visEnd - visStart;
    if (!(visLen > 0)) return;

    var numBins = Math.max(1, Math.ceil(w / binPx));
    var binSec = visLen / numBins;

    // Bin each series and remember its own max
    var binned = [];
    for (var s = 0; s < series.length; s++) {
      var ts = series[s].timestamps || [];
      var bins = new Array(numBins);
      for (var b = 0; b < numBins; b++) bins[b] = 0;
      var maxCount = 0;
      for (var i = 0; i < ts.length; i++) {
        var t = ts[i];
        if (t < visStart || t >= visEnd) continue;
        var idx = Math.floor((t - visStart) / binSec);
        if (idx < 0) idx = 0;
        else if (idx >= numBins) idx = numBins - 1;
        var c = bins[idx] + 1;
        bins[idx] = c;
        if (c > maxCount) maxCount = c;
      }
      binned.push({ key: series[s].key, color: series[s].color, bins: bins, max: maxCount });
    }

    // Order: dimmed series first, focused series last (paints on top)
    var order = [];
    for (var k = 0; k < binned.length; k++) {
      if (dimKey && binned[k].key !== dimKey) order.push(k);
    }
    for (var k2 = 0; k2 < binned.length; k2++) {
      if (!dimKey || binned[k2].key === dimKey) order.push(k2);
    }

    var baselineY = y + h;
    for (var oi = 0; oi < order.length; oi++) {
      var ser = binned[order[oi]];
      if (ser.max <= 0) continue;
      var dimmed = dimKey && ser.key !== dimKey;
      var fillAlpha = dimmed ? 0.05 : 0.18;
      var strokeAlpha = dimmed ? 0.25 : 1.0;

      // Build the area path along bin tops
      ctx.beginPath();
      ctx.moveTo(x, baselineY);
      for (var bi = 0; bi < numBins; bi++) {
        var norm = ser.bins[bi] / ser.max;
        var py = baselineY - norm * h;
        var px = x + bi * binPx;
        ctx.lineTo(px, py);
        ctx.lineTo(px + binPx, py);
      }
      ctx.lineTo(x + numBins * binPx, baselineY);
      ctx.closePath();
      ctx.fillStyle = hexToRgba(ser.color, fillAlpha);
      ctx.fill();

      ctx.beginPath();
      var started = false;
      for (var bi2 = 0; bi2 < numBins; bi2++) {
        var n2 = ser.bins[bi2] / ser.max;
        var py2 = baselineY - n2 * h;
        var px2 = x + bi2 * binPx;
        if (!started) { ctx.moveTo(px2, py2); started = true; }
        else ctx.lineTo(px2, py2);
        ctx.lineTo(px2 + binPx, py2);
      }
      ctx.lineWidth = 1.5;
      ctx.strokeStyle = strokeAlpha === 1.0 ? ser.color : hexToRgba(ser.color, strokeAlpha);
      ctx.stroke();
    }
  }

  // Boundary flags in #boundaryFlagRail, above the result band; rebuilt on every pan/zoom/resize/focus.
  function renderBoundaryFlags(visStart, visLen, w, excludedByTask, focused) {
    var rail = qs("#boundaryFlagRail");
    if (!rail) return;
    rail.innerHTML = "";
    if (visLen <= 0) return;
    var color = taskTypeColor("boundary");
    var frag = document.createDocumentFragment();
    state.tasks.forEach(function (task) {
      if (task.type !== "boundary") return;
      var bRes = _visibleResults(task);
      if (!bRes) return;
      var dimmed = focused && task.id !== focused;
      var taskExcluded = excludedByTask[task.id] || {};
      bRes.forEach(function (r) {
        var ts = resultTime(r);
        if (ts === undefined) return;
        var x = ((ts - visStart) / visLen) * w;
        if (x < 0 || x > w) return;
        var flag = el("span", "boundary-flag");
        if (taskExcluded[ts.toFixed(2)]) flag.classList.add("excluded");
        else if (dimmed) flag.classList.add("dimmed");
        flag.style.left = x + "px";
        flag.style.color = color;
        flag.appendChild(el("span", "boundary-flag-icon"));
        // The rail is pointer-events:none, so each flag owns its listeners and mouseleave fires reliably.
        wireBoundaryFlag(flag, task, r, ts);
        frag.appendChild(flag);
      });
    });
    rail.appendChild(frag);
  }

  function wireBoundaryFlag(flag, task, r, ts) {
    function enter(e) {
      showSsTooltip({ task: task, result: r }, e.clientX, e.clientY);
      if (state.hoveredBoundaryTs !== ts) {
        state.hoveredBoundaryTs = ts;
        renderPlayhead();
      }
    }
    flag.addEventListener("mouseenter", enter);
    flag.addEventListener("mousemove", enter);
    flag.addEventListener("mouseleave", function () {
      hideSsTooltip();
      if (state.hoveredBoundaryTs !== null) {
        state.hoveredBoundaryTs = null;
        renderPlayhead();
      }
    });
    flag.addEventListener("click", function () {
      state.resultOverlay = null;
      loadFrame(ts);
    });
  }

  function renderPlayhead() {
    // Comment markers follow zoom, pan and the frame time (collab only).
    if (window.ClipgenCommentMarks) window.ClipgenCommentMarks.paint();
    var canvas = qs("#playheadCanvas");
    if (!_timelineCss.w || !_timelineCss.h) return;
    var ctx = canvas.getContext("2d");
    ctx.setTransform(_timelineCss.dpr, 0, 0, _timelineCss.dpr, 0, 0);
    var w = _timelineCss.w;
    var h = _timelineCss.h;
    var dur = state.videoInfo ? state.videoInfo.duration : 0;
    ctx.clearRect(0, 0, w, h);
    if (dur <= 0) return;
    var visLen = dur / state.timelineZoom;
    var visStart = state.timelineOffset;

    // Hairline under the hovered boundary flag, drawn here so hovering never rebuilds the flag rail.
    if (state.hoveredBoundaryTs !== null && state.hoveredBoundaryTs !== undefined) {
      var hbx = ((state.hoveredBoundaryTs - visStart) / visLen) * w;
      if (hbx >= 0 && hbx <= w) {
        ctx.strokeStyle = hexToRgba(taskTypeColor("boundary"), 0.4);
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(hbx, 0);
        ctx.lineTo(hbx, h);
        ctx.stroke();
      }
    }

    var px = ((state.currentTimestamp - visStart) / visLen) * w;
    var tc = getThemeColors();
    ctx.strokeStyle = tc.accent;
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(px, 0);
    ctx.lineTo(px, h);
    ctx.stroke();
    ctx.fillStyle = tc.accent;
    ctx.beginPath();
    ctx.moveTo(px - 5, 0);
    ctx.lineTo(px + 5, 0);
    ctx.lineTo(px, 6);
    ctx.closePath();
    ctx.fill();
  }

  function hitTestTimeline(clientX, clientY) {
    var canvas = qs("#timelineCanvas");
    var rect = getTimelineRect(canvas);
    var mx = clientX - rect.left;
    var my = clientY - rect.top;
    for (var i = _timelineHitRects.length - 1; i >= 0; i--) {
      var hr = _timelineHitRects[i];
      if (mx >= hr.x1 && mx <= hr.x2 && my >= hr.y && my <= hr.y + hr.h) {
        return hr;
      }
    }
    return null;
  }

  function showSsTooltip(hit, clientX, clientY) {
    var tip = qs("#ssTooltip");
    if (!tip) return;
    var color = taskTypeColor(hit.task.type);
    tip.innerHTML = "";

    var header = el("div", "ss-tooltip-header");
    var icon = buildTypeIcon(hit.task.type);
    if (icon) {
      var tile = el("span", "cg-tile");
      tile.style.color = color;
      tile.appendChild(icon);
      header.appendChild(tile);
    }
    var label = (hit.task.parameters || {}).event_label || hit.task.name || toolLabel(hit.task.type);
    var titles = el("div", "ss-tooltip-titles");
    titles.appendChild(el("strong", "", label));
    header.appendChild(titles);
    tip.appendChild(header);

    var r = hit.result;
    var timeStr;
    if (r.start !== undefined && r.end !== undefined) {
      timeStr = formatTime(r.start, { decimals: 1 }) + " \u2013 " + formatTime(r.end, { decimals: 1 });
    } else {
      var ts = resultTime(r);
      timeStr = formatTime(ts, { decimals: 1 });
    }
    titles.appendChild(el("span", "ss-tooltip-time", timeStr));

    var details = el("div", "ss-tooltip-details");
    details.appendChild(el("span", "", hit.task.participant + " \u00b7 " + (hit.task.region || "")));
    if (hit.task.type === "inactivity" && r.duration !== undefined) {
      details.appendChild(el("span", "", "Duration: " + r.duration.toFixed(1) + "s"));
      if (r.avg_distance !== undefined) details.appendChild(el("span", "", "Avg distance: " + r.avg_distance));
    } else if (hit.task.type === "color" && r.duration !== undefined) {
      details.appendChild(el("span", "", "Duration: " + r.duration.toFixed(1) + "s"));
    } else if (hit.task.type === "change" && r.magnitude !== undefined) {
      details.appendChild(el("span", "", "Magnitude: " + (r.magnitude * 100).toFixed(1) + "%"));
    } else if (hit.task.type === "similarity" && r.score !== undefined) {
      details.appendChild(el("span", "", "Score: " + (r.score * 100).toFixed(1) + "%"));
    } else if (hit.task.type === "text" && r.text_found) {
      details.appendChild(el("span", "", "Found: " + r.text_found));
      if (r.confidence !== undefined) details.appendChild(el("span", "", "Confidence: " + (r.confidence * 100).toFixed(0) + "%"));
    } else if (hit.task.type === "numbers" && r.number_found !== undefined) {
      details.appendChild(el("span", "", "Found: " + r.number_found));
      if (r.confidence !== undefined) details.appendChild(el("span", "", "Confidence: " + (r.confidence * 100).toFixed(0) + "%"));
    } else if ((hit.task.type === "template" || hit.task.type === "shape") && r.best_score !== undefined) {
      details.appendChild(el("span", "", "Score: " + (r.best_score * 100).toFixed(1) + "%"));
      if (r.match_count !== undefined) details.appendChild(el("span", "", "Matches: " + r.match_count));
    } else if (hit.task.type === "flow" && r.magnitude !== undefined) {
      details.appendChild(el("span", "", "Magnitude: " + r.magnitude.toFixed(2)));
      if (r.angle !== undefined) details.appendChild(el("span", "", "Direction: " + r.angle.toFixed(0) + "\u00b0"));
    } else if (hit.task.type === "scene" && r.scene_name) {
      details.appendChild(el("span", "", "Scene: " + r.scene_name));
      if (r.score !== undefined) details.appendChild(el("span", "", "Score: " + (r.score * 100).toFixed(1) + "%"));
    } else if (hit.task.type === "boundary") {
      if (r.scene_label) details.appendChild(el("span", "", "Enters: " + r.scene_label));
      if (r.distance !== undefined) details.appendChild(el("span", "", "Distance: " + r.distance));
    } else if (hit.task.type === "attention") {
      if (r.shift_distance !== undefined) details.appendChild(el("span", "", "Shift: \u0394" + r.shift_distance.toFixed(2)));
      if (r.to_x !== undefined && r.to_y !== undefined) {
        details.appendChild(el("span", "", "Focus: " + Math.round(r.to_x * 100) + "%, " + Math.round(r.to_y * 100) + "%"));
      }
    }
    tip.appendChild(details);

    tip.classList.remove("hidden");
    positionTooltipAtCursor(tip, clientX, clientY);
  }

  function hideSsTooltip() {
    var tip = qs("#ssTooltip");
    if (tip) tip.classList.add("hidden");
  }


  function renderTimelineLegend() {
    var container = qs("#timelineLegend");
    container.innerHTML = "";
    var hasTypes = {};
    state.tasks.forEach(function (t) {
      if ((t.status === "completed" || t.status === "running") && t.result_count) hasTypes[t.type] = true;
    });
    var types = Object.keys(hasTypes);
    if (types.length === 0) return;
    var focused = SS.focusedTaskId();
    var focusedType = focused ? (SS.findTask(focused) || {}).type : null;
    types.forEach(function (type) {
      var item = el("span", "legend-item");
      var dot = el("span", "legend-dot");
      dot.style.background = taskTypeColor(type);
      dot.style.clipPath = glyphClipPath(DETECTOR_GLYPHS[type]);
      item.appendChild(dot);
      item.appendChild(document.createTextNode(type));
      if (focusedType && type !== focusedType) {
        item.style.opacity = "0.3";
      }
      container.appendChild(item);
    });
  }


  SS.initTimeline = initTimeline;
  SS.renderTimeline = renderTimeline;
  SS.renderPlayhead = renderPlayhead;
  SS.updateMarkerInfo = updateMarkerInfo;
  SS.setInMark = setInMark;
  SS.setOutMark = setOutMark;
  SS.restoreMarkers = restoreMarkers;
  SS.persistMarkers = persistMarkers;
  SS.clampMarkersToDuration = clampMarkersToDuration;
})();
