/* clipgen Screenspace — readout satellite.
 *
 * Owns the Model view's per-frame readout: what the active tool measured on the
 * current frame (every OCR line, the mean color) and whether it matched. It
 * posts the Run path's parameters to api/readout, which scores the frame the
 * way a scan would, so the numbers shown are the numbers a scan acts on.
 *
 * Reads the hub's shared `state` and the model-view satellite's region helpers
 * through window.ClipgenScreenspace (SS). The parameter gatherers live in
 * screenspace-run.js, which loads last, so they are reached late-bound.
 *
 * Load order: after screenspace-model-view.js, whose helpers it destructures.
 */

(function () {
  "use strict";

  var SS = window.ClipgenScreenspace;
  var state = SS.state;
  var _focusStep = SS._focusStep,
    _normalizedRegionString = SS._normalizedRegionString,
    _regionMaskString = SS._regionMaskString,
    _previewRegionRef = SS._previewRegionRef,
    regionRefPayload = SS.regionRefPayload;

  var _readoutGen = 0;
  var _readoutTimer = 0;

  var OPERATOR_SIGNS = { eq: "=", gt: ">", lt: "<", gte: "≥", lte: "≤" };

  function _fixed(value, digits) {
    return value == null ? "–" : Number(value).toFixed(digits);
  }

  // One grid cell; `tone` dims or stresses a whole row.
  function _cell(grid, text, cls, tone) {
    grid.appendChild(el("span", "mv-cell" + (cls ? " " + cls : "") + (tone ? " " + tone : ""), text));
  }

  function _grid(kind, headers) {
    var grid = el("div", "mv-readout-grid mv-readout-grid--" + kind);
    if (!headers.join("")) return grid;
    headers.forEach(function (label, i) {
      _cell(grid, label, "mv-cell-head" + (i > 0 && label ? " mv-cell-num" : ""));
    });
    return grid;
  }

  function _rowTone(row, counted) {
    if (row.best) return "is-best";
    return counted ? "" : "is-out";
  }

  // The scorer's pick first, then the lines that counted, then the rest.
  function _byRelevance(rows, counted, rank) {
    return rows.slice().sort(function (a, b) {
      if (a.best !== b.best) return a.best ? -1 : 1;
      if (counted(a) !== counted(b)) return counted(a) ? -1 : 1;
      return rank(b) - rank(a);
    });
  }

  function _textStatus(row, params) {
    if (row.state === "match") return ["✓ match", "is-ok"];
    if (row.state === "fuzzy") return ["under " + _fixed(params.fuzzy_threshold, 2), ""];
    if (row.state === "confidence") return ["low OCR conf", ""];
    return ["", ""];
  }

  function renderText(facts, params) {
    var searched = !!(params.search_string || "").trim();
    var grid = _grid(searched ? "ocr" : "pairs", searched ? ["Read", "OCR conf", "Fuzzy", ""] : ["Read", "OCR conf"]);
    var counted = function (row) { return row.state === "match" || row.state === "fuzzy" || row.state === "unsearched"; };
    _byRelevance(facts.readings || [], counted, function (row) { return row.ratio || 0; }).forEach(function (row) {
      var tone = _rowTone(row, counted(row));
      _cell(grid, row.text, "mv-cell-text", tone);
      _cell(grid, _fixed(row.confidence, 2), "mv-cell-num", tone);
      if (!searched) return;
      var status = _textStatus(row, params);
      _cell(grid, _fixed(row.ratio, 2), "mv-cell-num", tone);
      _cell(grid, status[0], "mv-cell-status", status[1] || tone);
    });
    return grid;
  }

  function _conditionText(params) {
    if (params.operator === "range") return "outside " + params.range_min + "–" + params.range_max;
    return "not " + (OPERATOR_SIGNS[params.operator] || params.operator) + " " + params.target_value;
  }

  function _numberStatus(row, params) {
    if (row.state === "counts") return ["✓ counts", "is-ok"];
    if (row.state === "operator") return [_conditionText(params), ""];
    if (row.state === "integer") return ["not whole", ""];
    if (row.state === "confidence") return ["low OCR conf", ""];
    return ["no number", ""];
  }

  function renderNumbers(facts, params) {
    var grid = _grid("ocr", ["Read", "Value", "OCR conf", ""]);
    var counted = function (row) { return row.state === "counts"; };
    _byRelevance(facts.readings || [], counted, function (row) { return row.confidence || 0; }).forEach(function (row) {
      var tone = _rowTone(row, counted(row));
      var status = _numberStatus(row, params);
      _cell(grid, row.text, "mv-cell-text", tone);
      _cell(grid, row.value == null ? "–" : String(row.value), "mv-cell-num", tone);
      _cell(grid, _fixed(row.confidence, 2), "mv-cell-num", tone);
      _cell(grid, status[0], "mv-cell-status", status[1] || tone);
    });
    return grid;
  }

  function _renderColorAverage(facts) {
    var grid = _grid("color", ["", "Mean", "Target", "Δ", "Tolerance", ""]);
    [["Hue", "h"], ["Saturation", "s"], ["Value", "v"]].forEach(function (channel) {
      var key = channel[1];
      var over = facts.distance[key] > facts.tolerance[key];
      _cell(grid, channel[0], "mv-cell-text");
      _cell(grid, _fixed(facts.mean[key], 0), "mv-cell-num");
      _cell(grid, _fixed(facts.target[key], 0), "mv-cell-num");
      _cell(grid, _fixed(facts.distance[key], 0), "mv-cell-num");
      _cell(grid, _fixed(facts.tolerance[key], 0), "mv-cell-num");
      _cell(grid, over ? "over" : "✓ within", "mv-cell-status", over ? "is-bad" : "is-ok");
    });
    return grid;
  }

  function _renderColorPresence(facts) {
    var grid = _grid("pairs", ["", ""]);
    var px = Number(facts.matched_px).toLocaleString() + " of " + Number(facts.region_px).toLocaleString() + " px";
    _cell(grid, "Matching", "mv-cell-text");
    _cell(grid, _fixed(facts.coverage * 100, 1) + "% · " + px, "mv-cell-num");
    _cell(grid, "Min area", "mv-cell-text", "is-out");
    _cell(grid, facts.min_coverage > 0 ? _fixed(facts.min_coverage * 100, 1) + "%" : "any", "mv-cell-num", "is-out");
    return grid;
  }

  function renderColor(facts) {
    return facts.mode === "presence" ? _renderColorPresence(facts) : _renderColorAverage(facts);
  }

  // Tools with a readout table; `ai` marks the ones the AI switch blocks.
  var READOUT = {
    text: { render: renderText, ai: true },
    numbers: { render: renderNumbers, ai: true },
    color: { render: renderColor },
  };

  function _showNote(box, text, loading) {
    box.innerHTML = "";
    box.appendChild(el("div", "mv-readout-note" + (loading ? " cg-shimmer" : ""), text));
    box.classList.remove("hidden");
  }

  function clearReadout() {
    _readoutGen += 1;
    var box = qs("#modelViewReadout");
    if (!box) return;
    box.innerHTML = "";
    box.classList.add("hidden");
  }

  function _renderReadout(box, spec, readout, params) {
    box.innerHTML = "";
    if (readout.status === "ok") {
      var head = el("div", "mv-readout-head");
      head.appendChild(el("span", "cal-chip" + (readout.passed ? " cal-chip--pass" : ""),
        readout.passed ? "✓ Match" : "No match"));
      box.appendChild(head);
    }
    if (readout.facts) box.appendChild(spec.render(readout.facts, params));
    box.classList.toggle("hidden", !box.firstChild);
  }

  // The active tool as a plain tool: a multitool's focused step stands in for it.
  function _readoutTarget() {
    if (state.activeWorkflow !== "multitool") {
      return { tool: state.activeWorkflow, stepIdx: -1 };
    }
    var focus = _focusStep();
    return focus && focus.step.type ? { tool: focus.step.type, stepIdx: focus.idx } : null;
  }

  function _readoutBody(target, params) {
    var body = { tool: target.tool, parameters: params, rect: _normalizedRegionString() };
    var mask = _regionMaskString();
    if (mask) body.mask = mask;
    var ref = _previewRegionRef();
    if (ref) {
      body.region = ref.name;
      body.region_ref = regionRefPayload(ref);
    }
    return body;
  }

  function _doRefreshReadout() {
    var box = qs("#modelViewReadout");
    var target = state.selectedParticipant ? _readoutTarget() : null;
    var spec = target ? READOUT[target.tool] : null;
    if (!box || !spec) { clearReadout(); return; }
    if (spec.ai && clipgenAiOff("ai")) {
      _readoutGen += 1;
      _showNote(box, CLIPGEN_CONFIG.aiOffMessages.ai);
      return;
    }
    var opts = { silent: true, partial: true };
    var params = target.stepIdx >= 0
      ? SS.gatherMultitoolStepParams(target.tool, target.stepIdx, opts)
      : SS.gatherWorkflowParams(target.tool, opts);
    if (params === null) { clearReadout(); return; }
    var gen = ++_readoutGen;
    var pid = state.selectedParticipant;
    // Cold OCR takes seconds; later reads keep the old table until the new one lands.
    if (spec.ai && !state.calibrationOcrWarmed) _showNote(box, "Preparing OCR… (first run only)", true);
    var ts = Number(state.currentTimestamp || 0).toFixed(3);
    apiPost("api/readout/" + encodeURIComponent(pid) + "/" + ts, _readoutBody(target, params))
      .then(function (data) {
        if (gen !== _readoutGen || pid !== state.selectedParticipant) return;
        if (!data || !data.ok || !data.readout) { clearReadout(); return; }
        if (spec.ai) state.calibrationOcrWarmed = true;
        _renderReadout(box, spec, data.readout, params);
      })
      .catch(function () {
        if (gen === _readoutGen) clearReadout();
      });
  }

  // Follows the preview's triggers; the table only shows on the Preview tab.
  function refreshReadout(opts) {
    if (_readoutTimer) { clearTimeout(_readoutTimer); _readoutTimer = 0; }
    if (state.rightPaneTab !== "preview") return;
    if (opts && opts.debounce) {
      _readoutTimer = setTimeout(_doRefreshReadout, 150);
    } else {
      _doRefreshReadout();
    }
  }

  // ---- Published to the hub and the model-view satellite ----
  SS.refreshReadout = refreshReadout;
  SS.clearReadout = clearReadout;
})();
