/* clipgen Screenspace — readout satellite.
 *
 * Owns the Model view's per-frame readout: what the active tool measured on the
 * current frame (every OCR line, the mean color) and whether it matched. It
 * posts the Run path's parameters to api/readout, which scores the frame the
 * way a scan would, so the numbers shown are the numbers a scan acts on.
 *
 * The same score feeds the calibration strip's current-frame marker
 * (state.readoutLive), and readoutPairs words both the table and the pin tooltips.
 * "Boxes on frame" draws each OCR line or match where it sits, as DOM boxes in
 * #readoutBoxes over the frame (percent-positioned, so they track any resize).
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

  // A 0–1 score as a whole percent: 0.834 → "83%".
  function _pct(value) {
    return value == null ? "–" : Math.round(Number(value) * 100) + "%";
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
    if (row.state === "fuzzy") return ["under " + _pct(params.fuzzy_threshold), ""];
    if (row.state === "confidence") return ["low confidence", ""];
    return ["", ""];
  }

  function renderText(readout, params) {
    var facts = readout.facts || {};
    var searched = !!(params.search_string || "").trim();
    var grid = _grid(searched ? "ocr" : "pairs", searched ? ["Read", "Confidence", "Match", ""] : ["Read", "Confidence"]);
    var counted = function (row) { return row.state === "match" || row.state === "fuzzy" || row.state === "unsearched"; };
    _byRelevance(facts.readings || [], counted, function (row) { return row.ratio || 0; }).forEach(function (row) {
      var tone = _rowTone(row, counted(row));
      _cell(grid, row.text, "mv-cell-text", tone);
      _cell(grid, _pct(row.confidence), "mv-cell-num", tone);
      if (!searched) return;
      var status = _textStatus(row, params);
      _cell(grid, _pct(row.ratio), "mv-cell-num", tone);
      _cell(grid, status[0], "mv-cell-status", status[1] || tone);
    });
    return grid;
  }

  function _conditionText(params) {
    if (params.operator === "range") return "outside " + params.range_min + "–" + params.range_max;
    return "not " + (OPERATOR_SIGNS[params.operator] || params.operator) + " " + params.target_value;
  }

  // No target typed yet: readings show without a verdict.
  function _hasTarget(params) {
    return params.operator === "range" || params.target_value != null;
  }

  function _numberStatus(row, params) {
    if (!_hasTarget(params) && (row.state === "counts" || row.state === "operator")) return ["", ""];
    if (row.state === "counts") return ["✓ counts", "is-ok"];
    if (row.state === "operator") return [_conditionText(params), ""];
    if (row.state === "integer") return ["not whole", ""];
    if (row.state === "confidence") return ["low confidence", ""];
    return ["no number", ""];
  }

  function renderNumbers(readout, params) {
    var facts = readout.facts || {};
    var grid = _grid("ocr", ["Read", "Value", "Confidence", ""]);
    var counted = function (row) { return row.state === "counts"; };
    _byRelevance(facts.readings || [], counted, function (row) { return row.confidence || 0; }).forEach(function (row) {
      var tone = _rowTone(row, counted(row));
      var status = _numberStatus(row, params);
      _cell(grid, row.text, "mv-cell-text", tone);
      _cell(grid, row.value == null ? "–" : String(row.value), "mv-cell-num", tone);
      _cell(grid, _pct(row.confidence), "mv-cell-num", tone);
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

  function renderColor(readout) {
    var facts = readout.facts || {};
    return facts.mode === "presence" ? _renderColorPresence(facts) : _renderColorAverage(facts);
  }

  // What one scored frame measured, as [label, value]; pin tooltips share it.
  function readoutPairs(tool, sc, scoreScale) {
    var d = sc.detail || {};
    var s = Number(sc.score);
    var pairs;
    if (tool === "color") {
      return scoreScale && scoreScale !== 1 ? [["Coverage", _fixed(s * scoreScale, 1) + "%"]] : [["Score", _fixed(s, 3)]];
    }
    if (tool === "text") {
      pairs = [["Text match", _fixed(s * 100, 1) + "%"]];
      if (d.text_found) pairs.push(["Read", "“" + d.text_found + "”"]);
    } else if (tool === "numbers") {
      pairs = [["Confidence", _fixed(s * 100, 1) + "%"]];
      if (d.number_found != null) pairs.push(["Read", String(d.number_found)]);
    } else if (tool === "scene") {
      pairs = [["Similarity", _fixed(s * 100, 1) + "%"]];
      if (d.scene_name) pairs.push(["Scene", d.scene_name]);
    } else if (tool === "flow") {
      pairs = [["Movement", _fixed(s, 2)]];
      if (d.angle != null) pairs.push(["Direction", Math.round(d.angle) + "°"]);
    } else if (tool === "template" || tool === "shape") {
      pairs = [["Best match", _fixed(s * 100, 1) + "%"], ["Matches", String(d.match_count || 0)]];
    } else if (tool === "inactivity") {
      pairs = [["Distance", String(Math.round(s))]];
    } else if (tool === "change") {
      pairs = [["Changed", _fixed(s * 100, 1) + "%"]];
    } else if (tool === "similarity") {
      pairs = [["Similarity", _fixed(s * 100, 1) + "%"]];
    } else {
      pairs = [["Score", _fixed(s, 3)]];
    }
    return pairs;
  }

  function renderPairs(readout, params, tool) {
    var grid = _grid("pairs", ["", ""]);
    var facts = readout.facts || {};
    readoutPairs(tool, readout, 1).forEach(function (pair, i) {
      var value = pair[1];
      if (i === 0 && facts.region_px) {
        value += " · " + Number(facts.changed_px).toLocaleString() + " of " + Number(facts.region_px).toLocaleString() + " px";
      }
      _cell(grid, pair[0], "mv-cell-text", "is-out");
      _cell(grid, value, "mv-cell-num");
    });
    return grid;
  }

  function renderScene(readout) {
    var grid = _grid("pairs", ["Scene", "Similarity"]);
    var best = (readout.detail || {}).scene_name;
    var scenes = ((readout.facts || {}).scenes || []).slice().sort(function (a, b) { return b.score - a.score; });
    scenes.forEach(function (scene) {
      var tone = scene.name === best ? "is-best" : "";
      _cell(grid, scene.name, "mv-cell-text", tone);
      _cell(grid, _pct(scene.score), "mv-cell-num", tone);
    });
    return grid;
  }

  // Tools with a readout; `ai` marks the ones the AI switch blocks.
  var READOUT = {
    text: { render: renderText, ai: true },
    numbers: { render: renderNumbers, ai: true },
    color: { render: renderColor },
    scene: { render: renderScene },
    change: { render: renderPairs },
    similarity: { render: renderPairs },
    template: { render: renderPairs },
    shape: { render: renderPairs },
    flow: { render: renderPairs },
    inactivity: { render: renderPairs },
  };

  // Verdict chips sit in the card's head row, beside the overlay toggle.
  function _setVerdict(chips) {
    var head = qs("#modelViewVerdict");
    if (!head) return;
    head.innerHTML = "";
    chips.forEach(function (chip) { head.appendChild(chip); });
  }

  function _showNote(box, text, loading) {
    _setVerdict([]);
    _setBoxes([], null);
    box.innerHTML = "";
    box.appendChild(el("div", "mv-readout-note" + (loading ? " cg-shimmer" : ""), text));
    box.classList.remove("hidden");
  }

  // ---- Boxes on the frame: where each reading or match sits ----

  var BOX_TOOLS = { text: true, numbers: true, template: true, shape: true };

  function _textBox(row) {
    var searched = row.state !== "unsearched";
    var tag = row.state === "confidence" ? "low confidence" : _pct(searched ? row.ratio : row.confidence);
    return { box: row.box, hit: row.state === "match", tag: tag, side: true };
  }

  // One line can hold several numbers; they share its box and its tag.
  function _numberBoxes(rows, params) {
    var byBox = {};
    var specs = [];
    rows.forEach(function (row) {
      var status = _numberStatus(row, params);
      var hit = row.state === "counts" && _hasTarget(params);
      var value = row.value == null ? "" : String(row.value) + " · ";
      var tag = hit ? value + _pct(row.confidence) : value + status[0];
      var key = row.box.join(",");
      if (byBox[key]) {
        byBox[key].tag += ", " + tag;
        byBox[key].hit = byBox[key].hit || hit;
        return;
      }
      byBox[key] = { box: row.box, hit: hit, tag: tag, side: true };
      specs.push(byBox[key]);
    });
    return specs;
  }

  function _boxSpecs(tool, readout, params) {
    var facts = readout.facts || {};
    if (tool === "numbers") return _numberBoxes(facts.readings || [], params);
    if (tool === "text") {
      return (facts.readings || []).map(function (row) { return _textBox(row); });
    }
    return (facts.boxes || []).map(function (match) {
      return { box: match.box, hit: match.hit, tag: _pct(match.score), side: false };
    });
  }

  function renderBoxes() {
    var layer = qs("#readoutBoxes");
    if (!layer) return;
    layer.innerHTML = "";
    if (!state.boxesEnabled) return;
    (state.readoutBoxes || []).forEach(function (spec) {
      var box = el("div", "ro-box" + (spec.hit ? " is-hit" : "") + (spec.side ? " ro-box--side" : ""));
      box.style.left = spec.box[0] * 100 + "%";
      box.style.top = spec.box[1] * 100 + "%";
      box.style.width = (spec.box[2] - spec.box[0]) * 100 + "%";
      box.style.height = (spec.box[3] - spec.box[1]) * 100 + "%";
      box.appendChild(el("span", "ro-tag", spec.tag));
      layer.appendChild(box);
    });
  }

  function _setBoxes(specs, ts) {
    state.readoutBoxes = specs;
    state.readoutBoxesTs = ts;
    renderBoxes();
  }

  function _updateBoxesToggle(tool) {
    var toggle = qs("#readoutBoxesToggle");
    if (!toggle) return;
    toggle.disabled = !BOX_TOOLS[tool];
    toggle.parentElement.classList.toggle("disabled", toggle.disabled);
  }

  function initBoxesToggle() {
    try { state.boxesEnabled = sessionStorage.getItem("ss_boxesEnabled") === "1"; } catch (_) { /* ignore */ }
    var toggle = qs("#readoutBoxesToggle");
    if (!toggle) return;
    toggle.checked = !!state.boxesEnabled;
    toggle.addEventListener("change", function () {
      // A focused checkbox swallows the page hotkeys.
      toggle.blur();
      state.boxesEnabled = !!toggle.checked;
      try { sessionStorage.setItem("ss_boxesEnabled", state.boxesEnabled ? "1" : "0"); } catch (_) { /* ignore */ }
      renderBoxes();
    });
  }

  // The calibration strip plots the live score beside the pins.
  function _setLive(live) {
    state.readoutLive = live;
    if (SS.calUpdateLive) SS.calUpdateLive();
  }

  function clearReadout() {
    _readoutGen += 1;
    _setLive(null);
    _setVerdict([]);
    _setBoxes([], null);
    var box = qs("#modelViewReadout");
    if (!box) return;
    box.innerHTML = "";
    box.classList.add("hidden");
  }

  function _verdictChip(passed, prefix) {
    return el("span", "cal-chip" + (passed ? " cal-chip--pass" : ""),
      prefix + (passed ? "✓ Match" : "No match"));
  }

  function _renderReadout(box, target, readout, params) {
    box.innerHTML = "";
    var scored = readout.status === "ok";
    _setVerdict(scored ? [_verdictChip(readout.passed, "")] : []);
    if (scored || readout.facts) {
      box.appendChild(READOUT[target.tool].render(readout, params, target.tool));
    } else {
      box.appendChild(el("div", "mv-readout-note", "No score for this frame."));
    }
    box.classList.remove("hidden");
  }

  // Multitool: the focused step reads out above; this adds the whole chain's verdict.
  function _refreshChainVerdict(gen, pid, ts) {
    var params = SS.gatherWorkflowParams("multitool", { silent: true });
    if (params === null) return;
    var body = { tool: "multitool", parameters: params, region: (params.steps[0] || {}).region || "" };
    apiPost("api/readout/" + encodeURIComponent(pid) + "/" + ts, body)
      .then(function (data) {
        var head = qs("#modelViewVerdict");
        if (gen !== _readoutGen || !head || !head.firstChild) return;
        if (!data || !data.ok || data.readout.passed == null) return;
        head.appendChild(_verdictChip(data.readout.passed, "Chain: "));
      })
      .catch(function () { /* the step's own readout stays */ });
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
    _updateBoxesToggle(target ? target.tool : "");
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
    // Boxes belong to one frame; a seek drops them until the new ones land.
    if (state.readoutBoxesTs !== ts) _setBoxes([], null);
    apiPost("api/readout/" + encodeURIComponent(pid) + "/" + ts, _readoutBody(target, params))
      .then(function (data) {
        if (gen !== _readoutGen || pid !== state.selectedParticipant) return;
        if (!data || !data.ok || !data.readout) { clearReadout(); return; }
        if (spec.ai) state.calibrationOcrWarmed = true;
        _renderReadout(box, target, data.readout, params);
        _setBoxes(BOX_TOOLS[target.tool] ? _boxSpecs(target.tool, data.readout, params) : [], ts);
        _setLive({ tool: target.tool, stepIdx: target.stepIdx, readout: data.readout, timestamp: Number(ts) });
        if (target.stepIdx >= 0) _refreshChainVerdict(gen, pid, ts);
      })
      .catch(function () {
        if (gen === _readoutGen) clearReadout();
      });
  }

  // Follows the preview's triggers; off the Preview tab only the boxes need it.
  function refreshReadout(opts) {
    if (_readoutTimer) { clearTimeout(_readoutTimer); _readoutTimer = 0; }
    if (state.rightPaneTab !== "preview" && !state.boxesEnabled) return;
    if (opts && opts.debounce) {
      _readoutTimer = setTimeout(_doRefreshReadout, 150);
    } else {
      _doRefreshReadout();
    }
  }

  // ---- Published to the hub and the model-view satellite ----
  initBoxesToggle();

  SS.refreshReadout = refreshReadout;
  SS.clearReadout = clearReadout;
  SS.readoutPairs = readoutPairs;
})();
