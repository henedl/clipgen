/* clipgen Screenspace run satellite — screenspace-run.js
 *
 * The Run button and parameter gathering carved out of screenspace.js:
 * initRunButton (queues one task per selected participant, or a multitool
 * chain) and gatherWorkflowParams / gatherMultitoolStepParams (the single
 * save path every tool's panel feeds). Loads last: it destructures the
 * tasks satellite's enqueueTask / startSSE and the hub's region-ref
 * helpers at load time.
 */
(function () {
  "use strict";

  var SS = window.ClipgenScreenspace;
  var state = SS.state;
  var activeRegionRef = SS.activeRegionRef,
    fullFrameRegionRef = SS.fullFrameRegionRef,
    normalizeRegionRef = SS.normalizeRegionRef,
    regionRefLabel = SS.regionRefLabel,
    regionRefPayload = SS.regionRefPayload,
    enqueueTask = SS.enqueueTask,
    startSSE = SS.startSSE,
    toolSupportsFastScan = SS.toolSupportsFastScan,
    paramDefault = SS.paramDefault;


  function initRunButton() {
    qs("#runBtn").addEventListener("click", function () {
      var type = state.activeWorkflow;
      // Boundary and Attention are full-frame only: always scan the whole
      // frame, ignoring any selected region.
      var isFullFrameTool = type === "boundary" || type === "attention";
      var regions = isFullFrameTool
        ? [fullFrameRegionRef()]
        : (state.runRegions.length > 0
            ? state.runRegions
            : (state.activeRegion ? [activeRegionRef(state.activeRegion)] : []));
      // Multitool uses per-step regions; skip global region requirement
      var isMultitool = type === "multitool";
      // Template/shape with an uploaded image can run without a region
      // (full-frame scan).
      if (!isMultitool && !isFullFrameTool && regions.length === 0
          && !((type === "template" || type === "shape") && state.uploadedTemplate)) return;
      if (regions.length === 0) regions = [""];
      var participants = state.runParticipants.length > 0
        ? state.runParticipants
        : (state.selectedParticipant ? [state.selectedParticipant] : []);
      if (participants.length === 0) return;
      var params = gatherWorkflowParams(type);
      if (params === null) return;
      if (state.scanMode === "fast" && toolSupportsFastScan(type)) params.scan_mode = "fast";

      if (state.inMarker !== null) params.start_seconds = state.inMarker;
      if (state.outMarker !== null) params.end_seconds = state.outMarker;

      var chain = Promise.resolve();
      if (isMultitool) {
        // Multitool: one task per participant, first step's region as top-level
        var mtRegion = (params.steps && params.steps.length > 0) ? (params.steps[0].region || "") : "";
        participants.forEach(function (pid) {
          chain = chain.then(function () {
            var body = {
              type: type,
              participant: pid,
              region: mtRegion,
              parameters: params,
            };
            return enqueueTask(body, "Failed to create task for " + pid);
          });
        });
      } else {
        participants.forEach(function (pid) {
          regions.forEach(function (regionRef) {
            chain = chain.then(function () {
              var normalizedRegion = normalizeRegionRef(regionRef);
              var body = {
                type: type,
                participant: pid,
                region: normalizedRegion ? normalizedRegion.name : "",
                parameters: params,
              };
              if (normalizedRegion) body.region_ref = regionRefPayload(normalizedRegion);
              return enqueueTask(body, "Failed to create task for " + pid + " / " + regionRefLabel(normalizedRegion));
            });
          });
        });
      }
      var totalTasks = isMultitool ? participants.length : participants.length * regions.length;
      chain.then(function () {
        showToast(totalTasks + " task" + (totalTasks !== 1 ? "s" : "") + " queued: " + type);
        startSSE();
      }).catch(function (err) { showToast("Error: " + err.message); });
    });
  }

  // Suffix-aware input readers; rawNum yields NaN so callers can test emptiness.
  function _paramReader(sfx, opts) {
    // opts.silent mutes missing-input toasts for the calibration strip's probes.
    var silent = !!(opts && opts.silent);
    // opts.partial lets the readout list OCR lines before a search string exists.
    var partial = !!(opts && opts.partial);
    function input(id) { return qs("#" + id + sfx) || {}; }
    return {
      num: function (id, d) { return numberOrDefault(input(id).value, d); },
      intv: function (id, d) { return intOrDefault(input(id).value, d); },
      chk: function (id) { return !!input(id).checked; },
      str: function (id, d) { return input(id).value || d; },
      rawNum: function (id) { return parseFloat(input(id).value); },
      toast: function (msg) { if (!silent) showToast(msg); },
      partial: partial,
    };
  }

  function _colorParams(rd, p) {
    p.target_color = {
      h: rd.num("paramColorH", 0),
      s: rd.num("paramColorS", 0),
      v: rd.num("paramColorV", 0),
    };
    p.tolerance = colorTolerance(rd.num("paramColorTol", 30));
    if (rd.str("paramColorMode", "") === "presence") {
      p.color_mode = "presence";
      p.min_coverage = rd.num("paramColorMinArea", 1) / 100;
    }
  }

  // Matches-per-frame range; defaults stay off the wire. False when min exceeds max.
  function _matchRange(rd, p, tool, prefix) {
    var low = rd.intv(prefix + "MinMatches", paramDefault(tool, "min_matches"));
    var cap = rd.intv(prefix + "MaxMatches", paramDefault(tool, "max_matches"));
    if (cap > 0 && low > cap) {
      rd.toast("Min matches cannot exceed max matches");
      return false;
    }
    if (low > 1) p.min_matches = low;
    if (cap > 0) p.max_matches = cap;
    return true;
  }

  function gatherMultitoolStepParams(stepType, idx, opts) {
    var rd = _paramReader("_mt" + idx, opts);
    var num = rd.num, intv = rd.intv, chk = rd.chk, str = rd.str, rawNum = rd.rawNum, toast = rd.toast;
    var p = {};
    if (stepType === "color") {
      _colorParams(rd, p);
    } else if (stepType === "change") {
      p.threshold = num("paramChangeThresh", paramDefault("change", "threshold"));
      p.noise_threshold = intv("paramChangeNoise", paramDefault("change", "noise_threshold"));
    } else if (stepType === "similarity") {
      var step = state.multitoolSteps[idx];
      if (!step || step._refTs === undefined) {
        toast("Step " + (idx + 1) + ": capture a reference frame first");
        return null;
      }
      p.reference_timestamp = step._refTs;
      p.threshold = num("paramSimThresh", paramDefault("similarity", "threshold"));
    } else if (stepType === "text") {
      p.search_string = str("paramTextSearch", "");
      if (!p.search_string.trim() && !rd.partial) {
        toast("Step " + (idx + 1) + ": enter a search string");
        return null;
      }
      p.fuzzy_threshold = num("paramTextFuzzy", paramDefault("text", "fuzzy_threshold"));
      p.ocr_confidence_threshold = num("paramTextOcrConf", paramDefault("text", "ocr_confidence_threshold"));
      p.ocr_preprocess = chk("paramTextOcrPreprocess");
      p.ocr_normalize = str("paramTextOcrNormalize", "off");
    } else if (stepType === "numbers") {
      p.operator = str("paramNumOperator", "gt");
      p.target_value = rawNum("paramNumTarget");
      if (isNaN(p.target_value) && rd.partial) {
        delete p.target_value;
      } else if (isNaN(p.target_value)) {
        toast("Step " + (idx + 1) + ": enter a target number");
        return null;
      }
      p.ocr_confidence_threshold = num("paramNumOcrConf", paramDefault("numbers", "ocr_confidence_threshold"));
      p.ocr_preprocess = chk("paramNumOcrPreprocess");
      p.integers_only = chk("paramNumIntegersOnly");
    } else if (stepType === "template") {
      step = state.multitoolSteps[idx];
      if (step && step._upload) {
        p.template_image_data = step._upload.data;
      } else if (step && step._refTs !== undefined) {
        p.reference_timestamp = step._refTs;
      } else {
        toast("Step " + (idx + 1) + ": capture a template frame or upload a PNG");
        return null;
      }
      p.threshold = num("paramTemplateThresh", paramDefault("template", "threshold"));
      var tScalePct = rawNum("paramTemplateScale");
      if (!isNaN(tScalePct) && tScalePct > 0 && tScalePct !== paramDefault("template", "template_scale")) {
        p.template_scale = tScalePct / 100;
      }
      if (!_matchRange(rd, p, "template", "paramTemplate")) return null;
    } else if (stepType === "flow") {
      p.magnitude_threshold = num("paramFlowMag", paramDefault("flow", "magnitude_threshold"));
    } else if (stepType === "scene") {
      step = state.multitoolSteps[idx];
      if (!step || !step._scenes || step._scenes.length === 0) {
        toast("Step " + (idx + 1) + ": add at least one scene reference");
        return null;
      }
      p.scene_references = step._scenes.map(sceneRefPayload);
    }
    var stepRegionRef = normalizeRegionRef(state.multitoolSteps[idx].region_ref)
      || (state.multitoolSteps[idx].region ? activeRegionRef(state.multitoolSteps[idx].region) : null);
    p.region = stepRegionRef ? stepRegionRef.name : "";
    if (stepRegionRef) p.region_ref = regionRefPayload(stepRegionRef);
    return p;
  }

  // The captured time, uploaded image or scene list, which no row holds.
  function _addReference(p, type, refTs, upload, scenes) {
    var usesImage = type === "template" || type === "shape";
    if (type === "scene") {
      if (scenes && scenes.length) p.scene_references = scenes.map(sceneRefPayload);
    } else if (usesImage && upload) {
      p[type + "_image_data"] = upload.data;
    } else if ((usesImage || type === "similarity") && refTs != null) {
      p.reference_timestamp = refTs;
    }
  }

  // What a scan still needs, worded to follow "Step N: "; empty when ready.
  function missingParam(type, p, opts) {
    var hasTime = p.reference_timestamp !== undefined;
    if (type === "scene" && !p.scene_references) return "add at least one scene reference";
    if (type === "similarity" && !hasTime) return "capture a reference frame first";
    if ((type === "template" || type === "shape") && !hasTime && !p[type + "_image_data"]) {
      return "capture a " + type + " region or upload a PNG";
    }
    if (p.max_matches && (p.min_matches || 1) > p.max_matches) return "min matches cannot exceed max matches";
    if (p.operator === "range") {
      if (p.range_min === undefined || p.range_max === undefined) return "enter valid min and max values";
      if (p.range_min > p.range_max) return "min must be less than or equal to max";
    }
    // opts.partial lets the readout list readings before a target exists.
    if (opts && opts.partial) return "";
    if (type === "text" && !p.search_string) return "enter a search string";
    if (type === "numbers" && p.operator !== "range" && p.target_value === undefined) return "enter a target number";
    return "";
  }

  // opts.silent mutes the toast for the calibration strip's probes.
  function _refuse(message, opts) {
    if (!(opts && opts.silent)) showToast(message);
    return null;
  }

  // Adds the steps to a multitool's own settings; null when one is not ready.
  function _addSteps(params, opts) {
    var steps = state.multitoolSteps;
    if (steps.length < 2) return _refuse("Add at least 2 steps", opts);
    params.steps = [];
    for (var i = 0; i < steps.length; i++) {
      var stepP = gatherMultitoolStepParams(steps[i].type, i, opts);
      if (stepP === null) return null;
      stepP.type = steps[i].type;
      if (i > 0) {
        stepP.logic = (steps[i].logic || "AND").toUpperCase();
        var off = steps[i].offset;
        if (off && isFinite(off.min) && isFinite(off.max)) {
          if (Number(off.min) > Number(off.max)) {
            return _refuse("Step " + (i + 1) + ": offset min must be ≤ max", opts);
          }
          stepP.offset = { min: Number(off.min), max: Number(off.max) };
        }
      }
      params.steps.push(stepP);
    }
    // scan_multitool samples at steps[0].interval.
    params.steps[0].interval = params.interval;
    return params;
  }

  function gatherWorkflowParams(type, opts) {
    var params = SS.readPanel(type);
    if (params.event_label) params.event_label = params.event_label.trim();
    if (type === "multitool") return _addSteps(params, opts);
    var upload = state.uploadedTemplate;
    _addReference(params, type, state.referenceTimestamp, upload, state.sceneReferences);
    if (type === "template" || type === "shape") {
      // Pin the sample to its capture region; the run target only scopes the search.
      var snap = state.capturedRefPreview;
      if (upload) {
        if (upload.name) params[type + "_name"] = upload.name;
      } else if (snap && snap.ts === state.referenceTimestamp && snap.region) {
        params.reference_region = snap.region;
      }
    }
    var missing = missingParam(type, params, opts);
    if (missing) return _refuse(missing.charAt(0).toUpperCase() + missing.slice(1), opts);
    return params;
  }

  SS.initRunButton = initRunButton;
  SS.gatherWorkflowParams = gatherWorkflowParams;
  SS.gatherMultitoolStepParams = gatherMultitoolStepParams;
})();
