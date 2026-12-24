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

  // "Must last" seconds; zero stays off the wire.
  function _holdParam(rd, p, tool, id) {
    var hold = rd.num(id, paramDefault(tool, "min_hold"));
    if (hold > 0) p.min_hold = hold;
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

  function gatherWorkflowParams(type, opts) {
    var rd = _paramReader("", opts);
    var num = rd.num, intv = rd.intv, chk = rd.chk, str = rd.str, rawNum = rd.rawNum, toast = rd.toast;
    var params = {};
    if (type === "multitool") {
      if (state.multitoolSteps.length < 2) {
        toast("Add at least 2 steps");
        return null;
      }
      params.steps = [];
      for (var i = 0; i < state.multitoolSteps.length; i++) {
        var stepP = gatherMultitoolStepParams(state.multitoolSteps[i].type, i, opts);
        if (stepP === null) return null;
        stepP.type = state.multitoolSteps[i].type;
        if (i > 0) {
          stepP.logic = (state.multitoolSteps[i].logic || "AND").toUpperCase();
          var off = state.multitoolSteps[i].offset;
          if (off && isFinite(off.min) && isFinite(off.max)) {
            if (Number(off.min) > Number(off.max)) {
              toast("Step " + (i + 1) + ": offset min must be ≤ max");
              return null;
            }
            stepP.offset = { min: Number(off.min), max: Number(off.max) };
          }
        }
        params.steps.push(stepP);
      }
      params.interval = num("paramMultitoolInterval", paramDefault("multitool", "interval"));
      // scan_multitool samples at steps[0].interval.
      params.steps[0].interval = params.interval;
    } else if (type === "color") {
      _colorParams(rd, params);
      _holdParam(rd, params, "color", "paramColorMinHold");
      params.interval = num("paramColorInterval", paramDefault("color", "interval"));
    } else if (type === "change") {
      params.threshold = num("paramChangeThresh", paramDefault("change", "threshold"));
      params.noise_threshold = intv("paramChangeNoise", paramDefault("change", "noise_threshold"));
      params.interval = num("paramChangeInterval", paramDefault("change", "interval"));
      _holdParam(rd, params, "change", "paramChangeMinHold");
    } else if (type === "similarity") {
      if (state.referenceTimestamp === null) {
        toast("Capture a reference frame first");
        return null;
      }
      params.reference_timestamp = state.referenceTimestamp;
      params.threshold = num("paramSimThresh", paramDefault("similarity", "threshold"));
      _holdParam(rd, params, "similarity", "paramSimMinHold");
      params.interval = num("paramSimInterval", paramDefault("similarity", "interval"));
    } else if (type === "text") {
      params.search_string = str("paramTextSearch", "");
      if (!params.search_string.trim() && !rd.partial) {
        toast("Enter a search string");
        return null;
      }
      params.fuzzy_threshold = num("paramTextFuzzy", paramDefault("text", "fuzzy_threshold"));
      params.ocr_confidence_threshold = num("paramTextOcrConf", paramDefault("text", "ocr_confidence_threshold"));
      params.ocr_preprocess = chk("paramTextOcrPreprocess");
      params.ocr_normalize = str("paramTextOcrNormalize", "off");
      params.interval = num("paramTextInterval", paramDefault("text", "interval"));
      // A mix is one option, "de,ja" (restoreLanguages in screenspace-tasks.js).
      params.languages = str("paramTextLang", "en").split(",");
      _holdParam(rd, params, "text", "paramTextMinHold");
    } else if (type === "numbers") {
      var op = str("paramNumOperator", "gt");
      params.operator = op;
      if (op === "range") {
        params.range_min = rawNum("paramNumMin");
        params.range_max = rawNum("paramNumMax");
        if (isNaN(params.range_min) || isNaN(params.range_max)) {
          toast("Enter valid min and max values");
          return null;
        }
        if (params.range_min > params.range_max) {
          toast("Min must be less than or equal to max");
          return null;
        }
      } else {
        params.target_value = rawNum("paramNumTarget");
        // The readout lists readings before a target exists.
        if (isNaN(params.target_value) && rd.partial) {
          delete params.target_value;
        } else if (isNaN(params.target_value)) {
          toast("Enter a target number");
          return null;
        }
      }
      params.ocr_confidence_threshold = num("paramNumOcrConf", paramDefault("numbers", "ocr_confidence_threshold"));
      params.ocr_preprocess = chk("paramNumOcrPreprocess");
      params.integers_only = chk("paramNumIntegersOnly");
      params.interval = num("paramNumInterval", paramDefault("numbers", "interval"));
      _holdParam(rd, params, "numbers", "paramNumMinHold");
    } else if (type === "timelapse") {
      params.speedup_factor = num("paramTlSpeed", paramDefault("timelapse", "speedup_factor"));
      var si = rawNum("paramTlSampleInterval");
      if (si > 0) params.sample_interval = si;
      params.output_format = str("paramTlFormat", "mp4");
    } else if (type === "template" || type === "shape") {
      // Upload keys carry the tool prefix: template_image_data, shape_name, …
      if (state.uploadedTemplate) {
        params[type + "_image_data"] = state.uploadedTemplate.data;
        if (state.uploadedTemplate.name) params[type + "_name"] = state.uploadedTemplate.name;
      } else if (state.referenceTimestamp !== null) {
        params.reference_timestamp = state.referenceTimestamp;
        // Pin the sample to its capture region; the run target only scopes the search.
        var capSnap = state.capturedRefPreview;
        if (capSnap && capSnap.ts === state.referenceTimestamp && capSnap.region) {
          params.reference_region = capSnap.region;
        }
      } else {
        toast("Capture a " + type + " region or upload a PNG");
        return null;
      }
      if (type === "template") {
        params.threshold = num("paramTemplateThresh", paramDefault("template", "threshold"));
        params.interval = num("paramTemplateInterval", paramDefault("template", "interval"));
        var scalePct = rawNum("paramTemplateScale");
        if (!isNaN(scalePct) && scalePct > 0 && scalePct !== paramDefault("template", "template_scale")) {
          params.template_scale = scalePct / 100;
        }
      } else {
        params.threshold = num("paramShapeThresh", paramDefault("shape", "threshold"));
        params.scale_min = num("paramShapeScaleMin", paramDefault("shape", "scale_min")) / 100;
        params.scale_max = num("paramShapeScaleMax", paramDefault("shape", "scale_max")) / 100;
        params.scale_steps = intv("paramShapeSteps", paramDefault("shape", "scale_steps"));
        var linkEl = qs("#paramShapeLinkAxes");
        if (linkEl && !linkEl.checked) {
          params.scale_y_min = num("paramShapeScaleYMin", paramDefault("shape", "scale_y_min")) / 100;
          params.scale_y_max = num("paramShapeScaleYMax", paramDefault("shape", "scale_y_max")) / 100;
          params.scale_y_steps = intv("paramShapeStepsY", paramDefault("shape", "scale_y_steps"));
        }
        params.interval = num("paramShapeInterval", paramDefault("shape", "interval"));
      }
      var rangePrefix = type === "template" ? "paramTemplate" : "paramShape";
      _holdParam(rd, params, type, rangePrefix + "MinHold");
      if (!_matchRange(rd, params, type, rangePrefix)) return null;
    } else if (type === "flow") {
      params.magnitude_threshold = num("paramFlowMag", paramDefault("flow", "magnitude_threshold"));
      params.interval = num("paramFlowInterval", paramDefault("flow", "interval"));
      _holdParam(rd, params, "flow", "paramFlowMinHold");
    } else if (type === "scene") {
      if (state.sceneReferences.length === 0) {
        toast("Add at least one scene reference");
        return null;
      }
      params.scene_references = state.sceneReferences.map(sceneRefPayload);
      _holdParam(rd, params, "scene", "paramSceneMinHold");
      params.interval = num("paramSceneInterval", paramDefault("scene", "interval"));
    } else if (type === "inactivity") {
      params.threshold = intv("paramInactThresh", paramDefault("inactivity", "threshold"));
      params.min_duration = num("paramInactMinDur", paramDefault("inactivity", "min_duration"));
      params.interval = num("paramInactInterval", paramDefault("inactivity", "interval"));
    } else if (type === "boundary") {
      params.threshold = intv("paramBoundaryThresh", paramDefault("boundary", "threshold"));
      params.min_gap = num("paramBoundaryMinGap", paramDefault("boundary", "min_gap"));
      params.interval = num("paramBoundaryInterval", paramDefault("boundary", "interval"));
      // Auto ("") omits metric so the server applies its configured default.
      var boundaryMetric = str("paramBoundaryMetric", "");
      if (boundaryMetric) params.metric = boundaryMetric;
    } else if (type === "attention") {
      params.shift_threshold = num("paramAttnShift", paramDefault("attention", "shift_threshold"));
      params.ema_alpha = num("paramAttnSmooth", paramDefault("attention", "ema_alpha"));
      params.weight_spectral = num("paramAttnWSpectral", paramDefault("attention", "weight_spectral"));
      params.weight_contrast = num("paramAttnWContrast", paramDefault("attention", "weight_contrast"));
      params.weight_motion = num("paramAttnWMotion", paramDefault("attention", "weight_motion"));
      params.weight_face = num("paramAttnWFace", paramDefault("attention", "weight_face"));
      params.center_bias = num("paramAttnCenterBias", paramDefault("attention", "center_bias"));
      params.interval = num("paramAttnInterval", paramDefault("attention", "interval"));
    }
    var labelEl = qs("#paramEventLabel");
    if (labelEl && labelEl.value.trim()) {
      params.event_label = labelEl.value.trim();
    }
    var dfEl = qs("#paramDetectFirst");
    if (dfEl && dfEl.checked) {
      params.detect_first = true;
    }
    return params;
  }

  SS.initRunButton = initRunButton;
  SS.gatherWorkflowParams = gatherWorkflowParams;
  SS.gatherMultitoolStepParams = gatherMultitoolStepParams;
})();
