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
    toolSupportsFastScan = SS.toolSupportsFastScan;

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

  function gatherMultitoolStepParams(stepType, idx, opts) {
    var step = state.multitoolSteps[idx];
    var p = SS.readPanel(stepType, idx);
    _addReference(p, stepType, step._refTs, step._upload, step._scenes);
    var missing = missingParam(stepType, p, opts);
    if (missing) return _refuse("Step " + (idx + 1) + ": " + missing, opts);
    var ref = normalizeRegionRef(step.region_ref) || (step.region ? activeRegionRef(step.region) : null);
    p.region = ref ? ref.name : "";
    if (ref) p.region_ref = regionRefPayload(ref);
    return p;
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
