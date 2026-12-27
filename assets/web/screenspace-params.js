/* clipgen Screenspace params satellite — screenspace-params.js
 *
 * The single-tool parameter panels (color, change, similarity, text, numbers,
 * template, shape, scene, timelapse, …), renderWorkflowParams, and the
 * reset-to-default buttons, carved out of screenspace.js. Loads right after
 * screenspace-model-view.js: tasks / calibration / multitool-params /
 * overlay-interaction destructure renderWorkflowParams, refTimeChip and
 * updateParamResetButtons at load time. Functions owned by later satellites
 * (overlay, overlay-interaction, sample-editor, color) are reached late-bound
 * through SS.
 */
(function () {
  "use strict";

  var SS = window.ClipgenScreenspace;
  var state = SS.state;
  var _updateMinAreaReadout = SS._updateMinAreaReadout,
    _updateOverlayUi = SS._updateOverlayUi,
    activatePipette = SS.activatePipette,
    applyColorMode = SS.applyColorMode,
    buildColorModeControl = SS.buildColorModeControl,
    buildNormalizeControl = SS.buildNormalizeControl,
    buildTypeIcon = SS.buildTypeIcon,
    deactivatePipette = SS.deactivatePipette,
    hideToolInfoTooltip = SS.hideToolInfoTooltip,
    loadFrame = SS.loadFrame,
    normalizeRegionRef = SS.normalizeRegionRef,
    refreshCalibration = SS.refreshCalibration,
    refreshModelView = SS.refreshModelView,
    renderCalibration = SS.renderCalibration,
    renderIntervalSlot = SS.renderIntervalSlot,
    toolSupportsFastScan = SS.toolSupportsFastScan,
    updateCalibrationVisibility = SS.updateCalibrationVisibility,
    updateRunButton = SS.updateRunButton;

  var _paletteDocListeners = null;

  // ---- Catalog-driven rows ----
  // Labels, help, bounds and defaults come from /api/tools (param_schema + param_ui).

  function paramSpec(tool, name) {
    var t = state.tools[tool] || {};
    var props = (t.params && t.params.properties) || {};
    return { schema: props[name] || {}, ui: (t.ui || {})[name] || {} };
  }

  // Stored value → control units: a 1.0 template scale reads 100.
  function _toControl(ui, v) {
    return ui.scale ? Math.round(v * ui.scale * 1000) / 1000 : v;
  }

  // The panel's own default wins; null means blank.
  function _storedDefault(tool, name) {
    var spec = paramSpec(tool, name);
    return spec.ui["default"] !== undefined ? spec.ui["default"] : spec.schema["default"];
  }

  // Default in control units.
  function paramDefault(tool, name) {
    var d = _storedDefault(tool, name);
    return typeof d === "number" ? _toControl(paramSpec(tool, name).ui, d) : d;
  }

  function paramLabel(tool, name) {
    return paramSpec(tool, name).ui.label || name;
  }

  function paramHelp(tool, name) {
    var spec = paramSpec(tool, name);
    return spec.ui.help || spec.schema.description || "";
  }

  // Names a hand-built row's param so tooltips, Advanced and task restore find it.
  function tagRow(row, tool, name) {
    row.setAttribute("data-param", name);
    if (paramSpec(tool, name).ui.advanced) row.setAttribute("data-advanced", "");
    return row;
  }

  // A labelled row around a hand-built control, tagged with its param.
  function labeledRow(container, tool, name, control) {
    return tagRow(addParamRow(container, paramLabel(tool, name), control), tool, name);
  }

  // One row from the catalog. opts.value is a stored value; opts.compact forces a spinner.
  function schemaRow(container, tool, name, id, opts) {
    opts = opts || {};
    var spec = paramSpec(tool, name);
    var ui = spec.ui, schema = spec.schema;
    var value = paramDefault(tool, name);
    if (opts.value != null) value = typeof opts.value === "number" ? _toControl(ui, opts.value) : opts.value;
    var control, valueId = null;
    if (schema.type === "boolean") {
      control = checkboxInput(id, !!value);
    } else {
      var min = ui.min != null ? ui.min : schema.minimum;
      var max = ui.max != null ? ui.max : schema.maximum;
      var step = ui.step || (schema.type === "integer" ? 1 : 0.01);
      if (opts.compact || ui.control === "number" || min == null || max == null) {
        control = numberInput(id, min, max, value, step);
      } else {
        control = rangeInput(id, min, max, value, step);
        if (ui.display === "percent") asPercent(control);
        if (ui.unit) withUnit(control, ui.unit);
        valueId = id + "Val";
      }
    }
    var row = tagRow(addParamRow(container, paramLabel(tool, name), control, valueId), tool, name);
    if (ui.hint) row.querySelector(".param-control").appendChild(el("span", "param-hint", ui.hint));
    return row;
  }

  function intervalSlot(tool, id) {
    var ui = paramSpec(tool, "interval").ui;
    renderIntervalSlot(id, ui.min, ui.max, paramDefault(tool, "interval"), ui.step);
  }

  // ---- Reading rows back ----

  // Not sent at their default, where they change nothing.
  var LEAVE_OUT = [
    "color_mode", "detect_first", "max_matches", "min_hold", "min_matches", "sample_interval", "template_scale",
  ];

  // Setting rows of the main panel, or of one multitool step.
  function panelRows(stepIdx) {
    if (stepIdx != null) return qsa('.multitool-step[data-step-idx="' + stepIdx + '"] [data-param]');
    return Array.prototype.filter.call(
      qsa("#workflowParams [data-param], #workflowIntervalSlot"),
      function (row) { return !row.closest(".multitool-step"); }
    );
  }

  // A control's value in stored units; null when blank or not a plain setting.
  function _storedValue(tool, name, control) {
    var spec = paramSpec(tool, name);
    var type = spec.schema.type;
    if (type === "object") return null;
    if (control.type === "checkbox") return control.checked;
    if (control.type === "number" || control.type === "range") {
      var n = (type === "integer" ? intOrDefault : numberOrDefault)(control.value, null);
      return n === null ? _storedDefault(tool, name) : n / (spec.ui.scale || 1);
    }
    // A mix of languages is one option, "de,ja".
    if (type === "array") return control.tagName === "SELECT" ? control.value.split(",") : null;
    return control.value.trim() ? control.value : null;
  }

  // A panel's or step's settings as a task stores them; hidden rows don't count.
  function readPanel(tool, stepIdx) {
    var out = {};
    panelRows(stepIdx).forEach(function (row) {
      var name = row.getAttribute("data-param");
      var control = row.querySelector("input[id], select[id]");
      if (!control || row.closest(".param-row.hidden")) return;
      var value = _storedValue(tool, name, control);
      if (value == null) return;
      if (LEAVE_OUT.indexOf(name) >= 0 && value === _storedDefault(tool, name)) return;
      out[name] = value;
    });
    // The preview can ask before the tool list lands and the panel exists.
    if (tool === "color" && state.toolsLoaded) {
      var sfx = stepIdx != null ? "_mt" + stepIdx : "";
      out.target_color = {
        h: numberOrDefault(qs("#paramColorH" + sfx).value, 0),
        s: numberOrDefault(qs("#paramColorS" + sfx).value, 0),
        v: numberOrDefault(qs("#paramColorV" + sfx).value, 0),
      };
      out.tolerance = colorTolerance(numberOrDefault(qs("#paramColorTol" + sfx).value, 30));
    }
    return out;
  }

  // ---- Advanced section ----
  // One switch for every panel and multitool step, remembered across sessions.

  function setAdvancedOpen(open) {
    state.advancedOpen = !!open;
    setStoredUIStateField("screenspace", "advancedOpen", state.advancedOpen);
    _applyAdvancedOpen();
  }

  function _applyAdvancedOpen() {
    var root = qs("#workflowParams");
    if (root) root.classList.toggle("ss-adv-open", !!state.advancedOpen);
    qsa("#workflowParams .ss-adv-toggle").forEach(function (btn) {
      btn.setAttribute("aria-expanded", state.advancedOpen ? "true" : "false");
    });
  }

  // Moves a panel's advanced rows behind one "Advanced" toggle at its end.
  function groupAdvanced(container) {
    var rows = Array.prototype.filter.call(container.children, function (c) {
      return c.classList.contains("param-row") && c.hasAttribute("data-advanced");
    });
    if (!rows.length) return;
    var toggle = el("button", "ss-adv-toggle");
    toggle.type = "button";
    toggle.appendChild(iconMaskSpan("chevron-down", { className: "ss-adv-chevron" }));
    toggle.appendChild(el("span", "ss-adv-label", "Advanced"));
    toggle.appendChild(el("span", "ss-adv-changed"));
    toggle.addEventListener("click", function () { setAdvancedOpen(!state.advancedOpen); });
    var group = el("div", "ss-adv-group");
    rows.forEach(function (r) { group.appendChild(r); });
    container.appendChild(toggle);
    container.appendChild(group);
    _applyAdvancedOpen();
  }

  // "· 2 changed" on each toggle, so hidden tweaks stay visible.
  function _syncAdvancedChanged() {
    qsa("#workflowParams .ss-adv-group").forEach(function (group) {
      var toggle = group.previousElementSibling;
      var note = toggle && toggle.querySelector(".ss-adv-changed");
      if (!note) return;
      var n = group.querySelectorAll(".param-reset:not(.hidden)").length;
      note.textContent = n ? "\u00b7 " + n + " changed" : "";
    });
  }


  function renderColorParams(container) {
    var pickerGroup = el("div", "color-picker-group");

    var palette = document.createElement("canvas");
    palette.id = "colorPalette";
    palette.className = "color-palette-canvas";
    pickerGroup.appendChild(palette);

    var bright = document.createElement("canvas");
    bright.id = "colorBrightness";
    bright.className = "color-brightness-strip";
    pickerGroup.appendChild(bright);

    var inputRow = el("div", "color-input-row");
    var preview = el("div", "color-preview");
    preview.id = "colorPreview";
    inputRow.appendChild(preview);

    var hexInput = document.createElement("input");
    hexInput.type = "text";
    hexInput.autocomplete = "off";
    hexInput.id = "paramColorHex";
    hexInput.className = "color-hex-input";
    hexInput.placeholder = "#000000";
    hexInput.setAttribute("aria-label", paramLabel("color", "target_color"));
    hexInput.maxLength = 7;
    inputRow.appendChild(hexInput);

    var pipetteBtn = el("button", "btn btn-small btn-pipette");
    pipetteBtn.id = "pipetteBtn";
    pipetteBtn.appendChild(buildTypeIcon("color"));
    pipetteBtn.title = "Pick color from video frame";
    pipetteBtn.addEventListener("click", function () {
      if (state.pipetteActive) deactivatePipette();
      else activatePipette();
    });
    inputRow.appendChild(pipetteBtn);

    var sampleBtn = el("button", "btn btn-small color-sample-btn");
    sampleBtn.id = "colorSampleBtn";
    sampleBtn.addEventListener("click", SS.sampleColorFromRegion);
    inputRow.appendChild(sampleBtn);
    SS.updateColorSampleBtnLabel();

    pickerGroup.appendChild(inputRow);

    var hiddenH = document.createElement("input");
    hiddenH.type = "hidden"; hiddenH.id = "paramColorH"; hiddenH.value = "90";
    var hiddenS = document.createElement("input");
    hiddenS.type = "hidden"; hiddenS.id = "paramColorS"; hiddenS.value = "200";
    var hiddenV = document.createElement("input");
    hiddenV.type = "hidden"; hiddenV.id = "paramColorV"; hiddenV.value = "200";
    pickerGroup.appendChild(hiddenH);
    pickerGroup.appendChild(hiddenS);
    pickerGroup.appendChild(hiddenV);
    SS.setColorHiddenInputs({ h: hiddenH, s: hiddenS, v: hiddenV, hex: hexInput });

    container.appendChild(pickerGroup);

    var paletteDragging = false;
    var brightDragging = false;
    function pickFromPalette(e) {
      var rect = palette.getBoundingClientRect();
      var x = clamp(e.clientX - rect.left, 0, rect.width);
      var y = clamp(e.clientY - rect.top, 0, rect.height);
      var h = Math.round((x / rect.width) * 180);
      var s = Math.round((1 - y / rect.height) * 255);
      var curV = numberOrDefault(hiddenV.value, 0);
      SS.setTargetColor(h, s, curV);
    }
    palette.addEventListener("mousedown", function (e) {
      e.preventDefault();
      paletteDragging = true;
      pickFromPalette(e);
    });

    function pickFromBrightness(e) {
      var rect = bright.getBoundingClientRect();
      var x = clamp(e.clientX - rect.left, 0, rect.width);
      var v = Math.round((x / rect.width) * 255);
      var curH = numberOrDefault(hiddenH.value, 0);
      var curS = numberOrDefault(hiddenS.value, 0);
      SS.setTargetColor(curH, curS, v);
    }
    bright.addEventListener("mousedown", function (e) {
      e.preventDefault();
      brightDragging = true;
      pickFromBrightness(e);
    });

    if (_paletteDocListeners) {
      document.removeEventListener("mousemove", _paletteDocListeners.move);
      document.removeEventListener("mouseup", _paletteDocListeners.up);
    }
    function onDocMove(e) {
      if (paletteDragging) pickFromPalette(e);
      if (brightDragging) pickFromBrightness(e);
    }
    function onDocUp() { paletteDragging = false; brightDragging = false; }
    document.addEventListener("mousemove", onDocMove);
    document.addEventListener("mouseup", onDocUp);
    _paletteDocListeners = { move: onDocMove, up: onDocUp };

    hexInput.addEventListener("input", function () {
      var rgb = hexToRgb(hexInput.value);
      if (rgb) {
        var hsv = rgbToHsv(rgb.r, rgb.g, rgb.b);
        hiddenH.value = hsv.h;
        hiddenS.value = hsv.s;
        hiddenV.value = hsv.v;
        SS.updateColorPreview();
        SS.renderColorPalette();
        SS.renderBrightnessStrip();
      }
    });

    var tolSlider = rangeInput("paramColorTol", 0, 100, 30);
    tagRow(addParamRow(container, paramLabel("color", "tolerance"), tolSlider, "paramColorTolVal"), "color", "tolerance");
    tolSlider.addEventListener("input", function () {
      SS.renderColorPalette();
    });

    // Match mode (average vs presence) + the presence-only "Min area" row.
    var minAreaRow;
    var modeRow = tagRow(el("div", "param-row"), "color", "color_mode");
    modeRow.appendChild(el("span", "param-label", paramLabel("color", "color_mode")));
    var modeControl = el("div", "param-control");
    modeControl.appendChild(
      buildColorModeControl("paramColorMode", "average", false, function (mode) {
        if (minAreaRow) minAreaRow.classList.toggle("hidden", mode !== "presence");
      })
    );
    modeRow.appendChild(modeControl);
    container.appendChild(modeRow);
    minAreaRow = tagRow(addParamRow(
      container, paramLabel("color", "min_coverage"), rangeInput("paramColorMinArea", 0, 100, paramDefault("color", "min_coverage"), 1), "paramColorMinAreaVal"
    ), "color", "min_coverage");
    minAreaRow.id = "paramColorMinAreaRow";
    minAreaRow.classList.add("hidden");
    // Region-aware readout; runs after addParamRow's generic listener and overwrites the
    // raw value.
    var minAreaVal = qs("#paramColorMinAreaVal");
    if (minAreaVal) minAreaVal.classList.add("param-value--minarea");
    var minAreaSlider = qs("#paramColorMinArea");
    if (minAreaSlider) {
      minAreaSlider.addEventListener("input", function () {
        _updateMinAreaReadout("");
      });
    }
    _updateMinAreaReadout("");
    schemaRow(container, "color", "min_hold", "paramColorMinHold");

    intervalSlot("color", "paramColorInterval");

    SS.renderColorPalette();
    SS.renderBrightnessStrip();
    SS.updateColorPreview();
    var initRgb = hsvToRgb(90, 200, 200);
    hexInput.value = rgbToHex(initRgb.r, initRgb.g, initRgb.b);
  }

  function renderSimilarityParams(container) {
    var refRow = tagRow(el("div", "param-row"), "similarity", "reference_timestamp");
    var refLabel = el("span", "param-label", paramLabel("similarity", "reference_timestamp"));
    var refControl = el("div", "param-control");
    var refBtn = el("button", "btn btn-small", "Capture Current Frame");
    refBtn.addEventListener("click", function () {
      state.referenceTimestamp = state.currentTimestamp;
      state.capturedRefPreview = captureRefSnapshot(state.currentTimestamp);
      renderWorkflowParams();
      showToast("Reference frame captured at " + formatTime(state.currentTimestamp, { decimals: 1 }));
    });
    refControl.appendChild(refBtn);
    if (state.referenceTimestamp !== null) {
      refControl.appendChild(refTimeChip(state.referenceTimestamp));
      var simSnapInfo = refSnapshotInfo("reference");
      if (simSnapInfo) refControl.appendChild(simSnapInfo);
    }
    refRow.appendChild(refLabel);
    refRow.appendChild(refControl);
    container.appendChild(refRow);
    schemaRow(container, "similarity", "threshold", "paramSimThresh");
    schemaRow(container, "similarity", "min_hold", "paramSimMinHold");
    intervalSlot("similarity", "paramSimInterval");
  }

  function renderTextParams(container) {
    labeledRow(container, "text", "search_string", textInput("paramTextSearch", "Enter text to find..."));
    schemaRow(container, "text", "fuzzy_threshold", "paramTextFuzzy");
    schemaRow(container, "text", "ocr_confidence_threshold", "paramTextOcrConf");
    intervalSlot("text", "paramTextInterval");
    var langSel = document.createElement("select");
    langSel.id = "paramTextLang";
    [["en", "English"], ["es", "Spanish"], ["fr", "French"], ["de", "German"],
     ["ja", "Japanese"], ["ko", "Korean"], ["zh", "Chinese"]].forEach(function (pair) {
      var opt = el("option", null, pair[1]);
      opt.value = pair[0];
      langSel.appendChild(opt);
    });
    labeledRow(container, "text", "languages", langSel);
    schemaRow(container, "text", "ocr_preprocess", "paramTextOcrPreprocess");
    labeledRow(container, "text", "ocr_normalize", buildNormalizeControl("paramTextOcrNormalize", "off"));
    schemaRow(container, "text", "min_hold", "paramTextMinHold");
  }

  function renderNumbersParams(container) {
    var opRow = tagRow(el("div", "param-row"), "numbers", "operator");
    opRow.appendChild(el("span", "param-label", paramLabel("numbers", "operator")));
    var opControl = el("div", "param-control");
    var opSel = document.createElement("select");
    opSel.id = "paramNumOperator";
    [["gt", "Greater than (>)"], ["lt", "Less than (<)"], ["eq", "Equal to (=)"],
     ["gte", "Greater or equal (\u2265)"], ["lte", "Less or equal (\u2264)"], ["range", "In range"]].forEach(function (pair) {
      var opt = el("option", null, pair[1]);
      opt.value = pair[0];
      opSel.appendChild(opt);
    });
    opSel.addEventListener("change", function () {
      numRangeRow.classList.toggle("hidden", opSel.value !== "range");
      targetRow.classList.toggle("hidden", opSel.value === "range");
    });
    opControl.appendChild(opSel);
    opRow.appendChild(opControl);
    container.appendChild(opRow);
    var targetRow = tagRow(el("div", "param-row"), "numbers", "target_value");
    targetRow.appendChild(el("span", "param-label", paramLabel("numbers", "target_value")));
    var targetCtrl = el("div", "param-control");
    var targetInp = numberInput("paramNumTarget", -999999, 999999, "", 1);
    targetInp.placeholder = "e.g. 100";
    targetInp.className = "param-input-wide";
    targetCtrl.appendChild(targetInp);
    targetRow.appendChild(targetCtrl);
    container.appendChild(targetRow);
    var numRangeRow = tagRow(el("div", "param-row hidden"), "numbers", "range_min");
    numRangeRow.appendChild(el("span", "param-label", paramLabel("numbers", "range_min")));
    var rangeCtrl = el("div", "param-control");
    var minInp = numberInput("paramNumMin", -999999, 999999, 0, 1);
    var maxInp = numberInput("paramNumMax", -999999, 999999, 100, 1);
    minInp.className = maxInp.className = "param-input-wide";
    minInp.setAttribute("aria-label", "Range minimum");
    maxInp.setAttribute("aria-label", "Range maximum");
    rangeCtrl.appendChild(minInp);
    rangeCtrl.appendChild(el("span", "param-value", "\u2013"));
    var maxWrap = tagRow(el("span"), "numbers", "range_max");
    maxWrap.appendChild(maxInp);
    rangeCtrl.appendChild(maxWrap);
    numRangeRow.appendChild(rangeCtrl);
    container.appendChild(numRangeRow);
    schemaRow(container, "numbers", "integers_only", "paramNumIntegersOnly");
    schemaRow(container, "numbers", "ocr_confidence_threshold", "paramNumOcrConf");
    schemaRow(container, "numbers", "ocr_preprocess", "paramNumOcrPreprocess");
    intervalSlot("numbers", "paramNumInterval");
    schemaRow(container, "numbers", "min_hold", "paramNumMinHold");
  }

  function renderTimelapseParams(container) {
    schemaRow(container, "timelapse", "speedup_factor", "paramTlSpeed");
    schemaRow(container, "timelapse", "sample_interval", "paramTlSampleInterval");
    var fmtSel = document.createElement("select");
    fmtSel.id = "paramTlFormat";
    [["mp4", "Video (.mp4)"], ["gif", "GIF (.gif)"]].forEach(function (pair) {
      var opt = el("option", null, pair[1]);
      opt.value = pair[0];
      fmtSel.appendChild(opt);
    });
    labeledRow(container, "timelapse", "output_format", fmtSel);
  }

  // Client-side same-frame crop of the region for the reference row; the run re-extracts
  // server-side.
  function captureRefSnapshot(ts) {
    var img = state.frameImage;
    var regs = state.previewRegions || state.regions;
    var name = state.activeRegion && regs[state.activeRegion] ? state.activeRegion : null;
    if (!name) {
      for (var i = state.runRegions.length - 1; i >= 0; i--) {
        var ref = normalizeRegionRef(state.runRegions[i]);
        if (ref && ref.name && regs[ref.name]) { name = ref.name; break; }
      }
    }
    var r = name && regs[name];
    if (!img || !img.naturalWidth || !r) return null;
    var sw = Math.max(1, Math.round(r.w * img.naturalWidth));
    var sh = Math.max(1, Math.round(r.h * img.naturalHeight));
    var c = document.createElement("canvas");
    c.width = sw;
    c.height = sh;
    c.getContext("2d").drawImage(
      img,
      r.x * img.naturalWidth, r.y * img.naturalHeight, sw, sh,
      0, 0, sw, sh
    );
    return { dataUrl: c.toDataURL("image/png"), region: name, ts: ts };
  }

  // Last-capture thumbnail + region label. A task-Edit restore has no pixels, so thumbnail
  // is optional.
  function refSnapshotInfo(labelText, editable) {
    var snap = state.capturedRefPreview;
    if (!snap || snap.ts !== state.referenceTimestamp) return null;
    if (!snap.dataUrl && !snap.region) return null;
    var capInfo = el("span", "param-value template-upload-info");
    if (snap.dataUrl) {
      var capThumb = document.createElement("img");
      capThumb.decoding = "async";
      capThumb.className = "ss-sample-thumb";
      capThumb.src = snap.dataUrl;
      capThumb.alt = "Captured " + labelText.toLowerCase();
      capThumb.title = snap.region;
      capThumb.addEventListener("click", function () {
        SS.openSampleModal({
          mode: editable ? "edit" : "view",
          title: "Captured " + labelText.toLowerCase(),
          dataUrl: snap.dataUrl,
          regionName: snap.region,
          onApply: function (b64) {
            // An edited capture becomes an upload; the server cannot re-derive its pixels.
            installUploadedRef((snap.region || "sample") + "-edited.png", b64);
          },
        });
      });
      capInfo.appendChild(capThumb);
    }
    if (snap.region) capInfo.appendChild(el("span", "param-hint", snap.region));
    return capInfo;
  }

  // Install a PNG as the uploaded reference (Template/Shape).
  function installUploadedRef(name, b64) {
    state.uploadedTemplate = { name: name, data: b64 };
    state.referenceTimestamp = null;
    state.capturedRefPreview = null;
    state.templateOverlayPos = null;
    var previewImg = new Image();
    previewImg.onload = function () { SS.renderOverlay(); };
    previewImg.src = "data:image/png;base64," + b64;
    state.uploadedTemplateImg = previewImg;
    renderWorkflowParams();
    updateRunButton();
    refreshModelView({ debounce: true });
  }

  // Template + Shape reference row; the drag overlay stays template-only. opts.draw adds
  // paint-on-frame.
  function renderRefCaptureRow(container, tool, opts) {
    var labelText = paramLabel(tool, "reference_timestamp");
    var tmplRefRow = tagRow(el("div", "param-row"), tool, "reference_timestamp");
    tmplRefRow.appendChild(el("span", "param-label", labelText));
    var tmplRefCtrl = el("div", "param-control");
    var tmplCapBtn = el("button", "btn btn-small ss-template-icon-btn ss-template-icon-btn--capture");
    tmplCapBtn.setAttribute("type", "button");
    tmplCapBtn.title = "Capture Region";
    tmplCapBtn.setAttribute("aria-label", "Capture Region");
    var tmplCapGlyph = el("span", "ss-template-icon-btn__glyph");
    tmplCapBtn.appendChild(tmplCapGlyph);
    tmplCapBtn.addEventListener("click", function () {
      var snap = captureRefSnapshot(state.currentTimestamp);
      // Refuse a region-less capture: the sample would silently become the run region.
      if (!snap) {
        showToast("Select or draw a region to capture from");
        return;
      }
      state.referenceTimestamp = state.currentTimestamp;
      state.uploadedTemplate = null;
      state.capturedRefPreview = snap;
      renderWorkflowParams();
      showToast(labelText + " captured at " + formatTime(state.currentTimestamp, { decimals: 1 }));
    });
    tmplRefCtrl.appendChild(tmplCapBtn);

    var tmplFileInput = document.createElement("input");
    tmplFileInput.type = "file";
    tmplFileInput.accept = "image/png";
    tmplFileInput.style.display = "none";
    tmplFileInput.addEventListener("change", function () {
      var file = tmplFileInput.files[0];
      if (!file) return;
      var reader = new FileReader();
      reader.onload = function (e) {
        installUploadedRef(file.name, e.target.result.split(",")[1]);
        showToast(labelText + " loaded");
      };
      reader.readAsDataURL(file);
    });
    var tmplUploadBtn = el("button", "btn btn-small ss-template-icon-btn ss-template-icon-btn--upload");
    tmplUploadBtn.setAttribute("type", "button");
    tmplUploadBtn.title = "Upload PNG";
    tmplUploadBtn.setAttribute("aria-label", "Upload PNG");
    var tmplUploadGlyph = el("span", "ss-template-icon-btn__glyph");
    tmplUploadBtn.appendChild(tmplUploadGlyph);
    tmplUploadBtn.addEventListener("click", function () { tmplFileInput.click(); });
    tmplRefCtrl.appendChild(tmplUploadBtn);
    tmplRefCtrl.appendChild(tmplFileInput);

    if (opts && opts.draw) {
      var drawBtn = el("button", "btn btn-small ss-template-icon-btn ss-template-icon-btn--draw");
      drawBtn.setAttribute("type", "button");
      drawBtn.title = "Draw shape on frame";
      drawBtn.setAttribute("aria-label", "Draw shape on frame");
      drawBtn.appendChild(el("span", "ss-template-icon-btn__glyph"));
      // The row re-renders wholesale; active look derives from state alone.
      drawBtn.classList.toggle("active", !!state.shapeDraw);
      drawBtn.addEventListener("click", SS.toggleShapeDraw);
      tmplRefCtrl.appendChild(drawBtn);
    }

    if (state.uploadedTemplate) {
      if (!state.uploadedTemplateImg) {
        var liveImg = new Image();
        liveImg.onload = function () { SS.renderOverlay(); };
        liveImg.src = "data:image/png;base64," + state.uploadedTemplate.data;
        state.uploadedTemplateImg = liveImg;
      }
      var uploadInfo = el("span", "param-value template-upload-info");
      var uploadThumb = document.createElement("img");
      uploadThumb.decoding = "async";
      uploadThumb.className = "ss-sample-thumb";
      uploadThumb.src = "data:image/png;base64," + state.uploadedTemplate.data;
      uploadThumb.alt = "Uploaded " + labelText.toLowerCase();
      uploadThumb.title = state.uploadedTemplate.name;
      uploadThumb.addEventListener("click", function () {
        var up = state.uploadedTemplate;
        if (!up) return;
        SS.openSampleModal({
          mode: "edit",
          title: up.name || "Uploaded " + labelText.toLowerCase(),
          dataUrl: "data:image/png;base64," + up.data,
          onApply: function (b64) {
            installUploadedRef(up.name || "sample.png", b64);
          },
        });
      });
      uploadInfo.appendChild(uploadThumb);
      var clearBtn = el("button", "btn btn-small", "\u00d7");
      clearBtn.addEventListener("click", function () {
        state.uploadedTemplate = null;
        state.uploadedTemplateImg = null;
        state.templateOverlayPos = null;
        renderWorkflowParams();
        SS.renderOverlay();
      });
      uploadInfo.appendChild(clearBtn);
      tmplRefCtrl.appendChild(uploadInfo);
    } else if (state.referenceTimestamp !== null) {
      tmplRefCtrl.appendChild(refTimeChip(state.referenceTimestamp));
      // Task-Edit restores have no snapshot; the ts guard falls back to the time chip.
      var capInfo = refSnapshotInfo(labelText, true);
      if (capInfo) tmplRefCtrl.appendChild(capInfo);
    }
    tmplRefRow.appendChild(tmplRefCtrl);
    container.appendChild(tmplRefRow);
  }

  // Template + Shape: a frame counts only inside this matches-per-frame range.
  function renderMatchRangeRows(container, tool, prefix) {
    schemaRow(container, tool, "min_matches", prefix + "MinMatches");
    schemaRow(container, tool, "max_matches", prefix + "MaxMatches");
  }

  function renderTemplateParams(container) {
    renderRefCaptureRow(container, "template");
    schemaRow(container, "template", "threshold", "paramTemplateThresh");
    schemaRow(container, "template", "min_hold", "paramTemplateMinHold");
    schemaRow(container, "template", "template_scale", "paramTemplateScale");
    var scaleSlider = qs("#paramTemplateScale");
    if (scaleSlider) {
      state.templateScalePreview = numberOrDefault(scaleSlider.value, 100) / 100;
      scaleSlider.addEventListener("input", function () {
        state.templateScalePreview = numberOrDefault(scaleSlider.value, 100) / 100;
        SS.renderOverlay();
      });
    }
    renderMatchRangeRows(container, "template", "paramTemplate");
    intervalSlot("template", "paramTemplateInterval");
  }

  function renderShapeParams(container) {
    renderRefCaptureRow(container, "shape", { draw: true });
    schemaRow(container, "shape", "threshold", "paramShapeThresh");
    var rowXMin = schemaRow(container, "shape", "scale_min", "paramShapeScaleMin");
    var rowXMax = schemaRow(container, "shape", "scale_max", "paramShapeScaleMax");
    schemaRow(container, "shape", "min_hold", "paramShapeMinHold");
    var rowXSteps = schemaRow(container, "shape", "scale_steps", "paramShapeSteps");
    // Unlinked axes: width-only sliders plus a height ladder; the sweep multiplies cost.
    var linkCb = checkboxInput("paramShapeLinkAxes", true);
    var linkRow = addParamRow(container, "Link axes", linkCb);
    linkRow.setAttribute("data-advanced", "");
    linkRow.firstChild.setAttribute("data-desc", "Uncheck to size width and height apart. Slower");
    var rowYMin = schemaRow(container, "shape", "scale_y_min", "paramShapeScaleYMin");
    var rowYMax = schemaRow(container, "shape", "scale_y_max", "paramShapeScaleYMax");
    var rowYSteps = schemaRow(container, "shape", "scale_y_steps", "paramShapeStepsY");
    function syncAxisRows() {
      var show = !linkCb.checked;
      [rowYMin, rowYMax, rowYSteps].forEach(function (row) { row.classList.toggle("hidden", !show); });
      // Unlinked, the base ladder is width-only; say so in its labels.
      rowXMin.firstChild.textContent = show ? "Smallest width" : "Smallest size";
      rowXMax.firstChild.textContent = show ? "Largest width" : "Largest size";
      rowXSteps.firstChild.textContent = show ? "Width steps" : "Size steps";
    }
    linkCb.addEventListener("change", syncAxisRows);
    syncAxisRows();
    renderMatchRangeRows(container, "shape", "paramShape");
    intervalSlot("shape", "paramShapeInterval");
  }

  function renderSceneParams(container) {
    var sceneList = el("div", "scene-reference-list");
    sceneList.id = "sceneRefList";
    state.sceneReferences.forEach(function (ref, i) {
      if (ref.threshold === undefined) ref.threshold = 0.75;
      var item = el("div", "scene-ref-item");
      item.appendChild(el("span", "scene-ref-name", ref.name));
      if (ref._thumb) {
        var scThumbWrap = el("span", "param-value template-upload-info");
        var scThumb = document.createElement("img");
        scThumb.decoding = "async";
        scThumb.className = "ss-sample-thumb";
        scThumb.src = ref._thumb;
        scThumb.alt = "Scene sample";
        if (ref._thumbRegion) scThumb.title = ref._thumbRegion;
        scThumb.addEventListener("click", function () {
          SS.openSampleModal({ mode: "view", title: ref.name || "Scene sample", dataUrl: ref._thumb });
        });
        scThumbWrap.appendChild(scThumb);
        item.appendChild(scThumbWrap);
      }
      item.appendChild(refTimeChip(ref.timestamp));
      var threshSlider = document.createElement("input");
      threshSlider.type = "range";
      threshSlider.min = "0.50";
      threshSlider.max = "1.00";
      threshSlider.step = "0.01";
      threshSlider.className = "scene-ref-thresh";
      threshSlider.setAttribute("aria-label", "Threshold for " + ref.name);
      asPercent(threshSlider);
      var threshVal = el("span", "param-value", formatSliderValue(threshSlider, ref.threshold));
      rangeReadoutEdit(threshSlider, threshVal);
      setRangeValue(threshSlider, ref.threshold);
      threshSlider.addEventListener("input", (function (idx) {
        return function () {
          state.sceneReferences[idx].threshold = parseFloat(threshSlider.value);
          threshVal.textContent = formatSliderValue(threshSlider);
        };
      })(i));
      item.appendChild(threshSlider);
      item.appendChild(threshVal);
      var rmBtn = el("button", "btn btn-small", "\u00d7");
      rmBtn.addEventListener("click", function () {
        state.sceneReferences.splice(i, 1);
        renderWorkflowParams();
      });
      item.appendChild(rmBtn);
      sceneList.appendChild(item);
    });
    container.appendChild(sceneList);
    var addScRow = tagRow(el("div", "param-row"), "scene", "scene_references");
    addScRow.appendChild(el("span", "param-label", paramLabel("scene", "scene_references")));
    var addScCtrl = el("div", "param-control");
    var scNameInp = textInput("paramSceneName", "e.g. menu, gameplay");
    addScCtrl.appendChild(scNameInp);
    var scCapBtn = el("button", "btn btn-small", "Capture");
    scCapBtn.addEventListener("click", function () {
      var nameEl = qs("#paramSceneName");
      var name = nameEl ? nameEl.value.trim() : "";
      if (!name) { showToast("Enter a scene name"); return; }
      // Underscore fields are display-only; gather strips them before the server sees
      // refs.
      var scSnap = captureRefSnapshot(state.currentTimestamp);
      state.sceneReferences.push({
        name: name,
        timestamp: state.currentTimestamp,
        threshold: 0.75,
        _thumb: scSnap && scSnap.dataUrl,
        _thumbRegion: scSnap && scSnap.region,
      });
      renderWorkflowParams();
      showToast("Scene '" + name + "' at " + formatTime(state.currentTimestamp, { decimals: 1 }));
    });
    addScCtrl.appendChild(scCapBtn);
    addScRow.appendChild(addScCtrl);
    container.appendChild(addScRow);
    schemaRow(container, "scene", "min_hold", "paramSceneMinHold");
    intervalSlot("scene", "paramSceneInterval");
  }

  // DOM-only param inputs snapshot by tool-prefixed id across rebuilds; multitool steps
  // (positional ids) self-restore.
  var _MT_STEP_ID = /_mt\d+$/;

  function _paramControlValue(el) {
    return el.type === "checkbox" ? el.checked : el.value;
  }

  // The id'd form controls under `root` that participate in save/restore/reset.
  function _paramControls(root) {
    var out = [];
    var nodes = root.querySelectorAll("[id]");
    for (var i = 0; i < nodes.length; i++) {
      var tag = nodes[i].tagName;
      if (tag !== "INPUT" && tag !== "SELECT" && tag !== "TEXTAREA") continue;
      if (_MT_STEP_ID.test(nodes[i].id)) continue;
      out.push(nodes[i]);
    }
    return out;
  }

  function _snapshotParamValues() {
    var map = {};
    ["#workflowParams", "#workflowIntervalSlot"].forEach(function (id) {
      var root = qs(id);
      if (!root) return;
      _paramControls(root).forEach(function (el) {
        map[el.id] = _paramControlValue(el);
      });
    });
    return map;
  }

  function _mergeParamMap(target, src) {
    Object.keys(src).forEach(function (id) { target[id] = src[id]; });
  }

  function _restoreParamValues(map) {
    Object.keys(map).forEach(function (id) {
      var el = document.getElementById(id);
      if (!el) return;
      var tag = el.tagName;
      if (tag !== "INPUT" && tag !== "SELECT" && tag !== "TEXTAREA") return;
      var saved = map[id];
      if (el.type === "checkbox") {
        if (el.checked === saved) return;
        el.checked = saved;
      } else if (el.type === "hidden" && el.parentNode
                 && el.parentNode.classList.contains("cg-segtrack")) {
        // Capsule visuals are CSS off the track, so el.value alone desyncs; apply* also
        // re-toggles rows.
        if (el.value === String(saved)) return;
        if (id === "paramColorMode") applyColorMode(id, saved);
        else segTrackSetValue(el.parentNode, saved);
      } else {
        if (el.value === String(saved)) return;
        if (el.type === "range") setRangeValue(el, saved);
        else el.value = saved;
      }
      // Fire input for readouts and model view, change for change-only listeners (numbers
      // operator row).
      el.dispatchEvent(new Event("input", { bubbles: true }));
      el.dispatchEvent(new Event("change", { bubbles: true }));
    });
  }

  // Only SS.setTargetColor repaints the swatch, hex field and palette; feed it the restored
  // values.
  function _restoreColorTarget() {
    if (state.activeWorkflow !== "color") return;
    var c = SS.getColorHiddenInputs();
    if (!c) return;
    SS.setTargetColor(
      numberOrDefault(c.h.value, 90), numberOrDefault(c.s.value, 200), numberOrDefault(c.v.value, 200)
    );
  }

  // `opts.defaults` skips the restore; task restore writes its own saved params next.
  function renderWorkflowParams(opts) {
    // Rows read labels and defaults from the catalog; the boot fetch renders once it lands.
    if (!state.toolsLoaded) return;
    if (state.shapeDraw && state.activeWorkflow !== "shape") SS.cancelShapeDraw();
    _mergeParamMap(state.paramValues, _snapshotParamValues());
    _renderWorkflowParamsBuild();
    // Defaults are read off the just-built panel, not a second table that could drift.
    _mergeParamMap(state.paramDefaults, _snapshotParamValues());
    if (!(opts && opts.defaults)) {
      _restoreParamValues(state.paramValues);
      _restoreColorTarget();
    }
    updateParamResetButtons();
    // Not <label for>: a label click would then change the value.
    qsa("#workflowParams .param-row").forEach(function (row) {
      var label = row.querySelector(".param-label");
      if (label) labelFields(row, label.firstChild.textContent);
    });
  }

  // ---- Reset-to-default ----
  // Per row, not control: the Range row's two inputs are one parameter.
  function _buildParamResetButton(row) {
    var btn = el("button", "param-reset hidden");
    btn.type = "button";
    var icon = iconMaskSpan("arrow-path", { className: "param-reset-icon" });
    btn.appendChild(icon);
    btn.addEventListener("click", function () {
      var map = {};
      _paramControls(row).forEach(function (c) {
        if (state.paramDefaults[c.id] !== undefined) map[c.id] = state.paramDefaults[c.id];
      });
      // No _restoreColorTarget: the H/S/V inputs sit outside any .param-row.
      _restoreParamValues(map);
      updateParamResetButtons();
    });
    return btn;
  }

  function _syncParamResetButton(row) {
    var ctrl = row.querySelector(".param-control");
    if (!ctrl) return;
    var btn = row.querySelector(".param-reset");
    var eligible = _paramControls(row).filter(function (c) {
      return state.paramDefaults[c.id] !== undefined;
    });
    if (!eligible.length) {
      if (btn) btn.parentNode.removeChild(btn);
      return;
    }
    var changed = eligible.some(function (c) {
      return _paramControlValue(c) !== state.paramDefaults[c.id];
    });
    if (!btn) {
      btn = _buildParamResetButton(row);
      ctrl.appendChild(btn);
    }
    var tip = "Reset to default";
    if (eligible.length === 1 && eligible[0].type !== "checkbox") {
      tip += " (" + formatSliderValue(eligible[0], state.paramDefaults[eligible[0].id]) + ")";
    }
    btn.setAttribute("data-tooltip", tip);
    btn.setAttribute("aria-label", tip);
    btn.classList.toggle("hidden", !changed);
  }

  function updateParamResetButtons() {
    var container = qs("#workflowParams");
    if (container) {
      _paramRows(container).forEach(_syncParamResetButton);
    }
    // The interval control has no .param-row wrapper, so it is its own row.
    var slot = qs("#workflowIntervalSlot");
    if (slot) _syncParamResetButton(slot);
    _syncAdvancedChanged();
  }

  function _paramRows(container) {
    return Array.prototype.slice.call(container.querySelectorAll(".param-row"));
  }

  // One delegated pair per stable container (like initCalibration) catches hand-assembled
  // rows too.
  function initParamResets() {
    ["workflowParams", "workflowIntervalSlot"].forEach(function (id) {
      var container = qs("#" + id);
      if (!container) return;
      container.addEventListener("input", updateParamResetButtons);
      container.addEventListener("change", updateParamResetButtons);
    });
  }

  function _renderWorkflowParamsBuild() {
    var container = qs("#workflowParams");
    container.innerHTML = "";
    SS.setColorHiddenInputs(null);
    hideToolInfoTooltip(true); // also unpins
    var slotEl = qs("#workflowIntervalSlot");
    if (slotEl) slotEl.innerHTML = "";
    var type = state.activeWorkflow;

    var regionPickerWrap = qs("#runRegionPicker");
    // Multitool uses per-step regions; boundary is full-frame only — both hide
    // the global region picker.
    if (regionPickerWrap) {
      regionPickerWrap.style.display =
        type === "multitool" || type === "boundary" || type === "attention"
          ? "none" : "";
    }

    if (type === "multitool") {
      SS.renderMultitoolParams(container);
      intervalSlot("multitool", "paramMultitoolInterval");
    }
    else if (type === "color") renderColorParams(container);
    else if (type === "change") {
      schemaRow(container, "change", "threshold", "paramChangeThresh");
      schemaRow(container, "change", "noise_threshold", "paramChangeNoise");
      intervalSlot("change", "paramChangeInterval");
      schemaRow(container, "change", "min_hold", "paramChangeMinHold");
    }
    else if (type === "similarity") renderSimilarityParams(container);
    else if (type === "text") renderTextParams(container);
    else if (type === "numbers") renderNumbersParams(container);
    else if (type === "timelapse") renderTimelapseParams(container);
    else if (type === "template") renderTemplateParams(container);
    else if (type === "shape") renderShapeParams(container);
    else if (type === "flow") {
      schemaRow(container, "flow", "magnitude_threshold", "paramFlowMag");
      intervalSlot("flow", "paramFlowInterval");
      schemaRow(container, "flow", "min_hold", "paramFlowMinHold");
    }
    else if (type === "scene") renderSceneParams(container);
    else if (type === "inactivity") {
      schemaRow(container, "inactivity", "threshold", "paramInactThresh");
      schemaRow(container, "inactivity", "min_duration", "paramInactMinDur");
      intervalSlot("inactivity", "paramInactInterval");
    }
    else if (type === "boundary") {
      // Metric: Auto sends nothing (server default, currently Hybrid); pHash is the v1
      // spike detector.
      var metricSel = document.createElement("select");
      metricSel.id = "paramBoundaryMetric";
      [["", "Auto"], ["scene", "Scene"], ["phash", "pHash"], ["hybrid", "Hybrid"]].forEach(function (pair) {
        var opt = el("option", null, pair[1]);
        opt.value = pair[0];
        metricSel.appendChild(opt);
      });
      labeledRow(container, "boundary", "metric", metricSel);
      // Full phash Hamming span (0..64); drives the pHash metric and Hybrid's spike check.
      schemaRow(container, "boundary", "threshold", "paramBoundaryThresh");
      schemaRow(container, "boundary", "min_gap", "paramBoundaryMinGap");
      intervalSlot("boundary", "paramBoundaryInterval");
    }
    else if (type === "attention") {
      // Peak-jump distance as a fraction of the screen diagonal, and the EMA smoothing
      // alpha.
      schemaRow(container, "attention", "shift_threshold", "paramAttnShift");
      schemaRow(container, "attention", "ema_alpha", "paramAttnSmooth");
      // Faces at 0 disables the Haar channel.
      schemaRow(container, "attention", "weight_spectral", "paramAttnWSpectral");
      schemaRow(container, "attention", "weight_contrast", "paramAttnWContrast");
      schemaRow(container, "attention", "weight_motion", "paramAttnWMotion");
      schemaRow(container, "attention", "weight_face", "paramAttnWFace");
      schemaRow(container, "attention", "center_bias", "paramAttnCenterBias");
      intervalSlot("attention", "paramAttnInterval");
    }

    if (type !== "timelapse") {
      var eventLabel = textInput("paramEventLabel", "e.g. low_health");
      eventLabel.className = "param-input-half";
      labeledRow(container, type, "event_label", eventLabel);
      // Boundary and attention emit transitions, not detections, so "Detect first" doesn't
      // apply.
      if (type !== "boundary" && type !== "attention") {
        labeledRow(container, type, "detect_first", checkboxInput("paramDetectFirst"));
      }
    }
    groupAdvanced(container);

    // Timelapse has no scan modes; boundary runs its own coarse pass. Multitool skips this.
    var scanPicker = type === "multitool" ? null : qs("#runScanModePicker");
    if (scanPicker) {
      scanPicker.style.display = toolSupportsFastScan(type) ? "" : "none";
    }
    var scanBtn = scanPicker && scanPicker.querySelector(".scan-toggle-btn");
    if (scanBtn && scanBtn._updateScanState) scanBtn._updateScanState();

    // Every multitool mutation lands here; task-import and reorder paths skip updateRunButton.
    updateRunButton();
    _updateOverlayUi();
    refreshModelView();
    updateCalibrationVisibility();
    // Drop stale scores before the new evaluation; renderCalibration() resets
    // calibrationGreen synchronously.
    state.calibrationResult = null;
    renderCalibration();
    if (!state.suppressCalibrationRefresh) refreshCalibration();
  }

  // Click-to-seek reference timestamp chip shared by every capturing tool; `textId` marks
  // the in-place-updated span.
  function refTimeChip(seconds, textId) {
    var wrap = el("span", "param-value param-value--ref");
    var text = el("span", null, formatTime(seconds, { decimals: 1 }));
    if (textId) text.id = textId;
    wrap.appendChild(text);

    var btn = el("button", "ref-seek-btn");
    btn.type = "button";
    btn.setAttribute("data-tooltip", "Jump to this frame");
    btn.setAttribute("aria-label", "Jump to this frame");
    var icon = iconMaskSpan("arrow-up-right", { className: "ref-seek-icon" });
    btn.appendChild(icon);
    btn.addEventListener("click", function () {
      loadFrame(seconds);
    });
    wrap.appendChild(btn);
    return wrap;
  }

  function addParamRow(container, label, control, valueDisplayId) {
    var row = el("div", "param-row");
    row.appendChild(el("span", "param-label", label));
    var ctrl = el("div", "param-control");
    ctrl.appendChild(control);
    if (valueDisplayId) {
      var valSpan = el("span", "param-value");
      valSpan.id = valueDisplayId;
      valSpan.textContent = formatSliderValue(control);
      ctrl.appendChild(valSpan);
      if (control.type === "range") rangeReadoutEdit(control, valSpan);
      control.addEventListener("input", function () {
        valSpan.textContent = formatSliderValue(control);
        if (state.activeWorkflow === "color" && control.id && control.id.startsWith("paramColor")) {
          SS.updateColorPreview();
        }
        refreshModelView({ debounce: true });
      });
    } else {
      control.addEventListener("input", function () {
        refreshModelView({ debounce: true });
      });
    }
    row.appendChild(ctrl);
    container.appendChild(row);
    return row;
  }

  SS.initParamResets = initParamResets;
  SS.paramSpec = paramSpec;
  SS.panelRows = panelRows;
  SS.readPanel = readPanel;
  SS.paramDefault = paramDefault;
  SS.paramLabel = paramLabel;
  SS.paramHelp = paramHelp;
  SS.schemaRow = schemaRow;
  SS.tagRow = tagRow;
  SS.groupAdvanced = groupAdvanced;
  SS.refTimeChip = refTimeChip;
  SS.renderWorkflowParams = renderWorkflowParams;
  SS.installUploadedRef = installUploadedRef;
  SS.updateParamResetButtons = updateParamResetButtons;
})();
