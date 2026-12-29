/* clipgen shared settings modal — settings-modal.js
 *
 * Exposes window.openSettingsModal({ initialTab, focusSetting, onSave, onReset }).
 * Loaded on every frontend page that needs the settings UI.
 *
 * A sidebar lists one page per `tab` named in /api/settings (backed by
 * config.STUDIO_SETTINGS), in PAGES order under section headings.
 * Within a page, `group` labels are preserved as sub-headings.
 */

(function () {
  // Sidebar pages in order: the settings `tab`, its nav section, its icon.
  var PAGES = [
    { name: "General", section: "App", icon: "octicon/sliders-16" },
    { name: "Display", section: "App", icon: "octicon/eye-16" },
    { name: "Accessibility", section: "App", icon: "octicon/accessibility-16" },
    { name: "Hotkeys", section: "App", icon: "octicon/command-palette-16" },
    { name: "Collaboration", section: "App", icon: "octicon/people-16" },
    { name: "Video & Clips", section: "Tools", icon: "octicon/video-16" },
    { name: "Screenspace", section: "Tools", icon: "octicon/device-desktop-16" },
    { name: "Transcription", section: "AI", icon: "octicon/quote-16" },
    { name: "Summaries", section: "AI", icon: "octicon/note-16" },
    { name: "Models", section: "AI", icon: "octicon/ai-model-16" },
  ];
  // Shaped like /api/settings records; `key` is the localStorage key, absent at the default.
  var BROWSER_PAGE = "Accessibility";
  var BROWSER_SETTINGS = [
    {
      name: "HIGH_CONTRAST", key: CONTRAST_STORAGE_KEY, apply: applyContrast,
      tab: BROWSER_PAGE, group: "Vision", type: "select", label: "High contrast",
      description: "Stronger text, borders and focus outlines.",
      options: ["system", "on", "off"],
      optionLabels: { system: "Follow system", on: "On", off: "Off" },
      default: "system",
    },
    {
      name: "TEXT_SIZE", key: TEXT_SIZE_STORAGE_KEY, apply: applyTextSize,
      tab: BROWSER_PAGE, group: "Vision", type: "select", label: "Text size",
      description: "Larger text and spacing on every page.",
      options: ["default", "large", "larger", "largest"],
      optionLabels: { default: "Default", large: "Large", larger: "Larger", largest: "Largest" },
      default: "default",
    },
    {
      name: "COLOR_BLIND_SAFE", key: CVD_STORAGE_KEY, apply: applyCvd,
      tab: BROWSER_PAGE, group: "Vision", type: "bool", label: "Color-blind safe colors",
      description: "Blue and orange replace green and red.",
      default: false,
    },
    {
      name: "REDUCE_MOTION", key: MOTION_STORAGE_KEY, apply: applyMotion,
      tab: BROWSER_PAGE, group: "Motion", type: "select", label: "Reduce motion",
      description: "Stops animations, page fades and looping previews.",
      options: ["system", "on"],
      optionLabels: { system: "Follow system", on: "On" },
      default: "system",
    },
  ];
  // A tab the list above does not know still gets a page.
  var OTHER_SECTION = "More";
  var OTHER_ICON = "octicon/gear-16";

  var _root = null;
  var _tabsEl = null;
  var _panelsEl = null;
  var _titleEl = null;
  var _statusEl = null;
  var _actionsEl = null;
  var _settings = null;
  var _activeTab = "General";
  var _saveTimer = null;
  var _opts = {};
  var _modelsCache = null;
  var _modelsCachePromise = null;
  // Running model downloads by key; a rebuilt row joins the existing poll.
  var _downloadWatch = {};
  // The Models tab's block refresh, set when the block is built.
  var _llmBlockRefresh = null;
  // Models tab view state; rebuilt with the block on every render.
  var _mv = null;
  var _redactBlockRefresh = null;
  var _closeTimer = null;
  // Titlecard/endcard picker state (shared by the title + end pickers).
  var _cardsCache = null;
  var _cardsCachePromise = null;
  var _cardPickers = [];
  // Desktop-only footer button; built after load, once the server says native window.
  var _revealBtn = null;
  var _SAMPLE_TITLE_TEXT = "Sample description";

  // Settings and models live at the combined-app root, not a page prefix.
  var API_ROOT = "/api";

  // The page's wireSettingsButton options; every open inherits them.
  var _pageOpts = {};
  // Set by a switch toggle; other saves leave the AI group out.
  var _aiDirty = false;
  // Setting name -> JSON of the value the server holds; a save sends what differs.
  var _sent = {};
  // Set by a sharing edit; other saves leave the host-only Sharing group out.
  var _collabDirty = false;
  // Setting name -> JSON of a value the server refused; saves skip it until edited.
  var _rejected = {};
  // The open confirm layer, if any.
  var _confirmEl = null;
  var _confirmReturn = null;
  var HOST_ONLY_NOTE = "Only the host computer can change this.";
  var HOST_MODELS_NOTE = "Only the host computer can change models.";
  // Survives the reload a switch toggle triggers; names the tab to reopen.
  var REOPEN_KEY = "clipgen-settings-reopen";
  var AI_SWITCHES = {
    ai: { setting: "AI_ENABLED", title: "AI features" },
    transcription: { setting: "AI_TRANSCRIPTION_ENABLED", title: "Transcription" },
  };

  // Reads the loaded settings, not the page flag: the modal holds fresher state.
  function _aiBlocked(kind) {
    var sw = AI_SWITCHES[kind];
    var s = sw && _findSetting(sw.setting);
    return !!s && s.value === false;
  }

  // Jump to General and land on the switch that greys the caller.
  function _showAiSwitch(kind) {
    _switchTab("General");
    _focusSetting(AI_SWITCHES[kind].setting);
  }

  function _focusSetting(name) {
    var row = _panelsEl.querySelector('.settings-row[data-setting="' + name + '"]');
    if (!row) return;
    var adv = row.closest(".settings-advanced");
    if (adv) _setAdvancedOpen(adv, true);
    if (row.scrollIntoView) row.scrollIntoView({ block: "center" });
    row.classList.add("settings-row--flash");
    setTimeout(function () { row.classList.remove("settings-row--flash"); }, 1600);
  }

  // "Grayed settings need X." plus a link to the switch.
  function _aiNote(kind) {
    var note = el("div", "settings-ai-note");
    note.appendChild(document.createTextNode(
      "Grayed settings need " + AI_SWITCHES[kind].title + ". "));
    var link = el("button", "settings-ai-link", "Turn on in General");
    link.type = "button";
    link.addEventListener("click", function () { _showAiSwitch(kind); });
    note.appendChild(link);
    return note;
  }

  function _lockRow(row, kind) {
    row.classList.add("settings-row--ai-off");
    row.setAttribute("data-ai-locked", kind);
    var controls = row.querySelectorAll("input, select, textarea, button");
    for (var i = 0; i < controls.length; i++) controls[i].disabled = true;
  }

  function _rowLocked(node) {
    while (node && node !== _panelsEl) {
      if (node.getAttribute && node.getAttribute("data-ai-locked")) return true;
      node = node.parentNode;
    }
    return false;
  }

  // A browser on another computer; host-only controls show read-only.
  function _isGuest() {
    return document.documentElement.hasAttribute("data-collab-guest");
  }

  // Guest view of a host-only row: controls off, note under *noteParent*.
  function _guestLock(row, noteParent) {
    var controls = row.querySelectorAll("input, select, textarea, button");
    for (var i = 0; i < controls.length; i++) controls[i].disabled = true;
    noteParent.appendChild(el("div", "settings-label-desc", HOST_ONLY_NOTE));
  }

  // One confirm for destructive actions and downloads; a *detail* node marks a download.
  function _confirm(message, actionLabel, onYes, detail) {
    _closeConfirm();
    var panel = _root && _root.querySelector(".settings-panel");
    if (!panel) return;
    var layer = el("div", "settings-confirm");
    var card = el("div", "settings-confirm-card");
    card.setAttribute("role", "alertdialog");
    card.setAttribute("aria-modal", "true");
    card.setAttribute("aria-label", message);
    card.appendChild(el("p", "settings-confirm-text", message));
    if (detail) card.appendChild(detail);
    var buttons = el("div", "settings-confirm-actions");
    var cancel = el("button", "btn btn-small", "Cancel");
    cancel.type = "button";
    var yes = el("button", "btn btn-small settings-confirm-yes" +
      (detail ? " settings-confirm-yes--go" : ""), actionLabel);
    yes.type = "button";
    buttons.appendChild(cancel);
    buttons.appendChild(yes);
    card.appendChild(buttons);
    layer.appendChild(card);
    cancel.addEventListener("click", _closeConfirm);
    yes.addEventListener("click", function () {
      _closeConfirm();
      onYes();
    });
    layer.addEventListener("click", function (e) {
      if (e.target === layer) _closeConfirm();
    });
    _confirmReturn = document.activeElement;
    panel.appendChild(layer);
    _confirmEl = layer;
    // Cancel takes focus, so a stray Enter keeps the data.
    cancel.focus();
  }

  function _closeConfirm() {
    if (!_confirmEl) return;
    _confirmEl.remove();
    _confirmEl = null;
    var back = _confirmReturn;
    _confirmReturn = null;
    if (back && back.focus && document.body.contains(back)) back.focus();
  }

  // Count and size of one switch's downloaded models, with a Remove action.
  function _buildModelUsage(kind) {
    var line = el("div", "settings-ai-usage");
    var text = el("span", "settings-ai-usage-text", "Checking downloaded models\u2026");
    line.appendChild(text);
    var removeBtn = el("button", "btn btn-small", "Remove");
    removeBtn.type = "button";
    removeBtn.classList.add("hidden");
    // Removing touches the host's disk; a guest only sees the count.
    if (!_isGuest()) line.appendChild(removeBtn);

    function refresh() {
      apiGet(API_ROOT + "/models/downloaded").then(function (data) {
        var use = (data && data[kind]) || { count: 0, bytes: 0 };
        if (!use.count) {
          text.textContent = "No downloaded models.";
          removeBtn.classList.add("hidden");
          return;
        }
        text.textContent = use.count + (use.count === 1 ? " downloaded model, " : " downloaded models, ") +
          formatModelSize(Math.round(use.bytes / 1048576)) + ".";
        removeBtn.classList.remove("hidden");
        removeBtn.disabled = false;
      }).catch(function () {
        text.textContent = "Model status unavailable.";
      });
    }

    removeBtn.addEventListener("click", function () {
      var what = kind === "transcription" ? "Whisper models" : "AI and Redact models";
      _confirm("Remove the downloaded " + what + " from this computer?", "Remove", function () {
        removeBtn.disabled = true;
        apiDelete(API_ROOT + "/models/downloaded/" + kind).then(function () {
          _setStatus("Models removed");
          refresh();
          _refreshLlmViews();
        }).catch(function (err) {
          removeBtn.disabled = false;
          _setStatus((err && err.serverMessage) || "Remove failed");
        });
      });
    });
    refresh();
    return line;
  }

  // The switch card: title, what it turns off, toggle, and its downloaded models.
  function _buildAiSwitchRow(s) {
    var kind = s.kind || "ai";
    var row = el("div", "settings-row settings-row-stacked settings-ai-switch");
    if (_isChanged(s)) row.classList.add("settings-changed");
    row.setAttribute("data-setting", s.name);
    var head = el("div", "settings-ai-switch-head");
    head.appendChild(el("div", "settings-ai-switch-title", s.label));
    var toggle = document.createElement("input");
    toggle.type = "checkbox";
    toggle.className = "settings-toggle";
    toggle.checked = !!s.value;
    toggle.setAttribute("aria-label", s.label);
    toggle.addEventListener("change", function () {
      s.value = toggle.checked;
      _aiDirty = true;
      toggle.disabled = true;
      // Answering here also answers the Start overlay's first-run question.
      var asked = _findSetting("AI_CHOICE_MADE");
      if (asked) asked.value = true;
      // Save now, then reload so every page element picks up the new state.
      if (_saveTimer) clearTimeout(_saveTimer);
      _save(function (saved) {
        if (!saved) {
          s.value = !toggle.checked;
          toggle.checked = s.value;
          toggle.disabled = false;
          return;
        }
        try { sessionStorage.setItem(REOPEN_KEY, "General"); } catch (_e) { /* private mode */ }
        window.location.reload();
      });
    });
    head.appendChild(toggle);
    row.appendChild(head);
    row.appendChild(el("div", "settings-label-desc", s.description));
    row.appendChild(_buildModelUsage(kind));
    if (s.hostOnly && _isGuest()) _guestLock(row, row);
    return row;
  }

  // Agent access card: what an agent may do, the toggle, and how to connect one.
  function _buildAgentSwitchRow(s) {
    var row = el("div", "settings-row settings-row-stacked settings-ai-switch");
    if (_isChanged(s)) row.classList.add("settings-changed");
    row.setAttribute("data-setting", s.name);
    var head = el("div", "settings-ai-switch-head");
    head.appendChild(el("div", "settings-ai-switch-title", s.label));
    var toggle = document.createElement("input");
    toggle.type = "checkbox";
    toggle.className = "settings-toggle";
    toggle.checked = !!s.value;
    toggle.setAttribute("aria-label", s.label);
    toggle.addEventListener("change", function () {
      s.value = toggle.checked;
      toggle.disabled = true;
      // Save now, then reload so the activity chip appears or goes.
      if (_saveTimer) clearTimeout(_saveTimer);
      _save(function (saved) {
        if (!saved) {
          s.value = !toggle.checked;
          toggle.checked = s.value;
          toggle.disabled = false;
          return;
        }
        try { sessionStorage.setItem(REOPEN_KEY, "General"); } catch (_e) { /* private mode */ }
        window.location.reload();
      });
    });
    head.appendChild(toggle);
    row.appendChild(head);
    row.appendChild(el("div", "settings-label-desc", s.description));
    var connect = el("div", "settings-agent-connect hidden");
    row.appendChild(connect);
    if (s.hostOnly && _isGuest()) _guestLock(row, row);

    // Past any real cursor: the card wants the state, not the activity list.
    apiGet(API_ROOT + "/agent/status?since=2147483647").then(function (data) {
      if (!data || !data.ok) return;
      if (data.forced) {
        // A --serve or --mcp run holds access on until it ends.
        toggle.checked = true;
        toggle.disabled = true;
        row.appendChild(el("div", "settings-label-desc", "On for this run: clipgen was started for an agent."));
      }
      if (!data.access) return;
      connect.appendChild(el("div", "settings-label-desc", "Give your agent this MCP server command:"));
      var line = el("div", "settings-agent-command");
      line.appendChild(el("code", "settings-agent-command-text cg-mono", data.command));
      var copyBtn = el("button", "btn btn-small", "Copy");
      copyBtn.type = "button";
      copyBtn.addEventListener("click", function () {
        clipgenCopyText(data.command).then(function () {
          _setStatus("Command copied");
        }).catch(function () {
          _setStatus("Copy failed; select the text instead");
        });
      });
      line.appendChild(copyBtn);
      connect.appendChild(line);
      connect.classList.remove("hidden");
    }).catch(function () { /* the switch still works without the extras */ });
    return row;
  }

  var FIT_LABELS = { tight: "Tight", too_big: "Too large" };

  // Plain-text fit verdict from the server; a comfortable fit says nothing.
  function _fitNote(model, isReco) {
    var fit = model.fit || {};
    var label = isReco ? "Recommended" : FIT_LABELS[fit.level];
    if (!label) return null;
    var note = el("span", "settings-model-fit", label);
    if (isReco) note.classList.add("settings-model-fit--reco");
    else if (fit.level === "too_big") note.classList.add("settings-model-fit--warn");
    if (fit.need_mb) {
      note.title = "Needs about " + formatModelSize(fit.need_mb) + ", " +
        formatModelSize(fit.usable_mb) + " usable";
    }
    return note;
  }

  function _hardwareSummary(hw) {
    var parts = [];
    if (hw.chip) parts.push(hw.chip);
    if (hw.memory_mb) {
      parts.push(formatModelSize(hw.memory_mb).replace(".0 GB", " GB") +
        (hw.unified_memory ? " unified memory" : " RAM"));
    }
    if (hw.cpu_count) parts.push(hw.cpu_count + " cores");
    return parts.length ? parts.join(" \u00b7 ") : "This machine";
  }

  function _fetchModels() {
    if (_modelsCache) return Promise.resolve(_modelsCache);
    if (_modelsCachePromise) return _modelsCachePromise;
    _modelsCachePromise = apiGet(API_ROOT + "/models")
      .then(function (data) {
        // Cache only when the AI server answered; otherwise retry on the next open.
        if (data && data.ok && !(data.llm && data.llm.available === false)) {
          _modelsCache = data;
        } else {
          _modelsCachePromise = null;
        }
        return data;
      })
      .catch(function () { _modelsCachePromise = null; return null; });
    return _modelsCachePromise;
  }

  function _invalidateModels() {
    _modelsCache = null;
    _modelsCachePromise = null;
  }

  // Refetch once and repaint both model blocks.
  function _refreshLlmViews() {
    _invalidateModels();
    if (_llmBlockRefresh) _llmBlockRefresh();
    if (_redactBlockRefresh) _redactBlockRefresh();
  }

  // Start or join a download; spec is {key, startUrl, body, statusUrl, label, iconOnly}.
  function _watchDownload(spec, onProgress) {
    var watch = _downloadWatch[spec.key];
    if (watch) { watch.listeners.push(onProgress); return; }
    watch = { listeners: [onProgress] };
    _downloadWatch[spec.key] = watch;

    function emit(st) {
      for (var i = 0; i < watch.listeners.length; i++) watch.listeners[i](st);
    }
    function finish(st) {
      delete _downloadWatch[spec.key];
      emit(st);
      if (st.succeeded) _refreshLlmViews();
    }
    function fail(error) {
      finish({ done: true, succeeded: false, error: error || "Download failed" });
    }

    apiPost(spec.startUrl, spec.body).then(function (data) {
      if (!data || !data.ok) { fail(data && data.error); return; }
      if (data.installed) { finish({ done: true, succeeded: true }); return; }
      var misses = 0;
      function miss() {
        if (++misses < 20) return;
        poller.stop();
        fail();
      }
      var poller = createPoller(function () {
        return apiGet(spec.statusUrl)
          .then(function (st) {
            if (!st || !st.ok || !st.found) { miss(); return; }
            misses = 0;
            if (st.done) { poller.stop(); finish(st); } else emit(st);
          })
          .catch(miss);
      }, 1000, { runImmediately: true, label: spec.label });
      poller.start();
    }).catch(function () { fail(); });
  }

  // Only catalog models carry a source page; the rest get no link at all.
  function _modelLinkButton(model) {
    if (!model.model_url) return null;
    var link = el("a", "settings-llm-model-reveal");
    link.href = model.model_url;
    link.target = "_blank";
    link.rel = "noopener noreferrer";
    link.title = "View this model on Hugging Face";
    link.setAttribute("aria-label", "View this model on Hugging Face");
    link.appendChild(
      el("span", "settings-llm-model-icon settings-llm-model-icon--link")
    );
    return link;
  }

  // Same width with or without a link, so the columns to its right line up.
  function _modelLinkSlot(model) {
    var slot = el("span", "settings-llm-model-link-slot");
    var link = _modelLinkButton(model);
    if (link) slot.appendChild(link);
    return slot;
  }

  function _downloadedState() {
    var done = el("span", "settings-llm-model-state");
    done.appendChild(el("span", "settings-llm-model-icon settings-llm-model-icon--done"));
    done.appendChild(document.createTextNode("Downloaded"));
    return done;
  }

  // Download button plus in-row progress bar; rejoins a download started before reopen.
  function _downloadAction(name, size, action, sizeMb, spec) {
    var bar = el("div", "settings-llm-model-bar");
    var fill = el("div", "settings-llm-model-bar-fill");
    bar.appendChild(fill);
    // The Models tab's rows take an icon; the Redact row keeps the labelled button.
    var dlBtn = el("button", spec.iconOnly ? "settings-llm-model-reveal " + (spec.rowClass || "settings-model-row-download") : "btn btn-small btn-icon");
    dlBtn.type = "button";
    dlBtn.appendChild(el("span", "settings-llm-model-icon " + (spec.iconClass || "settings-llm-model-icon--download")));
    if (spec.iconOnly) {
      dlBtn.title = spec.title || "Download";
      dlBtn.setAttribute("aria-label", spec.title || "Download");
    } else {
      dlBtn.appendChild(document.createTextNode("Download"));
    }
    action.appendChild(dlBtn);

    function onProgress(st) {
      if (st.done) {
        if (!st.succeeded) {
          bar.remove();
          dlBtn.disabled = false;
          size.textContent = spec.idleText != null ? spec.idleText : formatModelSize(sizeMb);
          _setStatus(st.error || "Download failed");
        }
        return;
      }
      if (st.total > 0) {
        var pct = Math.max(0, Math.min(100, Math.round((st.completed / st.total) * 100)));
        fill.style.width = pct + "%";
        size.textContent = formatModelSize(Math.round(st.completed / 1048576)) +
          " / " + formatModelSize(sizeMb);
      }
    }
    function startWatching() {
      dlBtn.disabled = true;
      name.appendChild(bar);
      _watchDownload(spec, onProgress);
    }
    // A licensed model asks first, so the license shows before any bytes move.
    dlBtn.addEventListener("click", function () {
      if (!spec.license_url) { startWatching(); return; }
      var what = spec.what + (sizeMb ? ", " + formatModelSize(sizeMb) : "");
      _confirm("Download " + what + "?", "Download", startWatching,
        _licenseLine(spec.license, spec.license_url));
    });
    // Downloads land on the host's disk; a guest gets no button.
    if (_isGuest()) dlBtn.classList.add("hidden");
    if (_aiBlocked("ai") || _isGuest()) {
      dlBtn.disabled = true;
      return dlBtn;
    }
    apiGet(spec.statusUrl)
      .then(function (st) {
        if (st && st.ok && st.found && !st.done) startWatching();
      })
      .catch(function () {});
    return dlBtn;
  }

  // "Downloading accepts the <license>." from catalog metadata, for the download confirm.
  function _licenseLine(name, url) {
    var lic = el("p", "settings-confirm-license");
    lic.appendChild(document.createTextNode("Downloading accepts the "));
    var link = el("a", "", name || "model license");
    link.href = url;
    link.target = "_blank";
    link.rel = "noopener";
    lic.appendChild(link);
    lic.appendChild(document.createTextNode("."));
    return lic;
  }

  // The Redact model: one optional download under Transcription → Redaction.
  function _buildRedactModelBlock() {
    var wrap = el("div", "settings-llm-models settings-redact-model");
    wrap.appendChild(el("div", "settings-model-note",
      "Run redaction yourself on older transcripts. Command-line runs follow this setting."));
    wrap.appendChild(el("div", "settings-group-label", "Redact model"));
    if (_aiBlocked("ai")) wrap.appendChild(_aiNote("ai"));
    if (_isGuest()) wrap.appendChild(el("div", "settings-ai-note", HOST_MODELS_NOTE));
    var list = el("div", "settings-llm-models-list");
    wrap.appendChild(list);

    function refresh() {
      _fetchModels().then(function (data) {
        list.textContent = "";
        var rd = (data && data.redact) || null;
        if (!rd) {
          list.appendChild(el("div", "settings-model-note", "Model status unavailable."));
          return;
        }
        list.appendChild(_buildRedactRow(rd));
      });
    }

    function _buildRedactRow(rd) {
      var row = el("div", "settings-llm-model-row");
      var name = el("span", "settings-llm-model-name");
      name.appendChild(el("span", "settings-llm-model-title", "Redact " + (rd.tag || "")));
      name.appendChild(el("span", "settings-llm-model-desc",
        "Finds names, contacts, addresses and ids in 27 languages. Powered by Desert Ant Labs."));
      row.appendChild(name);
      var size = el("span", "settings-llm-model-size", formatModelSize(rd.size_mb || 0));
      row.appendChild(size);
      row.appendChild(_modelLinkSlot(rd));
      var action = el("span", "settings-llm-model-action");
      row.appendChild(action);

      if (rd.installed) {
        action.appendChild(_downloadedState());
        if (_isGuest()) return row;
        var delBtn = el("button", "btn btn-small btn-icon", "Remove");
        delBtn.type = "button";
        delBtn.addEventListener("click", function () {
          var again = rd.size_mb ? " Downloading it again takes " + formatModelSize(rd.size_mb) + "." : "";
          _confirm("Remove the Redact model?" + again, "Remove", function () {
            delBtn.disabled = true;
            apiDelete(API_ROOT + "/models/redact").then(function (r) {
              if (!r || !r.ok) {
                delBtn.disabled = false;
                _setStatus((r && r.error) || "Remove failed");
                return;
              }
              _refreshLlmViews();
            }).catch(function () {
              delBtn.disabled = false;
              _setStatus("Remove failed");
            });
          });
        });
        action.appendChild(delBtn);
        return row;
      }

      _downloadAction(name, size, action, rd.size_mb || 0, {
        key: "redact",
        startUrl: API_ROOT + "/models/redact/download",
        body: {},
        statusUrl: API_ROOT + "/models/redact/download-status",
        label: "settings.redactDownload",
        what: "the Redact model",
        license: rd.license,
        license_url: rd.license_url,
      });
      return row;
    }

    _redactBlockRefresh = refresh;
    refresh();
    return wrap;
  }

  // Downloaded models, then the catalog's undownloaded ones, keyed by setting value.
  function _modelEntries(llm) {
    var suggested = llm.suggested || [];
    var byStem = {};
    for (var i = 0; i < suggested.length; i++) byStem[suggested[i].stem] = suggested[i];
    var out = [];
    var seen = {};
    var models = llm.models || [];
    for (var j = 0; j < models.length; j++) {
      var m = models[j];
      seen[m.name] = true;
      out.push({
        // Settings hold HF refs, installed entries file stems; the catalog maps them.
        value: byStem[m.name] ? byStem[m.name].name : m.name,
        stem: m.name, label: m.label, model_url: m.model_url, size_mb: m.size_mb,
        fit: m.fit, unusable: m.unusable, source: m.source, installed: true,
        vision: m.vision || {}, license: m.license, license_url: m.license_url,
      });
    }
    for (var k = 0; k < suggested.length; k++) {
      var s = suggested[k];
      if (seen[s.stem]) continue;
      out.push({
        value: s.name, stem: s.stem, label: s.label, model_url: s.model_url,
        size_mb: s.size_mb, fit: s.fit, unusable: s.unusable, installed: !!s.installed,
        vision: s.vision || {}, license: s.license, license_url: s.license_url,
      });
    }
    return out;
  }

  function _findModelEntry(value) {
    for (var i = 0; value && i < _mv.entries.length; i++) {
      var e = _mv.entries[i];
      if (e.value === value || e.stem === value) return e;
    }
    return null;
  }

  // Size in its own span, then the fit verdict when there is one.
  function _modelMeta(entry, cls) {
    var meta = el("div", cls);
    meta.appendChild(el("span", "", entry.size_mb ? formatModelSize(entry.size_mb) : ""));
    var fit = _fitNote(entry, entry.value === _mv.llm.recommended);
    if (fit) {
      if (entry.size_mb) meta.appendChild(document.createTextNode(" · "));
      meta.appendChild(fit);
    }
    return meta;
  }

  // Models tab: role tiles over Downloaded and Available columns.
  function _buildModelsBlock(slots) {
    var wrap = el("div", "settings-models");
    if (_aiBlocked("ai")) {
      wrap.classList.add("is-locked");
      wrap.appendChild(_aiNote("ai"));
    }
    if (_isGuest()) {
      wrap.classList.add("is-locked");
      wrap.appendChild(el("div", "settings-ai-note", HOST_MODELS_NOTE));
    }
    _mv = {
      wrap: wrap, slots: slots, llm: {}, entries: [], armed: null, dragValue: "", stale: false,
      reco: wrap.appendChild(el("div", "settings-models-reco")),
      tiles: wrap.appendChild(el("div", "settings-model-slots")),
      cols: wrap.appendChild(el("div", "settings-model-cols")),
    };
    _wireModelPicking(wrap);
    _llmBlockRefresh = _refreshModelsBlock;
    _refreshModelsBlock();
    return wrap;
  }

  function _refreshModelsBlock() {
    var view = _mv;
    _fetchModels().then(function (data) {
      // A re-render replaced the block while the fetch was out.
      if (view !== _mv) return;
      view.llm = (data && data.llm) || {};
      view.redact = (data && data.redact) || {};
      view.entries = _modelEntries(view.llm);
      _paintModels();
    });
  }

  // A repaint mid-drag would drop the drag source; dragend repaints instead.
  function _paintModels() {
    if (_mv.dragValue) { _mv.stale = true; return; }
    _mv.stale = false;
    var armed = _mv.armed;
    _paintModelReco();
    _paintModelSlots();
    _paintModelCols();
    // A finished download repaints; the pick in progress survives it.
    if (armed && armed.model && !_findModelEntry(armed.model)) armed = null;
    _armModelPick(armed);
  }

  // The machine, the catalog pick that fits it, and any caveats.
  function _paintModelReco() {
    var llm = _mv.llm;
    var box = _mv.reco;
    box.textContent = "";
    var hw = llm.hardware || {};
    var line = el("div", "settings-models-reco-line");
    line.appendChild(el("span", "settings-models-reco-icon"));
    line.appendChild(el("span", "", _hardwareSummary(hw)));
    box.appendChild(line);
    var pick = null;
    var suggested = llm.suggested || [];
    for (var i = 0; i < suggested.length; i++) {
      if (suggested[i].name === llm.recommended) pick = suggested[i];
    }
    // Every applicable caveat shows; the GPU note must not hide a fit problem.
    var notes = [];
    // A stopped server needs no note: the first AI request starts it.
    var status = clipgenLlmStatus(llm);
    if (status.state === "missing") {
      notes.push(status.message + (status.hint.length ? " " + status.hint[0] : ""));
    }
    if (!pick && hw.memory_mb) notes.push("No catalog model fits this machine.");
    if (hw.note) notes.push(hw.note);
    if (pick) {
      line.appendChild(el("span", "settings-models-reco-pick", "Recommended: " + pick.label));
      var current = _findSetting("LLM_SUMMARY_MODEL");
      var inUse = !!current && current.value === pick.name;
      var useBtn = el("button", "btn btn-small", inUse ? "In use" : "Use recommended");
      useBtn.type = "button";
      useBtn.disabled = inUse || _aiBlocked("ai");
      useBtn.addEventListener("click", function () {
        _assignModel("LLM_SUMMARY_MODEL", pick.name);
      });
      line.appendChild(useBtn);
    }
    for (var k = 0; k < notes.length; k++) {
      box.appendChild(el("div", "settings-models-reco-note", notes[k]));
    }
  }

  // An advanced slot that inherits the summary model waits for the Advanced toggle.
  function _paintModelSlots() {
    _mv.tiles.textContent = "";
    for (var i = 0; i < _mv.slots.length; i++) {
      var s = _mv.slots[i];
      if (s.advanced && !s.value && !_advancedOpen[s.tab]) continue;
      _mv.tiles.appendChild(_buildModelSlot(s));
    }
    // A step warns when its model is missing.
    if (_paintRunSteps) _paintRunSteps();
  }

  // One role tile: the model it runs, or the summary model it inherits.
  function _buildModelSlot(s) {
    var own = s.value;
    var summary = _findSetting("LLM_SUMMARY_MODEL");
    var entry = _findModelEntry(own || (summary && summary.value));
    var tile = el("div", "settings-model-slot");
    tile.setAttribute("role", "button");
    tile.tabIndex = 0;
    tile.setAttribute("data-slot", s.name);
    tile.title = s.description;
    if (!own) tile.classList.add("settings-model-slot--inherit");

    var head = el("div", "settings-model-slot-role", s.label);
    if (own && s.emptyLabel && !_aiBlocked("ai")) {
      var clear = el("button", "settings-model-slot-clear");
      clear.type = "button";
      clear.title = s.emptyLabel;
      clear.setAttribute("aria-label", s.emptyLabel);
      clear.appendChild(el("span", "settings-llm-model-icon settings-llm-model-icon--clear"));
      clear.addEventListener("click", function () { _assignModel(s.name, ""); });
      head.appendChild(clear);
    }
    tile.appendChild(head);

    var title = entry ? (entry.label || entry.stem) : own;
    tile.appendChild(el("div", "settings-model-slot-name", own ? title : s.emptyLabel));
    // Only investigations send frames, so only that tile says it can see.
    if (s.name === "LLM_INVESTIGATE_MODEL" && entry && entry.installed &&
        entry.vision.installed && _visionOn()) {
      var eye = el("span", "settings-llm-model-icon settings-llm-model-icon--vision settings-model-slot-sees");
      eye.title = "Looks at video frames";
      // Keep the eye beside the role word; the clear button stays at the far end.
      var roleLabel = el("span", "settings-model-slot-label");
      roleLabel.appendChild(head.firstChild);
      roleLabel.appendChild(eye);
      head.insertBefore(roleLabel, head.firstChild);
    }
    if (!own) {
      tile.appendChild(el("div", "settings-model-slot-meta", title || ""));
    } else if (entry && entry.installed) {
      tile.appendChild(_modelMeta(entry, "settings-model-slot-meta"));
    } else {
      var watch = entry && _downloadWatch["llm:" + entry.value];
      // Repaint once a download fails; listen once per watch, since repaints rebuild tiles.
      if (watch && !watch.slotListener) {
        watch.slotListener = true;
        watch.listeners.push(function (st) {
          if (st.done && !st.succeeded && _mv) _paintModelSlots();
        });
      }
      tile.appendChild(el("div", "settings-model-slot-meta",
        watch ? "Downloading" : entry ? "Not downloaded" : "Not found"));
    }
    return tile;
  }

  function _visionOn() {
    var s = _findSetting("LLM_VISION_ENABLED");
    return !s || !!s.value;
  }

  // The eye on a downloaded row: add vision, or remove it after a confirm.
  function _visionAction(entry, name, meta, action) {
    var vision = entry.vision;
    if (!vision.available && !vision.installed) return;
    var off = !_visionOn();
    if (!vision.installed) {
      // Nothing to offer while the switch is off.
      if (off) return;
      // Progress gets its own span; the model's size stays put.
      var progress = meta.appendChild(el("span", "settings-model-row-vision"));
      var addBtn = _downloadAction(name, progress, action, vision.size_mb, {
        key: "projector:" + entry.value,
        startUrl: API_ROOT + "/models/llm/projector/download",
        body: { model: entry.value },
        statusUrl: API_ROOT + "/models/llm/projector/download-status?model=" + encodeURIComponent(entry.value),
        label: "settings.visionDownload",
        iconOnly: true,
        iconClass: "settings-llm-model-icon--vision",
        rowClass: "settings-model-row-vision-add",
        title: "Add vision, " + formatModelSize(vision.size_mb),
        idleText: "",
        what: "vision for " + (entry.label || entry.stem),
        license: entry.license,
        license_url: entry.license_url,
      });
      addBtn.setAttribute("data-ai", "ai");
      return;
    }
    var btn = el("button", "settings-llm-model-reveal settings-model-row-vision-on");
    btn.type = "button";
    btn.setAttribute("data-ai", "ai");
    btn.appendChild(el("span", "settings-llm-model-icon settings-llm-model-icon--vision"));
    var idle = off ? "Vision added, off below" : "Vision added. Click to remove";
    btn.title = idle;
    btn.setAttribute("aria-label", idle);
    if (off) btn.classList.add("is-off");
    btn.addEventListener("click", function () {
      var again = vision.size_mb ? " Adding it back downloads " + formatModelSize(vision.size_mb) + "." : "";
      _confirm("Remove vision from " + (entry.label || entry.stem) + "?" + again, "Remove", function () {
        btn.disabled = true;
        apiDelete(API_ROOT + "/models/llm/projector/" + encodeURIComponent(entry.stem))
          .then(function () { _refreshLlmViews(); })
          .catch(function (e) {
            btn.disabled = false;
            _setStatus((e && e.message) || "Remove failed");
          });
      });
    });
    action.appendChild(btn);
  }

  function _paintModelCols() {
    _mv.cols.textContent = "";
    var groups = [
      { title: "Downloaded", installed: true, empty: "No models downloaded yet." },
      { title: "Available", installed: false, empty: "Every suggested model is downloaded." },
    ];
    for (var g = 0; g < groups.length; g++) {
      var col = el("div", "settings-model-col");
      col.appendChild(el("div", "settings-model-col-head", groups[g].title));
      var count = 0;
      for (var i = 0; i < _mv.entries.length; i++) {
        if (_mv.entries[i].installed !== groups[g].installed) continue;
        col.appendChild(_buildModelRow(_mv.entries[i]));
        count++;
      }
      if (!count) col.appendChild(el("div", "settings-model-note", groups[g].empty));
      _mv.cols.appendChild(col);
    }
  }

  // One model row: draggable onto a tile, with link, reveal, delete or download.
  function _buildModelRow(entry) {
    var row = el("div", "settings-model-row");
    row.setAttribute("data-model", entry.value);
    row.tabIndex = 0;
    row.draggable = !_aiBlocked("ai");
    var name = el("div", "settings-model-row-name");
    var title = el("div", "settings-llm-model-title", entry.label || entry.stem);
    // Outside the catalog there is no friendly name; the raw id keeps mono.
    if (!entry.label) title.classList.add("settings-llm-model-title--mono");
    name.appendChild(title);
    var meta = _modelMeta(entry, "settings-model-row-meta");
    name.appendChild(meta);
    if (entry.unusable) {
      // Show the router's own reason, not a generic "incompatible".
      name.appendChild(el("div", "settings-llm-model-reason", entry.unusable));
      row.classList.add("settings-model-row--unusable");
    }
    row.appendChild(name);
    var action = el("div", "settings-model-row-actions");
    var link = _modelLinkButton(entry);
    if (link) action.appendChild(link);
    row.appendChild(action);
    row.appendChild(el("span", "settings-model-row-grip"));

    if (!entry.installed) {
      // Progress rewrites the size span only; the fit note beside it stays.
      var dlBtn = _downloadAction(name, meta.firstChild, action, entry.size_mb, {
        key: "llm:" + entry.value,
        startUrl: API_ROOT + "/models/llm/download",
        body: { model: entry.value },
        statusUrl: API_ROOT + "/models/llm/download-status?model=" + encodeURIComponent(entry.value),
        label: "settings.llmDownload",
        iconOnly: true,
        what: entry.label || entry.stem,
        license: entry.license,
        license_url: entry.license_url,
      });
      // Assigning an undownloaded model clicks this by value.
      dlBtn.setAttribute("data-model-download", entry.value);
      return row;
    }

    // Vision, reveal and delete all act on the host's disk.
    if (_isGuest()) return row;
    _visionAction(entry, name, meta, action);

    var showBtn = el("button", "settings-llm-model-reveal");
    showBtn.type = "button";
    showBtn.title = "Show in file browser";
    showBtn.setAttribute("aria-label", "Show in file browser");
    showBtn.appendChild(el("span", "settings-llm-model-icon settings-llm-model-icon--reveal"));
    showBtn.addEventListener("click", function () {
      apiPost(API_ROOT + "/models/llm/reveal", { model: entry.stem })
        .catch(function (e) {
          _setStatus((e && e.message) || "Could not open the folder");
        });
    });
    action.appendChild(showBtn);

    // Ollama owns the blob and the scan re-offers it; only `ollama rm` removes it.
    if (entry.source === "ollama") {
      var managed = el("span", "settings-llm-model-state", "Ollama");
      managed.title = "Managed by Ollama; remove it with ollama rm";
      action.appendChild(managed);
      return row;
    }

    var delBtn = el("button", "settings-llm-model-reveal");
    delBtn.type = "button";
    delBtn.title = "Remove";
    delBtn.setAttribute("aria-label", "Remove");
    delBtn.appendChild(el("span", "settings-llm-model-icon settings-llm-model-icon--delete"));
    delBtn.addEventListener("click", function () {
      var again = entry.size_mb ? " Downloading it again takes " + formatModelSize(entry.size_mb) + "." : "";
      _confirm("Remove " + (entry.label || entry.stem) + "?" + again, "Remove", function () {
        delBtn.disabled = true;
        apiDelete(API_ROOT + "/models/llm/" + encodeURIComponent(entry.stem))
          .then(function () { _refreshLlmViews(); })
          .catch(function (e) {
            delBtn.disabled = false;
            _setStatus((e && e.message) || "Remove failed");
          });
      });
    });
    action.appendChild(delBtn);
    return row;
  }

  // Same save path as a row edit; an undownloaded pick starts its download.
  function _assignModel(settingName, value) {
    var s = _findSetting(settingName);
    if (!s || _aiBlocked("ai") || _isGuest()) return;
    s.value = value;
    _scheduleSave();
    var entry = _findModelEntry(value);
    if (entry && !entry.installed) {
      var dl = _mv.cols.querySelector('button[data-model-download="' + entry.value + '"]');
      if (dl && !dl.disabled) dl.click();
    }
    _armModelPick(null);
    _paintModelReco();
    _paintModelSlots();
  }

  // Click-to-assign: arm a tile or a row, then click the other kind.
  function _armModelPick(pick) {
    var was = _mv.armed;
    _mv.armed = pick;
    var nodes = _mv.wrap.querySelectorAll("[data-slot], [data-model]");
    for (var i = 0; i < nodes.length; i++) {
      var n = nodes[i];
      nodes[i].classList.toggle("is-armed", !!pick && (
        (!!pick.slot && n.getAttribute("data-slot") === pick.slot) ||
        (!!pick.model && n.getAttribute("data-model") === pick.model)));
    }
    _mv.wrap.classList.toggle("is-picking-model", !!pick && !!pick.slot);
    _mv.wrap.classList.toggle("is-picking-slot", !!pick && !!pick.model);
    if (pick) _setStatus(pick.slot ? "Pick a model, or press Esc" : "Pick a role, or press Esc");
    // The hint promises Esc disarms; it must not outlive the pick.
    else if (was) _setStatus("");
  }

  function _onModelPick(e) {
    var t = e.target;
    // Row and tile buttons keep their own handlers.
    if (t.closest("button, a") || _aiBlocked("ai")) return;
    var tile = t.closest("[data-slot]");
    var row = t.closest("[data-model]");
    var armed = _mv.armed;
    if (tile) {
      var slot = tile.getAttribute("data-slot");
      if (armed && armed.model) _assignModel(slot, armed.model);
      else _armModelPick(armed && armed.slot === slot ? null : { slot: slot });
    } else if (row) {
      var value = row.getAttribute("data-model");
      if (armed && armed.slot) _assignModel(armed.slot, value);
      else _armModelPick(armed && armed.model === value ? null : { model: value });
    }
  }

  // Click, keyboard and drag-and-drop assignment, delegated on the block.
  function _wireModelPicking(wrap) {
    function endDrag() {
      _mv.dragValue = "";
      wrap.classList.remove("is-dragging-model");
      var hot = wrap.querySelectorAll(".is-drop");
      for (var i = 0; i < hot.length; i++) hot[i].classList.remove("is-drop");
      if (_mv.stale) _paintModels();
    }
    function dropTile(e) {
      return _mv.dragValue && e.target.closest ? e.target.closest("[data-slot]") : null;
    }
    wrap.addEventListener("click", _onModelPick);
    wrap.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && _mv.armed) {
        // Disarm first; the next Escape closes the modal.
        e.preventDefault();
        e.stopPropagation();
        _armModelPick(null);
      } else if ((e.key === "Enter" || e.key === " ") &&
          e.target.matches("[data-slot], [data-model]")) {
        e.preventDefault();
        _onModelPick(e);
      }
    });
    wrap.addEventListener("dragstart", function (e) {
      var row = e.target.closest ? e.target.closest("[data-model]") : null;
      if (!row || !row.draggable) return;
      _armModelPick(null);
      _mv.dragValue = row.getAttribute("data-model");
      e.dataTransfer.effectAllowed = "copy";
      // WebKit starts no drag without a payload; the view carries the value.
      try { e.dataTransfer.setData("text/plain", _mv.dragValue); } catch (_e) { /* ignore */ }
      wrap.classList.add("is-dragging-model");
    });
    wrap.addEventListener("dragover", function (e) {
      var tile = dropTile(e);
      if (!tile) return;
      e.preventDefault();
      e.dataTransfer.dropEffect = "copy";
      tile.classList.add("is-drop");
    });
    wrap.addEventListener("dragleave", function (e) {
      var tile = e.target.closest ? e.target.closest("[data-slot]") : null;
      if (tile && !tile.contains(e.relatedTarget)) tile.classList.remove("is-drop");
    });
    wrap.addEventListener("drop", function (e) {
      var tile = dropTile(e);
      if (!tile) return;
      e.preventDefault();
      var value = _mv.dragValue;
      endDrag();
      _assignModel(tile.getAttribute("data-slot"), value);
    });
    wrap.addEventListener("dragend", endDrag);
  }

  function _loadModelsForSelect(sel, provider, currentValue) {
    _fetchModels().then(function (data) {
      if (!data || !data.ok) { sel.disabled = _rowLocked(sel); return; }
      var models = (data[provider] && data[provider].models) || [];

      sel.innerHTML = "";
      var hasCurrentValue = false;
      for (var i = 0; i < models.length; i++) {
        var m = models[i];
        var opt = document.createElement("option");
        opt.value = m.name;
        var label = m.name;
        if (m.size_mb) label += " (" + formatModelSize(m.size_mb) + ")";
        if (m.description) label += " — " + m.description;
        opt.textContent = label;
        if (m.name === currentValue) {
          opt.selected = true;
          hasCurrentValue = true;
        }
        sel.appendChild(opt);
      }
      if (!hasCurrentValue && currentValue) {
        var custom = document.createElement("option");
        custom.value = currentValue;
        custom.textContent = currentValue + " (current)";
        custom.selected = true;
        sel.insertBefore(custom, sel.firstChild);
      }
      sel.disabled = _rowLocked(sel);
    });
  }

  function _buildDom() {
    if (_root) return;

    var overlay = el("div", "settings-overlay cg-modal-overlay cg-modal-veil hidden");
    overlay.id = "settingsOverlay";

    var panel = el("div", "settings-panel");
    panel.setAttribute("role", "dialog");
    panel.setAttribute("aria-modal", "true");
    panel.setAttribute("aria-label", "Settings");
    overlay.appendChild(panel);

    // Left: the page list. Right: the active page under its own title.
    var sidebar = el("div", "settings-sidebar");
    sidebar.appendChild(el("div", "settings-sidebar-title", "Settings"));
    var tabs = el("div", "settings-tabs");
    tabs.setAttribute("role", "tablist");
    tabs.setAttribute("aria-orientation", "vertical");
    sidebar.appendChild(tabs);
    var versionEl = el("span", "settings-version cg-mono");
    versionEl.id = "settingsVersion";
    sidebar.appendChild(versionEl);
    panel.appendChild(sidebar);

    var main = el("div", "settings-main");
    panel.appendChild(main);

    var header = el("div", "settings-header");
    var title = el("h3");
    var closeBtn = el("button", "btn btn-small");
    closeBtn.type = "button";
    closeBtn.textContent = "Close";
    closeBtn.addEventListener("click", _close);
    header.appendChild(title);
    header.appendChild(closeBtn);
    main.appendChild(header);

    var panels = el("div", "settings-tab-panels");
    panels.id = "settingsContent";
    // Focus target for the row cursor on open; programmatic only, never in Tab order.
    panels.tabIndex = -1;
    main.appendChild(panels);

    var footer = el("div", "settings-footer");
    var actions = el("div", "settings-footer-actions");
    var resetAll = el("button", "btn btn-small settings-reset-all");
    resetAll.type = "button";
    resetAll.textContent = "Reset all to defaults";
    resetAll.setAttribute("data-hotkey", "settings.resetAll");
    resetAll.addEventListener("click", function () { _resetAll(); });
    // Resets are host-only; a guest never sees the buttons.
    if (!_isGuest()) actions.appendChild(resetAll);
    var status = el("span", "settings-save-status");
    footer.appendChild(actions);
    footer.appendChild(status);
    main.appendChild(footer);

    overlay.addEventListener("click", function (e) {
      if (e.target === overlay) _close();
    });

    document.body.appendChild(overlay);

    _root = overlay;
    _actionsEl = actions;
    _tabsEl = tabs;
    _panelsEl = panels;
    _titleEl = title;
    _statusEl = status;
  }

  // Footer status line; `working` shimmers in-flight messages, terminal messages write flat.
  function _setStatus(text, working) {
    if (!_statusEl) return;
    _statusEl.classList.toggle("cg-shimmer", working === true);
    _statusEl.textContent = text;
  }

  function _open() {
    _buildDom();
    var v = _opts && _opts.version;
    var vEl = document.getElementById("settingsVersion");
    if (vEl) vEl.textContent = v ? "v" + v : "";

    if (_closeTimer) {
      clearTimeout(_closeTimer);
      _closeTimer = null;
    }

    var panel = _root.querySelector(".settings-panel");
    if (panel) panel.classList.remove("is-in");
    _root.classList.remove("is-veiled");

    _root.classList.remove("hidden");
    document.body.classList.add("modal-open");
    // Start in mouse mode; focus the list so arrow keys reach the nav listener.
    _navVisible = false;
    _navRow = null;
    // No onEscape: fields, the recorder and confirms each claim Escape below.
    openBlockingModal(_root);
    // Already open means no trap restart, so focus the list here.
    if (_panelsEl) _panelsEl.focus();

    // Next frame: build in the backdrop blur and slide/scale the panel.
    requestAnimationFrame(function () {
      _root.classList.add("is-veiled");
      if (panel) panel.classList.add("is-in");
    });
  }

  function _close() {
    if (!_root || _root.classList.contains("hidden")) return;
    _closeConfirm();
    // Release the root now; showHints() keeps hints suppressed through the fade-out.
    closeBlockingModal(_root);
    // A hotkey recording capture-listener must never outlive the modal.
    _hkStopRecording();
    // The color popover lives on document.body and would outlive the modal.
    window.ClipgenColorPicker.close();
    // Drop the keyboard cursor so a re-open starts in mouse mode again.
    _navVisible = false;
    _selectNavRow(null, false);
    var panel = _root.querySelector(".settings-panel");
    if (panel) panel.classList.remove("is-in");
    _root.classList.remove("is-veiled");
    if (_closeTimer) clearTimeout(_closeTimer);
    _closeTimer = setTimeout(function () {
      if (_root) _root.classList.add("hidden");
      // Keep the topnav covered until the veil has faded.
      document.body.classList.remove("modal-open");
      _closeTimer = null;
    }, _cgVeilMs(_root));
  }

  function _load() {
    // Inner span, not the container: .cg-shimmer styles would leak onto the settings UI.
    _panelsEl.textContent = "";
    _panelsEl.appendChild(el("span", "cg-shimmer", "Loading settings\u2026"));
    // Refetch the card list on every open so external uploads show up.
    window.ClipgenColorPicker.close();
    _cardsCache = null;
    _cardsCachePromise = null;
    apiGet(API_ROOT + "/settings")
      .then(function (data) {
        if (!data.ok) {
          _panelsEl.textContent = "Failed to load settings.";
          return;
        }
        _settings = data.settings.concat(_readBrowserSettings());
        _noteSent();
        _syncRevealBtn(data.desktop, data.path);
        _render();
        if (_opts.focusSetting) _focusSetting(_opts.focusSetting);
      })
      .catch(function () {
        _panelsEl.textContent = "Failed to load settings.";
      });
  }

  // Native windows have no address bar. Gate on GUI_LAUNCH: data-desktop-chrome is macOS-only.
  function _syncRevealBtn(isDesktop, path) {
    if (!isDesktop || !_actionsEl) return;
    if (!_revealBtn) {
      _revealBtn = el("button", "btn btn-small");
      _revealBtn.type = "button";
      _revealBtn.textContent = "Show settings file";
      _revealBtn.addEventListener("click", _reveal);
      _actionsEl.appendChild(_revealBtn);
    }
    if (path) _revealBtn.title = path;
  }

  function _reveal() {
    apiPost(API_ROOT + "/settings/reveal", {})
      .catch(function (err) {
        _setStatus((err && err.message) || "Could not open the folder");
      });
  }

  // Sharing card: the switch, what is pending, and the address colleagues open.
  function _buildCollabSwitchRow(s) {
    var row = el("div", "settings-row settings-row-stacked settings-ai-switch");
    if (_isChanged(s)) row.classList.add("settings-changed");
    row.setAttribute("data-setting", s.name);
    var head = el("div", "settings-ai-switch-head");
    head.appendChild(el("div", "settings-ai-switch-title", s.label));
    var toggle = document.createElement("input");
    toggle.type = "checkbox";
    toggle.className = "settings-toggle";
    toggle.checked = !!s.value;
    toggle.setAttribute("aria-label", s.label);
    toggle.addEventListener("change", function () {
      s.value = toggle.checked;
      _collabDirty = true;
      toggle.disabled = true;
      // Save now, then reload so every page picks up the new state.
      if (_saveTimer) clearTimeout(_saveTimer);
      _save(function (saved) {
        if (!saved) {
          s.value = !toggle.checked;
          toggle.checked = s.value;
          toggle.disabled = false;
          return;
        }
        try { sessionStorage.setItem(REOPEN_KEY, "Collaboration"); } catch (_e) { /* private mode */ }
        window.location.reload();
      });
    });
    head.appendChild(toggle);
    row.appendChild(head);
    row.appendChild(el("div", "settings-label-desc", s.description));
    var extra = el("div", "settings-agent-connect hidden");
    row.appendChild(extra);

    apiGet(API_ROOT + "/collab/info").then(function (data) {
      if (!data || !data.ok) return;
      var notes = [];
      if (!data.is_host) {
        toggle.disabled = true;
        notes.push("Only the host computer can change this.");
      } else if (data.forced) {
        // A network --host holds sharing on until the run ends.
        toggle.checked = true;
        toggle.disabled = true;
        notes.push("On for this run: clipgen was started with --host.");
      }
      if (data.pending_restart) notes.push("Restart clipgen to start sharing.");
      if (data.shared && data.is_host) {
        notes.push(data.urls.length ? "Colleagues open this address:" : "No network address found.");
      }
      for (var i = 0; i < notes.length; i++) extra.appendChild(el("div", "settings-label-desc", notes[i]));
      if (data.is_host) {
        for (var u = 0; u < data.urls.length; u++) {
          extra.appendChild(el("code", "settings-agent-command-text cg-mono", data.urls[u]));
        }
      }
      if (extra.firstChild) extra.classList.remove("hidden");
    }).catch(function () { /* the switch still works without the extras */ });
    return row;
  }

  // This browser's name and color; kept in the browser, not in server settings.
  function _buildCollabIdentityBlock() {
    var wrap = el("div", "settings-collab-identity");
    wrap.appendChild(el("div", "settings-group-label", "You"));
    var row = el("div", "settings-row settings-row-stacked");
    var labelDiv = el("div", "settings-label");
    labelDiv.appendChild(el("div", "settings-label-name", "Name and color"));
    labelDiv.appendChild(el("div", "settings-label-desc", "What others in this study see. Saved in this browser."));
    row.appendChild(labelDiv);
    var control = el("div", "settings-control");
    control.appendChild(window.ClipgenCollab.buildIdentityForm(function (name, hue) {
      window.ClipgenCollab.setIdentity(name, hue);
      _setStatus("Saved");
      setTimeout(function () { _setStatus(""); }, 2000);
    }, "Save"));
    row.appendChild(control);
    wrap.appendChild(row);
    return wrap;
  }

  // What each list row says; only folders can also be picked.
  var LIST_ROWS = {
    folder_list: {
      empty: "No folders shared yet.",
      placeholder: "Folder path",
      inputLabel: "Folder path to share",
      browse: true,
    },
    host_list: {
      empty: "No extra names allowed.",
      placeholder: "studio.example.com",
      inputLabel: "Name to allow",
      browse: false,
    },
  };

  // Shared folders and allowed names: one entry per line, with remove.
  function _buildListRow(s) {
    var kind = LIST_ROWS[s.type];
    var guest = _isGuest();
    var row = el("div", "settings-row settings-row-stacked");
    if (_isChanged(s)) row.classList.add("settings-changed");
    row.setAttribute("data-setting", s.name);
    var labelDiv = el("div", "settings-label");
    labelDiv.appendChild(el("div", "settings-label-name", s.label));
    labelDiv.appendChild(el("div", "settings-label-desc", s.description));
    row.appendChild(labelDiv);

    var control = el("div", "settings-control settings-folder-list");
    var items = el("div", "settings-folder-items");
    control.appendChild(items);

    function commit() {
      _collabDirty = true;
      _updateChanged(s.name);
      _scheduleSave();
      paint();
    }

    function paint() {
      items.innerHTML = "";
      var entries = s.value || [];
      if (!entries.length) items.appendChild(el("div", "settings-label-desc", kind.empty));
      entries.forEach(function (entry, index) {
        var line = el("div", "settings-folder-item");
        line.appendChild(el("code", "settings-agent-command-text cg-mono", entry));
        var removeBtn = el("button", "btn btn-small", "Remove");
        removeBtn.type = "button";
        removeBtn.disabled = guest;
        removeBtn.addEventListener("click", function () {
          s.value = entries.slice(0, index).concat(entries.slice(index + 1));
          commit();
        });
        line.appendChild(removeBtn);
        items.appendChild(line);
      });
    }

    function add(text) {
      text = (text || "").trim();
      if (!text) return;
      var entries = s.value || [];
      if (entries.indexOf(text) === -1) s.value = entries.concat([text]);
      commit();
    }

    if (!guest) {
      var addLine = el("div", "settings-folder-item");
      var input = document.createElement("input");
      input.type = "text";
      input.autocomplete = "off";
      input.placeholder = kind.placeholder;
      input.setAttribute("data-list-entry", "");
      input.setAttribute("aria-label", kind.inputLabel);
      var addBtn = el("button", "btn btn-small", "Add");
      addBtn.type = "button";
      addBtn.addEventListener("click", function () { add(input.value); input.value = ""; });
      input.addEventListener("keydown", function (e) {
        if (e.key !== "Enter") return;
        e.preventDefault();
        add(input.value);
        input.value = "";
      });
      addLine.appendChild(input);
      addLine.appendChild(addBtn);
      control.appendChild(addLine);
    }
    if (!guest && kind.browse) {
      var browseBtn = el("button", "btn btn-small", "Browse\u2026");
      browseBtn.type = "button";
      browseBtn.addEventListener("click", function () {
        apiPost(API_ROOT + "/folder-picker", { initial: input.value.trim() }).then(function (r) {
          if (r && r.ok && r.path) add(r.path);
        }).catch(function () { _setStatus("No folder dialog here; type the path"); });
      });
      addLine.appendChild(browseBtn);
    }
    row.appendChild(control);
    paint();
    return row;
  }

  function _readBrowserSettings() {
    BROWSER_SETTINGS.forEach(function (s) {
      var stored = null;
      try { stored = localStorage.getItem(s.key); } catch (_e) { /* private mode */ }
      if (s.type === "bool") s.value = stored === "on";
      else s.value = s.options.indexOf(stored) === -1 ? s.default : stored;
    });
    return BROWSER_SETTINGS;
  }

  function _storeBrowserSetting(s, value) {
    s.value = value;
    try {
      if (value === s.default) localStorage.removeItem(s.key);
      else localStorage.setItem(s.key, value === true ? "on" : value);
    } catch (_e) { /* private mode */ }
    s.apply();
  }

  function _resetBrowserSettings() {
    BROWSER_SETTINGS.forEach(function (s) { _storeBrowserSetting(s, s.default); });
  }

  function _findSetting(name) {
    if (!_settings) return null;
    for (var i = 0; i < _settings.length; i++) {
      if (_settings[i].name === name) return _settings[i];
    }
    return null;
  }

  function _isChanged(s) {
    // Object-valued settings (mark_categories, hotkeys) need structural comparison.
    if (s.value !== null && typeof s.value === "object") {
      return JSON.stringify(s.value) !== JSON.stringify(s.default);
    }
    return s.value !== s.default;
  }

  function _updateChanged(name) {
    var s = _findSetting(name);
    if (!s) return;
    var row = _panelsEl.querySelector('.settings-row[data-setting="' + name + '"]');
    if (!row) return;
    if (_isChanged(s)) row.classList.add("settings-changed");
    else row.classList.remove("settings-changed");
    var adv = row.closest(".settings-advanced");
    if (adv) _paintAdvancedCount(adv);
  }

  function _scheduleSave() {
    if (_saveTimer) clearTimeout(_saveTimer);
    _saveTimer = setTimeout(_save, 400);
  }

  function _noteSent() {
    _sent = {};
    _rejected = {};
    for (var i = 0; i < _settings.length; i++) {
      _sent[_settings[i].name] = JSON.stringify(_settings[i].value);
    }
  }

  // *done* (optional) hears whether the save landed.
  function _save(done) {
    done = typeof done === "function" ? done : function () {};
    if (!_settings) return;
    var payload = {};
    var changed = 0;
    for (var i = 0; i < _settings.length; i++) {
      var s = _settings[i];
      if (s.key) continue; // kept in this browser
      // A stale modal in another tab must not re-save an old switch value.
      if (s.group === "AI" && !_aiDirty) continue;
      if (s.group === "Sharing" && !_collabDirty) continue;
      var json = JSON.stringify(s.value);
      // Unchanged keys stay home, so another person's edit is never reverted.
      if (json === _sent[s.name]) {
        if (_rejected[s.name]) _clearRejected(s.name);
        continue;
      }
      // A refused value waits for an edit, so the other keys still save.
      if (json === _rejected[s.name]) continue;
      payload[s.name] = s.value;
      changed++;
    }
    if (!changed) {
      done(true);
      return;
    }
    _setStatus("Saving\u2026", true);

    apiPut(API_ROOT + "/settings", { settings: payload })
      .then(function (data) {
        if (!data || !data.ok) {
          _setStatus(data && data.error ? "Save failed: " + data.error : "Save failed");
          done(false);
          return;
        }
        _setStatus("Saved");
        setTimeout(function () { _setStatus(""); }, 2000);
        for (var sentName in payload) {
          _sent[sentName] = JSON.stringify(payload[sentName]);
          if (_rejected[sentName]) _clearRejected(sentName);
        }
        // Save already persisted; isolate the hook so its errors don't read as "Save failed".
        if (typeof _opts.onSave === "function") {
          try {
            _opts.onSave(data.applied || {}, _settings.slice());
          } catch (err) {
            if (window.console && console.error) {
              console.error("settings onSave hook failed:", err);
            }
          }
        }
        done(true);
      })
      .catch(function (err) {
        var msg = (err && err.serverMessage) || "";
        var name = err && err.body && err.body.setting;
        if (name && Object.prototype.hasOwnProperty.call(payload, name)) {
          _rejected[name] = JSON.stringify(payload[name]);
          _markRejected(name, msg);
          _setStatus("Not saved: " + msg);
          done(false);
          // Send the rest again without the refused key.
          _scheduleSave();
          return;
        }
        _setStatus(msg ? "Save failed: " + msg : "Save failed");
        done(false);
      });
  }

  // Red row and the server's reason under its label.
  function _markRejected(name, message) {
    var row = _panelsEl && _panelsEl.querySelector('.settings-row[data-setting="' + name + '"]');
    if (!row) return;
    row.classList.add("settings-row--rejected");
    var note = row.querySelector(".settings-row-error");
    if (!note) {
      note = el("div", "settings-row-error");
      note.setAttribute("role", "alert");
      (row.querySelector(".settings-label") || row).appendChild(note);
    }
    // The row already names the setting.
    note.textContent = String(message || "Not saved").replace(/^Invalid [A-Z0-9_]+: /, "");
  }

  function _clearRejected(name) {
    delete _rejected[name];
    var row = _panelsEl && _panelsEl.querySelector('.settings-row[data-setting="' + name + '"]');
    if (!row) return;
    row.classList.remove("settings-row--rejected");
    var note = row.querySelector(".settings-row-error");
    if (note) note.remove();
  }

  function _reset(payload, okLabel, scope) {
    if (_isGuest()) return;
    apiPut(API_ROOT + "/settings", { reset: payload })
      .then(function (data) {
        if (!data.ok) {
          _setStatus("Reset failed");
          return;
        }
        var label = _resetLabel(okLabel, data);
        _setStatus(label);
        setTimeout(function () { _setStatus(""); }, label === okLabel ? 2000 : 4000);
        _reloadAfterReset(scope);
      })
      .catch(function () {
        _setStatus("Reset failed");
      });
  }

  // Names the groups a reset leaves alone (AI, Agents, Sharing, Vision).
  function _resetLabel(okLabel, data) {
    var groups = [];
    var skipped = data.skipped || [];
    for (var i = 0; i < skipped.length; i++) {
      var s = _findSetting(skipped[i]);
      if (s && s.group && groups.indexOf(s.group) === -1) groups.push(s.group);
    }
    if (!groups.length) return okLabel;
    var kept = groups.join(", ") + (groups.length === 1 ? " stays as set" : " stay as set");
    for (var name in data.applied || {}) {
      if (Object.prototype.hasOwnProperty.call(data.applied, name)) return okLabel + "; " + kept;
    }
    return "Nothing to reset; " + kept;
  }

  function _resetTab(tabName) {
    if (tabName === BROWSER_PAGE) {
      _resetBrowserSettings();
      _render();
      _setStatus("Reset " + tabName);
      setTimeout(function () { _setStatus(""); }, 2000);
      return;
    }
    _reset("tab:" + tabName, "Reset " + tabName, tabName);
  }

  function _resetAll() {
    if (_isGuest()) return;
    _confirm("Reset every setting to its default?", "Reset all", function () {
      _resetBrowserSettings();
      _reset("all", "Reset to defaults", "all");
    });
  }

  function _reloadAfterReset(scope) {
    apiGet(API_ROOT + "/settings")
      .then(function (data) {
        if (!data.ok) return;
        _settings = data.settings.concat(_readBrowserSettings());
        _noteSent();
        _render();
        if (typeof _opts.onReset === "function") {
          _opts.onReset(scope, _settings.slice());
        }
      })
      .catch(function () {});
  }

  // A blank number field falls back to the default; min and max bound the rest.
  function _clampToSetting(name, n) {
    var setting = _findSetting(name);
    if (!setting) return n;
    if (isNaN(n)) n = setting.default;
    if (setting.min !== undefined && setting.min !== null && n < setting.min) n = setting.min;
    if (setting.max !== undefined && setting.max !== null && n > setting.max) n = setting.max;
    return n;
  }

  // Views that show another row's setting follow each change.
  function _repaintAfter(settingName) {
    // The model rows' eyes follow the vision switch.
    if (settingName === "LLM_VISION_ENABLED" && _mv) _paintModels();
    // The steps row shows Redact and speaker labels from another page.
    else if (_paintRunSteps) _paintRunSteps();
  }

  function _buildRow(s) {
    var row = el("div", "settings-row");
    if (_isChanged(s)) row.classList.add("settings-changed");
    row.setAttribute("data-setting", s.name);

    var labelDiv = el("div", "settings-label");
    labelDiv.appendChild(el("div", "settings-label-name", s.label || s.name));
    labelDiv.appendChild(el("div", "settings-label-desc", s.description));

    var controlDiv = el("div", "settings-control");
    var settingName = s.name;
    function commit(v) {
      var setting = _findSetting(settingName);
      if (setting && setting.key) _storeBrowserSetting(setting, v);
      else if (setting) setting.value = v;
      _updateChanged(settingName);
      _scheduleSave();
      _repaintAfter(settingName);
    }

    if (s.type === "bool") {
      var toggle = document.createElement("input");
      toggle.type = "checkbox";
      toggle.className = "settings-toggle";
      toggle.checked = !!s.value;
      toggle.addEventListener("change", function () { commit(this.checked); });
      controlDiv.appendChild(toggle);
    } else if (s.type === "select" && s.options) {
      var sel = document.createElement("select");
      var optLabels = s.optionLabels || {};
      for (var oi = 0; oi < s.options.length; oi++) {
        var opt = document.createElement("option");
        opt.value = s.options[oi];
        opt.textContent = optLabels[s.options[oi]] || s.options[oi];
        if (s.options[oi] === s.value) opt.selected = true;
        sel.appendChild(opt);
      }
      // Number options (speaker cap) keep their type.
      var numeric = typeof s.default === "number";
      sel.addEventListener("change", function () {
        commit(numeric ? Number(this.value) : this.value);
      });
      controlDiv.appendChild(sel);
    } else if (s.type === "multi_select" && s.kind === "steps") {
      _renderRunSteps(row, labelDiv, controlDiv, s, commit);
    } else if (s.type === "multi_select" && s.options) {
      _renderMultiSelect(controlDiv, s, commit);
    } else if (s.type === "model_select") {
      var msel = document.createElement("select");
      msel.className = "settings-model-dropdown";
      var curOpt = document.createElement("option");
      curOpt.value = s.value;
      curOpt.textContent = s.value;
      curOpt.selected = true;
      msel.appendChild(curOpt);
      msel.disabled = true;
      msel.addEventListener("change", function () { commit(this.value); });
      controlDiv.appendChild(msel);
      _loadModelsForSelect(msel, s.provider, s.value);
    } else if (s.type === "str") {
      var txtInput = document.createElement("input");
      txtInput.type = "text";
      txtInput.autocomplete = "off";
      txtInput.value = s.value || "";
      txtInput.placeholder = String(s.default || "");
      txtInput.addEventListener("change", function () { commit(this.value); });
      controlDiv.appendChild(txtInput);
    } else if (s.type === "float") {
      var fInput = document.createElement("input");
      fInput.type = "number";
      if (s.min !== undefined && s.min !== null) fInput.min = s.min;
      if (s.max !== undefined && s.max !== null) fInput.max = s.max;
      fInput.step = s.step !== undefined && s.step !== null ? s.step : "any";
      fInput.value = s.value;
      fInput.placeholder = String(s.default);
      fInput.addEventListener("change", function () {
        var n = _clampToSetting(settingName, parseFloat(this.value));
        if (!isNaN(n)) this.value = n;
        commit(n);
      });
      controlDiv.appendChild(fInput);
    } else if (s.type === "mark_categories") {
      row.classList.add("settings-row-stacked");
      _renderMarkCategoriesEditor(controlDiv, settingName);
    } else if (s.type === "hotkeys") {
      row.classList.add("settings-row-stacked");
      _renderHotkeysEditor(controlDiv, settingName);
    } else if (s.type === "card_picker") {
      row.classList.add("settings-row-stacked");
      var kind = s.kind === "end" ? "end" : "title";
      _cardPickers.push({ container: controlDiv, settingName: settingName, kind: kind });
      _renderCardPicker(controlDiv, settingName, kind);
    } else if (s.type === "prompt") {
      row.classList.add("settings-row-stacked");
      var phList = s.placeholders || [];
      var hint = el("div", "settings-prompt-placeholders");
      if (phList.length) {
        hint.appendChild(el("span", "settings-prompt-hint-label", "Placeholders:"));
        for (var pi = 0; pi < phList.length; pi++) {
          hint.appendChild(el("code", "settings-prompt-chip", "{" + phList[pi] + "}"));
        }
      } else {
        hint.appendChild(
          el("span", "settings-prompt-hint-label", "Sent verbatim (no placeholders)."),
        );
      }
      controlDiv.appendChild(hint);

      var ta = document.createElement("textarea");
      ta.className = "settings-prompt-textarea";
      ta.autocomplete = "off";
      ta.spellcheck = false;
      ta.rows = 8;
      ta.value = s.value || "";
      ta.addEventListener("change", function () { commit(this.value); });
      controlDiv.appendChild(ta);

      var resetBtn = el("button", "btn btn-small settings-prompt-reset", "Reset to default");
      resetBtn.type = "button";
      resetBtn.addEventListener("click", function () {
        var setting = _findSetting(settingName);
        if (!setting) return;
        ta.value = setting.default || "";
        commit(setting.default);
      });
      controlDiv.appendChild(resetBtn);
    } else {
      var input = document.createElement("input");
      input.type = "number";
      if (s.min !== undefined && s.min !== null) input.min = s.min;
      if (s.max !== undefined && s.max !== null) input.max = s.max;
      if (s.step !== undefined && s.step !== null) input.step = s.step;
      input.value = s.value;
      input.placeholder = String(s.default);
      // Same fallback and clamp as the float row; a cleared field saved 0.
      input.addEventListener("change", function () {
        var n = _clampToSetting(settingName, parseInt(this.value, 10));
        if (!isNaN(n)) this.value = n;
        commit(isNaN(n) ? 0 : n);
      });
      controlDiv.appendChild(input);
    }

    row.appendChild(labelDiv);
    row.appendChild(controlDiv);
    if (s.ai && _aiBlocked(s.ai)) _lockRow(row, s.ai);
    if (s.hostOnly && _isGuest()) _guestLock(row, labelDiv);
    return row;
  }

  // One chip per option; the value lists the pressed ones in option order.
  function _renderMultiSelect(container, s, commit) {
    var wrap = el("div", "settings-multi");
    var labels = s.optionLabels || {};
    var chosen = (s.value || []).slice();
    s.options.forEach(function (option) {
      var chip = el("button", "settings-multi-chip", labels[option] || option);
      chip.type = "button";
      chip.setAttribute("aria-pressed", chosen.indexOf(option) !== -1 ? "true" : "false");
      chip.addEventListener("click", function () {
        var on = chip.getAttribute("aria-pressed") !== "true";
        chip.setAttribute("aria-pressed", on ? "true" : "false");
        chosen = s.options.filter(function (o) {
          return o === option ? on : chosen.indexOf(o) !== -1;
        });
        commit(chosen.slice());
      });
      wrap.appendChild(chip);
    });
    container.appendChild(wrap);
  }

  // ---- Run steps: the Summaries row ----

  // Set while the steps row exists; other settings and model status repaint it.
  var _paintRunSteps = null;
  var STEP_BADGES = {
    warn: { icon: "octicon/alert-16", text: "Model not downloaded" },
    wait: { icon: "octicon/clock-16", text: "Waits for a summary" },
  };

  function _stepIcon(name, cls) {
    var icon = iconMaskSpan(name, { className: "settings-step-icon" + (cls ? " " + cls : "") });
    icon.setAttribute("aria-hidden", "true");
    return icon;
  }

  function _stepArrow() {
    return _stepIcon("arrow-right", "settings-steps-arrow");
  }

  // A corner mark; it sits on the chip's edge, so it adds no width.
  function _stepBadge() {
    var box = el("span", "settings-step-badge hidden");
    box.setAttribute("role", "img");
    box.appendChild(_stepIcon(STEP_BADGES.warn.icon));
    return box;
  }

  function _stepItem(node) {
    var wrap = el("span", "settings-steps-item");
    wrap.setAttribute("role", "listitem");
    wrap.appendChild(node);
    return wrap;
  }

  // "a", "a and b", "a, b and c".
  function _joinWords(words) {
    if (words.length < 2) return words.join("");
    return words.slice(0, -1).join(", ") + " and " + words[words.length - 1];
  }

  function _capitalize(text) {
    return text.charAt(0).toUpperCase() + text.slice(1);
  }

  function _settingValue(name) {
    var found = _findSetting(name);
    return found ? found.value : null;
  }

  // Jump to another page's setting, as the AI note's link does.
  function _openSetting(tab, settingName) {
    _switchTab(tab);
    _focusSetting(settingName);
  }

  function _settingLink(text, tab, settingName) {
    var link = el("button", "settings-ai-link", text);
    link.type = "button";
    link.addEventListener("click", function () { _openSetting(tab, settingName); });
    return link;
  }

  // Redact keeps its one switch in Transcription; this chip shows it and links there.
  function _buildRedactStep(view) {
    var chip = el("button", "settings-step settings-step--link settings-step-stop");
    chip.type = "button";
    chip.appendChild(_stepIcon("eye-slash"));
    chip.appendChild(el("span", "", "Redact"));
    view.redactState = chip.appendChild(el("b", "settings-step-state"));
    chip.appendChild(_stepIcon("octicon/chevron-right-16", "settings-step-go"));
    view.redactBadge = chip.appendChild(_stepBadge());
    chip.addEventListener("click", function () { _openSetting("Transcription", "TRANSCRIBE_REDACT"); });
    view.redact = chip;
    return chip;
  }

  // One switch chip; a native checkbox, so Space toggles and state is announced.
  function _buildSwitchStep(view, option, commit) {
    var s = view.setting;
    var chip = el("label", "settings-step");
    var input = document.createElement("input");
    input.type = "checkbox";
    input.setAttribute("role", "switch");
    input.className = "settings-toggle settings-toggle--sm settings-step-stop";
    if (view.needs[option]) input.setAttribute("aria-describedby", view.braceId);
    input.addEventListener("change", function () {
      // commit repaints the row.
      commit(s.options.filter(function (o) { return view.chips[o].input.checked; }));
    });
    chip.appendChild(input);
    chip.appendChild(el("span", "", view.labels[option] || option));
    view.chips[option] = { chip: chip, input: input, badge: chip.appendChild(_stepBadge()) };
    return chip;
  }

  // The row in running order: Transcript, Redact, then one switch per step.
  function _renderRunSteps(row, labelDiv, container, s, commit) {
    row.classList.add("settings-row-stacked");
    // The row's own sentences stand in for the description.
    labelDiv.removeChild(labelDiv.lastChild);
    var view = {
      setting: s, labels: s.optionLabels || {}, needs: s.needs || {}, chips: {},
      braceId: "settingsStepsNeed", lines: el("div", "settings-steps-lines"),
    };
    var root = el("div", "settings-steps");
    var track = root.appendChild(el("div", "settings-steps-track"));
    track.setAttribute("role", "list");
    track.setAttribute("aria-label", "Steps for a new transcript");
    view.lines.setAttribute("aria-live", "polite");
    root.appendChild(view.lines);
    container.appendChild(root);

    var head = track.appendChild(el("span", "settings-steps-group"));
    var start = el("span", "settings-steps-start");
    start.appendChild(_stepIcon("bars-3-bottom-left"));
    start.appendChild(document.createTextNode("Transcript"));
    head.appendChild(_stepItem(start));
    head.appendChild(_stepArrow());
    head.appendChild(_stepItem(_buildRedactStep(view)));

    // Steps that need another one sit together under a brace.
    var tail = null;
    s.options.forEach(function (option) {
      var chip = _stepItem(_buildSwitchStep(view, option, commit));
      if (!view.needs[option]) {
        head.appendChild(_stepArrow());
        head.appendChild(chip);
        return;
      }
      if (!tail) {
        var after = track.appendChild(el("span", "settings-steps-group"));
        after.appendChild(_stepArrow());
        tail = after.appendChild(el("span", "settings-steps-needs"));
        var brace = tail.appendChild(el("span", "settings-steps-brace"));
        brace.appendChild(el("span", "", "Need a summary")).id = view.braceId;
      }
      tail.insertBefore(chip, tail.lastChild);
    });

    _paintRunSteps = function () { _paintSteps(view); };
    _paintRunSteps();
  }

  // True when the model this step runs is known and not downloaded.
  function _stepModelMissing(option) {
    var llm = (_mv && _mv.llm) || {};
    if (llm.installed === false) return true;
    var agents = llm.agents || [];
    for (var i = 0; i < agents.length; i++) {
      if (agents[i].key !== option) continue;
      var entry = _findModelEntry(
        _settingValue(agents[i].model_setting) || _settingValue("LLM_SUMMARY_MODEL"));
      return !(entry && entry.installed);
    }
    return false;
  }

  function _stepsLine(view, icon, text, link, warn) {
    var row = el("div", "settings-steps-line" + (warn ? " is-warn" : ""));
    row.appendChild(_stepIcon(icon));
    var body = row.appendChild(el("span", "", text + (link ? " " : "")));
    if (link) body.appendChild(link);
    view.lines.appendChild(row);
  }

  // Switches, badges and Redact follow the settings; returns what blocks a run.
  function _paintStepChips(view) {
    var s = view.setting;
    var chosen = _settingValue(s.name) || [];
    var state = { on: {}, blocked: [] };
    s.options.forEach(function (option) {
      var need = view.needs[option];
      var isOn = chosen.indexOf(option) !== -1;
      var kind = !isOn ? "off"
        : _stepModelMissing(option) ? "warn"
        : need && chosen.indexOf(need) === -1 ? "wait"
        : "on";
      state.on[option] = isOn;
      if (kind === "warn") state.blocked.push(option);
      var c = view.chips[option];
      c.input.checked = isOn;
      c.chip.classList.toggle("is-on", isOn);
      c.chip.classList.toggle("is-warn", kind === "warn");
      var mark = STEP_BADGES[kind];
      c.badge.classList.toggle("hidden", !mark);
      if (!mark) return;
      applyMaskIcon(c.badge.firstChild, iconMaskUrl(mark.icon));
      c.badge.setAttribute("aria-label", mark.text);
      c.badge.title = mark.text;
    });

    var redactOn = !!_settingValue("TRANSCRIBE_REDACT");
    // Redact cannot run without its model; transcription then refuses to start.
    state.redactStuck = redactOn && !!_mv && !!_mv.redact && _mv.redact.installed === false;
    view.redactState.textContent = redactOn ? "On" : "Off";
    view.redact.classList.toggle("is-on", redactOn);
    view.redact.classList.toggle("is-warn", state.redactStuck);
    view.redactBadge.classList.toggle("hidden", !state.redactStuck);
    view.redact.setAttribute("aria-label", "Redact: " + (redactOn ? "On" : "Off") +
      (state.redactStuck ? ", model not downloaded" : "") + ". Open in Transcription");
    return state;
  }

  function _paintSteps(view) {
    var s = view.setting;
    var state = _paintStepChips(view);
    var lead = s.options.filter(function (o) { return !view.needs[o]; })[0];
    view.lines.textContent = "";
    if (state.redactStuck) {
      _stepsLine(view, "octicon/alert-16", "Redact needs its model, so transcripts are not made.",
        _settingLink("Open Transcription", "Transcription", "TRANSCRIBE_REDACT"), true);
    }
    if (state.blocked.length) {
      var text = _mv && _mv.llm && _mv.llm.installed === false
        ? "The local AI runtime is not installed, so nothing runs by itself."
        : state.blocked.indexOf(lead) !== -1
          ? "The summary model is not downloaded, so nothing runs by itself."
          : "A model is not downloaded, so the marked steps do not run.";
      _stepsLine(view, "octicon/alert-16", text,
        _settingLink("Open Models", "Models", "LLM_SUMMARY_MODEL"), true);
    }
    if (!state.redactStuck && !state.blocked.length) {
      _stepsLine(view, "octicon/zap-16", _stepsOutcome(view, state.on, lead));
    }
    _stepsLine(view, "users",
      "Speaker labels are " + (_settingValue("TRANSCRIBE_SPEAKERS") ? "on" : "off") + ". Set in",
      _settingLink("Transcription", "Transcription", "TRANSCRIBE_SPEAKERS"));
  }

  // What a new transcript gets by itself, in words.
  function _stepsOutcome(view, on, lead) {
    function named(want) {
      return view.setting.options
        .filter(function (o) { return o !== lead && on[o] === want; })
        .map(function (o) { return (view.labels[o] || o).toLowerCase(); });
    }
    var run = named(true);
    var held = named(false);
    if (!on[lead]) {
      return "Nothing runs by itself. " + (run.length
        ? _capitalize(_joinWords(run)) + " start once you run a summary."
        : "Every step waits for Regenerate.");
    }
    return "A new transcript gets a summary" + (run.length ? ", then " + _joinWords(run) : "") + "." +
      (held.length ? " " + _capitalize(_joinWords(held)) + " wait for Regenerate." : "");
  }

  // ---- Hotkeys editor ----
  // Value holds only overrides {actionId: "combo"}; "" means disabled.

  var _hkRecordCleanup = null;

  function _hkStopRecording() {
    if (_hkRecordCleanup) {
      _hkRecordCleanup();
      _hkRecordCleanup = null;
    }
  }

  function _hkCommit(container, settingName, action, combo) {
    var s = _findSetting(settingName);
    if (!s) return;
    if (!s.value || typeof s.value !== "object") s.value = {};
    if (combo === (action.combos || []).join(" ")) delete s.value[action.id];
    else s.value[action.id] = combo;
    // Apply live for this page; other pages read config on next load.
    window.ClipgenHotkeys.applyOverrides(s.value);
    CLIPGEN_CONFIG.hotkeyOverrides = s.value;
    _updateChanged(settingName);
    _scheduleSave();
    _renderHotkeysEditor(container, settingName);
  }

  function _hkStartRecording(container, settingName, action, chipsEl) {
    _hkStopRecording();
    chipsEl.classList.add("hotkey-recording");
    chipsEl.innerHTML = "";
    chipsEl.appendChild(el("span", "hotkey-record-hint", "Press keys… Esc cancels · ⌫ disables"));
    var conflictEl = null;

    function cleanup() {
      document.removeEventListener("keydown", onRec, true);
      chipsEl.classList.remove("hotkey-recording");
      if (conflictEl && conflictEl.parentNode) conflictEl.parentNode.removeChild(conflictEl);
    }

    function showConflict(combo, conflicts) {
      // One decision at a time: swap the hint for a Replace/Cancel prompt.
      document.removeEventListener("keydown", onRec, true);
      chipsEl.innerHTML = "";
      var names = [];
      for (var i = 0; i < conflicts.length; i++) names.push(conflicts[i].label);
      conflictEl = el("span", "hotkey-conflict");
      conflictEl.appendChild(el("span", "", "Already used by " + names.join(", ") + "."));
      var replaceBtn = el("button", "btn btn-small", "Replace");
      replaceBtn.type = "button";
      replaceBtn.addEventListener("click", function () {
        var s = _findSetting(settingName);
        if (!s) return;
        if (!s.value || typeof s.value !== "object") s.value = {};
        // Never leave two live bindings: disable the previous owners.
        for (var c = 0; c < conflicts.length; c++) s.value[conflicts[c].id] = "";
        _hkRecordCleanup = null;
        cleanup();
        _hkCommit(container, settingName, action, combo);
      });
      var cancelBtn = el("button", "btn btn-small", "Cancel");
      cancelBtn.type = "button";
      cancelBtn.addEventListener("click", function () {
        _hkRecordCleanup = null;
        cleanup();
        _renderHotkeysEditor(container, settingName);
      });
      conflictEl.appendChild(replaceBtn);
      conflictEl.appendChild(cancelBtn);
      chipsEl.appendChild(conflictEl);
    }

    function onRec(e) {
      e.preventDefault();
      e.stopPropagation();
      if (e.key === "Escape") {
        _hkRecordCleanup = null;
        cleanup();
        _renderHotkeysEditor(container, settingName);
        return;
      }
      if (e.key === "Backspace" && !e.metaKey && !e.ctrlKey && !e.altKey && !e.shiftKey) {
        _hkRecordCleanup = null;
        cleanup();
        _hkCommit(container, settingName, action, "");
        return;
      }
      var combo = window.ClipgenHotkeys.normalizeEvent(e);
      if (!combo) return; // modifier-only keydown; keep waiting
      var conflicts = window.ClipgenHotkeys.comboConflicts(combo, action.id);
      if (conflicts.length) {
        showConflict(combo, conflicts);
        return;
      }
      _hkRecordCleanup = null;
      cleanup();
      _hkCommit(container, settingName, action, combo);
    }

    document.addEventListener("keydown", onRec, true);
    _hkRecordCleanup = cleanup;
  }

  function _renderHotkeysEditor(container, settingName) {
    _hkStopRecording();
    container.innerHTML = "";
    var setting = _findSetting(settingName);
    if (!setting) return;
    if (!setting.value || typeof setting.value !== "object") setting.value = {};
    // Keep the live registry in sync with the editor (also after resets).
    window.ClipgenHotkeys.applyOverrides(setting.value);
    CLIPGEN_CONFIG.hotkeyOverrides = setting.value;

    var cat = window.ClipgenHotkeys.catalog();
    var editor = el("div", "hotkey-editor");
    for (var si = 0; si < cat.sections.length; si++) {
      var section = cat.sections[si];
      // Collaboration keys exist only while sharing is on.
      if (section.id === "collab" && !document.documentElement.hasAttribute("data-collab")) continue;
      var rows = [];
      for (var ai = 0; ai < cat.actions.length; ai++) {
        var a = cat.actions[ai];
        if (a.section === section.id && !a.note) rows.push(a);
      }
      if (!rows.length) continue;
      editor.appendChild(el("div", "settings-group-label", section.label));
      for (var ri = 0; ri < rows.length; ri++) {
        editor.appendChild(_hkBuildActionRow(container, settingName, setting, rows[ri]));
      }
    }
    container.appendChild(editor);
  }

  function _hkBuildActionRow(container, settingName, setting, action) {
    var rowEl = el("div", "hotkey-row");
    var overridden = Object.prototype.hasOwnProperty.call(setting.value, action.id);
    if (overridden) rowEl.classList.add("hotkey-row-changed");

    var chips = el("span", "hotkey-chips");
    var combos = window.ClipgenHotkeys.resolvedCombos(action.id);
    if (action.rebindable === false) {
      chips.classList.add("hotkey-fixed");
      chips.appendChild(el("kbd", "hotkey-chip", action.displayKeys || (action.combos || []).join(" ")));
      chips.title = "This shortcut cannot be rebound.";
    } else if (!combos.length) {
      var offChip = el("span", "hotkey-chip hotkey-chip-disabled", "Disabled");
      chips.appendChild(offChip);
    } else {
      for (var ci = 0; ci < combos.length; ci++) {
        chips.appendChild(window.ClipgenHotkeys.fillKeycap(el("kbd", "hotkey-chip"), combos[ci]));
      }
    }
    if (action.rebindable !== false) {
      chips.title = "Click to rebind";
      chips.setAttribute("role", "button");
      chips.tabIndex = 0;
      chips.addEventListener("click", function () {
        _hkStartRecording(container, settingName, action, chips);
      });
    }
    rowEl.appendChild(chips);
    rowEl.appendChild(el("span", "hotkey-label", action.label));

    if (overridden && action.rebindable !== false) {
      var resetBtn = el("button", "btn btn-small hotkey-reset", "Reset");
      resetBtn.type = "button";
      resetBtn.addEventListener("click", function () {
        var s = _findSetting(settingName);
        if (!s || !s.value) return;
        delete s.value[action.id];
        window.ClipgenHotkeys.applyOverrides(s.value);
        CLIPGEN_CONFIG.hotkeyOverrides = s.value;
        _updateChanged(settingName);
        _scheduleSave();
        _renderHotkeysEditor(container, settingName);
      });
      rowEl.appendChild(resetBtn);
    }
    return rowEl;
  }

  function _slugifyKey(label, existingKeys) {
    var base = String(label || "").toLowerCase()
      .replace(/[^a-z0-9]+/g, "_")
      .replace(/^_+|_+$/g, "");
    if (!base) base = "category";
    var key = base;
    var n = 2;
    while (existingKeys.indexOf(key) !== -1) {
      key = base + "_" + n;
      n++;
    }
    return key;
  }

  // In-app picker: WKWebView anchors the native color popover away from the input.
  function _markColorSwatch(color, onChange) {
    var swatch = el("button", "mark-cat-color");
    swatch.type = "button";
    swatch.title = "Pick color";
    swatch.style.background = color;
    swatch.addEventListener("click", function () {
      window.ClipgenColorPicker.open({
        anchor: swatch,
        value: color,
        onInput: function (hex) { swatch.style.background = hex; },
        onChange: function (hex) {
          if (hex === color) return;
          color = hex;
          swatch.style.background = hex;
          onChange(hex);
        },
      });
    });
    return swatch;
  }

  function _renderMarkCategoriesEditor(container, settingName) {
    container.innerHTML = "";
    var setting = _findSetting(settingName);
    if (!setting) return;
    var value = setting.value && typeof setting.value === "object" ? setting.value : {};

    var editor = el("div", "mark-cat-editor");
    var keys = Object.keys(value);
    for (var i = 0; i < keys.length; i++) {
      (function (key) {
        var entry = value[key] || { label: "", color: "#888888" };
        var rowEl = el("div", "mark-cat-row");

        var keyEl = el("span", "mark-cat-key", key);
        keyEl.title = key;
        rowEl.appendChild(keyEl);

        var labelInput = document.createElement("input");
        labelInput.type = "text";
        labelInput.className = "mark-cat-label";
        labelInput.autocomplete = "off";
        labelInput.value = entry.label || "";
        labelInput.placeholder = "Label";
        labelInput.setAttribute("aria-label", "Label for " + key);
        labelInput.addEventListener("change", function () {
          var s = _findSetting(settingName);
          if (!s || !s.value || !s.value[key]) return;
          var v = this.value.trim() || key;
          s.value[key].label = v;
          this.value = v;
          _updateChanged(settingName);
          _scheduleSave();
        });
        rowEl.appendChild(labelInput);

        var swatch = _markColorSwatch(entry.color || "#888888", function (hex) {
          var s = _findSetting(settingName);
          if (!s || !s.value || !s.value[key]) return;
          s.value[key].color = hex;
          _updateChanged(settingName);
          _scheduleSave();
        });
        swatch.setAttribute("aria-label", "Pick color for " + (entry.label || key));
        rowEl.appendChild(swatch);

        var delBtn = el("button", "btn btn-small mark-cat-delete", "Remove");
        delBtn.type = "button";
        delBtn.addEventListener("click", function () {
          var s = _findSetting(settingName);
          if (!s || !s.value) return;
          delete s.value[key];
          _updateChanged(settingName);
          _renderMarkCategoriesEditor(container, settingName);
          _scheduleSave();
        });
        rowEl.appendChild(delBtn);

        editor.appendChild(rowEl);
      })(keys[i]);
    }

    var addRow = el("div", "mark-cat-add-row");
    var addLabel = document.createElement("input");
    addLabel.type = "text";
    addLabel.className = "mark-cat-label";
    addLabel.autocomplete = "off";
    addLabel.placeholder = "New category label";
    addLabel.setAttribute("aria-label", "New category label");
    addRow.appendChild(addLabel);

    var addColorValue = "#888888";
    var addColor = _markColorSwatch(addColorValue, function (hex) {
      addColorValue = hex;
    });
    addColor.setAttribute("aria-label", "Pick color for new category");
    addRow.appendChild(addColor);

    var addBtn = el("button", "btn btn-small", "Add");
    addBtn.type = "button";
    addBtn.addEventListener("click", function () {
      var s = _findSetting(settingName);
      if (!s) return;
      var label = addLabel.value.trim();
      if (!label) {
        addLabel.focus();
        return;
      }
      if (!s.value || typeof s.value !== "object") s.value = {};
      var newKey = _slugifyKey(label, Object.keys(s.value));
      s.value[newKey] = { label: label, color: addColorValue };
      _updateChanged(settingName);
      _renderMarkCategoriesEditor(container, settingName);
      _scheduleSave();
    });
    addRow.appendChild(addBtn);

    editor.appendChild(addRow);
    container.appendChild(editor);
  }

  // ── Titlecard / endcard background picker ──────────────────────────────

  function _fetchCards(force) {
    if (force) {
      _cardsCache = null;
      _cardsCachePromise = null;
    }
    if (_cardsCache) return Promise.resolve(_cardsCache);
    if (_cardsCachePromise) return _cardsCachePromise;
    _cardsCachePromise = apiGet(API_ROOT + "/titlecards")
      .then(function (data) {
        _cardsCachePromise = null;
        if (data && data.ok) _cardsCache = data;
        return data;
      })
      .catch(function () {
        _cardsCachePromise = null;
        return null;
      });
    return _cardsCachePromise;
  }

  function _refreshAllCardPickers() {
    _fetchCards(true).then(function () {
      for (var i = 0; i < _cardPickers.length; i++) {
        var p = _cardPickers[i];
        if (document.body.contains(p.container)) {
          _renderCardPicker(p.container, p.settingName, p.kind);
        }
      }
    });
  }

  function _cardColorSettingName(kind) {
    return kind === "end" ? "ENDCARD_COLOR" : "TITLECARD_COLOR";
  }

  function _cardCurrentColor(kind) {
    var s = _findSetting(_cardColorSettingName(kind));
    return s && s.value ? s.value : "#000000";
  }

  function _cardTile(item, settingName, kind, selectedId) {
    var tile = el("div", "card-tile");
    tile.setAttribute("data-card-id", item.id);
    if (item.id === selectedId) tile.classList.add("is-selected");

    var preview = el("div", "card-tile-preview card-tile-preview--" + item.kind);
    if (item.url) {
      var img = document.createElement("img");
      img.decoding = "async";
      img.src = item.url;
      img.alt = item.label;
      img.loading = "lazy";
      preview.appendChild(img);
    } else if (item.kind === "none") {
      var noneText = kind === "title" ? "No cards" : "No endcard";
      preview.appendChild(el("span", "card-tile-placeholder", noneText));
    } else if (item.kind === "color") {
      preview.style.background = _cardCurrentColor(kind);
    }
    // Approximate the ffmpeg drawtext overlay; endcards carry no text.
    if (kind === "title" && item.kind !== "none") {
      preview.appendChild(el("span", "card-tile-text-overlay", _SAMPLE_TITLE_TEXT));
    }
    tile.appendChild(preview);

    function selectTile() {
      var s = _findSetting(settingName);
      if (!s) return;
      s.value = item.id;
      _updateChanged(settingName);
      var siblings = tile.parentNode.querySelectorAll(".card-tile");
      for (var t = 0; t < siblings.length; t++) {
        siblings[t].classList.remove("is-selected");
      }
      tile.classList.add("is-selected");
      _scheduleSave();
    }
    tile.addEventListener("click", selectTile);

    if (item.kind === "color") {
      // Label row carries an inline swatch that opens the color picker.
      var labelRow = el("div", "card-tile-label-row");
      labelRow.appendChild(pressable(el("span", "card-tile-label", item.label)));
      var box = el("button", "card-tile-color-box");
      box.type = "button";
      box.title = "Pick color";
      box.setAttribute("aria-label", "Pick solid color");
      box.style.background = _cardCurrentColor(kind);
      box.addEventListener("click", function (ev) {
        ev.stopPropagation();
        selectTile();
        _openCardColorPicker(box, preview, kind);
      });
      labelRow.appendChild(box);
      tile.appendChild(labelRow);
    } else {
      tile.appendChild(pressable(el("span", "card-tile-label", item.label)));
    }

    if (item.deletable) {
      var del = el("button", "card-tile-delete", "×");
      del.type = "button";
      del.title = "Remove";
      del.setAttribute("aria-label", "Remove " + item.label);
      del.addEventListener("click", function (ev) {
        ev.stopPropagation();
        _deleteCard(item.id);
      });
      tile.appendChild(del);
    }
    return tile;
  }

  function _openCardColorPicker(box, preview, kind) {
    var colorSettingName = _cardColorSettingName(kind);
    window.ClipgenColorPicker.open({
      anchor: box,
      value: _cardCurrentColor(kind),
      onInput: function (hex) {
        box.style.background = hex;
        preview.style.background = hex;
        var s = _findSetting(colorSettingName);
        if (s) s.value = hex;
      },
      onChange: function (hex) {
        var s = _findSetting(colorSettingName);
        if (s) {
          s.value = hex;
          _updateChanged(colorSettingName);
        }
        _scheduleSave();
      },
    });
  }

  function _cardUploadTile(settingName) {
    var tile = el("div", "card-tile card-tile--upload");
    tile.appendChild(el("span", "card-tile-upload-icon", "+"));
    tile.appendChild(pressable(el("span", "card-tile-label", "Upload")));

    var input = document.createElement("input");
    input.type = "file";
    input.accept = "image/png,image/jpeg,image/webp";
    input.style.display = "none";
    input.addEventListener("change", function () {
      var file = input.files && input.files[0];
      if (file) _uploadCard(file, settingName);
      input.value = "";
    });
    tile.appendChild(input);
    tile.addEventListener("click", function () { input.click(); });
    return tile;
  }

  function _renderCardPicker(container, settingName, kind) {
    container.innerHTML = "";
    var grid = el("div", "settings-card-picker");
    grid.appendChild(el("div", "card-tile card-tile--loading cg-shimmer", "Loading…"));
    container.appendChild(grid);

    _fetchCards(false).then(function (data) {
      grid.innerHTML = "";
      if (!data || !data.ok || !data[kind]) {
        grid.appendChild(el("div", "card-tile card-tile--loading", "Failed to load"));
        return;
      }
      var setting = _findSetting(settingName);
      var selectedId = setting ? setting.value : data[kind].selected;
      var items = data[kind].items || [];
      var frag = document.createDocumentFragment();
      for (var i = 0; i < items.length; i++) {
        frag.appendChild(_cardTile(items[i], settingName, kind, selectedId));
      }
      frag.appendChild(_cardUploadTile(settingName));
      grid.appendChild(frag);
    });
  }

  function _uploadCard(file, settingName) {
    _setStatus("Uploading…", true);
    var form = new FormData();
    form.append("file", file);
    // Manual fetch, not apiPost: FormData upload; keep data.error from non-2xx and r.ok.
    fetch(API_ROOT + "/titlecards/upload", { method: "POST", body: form })
      .then(function (r) {
        return r.json().then(
          function (j) { return { ok: r.ok, body: j }; },
          function () { return { ok: r.ok, body: null }; }
        );
      })
      .then(function (res) {
        var data = res.body;
        if (!res.ok || !data || !data.ok) {
          _setStatus(data && data.error ? data.error : "Upload failed");
          return;
        }
        _setStatus("Uploaded");
        // Auto-select the new image for the picker that triggered the upload.
        var s = _findSetting(settingName);
        if (s && data.item) {
          s.value = data.item.id;
          _updateChanged(settingName);
          _scheduleSave();
        }
        _refreshAllCardPickers();
      })
      .catch(function () {
        _setStatus("Upload failed");
      });
  }

  function _deleteCard(name) {
    _setStatus("Removing…", true);
    apiDelete(API_ROOT + "/titlecards/image/" + encodeURIComponent(name))
      .then(function (data) {
        if (!data || !data.ok) {
          _setStatus((data && data.error) || "Remove failed");
          return;
        }
        _setStatus("Removed");
        // Mirror the server's reset of selections pointing at the deleted file.
        if (data.reset) {
          for (var key in data.reset) {
            var s = _findSetting(key);
            if (s) {
              s.value = data.reset[key];
              _updateChanged(key);
            }
          }
        }
        _refreshAllCardPickers();
      })
      .catch(function (err) {
        _setStatus(err.serverMessage || "Remove failed");
      });
  }

  function _render() {
    _tabsEl.innerHTML = "";
    _panelsEl.innerHTML = "";
    _cardPickers = [];
    _paintRunSteps = null;

    // Partition settings by tab, preserving insertion order from the API.
    var byTab = {};
    for (var i = 0; i < _settings.length; i++) {
      var s = _settings[i];
      var tab = s.tab || "General";
      if (!byTab[tab]) byTab[tab] = [];
      byTab[tab].push(s);
    }

    // Only show pages that have settings; keep the fixed order.
    var pages = [];
    var known = {};
    for (var ti = 0; ti < PAGES.length; ti++) {
      known[PAGES[ti].name] = true;
      if (byTab[PAGES[ti].name]) pages.push(PAGES[ti]);
    }
    // A tab PAGES does not list lands in the last section.
    for (var k in byTab) {
      if (!known[k]) pages.push({ name: k, section: OTHER_SECTION, icon: OTHER_ICON });
    }

    var names = pages.map(function (pg) { return pg.name; });
    if (names.indexOf(_activeTab) === -1 && names.length) _activeTab = names[0];
    _titleEl.textContent = _activeTab;

    var section = null;
    for (var j = 0; j < pages.length; j++) {
      var name = pages[j].name;
      if (pages[j].section !== section) {
        section = pages[j].section;
        _tabsEl.appendChild(el("div", "settings-nav-label", section));
      }
      var tabBtn = el("button", "settings-tab");
      tabBtn.appendChild(iconMaskSpan(pages[j].icon, { className: "settings-tab-icon" }));
      tabBtn.appendChild(el("span", "settings-tab-name", name));
      // Narrow windows hide the name; the icon still needs one.
      tabBtn.title = name;
      tabBtn.type = "button";
      tabBtn.setAttribute("role", "tab");
      tabBtn.setAttribute("data-tab", name);
      // Ten pages get Alt-hold chips; the settings.tab hotkey (1–9, 0) switches.
      if (j < 10) {
        tabBtn.setAttribute("data-hotkey", "settings.tab");
        tabBtn.setAttribute("data-hotkey-combo", String(j));
      }
      if (name === _activeTab) tabBtn.classList.add("is-active");
      tabBtn.setAttribute("aria-selected", name === _activeTab ? "true" : "false");
      tabBtn.addEventListener("click", _makeTabClickHandler(name));
      _tabsEl.appendChild(tabBtn);

      var panel = el("div", "settings-tab-panel");
      panel.setAttribute("data-tab", name);
      if (name !== _activeTab) panel.classList.add("hidden");

      var items = byTab[name];
      var plain = [];
      var advanced = [];
      var slots = [];
      for (var gi = 0; gi < items.length; gi++) {
        var it = items[gi];
        // Hidden settings ship to the client but get no row (e.g. card colors).
        if (it.type === "hidden") continue;
        // Model slots render as tiles in the models block below.
        if (it.type === "model_slot") { slots.push(it); continue; }
        (it.advanced ? advanced : plain).push(it);
      }
      if (name === BROWSER_PAGE) {
        panel.appendChild(el("p", "settings-page-note",
          "Saved in this browser. Other people keep their own."));
      }
      // The model tiles lead their tab; its plain settings follow.
      if (slots.length) panel.appendChild(_buildModelsBlock(slots));
      _appendGroups(panel, plain);

      if (name === "Transcription") panel.appendChild(_buildRedactModelBlock());
      if (name === "Collaboration" && window.ClipgenCollab) panel.appendChild(_buildCollabIdentityBlock());
      if (advanced.length) panel.appendChild(_buildAdvancedBlock(name, advanced));

      var resetTabBtn = el("button", "btn btn-small settings-tab-reset", "Reset this page");
      resetTabBtn.type = "button";
      resetTabBtn.setAttribute("data-hotkey", "settings.resetTab");
      resetTabBtn.addEventListener("click", _makeTabResetHandler(name));
      if (!_isGuest() || name === BROWSER_PAGE) panel.appendChild(resetTabBtn);

      _panelsEl.appendChild(panel);
    }
    _resetNavCursor(true);
  }

  // Arrow keys focus the row itself, so it carries the name and description too.
  function _nameRow(row, s) {
    var label = s.label || s.name;
    labelFields(row, label);
    row.setAttribute("role", "group");
    row.setAttribute("aria-label", label);
    var desc = row.querySelector(".settings-label-desc");
    if (!desc) return;
    desc.id = "settingsDesc-" + s.name;
    row.setAttribute("aria-describedby", desc.id);
  }

  // Rows under group sub-headings, in order, with one note per graying switch.
  function _appendGroups(parent, items) {
    var groups = {};
    var groupOrder = [];
    for (var i = 0; i < items.length; i++) {
      var g = items[i].group || "";
      if (!groups[g]) {
        groups[g] = [];
        groupOrder.push(g);
      }
      groups[g].push(items[i]);
    }
    for (var go = 0; go < groupOrder.length; go++) {
      var gname = groupOrder[go];
      if (gname) parent.appendChild(el("div", "settings-group-label", gname));
      var gitems = groups[gname];
      var noted = {};
      for (var gn = 0; gn < gitems.length; gn++) {
        var gate = gitems[gn].ai;
        if (gate && !noted[gate] && _aiBlocked(gate)) {
          noted[gate] = true;
          parent.appendChild(_aiNote(gate));
        }
      }
      for (var gii = 0; gii < gitems.length; gii++) {
        var gitem = gitems[gii];
        var row;
        if (gitem.type === "ai_switch") row = _buildAiSwitchRow(gitem);
        else if (gitem.type === "agent_switch") row = _buildAgentSwitchRow(gitem);
        else if (gitem.type === "collab_switch") row = _buildCollabSwitchRow(gitem);
        else if (LIST_ROWS[gitem.type]) row = _buildListRow(gitem);
        else row = _buildRow(gitem);
        _nameRow(row, gitem);
        parent.appendChild(row);
      }
    }
  }

  // Page name -> whether its Advanced block is open; kept until the page reloads.
  var _advancedOpen = {};

  // Rarely changed rows fold under one toggle, itself a nav row.
  function _buildAdvancedBlock(tab, items) {
    var wrap = el("div", "settings-advanced");
    var toggle = el("div", "settings-row settings-advanced-toggle");
    toggle.setAttribute("role", "button");
    toggle.setAttribute("data-advanced", tab);
    toggle.appendChild(iconMaskSpan("octicon/chevron-right-16", { className: "settings-advanced-chevron" }));
    toggle.appendChild(el("span", "settings-advanced-title", "Advanced"));
    toggle.appendChild(el("span", "settings-advanced-count"));
    var body = el("div", "settings-advanced-body");
    _appendGroups(body, items);
    toggle.addEventListener("click", function () { _setAdvancedOpen(wrap, !_advancedOpen[tab]); });
    wrap.appendChild(toggle);
    wrap.appendChild(body);
    _setAdvancedOpen(wrap, !!_advancedOpen[tab]);
    _paintAdvancedCount(wrap);
    return wrap;
  }

  function _setAdvancedOpen(wrap, open) {
    var toggle = wrap.querySelector(".settings-advanced-toggle");
    var tab = toggle.getAttribute("data-advanced");
    _advancedOpen[tab] = open;
    toggle.setAttribute("aria-expanded", open ? "true" : "false");
    wrap.querySelector(".settings-advanced-body").classList.toggle("hidden", !open);
    if (_mv && _mv.slots.length && _mv.slots[0].tab === tab) _paintModelSlots();
  }

  // "N changed" beside the toggle, so a closed block still shows edits.
  function _paintAdvancedCount(wrap) {
    var n = wrap.querySelectorAll(".settings-advanced-body .settings-changed").length;
    wrap.querySelector(".settings-advanced-count").textContent = n ? n + " changed" : "";
  }

  function _makeTabClickHandler(name) {
    return function () { _switchTab(name); };
  }

  function _makeTabResetHandler(name) {
    return function () { _resetTab(name); };
  }

  function _switchTab(name) {
    _activeTab = name;
    _titleEl.textContent = name;
    var tabBtns = _tabsEl.querySelectorAll(".settings-tab");
    for (var i = 0; i < tabBtns.length; i++) {
      var b = tabBtns[i];
      if (b.getAttribute("data-tab") === name) {
        b.classList.add("is-active");
        b.setAttribute("aria-selected", "true");
      } else {
        b.classList.remove("is-active");
        b.setAttribute("aria-selected", "false");
      }
    }
    var panels = _panelsEl.querySelectorAll(".settings-tab-panel");
    for (var j = 0; j < panels.length; j++) {
      var p = panels[j];
      if (p.getAttribute("data-tab") === name) p.classList.remove("hidden");
      else p.classList.add("hidden");
    }
    // Park the cursor on the new panel's first row.
    _resetNavCursor(true);
  }

  // ---- Keyboard list navigation ----
  // _navRow is position, _navVisible the ring; mouse mode paints none.
  var _navRow = null;
  var _navVisible = false;

  function _navPanel() {
    return _panelsEl ? _panelsEl.querySelector(".settings-tab-panel:not(.hidden)") : null;
  }

  function _navRows() {
    var panel = _navPanel();
    if (!panel) return [];
    return Array.prototype.filter.call(
      panel.querySelectorAll(".settings-row"),
      function (r) { return r.offsetParent !== null; }
    );
  }

  function _selectNavRow(row, focus) {
    var rows = _navRows();
    for (var i = 0; i < rows.length; i++) {
      var on = rows[i] === row;
      // Ring only in keyboard mode; the roving tabindex follows the position regardless.
      rows[i].classList.toggle("is-nav-selected", on && _navVisible);
      rows[i].tabIndex = on ? 0 : -1;
    }
    _navRow = row || null;
    if (row && focus !== false) {
      // A switch says on or off itself; a row cannot.
      (row.querySelector(".settings-control input.settings-toggle:enabled") || row).focus();
      if (row.scrollIntoView) row.scrollIntoView({ block: "nearest" });
    }
  }

  // Reveal the cursor before the key acts so a move paints the destination.
  function _showNavCursor() {
    if (_navVisible) return;
    _navVisible = true;
    _selectNavRow(_navRow, false);
  }

  // Park on the first row; mouse mode clears instead so ArrowDown hits row 0.
  function _resetNavCursor(focus) {
    if (!_navVisible) {
      _selectNavRow(null, false);
      return;
    }
    var rows = _navRows();
    _selectNavRow(rows.length ? rows[0] : null, !!focus && _isModalOpen());
  }

  function _moveNav(delta) {
    var rows = _navRows();
    if (!rows.length) return false;
    var idx = _navRow ? rows.indexOf(_navRow) : -1;
    var next = idx === -1 ? (delta < 0 ? rows.length - 1 : 0) : idx + delta;
    if (next < 0 || next >= rows.length) return false; // boundary: fall through
    _selectNavRow(rows[next]);
    return true;
  }

  function _fireChange(node) {
    node.dispatchEvent(new Event("change", { bubbles: true }));
  }

  function _isEditableField(t) {
    if (!t || !t.tagName) return false;
    if (t.tagName === "TEXTAREA" || t.tagName === "SELECT") return true;
    if (t.tagName === "INPUT") {
      var ty = (t.type || "text").toLowerCase();
      return ty !== "checkbox" && ty !== "radio" && ty !== "button" && ty !== "submit";
    }
    return false;
  }

  // Left/Right: toggle, cycle, or step. Fires change so per-control handlers persist.
  function _actuateNav(row, dir) {
    if (!row) return;
    if (row.hasAttribute("data-advanced")) { _setAdvancedOpen(row.parentNode, dir > 0); return; }
    var control = row.querySelector(".settings-control");
    if (!control) return;
    // The steps row holds several controls: Left/Right walk them.
    var stops = control.querySelectorAll(".settings-step-stop");
    if (stops.length) {
      var at = Array.prototype.indexOf.call(stops, document.activeElement);
      stops[Math.max(0, Math.min(stops.length - 1, at + dir))].focus();
      return;
    }
    var cb = control.querySelector("input.settings-toggle");
    if (cb) { cb.checked = dir > 0; _fireChange(cb); return; }
    var sel = control.querySelector("select");
    if (sel && !sel.disabled && sel.options.length) {
      var n = sel.options.length;
      sel.selectedIndex = ((sel.selectedIndex + dir) % n + n) % n;
      _fireChange(sel);
      return;
    }
    var num = control.querySelector('input[type="number"]');
    if (num) {
      var step = parseFloat(num.step);
      if (isNaN(step)) step = 1;
      var cur = parseFloat(num.value);
      if (isNaN(cur)) cur = 0;
      num.value = cur + dir * step;
      _fireChange(num); // the float handler re-clamps to min/max
      return;
    }
  }

  // Enter: toggle a bool, else focus the first editable field.
  function _editNav(row) {
    if (!row) return;
    if (row.hasAttribute("data-advanced")) { row.click(); return; }
    var control = row.querySelector(".settings-control");
    if (!control) return;
    // Steps row: Enter presses the focused control, or focuses the first.
    var stop = control.querySelector(".settings-step-stop");
    if (stop) {
      var active = document.activeElement;
      if (control.contains(active) && active.click) active.click();
      else stop.focus();
      return;
    }
    var cb = control.querySelector("input.settings-toggle");
    if (cb) { cb.checked = !cb.checked; _fireChange(cb); return; }
    var field = control.querySelector(
      'input[type="text"], input[type="number"], textarea, select, .settings-multi-chip'
    );
    if (field) {
      field.focus();
      if (field.select) { try { field.select(); } catch (e) {} }
    }
  }

  function _navActive() {
    return _isModalOpen() && !_hkRecordCleanup && !_confirmEl &&
      !window.ClipgenColorPicker.isOpen();
  }

  document.addEventListener("keydown", function (e) {
    if (!_navActive()) return;
    var t = e.target;

    // Edit mode: Esc (or Enter on single-line fields) returns to the cursor.
    if (_isEditableField(t) && _panelsEl && _panelsEl.contains(t)) {
      if (e.key === "Escape") {
        e.preventDefault();
        e.stopPropagation(); // beat the modal-close (bubble) listener below
        _selectNavRow(t.closest ? t.closest(".settings-row") : _navRow);
      } else if (e.key === "Enter" && t.hasAttribute("data-list-entry")) {
        return; // the list row's own handler adds the entry
      } else if (e.key === "Enter" && t.tagName !== "TEXTAREA") {
        e.preventDefault();
        e.stopPropagation();
        _fireChange(t);
        _selectNavRow(t.closest ? t.closest(".settings-row") : _navRow);
      }
      return;
    }

    // Nav mode: only while focus is within the settings list.
    var inPanel = (_panelsEl && _panelsEl.contains(t)) || (_navRow && t === _navRow);
    if (!inPanel) return;
    // Sync the cursor to wherever focus actually landed (e.g. a clicked toggle).
    var here = t && t.closest ? t.closest(".settings-row") : null;
    if (here && here !== _navRow) _selectNavRow(here, false);

    switch (e.key) {
      case "ArrowDown": e.preventDefault(); _showNavCursor(); _moveNav(1); break;
      case "ArrowUp":   e.preventDefault(); _showNavCursor(); _moveNav(-1); break;
      case "ArrowLeft":  e.preventDefault(); _showNavCursor(); _actuateNav(_navRow, -1); break;
      case "ArrowRight": e.preventDefault(); _showNavCursor(); _actuateNav(_navRow, 1); break;
      case "Enter":
        // A focused button inside the row presses itself.
        if (t !== _navRow && t.matches("button, a, [role=button]")) return;
        e.preventDefault(); _showNavCursor(); _editNav(_navRow); break;
      // Space is left to the browser so it still scrolls the settings list.
      default: break;
    }
  }, true);

  // Escape closes. Bubble-phase so the hotkey recorder and color picker (capture, stopPropagation) win.
  document.addEventListener("keydown", function (e) {
    if (e.key !== "Escape") return;
    if (!_root || _root.classList.contains("hidden")) return;
    if (window.ClipgenColorPicker.isOpen()) return;
    // A dialog opened over Settings closes first.
    if (isBlockingModalOpen() && getActiveModalRoot() !== _root) return;
    e.preventDefault();
    // An open confirm closes first; the modal stays.
    if (_confirmEl) {
      _closeConfirm();
      return;
    }
    _close();
  });

  function _isModalOpen() {
    return !!_root && !_root.classList.contains("hidden");
  }

  // Hotkeys wait while a confirm is open.
  function _modalIdle() {
    return _isModalOpen() && !_confirmEl;
  }

  // Cycle tabs with wrap via the buttons' click path (keeps aria state right).
  function _cycleTab(delta) {
    if (!_tabsEl) return;
    var btns = _tabsEl.querySelectorAll(".settings-tab");
    if (!btns.length) return;
    var cur = 0;
    for (var i = 0; i < btns.length; i++) {
      if (btns[i].classList.contains("is-active")) { cur = i; break; }
    }
    btns[((cur + delta) % btns.length + btns.length) % btns.length].click();
  }

  // Modal-only tab hotkeys: digits jump (0 opens the tenth page), Z/X cycle.
  window.ClipgenHotkeys.register([
    {
      id: "settings.tab",
      inModal: true,
      when: _modalIdle,
      handler: function (e, combo) {
        var n = parseInt(combo, 10);
        if (!_tabsEl || isNaN(n)) return;
        var btns = _tabsEl.querySelectorAll(".settings-tab");
        var btn = btns[(n || 10) - 1];
        if (btn) btn.click();
      }
    },
    { id: "settings.cyclePrev", inModal: true, when: _modalIdle, handler: function () { _cycleTab(-1); } },
    { id: "settings.cycleNext", inModal: true, when: _modalIdle, handler: function () { _cycleTab(1); } },
    // Reset hotkeys reuse the buttons' handlers; Shift+R confirms first, like its button.
    { id: "settings.resetTab", inModal: true, when: _modalIdle, handler: function () { _resetTab(_activeTab); } },
    { id: "settings.resetAll", inModal: true, when: _modalIdle, handler: function () { _resetAll(); } }
  ]);

  window.openSettingsModal = function (options) {
    // Page hooks first, so an open from elsewhere still reaches onApply.
    _opts = {};
    var sources = [_pageOpts, options || {}];
    for (var i = 0; i < sources.length; i++) {
      for (var key in sources[i]) {
        if (Object.prototype.hasOwnProperty.call(sources[i], key) && sources[i][key] !== undefined) {
          _opts[key] = sources[i][key];
        }
      }
    }
    if (_opts.initialTab) _activeTab = _opts.initialTab;
    _open();
    _load();
  };

  // Wire TopNav #settingsBtn to the modal. opts: initialTab, version (string|function), onApply(applied, settings).
  window.wireSettingsButton = function (opts) {
    opts = opts || {};
    if (opts.onApply) {
      _pageOpts.onSave = function (applied, settings) {
        opts.onApply(applied, settings);
      };
      _pageOpts.onReset = function (_scope, settings) {
        opts.onApply(null, settings);
      };
    }
    var open = function (tab) {
      window.openSettingsModal({
        initialTab: tab,
        version: typeof opts.version === "function" ? opts.version() : opts.version,
      });
    };
    var btn = document.getElementById("settingsBtn");
    if (btn) btn.addEventListener("click", function () { open(opts.initialTab); });
    // An AI switch toggle reloaded the page; put Settings back where it was.
    var reopen = null;
    try {
      reopen = sessionStorage.getItem(REOPEN_KEY);
      sessionStorage.removeItem(REOPEN_KEY);
    } catch (_e) { /* private mode */ }
    if (reopen) open(reopen);
  };
})();
