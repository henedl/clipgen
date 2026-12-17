/* Overview Investigate tab — ask the local model a question about the study.
 *
 * The local model works the question out with the agent tools (transcript
 * search, the evidence join, Screenspace reads and scans) and ends with an
 * answer plus the moments that support it. Findings an outside agent saved
 * with save_finding land in the same list.
 *
 * Owns no hub data: everything comes from api/investigations on the Overview
 * blueprint. It polls only while a run is live. Lifecycle:
 * OV.investigateActivate / investigateDeactivate.
 */

(function () {
  "use strict";

  var POLL_MS = 1500;
  var EXAMPLE = "Who had trouble finding the export button, and what did they say?";

  var ivState = {
    active: false,
    initialized: false,
    items: [],
    running: false,
    // Which cards have their step list open, by id; a poll re-renders the list.
    stepsOpen: {},
  };
  var dom = {};
  var poller = createPoller(load, POLL_MS, { runImmediately: false });

  function initDom() {
    if (ivState.initialized) return;
    ivState.initialized = true;
    var panel = qs("#investigatePanel");
    if (!panel) return;
    var P = window.ClipgenPrimitives;

    var wrap = el("div", "iv-wrap");
    var form = el("form", "iv-ask");
    dom.input = document.createElement("input");
    dom.input.type = "text";
    dom.input.className = "iv-question";
    dom.input.placeholder = EXAMPLE;
    dom.input.setAttribute("aria-label", "Question about the study");
    form.appendChild(dom.input);
    dom.askBtn = P.createBtn({ label: "Investigate", icon: "octicon/dependabot-16", variant: "solid" });
    dom.askBtn.type = "submit";
    // AI off: utils.js greys this and offers the switch instead.
    dom.askBtn.setAttribute("data-ai", "ai");
    form.appendChild(dom.askBtn);
    form.addEventListener("submit", function (e) {
      e.preventDefault();
      ask();
    });
    wrap.appendChild(form);
    wrap.appendChild(el("p", "iv-hint",
      "The local AI model searches transcripts, observations and video to answer. " +
      "Larger models use the tools more reliably."));
    dom.list = el("div", "iv-list");
    wrap.appendChild(dom.list);
    panel.appendChild(wrap);
  }

  // ---- Data ----

  function load() {
    return apiGet("api/investigations").then(function (data) {
      if (!ivState.active || !data || !data.ok) return;
      ivState.items = data.items || [];
      ivState.running = !!data.running;
      render();
      if (!ivState.running) poller.stop();
    }).catch(function () { /* keep the painted list */ });
  }

  function ask() {
    var question = dom.input.value.trim();
    if (!question || ivState.running) return;
    dom.askBtn.disabled = true;
    apiPost("api/investigations", { question: question }).then(function (data) {
      dom.askBtn.disabled = false;
      if (!data || !data.ok) return;
      dom.input.value = "";
      ivState.items.push(data.item);
      ivState.running = true;
      render();
      poller.start();
    }).catch(function (err) {
      dom.askBtn.disabled = false;
      showToast((err && err.serverMessage) || "Could not start the investigation");
    });
  }

  function stop() {
    apiPost("api/investigations/stop", {}).then(load).catch(function () {
      showToast("Could not stop the investigation");
    });
  }

  function remove(id) {
    apiDelete("api/investigations/" + encodeURIComponent(id)).then(load).catch(function () {
      showToast("Could not delete the investigation");
    });
  }

  // ---- Rendering ----

  function render() {
    // One run at a time; the next question can still be typed.
    dom.askBtn.disabled = ivState.running;
    if (ivState.running) dom.askBtn.setAttribute("data-tooltip", "Wait for the running investigation");
    else dom.askBtn.removeAttribute("data-tooltip");
    dom.list.innerHTML = "";
    if (!ivState.items.length) {
      dom.list.appendChild(el("p", "iv-empty", "No investigations yet. Ask a question above."));
      return;
    }
    // Newest first; the running one is last in the payload.
    for (var i = ivState.items.length - 1; i >= 0; i--) {
      dom.list.appendChild(card(ivState.items[i]));
    }
  }

  function statusLine(item) {
    var steps = (item.steps || []).length;
    if (item.status === "running") {
      var working = el("span", "iv-status cg-shimmer",
        steps ? "Working… " + clipgenPluralUnit(steps, "tool call", "tool calls") : "Starting…");
      return working;
    }
    if (item.status === "failed") return el("span", "iv-status is-error", item.error || "Failed");
    if (item.status === "cancelled") return el("span", "iv-status", "Stopped");
    return null;
  }

  function card(item) {
    var box = el("article", "iv-card");
    var head = el("div", "iv-card-head");
    head.appendChild(el("h3", "iv-card-question", item.question));
    if (item.status === "running") {
      head.appendChild(window.ClipgenPrimitives.createBtn({
        label: "Stop", icon: "stop", size: "sm", onClick: stop,
      }));
    } else {
      var del = window.ClipgenPrimitives.createBtn({
        icon: "x-mark", variant: "bare", size: "sm",
        onClick: function () { remove(item.id); },
      });
      del.setAttribute("aria-label", "Delete investigation");
      del.setAttribute("data-tooltip", "Delete");
      head.appendChild(del);
    }
    box.appendChild(head);

    var status = statusLine(item);
    if (status) box.appendChild(status);

    if (item.answer) {
      var answer = el("div", "iv-answer");
      var lines = item.answer.split("\n");
      for (var i = 0; i < lines.length; i++) {
        if (!lines[i].trim()) continue;
        var p = document.createElement("p");
        p.innerHTML = clipgenRenderInlineMarkdown(lines[i]);
        answer.appendChild(p);
      }
      box.appendChild(answer);
    }

    var evidence = item.evidence || [];
    if (evidence.length) {
      var chips = el("div", "iv-evidence");
      for (var e = 0; e < evidence.length; e++) chips.appendChild(evidenceChip(evidence[e]));
      box.appendChild(chips);
    }

    var steps = item.steps || [];
    if (steps.length) box.appendChild(stepList(item.id, steps));

    var meta = el("div", "iv-meta");
    var maker = agentBadge(item.created_by);
    if (maker) meta.appendChild(maker);
    var parts = [];
    if (item.model) parts.push(item.model);
    var when = new Date(item.finished_at || item.created_at);
    if (!isNaN(when.getTime())) parts.push(when.toLocaleString());
    meta.appendChild(el("span", "", parts.join(" · ")));
    box.appendChild(meta);
    return box;
  }

  // A moment that supports the answer; opens the transcript at that time.
  function evidenceChip(ev) {
    var chip = el("a", "iv-chip");
    chip.href = "/transcripts/" + clipgenBuildHash({ participant: ev.participant, t: ev.start || 0 });
    chip.appendChild(el("span", "iv-chip-who", ev.participant));
    var span = formatTime(ev.start || 0);
    if (ev.end > ev.start) span += "–" + formatTime(ev.end);
    chip.appendChild(el("span", "iv-chip-time cg-mono", span));
    if (ev.note) {
      chip.appendChild(el("span", "iv-chip-note", ev.note));
      chip.setAttribute("data-tooltip", ev.note);
    }
    return chip;
  }

  function stepList(id, steps) {
    var details = document.createElement("details");
    details.className = "iv-steps";
    details.open = !!ivState.stepsOpen[id];
    details.addEventListener("toggle", function () {
      ivState.stepsOpen[id] = details.open;
    });
    details.appendChild(el("summary", "", clipgenPluralUnit(steps.length, "tool call", "tool calls")));
    for (var i = 0; i < steps.length; i++) {
      var step = steps[i];
      var row = el("div", "iv-step" + (step.ok ? "" : " is-error"));
      row.appendChild(el("span", "iv-step-tool cg-mono", step.tool));
      var args = step.arguments ? JSON.stringify(step.arguments) : "";
      row.appendChild(el("span", "iv-step-args cg-mono", args === "{}" ? "" : args));
      if (!step.ok && step.error) row.appendChild(el("span", "iv-step-error", step.error));
      details.appendChild(row);
    }
    return details;
  }

  // ---- Lifecycle ----

  function activate() {
    ivState.active = true;
    initDom();
    load().then(function () {
      if (ivState.active && ivState.running) poller.start();
    });
  }

  function deactivate() {
    ivState.active = false;
    poller.stop();
  }

  window.addEventListener("pagehide", function () { poller.stop(); });

  window.ClipgenOverview.investigateActivate = activate;
  // A collaborator's investigation started or finished.
  window.ClipgenOverview.investigateReload = load;
  window.ClipgenOverview.investigateDeactivate = deactivate;
})();
