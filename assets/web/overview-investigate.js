/* Overview Investigate tab — ask the local model a question about the study.
 *
 * The local model works the question out with the agent tools (transcript
 * search, the evidence join, Screenspace reads and scans) and ends with an
 * answer plus the moments that support it. Clips, stills and reels it cut
 * show under the answer, resolved through ../studio/api/manifest. Each investigation is a thread:
 * a follow-up asks the model again with the earlier answers in view. Findings
 * an outside agent saved with save_finding land in the same list.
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
    // Id of the thread with a running turn, or "".
    running: "",
    // Which turns have their step list open, by "id:index".
    stepsOpen: {},
    // Painted cards by id: {sig, node, sendBtn}; unchanged ones are kept.
    cards: {},
    // Studio artifact and reel records by id, from the manifest.
    media: {},
    // The artifact ids the last manifest fetch was for.
    mediaKey: "",
  };
  var MEDIA_LABELS = { clip: "Clip", screen: "Screenshot", gif: "GIF", reel: "Reel" };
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
      ask(dom.input, dom.askBtn, "");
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
      ivState.running = data.running || "";
      render();
      if (!ivState.running) poller.stop();
      return loadMedia();
    }).catch(function () { /* keep the painted list */ });
  }

  function mediaIds() {
    var ids = [];
    for (var i = 0; i < ivState.items.length; i++) {
      var turns = ivState.items[i].turns || [];
      for (var t = 0; t < turns.length; t++) {
        var refs = turns[t].artifacts || [];
        for (var r = 0; r < refs.length; r++) ids.push(refs[r].id);
      }
    }
    return ids;
  }

  // Fetch the manifest when a finding names an artifact not yet known.
  function loadMedia() {
    var ids = mediaIds();
    var key = ids.join(",");
    var missing = ids.some(function (id) { return !ivState.media[id]; });
    if (!missing || key === ivState.mediaKey) return null;
    ivState.mediaKey = key;
    return apiGet("../studio/api/manifest").then(function (data) {
      if (!data || !data.ok) return;
      var media = {};
      var arts = data.artifacts || [];
      for (var i = 0; i < arts.length; i++) media[arts[i].id] = arts[i];
      var reels = data.reels || [];
      for (var r = 0; r < reels.length; r++) media[reels[r].id] = reels[r];
      ivState.media = media;
      if (ivState.active) render();
    });
  }

  // A new question, or a follow-up when thread names an investigation.
  function ask(input, btn, thread) {
    var question = input.value.trim();
    if (!question || ivState.running) return;
    btn.disabled = true;
    var body = { question: question };
    if (thread) body.thread = thread;
    apiPost("api/investigations", body).then(function (data) {
      btn.disabled = false;
      if (!data || !data.ok) return;
      input.value = "";
      var at = -1;
      for (var i = 0; i < ivState.items.length; i++) {
        if (ivState.items[i].id === data.item.id) at = i;
      }
      if (at >= 0) ivState.items[at] = data.item;
      else ivState.items.push(data.item);
      ivState.running = data.item.id;
      render();
      poller.start();
    }).catch(function (err) {
      btn.disabled = false;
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
    dom.askBtn.disabled = !!ivState.running;
    if (ivState.running) dom.askBtn.setAttribute("data-tooltip", "Wait for the running investigation");
    else dom.askBtn.removeAttribute("data-tooltip");
    if (!ivState.items.length) {
      ivState.cards = {};
      dom.list.innerHTML = "";
      dom.list.appendChild(el("p", "iv-empty", "No investigations yet. Ask a question above."));
      return;
    }
    // Rebuild only changed cards, so a half-typed follow-up survives a poll.
    var cards = {};
    var nodes = [];
    for (var i = ivState.items.length - 1; i >= 0; i--) {
      var item = ivState.items[i];
      // Repaint once the manifest resolves this card's artifacts.
      var sig = JSON.stringify(item) + mediaSig(item);
      var entry = ivState.cards[item.id];
      if (!entry || entry.sig !== sig) entry = card(item, sig);
      cards[item.id] = entry;
      if (entry.sendBtn) entry.sendBtn.disabled = !!ivState.running;
      nodes.push(entry.node);
    }
    // Drop stale nodes first; moving a kept node would drop its focus.
    for (var c = dom.list.children.length - 1; c >= 0; c--) {
      if (nodes.indexOf(dom.list.children[c]) < 0) dom.list.removeChild(dom.list.children[c]);
    }
    for (var n = 0; n < nodes.length; n++) {
      if (dom.list.children[n] !== nodes[n]) dom.list.insertBefore(nodes[n], dom.list.children[n] || null);
    }
    ivState.cards = cards;
  }

  function mediaSig(item) {
    var sig = "";
    var turns = item.turns || [];
    for (var t = 0; t < turns.length; t++) {
      var refs = turns[t].artifacts || [];
      for (var r = 0; r < refs.length; r++) sig += ivState.media[refs[r].id] ? "1" : "0";
    }
    return sig;
  }

  function statusLine(turn) {
    var steps = (turn.steps || []).length;
    if (turn.status === "running") {
      var row = el("div", "iv-running");
      row.appendChild(el("span", "iv-status cg-shimmer",
        steps ? "Working… " + clipgenPluralUnit(steps, "tool call", "tool calls") : "Starting…"));
      row.appendChild(window.ClipgenPrimitives.createBtn({
        label: "Stop", icon: "stop", size: "sm", onClick: stop,
      }));
      return row;
    }
    if (turn.status === "failed") return el("span", "iv-status is-error", turn.error || "Failed");
    if (turn.status === "cancelled") return el("span", "iv-status", "Stopped");
    return null;
  }

  function card(item, sig) {
    var turns = item.turns || [];
    var live = ivState.running === item.id;
    var box = el("article", "iv-card");
    var head = el("div", "iv-card-head");
    head.appendChild(el("h3", "iv-card-question", turns.length ? turns[0].question : ""));
    if (!live) {
      var del = window.ClipgenPrimitives.createBtn({
        icon: "x-mark", variant: "bare", size: "sm",
        onClick: function () { remove(item.id); },
      });
      del.setAttribute("aria-label", "Delete investigation");
      del.setAttribute("data-tooltip", "Delete");
      head.appendChild(del);
    }
    box.appendChild(head);
    for (var t = 0; t < turns.length; t++) box.appendChild(turnBlock(item.id, turns[t], t));
    var entry = { sig: sig, node: box, sendBtn: null };
    if (!live) {
      var follow = followUpForm(item.id);
      box.appendChild(follow.form);
      entry.sendBtn = follow.btn;
    }
    return entry;
  }

  // One question and its answer; the first question is the card's title.
  function turnBlock(id, turn, index) {
    var block = el("section", "iv-turn");
    if (index > 0) block.appendChild(el("p", "iv-turn-question", turn.question));

    var status = statusLine(turn);
    if (status) block.appendChild(status);

    if (turn.answer) {
      var answer = el("div", "iv-answer");
      var lines = turn.answer.split("\n");
      for (var i = 0; i < lines.length; i++) {
        if (!lines[i].trim()) continue;
        var p = document.createElement("p");
        p.innerHTML = clipgenRenderInlineMarkdown(lines[i]);
        answer.appendChild(p);
      }
      block.appendChild(answer);
    }

    var evidence = turn.evidence || [];
    if (evidence.length) {
      var chips = el("div", "iv-evidence");
      for (var e = 0; e < evidence.length; e++) chips.appendChild(evidenceChip(evidence[e]));
      block.appendChild(chips);
    }

    var refs = turn.artifacts || [];
    if (refs.length) block.appendChild(mediaStrip(refs, evidence));

    var steps = turn.steps || [];
    if (steps.length) block.appendChild(stepList(id + ":" + index, steps));

    var meta = el("div", "iv-meta");
    var maker = agentBadge(turn.created_by);
    if (maker) meta.appendChild(maker);
    var parts = [];
    if (turn.model) parts.push(turn.model);
    var when = new Date(turn.finished_at || turn.created_at);
    if (!isNaN(when.getTime())) parts.push(when.toLocaleString());
    meta.appendChild(el("span", "", parts.join(" · ")));
    block.appendChild(meta);
    return block;
  }

  function followUpForm(id) {
    var form = el("form", "iv-followup");
    var input = document.createElement("input");
    input.type = "text";
    input.className = "iv-followup-input";
    input.placeholder = "Ask a follow-up";
    input.setAttribute("aria-label", "Follow-up question");
    form.appendChild(input);
    var btn = window.ClipgenPrimitives.createBtn({ icon: "paper-airplane", variant: "bare", size: "sm" });
    btn.type = "submit";
    btn.setAttribute("aria-label", "Ask");
    btn.setAttribute("data-tooltip", "Ask");
    btn.setAttribute("data-ai", "ai");
    form.appendChild(btn);
    form.addEventListener("submit", function (e) {
      e.preventDefault();
      ask(input, btn, id);
    });
    return { form: form, btn: btn };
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

  // Clips, stills and reels the answer made; videos play in place.
  function mediaStrip(refs, evidence) {
    var wrap = el("div", "iv-media");
    var strip = el("div", "iv-media-strip");
    var player = el("div", "iv-player");
    player.hidden = true;
    for (var i = 0; i < refs.length; i++) strip.appendChild(mediaTile(refs[i], evidence, player));
    wrap.appendChild(strip);
    wrap.appendChild(player);
    return wrap;
  }

  function mediaTile(ref, evidence, player) {
    var label = MEDIA_LABELS[ref.type] || "Clip";
    var rec = ivState.media[ref.id];
    if (!rec) return el("span", "iv-media-gone", label + " removed");
    var src = "../studio/media/" + encodeURIComponent(rec.file);
    var still = ref.type === "screen" || ref.type === "gif";
    var tile = el(still ? "a" : "button", "iv-media-tile");
    var thumb;
    if (still) {
      tile.href = src;
      tile.target = "_blank";
      tile.rel = "noopener";
      thumb = mediaImg(src, tile);
    } else {
      tile.type = "button";
      // A reel has no participant; its first moment posters it.
      var first = evidence[0] || {};
      var pid = rec.participant || first.participant;
      var at = rec.participant ? rec.start : first.start;
      thumb = pid
        ? mediaImg("../studio/api/thumbnail/" + encodeURIComponent(pid) + "/" + Math.max(0, Math.floor(at || 0)), tile)
        : el("span", "iv-media-thumb");
      tile.classList.add("is-video");
      if (!pid) tile.classList.add("is-noposter");
      tile.addEventListener("click", function () { playMedia(rec, src, player, tile); });
    }
    tile.appendChild(thumb);
    var meta = el("span", "iv-media-meta");
    meta.appendChild(el("span", "iv-media-kind", label));
    if (rec.participant) {
      var when = rec.participant + " " + formatTime(rec.start || 0);
      meta.appendChild(el("span", "iv-media-time cg-mono", when));
    }
    tile.appendChild(meta);
    if (rec.description) tile.setAttribute("data-tooltip", rec.description);
    return tile;
  }

  function mediaImg(src, tile) {
    var img = document.createElement("img");
    img.className = "iv-media-thumb";
    img.loading = "lazy";
    img.alt = "";
    img.src = src;
    img.addEventListener("error", function () { tile.classList.add("is-noposter"); });
    return img;
  }

  // One player per strip; a second click on the playing tile closes it.
  function playMedia(rec, src, player, tile) {
    var playing = tile.classList.contains("is-playing");
    var tiles = tile.parentNode.children;
    for (var i = 0; i < tiles.length; i++) tiles[i].classList.remove("is-playing");
    player.textContent = "";
    player.hidden = playing;
    if (playing) return;
    tile.classList.add("is-playing");
    var vid = document.createElement("video");
    vid.className = "iv-player-video";
    vid.controls = true;
    vid.autoplay = true;
    vid.src = src;
    player.appendChild(vid);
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
