/* Overview Investigate tab — ask the local model a question about the study.
 *
 * The local model works the question out with the agent tools (transcript
 * search, the evidence join, Screenspace reads and scans) and ends with an
 * answer plus the moments that support it. Clips, stills and reels it cut
 * show under the answer, resolved through ../studio/api/manifest. Each investigation is a thread:
 * a follow-up asks the model again with the earlier answers in view. Findings
 * an outside agent saved with save_finding land in the same list.
 * A model with vision looks at frames (get_frame); each one is a link that
 * shows the frame on hover and pins it on click.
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
  // Request widths for a hovered and a pinned frame, and a crop's locator.
  var FRAME_HOVER_W = 320;
  var FRAME_PIN_W = 960;
  var FRAME_LOCATOR_W = 320;
  // Largest box a frame is shown in, as [width px, share of the window height].
  var FRAME_HOVER_BOX = [320, 0.4];
  var FRAME_PIN_BOX = [720, 0.6];
  // A small crop is enlarged at most this much.
  var FRAME_MAX_UPSCALE = 3;
  // The one frame popover, the link that opened it, and its pinned state.
  var framePop = { node: null, link: null, pinned: false };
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
      var last = steps ? turn.steps[steps - 1] : null;
      // The loop waits for the work it started; say so.
      var label = !steps ? "Starting…"
        : last.tool === "start_transcription" && last.ok ? "Waiting for the transcript…"
        : last.tool === "run_analysis" && last.ok ? "Waiting for the analysis…"
        : "Working… " + clipgenPluralUnit(steps, "tool call", "tool calls");
      row.appendChild(el("span", "iv-status cg-shimmer", label));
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
    var looked = steps.filter(isFrameStep);
    if (looked.length) {
      var frames = el("div", "iv-frames");
      frames.appendChild(el("span", "iv-frames-label", "Frames looked at"));
      for (var f = 0; f < looked.length; f++) frames.appendChild(frameLink(looked[f].arguments));
      block.appendChild(frames);
    }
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
      // Opening the link plays it.
      if (ref.type === "gif") thumb = loopPreview(thumb);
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
    var img = isVideoLoop(src) ? createLoopVideo(src) : document.createElement("img");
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

  // ---- Frames the model looked at ----

  function isFrameStep(step) {
    return step.tool === "get_frame" && step.ok && step.arguments && step.arguments.participant;
  }

  // The frame as the model saw it; whole drops a zoom's crop.
  function frameUrl(args, width, whole) {
    var url = "../screenspace/api/video/frame/" + encodeURIComponent(args.participant) +
      "/" + encodeURIComponent(args.timestamp || 0) + "?w=" + width;
    var r = args.rect;
    if (r && !whole) url += "&rect=" + [r.x, r.y, r.w, r.h].join(",");
    return url;
  }

  // Hover or focus shows the frame; a click pins it.
  function frameLink(args) {
    var link = el("button", "iv-frame");
    link.type = "button";
    link.setAttribute("aria-haspopup", "dialog");
    link.appendChild(el("span", "iv-frame-icon"));
    link.appendChild(el("span", "iv-chip-who", args.participant));
    link.appendChild(el("span", "iv-chip-time cg-mono", formatTime(args.timestamp || 0)));
    if (args.rect) link.appendChild(el("span", "iv-chip-note", "zoomed"));
    function peek() { if (!framePop.pinned) showFrame(link, args, false); }
    function leave() { if (!framePop.pinned && framePop.link === link) hideFrame(); }
    link.addEventListener("mouseenter", peek);
    link.addEventListener("focus", peek);
    link.addEventListener("mouseleave", leave);
    link.addEventListener("blur", leave);
    link.addEventListener("click", function () {
      if (framePop.pinned && framePop.link === link) hideFrame();
      else showFrame(link, args, true);
    });
    return link;
  }

  function showFrame(link, args, pinned) {
    hideFrame();
    var pop = el("div", "iv-frame-pop" + (pinned ? " is-pinned" : ""));
    pop.setAttribute("role", "dialog");
    var caption = args.participant + " " + formatTime(args.timestamp || 0) + (args.rect ? ", zoomed" : "");
    pop.setAttribute("aria-label", "Frame " + caption);
    var img = document.createElement("img");
    img.className = "iv-frame-img";
    img.alt = "Frame " + caption;
    // The image sets the popover's size, so place it again once it loads.
    img.addEventListener("load", function () {
      if (framePop.node !== pop) return;
      var box = pinned ? FRAME_PIN_BOX : FRAME_HOVER_BOX;
      var scale = Math.min(
        Math.min(box[0], window.innerWidth * 0.9) / img.naturalWidth,
        (window.innerHeight * box[1]) / img.naturalHeight,
        FRAME_MAX_UPSCALE
      );
      img.style.width = Math.round(img.naturalWidth * scale) + "px";
      img.classList.add("is-loaded");
      positionPopoverAnchored(pop, link.getBoundingClientRect());
    });
    img.src = frameUrl(args, pinned ? FRAME_PIN_W : FRAME_HOVER_W, false);
    pop.appendChild(img);
    if (pinned) {
      var foot = el("div", "iv-frame-foot");
      foot.appendChild(el("span", "", caption));
      if (args.rect) foot.appendChild(frameLocator(args));
      pop.appendChild(foot);
    }
    document.body.appendChild(pop);
    positionPopoverAnchored(pop, link.getBoundingClientRect());
    link.classList.toggle("is-pinned", pinned);
    framePop.node = pop;
    framePop.link = link;
    framePop.pinned = pinned;
    if (pinned) document.addEventListener("mousedown", frameOutside, true);
  }

  // Where a zoom sits: the whole frame with the crop outlined.
  function frameLocator(args) {
    var r = args.rect;
    var box = el("div", "iv-frame-locator");
    var whole = document.createElement("img");
    whole.alt = "";
    whole.src = frameUrl(args, FRAME_LOCATOR_W, true);
    box.appendChild(whole);
    var mark = el("span", "iv-frame-locator-rect");
    mark.style.left = r.x * 100 + "%";
    mark.style.top = r.y * 100 + "%";
    mark.style.width = r.w * 100 + "%";
    mark.style.height = r.h * 100 + "%";
    box.appendChild(mark);
    return box;
  }

  function hideFrame() {
    if (!framePop.node) return false;
    framePop.node.remove();
    if (framePop.link) framePop.link.classList.remove("is-pinned");
    document.removeEventListener("mousedown", frameOutside, true);
    framePop.node = null;
    framePop.link = null;
    framePop.pinned = false;
    return true;
  }

  // A click outside a pinned frame closes it; its own link toggles it instead.
  function frameOutside(e) {
    if (framePop.node.contains(e.target) || framePop.link.contains(e.target)) return;
    hideFrame();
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
      if (isFrameStep(step)) row.appendChild(frameLink(step.arguments));
      else row.appendChild(el("span", "iv-step-args cg-mono", args === "{}" ? "" : args));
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
    hideFrame();
  }

  window.ClipgenHotkeys.registerEscape(function () {
    return ivState.active && framePop.pinned && hideFrame();
  });

  window.addEventListener("pagehide", function () { poller.stop(); });

  window.ClipgenOverview.investigateActivate = activate;
  // A collaborator's investigation started or finished.
  window.ClipgenOverview.investigateReload = load;
  window.ClipgenOverview.investigateDeactivate = deactivate;
})();
