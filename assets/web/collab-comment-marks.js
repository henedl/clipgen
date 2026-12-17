/* clipgen comment marks — collab-comment-marks.js
 *
 * Loaded after collab-comment-cursor.js, only while collaboration is on.
 * Exposes window.ClipgenCommentMarks. Draws where threads sit outside lines
 * and scan cards:
 *   - count badges on Screenspace results and heatmaps, Studio queue and stash
 *     cards, Composer cut rows and Workflows nodes (once a thread exists);
 *   - bubble markers on the Screenspace and Composer timelines (TIMED);
 *   - points on their frames for frame comments near the playhead.
 *
 * Contracts:
 *  - Pages gain no markup. Badges are found and re-added by selector after
 *    every render; the timeline calls paint() through a guarded hook.
 *  - Writes to the DOM only when something changed, so the subtree observer
 *    on the results list settles instead of looping.
 *  - Names and text come from other people: textContent and attributes only.
 */

(function () {
  "use strict";

  var CC = window.ClipgenCollab;
  if (!CC) return;
  var CM = window.ClipgenComments;
  if (!CM) return;

  // A frame comment shows while the playhead is this close to its time.
  var FRAME_WINDOW_S = 0.5;

  function ss() {
    return window.ClipgenScreenspace || null;
  }

  function co() {
    return window.ClipgenComposer || null;
  }

  function selectedTask() {
    var S = ss();
    return S && S.state ? S.state.selectedTaskId || "" : "";
  }

  function attrOf(name) {
    return function (node) { return node.getAttribute(name) || ""; };
  }

  function setText(node, text) {
    if (node.textContent !== text) node.textContent = text;
  }

  function setAttr(node, name, value) {
    if (node.getAttribute(name) !== value) node.setAttribute(name, value);
  }

  function stopPress(event) {
    // A timeline would scrub, a frame draw, a card drag.
    event.stopPropagation();
  }

  // ---- Badges ----

  // Per page: list root, item, the kind a badge counts, its id, where it goes.
  var BADGES = {
    screenspace: [
      {
        root: "#resultsList", item: ".result-row[data-result-index]", kind: "screenspace-result",
        id: function (row) {
          var task = selectedTask();
          return task ? task + "#" + row.getAttribute("data-result-index") : "";
        },
      },
      {
        root: "#resultsList", item: ".heatmap-thumb[data-heatmap]", kind: "screenspace-heatmap",
        id: function (thumb) {
          var task = selectedTask();
          return task ? task + ":" + thumb.getAttribute("data-heatmap") : "";
        },
      },
    ],
    studio: [
      { root: "#artifactsList", item: ".queue-card[data-clip-key]", kind: "studio-clip", id: attrOf("data-clip-key") },
      { root: "#reelList", item: ".queue-card[data-clip-key]", kind: "studio-clip", id: attrOf("data-clip-key") },
      {
        root: "#stashedArtifactsList", item: ".stash-card[data-stash-id]", kind: "studio-stash",
        id: attrOf("data-stash-id"), before: ".stash-card-remove",
      },
      {
        root: "#stashedReelsList", item: ".stash-card[data-stash-id]", kind: "studio-stash",
        id: attrOf("data-stash-id"), before: ".stash-card-remove",
      },
    ],
    composer: [
      {
        root: "#coCutList", item: ".co-cut-item[data-cut-id]", kind: "composer-cut",
        id: attrOf("data-cut-id"), into: ".co-cut-row", before: ".co-cut-delete",
      },
    ],
    workflows: [
      {
        root: "#wfWorld", item: ".wf-node[data-node-id]", kind: "workflow-node",
        id: function (card) {
          var bp = CC.context().bp || "";
          return bp ? bp + ":" + card.getAttribute("data-node-id") : "";
        },
        into: ".wf-node-title", before: ".wf-node-help, .wf-node-mute",
      },
    ],
  };

  var badgeSpecs = BADGES[CC.page] || [];

  function badgeClick(event) {
    // The row, card or thumb's own click would seek, select or recall.
    event.stopPropagation();
    event.preventDefault();
    var btn = event.currentTarget;
    var item = btn._item || btn.parentNode;
    var cursor = window.ClipgenCommentCursor;
    var hit = cursor ? cursor.targetFor(item) : null;
    if (!hit) return;
    CM.openThread(hit.target, btn, hit.title);
  }

  function paintBadge(btn, kind, id) {
    var n = CM.openCount(kind, id);
    setAttr(btn, "data-comment-key", kind + "|" + id);
    setText(btn.querySelector(".collab-count"), n ? String(n) : "");
    var open = n > 0;
    var resolved = !open && CM.hasThreads(kind, id);
    if (btn.classList.contains("has-comments") !== open) btn.classList.toggle("has-comments", open);
    if (btn.classList.contains("has-resolved") !== resolved) btn.classList.toggle("has-resolved", resolved);
  }

  function paintBadges() {
    for (var s = 0; s < badgeSpecs.length; s++) {
      var spec = badgeSpecs[s];
      var root = document.querySelector(spec.root);
      if (!root) continue;
      var items = root.querySelectorAll(spec.item);
      for (var i = 0; i < items.length; i++) {
        var id = spec.id(items[i]);
        var host = spec.into ? items[i].querySelector(spec.into) : items[i];
        if (!id || !host) continue;
        var btn = host.querySelector(":scope > .collab-comment-badge");
        if (!btn) {
          btn = CM.countButton("collab-comment-badge", "Comments");
          btn.addEventListener("click", badgeClick);
          // A press or drag from the badge would move or select the card.
          btn.setAttribute("draggable", "false");
          btn.addEventListener("mousedown", stopPress);
          var before = spec.before ? host.querySelector(spec.before) : null;
          if (before && before.parentNode === host) host.insertBefore(btn, before);
          else host.appendChild(btn);
        }
        btn._item = items[i];
        paintBadge(btn, spec.kind, id);
      }
    }
  }

  // ---- Timeline and frame ----

  // Per page: timed kinds, rail and frame hosts, picture box, view, seek.
  var TIMED = {
    screenspace: {
      kinds: ["screenspace-moment", "screenspace-result"],
      rail: "timelineCanvasWrapper", frame: "frameContainer", picture: "overlayCanvas",
      view: function () {
        var S = ss();
        var info = S && S.state ? S.state.videoInfo : null;
        var canvas = document.getElementById("timelineCanvas");
        if (!info || !(info.duration > 0) || !canvas) return null;
        return {
          start: S.state.timelineOffset || 0,
          length: info.duration / (S.state.timelineZoom || 1),
          width: canvas.clientWidth,
          left: canvas.offsetLeft,
          now: S.state.currentTimestamp || 0,
        };
      },
      loadAt: function (t) {
        var S = ss();
        if (S && S.loadFrame && Math.abs((S.state.currentTimestamp || 0) - t) > 0.05) S.loadFrame(t);
      },
    },
    composer: {
      kinds: ["composer-moment", "composer-cut"],
      rail: "coTimelineWrapper", frame: "coVideoFrame", picture: "coAnnotateCanvas",
      view: function () {
        var C = co();
        var canvas = document.getElementById("coTimelineCanvas");
        if (!C || !C.state || !(C.state.duration > 0) || !canvas) return null;
        return {
          start: C.state.offset || 0,
          length: C.state.duration / (C.state.zoom || 1),
          width: canvas.clientWidth,
          left: canvas.offsetLeft,
          now: C.state.playhead || 0,
        };
      },
      loadAt: function (t) {
        var C = co();
        if (C && C.seekVideo && Math.abs((C.state.playhead || 0) - t) > 0.05) C.seekVideo(t);
      },
    },
  };

  var timed = TIMED[CC.page] || null;
  var rail = null;
  var points = null;
  var draft = null;

  // Open threads with a time for the participant shown, one entry per place.
  function timedPlaces() {
    var pid = CC.context().pid || "";
    var places = {};
    var order = [];
    var list = CM.threads(function (c) {
      var t = c.target || {};
      return !c.orphan && t.participant === pid && timed.kinds.indexOf(t.kind) !== -1;
    });
    for (var i = 0; i < list.length; i++) {
      var root = list[i].root;
      var key = root.target.kind + "|" + root.target.id;
      if (!places[key]) {
        places[key] = { target: root.target, roots: [], open: 0 };
        order.push(key);
      }
      places[key].roots.push(root);
      if (!root.resolved) places[key].open += 1 + list[i].replies.length;
    }
    return order.map(function (key) { return places[key]; });
  }

  function ensureLayers() {
    var wrap = document.getElementById(timed.rail);
    if (wrap && (!rail || rail.parentNode !== wrap)) {
      rail = el("div", "collab-comment-rail");
      wrap.appendChild(rail);
    }
    var frame = document.getElementById(timed.frame);
    if (frame && (!points || points.parentNode !== frame)) {
      points = el("div", "collab-comment-points");
      frame.appendChild(points);
    }
  }

  // Keep the point layer over the picture box.
  function fitPoints() {
    var canvas = document.getElementById(timed.picture);
    if (!points || !canvas) return false;
    setAttr(points, "style",
      "left:" + canvas.offsetLeft + "px;top:" + canvas.offsetTop + "px;width:"
      + canvas.offsetWidth + "px;height:" + canvas.offsetHeight + "px");
    return canvas.offsetWidth > 0;
  }

  function markerClick(event) {
    event.stopPropagation();
    event.preventDefault();
    var node = event.currentTarget;
    var place = node._place;
    if (!place) return;
    timed.loadAt(place.target.start || 0);
    CM.openThread(place.target, node, CM.targetLabel(place.target));
  }


  function marker(cls, place) {
    var node = el("button", "collab-comment-marker " + cls);
    node.type = "button";
    node.appendChild(iconMaskSpan("chat-bubble-oval-left-ellipsis", { className: "collab-icon" }));
    node.appendChild(el("span", "collab-count"));
    node.addEventListener("click", markerClick);
    node.addEventListener("mousedown", stopPress);
    node.addEventListener("pointerdown", stopPress);
    node._place = place;
    return node;
  }

  function paintMarker(node, place) {
    node._place = place;
    var first = place.roots[0];
    setAttr(node, "data-comment-key", place.target.kind + "|" + place.target.id);
    var tip = (first.author || "Someone") + ": " + String(first.body || "").slice(0, 80);
    setAttr(node, "data-tooltip", tip);
    setAttr(node, "aria-label", "Comments at " + formatTime(place.target.start || 0));
    node.style.setProperty("--collab-hue", String(CC.hueFor(String(first.created_by || "").replace(/^user:/, ""))));
    setText(node.querySelector(".collab-count"), place.roots.length > 1 ? String(place.roots.length) : "");
    node.classList.toggle("is-resolved", !place.open);
  }

  // Reuse marker nodes by key, so a repaint mid-hover keeps the tooltip.
  function syncMarkers(layer, cls, wanted, position) {
    var existing = {};
    var nodes = layer.querySelectorAll(".collab-comment-marker:not(.is-draft)");
    for (var i = 0; i < nodes.length; i++) existing[nodes[i].getAttribute("data-comment-key")] = nodes[i];
    for (var w = 0; w < wanted.length; w++) {
      var key = wanted[w].target.kind + "|" + wanted[w].target.id;
      var node = existing[key];
      if (node) delete existing[key];
      else {
        node = marker(cls, wanted[w]);
        layer.appendChild(node);
      }
      paintMarker(node, wanted[w]);
      position(node, wanted[w]);
    }
    for (var gone in existing) layer.removeChild(existing[gone]);
  }

  function railX(v, start) {
    return v.left + ((start - v.start) / v.length) * v.width;
  }

  function paintTimed() {
    ensureLayers();
    if (!rail || !points) return;
    var v = timed.view();
    var places = v ? timedPlaces() : [];
    var onRail = places.filter(function (p) {
      var t = p.target.start || 0;
      return t >= v.start && t <= v.start + v.length;
    });
    syncMarkers(rail, "is-rail", onRail, function (node, place) {
      node.style.left = railX(v, place.target.start || 0) + "px";
    });
    var shown = fitPoints() ? places.filter(function (p) {
      return p.target.x != null && Math.abs((p.target.start || 0) - v.now) <= FRAME_WINDOW_S;
    }) : [];
    syncMarkers(points, "is-point", shown, function (node, place) {
      node.style.left = place.target.x * 100 + "%";
      node.style.top = place.target.y * 100 + "%";
    });
    if (draft) placeDraft();
  }

  // ---- Draft: where a new moment will go, the popover's anchor until sent ----

  function placeDraft() {
    var v = timed.view();
    var t = draft.target;
    if (t.x != null) {
      draft.node.style.left = t.x * 100 + "%";
      draft.node.style.top = t.y * 100 + "%";
    } else if (v) {
      draft.node.style.left = railX(v, t.start || 0) + "px";
    }
  }

  function makeDraft(target) {
    dropDraft();
    if (!timed) return null;
    ensureLayers();
    var layer = target.x != null ? points : rail;
    if (!layer) return null;
    if (target.x != null) fitPoints();
    var node = el("span", "collab-comment-marker is-draft " + (target.x != null ? "is-point" : "is-rail"));
    node.appendChild(iconMaskSpan("chat-bubble-oval-left-ellipsis", { className: "collab-icon" }));
    node.style.setProperty("--collab-hue", String(CC.me().hue || 0));
    layer.appendChild(node);
    draft = { target: target, node: node };
    placeDraft();
    return node;
  }

  function dropDraft() {
    if (!draft) return;
    if (draft.node.parentNode) draft.node.parentNode.removeChild(draft.node);
    draft = null;
  }

  // ---- Wiring ----

  var frame = 0;

  // Many triggers per frame (playback ticks, renders): paint once.
  function paint() {
    if (frame) return;
    frame = window.requestAnimationFrame(function () {
      frame = 0;
      paintBadges();
      if (timed) paintTimed();
    });
  }

  function watchRoots() {
    var seen = {};
    for (var s = 0; s < badgeSpecs.length; s++) {
      var root = document.querySelector(badgeSpecs[s].root);
      if (!root || seen[badgeSpecs[s].root]) continue;
      seen[badgeSpecs[s].root] = true;
      // Results add rows in chunks below the list root.
      new MutationObserver(paint).observe(root, { childList: true, subtree: true });
    }
  }

  // Deep links: bring a thread's place into the page before it is looked for.
  function revealAt(target) {
    timed.loadAt(target.start || 0);
  }

  function revealCut(target) {
    var C = co();
    if (C && C.selectCut) C.selectCut(target.id);
    revealAt(target);
  }

  // Open the node's blueprint; its badge then exists to be found.
  function revealNode(target) {
    var W = window.ClipgenWorkflows;
    if (!W || !W.state || W.state.activeBlueprintId === target.blueprint) return;
    var list = W.state.blueprints || [];
    for (var i = 0; i < list.length; i++) {
      if (list[i].id === target.blueprint && W.openBlueprint) W.openBlueprint(list[i]);
    }
  }

  function revealTask(target) {
    var card = null;
    var cards = document.querySelectorAll("#taskList .task-card[data-task-id]");
    for (var i = 0; i < cards.length; i++) {
      if (cards[i].getAttribute("data-task-id") === target.task) card = cards[i];
    }
    if (card && !card.classList.contains("selected")) card.click();
  }

  function start() {
    watchRoots();
    CM.addDecorator(paint);
    CM.onChange(paint);
    CM.onClose(dropDraft);
    if (CC.page === "screenspace") {
      CM.setReveal("screenspace-moment", revealAt);
      CM.setReveal("screenspace-result", revealAt);
      CM.setReveal("screenspace-heatmap", revealTask);
    }
    if (CC.page === "composer") {
      CM.setReveal("composer-moment", revealAt);
      CM.setReveal("composer-cut", revealCut);
    }
    if (CC.page === "workflows") CM.setReveal("workflow-node", revealNode);
    if (timed) window.addEventListener("resize", paint);
    paint();
  }

  window.ClipgenCommentMarks = { paint: paint, draft: makeDraft };

  // Deferred scripts run while the document is "interactive", before the page's hub.
  if (document.readyState === "complete") start();
  else document.addEventListener("DOMContentLoaded", start);
})();
