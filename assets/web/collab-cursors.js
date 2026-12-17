/* clipgen mouse cursors — collab-cursors.js
 *
 * Loaded after collab.js, only while collaboration is on. Shows the pointers
 * of other people on the same page and participant.
 *
 * Two windows never share pixel coordinates: sizes, scroll positions, pane
 * splits and zoom all differ. So a pointer is never sent as pixels. The sender
 * finds the most specific anchor under the pointer and sends where the
 * pointer sits inside it; the receiver finds the same anchor in its own layout:
 *
 *   word   a transcript word          fraction of the word's box
 *   item   a row, card, pill, tab...  fraction of that element's box
 *   video  a <video>                  fraction of the picture, not the letterbox
 *   world  the Workflows canvas       graph units, through each side's pan and zoom
 *   id     nearest ancestor with id   fraction of that element's box
 *
 * When the anchor is scrolled out of view the cursor pins to the edge of its
 * scroll container as a name chip. When the anchor does not exist here (other
 * tab open, a collapsed pane) the cursor hides; presence still says where the
 * person is. Fractions inside a container that scrolls or zooms differently
 * (a zoomed timeline, a long panel) are approximate: that is the remaining error.
 *
 * Contracts: selector-based, no page markup; names via textContent only.
 */

(function () {
  "use strict";

  var CC = window.ClipgenCollab;
  if (!CC) return;

  var SEND_MS = 50;
  var FADE_MS = 4000;

  // Elements found by one attribute, most specific first.
  var ITEM_ANCHORS = [
    [".pill-wrap", "data-pid"],
    [".panel-tab", "data-tab"],
    [".rp-tab", "data-tab"],
    [".task-card", "data-task-id"],
    [".result-row", "data-result-index"],
    [".co-cut-item", "data-cut-id"],
    [".wf-node", "data-node-id"],
    [".topnav-tab", "data-frontend"],
  ];

  function escapeValue(value) {
    return String(value).replace(/["\\]/g, "\\$&");
  }

  function rowOfSegment(id) {
    var text = document.querySelector('.segment-text[data-id="' + escapeValue(id) + '"]');
    return text ? text.closest(".segment-row") : null;
  }

  function segmentOfRow(row) {
    var text = row && row.querySelector(".segment-text[data-id]");
    return text ? text.getAttribute("data-id") : "";
  }

  // The picture inside a letterboxed <video>.
  function pictureRect(video) {
    var box = video.getBoundingClientRect();
    if (!video.videoWidth || !video.videoHeight || !box.width || !box.height) return box;
    var scale = Math.min(box.width / video.videoWidth, box.height / video.videoHeight);
    var width = video.videoWidth * scale;
    var height = video.videoHeight * scale;
    return {
      left: box.left + (box.width - width) / 2,
      top: box.top + (box.height - height) / 2,
      width: width,
      height: height,
    };
  }

  function worldScale(world) {
    var transform = window.getComputedStyle(world).transform;
    if (!transform || transform === "none") return 1;
    var match = /matrix\(([^,]+),/.exec(transform);
    return match ? Number(match[1]) || 1 : 1;
  }

  function fraction(rect, x, y) {
    return {
      x: rect.width ? (x - rect.left) / rect.width : 0,
      y: rect.height ? (y - rect.top) / rect.height : 0,
    };
  }

  // ---- Sender: pointer -> anchor payload ----

  function describe(target, x, y) {
    if (!target || !target.closest) return null;
    var point;
    var word = target.closest(".segment-word");
    if (word) {
      var row = word.closest(".segment-row");
      var seg = segmentOfRow(row);
      if (seg) {
        var words = row.querySelectorAll(".segment-word");
        point = fraction(word.getBoundingClientRect(), x, y);
        return { k: "word", a: seg, n: Array.prototype.indexOf.call(words, word), x: point.x, y: point.y };
      }
    }
    var line = target.closest(".segment-row");
    if (line && segmentOfRow(line)) {
      point = fraction(line.getBoundingClientRect(), x, y);
      return { k: "seg", a: segmentOfRow(line), x: point.x, y: point.y };
    }
    for (var i = 0; i < ITEM_ANCHORS.length; i++) {
      var item = target.closest(ITEM_ANCHORS[i][0] + "[" + ITEM_ANCHORS[i][1] + "]");
      if (!item) continue;
      point = fraction(item.getBoundingClientRect(), x, y);
      return { k: "item", i: i, a: item.getAttribute(ITEM_ANCHORS[i][1]), x: point.x, y: point.y };
    }
    var video = target.closest("video[id]");
    if (video) {
      point = fraction(pictureRect(video), x, y);
      return { k: "video", a: video.id, x: point.x, y: point.y };
    }
    var world = target.closest("#wfCanvas");
    var worldEl = world && document.getElementById("wfWorld");
    if (worldEl) {
      var origin = worldEl.getBoundingClientRect();
      var scale = worldScale(worldEl);
      return { k: "world", x: (x - origin.left) / scale, y: (y - origin.top) / scale };
    }
    var holder = target.closest("[id]");
    if (holder && holder !== document.body) {
      point = fraction(holder.getBoundingClientRect(), x, y);
      return { k: "id", a: holder.id, x: point.x, y: point.y };
    }
    return null;
  }

  var lastSent = 0;
  var pending = null;
  var sendTimer = 0;
  var showing = false;

  function flushPointer() {
    sendTimer = 0;
    if (!pending) return;
    // Nobody would see it: skip the hit test and the layout reads.
    if (document.hidden || !CC.hasRoomPeer()) { pending = null; return; }
    var payload = describe(document.elementFromPoint(pending.x, pending.y), pending.x, pending.y);
    pending = null;
    lastSent = Date.now();
    if (!payload) return;
    showing = true;
    CC.sendPeer({ cur: payload });
  }

  function onPointerMove(event) {
    if (event.pointerType === "touch") return;
    pending = { x: event.clientX, y: event.clientY };
    if (sendTimer) return;
    sendTimer = window.setTimeout(flushPointer, Math.max(0, SEND_MS - (Date.now() - lastSent)));
  }

  function onPointerGone() {
    pending = null;
    if (!showing) return;
    showing = false;
    CC.sendPeer({ cur: null });
  }

  // ---- Receiver: anchor payload -> point in this window ----

  // A point in this window, or null when the anchor is absent.
  function locate(cur) {
    var node = null;
    var rect = null;
    if (cur.k === "word") {
      var row = rowOfSegment(cur.a);
      var words = row ? row.querySelectorAll(".segment-word") : [];
      node = words[cur.n] || row;
    } else if (cur.k === "seg") {
      node = rowOfSegment(cur.a);
    } else if (cur.k === "item" && ITEM_ANCHORS[cur.i]) {
      node = document.querySelector(
        ITEM_ANCHORS[cur.i][0] + "[" + ITEM_ANCHORS[cur.i][1] + '="' + escapeValue(cur.a) + '"]'
      );
    } else if (cur.k === "video") {
      node = document.getElementById(cur.a);
      if (node) rect = pictureRect(node);
    } else if (cur.k === "world") {
      node = document.getElementById("wfWorld");
      if (!node) return null;
      var origin = node.getBoundingClientRect();
      var scale = worldScale(node);
      return { x: origin.left + cur.x * scale, y: origin.top + cur.y * scale, anchor: document.getElementById("wfCanvas") || node };
    } else if (cur.k === "id") {
      node = document.getElementById(cur.a);
    }
    if (!node) return null;
    rect = rect || node.getBoundingClientRect();
    // display:none and collapsed panes have no box to point into.
    if (!rect.width && !rect.height) return null;
    return { x: rect.left + cur.x * rect.width, y: rect.top + cur.y * rect.height, anchor: node };
  }

  // Anchor element -> the ancestors that can clip it. Overflow rarely changes.
  var scrollers = new WeakMap();

  function clippingAncestors(anchor) {
    var found = scrollers.get(anchor);
    if (found) return found;
    found = [];
    var node = anchor.parentElement;
    while (node && node !== document.body) {
      var style = window.getComputedStyle(node);
      if (/(auto|scroll|hidden)/.test(style.overflowY + style.overflowX)) found.push(node);
      node = node.parentElement;
    }
    scrollers.set(anchor, found);
    return found;
  }

  // The visible box an anchor can be seen through: its scroll containers, in the window.
  function clipRect(anchor) {
    var left = 0, top = 0, right = window.innerWidth, bottom = window.innerHeight;
    var boxes = clippingAncestors(anchor);
    for (var i = 0; i < boxes.length; i++) {
      var box = boxes[i].getBoundingClientRect();
      left = Math.max(left, box.left);
      top = Math.max(top, box.top);
      right = Math.min(right, box.right);
      bottom = Math.min(bottom, box.bottom);
    }
    return { left: left, top: top, right: right, bottom: bottom };
  }

  // ---- Receiver: cursor elements ----

  var layer = null;
  // tab id -> { el, label, cur, at, user }
  var cursors = {};

  function ensureLayer() {
    if (layer) return;
    layer = document.createElement("div");
    layer.className = "collab-cursors";
    layer.setAttribute("aria-hidden", "true");
    document.body.appendChild(layer);
  }

  function userForTab(tabId) {
    var mine = CC.context();
    var people = CC.others();
    for (var i = 0; i < people.length; i++) {
      var tabs = people[i].tabs || [];
      for (var t = 0; t < tabs.length; t++) {
        if (tabs[t].tab === tabId && CC.sameRoom(tabs[t].ctx, mine)) return people[i];
      }
    }
    return null;
  }

  function drop(tabId) {
    var cursor = cursors[tabId];
    if (!cursor) return;
    if (cursor.el.parentNode) cursor.el.parentNode.removeChild(cursor.el);
    delete cursors[tabId];
  }

  // Layout reads only: where a cursor belongs now, or null when it has no place.
  function measure(cursor) {
    var spot = cursor.cur ? locate(cursor.cur) : null;
    if (!spot) return null;
    var clip = clipRect(spot.anchor);
    var x = Math.max(clip.left, Math.min(clip.right, spot.x));
    var y = Math.max(clip.top, Math.min(clip.bottom, spot.y));
    return { x: x, y: y, clamped: x !== spot.x || y !== spot.y };
  }

  // Style writes only.
  function apply(cursor, at, instant) {
    if (!at) {
      cursor.el.classList.add("is-hidden");
      return;
    }
    cursor.el.classList.remove("is-hidden");
    cursor.el.classList.toggle("is-edge", at.clamped);
    cursor.el.classList.toggle("is-instant", !!instant);
    cursor.el.style.transform = "translate(" + Math.round(at.x) + "px, " + Math.round(at.y) + "px)";
  }

  // tab id -> true when the move must skip the tween.
  var dirty = {};
  var frameQueued = false;

  // One frame places every cursor that changed: all reads, then all writes.
  function queuePlace(tabId, instant) {
    dirty[tabId] = !!instant || dirty[tabId] === true;
    if (frameQueued) return;
    frameQueued = true;
    window.requestAnimationFrame(function () {
      frameQueued = false;
      var batch = dirty;
      dirty = {};
      var tabs = [];
      var spots = [];
      for (var tab in batch) {
        if (!Object.prototype.hasOwnProperty.call(batch, tab) || !cursors[tab]) continue;
        tabs.push(tab);
        spots.push(measure(cursors[tab]));
      }
      for (var i = 0; i < tabs.length; i++) apply(cursors[tabs[i]], spots[i], batch[tabs[i]]);
    });
  }

  function onPeer(frame) {
    if (!("cur" in frame)) return;
    var user = userForTab(frame.tab);
    if (!user || !frame.cur) { drop(frame.tab); return; }
    ensureLayer();
    var cursor = cursors[frame.tab];
    // First sample: appear in place, do not fly in from the corner.
    var first = !cursor;
    if (first) {
      var node = document.createElement("div");
      node.className = "collab-cursor is-hidden";
      node.style.setProperty("--collab-hue", String(user.hue));
      node.appendChild(document.createElement("span")).className = "collab-cursor-arrow";
      var label = document.createElement("span");
      label.className = "collab-cursor-name";
      label.textContent = user.name;
      node.appendChild(label);
      layer.appendChild(node);
      cursor = cursors[frame.tab] = { el: node, cur: null, at: 0 };
    }
    cursor.cur = frame.cur;
    cursor.at = Date.now();
    cursor.el.classList.remove("is-faded");
    queuePlace(frame.tab, first);
  }

  // My own scroll or resize moves every anchor; follow without a tween.
  function reflow() {
    for (var tab in cursors) {
      if (Object.prototype.hasOwnProperty.call(cursors, tab)) queuePlace(tab, true);
    }
  }

  function sweep() {
    var now = Date.now();
    for (var tab in cursors) {
      if (!Object.prototype.hasOwnProperty.call(cursors, tab)) continue;
      if (!userForTab(tab)) { drop(tab); continue; }
      // A pointer that stopped reporting fades instead of pointing forever.
      cursors[tab].el.classList.toggle("is-faded", now - cursors[tab].at > FADE_MS);
    }
  }

  function start() {
    document.addEventListener("pointermove", onPointerMove, { passive: true });
    document.documentElement.addEventListener("pointerleave", onPointerGone);
    window.addEventListener("blur", onPointerGone);
    window.addEventListener("scroll", reflow, true);
    window.addEventListener("resize", reflow);
    CC.on("peer", onPeer);
    CC.onPresence(sweep);
    window.setInterval(sweep, 1000);
  }

  window.ClipgenCursors = { describe: describe, locate: locate };

  // Deferred scripts run while the document is "interactive", before the page's hub.
  if (document.readyState === "complete") start();
  else document.addEventListener("DOMContentLoaded", start);
})();
