/* clipgen ghosts — collab-ghosts.js
 *
 * Loaded after collab.js, only while collaboration is on. Shows what other
 * people in the same study are doing, without moving anything of yours:
 *   - a small avatar on the line, scan, cut or node someone has focused,
 *     dashed while they edit it;
 *   - dots under a participant pill for who is viewing that participant;
 *   - other people's playheads on the Transcripts timeline;
 *   - the top-bar Collaborators toggle (and Q) that hides ghosts and comments
 *     in this browser; its hover bubbles toggle each layer alone.
 *
 * Contracts:
 *  - Selector-based: pages gain no ghost markup. Ghosts are painted from the
 *    presence store after every render (childList observers), so the pages'
 *    full rebuilds cannot lose them.
 *  - Hiding ghosts is local. This person stays visible to everyone else.
 *  - Names come from other people: textContent and attributes only.
 */

(function () {
  "use strict";

  var CC = window.ClipgenCollab;
  if (!CC) return;

  function attr(name) {
    return function (node) { return node.getAttribute(name) || ""; };
  }

  // What can hold focus on each page, found by selector.
  var ITEMS = {
    transcripts: {
      root: "#segmentList", item: ".segment-row", focused: ".segment-row.active", kind: "seg",
      idOf: function (row) {
        var text = row.querySelector(".segment-text[data-id]");
        return text ? text.getAttribute("data-id") : "";
      },
    },
    screenspace: {
      root: "#taskList", item: ".task-card[data-task-id]", focused: ".task-card.selected",
      kind: "task", idOf: attr("data-task-id"),
    },
    composer: {
      root: "#coCutList", item: ".co-cut-item[data-cut-id]", focused: ".co-cut-item.selected",
      kind: "cut", idOf: attr("data-cut-id"),
    },
    workflows: {
      root: "#wfWorld", item: ".wf-node[data-node-id]", focused: ".wf-node.selected",
      kind: "node", idOf: attr("data-node-id"),
    },
  };

  var FOCUS_POLL_MS = 400;
  var PLAY_BEAT_MS = 2000;
  var PLAY_STALE_MS = 15000;
  var PLAY_TICK_MS = 250;

  var cfg = ITEMS[CC.page] || null;

  // ---- Who is in this room ----

  // Other people's tabs showing this page and this participant or blueprint.
  function roomTabs() {
    var mine = CC.context();
    var out = [];
    var people = CC.others();
    for (var i = 0; i < people.length; i++) {
      var tabs = people[i].tabs || [];
      for (var t = 0; t < tabs.length; t++) {
        if (CC.sameRoom(tabs[t].ctx, mine)) out.push({ user: people[i], tab: tabs[t] });
      }
    }
    return out;
  }

  // ---- Focus and editing: send mine ----

  function reportFocus() {
    // A hidden tab's selection is nobody's news.
    if (!cfg || document.hidden) return;
    var root = document.querySelector(cfg.root);
    if (!root) return;
    var focused = root.querySelector(cfg.focused);
    var id = focused ? cfg.idOf(focused) : "";
    CC.setFocus(id ? cfg.kind : null, id);
    // Typing inside an item means editing it.
    var active = document.activeElement;
    var item = active && active.closest ? active.closest(cfg.item) : null;
    var editingId = item && root.contains(item) && CC.typing() ? cfg.idOf(item) : "";
    CC.setEditing(editingId ? cfg.kind : null, editingId);
  }

  // ---- Focus and editing: paint theirs ----

  function clearTags(root) {
    var tags = root.querySelectorAll(".collab-ghost-tag");
    for (var i = 0; i < tags.length; i++) tags[i].parentNode.removeChild(tags[i]);
    var marked = root.querySelectorAll("[data-collab-focus]");
    for (var m = 0; m < marked.length; m++) {
      marked[m].removeAttribute("data-collab-focus");
      marked[m].style.removeProperty("--collab-hue");
    }
  }

  function paintFocus() {
    if (!cfg) return;
    var root = document.querySelector(cfg.root);
    if (!root) return;
    clearTags(root);
    var tabs = roomTabs();
    if (!tabs.length) return;
    var wanted = {};
    var any = false;
    for (var i = 0; i < tabs.length; i++) {
      var focus = tabs[i].tab.focus;
      if (!focus || focus.k !== cfg.kind) continue;
      var editing = tabs[i].tab.editing;
      if (!wanted[focus.id]) wanted[focus.id] = [];
      wanted[focus.id].push({
        user: tabs[i].user,
        editing: !!editing && editing.k === cfg.kind && editing.id === focus.id,
      });
      any = true;
    }
    if (!any) return;
    var items = root.querySelectorAll(cfg.item);
    for (var n = 0; n < items.length; n++) {
      var here = wanted[cfg.idOf(items[n])];
      if (!here) continue;
      items[n].setAttribute("data-collab-focus", here[0].editing ? "editing" : "focus");
      items[n].style.setProperty("--collab-hue", String(here[0].user.hue));
      for (var h = 0; h < here.length; h++) {
        var tag = CC.avatarEl(here[h].user);
        tag.classList.add("collab-ghost-tag");
        if (here[h].editing) tag.classList.add("is-editing");
        var label = here[h].user.name + (here[h].editing ? " is editing this" : " is here");
        tag.setAttribute("data-tooltip", label);
        tag.setAttribute("aria-label", label);
        items[n].appendChild(tag);
      }
    }
  }

  // ---- Participant pills: who views whom ----

  function paintPills() {
    var row = document.getElementById("participantPills");
    if (!row) return;
    var old = row.querySelectorAll(".collab-pill-dots");
    for (var i = 0; i < old.length; i++) old[i].parentNode.removeChild(old[i]);
    var byPid = {};
    var people = CC.others();
    for (var p = 0; p < people.length; p++) {
      var tabs = people[p].tabs || [];
      for (var t = 0; t < tabs.length; t++) {
        var ctx = tabs[t].ctx || {};
        if (ctx.page !== CC.page || !ctx.pid) continue;
        if (!byPid[ctx.pid]) byPid[ctx.pid] = [];
        if (byPid[ctx.pid].indexOf(people[p]) === -1) byPid[ctx.pid].push(people[p]);
      }
    }
    var wraps = row.querySelectorAll(".pill-wrap[data-pid]");
    for (var w = 0; w < wraps.length; w++) {
      var viewers = byPid[wraps[w].getAttribute("data-pid")];
      if (!viewers) continue;
      var dots = document.createElement("span");
      dots.className = "collab-pill-dots";
      var names = [];
      for (var v = 0; v < viewers.length; v++) {
        var dot = document.createElement("span");
        dot.className = "collab-pill-dot";
        dot.style.setProperty("--collab-hue", String(viewers[v].hue));
        dots.appendChild(dot);
        names.push(viewers[v].name);
      }
      dots.setAttribute("data-tooltip", names.join(", "));
      wraps[w].appendChild(dots);
    }
  }

  // ---- Playheads ----

  // Pages whose timeline is linear over the whole recording.
  var MEDIA = {
    transcripts: {
      video: "#videoPlayer",
      strip: "#timelineCanvasWrapper",
      now: function () { return window.ClipgenTranscripts.videoGlobalTime(); },
      duration: function () { return window.ClipgenTranscripts.videoDisplayDuration(); },
    },
  };
  var media = MEDIA[CC.page] || null;
  // tab id -> { t, playing, rate, at (local ms), user, marker }
  var plays = {};
  var playTimer = 0;

  function sendPlay() {
    if (!media) return;
    var video = document.querySelector(media.video);
    if (!video) return;
    CC.sendPeer({ play: { t: media.now(), playing: !video.paused, rate: video.playbackRate || 1 } });
  }

  function userForTab(tabId) {
    var tabs = roomTabs();
    for (var i = 0; i < tabs.length; i++) {
      if (tabs[i].tab.tab === tabId) return tabs[i].user;
    }
    return null;
  }

  function onPeer(frame) {
    if (!media || !frame.play) return;
    var user = userForTab(frame.tab);
    if (!user) return;
    var before = plays[frame.tab];
    plays[frame.tab] = {
      t: Number(frame.play.t) || 0,
      playing: !!frame.play.playing,
      rate: Number(frame.play.rate) || 1,
      at: Date.now(),
      user: user,
      marker: before ? before.marker : null,
    };
    drawPlays();
  }

  function forgetPlay(tab) {
    var marker = plays[tab].marker;
    if (marker && marker.parentNode) marker.parentNode.removeChild(marker);
    delete plays[tab];
  }

  // Presence changed: drop the playheads of tabs that left this room.
  function prunePlays() {
    for (var tab in plays) {
      if (Object.prototype.hasOwnProperty.call(plays, tab) && !userForTab(tab)) forgetPlay(tab);
    }
  }

  // Runs on a slow timer: a playhead moves well under a pixel a second.
  function drawPlays() {
    var strip = document.querySelector(media.strip);
    if (!strip) return;
    var duration = media.duration();
    var now = Date.now();
    var moving = false;
    for (var tab in plays) {
      if (!Object.prototype.hasOwnProperty.call(plays, tab)) continue;
      var play = plays[tab];
      // A playing ghost that stopped reporting has lost its socket.
      if (play.playing && now - play.at > PLAY_STALE_MS) { forgetPlay(tab); continue; }
      var marker = play.marker;
      if (duration <= 0) {
        if (marker && marker.parentNode) marker.parentNode.removeChild(marker);
        continue;
      }
      if (!marker || marker.parentNode !== strip) {
        marker = play.marker = document.createElement("div");
        marker.className = "collab-playhead";
        marker.setAttribute("data-tab", tab);
        marker.style.setProperty("--collab-hue", String(play.user.hue));
        strip.appendChild(marker);
      }
      var t = play.t + (play.playing ? ((now - play.at) / 1000) * play.rate : 0);
      marker.style.left = Math.max(0, Math.min(100, (t / duration) * 100)) + "%";
      marker.setAttribute("data-tooltip", play.user.name + " \u00b7 " + formatTime(Math.min(t, duration)));
      if (play.playing) moving = true;
    }
    if (moving && !playTimer) {
      playTimer = window.setTimeout(function () {
        playTimer = 0;
        drawPlays();
      }, PLAY_TICK_MS);
    }
  }

  function wireMedia() {
    var video = document.querySelector(media.video);
    if (!video) return;
    ["play", "pause", "seeked", "ratechange"].forEach(function (name) {
      video.addEventListener(name, sendPlay);
    });
    window.setInterval(function () {
      if (!video.paused) sendPlay();
    }, PLAY_BEAT_MS);
    CC.on("peer", onPeer);
  }

  // ---- Collaborators toggle ----

  // The eye toggles both layers; hovering it shows one bubble per layer.
  var toggleBtn = null;
  var ghostBtn = null;
  var commentsBtn = null;

  function ghostsOn() {
    return CC.pref("ghosts") !== false;
  }

  function commentsOn() {
    return CC.pref("comments") !== false;
  }

  function paintPressed(btn, on, label) {
    if (!btn) return;
    btn.setAttribute("aria-pressed", on ? "true" : "false");
    btn.setAttribute("aria-label", label);
    btn.setAttribute("data-tooltip", label);
  }

  function applyGhosts() {
    var ghosts = ghostsOn();
    var notes = commentsOn();
    var root = document.documentElement;
    root.toggleAttribute("data-collab-ghosts-off", !ghosts);
    root.toggleAttribute("data-collab-comments-off", !notes);
    paintPressed(toggleBtn, ghosts || notes, "Toggle Collaborators");
    paintPressed(ghostBtn, ghosts, ghosts ? "Hide ghosts" : "Show ghosts");
    paintPressed(commentsBtn, notes, notes ? "Hide comments" : "Show comments");
  }

  // Q and the eye: anything shown turns everything off, else all on.
  function toggleGhosts() {
    var on = !(ghostsOn() || commentsOn());
    CC.setPref("ghosts", on);
    CC.setPref("comments", on);
    applyGhosts();
    showToast(on ? "Collaborators shown" : "Collaborators hidden");
  }

  function toggleLayer(name, shown, hidden) {
    var on = CC.pref(name) === false;
    CC.setPref(name, on);
    applyGhosts();
    showToast(on ? shown : hidden);
  }

  function showComments() {
    if (commentsOn()) return;
    CC.setPref("comments", true);
    applyGhosts();
  }

  function bubble(id, icon, onClick) {
    var btn = document.createElement("button");
    btn.type = "button";
    btn.id = id;
    btn.className = "collab-toggle-bubble";
    btn.appendChild(iconMaskSpan(icon, { className: "collab-toggle-bubble-icon" }));
    btn.addEventListener("click", onClick);
    return btn;
  }

  function buildToggle() {
    var theme = document.getElementById("themeToggle");
    if (!theme || toggleBtn) return;
    var wrap = el("div", "collab-toggle");
    toggleBtn = document.createElement("button");
    toggleBtn.type = "button";
    toggleBtn.id = "collabToggle";
    toggleBtn.className = "topnav-icon-btn collab-ghost-toggle";
    toggleBtn.setAttribute("data-hotkey", "collab.toggleGhosts");
    toggleBtn.appendChild(iconMaskSpan("octicon/eye-16", { className: "topnav-icon collab-ghost-on" }));
    toggleBtn.appendChild(iconMaskSpan("octicon/eye-closed-16", { className: "topnav-icon collab-ghost-off" }));
    toggleBtn.addEventListener("click", toggleGhosts);
    var flyout = el("div", "collab-toggle-flyout");
    ghostBtn = bubble("ghostToggle", "cursor-arrow-rays", function () {
      toggleLayer("ghosts", "Ghosts shown", "Ghosts hidden");
    });
    commentsBtn = bubble("commentsToggle", "octicon/comment-16", function () {
      toggleLayer("comments", "Comments shown", "Comments hidden");
    });
    flyout.appendChild(ghostBtn);
    flyout.appendChild(commentsBtn);
    wrap.appendChild(toggleBtn);
    wrap.appendChild(flyout);
    // The button sits in its menu's wrapper.
    theme.parentNode.parentNode.insertBefore(wrap, theme.parentNode);
    applyGhosts();
  }

  // ---- Wiring ----

  var hadPeer = false;

  function repaint() {
    paintFocus();
    paintPills();
    if (media) {
      prunePlays();
      drawPlays();
      // Someone just arrived: tell them where this playhead is.
      var peer = CC.hasRoomPeer();
      if (peer && !hadPeer) sendPlay();
      hadPeer = peer;
    }
  }

  function watch(selector, fn) {
    var root = document.querySelector(selector);
    if (root) new MutationObserver(fn).observe(root, { childList: true });
  }

  function start() {
    if (window.ClipgenTopNav) window.ClipgenTopNav.onReady(buildToggle);
    applyGhosts();
    if (cfg) {
      watch(cfg.root, paintFocus);
      window.setInterval(reportFocus, FOCUS_POLL_MS);
    }
    watch("#participantPills", paintPills);
    if (media) wireMedia();
    CC.onPresence(repaint);
    repaint();
  }

  if (window.ClipgenHotkeys) {
    window.ClipgenHotkeys.register([{ id: "collab.toggleGhosts", handler: toggleGhosts }]);
  }

  window.ClipgenGhosts = {
    toggle: toggleGhosts,
    visible: ghostsOn,
    commentsVisible: commentsOn,
    showComments: showComments,
  };

  // Deferred scripts run while the document is "interactive", before the page's hub.
  if (document.readyState === "complete") start();
  else document.addEventListener("DOMContentLoaded", start);
})();
