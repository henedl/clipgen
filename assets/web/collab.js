/* clipgen collaboration hub — collab.js
 *
 * Served only while collaboration is on: the server expands the page's
 * CLIPGEN_COLLAB_HERE marker into this script, so a solo page never requests it.
 * Exposes window.ClipgenCollab (CC); hubs guard with
 * `var CC = window.ClipgenCollab || null`.
 *
 * Owns: the browser's identity (name + hue, kept in localStorage and mirrored
 * into a cookie the server reads), one WebSocket per tab to /collab/ws, the
 * presence store, and the avatar stack in the top bar.
 *
 * Contracts:
 *  - Names come from other people. Render them with textContent only; this
 *    file and its satellites never use innerHTML.
 *  - A shared server is plain http, so no crypto.randomUUID, clipboard API or
 *    Notification here.
 *  - Presence fields (ctx, focus, editing, away) are always sent; they change
 *    rarely. High-rate fields (cur, ghost, play, view) go out only while
 *    someone else is on the same page and participant.
 */

(function () {
  "use strict";

  if (!document.documentElement.hasAttribute("data-collab")) return;

  var STORE_KEY = "clipgen-collab";
  var TAB_KEY = "clipgen-collab-tab";
  var COOKIE = "clipgen_user";
  var NAME_MAX = CLIPGEN_CONFIG.collabNameMaxLen;
  var HUES = [0, 30, 60, 90, 120, 150, 180, 210, 240, 270, 300, 330];
  var PAGE_LABELS = {
    studio: "Studio",
    screenspace: "Screenspace",
    transcripts: "Transcripts",
    workflows: "Workflows",
    composer: "Composer",
    overview: "Overview",
  };
  var MAX_AVATARS = 3;
  var RETRY_MIN_MS = 1000;
  var RETRY_MAX_MS = 30000;

  var page = (window.location.pathname.split("/")[1] || "studio").toLowerCase();

  // ---- Identity ----

  function randomHex(chars) {
    var bytes = new Uint8Array(chars / 2);
    window.crypto.getRandomValues(bytes);
    var out = "";
    for (var i = 0; i < bytes.length; i++) {
      out += (bytes[i] < 16 ? "0" : "") + bytes[i].toString(16);
    }
    return out;
  }

  function loadIdentity() {
    var stored = {};
    try { stored = JSON.parse(window.localStorage.getItem(STORE_KEY) || "{}") || {}; } catch (_) {}
    var identity = {
      id: /^[0-9a-f]{16}$/.test(stored.id || "") ? stored.id : randomHex(16),
      name: cleanName(stored.name),
      hue: validHue(stored.hue) ? stored.hue : HUES[Math.floor(Math.random() * HUES.length)],
      prefs: stored.prefs && typeof stored.prefs === "object" ? stored.prefs : {},
    };
    return identity;
  }

  function cleanName(name) {
    return String(name || "").replace(/\s+/g, " ").replace(/^ | $/g, "").slice(0, NAME_MAX);
  }

  function validHue(hue) {
    return typeof hue === "number" && hue >= 0 && hue <= 359 && Math.floor(hue) === hue;
  }

  function saveIdentity() {
    try { window.localStorage.setItem(STORE_KEY, JSON.stringify(me)); } catch (_) {}
    if (!me.name) return;
    // The server reads who acts from this cookie on every request.
    document.cookie = COOKIE + "=" + me.id + "." + me.hue + "." + encodeURIComponent(me.name) +
      "; path=/; max-age=31536000; SameSite=Lax";
  }

  function loadTabId() {
    var id = "";
    try { id = window.sessionStorage.getItem(TAB_KEY) || ""; } catch (_) {}
    if (!/^[0-9a-z]{6,32}$/.test(id)) {
      id = randomHex(12);
      try { window.sessionStorage.setItem(TAB_KEY, id); } catch (_) {}
    }
    return id;
  }

  var me = loadIdentity();
  var tabId = loadTabId();
  saveIdentity();

  // ---- Presence store ----

  var users = [];
  var isHost = !document.documentElement.hasAttribute("data-collab-guest");
  var presenceListeners = [];
  // What this tab last told the server; resent in full on every reconnect.
  var presence = { ctx: { page: page, pid: "" }, focus: null, editing: null, away: document.hidden };

  function others() {
    var out = [];
    for (var i = 0; i < users.length; i++) {
      if (users[i].id !== me.id) out.push(users[i]);
    }
    return out;
  }

  // A room is a page plus its participant or blueprint.
  function sameRoom(theirs, mine) {
    theirs = theirs || {};
    return theirs.page === mine.page &&
      (theirs.pid || "") === (mine.pid || "") &&
      (theirs.bp || "") === (mine.bp || "");
  }

  // True when another person has this page and participant open.
  function hasRoomPeer() {
    var mine = presence.ctx || {};
    var list = others();
    for (var i = 0; i < list.length; i++) {
      var tabs = list[i].tabs || [];
      for (var t = 0; t < tabs.length; t++) {
        if (!tabs[t].away && sameRoom(tabs[t].ctx, mine)) return true;
      }
    }
    return false;
  }

  function notifyPresence() {
    for (var i = 0; i < presenceListeners.length; i++) {
      try { presenceListeners[i](users); } catch (err) {
        if (window.console && console.error) console.error("collab presence listener failed:", err);
      }
    }
  }

  // ---- Socket ----

  var socket = null;
  var stopped = false;
  // The server's study counter; writes carry it so a stale tab is refused.
  var studySeq = null;
  var STUDY_RELOAD_MS = 1500;
  var retryMs = RETRY_MIN_MS;
  var retryTimer = 0;
  var boot = "";
  var outbox = null;
  var flushQueued = false;
  var messageHandlers = {};

  function socketUrl() {
    var scheme = window.location.protocol === "https:" ? "wss://" : "ws://";
    return scheme + window.location.host + "/collab/ws?tab=" + tabId;
  }

  function connect() {
    if (socket || stopped || !me.name) return;
    try { socket = new WebSocket(socketUrl()); } catch (_) { scheduleRetry(); return; }
    socket.onopen = function () {
      retryMs = RETRY_MIN_MS;
      send(presence);
    };
    socket.onmessage = function (event) {
      var frame;
      try { frame = JSON.parse(event.data); } catch (_) { return; }
      if (frame && typeof frame.type === "string") handleFrame(frame);
    };
    socket.onclose = function () {
      socket = null;
      scheduleRetry();
    };
  }

  function scheduleRetry() {
    if (retryTimer || stopped || !me.name) return;
    retryTimer = window.setTimeout(function () {
      retryTimer = 0;
      connect();
    }, retryMs);
    retryMs = Math.min(RETRY_MAX_MS, retryMs * 2);
  }

  function handleFrame(frame) {
    if (frame.type === "state") {
      // A restarted server holds none of this page's state.
      if (boot && frame.boot !== boot) { window.location.reload(); return; }
      boot = frame.boot;
      isHost = !!(frame.you && frame.you.is_host);
      // The study switched while this tab was offline; its data is the old study's.
      if (studySeq !== null && frame.study_seq !== studySeq) { window.location.reload(); return; }
      studySeq = frame.study_seq;
      syncVersions(frame.versions || {});
    }
    if (frame.type === "study") {
      studySeq = frame.study_seq;
      // Someone else switched: this page shows a study that is no longer open.
      if (frame.origin_tab !== tabId) {
        showToast((frame.by || "Someone") + " opened another study. Reloading.");
        window.setTimeout(function () { window.location.reload(); }, STUDY_RELOAD_MS);
      }
    }
    if (frame.type === "topic") {
      versions[frame.topic] = frame.n;
      // This tab's own write is already on screen.
      if (frame.origin_tab !== tabId) noteTopic(frame.topic);
    }
    if (frame.type === "state" || frame.type === "users") {
      users = frame.users || [];
      notifyPresence();
    }
    if (frame.type === "stop") {
      // Sharing was turned off: stop retrying and drop the UI.
      stopped = true;
      users = [];
      notifyPresence();
    }
    var handlers = messageHandlers[frame.type] || [];
    for (var i = 0; i < handlers.length; i++) {
      try { handlers[i](frame); } catch (err) {
        if (window.console && console.error) console.error("collab " + frame.type + " handler failed:", err);
      }
    }
  }

  // ---- Topic bus ----

  // Pages subscribe to topics; a change elsewhere calls them back, coalesced.
  var COALESCE_MS = 150;
  var BUSY_RETRY_MS = 1000;
  var versions = {};
  var haveVersions = false;
  var subs = [];

  // Every topic that moved before this socket connected counts as changed.
  function syncVersions(fresh) {
    for (var topic in fresh) {
      // The first frame has no baseline: the page may have loaded before a change.
      if (Object.prototype.hasOwnProperty.call(fresh, topic) &&
          (!haveVersions || fresh[topic] !== versions[topic])) {
        noteTopic(topic);
      }
    }
    versions = fresh;
    haveVersions = true;
  }

  function noteTopic(topic) {
    for (var i = 0; i < subs.length; i++) {
      var sub = subs[i];
      if (!sub.topics[topic]) continue;
      if (!sub.pending) sub.pending = {};
      sub.pending[topic] = true;
      scheduleSub(sub, COALESCE_MS);
    }
  }

  function scheduleSub(sub, delay) {
    if (sub.timer) return;
    sub.timer = window.setTimeout(function () {
      sub.timer = 0;
      runSub(sub);
    }, delay);
  }

  function runSub(sub) {
    if (!sub.pending) return;
    // A refresh must not destroy what the person is doing; try again shortly.
    if (sub.busy && sub.busy()) { scheduleSub(sub, BUSY_RETRY_MS); return; }
    var changed = sub.pending;
    sub.pending = null;
    try { sub.fn(changed); } catch (err) {
      if (window.console && console.error) console.error("collab topic handler failed:", err);
    }
  }

  // fn(changed) hears a map of the topics that moved; opts.busy() defers it.
  function onTopic(topics, fn, opts) {
    var map = {};
    for (var i = 0; i < topics.length; i++) map[topics[i]] = true;
    subs.push({ topics: map, fn: fn, busy: (opts && opts.busy) || null, pending: null, timer: 0 });
  }

  // True while the person types in a field; a busy() guard for most pages.
  function typing() {
    var node = document.activeElement;
    if (!node || node === document.body) return false;
    var tag = node.tagName;
    if (tag === "TEXTAREA" || node.isContentEditable) return true;
    return tag === "INPUT" && !/^(checkbox|radio|button|range|color)$/.test(node.type || "");
  }

  // A page calls this when a drag or edit ends, to replay parked refreshes now.
  function settle() {
    for (var i = 0; i < subs.length; i++) {
      if (!subs[i].pending) continue;
      if (subs[i].timer) { window.clearTimeout(subs[i].timer); subs[i].timer = 0; }
      runSub(subs[i]);
    }
  }

  // Merge a patch into the next outgoing message; one message per tick.
  function send(patch) {
    if (!outbox) outbox = {};
    for (var key in patch) {
      if (Object.prototype.hasOwnProperty.call(patch, key)) outbox[key] = patch[key];
    }
    if (flushQueued) return;
    flushQueued = true;
    window.setTimeout(function () {
      flushQueued = false;
      var message = outbox;
      outbox = null;
      if (message && socket && socket.readyState === 1) socket.send(JSON.stringify(message));
    }, 0);
  }

  function setPresence(patch) {
    var changed = {};
    var any = false;
    for (var key in patch) {
      if (!Object.prototype.hasOwnProperty.call(patch, key)) continue;
      if (JSON.stringify(presence[key]) === JSON.stringify(patch[key])) continue;
      presence[key] = patch[key];
      changed[key] = patch[key];
      any = true;
    }
    if (any) send(changed);
  }

  // Hubs name what this tab shows: pid, tab or bp.
  function setContext(patch) {
    var ctx = { page: page };
    var old = presence.ctx || {};
    for (var key in old) {
      if (Object.prototype.hasOwnProperty.call(old, key)) ctx[key] = old[key];
    }
    for (var name in patch) {
      if (Object.prototype.hasOwnProperty.call(patch, name)) ctx[name] = patch[name];
    }
    ctx.page = page;
    setPresence({ ctx: ctx });
  }

  function setFocus(kind, id) {
    setPresence({ focus: kind && id != null ? { k: kind, id: String(id) } : null });
  }

  function setEditing(kind, id) {
    setPresence({ editing: kind && id != null ? { k: kind, id: String(id) } : null });
  }

  // High-rate fields: dropped unless someone shares this page and participant.
  function sendPeer(patch) {
    if (document.hidden || !hasRoomPeer()) return;
    send(patch);
  }

  document.addEventListener("visibilitychange", function () {
    setPresence({ away: document.hidden });
  });
  // A page restored from the back/forward cache holds a dead socket.
  window.addEventListener("pageshow", function (event) {
    if (event.persisted && !socket) connect();
  });

  // ---- Avatars ----

  function initials(name) {
    var words = cleanName(name).split(" ");
    var first = words[0] ? words[0].charAt(0) : "?";
    var last = words.length > 1 ? words[words.length - 1].charAt(0) : "";
    return (first + last).toUpperCase();
  }

  // Where a person is, from their most recently listed visible tab.
  function whereabouts(user) {
    var tabs = user.tabs || [];
    var pick = null;
    for (var i = 0; i < tabs.length; i++) {
      if (!tabs[i].ctx) continue;
      if (!pick || (pick.away && !tabs[i].away)) pick = tabs[i];
    }
    return pick;
  }

  function isAway(user) {
    var tabs = user.tabs || [];
    for (var i = 0; i < tabs.length; i++) {
      if (!tabs[i].away) return false;
    }
    return true;
  }

  function describe(user) {
    var where = whereabouts(user);
    if (!where) return user.name;
    var label = PAGE_LABELS[where.ctx.page] || where.ctx.page;
    if (where.ctx.pid) label += " · " + where.ctx.pid;
    return user.name + " — " + label;
  }

  function viewHref(user) {
    var where = whereabouts(user);
    if (!where || !PAGE_LABELS[where.ctx.page]) return "";
    return "/" + where.ctx.page + "/" + clipgenBuildHash({ participant: where.ctx.pid || "" });
  }

  // A round chip in the person's hue; shared by the stack, comments and badges.
  function avatarEl(user, tag) {
    var node = document.createElement(tag || "span");
    node.className = "collab-avatar";
    node.style.setProperty("--collab-hue", String(user.hue));
    node.textContent = initials(user.name);
    return node;
  }

  // Online people carry their colour; others get a stable one from their id.
  function hueFor(userId) {
    if (userId === me.id) return me.hue;
    for (var i = 0; i < users.length; i++) {
      if (users[i].id === userId) return users[i].hue;
    }
    return parseInt(String(userId).slice(-4) || "0", 16) % 360;
  }

  // A small avatar saying who made a record.
  function makerEl(userId, name) {
    var badge = avatarEl({ name: name, hue: hueFor(userId) });
    badge.classList.add("collab-maker");
    badge.setAttribute("data-tooltip", "Made by " + name);
    badge.setAttribute("aria-label", "Made by " + name);
    return badge;
  }

  var stackEl = null;

  function renderAvatars() {
    var list = others();
    if (!list.length) {
      if (stackEl) stackEl.classList.add("hidden");
      return;
    }
    var right = document.querySelector(".topnav-right");
    if (!right) return;
    if (!stackEl) {
      stackEl = document.createElement("div");
      stackEl.className = "collab-avatars";
      stackEl.setAttribute("role", "group");
      stackEl.setAttribute("aria-label", "People in this study");
      right.insertBefore(stackEl, right.firstChild);
    }
    stackEl.classList.remove("hidden");
    while (stackEl.firstChild) stackEl.removeChild(stackEl.firstChild);
    for (var i = 0; i < list.length && i < MAX_AVATARS; i++) {
      var user = list[i];
      var href = viewHref(user);
      var chip = avatarEl(user, href ? "a" : "span");
      if (href) chip.href = href;
      if (isAway(user)) chip.classList.add("is-away");
      chip.setAttribute("data-tooltip", describe(user) + " \u00b7 click to follow");
      chip.setAttribute("aria-label", describe(user));
      chip.setAttribute("data-user", user.id);
      stackEl.appendChild(chip);
    }
    if (list.length > MAX_AVATARS) {
      var more = document.createElement("span");
      more.className = "collab-avatar collab-avatar-more";
      more.textContent = "+" + (list.length - MAX_AVATARS);
      var names = [];
      for (var n = MAX_AVATARS; n < list.length; n++) names.push(list[n].name);
      more.setAttribute("data-tooltip", names.join(", "));
      stackEl.appendChild(more);
    }
  }

  presenceListeners.push(renderAvatars);

  // ---- Conflict banner ----

  var conflictEl = null;

  function dismissConflict() {
    if (conflictEl && conflictEl.parentNode) conflictEl.parentNode.removeChild(conflictEl);
    conflictEl = null;
  }

  // Someone saved the same thing first: take theirs, or send mine again.
  function conflict(opts) {
    dismissConflict();
    conflictEl = document.createElement("div");
    conflictEl.className = "collab-conflict";
    conflictEl.setAttribute("role", "alert");
    var text = document.createElement("span");
    text.textContent = (opts.by || "Someone") + " changed this too.";
    conflictEl.appendChild(text);
    [["Load theirs", opts.onReload], ["Keep mine", opts.onKeep]].forEach(function (pair) {
      var choice = document.createElement("button");
      choice.type = "button";
      choice.className = "btn btn-small";
      choice.textContent = pair[0];
      choice.addEventListener("click", function () {
        dismissConflict();
        if (pair[1]) pair[1]();
      });
      conflictEl.appendChild(choice);
    });
    document.body.appendChild(conflictEl);
  }

  // ---- Identity dialog ----

  var dialogEl = null;

  // Name and colour form; `done(name, hue)` gets cleaned values.
  function buildIdentityForm(done, submitLabel) {
    var form = document.createElement("form");
    form.className = "collab-identity-form";
    var input = document.createElement("input");
    input.type = "text";
    input.className = "collab-identity-name";
    input.autocomplete = "off";
    input.maxLength = NAME_MAX;
    input.placeholder = "Your name";
    input.setAttribute("aria-label", "Your name");
    input.value = me.name;
    form.appendChild(input);

    var swatches = document.createElement("div");
    swatches.className = "collab-hues";
    swatches.setAttribute("role", "radiogroup");
    swatches.setAttribute("aria-label", "Your colour");
    var picked = me.hue;
    function paint() {
      var nodes = swatches.children;
      for (var i = 0; i < nodes.length; i++) {
        var on = Number(nodes[i].getAttribute("data-hue")) === picked;
        nodes[i].classList.toggle("is-picked", on);
        nodes[i].setAttribute("aria-checked", on ? "true" : "false");
      }
    }
    HUES.forEach(function (hue) {
      var swatch = document.createElement("button");
      swatch.type = "button";
      swatch.className = "collab-hue";
      swatch.setAttribute("role", "radio");
      swatch.setAttribute("data-hue", String(hue));
      swatch.setAttribute("aria-label", "Colour " + (HUES.indexOf(hue) + 1));
      swatch.style.setProperty("--collab-hue", String(hue));
      swatch.addEventListener("click", function () { picked = hue; paint(); });
      swatches.appendChild(swatch);
    });
    if (HUES.indexOf(picked) === -1) picked = HUES[0];
    paint();
    form.appendChild(swatches);

    var submit = document.createElement("button");
    submit.type = "submit";
    submit.className = "btn btn-small btn-primary";
    submit.textContent = submitLabel;
    form.appendChild(submit);
    form.addEventListener("submit", function (event) {
      event.preventDefault();
      var name = cleanName(input.value);
      if (!name) { input.focus(); return; }
      done(name, picked);
    });
    return form;
  }

  function setIdentity(name, hue) {
    me.name = cleanName(name);
    if (validHue(hue)) me.hue = hue;
    saveIdentity();
    // The cookie is read at the handshake, so a new name needs a new socket.
    if (socket) socket.close();
    else connect();
  }

  function askIdentity() {
    if (dialogEl) return;
    dialogEl = document.createElement("div");
    dialogEl.className = "collab-identity cg-modal-overlay cg-modal-veil";
    var card = document.createElement("div");
    card.className = "collab-identity-card cg-modal-card";
    var title = document.createElement("h3");
    title.textContent = "Who is joining?";
    var body = document.createElement("p");
    body.textContent = "Others in this study see your name and colour.";
    card.appendChild(title);
    card.appendChild(body);
    card.appendChild(buildIdentityForm(function (name, hue) {
      var closing = dialogEl;
      dialogEl = null;
      closePopModal(closing, card, { releaseTrapNow: true }, function () {
        if (closing.parentNode) closing.parentNode.removeChild(closing);
      });
      setIdentity(name, hue);
    }, "Join"));
    dialogEl.appendChild(card);
    document.body.appendChild(dialogEl);
    openPopModal(dialogEl, card, {});
    // No escape hatch: the server needs a name before it accepts the socket.
    openBlockingModal(dialogEl, { trapFocus: true });
    card.querySelector("input").focus();
  }

  // ---- Public API ----

  window.ClipgenCollab = {
    enabled: true,
    page: page,
    tabId: tabId,
    hues: HUES,
    me: function () { return { id: me.id, name: me.name, hue: me.hue }; },
    isHost: function () { return isHost; },
    users: function () { return users.slice(); },
    others: others,
    hasRoomPeer: hasRoomPeer,
    sameRoom: sameRoom,
    isPage: function (name) { return Object.prototype.hasOwnProperty.call(PAGE_LABELS, name); },
    onPresence: function (fn) { presenceListeners.push(fn); },
    on: function (type, fn) {
      if (!messageHandlers[type]) messageHandlers[type] = [];
      messageHandlers[type].push(fn);
    },
    onTopic: onTopic,
    settle: settle,
    typing: typing,
    conflict: conflict,
    connected: function () { return !!socket && socket.readyState === 1; },
    studySeq: function () { return studySeq; },
    setContext: setContext,
    context: function () { return presence.ctx || {}; },
    // Per-browser preferences, kept with the identity.
    pref: function (name) { return me.prefs[name]; },
    setPref: function (name, value) {
      me.prefs[name] = value;
      saveIdentity();
    },
    setFocus: setFocus,
    setEditing: setEditing,
    sendPeer: sendPeer,
    setIdentity: setIdentity,
    buildIdentityForm: buildIdentityForm,
    avatarEl: avatarEl,
    hueFor: hueFor,
    makerEl: makerEl,
    describe: describe,
  };

  function start() {
    if (me.name) connect();
    else askIdentity();
  }

  // Deferred scripts run while the document is "interactive", before the page's hub.
  if (document.readyState === "complete") start();
  else document.addEventListener("DOMContentLoaded", start);
})();
