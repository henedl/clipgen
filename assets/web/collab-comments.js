/* clipgen comment threads — collab-comments.js
 *
 * Loaded after collab.js, only while collaboration is on. Exposes
 * window.ClipgenComments. Threads sit on items in Transcripts, Screenspace,
 * Studio, Composer and Workflows (KINDS below); the server stores them
 * (collab_comments.py). This file owns the store, the popover and the line and
 * scan chips; collab-comment-marks.js draws the rest.
 *
 * Contracts:
 *  - Pages gain no markup for this. Buttons are added to rows and cards by
 *    selector after every render (a childList observer on the list root), so
 *    the pages' full rebuilds cannot lose them and counts come from the store.
 *  - Comment text and names come from other people: textContent only.
 *  - One popover at a time, body-level, placed with positionPopoverAnchored.
 *  - Every chip, badge or marker for a thread carries data-comment-key
 *    "<kind>|<id>", which deep links and the list find it by.
 */

(function () {
  "use strict";

  var CC = window.ClipgenCollab;
  if (!CC) return;

  var KIND_LINE = "transcript-segment";
  var KIND_TASK = "screenspace-task";

  function scanName(t) {
    return (t.participant ? t.participant + " · " : "") + (t.name || "Scan");
  }

  // Each kind: the page that shows it, and how a list names it.
  var KINDS = {
    "transcript-segment": { page: "transcripts", label: function (t) { return t.participant + " · " + formatTime(t.start || 0); } },
    "screenspace-task": { page: "screenspace", label: scanName },
    "screenspace-result": { page: "screenspace", label: function (t) { return scanName(t) + " · " + formatTime(t.start || 0); } },
    "screenspace-heatmap": { page: "screenspace", label: function (t) { return scanName(t) + " · heatmap"; } },
    "screenspace-moment": {
      page: "screenspace",
      label: function (t) { return t.participant + " · " + formatTime(t.start || 0) + (t.x != null ? " · frame" : ""); },
    },
    "studio-clip": { page: "studio", label: function (t) { return t.quote || t.participant + " · " + formatTime(t.start || 0); } },
    "studio-stash": {
      page: "studio",
      label: function (t) { return (t.list === "artifacts" ? "Artifact stash" : "Reel stash") + " · " + (t.name || ""); },
    },
    "composer-cut": {
      page: "composer",
      label: function (t) { return t.participant + " · " + (t.quote || "Cut") + " · " + formatTime(t.start || 0); },
    },
    "composer-moment": {
      page: "composer",
      label: function (t) { return t.participant + " · " + formatTime(t.start || 0) + (t.x != null ? " · frame" : ""); },
    },
    "workflow-node": { page: "workflows", label: function (t) { return t.name || "Node"; } },
  };

  // Hooks other files add per kind: reveal(target) brings its element into the page.
  var reveals = {};
  var decorators = [];

  var comments = [];
  var listeners = [];
  // Everyone who ever joined this host; "@Name" in a comment mentions them.
  var known = [];

  function loadKnown() {
    apiGet("/collab/api/users").then(function (data) {
      known = (data && data.users) || [];
    }).catch(function () { /* mentions are optional */ });
  }

  var onlineKey = null;

  // Presence fires on every focus move; the roster changes when someone joins.
  function knownIfChanged() {
    var ids = CC.users().map(function (u) { return u.id; }).sort().join(",");
    if (ids === onlineKey) return;
    onlineKey = ids;
    loadKnown();
  }

  function mentionIds(text) {
    var lower = text.toLowerCase();
    var ids = [];
    for (var i = 0; i < known.length; i++) {
      if (known[i].name && lower.indexOf("@" + known[i].name.toLowerCase()) !== -1) ids.push(known[i].id);
    }
    return ids;
  }

  // ---- Store ----

  function load() {
    return apiGet("/collab/api/comments").then(function (data) {
      comments = (data && data.comments) || [];
      changed();
    }).catch(function () { /* keep what is shown */ });
  }

  // "kind|id" -> { open, any }: comments in open threads, and whether any exist.
  var counts = {};
  // kind -> unresolved threads, orphans included, for the page-level button.
  var openThreads = {};
  var closeListeners = [];

  // One pass over the comments, so painting a row is a lookup.
  function indexCounts() {
    counts = {};
    openThreads = {};
    var resolved = {};
    var i, c, t;
    for (i = 0; i < comments.length; i++) {
      c = comments[i];
      if (c.id !== c.root) continue;
      resolved[c.id] = !!c.resolved;
      t = c.target || {};
      if (!c.resolved) openThreads[t.kind] = (openThreads[t.kind] || 0) + 1;
    }
    for (i = 0; i < comments.length; i++) {
      c = comments[i];
      // An orphan's id may name a different line now, so it counts nowhere.
      if (c.orphan || !Object.prototype.hasOwnProperty.call(resolved, c.root)) continue;
      t = c.target || {};
      var key = t.kind + "|" + t.id;
      if (!counts[key]) counts[key] = { open: 0, any: true };
      if (!resolved[c.root]) counts[key].open++;
    }
  }

  function changed() {
    indexCounts();
    decorate();
    if (popover) renderPopover();
    for (var i = 0; i < listeners.length; i++) listeners[i]();
  }

  // Roots with their replies, oldest thread first; `match(comment)` narrows.
  function threads(match) {
    var byRoot = {};
    var order = [];
    for (var i = 0; i < comments.length; i++) {
      var c = comments[i];
      if (match && !match(c)) continue;
      if (!byRoot[c.root]) {
        byRoot[c.root] = { root: null, replies: [] };
        order.push(c.root);
      }
      if (c.id === c.root) byRoot[c.root].root = c;
      else byRoot[c.root].replies.push(c);
    }
    var out = [];
    for (var o = 0; o < order.length; o++) {
      if (byRoot[order[o]].root) out.push(byRoot[order[o]]);
    }
    return out;
  }

  // An orphan's id may name a different line now, so it never matches by id.
  function onTarget(kind, id) {
    return function (c) {
      var t = c.target || {};
      return t.kind === kind && t.id === id && !c.orphan;
    };
  }

  // Comments in threads that are still open on this line or task.
  function openCount(kind, id) {
    var entry = counts[kind + "|" + id];
    return entry ? entry.open : 0;
  }

  function hasThreads(kind, id) {
    return !!counts[kind + "|" + id];
  }

  // ---- Small DOM helpers ----

  function icon(name) {
    return iconMaskSpan(name, { className: "collab-icon" });
  }

  function makeButton(cls, label, onClick) {
    var node = el("button", cls, label);
    node.type = "button";
    node.addEventListener("click", onClick);
    return node;
  }

  function authorId(comment) {
    return String(comment.created_by || "").replace(/^user:/, "");
  }

  function isMine(comment) {
    return authorId(comment) === CC.me().id;
  }

  function authorHue(comment) {
    return CC.hueFor(authorId(comment));
  }

  function targetLabel(target) {
    var kind = KINDS[target.kind];
    return kind ? kind.label(target) : target.participant || "";
  }

  // Lines and scans keep seg= / task=; every other kind is found by its comment.
  function linkFor(comment) {
    var t = comment.target || {};
    var kind = KINDS[t.kind];
    if (!kind) return "";
    var parts = { participant: t.participant, c: comment.id };
    if (t.kind === KIND_LINE) parts.seg = t.id;
    if (t.kind === KIND_TASK) parts.task = t.id;
    return window.location.origin + "/" + kind.page + "/" + clipgenBuildHash(parts);
  }

  function keyOf(target) {
    return target.kind + "|" + target.id;
  }

  function findEl(target) {
    var nodes = document.querySelectorAll("[data-comment-key]");
    var key = keyOf(target);
    for (var i = 0; i < nodes.length; i++) {
      if (nodes[i].getAttribute("data-comment-key") === key) return nodes[i];
    }
    return null;
  }

  // ---- Popover ----

  // { el, anchor, mode: "target" | "list", target, showResolved, editing }
  var popover = null;

  function closePopover() {
    if (!popover) return;
    if (popover.el.parentNode) popover.el.parentNode.removeChild(popover.el);
    document.removeEventListener("mousedown", onOutsideDown, true);
    popover = null;
    for (var i = 0; i < closeListeners.length; i++) closeListeners[i]();
  }

  function onOutsideDown(event) {
    if (!popover) return;
    if (popover.el.contains(event.target) || popover.anchor.contains(event.target)) return;
    closePopover();
  }

  function openPopover(state, anchor) {
    closePopover();
    state.el = el("div", "collab-thread cg-menu");
    state.el.setAttribute("role", "dialog");
    state.anchor = anchor;
    // Escape closes it even while a textarea holds focus.
    state.el.addEventListener("keydown", function (event) {
      if (event.key !== "Escape") return;
      event.stopPropagation();
      closePopover();
      anchor.focus();
    });
    popover = state;
    document.body.appendChild(state.el);
    renderPopover();
    // Deferred so the click that opened it does not close it.
    window.setTimeout(function () {
      if (popover === state) document.addEventListener("mousedown", onOutsideDown, true);
    }, 0);
  }

  function place() {
    if (popover && document.body.contains(popover.anchor)) {
      positionPopoverAnchored(popover.el, popover.anchor.getBoundingClientRect());
    }
  }

  // The reply box; the edit box shares its look but not its draft.
  var REPLY_INPUT = ".collab-compose-input:not(.collab-edit-input)";

  function renderPopover() {
    var keep = popover.el.querySelector(REPLY_INPUT);
    var draft = keep ? keep.value : "";
    var hadFocus = keep && document.activeElement === keep;
    // An open edit keeps its text through a refresh, apart from the reply draft.
    var editBox = popover.el.querySelector(".collab-edit-input");
    if (editBox) popover.editDraft = editBox.value;
    var editFocus = editBox && document.activeElement === editBox;
    while (popover.el.firstChild) popover.el.removeChild(popover.el.firstChild);
    if (popover.mode === "list") renderList(popover.el);
    else renderTarget(popover.el, draft);
    place();
    var input = popover.el.querySelector(REPLY_INPUT);
    if (input && (hadFocus || popover.focusCompose)) {
      popover.focusCompose = false;
      input.focus();
    }
    var newEdit = popover.el.querySelector(".collab-edit-input");
    if (newEdit && editFocus) newEdit.focus();
  }

  function header(title, into) {
    var head = el("div", "collab-thread-head");
    head.appendChild(el("div", "collab-thread-title", title));
    var close = makeButton("collab-icon-btn", "", closePopover);
    close.setAttribute("aria-label", "Close");
    close.appendChild(icon("octicon/x-16"));
    head.appendChild(close);
    into.appendChild(head);
    return head;
  }

  function fail(err) {
    showToast((err && err.serverMessage) || "Comment could not be saved");
  }

  // One comment: who, when, the text, and its own actions.
  function commentEl(comment) {
    var row = el("div", "collab-comment");
    row.setAttribute("data-comment", comment.id);
    var avatar = CC.avatarEl({ name: comment.author || "?", hue: authorHue(comment) });
    row.appendChild(avatar);
    var main = el("div", "collab-comment-main");
    var meta = el("div", "collab-comment-meta");
    meta.appendChild(el("span", "collab-comment-author", comment.author || "Someone"));
    var when = clipgenTimeAgo(comment.created) + (comment.edited ? " · edited" : "");
    meta.appendChild(el("span", "collab-comment-when", when));
    main.appendChild(meta);

    if (popover.editing === comment.id) {
      var edit = document.createElement("textarea");
      edit.className = "collab-compose-input collab-edit-input";
      edit.value = popover.editDraft != null ? popover.editDraft : comment.body;
      edit.rows = 3;
      main.appendChild(edit);
      var editActions = el("div", "collab-comment-actions is-shown");
      editActions.appendChild(makeButton("btn btn-small btn-primary", "Save", function () {
        apiPatch("/collab/api/comments/" + comment.id, { body: edit.value, mentions: mentionIds(edit.value) })
          .then(function () { popover.editing = null; return load(); })
          .catch(fail);
      }));
      editActions.appendChild(makeButton("btn btn-small", "Cancel", function () {
        popover.editing = null;
        renderPopover();
      }));
      main.appendChild(editActions);
    } else {
      main.appendChild(el("div", "collab-comment-body", comment.body));
      var actions = el("div", "collab-comment-actions");
      actions.appendChild(makeButton("collab-link-btn", "Copy link", function () {
        clipgenCopyText(linkFor(comment)).then(
          function () { showToast("Link copied"); },
          function () { showToast("Copy failed"); }
        );
      }));
      // Shown text with placeholders is not the stored text; editing would bake them in.
      if (isMine(comment) && !comment.redacted) {
        actions.appendChild(makeButton("collab-link-btn", "Edit", function () {
          popover.editing = comment.id;
          popover.editDraft = null;
          renderPopover();
        }));
      }
      if (isMine(comment)) {
        actions.appendChild(makeButton("collab-link-btn", "Delete", function () {
          apiDelete("/collab/api/comments/" + comment.id).then(load).catch(fail);
        }));
      }
      main.appendChild(actions);
    }
    row.appendChild(main);
    return row;
  }

  function composer(into, placeholder, label, draft, send) {
    var form = document.createElement("form");
    form.className = "collab-compose";
    var input = document.createElement("textarea");
    input.className = "collab-compose-input";
    input.rows = 2;
    input.placeholder = placeholder;
    input.setAttribute("aria-label", placeholder);
    input.value = draft || "";
    var submit = el("button", "btn btn-small btn-primary", label);
    submit.type = "submit";
    form.appendChild(input);
    form.appendChild(submit);
    function go(event) {
      if (event) event.preventDefault();
      var text = input.value.replace(/^\s+|\s+$/g, "");
      if (!text) { input.focus(); return; }
      submit.disabled = true;
      send(text).then(function () {
        input.value = "";
        return load();
      }).catch(fail).then(function () { submit.disabled = false; });
    }
    form.addEventListener("submit", go);
    // Mod+Enter sends; plain Enter keeps writing.
    input.addEventListener("keydown", function (event) {
      if (event.key === "Enter" && (event.metaKey || event.ctrlKey)) go(event);
    });
    into.appendChild(form);
  }

  // Every thread on one line or task, then a box to reply or start one.
  function renderTarget(into, draft) {
    var target = popover.target;
    var list = threads(onTarget(target.kind, target.id));
    header(popover.title || "Comments", into);
    var body = el("div", "collab-thread-body");
    var open = null;
    for (var i = 0; i < list.length; i++) {
      var thread = list[i];
      var block = el("div", "collab-thread-block" + (thread.root.resolved ? " is-resolved" : ""));
      block.appendChild(commentEl(thread.root));
      for (var r = 0; r < thread.replies.length; r++) block.appendChild(commentEl(thread.replies[r]));
      block.appendChild(resolveRow(thread));
      body.appendChild(block);
      if (!thread.root.resolved) open = thread;
    }
    into.appendChild(body);
    if (open) {
      composer(into, "Reply", "Reply", draft, function (text) {
        return apiPost("/collab/api/comments", { root: open.root.id, body: text, mentions: mentionIds(text) });
      });
    } else {
      composer(into, "Add a comment", "Comment", draft, function (text) {
        return apiPost("/collab/api/comments", { target: target, body: text, mentions: mentionIds(text) })
          .then(function (data) {
            // A new moment gets its id from the server; keep showing its thread.
            if (popover && popover.target === target && data && data.comment) popover.target = data.comment.target;
          });
      });
    }
  }

  function resolveRow(thread) {
    var row = el("div", "collab-resolve");
    var resolved = thread.root.resolved;
    if (resolved) row.appendChild(el("span", "collab-resolve-note", "Resolved by " + resolved.by));
    row.appendChild(makeButton("collab-link-btn", resolved ? "Reopen" : "Resolve", function () {
      apiPost("/collab/api/comments/" + thread.root.id + "/resolve", { resolved: !resolved })
        .then(load).catch(fail);
    }));
    return row;
  }

  function onThisPage(kind) {
    return !!KINDS[kind] && KINDS[kind].page === CC.page;
  }

  // Every thread on this page's kinds of thing, newest first.
  function renderList(into) {
    var list = threads(function (c) { return onThisPage((c.target || {}).kind); }).reverse();
    var head = header("Comments", into);
    var toggle = makeButton("collab-link-btn", popover.showResolved ? "Hide resolved" : "Show resolved", function () {
      popover.showResolved = !popover.showResolved;
      renderPopover();
    });
    head.insertBefore(toggle, head.lastChild);
    var body = el("div", "collab-thread-body");
    var shown = 0;
    list.forEach(function (thread) {
      if (thread.root.resolved && !popover.showResolved) return;
      shown++;
      var root = thread.root;
      var item = makeButton("collab-list-item" + (root.resolved ? " is-resolved" : ""), "", function () {
        closePopover();
        jumpTo(root);
      });
      var top = el("div", "collab-list-top");
      top.appendChild(CC.avatarEl({ name: root.author || "?", hue: authorHue(root) }));
      var label = targetLabel(root.target || {}) + (root.orphan ? " · moved" : "");
      top.appendChild(el("span", "collab-list-where", label));
      var count = 1 + thread.replies.length;
      top.appendChild(el("span", "collab-comment-when", count + (count === 1 ? " comment" : " comments")));
      item.appendChild(top);
      item.appendChild(el("div", "collab-list-snippet", root.body));
      body.appendChild(item);
    });
    if (!shown) body.appendChild(el("div", "collab-empty", "No comments yet."));
    into.appendChild(body);
  }

  function openThread(target, anchor, title) {
    openPopover({ mode: "target", target: target, title: title, editing: null, focusCompose: true }, anchor);
  }

  // ---- Page wiring ----

  function currentPid() {
    return CC.context().pid || "";
  }

  // A count chip; hidden until the row is hovered or has comments.
  function countButton(cls, label) {
    var btn = el("button", cls + " collab-count-btn");
    btn.type = "button";
    btn.setAttribute("aria-label", label);
    btn.setAttribute("data-tooltip", label);
    btn.appendChild(icon("octicon/comment-16"));
    btn.appendChild(el("span", "collab-count"));
    return btn;
  }

  function paintCount(btn, kind, id) {
    btn.setAttribute("data-comment-key", kind + "|" + id);
    var n = openCount(kind, id);
    btn.querySelector(".collab-count").textContent = n ? String(n) : "";
    btn.classList.toggle("has-comments", n > 0);
    btn.classList.toggle("has-resolved", !n && hasThreads(kind, id));
  }

  function decorateLines() {
    var rows = document.querySelectorAll("#segmentList .segment-row");
    for (var i = 0; i < rows.length; i++) {
      var text = rows[i].querySelector(".segment-text[data-id]");
      if (!text) continue;
      var id = text.getAttribute("data-id");
      var btn = rows[i].querySelector(".segment-comment");
      if (!btn) {
        btn = countButton("segment-comment", "Comment on this line");
        // transcripts.js makes one row's buttons Tab stops.
        btn.tabIndex = rows[i].querySelector(".segment-timestamp").tabIndex;
        btn.addEventListener("click", lineClick);
        rows[i].appendChild(btn);
      }
      btn.setAttribute("data-segment", id);
      paintCount(btn, KIND_LINE, id);
    }
  }

  function lineClick(event) {
    // The row's own click handler would seek the video.
    event.stopPropagation();
    var btn = event.currentTarget;
    var row = btn.parentNode;
    var start = Number(row.getAttribute("data-start") || 0);
    openThread(
      { kind: KIND_LINE, id: btn.getAttribute("data-segment"), participant: currentPid() },
      btn,
      currentPid() + " · " + formatTime(start)
    );
  }

  function decorateTasks() {
    var cards = document.querySelectorAll("#taskList .task-card[data-task-id]");
    for (var i = 0; i < cards.length; i++) {
      var id = cards[i].getAttribute("data-task-id");
      var btn = cards[i].querySelector(".task-card-comment");
      if (!btn) {
        btn = countButton("task-card-comment", "Comment on this scan");
        btn.addEventListener("click", taskClick);
        var before = cards[i].querySelector(".task-card-edit, .task-card-dismiss");
        if (before) cards[i].insertBefore(btn, before);
        else cards[i].appendChild(btn);
      }
      btn.setAttribute("data-task", id);
      paintCount(btn, KIND_TASK, id);
    }
  }

  function taskClick(event) {
    // The card's own click handler would select the task.
    event.stopPropagation();
    var btn = event.currentTarget;
    var title = btn.parentNode.querySelector(".task-card-title, .task-card-info");
    openThread(
      { kind: KIND_TASK, id: btn.getAttribute("data-task") },
      btn,
      title ? title.textContent.slice(0, 60) : "Scan"
    );
  }

  // The "All comments" button; collab-comment-cursor.js builds it beside "?".
  var listBtn = null;

  function toggleList(anchor) {
    if (popover && popover.mode === "list") { closePopover(); return; }
    openPopover({ mode: "list", showResolved: false, editing: null }, anchor);
  }

  // Paint the page's count of open threads on the "All comments" button.
  function decorateToolbar() {
    if (!listBtn) listBtn = document.getElementById("collabCommentsBtn");
    if (!listBtn) return;
    var n = 0;
    for (var kind in openThreads) {
      if (onThisPage(kind)) n += openThreads[kind];
    }
    listBtn.querySelector(".collab-count").textContent = n ? String(n) : "";
    listBtn.classList.toggle("has-comments", n > 0);
  }

  function decorate() {
    if (CC.page === "transcripts") decorateLines();
    if (CC.page === "screenspace") decorateTasks();
    for (var i = 0; i < decorators.length; i++) decorators[i]();
    decorateToolbar();
    followLink();
  }

  // ---- Deep links ----

  // The hash's seg, task or comment, opened once its element exists.
  var pendingLink = null;
  var LINK_PATIENCE_MS = 4000;

  function readLink() {
    var link = clipgenParseHash();
    pendingLink = link.seg || link.task || link.c
      ? { seg: link.seg, task: link.task, c: link.c, since: Date.now() }
      : null;
  }

  // The target a link names: a line or scan directly, else its comment's.
  function linkTarget(link) {
    if (link.seg) return { kind: KIND_LINE, id: link.seg };
    if (link.task) return { kind: KIND_TASK, id: link.task };
    for (var i = 0; i < comments.length; i++) {
      if (comments[i].id === link.c) return comments[i].target || null;
    }
    return null;
  }

  function followLink() {
    if (!pendingLink) return;
    var target = linkTarget(pendingLink);
    if (!target) {
      // Comments not loaded yet, or the comment is gone.
      if (comments.length && Date.now() - pendingLink.since > LINK_PATIENCE_MS) pendingLink = null;
      return;
    }
    var node = findEl(target);
    if (!node) {
      if (!pendingLink.revealed && reveals[target.kind]) {
        pendingLink.revealed = true;
        reveals[target.kind](target);
      } else if (Date.now() - pendingLink.since > LINK_PATIENCE_MS) {
        pendingLink = null;
        if (listBtn) openThread(target, listBtn, targetLabel(target));
      }
      return;
    }
    pendingLink = null;
    if (node.scrollIntoView) node.scrollIntoView({ block: "center" });
    node.click();
  }

  // Open the place a comment sits on, on this page or another.
  function jumpTo(comment) {
    var t = comment.target || {};
    var here = onThisPage(t.kind);
    if (here && (!t.participant || t.participant === currentPid() || CC.page === "studio")) {
      pendingLink = { c: comment.id, since: Date.now() };
      if (t.kind === KIND_LINE) pendingLink = { seg: t.id, since: Date.now() };
      if (t.kind === KIND_TASK) pendingLink = { task: t.id, since: Date.now() };
      followLink();
      return;
    }
    window.location.href = linkFor(comment);
    // Same page, other participant: only the hash changed, so load it fresh.
    if (here) window.location.reload();
  }

  function watch(selector) {
    var root = document.querySelector(selector);
    if (!root) return;
    new MutationObserver(decorate).observe(root, { childList: true });
  }

  function start() {
    if (CC.page === "transcripts") watch("#segmentList");
    if (CC.page === "screenspace") watch("#taskList");
    readLink();
    window.addEventListener("hashchange", function () { readLink(); followLink(); });
    // A deep link can wait on a frame or a scan to load.
    window.setInterval(function () { if (pendingLink) followLink(); }, 500);
    window.addEventListener("resize", place);
    // An edited line, scan, cut or node can orphan a thread, or restore it.
    var topics = ["comments", "transcripts", "screenspace.tasks", "screenspace.events", "stashes", "composer", "workflows"];
    CC.onTopic(topics, load);
    knownIfChanged();
    CC.onPresence(knownIfChanged);
    // Hiding comments in the top bar closes an open thread too.
    new MutationObserver(function () {
      if (document.documentElement.hasAttribute("data-collab-comments-off")) closePopover();
    }).observe(document.documentElement, { attributes: true, attributeFilter: ["data-collab-comments-off"] });
    load();
  }

  window.ClipgenComments = {
    load: load,
    onChange: function (fn) { listeners.push(fn); },
    onClose: function (fn) { closeListeners.push(fn); },
    // fn repaints this file's neighbours after every store change and page render.
    addDecorator: function (fn) { decorators.push(fn); },
    setReveal: function (kind, fn) { reveals[kind] = fn; },
    watch: watch,
    openCount: openCount,
    hasThreads: hasThreads,
    threads: threads,
    onTarget: onTarget,
    openThread: openThread,
    toggleList: toggleList,
    current: function () { return popover && popover.mode === "target" ? popover.target : null; },
    close: closePopover,
    linkFor: linkFor,
    targetLabel: targetLabel,
    countButton: countButton,
    paintCount: paintCount,
    kinds: KINDS,
  };

  if (window.ClipgenHotkeys) {
    window.ClipgenHotkeys.registerEscape(function () {
      if (!popover) return false;
      closePopover();
      return true;
    });
  }

  // Deferred scripts run while the document is "interactive", before the page's hub.
  if (document.readyState === "complete") start();
  else document.addEventListener("DOMContentLoaded", start);
})();
