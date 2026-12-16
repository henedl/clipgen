/* clipgen activity feed — collab-feed.js
 *
 * Loaded after collab.js, only while collaboration is on. One Activity button
 * in the top bar lists what happened lately: comments, replies and resolved
 * threads, finished scans and transcripts, study switches, and outside agents'
 * tool calls. With it present, topnav.js leaves its own agent chip out.
 *
 * The list comes from GET /collab/api/activity and is refetched on the
 * `comments` and `activity` topics. "Unread" is per browser: the newest
 * timestamp this person has seen, kept in the page UI state.
 *
 * Contracts: names and text come from other people, so textContent only.
 */

(function () {
  "use strict";

  var CC = window.ClipgenCollab;
  if (!CC) return;

  var items = [];
  var wrap = null;
  var btn = null;
  var panel = null;
  var isOpen = false;

  function seen() {
    return getStoredUIState("collab").feedSeen || "";
  }

  // Other people's news since this browser last opened the feed.
  function unreadCount() {
    var mark = seen();
    var me = CC.me().id;
    var n = 0;
    for (var i = 0; i < items.length; i++) {
      if (items[i].ts > mark && items[i].actor_id !== me) n++;
    }
    return n;
  }

  function mentionsMe(item) {
    return (item.mentions || []).indexOf(CC.me().id) !== -1;
  }

  function where(target) {
    if (!target) return "";
    if (target.kind === "transcript-segment") return target.participant + " · " + formatTime(target.start || 0);
    if (target.kind === "screenspace-task") return target.name || target.participant || "a scan";
    return target.participant || "";
  }

  function sentence(item) {
    var who = item.actor || "Someone";
    var place = where(item.target);
    if (item.kind === "comment") return who + " commented on " + place;
    if (item.kind === "reply") return who + " replied on " + place;
    if (item.kind === "resolve") return who + " resolved a thread on " + place;
    if (item.kind === "study") return who + " " + item.text;
    if (item.kind === "agent") return who + " ran " + item.text + (item.failed ? " (failed)" : "");
    if (item.kind === "transcript") return place + " " + item.text;
    // A finished scan names who queued it.
    return item.text + (item.owner ? " · " + item.owner : "");
  }

  function hrefFor(item) {
    var t = item.target || {};
    if (t.kind === "transcript-segment") {
      return "/transcripts/" + clipgenBuildHash({ participant: t.participant, seg: t.id, c: item.comment || "" });
    }
    if (t.kind === "screenspace-task") {
      return "/screenspace/" + clipgenBuildHash({ participant: t.participant, task: t.id, c: item.comment || "" });
    }
    if (t.kind === "transcript") return "/transcripts/" + clipgenBuildHash({ participant: t.participant });
    return "";
  }

  function rowEl(item, mark) {
    var href = hrefFor(item);
    var row = document.createElement(href ? "a" : "div");
    row.className = "collab-feed-row";
    if (href) row.href = href;
    if (item.ts > mark && item.actor_id !== CC.me().id) row.classList.add("is-unread");
    if (mentionsMe(item)) row.classList.add("is-mention");
    if (item.failed) row.classList.add("is-error");
    var top = el("div", "collab-feed-top");
    if (item.actor_id) top.appendChild(CC.avatarEl({ name: item.actor, hue: CC.hueFor(item.actor_id) }));
    top.appendChild(el("span", "collab-feed-what", sentence(item)));
    top.appendChild(el("span", "collab-feed-when", clipgenTimeAgo(item.ts)));
    row.appendChild(top);
    var isTalk = item.kind === "comment" || item.kind === "reply";
    if (isTalk && item.text) row.appendChild(el("div", "collab-feed-text", item.text));
    return row;
  }

  function paint() {
    if (!btn) return;
    var unread = unreadCount();
    btn.classList.toggle("has-badge", unread > 0 && !isOpen);
    if (!isOpen) return;
    while (panel.firstChild) panel.removeChild(panel.firstChild);
    panel.appendChild(el("div", "topnav-qa-header", "Activity"));
    if (!items.length) {
      panel.appendChild(el("div", "collab-feed-empty", "Nothing has happened yet."));
      return;
    }
    var mark = seen();
    for (var i = 0; i < items.length; i++) panel.appendChild(rowEl(items[i], mark));
  }

  function load() {
    return apiGet("/collab/api/activity").then(function (data) {
      items = (data && data.items) || [];
      paint();
    }).catch(function () { /* keep what is shown */ });
  }

  function setOpen(open) {
    if (!btn || isOpen === open) return;
    isOpen = open;
    btn.setAttribute("aria-expanded", open ? "true" : "false");
    panel.classList.toggle("is-open", open);
    if (open) {
      paint();
      // Painted with the old mark first, so new rows show as unread once.
      if (items.length) setStoredUIStateField("collab", "feedSeen", items[0].ts);
      return;
    }
    paint();
  }

  function toggle() {
    setOpen(!isOpen);
    return true;
  }

  function build() {
    var start = document.getElementById("startBtn");
    if (!start || btn) return;
    wrap = el("div", "topnav-qa collab-feed");
    btn = el("button", "topnav-icon-btn");
    btn.type = "button";
    btn.id = "activityBtn";
    btn.setAttribute("aria-label", "Activity");
    btn.setAttribute("data-tooltip", "Activity");
    btn.setAttribute("aria-haspopup", "true");
    btn.setAttribute("aria-expanded", "false");
    btn.setAttribute("data-hotkey", "collab.activity");
    btn.appendChild(iconMaskSpan("octicon/bell-16", { className: "topnav-icon" }));
    panel = el("div", "topnav-qa-panel collab-feed-panel cg-menu");
    wrap.appendChild(btn);
    wrap.appendChild(panel);
    btn.addEventListener("click", function (event) {
      event.stopPropagation();
      toggle();
    });
    document.addEventListener("click", function (event) {
      if (isOpen && !wrap.contains(event.target)) setOpen(false);
    });
    start.parentNode.insertBefore(wrap, start);
    paint();
  }

  function start() {
    if (window.ClipgenTopNav) window.ClipgenTopNav.onReady(build);
    CC.onTopic(["comments", "activity"], load);
    load();
  }

  if (window.ClipgenHotkeys) {
    window.ClipgenHotkeys.register([{ id: "collab.activity", handler: toggle }]);
    window.ClipgenHotkeys.registerEscape(function () {
      if (!isOpen) return false;
      setOpen(false);
      return true;
    });
  }

  // Deferred scripts run while the document is "interactive", before the page's hub.
  if (document.readyState === "complete") start();
  else document.addEventListener("DOMContentLoaded", start);
})();
