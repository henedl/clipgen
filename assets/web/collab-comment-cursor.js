/* clipgen comment cursor — collab-comment-cursor.js
 *
 * Loaded after collab-comments.js, only while collaboration is on. Shift+M or
 * the button beside "?" arms a comment cursor; the next click on something
 * that takes comments opens its thread, and the cursor disarms (one-shot).
 *
 * Contracts:
 *  - Capture-phase listeners on window swallow the press on a valid target,
 *    so the page's own seek, scrub, region draw or card drag never starts.
 *    Presses anywhere else pass through untouched.
 *  - Targets are found by selector (TARGETS); pages gain no markup for this.
 */

(function () {
  "use strict";

  var CC = window.ClipgenCollab;
  if (!CC) return;
  var CM = window.ClipgenComments;
  if (!CM) return;

  function attr(node, name) {
    return node.getAttribute(name) || "";
  }

  function num(node, name) {
    var value = Number(node.getAttribute(name));
    return isFinite(value) ? value : 0;
  }

  function pid() {
    return CC.context().pid || "";
  }

  function ss() {
    return window.ClipgenScreenspace || null;
  }

  function clamp01(v) {
    return Math.min(Math.max(v, 0), 1);
  }

  function selectedTask() {
    var S = ss();
    return S && S.state ? S.state.selectedTaskId || "" : "";
  }

  // A moment at the clicked time on the Screenspace timeline.
  function timelineMoment(wrap, event) {
    var S = ss();
    var info = S && S.state ? S.state.videoInfo : null;
    if (!info || !(info.duration > 0) || !pid()) return null;
    var rect = wrap.getBoundingClientRect();
    if (!rect.width) return null;
    var visLen = info.duration / (S.state.timelineZoom || 1);
    var t = (S.state.timelineOffset || 0) + clamp01((event.clientX - rect.left) / rect.width) * visLen;
    t = Math.round(Math.min(Math.max(t, 0), info.duration) * 10) / 10;
    return {
      target: { kind: "screenspace-moment", participant: pid(), start: t },
      title: pid() + " · " + formatTime(t),
      draft: true,
    };
  }

  // A point on the frame shown now; the canvas is the picture, no letterbox.
  function framePoint(box, event) {
    var S = ss();
    var canvas = document.getElementById("overlayCanvas");
    if (!S || !S.state || !canvas || !pid()) return null;
    var rect = canvas.getBoundingClientRect();
    if (!rect.width || !rect.height) return null;
    var x = (event.clientX - rect.left) / rect.width;
    var y = (event.clientY - rect.top) / rect.height;
    if (x < 0 || x > 1 || y < 0 || y > 1) return null;
    var t = Math.round((S.state.currentTimestamp || 0) * 100) / 100;
    return {
      target: {
        kind: "screenspace-moment", participant: pid(), start: t,
        x: Math.round(x * 10000) / 10000, y: Math.round(y * 10000) / 10000,
      },
      title: pid() + " · " + formatTime(t) + " · frame",
      draft: true,
    };
  }

  // Per page: the first selector the press falls inside decides the target.
  var TARGETS = {
    transcripts: [
      {
        sel: "#segmentList .segment-row",
        make: function (row) {
          var text = row.querySelector(".segment-text[data-id]");
          if (!text) return null;
          return {
            target: { kind: "transcript-segment", id: attr(text, "data-id"), participant: pid() },
            title: pid() + " · " + formatTime(num(row, "data-start")),
          };
        },
      },
    ],
    screenspace: [
      {
        sel: "#taskList .task-card[data-task-id]",
        make: function (card) {
          var title = card.querySelector(".task-card-title, .task-card-info");
          return {
            target: { kind: "screenspace-task", id: attr(card, "data-task-id") },
            title: title ? title.textContent.slice(0, 60) : "Scan",
          };
        },
      },
      {
        sel: "#resultsList .result-row[data-result-index]",
        make: function (row) {
          var task = selectedTask();
          if (!task) return null;
          return {
            target: { kind: "screenspace-result", id: task + "#" + attr(row, "data-result-index") },
            title: "Result · " + formatTime(num(row, "data-timestamp")),
          };
        },
      },
      {
        sel: "#resultsList .heatmap-thumb[data-heatmap]",
        make: function (thumb) {
          var task = selectedTask();
          if (!task) return null;
          return {
            target: { kind: "screenspace-heatmap", id: task + ":" + attr(thumb, "data-heatmap") },
            title: "Heatmap",
          };
        },
      },
      { sel: "#timelineCanvasWrapper", make: timelineMoment },
      { sel: "#frameContainer", make: framePoint },
    ],
    studio: [
      {
        sel: "#artifactsList .queue-card[data-clip-key], #reelList .queue-card[data-clip-key]",
        make: function (card) {
          var ref = card.querySelector(".queue-card-ref");
          var label = ref ? ref.textContent : "";
          return {
            target: {
              kind: "studio-clip", id: attr(card, "data-clip-key"),
              participant: attr(card, "data-participant"),
              start: num(card, "data-start"), end: num(card, "data-end"), label: label,
            },
            title: label || "Clip",
          };
        },
      },
      {
        sel: ".stash-card[data-stash-id]",
        make: function (card) {
          var name = card.querySelector(".stash-card-name");
          return {
            target: { kind: "studio-stash", id: attr(card, "data-stash-id") },
            title: name ? name.title || name.textContent : "Stash",
          };
        },
      },
    ],
  };

  var targets = TARGETS[CC.page];
  if (!targets) return;

  // ---- Picking ----

  // What a press at this event would comment on, or null to let it through.
  function pick(event) {
    var node = event.target;
    if (!node || !node.closest) return null;
    if (node.closest(".collab-thread, #collabCommentModeBtn, .topnav")) return null;
    // An existing chip, badge or marker opens its own thread.
    var chip = node.closest("[data-comment-key]");
    if (chip) return { chip: chip, node: chip };
    for (var i = 0; i < targets.length; i++) {
      var hitNode = node.closest(targets[i].sel);
      if (!hitNode) continue;
      var hit = targets[i].make(hitNode, event);
      if (hit) hit.node = hitNode;
      return hit;
    }
    return null;
  }

  // The target an item element stands for; badges reuse it to start a thread.
  function targetFor(node) {
    for (var i = 0; i < targets.length; i++) {
      if (node.matches && node.matches(targets[i].sel)) return targets[i].make(node, null);
    }
    return null;
  }

  // ---- Mode ----

  var armed = false;
  var modeBtn = null;
  var follower = null;
  var hovered = null;

  function setHover(node) {
    if (hovered === node) return;
    if (hovered) hovered.classList.remove("collab-comment-hover");
    hovered = node;
    if (hovered) hovered.classList.add("collab-comment-hover");
    if (follower) follower.classList.toggle("is-over", !!hovered);
  }

  function arm(on) {
    armed = on;
    document.documentElement.toggleAttribute("data-collab-commenting", on);
    if (modeBtn) modeBtn.setAttribute("aria-pressed", on ? "true" : "false");
    if (on && window.ClipgenGhosts) window.ClipgenGhosts.showComments();
    if (!on) {
      setHover(null);
      if (follower) follower.classList.add("is-hidden");
    }
  }

  function toggle() {
    arm(!armed);
    return true;
  }

  function onMove(event) {
    if (!armed) return;
    if (!follower) {
      follower = el("div", "collab-comment-follower is-hidden");
      follower.appendChild(iconMaskSpan("chat-bubble-oval-left-ellipsis", { className: "collab-comment-follower-icon" }));
      document.body.appendChild(follower);
    }
    follower.classList.remove("is-hidden");
    follower.style.transform = "translate(" + event.clientX + "px, " + event.clientY + "px)";
    var hit = pick(event);
    setHover(hit ? hit.node : null);
  }

  function open(hit) {
    arm(false);
    if (hit.chip) {
      hit.chip.click();
      return;
    }
    var anchor = hit.node.querySelector("[data-comment-key]") || hit.node;
    if (hit.draft && window.ClipgenCommentMarks) {
      anchor = window.ClipgenCommentMarks.draft(hit.target) || anchor;
    }
    CM.openThread(hit.target, anchor, hit.title);
  }

  // Press, release and click on a target all stop here; only click opens.
  function swallow(event) {
    if (!armed || event.button > 0) return;
    var hit = pick(event);
    if (!hit) return;
    event.preventDefault();
    event.stopPropagation();
    event.stopImmediatePropagation();
    if (event.type === "click") open(hit);
  }

  function buildButton() {
    var help = document.querySelector("[data-hotkeys-help]");
    if (!help || modeBtn) return;
    modeBtn = document.createElement("button");
    modeBtn.type = "button";
    modeBtn.id = "collabCommentModeBtn";
    modeBtn.className = "btn btn-small collab-comment-mode-btn";
    modeBtn.setAttribute("data-hotkey", "collab.comment");
    modeBtn.setAttribute("aria-label", "Comment cursor");
    modeBtn.setAttribute("data-tooltip", "Comment cursor");
    modeBtn.setAttribute("aria-pressed", "false");
    modeBtn.appendChild(iconMaskSpan("chat-bubble-oval-left-ellipsis", { className: "collab-icon" }));
    modeBtn.addEventListener("click", toggle);
    help.parentNode.insertBefore(modeBtn, help);
  }

  function start() {
    buildButton();
    ["pointerdown", "mousedown", "mouseup", "click", "dblclick", "dragstart"].forEach(function (name) {
      window.addEventListener(name, swallow, true);
    });
    window.addEventListener("mousemove", onMove, true);
    // Leaving the window hides the follower; it returns on the next move.
    document.addEventListener("mouseleave", function () {
      if (follower) follower.classList.add("is-hidden");
    });
  }

  if (window.ClipgenHotkeys) {
    window.ClipgenHotkeys.registerEscape(function () {
      if (!armed) return false;
      arm(false);
      return true;
    });
    window.ClipgenHotkeys.register([{ id: "collab.comment", handler: toggle }]);
  }

  window.ClipgenCommentCursor = {
    toggle: toggle,
    armed: function () { return armed; },
    targetFor: targetFor,
  };

  // Deferred scripts run while the document is "interactive", before the page's hub.
  if (document.readyState === "complete") start();
  else document.addEventListener("DOMContentLoaded", start);
})();
