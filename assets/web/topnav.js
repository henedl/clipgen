/* Unified top navigation — shared chrome across the six app pages.
 *
 * Mounts on DOMContentLoaded into a <topnav-mount data-frontend="..."> element.
 * Pages fill Quick Actions via ClipgenTopNav.setQuickActions or installQuickActions, before or after mount.
 *
 * Wires existing #themeToggle / #logBtn / #settingsBtn IDs inside the new
 * cluster so page setup code that addEventListener's to those IDs continues
 * to work — the IDs just live inside the TopNav DOM now.
 */

(function () {
  "use strict";

  var SURFACES = [
    { id: "studio", label: "Studio", href: "/studio/" },
    { id: "screenspace", label: "Screenspace", href: "/screenspace/" },
    { id: "transcripts", label: "Transcripts", href: "/transcripts/" },
    { id: "workflows", label: "Workflows", href: "/workflows/" },
    { id: "composer", label: "Composer", href: "/composer/" },
    { id: "overview", label: "Overview", href: "/overview/" },
  ];

  var state = {
    quickActions: [],
    quickActionsOpen: false,
    activeFrontend: null,
  };

  var els = {};
  var readyCallbacks = [];
  var beforeOpenCallbacks = [];
  var isReady = false;

  function build() {
    var mount = document.querySelector("topnav-mount");
    if (!mount) return;

    state.activeFrontend = mount.getAttribute("data-frontend") || null;

    var nav = document.createElement("nav");
    nav.className = "topnav";
    nav.setAttribute("aria-label", "Main");

    nav.appendChild(buildLeft());
    nav.appendChild(buildCenter());
    nav.appendChild(buildRight());

    // Desktop chrome hides the title bar; pywebview drags .pywebview-drag-region direct targets. See desktop.py.
    if (document.documentElement.dataset.desktopChrome) {
      nav.classList.add("pywebview-drag-region");
      var columns = nav.children;
      for (var c = 0; c < columns.length; c++) {
        columns[c].classList.add("pywebview-drag-region");
      }
      // Restore the title bar's double-click, gated on the same direct-target rule as dragging.
      nav.addEventListener("dblclick", function (e) {
        var cls = e.target && e.target.classList;
        if (!cls || !cls.contains("pywebview-drag-region")) return;
        var api = window.pywebview && window.pywebview.api;
        if (api && typeof api.titlebar_double_click === "function") {
          api.titlebar_double_click();
        }
      });
    }

    mount.replaceWith(nav);
    els.nav = nav;
    els.tabs = nav.querySelectorAll(".topnav-tab");
    els.qaWrap = nav.querySelector(".topnav-qa");
    els.qaTrigger = nav.querySelector(".topnav-qa-trigger");
    els.qaPanel = nav.querySelector(".topnav-qa-panel");

    bindEvents();
    setQuickActions(state.quickActions);

    isReady = true;
    for (var i = 0; i < readyCallbacks.length; i++) {
      try { readyCallbacks[i](); } catch (_) {}
    }
    readyCallbacks = [];
  }

  function buildLeft() {
    var left = document.createElement("div");
    left.className = "topnav-left";
    var brand = document.createElement("a");
    brand.className = "topnav-brand";
    brand.href = "/studio/";
    brand.setAttribute("aria-label", "clipgen");
    brand.innerHTML = '<span class="brand-mark" aria-hidden="true"></span><span>clipgen</span>';
    left.appendChild(brand);
    return left;
  }

  function buildCenter() {
    var center = document.createElement("div");
    center.className = "topnav-center";
    SURFACES.forEach(function (s) {
      var tab = document.createElement("a");
      tab.className = "topnav-tab" + (s.id === state.activeFrontend ? " is-active" : "");
      tab.href = s.href;
      tab.textContent = s.label;
      tab.setAttribute("data-frontend", s.id);
      if (s.id === state.activeFrontend) {
        tab.setAttribute("aria-current", "page");
      }
      center.appendChild(tab);
    });
    return center;
  }

  function buildRight() {
    var right = document.createElement("div");
    right.className = "topnav-right";

    // Quick Actions
    var qaWrap = document.createElement("div");
    qaWrap.className = "topnav-qa";
    var qaTrigger = document.createElement("button");
    qaTrigger.type = "button";
    qaTrigger.className = "topnav-qa-trigger";
    qaTrigger.setAttribute("aria-label", "Quick actions");
    qaTrigger.setAttribute("aria-haspopup", "menu");
    qaTrigger.setAttribute("aria-expanded", "false");
    qaTrigger.innerHTML = '<span>Quick actions</span><span class="topnav-icon topnav-qa-caret" aria-hidden="true"></span>';
    var qaPanel = document.createElement("div");
    qaPanel.className = "topnav-qa-panel cg-menu";
    qaPanel.setAttribute("role", "menu");
    qaWrap.appendChild(qaTrigger);
    qaWrap.appendChild(qaPanel);
    right.appendChild(qaWrap);

    right.appendChild(makeDivider());

    // Agent activity; only while outside agents may connect.
    var agentAccess = document.documentElement.hasAttribute("data-agent-access");
    // With collaboration on, its Activity button lists agent calls too.
    if (agentAccess && !document.documentElement.hasAttribute("data-collab")) {
      right.appendChild(buildAgentChip());
    }

    // Start overlay opener — keeps the first-run picker reachable after dismissal.
    right.appendChild(makeIconButton("startBtn", "Start panel", "home"));

    // Log button only where an artifact log exists (studio.js #logOverlay, composer.js log panel).
    if (state.activeFrontend === "studio" || state.activeFrontend === "composer") {
      right.appendChild(makeIconButton("logBtn", "Artifact Log", "list-bullet"));
    }

    // Settings button — keeps existing #settingsBtn id.
    right.appendChild(makeIconButton("settingsBtn", "Settings", "cog-6-tooth"));

    right.appendChild(buildThemeMenu());

    return right;
  }

  function makeIconButton(id, label, icon) {
    var btn = document.createElement("button");
    btn.type = "button";
    btn.id = id;
    btn.className = "topnav-icon-btn";
    btn.setAttribute("data-tooltip", label);
    btn.setAttribute("aria-label", label);
    var span = document.createElement("span");
    span.className = "topnav-icon";
    span.style.cssText = iconMaskStyle(icon);
    btn.appendChild(span);
    return btn;
  }

  // ---- Theme menu ----

  var themeMenu = { open: false, wrap: null, btn: null, panel: null };

  // Keeps #themeToggle and .theme-toggle-icon for updateThemeToggleButton() in utils.js.
  function buildThemeMenu() {
    var wrap = el("div", "topnav-qa");
    var btn = el("button");
    btn.type = "button";
    btn.id = "themeToggle";
    btn.setAttribute("aria-label", "Theme");
    btn.setAttribute("aria-haspopup", "menu");
    btn.setAttribute("aria-expanded", "false");
    btn.innerHTML = '<span class="theme-toggle-icon theme-icon-sun"></span><span class="theme-toggle-icon theme-icon-moon"></span>';
    var panel = el("div", "topnav-qa-panel topnav-theme-panel cg-menu");
    panel.setAttribute("role", "menu");
    panel.setAttribute("aria-label", "Theme");
    panel.appendChild(buildQuickActionItem({ header: "Theme" }));
    addThemeItem(panel, "light", "Light", "sun");
    addThemeItem(panel, "dark", "Dark", "moon");
    addThemeItem(panel, "system", "Follow system", "computer-desktop");
    btn.addEventListener("click", function () { setThemeMenuOpen(!themeMenu.open); });
    panel.addEventListener("keydown", moveInThemeMenu);
    wrap.appendChild(btn);
    wrap.appendChild(panel);
    themeMenu.wrap = wrap;
    themeMenu.btn = btn;
    themeMenu.panel = panel;
    return wrap;
  }

  function addThemeItem(panel, choice, label, icon) {
    var item = buildQuickActionItem({
      icon: icon,
      label: label,
      action: function () {
        setThemeMenuOpen(false);
        themeMenu.btn.focus();
        setTheme(choice);
      },
    });
    item.setAttribute("role", "menuitemradio");
    item.setAttribute("data-theme-choice", choice);
    var check = el("span", "topnav-icon topnav-theme-check");
    check.style.cssText = iconMaskStyle("check");
    item.appendChild(check);
    panel.appendChild(item);
  }

  function setThemeMenuOpen(open) {
    themeMenu.open = open;
    themeMenu.btn.setAttribute("aria-expanded", open ? "true" : "false");
    themeMenu.panel.classList.toggle("is-open", open);
    if (!open) return;
    var current = storedTheme();
    themeMenu.panel.querySelectorAll("button").forEach(function (item) {
      var on = item.getAttribute("data-theme-choice") === current;
      item.setAttribute("aria-checked", on ? "true" : "false");
      if (on) item.focus();
    });
  }

  function moveInThemeMenu(e) {
    // Page hotkeys such as play/pause would cancel the button's own click.
    if (e.key === " " || e.key === "Enter") e.stopPropagation();
    if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
    e.preventDefault();
    var items = Array.prototype.slice.call(themeMenu.panel.querySelectorAll("button"));
    var step = e.key === "ArrowDown" ? 1 : -1;
    items[(items.indexOf(document.activeElement) + step + items.length) % items.length].focus();
  }

  // ---- Agent activity chip ----

  // Lists outside agents' tool calls and announces their writes to the page.

  var AGENT_ROWS = 12;
  var agent = { cursor: -1, entries: [], open: false, wrap: null, btn: null, panel: null };

  function buildAgentChip() {
    var wrap = document.createElement("div");
    wrap.className = "topnav-qa topnav-agent";
    var btn = makeIconButton("agentBtn", "Agent activity", "octicon/agent-16");
    btn.setAttribute("aria-haspopup", "true");
    btn.setAttribute("aria-expanded", "false");
    var panel = document.createElement("div");
    panel.className = "topnav-qa-panel topnav-agent-panel cg-menu";
    wrap.appendChild(btn);
    wrap.appendChild(panel);
    agent.wrap = wrap;
    agent.btn = btn;
    agent.panel = panel;
    btn.addEventListener("click", function (e) {
      e.stopPropagation();
      setAgentPanelOpen(!agent.open);
    });
    createPoller(pollAgentActivity, 2000, { label: "agent-activity", maxIntervalMs: 12000 }).start();
    return wrap;
  }

  function setAgentPanelOpen(open) {
    if (!agent.panel) return;
    agent.open = open;
    agent.btn.setAttribute("aria-expanded", open ? "true" : "false");
    agent.panel.classList.toggle("is-open", open);
    if (open) {
      agent.btn.classList.remove("has-badge");
      renderAgentPanel();
    }
  }

  function renderAgentPanel() {
    var panel = agent.panel;
    panel.innerHTML = "";
    panel.appendChild(el("div", "topnav-qa-header", "Agent activity"));
    if (!agent.entries.length) {
      panel.appendChild(el("div", "topnav-agent-empty", "No agent has called a tool yet."));
      return;
    }
    // Newest first.
    for (var i = agent.entries.length - 1; i >= 0 && i >= agent.entries.length - AGENT_ROWS; i--) {
      var entry = agent.entries[i];
      var row = el("div", "topnav-agent-row" + (entry.ok ? "" : " is-error"));
      var who = String(entry.actor || "").replace(/^agent:/, "");
      row.appendChild(el("span", "topnav-agent-tool", entry.tool));
      var where = entry.participant ? entry.participant + " \u00b7 " : "";
      var when = new Date(entry.at);
      var clock = isNaN(when.getTime()) ? "" : " \u00b7 " + when.toLocaleTimeString();
      row.appendChild(el("span", "topnav-agent-meta", where + who + clock));
      if (!entry.ok && entry.error) row.setAttribute("data-tooltip", entry.error);
      panel.appendChild(row);
    }
  }

  // Resolves true when something new arrived, which keeps the poll fast.
  function pollAgentActivity() {
    var first = agent.cursor < 0;
    return apiGet("/api/agent/status?since=" + Math.max(agent.cursor, 0)).then(function (data) {
      if (!data || !data.ok) return false;
      var fresh = data.activity || [];
      if (first) agent.cursor = 0;
      // A restarted server counts from 0 again; fetch from its start next poll.
      if (typeof data.activity_seq === "number" && data.activity_seq < agent.cursor) {
        agent.cursor = 0;
        return true;
      }
      if (!fresh.length) return false;
      agent.cursor = fresh[fresh.length - 1].seq;
      agent.entries = agent.entries.concat(fresh).slice(-AGENT_ROWS);
      if (agent.open) renderAgentPanel();
      // What was there at page load is history, not news.
      if (first) return false;
      if (!agent.open) agent.btn.classList.add("has-badge");
      announceAgentWrites(fresh);
      return true;
    }).catch(function () { return false; });
  }

  // Pages refetch what an agent wrote: detail.kinds[kind][participant || ""] is true.
  function announceAgentWrites(entries) {
    var kinds = {};
    var any = false;
    for (var i = 0; i < entries.length; i++) {
      var writes = entries[i].writes || [];
      for (var w = 0; w < writes.length; w++) {
        var kind = writes[w].kind;
        if (!kinds[kind]) kinds[kind] = {};
        kinds[kind][writes[w].participant || ""] = true;
        any = true;
      }
    }
    if (!any) return;
    document.dispatchEvent(new CustomEvent("clipgen:agent-write", { detail: { kinds: kinds } }));
  }

  function makeDivider() {
    var d = document.createElement("span");
    d.className = "topnav-divider";
    d.setAttribute("aria-hidden", "true");
    return d;
  }

  function bindEvents() {
    els.qaTrigger.addEventListener("click", function (e) {
      e.stopPropagation();
      toggleQuickActions();
    });

    document.addEventListener("click", function (e) {
      if (agent.open && !agent.wrap.contains(e.target)) setAgentPanelOpen(false);
      if (!state.quickActionsOpen) return;
      if (els.qaWrap.contains(e.target)) return;
      closeQuickActions();
    });

    document.addEventListener("keydown", function (e) {
      if (e.key !== "Escape") return;
      if (state.quickActionsOpen) closeQuickActions();
      if (agent.open) setAgentPanelOpen(false);
      if (themeMenu.open) {
        setThemeMenuOpen(false);
        themeMenu.btn.focus();
      }
    });

    // Capture: the other top bar buttons stop their clicks.
    document.addEventListener("click", function (e) {
      if (themeMenu.open && !themeMenu.wrap.contains(e.target)) setThemeMenuOpen(false);
    }, true);
  }

  function toggleQuickActions() {
    if (state.quickActionsOpen) closeQuickActions();
    else openQuickActions();
  }

  function runBeforeOpen() {
    for (var i = 0; i < beforeOpenCallbacks.length; i++) {
      try { beforeOpenCallbacks[i](); } catch (_) {}
    }
  }

  function openQuickActions() {
    runBeforeOpen();
    state.quickActionsOpen = true;
    els.qaTrigger.classList.add("is-open");
    els.qaTrigger.setAttribute("aria-expanded", "true");
    els.qaPanel.classList.add("is-open");
  }

  function closeQuickActions() {
    state.quickActionsOpen = false;
    els.qaTrigger.classList.remove("is-open");
    els.qaTrigger.setAttribute("aria-expanded", "false");
    els.qaPanel.classList.remove("is-open");
  }

  function getQuickActions(opts) {
    // refresh:true re-runs the menu's open-time gating so the palette sees the same snapshot.
    if (opts && opts.refresh) runBeforeOpen();
    return state.quickActions.slice();
  }

  function setQuickActions(items) {
    state.quickActions = Array.isArray(items) ? items : [];
    if (!els.qaPanel) return;
    els.qaPanel.innerHTML = "";
    state.quickActions.forEach(function (item) {
      els.qaPanel.appendChild(buildQuickActionItem(item));
    });
    // Hide the trigger when the menu is empty.
    els.qaWrap.style.display = state.quickActions.length === 0 ? "none" : "";
  }

  function buildQuickActionItem(item) {
    if (item.divider) {
      var d = document.createElement("div");
      d.className = "topnav-qa-divider";
      d.setAttribute("role", "separator");
      return d;
    }
    if (item.header) {
      var h = document.createElement("div");
      h.className = "topnav-qa-header";
      h.textContent = item.header;
      return h;
    }
    var btn = document.createElement("button");
    btn.type = "button";
    btn.className = "topnav-qa-item";
    btn.setAttribute("role", "menuitem");
    if (item.disabled) {
      btn.disabled = true;
      btn.classList.add("is-disabled");
      btn.setAttribute("aria-disabled", "true");
    }
    if (item.title) {
      btn.setAttribute("data-tooltip", item.title);
    }
    if (item.icon) {
      var ic = document.createElement("span");
      ic.className = "topnav-icon";
      ic.style.cssText = iconMaskStyle(item.icon);
      btn.appendChild(ic);
    }
    var label = document.createElement("span");
    label.textContent = item.label || "";
    btn.appendChild(label);
    btn.addEventListener("click", function () {
      if (item.disabled) return;
      closeQuickActions();
      if (typeof item.action === "function") {
        try { item.action(); } catch (e) { console.error("Quick action error:", e); }
      }
    });
    return btn;
  }

  function onReady(cb) {
    if (typeof cb !== "function") return;
    if (isReady) {
      try { cb(); } catch (_) {}
    } else {
      readyCallbacks.push(cb);
    }
  }

  function onBeforeOpen(cb) {
    if (typeof cb !== "function") return;
    beforeOpenCallbacks.push(cb);
  }

  // Build quick actions now, on export-status flips, and (opt-in) on open.
  function installQuickActions(build, opts) {
    opts = opts || {};
    var exportActions = window.ClipgenExportActions;
    function rebuild() {
      setQuickActions(build());
    }
    rebuild();
    if (exportActions) exportActions.refreshExportStatus(rebuild);
    onBeforeOpen(function () {
      if (opts.rebuildOnOpen) rebuild();
      if (exportActions) exportActions.refreshExportStatus(rebuild);
    });
    return rebuild;
  }

  // "Update available" dot on the Start button; start-overlay.js drives it.
  function setStartBadge(on) {
    var btn = document.getElementById("startBtn");
    if (!btn) return;
    btn.classList.toggle("has-badge", !!on);
    btn.setAttribute("data-tooltip", on ? "Update available" : "Start panel");
    btn.setAttribute("aria-label", on ? "Start panel, update available" : "Start panel");
  }

  window.ClipgenTopNav = {
    setStartBadge: setStartBadge,
    setQuickActions: setQuickActions,
    getQuickActions: getQuickActions,
    installQuickActions: installQuickActions,
    onReady: onReady,
    onBeforeOpen: onBeforeOpen,
  };

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", build);
  } else {
    build();
  }
})();
