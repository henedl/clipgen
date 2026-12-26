/* Overview hub — shared state, data loading, and tab switching for /overview/.
 *
 * The Overview page hosts four cohort-level tabs as satellites: Metadata
 * (overview-metadata.js), Convergence (overview-convergence.js), Reports
 * (overview-reports.js, the per-participant mini-report) and Investigate
 * (overview-investigate.js, questions for the local model). They share
 * this hub's state through the window.ClipgenOverview (OV) namespace — the
 * same hub-plus-satellite pattern Studio/Screenspace/Transcripts use.
 *
 * Data loading is bootstrap-fetch, not polling: Overview is an exploration
 * surface, so ensureData() memoizes one parallel round of cross-prefix
 * fetches (../studio/api/sheet, ../studio/api/sheet/baseline,
 * ../screenspace/api/events, ../transcripts/api/marks) and a Refresh action
 * re-runs it. All of them degrade gracefully when their blueprint has no data
 * (no spreadsheet loaded, no scans yet, no transcripts yet).
 *
 * Clustering mirrors studio-intake.js: state.intakeClusters holds only
 * non-navigational events (boundary events are orientation scaffolding);
 * state.intakeEvents keeps ALL events (Metadata's boundary count reads it).
 */

(function () {
  "use strict";

  var OV = {};
  window.ClipgenOverview = OV;

  var state = {
    sheetData: null,          // ../studio/api/sheet payload (null until loaded)
    convergenceBaselines: {}, // participant -> baseline seconds, null (none) or false (unreadable)
    metadataClusterScreenspace: true,
    intakeEvents: [],         // all screenspace events (incl. navigational)
    intakeClusters: [],       // clustered, non-navigational
    trIntakeMarks: [],        // valid transcript marks
    trIntakeClusters: [],
    composerCuts: [],         // ../composer/api/manifest cuts (each carries participant)
    activeTab: "metadata",
    // Bumped after every completed loadAll(); tab staleness snapshots compare against it.
    dataVersion: 0,
    // A collaborator changed upstream data since the last fetch.
    remoteStale: false,
  };
  OV.state = state;

  // ---- Shared sheet helpers (utils.js), bound to this page's state ----
  var _xref = createSheetXrefHelpers(function () { return state; });
  var parseClipTimestamps = _xref.parseClipTimestamps,
    ROW_FUNCTIONS = _xref.ROW_FUNCTIONS,
    findOverlappingData = _xref.findOverlappingData;

  OV.parseClipTimestamps = parseClipTimestamps;
  OV.ROW_FUNCTIONS = ROW_FUNCTIONS;
  OV.findOverlappingData = findOverlappingData;

  // ---- Data loading ----

  var _dataPromise = null;

  function buildClusters() {
    var cluster = window.ClipgenIntakeCluster;
    if (!cluster) return;
    var nonNav = state.intakeEvents.filter(function (ev) { return !ev.navigational; });
    var gap = cluster.DEFAULT_GAP_SECONDS;
    state.intakeClusters = cluster.clusterIntakeEvents(nonNav, gap);
    state.trIntakeClusters = cluster.clusterTranscriptMarks(state.trIntakeMarks, gap);
  }

  function loadAll() {
    var sheetP = apiGet("../studio/api/sheet")
      .then(function (data) {
        if (data && data.config) clipgenApplyConfig(data.config);
        state.sheetData = data || null;
        if (data && data.metadataClusterScreenspace !== undefined) {
          state.metadataClusterScreenspace = data.metadataClusterScreenspace;
        }
        setStudyName();
      })
      .catch(function () { state.sheetData = null; });

    var baselineP = apiGet("../studio/api/sheet/baseline")
      .then(function (data) {
        state.convergenceBaselines = (data && data.baselines) || {};
      })
      .catch(function () { state.convergenceBaselines = {}; });

    var eventsP = apiGet("../screenspace/api/events?excluded=false")
      .then(function (data) {
        state.intakeEvents = (data && data.events) || [];
      })
      .catch(function () { state.intakeEvents = []; });

    var marksP = apiGet("../transcripts/api/marks")
      .then(function (data) {
        var marks = (data && data.marks) || [];
        state.trIntakeMarks = marks.filter(function (m) { return m.valid; });
      })
      .catch(function () { state.trIntakeMarks = []; });

    // Cuts are one flat array carrying participants, so one fetch covers every lane.
    var composerP = apiGet("../composer/api/manifest")
      .then(function (data) {
        state.composerCuts = (data && data.manifest && data.manifest.cuts) || [];
      })
      .catch(function () { state.composerCuts = []; });

    return Promise.all([sheetP, baselineP, eventsP, marksP, composerP]).then(function () {
      buildClusters();
      state.remoteStale = false;
      state.dataVersion++;
      return state;
    });
  }

  function ensureData() {
    if (!_dataPromise) _dataPromise = loadAll();
    return _dataPromise;
  }

  // Drop the memo and refetch; satellites re-render from their activate paths.
  function refreshData() {
    _dataPromise = null;
    return ensureData();
  }

  OV.expandCellToSegments = _xref.expandCellToSegments;
  OV.ensureData = ensureData;
  OV.refreshData = refreshData;

  // Someone else changed the data these tabs read: flag Refresh, never refetch unasked.
  if (window.ClipgenCollab) {
    window.ClipgenCollab.onTopic(
      ["marks", "screenspace.events", "composer", "clips", "sheet", "transcripts", "convergence"],
      function () {
        state.remoteStale = true;
        setRefreshStale(true);
      }
    );
    window.ClipgenCollab.onTopic(["investigations"], function () {
      if (OV.investigateReload) OV.investigateReload();
    });
  }

  // Staleness paint: tabs report a stale dataVersion, the hub's single Refresh button shows it.
  function setRefreshStale(stale) {
    var btn = qs("#ovRefresh");
    if (!btn) return;
    btn.classList.toggle("is-stale", stale);
    btn.title = stale
      ? "New upstream data available — click to refresh"
      : "Re-fetch sheet, Screenspace, and transcript data";
  }

  // Per-tab staleness: snapshot dataVersion at render; flag Refresh once it moves.
  function createStalenessTracker(tabState) {
    function take() {
      tabState._snapshot = { version: state.dataVersion };
    }
    function check() {
      if (!tabState._snapshot || !tabState.active) return;
      setRefreshStale(state.remoteStale || tabState._snapshot.version !== state.dataVersion);
    }
    document.addEventListener("visibilitychange", function () {
      if (!document.hidden && tabState.active) check();
    });
    return { take: take, check: check };
  }
  OV.createStalenessTracker = createStalenessTracker;

  // ---- Tabs ----

  function setStudyName() {
    var elName = qs("#ovStudyName");
    if (!elName) return;
    var study = state.sheetData && state.sheetData.study;
    elName.textContent = study || "";
    var elMeta = qs("#ovStudyMeta");
    if (elMeta) {
      var count = state.sheetData && state.sheetData.participantCount;
      elMeta.textContent = count ? clipgenPluralUnit(count, "participant", "participants") : "";
    }
  }

  function initTabs() {
    var tabs = qsa(".preview-tab");
    for (var i = 0; i < tabs.length; i++) {
      tabs[i].addEventListener("click", function () {
        var target = this.dataset.tab;
        if (target === state.activeTab) return;
        state.activeTab = target;
        setStoredUIStateField("overview", "activeTab", target);
        var allTabs = qsa(".preview-tab");
        for (var j = 0; j < allTabs.length; j++) allTabs[j].classList.remove("active");
        this.classList.add("active");
        syncTab(true);
      });
    }
    restoreStoredTab();
    syncTab(false);
  }

  function restoreStoredTab() {
    // #tab=KEY deep links (command palette) beat the stored tab; the hash persists across reloads.
    var stored = clipgenHashTab() || getStoredUIState("overview").activeTab;
    if (!stored || stored === state.activeTab) return;
    var tabs = qsa(".preview-tab");
    for (var i = 0; i < tabs.length; i++) {
      if (tabs[i].dataset.tab === stored) {
        state.activeTab = stored;
        for (var k = 0; k < tabs.length; k++) tabs[k].classList.remove("active");
        tabs[i].classList.add("active");
        return;
      }
    }
  }

  var TAB_KEYS = ["convergence", "metadata", "reports", "investigate"];

  // Call a tab satellite's lifecycle hook (e.g. OV.reportsActivate) if the
  // satellite published it.
  function tabHook(tab, phase) {
    var fn = OV[tab + phase];
    if (fn) fn();
  }

  // Settings modal + palette hook. syncTab would close the open zone detail without rebuilding badges.
  function rerenderCrossRefs() {
    if (OV.convergenceRenderCrossRefs) OV.convergenceRenderCrossRefs();
  }
  window.clipgenRerenderCrossRefs = rerenderCrossRefs;

  function syncTab(animate) {
    var panels = {
      convergence: qs("#convergencePanel"),
      metadata: qs("#metadataPanel"),
      reports: qs("#reportsPanel"),
      investigate: qs("#investigatePanel"),
    };
    var key;
    for (key in panels) {
      if (panels[key]) panels[key].classList.add("hidden");
    }

    TAB_KEYS.forEach(function (tab) { tabHook(tab, "Deactivate"); });

    // Drop the outgoing tab's paint; the incoming one re-asserts from activate.
    setRefreshStale(false);

    var activePanel = panels[state.activeTab];
    if (activePanel) activePanel.classList.remove("hidden");
    tabHook(state.activeTab, "Activate");

    if (activePanel && animate) {
      activePanel.classList.add("tab-slide-enter");
      requestAnimationFrame(function () {
        requestAnimationFrame(function () {
          activePanel.classList.remove("tab-slide-enter");
        });
      });
    }
  }

  // Overview has no TopNav quick actions, so the palette gets tab switchers and refresh here.
  function initCommandPalette() {
    if (!window.ClipgenCommandPalette) return;
    window.ClipgenCommandPalette.setParticipants(function () {
      return (state.sheetData && state.sheetData.participants) || [];
    });
    var palette = window.ClipgenCommandPalette;
    function tabCommand(tabKey, title, icon) {
      return palette.selectorCommand("Overview", "overview:tab-" + tabKey, title, icon,
        "tab show switch", '.preview-tab[data-tab="' + tabKey + '"]');
    }
    window.ClipgenCommandPalette.register("overview", [
      tabCommand("metadata", "Show Metadata tab", "table-cells"),
      tabCommand("convergence", "Show Convergence tab", "arrows-pointing-in"),
      tabCommand("reports", "Show Reports tab", "document-text"),
      tabCommand("investigate", "Show Investigate tab", "magnifying-glass"),
      palette.buttonCommand("Overview", "overview:refresh", "Refresh Overview data", "arrow-path",
        "reload fetch update", "ovRefresh", "visible"),
      // The button only exists unhidden on Convergence once offsets are set.
      palette.buttonCommand("Overview", "overview:reset-offsets", "Reset convergence offsets",
        "arrow-uturn-left", "alignment convergence clear restore per-participant",
        "cvResetOffsetsBtn", "visible"),
    ]);
  }

  // ---- Boot ----

  document.addEventListener("DOMContentLoaded", function () {
    // Static [data-icon] elements need mask resolution; createBtn handles JS-built ones.
    applyIconMasksIn(document);
    // TopNav renders these buttons before this hub loads; wire them like the other surfaces.
    if (typeof initThemeToggle === "function") {
      initThemeToggle();
    }
    if (window.wireSettingsButton) {
      window.wireSettingsButton({
        onApply: function (applied, settings) {
          if (applyCrossRefSetting(applied, settings)) rerenderCrossRefs();
        },
      });
    }

    var refreshBtn = qs("#ovRefresh");
    if (refreshBtn) {
      refreshBtn.addEventListener("click", function () {
        if (refreshBtn.disabled) return;
        refreshBtn.disabled = true;
        // Spin the masked icon span — there is no inline <svg> to animate.
        var icon = refreshBtn.querySelector(".cg-btn-icon");
        if (icon) icon.style.animation = "spin 0.7s linear infinite";
        refreshData().then(function () {
          // Re-activate the current tab so it re-renders from fresh state.
          syncTab(false);
        }).catch(function () {
          // Never leave the button stuck disabled + spinning.
        }).then(function () {
          refreshBtn.disabled = false;
          if (icon) icon.style.animation = "";
        });
      });
    }

    window.addEventListener("resize", function () {
      tabHook(state.activeTab, "Resize");
    });

    ensureData();
    initTabs();
    initCommandPalette();
    initHotkeys();
  });

  // ---- Hotkeys ----

  function switchToTab(name) {
    var tabs = qsa(".preview-tab");
    for (var i = 0; i < tabs.length; i++) {
      if (tabs[i].dataset.tab === name) {
        tabs[i].click();
        return;
      }
    }
  }

  function initHotkeys() {
    window.ClipgenHotkeys.register([
      { id: "overview.tabConvergence", handler: function () { switchToTab("convergence"); } },
      { id: "overview.tabMetadata", handler: function () { switchToTab("metadata"); } },
      { id: "overview.tabReports", handler: function () { switchToTab("reports"); } },
      { id: "overview.tabInvestigate", handler: function () { switchToTab("investigate"); } },
      {
        id: "global.refresh",
        handler: function () {
          var btn = qs("#ovRefresh");
          if (btn) btn.click();
        },
      },
      {
        id: "global.search",
        when: function () { return state.activeTab === "metadata"; },
        handler: function () {
          var input = qs("#mdSearchInput");
          if (!input) return false;
          input.focus();
          input.select();
        },
      },
    ]);
  }
})();
