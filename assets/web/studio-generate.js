/* clipgen Studio — artifact-generation satellite.
 *
 * Carved out of studio.js (the hub) following the hub+satellite convention
 * (see studio-scrubber/trim/intake). Owns the streaming api/generate +
 * api/generate-intake flow: the Generate button handler (onGenerate), its cancel
 * handler (onCancelGenerate), and the per-cell card index helper.
 *
 * Reaches hub-owned pieces through window.ClipgenStudio (STUDIO): the card-state
 * painters (setCardQueued/clearCardStatus/setCardResult) are shared with the
 * reel/build path and stay in the hub; setArtifactGenerating / showResult /
 * revealStatusOverlay / updateGenerateProgress / stampLog likewise; the
 * _generateEtaTracker + _studioEtaTicker objects are shared elapsed-time
 * infrastructure (also driven by job-status polling and the reel/build flows);
 * isIntakeSource is a hub helper. buildCellOverrides / apiPost / qs / apiPostNDJSON / setButtonProgress /
 * clipgenPluralUnit are ambient utils.js / primitives.js globals (scope chain).
 *
 * The hub keeps same-named onGenerate/onCancelGenerate delegators for the button
 * wiring. Loaded by studio.html after studio.js, before studio-intake.js.
 */

(function () {
  "use strict";

  var STUDIO = window.ClipgenStudio;
  var state = STUDIO.state;
  // primitives.js global, aliased as in the hub.
  var setButtonProgress = ClipgenPrimitives.setButtonProgress;
  // Published by the hub before this file loads.
  var setArtifactGenerating = STUDIO.setArtifactGenerating,
    showResult = STUDIO.showResult,
    revealStatusOverlay = STUDIO.revealStatusOverlay,
    setCardQueued = STUDIO.setCardQueued,
    clearCardStatus = STUDIO.clearCardStatus,
    setCardResult = STUDIO.setCardResult,
    updateGenerateProgress = STUDIO.updateGenerateProgress,
    stampLog = STUDIO.stampLog,
    isIntakeSource = STUDIO.isIntakeSource,
    readTitlecardControls = STUDIO.readTitlecardControls,
    _generateEtaTracker = STUDIO._generateEtaTracker,
    _studioEtaTicker = STUDIO._studioEtaTicker;

  // Result lines echo the sheet header's casing; every cell-ref map keys on this.
  function generateCellKey(ref) {
    return String(ref).toLowerCase();
  }

  function cardSegIdx(card) {
    return parseInt(card.getAttribute("data-seg-idx"), 10);
  }

  function buildGenerateCardIndex(listEl) {
    var map = {};
    var cards = listEl.querySelectorAll(".queue-card");
    for (var i = 0; i < cards.length; i++) {
      var card = cards[i];
      var participant = card.getAttribute("data-participant");
      var row = card.getAttribute("data-row");
      if (!participant || row == null) continue;
      var key = generateCellKey(participant + "." + row);
      if (!map[key]) map[key] = [];
      map[key].push(card);
    }
    return map;
  }

  // A 4xx/5xx (e.g. 409 while a build runs) carries its JSON error in bodyText.
  function requestFailReason(err) {
    if (err && err.status >= 400) {
      try {
        var body = JSON.parse(err.bodyText);
        if (body && body.error) return body.error;
      } catch (_) {}
      return err.bodyText || ("HTTP " + err.status);
    }
    return "Request failed: " + err;
  }

  function isGenerateFetchAborted(err) {
    if (state.generateCancelledByUser) return true;
    return !!(err && err.name === "AbortError");
  }

  // Sheet and intake halves; each card list stays parallel to its item list.
  function partitionQueue(items, cards) {
    var out = { sheetItems: [], sheetCards: [], intakeItems: [], intakeCards: [] };
    for (var i = 0; i < items.length; i++) {
      if (isIntakeSource(items[i].source)) {
        out.intakeItems.push(items[i]);
        out.intakeCards.push(cards[i]);
      } else {
        out.sheetItems.push(items[i]);
        out.sheetCards.push(cards[i]);
      }
    }
    return out;
  }

  function clearQueuedCards(cardEls) {
    for (var i = 0; i < cardEls.length; i++) {
      var card = cardEls[i];
      if (card && card.classList.contains("queue-card-queued")) clearCardStatus(card);
    }
  }

  // Returns {msg, err} for showResult; appends up to 3 distinct fail reasons.
  function buildGenerateSummary(cancelled, totalSuccess, totalFail, failReasons, notices) {
    var msg;
    var err = null;
    if (cancelled) {
      msg = totalSuccess > 0
        ? "Cancelled after " + clipgenPluralUnit(totalSuccess, "artifact", "artifacts")
        : null;
      err = totalSuccess > 0 ? null : "Generation cancelled";
    } else if (totalSuccess === 0 && totalFail === 0) {
      // No per-item results at all is an error, not "Generated 0 artifacts".
      msg = null;
      err = "No artifacts were generated";
    } else {
      msg = "Generated " + clipgenPluralUnit(totalSuccess, "artifact", "artifacts");
      if (totalFail > 0) msg += ", " + totalFail + " failed";
      if (totalSuccess === 0 && totalFail > 0) {
        msg = null;
        err = "All generations failed";
      }
    }
    // Each card title holds the full reason.
    if (totalFail > 0 && failReasons.length) {
      var seenReason = {};
      var uniqReasons = [];
      for (var fr = 0; fr < failReasons.length; fr++) {
        var rsn = failReasons[fr];
        if (!rsn || seenReason[rsn]) continue;
        seenReason[rsn] = true;
        uniqReasons.push(rsn);
        if (uniqReasons.length >= 3) break;
      }
      if (uniqReasons.length) {
        var suffix = " (" + uniqReasons.join("; ") + ")";
        if (err) err += suffix;
        else if (msg) msg += suffix;
      }
    }
    // Transcript text the server left out; both halves may say the same.
    notices.forEach(function (note, i) {
      if (msg && notices.indexOf(note) === i) msg += (i ? " " : ". ") + note;
    });
    return { msg: msg, err: err };
  }

  function onGenerate() {
    if (state.artifactGenerating || state.artifactQueue.length === 0) return;
    state.generateCancelledByUser = false;
    setArtifactGenerating(true);
    qs("#cancelGenerateBtn").classList.remove("hidden");
    _generateEtaTracker.reset();
    _generateEtaTracker.start();
    _studioEtaTicker.ensure();

    // onCancelGenerate aborts these; the server cancel endpoints kill ffmpeg.
    var sheetAbort = new AbortController();
    var intakeAbort = new AbortController();
    state.activeGenerateAborts = [sheetAbort, intakeAbort];

    var format = qs("#artifactFormat").value;
    var list = qs("#artifactsList");
    var items = state.artifactQueue.slice();

    // Capture cards before async work; a mid-request re-render must not move markers.
    var allCards = list.querySelectorAll(".queue-card");
    for (var i = 0; i < allCards.length; i++) {
      setCardQueued(allCards[i]);
    }

    var split = partitionQueue(items, allCards);
    var sheetItems = split.sheetItems;
    var sheetCardEls = split.sheetCards;
    var intakeItems = split.intakeItems;
    var intakeCardEls = split.intakeCards;

    var totalSuccess = 0;
    var totalFail = 0;
    var allArtifacts = [];
    var failReasons = [];
    var cancelled = false;
    var notices = [];
    var pending = (sheetItems.length > 0 ? 1 : 0) + (intakeItems.length > 0 ? 1 : 0);
    // Counts are artifacts (one per card), never cells; a cell can hold several pairs.
    var sheetArtifactTotal = sheetItems.length;
    var sheetArtifactsDone = 0;
    var intakeDone = 0;
    var intakeTotal = intakeItems.length;
    var generateCardIndex = null;
    updateGenerateProgress(0, sheetArtifactTotal + intakeTotal);

    // One readout for both branches; /api/job-status reattaches to the same unit.
    function updateGenerateButtonProgress() {
      var total = sheetArtifactTotal + intakeTotal;
      if (total <= 0) return;
      var done = sheetArtifactsDone + intakeDone;
      setButtonProgress("generateBtn", done / total);
      updateGenerateProgress(done, total);
    }

    function finishBranch() {
      if (--pending > 0) return;
      setButtonProgress("generateBtn", null);
      setArtifactGenerating(false);
      _generateEtaTracker.reset();
      // After setArtifactGenerating(false), or _paintGenerateProgress keeps the readout up.
      updateGenerateProgress(0, 0);
      qs("#cancelGenerateBtn").classList.add("hidden");
      var summary = buildGenerateSummary(cancelled, totalSuccess, totalFail, failReasons, notices);
      showResult(summary.msg, summary.err);
      revealStatusOverlay();
    }

    // Abort clears queued cards; any other error fails every card in the branch.
    function failBranch(cardEls, err) {
      if (isGenerateFetchAborted(err)) {
        cancelled = true;
        clearQueuedCards(cardEls);
      } else {
        var reason = requestFailReason(err);
        for (var j = 0; j < cardEls.length; j++) {
          if (cardEls[j]) setCardResult(cardEls[j], false, reason);
        }
        failReasons.push(reason);
        totalFail += cardEls.length;
      }
      finishBranch();
    }

    // Handle spreadsheet items via streaming api/generate
    if (sheetItems.length > 0) {
      // One ref per cell; cardsPerCell lets a result line advance by its card count.
      var cellsSeen = {};
      var cells = [];
      var cardsPerCell = {};
      for (var si = 0; si < sheetItems.length; si++) {
        // POST the ref as written; tally on the folded key.
        var ref = sheetItems[si].participant + "." + sheetItems[si].row;
        var ck = generateCellKey(ref);
        if (!cellsSeen[ck]) { cellsSeen[ck] = true; cells.push(ref); }
        cardsPerCell[ck] = (cardsPerCell[ck] || 0) + 1;
      }
      var cellCounted = {};
      generateCardIndex = buildGenerateCardIndex(list);

      function handleLine(line) {
        var data;
        try { data = JSON.parse(line); } catch (_) { return; }
        if (!data) return;
        if (data.cancelled) {
          cancelled = true;
          clearQueuedCards(list.querySelectorAll(".queue-card-queued"));
          return;
        }
        if (data.notice) notices.push(data.notice);
        if (!data.cell) return;
        // One advance per cell; a result line and "No clip found" may both arrive.
        var cellKey = generateCellKey(data.cell);
        if (!cellCounted[cellKey]) {
          cellCounted[cellKey] = true;
          sheetArtifactsDone += cardsPerCell[cellKey] || 1;
          updateGenerateButtonProgress();
        }
        var cards = generateCardIndex[cellKey] || [];
        if (data.generated > 0 && data.artifacts) {
          totalSuccess += data.generated;
          allArtifacts = allArtifacts.concat(data.artifacts);
          for (var gi = 0; gi < data.artifacts.length; gi++) {
            state.generatedArtifacts.push(stampLog(data.artifacts[gi]));
          }
        } else if (data.ok) {
          totalSuccess += (data.generated || 1);
        }
        // The server omits `error` when a clean run simply produced nothing.
        var reason = data.error || (data.generated > 0 ? "Segment not generated" : "No artifact produced");
        var failedCards = 0;
        // An override list is compacted, so its flags follow card rank.
        var ranked = overriddenCells[cellKey]
          ? cards.slice().sort(function (x, y) { return cardSegIdx(x) - cardSegIdx(y); })
          : null;
        for (var ci = 0; ci < cards.length; ci++) {
          // Per-segment flags when present; a partial cell must not go all green.
          var segOk = data.segments
            ? !!data.segments[ranked ? ranked.indexOf(cards[ci]) : cardSegIdx(cards[ci])]
            : !!data.ok;
          setCardResult(cards[ci], segOk, segOk ? undefined : reason);
          if (!segOk) failedCards++;
        }
        if (!data.ok) {
          failReasons.push(reason);
          totalFail += failedCards || 1;
        }
      }

      var genBody = { cells: cells, format: format };
      var genOverrides = buildCellOverrides(sheetItems);
      if (Object.keys(genOverrides).length > 0) genBody.overrides = genOverrides;
      var overriddenCells = {};
      Object.keys(genOverrides).forEach(function (key) {
        overriddenCells[generateCellKey(key)] = true;
      });
      if (format === "clip") Object.assign(genBody, readTitlecardControls());

      apiPostNDJSON("api/generate", genBody, {
        signal: sheetAbort.signal,
        onLine: handleLine,
      })
        .then(finishBranch)
        .catch(function (err) { failBranch(sheetCardEls, err); });
    }

    // Handle intake items via api/generate-intake
    if (intakeItems.length > 0) {
      var intakePayload = intakeItems.map(function (itm) {
        return {
          participant: itm.participant,
          start: itm.start,
          end: itm.end,
          event_type: itm.event_type || itm.desc || "",
          event_ids: itm.event_ids || [],
          source: itm.source || "screenspace",
          mark_ids: itm.mark_ids || [],
          text: itm.text || "",
          label: itm.label || "",
          // MindNode notes name their own study and question branch.
          category: itm.category || "",
          study: itm.study || "",
          annotations: itm.annotations || [],
        };
      });

      function handleIntakeLine(line) {
        var data;
        try { data = JSON.parse(line); } catch (_) { return; }
        if (!data) return;
        if (data.cancelled) {
          cancelled = true;
          // Cancel short-circuits the server; clear cards still marked queued.
          clearQueuedCards(intakeCardEls);
          return;
        }
        if (data.notice) notices.push(data.notice);
        if (typeof data.index !== "number") return;
        var card = intakeCardEls[data.index];
        if (data.ok) {
          totalSuccess++;
          if (data.artifact) {
            allArtifacts.push(data.artifact);
            state.generatedArtifacts.push(stampLog(data.artifact));
          }
          if (card) setCardResult(card, true);
        } else {
          var reason = data.error || "Generation failed";
          totalFail++;
          failReasons.push(reason);
          if (card) setCardResult(card, false, reason);
        }
        intakeDone++;
        updateGenerateButtonProgress();
      }

      apiPostNDJSON(
        "api/generate-intake",
        { items: intakePayload, format: format },
        { signal: intakeAbort.signal, onLine: handleIntakeLine }
      )
        .then(finishBranch)
        .catch(function (err) { failBranch(intakeCardEls, err); });
    }
  }

  function onCancelGenerate() {
    state.generateCancelledByUser = true;
    qs("#cancelGenerateBtn").classList.add("hidden");
    var aborts = state.activeGenerateAborts || [];
    for (var i = 0; i < aborts.length; i++) {
      try { aborts[i].abort(); } catch (_) {}
    }
    state.activeGenerateAborts = [];
    apiPost("api/generate/cancel").catch(function () {});
    apiPost("api/generate-intake/cancel").catch(function () {});
  }

  STUDIO.onGenerate = onGenerate;
  STUDIO.onCancelGenerate = onCancelGenerate;
  // studio-reel.js (loads later) shares the HTTP-error reason.
  STUDIO.requestFailReason = requestFailReason;
})();
