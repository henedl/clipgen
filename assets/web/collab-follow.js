/* clipgen follow mode — collab-follow.js
 *
 * Loaded after collab.js, only while collaboration is on. Following a person
 * keeps this browser on their page and participant and, on Transcripts, keeps
 * this video in step with theirs ("watch together").
 *
 * Start: click their avatar in the top bar, or Shift+F for the first person
 * listed. Stop: the banner's button, Escape, Shift+F again, or a click on a
 * top-bar page tab (going somewhere yourself ends it).
 *
 * The leader's id lives in sessionStorage, because a page change is a full
 * load. Playback follows `play` peer frames ({t, playing, rate}): this side
 * extrapolates where the leader is now and seeks only when it has drifted,
 * never by nudging the rate (pitch is not preserved on these players).
 *
 * Contracts: names come from other people, so textContent only.
 */

(function () {
  "use strict";

  var CC = window.ClipgenCollab;
  if (!CC) return;

  var STORE_KEY = "clipgen-collab-follow";
  var DRIFT_SECONDS = 0.6;
  var LEAD_SECONDS = 0.15;
  var SEEK_COOLDOWN_MS = 2000;

  // Pages whose player can be driven in whole-recording time.
  var MEDIA = {
    transcripts: {
      video: "#videoPlayer",
      now: function () { return window.ClipgenTranscripts.videoGlobalTime(); },
      seek: function (t) { window.ClipgenTranscripts.seekVideo(t); },
      play: function (onRefused) { window.ClipgenTranscripts.playVideo(onRefused); },
    },
  };
  var media = MEDIA[CC.page] || null;

  var leaderId = "";
  var banner = null;
  var bannerNote = null;
  var lastSeek = 0;

  try { leaderId = window.sessionStorage.getItem(STORE_KEY) || ""; } catch (_) {}

  function leader() {
    var people = CC.others();
    for (var i = 0; i < people.length; i++) {
      if (people[i].id === leaderId) return people[i];
    }
    return null;
  }

  // The leader's first visible tab that names a page.
  function leaderTab(user) {
    var tabs = user.tabs || [];
    var pick = null;
    for (var i = 0; i < tabs.length; i++) {
      if (!tabs[i].ctx) continue;
      if (!pick || (pick.away && !tabs[i].away)) pick = tabs[i];
    }
    return pick;
  }

  function remember() {
    try {
      if (leaderId) window.sessionStorage.setItem(STORE_KEY, leaderId);
      else window.sessionStorage.removeItem(STORE_KEY);
    } catch (_) {}
  }

  // ---- Banner ----

  function paintBanner() {
    var user = leaderId ? leader() : null;
    if (!leaderId) {
      if (banner) banner.classList.add("hidden");
      return;
    }
    if (!banner) {
      banner = document.createElement("div");
      banner.className = "collab-follow-banner";
      banner.setAttribute("role", "status");
      banner.appendChild(document.createElement("span")).className = "collab-follow-who";
      bannerNote = document.createElement("span");
      bannerNote.className = "collab-follow-note";
      banner.appendChild(bannerNote);
      var stop = document.createElement("button");
      stop.type = "button";
      stop.className = "btn btn-small";
      stop.textContent = "Stop";
      stop.addEventListener("click", unfollow);
      banner.appendChild(stop);
      document.body.appendChild(banner);
    }
    banner.classList.remove("hidden");
    banner.style.setProperty("--collab-hue", String(user ? user.hue : 250));
    banner.querySelector(".collab-follow-who").textContent = user
      ? "Following " + user.name
      : "Waiting for them to come back";
  }

  function note(text) {
    if (bannerNote) bannerNote.textContent = text || "";
  }

  // ---- Follow ----

  function follow(userId) {
    if (!userId || userId === CC.me().id) return;
    leaderId = userId;
    remember();
    paintBanner();
    mirrorPlace();
  }

  function unfollow() {
    if (!leaderId) return;
    leaderId = "";
    remember();
    note("");
    paintBanner();
  }

  // Go where the leader is: their page, then their participant.
  function mirrorPlace() {
    var user = leaderId ? leader() : null;
    var tab = user && leaderTab(user);
    if (!tab) { paintBanner(); return; }
    var mine = CC.context();
    var theirs = tab.ctx;
    // Presence comes from another browser: never navigate to a page it invents.
    if (!CC.isPage(theirs.page)) { paintBanner(); return; }
    var samePage = theirs.page === mine.page;
    if (samePage && (theirs.pid || "") === (mine.pid || "")) { paintBanner(); return; }
    // A participant they have not picked yet is no reason to leave mine.
    if (samePage && !theirs.pid) { paintBanner(); return; }
    var href = "/" + theirs.page + "/" + clipgenBuildHash({ participant: theirs.pid || "" });
    // Still booting: the page reads the hash once it picks, so a reload would loop.
    if (samePage && !mine.pid && CC.page !== "transcripts") {
      window.history.replaceState(null, "", href);
      paintBanner();
      return;
    }
    window.location.href = href;
    // Same page: only Transcripts reacts to a hash change on its own.
    if (samePage && CC.page !== "transcripts") window.location.reload();
  }

  // ---- Playback ----

  function onPeer(frame) {
    if (!leaderId || !media || !frame.play || frame.id !== leaderId) return;
    var video = document.querySelector(media.video);
    if (!video) return;
    var play = frame.play;
    var t = Number(play.t) || 0;
    var rate = Number(play.rate) || 1;
    if (video.playbackRate !== rate) video.playbackRate = rate;
    if (!play.playing) {
      if (!video.paused) video.pause();
      if (Math.abs(media.now() - t) > 0.3) media.seek(t);
      note("");
      return;
    }
    var now = Date.now();
    if (Math.abs(media.now() - t) > DRIFT_SECONDS && now - lastSeek > SEEK_COOLDOWN_MS) {
      lastSeek = now;
      media.seek(t + LEAD_SECONDS);
    }
    if (video.paused) {
      // A browser may refuse sound it was not asked for by a click.
      media.play(function () { note("Click the video to join playback"); });
    } else {
      note("");
    }
  }

  // ---- Wiring ----

  function firstOther() {
    var people = CC.others();
    return people.length ? people[0].id : "";
  }

  function toggle() {
    if (leaderId) { unfollow(); return true; }
    var target = firstOther();
    if (!target) { showToast("Nobody else is here"); return true; }
    follow(target);
    return true;
  }

  function start() {
    // The avatar is a link to their view; following goes there and stays.
    document.addEventListener("click", function (event) {
      var avatar = event.target.closest ? event.target.closest(".collab-avatars .collab-avatar[data-user]") : null;
      if (avatar) {
        event.preventDefault();
        if (leaderId === avatar.getAttribute("data-user")) unfollow();
        else follow(avatar.getAttribute("data-user"));
        return;
      }
      // Choosing a page yourself ends the follow.
      if (leaderId && event.target.closest && event.target.closest(".topnav-tab")) unfollow();
    }, true);
    CC.on("peer", onPeer);
    CC.onPresence(mirrorPlace);
    window.setTimeout(registerEscape, 0);
    paintBanner();
    if (leaderId) mirrorPlace();
  }

  if (window.ClipgenHotkeys) {
    window.ClipgenHotkeys.register([{ id: "collab.follow", handler: toggle }]);
  }

  // Registered after the page boots, so the page's own Escape cascade runs first.
  function registerEscape() {
    if (!window.ClipgenHotkeys) return;
    window.ClipgenHotkeys.registerEscape(function () {
      if (!leaderId) return false;
      unfollow();
      return true;
    });
  }

  window.ClipgenFollow = {
    follow: follow,
    unfollow: unfollow,
    following: function () { return leaderId; },
  };

  // Deferred scripts run while the document is "interactive", before the page's hub.
  if (document.readyState === "complete") start();
  else document.addEventListener("DOMContentLoaded", start);
})();
