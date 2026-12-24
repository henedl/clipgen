# Collaboration (multiplayer) for hosted clipgen

## Context

A corporate user wants clipgen hosted on one machine with several researchers connected by
browser over LAN/VPN. Today the server binds `127.0.0.1` only, has no user identity, holds one
study per process, and pushes live updates only for Screenspace tasks and Workflows runs.
Each blueprint rewrites its whole `clipgen.json` section from memory, and several routes
accept whole documents (last write wins).

Outcome: an off-by-default collaboration layer with presence, live sync, ghosts and cursors,
comments, attribution, job ownership, an activity feed, follow mode and conflict protection.
Solo users see no trace of it: no scripts, requests, prompts or DOM.

## Decisions (maintainer, 2026-12-16)

| Topic | Choice |
|---|---|
| Identity | Name + colour only, chosen in the browser. No passwords, accounts or roles. |
| Switch | `COLLAB_ENABLED`, off by default, own Settings → Collaboration page. |
| Transport | WebSocket, served by the in-tree `source/websocket_server.py` (replaced `simple-websocket` + `wsproto`). |
| Ghosts | Semantic ghosts and mouse cursors, with anchor-relative mapping. |
| Study | One shared study. Anyone switches after a confirm naming connected users. |
| Folders | Remote users open paths inside host-set shared folders only. |
| Redaction | Author fields survive permanent redaction; bodies and quotes do not. |
| Extras | Attribution + job ownership, activity + @mentions, follow + synced playback, conflict protection. |
| Delivery | One commit per phase on one branch; a single PR at the end. |

Left out: co-editing one text field, a study per user, lifting one-mark-per-segment,
report agent reading comments, autolinks.

This file replaces the earlier plan from PR #229 (Studio-first, written before Overview,
Composer and the agent seat existed). Update the status table as each phase lands.

## Status

| # | Phase | Status |
|---|---|---|
| 1 | Switch and hosting | Done |
| 2 | Shared web helpers | Done |
| 3 | Channel and presence | Done |
| 4 | Live sync | Done |
| 5 | Study switch | Done |
| 6 | Ownership and attribution | Done |
| 7 | Conflict protection | Done |
| 8 | Comments store | Done |
| 9 | Comments UI | Done |
| 10 | Activity feed | Done |
| 11 | Ghosts | Done |
| 12 | Cursors | Done |
| 13 | Follow mode | Done |
| 14 | Collaborators toggle (ghosts + comments, hover bubbles) | Done |
| 15 | Comment kinds, kind table, deep links by comment | Done |
| 16 | Comment cursor (Shift+M, button beside "?") | Done |
| 17 | Screenspace comment surfaces (timeline, frame, results, heatmaps) | Done |
| 18 | Studio comment surfaces (queue cards by clip, stashes) | Done |

### Follow-up (phases 14–18, 2026-12-17)

Maintainer asks after the first build: one Collaborators toggle for ghosts and comments
with hover bubbles per layer; comments on Screenspace results, heatmaps, timeline times
and frame points, and on Studio queue cards and stashes; a comment cursor (`Shift+M`, a
button before "?") that opens the clicked item's thread. Decisions: `Shift+M` arms the
cursor (the old "comment on the focused item" is gone; line and scan chips stay); a Studio
card's thread belongs to its clip, so the Artifact and Reel queues share it; the cursor is
one-shot.

```
target screenspace-result:  {kind, id:"<task>#<index>", task, participant, name, start}
target screenspace-heatmap: {kind, id:"<task>:<view>", task, view, participant, name}
target screenspace-moment:  {kind, id:"mo_xxxxxxxx", participant, start, x?, y?}
target studio-clip:         {kind, id:"sheet:<row>:<pid>:<seg>"|"<source>:<id>", participant, start, end, quote}
target studio-stash:        {kind, id:"stash_…"|"astash_…", list, name}
target composer-cut:        {kind, id:"cut_…", participant, start, end, quote}
target composer-moment:     {kind, id:"mo_xxxxxxxx", participant, start, x?, y?}
target workflow-node:       {kind, id:"<bp>:<node>", blueprint, name}
```

Results and heatmaps turn orphan with their scan, stashes, cuts and nodes when deleted;
moments and clips never do. Export gains `x` / `y` columns. Every page with targets
(all but Overview) shows the same comment bar before "?": All comments, then the cursor.
A Studio queue card for a Composer cut keeps its own `studio-clip` thread.

### Changed while building

- Start overlay join (2026-12-19): the Open tab opens with a This computer / Remote host
  picker. Connect has the local server GET the host's `/api/collab/info` (the pages send
  no CORS headers), saves the host in `start.json` `remote_hosts` on success, then opens the
  share URL: in place in a browser tab, in the default browser from the desktop window (a
  remote page gets no desktop chrome). Hidden for guests. Not built: switching hosts as a
  guest, a version check against the host.

- After review: the writer merges a sender's queued `peer` frames instead of keeping the
  newest, so a pause is never lost behind a cursor move. A performance pass followed:
  `focus` / `editing` changes go only to the sender's room; the comment read path fetches a
  participant's lines once (`transcripts_server.comment_segments`) and the feed scrubs only
  the rows it shows; comment counts come from one client index; ghost playheads tick every
  250 ms on a timer; the cursor sender skips its hit test with nobody in the room and the
  receiver places all cursors in one frame, reads before writes; job starts that change no
  shown data (`embed-subtitles`, `normalize-audio`, `transcribe/warmup`) bump no topic.

- Phase 7 (built last): `base_rev` guards the Workflows blueprint save and Screenspace
  notes. The summary save has no revision check: it is a rare, explicit Save, and the
  route already refuses while redaction applies. Convergence offsets kept their route and
  gained a `participants` list (merge only what this client touched) instead of a new
  per-participant route. A viewport-only blueprint save never conflicts. The conflict
  banner is `ClipgenCollab.conflict`, used by Workflows; notes use a toast.

- Phase 13: the avatar click follows (it was a plain link to the person's view); there is
  no avatar menu. Follow mirrors page and participant on every presence change and, on
  Transcripts only, playback from the `play` peer frames the ghosts module already sends.
  Not built: tab and scroll mirroring (`view` frames), playback sync on Screenspace and
  Composer (no media adapter there yet), a muted retry after a refused `play()` (the banner
  asks for a click instead), and ending the follow on a manual seek or pause. Headless
  Chromium cannot play the fixture's H.264, so the two-browser test covers the page and
  participant follow, and playback sync is untested in a browser.

- Phase 10: the feed is one route merging stored comments, an in-memory ring
  (`collab.add_activity`: finished or failed scans, ready transcripts, study switches) and
  agent calls. The button is a bell before the Start button, built in `collab-feed.js`;
  `topnav.js` only gained the gate that leaves its agent chip out, no `addIconButton` API.
  Mentions have no autocomplete menu: writing `@Name` is matched against known users when
  the comment is sent. Agents do not appear in the avatar stack. Agent rows have no deep
  link (a tool call names no record).

- Phase 6: no signature changes. Creation sites call `collab.author_fields()` themselves
  (the actor is thread-local), and only agents pass `created_by` in, so the #886 skip
  rules needed no prefix check. Stamped: marks, line corrections, Screenspace tasks,
  regions and pins, Composer cuts and annotations. Not stamped: clips and reels (their
  generators run after the request context is gone; the author would have to be captured
  at route entry and threaded through the pipeline). Ownership: a scan someone else queued
  needs `force=1` to cancel or dismiss (second click on the card), and a busy Studio slot
  names its starter in the refusal text. Not built: a jobs list in the channel, owners on
  transcription, export, Workflows and remux jobs, a Mine filter, and export columns.
  `agentBadge` kept its name and gained an `author` argument instead of becoming
  `makerBadge`, so the #886 call sites and tests stand.

- Phase 12: anchors are a fixed ladder in `collab-cursors.js` (word, line, an item found by
  one attribute, `<video>` picture, the Workflows world, nearest `id`), not page-registered
  surfaces. A cursor whose anchor is scrolled out pins to the edge of its scroll container
  as a name chip; one whose anchor is missing hides (no chip on a tab or pane header).
  Timelines have no time mapper: the Transcripts timeline is linear, so the `id` fraction is
  right there, and on the zooming Screenspace and Composer timelines it is approximate.
  Sends are throttled to one per 50 ms and tweened with a linear transition; the server
  already keeps only each sender's newest frame. The two-browser test moves a pointer over
  a line at 1440 px and finds the cursor inside the same line at 1024 px.

- Phase 11: one satellite, `collab-ghosts.js`, with a per-page table of selectors instead of
  a `CC.registerAnchors` API; hubs gained two exports (`TS.videoGlobalTime`,
  `TS.videoDisplayDuration`) and Composer cut rows a `data-cut-id`. Focus is polled every
  400 ms from the page's own selection class, so no hub calls `setFocus`. Built: focus and
  editing tags (Transcripts, Screenspace, Composer, Workflows), pill dots, ghost playheads
  on the Transcripts timeline, the toggle and `Q`. Not built: live region rectangles while
  someone draws in Screenspace (a saved region still arrives through the topic), ghost
  playheads on the Screenspace and Composer timelines (they zoom; each needs a time-to-x
  export), and Studio cell focus. The toggle is a `.topnav-icon-btn` beside the theme
  button, without a shared `.topnav-round-btn` class or a `ClipgenTopNav.addIconButton`
  API: nothing else needed either yet.

- Phase 9: no page markup or hub code changed. `collab-comments.js` adds the count buttons
  by selector and re-applies them from a childList observer, so there is no
  `transcripts-comments.js` satellite. The planned Comments tab in the analysis panel became
  a page-level "all comments" button beside Corrections (Transcripts) and in the queue
  header (Screenspace), opening a list in the same popover with a Show resolved toggle; a
  tab would have touched `PANEL_TABS`, the tab-restore logic and their tests for the same
  list. Bodies render as plain text (`pre-wrap`), not Markdown. Timeline dots are not
  built. `clipgenTimeAgo` moved into `utils.js` here (its first shared caller) and replaced
  the Start overlay's private copy. `collab.comment` (`Shift+M`) is the first key in the
  new `collab` hotkey section. Orphaned line threads show in the list, marked "moved", and
  not on any line.

- Order: comments (8, 9) and ghosts (11, 12) were built before ownership (6) and conflict
  protection (7), since they are the requested core.
- Phase 8: the client names only `{kind, id, participant}`; the server fills the line's
  span, quote and `transcribed_at`, or the task's participant and name, through lookups
  (`transcripts_server.segment_for_comment`, `screenspace_server.task_for_comment`), so an
  anchor cannot be forged. A reply reopens a resolved thread. `orphan` is computed at read
  time for both kinds. Comments carry `created_by: "user:<id>"` + `author`; the shared
  `collab.author_fields()` helper waits for phase 6, its first caller.
  `data_export.build_comments` reads the transcripts section itself for placeholders. Not
  built: a known-users file (mentions keep any well-formed user id until phase 10).

- Phase 5: the confirm is two clicks in the Start overlay (an inline warning naming who is
  here, then the same button), not a dialog: the overlay is already a blocking modal and a
  second one would drop its focus trap. `/api/dirs` asks for the confirm only when a folder
  really moves. `study` frames carry `by` and `origin_tab`; the switching tab reloads
  through the overlay as before. The guest folder menu is a small `.cg-menu` in
  `start-overlay.js`. Host-only controls outside Settings (persist toggles, update tab) are
  still visible to guests and answer 403.

- Phase 4: request writes announce their topic from one `after_request` hook and a path
  table (`collab.TOPIC_RULES`), not a `bump` at each of the ~50 persist call sites; only
  work that outlives its response bumps by hand. Topics are study-wide, with no
  per-participant suffix: a refetch is cheap and the client coalesces. Added
  `transcripts.tasks`, `studio.jobs` and `workflows.runs` so another browser starts its job
  poller; there is no `jobs` list in the channel yet (phase 6). Transcripts reloads the
  transcript for a `marks` change (the path #886 already used) instead of a new
  `refreshMarks()`. A parked refresh retries every second, so pages need no `settle()` call;
  it exists for an immediate replay. Workflows skips a remote graph equal to its own, so
  another person's pan does not reset undo; the viewport split is still phase 7.
  `tests/ui/test_ui_collab.py` runs two browser contexts and proves a mark travels.

- Phase 3: the WebSocket spike passed. `simple-websocket` takes the socket through the boot
  dispatcher and `QuietWSGIRequestHandler`; the rule needs `websocket=True`, or Werkzeug
  answers an upgrade request with 400 before any hook runs. Tested in-process with real
  clients (`tests/test_collab_server.py`); the frozen bundle and WKWebView are untested.
  Presence changes send the whole `users` list (small, and simpler than deltas), not
  `presence` / `leave` frames. `state` carries no `jobs` or `study_seq` yet (phases 5 and 6).
  Everyone is asked for a name once, the host included. Avatars link to the person's view;
  the Follow menu comes in phase 13 and pill dots in phase 11. `collab.css` is linked from
  the head only while on. The tab id lives in sessionStorage, so it survives navigation
  and the server carries the tab's context over a reconnect.

- Phase 2: `clipgenParseHash` / `clipgenBuildHash` carry participant, `tab`, `seg`, `task`,
  `c` and `t`; `clipgenHashParticipant` and `clipgenHashTab` now read through the parser, so
  the two forms combine. Only Transcripts listens for `hashchange` and consumes `t` so far
  (`state.pendingSeek`); `seg`, `task` and `c` get consumers in phase 9. `clipgenTimeAgo`
  moved to phase 10, its first caller. The settings modal keeps a `_sent` snapshot and sends
  only keys that differ from it.

- Phase 1: the switch helper is `collab.active()` (no `utils.collab_on()`); `collab.shared()`
  says whether the socket is bound beyond loopback. The saved switch is read early only to
  pick `config.BIND_HOST`; `COLLAB_ENABLED` itself still loads with the other settings, so
  the defaults snapshot needs no special case. A busy default port keeps today's fallback to
  a free port, and Settings shows the real address; there is no fallback to solo. Host-only
  routes are one regex in `server._gate_remote` (a `before_request` hook), not a decorator
  per route. A remote browser may also name the open study's own input and output folders,
  not only shared ones. `SERVER_PORT` is not a setting: `--port` covers it. The settings
  group is `Sharing` on the `Collaboration` page; the modal leaves that group out of
  ordinary saves, as it does the AI group. `GET /api/collab/info` backs the page. The index
  cache holds one entry per page and variant, so host and guest pages both stay cached.
  `_COLLAB_SCRIPTS` is empty until phase 3 adds `collab.js`. Not done here: the guest
  folder picker (phase 5) and hiding host-only controls outside Settings.

## Built on the agent seat (PR #886)

Line anchors below predate #886 (`server.py`, `transcripts_server.py` and
`screenspace_server.py` moved by 100-300 lines), so re-grep each one.

| #886 | Use here |
|---|---|
| `--serve` (headless) and `--port` (fails if busy); `start_combined_server(open_browser=, port=)` | Add `--host` only. Hosted launch: `--serve --host 0.0.0.0`. `--serve` also forces agent access on; `/agent/` stays token-guarded. |
| `AGENT_ACCESS_ENABLED` + `AGENT_ACCESS_FORCED`, `utils.agent_access_on()`, setting type `agent_switch`, group excluded from reset, flag written by `_ai_switch_head`, `agent_server.sync_access()` after settings load | Copy the shape: `COLLAB_ENABLED` + `COLLAB_FORCED` (set by `--host`, never saved), `utils.collab_on()`, type `collab_switch`, group `Collaboration` excluded from reset. |
| Server record `<config_dir>/servers/<port>.json`, `agent_client.find_server` | Add `host` to the record so `--agent`, `--mcp` and the marks client reach a server bound to one interface. Drops the planned `utils.local_server_url()`. |
| `created_by: "agent:<name>"` on tasks, events, regions, marks, clips, analyses, investigations; `agentBadge()`; seams `enqueue_task`, `save_region`, `add_marks`, `upsert_marks`, `cut_intake_items` take `created_by` | One ownership field for everyone: people get `created_by: "user:<id>"` plus a display `author`. See the audit below. |
| Activity ring in `agent_tools` (`recent_activity(since)`), `GET /api/agent/status`, top-bar agent chip polling every 2 s, `clipgen:agent-write` event; Screenspace `loadRegions()` / `loadTasks()`; Transcripts reloads marks and analyses | Reuse the refresh functions. With collab on, agent writes bump topics and the collab feed replaces the agent chip (one Activity button for people and agents). With collab off, #886 behaves as today. |
| `investigations` section, Overview Investigate tab (`overview-investigate.js`, `/overview/api/investigations`), one run at a time | New topic `investigations`; the run joins the jobs list with its owner. |
| "No time deep link" (open item in `plans/AGENT-SEAT-PLAN.md`) | The hash grammar gains `t=<seconds>`; Investigate evidence chips use it. |
| `tests/ui/_ui_fixtures.py` builders, `tests/test_agent_e2e.py` (`--serve` subprocess), `tests/test_boot_dispatcher.py` | Reuse for the WebSocket round-trip and two-browser tests. |

`created_by` audit (phase 6): `save_region` (`screenspace_server.py:~1647`) and `upsert_marks`
(`transcripts.py:~1369`) treat any non-empty `created_by` as "an agent that must not overwrite
others". Key those rules on the `agent:` prefix so a person's write stays last-write-wins.
`agentBadge` already ignores non-agent values.

## Architecture

### Modules

| File | Role |
|---|---|
| `source/collab.py` | Flask-free state, import layer 1 (imports `config` only): `active()`, `start()`, `stop()`, users, presence, topic versions, `bump(topic)`, thread-local `set_actor()`/`actor()`, `author_fields()`, job registry, activity ring (`deque(maxlen=200)`), `set_notifier()`. One leaf lock; never call out while holding it. `bump` returns at once when off. |
| `source/collab_server.py` | Blueprint at `/collab/` (API only), layer 7: WebSocket endpoint, comments and activity routes, shared-folder listing, info route. All 404 while off. |
| `source/collab_comments.py` | Flask-free comments store, so `data_export` can import it. |
| `source/server_utils.py` | `current_user()`, `is_local_request()` (true without a request context), `require_local`, `owner_refusal(owner)`, `_collab_head()`, body marker expansion. |
| `assets/web/collab.js` | Hub `window.ClipgenCollab` (CC): identity, socket with backoff, presence store, topic bus, avatar stack, notices, confirm and conflict UI. |
| `assets/web/collab-ghosts.js`, `collab-cursors.js`, `collab-follow.js`, `collab-comments.js`, `collab-feed.js`, `collab.css`, `collab-comments.css` | Satellites; wiring-test group `"collab": "collab*.js"`. |

Add every new Python module to `pyproject.toml` `py-modules`, `tests/test_import_layering.py`
and the `agents/ARCHITECTURE.md` table.

### Switch and hosting

- `COLLAB_ENABLED` is the only user-facing concept. Bind host: `--host` if given, else all
  interfaces when the switch is on, else loopback. A non-loopback `--host` turns sharing on
  for that run.
- The socket binds before settings load, so read the saved switch early in
  `cli._apply_share_settings(args)` beside `cli._apply_ai_switches`. Give it the
  `AI_SWITCH_DEFAULTS` treatment and exclude its group from settings reset, as #886 did for
  `Agents`. `--host` sets `COLLAB_FORCED` for the run and never writes the setting.
- Turning on needs a restart (Settings shows "Restart to share"). Turning off is immediate:
  `collab.stop()` plus a `before_request` refusal of non-loopback clients.
- `--port` already fails loudly when taken. A saved switch in the argument-less desktop app
  whose port is busy falls back to solo loopback with a startup notice.
- Thread the bind host through `serve_combined_app` (pinned at 180 lines by
  `tests/test_function_length.py`, so extract the bind step), `_port_available(host, port)`
  and the printed LAN URL. The server record gains `host`.
- Scripts load only when on: each of the six app pages carries
  `<!-- CLIPGEN_COLLAB_HERE -->` after `command-palette.js`, before shared modules and the
  hub; `render_index_html` (`server_utils.py:~791`) expands it and writes `html[data-collab]`.
  Collab state and the loopback/remote variant join the index cache key. Hubs guard with
  `var CC = window.ClipgenCollab || null`.
- Desktop chrome is baked only for loopback requests (`utils.DESKTOP_CHROME` and the boot
  page via `environ["REMOTE_ADDR"]`).
- Host-only (`require_local`, 403 `reason: "host_only"`): `/api/folder-picker`,
  `/studio/api/open-viewer`, `/studio/api/reveal-artifact`, settings and LLM reveal routes,
  `/api/update/*`, `POST /api/start-settings`, Google auth start, model download and delete,
  writes to host-only settings keys (`COLLAB_ENABLED`, `SERVER_PORT`,
  `COLLAB_SHARED_FOLDERS`, `AGENT_ACCESS_ENABLED`), and the MCP `command` field of
  `/api/agent/status`. The frontend hides these for guests (`you.is_host`) and skips the
  Start overlay auto-open.
- Shared folders: `COLLAB_SHARED_FOLDERS` (list of paths). Remote `POST /api/dirs` and local
  spreadsheet opens must resolve inside one (`Path.resolve()` + `is_relative_to`).
  `GET /collab/api/folders?path=` lists directories inside shared roots for a guest picker.

### Identity

- localStorage `clipgen-collab` is the source: `{id, name, hue, prefs}`. `id` is 16 hex chars
  from `crypto.getRandomValues` (LAN `http://` is not a secure context, so no
  `crypto.randomUUID`, `navigator.clipboard` or `Notification`).
- Cookie rewritten each boot: `clipgen_user=<id>.<hue 0-359>.<encodeURIComponent(name)>`,
  `Path=/`, `SameSite=Lax`. A `before_request` hook parses it into `collab.set_actor`.
- Colour is an integer hue; CSS builds `oklch(var(--collab-l) var(--collab-c) var(--collab-hue))`,
  canvas reads it through `getComputedStyle` on a probe. Names render with `textContent`;
  collab files never use `innerHTML`.
- Known users persist in the config dir's `collab_users.json`
  (`start_settings.load_config_json`), outside the study folder and the scrub path.
- Mutating fetch wrappers (`utils.js:~1292-1318`, `~1557`) send `X-Clipgen-Tab` and
  `X-Clipgen-Study` (named after #886's `X-Clipgen-Actor`); a stale study answers 409
  `reason: "stale_study"`.

### Live channel

`GET /collab/ws?tab=<tabId>` through `websocket_server.accept(request.environ)`, with
an Origin check on the handshake (GET skips `_reject_cross_origin`) and a no-op WSGI response
after the socket closes. One writer thread per socket drains a bounded queue; cursor frames
are latest-wins. Hidden tabs stay connected and report `away`. Screenspace and Workflows SSE
stay as they are.

Server → client:

```
{type:"state", boot, now, you:{id,is_host}, users:[{id,name,hue,online,tabs:[{tab,ctx,focus,editing,away}]}],
 versions:{topic:[n,byTab]}, study_seq, study:{label,by}, jobs:[{id,label,owner,progress,phase,started_at}]}
{type:"presence", id, tab, patch}      {type:"leave", id, tab}
{type:"topic", topic, n, by, origin_tab}   {type:"jobs", jobs}   {type:"study", study_seq, study}
{type:"peer", id, tab, cur|ghost|play|view, now}     // relayed to the same room only
```

Client → server (one coalesced patch message):

| Field | Shape | When |
|---|---|---|
| `ctx` | `{page, pid, tab, bp}` | on change |
| `focus`, `editing` | `{k, id}` | on change |
| `view` | `{a, fy}` top visible anchor | 4 Hz while scrolling, only when followed |
| `play` | `{t, playing, rate}` global seconds; server stamps `at` | play/pause/seek/rate, plus every 2 s playing |
| `ghost` | `{k:"region", name, x, y, w, h, mode}` normalized | 12 Hz during a gesture, `null` at end |
| `cur` | `{a, x, y}` or `{s:"video"|"tl"|"wf"|"overlay", ...}` | ≤ 20 Hz while moving, stops after 3 s idle |

Nothing is sent while alone. `cur` and `ghost` need a peer in the same room
(`page/participant`) and a visible tab. A `boot` mismatch or `study_seq` change means notice
and reload. The server keeps a user about 8 s after a socket closes so page navigations do
not flicker avatars.

409 bodies reuse `reason`: `busy {owner, job}`, `not_owner {owner}` (retry with `force`),
`stale {rev, by, current}`, `others_connected {users}` (retry with `confirm: true`).
`_apiJson` (`utils.js:~1262`) gains `e.body = data` so the client can read them.

### Live sync

Bumps go at mutation sites, not the debounced disk write. Topics are strings, hierarchical by
convention (`transcripts/P03`). Verify each line against its route when implementing.

| Topic | Site |
|---|---|
| `study_seq` | `server.py` after spreadsheet open (~4283), close (~4307), dirs change (~3880) |
| `settings` | `api_settings_put` (~2520), titlecard upload/delete |
| `clips` | `_extend_generated_artifacts` (~346), `_extend_generated_reels` (~367), `_save_manifest_quiet` (~911) |
| `stashes` | `_save_stash_list` (~1190) |
| `sheet`, `mindnode`, `participants` | sheet version bump (~699), `_open_mindnode` (~3509), preview override (~4119) |
| `transcripts` | inside `_bump_corrections_version` (`transcripts_server.py:~668`) |
| `transcripts/<pid>`, `transcripts.analysis` | task merge, summary save, agent completion |
| `marks`, `terms` | mark routes (~2569-2613); term routes |
| `screenspace.events` | inside `_bump_events_version` (`screenspace_server.py:~212`) |
| `screenspace.regions`, `.stashes`, `.notes/<pid>`, `.pins/<pid>` | each route (~1635-1778, ~362, ~540-592) |
| `composer` | `_persist_locked` (`composer_server.py:~153`), except `PUT /api/ui` |
| `workflows`, `workflows/<id>` | `_persist_locked` (~128); blueprint PUT when name/nodes/edges changed |
| `convergence` | new per-participant route |
| `comments`, `activity` | comment mutations; ring appends |
| `investigations` | investigation start, end and `save_finding` |
| agent writes | a hook in `agent_tools.call_tool` maps each `writes[].kind` (`mark`, `region`, `task`, `event`, `analysis`, clip, finding) to its topic |

Screenspace tasks need no topic; their SSE already broadcasts. Each page keeps one refresh
function per kind, called by both the topic bus and #886's `clipgen:agent-write` listener;
that listener returns early while CC is connected, so nothing refetches twice.

Client bus: `CC.onTopic(topics, fn, {busy})` coalesces 150 ms, drops own echoes
(`origin_tab == CC.tabId`), parks while `busy()` and replays on `CC.settle()`; on reconnect it
diffs `versions` and fires changed topics.

| Page | Topic → call | Guard |
|---|---|---|
| Transcripts | `marks` → new `refreshMarks()` (diff, `_paintSegmentMark`, `renderTimeline`) | skip optimistic rows; keep popover unless its mark died |
| | `transcripts` → `loadParticipants()`, `loadTranscript(pid)` | `state.editingTextEl`, streaming |
| | `corrections` → `loadCorrections()`; analysis → `loadSummary`/`loadFriction`; `jobs` → `pollTaskStatus()` | modal focus; `summaryEditing` |
| Screenspace | `jobs` → `api/tasks` → `handleTaskData`, `startSSE()` | none |
| | `screenspace.regions` → `loadRegions()` (from #886) | any draw/drag/resize/lasso/wand flag, name modal |
| | events, stashes, notes, pins → refetch and render | focused textarea |
| Composer | `composer` → new `reloadManifest()` (merge cuts by id, skip `ui`) | `state.dragging`, annotate drag, focused `.co-cut-name` |
| Workflows | active blueprint → new `applyRemoteGraph(bp)` (keeps viewport, prunes selection, `resetHistory()`) | unsaved local change → `CC.conflict` banner |
| Studio | `clips` → `loadManifestState(false)`; `sheet` → `loadSheetData()` (never the Google refresh); stashes, intake, `jobs` → `pollJobStatus()` | trim pop-over, cell edit |
| Overview | any data topic → new `OV.markStale()` (`state.remoteStale`, not `dataVersion`); `investigations` → reload the Investigate list | never auto-refetches data tabs |
| All | `study` → freeze saves, notice, reload; `settings` → `refreshSettingsFromServer()` | — |

### Conflict protection

- Revision = the document's topic version, checked under the blueprint's lock; no stored
  field. `base_rev` on `PUT /workflows/api/blueprints/<id>` (name/nodes/edges),
  Screenspace notes, summary PUT → 409 `stale`; client shows "Changed by X" with Reload /
  Keep mine.
- Convergence offsets move to `PUT /overview/api/convergence/offsets/<pid>` (callers
  `overview-convergence.js:~1048`, reader `composer-markers.js:~36`).
- With collab on, the Workflows PUT omits `viewport` (kept in `clipgen-ui-state`).
- The Settings modal sends only keys changed since load (`settings-modal.js:~1089`).
- Region upsert stays last-write-wins by name; the `editing` ghost covers it.

### Job ownership and attribution

- `collab.author_fields()` → `{created_by: "user:<id>", author: "<name>"}` or `{}`; safe
  outside a request. Agents keep `created_by: "agent:<name>"` and no `author`.
- Stamp at creation through #886's seams where they exist: marks (`add_marks` →
  `upsert_marks`), Screenspace tasks (`enqueue_task`), regions (`save_region`), intake clips
  (`cut_intake_items`); add the same to corrections, pins, Composer cuts and annotations,
  and the streaming clip and reel routes (capture at route entry, pass down). Old records
  have no author. Do the `created_by` audit above first.
- A person's badge sits where `agentBadge` sits today: extend it into one `makerBadge`
  (agent icon or a hue avatar chip) so every #886 call site gains people for free.
- Owners: Studio slots get `_busy_users` beside `_busy_owners` (`server.py:~294`; the
  existing value is a claim token, not a user); `JobSlot.claim(user=)` and
  `cancel(token, force)` (`server_utils.py:~348`); transcribe tasks and agent `_in_flight`;
  the task's `created_by`; Composer export; Workflows runs and batches; remux; the single
  investigation run.
- Cancel/pause/dismiss/stop of someone else's work needs `force` (client confirm). 409 and
  `/studio/api/job-status` carry the owner; running jobs ride in the channel so others see
  "Reel in progress, started by X".
- UI: author in mark tooltip and popover footer, avatar chip on task cards, a Mine filter
  beside `#taskFilterDoneBtn`; `mark_authors` and pin `author` export columns.

### Comments

- Section `comments: {"items": [...]}` (a dict; `data_export.py:~478` drops non-dict roots).
  Store is load → mutate → save under `_comments_lock`, no in-memory copy. Lock order:
  transcripts `_manifest_lock`, then `_comments_lock`.

```
Comment: {id:"cmt_xxxxxxxx", root, target, created_by:"user:<id>", author, body, mentions:[user id],
          created, edited?, resolved?:{by, by_id, at}}        // one level deep; resolved on root
target transcript-segment: {kind, id:"P07:42", participant, start, end, quote, transcribed_at}
target screenspace-task:   {kind, id:"ss_xxxxxxxx", participant, name}
```

- Routes: `GET/POST /collab/api/comments`, `PATCH/DELETE /collab/api/comments/<id>` (author
  only; 409 when a root has replies), `POST .../<id>/resolve`.
- Anchors: segment ids are positional, so resolve by id only when `transcribed_at` matches
  the entry. After a re-transcription merge (`transcripts_server.py:~3391-3413`),
  `reanchor_segments` rewrites `target.id` by best time overlap (≥ half the old span);
  otherwise the comment is an orphan showing `quote` and seeking to `start`. Comments on a
  dismissed Screenspace task stay, labelled from the stored `name`.
- Redaction: a `scrub_strings` hook under the comments lock joins `configure_scrub`
  (`server.py:~3660`); `redact.scrub_in_place` (`redact.py:~1051`) skips the `author` and
  `created_by` keys;
  GET applies read-time placeholders to body and quote (rename `_agent_placeholders` to a
  public getter) and flags `redacted: true`, which disables Edit.
- Export: `build_comments` + a `comments` row in `data_export._SURFACES`.
- UI: shared thread popover (`.cg-menu`, `positionPopoverAnchored`, `registerEscape`);
  Transcripts gets a `.segment-comment` count beside `.segment-copy`, a Comments tab in the
  analysis panel (Open / Resolved / Mine), and timeline dots; Screenspace task cards get a
  comment button with count (counts from state, re-rendered through `onChange`) and a list
  button in the queue header.
- Deep links: `clipgenParseHash` / `clipgenBuildHash` in `utils.js` (`&`-separated tokens,
  bare token = participant: `#P07&tab=comments&seg=P07:42&c=cmt_ab12cd34`, plus
  `t=<seconds>` for a moment), a `hashchange` listener, and Copy link on lines, tasks and
  comments through `clipgenCopyText` (with an `execCommand` fallback; also fixes the
  existing copy buttons for guests, including #886's MCP command Copy). Investigate
  evidence chips link with `t=`.

### Activity and mentions

- Comment, reply and resolve items derive from the comments section at read time; job and
  study events sit in the in-memory ring; agent tool calls come from
  `agent_tools.recent_activity` (wired through `collab.configure` in `server.py`, so
  `collab.py` stays at layer 1). `GET /collab/api/activity` merges the three by time.
- One Activity button: with `html[data-collab]`, `topnav.js` skips `buildAgentChip()` and
  `collab-feed.js` mounts its button in that slot through a new
  `ClipgenTopNav.addIconButton`; agent rows keep the agent icon, failures stay marked, and
  updates arrive over the socket instead of the 2 s poll. Unread dot reuses `.has-badge`;
  unread state per browser in `clipgen-ui-state`. `@` menu over known users.
- An agent with a call in the last 60 s shows in the avatar stack with the agent icon.

### Presence, ghosts, cursors, follow

- Avatar stack: first child of `.topnav-right`, buttons without `.pywebview-drag-region`,
  three avatars plus "+N", created when a second user appears. Menu: Follow, Go to view.
  Identity dialog (`openPopModal`: name + 12 hue swatches) for guests; the host edits the
  same fields in Settings.
- Anchors are selector-based (`CC.registerAnchors`), so render code gains no attributes.
  Ghosts are attributes plus `--collab-hue` on existing nodes, re-applied by a childList
  `MutationObserver` on each list root (survives the `innerHTML` rebuilds).

| Page | Anchors | Mapper surfaces |
|---|---|---|
| Transcripts | `word:<seg>:<n>`, `seg:<id>`, `pill:<pid>`, `tab:<name>`, `pane:*` | `video`, `tl` (time) |
| Screenspace | `task:<id>`, `tab:<name>`, `region-chip:<name>` | `overlay` (normalized frame), `tl` (time through zoom/offset) |
| Composer | `cut:<id>` (new `data-cut-id`), `tab:<sidebar>` | `video` (letterbox-normalized), `tl` (time + lane) |
| Workflows | `wf-node:<id>` | `wf` (graph coords through each viewport) |
| Studio | `cell:<pid>:<row>`, `card:<pid>:<row>` | none |
| Overview | `tab:<name>` | none |

- Semantic ghosts: line caret, "X is editing" on a line, ghost playheads (extrapolated
  locally from `play`), ring on a selected task/cut/card/node, live region rectangles, pill
  dots for who is viewing.
- Cursors: sender takes the most specific registered anchor and sends fractions of its box,
  or a surface payload. Receiver resolves word → row → edge chip on the scroll container →
  chip on the tab or pane header → hidden. One fixed `pointer-events: none` layer on `body`;
  linear tween between samples; fade after 4 s. Local-only panes (params, popovers, modals)
  show a name chip, no pointer. Cursors render only for the same page and participant.
- Follow: `sessionStorage["clipgen-collab-follow"]` survives full loads; mirror order is
  page, participant, tab, scroll, play. Ends on wheel, a top-nav click, or a seek/play/pause
  that misses the expected target by 0.5 s; Escape via `registerEscape`. Banner
  "Following X" with Stop.
- Synced playback: expected time `t + (serverNow − at) × rate`; seek when drift > 0.6 s
  (never nudge rate; `preservesPitch` is off), 2 s cooldown, suspended during part hand-off.
  On a refused `play()`, retry muted through the audio panel and show "Click to join
  playback".

### Ghost quick toggle and hotkeys

- Round `#ghostToggle` button in the top bar, left of `#themeToggle`, same shape and motion.
  Move the `#themeToggle` rules (`topnav.css:~255-281`) onto a shared `.topnav-round-btn`
  class, converting touched values to tokens. `collab.js` adds it through
  `ClipgenTopNav.addIconButton(id, label, icon, beforeId, {round: true})`, so it exists only
  when collab is on. Mask icons from `assets/icons/` for the on and off states;
  `aria-pressed`, tooltip "Hide ghosts" / "Show ghosts" with the key cap.
- It hides other people's ghosts and cursors in this browser (pref `prefs.ghosts` in
  localStorage `clipgen-collab`, synced with Settings → Collaboration). The avatar stack
  stays, and this user stays visible to others. While off, the client stops asking for
  `peer` frames.
- Hotkeys: a `collab` section (`pages: null`, label "Collaboration") in `HOTKEY_SECTIONS`,
  entries in `HOTKEY_CATALOG`, registered by the collab files through
  `ClipgenHotkeys.register`. The cheatsheet lists only registered actions, so solo users
  never see them; Settings → Hotkeys (`settings-modal.js:~1434`) skips the `collab` section
  without `html[data-collab]`. All rebindable. Defaults avoid ISO-hostile keys and every
  existing binding:

| Id | Default | Action | Phase |
|---|---|---|---|
| `collab.toggleGhosts` | `Q` | Show / hide collaborators (ghosts, cursors, comments) | 11, 14 |
| `collab.comment` | `Shift+M` | Comment cursor, then click an item | 9, 16 |
| `collab.activity` | `Shift+U` | Open the activity feed | 10 |
| `collab.follow` | `Shift+F` | Follow the last active person / stop following | 13 |

## Phases

One commit per phase. The PR bumps `build/VERSION` once and leaves `CHANGELOG.md` alone. Run
the `check` skill before every commit.

| # | Commit | Content |
|---|---|---|
| 1 | `feat(collab)`: switch and hosting | config keys, `--host`, `COLLAB_FORCED`, early switch read, bind host, `host` in the server record, host-only gates, shared folders setting, per-request desktop chrome, `collab.py` skeleton, Settings → Collaboration (switch, restart note, share URL, shared folders), body marker, plan rewrite, AGENTS/ARCHITECTURE rows |
| 2 | `refactor(web)`: shared helpers | hash grammar (with `t=`) + `hashchange`, Investigate evidence links, `clipgenTimeAgo`, `clipgenCopyText`, `_apiJson` body, changed-keys-only settings save |
| 3 | `feat(collab)`: channel and presence | deps, WebSocket endpoint, identity cookie + dialog, presence store, `collab.js`, avatar stack, `setContext` in hubs, pill dots |
| 4 | `feat(collab)`: live sync | bump sites, agent-write hook, topic bus, per-page refresh functions and guards, jobs wake |
| 5 | `feat(collab)`: study switch | `others_connected` confirm (before the dirs POST, `start-overlay.js:~2125`), guest folder picker, stale-study guard, reload notice |
| 6 | `feat(collab)`: ownership and attribution | `created_by` audit, `user:<id>` stamps through #886's seams, `makerBadge`, owners, `force`, 409 bodies, export columns |
| 7 | `feat(collab)`: conflict protection | `base_rev`, per-participant offsets route, viewport split, conflict banner |
| 8 | `feat(collab)`: comments store | `collab_comments.py`, routes, re-anchor, redaction, export |
| 9 | `feat(collab)`: comments UI | thread component, Transcripts and Screenspace placement, deep links |
| 10 | `feat(collab)`: activity feed | ring, derived items, merged agent calls, one Activity button, agents in the avatar stack, mentions |
| 11 | `feat(collab)`: ghosts | anchors, focus/editing ghosts, playheads, region ghosts, top-bar ghost toggle + `Q` |
| 12 | `feat(collab)`: cursors | capture, mapping, layer, edge chips |
| 13 | `feat(collab)`: follow mode | follow, synced playback, banner |

## Tests

- New: `tests/test_collab_switch.py` (mirrors `test_ai_switch.py`: off by default, routes
  404, no marker expansion, saved "on" survives a save, reset never flips it, remote write to
  a host-only key → 403), `tests/test_collab.py` (identity parsing, versions, echo, away
  expiry), `tests/test_collab_server.py` (remote `REMOTE_ADDR`, shared-folder containment,
  `force`, `stale`, `others_connected`, two WebSocket clients round-trip),
  `tests/test_collab_comments.py`, `tests/test_collab_frontend_source.py` (marker order on
  six pages, absent from export pages, ES5, no `innerHTML`, no secure-context APIs),
  `tests/test_collab_js_units.py` (hash parser, version diff, busy parking, mapping and
  drift maths), `tests/ui/test_ui_collab.py` (two contexts, different viewports: both users
  listed, a cursor over a word in A lands on that word in B, a mark made in A appears in B
  during an inline edit).
- Hotkeys: `tests/test_hotkeys_frontend_source.py` must stay green (ids unique, combos valid,
  every catalog action registered, no document keydown); add a case that the Settings hotkey
  list omits the `collab` section when the switch is off, and a `tests/ui/test_ui_collab.py`
  step that `Q` and the button both flip `aria-pressed` and hide the peer cursor.
- #886 guards that must stay green: `test_agent_tools.py`, `test_agent_e2e.py`,
  `test_agent_badge_frontend.py` (extend for `makerBadge`), `test_boot_dispatcher.py`,
  `test_start_settings.py` (record gains `host`). Add cases: an agent still cannot overwrite
  a person's mark or region once people carry `created_by`; an agent write bumps its topic.
- Update: `test_packaging.py`, `test_import_layering.py`, `test_source_conventions.py`,
  `test_shared_constants.py`, `test_cli_args.py`, `test_head_partial.py`,
  `test_function_length.py`, `test_settings_modal_source.py`,
  `test_frontend_satellite_wiring.py`, `test_viewer_inline.py`, `test_redact.py`,
  `test_data_export.py`, `test_transcripts_api.py`, `test_screenspace_api.py`,
  `test_composer_server.py`, `test_overview.py`, `test_workflows_api.py`.

## Verification

1. Per phase: `uv run ruff format --check && uv run ruff check --fix && uv run ty check`, then
   `uv run --extra dev pytest -c tests/pytest.ini` with pipefail, grepping the summary.
2. `/ui-check` with the switch off (six pages unchanged, no collab requests) and on; read
   the screenshots.
3. `CLIPGEN_UI_CHECK=1 uv run --extra dev --extra ui pytest -c tests/pytest.ini tests/ui/test_ui_collab.py -p no:randomly`.
4. Manual on a LAN: `uv run clipgen.py --serve --host 0.0.0.0` on one machine, two browsers
   from other machines; walk presence, a remote mark, a comment thread with re-anchor after
   re-transcription, a study switch, a cancelled foreign job, follow with playback.
5. Maintainer pass in Safari and the desktop app (the harness is Chromium only): WebSocket
   in WKWebView, drag region around the avatar stack, autoplay after a follow navigation,
   `oklch()` in canvas, back/forward cache reconnect.

## Risks

- WebSocket takeover through `_make_boot_dispatcher` and `QuietWSGIRequestHandler`, and in
  the frozen bundle, is unproven. Phase 3 starts with that spike; if it fails, stop and report.
- Behind `ssh -L` or a reverse proxy every client looks like loopback, so host-only gates
  fail open. Document it; trust no forwarding headers.
- Name-only identity makes author-only edit/delete and ownership an honour system.
- DNS rebinding passed the Origin/Host comparison. Resolved: the dispatcher refuses a `Host`
  it does not know (`collab.host_allowed`); `COLLAB_ALLOWED_NAMES` adds VPN, DNS and proxy names.
- Closing the desktop window still ends the session for everyone (confirm naming users is
  deferred).
- A CLI re-transcription in another process skips the re-anchor hook; those comments become
  orphans with their quote.
- Composer undo can target cuts deleted remotely (fails through the existing `opFailed`).
