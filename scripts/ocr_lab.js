// The OCR lab page. Every answer is saved as it is given.
(function () {
  "use strict";
  var S = null, view = "", at = 0, region = null, ticked = {}, typing = null, lastTags = [];
  var main = document.getElementById("main"), note = document.getElementById("note");

  function el(tag, props, kids) {
    var node = Object.assign(document.createElement(tag), props || {});
    (kids || []).forEach(function (kid) { node.append(kid); });
    return node;
  }
  function button(label, key, fn, cls) {
    var node = el("button", { className: "btn " + (cls || ""), onclick: function () { fn(); node.blur(); } });
    if (key) node.append(el("kbd", { textContent: key }));
    node.append(label);
    return node;
  }
  function row(kids) { return el("div", { className: "row" }, kids); }
  function dim(text) { return el("p", { className: "dim", textContent: text }); }
  function send(path, body) {
    return fetch(path, body === undefined ? {} : {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body)
    }).then(function (r) {
      if (!r.ok) throw r.status;
      note.textContent = "";
      return r.json();
    }).catch(function (err) {
      note.textContent = err instanceof TypeError ? "No answer. Is the tool running, or a blocker on?"
        : err === 400 ? "The recordings changed. Reload the page."
        : "That failed (" + err + "). The terminal shows why.";
      throw err;
    });
  }
  // 409: a job already runs, so show its progress instead.
  function run(path, body, then) {
    send(path, body).catch(function (err) { if (err !== 409) throw err; }).then(function () { watch(then); });
  }

  function answerOf(s) {
    return S.answers[s.id] || (S.answers[s.id] = { lines: {}, missed: [], done: false, share: false });
  }
  function save(s) { return send("api/answer", { id: s.id, answer: answerOf(s) }); }
  // One step per reading, then one per image for missed text.
  function steps() {
    var out = [];
    S.samples.forEach(function (s) {
      if (s.kind !== (view === "compare" ? "pair" : "correct")) return;
      if (view !== "compare") s.readings.forEach(function (r, i) { out.push({ s: s, i: i }); });
      out.push({ s: s, i: -1 });
    });
    return out;
  }
  function answered(step) {
    var a = S.answers[step.s.id];
    if (!a) return false;
    return step.i >= 0 ? !!a.lines[step.i] : !!(a.done || a.choice);
  }
  function show(name) {
    view = name;
    typing = null;
    if (name === "correct" || name === "compare") {
      at = steps().findIndex(function (s) { return !answered(s); });
      if (at < 0) at = 0;
    }
    draw();
  }
  function move(by) {
    typing = null;
    at = Math.max(0, Math.min(steps().length - 1, at + by));
    draw();
  }
  function next() {
    if (steps().every(answered)) return show(view === "correct" && S.samples.some(function (s) { return s.kind === "pair"; }) ? "compare" : "score");
    if (at === steps().length - 1) show(view); else move(1);
  }

  // Boxes are fractions of the frame; the image shows only the sample's area.
  function place(node, box, area) {
    var w = area[2] - area[0], h = area[3] - area[1];
    node.style.left = 100 * (box[0] - area[0]) / w + "%";
    node.style.top = 100 * (box[1] - area[1]) / h + "%";
    node.style.width = 100 * (box[2] - box[0]) / w + "%";
    node.style.height = 100 * (box[3] - box[1]) / h + "%";
    return node;
  }
  function picture(src, area, boxes, onDrag) {
    var img = el("img", { src: src, draggable: false }), shot = el("div", { className: "shot" }, [img]);
    img.onload = function () {
      img.style.width = img.naturalWidth * Math.min(4, 1120 / img.naturalWidth, innerHeight * 0.5 / img.naturalHeight) + "px";
    };
    boxes.forEach(function (b) { shot.append(place(el("div", { className: "box " + b.cls }), b.box, area)); });
    function point(e) {
      var r = img.getBoundingClientRect();
      var x = Math.max(0, Math.min(1, (e.clientX - r.left) / r.width)), y = Math.max(0, Math.min(1, (e.clientY - r.top) / r.height));
      return [area[0] + x * (area[2] - area[0]), area[1] + y * (area[3] - area[1])];
    }
    if (onDrag) shot.onpointerdown = function (e) {
      var a = point(e), box = null, mark = shot.appendChild(el("div", { className: "box new" }));
      shot.setPointerCapture(e.pointerId);
      shot.onpointermove = function (m) {
        var b = point(m);
        box = [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])];
        place(mark, box, area);
      };
      shot.onpointerup = function () {
        shot.onpointermove = shot.onpointerup = null;
        if (box && box[2] > box[0] && box[3] > box[1]) onDrag(box); else mark.remove();
      };
    };
    return shot;
  }
  function zoom(s, box) {
    var node = el("div", { className: "zoom" }), img = new Image(), area = s.area;
    img.onload = function () {
      var fw = img.naturalWidth / (area[2] - area[0]), fh = img.naturalHeight / (area[3] - area[1]);
      var w = (box[2] - box[0]) * fw + 8, h = (box[3] - box[1]) * fh + 8, k = Math.min(6, 1100 / w, 110 / h);
      node.style.cssText = "width:" + w * k + "px;height:" + h * k + "px;background-size:" + img.naturalWidth * k + "px;background-image:url(" + img.src +
        ");background-position:" + -((box[0] - area[0]) * fw - 4) * k + "px " + -((box[1] - area[1]) * fh - 4) * k + "px";
    };
    img.src = "crops/" + s.id + ".png";
    return node;
  }

  function shareTick(s) {
    var tick = el("input", { type: "checkbox", checked: answerOf(s).share, tabIndex: -1, onchange: share });
    return row([el("label", {}, [tick, " ", el("kbd", { textContent: "A" }), "Let agents see this image. "]),
      el("span", { className: "dim", textContent: "Ticked images can be read by an agent and leave this Mac." })]);
  }
  function share() {
    var s = steps()[at].s;
    answerOf(s).share = !answerOf(s).share;
    save(s);
    draw();
  }
  function verdict(v, text) {
    var step = steps()[at], a = answerOf(step.s);
    a.lines[step.i] = { v: v, text: text || "", tags: tagsOf(step).slice() };
    lastTags = a.lines[step.i].tags;
    save(step.s).then(next);
  }
  function tagsOf(step) {
    var said = answerOf(step.s).lines[step.i];
    if (said) return said.tags;
    if (step.i === 0) lastTags = [];
    return lastTags;
  }
  function toggleTag(tag) {
    var step = steps()[at], tags = tagsOf(step), has = tags.indexOf(tag) >= 0;
    lastTags = has ? tags.filter(function (t) { return t !== tag; }) : tags.concat(tag);
    if (answerOf(step.s).lines[step.i]) { answerOf(step.s).lines[step.i].tags = lastTags; save(step.s); }
    draw();
  }
  function typeText(start, done, box) { typing = { text: start, done: done, box: box }; draw(); }
  function edit() {
    var step = steps()[at], said = answerOf(step.s).lines[step.i], read = step.s.readings[step.i][1];
    typeText(said && said.text || read, function (text) { verdict(text === read ? "right" : "text", text === read ? "" : text); });
  }
  function finish() {
    var s = steps()[at].s, open = steps().findIndex(function (x) { return x.s === s && x.i >= 0 && !answered(x); });
    if (open >= 0) return move(open - at);
    answerOf(s).done = true;
    save(s).then(next);
  }
  function choose(side) { var s = steps()[at].s; answerOf(s).choice = side; save(s).then(next); }
  function addMissed(box) {
    var s = steps()[at].s;
    typeText("", function (text) {
      answerOf(s).missed.push({ box: box, text: text, tags: lastTags });
      typing = null;
      save(s);
      draw();
    }, box);
  }

  function drawCorrect() {
    var step = steps()[at];
    if (!step) return main.append(dim("Collect samples first."));
    var s = step.s, a = answerOf(s), last = step.i < 0, said = a.lines[step.i], r = s.readings[step.i];
    var boxes = s.ignore.map(function (b) { return { box: b, cls: "skip" }; });
    s.readings.forEach(function (x, i) { boxes.push({ box: x[0], cls: i === step.i ? "on" : "" }); });
    a.missed.forEach(function (m) { boxes.push({ box: m.box, cls: "new" }); });
    if (typing && typing.box) boxes.push({ box: typing.box, cls: "new" });
    main.append(dim((at + 1) + " of " + steps().length + ", image " + s.id + (s.ignore.length ? ". Dotted boxes are not asked about." : "")));
    main.append(picture("crops/" + s.id + ".png", s.area, boxes, last ? addMissed : null));
    if (!last) {
      main.append(zoom(s, r[0]), el("div", { className: "text", textContent: r[1] }));
      main.append(dim(Math.round(100 * r[2]) + "% sure" + (r[2] < S.limit ? ", dropped by today's limit" : "") +
        (said ? ". You said: " + { right: "right", text: said.text, none: "not text", skip: "can't tell" }[said.v] : "")));
    } else {
      main.append(el("p", { textContent: "Any text without a box? Drag around it and type it." }));
      a.missed.forEach(function (m, i) {
        main.append(row([m.text, button("Remove", "", function () { a.missed.splice(i, 1); save(s); draw(); }, "btn-small")]));
      });
    }
    if (typing) {
      var input = el("input", { type: "text", value: typing.text, oninput: function () { typing.text = input.value; } });
      main.append(input, dim("Type what the box shows. Enter saves, Esc cancels."));
      input.focus();
    } else if (last) main.append(row([button("Nothing more was missed", "Enter", finish, "btn-primary")]));
    else {
      main.append(row([button("Right", "Enter", function () { verdict("right"); }, "btn-primary"), button("Type the text", "E", edit),
        button("Not text", "X", function () { verdict("none"); }), button("Can't tell", "S", function () { verdict("skip"); })]));
    }
    if (!last) main.append(row(S.tags.map(function (tag, i) {
      return button(tag, i + 1, function () { toggleTag(tag); }, "btn-small tag" + (tagsOf(step).indexOf(tag) >= 0 ? " on" : ""));
    })));
    main.append(shareTick(s));
  }
  function drawCompare() {
    var step = steps()[at];
    if (!step) return main.append(dim("No comparisons yet."));
    var s = step.s, said = answerOf(s).choice;
    main.append(dim((at + 1) + " of " + steps().length + ". Which side reads this image better?" + (said ? " You said: " + said : "")));
    main.append(picture("crops/" + s.id + ".png", s.area, []));
    main.append(el("div", { className: "sides row" }, s.sides.map(function (side) {
      return el("div", { textContent: side.join("\n") || "(nothing)" });
    })));
    main.append(row([button("Left", "←", function () { choose("left"); }), button("Right", "→", function () { choose("right"); }),
      button("Same", "S", function () { choose("same"); }), button("Both wrong", "B", function () { choose("both wrong"); }),
      button("Back", "", function () { move(-1); }, "btn-small")]), shareTick(s));
  }

  function drawSources() {
    var picked = S.videos.map(function (v, i) { return i; }).filter(function (i) { return ticked[i]; });
    if (S.samples.length) main.append(row([button("Continue correcting", "", function () { show("correct"); }, "btn-primary")]));
    main.append(row([button("Choose folder", "", function () { send("api/pick", {}).then(function (s) { S = s; ticked = {}; region = null; draw(); }); }),
      el("span", { className: "dim", textContent: S.folder || "No folder chosen" })]));
    S.videos.forEach(function (name, i) {
      main.append(el("div", {}, [el("label", {}, [el("input", { type: "checkbox", checked: !!ticked[i], onchange: function () { ticked[i] = !ticked[i]; draw(); } }), " " + name])]));
    });
    if (S.folder && !S.videos.length) main.append(dim("No recordings in this folder."));
    if (!picked.length) return;
    main.append(dim("Optional: drag a box to read only that part."));
    main.append(picture("preview/" + picked[0], [0, 0, 1, 1], region ? [{ box: region, cls: "on" }] : [], function (box) { region = box; draw(); }));
    main.append(row([button("Collect samples", "", function () {
      var area = region && [region[0], region[1], region[2] - region[0], region[3] - region[1]];
      run("api/gather", { videos: picked, region: area }, "correct");
    }, "btn-primary")].concat(region ? [button("Use the whole picture", "", function () { region = null; draw(); })] : [])));
  }
  // Setting names as clipgen's own panels show them.
  function plain(text) {
    return text.replace(/(\w+)=(\S+)/g, function (_, key, value) { return (S.labels[key] || key) + " " + value; });
  }
  function drawScore() {
    main.append(row([button("Score", "", function () { run("api/score", {}, "score"); }, "btn-primary"),
      button("Show in Finder", "", function () { send("api/reveal", {}); })]));
    main.append(dim("Score writes the folder agents read: counts, plus the images you ticked."));
    if (!S.result) return;
    var cols = ["setting", "lines", "right", "close", "wrong", "missed", "false", "numbers", "numbers right", "ms"];
    main.append(el("table", {}, [el("tr", {}, cols.map(function (c) { return el("th", { textContent: c }); }))].concat(S.result.table.map(function (r) {
      return el("tr", {}, cols.map(function (c) { return el("td", { textContent: c === "setting" ? plain(r[c]) : r[c] || 0 }); }));
    }))));
    main.append(dim("Close: wrong, but a search finds it. False: no text there. ms: per frame."));
    Object.keys(S.result.pairs).forEach(function (k) { main.append(el("p", { textContent: "Picked " + plain(k) + ": " + S.result.pairs[k] })); });
  }
  function count(kind) {
    var done = S.samples.filter(function (s) { var a = S.answers[s.id]; return s.kind === kind && a && (a.done || a.choice); }).length;
    return " " + done + "/" + S.samples.filter(function (s) { return s.kind === kind; }).length;
  }
  function draw() {
    var nav = document.getElementById("nav");
    nav.replaceChildren.apply(nav, [["sources", "Recordings"], ["correct", "Correct" + count("correct")], ["compare", "Compare" + count("pair")], ["score", "Score"]].map(function (v) {
      return button(v[1], "", function () { show(v[0]); }, v[0] === view ? "on" : "");
    }));
    main.replaceChildren();
    if (S.job.busy) return main.append(el("p", { textContent: S.job.text + "…" }));
    if (S.job.error) main.append(el("p", { className: "bad", textContent: S.job.error }));
    ({ sources: drawSources, correct: drawCorrect, compare: drawCompare, score: drawScore })[view]();
  }
  function load(name) { return send("api/state").then(function (s) { S = s; show(name || (S.samples.length ? "correct" : "sources")); }); }
  function watch(then) {
    send("api/job").then(function (job) {
      S.job = job;
      if (!job.busy) return load(job.error ? "sources" : then);
      draw();
      setTimeout(function () { watch(then); }, 500);
    });
  }

  document.addEventListener("keydown", function (e) {
    if (!S || S.job.busy || e.metaKey || e.ctrlKey || e.altKey || (view !== "correct" && view !== "compare")) return;
    if (typing) {
      if (e.key === "Enter" && e.target.value.trim()) { e.preventDefault(); typing.done(e.target.value.trim()); }
      if (e.key === "Escape") { typing = null; draw(); }
      return;
    }
    var step = steps()[at], key = e.key.length === 1 ? e.key.toLowerCase() : e.key, last = step && step.i < 0, act;
    if (!step) return;
    if (view === "compare") {
      act = { ArrowLeft: ["left"], ArrowRight: ["right"], s: ["same"], b: ["both wrong"] }[key];
      if (act) choose(act[0]);
    } else if (key === "ArrowLeft" || key === "ArrowRight") { act = true; move(key === "ArrowLeft" ? -1 : 1); }
    else if (key === "Enter") { act = true; if (last) finish(); else verdict("right"); }
    else if (!last && S.tags[key - 1]) { act = true; toggleTag(S.tags[key - 1]); }
    else if (!last) { act = { e: edit, x: function () { verdict("none"); }, s: function () { verdict("skip"); } }[key]; if (act) act(); }
    if (!act && key === "a") { act = true; share(); }
    if (act) e.preventDefault();
  });
  load().then(function () { if (S.job.busy) watch("correct"); });
})();
