/* Waitlist Tool panel. Reads and writes the tracker's tables (Requests, Sections, Settings).
   The Power Automate Engine sends every student email within about 5 minutes of a change. */
"use strict";
var INSITE = "https://selfservice.4cd.edu/Student/Student/Faculty?hideProxyDialog=false";
var POS_F = '=IF(Requests[[#This Row],[Status]]="Waiting",COUNTIFS(Requests[Section],Requests[[#This Row],[Section]],Requests[Status],"Waiting",Requests[Order],"<="&Requests[[#This Row],[Order]]),"")';
var KEY_F = '=Requests[[#This Row],[Section]]&"-"&Requests[[#This Row],[Order]]';
var ACTIVE = { Waiting: 1, Invited: 1 };

var ST = { d: null, view: null, step: null, sec: null, open: null, paste: {}, form: null, fresh: null, err: null, busy: false };

/* ---------------- helpers ---------------- */
function $(s) { return document.querySelector(s); }
function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
function str(v) { return v == null ? "" : String(v).trim(); }
function blank(v) { var s = str(v); return s === "" || s === "-"; }
/* Excel dates come back as serial numbers holding wall-clock time. Keep them as wall-clock Date objects. */
function toDate(v) {
  if (v === null || v === undefined || v === "" || v === "-") return null;
  if (typeof v === "number") {
    var u = new Date(Math.round((v - 25569) * 864e5));
    return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes());
  }
  var m = String(v).match(/(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2}))?/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
  var d = new Date(v); return isNaN(d) ? null : d;
}
var DAYS = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
function fmtDay(d) { return d ? DAYS[d.getDay()] + " " + (d.getMonth() + 1) + "/" + d.getDate() + (d.getFullYear() !== new Date().getFullYear() ? "/" + d.getFullYear() : "") : ""; }
function fmtTime(d) { var h = d.getHours(), m = d.getMinutes(); return (h % 12 || 12) + ":" + (m < 10 ? "0" : "") + m + (h < 12 ? " AM" : " PM"); }
function fmtWhen(d) { return d ? fmtDay(d) + ", " + fmtTime(d) : ""; }
function stamp(d) { d = d || new Date(); function p(n) { return (n < 10 ? "0" : "") + n; } return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()) + " " + p(d.getHours()) + ":" + p(d.getMinutes()); }
function today() { var n = new Date(); return new Date(n.getFullYear(), n.getMonth(), n.getDate()); }
function plural(n, one, many) { return n + " " + (n === 1 ? one : (many || one + "s")); }
function first(name) { return str(name).split(/\s+/)[0] || ""; }
function toast(msg, bad) {
  var t = document.createElement("div"); t.className = "toast" + (bad ? " bad" : ""); t.setAttribute("role", "status"); t.textContent = msg;
  document.body.appendChild(t); setTimeout(function () { t.remove(); }, bad ? 9000 : 5000);
}
function docSetting(k, v) {
  var s = Office.context.document.settings;
  if (arguments.length === 1) return s.get(k);
  s.set(k, v); s.saveAsync(function () {});
}

/* ---------------- reading the tracker ---------------- */
function tableObjects(h, rows) {
  return rows.map(function (r, i) { var o = { _i: i }; h.forEach(function (c, j) { o[c] = r[j]; }); return o; });
}
var WINDOW = /[?&]mode=window/.test(location.search);
function readRaw() {
  return Excel.run(function (ctx) {
    var names = ["Requests", "Sections", "Settings"];
    var tbs = names.map(function (n) { var t = ctx.workbook.tables.getItemOrNullObject(n); t.load("name"); return t; });
    return ctx.sync().then(function () {
      if (tbs.some(function (t) { return t.isNullObject; })) return null;
      var parts = tbs.map(function (t) {
        var h = t.getHeaderRowRange().load("values"), b = t.getDataBodyRange().load("values");
        return { h: h, b: b };
      });
      return ctx.sync().then(function () {
        var out = {};
        names.forEach(function (n, k) { out[n] = { cols: parts[k].h.values[0], rows: tableObjects(parts[k].h.values[0], parts[k].b.values) }; });
        out.noWaitlist = docSetting("wl.noWaitlist") || [];
        out.theme = docSetting("wl.theme") || "";
        return out;
      });
    });
  });
}
function load() { return (WINDOW ? rpc("readRaw", []) : readRaw()).then(applyRaw); }
function applyRaw(raw) {
    if (!raw) { ST.d = null; return; }
    var set = {};
    raw.Settings.rows.forEach(function (r) { set[str(r.Setting)] = r.Value; });
    var secs = raw.Sections.rows.filter(function (r) { return str(r.Section); }).map(function (r) {
      return { sec: str(r.Section), course: str(r.Course), last: toDate(r["Last day to add"]), closed: str(r.FinalSent) === "Yes" };
    });
    var reqs = raw.Requests.rows.filter(function (r) { return str(r.Section) && str(r.Name); }).map(function (r) {
      return { key: str(r.Key), sec: str(r.Section), name: str(r.Name), id: str(r.StudentID), email: str(r.Email), source: str(r.Source),
        status: str(r.Status), pos: r.Position === "" ? null : Number(r.Position), order: Number(r.Order) || 0,
        invited: toDate(r.Invited), sent: str(r.SentStatus), notes: str(r.Notes) };
    });
    ST.d = { set: set, secs: secs, reqs: reqs, hours: parseInt(set.InviteWindowHours, 10) || 24, started: str(set.TermStarted), noWaitlist: raw.noWaitlist || [], theme: raw.theme || "" };
    applyTheme(ST.d.theme);
    ST.fresh = new Date();
    if (ST.sec && !secs.some(function (s) { return s.sec === ST.sec; })) ST.sec = null;
    if (!ST.sec && secs.length) ST.sec = secs[0].sec;
}

/* ---------------- writing ---------------- */
function colIndex(cols, name) { var i = cols.indexOf(name); if (i < 0) throw new Error("The tracker is missing the column " + name + "."); return i; }
function setPending(ctx) {
  return setSetting(ctx, "PanelPending", stamp());
}
function setSetting(ctx, name, value) {
  var t = ctx.workbook.tables.getItem("Settings"), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
  return ctx.sync().then(function () {
    var cols = h.values[0], ks = colIndex(cols, "Setting"), kv = colIndex(cols, "Value");
    var i = b.values.findIndex(function (r) { return str(r[ks]) === name; });
    if (i < 0) throw new Error("The tracker's Settings tab has no " + name + " row. It may be an older tracker.");
    b.getCell(i, kv).values = [[value]];
  });
}
/* Update one Requests row, found by its Key at the moment of writing. */
function updateRequest(key, fields) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Requests"), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
    return ctx.sync().then(function () {
      var cols = h.values[0], kk = colIndex(cols, "Key");
      var i = b.values.findIndex(function (r) { return str(r[kk]) === key; });
      if (i < 0) throw new Error("That student isn't in the tracker anymore. Refresh and try again.");
      Object.keys(fields).forEach(function (c) { b.getCell(i, colIndex(cols, c)).values = [[fields[c]]]; });
      return setPending(ctx);
    }).then(function () { return ctx.sync(); });
  });
}
/* Remove placeholder rows (no Section, no Name) when the table has other rows. */
function dropBlankRows(ctx, tableName, keyCols) {
  var t = ctx.workbook.tables.getItem(tableName), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
  return ctx.sync().then(function () {
    var cols = h.values[0], idx = keyCols.map(function (c) { return cols.indexOf(c); });
    var rows = b.values, keep = rows.filter(function (r) { return idx.some(function (j) { return str(r[j]); }); }).length;
    if (keep === 0) return;
    for (var i = rows.length - 1; i >= 0; i--) {
      if (!idx.some(function (j) { return str(rows[i][j]); })) t.rows.getItemAt(i).delete();
    }
  });
}
function addStudents(sec, list) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Requests"), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
    var added = 0, skipped = 0;
    return ctx.sync().then(function () {
      var cols = h.values[0];
      var C = function (n) { return colIndex(cols, n); };
      var existing = b.values.filter(function (r) { return str(r[C("Section")]) === sec; });
      var insite = existing.filter(function (r) { return str(r[C("Source")]) === "InSite waitlist"; }).length;
      var ids = existing.map(function (r) { return str(r[C("StudentID")]); });
      var rows = [];
      list.forEach(function (s) {
        if (ids.indexOf(s.id) >= 0) { skipped++; return; }
        var row = cols.map(function () { return ""; });
        row[C("Section")] = sec; row[C("Name")] = s.name; row[C("StudentID")] = s.id; row[C("Email")] = s.email;
        row[C("Source")] = "InSite waitlist"; row[C("Status")] = "Waiting"; row[C("Position")] = POS_F; row[C("Requested")] = stamp();
        row[C("Order")] = insite + rows.length + 1; row[C("Key")] = KEY_F; row[C("OnDeck")] = "-";
        rows.push(row); ids.push(s.id);
      });
      added = rows.length;
      if (rows.length) t.rows.add(null, rows);
      return ctx.sync();
    }).then(function () { return dropBlankRows(ctx, "Requests", ["Section", "Name", "Email"]); })
      .then(function () { return added ? setPending(ctx) : null; })
      .then(function () { return ctx.sync(); })
      .then(function () { return { added: added, skipped: skipped }; });
  });
}
function addSection(sec, course, last) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Sections"), h = t.getHeaderRowRange().load("values");
    return ctx.sync().then(function () {
      var cols = h.values[0], row = cols.map(function () { return ""; });
      row[colIndex(cols, "Section")] = sec; row[colIndex(cols, "Course")] = course; row[colIndex(cols, "Last day to add")] = last;
      t.rows.add(null, [row]);
      return ctx.sync();
    }).then(function () { return dropBlankRows(ctx, "Sections", ["Section"]); }).then(function () { return ctx.sync(); });
  });
}
function editSection(sec, fields) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Sections"), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
    return ctx.sync().then(function () {
      var cols = h.values[0], k = colIndex(cols, "Section");
      var i = b.values.findIndex(function (r) { return str(r[k]) === sec; });
      if (i < 0) throw new Error("Section " + sec + " isn't in the tracker anymore.");
      if (fields === null) {
        if (b.values.length > 1) t.rows.getItemAt(i).delete();
        else cols.forEach(function (c, j) { b.getCell(i, j).values = [[""]]; });
      } else Object.keys(fields).forEach(function (c) { b.getCell(i, colIndex(cols, c)).values = [[fields[c]]]; });
      return ctx.sync();
    });
  });
}
function saveSettings(map) {
  return Excel.run(function (ctx) {
    var p = Promise.resolve();
    Object.keys(map).forEach(function (k) { p = p.then(function () { return setSetting(ctx, k, map[k]); }); });
    return p.then(function () { return ctx.sync(); });
  });
}
function clearTerm() {
  return Excel.run(function (ctx) {
    function wipe(name, formulaCols) {
      var t = ctx.workbook.tables.getItem(name), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
      return ctx.sync().then(function () {
        var cols = h.values[0], n = b.values.length;
        for (var i = n - 1; i >= 1; i--) t.rows.getItemAt(i).delete();
        var first = cols.map(function (c) { return formulaCols[c] || ""; });
        t.getDataBodyRange().getRow(0).values = [first];
        return ctx.sync();
      });
    }
    return wipe("Requests", { Position: POS_F, Key: KEY_F })
      .then(function () { return wipe("Sections", {}); })
      .then(function () { return setSetting(ctx, "TermStarted", ""); })
      .then(function () { return ctx.sync(); });
  }).then(function () { docSetting("wl.noWaitlist", []); });
}
function showSheet(name) {
  return Excel.run(function (ctx) { var w = ctx.workbook.worksheets.getItem(name); w.visibility = "Visible"; w.activate(); return ctx.sync(); });
}
/* Keep the storage tabs out of sight: only the front sheet shows. Runs once when the panel opens. */
var STORAGE = ["Requests", "Sections", "Emails", "Settings", "Lists"];
function tidy() {
  return Excel.run(function (ctx) {
    var front = ctx.workbook.worksheets.getItemOrNullObject("Waitlist Tool");
    var others = STORAGE.map(function (n) { var w = ctx.workbook.worksheets.getItemOrNullObject(n); w.load("visibility"); return w; });
    front.load("name");
    return ctx.sync().then(function () {
      if (front.isNullObject) return;
      front.activate();
      try { front.showGridlines = false; front.showHeadings = false; } catch (e) {}
      others.forEach(function (w) { if (!w.isNullObject && w.visibility === "Visible") w.visibility = "Hidden"; });
      return ctx.sync();
    });
  }).catch(function () {});
}

function setTermStarted(v) { return Excel.run(function (ctx) { return setSetting(ctx, "TermStarted", v).then(function () { return ctx.sync(); }); }); }
function setTheme(t) { docSetting("wl.theme", t); return Promise.resolve(); }
function applyTheme(t) { if (t === "dvc") document.documentElement.setAttribute("data-theme", "dvc"); else document.documentElement.removeAttribute("data-theme"); }
function setNoWaitlist(a) { docSetting("wl.noWaitlist", a); return Promise.resolve(); }
var BACK = { readRaw: readRaw, updateRequest: updateRequest, addStudents: addStudents, addSection: addSection, editSection: editSection,
  saveSettings: saveSettings, clearTerm: clearTerm, showSheet: showSheet, setTermStarted: setTermStarted, setNoWaitlist: setNoWaitlist, setTheme: setTheme };
/* In the big window, every read and write goes through the panel, which owns the tracker. */
var RPC = { seq: 0, wait: {} };
function rpc(fn, args) {
  return new Promise(function (res, rej) {
    var id = ++RPC.seq; RPC.wait[id] = { res: res, rej: rej };
    Office.context.ui.messageParent(JSON.stringify({ id: id, fn: fn, args: args }));
    setTimeout(function () { if (RPC.wait[id]) { delete RPC.wait[id]; rej(new Error("The tracker didn't answer. Keep the Excel tab open, then try again.")); } }, 30000);
  });
}
function call(fn) { var args = [].slice.call(arguments, 1); return WINDOW ? rpc(fn, args) : BACK[fn].apply(null, args); }

/* ---------------- InSite paste parser ---------------- */
var HEADER_WORDS = /^(student\s*name|name|student\s*id|id|preferred\s*e-?mail|e-?mail|academic\s*program|program|waitlist(ed)?|rank|position|status|date|time|phone|class|level|units?|grade|#)$/i;
function looksLikeName(c) {
  if (!/[a-z]/i.test(c) || c.length < 3 || c.length > 60) return false;
  if (HEADER_WORDS.test(c)) return false;
  if (/^[A-Z0-9]+([.\-][A-Z0-9]+)+$/.test(c)) return false;      /* program codes like AAT.PSY.D */
  if (/^[A-Z]{4,}$/.test(c)) return false;                         /* NONCREDIT */
  if (/\d/.test(c)) return false;
  if (/@/.test(c)) return false;
  return true;
}
function cleanName(c) {
  c = c.replace(/\s+/g, " ").trim();
  if (c.indexOf(",") > 0) { var p = c.split(","); c = (p.slice(1).join(" ").trim() + " " + p[0].trim()).trim(); }
  return c;
}
function parseInsite(text) {
  var cells = [];
  String(text || "").replace(/\r/g, "").split("\n").forEach(function (line) {
    line.split("\t").forEach(function (c) { c = c.replace(/^"+|"+$/g, "").trim(); if (c) cells.push(c); });
  });
  var out = [], cur = null, name = null, mail = null, sinceId = 0;
  cells.forEach(function (c) {
    if (/^\d{7}$/.test(c)) {
      cur = { name: name ? cleanName(name) : "", id: c, email: mail || "" }; out.push(cur); name = null; mail = null; sinceId = 0; return;
    }
    sinceId++;
    var em = c.match(/[^\s@<>()"]+@[^\s@<>()"]+\.[a-z]{2,}/i);
    if (em && c.replace(em[0], "").trim().length < 3) {
      if (cur && !cur.email && !name) cur.email = em[0].toLowerCase(); else mail = em[0].toLowerCase();
      return;
    }
    if (!name && looksLikeName(c)) name = c;
  });
  return out;
}

/* ---------------- derived state ---------------- */
function reqsFor(sec) { return ST.d.reqs.filter(function (r) { return r.sec === sec; }); }
function waitingFor(sec) {
  return reqsFor(sec).filter(function (r) { return r.status === "Waiting"; })
    .sort(function (a, b) { return (a.pos || 999) - (b.pos || 999) || a.order - b.order; });
}
function invitedFor(sec) { return reqsFor(sec).filter(function (r) { return r.status === "Invited"; }); }
function doneFor(sec) { return reqsFor(sec).filter(function (r) { return !ACTIVE[r.status]; }); }
function insiteCount(sec) { return reqsFor(sec).filter(function (r) { return r.source === "InSite waitlist"; }).length; }
function noWaitlist() { return ST.d.noWaitlist || []; }
function waitlistDone(sec) { return insiteCount(sec) > 0 || noWaitlist().indexOf(sec) >= 0; }
function addPeriodOver() {
  var t = today();
  return ST.d.secs.length > 0 && ST.d.secs.every(function (s) { return s.closed || (s.last && s.last < t); });
}
function emailTag(r) {
  if (!r.email) return '<span class="tag warn">No email on file</span>';
  if (r.status !== r.sent) return '<span class="tag">Email going out</span>';
  return "";
}

/* ---------------- render ---------------- */
function render() {
  var app = $("#app");
  if (!ST.d) { app.innerHTML = viewNotTracker(); return; }
  if (!WINDOW && !ST.inPanel) { app.innerHTML = viewLauncher(); return; }
  var v = ST.view;
  if (!ST.d.theme && !v) v = "theme";
  if (!v) v = ST.d.started ? "main" : "setup";
  var html = v === "theme" ? viewTheme() : v === "settings" ? viewSettings() : v === "clear" ? viewClear() : v === "setup" ? viewSetup() : viewMain();
  app.innerHTML = html + '<p class="fresh">Up to date as of ' + fmtTime(ST.fresh) + '. <button class="linkish" data-act="refresh">Refresh</button></p>';
  var f = app.querySelector("[autofocus]"); if (f) f.focus();
}
function header(title, sub, back) {
  return '<div class="top"><div><h1>' + esc(title) + '</h1>' + (sub ? '<div class="sub">' + sub + '</div>' : "") + '</div>' +
    (back ? '<button class="iconbtn" data-act="go" data-v="' + back + '">Close</button>' :
      WINDOW ? '<button class="iconbtn" data-act="closewin">Close the window</button>' : "") + "</div>";
}
function viewNotTracker() {
  return header("Waitlist Tool") + '<div class="card"><p>This file isn\'t a Waitlist Tracker, so there\'s nothing for the tool to show here.</p>' +
    '<p class="muted small">Open <b>Waitlist Tracker.xlsx</b> from the <b>Waitlist Tracker</b> folder in your OneDrive. The panel opens there on its own.</p>' +
    '<button class="btn" data-act="refresh">Check again</button></div>';
}

/* ----- setup ----- */
function setupStep() {
  if (ST.step) return ST.step;
  if (!ST.d.secs.length) return 1;
  if (!ST.d.secs.every(function (s) { return waitlistDone(s.sec); })) return 2;
  return 3;
}
function viewSetup() {
  if (!ST.step) ST.step = setupStep();
  var s = ST.step;
  var bars = [1, 2, 3].map(function (n) { return '<span class="' + (n === s ? "on" : n < s ? "done" : "") + '"></span>'; }).join("");
  var body = s === 1 ? stepSections() : s === 2 ? stepWaitlists() : stepStart();
  return '<div class="setupwrap">' + header("Set up this term", "Step " + s + " of 3") + '<div class="steps" aria-hidden="true">' + bars + "</div>" + body + "</div>";
}
function sectionForm(prefill) {
  prefill = prefill || {};
  return '<form class="card hot" data-form="section"><h3>' + (prefill.sec ? "Change section " + esc(prefill.sec) : "Add a section") + "</h3>" +
    (prefill.sec ? '<input type="hidden" name="orig" value="' + esc(prefill.sec) + '">' :
      '<div class="field"><label for="f-sec">Section number</label><input id="f-sec" name="sec" type="text" inputmode="numeric" autocomplete="off" autofocus placeholder="2982"><span class="hint">The number InSite shows for the section.</span></div>') +
    '<div class="field"><label for="f-course">Course</label><input id="f-course" name="course" type="text" value="' + esc(prefill.course || "") + '" placeholder="ENGL C1001"' + (prefill.sec ? " autofocus" : "") + "></div>" +
    '<div class="field"><label for="f-last">Last day to add</label><input id="f-last" name="last" type="date" value="' + (prefill.last ? isoDate(prefill.last) : "") + '"><span class="hint">After this day, students still waiting get your final email and the section closes.</span></div>' +
    '<p class="err" data-err></p><div class="row"><button class="btn pri" type="submit">' + (prefill.sec ? "Save changes" : "Add section") + '</button><button class="btn" type="button" data-act="cancelform">Cancel</button></div></form>';
}
function isoDate(d) { function p(n) { return (n < 10 ? "0" : "") + n; } return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()); }
function stepSections() {
  var secs = ST.d.secs;
  var list = secs.length ? '<ul class="list">' + secs.map(function (s) {
    var n = reqsFor(s.sec).length;
    return '<li><div class="grow"><div class="who">' + esc(s.sec) + '</div><div class="facts">' + esc(s.course || "No course name") + " · last day to add " + (s.last ? fmtDay(s.last) : "not set") + '</div></div>' +
      '<button class="btn sm" data-act="editsec" data-sec="' + esc(s.sec) + '">Change</button>' +
      (n ? "" : '<button class="btn sm" data-act="delsec" data-sec="' + esc(s.sec) + '" aria-label="Remove section ' + esc(s.sec) + '">Remove</button>') + "</li>";
  }).join("") + "</ul>" : '<p class="empty">No sections yet.</p>';
  var form = ST.form && ST.form.kind === "section" ? sectionForm(ST.form.pre) : "";
  return '<div class="card"><h2>Your sections</h2><p class="muted small">Add each section that uses the waitlist, one at a time.</p>' + list +
    (form ? "" : '<div class="row" style="margin-top:.6rem"><button class="btn' + (secs.length ? "" : " pri") + '" data-act="newsec">Add a section</button></div>') + "</div>" + form +
    '<div class="row end"><button class="btn pri" data-act="step" data-n="2"' + (secs.length ? "" : " disabled") + ">Next: add the InSite waitlists</button></div>";
}
function pasteCard(sec) {
  var p = ST.paste[sec] || { text: "", rows: null, manual: false };
  var rows = p.rows || [];
  var missing = rows.filter(function (r) { return !r.email; }).length;
  var prev = rows.length ? '<div class="preview"><ul class="list">' + rows.map(function (r, i) {
    return '<li><span class="pos">' + (i + 1) + '</span><div class="grow"><div class="who">' + esc(r.name || "(no name found)") + '</div><div class="facts">ID ' + esc(r.id) + "</div>" +
      (r.email ? '<div class="facts">' + esc(r.email) + "</div>" :
        '<label class="small" for="em-' + i + '" style="margin-top:.3rem">Email (not found in the paste)</label><input id="em-' + i + '" type="email" data-email="' + i + '" data-sec="' + esc(sec) + '" placeholder="student@insite.4cd.edu">') +
      '</div><button class="btn sm" data-act="droprow" data-sec="' + esc(sec) + '" data-i="' + i + '" aria-label="Leave ' + esc(r.name) + ' out">Leave out</button></li>';
  }).join("") + "</ul></div>" : "";
  var parsedNone = p.text && !rows.length;
  return '<div class="raise stack">' +
    '<ol class="how"><li>In <a href="' + INSITE + '" target="_blank" rel="noopener">InSite</a>, open the <b>Classes</b> tile, then <b>Multi-Purpose Roster</b> for section ' + esc(sec) + ".</li>" +
    "<li>Open the waitlist. Select the whole list and copy it (Ctrl+C).</li><li>Click in the box below and paste (Ctrl+V).</li></ol>" +
    '<label for="paste-' + esc(sec) + '">InSite waitlist for ' + esc(sec) + '</label><textarea id="paste-' + esc(sec) + '" data-paste="' + esc(sec) + '" autofocus placeholder="Paste here">' + esc(p.text) + "</textarea>" +
    (parsedNone ? '<p class="err">No student IDs found in what you pasted. Copy the list again, or add the students one at a time below.</p>' : "") +
    (rows.length ? '<p><b>' + plural(rows.length, "student") + " found</b>, in InSite order. Check the names, then add them.</p>" : "") + prev +
    (missing ? '<p class="err">' + plural(missing, "student") + " without an email won't get any emails. Type the email in, or leave them out.</p>" : "") +
    (rows.length ? '<p class="small muted">Each student gets an email with their place in line within about 5 minutes.</p>' : "") +
    '<div class="row"><button class="btn pri" data-act="addpaste" data-sec="' + esc(sec) + '"' + (rows.length && !missing ? "" : " disabled") + ">Add " + (rows.length ? plural(rows.length, "student") : "students") + '</button><button class="btn" data-act="closepaste" data-sec="' + esc(sec) + '">Cancel</button></div>' +
    (p.manual ? manualForm(sec) : '<button class="linkish" data-act="manual" data-sec="' + esc(sec) + '">Paste not working? Add a student by hand</button>') + "</div>";
}
function manualForm(sec) {
  return '<form class="stack" data-form="manual" data-sec="' + esc(sec) + '"><h3>Add a student by hand</h3>' +
    '<div class="field"><label for="m-name">Name</label><input id="m-name" name="name" type="text" autofocus></div>' +
    '<div class="field"><label for="m-id">Student ID</label><input id="m-id" name="id" type="text" inputmode="numeric"></div>' +
    '<div class="field"><label for="m-email">Email</label><input id="m-email" name="email" type="email"></div>' +
    '<p class="err" data-err></p><div class="row"><button class="btn pri" type="submit">Add to the list</button></div>' +
    '<p class="small muted">They go after the students already on the list. Add them in InSite order.</p></form>';
}
function stepWaitlists() {
  var cards = ST.d.secs.map(function (s) {
    var n = insiteCount(s.sec), none = noWaitlist().indexOf(s.sec) >= 0, open = !!ST.paste[s.sec];
    var status = n ? '<span class="tag ok">' + plural(n, "student") + " added</span>" : none ? '<span class="tag ok">No one on the InSite waitlist</span>' : '<span class="tag warn">Not added yet</span>';
    return '<div class="card' + (open ? " hot" : "") + '"><div class="row" style="justify-content:space-between"><h3>' + esc(s.sec) + ' <span class="muted small">' + esc(s.course) + "</span></h3>" + status + "</div>" +
      (open ? pasteCard(s.sec) : '<div class="row" style="margin-top:.5rem"><button class="btn' + (n || none ? "" : " pri") + '" data-act="openpaste" data-sec="' + esc(s.sec) + '">' + (n ? "Paste more from InSite" : "Paste the InSite waitlist") + "</button>" +
        (n || none ? "" : '<button class="linkish" data-act="nolist" data-sec="' + esc(s.sec) + '">InSite shows no one waiting</button>') +
        (none ? '<button class="linkish" data-act="undolist" data-sec="' + esc(s.sec) + '">Undo</button>' : "") + "</div>") + "</div>";
  }).join("");
  var ready = ST.d.secs.every(function (s) { return waitlistDone(s.sec); });
  return '<p class="muted small" style="margin-bottom:.8rem">One section at a time. The InSite waitlist sets the order: these students come first, then anyone who asks through your form.</p>' + cards +
    '<div class="row" style="justify-content:space-between"><button class="btn" data-act="step" data-n="1">Back</button><button class="btn pri" data-act="step" data-n="3"' + (ready ? "" : " disabled") + ">Next: start the term</button></div>" +
    (ready ? "" : '<p class="small muted" style="margin-top:.5rem">Next turns on when every section has its InSite waitlist, or is marked as having no one waiting.</p>');
}
function stepStart() {
  var lines = ST.d.secs.map(function (s) {
    return '<li><div class="grow"><div class="who">' + esc(s.sec) + ' <span class="muted small">' + esc(s.course) + '</span></div><div class="facts">' + plural(waitingFor(s.sec).length, "student") + " waiting · last day to add " + (s.last ? fmtDay(s.last) : "not set") + "</div></div></li>";
  }).join("");
  var noLast = ST.d.secs.filter(function (s) { return !s.last; }).length;
  return '<div class="card"><h2>Ready for the add period</h2><ul class="list">' + lines + "</ul>" +
    (noLast ? '<p class="err">' + plural(noLast, "section") + " has no last day to add. Without one, the section never closes. Go back to step 1 to set it.</p>" : "") +
    '<p class="small muted">After you start, this panel shows each section\'s line. When a seat opens, it tells you who\'s next.</p>' +
    '<div class="row" style="justify-content:space-between"><button class="btn" data-act="step" data-n="2">Back</button><button class="btn pri" data-act="start">Start the term</button></div></div>';
}

/* ----- main ----- */
function viewMain() {
  var d = ST.d, sec = ST.sec;
  var sub = addPeriodOver() ? "The add period is over" : "Add period · started " + esc(d.started);
  var pills = d.secs.length > 1 ? '<div class="pills" role="group" aria-label="Section">' + d.secs.map(function (s) {
    return '<button class="pill" aria-pressed="' + (s.sec === sec) + '" data-act="sec" data-sec="' + esc(s.sec) + '">' + esc(s.sec) + '<span class="n">' + waitingFor(s.sec).length + "</span></button>";
  }).join("") + "</div>" : "";
  var over = addPeriodOver() ? '<div class="banner ok">Every section is past its last day to add. Students still waiting got your final email. When next term\'s waitlists are up, clear this term below.</div>' : "";
  return header("Waitlist Tool", sub) + over + pills + (sec ? sectionView(sec) : '<p class="empty">No sections.</p>') +
    '<div class="foot"><button class="linkish" data-act="openpaste" data-sec="' + esc(sec || "") + '">Paste more from InSite</button>' +
    '<button class="linkish" data-act="newsec">Add a section</button><button class="linkish" data-act="go" data-v="settings">Your details</button>' +
    '<button class="linkish" data-act="emails">Change the student emails</button><button class="linkish" data-act="go" data-v="theme">Theme</button><button class="linkish" data-act="go" data-v="clear">Clear last term</button></div>';
}
function sectionView(sec) {
  var s = ST.d.secs.filter(function (x) { return x.sec === sec; })[0];
  var w = waitingFor(sec), inv = invitedFor(sec), done = doneFor(sec);
  var head = '<div class="row" style="justify-content:space-between;margin-bottom:.6rem"><div><h2 style="margin:0">' + esc(sec) + ' <span class="muted" style="font-weight:500">' + esc(s.course) + "</span></h2>" +
    '<div class="facts">' + (s.closed ? "Closed · final emails sent" : "Last day to add " + (s.last ? fmtDay(s.last) : "not set")) + " · " + w.length + " waiting · " + inv.length + " invited</div></div>" +
    '<button class="btn sm" data-act="editsec" data-sec="' + esc(sec) + '">Change</button></div>';
  var form = ST.form && ST.form.kind === "section" ? sectionForm(ST.form.pre) : "";
  var paste = ST.paste[sec] ? '<div class="card hot"><h3>Add from the InSite waitlist</h3>' + pasteCard(sec) + "</div>" : "";
  return head + form + paste + '<div class="cols"><div>' + nextCard(sec, w, s) + invitedCard(inv) + "</div><div>" + waitingCard(w) + doneCard(done) + "</div></div>";
}
function confirmBox(key, text, yes, act, extra, danger) {
  if (ST.open !== key) return "";
  return '<div class="confirm"><p>' + text + '</p><div class="row"><button class="btn ' + (danger ? "danger" : "pri") + '" data-act="' + act + '" data-key="' + esc(extra) + '" autofocus>' + yes + '</button><button class="btn" data-act="cancel">Cancel</button></div></div>';
}
function nextCard(sec, w, s) {
  if (s.closed) return "";
  var n = w[0];
  if (!n) return '<div class="card"><h3>Seat open?</h3><p class="empty">No one is waiting in ' + esc(sec) + ". New form requests show up here within about 5 minutes.</p></div>";
  var k = "inv:" + n.key;
  return '<div class="card hot"><div class="kicker">When a seat opens</div><h3 style="margin-top:.3rem">Next in line: #' + (n.pos || 1) + "</h3>" +
    '<div class="who">' + esc(n.name) + '</div><div class="facts">' + esc(n.source === "InSite waitlist" ? "InSite waitlist" : "Asked through your form") + " · " + esc(n.email) + "</div>" + (emailTag(n) ? "<div>" + emailTag(n) + "</div>" : "") +
    '<div class="idbox"><span class="small muted">ID</span><b>' + esc(n.id) + '</b><button class="btn sm" data-act="copy" data-text="' + esc(n.id) + '">Copy ID</button></div>' +
    '<ol class="how"><li>In <a href="' + INSITE + '" target="_blank" rel="noopener">InSite</a>, open <b>Classes</b>, then <b>Multi-Purpose Roster</b> for ' + esc(sec) + ", and give this ID an add authorization.</li><li>Then come back and click the button.</li></ol>" +
    (ST.open === k ? "" : '<button class="btn pri wide" data-act="ask" data-key="' + k + '">I sent ' + esc(first(n.name)) + " the add authorization</button>") +
    confirmBox(k, "Mark " + esc(n.name) + " as invited? They get an email within about 5 minutes saying they have " + ST.d.hours + " hours to register.", "Yes, mark invited", "invite", n.key) +
    (ST.open === "off:" + n.key ? confirmBox("off:" + n.key, "Take " + esc(n.name) + " off the list? They get an email saying they're off the waitlist, and everyone behind them moves up.", "Yes, take them off", "off", n.key, true) :
      ST.open === k ? "" : '<p style="margin:.6rem 0 0"><button class="linkish" data-act="ask" data-key="off:' + esc(n.key) + '">Take ' + esc(first(n.name)) + " off the list instead</button></p>") + "</div>";
}
function invitedCard(inv) {
  if (!inv.length) return "";
  var now = new Date();
  return '<div class="card"><h3>Invited</h3><ul class="list">' + inv.map(function (r) {
    var due = r.invited ? new Date(r.invited.getTime() + ST.d.hours * 36e5) : null;
    var late = due && due < now;
    var when = !r.invited ? '<span class="tag">Invite email going out</span>' : late ? '<span class="tag warn">Window ended ' + fmtWhen(due) + "</span>" : '<span class="tag">Has until ' + fmtWhen(due) + "</span>";
    var kr = "reg:" + r.key, kn = "nor:" + r.key;
    return '<li><div class="grow"><div class="who">' + esc(r.name) + '</div><div class="facts">ID ' + esc(r.id) + "</div><div>" + when + "</div>" +
      (ST.open === kr || ST.open === kn ? "" : '<div class="row" style="margin-top:.45rem"><button class="btn sm pri" data-act="ask" data-key="' + kr + '">Registered</button><button class="btn sm" data-act="ask" data-key="' + kn + '">Didn\'t register</button></div>') +
      confirmBox(kr, "Mark " + esc(r.name) + " as enrolled? They come off the waitlist. No email goes to them.", "Yes, enrolled", "registered", r.key) +
      confirmBox(kn, "Take " + esc(r.name) + " off the list? They get an email saying the seat went to the next student. Revoke their add authorization in InSite if you haven't.", "Yes, take them off", "noreg", r.key, true) +
      "</div></li>";
  }).join("") + "</ul></div>";
}
function waitingCard(w) {
  if (w.length < 2) return "";
  return '<div class="card"><h3>Waiting</h3><ul class="list">' + w.slice(1).map(function (r) {
    var k = "off:" + r.key;
    return '<li><span class="pos">#' + (r.pos || "") + '</span><div class="grow"><div class="who">' + esc(r.name) + '</div><div class="facts">ID ' + esc(r.id) + " · " + (r.source === "InSite waitlist" ? "InSite" : "Form") + "</div>" + emailTag(r) +
      confirmBox(k, "Take " + esc(r.name) + " off the list? They get an email saying they're off the waitlist, and everyone behind them moves up.", "Yes, take them off", "off", r.key, true) + "</div>" +
      (ST.open === k ? "" : '<button class="btn sm" data-act="ask" data-key="' + k + '">Take off</button>') + "</li>";
  }).join("") + "</ul></div>";
}
function doneCard(done) {
  if (!done.length) return "";
  var label = { Enrolled: "Enrolled", Withdrawn: "Left the list", Removed: "Taken off", Closed: "Closed" };
  return '<details class="fold card"><summary>Off the list (' + done.length + ")</summary><ul class=\"list\">" + done.map(function (r) {
    return '<li><div class="grow"><div class="who" style="font-size:1rem">' + esc(r.name) + '</div><div class="facts">' + esc(label[r.status] || r.status) + " · ID " + esc(r.id) + "</div></div></li>";
  }).join("") + "</ul></details>";
}

/* ----- theme ----- */
var THEMES = [
  { id: "ember", name: "Ember", ds: "Dark, with an orange accent.", sw: ["#0d0907", "#17110d", "#fd5a1e", "#f5ebd9"] },
  { id: "dvc", name: "DVC", ds: "Light, in DVC green.", sw: ["#f3f6f4", "#ffffff", "#1b6b3a", "#122219"] }
];
function viewTheme() {
  var cur = ST.d.theme || "";
  var first = !cur;
  return header(first ? "Pick a look" : "Theme", first ? "One quick choice before you start." : "", first ? null : "main") +
    '<div class="themes" role="group" aria-label="Theme">' + THEMES.map(function (t) {
      return '<button class="themecard" aria-pressed="' + (cur === t.id) + '" data-act="settheme" data-t="' + t.id + '"><span class="sw">' +
        t.sw.map(function (c) { return '<span style="background:' + c + '"></span>'; }).join("") + '</span><span class="nm">' + t.name + '</span><span class="ds">' + t.ds + "</span></button>";
    }).join("") + "</div>" + '<p class="small muted">You can change this any time with <b>Theme</b> at the bottom of the tool.</p>';
}

/* ----- settings, clear ----- */
function viewSettings() {
  var s = ST.d.set;
  function f(id, label, val, hint, type) {
    return '<div class="field"><label for="s-' + id + '">' + label + "</label>" + (type === "area" ? '<textarea id="s-' + id + '" name="' + id + '">' + esc(val) + "</textarea>" :
      '<input id="s-' + id + '" name="' + id + '" type="' + (type || "text") + '" value="' + esc(val) + '">') + (hint ? '<span class="hint">' + hint + "</span>" : "") + "</div>";
  }
  return header("Your details", "", "main") + '<form class="card" data-form="settings">' +
    f("TeacherName", "Your name as students see it", str(s.TeacherName)) +
    f("TeacherEmail", "Where your alerts go", str(s.TeacherEmail), "Leave blank to use your school email.", "email") +
    f("InviteWindowHours", "Hours an invited student has to register", str(s.InviteWindowHours) || "24", "", "number") +
    f("Signature", "Signature on every student email", str(s.Signature), "", "area") +
    f("FinalNote", "Note for students who don't get a seat", str(s.FinalNote), "", "area") +
    '<p class="err" data-err></p><div class="row"><button class="btn pri" type="submit">Save</button><button class="btn" type="button" data-act="go" data-v="main">Cancel</button></div></form>';
}
function viewClear() {
  var n = ST.d.reqs.length, m = ST.d.secs.length;
  return header("Clear last term", "", "main") + '<div class="card"><p>This removes all ' + plural(m, "section") + " and all " + plural(n, "student") + " from the tracker, so you can set up the new term.</p>" +
    '<p class="small muted">No emails go out. Your form, your email wording and your details stay. If you clear by mistake, OneDrive\'s version history can bring the file back (File, then Info, then Version History).</p>' +
    '<div class="row"><button class="btn danger" data-act="doclear">Yes, clear last term</button><button class="btn" data-act="go" data-v="main">Cancel</button></div></div>';
}

/* ---------------- actions ---------------- */
function run(promise, okMsg) {
  ST.busy = true;
  return promise.then(function (r) { ST.open = null; if (okMsg) toast(typeof okMsg === "function" ? okMsg(r) : okMsg); return load(); })
    .catch(function (e) { toast("That didn't save: " + (e && e.message ? e.message : e), true); })
    .then(function () { ST.busy = false; render(); });
}
function findReq(key) { return ST.d.reqs.filter(function (r) { return r.key === key; })[0]; }
var ACTIONS = {
  refresh: function () { return load().then(render); },
  go: function (el) { ST.view = el.dataset.v; ST.open = null; ST.form = null; render(); window.scrollTo(0, 0); },
  step: function (el) { ST.step = +el.dataset.n; ST.form = null; render(); window.scrollTo(0, 0); },
  sec: function (el) { ST.sec = el.dataset.sec; ST.open = null; render(); },
  ask: function (el) { ST.open = el.dataset.key; render(); },
  cancel: function () { ST.open = null; render(); },
  copy: function (el) {
    var t = el.dataset.text, done = function () { toast("Copied " + t + "."); };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(t).then(done, fallback); else fallback();
    function fallback() { var a = document.createElement("textarea"); a.value = t; document.body.appendChild(a); a.select(); try { document.execCommand("copy"); done(); } catch (e) { toast("Select the ID and press Ctrl+C.", true); } a.remove(); }
  },
  invite: function (el) { var r = findReq(el.dataset.key); run(call("updateRequest", r.key, { Status: "Invited", OnDeck: "-" }), r.name + " is marked invited. Their email goes out within about 5 minutes."); },
  registered: function (el) { var r = findReq(el.dataset.key); run(call("updateRequest", r.key, { Status: "Enrolled", OnDeck: "-" }), r.name + " is enrolled."); },
  noreg: function (el) { var r = findReq(el.dataset.key); run(call("updateRequest", r.key, { Status: "Removed", OnDeck: "-" }), r.name + " is off the list. The next student is at the top."); },
  off: function (el) { var r = findReq(el.dataset.key); run(call("updateRequest", r.key, { Status: "Removed", OnDeck: "-" }), r.name + " is off the list."); },
  newsec: function () { ST.form = { kind: "section", pre: null }; if (ST.view === "main" || (ST.d.started && !ST.view)) ST.view = "main"; render(); },
  editsec: function (el) { var s = ST.d.secs.filter(function (x) { return x.sec === el.dataset.sec; })[0]; ST.form = { kind: "section", pre: s }; render(); },
  delsec: function (el) { run(call("editSection", el.dataset.sec, null), "Section " + el.dataset.sec + " removed."); },
  cancelform: function () { ST.form = null; render(); },
  openpaste: function (el) { var s = el.dataset.sec || ST.sec; if (!s) return; ST.paste[s] = { text: "", rows: null, manual: false }; ST.sec = s; render(); },
  closepaste: function (el) { delete ST.paste[el.dataset.sec]; render(); },
  manual: function (el) { ST.paste[el.dataset.sec].manual = true; render(); },
  droprow: function (el) { var p = ST.paste[el.dataset.sec]; p.rows.splice(+el.dataset.i, 1); render(); },
  addpaste: function (el) {
    var sec = el.dataset.sec, rows = ST.paste[sec].rows;
    run(call("addStudents", sec, rows).then(function (r) { delete ST.paste[sec]; return r; }), function (r) {
      return plural(r.added, "student") + " added to " + sec + "." + (r.skipped ? " " + plural(r.skipped, "student was", "students were") + " already on the list." : "") + (r.added ? " Their emails go out within about 5 minutes." : "");
    });
  },
  nolist: function (el) { run(call("setNoWaitlist", noWaitlist().concat([el.dataset.sec]))); },
  undolist: function (el) { run(call("setNoWaitlist", noWaitlist().filter(function (x) { return x !== el.dataset.sec; }))); },
  start: function () {
    run(call("setTermStarted", fmtDay(new Date()))
      .then(function () { ST.step = null; ST.view = "main"; }), "The term is started. This panel now runs the add period.");
  },
  emails: function () {
    call("showSheet", "Emails").then(function () { toast("The Emails tab is open on the left. Change the yellow cells; a blank cell uses the built-in wording. It hides again the next time you open the file."); })
      .catch(function (e) { toast("Couldn't open the Emails tab: " + (e.message || e), true); });
  },
  doclear: function () { run(call("clearTerm").then(function () { ST.view = null; ST.step = 1; ST.sec = null; }), "Last term is cleared. Set up the new term."); }
};

document.addEventListener("click", function (e) {
  var el = e.target.closest("[data-act]");
  if (!el || el.disabled || ST.busy) return;
  e.preventDefault();
  ACTIONS[el.dataset.act](el);
});
document.addEventListener("keydown", function (e) {
  if (e.key === "Escape" && (ST.open || ST.form)) { ST.open = null; ST.form = null; render(); }
});
document.addEventListener("input", function (e) {
  var t = e.target;
  if (t.dataset.paste) {
    var sec = t.dataset.paste, p = ST.paste[sec];
    p.text = t.value; p.rows = parseInsite(t.value);
    clearTimeout(p.timer);
    p.timer = setTimeout(function () { var pos = t.selectionStart; render(); var nt = document.querySelector('[data-paste="' + sec + '"]'); if (nt) { nt.focus(); nt.selectionStart = nt.selectionEnd = pos; } }, 250);
  }
  if (t.dataset.email) {
    var row = ST.paste[t.dataset.sec].rows[+t.dataset.email];
    row.typed = t.value.trim();
  }
});
document.addEventListener("change", function (e) {
  var t = e.target;
  if (t.dataset.email) {
    var row = ST.paste[t.dataset.sec].rows[+t.dataset.email], v = t.value.trim();
    if (/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(v)) { row.email = v.toLowerCase(); render(); }
  }
});
document.addEventListener("submit", function (e) {
  e.preventDefault();
  var f = e.target, kind = f.dataset.form, err = f.querySelector("[data-err]");
  function bad(m) { err.textContent = m; }
  var v = function (n) { var x = f.elements[n]; return x ? x.value.trim() : ""; };
  if (kind === "section") {
    var orig = v("orig"), sec = orig || v("sec"), course = v("course"), last = v("last");
    if (!orig) {
      if (!/^\d{3,6}$/.test(sec)) return bad("Type the section number, digits only (like 2982).");
      if (ST.d.secs.some(function (s) { return s.sec === sec; })) return bad("Section " + sec + " is already on your list.");
    }
    if (!last) return bad("Pick the last day to add. It's in InSite or your college's calendar.");
    ST.form = null;
    var p = orig ? call("editSection", orig, { Course: course, "Last day to add": last }) : call("addSection", sec, course, last);
    run(p.then(function () { if (!orig && ST.d.started) ST.sec = sec; }), orig ? "Section " + sec + " saved." : "Section " + sec + " added.");
  } else if (kind === "manual") {
    var s = f.dataset.sec, name = v("name"), id = v("id"), email = v("email");
    if (!name) return bad("Type the student's name.");
    if (!/^\d{7}$/.test(id)) return bad("The student ID is 7 digits.");
    if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(email)) return bad("Type the student's email.");
    run(call("addStudents", s, [{ name: name, id: id, email: email.toLowerCase() }]).then(function (r) { ST.paste[s].manual = false; return r; }),
      function (r) { return r.added ? name + " added to " + s + ". Their email goes out within about 5 minutes." : name + " is already on the list for " + s + "."; });
  } else if (kind === "settings") {
    var hrs = v("InviteWindowHours");
    if (!/^\d+$/.test(hrs) || +hrs < 1) return bad("Hours must be a whole number, like 24.");
    run(call("saveSettings", { TeacherName: v("TeacherName"), TeacherEmail: v("TeacherEmail"), InviteWindowHours: +hrs, Signature: f.elements.Signature.value, FinalNote: f.elements.FinalNote.value })
      .then(function () { ST.view = "main"; }), "Your details are saved.");
  }
});

/* ---------------- the big window ---------------- */
var DLG = null;
function openWindow() {
  if (DLG) return;
  var url = location.href.split("?")[0].replace(/taskpane\.html$/, "taskpane.html") + "?mode=window&v=" + Date.now();
  Office.context.ui.displayDialogAsync(url, { height: 94, width: 96, displayInIframe: true }, function (res) {
    if (res.status !== Office.AsyncResultStatus.Succeeded) {
      ST.winErr = "The window didn't open (" + (res.error && res.error.message || "unknown reason") + "). You can use the tool here in the panel.";
      render(); return;
    }
    DLG = res.value; ST.winErr = null; render();
    DLG.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
      var m; try { m = JSON.parse(arg.message); } catch (e) { return; }
      if (m.fn === "close") { DLG.close(); DLG = null; load().then(render); return; }
      var f = BACK[m.fn];
      var p = f ? Promise.resolve().then(function () { return f.apply(null, m.args || []); }) : Promise.reject(new Error("Unknown request " + m.fn));
      p.then(function (r) { reply({ id: m.id, result: r === undefined ? null : r }); if (m.fn !== "readRaw") load().then(render); },
             function (e) { reply({ id: m.id, err: (e && e.message) || String(e) }); });
    });
    DLG.addEventHandler(Office.EventType.DialogEventReceived, function () { DLG = null; load().then(render); });
  });
}
function reply(o) { try { DLG && DLG.messageChild(JSON.stringify(o)); } catch (e) {} }
function viewLauncher() {
  var d = ST.d, sub = d.started ? (addPeriodOver() ? "The add period is over" : "Add period · started " + esc(d.started)) : "Not set up for this term yet";
  var lines = d.secs.map(function (s) {
    return '<li><div class="grow"><div class="who">' + esc(s.sec) + ' <span class="muted small">' + esc(s.course) + '</span></div><div class="facts">' + waitingFor(s.sec).length + " waiting · " + invitedFor(s.sec).length + " invited</div></div></li>";
  }).join("");
  return header("Waitlist Tool", sub) +
    (ST.winErr ? '<div class="banner">' + esc(ST.winErr) + "</div>" : "") +
    '<div class="card">' + (DLG ? '<p>The Waitlist Tool is open in its own window.</p>' : '<p>The Waitlist Tool opens in its own window, over this spreadsheet.</p>') +
    '<button class="btn pri wide" data-act="openwin"' + (DLG ? " disabled" : "") + ">" + (DLG ? "Window is open" : "Open the Waitlist Tool") + "</button>" +
    (lines ? '<ul class="list" style="margin-top:.8rem">' + lines + "</ul>" : "") + "</div>" +
    '<p><button class="linkish" data-act="inpanel">Use it here in the panel instead</button></p>';
}
ACTIONS.settheme = function (el) {
  var t = el.dataset.t, wasFirst = !ST.d.theme;
  applyTheme(t);
  run(call("setTheme", t).then(function () { if (wasFirst || ST.view === "theme") ST.view = null; }));
};
ACTIONS.openwin = function () { openWindow(); };
ACTIONS.inpanel = function () { ST.inPanel = true; render(); };
ACTIONS.closewin = function () { Office.context.ui.messageParent(JSON.stringify({ fn: "close" })); };

/* ---------------- start ---------------- */
Office.onReady(function (info) {
  if (WINDOW) {
    document.body.classList.add("window");
    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, function (arg) {
      var m; try { m = JSON.parse(arg.message); } catch (e) { return; }
      var w = RPC.wait[m.id]; if (!w) return; delete RPC.wait[m.id];
      m.err ? w.rej(new Error(m.err)) : w.res(m.result);
    }, function () {
      load().then(render).catch(function (e) { $("#app").innerHTML = '<div class="card"><p>The window couldn\'t reach the tracker: ' + esc(e.message || e) + '</p><button class="btn" data-act="refresh">Try again</button></div>'; });
    });
    setInterval(function () {
      if (ST.busy || ST.open || ST.form || Object.keys(ST.paste).length || document.hidden) return;
      load().then(render).catch(function () {});
    }, 30000);
    return;
  }
  if (info.host !== Office.HostType.Excel) { $("#app").innerHTML = "<p>Open this inside Excel.</p>"; return; }
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.9")) { $("#app").innerHTML = "<p>This Excel is too old for the Waitlist Tool. Use Excel on the web.</p>"; return; }
  try {
    if (Office.context.requirements.isSetSupported("TaskPaneApi", "1.1")) Office.extensionLifeCycle.taskpane.setWidth(350);
  } catch (e) {}
  tidy().then(load).then(function () {
    if (ST.d && !docSetting("Office.AutoShowTaskpaneWithDocument")) docSetting("Office.AutoShowTaskpaneWithDocument", true);
    render();
    if (ST.d && Office.context.requirements.isSetSupported("DialogApi", "1.2")) openWindow();
  }).catch(function (e) { $("#app").innerHTML = '<div class="card"><p>The panel couldn\'t read the tracker: ' + esc(e.message || e) + '</p><button class="btn" data-act="refresh">Try again</button></div>'; });
  setInterval(function () {
    if (ST.busy || ST.open || ST.form || Object.keys(ST.paste).length || document.hidden) return;
    load().then(render).catch(function () {});
  }, 30000);
});
