/* Waitlist Tool panel. Reads and writes the tracker's tables (Requests, Sections, Settings).
   The Power Automate Engine sends every student email within about 5 minutes of a change. */
"use strict";
var INSITE = "https://selfservice.4cd.edu/Student/Student/Faculty?hideProxyDialog=false";
/* Place in line: students still waiting at or ahead of this row, plus anyone ahead who was added over the cap (Held)
   and is still invited or enrolled. */
var POS_F = '=IF(Requests[[#This Row],[Status]]="Waiting",COUNTIFS(Requests[Section],Requests[[#This Row],[Section]],Requests[Status],"Waiting",Requests[Order],"<="&Requests[[#This Row],[Order]])' +
  '+COUNTIFS(Requests[Section],Requests[[#This Row],[Section]],Requests[Held],"Yes",Requests[Status],"Invited",Requests[Order],"<"&Requests[[#This Row],[Order]])' +
  '+COUNTIFS(Requests[Section],Requests[[#This Row],[Section]],Requests[Held],"Yes",Requests[Status],"Enrolled",Requests[Order],"<"&Requests[[#This Row],[Order]]),"")';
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
function tip(t) { return ' data-tip="' + esc(t) + '"'; }
function toast(msg, bad, action) {
  document.querySelectorAll(".toast").forEach(function (x) { x.remove(); });
  var t = document.createElement("div"); t.className = "toast" + (bad ? " bad" : ""); t.setAttribute("role", "status");
  var span = document.createElement("span"); span.textContent = msg; t.appendChild(span);
  if (action) { var b = document.createElement("button"); b.className = "btn sm"; b.textContent = action.label; b.onclick = function () { t.remove(); action.fn(); }; t.appendChild(b); }
  document.body.appendChild(t); setTimeout(function () { t.remove(); }, action ? 20000 : bad ? 9000 : 5000);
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
    var em = ctx.workbook.tables.getItemOrNullObject("Emails"); em.load("name");
    return ctx.sync().then(function () {
      if (tbs.some(function (t) { return t.isNullObject; })) return { missing: true, url: fileUrl(), partial: tbs.some(function (t) { return !t.isNullObject; }) };
      if (!em.isNullObject) { names.push("Emails"); tbs.push(em); }
      var parts = tbs.map(function (t) {
        var h = t.getHeaderRowRange().load("values"), b = t.getDataBodyRange().load("values");
        return { h: h, b: b };
      });
      return ctx.sync().then(function () {
        var out = {};
        names.forEach(function (n, k) { out[n] = { cols: parts[k].h.values[0], rows: tableObjects(parts[k].h.values[0], parts[k].b.values) }; });
        out.noWaitlist = docSetting("wl.noWaitlist") || [];
        out.theme = docSetting("wl.theme") || "";
        out.formListDone = !!docSetting("wl.formListDone");
        out.multi = !!docSetting("wl.multi");
        out.url = fileUrl();
        var sIdx = names.indexOf("Sections"), need = ["Details", "Pair", "College"].filter(function (c) { return out.Sections.cols.indexOf(c) < 0; });
        need.forEach(function (c) { tbs[sIdx].columns.add(null, null, c); out.Sections.cols.push(c); out.Sections.rows.forEach(function (r) { r[c] = ""; }); });
        /* Older trackers: student emails still in an earlier built-in wording get the current wording. Edited emails are left alone. */
        var eIdx = names.indexOf("Emails");
        if (eIdx >= 0 && typeof EMAIL_PREVIOUS !== "undefined") {
          var ec = parts[eIdx].h.values[0], ek = ec.indexOf("Key"), emc = ec.indexOf("Message");
          if (ek >= 0 && emc >= 0) parts[eIdx].b.values.forEach(function (row, i) {
            var key = str(row[ek]), olds = EMAIL_PREVIOUS[key] || [], cur = String(row[emc] == null ? "" : row[emc]).replace(/\r/g, "").trim();
            if (!olds.some(function (o) { return o.trim() === cur; })) return;
            var nw = EMAIL_DEFAULTS.filter(function (e) { return e.key === key; })[0];
            if (!nw) return;
            tbs[eIdx].getDataBodyRange().getCell(i, emc).values = [[nw.message]];
            out.Emails.rows[i].Message = nw.message;
          });
        }
        /* Older trackers: add the Held column and the line formula that counts it. */
        var rIdx = names.indexOf("Requests");
        if (out.Requests.cols.indexOf("Held") < 0) {
          tbs[rIdx].columns.add(null, null, "Held"); out.Requests.cols.push("Held"); out.Requests.rows.forEach(function (r) { r.Held = ""; });
          var pc = parts[rIdx].h.values[0].indexOf("Position"), nr = parts[rIdx].b.values.length;
          if (pc >= 0 && nr) tbs[rIdx].getDataBodyRange().getColumn(pc).formulas = parts[rIdx].b.values.map(function () { return [POS_F]; });
        }
        var have = out.Settings.rows.map(function (r) { return str(r.Setting); });
        var add = SETTINGS_ROWS.filter(function (r) { return have.indexOf(r[0]) < 0; });
        if (!add.length) return out;
        /* Older trackers: add any Settings rows they're missing, at the end, in order. */
        add.forEach(function (r) { r = r.slice(); r[1] = ""; out.Settings.rows.push({ Setting: r[0], Value: "", "What it does": r[2] }); });
        tbs[names.indexOf("Settings")].rows.add(null, add.map(function (r) { return [r[0], "", r[2]]; }));
        return ctx.sync().then(function () { return out; });
      });
    });
  });
}
function fileUrl() { try { return decodeURIComponent(Office.context.document.url || ""); } catch (e) { return Office.context.document.url || ""; } }
function locationOk(u) { var p = String(u || "").split("?")[0]; try { p = decodeURIComponent(p); } catch (e) {} p = p.replace(/\+/g, " ").replace(/\\/g, "/"); return !p || /\/Waitlist Tracker\/Waitlist Tracker\.xlsx$/i.test(p); }
var SETTINGS_ROWS = [
  ["TeacherName", "", "Your name as students see it. Used when Signature is blank."],
  ["TeacherEmail", "", "Where your alerts go. Leave blank to use your school email."],
  ["InviteWindowHours", 24, "How long an invited student has to register."],
  ["AddFormLink", "", "Your Add Request form's link."],
  ["TrackerLink", "", "This file's link. Used in your alerts."],
  ["FinalNote", "", "Added where an email says {final}: the note for students who don't get a seat."],
  ["LastFormResponse", 0, "Robot memory: last form response added."],
  ["Signature", "", "Ends every student email."],
  ["TermStarted", "", "Robot memory: when you started this term. Blank = not set up yet."],
  ["PanelPending", "", "Robot memory: set when you change something, so emails go out on the next run."],
  ["PreviewRequested", "", "Robot memory: set when you ask for the preview emails. The next run sends them and clears it."]];
function load() { return (WINDOW ? rpc("readRaw", []) : readRaw()).then(applyRaw); }
function applyRaw(raw) {
    ST.missing = raw && raw.missing ? raw : null;
    if (!raw || raw.missing) { ST.d = null; ST.fresh = new Date(); return; }
    var set = {};
    raw.Settings.rows.forEach(function (r) { set[str(r.Setting)] = r.Value; });
    var secs = raw.Sections.rows.filter(function (r) { return str(r.Section); }).map(function (r) {
      return { sec: str(r.Section), course: str(r.Course), last: toDate(r["Last day to add"]), closed: str(r.FinalSent) === "Yes", details: str(r.Details), pair: str(r.Pair), college: str(r.College) };
    });
    var reqs = raw.Requests.rows.filter(function (r) { return str(r.Section) && str(r.Name); }).map(function (r) {
      return { key: str(r.Key), sec: str(r.Section), name: str(r.Name), id: str(r.StudentID), email: str(r.Email), source: str(r.Source),
        requested: toDate(r.Requested), status: str(r.Status), pos: r.Position === "" ? null : Number(r.Position), order: Number(r.Order) || 0,
        invited: toDate(r.Invited), sent: str(r.SentStatus), notes: str(r.Notes) };
    });
    ST.d = { set: set, secs: secs, reqs: reqs, hours: parseInt(set.InviteWindowHours, 10) || 24, started: str(set.TermStarted), noWaitlist: raw.noWaitlist || [], theme: raw.theme || "", url: raw.url || "", formListDone: !!raw.formListDone, multi: !!raw.multi,
      emails: raw.Emails ? raw.Emails.rows.map(function (r) { return { key: str(r.Key), subject: r.Subject == null ? "" : String(r.Subject), message: r.Message == null ? "" : String(r.Message) }; }) : null };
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
/* Sync a section with a fresh InSite paste: add anyone new (at the end of the line, by sync time)
   and quietly take off waiting InSite students who are no longer on InSite. */
function syncInsite(sec, list) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Requests"), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
    var removed = 0;
    return ctx.sync().then(function () {
      var cols = h.values[0], C = function (n) { return colIndex(cols, n); };
      var ids = list.map(function (x) { return x.id; }), note = "Not on the InSite waitlist at the " + stamp() + " sync.";
      b.values.forEach(function (r, i) {
        if (str(r[C("Section")]) !== sec || str(r[C("Source")]) !== "InSite waitlist" || str(r[C("Status")]) !== "Waiting") return;
        if (ids.indexOf(str(r[C("StudentID")])) >= 0) return;
        b.getCell(i, C("Status")).values = [["Removed"]]; b.getCell(i, C("SentStatus")).values = [["Removed"]];
        b.getCell(i, C("SentPosition")).values = [["-"]]; b.getCell(i, C("OnDeck")).values = [["-"]];
        b.getCell(i, C("Notes")).values = [[(str(r[C("Notes")]) ? str(r[C("Notes")]) + " " : "") + note]];
        removed++;
      });
      return ctx.sync();
    }).then(function () { return addStudents(sec, list); })
      .then(function (a) { return { added: a.added, skipped: a.skipped, removed: removed }; });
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
/* True while someone is typing or has unsaved changes in any box, so the 30-second refresh never wipes them. */
function editing() {
  var a = document.activeElement;
  if (a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName) && a.closest("#app")) return true;
  return [].some.call(document.querySelectorAll("#app input, #app textarea, #app select"), function (el) {
    if (el.type === "checkbox" || el.type === "radio") return el.checked !== el.defaultChecked;
    if (el.tagName === "SELECT") return [].some.call(el.options, function (o) { return o.selected !== o.defaultSelected; });
    return el.value !== el.defaultValue;
  });
}
function orderNow() { return Math.floor(Date.now() - Date.UTC(2026, 0, 1)); }
function addStudents(sec, list, source, status) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Requests"), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
    var added = 0, skipped = 0;
    return ctx.sync().then(function () {
      var cols = h.values[0];
      var C = function (n) { return colIndex(cols, n); };
      var existing = b.values.filter(function (r) { return str(r[C("Section")]) === sec; });
      var base = orderNow();
      var ids = existing.map(function (r) { return str(r[C("StudentID")]); });
      var rows = [];
      list.forEach(function (s) {
        if (ids.indexOf(s.id) >= 0) { skipped++; return; }
        var row = cols.map(function () { return ""; });
        row[C("Section")] = sec; row[C("Name")] = s.name; row[C("StudentID")] = s.id; row[C("Email")] = s.email;
        row[C("Source")] = source || "InSite waitlist"; row[C("Status")] = status || "Waiting"; row[C("Position")] = POS_F;
        var at = s.at ? new Date(s.at) : null; if (at && isNaN(at)) at = null;
        row[C("Requested")] = stamp(at || undefined);
        row[C("Order")] = at ? Math.floor(at - Date.UTC(2026, 0, 1)) : base + rows.length; row[C("Key")] = KEY_F; row[C("OnDeck")] = "-";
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
function releaseHolds(secs) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Requests"), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
    return ctx.sync().then(function () {
      var cols = h.values[0], C = function (n) { return colIndex(cols, n); }, n = 0;
      if (C("Held") < 0) return null;
      b.values.forEach(function (r, i) {
        if (secs.indexOf(str(r[C("Section")])) >= 0 && str(r[C("Held")]) === "Yes") { b.getCell(i, C("Held")).values = [[""]]; n++; }
      });
      return n ? setPending(ctx) : null;
    }).then(function () { return ctx.sync(); });
  });
}
function addSection(sec, course, last, extra) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Sections"), h = t.getHeaderRowRange().load("values");
    return ctx.sync().then(function () {
      var cols = h.values[0], row = cols.map(function () { return ""; });
      row[colIndex(cols, "Section")] = sec; row[colIndex(cols, "Course")] = course; row[colIndex(cols, "Last day to add")] = last;
      Object.keys(extra || {}).forEach(function (c) { var j = cols.indexOf(c); if (j >= 0) row[j] = extra[c]; });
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
  }).then(function () { docSetting("wl.noWaitlist", []); docSetting("wl.formListDone", false); });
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
function applyTheme(t) {
  var map = { "dvc": "dvc", "dvc-dark": "dvcdark", "ember-light": "paper" };
  if (map[t]) document.documentElement.setAttribute("data-theme", map[t]); else document.documentElement.removeAttribute("data-theme");
}
function setMulti(v) { docSetting("wl.multi", !!v); return Promise.resolve(); }
function setFormListDone(v) { docSetting("wl.formListDone", !!v); return Promise.resolve(); }
function setNoWaitlist(a) { docSetting("wl.noWaitlist", a); return Promise.resolve(); }
var BACK = { createTracker: function (d) { return createTracker(d); }, saveEmails: function (l) { return saveEmails(l); }, readRaw: readRaw, updateRequest: updateRequest, addStudents: addStudents, releaseHolds: releaseHolds, writeReport: writeReport, syncInsite: syncInsite, addSection: addSection, editSection: editSection,
  saveSettings: saveSettings, clearTerm: clearTerm, showSheet: showSheet, setTermStarted: setTermStarted, setNoWaitlist: setNoWaitlist, setTheme: setTheme, setFormListDone: setFormListDone, setMulti: setMulti };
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
var HEADER_WORDS = /^(waitlist\s*information|add\s*date\/?\s*time|student\s*e-?mail|student\s*name|name|student\s*id|id|preferred\s*e-?mail|e-?mail|academic\s*program|program|waitlist(ed)?|rank|position|status|date|time|phone|class|level|units?|grade|#)$/i;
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
  var cells = [], raw = String(text || "").replace(/\r/g, "");
  /* The Waitlist and Section Dates page (and its PDF) starts with the teacher's own name and employee ID: read only what follows "Waitlist Information". */
  var wi = raw.search(/waitlist\s+information/i);
  if (wi >= 0) raw = raw.slice(wi).replace(/^waitlist\s+information/i, "");
  raw.split("\n").forEach(function (line) {
    line.split(/\t| {2,}/).forEach(function (c) { c = c.replace(/^"+|"+$/g, "").trim(); if (c) cells.push(c); });
  });
  var isId = function (c) { return /^\d{7}$/.test(c); };
  var emailIn = function (c) { var m = c.match(/[^\s@<>()"]+@[^\s@<>()"]+\.[a-z]{2,}/i); return m && c.replace(m[0], "").trim().length < 3 ? m[0].toLowerCase() : null; };
  /* Two InSite layouts: the old roster puts the name before the ID; the Waitlist Information page (Dec 2026)
     lists Student ID, then Student Name, Add Date/Time and Student Email. Whichever comes first sets the pattern. */
  var firstId = cells.findIndex(isId), firstName = cells.findIndex(function (c) { return !isId(c) && !emailIn(c) && looksLikeName(c); });
  var idFirst = firstId >= 0 && (firstName < 0 || firstId < firstName);
  var out = [], cur = null, name = null, mail = null;
  cells.forEach(function (c) {
    if (isId(c)) {
      cur = { name: !idFirst && name ? cleanName(name) : "", id: c, email: !idFirst && mail ? mail : "" }; out.push(cur); name = null; mail = null; return;
    }
    var em = emailIn(c);
    if (em) {
      if (idFirst) { if (cur && !cur.email) cur.email = em; }
      else if (cur && !cur.email && !name) cur.email = em; else mail = em;
      return;
    }
    if (idFirst && cur && !cur.at && /^\d{1,2}\/\d{1,2}\/\d{4}\s+\d{1,2}:\d{2}(:\d{2})?\s*[AP]M$/i.test(c)) { cur.at = c; return; }
    if (idFirst) { if (cur && !cur.name && looksLikeName(c)) cur.name = cleanName(c); }
    else if (!name && looksLikeName(c)) name = c;
  });
  /* The new InSite page gives each student's Add Date/Time: that is their real place in line. */
  if (out.length && out.every(function (r) { return r.at && !isNaN(new Date(r.at)); }))
    out.sort(function (a, b) { return new Date(a.at) - new Date(b.at); });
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

/* ---------------- render ---------------- */
function render() {
  var app = $("#app");
  if (!ST.d) { app.innerHTML = ST.missing ? viewCreate() : viewNotTracker(); return; }
  if (!WINDOW && !ST.inPanel && (ST.d || ST.missing)) { app.innerHTML = viewLauncher(); return; }
  var v = ST.view;
  if (!ST.d.theme && !v) v = "theme";
  if (!v) v = ST.d.started ? "home" : "setup";
  var html = v === "home" ? viewHome() : v === "flow" ? viewFlow() : v === "emails" ? viewEmails() : v === "sign" ? viewSign() : v === "main" ? viewMain() : v === "help" ? viewHelp() : v === "theme" ? viewTheme() : v === "settings" ? viewSettings() : v === "clear" ? viewClear() : v === "setup" ? viewSetup() : viewMain();
  app.innerHTML = html + '<p class="fresh">Up to date as of ' + fmtTime(ST.fresh) + '. <button class="linkish" data-act="refresh">Refresh</button></p>';
  var f = app.querySelector("[autofocus]"); if (f) f.focus();
}
function header(title, sub, back) {
  return '<div class="top"><div><h1>' + esc(title) + '</h1>' + (sub ? '<div class="sub">' + sub + '</div>' : "") + '</div>' +
    '<div class="row">' + (back ? '<button class="iconbtn" data-act="home">Close</button>' :
      '<button class="iconbtn" data-act="go" data-v="help"' + tip("How the Waitlist Tool works, step by step.") + '>? Help</button>' +
      (WINDOW ? '<button class="iconbtn" data-act="closewin"' + tip("Closes this window. Reopen it from the panel on the right of your spreadsheet.") + '>Close the window</button>' : "")) + "</div></div>";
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
  if (!formOk(str(ST.d.set.AddFormLink)) || !ST.d.formListDone) return 2;
  if (!ST.d.secs.every(function (s) { return waitlistDone(s.sec); })) return 3;
  return 4;
}
function viewSetup() {
  if (!ST.step) ST.step = setupStep();
  var s = ST.step;
  var bars = [1, 2, 3, 4].map(function (n) { return '<span class="' + (n === s ? "on" : n < s ? "done" : "") + '"></span>'; }).join("");
  var body = s === 1 ? stepSections() : s === 2 ? stepForm() : s === 3 ? stepWaitlists() : stepStart();
  return '<div class="setupwrap">' + header("Set up this term", "Step " + s + " of 4") + '<div class="steps" aria-hidden="true">' + bars + "</div>" + body + "</div>";
}
function sectionForm(prefill) {
  prefill = prefill || {};
  return '<form class="card hot" data-form="section"><h3>' + (prefill.sec ? "Change section " + esc(prefill.sec) : "Add a section") + "</h3>" +
    (prefill.sec ? '<input type="hidden" name="orig" value="' + esc(prefill.sec) + '">' :
      '<div class="field"><label for="f-sec">Section number</label><input id="f-sec" name="sec" type="text" inputmode="numeric" autocomplete="off" autofocus placeholder="2982"><span class="hint">The number InSite shows for the section.</span></div>') +
    '<div class="field"><label for="f-course">Course</label><input id="f-course" name="course" type="text" value="' + esc(prefill.course || "") + '" placeholder="ENGL C1001"' + (prefill.sec ? " autofocus" : "") + "></div>" +
    collegeField(prefill) +
    whenFields(prefill.details || "") +
    pairField(prefill) +
    '<div class="field"><label for="f-last">Last day to add</label><input id="f-last" name="last" type="date" value="' + (prefill.last ? isoDate(prefill.last) : "") + '"><span class="hint">After this day, students still waiting get your final email and the section closes.</span></div>' +
    '<p class="err" data-err></p><div class="row"><button class="btn pri" type="submit">' + (prefill.sec ? "Save changes" : "Add section") + '</button><button class="btn" type="button" data-act="cancelform">Cancel</button></div></form>';
}
var MODES = ["In person", "Online, live on Zoom", "Hybrid", "Online, no set meeting times"];
var MEET_DAYS = ["M", "Tu", "W", "Th", "F", "Sa"];
function parseWhen(d) {
  d = String(d || ""); var out = { cr: "", mode: "", days: [], h: "", m: "", ap: "" };
  var cm = d.match(/^(Credit|Noncredit),\s*/i); if (cm) { out.cr = cm[1][0].toUpperCase() + cm[1].slice(1).toLowerCase(); d = d.slice(cm[0].length); }
  MODES.slice().sort(function (a, b) { return b.length - a.length; }).some(function (m) { if (d.toLowerCase().indexOf(m.toLowerCase()) === 0) { out.mode = m; return true; } });
  if (!out.mode && /^online$/i.test(d.trim())) out.mode = "Online, no set meeting times";
  var dm = d.match(/,\s*([A-Za-z\/]+)\s+(\d{1,2}):(\d{2})\s*(AM|PM)?/i);
  if (dm) { out.days = dm[1].split("/").filter(function (x) { return MEET_DAYS.indexOf(x) >= 0; }); out.h = String(+dm[2]); out.m = dm[3]; out.ap = (dm[4] || "").toUpperCase(); }
  return out;
}
function composeWhen(f) {
  var mode = f.elements.mode ? f.elements.mode.value : ""; if (!mode) return "";
  var cr = f.elements.cr && f.elements.cr.value ? f.elements.cr.value + ", " : "";
  if (mode === "Online, no set meeting times") return cr + "Online";
  var days = MEET_DAYS.filter(function (d) { var c = f.querySelector('[name="day"][value="' + d + '"]'); return c && c.checked; });
  var h = f.elements.hr.value, m = f.elements.min.value, ap = f.elements.ap.value;
  return cr + mode + (days.length ? ", " + days.join("/") : "") + (h ? " " + h + ":" + (m || "00") + " " + ap : "");
}
function whenFields(details) {
  var w = parseWhen(details), timed = w.mode !== "Online, no set meeting times";
  function opt(v, label, sel) { return '<option value="' + esc(v) + '"' + (sel ? " selected" : "") + ">" + esc(label) + "</option>"; }
  var hrs = "", mins = "";
  for (var i = 1; i <= 12; i++) hrs += opt(String(i), String(i), w.h === String(i));
  for (var j = 0; j < 60; j += 5) { var mm = (j < 10 ? "0" : "") + j; mins += opt(mm, mm, w.m === mm); }
  return '<div class="field"><label for="f-cr">Credit or noncredit?</label><select id="f-cr" name="cr" data-when>' + opt("", "Don't show this", !w.cr) + opt("Credit", "Credit", w.cr === "Credit") + opt("Noncredit", "Noncredit", w.cr === "Noncredit") +
    '</select><span class="hint">Only matters if you teach both, like mirrored ESL sections.</span></div>' +
    '<div class="field"><label for="f-mode">How is it taught?</label><select id="f-mode" name="mode" data-when>' + opt("", "Pick one", !w.mode) +
    MODES.map(function (m) { return opt(m, m, w.mode === m); }).join("") + "</select></div>" +
    '<div data-timed' + (timed ? "" : " hidden") + '><div class="field"><span class="lab">Which days does it meet?</span><div class="days">' +
    MEET_DAYS.map(function (d) { return '<label class="day"><input type="checkbox" name="day" value="' + d + '" data-when' + (w.days.indexOf(d) >= 0 ? " checked" : "") + "> " + d + "</label>"; }).join("") + "</div></div>" +
    '<div class="field"><span class="lab">What time does it start?</span><div class="row tight"><select name="hr" aria-label="Hour" data-when>' + opt("", "Hour", !w.h) + hrs + '</select><select name="min" aria-label="Minutes" data-when>' + mins +
    '</select><select name="ap" aria-label="AM or PM" data-when>' + opt("AM", "AM", w.ap !== "PM") + opt("PM", "PM", w.ap === "PM") + "</select></div></div></div>" +
    '<p class="small muted" data-whenprev>' + whenPreview(details) + "</p>";
}
function whenPreview(det) { return det ? "Students see: <b>" + esc(det) + "</b>" : "Students see how and when it's taught, so they can pick the right class on your form."; }
function collegeField(pre) {
  if (!ST.d.multi) return "";
  var seen = [];
  ST.d.secs.forEach(function (x) { if (x.college && seen.indexOf(x.college) < 0) seen.push(x.college); });
  return '<div class="field"><label for="f-col">College</label><input id="f-col" name="college" type="text" list="colList" autocomplete="off" value="' + esc(pre.college || "") + '" placeholder="For example: DVC">' +
    '<datalist id="colList">' + seen.map(function (c) { return '<option value="' + esc(c) + '">'; }).join("") + "</datalist>" +
    '<span class="hint">Students see it next to the class on your form, so they pick the right college.</span></div>';
}
function pairField(pre) {
  var others = ST.d.secs.filter(function (s) { return s.sec !== pre.sec; });
  if (!others.length) return "";
  return '<div class="field"><label for="f-pair">Shares seats with another section?</label><select id="f-pair" name="pair"><option value="">No</option>' +
    others.map(function (s) { return '<option value="' + esc(s.sec) + '"' + (pre.pair === s.sec ? " selected" : "") + ">Yes, with " + esc(s.sec) + " " + esc(s.course) + "</option>"; }).join("") +
    '</select><span class="hint">For mirrored credit and noncredit sections (common in ESL): each keeps its own waitlist, and when a seat opens you pick who gets it.</span></div>';
}
function copyListBtn() {
  var n = ST.d.secs.length;
  return '<button class="btn sm" data-act="copy" data-text="' + esc(formList()) + '" data-msg="Copied your class list (' + plural(n, "class", "classes") + ')." data-fail="Copy didn\'t work. Select the list below and press Ctrl+C.">Copy the class list</button>' +
    '<pre class="formlist" data-copyfail hidden>' + esc(formList()) + "</pre>";
}
function formList() {
  return ST.d.secs.map(function (s) { return s.sec + " · " + s.course + (ST.d.multi && s.college ? " · " + s.college : "") + (s.details ? " · " + s.details : ""); }).join("\n");
}
function isoDate(d) { function p(n) { return (n < 10 ? "0" : "") + n; } return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()); }
function stepSections(maint) {
  var secs = ST.d.secs;
  var list = secs.length ? '<ul class="list">' + secs.map(function (s) {
    var n = reqsFor(s.sec).length;
    return '<li><div class="grow"><div class="who">' + esc(s.sec) + '</div><div class="facts">' + esc(s.course || "No course name") + (ST.d.multi && s.college ? " · " + esc(s.college) : "") + (s.details ? " · " + esc(s.details) : "") + " · last day to add " + (s.last ? fmtDay(s.last) : "not set") + (s.pair ? " · shares seats with " + esc(s.pair) : "") + '</div></div>' +
      '<button class="btn sm" data-act="editsec" data-sec="' + esc(s.sec) + '">Change</button>' +
      (n ? "" : '<button class="btn sm" data-act="delsec" data-sec="' + esc(s.sec) + '" aria-label="Remove section ' + esc(s.sec) + '">Remove</button>') + "</li>";
  }).join("") + "</ul>" : '<p class="empty">No sections yet.</p>';
  var form = ST.form && ST.form.kind === "section" ? sectionForm(ST.form.pre) : "";
  return '<div class="card"><h2>Your sections</h2><p class="muted small">Add each section that uses the waitlist, one at a time.</p><p class="small">First, click this link and keep InSite open. It has what you need for each section below.</p><div class="row" style="margin:.2rem 0 .6rem"><a class="btn sm" href="' + INSITE + '" target="_blank" rel="noopener"' + tip("Opens InSite in a new tab.") + '>Open InSite ↗</a></div>' + list +
    (form ? "" : '<div class="row" style="margin-top:.6rem"><button class="btn' + (secs.length ? "" : " pri") + '" data-act="newsec">Add a section</button></div>') + "</div>" + form +
    (maint && secs.length ? formListCard() : "") +
    (maint ? "" : '<div class="row end"><button class="btn pri" data-act="step" data-n="2"' + (secs.length ? "" : " disabled") + ">Next: your form</button></div>");
}
function formListCard() {
  return '<div class="card"><h3>Your form\'s class list</h3><p class="small muted">Students pick their class from a list on your form, so they don\'t need to know a section number. Update the list when your sections change:</p>' +
    '<ol class="how"><li>Click <b>Copy the class list</b>.</li><li>In Microsoft Forms, open your Add Request form and click the <b>Which class?</b> question.</li><li>Click <b>Add option</b>. Click in the new empty choice box and paste (Ctrl+V). Forms makes one choice per line.</li><li>Delete the old choices: click each one, then the trash can next to it.</li></ol>' +
    copyListBtn() + "</div>";
}
function pasteCard(sec) {
  var p = ST.paste[sec] || { text: "", rows: null, manual: false };
  var all = p.rows || [], sy = syncDiff(sec, all), sync = sy.sync;
  var rows = sync ? sy.fresh : all;
  var missing = rows.filter(function (r) { return !r.email; }).length;
  var prev = rows.length ? '<div class="preview"><ul class="list">' + rows.map(function (r, n) { var i = all.indexOf(r);
    return '<li><span class="pos">' + (n + 1) + '</span><div class="grow"><div class="who">' + esc(r.name || "(no name found)") + '</div><div class="facts">ID ' + esc(r.id) + (r.at ? " · on the InSite waitlist since " + esc(r.at) : "") + "</div>" +
      (r.email ? '<div class="facts">' + esc(r.email) + "</div>" :
        '<label class="small" for="em-' + i + '" style="margin-top:.3rem">Email (not found in the paste)</label><input id="em-' + i + '" type="email" data-email="' + i + '" data-sec="' + esc(sec) + '" placeholder="student@insite.4cd.edu">') +
      '</div><button class="btn sm" data-act="droprow" data-sec="' + esc(sec) + '" data-i="' + i + '" aria-label="Leave ' + esc(r.name) + ' out">Leave out</button></li>';
  }).join("") + "</ul></div>" : "";
  var parsedNone = p.text && !rows.length;
  return '<div class="raise stack">' +
    '<ol class="how"><li><a class="btn sm" href="' + INSITE + '" target="_blank" rel="noopener">Open InSite ↗</a> Then click section ' + esc(sec) + ", then <b>Waitlisted Students</b> under the section's dates.</li>" +
    "<li>At the top of the form that opens, pick the <b>Term</b>, then section " + esc(sec) + " under <b>Select a Section</b>.</li>" +
    "<li>At the bottom of the form, click <b>Save</b>, then <b>Download</b>. A PDF downloads.</li>" +
    '<li>Click <b>Choose the PDF</b> below and pick that file. It\'s usually in your <b>Downloads</b> folder.</li></ol>' +
    '<label class="btn" style="display:inline-block;margin:.2rem 0 .8rem">Choose the PDF<input type="file" accept="application/pdf,.pdf" data-pdf="' + esc(sec) + '" style="position:absolute;left:-9999px"></label>' +
    (p.pdfName ? '<p class="small muted">Read from ' + esc(p.pdfName) + ".</p>" : "") +
    (p.pdfSec && p.pdfSec !== sec ? '<p class="err">That PDF is for section ' + esc(p.pdfSec) + ", not " + esc(sec) + ". Choose the PDF for " + esc(sec) + ".</p>" : "") +
    '<p class="small muted">Or copy the waitlist from somewhere else and paste it in this box:</p>' +
    '<label for="paste-' + esc(sec) + '">InSite waitlist for ' + esc(sec) + '</label><textarea id="paste-' + esc(sec) + '" data-paste="' + esc(sec) + '" autofocus placeholder="Paste here">' + esc(p.text) + "</textarea>" +
    (parsedNone ? '<p class="err">No student IDs found in what you pasted. Copy the list again, or add the students one at a time below.</p>' : "") +
    (sync ? syncSummary(sy) : (rows.length ? '<p><b>' + plural(rows.length, "student") + " found</b>, in InSite order. Check the names, then put them on the waitlist.</p>" : "")) + prev +
    (missing ? '<p class="err">' + plural(missing, "student") + " without an email won't get any emails. Type the email in, or leave them out.</p>" : "") +
    (rows.length ? '<p class="small muted">' + (sync ? "New students go to the end of the line and get an email with their place within about 5 minutes." : "Each student gets an email with their place in line within about 5 minutes.") + "</p>" : "") +
    '<div class="row"><button class="btn pri" data-act="addpaste" data-sec="' + esc(sec) + '"' + ((sync ? (rows.length || sy.gone.length) : rows.length) && !missing ? "" : " disabled") + ">" + (sync ? "Sync " + esc(sec) : "Put " + (rows.length ? plural(rows.length, "student") : "students") + " on the waitlist") + '</button><button class="btn" data-act="closepaste" data-sec="' + esc(sec) + '">Cancel</button></div>' +
    (p.manual ? manualForm(sec) : '<button class="linkish" data-act="manual" data-sec="' + esc(sec) + '">Paste not working? Put a student on the waitlist by hand</button>') + "</div>";
}
/* InSite's Waitlist and Section Dates page saves a PDF; its text holds the waitlist. pdf.js loads only when needed. */
var PDFJS = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/";
function loadPdfJs() {
  if (window.pdfjsLib) return Promise.resolve(window.pdfjsLib);
  return new Promise(function (res, rej) {
    var sc = document.createElement("script"); sc.src = PDFJS + "pdf.min.js";
    sc.onload = function () { window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS + "pdf.worker.min.js"; res(window.pdfjsLib); };
    sc.onerror = function () { rej(new Error("The PDF reader didn't load. Check your internet connection and try again.")); };
    document.head.appendChild(sc);
  });
}
function pdfText(file) {
  return Promise.all([loadPdfJs(), file.arrayBuffer()]).then(function (a) {
    return a[0].getDocument({ data: a[1] }).promise;
  }).then(function (doc) {
    var pages = [];
    for (var i = 1; i <= doc.numPages; i++) pages.push(doc.getPage(i).then(function (pg) { return pg.getTextContent(); }));
    return Promise.all(pages);
  }).then(function (contents) {
    return contents.map(function (c) {
      var lines = [], last = null;
      c.items.forEach(function (it) {
        var y = Math.round(it.transform[5]);
        if (last === null || Math.abs(y - last) > 2) lines.push([]);
        last = y; if (it.str.trim()) lines[lines.length - 1].push(it.str.trim());
      });
      return lines.map(function (l) { return l.join("\t"); }).join("\n");
    }).join("\n");
  });
}
function readWaitlistPdf(sec, file) {
  var p = ST.paste[sec] || (ST.paste[sec] = { text: "", rows: null, manual: false });
  toast("Reading " + file.name + "…");
  pdfText(file).then(function (text) {
    var m = text.match(/[A-Z]{2,5}-[A-Z0-9]+-(\d{4})/);
    p.pdfName = file.name; p.pdfSec = m ? m[1] : null;
    p.text = text; p.rows = p.pdfSec && p.pdfSec !== sec ? [] : parseInsite(text);
    render();
  }, function (e) { toast("Couldn't read that PDF: " + (e && e.message ? e.message : e), true); });
}
function syncDiff(sec, rows) {
  var mine = ST.d.reqs.filter(function (r) { return r.sec === sec; });
  var sync = mine.some(function (r) { return r.source === "InSite waitlist"; });
  var have = mine.map(function (r) { return r.id; }), ids = rows.map(function (r) { return r.id; });
  return { sync: sync && rows.length > 0, pasted: rows.length,
    fresh: rows.filter(function (r) { return have.indexOf(r.id) < 0; }),
    gone: mine.filter(function (r) { return r.source === "InSite waitlist" && r.status === "Waiting" && ids.indexOf(r.id) < 0; }) };
}
function syncSummary(sy) {
  var g = sy.gone;
  return '<p><b>' + plural(sy.pasted, "student") + " on InSite now.</b> " + (sy.fresh.length || g.length ? "Here's what changes:" : "Nothing changed since your last sync.") + "</p>" +
    (sy.fresh.length ? "<p><b>New on InSite: " + sy.fresh.length + ".</b> They go to the end of your line.</p>" : "") +
    (g.length ? '<p><b>No longer on InSite: ' + g.length + '.</b> They come off your list, with no email (they left the waitlist or got a seat):</p><ul class="how">' +
      g.map(function (r) { return "<li>" + esc(r.name) + " (ID " + esc(r.id) + ")</li>"; }).join("") + "</ul>" : "");
}
function manualForm(sec) {
  return '<form class="stack" data-form="manual" data-sec="' + esc(sec) + '"><h3>Put a student on the waitlist by hand</h3>' +
    '<div class="field"><label for="m-name">Name</label><input id="m-name" name="name" type="text" autofocus></div>' +
    '<div class="field"><label for="m-id">Student ID</label><input id="m-id" name="id" type="text" inputmode="numeric"></div>' +
    '<div class="field"><label for="m-email">Email</label><input id="m-email" name="email" type="email"></div>' +
    '<p class="err" data-err></p><div class="row"><button class="btn pri" type="submit">Put on the waitlist</button></div>' +
    '<p class="small muted">They go after the students already on the list. Enter them in InSite order.</p></form>';
}
var FORM_TEMPLATE = "https://forms.cloud.microsoft/Pages/ShareFormPage.aspx?id=SmlUw-XMn0iyo6Kp0m4MP-3gh2j-gTRKvk3DHKrSKmdUQlUzVlZBRzBMTkRLQlVTSVdPQzg4T1M5MS4u&sharetoken=aciAUms56Wpa9fU5FJDO";
function formEditLink(u) { var m = String(u || "").match(/[?&]id=([^&]+)/); return m ? "https://forms.office.com/Pages/DesignPageV2.aspx?subpage=design&id=" + m[1] : "https://forms.office.com"; }
function stepForm() {
  var link = str(ST.d.set.AddFormLink), have = formOk(link), done = ST.d.formListDone;
  var copyBtn = '<div class="formbox">' + copyListBtn() + "</div>";
  var body = have && done ?
    '<div class="card"><h2>Your form is ready</h2><p>Your form link is saved, and your form lists this term\'s classes. Students who fill it out get in line. There\'s nothing else to do here.</p>' +
    '<p class="small">If you want to look at your form, you can open it: <a class="btn sm" href="' + esc(formEditLink(link)) + '" target="_blank" rel="noopener">Open my form in Forms ↗</a></p>' +
    '<p class="small muted">Need to change the link? Go to <b>Your details</b> after setup.</p></div>' :
    have ?
    '<div class="card"><h2>Update your form\'s class list</h2><p class="muted small">Students pick their class from a list on your form. Put this term\'s sections in it.</p>' +
    stepsHtml([
      "Click <b>Copy the class list</b>." + copyBtn,
      'Open your form. <div><a class="btn sm" href="' + esc(formEditLink(link)) + '" target="_blank" rel="noopener">Open my form in Forms ↗</a></div>',
      "Click the <b>Which class?</b> question. Click <b>Add option</b> under its choices. Click in the new empty choice box and paste (Ctrl+V). Forms makes one choice per line. It saves by itself.",
      "Delete last term's choices: click each one, then the trash can next to it.",
      "Come back here."]) +
    '<label class="check"><input type="checkbox" data-formdone="1"' + (done ? " checked" : "") + "> I pasted this term\'s class list into my form</label></div>" :
    '<div class="card"><h2>Make your Add Request form</h2><p class="muted small">Students use this form to ask for a seat. You make it once; after that, you only update its class list each term.</p>' +
    stepsHtml([
      'Open the template and click <b>Duplicate it</b>. Sign in with your 4CD account if asked. <div><a class="btn sm" href="' + FORM_TEMPLATE + '" target="_blank" rel="noopener">Open the form template ↗</a></div>',
      "Rename it: click the big title below the picture. The name turns blue. Type your own, like <i>Add Request: Prof. Lee</i>, then press <b>Tab</b>.",
      "Click <b>Copy the class list</b>." + copyBtn,
      "In the form, click the <b>Which class?</b> question. Click <b>Add option</b> under its choices. Click in the new empty choice box and paste (Ctrl+V). Forms makes one choice per line. Then delete the placeholder choice: click it, then the trash can next to it.",
      "Don't change the other questions. Click <b>Collect responses</b>. In a wide window it\'s the dark button at the top, next to <b>Preview</b>. In a narrow window it\'s the round paper-airplane button at the bottom. Then click <b>Copy link</b>. Paste the link in the box below, then click <b>Save the link</b>." +
        '<form data-form="formlink" class="row" style="margin-top:.5rem;align-items:flex-start"><input type="text" name="link" placeholder="https://forms.cloud.microsoft/..." style="flex:1;min-width:14rem"><button class="btn pri sm" type="submit">Save the link</button><p class="err" data-err style="width:100%"></p></form>'
    ]) + "</div>";
  var ok = have && (done || !have);
  return body + '<div class="row" style="justify-content:space-between"><button class="btn" data-act="step" data-n="1">Back</button><button class="btn pri" data-act="step" data-n="3"' + (have && done ? "" : " disabled") + ">Next: add the InSite waitlists</button></div>" +
    (have && !done ? '<p class="small muted" style="margin-top:.5rem">Next turns on when you check the box.</p>' : "");
}
function stepWaitlists() {
  var cards = ST.d.secs.map(function (s) {
    var n = insiteCount(s.sec), none = noWaitlist().indexOf(s.sec) >= 0, open = !!ST.paste[s.sec];
    var status = n ? '<span class="tag ok">' + plural(n, "student") + " added</span>" : none ? '<span class="tag ok">No one on the InSite waitlist</span>' : '<span class="tag warn">Not added yet</span>';
    return '<div class="card' + (open ? " hot" : "") + '"><div class="row" style="justify-content:space-between"><h3>' + esc(s.sec) + ' <span class="muted small">' + esc(s.course) + "</span></h3>" + status + "</div>" +
      (open ? pasteCard(s.sec) : (n || none ? "" : '<p class="small" style="margin:.5rem 0 0">Is anyone on this section\'s InSite waitlist?</p>') +
        '<div class="row" style="margin-top:.5rem"><button class="btn' + (n || none ? "" : " pri") + '" data-act="openpaste" data-sec="' + esc(s.sec) + '">' + (n ? "Sync with InSite" : "Yes: paste the waitlist") + "</button>" +
        (n || none ? "" : '<button class="btn" data-act="nolist" data-sec="' + esc(s.sec) + '"' + tip("Form requests still come in.") + '>No one is waiting</button>') +
        (none ? '<button class="linkish" data-act="undolist" data-sec="' + esc(s.sec) + '">Undo</button>' : "") + "</div>") + "</div>";
  }).join("");
  var ready = ST.d.secs.every(function (s) { return waitlistDone(s.sec); });
  return '<p class="muted small" style="margin-bottom:.8rem">One section at a time. Everyone gets in line in the order they reach you: InSite students by when they joined the InSite waitlist, form students by when they submit. Sync again any time InSite changes.</p>' + cards +
    '<div class="row" style="justify-content:space-between"><button class="btn" data-act="step" data-n="2">Back</button><button class="btn pri" data-act="step" data-n="4"' + (ready ? "" : " disabled") + ">Next: finish setup</button></div>" +
    (ready ? "" : '<p class="small muted" style="margin-top:.5rem">Next turns on when every section has its InSite waitlist, or is marked as having no one waiting.</p>');
}
function stepStart() {
  var lines = ST.d.secs.map(function (s) {
    return '<li><div class="grow"><div class="who">' + esc(s.sec) + ' <span class="muted small">' + esc(s.course) + '</span></div><div class="facts">' + plural(waitingFor(s.sec).length, "student") + " waiting · last day to add " + (s.last ? fmtDay(s.last) : "not set") + "</div></div></li>";
  }).join("");
  var noLast = ST.d.secs.filter(function (s) { return !s.last; }).length;
  return '<div class="card"><h2>Last step: finish setup</h2><ul class="list">' + lines + "</ul>" +
    (noLast ? '<p class="err">' + plural(noLast, "section") + " has no last day to add. Without one, the section never closes. Go back to step 1 to set it.</p>" : "") +
    '<p class="small muted">After you finish, this window shows each section\'s line and tells you who\'s next when a seat opens. Students get their place in line by email once your email flows are on.</p>' +
    '<div class="row" style="justify-content:space-between"><button class="btn" data-act="step" data-n="3">Back</button><button class="btn pri" data-act="start"' + tip("No emails go out when you click this.") + '>Finish setup</button></div></div>';
}

/* ----- main ----- */
function viewMain() {
  var now = new Date();
  var label = { Enrolled: "Enrolled", Withdrawn: "Left the list", Removed: "Taken off", Closed: "Closed" };
  var blocks = ST.d.secs.map(function (s) {
    var w = waitingFor(s.sec), inv = invitedFor(s.sec), done = doneFor(s.sec);
    var rows = inv.map(function (r) {
      var due = r.invited ? new Date(r.invited.getTime() + ST.d.hours * 36e5) : null;
      var tag = !due ? '<span class="tag">Invite email going out</span>' : due < now ? '<span class="tag warn">Time ran out ' + fmtWhen(due) + "</span>" : '<span class="tag">Has until ' + fmtWhen(due) + "</span>";
      return '<li><span class="pos">—</span><div class="grow"><div class="who" style="font-size:1.05rem">' + esc(r.name) + '</div><div class="facts">Invited · ID ' + esc(r.id) + "</div>" + tag + "</div></li>";
    }).concat(w.map(function (r) {
      return '<li><span class="pos">#' + (r.pos || "") + '</span><div class="grow"><div class="who" style="font-size:1.05rem">' + esc(r.name) + '</div><div class="facts">Waiting · ID ' + esc(r.id) + " · " + (r.source === "InSite waitlist" ? "InSite waitlist" : "Form") + "</div></div></li>";
    })).join("");
    return '<div class="card"><h2 style="margin:0">' + esc(s.sec) + ' <span class="muted" style="font-weight:500">' + esc(s.course) + '</span></h2><div class="facts" style="margin-bottom:.4rem">' +
      (s.closed ? "Closed · final emails sent" : "Last day to add " + (s.last ? fmtDay(s.last) : "not set")) + " · " + w.length + " waiting · " + inv.length + " invited</div>" +
      (rows ? '<ul class="list">' + rows + "</ul>" : '<p class="empty">No one is waiting or invited.</p>') +
      (done.length ? '<details class="fold" style="margin-top:.5rem"><summary>Off the list (' + done.length + ')</summary><ul class="list">' + done.map(function (r) {
        return '<li><div class="grow"><div class="who" style="font-size:1rem">' + esc(r.name) + '</div><div class="facts">' + esc(label[r.status] || r.status) + " · ID " + esc(r.id) + "</div></div></li>"; }).join("") + "</ul></details>" : "") + "</div>";
  }).join("");
  return '<div class="setupwrap">' + backBar() + header("Everyone on my waitlists", "This page only shows where things stand. To change anything, go back to start and pick what happened.") + blocks + "</div>";
}
function confirmBox(key, text, yes, act, extra, danger) {
  if (ST.open !== key) return "";
  return '<div class="confirm"><p>' + text + '</p><div class="row"><button class="btn ' + (danger ? "danger" : "pri") + '" data-act="' + act + '" data-key="' + esc(extra) + '" autofocus>' + yes + '</button><button class="btn" data-act="cancel">Cancel</button></div></div>';
}
function searchBox() {
  var q = (ST.q || "").trim().toLowerCase();
  var res = q.length < 2 ? [] : ST.d.reqs.filter(function (r) { return r.name.toLowerCase().indexOf(q) >= 0 || r.id.indexOf(q) >= 0 || r.email.toLowerCase().indexOf(q) >= 0; });
  var label = { Waiting: "waiting", Invited: "invited", Enrolled: "enrolled", Withdrawn: "left the list", Removed: "taken off", Closed: "closed" };
  return '<div class="field" style="margin:0 0 .8rem"><label for="find">Find a student</label><input id="find" type="search" data-find="1" autocomplete="off" placeholder="Name, ID or email" value="' + esc(ST.q || "") + '"' + tip("Type part of a name, ID or email. Handy when a student asks where they stand.") + ">" +
    (q.length >= 2 ? (res.length ? '<ul class="list card" style="margin-top:.4rem">' + res.map(function (r) {
      return '<li><div class="grow"><div class="who" style="font-size:1rem">' + esc(r.name) + '</div><div class="facts">' + esc(r.sec) + " · " + esc(label[r.status] || r.status) + (r.status === "Waiting" && r.pos ? " · #" + r.pos + " in line" : "") + " · ID " + esc(r.id) + '</div></div><button class="btn sm" data-act="showstu" data-sec="' + esc(r.sec) + '" data-key="' + esc(r.key) + '">Show</button></li>';
    }).join("") + "</ul>" : '<p class="empty small" style="margin-top:.4rem">No student matches “' + esc(ST.q) + "”.</p>") : "") + "</div>";
}
function viewHelp() {
  var h = ST.d ? ST.d.hours : 24;
  return '<div class="setupwrap">' + backBar() + header("How the Waitlist Tool works", "") +
    '<div class="card"><h2>The idea</h2><p>Open your tracker, and the tool asks <b>What happened?</b> Pick the answer, and the tool walks you through it on one page. Students get the right email by themselves, within about 5 minutes.</p></div>' +
    '<div class="card"><h2>The line</h2><p>Each section has one line. Students get in line in the order they reach you: InSite students by when they joined the InSite waitlist (the PDF lists the time), form students when they submit. When you sync, anyone who left the InSite waitlist comes off your list quietly. Every student gets an email with their place in line, and another when they move up.</p></div>' +
    '<div class="card"><h2>What happened?</h2><ul class="how">' +
    "<li><b>A seat opened.</b> The tool shows who's next and their student ID. You give that ID an add authorization in InSite, then tell the tool. The student gets an email saying they have " + h + " hours to register.</li>" +
    "<li><b>Add a student by hand.</b> Anyone on the waitlist, in any order, or any student ID, whether or not a seat opened. If you're going over your cap, everyone behind them keeps their place in line until the next time you use <b>A seat opened</b>.</li>" +
    "<li><b>A student registered.</b> They come off the waitlist. No email.</li>" +
    "<li><b>A student didn't register.</b> They come off the list with an email saying the seat went to the next student. Revoke their add authorization in InSite. The tool then offers to invite the next student.</li>" +
    "<li><b>Take a student off the list.</b> For someone who dropped or doesn't need the seat. They get an email saying they're off the waitlist.</li>" +
    "<li><b>Put students on the waitlist.</b> Sync with the InSite waitlist, or put one student on it by hand.</li>" +
    "<li><b>Look up a student.</b> See where someone is, or fix their name, ID or email.</li></ul></div>" +
    '<div class="card"><h2>Things the tool does by itself</h2><ul class="how">' +
    "<li>When an invited student's time runs out, the start page tells you, and you get an email.</li>" +
    "<li>A student can leave the list with the button in their emails. If they were holding a seat, you get an email saying it's open again.</li>" +
    "<li>When a section's last day to add passes, everyone still waiting gets your final email, and the section closes.</li></ul></div>" +
    '<div class="card"><h2>Sections that share seats</h2><p>Mirrored credit and noncredit sections (common in ESL) each keep their own waitlist but share seats. When a seat opens, the tool shows the next student on each list, and you pick who gets it. Set this up in <b>Your sections</b>.</p></div>' +
    '<div class="card"><h2>Undo</h2><p>After you change a student, the Done page has an <b>Undo</b> button. Use it before the email goes out, and the student never gets it.</p></div>' +
    '<div class="card"><h2>Settings and new term</h2><ul class="how"><li><b>Your details</b>: name, signature, form link, invite hours, the note for students who don\'t get a seat.</li><li><b>Student emails</b>: what each email says.</li><li><b>QR code</b>: a QR code for your form. Project it on the classroom screen, or print it.</li><li><b>Your sections</b>: add a section, change a last day to add, link sections that share seats, and copy your form\'s class list.</li><li><b>Start a new term</b>: clears last term so you can set up the next one.</li></ul></div></div>';
}
/* ----- start page: "What happened?" ----- */
function tile(act, title, desc, attrs, disabledWhy) {
  return '<button class="tile' + (disabledWhy ? " off" : "") + '" data-act="' + act + '"' + (attrs || "") + (disabledWhy ? ' aria-disabled="true"' + tip(disabledWhy) : "") +
    '><span class="tt">' + title + '</span><span class="td">' + (disabledWhy ? esc(disabledWhy) : desc) + "</span></button>";
}
function allInvited() { return ST.d.reqs.filter(function (r) { return r.status === "Invited"; }); }
function allWaiting() { return ST.d.reqs.filter(function (r) { return r.status === "Waiting"; }); }
function lateInvites() {
  var now = new Date();
  return allInvited().filter(function (r) { return r.invited && new Date(r.invited.getTime() + ST.d.hours * 36e5) < now; });
}
function viewHome() {
  var d = ST.d, inv = allInvited(), wait = allWaiting(), late = lateInvites();
  var sub = addPeriodOver() ? "The add period is over for every section." : "Add period · " + plural(wait.length, "student") + " waiting · " + inv.length + " invited";
  var alerts = late.map(function (r) {
    return '<div class="banner"><b>' + esc(r.name) + "</b>'s time to register ran out (" + esc(r.sec) + "). Check InSite, then tell the tool what happened." +
      '<div class="row" style="margin-top:.5rem"><button class="btn sm pri" data-act="flow" data-k="registered" data-key="' + esc(r.key) + '">They registered</button><button class="btn sm" data-act="flow" data-k="noreg" data-key="' + esc(r.key) + '">They didn\'t register</button></div></div>';
  }).join("");
  var over = addPeriodOver() ? '<div class="banner ok">Every section is past its last day to add. Students still waiting got your final email. When next term\'s waitlists are up, choose <b>Start a new term</b> below.</div>' : "";
  return header("Waitlist Tool", sub) + over + alerts +
    '<h2 class="ask">What happened?</h2><div class="tiles">' +
    tile("flow", "A seat opened", "Invite the next student in line.", ' data-k="seat"', wait.length ? "" : "No one is waiting right now.") +
    tile("flow", "Add a student by hand", "Pick someone from the waitlist, or type their student ID. Seat open or not.", ' data-k="seat" data-manual="1"', openSecs().length ? "" : "Set up a section first, in Your sections.") +
    tile("flow", "A student registered", "They're in the class. Take them off the waitlist.", ' data-k="registered"', inv.length ? "" : "No one is invited right now.") +
    tile("flow", "A student didn't register", "Their time ran out. Give the seat to the next student.", ' data-k="noreg"', inv.length ? "" : "No one is invited right now.") +
    tile("flow", "Take a student off the list", "They dropped, got in another way, or don't need the seat.", ' data-k="off"', wait.length || inv.length ? "" : "No one is on your lists.") +
    tile("flow", "Put students on the waitlist", "Sync with the InSite waitlist, or put one student on it by hand.", ' data-k="add"') +
    tile("flow", "Look up a student", "See where someone is in line, or fix their name, ID or email.", ' data-k="find"') +
    "</div>" +
    '<div class="row" style="margin:.2rem 0 1.4rem;gap:.6rem"><button class="btn wide" data-act="go" data-v="main" style="flex:1">See everyone on my waitlists</button>' +
    '<button class="btn wide" data-act="report" style="flex:1"' + (ST.d.reqs.length ? "" : ' aria-disabled="true" disabled') + tip("A sheet listing everyone who was on your waitlists: who got a seat, who didn't, and why.") + ">Make a report</button></div>" +
    '<h2 class="ask small-ask">Settings and new term</h2><div class="tiles small">' +
    tile("go", "Your details", "Name, signature, form link, invite hours.", ' data-v="settings"') +
    tile("go", "Student emails", "See what each email says, change it, or email yourself a preview.", ' data-v="emails"') +
    tile("go", "QR code", "A QR code for your form. Project it on the classroom screen, or print it.", ' data-v="sign"') +
    tile("flow", "Your sections", "Add a section, or change a last day to add.", ' data-k="sections"') +
    tile("go", "Theme", "Ember or DVC, light or dark.", ' data-v="theme"') +
    tile("go", "Start a new term", "Clear last term's sections and students.", ' data-v="clear"') +
    "</div>";
}

/* ----- guided flows: one task, one page ----- */
function backBar(label) { return '<button class="linkish back" data-act="home">' + (label || "← Back to start") + "</button>"; }
function openSecs() { return ST.d.secs.filter(function (s) { return !s.closed; }); }
function pickSection(title, why, countFn, nextStep) {
  return '<h2 class="ask">' + title + "</h2>" + (why ? '<p class="muted">' + why + "</p>" : "") + '<div class="tiles">' + openSecs().map(function (s) {
    var n = countFn(s.sec);
    return tile("fpick", esc(s.sec) + " · " + esc(s.course), n, ' data-sec="' + esc(s.sec) + '" data-step="' + nextStep + '"');
  }).join("") + "</div>";
}
function studentTiles(list, step) {
  if (!list.length) return '<p class="empty">No one to show.</p>';
  return '<div class="tiles">' + list.map(function (r) {
    var due = r.invited ? new Date(r.invited.getTime() + ST.d.hours * 36e5) : null;
    var desc = esc(r.sec) + " · ID " + esc(r.id) + (r.status === "Waiting" ? " · #" + (r.pos || "") + " in line" : due ? (due < new Date() ? " · time ran out " + fmtWhen(due) : " · has until " + fmtWhen(due)) : " · invite email going out");
    return tile("fpick", esc(r.name), desc, ' data-key="' + esc(r.key) + '" data-step="' + step + '"');
  }).join("") + "</div>";
}
function stepsHtml(items) { return '<ol class="bigsteps">' + items.map(function (t) { return "<li>" + t + "</li>"; }).join("") + "</ol>"; }
function doneHtml(title, lines, buttons) {
  return '<div class="card done"><div class="kicker">Done</div><h2>' + title + "</h2>" + lines.map(function (l) { return "<p>" + l + "</p>"; }).join("") +
    '<div class="row">' + (buttons || "") + '<button class="btn" data-act="home">Back to start</button></div></div>';
}
function undoBtn() { var u = ST.flow && ST.flow.undo; return u ? '<button class="btn" data-act="flowundo">Undo</button>' : ""; }
function viewFlow() { return '<div class="setupwrap">' + viewFlowInner() + "</div>"; }
function viewFlowInner() {
  var F = ST.flow, out = backBar();
  var r = F.key ? findReq(F.key) : null;
  if (F.kind === "seat") {
    out += F.manual ? header("Add a student by hand", "Pick someone from the waitlist, or type their student ID. Seat open or not.") : header("A seat opened", "Invite the next student in line.");
    if (F.step === "done") return out + doneHtml((F.held ? "Added " : "Invited ") + esc(F.name), [
      "They get an email within about 5 minutes saying they have " + ST.d.hours + " hours to register.",
      F.held ? "You're over your cap, so everyone behind them keeps their place in line. The line moves again the next time you use <b>A seat opened</b> in " + esc(F.sec) + "." : "",
      "When they register, come back and choose <b>A student registered</b>. If they don't, the tool emails you when their time runs out."].filter(Boolean),
      (F.undo ? undoBtn() : "") + (!F.manual && waitingFor(F.sec).length ? '<button class="btn pri" data-act="fpick" data-sec="' + esc(F.sec) + '" data-step="who">Another seat opened in ' + esc(F.sec) + "</button>" : ""));
    if (F.manual && !F.sec) {
      var ms = openSecs();
      if (ms.length === 1) F.sec = ms[0].sec;
      else return out + '<h2 class="ask">Which section?</h2><div class="tiles">' + ms.map(function (s) {
        return tile("fpick", esc(s.sec) + " · " + esc(s.course), plural(waitingFor(s.sec).length, "student") + " waiting", ' data-sec="' + esc(s.sec) + '" data-step="choose"');
      }).join("") + "</div>";
    }
    if (!F.sec) {
      var os = openSecs().filter(function (s) { return waitingFor(s.sec).length || (s.pair && waitingFor(s.pair).length); })
        .filter(function (s, i, arr) { return !s.pair || !arr.slice(0, i).some(function (x) { return x.sec === s.pair; }); });
      if (os.length === 1) F.sec = os[0].sec;
      else return out + '<h2 class="ask">Which section?</h2><div class="tiles">' + os.map(function (s) {
        var label = s.pair ? esc(s.sec) + " + " + esc(s.pair) + " · " + esc(s.course) : esc(s.sec) + " · " + esc(s.course);
        var n = waitingFor(s.sec).length + (s.pair ? waitingFor(s.pair).length : 0);
        return tile("fpick", label, plural(n, "student") + " waiting" + (s.pair ? " · these share seats" : ""), ' data-sec="' + esc(s.sec) + '" data-step="who"');
      }).join("") + "</div>";
    }
    var fk = F.key ? findReq(F.key) : null, picked = !!(fk && fk.status === "Waiting");
    var s0 = ST.d.secs.filter(function (x) { return x.sec === F.sec; })[0];
    if (s0 && s0.pair && !F.picked && !F.manual && F.step !== "choose" && !picked) {
      var pa = waitingFor(s0.sec)[0], pb = waitingFor(s0.pair)[0];
      if (pa && pb) {
        var desc = function (r) { var so = ST.d.secs.filter(function (x) { return x.sec === r.sec; })[0] || {}; return "Next in " + esc(r.sec) + (so.details ? " · " + esc(so.details) : "") + " · waiting since " + (r.requested ? fmtDay(r.requested) : "setup"); };
        return out + '<h2 class="ask">Who gets this seat?</h2><p class="muted">Sections ' + esc(s0.sec) + " and " + esc(s0.pair) + " share seats. Each has its own waitlist. Pick the student who gets this one.</p>" +
          '<div class="tiles">' + [pa, pb].map(function (r) { return tile("fpick", esc(r.name), desc(r), ' data-sec="' + esc(r.sec) + '" data-step="who" data-picked="1"'); }).join("") + "</div>";
      }
      if (!pa && pb) F.sec = s0.pair;
    }
    var sc = ST.d.secs.filter(function (x) { return x.sec === F.sec; })[0] || {};
    if (F.manual && !picked && !F.newStudent) F.step = "choose";
    if (F.step === "choose") {
      var wl = waitingFor(F.sec).concat(sc.pair ? waitingFor(sc.pair) : []);
      var ask = F.askNew;
      var idForm = F.manual ? '<form class="card stack" data-form="addid" data-sec="' + esc(F.sec) + '" style="margin-top:1rem"><h3>Or type their student ID</h3>' +
        '<div class="field"><label for="a-id">Student ID</label><input id="a-id" name="id" type="text" inputmode="numeric" value="' + esc(ask ? ask.id : "") + '"' + (ask ? "" : " autofocus") + "></div>" +
        (ask ? '<p>ID ' + esc(ask.id) + " isn't on your " + esc(F.sec) + " waitlist. Type their name and email so the tool can email them.</p>" +
          '<div class="field"><label for="a-name">Name</label><input id="a-name" name="name" type="text" autofocus></div>' +
          '<div class="field"><label for="a-email">Email</label><input id="a-email" name="email" type="email"></div>' : "") +
        '<p class="err" data-err></p><div class="row"><button class="btn pri" type="submit">Next</button></div></form>' : "";
      return out + '<h2 class="ask">' + (F.manual ? "Who are you adding?" : "Who gets this seat?") + "</h2>" +
        (wl.length ? '<p class="muted">Everyone waiting in ' + esc(F.sec) + (sc.pair ? " or " + esc(sc.pair) : "") + ", in line order.</p>" + studentTiles(wl, "who") : '<p class="muted">No one is waiting in ' + esc(F.sec) + ".</p>") + idForm +
        (F.manual ? "" : '<p style="margin:.8rem 0 0"><button class="linkish" data-act="fpick" data-sec="' + esc(F.sec) + '" data-step="who">Back to the next in line</button></p>');
    }
    var nw = F.manual && !picked ? F.newStudent : null;
    var n = nw || (picked ? fk : waitingFor(F.sec)[0]);
    if (!n) return out + '<div class="card"><p>No one is waiting in ' + esc(F.sec) + ' right now.</p><button class="btn" data-act="home">Back to start</button></div>';
    var nsec = n.sec || F.sec, k = "inv:" + (nw ? "new" : n.key);
    var kick = nw ? "Not on your waitlist · " + esc(nsec) : F.manual || picked ? "#" + (n.pos || "") + " in line · " + esc(nsec) : "Next in line for " + esc(nsec);
    var facts = nw ? "ID " + esc(n.id) + " · " + esc(n.email) : (n.source === "InSite waitlist" ? "From the InSite waitlist" : n.source === "Form" ? "Asked through your form" : "Added by you") + " · " + esc(n.email);
    var confirm;
    if (ST.open !== k) confirm = '<button class="btn pri wide" data-act="ask" data-key="' + k + '">I sent ' + esc(first(n.name)) + " the add authorization</button>";
    else if (nw) confirm = confirmBox(k, "Mark " + esc(n.name) + " as invited? They get an email within about 5 minutes saying they have " + ST.d.hours + " hours to register.", "Yes, mark invited", "fnewinvite", "new");
    else if (F.manual) confirm = '<div class="confirm"><p><b>Did a seat open for ' + esc(first(n.name)) + "?</b> " + esc(first(n.name)) + " gets an email within about 5 minutes saying they have " + ST.d.hours + " hours to register.</p>" +
      '<div class="tiles">' + tile("fheld", "No, I'm going over my cap", "Everyone behind " + esc(first(n.name)) + " keeps their place in line.", ' data-key="' + esc(n.key) + '"') +
      tile("finvite", "Yes, a seat opened", "Everyone behind " + esc(first(n.name)) + " moves up one.", ' data-key="' + esc(n.key) + '"') + '</div><button class="btn" data-act="cancel">Cancel</button></div>';
    else confirm = confirmBox(k, "Mark " + esc(n.name) + " as invited? They get an email within about 5 minutes saying they have " + ST.d.hours + " hours to register.", "Yes, mark invited", "finvite", n.key);
    return out + '<div class="card hot"><div class="kicker">' + kick + "</div>" +
      '<div class="who big">' + esc(n.name) + '</div><div class="facts">' + facts + "</div>" +
      stepsHtml([
        'Copy their student ID.<div class="idbox"><b>' + esc(n.id) + '</b><button class="btn sm" data-act="copy" data-text="' + esc(n.id) + '">Copy ID</button></div>',
        '<a class="btn sm" href="' + INSITE + '" target="_blank" rel="noopener">Open InSite ↗</a> Then click section ' + esc(nsec) + ' and give this ID an add authorization.',
        "Come back here and click the button below."]) + confirm +
      '<p style="margin:.8rem 0 0;display:flex;gap:1.2rem;flex-wrap:wrap"><button class="linkish" data-act="fpick" data-sec="' + esc(F.sec) + '" data-step="choose">' + (F.manual ? "Pick a different student" : "Invite a different student") + "</button>" +
        (nw ? "" : '<button class="linkish" data-act="flow" data-k="off" data-key="' + esc(n.key) + '">' + esc(first(n.name)) + " shouldn't get this seat</button>") + "</p></div>";
  }
  if (F.kind === "registered" || F.kind === "noreg") {
    var reg = F.kind === "registered";
    out += header(reg ? "A student registered" : "A student didn't register", reg ? "They're in the class." : "Their seat goes to the next student.");
    if (F.step === "done") return out + doneHtml(reg ? esc(F.name) + " is enrolled" : esc(F.name) + " is off the list",
      reg ? ["They're off the waitlist. No email goes to them."] : ["They get an email within about 5 minutes saying the seat went to the next student.", "If you haven't yet, revoke their add authorization in InSite."],
      undoBtn() + (!reg && waitingFor(F.sec).length ? '<button class="btn pri" data-act="fpick" data-k2="seat" data-sec="' + esc(F.sec) + '" data-step="who">Invite the next student in ' + esc(F.sec) + "</button>" : ""));
    if (!r) return out + '<h2 class="ask">Which student?</h2>' + studentTiles(allInvited(), "confirm");
    var kk = (reg ? "reg:" : "nor:") + r.key;
    return out + '<div class="card hot"><div class="who big">' + esc(r.name) + '</div><div class="facts">' + esc(r.sec) + " · ID " + esc(r.id) + "</div>" +
      (reg ? "<p>Check InSite first: they should show as registered in " + esc(r.sec) + ".</p>" : stepsHtml(["In InSite, revoke their add authorization for " + esc(r.sec) + ".", "Click the button below."])) +
      confirmBox(kk, reg ? "Mark " + esc(r.name) + " as enrolled? They come off the waitlist. No email goes to them." : "Take " + esc(r.name) + " off the list? They get an email saying the seat went to the next student.",
        reg ? "Yes, they registered" : "Yes, they didn't register", reg ? "fregistered" : "fnoreg", r.key, !reg) +
      (ST.open === kk ? "" : '<button class="btn pri wide" data-act="ask" data-key="' + kk + '">' + (reg ? esc(first(r.name)) + " registered" : esc(first(r.name)) + " didn't register") + "</button>") +
      '<p style="margin:.8rem 0 0"><button class="linkish" data-act="flow" data-k="' + F.kind + '">Pick a different student</button></p></div>';
  }
  if (F.kind === "off") {
    out += header("Take a student off the list", "They get an email saying they're off the waitlist.");
    if (F.step === "done") return out + doneHtml(esc(F.name) + " is off the list", ["They get an email within about 5 minutes. Everyone behind them moves up."], undoBtn());
    if (!r) return out + '<h2 class="ask">Which student?</h2>' + studentTiles(allInvited().concat(allWaiting().sort(function (a, b) { return a.sec < b.sec ? -1 : a.sec > b.sec ? 1 : (a.pos || 0) - (b.pos || 0); })), "confirm");
    var ko = "off:" + r.key;
    return out + '<div class="card hot"><div class="who big">' + esc(r.name) + '</div><div class="facts">' + esc(r.sec) + " · ID " + esc(r.id) + (r.status === "Invited" ? " · invited" : " · #" + (r.pos || "") + " in line") + "</div>" +
      (r.status === "Invited" ? "<p>They were invited. If you sent an add authorization, revoke it in InSite.</p>" : "") +
      confirmBox(ko, "Take " + esc(r.name) + " off the list? They get an email saying they're off the waitlist.", "Yes, take them off", "foff", r.key, true) +
      (ST.open === ko ? "" : '<button class="btn danger wide" data-act="ask" data-key="' + ko + '">Take ' + esc(first(r.name)) + " off the list</button>") +
      '<p style="margin:.8rem 0 0"><button class="linkish" data-act="flow" data-k="off">Pick a different student</button></p></div>';
  }
  if (F.kind === "add") {
    out += header("Put students on the waitlist", "They go at the end of the section's line and get an email with their place.");
    if (F.step === "done") return out + doneHtml(esc(F.msg), ["Each new student gets an email with their place in line within about 5 minutes."],
      '<button class="btn pri" data-act="fpick" data-sec="' + esc(F.sec) + '" data-step="how">Put more students on the ' + esc(F.sec) + " waitlist</button>");
    if (!F.sec) return out + pickSection("Which section?", "", function (sec) { return plural(waitingFor(sec).length, "student") + " waiting now"; }, "how");
    if (F.step === "how") return out + '<h2 class="ask">How do you want to put them on the waitlist?</h2><div class="tiles">' +
      tile("fpick", "Paste from the InSite waitlist", "Copy the waitlist from InSite and paste it. Students already on your list are skipped.", ' data-sec="' + esc(F.sec) + '" data-step="paste"') +
      tile("fpick", "Put one student on it by hand", "Type their name, ID and email.", ' data-sec="' + esc(F.sec) + '" data-step="hand"') + "</div>";
    if (F.step === "paste") { if (!ST.paste[F.sec]) ST.paste[F.sec] = { text: "", rows: null, manual: false }; return out + '<div class="card hot"><h3>' + esc(F.sec) + ": paste the InSite waitlist</h3>" + pasteCard(F.sec) + "</div>"; }
    return out + '<div class="card hot">' + manualForm(F.sec) + "</div>";
  }
  if (F.kind === "find") {
    return out + header("Look up a student", "Type part of a name, ID or email.") + searchBox(true);
  }
  if (F.kind === "sections") {
    return out + header("Your sections", "") + stepSections(true);
  }
  return out;
}
function startFlow(kind, key) {
  var r = key ? findReq(key) : null;
  ST.view = "flow"; ST.open = null; ST.more = null; ST.form = null; ST.q = "";
  ST.flow = { kind: kind, key: key || null, sec: r ? r.sec : null, step: r ? "confirm" : null };
  render(); window.scrollTo(0, 0);
}
/* Invite from the seat page. held = added over the cap: they keep counting in the line for everyone behind them.
   A real open seat (held = false) releases every hold in the section and its pair, since the overage is gone. */
function flowInvite(key, held) {
  var r = findReq(key), prev = r.status, F = ST.flow, manual = F && F.manual;
  var so = ST.d.secs.filter(function (x) { return x.sec === r.sec; })[0] || {};
  ST.busy = true;
  call("updateRequest", key, { Status: "Invited", OnDeck: "-", Held: held ? "Yes" : "" })
    .then(function () { return held ? null : call("releaseHolds", [r.sec].concat(so.pair ? [so.pair] : [])); })
    .then(function () { return load(); }).then(function () {
      ST.busy = false; ST.open = null;
      ST.flow = { kind: "seat", manual: manual, held: held, step: "done", sec: r.sec, name: r.name, undo: { key: key, status: "Invited", prev: prev, name: r.name } };
      render(); window.scrollTo(0, 0);
    }, function (e) { ST.busy = false; render(); toast("That didn't save: " + (e && e.message ? e.message : e), true); });
}
function flowStatus(key, status, kind) {
  var r = findReq(key), prev = r.status;
  ST.busy = true;
  call("updateRequest", key, { Status: status, OnDeck: "-" }).then(function () { return load(); }).then(function () {
    ST.busy = false; ST.open = null;
    ST.flow = { kind: kind, step: "done", sec: r.sec, name: r.name, undo: { key: key, status: status, prev: prev, name: r.name } };
    render(); window.scrollTo(0, 0);
  }, function (e) { ST.busy = false; render(); toast("That didn't save: " + (e && e.message ? e.message : e), true); });
}

/* ----- first run: build the tracker in this file ----- */
function formOk(u) { return /^https:\/\/forms\.(office\.com|cloud\.microsoft)\/.*[?&]id=[^&]+/i.test(String(u || "").trim()); }
function viewCreate() {
  var m = ST.missing, ok = locationOk(m.url), name = (m.url || "").split("/").pop();
  var loc = ok ? '<div class="banner ok">This file is <b>Waitlist Tracker.xlsx</b> in your <b>Waitlist Tracker</b> folder. That\'s exactly right.</div>' :
    '<div class="banner"><b>This file isn\'t in the right place yet.</b> The tool only works from a file named <b>Waitlist Tracker</b> inside a OneDrive folder named <b>Waitlist Tracker</b>.' +
    (name ? '<br>This file: <b>' + esc(name) + "</b>" : "") +
    '<ol class="how" style="margin-top:.5rem"><li>Close this file.</li><li>In OneDrive, open <b>My files</b>. Make a folder named <b>Waitlist Tracker</b> (if you haven\'t).</li><li>In that folder, click the blue <b>+</b> button, then <b>Excel workbook</b>.</li><li>At the top left, click the name <b>Book</b> and change it to <b>Waitlist Tracker</b>.</li><li>Open the Waitlist Tool in that new file: on the <b>Home</b> tab, click the <b>•••</b> at the far right, then <b>Waitlist Tool</b> at the bottom.</li></ol></div>';
  if (m.partial) return header("This file looks half set up") + '<div class="card"><p>Some of the tracker\'s tabs are here and some are missing. To avoid mixing things up, the tool won\'t change this file.</p><p class="muted small">Start over with a new blank file named Waitlist Tracker, in the Waitlist Tracker folder.</p></div>';
  function f(id, label, val, hint, type) {
    return '<div class="field"><label for="c-' + id + '">' + label + "</label>" + (type === "area" ? '<textarea id="c-' + id + '" name="' + id + '" placeholder="' + esc(hint || "") + '">' + esc(val) + "</textarea>" :
      '<input id="c-' + id + '" name="' + id + '" type="' + (type || "text") + '" value="' + esc(val) + '">') + (hint && type !== "area" ? '<span class="hint">' + hint + "</span>" : "") + "</div>";
  }
  return '<div class="setupwrap">' + header("Welcome to the Waitlist Tool", "First, it sets up this file as your tracker. About 2 minutes.") + loc +
    '<form class="card" data-form="create"><h2>About you</h2><p class="muted small">Students see these in their emails. You can change any of them later in <b>Your details</b>.</p>' +
    f("TeacherName", "Your name as students see it", "", "For example: Prof. Lee") +

    f("Signature", "Your email signature", "", "Best,\nJordan Lee\nAdjunct Professor, English\nDiablo Valley College", "area") +
    '<span class="hint" style="margin:-.4rem 0 .7rem">Plain text. It ends every email students get.</span>' +
    f("InviteWindowHours", "Hours an invited student has to register", "24", "Most teachers use 24.", "number") +
    f("FinalNote", "Note for students who don't get a seat", FINAL_NOTE, "Added to the last email those students get.") +
    '<label class="check"><input type="checkbox" name="multi"> I teach at more than one college</label><span class="hint" style="margin:-.5rem 0 .8rem">Adds a College box to each section. If you check this, leave the college out of your signature.</span>' +
        '<p class="err" data-err></p><button class="btn pri wide" type="submit">Set up my tracker</button>' +
    '<p class="small muted" style="margin-top:.5rem">This adds the tool\'s hidden storage tabs to this file. You never need to open them.</p></form></div>';
}
function createTracker(d) {
  return Excel.run(function (ctx) {
    var wb = ctx.workbook, sheets = wb.worksheets;
    sheets.load("items/name");
    var REQ = ["Section", "Name", "StudentID", "Email", "Source", "Status", "Position", "Requested", "Invited", "Notes", "Order", "SentStatus", "SentPosition", "NoShowFlag", "Key", "OnDeck", "FormResponse", "Held"];
    return ctx.sync().then(function () {
      var names = sheets.items.map(function (w) { return w.name; });
      var front = names.indexOf("Waitlist Tool") >= 0 ? sheets.getItem("Waitlist Tool") : sheets.items[0];
      if (names.indexOf("Waitlist Tool") < 0) front.name = "Waitlist Tool";
      function sheet(n) { return names.indexOf(n) >= 0 ? sheets.getItem(n) : sheets.add(n); }
      function col(i) { return String.fromCharCode(65 + i); }
      function fmt(ws, letter, f, n) { var a = []; for (var i = 0; i < n; i++) a.push([f]); ws.getRange(letter + "2:" + letter + (n + 1)).numberFormat = a; }
      function make(ws, name, cols, rows) {
        var all = [cols].concat(rows.length ? rows : [cols.map(function () { return ""; })]);
        ws.getRange("A1:" + col(cols.length - 1) + all.length).values = all;
        var t = ws.tables.add("A1:" + col(cols.length - 1) + all.length, true); t.name = name; t.style = "TableStyleMedium2";
        ws.getRange("A:" + col(cols.length - 1)).format.columnWidth = 110;
        return t;
      }
      var rq = sheet("Requests"); fmt(rq, "A", "@", 600); fmt(rq, "C", "@", 600); fmt(rq, "H", "ddd m/d h:mm AM/PM", 600); fmt(rq, "I", "ddd m/d h:mm AM/PM", 600);
      var rt = make(rq, "Requests", REQ, []);
      var sc = sheet("Sections"); fmt(sc, "A", "@", 60); fmt(sc, "C", "ddd m/d/yyyy", 60);
      make(sc, "Sections", ["Section", "Course", "Last day to add", "FinalSent", "Details", "Pair", "College"], []);
      var em = sheet("Emails");
      make(em, "Emails", ["Key", "When it's sent", "Subject", "Message"], EMAIL_DEFAULTS.map(function (e) { return [e.key, e.when, e.subject, e.message]; }));
      em.getRange("D:D").format.columnWidth = 420; em.getRange("A:D").format.wrapText = true;
      var st = sheet("Settings");
      var vals = { TeacherName: d.TeacherName, InviteWindowHours: d.InviteWindowHours, AddFormLink: d.AddFormLink, TrackerLink: fileUrl(), FinalNote: d.FinalNote, LastFormResponse: 0, Signature: d.Signature };
      make(st, "Settings", ["Setting", "Value", "What it does"], SETTINGS_ROWS.map(function (r) { return [r[0], vals[r[0]] !== undefined ? vals[r[0]] : r[1], r[2]]; }));
      return ctx.sync().then(function () {
        rt.getDataBodyRange().getRow(0).formulas = [REQ.map(function (c) { return c === "Position" ? POS_F : c === "Key" ? KEY_F : ""; })];
        /* the front page: a plain backdrop */
        front.getRange("A1:AN120").format.fill.color = "#0D0907";
        front.getRange("A1:AN120").format.font.color = "#C4B59E";
        front.getRange("B3").values = [["Waitlist Tool"]]; front.getRange("B3").format.font.size = 28; front.getRange("B3").format.font.bold = true; front.getRange("B3").format.font.color = "#F5EBD9";
        front.getRange("B5").values = [["Everything happens in the Waitlist Tool. It opens by itself when you open this file."]]; front.getRange("B5").format.font.size = 13;
        front.getRange("B6").values = [["Closed it? Click the Waitlist tab at the top, then Waitlist Tool."]];
        front.getRange("B8").values = [["Keep this file's name and folder: OneDrive > Waitlist Tracker > Waitlist Tracker.xlsx"]]; front.getRange("B8").format.font.italic = true; front.getRange("B8").format.font.color = "#7A6248";
        try { front.showGridlines = false; front.showHeadings = false; } catch (e) {}
        front.activate();
        ["Requests", "Sections", "Emails", "Settings"].forEach(function (n) { sheets.getItem(n).visibility = "Hidden"; });
        return ctx.sync();
      });
    });
  }).then(function () { docSetting("Office.AutoShowTaskpaneWithDocument", true); });
}

/* ----- student emails, edited here ----- */
function viewEmails() {
  var cur = {}; (ST.d.emails || []).forEach(function (e) { cur[e.key] = e; });
  var legend = '<div class="card"><h3>Fill-ins</h3><p class="small muted">The tool swaps these for each student. Type them exactly, with the curly brackets.</p><ul class="how">' +
    FILLINS.map(function (f) { return "<li><code>" + esc(f[0]) + "</code> " + esc(f[1].replace("from Sections tab", "from Your sections").replace("Your FinalNote from Settings", "Your note for students who don't get a seat")) + "</li>"; }).join("") + "</ul></div>";
  return '<div class="setupwrap">' + backBar() + header("Student emails", "What each email says. Every email also ends with your signature, and the waitlist ones get a Leave the waitlist button.") +
    '<div class="card"><h3>See them in your inbox</h3><p>Get one sample of every student email, filled in with a made-up student. They arrive within about 5 minutes.</p><button class="btn pri" data-act="preview" type="button">Email me the preview</button></div>' + legend +
    '<form data-form="emails">' + EMAIL_DEFAULTS.map(function (e, i) {
      var c = cur[e.key] || {}, subj = c.subject !== undefined && c.subject !== "" ? c.subject : e.subject, msg = c.message !== undefined && c.message !== "" ? c.message : e.message;
      return '<div class="card"><div class="kicker">' + esc(e.when) + '</div><div class="field" style="margin-top:.5rem"><label for="es-' + i + '">Subject</label><input id="es-' + i + '" name="s-' + e.key + '" type="text" value="' + esc(subj) + '"></div>' +
        '<div class="field"><label for="em-' + i + '">Message</label><textarea id="em-' + i + '" name="m-' + e.key + '" style="min-height:9rem">' + esc(msg) + "</textarea><span class=\"hint\">A blank line starts a new paragraph.</span></div>" +
        '<button class="linkish" type="button" data-act="emailreset" data-key="' + e.key + '" data-i="' + i + '">Put back the original wording</button></div>';
    }).join("") + '<p class="err" data-err></p><div class="row"><button class="btn pri" type="submit">Save the emails</button><button class="btn" type="button" data-act="home">Cancel</button></div></form></div>';
}
function saveEmails(list) {
  return Excel.run(function (ctx) {
    var t = ctx.workbook.tables.getItem("Emails"), b = t.getDataBodyRange().load("values"), h = t.getHeaderRowRange().load("values");
    return ctx.sync().then(function () {
      var cols = h.values[0], kk = colIndex(cols, "Key"), ks = colIndex(cols, "Subject"), km = colIndex(cols, "Message"), kw = cols.indexOf("When it's sent");
      list.forEach(function (e) {
        var i = b.values.findIndex(function (r) { return str(r[kk]) === e.key; });
        if (i >= 0) { b.getCell(i, ks).values = [[e.subject]]; b.getCell(i, km).values = [[e.message]]; }
        else { var row = cols.map(function () { return ""; }); row[kk] = e.key; row[ks] = e.subject; row[km] = e.message; if (kw >= 0) row[kw] = e.when; t.rows.add(null, [row]); }
      });
      return ctx.sync();
    });
  });
}

/* ----- QR code ----- */
function viewSign() {
  var u = str(ST.d.set.AddFormLink), name = str(ST.d.set.TeacherName);
  if (!formOk(u)) return backBar() + header("QR code") + '<div class="card"><p>Add your form link first, in <b>Your details</b>. The QR code points to it.</p><button class="btn pri" data-act="go" data-v="settings">Open Your details</button></div>';
  var qr = ""; try { var c = qrcode(0, "M"); c.addData(u); c.make(); qr = c.createSvgTag({ cellSize: 6, margin: 2, scalable: true }); } catch (e) { qr = "<p>The QR code couldn't be made.</p>"; }
  return backBar() + header("QR code", "Students scan it to ask for a seat. Project it on the classroom screen, or print it.") +
    '<div id="sign" class="card"><h3>Want a seat in this class?</h3><p class="sub">Scan to join my add list.</p><div class="qr">' + qr + '</div><div class="signwho">' + esc(name) + '</div><div class="small muted signurl">' + esc(u) + "</div></div>" +
    '<div class="row"><button class="btn pri" data-act="print">Print</button><button class="btn" data-act="copy" data-text="' + esc(u) + '" data-msg="Copied your form link.">Copy the form link</button></div>';
}

/* ----- theme ----- */
var THEMES = [
  { id: "ember", name: "Ember dark", ds: "Dark, with an orange accent.", sw: ["#0d0907", "#17110d", "#fd5a1e", "#f5ebd9"] },
  { id: "ember-light", name: "Ember light", ds: "Light, with an orange accent.", sw: ["#f5efe4", "#fffcf6", "#d64200", "#1f160e"] },
  { id: "dvc-dark", name: "DVC dark", ds: "Dark, in DVC green.", sw: ["#0b1410", "#111e17", "#3fa86a", "#e9f2ec"] },
  { id: "dvc", name: "DVC light", ds: "Light, in DVC green.", sw: ["#f3f6f4", "#ffffff", "#1b6b3a", "#122219"] }
];
function viewTheme() {
  var cur = ST.d.theme || "";
  var first = !cur;
  return header(first ? "Pick a color theme" : "Color theme", first ? "One quick choice before you start." : "", first ? null : "main") +
    '<div class="themes" role="group" aria-label="Theme">' + THEMES.map(function (t) {
      return '<button class="themecard" aria-pressed="' + (cur === t.id) + '" data-act="settheme" data-t="' + t.id + '"><span class="sw">' +
        t.sw.map(function (c) { return '<span style="background:' + c + '"></span>'; }).join("") + '</span><span class="nm">' + t.name + '</span><span class="ds">' + t.ds + "</span></button>";
    }).join("") + "</div>" + '<p class="small muted">You can change this any time with <b>Theme</b> on the start page.</p>';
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
    f("AddFormLink", "Your Add Request form link", str(s.AddFormLink), "The link students use to ask for a seat. The QR code uses it.") +
    f("InviteWindowHours", "Hours an invited student has to register", str(s.InviteWindowHours) || "24", "", "number") +
    f("Signature", "Signature on every student email", str(s.Signature), ST.d.multi ? "You teach at more than one college, so leave the college out of your signature." : "", "area") +
    '<label class="check"><input type="checkbox" name="multi"' + (ST.d.multi ? " checked" : "") + '> I teach at more than one college</label><span class="hint" style="margin:-.5rem 0 .8rem">Adds a College box to each section, and shows the college next to each class on your form.</span>' +

    f("FinalNote", "Note for students who don't get a seat", str(s.FinalNote), "", "area") +
    '<p class="err" data-err></p><div class="row"><button class="btn pri" type="submit">Save</button><button class="btn" type="button" data-act="home">Cancel</button></div></form>';
}
function viewClear() {
  var n = ST.d.reqs.length, m = ST.d.secs.length;
  return header("Clear last term", "", "main") + '<div class="card"><p>This removes all ' + plural(m, "section") + " and all " + plural(n, "student") + " from the tracker, so you can set up the new term.</p>" +
    '<p><b>Want a record of this term first?</b> Click <b>Make a report</b>. The report goes on its own sheet, and clearing doesn\'t touch it.</p><p><button class="btn" data-act="report">Make a report</button></p>' +
    '<p class="small muted">No emails go out. Your form, your email wording and your details stay. If you clear by mistake, OneDrive\'s version history can bring the file back (File, then Info, then Version History).</p>' +
    '<div class="row"><button class="btn danger" data-act="doclear">Yes, clear last term</button><button class="btn" data-act="home">Cancel</button></div></div>';
}

/* ---------------- report ----------------
   One sheet, "Waitlist Report", rebuilt each time: a count per section, then every student who was on a list and what happened. */
function outcomeOf(r) {
  if (r.status === "Enrolled") return "Got a seat";
  if (r.status === "Invited") return "Offered a seat, still deciding";
  if (r.status === "Waiting") return "Still waiting";
  if (r.status === "Closed") return "Never offered a seat (add period ended)";
  if (r.status === "Withdrawn") return r.invited ? "Left after being offered a seat" : "Left the list on their own";
  if (r.status === "Removed") return r.invited ? "Offered a seat, didn't register" : "Taken off by you";
  return r.status;
}
var OUTCOMES = ["Got a seat", "Offered a seat, still deciding", "Offered a seat, didn't register", "Left after being offered a seat",
  "Left the list on their own", "Taken off by you", "Still waiting", "Never offered a seat (add period ended)"];
function reportRows() {
  var d = ST.d, secs = d.secs.map(function (x) { return x.sec; });
  d.reqs.forEach(function (r) { if (secs.indexOf(r.sec) < 0) secs.push(r.sec); });
  var how = { "InSite waitlist": "InSite waitlist", "Form": "Your form", "Added by you": "Added by you" };
  var fmt = function (dt) { return dt ? stamp(dt) : ""; };
  var head = ["Section", "Course", "On the list"].concat(OUTCOMES);
  var count = function (list) { return [list.length].concat(OUTCOMES.map(function (o) { return list.filter(function (r) { return outcomeOf(r) === o; }).length; })); };
  var rows = [["Waitlist report", "", "Made " + stamp()], [""], head];
  secs.forEach(function (sec) {
    var so = d.secs.filter(function (x) { return x.sec === sec; })[0] || {};
    rows.push([sec, so.course || ""].concat(count(d.reqs.filter(function (r) { return r.sec === sec; }))));
  });
  if (secs.length > 1) rows.push(["All sections", ""].concat(count(d.reqs)));
  rows.push([""], ["Section", "Name", "Student ID", "Email", "How they joined", "Joined the list", "Offered a seat", "What happened", "Note"]);
  var detail = d.reqs.slice().sort(function (a, b) { return secs.indexOf(a.sec) - secs.indexOf(b.sec) || a.order - b.order; });
  detail.forEach(function (r) {
    rows.push([r.sec, r.name, r.id, r.email, how[r.source] || r.source, fmt(r.requested), fmt(r.invited), outcomeOf(r) + (r.status === "Waiting" && r.pos ? " (#" + r.pos + ")" : ""), r.notes]);
  });
  var w = Math.max.apply(null, rows.map(function (x) { return x.length; }));
  return { rows: rows.map(function (x) { return x.concat(Array(w - x.length).fill("")); }), heads: [2, rows.length - detail.length - 1] };
}
function writeReport(rows, heads) {
  return Excel.run(function (ctx) {
    var old = ctx.workbook.worksheets.getItemOrNullObject("Waitlist Report");
    return ctx.sync().then(function () {
      if (!old.isNullObject) old.delete();
      var ws = ctx.workbook.worksheets.add("Waitlist Report");
      var last = String.fromCharCode(64 + rows[0].length);
      ws.getRange("A1:" + last + rows.length).values = rows;
      ws.getRange("A1").format.font.bold = true; ws.getRange("A1").format.font.size = 14;
      heads.forEach(function (h) { ws.getRange("A" + (h + 1) + ":" + last + (h + 1)).format.font.bold = true; });
      ws.getRange("A1:" + last + rows.length).format.autofitColumns();
      ws.activate();
      return ctx.sync();
    });
  });
}

/* ---------------- actions ---------------- */
function run(promise, okMsg) {
  ST.busy = true;
  return promise.then(function (r) { ST.open = null; if (okMsg) toast(typeof okMsg === "function" ? okMsg(r) : okMsg); return load(); })
    .catch(function (e) { toast("That didn't save: " + (e && e.message ? e.message : e), true); })
    .then(function () { ST.busy = false; render(); });
}
function setStatus(key, status, msg) {
  var r = findReq(key), prev = r.status;
  ST.busy = true;
  call("updateRequest", key, { Status: status, OnDeck: "-" }).then(function () { ST.open = null; ST.more = null; return load(); })
    .then(function () {
      ST.busy = false; render();
      toast(r.name + msg, false, { label: "Undo", fn: function () { undoStatus(key, status, prev, r.name); } });
    }, function (e) { ST.busy = false; render(); toast("That didn't save: " + (e && e.message ? e.message : e), true); });
}
function undoStatus(key, status, prev, name) {
  load().then(function () {
    var r = findReq(key);
    if (!r) throw new Error(name + " isn't in the tracker anymore.");
    if (r.status !== status) throw new Error(name + " has changed since then, so there's nothing to undo.");
    if (r.sent === status && prev !== "Enrolled") throw new Error("The email to " + first(name) + " already went out, so this can't be undone. Change their status on their card instead.");
    return run(call("updateRequest", key, { Status: prev, OnDeck: "-" }), "Undone. " + name + " is back to " + prev.toLowerCase() + ".");
  }).catch(function (e) { toast(e.message || String(e), true); });
}
function findReq(key) { return ST.d.reqs.filter(function (r) { return r.key === key; })[0]; }
var ACTIONS = {
  refresh: function () { return load().then(render); },
  go: function (el) { ST.view = el.dataset.v; ST.open = null; ST.form = null; render(); window.scrollTo(0, 0); },
  step: function (el) { ST.step = +el.dataset.n; ST.form = null; render(); window.scrollTo(0, 0); },
  sec: function (el) { ST.sec = el.dataset.sec; ST.open = null; render(); },
  ask: function (el) { ST.open = el.dataset.key; render(); },
  cancel: function () { ST.open = null; render(); },
  more: function (el) { ST.more = ST.more === el.dataset.key ? null : el.dataset.key; ST.open = null; render(); },
  addhand: function (el) { var s = el.dataset.sec || ST.sec; if (!s) return; ST.form = { kind: "manual", sec: s }; render(); },
  showstu: function (el) { ST.sec = el.dataset.sec; ST.more = el.dataset.key; ST.q = ""; render(); var t = document.querySelector('[data-form="student"]'); if (t) t.scrollIntoView({ block: "center" }); },
  copy: function (el) {
    var t = el.dataset.text, done = function () { toast(el.dataset.msg || "Copied " + t + "."); };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(t).then(done, fallback); else fallback();
    function fallback() { var a = document.createElement("textarea"); a.value = t; document.body.appendChild(a); a.select(); try { document.execCommand("copy"); done(); } catch (e) { var pre = el.parentNode.querySelector("[data-copyfail]"); if (pre) pre.hidden = false; toast(el.dataset.fail || "Select the ID and press Ctrl+C.", true); } a.remove(); }
  },
  invite: function (el) { setStatus(el.dataset.key, "Invited", " is marked invited. Their email goes out within about 5 minutes."); },
  registered: function (el) { setStatus(el.dataset.key, "Enrolled", " is enrolled and off the waitlist."); },
  noreg: function (el) { setStatus(el.dataset.key, "Removed", " is off the list. The next student is at the top."); },
  off: function (el) { setStatus(el.dataset.key, "Removed", " is off the list. Everyone behind them moves up."); },
  newsec: function () { ST.form = { kind: "section", pre: null }; if (ST.view === "main" || (ST.d.started && !ST.view)) ST.view = "main"; render(); },
  editsec: function (el) { var s = ST.d.secs.filter(function (x) { return x.sec === el.dataset.sec; })[0]; ST.form = { kind: "section", pre: s }; render(); },
  delsec: function (el) { run(call("editSection", el.dataset.sec, null), "Section " + el.dataset.sec + " removed."); },
  cancelform: function () { ST.form = null; render(); },
  openpaste: function (el) { var s = el.dataset.sec || ST.sec; if (!s) return; ST.paste[s] = { text: "", rows: null, manual: false }; ST.sec = s; render(); },
  closepaste: function (el) { delete ST.paste[el.dataset.sec]; render(); },
  manual: function (el) { ST.paste[el.dataset.sec].manual = true; render(); },
  droprow: function (el) { var p = ST.paste[el.dataset.sec]; p.rows.splice(+el.dataset.i, 1); render(); },
  addpaste: function (el) {
    var sec = el.dataset.sec, all = ST.paste[sec].rows, sy = syncDiff(sec, all);
    if (sy.sync) {
      var typed = {}; sy.fresh.forEach(function (r) { typed[r.id] = r; });
      return run(call("syncInsite", sec, all.map(function (r) { return typed[r.id] || r; })).then(function (r) { delete ST.paste[sec];
        if (ST.view === "flow" && ST.flow && ST.flow.kind === "add") { ST.flow.step = "done"; ST.flow.msg = sec + " synced"; }
        return r; }), function (r) {
        return sec + " synced: " + plural(r.added, "student") + " added, " + plural(r.removed, "student") + " taken off." + (r.added ? " New students' emails go out within about 5 minutes." : "");
      });
    }
    var rows = all;
    run(call("addStudents", sec, rows).then(function (r) { delete ST.paste[sec];
      if (ST.view === "flow" && ST.flow && ST.flow.kind === "add") { ST.flow.step = "done"; ST.flow.msg = plural(r.added, "student") + " put on the " + sec + " waitlist" + (r.skipped ? " (" + r.skipped + " already on the list)" : ""); }
      return r; }), function (r) {
      return plural(r.added, "student") + " put on the " + sec + " waitlist." + (r.skipped ? " " + plural(r.skipped, "student was", "students were") + " already on the list." : "") + (r.added ? " Their emails go out within about 5 minutes." : "");
    });
  },
  nolist: function (el) { run(call("setNoWaitlist", noWaitlist().concat([el.dataset.sec]))); },
  undolist: function (el) { run(call("setNoWaitlist", noWaitlist().filter(function (x) { return x !== el.dataset.sec; }))); },
  start: function () {
    run(call("setTermStarted", fmtDay(new Date()))
      .then(function () { ST.step = null; ST.view = null; }), "Setup is done. When something happens, pick it on this page.");
  },
  emails_old: function () {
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
  if (e.key === "Escape" && (ST.open || ST.form || ST.more || ST.view === "help")) { ST.open = null; ST.form = null; ST.more = null; if (ST.view === "help") ST.view = null; render(); }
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
  if (t.dataset.find) {
    ST.q = t.value; clearTimeout(ST.findTimer);
    ST.findTimer = setTimeout(function () { var pos = t.selectionStart; render(); var nt = document.getElementById("find"); if (nt) { nt.focus(); nt.selectionStart = nt.selectionEnd = pos; } }, 200);
  }
});
document.addEventListener("change", function (e) {
  var t = e.target;
  if (t.hasAttribute && t.hasAttribute("data-when")) {
    var wf = t.closest("form"), tb = wf.querySelector("[data-timed]");
    if (tb) tb.hidden = wf.elements.mode.value === "Online, no set meeting times";
    var pv = wf.querySelector("[data-whenprev]"); if (pv) pv.innerHTML = whenPreview(composeWhen(wf));
  }
  if (t.dataset.formdone) { run(call("setFormListDone", t.checked)); return; }
  if (t.dataset.pdf && t.files && t.files[0]) { readWaitlistPdf(t.dataset.pdf, t.files[0]); return; }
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
    var orig = v("orig"), sec = orig || v("sec"), course = v("course"), last = v("last"), det = composeWhen(f), pr = f.elements.pair ? f.elements.pair.value : "";
    if (!orig) {
      if (!/^\d{3,6}$/.test(sec)) return bad("Type the section number, digits only (like 2982).");
      if (ST.d.secs.some(function (s) { return s.sec === sec; })) return bad("Section " + sec + " is already on your list.");
    }
    var col = v("college");
    if (ST.d.multi && !col) return bad("Type the college for this section, like DVC.");
    if (!f.elements.mode.value) return bad("Pick how the class is taught.");
    if (!last) return bad("Pick the last day to add. It's in InSite or your college's calendar.");
    ST.form = null;
    var oldPair = orig ? (ST.d.secs.filter(function (x) { return x.sec === orig; })[0] || {}).pair : "";
    var p = orig ? call("editSection", orig, { Course: course, "Last day to add": last, Details: det, Pair: pr, College: col }) : call("addSection", sec, course, last, { Details: det, Pair: pr, College: col });
    if (oldPair && oldPair !== pr) p = p.then(function () { return call("editSection", oldPair, { Pair: "" }); });
    if (pr) p = p.then(function () { return call("editSection", pr, { Pair: sec }); });
    run(p.then(function () { if (!orig && ST.d.started) ST.sec = sec; }), orig ? "Section " + sec + " saved." : "Section " + sec + " added.");
  } else if (kind === "addid") {
    var as = f.dataset.sec, aid = v("id");
    if (!/^\d{7}$/.test(aid)) return bad("The student ID is 7 digits.");
    var asc = ST.d.secs.filter(function (x) { return x.sec === as; })[0] || {};
    var hit = ST.d.reqs.filter(function (r) { return (r.sec === as || r.sec === asc.pair) && r.id === aid && (r.status === "Waiting" || r.status === "Invited"); })[0];
    if (hit && hit.status === "Invited") return bad(hit.name + " (ID " + aid + ") is already invited.");
    if (hit) { ST.flow.key = hit.key; ST.flow.askNew = null; ST.flow.step = "who"; ST.open = null; render(); window.scrollTo(0, 0); return; }
    if (!ST.flow.askNew || ST.flow.askNew.id !== aid) { ST.flow.askNew = { id: aid }; render(); return; }
    var an = v("name"), ae = v("email");
    if (!an) return bad("Type the student's name.");
    if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(ae)) return bad("Type the student's email.");
    ST.flow.newStudent = { name: an, id: aid, email: ae.toLowerCase(), sec: as }; ST.flow.askNew = null; ST.flow.step = "who"; ST.open = null; render(); window.scrollTo(0, 0);
  } else if (kind === "manual") {
    var s = f.dataset.sec, name = v("name"), id = v("id"), email = v("email");
    if (!name) return bad("Type the student's name.");
    if (!/^\d{7}$/.test(id)) return bad("The student ID is 7 digits.");
    if (!/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(email)) return bad("Type the student's email.");
    run(call("addStudents", s, [{ name: name, id: id, email: email.toLowerCase() }], "Added by you").then(function (r) { if (ST.paste[s]) ST.paste[s].manual = false; if (ST.form && ST.form.kind === "manual") ST.form = null;
      if (ST.view === "flow" && ST.flow && ST.flow.kind === "add") { ST.flow.step = "done"; ST.flow.msg = r.added ? name + " is on the " + s + " waitlist" : name + " was already on the list"; }
      return r; }),
      function (r) { return r.added ? name + " is on the " + s + " waitlist. Their email goes out within about 5 minutes." : name + " is already on the list for " + s + "."; });
  } else if (kind === "create") {
    var name = v("TeacherName"), link = v("AddFormLink"), hrs0 = v("InviteWindowHours");
    if (!name) return bad("Type your name as students see it.");

    if (!/^\d+$/.test(hrs0) || +hrs0 < 1) return bad("Hours must be a whole number, like 24.");
    if (!locationOk(ST.missing.url)) return bad("This file isn't Waitlist Tracker.xlsx in the Waitlist Tracker folder. Follow the steps in the box above.");
    run(call("createTracker", { TeacherName: name, AddFormLink: "", InviteWindowHours: +hrs0, Signature: f.elements.Signature.value, FinalNote: v("FinalNote") })
      .then(function (r) { return call("setMulti", f.elements.multi.checked).then(function () { return r; }); })
      .then(function () { ST.view = null; ST.step = 1; }), "Your tracker is set up.");
  } else if (kind === "emails") {
    var list = EMAIL_DEFAULTS.map(function (e) { return { key: e.key, when: e.when, subject: f.elements["s-" + e.key].value.trim(), message: f.elements["m-" + e.key].value.replace(/\r/g, "").trim() }; });
    var empty = list.filter(function (e) { return !e.subject || !e.message; })[0];
    if (empty) return bad("Each email needs a subject and a message. Use Put back the original wording if you're not sure.");
    run(call("saveEmails", list).then(function () { ST.view = null; }), "The student emails are saved. New emails use the new wording.");
  } else if (kind === "formlink") {
    var fl = v("link");
    if (!formOk(fl)) return bad("That doesn't look like the full form link. It starts with https://forms. and has id= in it. Use Collect responses, then Copy link.");
    run(call("saveSettings", { AddFormLink: fl }).then(function () { return call("setFormListDone", true); }), "Your form link is saved.");
  } else if (kind === "student") {
    var key = f.dataset.key, nm = v("Name"), sid = v("StudentID"), em = v("Email");
    if (!nm) return bad("The name can't be blank.");
    if (!/^\d{7}$/.test(sid)) return bad("The student ID is 7 digits.");
    if (em && !/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(em)) return bad("That email doesn't look complete.");
    run(call("updateRequest", key, { Name: nm, StudentID: sid, Email: em.toLowerCase(), Notes: f.elements.Notes.value }).then(function () { ST.more = null; }), nm + "'s details are saved.");
  } else if (kind === "settings") {
    var hrs = v("InviteWindowHours");
    if (!/^\d+$/.test(hrs) || +hrs < 1) return bad("Hours must be a whole number, like 24.");
    if (v("AddFormLink") && !formOk(v("AddFormLink"))) return bad("That form link doesn't look complete. It starts with https://forms. and has id= in it.");
    run(call("saveSettings", { AddFormLink: v("AddFormLink"), TeacherName: v("TeacherName"), TeacherEmail: v("TeacherEmail"), InviteWindowHours: +hrs, Signature: f.elements.Signature.value, FinalNote: f.elements.FinalNote.value })
      .then(function () { return call("setMulti", f.elements.multi.checked); })
      .then(function () { ST.view = null; }), "Your details are saved.");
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
  if (!ST.d) return header("Waitlist Tool", "This file isn't set up yet") + (ST.winErr ? '<div class="banner">' + esc(ST.winErr) + "</div>" : "") +
    '<div class="card"><p>The tool sets up this file in its own window.</p><button class="btn pri wide" data-act="openwin"' + (DLG ? " disabled" : "") + ">" + (DLG ? "Window is open" : "Open the Waitlist Tool") + "</button></div>" +
    '<p><button class="linkish" data-act="inpanel">Use it here in the panel instead</button></p>';
  var d = ST.d, sub = d.started ? (addPeriodOver() ? "The add period is over" : "Set up " + esc(d.started)) : "Not set up for this term yet";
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
ACTIONS.print = function () { window.print(); };
ACTIONS.emailreset = function (el) {
  var e = EMAIL_DEFAULTS.filter(function (x) { return x.key === el.dataset.key; })[0];
  document.getElementById("es-" + el.dataset.i).value = e.subject; document.getElementById("em-" + el.dataset.i).value = e.message;
};
ACTIONS.home = function () { ST.view = null; ST.flow = null; ST.open = null; ST.more = null; ST.form = null; ST.q = ""; render(); window.scrollTo(0, 0); };
ACTIONS.flow = function (el) { if (el.getAttribute("aria-disabled") === "true") return; startFlow(el.dataset.k, el.dataset.key); if (el.dataset.manual) { ST.flow.manual = true; render(); } };
ACTIONS.fpick = function (el) {
  if (el.getAttribute("aria-disabled") === "true") return;
  if (el.dataset.k2) ST.flow.kind = el.dataset.k2;
  if (el.dataset.sec) ST.flow.sec = el.dataset.sec;
  if (el.dataset.key) { ST.flow.key = el.dataset.key; var r = findReq(el.dataset.key); if (r) ST.flow.sec = r.sec; }
  else if (ST.flow.kind === "seat") { ST.flow.key = null; ST.flow.newStudent = null; ST.flow.askNew = null; }
  ST.flow.picked = !!el.dataset.picked;
  ST.flow.step = el.dataset.step || null; ST.flow.undo = null; ST.open = null; render(); window.scrollTo(0, 0);
};
ACTIONS.report = function (el) { if (el && el.getAttribute && el.getAttribute("aria-disabled") === "true") return;
  var r = reportRows();
  run(call("writeReport", r.rows, r.heads), "Report made. It's on the Waitlist Report sheet, at the bottom of the spreadsheet. Making it again replaces it.");
};
ACTIONS.preview = function () {
  run(call("saveSettings", { PreviewRequested: stamp() }), "Preview requested. One sample of every student email arrives in your inbox within about 5 minutes.");
};
ACTIONS.finvite = function (el) { flowInvite(el.dataset.key, false); };
ACTIONS.fheld = function (el) { flowInvite(el.dataset.key, true); };
ACTIONS.fnewinvite = function () {
  var F = ST.flow, n = F.newStudent; ST.busy = true;
  call("addStudents", F.sec, [{ name: n.name, id: n.id, email: n.email }], "Added by you", "Invited").then(function () { return load(); }).then(function () {
    ST.busy = false; ST.open = null;
    ST.flow = { kind: "seat", manual: true, step: "done", sec: F.sec, name: n.name, undo: null };
    render(); window.scrollTo(0, 0);
  }, function (e) { ST.busy = false; render(); toast("That didn't save: " + (e && e.message ? e.message : e), true); });
};
ACTIONS.fregistered = function (el) { flowStatus(el.dataset.key, "Enrolled", "registered"); };
ACTIONS.fnoreg = function (el) { flowStatus(el.dataset.key, "Removed", "noreg"); };
ACTIONS.foff = function (el) { flowStatus(el.dataset.key, "Removed", "off"); };
ACTIONS.flowundo = function () { var u = ST.flow.undo; ST.flow.undo = null; undoStatus(u.key, u.status, u.prev, u.name); };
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
      if (ST.busy || ST.open || ST.form || ST.more || ST.q || Object.keys(ST.paste).length || document.hidden || editing()) return;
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
    if ((ST.d || ST.missing) && Office.context.requirements.isSetSupported("DialogApi", "1.2")) openWindow();
  }).catch(function (e) { $("#app").innerHTML = '<div class="card"><p>The panel couldn\'t read the tracker: ' + esc(e.message || e) + '</p><button class="btn" data-act="refresh">Try again</button></div>'; });
  setInterval(function () {
    if (ST.busy || ST.open || ST.form || ST.more || ST.q || Object.keys(ST.paste).length || document.hidden || editing()) return;
    load().then(render).catch(function () {});
  }, 30000);
});
