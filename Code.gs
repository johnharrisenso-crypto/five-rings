/**
 * Five Rings guide endpoint, version 2 (2026-12-27: Caress added).
 * Stores the notes, "read" marks and problem reports from the reading guide.
 * It makes its own Google Sheet, "Five Rings guide data", the first time it runs.
 *
 * Deploy: Deploy > New deployment > type Web app. Execute as "Me". Who has access "Anyone".
 * After any edit: Deploy > Manage deployments > pencil > New version > Deploy (the /exec URL stays).
 *
 * FAMILY_CODE is the only lock. It travels in the family link (after #k=), never in the public
 * page or repo. Anyone with the full family link can read and write notes, so share it only with them.
 */
var FAMILY_CODE = "__CODE__";
var WHO = ["Will", "Caress", "Courtney", "Cass"];
var TABS = {
  Notes: ["ID", "At", "Who", "Section", "Text", "Removed"],
  Marks: ["ID", "At", "Who", "Section"],
  Reports: ["ID", "At", "Who", "Where", "Text", "Device", "Status"]
};

function doGet() { return out({ ok: true, app: "Five Rings guide", version: 2 }); }
function doPost(e) {
  try {
    var p = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (p.k !== FAMILY_CODE) return out({ ok: false, error: "code" });
    if (p.action === "state") return out(state());
    if (WHO.indexOf(p.who) < 0) return out({ ok: false, error: "who" });
    if (!/^[A-Za-z0-9-]{6,60}$/.test(String(p.id || ""))) return out({ ok: false, error: "id" });
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      if (p.action === "note") add("Notes", [p.id, now(), p.who, cut(p.section, 20), need(cut(p.text, 4000)), ""]);
      else if (p.action === "mark") add("Marks", [p.id, now(), p.who, cut(p.section, 20)]);
      else if (p.action === "report") add("Reports", [p.id, now(), p.who, cut(p.section, 60), need(cut(p.text, 4000)), cut(p.device, 300), "New"]);
      else if (p.action === "remove") removeNote(p.id, p.who);
      else return out({ ok: false, error: "action" });
    } finally { lock.releaseLock(); }
    return out(state());
  } catch (err) { return out({ ok: false, error: String((err && err.message) || err) }); }
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function now() { return new Date().toISOString(); }
function cut(v, n) { return String(v == null ? "" : v).slice(0, n); }
function need(v) { if (!v.trim()) throw new Error("empty"); return v; }

function book() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty("SHEET_ID");
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.create("Five Rings guide data");
  props.setProperty("SHEET_ID", ss.getId());
  return ss;
}
function tab(name) {
  var ss = book(), s = ss.getSheetByName(name), head = TABS[name];
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, head.length).setNumberFormat("@").setValues([head]);
    s.setFrozenRows(1);
  }
  var h = s.getRange(1, 1, 1, head.length).getDisplayValues()[0];
  for (var i = 0; i < head.length; i++) if (h[i] !== head[i]) throw new Error(name + " column " + (i + 1) + " should be " + head[i]);
  return s;
}
function rows(name) {
  var s = tab(name), n = s.getLastRow() - 1;
  return n > 0 ? s.getRange(2, 1, n, TABS[name].length).getDisplayValues() : [];
}
function add(name, row) {
  if (rows(name).some(function (r) { return r[0] === row[0]; })) return; // the phone retried: already saved
  var s = tab(name), at = s.getLastRow() + 1, range = s.getRange(at, 1, 1, row.length);
  range.setNumberFormat("@").setValues([row]); // plain text, so nothing typed can become a formula
  if (range.getDisplayValues()[0][0] !== row[0]) throw new Error("write did not land");
}
function removeNote(id, who) {
  var all = rows("Notes");
  for (var i = 0; i < all.length; i++) if (all[i][0] === id) {
    if (all[i][2] !== who) throw new Error("not yours");
    tab("Notes").getRange(i + 2, 6).setNumberFormat("@").setValue(now());
    return;
  }
}
function state() {
  return {
    ok: true,
    notes: rows("Notes").filter(function (r) { return r[0] && !r[5]; }).map(function (r) { return { id: r[0], at: r[1], who: r[2], section: r[3], text: r[4] }; }),
    marks: rows("Marks").filter(function (r) { return r[0]; }).map(function (r) { return { id: r[0], who: r[2], section: r[3] }; })
  };
}
