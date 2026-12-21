/**
 * Buyer criteria inbox: receives the form's submissions into a "Buyers" tab of
 * the Google Sheet this script is attached to, and hands them to CBook on request.
 *
 *   POST (the form)                     appends one row, emails you a summary
 *   GET  ?key=SECRET&since=ISO_TIME     CBook pulls every submission after that time, as JSON
 *
 * Setup is in README.md. The pull key lives in Script Properties as CBOOK_KEY,
 * never in this file.
 */

const SHEET_NAME = "Buyers";
const NOTIFY = true; // email the Sheet's owner on each submission

const COLUMNS = [
  ["submitted_at", p => p.submitted_at],
  ["first_name", p => p.contact.first_name],
  ["last_name", p => p.contact.last_name],
  ["company", p => p.contact.company],
  ["email", p => p.contact.email],
  ["phone", p => p.contact.phone],
  ["contact_pref", p => p.contact.contact_pref],
  ["buyer_type", p => p.contact.buyer_type],
  ["property_types", p => list(p.criteria.property_types)],
  ["planting", p => p.criteria.planting],
  ["acres_min", p => p.criteria.acres_min],
  ["acres_max", p => p.criteria.acres_max],
  ["budget_min", p => p.criteria.budget_min],
  ["budget_max", p => p.criteria.budget_max],
  ["max_per_acre", p => p.criteria.max_per_acre],
  ["counties", p => list(p.criteria.counties)],
  ["areas_note", p => p.criteria.areas_note],
  ["water_sources", p => list(p.criteria.water_sources)],
  ["sgma", p => p.criteria.sgma],
  ["irrigation", p => list(p.criteria.irrigation)],
  ["districts", p => p.criteria.districts],
  ["timeline", p => p.criteria.timeline],
  ["financing", p => p.criteria.financing],
  ["proof_of_funds", p => p.criteria.proof_of_funds],
  ["exchange_deadline", p => p.criteria.exchange_deadline],
  ["open_to", p => list(p.criteria.open_to)],
  ["notes", p => p.criteria.notes],
  ["source", p => p.source],
  ["form_version", p => p.form_version],
  ["received_at", p => p._received_at],
  ["raw_json", p => JSON.stringify(p)]
];

function list(a) { return Array.isArray(a) ? a.join(", ") : ""; }

function sheet() {
  const book = SpreadsheetApp.getActive();
  let sh = book.getSheetByName(SHEET_NAME);
  if (!sh) sh = book.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(COLUMNS.map(c => c[0]));
    sh.setFrozenRows(1);
  }
  return sh;
}

// Text that starts with = + - @ would run as a formula in Sheets.
function safe(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "string" && /^[=+\-@]/.test(v)) return "'" + v;
  return v;
}

function clip(s, n) { return String(s || "").slice(0, n); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.form !== "farmland-buyer-criteria" || !p.contact || !p.criteria) return out({ ok: false });
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(p.contact.email || "")) return out({ ok: false });
    p.criteria.notes = clip(p.criteria.notes, 4000);
    p._received_at = new Date().toISOString();
    sheet().appendRow(COLUMNS.map(c => safe(c[1](p))));
    if (NOTIFY) notify(p);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

function notify(p) {
  const c = p.contact, k = p.criteria;
  const name = [c.first_name, c.last_name].filter(String).join(" ");
  const money = n => (n === null || n === undefined || n === "") ? "" : "$" + Number(n).toLocaleString("en-US");
  const span = (a, b, f) => (a || b) ? [f(a) || "any", f(b) || "any"].join(" to ") : "";
  const lines = [
    ["Buyer", [name, c.company].filter(String).join(", ")],
    ["Email", c.email], ["Phone", c.phone], ["Prefers", c.contact_pref], ["Type", c.buyer_type],
    ["Wants", list(k.property_types)], ["Planting", k.planting],
    ["Acres", span(k.acres_min, k.acres_max, String)],
    ["Budget", span(k.budget_min, k.budget_max, money)], ["Max per acre", money(k.max_per_acre)],
    ["Counties", list(k.counties)], ["Areas", k.areas_note],
    ["Water", list(k.water_sources)], ["SGMA", k.sgma], ["Irrigation", list(k.irrigation)], ["Districts", k.districts],
    ["Timeline", k.timeline], ["Paying", k.financing], ["Proof of funds", k.proof_of_funds],
    ["1031 deadline", k.exchange_deadline], ["Open to", list(k.open_to)], ["Notes", k.notes], ["Link source", p.source]
  ].filter(l => l[1]);
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: "New buyer criteria: " + (name || c.email),
    body: lines.map(l => l[0] + ": " + l[1]).join("\n") + "\n\nOpen the sheet: " + SpreadsheetApp.getActive().getUrl(),
    replyTo: c.email
  });
}

// CBook pulls new submissions: GET <web app url>?key=...&since=2026-12-01T00:00:00Z
function doGet(e) {
  const key = PropertiesService.getScriptProperties().getProperty("CBOOK_KEY");
  if (!key || !e.parameter.key || e.parameter.key !== key) return out({ ok: false, error: "unauthorized" });
  const since = e.parameter.since ? new Date(e.parameter.since) : new Date(0);
  const rows = sheet().getDataRange().getValues();
  const head = rows.shift() || [];
  const at = head.indexOf("received_at"), raw = head.indexOf("raw_json");
  const items = rows
    .filter(r => r[raw] && new Date(r[at]) > since)
    .map(r => { try { return JSON.parse(r[raw]); } catch (x) { return null; } })
    .filter(Boolean);
  return out({ ok: true, count: items.length, items: items });
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Run once from the editor to make a pull key for CBook. It is logged once, then copy it into CBook.
function makeCbookKey() {
  const k = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");
  PropertiesService.getScriptProperties().setProperty("CBOOK_KEY", k);
  Logger.log("CBOOK_KEY: " + k);
}
