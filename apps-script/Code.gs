/**
 * Wedding invite backend: RSVP + Blessing Wall on a Google Sheet.
 * Paste into Extensions > Apps Script of the Sheet. See SETUP.md.
 * After any change here: Deploy > Manage deployments > Edit > New version.
 */

const SHEETS = {
  RSVP:      ["Mobile", "Name", "Guests", "Events", "Note", "Created", "Updated"],
  Blessings: ["Mobile", "Name", "Blessing", "Approved", "Created", "Updated"],
  Log:       ["When", "Type", "Mobile", "Data"],
};

const LIMITS = {
  perNumberPerHour: 5,
  totalPerHour: 200,
  minFillMs: 3000,      // faster than this is almost certainly a script
  wallSize: 200,
  wallCacheSec: 60,     // a newly ticked blessing shows within this time
};

const EVENT_NAMES = ["Engagement", "Haldi", "Wedding"];

/** Run once from the editor. Safe to run again. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (name) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(SHEETS[name]);
      sh.setFrozenRows(1);
      const col = SHEETS[name].indexOf("Mobile") + 1;
      sh.getRange(1, col, sh.getMaxRows(), 1).setNumberFormat("@");
    }
  });
}

/* ---------- web endpoints ---------- */

/** Public: approved blessings only. Never returns mobile numbers. */
function doGet() {
  const cache = CacheService.getScriptCache();
  let body = cache.get("wall");
  if (!body) {
    body = JSON.stringify({ ok: true, blessings: approvedBlessings_() });
    try { cache.put("wall", body, LIMITS.wallCacheSec); } catch (e) { /* over 100KB: skip caching */ }
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || "";
    if (raw.length > 5000) throw userError_("That message is too long.");
    const data = JSON.parse(raw);

    // cheap bot checks first
    if (data.hp || !(Number(data.elapsed) >= LIMITS.minFillMs)) {
      throw userError_("Please wait a few seconds and try again.");
    }
    if (data.type !== "rsvp" && data.type !== "blessing") throw userError_("Unknown form.");

    const mobile = normaliseMobile_(data.mobile);
    if (!mobile) throw userError_("Please enter a valid mobile number.");
    const name = clean_(data.name, 60);
    if (!name) throw userError_("Please enter your name.");

    const fields = data.type === "rsvp" ? rsvpFields_(data) : blessingFields_(data);
    fields.Name = name;

    if (!humanVerified_(data.token)) throw userError_("Verification failed. Please try again.");

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      rateLimit_(mobile);
      const sheetName = data.type === "rsvp" ? "RSVP" : "Blessings";
      const updated = upsert_(sheetName, mobile, fields);
      log_(data.type, mobile, fields);
      SpreadsheetApp.flush();
      // an edited blessing loses its approval, so drop the cached wall
      if (data.type === "blessing") CacheService.getScriptCache().remove("wall");
      return reply_({ ok: true, updated: updated });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    if (err.forUser) return reply_({ ok: false, error: err.message });
    console.error(err && err.stack || err);
    return reply_({ ok: false, error: "Something went wrong. Please try again." });
  }
}

/* ---------- forms ---------- */

function rsvpFields_(data) {
  const events = (Array.isArray(data.events) ? data.events : [])
    .filter(function (x) { return EVENT_NAMES.indexOf(x) !== -1; });
  return {
    Guests: Math.max(1, Math.min(12, Math.round(Number(data.guests)) || 1)),
    Events: events.join(", "),
    Note: clean_(data.note, 500),
  };
}

function blessingFields_(data) {
  const message = clean_(data.message, 500);
  if (!message) throw userError_("Please write your blessing.");
  // every new or edited blessing needs your tick before it is shown
  return { Blessing: message, Approved: false };
}

/* ---------- spam protection ---------- */

/** Cloudflare Turnstile. Skipped until TURNSTILE_SECRET is set in Script Properties. */
function humanVerified_(token) {
  const secret = PropertiesService.getScriptProperties().getProperty("TURNSTILE_SECRET");
  if (!secret) return true;
  if (!token) return false;
  const res = UrlFetchApp.fetch("https://challenges.cloudflare.com/turnstile/v0/siteverify", {
    method: "post",
    payload: { secret: secret, response: String(token) },
    muteHttpExceptions: true,
  });
  return JSON.parse(res.getContentText()).success === true;
}

/** Fixed one-hour windows. Call while holding the lock. */
function rateLimit_(mobile) {
  const cache = CacheService.getScriptCache();
  const hour = Math.floor(Date.now() / 3600000);
  const mine = "n:" + hour + ":" + mobile;
  const all = "all:" + hour;
  const used = Number(cache.get(mine)) || 0;
  const total = Number(cache.get(all)) || 0;
  if (used >= LIMITS.perNumberPerHour) throw userError_("Too many tries from this number. Please try again in an hour.");
  if (total >= LIMITS.totalPerHour) throw userError_("We are getting a lot of messages. Please try again in an hour.");
  cache.put(mine, String(used + 1), 3600);
  cache.put(all, String(total + 1), 3600);
}

/* ---------- sheet ---------- */

/** Reads by header name, so you can add or reorder your own columns. */
function table_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error("Missing tab " + name + ". Run setup().");
  const values = sh.getDataRange().getValues();
  const col = {};
  values[0].forEach(function (h, i) { col[String(h).trim()] = i; });
  SHEETS[name].forEach(function (h) {
    if (!(h in col)) throw new Error("Missing column " + h + " in " + name);
  });
  return { sh: sh, rows: values.slice(1), col: col, width: values[0].length };
}

/** Updates the row with this mobile number, or adds one. Returns true if updated. */
function upsert_(name, mobile, fields) {
  const t = table_(name);
  const i = t.rows.findIndex(function (r) { return normaliseMobile_(r[t.col.Mobile]) === mobile; });
  const found = i !== -1;
  const now = new Date();

  const record = Object.assign({ Mobile: mobile, Updated: now }, fields);
  if (!found || !t.rows[i][t.col.Created]) record.Created = now;

  const rowNumber = found ? i + 2 : t.sh.getLastRow() + 1;
  t.sh.getRange(rowNumber, t.col.Mobile + 1).setNumberFormat("@");
  Object.keys(record).forEach(function (key) {
    // cell by cell, so your own columns and formulas are left alone
    t.sh.getRange(rowNumber, t.col[key] + 1).setValue(safeCell_(record[key]));
  });
  if (name === "Blessings") t.sh.getRange(rowNumber, t.col.Approved + 1).insertCheckboxes();
  return found;
}

function log_(type, mobile, fields) {
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Log")
    .appendRow([new Date(), type, mobile, safeCell_(JSON.stringify(fields))]);
}

function approvedBlessings_() {
  const t = table_("Blessings");
  return t.rows
    .filter(function (r) { return r[t.col.Approved] === true && r[t.col.Blessing]; })
    .sort(function (a, b) { return new Date(b[t.col.Updated] || 0) - new Date(a[t.col.Updated] || 0); })
    .slice(0, LIMITS.wallSize)
    .map(function (r) { return { n: String(r[t.col.Name]), m: String(r[t.col.Blessing]) }; });
}

/* ---------- helpers ---------- */

/** "98765 43210", "09876543210" and "+91 9876543210" all become "919876543210". */
function normaliseMobile_(value) {
  let d = String(value == null ? "" : value).replace(/\D/g, "").replace(/^00/, "");
  if (d.length === 11 && d.charAt(0) === "0") d = d.slice(1);
  if (d.length === 10) d = "91" + d;
  return d.length >= 11 && d.length <= 15 ? d : "";
}

function clean_(value, max) {
  return String(value == null ? "" : value)
    .replace(/[\u0000-\u0008\u000B-\u001F\u007F]/g, "")
    .trim()
    .slice(0, max);
}

/** Stops guest text being run as a spreadsheet formula. The apostrophe is not shown. */
function safeCell_(value) {
  return typeof value === "string" && /^[=+\-@\t\r]/.test(value) ? "'" + value : value;
}

function userError_(message) {
  const e = new Error(message);
  e.forUser = true;
  return e;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
