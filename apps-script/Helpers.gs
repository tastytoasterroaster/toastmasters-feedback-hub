// ============================================================================
// Helpers
// ============================================================================

function hasRequiredTabs_() {
  const ss = SpreadsheetApp.getActive();
  return Object.values(TAB).every(name => Boolean(ss.getSheetByName(name)));
}

function ensureTabsExist_() {
  if (!hasRequiredTabs_()) {
    throw new Error("Required tabs are missing. Run Feedback Hub → Setup / Verify Tabs first.");
  }
}

function assertCommitteeAuthorized_() {
  // Active user only: in the execute-as-me public deployment the effective user is the owner,
  // so falling back to it would hand owner rights to anonymous visitors.
  const email = String(Session.getActiveUser().getEmail() || "").trim().toLowerCase();
  if (!email) {
    throw new Error("Access denied: sign in with your committee Google account.");
  }
  const ss = SpreadsheetApp.getActive();
  const owner = ss.getOwner();
  const editors = ss.getEditors().map(u => String(u.getEmail() || "").trim().toLowerCase());
  const isEditor = (owner && String(owner.getEmail() || "").trim().toLowerCase() === email) || editors.indexOf(email) !== -1;
  if (!isEditor) {
    throw new Error("Access denied: your account (" + email + ") is not an editor of this spreadsheet.");
  }
  const allowlistRaw = getSetting_("Committee Emails").trim();
  if (allowlistRaw) {
    const allowed = allowlistRaw.split(/[,;\n]+/).map(s => s.trim().toLowerCase()).filter(Boolean);
    if (allowed.indexOf(email) === -1) {
      throw new Error(
        "Access denied: your account (" + email + ") is not listed in Settings → Committee Emails."
      );
    }
  }
  return email;
}

// Runs fn under a script lock the caller already holds. Flushes before the release, also when fn fails halfway,
// or the next lock holder could read old rows or write at a row number that is about to shift.
function flushAndRelease_(lock, fn) {
  try {
    let value;
    try {
      value = fn();
    } catch (err) {
      try {
        SpreadsheetApp.flush();
      } catch (flushErr) {
        console.error("flushAndRelease_: flush failed:", flushErr);
      }
      throw err;
    }
    SpreadsheetApp.flush();
    return value;
  } finally {
    lock.releaseLock();
  }
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setNumberFormat("@").setValues([headers]);
  } else {
    const existing = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    headers.forEach(h => {
      if (existing.indexOf(h) === -1) {
        sh.getRange(1, existing.length + 1).setNumberFormat("@").setValue(h);
        existing.push(h);
      }
    });
  }
  return sh;
}

function ensureRowCapacity_(sh, neededLastRow) {
  if (typeof sh.getMaxRows === "function" && typeof sh.insertRowsAfter === "function") {
    const maxRows = sh.getMaxRows();
    if (neededLastRow > maxRows) {
      sh.insertRowsAfter(maxRows, Math.max(100, neededLastRow - maxRows));
    }
  }
}

function appendPlainRows_(sh, rows) {
  if (!rows.length) return sh.getLastRow();
  const startRow = sh.getLastRow() + 1;
  const cols = rows[0].length;
  ensureRowCapacity_(sh, startRow + rows.length - 1);
  sh.getRange(startRow, 1, rows.length, cols).setNumberFormat("@").setValues(rows);
  return startRow;
}

function appendRecipientRows_(sh, rowObjs) {
  if (!rowObjs.length) return sh.getLastRow();
  // Written by header name: older Sheets may hold extra or reordered columns.
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const startRow = sh.getLastRow() + 1;
  ensureRowCapacity_(sh, startRow + rowObjs.length - 1);
  headers.forEach((h, i) => {
    // Active stays boolean and Order numeric; every other column is text so IDs never coerce to dates.
    if (h !== "Active" && h !== "Order") sh.getRange(startRow, i + 1, rowObjs.length, 1).setNumberFormat("@");
  });
  sh.getRange(startRow, 1, rowObjs.length, headers.length)
    .setValues(rowObjs.map(obj => headers.map(h => obj[h] !== undefined ? obj[h] : "")));
  return startRow;
}

function speakerRows_(meetingId, meetingRows, people) {
  // Unique slug Recipient IDs per meeting; Order continues after the current highest, in the given order.
  const existingIds = new Set(meetingRows.map(r => normalizeId_(r["Recipient ID"])));
  let order = meetingRows.reduce((max, r) => {
    const o = recipientOrder_(r);
    return Number.isFinite(o) ? Math.max(max, o) : max;
  }, 0);
  return people.map(p => {
    const baseSlug = slugify_("Speaker-" + p.name) || "recipient";
    let recipientId = baseSlug;
    let n = 2;
    while (existingIds.has(recipientId)) recipientId = baseSlug + "-" + n++;
    existingIds.add(recipientId);
    return {
      "Meeting ID": meetingId,
      "Recipient ID": recipientId,
      "Name": p.name,
      "Email": p.email,
      "Role": "Speaker",
      "Active": true,
      "Member ID": p.memberId,
      "Order": ++order
    };
  });
}

function recipientOrder_(row) {
  const raw = String(row.Order == null ? "" : row.Order).trim();
  const n = raw === "" ? NaN : Number(raw);
  return Number.isFinite(n) ? n : Infinity;
}

function sortRecipientRows_(recipientRows) {
  // Numeric Order ascending; blank or unreadable Order last; ties keep Sheet row order.
  return recipientRows
    .map((row, index) => ({ row, index, order: recipientOrder_(row) }))
    .sort((a, b) => (a.order === b.order ? a.index - b.index : (a.order < b.order ? -1 : 1)))
    .map(x => x.row);
}

function assertEmailFreeForActiveMember_(memberValues, headers, email, exceptMemberId) {
  const idCol = headers.indexOf("Member ID");
  const emailCol = headers.indexOf("Email");
  const activeCol = headers.indexOf("Active");
  const target = String(email || "").trim().toLowerCase();
  const clash = memberValues.slice(1).some(row =>
    !(exceptMemberId && normalizeId_(row[idCol]) === exceptMemberId) &&
    truthy_(row[activeCol]) &&
    String(row[emailCol] || "").trim().toLowerCase() === target
  );
  if (clash) throw new Error("Another active member already uses this email address.");
}

function appendLogRow_(logSheet, row) {
  return appendPlainRows_(logSheet, [row]);
}

function rows_(tabName) {
  const sh = SpreadsheetApp.getActive().getSheetByName(tabName);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const headers = values.shift().map(String);
  return values
    .filter(row => row.some(v => v !== "" && v !== null && v !== undefined))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = row[i]; });
      return obj;
    });
}

function getAllMeetings_() {
  // Strictly return JSON primitives (NEVER Date objects, which make google.script.run return null).
  return rows_(TAB.MEETINGS).map(r => ({
    id: normalizeId_(r["Meeting ID"]),
    date: formatDate_(r.Date),
    isoDate: normalizeId_(r.Date),
    title: String(r.Title || "").trim(),
    publicKey: String(r["Public Key"] || "").trim(),
    status: String(r.Status || "OPEN").trim().toUpperCase()
  })).filter(m => m.id);
}

function findMeeting_(id) {
  const target = normalizeId_(id);
  if (!target) return null;
  return getAllMeetings_().find(m => m.id === target) || null;
}

function buildMeetingLabel_(meeting) {
  const parts = [];
  if (meeting.date) parts.push(meeting.date);
  parts.push(meeting.title || "Toastmasters");
  return parts.join(" · ");
}

function existingSubmissionIdSet_(meetingId) {
  const set = new Set();
  rows_(TAB.RESPONSES).forEach(r => {
    if (normalizeId_(r["Meeting ID"]) === meetingId) {
      const sid = normalizeId_(r["Submission ID"]);
      if (sid) set.add(sid);
    }
  });
  return set;
}

function getDeliveryStatusMap_(meetingId) {
  const map = {};
  const NON_PROD = { DRY_RUN: true, TEST_SENT: true, TEST_ERROR: true };
  rows_(TAB.LOG).forEach(r => {
    if (normalizeId_(r["Meeting ID"]) !== meetingId) return;
    const rid = normalizeId_(r["Recipient ID"]);
    if (!rid) return;
    const status = String(r.Status || "").trim().toUpperCase();
    const prev = map[rid] || {
      status: "NOT_SENT", details: "", timestamp: "",
      sentEver: false, inFlight: false, stuck: false, hasProdStatus: false
    };
    const isNonProd = Boolean(NON_PROD[status]);
    if (status === "SENT") {
      prev.sentEver = true;
      prev.inFlight = false;
      prev.stuck = false;
      prev.hasProdStatus = true;
    } else if (status === "SENDING") {
      prev.inFlight = true;
      // Written as "not recent" so that a time that cannot be read counts as stuck.
      prev.stuck = !prev.sentEver && !(Date.now() - new Date(r.Timestamp).getTime() <= STUCK_SENDING_MS);
      prev.hasProdStatus = true;
    } else if (status === "ERROR") {
      prev.inFlight = false;
      prev.stuck = false;
      prev.hasProdStatus = true;
    }
    // Never let DRY_RUN / TEST_SENT / TEST_ERROR overwrite an existing production status (SENT, SENDING, ERROR).
    const canUpdateDisplay = (!prev.sentEver || status === "SENT") && !(isNonProd && prev.hasProdStatus);
    if (canUpdateDisplay) {
      prev.status = status || prev.status;
      prev.details = String(r.Details || "");
      prev.timestamp = r.Timestamp instanceof Date ? r.Timestamp.toISOString() : String(r.Timestamp || "");
    }
    map[rid] = prev;
  });
  return map;
}

function getAllSettings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.SETTINGS);
  const out = {};
  DEFAULT_SETTINGS.forEach(([k, v]) => { out[k] = v; });
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([k, v]) => {
    const key = String(k || "").trim();
    if (!key) return;
    out[key] = key === "Active meeting ID" ? normalizeId_(v) : String(v == null ? "" : v);
  });
  return out;
}

function getSetting_(key) {
  const all = getAllSettings_();
  return String(all[key] == null ? "" : all[key]);
}

function setSetting_(key, value) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.SETTINGS);
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === key) {
      sh.getRange(i + 1, 2).setNumberFormat("@").setValue(String(value == null ? "" : value));
      return;
    }
  }
  appendPlainRows_(sh, [[key, String(value == null ? "" : value)]]);
}

function generatePublicKey_() {
  const seed = Utilities.getUuid() + ":" + Date.now() + ":" + Math.random();
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed);
  return digest.slice(0, 16).map(b => ("0" + (b & 0xff).toString(16)).slice(-2)).join("");
}

function normalizeId_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(v == null ? "" : v).trim();
}

function neutralizeFormula_(value) {
  const s = String(value == null ? "" : value);
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

function cleanForDisplay_(value) {
  // Strip single synthetic apostrophe added by neutralizeFormula_ so normal "- bullet" text renders cleanly in emails.
  const s = String(value == null ? "" : value);
  return s.replace(/^'(?=[=+\-@\t\r])/, "");
}

function safeEqual_(a, b) {
  const sa = String(a || "");
  const sb = String(b || "");
  if (!sa || sa.length !== sb.length) return false;
  let diff = 0;
  for (let i = 0; i < sa.length; i++) diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  return diff === 0;
}

function sanitizeIsoTimestamp_(value, fallback) {
  const s = String(value || "").trim();
  if (!s || s.length > 40 || isNaN(Date.parse(s))) return fallback;
  return new Date(s).toISOString();
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(email || "").trim());
}

function slugify_(text) {
  return String(text || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 36);
}

function truthy_(v) {
  return v === true || String(v).trim().toUpperCase() === "TRUE" || String(v).trim() === "1";
}

function formatDate_(d) {
  if (d instanceof Date && !isNaN(d.getTime())) {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), "d MMM yyyy");
  }
  return String(d || "").trim();
}

function escHtml_(s) {
  return String(s == null ? "" : s).replace(/[&<>"']/g, c => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[c]));
}

function escHtmlWithBreaks_(s) {
  return escHtml_(s).replace(/\r?\n/g, "<br>");
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
