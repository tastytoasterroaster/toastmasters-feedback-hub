/**
 * Toastmasters Feedback Hub — Google Apps Script Backend & Committee Admin API
 *
 * Container-bound to the private committee Google Sheet.
 * Public Web App: Execute as "Me", Who has access "Anyone".
 * Committee Admin: AdminSidebar.html, inside Google Sheets or as the phone page (?view=admin) of a
 * second deployment that runs as the signed-in user (Editor access + optional allowlist).
 */

const APP_VERSION = "1.3.0";
const MAX_TEXT_LEN = 1500;
const MAX_BATCH_SIZE = 25;
const MAX_CHECK_IDS = 50;
const LOCK_TIMEOUT_MS = 15000;
// Longer than Google lets one run last (6 minutes), so no send can still be busy.
const STUCK_SENDING_MS = 10 * 60 * 1000;

const TAB = {
  SETTINGS: "Settings",
  MEETINGS: "Meetings",
  RECIPIENTS: "Recipients",
  RESPONSES: "Responses",
  LOG: "Delivery Log"
};
// Kept out of TAB on purpose: hasRequiredTabs_ must still accept Sheets created before the Members tab.
const MEMBERS_TAB = "Members";

const HEADERS = {
  [TAB.SETTINGS]: ["Key", "Value"],
  [TAB.MEETINGS]: ["Meeting ID", "Date", "Title", "Public Key", "Status"],
  [TAB.RECIPIENTS]: ["Meeting ID", "Recipient ID", "Name", "Email", "Role", "Active", "Member ID", "Order"],
  [TAB.RESPONSES]: [
    "Submission ID", "Meeting ID", "Recipient ID", "Recipient Name",
    "Kind", "Top 1", "Tip", "Top 2", "Language", "Submitted At", "Received At"
  ],
  [TAB.LOG]: [
    "Timestamp", "Meeting ID", "Recipient ID", "Recipient Name",
    "Email", "Status", "Details", "Sent By"
  ],
  [MEMBERS_TAB]: ["Member ID", "Name", "Email", "Active"]
};

const DEFAULT_SETTINGS = [
  ["Active meeting ID", ""],
  ["PWA Base URL", ""],
  ["Public Backend URL", ""],
  ["Email Language", "bilingual"],
  ["Committee Emails", ""],
  ["Test Email Override", ""],
  ["Dry Run", "FALSE"],
  ["Retention Days", "365"]
];

// The admin page puts this address's deployment id into QR links as &api=<id>.
// Must change together with API_ID_RE in pwa/app.js, which accepts that id and rebuilds this address.
const EXEC_URL_RE = /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]{20,}\/exec$/;

// Plain-text help tab that setupHub rewrites each run; not in TAB, so hasRequiredTabs_ never needs it.
const MOVE_TAB = "Move to another GitHub";
const MOVE_STEPS = [
  "How to run the member app from your own GitHub account",
  "1. On GitHub, open the app's repository and click Fork. Untick \"Copy the main branch only\" so the gh-pages branch is copied too.",
  "2. In your fork, open Settings > Pages. Under Source pick \"Deploy from a branch\", choose branch gh-pages and folder / (root), then Save. Wait a few minutes.",
  "3. Copy the new app address shown there (https://<your-name>.github.io/<repo-name>/) into the Settings tab, key 'PWA Base URL' (or in Admin Panel > Settings).",
  "4. Copy this sheet's public web app /exec address (Extensions > Apps Script > Deploy > Manage deployments, the one with access \"Anyone\") into 'Public Backend URL'.",
  "5. Print new QR codes from the Admin Panel. Old QR codes keep pointing to the old app."
];

const KIND_MAP = {
  "speech": "Speech",
  "evaluation": "Evaluation",
  "meeting role": "Meeting Role"
};

// ============================================================================
// Menu & Setup
// ============================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Feedback Hub")
    .addItem("Open Admin Panel", "openAdminSidebar")
    .addSeparator()
    .addItem("Setup / Verify Tabs", "setupHub")
    .addItem("Install wizard", "openInstallWizard")
    .addItem("Purge Old Responses…", "promptPurgeOldResponses")
    .addToUi();
}

// Apps Script include pattern: <?!= include_("Name") ?> inside a template pastes that HTML file verbatim.
function include_(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function openAdminSidebar() {
  try {
    assertCommitteeAuthorized_();
    ensureTabsExist_();
  } catch (err) {
    SpreadsheetApp.getUi().alert(String(err.message || err));
    return;
  }
  const html = HtmlService.createTemplateFromFile("AdminSidebar").evaluate()
    .setTitle("Toastmasters Feedback Hub")
    .setWidth(380);
  SpreadsheetApp.getUi().showSidebar(html);
}

function setupHub() {
  ensureHubTabs_();
  try {
    SpreadsheetApp.getUi().alert(
      "Toastmasters Feedback Hub setup verified.\n\n" +
      "Share this spreadsheet ONLY with authorised committee members as Editors.\n" +
      "Use Feedback Hub → Open Admin Panel to manage meetings, QR codes and email reports."
    );
  } catch (_headless) {}
  return { ok: true };
}

// Creates or repairs every hub tab, header, format and default setting; also rewrites the help tab. No dialog.
function ensureHubTabs_() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(name => {
    const sh = ensureSheet_(ss, name, HEADERS[name]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight("bold");
  });

  // Format text columns as Plain Text ("@") so ISO Meeting IDs ("2027-01-14")
  // are never coerced into Date objects and feedback cells never run formulas.
  ss.getSheetByName(TAB.SETTINGS).getRange("A:B").setNumberFormat("@");
  ss.getSheetByName(TAB.MEETINGS).getRange("A:E").setNumberFormat("@");
  ss.getSheetByName(TAB.RECIPIENTS).getRange("A:E").setNumberFormat("@");
  ss.getSheetByName(TAB.RECIPIENTS).getRange("G:G").setNumberFormat("@");
  ss.getSheetByName(TAB.RESPONSES).getRange("A:K").setNumberFormat("@");
  ss.getSheetByName(TAB.LOG).getRange("A:H").setNumberFormat("@");
  ss.getSheetByName(MEMBERS_TAB).getRange("A:D").setNumberFormat("@");

  // A warning before hand edits; scripts still write freely. protect() on an already protected tab returns
  // that protection, so a tab somebody protected is left alone.
  [TAB.RESPONSES, TAB.LOG].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) sh.protect().setWarningOnly(true);
  });

  const settings = ss.getSheetByName(TAB.SETTINGS);
  const existingKeys = new Set(
    settings.getLastRow() > 1
      ? settings.getRange(2, 1, settings.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim())
      : []
  );
  const missingDefaults = DEFAULT_SETTINGS.filter(([k]) => !existingKeys.has(k));
  if (missingDefaults.length) {
    appendPlainRows_(settings, missingDefaults);
  }

  const move = ss.getSheetByName(MOVE_TAB) || ss.insertSheet(MOVE_TAB);
  move.clear();
  move.getRange(1, 1, MOVE_STEPS.length, 1).setNumberFormat("@").setValues(MOVE_STEPS.map(line => [line]));
  move.getRange(1, 1).setFontWeight("bold");
}

function promptPurgeOldResponses() {
  try {
    assertCommitteeAuthorized_();
    ensureTabsExist_();
  } catch (err) {
    SpreadsheetApp.getUi().alert(String(err.message || err));
    return;
  }
  const ui = SpreadsheetApp.getUi();
  const days = Math.max(1, parseInt(getSetting_("Retention Days") || "365", 10) || 365);
  const resp = ui.alert(
    "Purge old responses",
    "Delete feedback older than " + days + " days?\n\n" +
      "This also deletes the names and email addresses in Recipients and Delivery Log " +
      "of meetings older than that without newer feedback.\n\n" +
      "The active meeting keeps its people and log, but its old feedback goes too. " +
      "A meeting without a readable date keeps its names. The members list stays.\n\n" +
      "This cannot be undone.",
    ui.ButtonSet.OK_CANCEL
  );
  if (resp !== ui.Button.OK) return;
  const result = purgeOldResponses(days);
  ui.alert(
    "Purge complete. Deleted:\n" +
    result.deleted + " feedback row(s)\n" +
    result.deletedRecipients + " recipient row(s)\n" +
    result.deletedLogRows + " delivery log row(s)"
  );
}

// ============================================================================
// Public Web App Endpoints (JSON CORS — no unsafe JSONP, no blind no-cors)
// ============================================================================

function doGet(e) {
  let result;
  try {
    const p = (e && e.parameter) || {};
    const action = String(p.action || "").trim();

    if (String(p.view || "").trim() === "admin") {
      // Refusals stay JSON: an HtmlService page here would expose every admin function via google.script.run.
      try {
        assertCommitteeAuthorized_();
      } catch (authErr) {
        return jsonOut_({ ok: false, code: "ACCESS_DENIED", error: String(authErr.message || authErr) });
      }
      return HtmlService.createTemplateFromFile("AdminSidebar").evaluate()
        .setTitle("Toastmasters Feedback Hub")
        .addMetaTag("viewport", "width=device-width, initial-scale=1");
    }

    if (action === "ping") {
      return jsonOut_({ ok: true, service: "toastmasters-feedback-hub", version: APP_VERSION });
    }

    if (!hasRequiredTabs_()) {
      return jsonOut_({ ok: false, code: "NOT_INITIALIZED", error: "Spreadsheet is not initialized yet." });
    }

    const meetingId = String(p.meeting || "").trim();
    const key = String(p.key || "").trim();
    const meeting = findMeeting_(meetingId);
    if (!meeting || !safeEqual_(meeting.publicKey, key)) {
      return jsonOut_({ ok: false, code: "INVALID_MEETING", error: "Meeting not found or invalid key." });
    }

    if (action === "config") {
      if (meeting.status !== "OPEN") {
        return jsonOut_({
          ok: false,
          code: "MEETING_CLOSED",
          error: "Feedback collection for this meeting is closed.",
          meetingId: meeting.id,
          meetingLabel: buildMeetingLabel_(meeting),
          meetingDate: meeting.isoDate
        });
      }
      // Strictly never expose recipient Email on the public endpoint.
      const recipients = sortRecipientRows_(rows_(TAB.RECIPIENTS)
        .filter(r => normalizeId_(r["Meeting ID"]) === meeting.id && truthy_(r.Active)))
        .map(r => ({
          id: normalizeId_(r["Recipient ID"]),
          name: String(r.Name || "").trim(),
          role: String(r.Role || "").trim()
        }))
        .filter(r => r.id && r.name);

      result = {
        ok: true,
        meetingId: meeting.id,
        meetingLabel: buildMeetingLabel_(meeting),
        meetingDate: meeting.isoDate,
        status: meeting.status,
        recipients
      };
    } else if (action === "checkBatch") {
      const rawIds = String(p.ids || "").trim();
      const ids = rawIds ? rawIds.split(",").map(s => s.trim()).filter(Boolean).slice(0, MAX_CHECK_IDS) : [];
      const existing = existingSubmissionIdSet_(meeting.id);
      const received = {};
      ids.forEach(id => { received[id] = existing.has(id); });
      result = { ok: true, meetingId: meeting.id, received };
    } else if (action === "check") {
      const submissionId = String(p.submissionId || "").trim();
      const existing = existingSubmissionIdSet_(meeting.id);
      result = { ok: true, received: Boolean(submissionId && existing.has(submissionId)) };
    } else {
      result = { ok: false, code: "UNSUPPORTED_ACTION", error: "Unsupported action." };
    }
  } catch (err) {
    console.error("doGet error:", err);
    result = { ok: false, code: "SERVER_ERROR", error: String(err.message || err) };
  }
  return jsonOut_(result);
}

function doPost(e) {
  try {
    if (!hasRequiredTabs_()) {
      return jsonOut_({ ok: false, code: "NOT_INITIALIZED", error: "Spreadsheet is not initialized yet." });
    }

    let raw = "";
    if (e && e.postData && typeof e.postData.contents === "string" && e.postData.contents.trim()) {
      raw = e.postData.contents.trim();
    } else if (e && e.parameter && e.parameter.payload) {
      raw = String(e.parameter.payload).trim();
    }
    if (!raw) {
      return jsonOut_({ ok: false, code: "MISSING_PAYLOAD", error: "Missing request body." });
    }

    let body;
    try {
      body = JSON.parse(raw);
    } catch (_parseErr) {
      return jsonOut_({ ok: false, code: "INVALID_JSON", error: "Malformed JSON payload." });
    }

    let meetingId, publicKey, items;
    if (body && Array.isArray(body.items)) {
      meetingId = String(body.meetingId || "").trim();
      publicKey = String(body.publicKey || "").trim();
      items = body.items;
    } else if (body && body.submissionId) {
      meetingId = String(body.meetingId || "").trim();
      publicKey = String(body.publicKey || "").trim();
      items = [body];
    } else {
      return jsonOut_({ ok: false, code: "INVALID_PAYLOAD", error: "Invalid submission structure." });
    }

    if (!items.length || items.length > MAX_BATCH_SIZE) {
      return jsonOut_({
        ok: false,
        code: "INVALID_BATCH_SIZE",
        error: "Batch must contain between 1 and " + MAX_BATCH_SIZE + " items."
      });
    }

    const meeting = findMeeting_(meetingId);
    if (!meeting || !safeEqual_(meeting.publicKey, publicKey)) {
      return jsonOut_({ ok: false, code: "INVALID_MEETING", error: "Meeting not found or invalid key." });
    }
    if (meeting.status !== "OPEN") {
      return jsonOut_({ ok: false, code: "MEETING_CLOSED", error: "Feedback collection is closed." });
    }

    const recipientMap = {};
    rows_(TAB.RECIPIENTS).forEach(r => {
      if (normalizeId_(r["Meeting ID"]) === meeting.id && truthy_(r.Active)) {
        const rid = normalizeId_(r["Recipient ID"]);
        if (rid) recipientMap[rid] = String(r.Name || "").trim();
      }
    });

    const lock = LockService.getScriptLock();
    lock.waitLock(LOCK_TIMEOUT_MS);
    try {
      const freshMeeting = findMeeting_(meeting.id);
      if (!freshMeeting || freshMeeting.status !== "OPEN") {
        return jsonOut_({ ok: false, code: "MEETING_CLOSED", error: "Feedback collection is closed." });
      }

      const sh = SpreadsheetApp.getActive().getSheetByName(TAB.RESPONSES);
      const lastRow = sh.getLastRow();
      const seenIds = new Set();
      if (lastRow > 1) {
        sh.getRange(2, 1, lastRow - 1, 1).getValues().forEach(row => {
          const id = normalizeId_(row[0]);
          if (id) seenIds.add(id);
        });
      }

      const receivedAt = new Date().toISOString();
      const rowsToWrite = [];
      const results = [];

      items.forEach(item => {
        const sid = item && typeof item.submissionId === "string" ? item.submissionId.trim() : "";
        // Must start with alphanumeric so it never collides with formula prefixes.
        if (!sid || !/^[A-Za-z0-9][A-Za-z0-9_-]{7,99}$/.test(sid)) {
          results.push({ submissionId: sid || "", status: "REJECTED", code: "INVALID_ID" });
          return;
        }
        if (seenIds.has(sid)) {
          results.push({ submissionId: sid, status: "DUPLICATE" });
          return;
        }

        const rid = String((item && item.recipientId) || "").trim();
        const recipientName = recipientMap[rid];
        if (!recipientName) {
          results.push({ submissionId: sid, status: "REJECTED", code: "INVALID_RECIPIENT" });
          return;
        }

        const kindKey = String((item && item.kind) || "").trim().toLowerCase();
        const kind = KIND_MAP[kindKey];
        if (!kind) {
          results.push({ submissionId: sid, status: "REJECTED", code: "INVALID_KIND" });
          return;
        }

        const top1 = String((item && item.top1) || "").trim();
        const tip = String((item && item.tip) || "").trim();
        const top2 = String((item && item.top2) || "").trim();
        if (!top1 && !tip && !top2) {
          results.push({ submissionId: sid, status: "REJECTED", code: "MISSING_FIELDS" });
          return;
        }
        if (top1.length > MAX_TEXT_LEN || tip.length > MAX_TEXT_LEN || top2.length > MAX_TEXT_LEN) {
          results.push({ submissionId: sid, status: "REJECTED", code: "TEXT_TOO_LONG" });
          return;
        }

        const lang = String((item && item.language) || "en").trim().toLowerCase() === "nl" ? "nl" : "en";
        const submittedAt = sanitizeIsoTimestamp_(item && item.createdAt, receivedAt);

        seenIds.add(sid);
        rowsToWrite.push([
          sid,
          meeting.id,
          rid,
          neutralizeFormula_(recipientName),
          kind,
          neutralizeFormula_(top1),
          neutralizeFormula_(tip),
          neutralizeFormula_(top2),
          lang,
          submittedAt,
          receivedAt
        ]);
        results.push({ submissionId: sid, status: "SAVED" });
      });

      if (rowsToWrite.length) {
        appendPlainRows_(sh, rowsToWrite);
        // Before the lock goes, or the next submit could still see the old last row and write over these.
        SpreadsheetApp.flush();
      }

      return jsonOut_({ ok: true, meetingId: meeting.id, results });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error("doPost error:", err);
    return jsonOut_({ ok: false, code: "SERVER_ERROR", error: String(err.message || err) });
  }
}

// ============================================================================
// Committee Admin API (Google Sheets Sidebar — strictly JSON-serializable returns)
// ============================================================================

function getAdminDashboard(requestedMeetingId, skipPersist) {
  const adminEmail = assertCommitteeAuthorized_();
  ensureTabsExist_();

  // Members typed straight into the Sheet get an ID (and a blank Active becomes TRUE) when this page loads.
  // The lock is only taken when a row lacks an ID; callers release their own lock before calling this.
  const memberWarnings = [];
  if (rows_(MEMBERS_TAB).some(r => !normalizeId_(r["Member ID"]))) {
    const lock = LockService.getScriptLock();
    lock.waitLock(LOCK_TIMEOUT_MS);
    flushAndRelease_(lock, () => {
      const mSheet = ensureSheet_(SpreadsheetApp.getActive(), MEMBERS_TAB, HEADERS[MEMBERS_TAB]);
      const values = mSheet.getDataRange().getValues();
      const headers = values[0].map(String);
      const col = h => headers.indexOf(h);
      const existingIds = new Set(values.slice(1).map(row => normalizeId_(row[col("Member ID")])));
      // Owner decision: duplicate active emails keep the member already in the list (or the first typed row).
      const activeEmails = new Set(values.slice(1)
        .filter(row => normalizeId_(row[col("Member ID")]) && truthy_(row[col("Active")]))
        .map(row => String(row[col("Email")] || "").trim().toLowerCase()));
      for (let i = 1; i < values.length; i++) {
        if (normalizeId_(values[i][col("Member ID")])) continue;
        const name = String(values[i][col("Name")] || "").trim();
        const email = String(values[i][col("Email")] || "").trim();
        if (!name && !email) continue;
        const activeBlank = String(values[i][col("Active")] == null ? "" : values[i][col("Active")]).trim() === "";
        const active = activeBlank || truthy_(values[i][col("Active")]);
        const reason = !name ? "NO_NAME"
          : !isValidEmail_(email) ? "INVALID_EMAIL"
          : (active && activeEmails.has(email.toLowerCase())) ? "DUPLICATE_EMAIL" : "";
        if (reason) {
          memberWarnings.push({ row: i + 1, reason });
          continue;
        }
        let newId;
        do { newId = "m-" + generatePublicKey_().slice(0, 8); } while (existingIds.has(newId));
        existingIds.add(newId);
        mSheet.getRange(i + 1, col("Member ID") + 1).setNumberFormat("@").setValue(newId);
        if (activeBlank) mSheet.getRange(i + 1, col("Active") + 1).setNumberFormat("@").setValue("TRUE");
        if (active) activeEmails.add(email.toLowerCase());
      }
    });
  }

  const settings = getAllSettings_();
  const meetings = getAllMeetings_();
  let activeId = normalizeId_(requestedMeetingId || settings["Active meeting ID"] || "");
  if ((!activeId || !meetings.some(m => m.id === activeId)) && meetings.length) {
    activeId = meetings[meetings.length - 1].id;
  }
  if (!skipPersist && requestedMeetingId && meetings.some(m => m.id === activeId) && String(settings["Active meeting ID"] || "") !== activeId) {
    const lock = LockService.getScriptLock();
    lock.waitLock(LOCK_TIMEOUT_MS);
    flushAndRelease_(lock, () => {
      setSetting_("Active meeting ID", activeId);
    });
    settings["Active meeting ID"] = activeId;
  }

  const selectedMeeting = meetings.find(m => m.id === activeId) || null;
  let recipients = [];
  let totalResponses = 0;

  if (selectedMeeting) {
    const meetingResponses = rows_(TAB.RESPONSES).filter(
      r => normalizeId_(r["Meeting ID"]) === selectedMeeting.id
    );
    totalResponses = meetingResponses.length;

    const countByRecipient = {};
    meetingResponses.forEach(r => {
      const rid = normalizeId_(r["Recipient ID"]);
      countByRecipient[rid] = (countByRecipient[rid] || 0) + 1;
    });

    const logStatus = getDeliveryStatusMap_(selectedMeeting.id);

    recipients = sortRecipientRows_(rows_(TAB.RECIPIENTS)
      .filter(r => normalizeId_(r["Meeting ID"]) === selectedMeeting.id))
      .map(r => {
        const rid = normalizeId_(r["Recipient ID"]);
        const info = logStatus[rid] || { status: "NOT_SENT", details: "", timestamp: "", sentEver: false, inFlight: false, stuck: false };
        const effectiveStatus = info.sentEver ? "SENT" : (info.inFlight ? "SENDING" : info.status);
        const order = recipientOrder_(r);
        return {
          id: rid,
          name: String(r.Name || "").trim(),
          email: String(r.Email || "").trim(),
          role: String(r.Role || "").trim(),
          memberId: normalizeId_(r["Member ID"]),
          order: Number.isFinite(order) ? order : null,
          active: truthy_(r.Active),
          responseCount: countByRecipient[rid] || 0,
          deliveryStatus: effectiveStatus,
          deliveryStuck: info.stuck,
          deliveryDetails: info.details,
          deliveryTime: info.timestamp
        };
      });
  }

  let quotaRemaining = -1;
  try {
    quotaRemaining = MailApp.getRemainingDailyQuota();
  } catch (_qErr) {
    quotaRemaining = -1;
  }

  return {
    ok: true,
    adminEmail,
    quotaRemaining,
    settings,
    meetings,
    selectedMeeting,
    recipients,
    members: rows_(MEMBERS_TAB).map(r => ({
      id: normalizeId_(r["Member ID"]),
      name: String(r.Name || "").trim(),
      email: String(r.Email || "").trim(),
      active: truthy_(r.Active)
    })).filter(m => m.id),
    memberWarnings,
    totalResponses
  };
}

function saveSettingsAdmin(patch) {
  const adminEmail = assertCommitteeAuthorized_();
  ensureTabsExist_();
  const allowed = [
    "PWA Base URL",
    "Public Backend URL",
    "Email Language",
    "Committee Emails",
    "Test Email Override",
    "Dry Run",
    "Retention Days"
  ];

  // Validate before writing anything so partial bad saves never happen.
  if (patch && Object.prototype.hasOwnProperty.call(patch, "PWA Base URL")) {
    const u = String(patch["PWA Base URL"] == null ? "" : patch["PWA Base URL"]).trim();
    if (u && !/^https:\/\/[^\s]+$/i.test(u)) {
      throw new Error("PWA Base URL must start with https:// (or be left blank).");
    }
  }
  if (patch && Object.prototype.hasOwnProperty.call(patch, "Public Backend URL")) {
    const b = String(patch["Public Backend URL"] == null ? "" : patch["Public Backend URL"]).trim();
    if (b && !EXEC_URL_RE.test(b)) {
      throw new Error("Public Backend URL must be a https://script.google.com/macros/s/.../exec address (or be left blank).");
    }
  }
  if (patch && Object.prototype.hasOwnProperty.call(patch, "Test Email Override")) {
    const te = String(patch["Test Email Override"] == null ? "" : patch["Test Email Override"]).trim();
    if (te && !isValidEmail_(te)) {
      throw new Error("Test Email Override must be a valid email address (or left blank).");
    }
  }
  if (patch && Object.prototype.hasOwnProperty.call(patch, "Committee Emails")) {
    const rawList = String(patch["Committee Emails"] == null ? "" : patch["Committee Emails"]).trim();
    if (rawList) {
      const parsed = rawList.split(/[,;\n]+/).map(s => s.trim().toLowerCase()).filter(Boolean);
      const invalid = parsed.find(e => !isValidEmail_(e));
      if (invalid) throw new Error("Invalid email in Committee Emails: " + invalid);
      if (adminEmail && adminEmail.includes("@") && parsed.indexOf(adminEmail) === -1) {
        throw new Error("Include your own email (" + adminEmail + ") in Committee Emails to avoid locking yourself out.");
      }
    }
  }
  if (patch && Object.prototype.hasOwnProperty.call(patch, "Retention Days")) {
    const d = parseInt(String(patch["Retention Days"] || "").trim(), 10);
    if (isNaN(d) || d < 1 || d > 3650) {
      throw new Error("Retention Days must be a number between 1 and 3650.");
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    allowed.forEach(k => {
      if (patch && Object.prototype.hasOwnProperty.call(patch, k)) {
        let val = String(patch[k] == null ? "" : patch[k]).trim();
        if (k === "PWA Base URL" && val && !val.endsWith("/") && !val.endsWith(".html")) {
          val += "/";
        }
        if (k === "Dry Run") {
          val = truthy_(val) ? "TRUE" : "FALSE";
        }
        if (k === "Email Language" && !["en", "nl", "bilingual"].includes(val)) {
          val = "bilingual";
        }
        if (k === "Retention Days") {
          val = String(parseInt(val, 10) || 365);
        }
        setSetting_(k, val);
      }
    });
  });
  return getAdminDashboard();
}

function createMeetingAdmin(input) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const meetingId = String((input && input.meetingId) || "").trim();
  const dateStr = String((input && input.date) || "").trim();
  const title = String((input && input.title) || "").trim();
  const cloneFromId = String((input && input.cloneFromMeetingId) || "").trim();

  if (!meetingId || !/^[A-Za-z0-9][A-Za-z0-9._-]{2,49}$/.test(meetingId)) {
    throw new Error("Meeting ID must be 3–50 chars starting with a letter/number (letters, numbers, hyphens, dots, underscores).");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    if (findMeeting_(meetingId)) {
      throw new Error("Meeting ID '" + meetingId + "' already exists.");
    }
    const publicKey = generatePublicKey_();
    const mSheet = SpreadsheetApp.getActive().getSheetByName(TAB.MEETINGS);
    const headers = mSheet.getRange(1, 1, 1, mSheet.getLastColumn()).getValues()[0].map(String);
    const rowObj = {
      "Meeting ID": meetingId,
      "Date": dateStr || meetingId,
      "Title": title || "Toastmasters Meeting",
      "Public Key": publicKey,
      "Status": "OPEN"
    };
    const rowArr = headers.map(h => rowObj[h] !== undefined ? rowObj[h] : "");
    appendPlainRows_(mSheet, [rowArr]);

    if (cloneFromId) {
      const sourceRecipients = rows_(TAB.RECIPIENTS).filter(
        r => normalizeId_(r["Meeting ID"]) === cloneFromId && truthy_(r.Active) &&
          ["", "speaker"].includes(String(r.Role || "").trim().toLowerCase())
      );
      if (sourceRecipients.length) {
        const rSheet = ensureSheet_(SpreadsheetApp.getActive(), TAB.RECIPIENTS, HEADERS[TAB.RECIPIENTS]);
        const cloneRows = sourceRecipients.map(r => ({
          "Meeting ID": meetingId,
          "Recipient ID": normalizeId_(r["Recipient ID"]),
          "Name": String(r.Name || "").trim(),
          "Email": String(r.Email || "").trim(),
          "Role": String(r.Role || "").trim(),
          "Active": true,
          "Member ID": normalizeId_(r["Member ID"]),
          "Order": r.Order == null ? "" : r.Order
        }));
        appendRecipientRows_(rSheet, cloneRows);
      }
    }

    setSetting_("Active meeting ID", meetingId);
  });
  return getAdminDashboard(meetingId);
}

function setMeetingStatusAdmin(meetingId, status) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const normalized = String(status || "").trim().toUpperCase();
  if (normalized !== "OPEN" && normalized !== "CLOSED") {
    throw new Error("Status must be OPEN or CLOSED.");
  }
  const targetId = normalizeId_(meetingId);
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    const sh = SpreadsheetApp.getActive().getSheetByName(TAB.MEETINGS);
    const values = sh.getDataRange().getValues();
    const headers = values[0].map(String);
    const idCol = headers.indexOf("Meeting ID");
    const statusCol = headers.indexOf("Status");
    let found = false;
    for (let i = 1; i < values.length; i++) {
      if (normalizeId_(values[i][idCol]) === targetId) {
        const cell = sh.getRange(i + 1, statusCol + 1);
        cell.setNumberFormat("@");
        cell.setValue(normalized);
        found = true;
        break;
      }
    }
    if (!found) throw new Error("Meeting not found: " + targetId);
  });
  return getAdminDashboard(targetId);
}

// Guest speaker typed by name + email (not in Members). Owner decision: speakers are the only recipients.
function addRecipientAdmin(input) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const meetingId = normalizeId_((input && input.meetingId) || "");
  const name = String((input && input.name) || "").trim();
  const email = String((input && input.email) || "").trim();
  if (!meetingId || !findMeeting_(meetingId)) throw new Error("Select a valid meeting first.");
  if (!name) throw new Error("Recipient name is required.");
  if (!isValidEmail_(email)) throw new Error("Valid recipient email address is required.");

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    const rSheet = ensureSheet_(SpreadsheetApp.getActive(), TAB.RECIPIENTS, HEADERS[TAB.RECIPIENTS]);
    const meetingRows = rows_(TAB.RECIPIENTS).filter(r => normalizeId_(r["Meeting ID"]) === meetingId);
    appendRecipientRows_(rSheet, speakerRows_(meetingId, meetingRows, [{ name, email, memberId: "" }]));
  });
  return getAdminDashboard(meetingId);
}

function addSpeakersAdmin(meetingId, memberIds) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const targetMeeting = normalizeId_(meetingId);
  if (!targetMeeting || !findMeeting_(targetMeeting)) throw new Error("Select a valid meeting first.");
  const ids = Array.isArray(memberIds) ? memberIds.map(normalizeId_).filter(Boolean) : [];
  if (!ids.length) throw new Error("Tick at least one member.");

  let added = 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    const membersById = {};
    rows_(MEMBERS_TAB).forEach(m => { membersById[normalizeId_(m["Member ID"])] = m; });
    const unknown = ids.find(id => !membersById[id] || !truthy_(membersById[id].Active));
    if (unknown) throw new Error("Choose active members only (" + unknown + " is not active).");

    const rSheet = ensureSheet_(SpreadsheetApp.getActive(), TAB.RECIPIENTS, HEADERS[TAB.RECIPIENTS]);
    const meetingRows = rows_(TAB.RECIPIENTS).filter(r => normalizeId_(r["Meeting ID"]) === targetMeeting);
    const present = new Set(meetingRows.filter(r => truthy_(r.Active)).map(r => normalizeId_(r["Member ID"])));
    // Meeting rows copy name and email so old reports and logs never change when a member is edited.
    const people = [];
    ids.forEach(id => {
      if (present.has(id)) return;
      present.add(id);
      people.push({ name: String(membersById[id].Name || "").trim(), email: String(membersById[id].Email || "").trim(), memberId: id });
    });
    appendRecipientRows_(rSheet, speakerRows_(targetMeeting, meetingRows, people));
    added = people.length;
  });
  return Object.assign(getAdminDashboard(targetMeeting), { added, skipped: ids.length - added });
}

function removeRecipientAdmin(meetingId, recipientId) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const targetMeeting = normalizeId_(meetingId);
  const targetRid = normalizeId_(recipientId);
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    const sh = SpreadsheetApp.getActive().getSheetByName(TAB.RECIPIENTS);
    const values = sh.getDataRange().getValues();
    const headers = values[0].map(String);
    const meetingCol = headers.indexOf("Meeting ID");
    const ridCol = headers.indexOf("Recipient ID");
    const activeCol = headers.indexOf("Active");
    const i = values.findIndex((row, idx) =>
      idx > 0 && normalizeId_(row[meetingCol]) === targetMeeting && normalizeId_(row[ridCol]) === targetRid
    );
    if (i < 1) throw new Error("Recipient not found.");
    // Soft remove: feedback already in Responses stays; config and sends skip inactive rows.
    sh.getRange(i + 1, activeCol + 1).setValue(false);
  });
  return getAdminDashboard(targetMeeting);
}

function setRecipientOrderAdmin(meetingId, recipientIds) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const targetMeeting = normalizeId_(meetingId);
  if (!findMeeting_(targetMeeting)) throw new Error("Meeting not found.");
  const ids = Array.isArray(recipientIds) ? recipientIds.map(normalizeId_) : [];
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), TAB.RECIPIENTS, HEADERS[TAB.RECIPIENTS]);
    const values = sh.getDataRange().getValues();
    const headers = values[0].map(String);
    const meetingCol = headers.indexOf("Meeting ID");
    const ridCol = headers.indexOf("Recipient ID");
    const activeCol = headers.indexOf("Active");
    const orderCol = headers.indexOf("Order");
    const sheetRowById = {};
    for (let i = 1; i < values.length; i++) {
      if (normalizeId_(values[i][meetingCol]) === targetMeeting && truthy_(values[i][activeCol])) {
        sheetRowById[normalizeId_(values[i][ridCol])] = i + 1;
      }
    }
    const activeIds = Object.keys(sheetRowById);
    const sameSet = ids.length === activeIds.length &&
      new Set(ids).size === ids.length &&
      ids.every(id => sheetRowById[id]);
    if (!sameSet) throw new Error("List changed, refresh and try again.");
    ids.forEach((id, idx) => sh.getRange(sheetRowById[id], orderCol + 1).setValue(idx + 1));
  });
  return getAdminDashboard(targetMeeting);
}

function saveMemberAdmin(input) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const memberId = normalizeId_((input && input.memberId) || "");
  const name = String((input && input.name) || "").trim();
  const email = String((input && input.email) || "").trim();
  if (!name) throw new Error("Member name is required.");
  if (/^[=+\-@]/.test(name)) throw new Error("A name cannot start with = + - or @.");
  if (!isValidEmail_(email)) throw new Error("A valid email address is required.");

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    const ss = SpreadsheetApp.getActive();
    const mSheet = ensureSheet_(ss, MEMBERS_TAB, HEADERS[MEMBERS_TAB]);
    const values = mSheet.getDataRange().getValues();
    const headers = values[0].map(String);
    const idCol = headers.indexOf("Member ID");
    const rowIdx = memberId ? values.findIndex((row, i) => i > 0 && normalizeId_(row[idCol]) === memberId) : -1;
    if (memberId && rowIdx < 1) throw new Error("Member not found.");

    if (rowIdx < 1) {
      assertEmailFreeForActiveMember_(values, headers, email, "");
      const existingIds = new Set(values.slice(1).map(row => normalizeId_(row[idCol])));
      let newId;
      do { newId = "m-" + generatePublicKey_().slice(0, 8); } while (existingIds.has(newId));
      const rowObj = { "Member ID": newId, "Name": name, "Email": email, "Active": "TRUE" };
      appendPlainRows_(mSheet, [headers.map(h => rowObj[h] !== undefined ? rowObj[h] : "")]);
    } else {
      if (truthy_(values[rowIdx][headers.indexOf("Active")])) {
        assertEmailFreeForActiveMember_(values, headers, email, memberId);
      }
      mSheet.getRange(rowIdx + 1, headers.indexOf("Name") + 1).setNumberFormat("@").setValue(name);
      mSheet.getRange(rowIdx + 1, headers.indexOf("Email") + 1).setNumberFormat("@").setValue(email);

      // Owner decision: unsent meeting rows follow the edit; sent or in-flight rows keep what was mailed.
      const rSheet = ensureSheet_(ss, TAB.RECIPIENTS, HEADERS[TAB.RECIPIENTS]);
      const rValues = rSheet.getDataRange().getValues();
      const rHeaders = rValues[0].map(String);
      const col = h => rHeaders.indexOf(h);
      const statusByMeeting = {};
      for (let i = 1; i < rValues.length; i++) {
        if (normalizeId_(rValues[i][col("Member ID")]) !== memberId) continue;
        const mid = normalizeId_(rValues[i][col("Meeting ID")]);
        statusByMeeting[mid] = statusByMeeting[mid] || getDeliveryStatusMap_(mid);
        const st = statusByMeeting[mid][normalizeId_(rValues[i][col("Recipient ID")])];
        if (st && (st.sentEver || st.inFlight)) continue;
        rSheet.getRange(i + 1, col("Name") + 1).setNumberFormat("@").setValue(name);
        rSheet.getRange(i + 1, col("Email") + 1).setNumberFormat("@").setValue(email);
      }
    }
  });
  return getAdminDashboard();
}

function setMemberActiveAdmin(memberId, active) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const targetId = normalizeId_(memberId);
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    const mSheet = ensureSheet_(SpreadsheetApp.getActive(), MEMBERS_TAB, HEADERS[MEMBERS_TAB]);
    const values = mSheet.getDataRange().getValues();
    const headers = values[0].map(String);
    const rowIdx = values.findIndex((row, i) => i > 0 && normalizeId_(row[headers.indexOf("Member ID")]) === targetId);
    if (rowIdx < 1) throw new Error("Member not found.");
    if (active === true) {
      assertEmailFreeForActiveMember_(values, headers, String(values[rowIdx][headers.indexOf("Email")] || "").trim(), targetId);
    }
    mSheet.getRange(rowIdx + 1, headers.indexOf("Active") + 1).setNumberFormat("@").setValue(active === true ? "TRUE" : "FALSE");
  });
  return getAdminDashboard();
}

function previewRecipientReportAdmin(meetingId, recipientId) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const meeting = findMeeting_(meetingId);
  if (!meeting) throw new Error("Meeting not found.");
  const targetRid = normalizeId_(recipientId);
  const person = rows_(TAB.RECIPIENTS).find(
    r => normalizeId_(r["Meeting ID"]) === meeting.id && normalizeId_(r["Recipient ID"]) === targetRid
  );
  if (!person) throw new Error("Recipient not found.");
  const items = rows_(TAB.RESPONSES).filter(
    r => normalizeId_(r["Meeting ID"]) === meeting.id && normalizeId_(r["Recipient ID"]) === targetRid
  );
  const emailLang = getSetting_("Email Language") || "bilingual";
  const built = buildReportEmail_(person, items, meeting, emailLang, "");
  return {
    ok: true,
    recipientName: String(person.Name || "").trim(),
    recipientEmail: String(person.Email || "").trim(),
    count: items.length,
    subject: built.subject,
    html: built.html,
    text: built.text
  };
}

function sendReportsAdmin(options) {
  const adminEmail = assertCommitteeAuthorized_();
  ensureTabsExist_();
  const meetingId = normalizeId_((options && options.meetingId) || getSetting_("Active meeting ID") || "");
  const mode = String((options && options.mode) || "unsent").trim();
  const targetRecipientId = normalizeId_((options && options.recipientId) || "");

  if (!meetingId) throw new Error("No active meeting selected.");
  const meeting = findMeeting_(meetingId);
  if (!meeting) throw new Error("Meeting not found: " + meetingId);

  const emailLang = getSetting_("Email Language") || "bilingual";
  const testOverride = getSetting_("Test Email Override").trim();
  const dryRun = truthy_(getSetting_("Dry Run"));

  if (testOverride && !isValidEmail_(testOverride)) {
    throw new Error("Invalid Test Email Override address in Settings.");
  }

  // Mail goes out with no lock held, so members can submit meanwhile. Each hold flushes before it releases.
  const lock = LockService.getScriptLock();
  const withLock = fn => {
    lock.waitLock(LOCK_TIMEOUT_MS);
    return flushAndRelease_(lock, fn);
  };

  const logSheet = SpreadsheetApp.getActive().getSheetByName(TAB.LOG);
  const queue = [];
  let sent = 0;
  let skipped = 0;
  let failed = 0;
  let dryRunCount = 0;
  let testSentCount = 0;

  withLock(() => {
    const allRecipients = rows_(TAB.RECIPIENTS).filter(
      r => normalizeId_(r["Meeting ID"]) === meeting.id && truthy_(r.Active)
    );
    const recipients = mode === "single"
      ? allRecipients.filter(r => normalizeId_(r["Recipient ID"]) === targetRecipientId)
      : allRecipients;

    if (!recipients.length) {
      throw new Error(mode === "single" ? "Recipient not found or inactive." : "No active recipients in this meeting.");
    }

    const allResponses = rows_(TAB.RESPONSES).filter(r => normalizeId_(r["Meeting ID"]) === meeting.id);
    const statusMap = getDeliveryStatusMap_(meeting.id);

    recipients.forEach(person => {
      const rid = normalizeId_(person["Recipient ID"]);
      const name = String(person.Name || "").trim();
      const email = String(person.Email || "").trim();
      const items = allResponses.filter(r => normalizeId_(r["Recipient ID"]) === rid);
      const st = statusMap[rid] || { status: "NOT_SENT", sentEver: false, inFlight: false };

      if (!items.length) {
        skipped++;
        return;
      }
      if (!testOverride && !dryRun && (st.sentEver || st.inFlight)) {
        skipped++;
        return;
      }
      if (mode === "retry_failed" && st.status !== "ERROR") {
        skipped++;
        return;
      }
      if (!isValidEmail_(email)) {
        failed++;
        // A plain ERROR would clear a SENDING status, so a test or dry run must not log one.
        appendLogRow_(logSheet, [
          new Date().toISOString(), meeting.id, rid, name, email,
          testOverride || dryRun ? "TEST_ERROR" : "ERROR", "Missing or invalid email address", adminEmail
        ]);
        return;
      }
      queue.push({ person, rid, name, email, items });
    });

    if (!dryRun && queue.length > 0) {
      const remaining = MailApp.getRemainingDailyQuota();
      if (remaining < queue.length) {
        throw new Error(
          "Insufficient daily MailApp quota (" + remaining + " remaining, need " + queue.length + "). No emails were sent."
        );
      }
    }

    if (dryRun) {
      queue.forEach(({ rid, name, email, items }) => {
        appendLogRow_(logSheet, [
          new Date().toISOString(), meeting.id, rid, name, testOverride || email,
          "DRY_RUN", items.length + " feedback item(s) — not emailed", adminEmail
        ]);
        dryRunCount++;
      });
    }
  });

  if (!dryRun) queue.forEach(({ person, rid, name, email, items }) => {
    if (testOverride) {
      const overrideBanner = "TEST MODE — Redirected from " + name + " <" + email + ">";
      const built = buildReportEmail_(person, items, meeting, emailLang, overrideBanner);
      // Use TEST_ERROR so test failures never pollute production retry state.
      let outcome = ["TEST_SENT", "Redirected test email (" + items.length + " item(s)); production status unchanged"];
      try {
        MailApp.sendEmail({
          to: testOverride,
          subject: "[TEST] " + built.subject,
          htmlBody: built.html,
          body: built.text,
          name: "Toastmasters Feedback (Test)"
        });
        testSentCount++;
      } catch (err) {
        outcome = ["TEST_ERROR", "Test send failed: " + String(err.message || err)];
        failed++;
      }
      try {
        withLock(() => appendLogRow_(logSheet, [
          new Date().toISOString(), meeting.id, rid, name, testOverride, ...outcome, adminEmail
        ]));
      } catch (err) {
        console.error("sendReportsAdmin: test result not logged:", err);
      }
      return;
    }

    // Claim the recipient: another committee member may have started the same send since the queue was built.
    // Name, address and feedback may have changed too, so everything below uses what the claim reads.
    const claimedAt = new Date().toISOString();
    try {
      const claim = withLock(() => {
        const st = getDeliveryStatusMap_(meeting.id)[rid];
        if (st && (st.sentEver || st.inFlight)) return "skipped";
        person = rows_(TAB.RECIPIENTS).find(r =>
          normalizeId_(r["Meeting ID"]) === meeting.id && truthy_(r.Active) && normalizeId_(r["Recipient ID"]) === rid
        );
        items = rows_(TAB.RESPONSES).filter(r =>
          normalizeId_(r["Meeting ID"]) === meeting.id && normalizeId_(r["Recipient ID"]) === rid
        );
        if (!person || !items.length) return "skipped";
        name = String(person.Name || "").trim();
        email = String(person.Email || "").trim();
        if (!isValidEmail_(email)) {
          appendLogRow_(logSheet, [claimedAt, meeting.id, rid, name, email, "ERROR", "Missing or invalid email address", adminEmail]);
          return "failed";
        }
        appendLogRow_(logSheet, [
          claimedAt, meeting.id, rid, name, email,
          "SENDING", "Sending " + items.length + " feedback item(s)…", adminEmail
        ]);
        return "claimed";
      });
      if (claim === "skipped") skipped++;
      if (claim === "failed") failed++;
      if (claim !== "claimed") return;
    } catch (err) {
      console.error("sendReportsAdmin: claim failed, mail not sent:", err);
      failed++;
      return;
    }

    let outcome = ["SENT", items.length + " feedback item(s)"];
    try {
      const built = buildReportEmail_(person, items, meeting, emailLang, "");
      MailApp.sendEmail({
        to: email,
        subject: built.subject,
        htmlBody: built.html,
        body: built.text,
        name: "Toastmasters Feedback"
      });
      sent++;
    } catch (err) {
      outcome = ["ERROR", String(err.message || err)];
      failed++;
    }

    try {
      withLock(() => {
        // Rows may have moved while no lock was held, so find ours by its own values.
        const rowIndex = logSheet.getDataRange().getValues().findIndex(r =>
          String(r[0]) === claimedAt && normalizeId_(r[1]) === meeting.id &&
          normalizeId_(r[2]) === rid && r[5] === "SENDING"
        ) + 1;
        if (rowIndex) {
          logSheet.getRange(rowIndex, 6, 1, 2).setNumberFormat("@").setValues([outcome]);
        } else {
          appendLogRow_(logSheet, [new Date().toISOString(), meeting.id, rid, name, email, ...outcome, adminEmail]);
        }
      });
    } catch (err) {
      // The row stays SENDING, which blocks a resend. Never log ERROR here: the mail may be out.
      console.error("sendReportsAdmin: send result not logged:", err);
    }
  });

  const result = { ok: true, sent, skipped, failed, dryRun: dryRunCount, testSent: testSentCount };
  result.dashboard = getAdminDashboard(meeting.id);
  return result;
}

// The mail may be out already, so the admin asks the recipient first. The SENDING row stays: a late SENT still wins.
function releaseStuckReportAdmin(meetingId, recipientId) {
  const adminEmail = assertCommitteeAuthorized_();
  ensureTabsExist_();
  const targetMeeting = normalizeId_(meetingId);
  const targetRid = normalizeId_(recipientId);
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  flushAndRelease_(lock, () => {
    const person = rows_(TAB.RECIPIENTS).find(
      r => normalizeId_(r["Meeting ID"]) === targetMeeting && normalizeId_(r["Recipient ID"]) === targetRid
    );
    if (!person) throw new Error("Recipient not found.");
    const st = getDeliveryStatusMap_(targetMeeting)[targetRid];
    if (!st || !st.stuck) throw new Error("This report is not stuck on sending. Refresh and check its status.");
    appendLogRow_(SpreadsheetApp.getActive().getSheetByName(TAB.LOG), [
      new Date().toISOString(), targetMeeting, targetRid, String(person.Name || "").trim(), String(person.Email || "").trim(),
      "ERROR", "Released by hand after being stuck on sending", adminEmail
    ]);
  });
  return getAdminDashboard(targetMeeting);
}

function purgeOldResponses(retentionDays) {
  assertCommitteeAuthorized_();
  ensureTabsExist_();
  const days = Math.max(1, parseInt(retentionDays, 10) || 365);
  const cutoffMs = Date.now() - days * 86400000;

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  return flushAndRelease_(lock, () => {
    const ss = SpreadsheetApp.getActive();
    const deleted = deleteRowsWhere_(ss.getSheetByName(TAB.RESPONSES), (row, headers) => {
      const rawTs = row[headers.indexOf("Received At")] || row[headers.indexOf("Submitted At")] || "";
      const ts = rawTs instanceof Date ? rawTs.getTime() : Date.parse(String(rawTs));
      return !isNaN(ts) && ts < cutoffMs;
    });

    // A meeting with feedback left keeps its log rows: they are what stops a second mail.
    // Only ISO dates count: Date.parse would also read a year into free text such as "club-12".
    const meetings = getAllMeetings_();
    const keepIds = new Set([
      normalizeId_(getSetting_("Active meeting ID")),
      ...rows_(TAB.RESPONSES).map(r => normalizeId_(r["Meeting ID"])),
      ...meetings
        .filter(m => !(/^\d{4}-\d{2}-\d{2}(T|$)/.test(m.isoDate) && Date.parse(m.isoDate) < cutoffMs))
        .map(m => m.id)
    ]);
    const expiredIds = new Set(meetings.map(m => m.id).filter(id => !keepIds.has(id)));
    const isExpiredMeeting = (row, headers) => expiredIds.has(normalizeId_(row[headers.indexOf("Meeting ID")]));
    // Recipients first: after a stop halfway nobody can be mailed again without a log row to stop it.
    const deletedRecipients = deleteRowsWhere_(ss.getSheetByName(TAB.RECIPIENTS), isExpiredMeeting);
    const deletedLogRows = deleteRowsWhere_(ss.getSheetByName(TAB.LOG), isExpiredMeeting);
    return { ok: true, deleted, deletedRecipients, deletedLogRows };
  });
}

function deleteRowsWhere_(sh, matches) {
  if (sh.getLastRow() < 2) return 0;
  const values = sh.getDataRange().getValues();
  const headers = values[0].map(String);

  // Sheets refuses to delete every non-frozen row, so keep one spare row below the data.
  ensureRowCapacity_(sh, values.length + 1);
  // Only matching rows go, block by block from the bottom up: a stop halfway loses no kept row.
  let deleted = 0;
  for (let end = values.length - 1; end >= 1; end--) {
    if (!matches(values[end], headers)) continue;
    let start = end;
    while (start > 1 && matches(values[start - 1], headers)) start--;
    sh.deleteRows(start + 1, end - start + 1);
    deleted += end - start + 1;
    end = start;
  }
  return deleted;
}

// ============================================================================
// Email Builder (HTML + Plain Text, EN / NL / Bilingual)
// ============================================================================

function buildReportEmail_(person, items, meeting, emailLang, overrideBanner) {
  const name = String(person.Name || "").trim();
  const dateLabel = meeting.date || meeting.id;
  const meetingTitle = buildMeetingLabel_(meeting);
  const lang = ["en", "nl", "bilingual"].includes(emailLang) ? emailLang : "bilingual";

  const copy = {
    en: {
      subject: "Your Toastmasters feedback — " + dateLabel,
      heading: "Your Toastmasters feedback",
      intro: "Hi " + name + ", below is the anonymous feedback submitted for you at " + meetingTitle + ".",
      empty: "No feedback submissions were recorded for you for this meeting.",
      kinds: { "Speech": "Speech", "Evaluation": "Evaluation", "Meeting Role": "Meeting Role" },
      top1: "TOP 1 — What went well",
      tip: "TIP — What could improve",
      top2: "TOP 2 — Another positive point",
      footer: "No submitter name, email address or phone number was collected. Please treat this feedback as confidential."
    },
    nl: {
      subject: "Jouw Toastmasters-feedback — " + dateLabel,
      heading: "Jouw Toastmasters-feedback",
      intro: "Hoi " + name + ", hieronder vind je de anonieme feedback voor jou van " + meetingTitle + ".",
      empty: "Er is voor deze vergadering geen feedback voor jou ingediend.",
      kinds: { "Speech": "Speech", "Evaluation": "Evaluatie", "Meeting Role": "Vergaderrol" },
      top1: "TOP 1 — Wat ging er goed",
      tip: "TIP — Wat kan beter",
      top2: "TOP 2 — Nog een positief punt",
      footer: "Er zijn geen naam, e-mailadres of telefoonnummer van inzenders opgeslagen. Behandel deze feedback vertrouwelijk."
    },
    bilingual: {
      subject: "Your Toastmasters feedback / Jouw Toastmasters-feedback — " + dateLabel,
      heading: "Your Toastmasters feedback / Jouw Toastmasters-feedback",
      intro: "Hi " + name + ", below is the anonymous feedback submitted for you at " + meetingTitle + ".\n" +
             "Hoi " + name + ", hieronder vind je de anonieme feedback voor jou van " + meetingTitle + ".",
      empty: "No feedback submissions were recorded for this meeting. / Geen feedback ingediend voor deze vergadering.",
      kinds: {
        "Speech": "Speech",
        "Evaluation": "Evaluation / Evaluatie",
        "Meeting Role": "Meeting Role / Vergaderrol"
      },
      top1: "TOP 1 — What went well / Wat ging er goed",
      tip: "TIP — What could improve / Wat kan beter",
      top2: "TOP 2 — Another positive point / Nog een positief punt",
      footer: "No submitter name, email or phone number was collected. Treat as confidential. / " +
              "Er zijn geen persoonsgegevens van inzenders verzameld. Behandel vertrouwelijk."
    }
  }[lang];

  const groups = { "Speech": [], "Evaluation": [], "Meeting Role": [] };
  items.forEach(r => {
    const normalized = KIND_MAP[String(r.Kind || "").trim().toLowerCase()] || "Speech";
    groups[normalized].push(r);
  });

  let html = "<div style='font-family:Arial,Helvetica,sans-serif;max-width:680px;color:#172334;line-height:1.5'>";
  if (overrideBanner) {
    html += "<div style='background:#fff3cd;border:1px solid #f0ad4e;color:#664d03;padding:10px 14px;border-radius:8px;margin-bottom:14px;font-weight:bold'>" +
      escHtml_(overrideBanner) + "</div>";
  }
  html += "<h2 style='color:#183153;margin:0 0 8px'>" + escHtml_(copy.heading) + "</h2>";
  html += "<p style='margin:0 0 16px;color:#334155'>" + escHtmlWithBreaks_(copy.intro) + "</p>";

  if (!items.length) {
    html += "<p style='color:#64748b'>" + escHtml_(copy.empty) + "</p>";
  } else {
    Object.keys(groups).forEach(kind => {
      if (!groups[kind].length) return;
      html += "<h3 style='color:#183153;border-bottom:1px solid #e2e8f0;padding-bottom:4px;margin:20px 0 10px'>" +
        escHtml_(copy.kinds[kind]) + " (" + groups[kind].length + ")</h3>";
      groups[kind].forEach((r, idx) => {
        const top1Text = cleanForDisplay_(r["Top 1"]).trim() || "-";
        const tipText = cleanForDisplay_(r.Tip).trim() || "-";
        const top2Text = cleanForDisplay_(r["Top 2"]).trim() || "-";
        html += "<div style='border:1px solid #dbe3ec;border-radius:10px;padding:14px;margin:10px 0;background:#ffffff'>";
        html += "<div style='font-size:12px;color:#64748b;margin-bottom:8px'>#" + (idx + 1) + "</div>";
        html += "<p style='margin:0 0 10px'><strong>" + escHtml_(copy.top1) + "</strong><br>" + escHtmlWithBreaks_(top1Text) + "</p>";
        html += "<p style='margin:0 0 10px'><strong>" + escHtml_(copy.tip) + "</strong><br>" + escHtmlWithBreaks_(tipText) + "</p>";
        html += "<p style='margin:0'><strong>" + escHtml_(copy.top2) + "</strong><br>" + escHtmlWithBreaks_(top2Text) + "</p>";
        html += "</div>";
      });
    });
  }
  html += "<p style='color:#64748b;font-size:12px;margin-top:20px'>" + escHtml_(copy.footer) + "</p></div>";

  const lines = [];
  if (overrideBanner) lines.push("[" + overrideBanner + "]", "");
  lines.push(copy.heading, "=".repeat(Math.min(60, copy.heading.length)), "", copy.intro, "");
  if (!items.length) {
    lines.push(copy.empty, "");
  } else {
    Object.keys(groups).forEach(kind => {
      if (!groups[kind].length) return;
      lines.push("--- " + copy.kinds[kind] + " (" + groups[kind].length + ") ---", "");
      groups[kind].forEach((r, idx) => {
        lines.push("#" + (idx + 1));
        lines.push(copy.top1 + ":", cleanForDisplay_(r["Top 1"]).trim() || "-", "");
        lines.push(copy.tip + ":", cleanForDisplay_(r.Tip).trim() || "-", "");
        lines.push(copy.top2 + ":", cleanForDisplay_(r["Top 2"]).trim() || "-", "");
      });
    });
  }
  lines.push(copy.footer);

  return { subject: copy.subject, html, text: lines.join("\n") };
}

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
  const allowlistRaw = getSetting_("Committee Emails").trim();
  if (allowlistRaw) {
    const allowed = allowlistRaw.split(/[,;\n]+/).map(s => s.trim().toLowerCase()).filter(Boolean);
    if (allowed.indexOf(email) === -1) {
      throw new Error(
        "Access denied: your account (" + email + ") is not listed in Settings → Committee Emails."
      );
    }
    return email;
  }
  const ss = SpreadsheetApp.getActive();
  const owner = ss.getOwner();
  const editors = ss.getEditors().map(u => String(u.getEmail() || "").trim().toLowerCase());
  if ((owner && String(owner.getEmail() || "").trim().toLowerCase() === email) || editors.indexOf(email) !== -1) {
    return email;
  }
  throw new Error("Access denied: your account (" + email + ") is not an editor of this spreadsheet.");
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
