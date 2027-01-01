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
