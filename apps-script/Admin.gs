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
  if (/^[=+\-@]/.test(name)) throw new Error("A name cannot start with = + - or @.");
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
