import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import crypto from "node:crypto";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, "..");

// ============================================================================
// Realistic In-Memory Google Apps Script Harness (simulates Sheets Date coercion & maxRows!)
// ============================================================================
function createGasEnv() {
  const sheets = new Map();
  let activeEmail = "admin1@club.org";
  let ownerEmail = "admin1@club.org";
  let editorEmails = ["admin2@club.org"];
  let ui = null;
  const htmlOutputs = [];
  let dailyQuota = 100;
  let forceFailEmail = "";
  const sentEmails = [];

  function maybeCoerce(val, fmt) {
    // Simulate Google Sheets auto-coercing ISO dates into Date objects unless cell is formatted "@".
    if (fmt !== "@" && typeof val === "string" && /^\d{4}-\d{2}-\d{2}$/.test(val)) {
      return new Date(val + "T00:00:00.000Z");
    }
    return val;
  }

  class Range {
    constructor(sheet, r, c, nr, nc) {
      this.sheet = sheet; this.r = r; this.c = c; this.nr = nr; this.nc = nc;
    }
    setNumberFormat(fmt) {
      for (let i = 0; i < this.nr; i++) {
        for (let j = 0; j < this.nc; j++) {
          this.sheet.formats.set(`${this.r + i}:${this.c + j}`, fmt);
        }
      }
      return this;
    }
    getValues() {
      const out = [];
      for (let i = 0; i < this.nr; i++) {
        const row = this.sheet.data[this.r - 1 + i] || [];
        const slice = [];
        for (let j = 0; j < this.nc; j++) slice.push(row[this.c - 1 + j] ?? "");
        out.push(slice);
      }
      return out;
    }
    setValues(vals) {
      if (this.r + vals.length - 1 > this.sheet.maxRows) {
        throw new Error("Those rows are out of bounds.");
      }
      for (let i = 0; i < vals.length; i++) {
        const ri = this.r - 1 + i;
        while (this.sheet.data.length <= ri) this.sheet.data.push([]);
        for (let j = 0; j < vals[i].length; j++) {
          const fmt = this.sheet.formats.get(`${this.r + i}:${this.c + j}`) || this.sheet.colFormat(this.c + j);
          this.sheet.data[ri][this.c - 1 + j] = maybeCoerce(vals[i][j], fmt);
        }
      }
      return this;
    }
    setValue(v) { return this.setValues([[v]]); }
    setFontWeight() { return this; }
  }

  class Sheet {
    constructor(name) {
      this.name = name;
      this.data = [];
      this.formats = new Map();
      this.colFormats = new Map();
      this.maxRows = 1000;
      this.protections = [];
    }
    colFormat(c) { return this.colFormats.get(c) || ""; }
    getLastRow() { return this.data.length; }
    getLastColumn() { return this.data.reduce((m, r) => Math.max(m, r.length), 0); }
    getMaxRows() { return this.maxRows; }
    insertRowsAfter(_after, count) { this.maxRows += count; }
    appendRow(row) {
      const rIdx = this.data.length + 1;
      if (rIdx > this.maxRows) this.maxRows = rIdx;
      this.data.push(row.map((v, j) => maybeCoerce(v, this.colFormat(j + 1))));
    }
    setFrozenRows() {}
    clearContents() { this.data = []; }
    clear() { this.data = []; this.formats.clear(); this.colFormats.clear(); }
    deleteRows(startRow, count) {
      if (count <= 0) return;
      this.data.splice(startRow - 1, count);
      const nextFormats = new Map();
      for (const [k, v] of this.formats.entries()) {
        const sep = k.indexOf(":");
        const r = Number(k.slice(0, sep));
        if (r < startRow) nextFormats.set(k, v);
        else if (r >= startRow + count) nextFormats.set(`${r - count}${k.slice(sep)}`, v);
      }
      this.formats = nextFormats;
      this.maxRows = Math.max(1, this.maxRows - count);
    }
    getProtections() { return this.protections.slice(); }
    protect() {
      const p = { warningOnly: false, setWarningOnly(v) { this.warningOnly = Boolean(v); return this; } };
      this.protections.push(p);
      return p;
    }
    getRange(r, c, nr = 1, nc = 1) {
      if (typeof r === "string") {
        // e.g. "A:K"
        const m = r.match(/^([A-Z]):([A-Z])$/);
        const c1 = m ? m[1].charCodeAt(0) - 64 : 1;
        const c2 = m ? m[2].charCodeAt(0) - 64 : 11;
        const self = this;
        return {
          setNumberFormat(fmt) {
            for (let col = c1; col <= c2; col++) self.colFormats.set(col, fmt);
            return this;
          }
        };
      }
      return new Range(this, r, c, nr, nc);
    }
    getDataRange() {
      return new Range(this, 1, 1, Math.max(1, this.data.length), Math.max(1, this.getLastColumn()));
    }
  }

  const ss = {
    getSheetByName: name => sheets.get(name) || null,
    insertSheet: name => { const s = new Sheet(name); sheets.set(name, s); return s; },
    getOwner: () => (ownerEmail ? { getEmail: () => ownerEmail } : null),
    getEditors: () => editorEmails.map(e => ({ getEmail: () => e }))
  };

  const sandbox = {
    console, Date, Math, JSON, Set, Map, RegExp, Error, Object, Array, String, Number, Boolean, parseInt, isNaN,
    SpreadsheetApp: {
      ProtectionType: { SHEET: "SHEET", RANGE: "RANGE" },
      getActive: () => ss,
      flush: () => {},
      getUi: () => { if (!ui) throw new Error("No UI in test"); return ui; }
    },
    LockService: { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) },
    Session: {
      getActiveUser: () => ({ getEmail: () => activeEmail }),
      // Execute-as-me web app: the effective user is always the owner, whoever visits.
      getEffectiveUser: () => ({ getEmail: () => ownerEmail || "owner@club.org" }),
      getScriptTimeZone: () => "Europe/Amsterdam"
    },
    Utilities: {
      getUuid: () => crypto.randomUUID(),
      computeDigest: (_algo, str) => Array.from(crypto.createHash("sha256").update(str).digest()),
      DigestAlgorithm: { SHA_256: "SHA_256" },
      formatDate: (d, _tz, fmt) => {
        const iso = d.toISOString().slice(0, 10);
        return fmt === "yyyy-MM-dd" ? iso : iso;
      }
    },
    ContentService: {
      MimeType: { JSON: "application/json" },
      createTextOutput: text => ({ _text: text, setMimeType() { return this; }, getContent() { return this._text; } })
    },
    HtmlService: {
      createHtmlOutputFromFile: file => {
        const out = { kind: "html", file, meta: {}, title: "" };
        out.getContent = () => fs.readFileSync(path.join(ROOT, "apps-script", file + ".html"), "utf8");
        out.addMetaTag = (n, c) => { out.meta[n] = c; return out; };
        out.setTitle = t => { out.title = t; return out; };
        out.setWidth = () => out;
        return out;
      },
      // Mimics the <?!= include_("Name") ?> scriptlet only; pages that evaluate are recorded in htmlOutputs.
      createTemplateFromFile: file => ({
        evaluate: () => {
          const out = sandbox.HtmlService.createHtmlOutputFromFile(file);
          const raw = out.getContent();
          out.getContent = () => raw.replace(/<\?!= include_\("(\w+)"\) \?>/g, (_m, name) => sandbox.include_(name));
          htmlOutputs.push(out);
          return out;
        }
      })
    },
    MailApp: {
      getRemainingDailyQuota: () => dailyQuota,
      sendEmail: opts => {
        if (forceFailEmail && opts.to === forceFailEmail) throw new Error("Simulated SMTP bounce");
        dailyQuota--;
        sentEmails.push(opts);
      }
    }
  };

  const harnessKeys = new Set(Object.keys(sandbox));
  vm.createContext(sandbox);
  for (const file of ["Code.gs", "Admin.gs", "Email.gs", "Helpers.gs"]) {
    const code = fs.readFileSync(path.join(ROOT, "apps-script", file), "utf8");
    vm.runInContext(code, sandbox, { filename: file });
  }
  // google.script.run can call every top-level function whose name does not end in "_".
  const publicFunctions = Object.keys(sandbox)
    .filter(k => !harnessKeys.has(k) && typeof sandbox[k] === "function" && !k.endsWith("_"));

  return {
    ctx: sandbox, sheets, sentEmails, htmlOutputs, publicFunctions,
    setAdmin: e => { activeEmail = e; },
    setOwner: e => { ownerEmail = e; },
    setUi: u => { ui = u; },
    setQuota: q => { dailyQuota = q; },
    setForceFail: e => { forceFailEmail = e; }
  };
}

function assertGasSerializable(val, pathStr = "root") {
  assert.equal(val instanceof Date, false, `Date object found at ${pathStr} — breaks google.script.run!`);
  if (Array.isArray(val)) val.forEach((v, i) => assertGasSerializable(v, `${pathStr}[${i}]`));
  else if (val && typeof val === "object") {
    for (const [k, v] of Object.entries(val)) assertGasSerializable(v, `${pathStr}.${k}`);
  }
}

const parseOut = out => JSON.parse(out.getContent());

// Minimal DOM + IndexedDB harness to execute REAL pwa/app.js against REAL Code.gs
function createPwaEnv(gas, meetingId, key) {
  const idbStores = { submissions: new Map(), configs: new Map(), meta: new Map() };
  const makeReq = result => {
    const r = { result, onsuccess: null, onerror: null };
    queueMicrotask(() => r.onsuccess && r.onsuccess({ target: r }));
    return r;
  };
  const indexedDB = {
    open() {
      const db = {
        objectStoreNames: { contains: () => true },
        transaction(name) {
          const map = idbStores[name];
          return {
            objectStore: () => ({
              put: v => { map.set(v.submissionId || v.meetingId || v.key, structuredClone(v)); return makeReq(true); },
              get: k => makeReq(map.get(k)),
              getAll: () => makeReq(Array.from(map.values()).map(v => structuredClone(v)))
            })
          };
        }
      };
      const req = { result: db, onupgradeneeded: null, onsuccess: null, onerror: null };
      queueMicrotask(() => req.onsuccess && req.onsuccess({ target: req }));
      return req;
    }
  };

  function makeEl(id, tag = "div") {
    const listeners = {};
    const children = [];
    return {
      id, tagName: tag.toUpperCase(), value: "", textContent: "", className: "", disabled: false,
      style: {}, dataset: {}, children,
      classList: { toggle() {} },
      set innerHTML(_v) { children.length = 0; },
      appendChild(c) { children.push(c); return c; },
      addEventListener(ev, fn) { (listeners[ev] ||= []).push(fn); },
      async dispatch(ev, e = {}) { for (const fn of (listeners[ev] || [])) await fn(e); },
      querySelectorAll: () => [],
      reset() {
        for (const k of ["recipient", "top1", "tip", "top2"]) els[k].value = "";
      }
    };
  }
  const els = {};
  for (const id of [
    "language", "meeting-label", "connection-dot", "connection-text", "queue-count",
    "meeting-banner", "feedback-form", "recipient", "top1", "tip", "top2",
    "top1-hint", "tip-hint", "top2-hint", "submit-button", "form-message", "sync-button", "queue-list"
  ]) els[id] = makeEl(id);

  const net = { online: true, dropPostAfterSave: false };
  const winListeners = {};
  const ctx = {
    URLSearchParams, Date, Math, JSON, Map, Set, Array, Object, String, Number, Boolean, Error, Promise,
    setTimeout, clearTimeout, console, crypto, indexedDB,
    localStorage: { getItem: () => "en", setItem() {} },
    navigator: { get onLine() { return net.online; }, language: "en" },
    document: {
      documentElement: { lang: "en" },
      visibilityState: "visible",
      getElementById: id => els[id],
      querySelectorAll: () => [],
      createElement: tag => makeEl("", tag),
      addEventListener() {}
    },
    window: {
      __TM_TEST_NO_AUTOSTART__: true,
      TM_CONFIG: { apiUrl: "https://script.google.com/macros/s/test/exec" },
      location: { search: `?meeting=${meetingId}&key=${key}` },
      addEventListener(ev, fn) { (winListeners[ev] ||= []).push(fn); }
    },
    fetch: async (url, opts = {}) => {
      if (!net.online) throw new Error("Offline");
      const u = new URL(url);
      if ((opts.method || "GET") === "GET") {
        const parameter = Object.fromEntries(u.searchParams.entries());
        const out = gas.ctx.doGet({ parameter });
        return { ok: true, status: 200, json: async () => JSON.parse(out.getContent()) };
      }
      const out = gas.ctx.doPost({ postData: { contents: opts.body } });
      if (net.dropPostAfterSave) throw new Error("Simulated dropped response after server write");
      return { ok: true, status: 200, json: async () => JSON.parse(out.getContent()) };
    }
  };
  ctx.globalThis = ctx;
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(ROOT, "pwa/app.js"), "utf8"), ctx, { filename: "app.js" });
  return { ctx, els, idbStores, net };
}

let passed = 0;
async function runTest(name, fn) {
  await fn();
  console.log("  PASS:", name);
  passed++;
}

console.log("Running Toastmasters Feedback Hub MVP audited test suite…\n");

await runTest("1. Setup, 2 admins, self-lockout guard, URL validation, google.script.run Date-ban & public config hides emails", () => {
  const env = createGasEnv();
  env.ctx.setupHub();
  assert.throws(() => env.ctx.saveSettingsAdmin({ "PWA Base URL": "javascript:alert(1)" }), /https:\/\//);
  assert.throws(() => env.ctx.saveSettingsAdmin({ "Committee Emails": "admin2@club.org" }), /locking yourself out/);

  env.ctx.saveSettingsAdmin({
    "PWA Base URL": "https://club.github.io/tm/",
    "Committee Emails": "admin1@club.org, admin2@club.org",
    "Email Language": "bilingual"
  });

  env.setAdmin("outsider@example.com");
  assert.throws(() => env.ctx.getAdminDashboard(), /Access denied/);

  env.setAdmin("admin2@club.org");
  const dash = env.ctx.createMeetingAdmin({ meetingId: "2027-01-14", date: "2027-01-14", title: "Winter Meeting" });
  assertGasSerializable(dash, "createMeetingAdmin");
  assert.equal(dash.selectedMeeting.id, "2027-01-14");
  assert.equal(dash.selectedMeeting.publicKey.length, 32);

  // Even if a committee member manually types a Date object in Meetings col A, lookup still resolves cleanly!
  env.sheets.get("Meetings").data[1][0] = new Date("2027-01-14T00:00:00.000Z");
  const dashAfterDate = env.ctx.getAdminDashboard("2027-01-14");
  assertGasSerializable(dashAfterDate, "getAdminDashboard(coerced Date)");
  assert.equal(dashAfterDate.selectedMeeting.id, "2027-01-14");

  // Stale Active meeting ID in Settings falls back safely to an existing meeting instead of null crash
  env.ctx.setSetting_("Active meeting ID", "deleted-meeting-999");
  const dashStale = env.ctx.getAdminDashboard();
  assert.equal(dashStale.selectedMeeting.id, "2027-01-14");

  for (let i = 1; i <= 6; i++) {
    env.ctx.addRecipientAdmin({
      meetingId: "2027-01-14",
      name: i === 1 ? "Renée van Dijk" : `Member ${i}`,
      email: `member${i}@example.org`,
      role: i <= 3 ? "Speaker" : i <= 5 ? "Evaluator" : "Meeting Role"
    });
  }

  const cfg = parseOut(env.ctx.doGet({
    parameter: { action: "config", meeting: "2027-01-14", key: dash.selectedMeeting.publicKey }
  }));
  assert.equal(cfg.ok, true);
  assert.equal(cfg.recipients.length, 6);
  assert.equal(cfg.recipients[0].id, "speaker-renee-van-dijk");
  for (const r of cfg.recipients) assert.equal("email" in r, false);
});

await runTest("2. 40 submissions across 6 recipients, duplicate replay, formula safety + clean bullet email, >1000 row expansion", () => {
  const env = createGasEnv();
  env.ctx.setupHub();
  const dash = env.ctx.createMeetingAdmin({ meetingId: "2027-01-14", date: "2027-01-14", title: "Club Night" });
  const key = dash.selectedMeeting.publicKey;
  for (let i = 1; i <= 6; i++) {
    env.ctx.addRecipientAdmin({ meetingId: "2027-01-14", name: `Speaker ${i}`, email: `s${i}@example.org`, role: "Speaker" });
  }
  const cfg = parseOut(env.ctx.doGet({ parameter: { action: "config", meeting: "2027-01-14", key } }));
  const rids = cfg.recipients.map(r => r.id);

  // Simulate sheet near default 1000-row cap to verify ensureRowCapacity_ expands cleanly.
  env.sheets.get("Responses").maxRows = 15;

  const allItems = [];
  for (let i = 0; i < 40; i++) {
    allItems.push({
      submissionId: `sub-${String(i).padStart(4, "0")}-abcdef12`,
      recipientId: rids[i % 6],
      kind: i % 3 === 0 ? "Speech" : i % 3 === 1 ? "Evaluation" : "Meeting Role",
      top1: i === 0 ? "- Strong vocal variety" : i === 1 ? "=HYPERLINK(\"http://evil\",\"click\")" : `Great energy #${i}`,
      tip: `Pause longer #${i}`,
      top2: `Clear structure #${i}`,
      language: i % 2 === 0 ? "en" : "nl",
      createdAt: "2027-01-14T19:30:00.000Z"
    });
  }

  for (const chunk of [allItems.slice(0, 20), allItems.slice(20, 40)]) {
    const res = parseOut(env.ctx.doPost({
      postData: { contents: JSON.stringify({ action: "submitBatch", meetingId: "2027-01-14", publicKey: key, items: chunk }) }
    }));
    assert.equal(res.ok, true);
    assert.equal(res.results.every(r => r.status === "SAVED"), true);
  }

  const respRows = env.sheets.get("Responses").data;
  assert.equal(respRows.length, 41);
  assert.equal(respRows[1][5], "'- Strong vocal variety", "Sheet stores formula-neutralized value");
  assert.equal(respRows[2][5].startsWith("'="), true);

  // Preview email renders "- Strong vocal variety" cleanly without synthetic leading apostrophe!
  const prev = env.ctx.previewRecipientReportAdmin("2027-01-14", rids[0]);
  assertGasSerializable(prev, "previewRecipientReportAdmin");
  assert.equal(prev.html.includes("- Strong vocal variety"), true);
  assert.equal(prev.html.includes("'- Strong vocal variety"), false);

  // Duplicate replay + leading-hyphen ID rejection
  const replay = parseOut(env.ctx.doPost({
    postData: {
      contents: JSON.stringify({
        action: "submitBatch", meetingId: "2027-01-14", publicKey: key,
        items: [allItems[0], Object.assign({}, allItems[1], { submissionId: "-bad-leading-hyphen" })]
      })
    }
  }));
  assert.equal(replay.results[0].status, "DUPLICATE");
  assert.equal(replay.results[1].status, "REJECTED");
  assert.equal(env.sheets.get("Responses").data.length, 41);
});

await runTest("3. Recipient isolation, Dry Run, Test Override (TEST_ERROR isolation), bounce + safe retry, no duplicate emails", () => {
  const env = createGasEnv();
  env.ctx.setupHub();
  const dash = env.ctx.createMeetingAdmin({ meetingId: "2027-02-01", date: "2027-02-01", title: "Feb Meeting" });
  const key = dash.selectedMeeting.publicKey;
  env.ctx.addRecipientAdmin({ meetingId: "2027-02-01", name: "Alice", email: "alice@example.org", role: "Speaker" });
  env.ctx.addRecipientAdmin({ meetingId: "2027-02-01", name: "Bob", email: "bob@example.org", role: "Evaluator" });

  const cfg = parseOut(env.ctx.doGet({ parameter: { action: "config", meeting: "2027-02-01", key } }));
  const aliceId = cfg.recipients.find(r => r.name === "Alice").id;
  const bobId = cfg.recipients.find(r => r.name === "Bob").id;

  env.ctx.doPost({
    postData: {
      contents: JSON.stringify({
        meetingId: "2027-02-01", publicKey: key,
        items: [
          { submissionId: "alice-sub-0001", recipientId: aliceId, kind: "Speech", top1: "ALICE_ONLY_TOP1", tip: "ALICE_TIP", top2: "ALICE_TOP2" },
          { submissionId: "bob-sub-0001", recipientId: bobId, kind: "Evaluation", top1: "BOB_ONLY_TOP1", tip: "BOB_TIP", top2: "BOB_TOP2" }
        ]
      })
    }
  });

  // Dry run
  env.ctx.saveSettingsAdmin({ "Dry Run": "TRUE" });
  const dry = env.ctx.sendReportsAdmin({ meetingId: "2027-02-01", mode: "unsent" });
  assertGasSerializable(dry, "sendReportsAdmin(dryRun)");
  assert.equal(dry.dryRun, 2);
  assert.equal(env.sentEmails.length, 0);

  // Test override failure logs TEST_ERROR (does not pollute production retry_failed)
  env.ctx.saveSettingsAdmin({ "Dry Run": "FALSE", "Test Email Override": "tester@club.org" });
  env.setForceFail("tester@club.org");
  const testFail = env.ctx.sendReportsAdmin({ meetingId: "2027-02-01", mode: "unsent" });
  assert.equal(testFail.failed, 2);
  assert.equal(testFail.dashboard.recipients[0].deliveryStatus, "TEST_ERROR");

  // Live send with simulated bounce on Bob
  env.ctx.saveSettingsAdmin({ "Test Email Override": "" });
  env.setForceFail("bob@example.org");
  const live1 = env.ctx.sendReportsAdmin({ meetingId: "2027-02-01", mode: "unsent" });
  assert.equal(live1.sent, 1);
  assert.equal(live1.failed, 1);
  assert.equal(env.sentEmails[0].to, "alice@example.org");
  assert.equal(env.sentEmails[0].htmlBody.includes("ALICE_ONLY_TOP1"), true);
  assert.equal(env.sentEmails[0].htmlBody.includes("BOB_ONLY_TOP1"), false);

  // Running Dry Run after Bob's production ERROR must NOT mask Bob from retry_failed
  env.ctx.saveSettingsAdmin({ "Dry Run": "TRUE" });
  env.ctx.sendReportsAdmin({ meetingId: "2027-02-01", mode: "unsent" });
  env.ctx.saveSettingsAdmin({ "Dry Run": "FALSE" });

  // Retry failed sends only Bob
  env.setForceFail("");
  const retry = env.ctx.sendReportsAdmin({ meetingId: "2027-02-01", mode: "retry_failed" });
  assert.equal(retry.sent, 1);
  assert.equal(retry.skipped, 1);
  assert.equal(env.sentEmails.length, 2);
  assert.equal(env.sentEmails[1].to, "bob@example.org");

  // Repeat send sends 0
  const repeat = env.ctx.sendReportsAdmin({ meetingId: "2027-02-01", mode: "unsent" });
  assert.equal(repeat.sent, 0);
  assert.equal(repeat.skipped, 2);
});

await runTest("4. Quota pre-check aborts cleanly & retention purge deletes only expired rows", () => {
  const env = createGasEnv();
  env.ctx.setupHub();
  const dash = env.ctx.createMeetingAdmin({ meetingId: "2027-03-01", date: "2027-03-01", title: "Quota Test" });
  const key = dash.selectedMeeting.publicKey;
  env.ctx.addRecipientAdmin({ meetingId: "2027-03-01", name: "A", email: "a@example.org", role: "Speaker" });
  env.ctx.addRecipientAdmin({ meetingId: "2027-03-01", name: "B", email: "b@example.org", role: "Speaker" });
  const cfg = parseOut(env.ctx.doGet({ parameter: { action: "config", meeting: "2027-03-01", key } }));
  env.ctx.doPost({
    postData: {
      contents: JSON.stringify({
        meetingId: "2027-03-01", publicKey: key,
        items: [
          { submissionId: "q-sub-00001", recipientId: cfg.recipients[0].id, kind: "Speech", top1: "1", tip: "2", top2: "3" },
          { submissionId: "q-sub-00002", recipientId: cfg.recipients[1].id, kind: "Speech", top1: "1", tip: "2", top2: "3" }
        ]
      })
    }
  });
  env.setQuota(1);
  assert.throws(() => env.ctx.sendReportsAdmin({ meetingId: "2027-03-01", mode: "unsent" }), /Insufficient daily MailApp quota/);
  assert.equal(env.sentEmails.length, 0);

  env.sheets.get("Responses").data[1][10] = "2020-01-01T00:00:00.000Z";
  const purged = env.ctx.purgeOldResponses(365);
  assert.equal(purged.deleted, 1);
  assert.equal(env.sheets.get("Responses").data.length, 2);
});

await runTest("5. PWA EN/NL i18n parity & security invariants", () => {
  const appCode = fs.readFileSync(path.join(ROOT, "pwa/app.js"), "utf8");
  const html = fs.readFileSync(path.join(ROOT, "pwa/index.html"), "utf8");
  assert.equal(appCode.includes("no-cors"), false);
  assert.equal(appCode.includes("jsonp"), false);
  assert.equal(appCode.includes('credentials: "omit"'), true);

  const ctx = {
    window: { __TM_TEST_NO_AUTOSTART__: true, TM_CONFIG: { apiUrl: "https://example.invalid" } },
    navigator: { language: "en" },
    localStorage: { getItem: () => null, setItem: () => {} },
    crypto
  };
  ctx.globalThis = ctx;
  vm.createContext(ctx);
  vm.runInContext(appCode, ctx, { filename: "app.js" });
  const { en, nl } = ctx.__TM_APP__.STRINGS;
  assert.deepEqual(Object.keys(en).sort(), Object.keys(nl).sort());
  for (const [, k] of html.matchAll(/data-i18n="([^"]+)"/g)) {
    assert.ok(en[k] && nl[k], `Missing EN/NL key for data-i18n="${k}"`);
  }
});

await runTest("6. Local QR encoder in AdminSidebar.html outputs valid explicit-sized SVG", () => {
  const sidebar = fs.readFileSync(path.join(ROOT, "apps-script/QrEncoder.html"), "utf8").replace(/^\s*<script>|<\/script>\s*$/g, "");
  const match = sidebar.match(/const QR_SPECS_M =[\s\S]*?function qrMatrixToSvg\([\s\S]*?\n    \}/);
  assert.ok(match);
  const ctx = { Uint8Array, Array, Math, Error, TextEncoder };
  vm.createContext(ctx);
  vm.runInContext(match[0], ctx);
  const svg = ctx.qrMatrixToSvg(ctx.encodeQrMatrix(
    "https://club.github.io/toastmasters-feedback-hub/?meeting=2027-01-14&key=0123456789abcdef0123456789abcdef"
  ));
  assert.ok(svg.includes('width="512" height="512"') && svg.endsWith("</svg>"));
});

await runTest("7. End-to-end PWA app.js <-> Code.gs: offline submit, dropped-POST checkBatch recovery, closed-meeting preservation", async () => {
  const gas = createGasEnv();
  gas.ctx.setupHub();
  const dash = gas.ctx.createMeetingAdmin({ meetingId: "2027-04-01", date: "2027-04-01", title: "Live Sim" });
  const key = dash.selectedMeeting.publicKey;
  gas.ctx.addRecipientAdmin({ meetingId: "2027-04-01", name: "Claire", email: "claire@example.org", role: "Speaker" });

  const pwa = createPwaEnv(gas, "2027-04-01", key);
  const { ctx, els, idbStores } = pwa;

  // 1. Online boot caches config
  await ctx.__TM_APP__.start();
  assert.equal(idbStores.configs.has("2027-04-01"), true);

  // 2. Go offline, submit feedback, tap Sync now -> honest offline message (NOT "Sync complete"!)
  pwa.net.online = false;
  els.recipient.value = "speaker-claire";
  els.top1.value = "Warm opening";
  els.tip.value = "Slower pace";
  els.top2.value = "Strong close";
  await els["feedback-form"].dispatch("submit", { preventDefault() {} });
  assert.equal(idbStores.submissions.size, 1);
  assert.equal(Array.from(idbStores.submissions.values())[0].status, "pending");

  await els["sync-button"].dispatch("click");
  assert.equal(els["form-message"].dataset.msgKey, "syncOffline");

  // 3. Reconnect with dropped POST response -> checkBatch recovers & marks synced without duplicate!
  pwa.net.online = true;
  pwa.net.dropPostAfterSave = true;
  const syncRes = await ctx.__TM_APP__.syncPending();
  assert.equal(syncRes.synced, 1);
  assert.equal(syncRes.remaining, 0);
  const stored = Array.from(idbStores.submissions.values())[0];
  assert.equal(stored.status, "synced");
  assert.equal("top1" in stored, false, "Synced local item wipes raw prose for shared-device privacy");
  assert.equal(gas.sheets.get("Responses").data.length, 2);

  // 4. Close meeting on server, submit while online -> marked rejected, raw text preserved!
  pwa.net.dropPostAfterSave = false;
  gas.ctx.setMeetingStatusAdmin("2027-04-01", "CLOSED");
  els.recipient.value = "speaker-claire";
  els.top1.value = "KEEP_MY_TEXT";
  els.tip.value = "TIP_TEXT";
  els.top2.value = "TOP2_TEXT";
  await els["feedback-form"].dispatch("submit", { preventDefault() {} });
  assert.equal(els["form-message"].dataset.msgKey, "syncRejected");
  const rejected = Array.from(idbStores.submissions.values()).find(x => x.status === "rejected");
  assert.ok(rejected && rejected.top1 === "KEEP_MY_TEXT", "Rejected submission must never silently discard text");
});

await runTest("8. Members: create, edit, duplicate/invalid/formula guards, deactivate, unsent rows follow edits, sent rows never change", () => {
  const env = createGasEnv();
  env.ctx.setupHub();
  const dash = env.ctx.createMeetingAdmin({ meetingId: "2027-05-01", date: "2027-05-01", title: "Members Night" });
  const key = dash.selectedMeeting.publicKey;

  const created = env.ctx.saveMemberAdmin({ name: "Ann Example", email: "ann@example.org" });
  assertGasSerializable(created, "saveMemberAdmin");
  assert.equal(created.members.length, 1);
  const ann = created.members[0];
  assert.match(ann.id, /^m-[0-9a-f]{8}$/);
  assert.equal(ann.active, true);

  assert.throws(() => env.ctx.saveMemberAdmin({ name: "No Mail", email: "not-an-email" }), /valid email/);
  for (const bad of ["=SUM(1)", "+31 Ann", "-Ann", "@ann"]) {
    assert.throws(() => env.ctx.saveMemberAdmin({ name: bad, email: "x@example.org" }), /cannot start/);
  }
  assert.throws(() => env.ctx.saveMemberAdmin({ name: "Ann Twin", email: "ANN@example.org" }), /already uses/);
  assert.equal(env.ctx.getAdminDashboard().members.length, 1);

  // Meeting rows copy name + email from the member and keep the Member ID.
  const carl = env.ctx.saveMemberAdmin({ name: "Carl Example", email: "carl@example.org" }).members.find(m => m.name === "Carl Example");
  let d = env.ctx.addSpeakersAdmin("2027-05-01", [ann.id, carl.id]);
  assert.equal(env.ctx.addSpeakersAdmin("2027-05-01", [ann.id]).skipped, 1);
  assert.throws(() => env.ctx.addSpeakersAdmin("2027-05-01", ["m-00000000"]), /active members/);
  const [speakerRow, carlRow] = d.recipients;
  assert.equal(speakerRow.memberId, ann.id);
  assert.equal(speakerRow.name, "Ann Example");
  assert.equal(speakerRow.email, "ann@example.org");
  assert.deepEqual(d.recipients.map(r => r.order), [1, 2]);

  // Mark the Speaker row SENT through the real send path (mock MailApp, reserved example.org address).
  env.ctx.doPost({
    postData: {
      contents: JSON.stringify({
        meetingId: "2027-05-01", publicKey: key,
        items: [{ submissionId: "ann-sub-00001", recipientId: speakerRow.id, kind: "Speech", top1: "A", tip: "B", top2: "C" }]
      })
    }
  });
  const sent = env.ctx.sendReportsAdmin({ meetingId: "2027-05-01", mode: "single", recipientId: speakerRow.id });
  assert.equal(sent.sent, 1);
  assert.equal(env.sentEmails[0].to, "ann@example.org");

  // An old meeting may still hold an Evaluator row for the same member: the copy keeps only Speaker rows.
  env.sheets.get("Recipients").data.push(["2027-05-01", "evaluator-ann", "Ann Example", "ann@example.org", "Evaluator", true, ann.id, 3]);
  env.ctx.createMeetingAdmin({ meetingId: "2027-05-15", date: "2027-05-15", title: "Next", cloneFromMeetingId: "2027-05-01" });
  const cloned = env.ctx.rows_("Recipients").filter(r => r["Meeting ID"] === "2027-05-15");
  assert.deepEqual(cloned.map(r => [r["Member ID"], r.Order]), [[ann.id, 1], [carl.id, 2]]);

  env.ctx.saveMemberAdmin({ memberId: ann.id, name: "Ann Renamed", email: "ann.new@example.org" });
  env.ctx.saveMemberAdmin({ memberId: carl.id, name: "Carl Renamed", email: "carl.new@example.org" });
  const byKey = Object.fromEntries(env.ctx.rows_("Recipients").map(r => [r["Meeting ID"] + "/" + r["Recipient ID"], r]));
  const sentRow = byKey["2027-05-01/" + speakerRow.id];
  assert.equal(sentRow.Name, "Ann Example", "SENT row keeps the mailed name");
  assert.equal(sentRow.Email, "ann@example.org", "SENT row keeps the mailed email");
  assert.equal(byKey["2027-05-01/" + carlRow.id].Name, "Carl Renamed");
  assert.equal(byKey["2027-05-01/" + carlRow.id].Email, "carl.new@example.org");
  assert.equal(byKey["2027-05-15/" + cloned[0]["Recipient ID"]].Email, "ann.new@example.org");

  // Deactivate: no new meeting rows, but old previews keep working.
  d = env.ctx.setMemberActiveAdmin(ann.id, false);
  assert.equal(d.members.find(m => m.id === ann.id).active, false);
  assert.throws(() => env.ctx.addSpeakersAdmin("2027-05-01", [ann.id]), /active members/);
  const prev = env.ctx.previewRecipientReportAdmin("2027-05-01", speakerRow.id);
  assert.equal(prev.count, 1);
  assert.equal(prev.recipientName, "Ann Example");

  // Reactivation refuses an email another active member took meanwhile.
  const bobDash = env.ctx.saveMemberAdmin({ name: "Bob Example", email: "ann.new@example.org" });
  const bob = bobDash.members.find(m => m.name === "Bob Example");
  assert.throws(() => env.ctx.setMemberActiveAdmin(ann.id, true), /already uses/);
  env.ctx.setMemberActiveAdmin(bob.id, false);
  assert.equal(env.ctx.setMemberActiveAdmin(ann.id, true).members.find(m => m.id === ann.id).active, true);
});

await runTest("9. Order: reorder drives config + PWA <select>, legacy Sheets, bad Order values, exact config keys, removed recipient leaves config", async () => {
  const env = createGasEnv();
  env.ctx.setupHub();
  const dash = env.ctx.createMeetingAdmin({ meetingId: "2027-06-01", date: "2027-06-01", title: "Order Night" });
  const key = dash.selectedMeeting.publicKey;
  for (const n of ["Alpha", "Bravo", "Charlie"]) {
    env.ctx.addRecipientAdmin({ meetingId: "2027-06-01", name: n, email: n.toLowerCase() + "@example.org", role: "Speaker" });
  }
  const ids = env.ctx.getAdminDashboard("2027-06-01").recipients.map(r => r.id);
  const reversed = ids.slice().reverse();
  assert.throws(() => env.ctx.setRecipientOrderAdmin("2027-06-01", ids.slice(0, 2)), /List changed/);
  assert.throws(() => env.ctx.setRecipientOrderAdmin("2027-06-01", [ids[0], ids[0], ids[1]]), /List changed/);
  assert.throws(() => env.ctx.setRecipientOrderAdmin("2027-06-01", [ids[0], ids[1], "ghost"]), /List changed/);
  const reordered = env.ctx.setRecipientOrderAdmin("2027-06-01", reversed);
  assertGasSerializable(reordered, "setRecipientOrderAdmin");
  assert.deepEqual(reordered.recipients.map(r => r.id), reversed);

  const cfg = parseOut(env.ctx.doGet({ parameter: { action: "config", meeting: "2027-06-01", key } }));
  assert.deepEqual(cfg.recipients.map(r => r.id), reversed);
  for (const r of cfg.recipients) assert.deepEqual(Object.keys(r).sort(), ["id", "name", "role"]);

  const pwa = createPwaEnv(env, "2027-06-01", key);
  await pwa.ctx.__TM_APP__.start();
  assert.deepEqual(pwa.els.recipient.children.slice(1).map(o => o.value), reversed);

  const afterRemove = env.ctx.removeRecipientAdmin("2027-06-01", reversed[0]);
  assert.equal(afterRemove.recipients.find(r => r.id === reversed[0]).active, false);
  const cfg2 = parseOut(env.ctx.doGet({ parameter: { action: "config", meeting: "2027-06-01", key } }));
  assert.deepEqual(cfg2.recipients.map(r => r.id), reversed.slice(1));
  assert.deepEqual(env.ctx.setRecipientOrderAdmin("2027-06-01", reversed.slice(1).reverse()).recipients
    .filter(r => r.active).map(r => r.id), reversed.slice(1).reverse());

  // Sheet from before this version: no Members tab, Recipients without Member ID / Order.
  const legacy = createGasEnv();
  legacy.ctx.setupHub();
  legacy.sheets.delete("Members");
  const legacyDash = legacy.ctx.createMeetingAdmin({ meetingId: "2027-07-01", date: "2027-07-01", title: "Legacy" });
  legacy.sheets.get("Recipients").data = [
    ["Meeting ID", "Recipient ID", "Name", "Email", "Role", "Active"],
    ["2027-07-01", "speaker-x", "X", "x@example.org", "Speaker", true],
    ["2027-07-01", "speaker-y", "Y", "y@example.org", "Speaker", true]
  ];
  const legacyCfg = parseOut(legacy.ctx.doGet({
    parameter: { action: "config", meeting: "2027-07-01", key: legacyDash.selectedMeeting.publicKey }
  }));
  assert.equal(legacyCfg.ok, true);
  assert.deepEqual(legacyCfg.recipients.map(r => r.id), ["speaker-x", "speaker-y"]);
  for (const r of legacyCfg.recipients) assert.deepEqual(Object.keys(r).sort(), ["id", "name", "role"]);
  const legacyAdmin = legacy.ctx.getAdminDashboard("2027-07-01");
  assert.equal(legacyAdmin.members.length, 0);
  assert.deepEqual(legacyAdmin.recipients.map(r => [r.memberId, r.order]), [["", null], ["", null]]);

  // Bad Order values: numeric ascending, blanks and junk last, ties by row.
  const rec = env.sheets.get("Recipients");
  const row = (rid, order) => ["2027-06-02", rid, rid, rid + "@example.org", "Speaker", true, "", order];
  const badDash = env.ctx.createMeetingAdmin({ meetingId: "2027-06-02", date: "2027-06-02", title: "Bad Order" });
  rec.data.push(row("r-abc", "abc"), row("r-blank", ""), row("r-two", 2), row("r-one-a", 1), row("r-one-b", "1"));
  const expected = ["r-one-a", "r-one-b", "r-two", "r-abc", "r-blank"];
  const badCfg = parseOut(env.ctx.doGet({ parameter: { action: "config", meeting: "2027-06-02", key: badDash.selectedMeeting.publicKey } }));
  assert.deepEqual(badCfg.recipients.map(r => r.id), expected);
  assert.deepEqual(env.ctx.getAdminDashboard("2027-06-02").recipients.map(r => r.id), expected);
});

await runTest("10. Committee check: every public function refuses unlisted + blank accounts, owner/editor fallback, view=admin never serves HTML when refused", () => {
  const env = createGasEnv();
  env.ctx.setupHub();
  env.ctx.createMeetingAdmin({ meetingId: "2027-08-01", date: "2027-08-01", title: "Guard" });
  const alerts = [];
  let sidebarShown = false;
  env.setUi({ alert: m => { alerts.push(String(m)); }, showSidebar: () => { sidebarShown = true; }, ButtonSet: {}, Button: {} });

  const exempt = new Set(["onOpen", "setupHub", "doGet", "doPost"]);
  const guarded = env.publicFunctions.filter(f => !exempt.has(f));
  for (const f of ["getAdminDashboard", "saveMemberAdmin", "setMemberActiveAdmin", "addRecipientAdmin",
    "addSpeakersAdmin", "removeRecipientAdmin", "setRecipientOrderAdmin", "sendReportsAdmin", "openAdminSidebar", "promptPurgeOldResponses"]) {
    assert.ok(guarded.includes(f), "missing from public function scan: " + f);
  }
  const snapshot = () => JSON.stringify(Array.from(env.sheets.entries()).map(([n, s]) => [n, s.data]));
  const assertRefused = who => {
    env.setAdmin(who);
    for (const f of guarded) {
      const before = snapshot();
      const alertCount = alerts.length;
      if (f === "openAdminSidebar" || f === "promptPurgeOldResponses") {
        env.ctx[f]();
        assert.match(alerts[alertCount] || "", /Access denied/, f + " must alert Access denied for " + (who || "blank"));
      } else {
        assert.throws(() => env.ctx[f](), /Access denied/, f + " must refuse " + (who || "blank"));
      }
      assert.equal(snapshot(), before, f + " wrote to the Sheet for " + (who || "blank"));
    }
    assert.equal(sidebarShown, false);
  };

  // Empty allowlist: owner or editors only. Blank email must not fall back to the effective (owner) user.
  assertRefused("outsider@example.com");
  assertRefused("");
  env.setAdmin("admin1@club.org");
  assert.equal(env.ctx.getAdminDashboard().adminEmail, "admin1@club.org");
  env.setAdmin("admin2@club.org");
  assert.equal(env.ctx.getAdminDashboard().adminEmail, "admin2@club.org");
  env.setOwner(null);
  assert.equal(env.ctx.getAdminDashboard().adminEmail, "admin2@club.org");
  env.setAdmin("admin1@club.org");
  assert.throws(() => env.ctx.getAdminDashboard(), /Access denied/);
  env.setOwner("admin1@club.org");

  // Allowlist set: an editor who is not listed is refused everywhere.
  env.ctx.saveSettingsAdmin({ "Committee Emails": "admin1@club.org" });
  assertRefused("admin2@club.org");
  assertRefused("");

  // Phone page: refusals are JSON (ContentService), never HtmlService.
  for (const who of ["", "admin2@club.org", "outsider@example.com"]) {
    env.setAdmin(who);
    const out = env.ctx.doGet({ parameter: { view: "admin" } });
    assert.notEqual(out.kind, "html");
    assert.equal(parseOut(out).code, "ACCESS_DENIED");
  }
  assert.equal(env.htmlOutputs.length, 0);
  env.setAdmin("");
  assert.equal(parseOut(env.ctx.doGet({ parameter: { action: "ping" } })).ok, true, "anonymous ping still works");
  env.setAdmin("admin1@club.org");
  const page = env.ctx.doGet({ parameter: { view: "admin" } });
  assert.equal(page.kind, "html");
  assert.equal(page.file, "AdminSidebar");
  assert.equal(page.meta.viewport, "width=device-width, initial-scale=1");
  assert.equal(page.title, "Toastmasters Feedback Hub");
  assert.ok(page.getContent().includes("const ADMIN_STRINGS = {") && !page.getContent().includes("include_("), "page must contain the evaluated AdminStrings include");
});

await runTest("11. Admin deployment manifest equals the public manifest apart from the webapp block and the wizard scopes", () => {
  const pub = JSON.parse(fs.readFileSync(path.join(ROOT, "apps-script/appsscript.json"), "utf8"));
  const admin = JSON.parse(fs.readFileSync(path.join(ROOT, "deploy/admin-appsscript.json"), "utf8"));
  assert.deepEqual(pub.webapp, { executeAs: "USER_DEPLOYING", access: "ANYONE_ANONYMOUS" });
  assert.deepEqual(admin.webapp, { executeAs: "USER_ACCESSING", access: "ANYONE" });
  const wizardScopes = ["script.external_request"].map(s => "https://www.googleapis.com/auth/" + s);
  pub.oauthScopes = pub.oauthScopes.filter(s => !wizardScopes.includes(s));
  const { webapp: _p, ...pubRest } = pub;
  const { webapp: _a, ...adminRest } = admin;
  assert.deepEqual(adminRest, pubRest);
});

await runTest("12. Admin page EN/NL dictionary parity: same keys, no empty values, every used key exists", () => {
  const sidebar = fs.readFileSync(path.join(ROOT, "apps-script/AdminSidebar.html"), "utf8");
  const stringsSrc = fs.readFileSync(path.join(ROOT, "apps-script/AdminStrings.html"), "utf8");
  assert.ok(sidebar.includes(`<?!= include_("AdminStrings") ?>`), "AdminSidebar.html must include AdminStrings");
  const match = stringsSrc.match(/const ADMIN_STRINGS = \{[\s\S]*?\n    \};/);
  assert.ok(match, "ADMIN_STRINGS dictionary not found");
  const strings = vm.runInContext(match[0] + "\nADMIN_STRINGS;", vm.createContext({}));
  const { en, nl } = strings;
  assert.deepEqual(Object.keys(strings).sort(), ["en", "nl"]);
  assert.deepEqual(Object.keys(en).sort(), Object.keys(nl).sort());
  for (const lang of ["en", "nl"]) {
    for (const [k, v] of Object.entries(strings[lang])) {
      assert.ok(typeof v === "string" && v.trim(), `Empty ${lang} value for "${k}"`);
    }
  }
  const used = new Set();
  for (const src of [sidebar, stringsSrc]) {
    for (const [, k] of src.matchAll(/data-t(?:-placeholder|-aria)?="([^"]+)"/g)) used.add(k);
    for (const [, k] of src.matchAll(/\bt\("([A-Za-z0-9_]+)"/g)) used.add(k);
  }
  assert.ok(used.size > 20, "expected the page to use the dictionary");
  for (const k of used) assert.ok(en[k], `Missing admin string "${k}"`);
});

await runTest("13. Sheet-typed members get an ID, bad rows are warned; addSpeakersAdmin adds in order, skips duplicates, refuses inactive/unknown; guests are always Speaker", () => {
  const env = createGasEnv();
  env.ctx.setupHub();
  env.ctx.createMeetingAdmin({ meetingId: "2027-09-01", date: "2027-09-01", title: "Speakers" });
  const kept = env.ctx.saveMemberAdmin({ name: "Kept Member", email: "kept@example.org" }).members[0];
  const members = env.sheets.get("Members");
  members.data.push(
    ["", "Typed Tina", "tina@example.org", ""],
    ["", "Typed Off", "off@example.org", "FALSE"],
    ["", "No Mail", "not-an-email", ""],
    ["", "Twin Kept", "KEPT@example.org", ""],
    ["", "Typed Tom", "tom@example.org", ""],
    ["", "Tom Twin", "tom@example.org", ""],
    ["", "", "", ""]
  );
  const dash = env.ctx.getAdminDashboard();
  assertGasSerializable(dash, "getAdminDashboard(sheet-typed members)");
  const byName = Object.fromEntries(dash.members.map(m => [m.name, m]));
  assert.match(byName["Typed Tina"].id, /^m-[0-9a-f]{8}$/);
  assert.equal(byName["Typed Tina"].active, true);
  assert.equal(members.data[2][3], "TRUE", "blank Active is written as TRUE");
  assert.equal(byName["Typed Off"].active, false, "explicit FALSE stays inactive");
  assert.equal(byName["Typed Tom"].active, true);
  for (const n of ["No Mail", "Twin Kept", "Tom Twin"]) assert.equal(byName[n], undefined, n + " must not get an id");
  assert.deepEqual(JSON.parse(JSON.stringify(dash.memberWarnings)), [
    { row: 5, reason: "INVALID_EMAIL" }, { row: 6, reason: "DUPLICATE_EMAIL" }, { row: 8, reason: "DUPLICATE_EMAIL" }
  ]);
  assert.equal(new Set(dash.members.map(m => m.id)).size, dash.members.length);
  const again = env.ctx.getAdminDashboard();
  assert.equal(again.members.find(m => m.name === "Typed Tina").id, byName["Typed Tina"].id, "ids are stable on reload");
  assert.equal(again.memberWarnings.length, 3);

  // Unauthorized users are refused before anything is written.
  const before = JSON.stringify(env.sheets.get("Recipients").data);
  env.setAdmin("outsider@example.com");
  assert.throws(() => env.ctx.addSpeakersAdmin("2027-09-01", [kept.id]), /Access denied/);
  env.setAdmin("admin1@club.org");
  assert.throws(() => env.ctx.addSpeakersAdmin("2027-09-01", [kept.id, byName["Typed Off"].id]), /active members/);
  assert.throws(() => env.ctx.addSpeakersAdmin("2027-09-01", ["m-ffffffff"]), /active members/);
  assert.throws(() => env.ctx.addSpeakersAdmin("2027-09-01", []), /at least one/);
  assert.equal(JSON.stringify(env.sheets.get("Recipients").data), before, "refused calls write nothing");

  const tina = byName["Typed Tina"].id, tom = byName["Typed Tom"].id;
  const added = env.ctx.addSpeakersAdmin("2027-09-01", [tom, kept.id, tina]);
  assertGasSerializable(added, "addSpeakersAdmin");
  assert.equal(added.added, 3);
  assert.equal(added.skipped, 0);
  assert.deepEqual(added.recipients.map(r => [r.memberId, r.role, r.order]), [[tom, "Speaker", 1], [kept.id, "Speaker", 2], [tina, "Speaker", 3]]);
  const again2 = env.ctx.addSpeakersAdmin("2027-09-01", [tina, tina, kept.id]);
  assert.equal(again2.added, 0);
  assert.equal(again2.skipped, 3);
  assert.equal(again2.recipients.length, 3);

  // A removed speaker can be added again; the new row continues the order.
  env.ctx.removeRecipientAdmin("2027-09-01", added.recipients[0].id);
  const readded = env.ctx.addSpeakersAdmin("2027-09-01", [tom]);
  assert.equal(readded.added, 1);
  const tomRows = readded.recipients.filter(r => r.memberId === tom);
  assert.deepEqual(tomRows.map(r => [r.active, r.order]), [[false, 1], [true, 4]]);
  assert.notEqual(tomRows[0].id, tomRows[1].id);

  // Guest speaker: role input is ignored, always Speaker, no Member ID.
  const guest = env.ctx.addRecipientAdmin({ meetingId: "2027-09-01", name: "Gina Guest", email: "gina@example.org", role: "Evaluator" });
  const g = guest.recipients.find(r => r.name === "Gina Guest");
  assert.deepEqual([g.role, g.memberId, g.order, g.id], ["Speaker", "", 5, "speaker-gina-guest"]);
  assert.throws(() => env.ctx.addRecipientAdmin({ meetingId: "2027-09-01", name: "No Mail", email: "nope" }), /email/);
});

await runTest("14. PWA has no feedback-type control and submits kind speech; speaker list shows names only", async () => {
  const html = fs.readFileSync(path.join(ROOT, "pwa/index.html"), "utf8");
  const appCode = fs.readFileSync(path.join(ROOT, "pwa/app.js"), "utf8");
  assert.equal(/id="kind"/.test(html), false, "index.html must not have a feedback type control");
  assert.equal(appCode.includes('$("kind")'), false, "app.js must not read a feedback type control");

  const gas = createGasEnv();
  gas.ctx.setupHub();
  const dash = gas.ctx.createMeetingAdmin({ meetingId: "2027-10-01", date: "2027-10-01", title: "Kinds" });
  const key = dash.selectedMeeting.publicKey;
  gas.ctx.addRecipientAdmin({ meetingId: "2027-10-01", name: "Dana", email: "dana@example.org" });
  const pwa = createPwaEnv(gas, "2027-10-01", key);
  await pwa.ctx.__TM_APP__.start();
  assert.deepEqual(pwa.els.recipient.children.slice(1).map(o => o.textContent), ["Dana"]);
  pwa.els.recipient.value = "speaker-dana";
  pwa.els.top1.value = "Good";
  pwa.els.tip.value = "Slower";
  pwa.els.top2.value = "Clear";
  await pwa.els["feedback-form"].dispatch("submit", { preventDefault() {} });
  assert.equal(Array.from(pwa.idbStores.submissions.values())[0].kind, "speech");
  const rows = gas.sheets.get("Responses").data;
  assert.equal(rows.length, 2);
  assert.equal(rows[1][4], "Speech");
});

console.log(`\nAll ${passed} test groups PASSED.`);
