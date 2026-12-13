/**
 * Install wizard (menu: Feedback Hub > Install wizard). Runs only inside the Sheet, only for its owner.
 * Every function without a trailing underscore can be called by google.script.run, so each one starts
 * with wizardGuard_(), which needs the Sheet UI and the Sheet owner. No token is ever stored in a cell.
 */

const WIZARD_API = "https://script.googleapis.com/v1/projects/";
const WIZARD_CLEAR_TABS = [TAB.MEETINGS, TAB.RECIPIENTS, TAB.RESPONSES, TAB.LOG, MEMBERS_TAB];
// Needed by this wizard only; the committee phone page deployment is made without them.
const WIZARD_SCOPES = [
  "https://www.googleapis.com/auth/script.external_request",
  "https://www.googleapis.com/auth/script.projects",
  "https://www.googleapis.com/auth/script.deployments"
];
const WIZARD_PROPS = { PUBLIC_ID: "WIZARD_PUBLIC_DEPLOYMENT_ID", ADMIN_ID: "WIZARD_ADMIN_DEPLOYMENT_ID", ADMIN_URL: "WIZARD_ADMIN_URL", GITHUB_TOKEN: "WIZARD_GITHUB_TOKEN" };
const WIZARD_SOURCE_REPO = "Micho77/toastmasters-feedback-hub";

function openInstallWizard() {
  const ui = SpreadsheetApp.getUi();
  try {
    wizardGuard_();
  } catch (err) {
    ui.alert(String(err.message || err));
    return;
  }
  PropertiesService.getScriptProperties().deleteProperty(WIZARD_PROPS.GITHUB_TOKEN);
  ui.showModalDialog(
    HtmlService.createTemplateFromFile("WizardDialog").evaluate().setWidth(520).setHeight(640),
    "Install wizard"
  );
}

// Sheet owner only; on a shared drive (no owner) any editor. Not the committee allowlist: a copied Sheet
// may still list the old club's emails, which would lock the new installer out before step 1 resets them.
function wizardGuard_() {
  SpreadsheetApp.getUi(); // throws outside the Sheet, so the phone admin page can never run a wizard step
  const email = String(Session.getActiveUser().getEmail() || "").trim().toLowerCase();
  const ss = SpreadsheetApp.getActive();
  const owner = ss.getOwner();
  const ok = owner
    ? String(owner.getEmail() || "").trim().toLowerCase() === email
    : ss.getEditors().some(u => String(u.getEmail() || "").trim().toLowerCase() === email);
  if (!email || !ok) {
    throw new Error("The install wizard is only for the owner of this spreadsheet.");
  }
}

// Calls the Apps Script API as the signed-in owner. Returns the parsed JSON body or throws a readable error.
// err.apiOff is true when Google says the "Google Apps Script API" user setting is still off.
function wizardApi_(method, path, body) {
  const res = UrlFetchApp.fetch(WIZARD_API + ScriptApp.getScriptId() + path, {
    method: method,
    contentType: "application/json",
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    payload: body ? JSON.stringify(body) : undefined,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  let json = {};
  try { json = JSON.parse(res.getContentText() || "{}"); } catch (_e) {}
  if (code >= 200 && code < 300) return json;
  const msg = String((json.error && json.error.message) || "");
  let text = "Google answered " + code + ": " + msg;
  if (code === 429 || code >= 500) text = "Google is busy, press Try again.";
  else if (/insufficient authentication scopes|insufficient scopes/i.test(msg)) {
    text = "Close this window, reopen the Sheet and allow the new permissions, then run the wizard again.";
  }
  const err = new Error(text);
  err.apiOff = code === 403 && /usersettings|has not enabled the Apps Script API|API has not been used/i.test(msg);
  throw err;
}

function wizardStatus() {
  wizardGuard_();
  const ss = SpreadsheetApp.getActive();
  const settings = getAllSettings_();
  const counts = {};
  WIZARD_CLEAR_TABS.forEach(name => {
    const sh = ss.getSheetByName(name);
    counts[name] = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
  });
  // Settings changed from their defaults (old club's emails, addresses ...) count as data to clear too.
  counts[TAB.SETTINGS] = DEFAULT_SETTINGS.filter(([k, v]) => String(settings[k]) !== v).length;
  return {
    tabsReady: hasRequiredTabs_(),
    counts: counts,
    apiOn: null,
    publicUrl: settings["Public Backend URL"],
    adminUrl: PropertiesService.getScriptProperties().getProperty(WIZARD_PROPS.ADMIN_URL) || "",
    pwaUrl: settings["PWA Base URL"]
  };
}

// Step 1. The yes/no is a Sheet alert (not a browser confirm) so it names the counts and cannot be skipped.
function wizardClearData() {
  wizardGuard_();
  const status = wizardStatus();
  const lines = Object.keys(status.counts).filter(k => status.counts[k] > 0).map(k => k + ": " + status.counts[k]);
  if (!lines.length) {
    ensureHubTabs_();
    return { cleared: false, nothing: true };
  }
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert(
    "Clear old data",
    "This empties Meetings, Recipients, Responses, Delivery Log and Members, and sets Settings back to defaults:\n\n" +
      lines.join("\n") + "\n\nOther tabs are not touched. This cannot be undone.",
    ui.ButtonSet.OK_CANCEL
  );
  if (answer !== ui.Button.OK) return { cleared: false, cancelled: true };
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(LOCK_TIMEOUT_MS);
  } catch (_e) {
    throw new Error("Someone else is saving, try again in a minute.");
  }
  try {
    ensureHubTabs_();
    const ss = SpreadsheetApp.getActive();
    WIZARD_CLEAR_TABS.forEach(name => {
      const sh = ss.getSheetByName(name);
      const last = sh ? sh.getLastRow() : 0;
      if (last < 2) return;
      // Sheets refuses to delete every non-frozen row, so a tab filled to its last row is cleared instead.
      if (last === sh.getMaxRows()) sh.getRange(2, 1, last - 1, sh.getLastColumn()).clearContent();
      else sh.deleteRows(2, last - 1);
    });
    DEFAULT_SETTINGS.forEach(([k, v]) => setSetting_(k, v));
    const props = PropertiesService.getScriptProperties();
    props.getKeys().filter(k => k.indexOf("WIZARD_") === 0).forEach(k => props.deleteProperty(k));
  } finally {
    lock.releaseLock();
  }
  return { cleared: true };
}

// Step 2. Google has no call to switch the setting on, so the dialog shows the link and asks the user to do it.
function wizardCheckApi() {
  wizardGuard_();
  try {
    wizardApi_("get", "");
    return { on: true };
  } catch (err) {
    if (err.apiOff) return { on: false };
    throw err;
  }
}

// Step 3. Makes (or updates) the public and the committee deployment and fills Settings > Public Backend URL.
function wizardDeploy() {
  wizardGuard_();
  try {
    const files = wizardApi_("get", "/content").files.map(f => ({ name: f.name, type: f.type, source: f.source }));
    const mi = files.findIndex(f => f.name === "appsscript" && f.type === "JSON");
    if (mi < 0) throw new Error("The project has no appsscript manifest.");
    const pub = JSON.parse(files[mi].source);
    const putManifest = m => wizardApi_("put", "/content", {
      files: files.map((f, i) => i === mi ? { name: f.name, type: f.type, source: JSON.stringify(m, null, 2) } : f)
    });

    // A failed restore on an earlier run can leave the committee manifest in place: put the public form back first.
    const scopes = pub.oauthScopes || [];
    const missing = WIZARD_SCOPES.filter(s => scopes.indexOf(s) === -1);
    if ((pub.webapp && pub.webapp.executeAs === "USER_ACCESSING") || missing.length) {
      pub.webapp = { executeAs: "USER_DEPLOYING", access: "ANYONE_ANONYMOUS" };
      pub.oauthScopes = scopes.concat(missing);
      putManifest(pub);
    }
    const publicVersion = wizardApi_("post", "/versions", { description: "wizard public " + APP_VERSION }).versionNumber;

    // Committee version: same project, other manifest, without the wizard scopes (no new consent for phone users).
    const admin = JSON.parse(JSON.stringify(pub));
    admin.webapp = { executeAs: "USER_ACCESSING", access: "ANYONE" };
    admin.oauthScopes = pub.oauthScopes.filter(s => WIZARD_SCOPES.indexOf(s) === -1);
    let adminVersion;
    let adminErr = null;
    try {
      putManifest(admin);
      adminVersion = wizardApi_("post", "/versions", { description: "wizard admin" }).versionNumber;
    } catch (err) {
      adminErr = err;
    }
    let restored = false;
    for (let attempt = 1; attempt <= 3 && !restored; attempt++) {
      try {
        putManifest(pub);
        restored = true;
      } catch (_e) {
        if (attempt < 3) Utilities.sleep(attempt * 2000);
      }
    }
    if (!restored) {
      throw new Error("The public manifest could not be put back. Fix it by hand: open Extensions > Apps Script, open appsscript.json, paste back the public manifest (with the wizard scopes), save, then run wizard step 3 again.");
    }
    if (adminErr) throw adminErr;

    const props = PropertiesService.getScriptProperties();
    const live = (wizardApi_("get", "/deployments").deployments || []).map(d => d.deploymentId);
    const make = (propKey, versionNumber, description) => {
      const config = { versionNumber: versionNumber, manifestFileName: "appsscript", description: description };
      const id = props.getProperty(propKey);
      const dep = id && live.indexOf(id) !== -1
        ? wizardApi_("put", "/deployments/" + id, { deploymentConfig: config })
        : wizardApi_("post", "/deployments", config);
      props.setProperty(propKey, dep.deploymentId);
      return dep;
    };
    const publicDep = make(WIZARD_PROPS.PUBLIC_ID, publicVersion, "Feedback Hub public");
    const adminDep = make(WIZARD_PROPS.ADMIN_ID, adminVersion, "Feedback Hub committee admin");

    // Built from the id, not taken from the response: Workspace accounts get /a/macros/<domain>/ addresses.
    const publicUrl = "https://script.google.com/macros/s/" + publicDep.deploymentId + "/exec";
    if (!EXEC_URL_RE.test(publicUrl)) throw new Error("Google returned an unexpected deployment id.");
    const entry = (adminDep.entryPoints || []).filter(e => e.entryPointType === "WEB_APP")[0];
    if (!entry || !entry.webApp || !entry.webApp.url) throw new Error("Google returned no web address for the committee deployment.");
    const adminUrl = entry.webApp.url + "?view=admin";
    props.setProperty(WIZARD_PROPS.ADMIN_URL, adminUrl);

    wizardSetSetting_("Public Backend URL", publicUrl);
    return { publicUrl: publicUrl, adminUrl: adminUrl };
  } catch (err) {
    if (err.apiOff) return { apiOff: true };
    throw err;
  }
}

// One Settings write under the script lock (the committee-only saveSettingsAdmin is not usable here, see wizardGuard_).
function wizardSetSetting_(key, value) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(LOCK_TIMEOUT_MS);
  } catch (_e) {
    throw new Error("Someone else is saving, try again in a minute.");
  }
  try {
    setSetting_(key, value);
  } finally {
    lock.releaseLock();
  }
}

// Same rule as saveSettingsAdmin: https only; a trailing slash so the app address joins cleanly.
function wizardCleanPwaUrl_(raw) {
  const u = String(raw == null ? "" : raw).trim();
  if (!/^https:\/\/[^\s]+$/i.test(u)) throw new Error("The member app address must start with https://");
  return u.slice(-1) === "/" ? u : u + "/";
}

// Calls GitHub with the stored key. Throws only the status and GitHub's own message, never headers or the key.
// Statuses in `allow` are returned to the caller instead of thrown.
function wizardGithub_(method, path, body, allow) {
  const token = PropertiesService.getScriptProperties().getProperty(WIZARD_PROPS.GITHUB_TOKEN);
  if (!token) throw new Error("Paste your GitHub key first.");
  const res = UrlFetchApp.fetch("https://api.github.com" + path, {
    method: method,
    contentType: "application/json",
    headers: { Authorization: "Bearer " + token, Accept: "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28" },
    payload: body ? JSON.stringify(body) : undefined,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  let json = {};
  try { json = JSON.parse(res.getContentText() || "{}"); } catch (_e) {}
  if ((code >= 200 && code < 300) || (allow || []).indexOf(code) !== -1) return { code: code, json: json };
  const headers = res.getHeaders();
  const limitKey = Object.keys(headers).filter(k => k.toLowerCase() === "x-ratelimit-remaining")[0];
  const msg = String(json.message || "");
  if (code === 401) throw new Error("GitHub did not accept this key.");
  if (code === 403 && limitKey && String(headers[limitKey]) === "0") throw new Error("GitHub limit reached, try again in an hour.");
  if (code === 403) {
    throw new Error("GitHub says this key lacks a permission (" + msg + "). It needs Administration: read and write, Pages: read and write, Contents: read only.");
  }
  if (code === 404) throw new Error("The source app could not be found on GitHub (" + msg + ").");
  throw new Error("GitHub answered " + code + ": " + msg);
}

// Step 4. The key lives in Script Properties only until publish succeeds or the dialog forgets it; never in a cell.
function wizardSaveGithubToken(token) {
  wizardGuard_();
  const key = String(token == null ? "" : token).trim();
  if (!key || /\s/.test(key)) throw new Error("Paste the GitHub key without spaces.");
  const props = PropertiesService.getScriptProperties();
  props.setProperty(WIZARD_PROPS.GITHUB_TOKEN, key);
  try {
    return { login: String(wizardGithub_("get", "/user").json.login || "") };
  } catch (err) {
    props.deleteProperty(WIZARD_PROPS.GITHUB_TOKEN);
    throw err;
  }
}

function wizardForgetGithubToken() {
  wizardGuard_();
  PropertiesService.getScriptProperties().deleteProperty(WIZARD_PROPS.GITHUB_TOKEN);
  return { ok: true };
}

// Step 4. Copies the app repo (with its gh-pages branch), turns on Pages, fills Settings > PWA Base URL.
function wizardGithubPublish() {
  wizardGuard_();
  const fork = wizardGithub_("post", "/repos/" + WIZARD_SOURCE_REPO + "/forks", { default_branch_only: false }, [422]);
  if (fork.code === 422) {
    throw new Error("You already have a repository named toastmasters-feedback-hub that is not a copy. Rename it and try again.");
  }
  const repo = String(fork.json.full_name || "");
  if (!/^[\w.-]+\/[\w.-]+$/.test(repo)) throw new Error("GitHub returned an unexpected repository name.");
  // The fork is copied in the background; the gh-pages branch shows up a few seconds later.
  let ready = false;
  for (let i = 0; i < 10 && !ready; i++) {
    ready = wizardGithub_("get", "/repos/" + repo + "/branches/gh-pages", null, [404]).code === 200;
    if (!ready) Utilities.sleep(3000);
  }
  if (!ready) throw new Error("GitHub is still copying the app. Press Try again in a minute.");
  wizardGithub_("post", "/repos/" + repo + "/pages", { source: { branch: "gh-pages", path: "/" } }, [409]); // 409 = already on
  const pages = wizardGithub_("get", "/repos/" + repo + "/pages").json;
  const pwaUrl = wizardCleanPwaUrl_(pages.html_url);
  wizardSetSetting_("PWA Base URL", pwaUrl);
  PropertiesService.getScriptProperties().deleteProperty(WIZARD_PROPS.GITHUB_TOKEN);
  return { pwaUrl: pwaUrl, repo: repo };
}

// Step 4, "Skip": the club hosts the member app itself and pastes its address.
function wizardSavePwaUrl(url) {
  wizardGuard_();
  const pwaUrl = wizardCleanPwaUrl_(url);
  wizardSetSetting_("PWA Base URL", pwaUrl);
  PropertiesService.getScriptProperties().deleteProperty(WIZARD_PROPS.GITHUB_TOKEN);
  return { pwaUrl: pwaUrl };
}
