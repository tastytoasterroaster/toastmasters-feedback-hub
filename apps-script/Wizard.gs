/**
 * Install wizard (menu: Feedback Hub > Install wizard). Runs only inside the Sheet, only for its owner.
 * Every function without a trailing underscore can be called by google.script.run, so each one starts
 * with wizardGuard_(), which needs the Sheet UI and the Sheet owner. No token is ever stored in a cell.
 */

const WIZARD_CLEAR_TABS = [TAB.MEETINGS, TAB.RECIPIENTS, TAB.RESPONSES, TAB.LOG, MEMBERS_TAB];
const WIZARD_PROPS = { ADMIN_URL: "WIZARD_ADMIN_URL", PUBLIC_URL: "WIZARD_PUBLIC_URL", PWA_URL: "WIZARD_PWA_URL", GITHUB_TOKEN: "WIZARD_GITHUB_TOKEN" };
const WIZARD_SOURCE_REPO = "tastytoasterroaster/toastmasters-feedback-hub";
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

function wizardStatus() {
  wizardGuard_();
  const ss = SpreadsheetApp.getActive();
  const settings = getAllSettings_();
  const props = PropertiesService.getScriptProperties();
  // A Public Backend URL or PWA Base URL saved by this wizard is not old data; one that came with a copied Sheet is.
  const publicSaved = !!settings["Public Backend URL"] && settings["Public Backend URL"] === props.getProperty(WIZARD_PROPS.PUBLIC_URL);
  const pwaSaved = !!settings["PWA Base URL"] && settings["PWA Base URL"] === props.getProperty(WIZARD_PROPS.PWA_URL);
  const counts = {};
  WIZARD_CLEAR_TABS.forEach(name => {
    const sh = ss.getSheetByName(name);
    counts[name] = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
  });
  // Settings changed from their defaults (old club's emails, addresses ...) count as data to clear too.
  counts[TAB.SETTINGS] = DEFAULT_SETTINGS.filter(([k, v]) => String(settings[k]) !== v && !(k === "Public Backend URL" && publicSaved) && !(k === "PWA Base URL" && pwaSaved)).length;
  return {
    tabsReady: hasRequiredTabs_(),
    counts: counts,
    publicUrl: settings["Public Backend URL"],
    publicSaved: publicSaved,
    scriptId: ScriptApp.getScriptId(),
    adminUrl: props.getProperty(WIZARD_PROPS.ADMIN_URL) || "",
    pwaUrl: settings["PWA Base URL"],
    pwaSaved: pwaSaved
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
  flushAndRelease_(lock, () => {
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
  });
  return { cleared: true };
}

// Steps 2 and 3. The owner makes the web app deployment by hand (Deploy > New deployment) and pastes its address.
// kind "public" (Execute as me, Anyone) fills Settings > Public Backend URL; kind "admin" (Execute as the user,
// Anyone with Google account) is kept in a script property and opened with ?view=admin. The two must differ.
function wizardSaveUrl(kind, raw) {
  wizardGuard_();
  if (kind !== "public" && kind !== "admin") throw new Error("Unknown address type.");
  // Accept a Workspace /a/macros/<domain>/ address and a trailing slash, query or fragment; keep only the plain /exec address.
  const normalizeExec = u => String(u == null ? "" : u).trim().replace(/[?#].*$/, "").replace(/\/a\/macros\/[^/]+\/s\//, "/macros/s/").replace(/\/$/, "");
  const url = normalizeExec(raw);
  if (!EXEC_URL_RE.test(url)) {
    throw new Error("That is not a web app address. It must look like https://script.google.com/macros/s/.../exec and end with /exec (not /dev).");
  }
  const idOf = u => normalizeExec(u).split("/s/")[1];
  const props = PropertiesService.getScriptProperties();
  const other = kind === "public" ? props.getProperty(WIZARD_PROPS.ADMIN_URL) : getAllSettings_()["Public Backend URL"];
  if (idOf(other) === idOf(url)) {
    throw new Error("The member address and the committee address must be two different deployments. Make a New deployment for each.");
  }
  if (kind === "public") {
    wizardSetSetting_("Public Backend URL", url);
    props.setProperty(WIZARD_PROPS.PUBLIC_URL, url);
    return { url: url };
  }
  props.setProperty(WIZARD_PROPS.ADMIN_URL, url + "?view=admin");
  return { url: url + "?view=admin" };
}

// One Settings write under the script lock (the committee-only saveSettingsAdmin is not usable here, see wizardGuard_).
function wizardSetSetting_(key, value) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(LOCK_TIMEOUT_MS);
  } catch (_e) {
    throw new Error("Someone else is saving, try again in a minute.");
  }
  flushAndRelease_(lock, () => {
    setSetting_(key, value);
  });
}

// Same rule as saveSettingsAdmin: https only; a trailing slash so the app address joins cleanly.
function wizardCleanPwaUrl_(raw) {
  const u = String(raw == null ? "" : raw).trim();
  if (!/^https:\/\/[^\s]+$/i.test(u)) throw new Error("The member app address must start with https://");
  return (u.endsWith("/") || u.endsWith(".html")) ? u : u + "/";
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
  PropertiesService.getScriptProperties().setProperty(WIZARD_PROPS.PWA_URL, pwaUrl);
  PropertiesService.getScriptProperties().deleteProperty(WIZARD_PROPS.GITHUB_TOKEN);
  return { pwaUrl: pwaUrl, repo: repo };
}

// Step 4, without a GitHub copy: saves the shared member app address (the default) or the pasted address of an app the club hosts itself.
function wizardSavePwaUrl(url) {
  wizardGuard_();
  const pwaUrl = wizardCleanPwaUrl_(url);
  wizardSetSetting_("PWA Base URL", pwaUrl);
  PropertiesService.getScriptProperties().setProperty(WIZARD_PROPS.PWA_URL, pwaUrl);
  PropertiesService.getScriptProperties().deleteProperty(WIZARD_PROPS.GITHUB_TOKEN);
  return { pwaUrl: pwaUrl };
}
