(function () {
  "use strict";

  const DB_NAME = "toastmasters-feedback-hub";
  const DB_VERSION = 2;
  const BATCH_SIZE = 20;
  const MAX_TEXT_LEN = 1500;
  const MAX_BACKOFF_MS = 30000;
  const FETCH_TIMEOUT_MS = 15000;

  const STRINGS = {
    en: {
      appTitle: "Toastmasters Feedback",
      languageLabel: "Language",
      loadingMeeting: "Loading meeting…",
      recipient: "Who are you giving feedback to?",
      chooseRecipient: "Choose a person…",
      speech: "Speech",
      evaluation: "Evaluation",
      meetingRole: "Meeting Role",
      top1: "TOP 1 — What did they do well?",
      tip: "TIP — What could they improve?",
      top2: "TOP 2 — Another positive observation?",
      privacy: "No login, name, email or phone number is collected. Standard hosting and Google server logs may briefly process connection metadata, and your writing style could identify you.",
      submit: "Submit feedback",
      savedFeedback: "Your submissions",
      sync: "Sync now",
      queueHelp: "Saved on this phone first and uploaded automatically when internet returns.",
      footer: "Please do not include confidential or sensitive personal information.",
      online: "Online",
      offline: "Offline — saved safely on this phone",
      syncing: "Syncing…",
      pending: "pending",
      synced: "synced",
      allSynced: "All synced",
      required: "Please choose a person and fill in at least one field.",
      confirmEmpty: "Some fields are empty. Do you still want to submit?",
      yes: "Yes",
      no: "No",
      ok: "OK",
      popupSent: "Feedback sent",
      popupSaved: "Feedback saved on this phone. It will be sent when you are online.",
      speechFeedback: "Speech Feedback",
      months: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
      tooLong: "Each answer must be at most 1,500 characters.",
      noPeople: "No active recipients are configured for this meeting yet.",
      meetingClosed: "Feedback collection for this meeting is closed.",
      meetingError: "Could not load this meeting. Scan the meeting QR code while online first.",
      configMissing: "App API URL is not configured yet (edit pwa/config.js).",
      offlineCachedNotice: "Offline mode: using cached recipient list from this phone.",
      savedLocal: "Saved on this phone. It will upload automatically when online.",
      savedAndSynced: "Feedback submitted and synced.",
      queueEmpty: "No submissions for this meeting yet.",
      statusPending: "Pending",
      statusSynced: "Synced",
      statusRejected: "Not sent",
      reasonClosed: "Meeting was closed before upload. Your text is kept here.",
      reasonInvalid: "Rejected by server. Your text is kept here.",
      copyText: "Copy text",
      copied: "Copied to clipboard.",
      syncComplete: "Sync complete.",
      syncPartial: "Some items are still waiting to sync. Keep this page or reopen it when online.",
      syncOffline: "You are offline. Saved items will upload automatically when internet returns.",
      syncRejected: "Could not upload (meeting closed or rejected). Your text is kept below.",
      charsLeft: "characters left",
      saveFailed: "Could not save on this phone (storage full or blocked). Your text is still in the box above."
    },
    nl: {
      appTitle: "Toastmasters-feedback",
      languageLabel: "Taal",
      loadingMeeting: "Vergadering laden…",
      recipient: "Aan wie geef je feedback?",
      chooseRecipient: "Kies een persoon…",
      speech: "Speech",
      evaluation: "Evaluatie",
      meetingRole: "Vergaderrol",
      top1: "TOP 1 — Wat ging er goed?",
      tip: "TIP — Wat kan beter?",
      top2: "TOP 2 — Nog een positief punt?",
      privacy: "Geen login, naam, e-mailadres of telefoonnummer wordt gevraagd. Hosting- en Google-serverlogs kunnen tijdelijk verbindingsgegevens verwerken, en je schrijfstijl kan herkenbaar zijn.",
      submit: "Feedback versturen",
      savedFeedback: "Jouw inzendingen",
      sync: "Nu synchroniseren",
      queueHelp: "Eerst lokaal opgeslagen en automatisch geüpload zodra er internet is.",
      footer: "Vermeld geen vertrouwelijke of gevoelige persoonsgegevens.",
      online: "Online",
      offline: "Offline — veilig opgeslagen op deze telefoon",
      syncing: "Synchroniseren…",
      pending: "wachtend",
      synced: "gesynchroniseerd",
      allSynced: "Alles gesynchroniseerd",
      required: "Kies een persoon en vul minstens één veld in.",
      confirmEmpty: "Sommige velden zijn leeg. Wil je de feedback toch versturen?",
      yes: "Ja",
      no: "Nee",
      ok: "OK",
      popupSent: "Feedback verstuurd",
      popupSaved: "Feedback opgeslagen op deze telefoon. Wordt verstuurd zodra je online bent.",
      speechFeedback: "Speech-feedback",
      months: ["jan", "feb", "mrt", "apr", "mei", "jun", "jul", "aug", "sep", "okt", "nov", "dec"],
      tooLong: "Elk veld mag maximaal 1.500 tekens bevatten.",
      noPeople: "Er zijn nog geen actieve ontvangers ingesteld voor deze vergadering.",
      meetingClosed: "Het indienen van feedback voor deze vergadering is gesloten.",
      meetingError: "Vergadering niet kunnen laden. Scan eerst de QR-code met internetverbinding.",
      configMissing: "De API-URL is nog niet ingesteld (bewerk pwa/config.js).",
      offlineCachedNotice: "Offline-modus: de opgeslagen ontvangerslijst wordt gebruikt.",
      savedLocal: "Opgeslagen op deze telefoon. Upload start automatisch zodra er internet is.",
      savedAndSynced: "Feedback verstuurd en gesynchroniseerd.",
      queueEmpty: "Nog geen inzendingen voor deze vergadering.",
      statusPending: "Wachtend",
      statusSynced: "Gesynchroniseerd",
      statusRejected: "Niet verstuurd",
      reasonClosed: "De vergadering was al gesloten. Je tekst blijft hier bewaard.",
      reasonInvalid: "Geweigerd door de server. Je tekst blijft hier bewaard.",
      copyText: "Kopieer tekst",
      copied: "Gekopieerd naar klembord.",
      syncComplete: "Synchronisatie voltooid.",
      syncPartial: "Sommige inzendingen wachten nog op upload. Open deze pagina weer zodra je online bent.",
      syncOffline: "Je bent offline. Opgeslagen inzendingen worden geüpload zodra er weer internet is.",
      syncRejected: "Upload niet gelukt (vergadering gesloten of geweigerd). Je tekst blijft hieronder bewaard.",
      charsLeft: "tekens over",
      saveFailed: "Kon niet opslaan op deze telefoon (opslag vol of geblokkeerd). Je tekst staat nog in het vak hierboven."
    }
  };

  let lang = (function detectLang() {
    try {
      const saved = localStorage.getItem("tm-language");
      if (saved === "en" || saved === "nl") return saved;
    } catch (_e) {}
    return (navigator.language || "").toLowerCase().startsWith("nl") ? "nl" : "en";
  })();

  let db = null;
  let activeMeetingId = "";
  let activePublicKey = "";
  let activeApiId = "";
  let meetingData = null;
  let loadedFromCache = false;
  let meetingHeaderState = { mode: "loading", text: "" };
  let isSyncing = false;
  let syncPromise = null;
  let resyncRequested = false;
  let backoffMs = 2000;
  let retryTimer = null;

  const $ = id => document.getElementById(id);
  const t = key => (STRINGS[lang] || STRINGS.en)[key] || key;

  // A meeting link may name its own backend as a deployment id (?api=<id>), rebuilt into the /exec address.
  // Must change together with EXEC_URL_RE in apps-script/Code.gs (the admin page puts that address's id in the link).
  const API_ID_RE = /^[A-Za-z0-9_-]{20,}$/;
  // Returns the meeting's own backend when its id is valid, else TM_CONFIG.apiUrl, else "" (not configured).
  function getApiUrl(meetingApiId) {
    if (meetingApiId && API_ID_RE.test(meetingApiId)) return "https://script.google.com/macros/s/" + meetingApiId + "/exec";
    const url = String((window.TM_CONFIG && window.TM_CONFIG.apiUrl) || "").trim();
    return (url && !url.startsWith("PASTE_") && /^https?:\/\//i.test(url)) ? url : "";
  }
  function generateUuid() {
    if (typeof crypto !== "undefined" && typeof crypto.randomUUID === "function") {
      return crypto.randomUUID();
    }
    const bytes = new Uint8Array(16);
    if (typeof crypto !== "undefined" && typeof crypto.getRandomValues === "function") {
      crypto.getRandomValues(bytes);
    } else {
      for (let i = 0; i < 16; i++) bytes[i] = Math.floor(Math.random() * 256);
    }
    bytes[6] = (bytes[6] & 0x0f) | 0x40;
    bytes[8] = (bytes[8] & 0x3f) | 0x80;
    const hex = Array.from(bytes, b => b.toString(16).padStart(2, "0")).join("");
    return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
  }

  async function fetchJson(url, options) {
    const controller = typeof AbortController !== "undefined" ? new AbortController() : null;
    const timer = controller ? setTimeout(() => controller.abort(), FETCH_TIMEOUT_MS) : null;
    try {
      const res = await fetch(url, Object.assign({
        credentials: "omit",
        redirect: "follow",
        cache: "no-store",
        signal: controller ? controller.signal : undefined
      }, options || {}));
      if (!res.ok) throw new Error("HTTP_" + res.status);
      return await res.json();
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  function openDb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = event => {
        const d = req.result;
        const tx = req.transaction;
        if (!d.objectStoreNames.contains("submissions")) {
          const s = d.createObjectStore("submissions", { keyPath: "submissionId" });
          s.createIndex("byMeeting", "meetingId", { unique: false });
          s.createIndex("byStatus", "status", { unique: false });
        }
        if (!d.objectStoreNames.contains("configs")) d.createObjectStore("configs", { keyPath: "meetingId" });
        if (!d.objectStoreNames.contains("meta")) d.createObjectStore("meta", { keyPath: "key" });
        if (event.oldVersion === 1 && d.objectStoreNames.contains("pending")) {
          const oldStore = tx.objectStore("pending");
          const newStore = tx.objectStore("submissions");
          oldStore.getAll().onsuccess = e => {
            (e.target.result || []).forEach(item => {
              newStore.put(Object.assign({ status: "pending", retries: 0 }, item));
            });
          };
        }
      };
      req.onsuccess = () => { db = req.result; resolve(db); };
      req.onerror = () => reject(req.error);
    });
  }

  const idbReq = req => new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
  const getStore = (name, mode) => db.transaction(name, mode || "readonly").objectStore(name);
  const putSubmission = item => idbReq(getStore("submissions", "readwrite").put(item));
  const getAllSubmissions = () => idbReq(getStore("submissions").getAll());
  const putConfig = cfg => idbReq(getStore("configs", "readwrite").put(cfg));
  const getConfig = id => idbReq(getStore("configs").get(id));
  const configKey = (meetingId, api) => (api ? meetingId + "::" + api : meetingId);
  const putMeta = (key, value) => idbReq(getStore("meta", "readwrite").put({ key, value }));
  const getMeta = async key => {
    const rec = await idbReq(getStore("meta").get(key));
    return rec ? rec.value : null;
  };

  function renderMeetingHeader() {
    const el = $("meeting-label");
    if (meetingHeaderState.mode === "loaded") el.textContent = meetingHeaderState.text;
    else if (meetingHeaderState.mode === "key") el.textContent = t(meetingHeaderState.text);
    else el.textContent = t("loadingMeeting");

    // Older cached configs have no meetingDate; they keep the default title until refreshed online.
    const date = /^(\d{4})-(\d{2})-(\d{2})$/.exec(meetingHeaderState.date || "");
    const month = date && t("months")[Number(date[2]) - 1];
    if (month) {
      const title = date[3] + " " + month + " " + date[1] + " " + t("speechFeedback");
      $("app-title").textContent = title;
      document.title = title;
    }
  }

  // Resolves with the value of the button pressed; Escape resolves with "".
  function showPopup(textKey, tone, buttonKeys) {
    const dialog = $("popup");
    if (typeof dialog.showModal !== "function") {
      if (buttonKeys.length > 1) return Promise.resolve(window.confirm(t(textKey)) ? buttonKeys[0] : "");
      window.alert(t(textKey));
      return Promise.resolve(buttonKeys[0]);
    }
    $("popup-text").textContent = t(textKey);
    dialog.className = "popup" + (tone === "warning" ? " is-warning" : "");
    dialog.setAttribute("role", tone === "warning" ? "alertdialog" : "dialog");
    const actions = $("popup-actions");
    actions.innerHTML = "";
    buttonKeys.forEach(key => {
      const btn = document.createElement("button");
      btn.value = key;
      btn.className = "secondary";
      btn.textContent = t(key);
      actions.appendChild(btn);
    });
    dialog.returnValue = "";
    return new Promise(resolve => {
      dialog.addEventListener("close", () => resolve(dialog.returnValue), { once: true });
      dialog.showModal();
      actions.firstChild.focus();
    });
  }

  function setNotice(key) {
    const banner = $("meeting-banner");
    banner.dataset.noticeKey = key || "";
    if (!key) { banner.style.display = "none"; banner.textContent = ""; }
    else { banner.textContent = t(key); banner.style.display = "block"; }
  }

  function setFormMessage(key, tone) {
    const el = $("form-message");
    el.dataset.msgKey = key || "";
    el.textContent = key ? t(key) : "";
    el.className = "form-message" + (tone === "error" ? " is-error" : tone === "ok" ? " is-ok" : "");
  }

  function setFormEnabled(enabled) {
    $("feedback-form").querySelectorAll("input,select,textarea,button").forEach(el => { el.disabled = !enabled; });
  }

  function updateConnection() {
    const online = navigator.onLine;
    $("connection-dot").classList.toggle("online", online);
    $("connection-text").textContent = isSyncing ? t("syncing") : (online ? t("online") : t("offline"));
    if ($("sync-button")) $("sync-button").disabled = isSyncing;
  }

  function updateCharHints() {
    ["top1", "tip", "top2"].forEach(id => {
      const len = $(id).value.length;
      $(id + "-hint").textContent = len >= 1200 ? (MAX_TEXT_LEN - len) + " " + t("charsLeft") : "";
    });
  }

  function applyLanguage() {
    document.documentElement.lang = lang;
    $("language").value = lang;
    document.querySelectorAll("[data-i18n]").forEach(el => {
      const key = el.dataset.i18n;
      if (STRINGS[lang][key]) el.textContent = STRINGS[lang][key];
    });
    renderMeetingHeader();
    const noticeKey = $("meeting-banner").dataset.noticeKey;
    if (noticeKey) $("meeting-banner").textContent = t(noticeKey);
    const msgKey = $("form-message").dataset.msgKey;
    if (msgKey) $("form-message").textContent = t(msgKey);
    updateCharHints();
    updateConnection();
    renderQueue();
  }

  function kindLabel(kind) {
    const k = String(kind || "").toLowerCase();
    if (k === "evaluation") return t("evaluation");
    if (k === "meeting role") return t("meetingRole");
    return t("speech");
  }

  async function renderQueue() {
    if (!db) return;
    const all = await getAllSubmissions();
    const relevant = all
      .filter(it => !activeMeetingId || it.meetingId === activeMeetingId || it.status !== "synced")
      .sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));

    const pendingTotal = all.filter(it => it.status === "pending").length;
    const syncedHere = relevant.filter(it => it.status === "synced").length;

    if (pendingTotal > 0) $("queue-count").textContent = pendingTotal + " " + t("pending");
    else if (syncedHere > 0) $("queue-count").textContent = t("allSynced") + " (" + syncedHere + ")";
    else $("queue-count").textContent = "";

    const list = $("queue-list");
    list.innerHTML = "";
    if (!relevant.length) {
      const li = document.createElement("li");
      li.className = "queue-empty";
      li.textContent = t("queueEmpty");
      list.appendChild(li);
      return;
    }

    relevant.forEach(item => {
      const li = document.createElement("li");
      li.className = "queue-item";

      const top = document.createElement("div");
      top.className = "queue-item-top";

      const title = document.createElement("strong");
      title.textContent = (item.recipientName || item.recipientId) + " · " + kindLabel(item.kind);

      const pill = document.createElement("span");
      if (item.status === "synced") { pill.className = "pill pill-synced"; pill.textContent = t("statusSynced"); }
      else if (item.status === "rejected") { pill.className = "pill pill-rejected"; pill.textContent = t("statusRejected"); }
      else { pill.className = "pill pill-pending"; pill.textContent = t("statusPending"); }

      top.appendChild(title);
      top.appendChild(pill);
      li.appendChild(top);

      const meta = document.createElement("div");
      meta.className = "muted";
      const timeRef = item.syncedAt || item.createdAt;
      meta.textContent = timeRef ? new Date(timeRef).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }) : "";
      li.appendChild(meta);

      if (item.status === "rejected") {
        const reason = document.createElement("div");
        reason.className = "muted";
        reason.textContent = item.errorCode === "MEETING_CLOSED" ? t("reasonClosed") : t("reasonInvalid");
        li.appendChild(reason);

        const copyBtn = document.createElement("button");
        copyBtn.type = "button";
        copyBtn.className = "mini-btn";
        copyBtn.textContent = t("copyText");
        copyBtn.addEventListener("click", async () => {
          const dump = `TOP 1:\n${item.top1 || ""}\n\nTIP:\n${item.tip || ""}\n\nTOP 2:\n${item.top2 || ""}`;
          let copied = false;
          if (navigator.clipboard && navigator.clipboard.writeText) {
            try { await navigator.clipboard.writeText(dump); copied = true; } catch (_e) {}
          }
          if (!copied && document.body && document.execCommand) {
            const ta = document.createElement("textarea");
            ta.value = dump; ta.style.position = "fixed"; ta.style.opacity = "0";
            document.body.appendChild(ta); ta.select();
            try { copied = document.execCommand("copy"); } catch (_e) {}
            ta.remove();
          }
          if (copied) copyBtn.textContent = t("copied");
        });
        li.appendChild(copyBtn);
      }
      list.appendChild(li);
    });
  }

  async function resolveMeetingParams() {
    const params = new URLSearchParams(window.location.search);
    const urlMeeting = (params.get("meeting") || "").trim();
    const urlKey = (params.get("key") || "").trim();
    if (urlMeeting && urlKey) {
      const urlApi = (params.get("api") || "").trim();
      const api = API_ID_RE.test(urlApi) ? urlApi : "";
      await putMeta("lastMeeting", { meetingId: urlMeeting, publicKey: urlKey, api });
      await putMeta("api:" + urlMeeting, api);
      return { meetingId: urlMeeting, publicKey: urlKey, api };
    }
    const saved = await getMeta("lastMeeting");
    return (saved && saved.meetingId && saved.publicKey) ? saved : { meetingId: "", publicKey: "", api: "" };
  }

  function populateRecipients(recipients) {
    const select = $("recipient");
    const current = select.value;
    select.innerHTML = "";
    const placeholder = document.createElement("option");
    placeholder.value = "";
    placeholder.dataset.i18n = "chooseRecipient";
    placeholder.textContent = t("chooseRecipient");
    select.appendChild(placeholder);
    recipients.forEach(p => {
      const opt = document.createElement("option");
      opt.value = p.id;
      opt.textContent = p.name;
      select.appendChild(opt);
    });
    if (current) select.value = current;
  }

  async function loadMeeting() {
    const resolved = await resolveMeetingParams();
    activeMeetingId = resolved.meetingId;
    activePublicKey = resolved.publicKey;
    activeApiId = resolved.api || "";
    const apiUrl = getApiUrl(resolved.api);

    if (!activeMeetingId || !activePublicKey) {
      meetingHeaderState = { mode: "key", text: "meetingError" };
      renderMeetingHeader();
      setFormEnabled(false);
      return;
    }
    if (!apiUrl) {
      meetingHeaderState = { mode: "key", text: "configMissing" };
      renderMeetingHeader();
      setFormEnabled(false);
      return;
    }

    loadedFromCache = false;
    try {
      const url = apiUrl +
        "?action=config&meeting=" + encodeURIComponent(activeMeetingId) +
        "&key=" + encodeURIComponent(activePublicKey);
      const data = await fetchJson(url, { method: "GET" });
      if (!data.ok) {
        if (data.code === "MEETING_CLOSED") {
          meetingHeaderState = { mode: "loaded", text: data.meetingLabel || activeMeetingId, date: data.meetingDate };
          renderMeetingHeader();
          setNotice("meetingClosed");
          setFormEnabled(false);
          return;
        }
        throw new Error(data.code || data.error || "CONFIG_ERROR");
      }
      meetingData = data;
      await putConfig({
        meetingId: configKey(activeMeetingId, activeApiId), rawMeetingId: activeMeetingId, api: activeApiId, publicKey: activePublicKey, data, cachedAt: new Date().toISOString()
      });
    } catch (_netErr) {
      const cached = (await getConfig(configKey(activeMeetingId, activeApiId))) || (activeApiId ? await getConfig(activeMeetingId) : null);
      if (!cached || cached.publicKey !== activePublicKey || !cached.data) {
        meetingHeaderState = { mode: "key", text: "meetingError" };
        renderMeetingHeader();
        setFormEnabled(false);
        return;
      }
      meetingData = cached.data;
      loadedFromCache = true;
    }

    meetingHeaderState = { mode: "loaded", text: meetingData.meetingLabel || activeMeetingId, date: meetingData.meetingDate };
    renderMeetingHeader();
    setNotice(loadedFromCache ? "offlineCachedNotice" : "");
    populateRecipients(meetingData.recipients || []);
    if (!meetingData.recipients || !meetingData.recipients.length) {
      setNotice("noPeople");
      setFormEnabled(false);
    } else {
      setFormEnabled(true);
    }
  }

  function scheduleRetry() {
    if (retryTimer) clearTimeout(retryTimer);
    if (!navigator.onLine) return;
    const jitter = Math.floor(Math.random() * 600);
    retryTimer = setTimeout(() => { retryTimer = null; syncPending(); }, backoffMs + jitter);
    backoffMs = Math.min(MAX_BACKOFF_MS, backoffMs * 2);
  }

  async function markSynced(item) {
    await putSubmission({
      submissionId: item.submissionId,
      meetingId: item.meetingId,
      publicKey: item.publicKey,
      recipientId: item.recipientId,
      recipientName: item.recipientName,
      kind: item.kind,
      status: "synced",
      createdAt: item.createdAt,
      syncedAt: new Date().toISOString()
    });
  }

  async function markRejected(item, errorCode) {
    await putSubmission(Object.assign({}, item, { status: "rejected", errorCode: errorCode || "REJECTED" }));
  }

  async function verifyBatchViaGet(apiUrl, meetingId, publicKey, batch) {
    try {
      const ids = batch.map(it => it.submissionId).join(",");
      const url = apiUrl +
        "?action=checkBatch&meeting=" + encodeURIComponent(meetingId) +
        "&key=" + encodeURIComponent(publicKey) +
        "&ids=" + encodeURIComponent(ids);
      const data = await fetchJson(url, { method: "GET" });
      if (!data || !data.ok || !data.received) return { confirmedCount: 0, allConfirmed: false };
      let confirmedCount = 0;
      for (const item of batch) {
        if (data.received[item.submissionId]) {
          await markSynced(item);
          confirmedCount++;
        }
      }
      return { confirmedCount, allConfirmed: confirmedCount === batch.length };
    } catch (_e) {
      return { confirmedCount: 0, allConfirmed: false };
    }
  }

  async function runSyncPass() {
    isSyncing = true;
    resyncRequested = false;
    if (retryTimer) { clearTimeout(retryTimer); retryTimer = null; }
    updateConnection();

    let syncedCount = 0, rejectedCount = 0, hadTransientFailure = false;
    let activeMeetingClosed = false;

    try {
      const all = await getAllSubmissions();
      const pending = all
        .filter(it => it.status === "pending")
        .sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)));

      const groups = new Map();
      for (const it of pending) {
        const api = typeof it.api === "string" ? it.api : ((await getMeta("api:" + it.meetingId)) || "");
        const gKey = it.meetingId + "::" + it.publicKey + "::" + api;
        if (!groups.has(gKey)) groups.set(gKey, { meetingId: it.meetingId, publicKey: it.publicKey, api, items: [] });
        groups.get(gKey).items.push(it);
      }

      for (const group of groups.values()) {
        const { meetingId, publicKey, api, items: groupItems } = group;
        const apiUrl = getApiUrl(api);
        if (!apiUrl) { hadTransientFailure = true; continue; }

        for (let i = 0; i < groupItems.length; i += BATCH_SIZE) {
          const chunk = groupItems.slice(i, i + BATCH_SIZE);
          const payload = {
            action: "submitBatch",
            meetingId,
            publicKey,
            items: chunk.map(it => ({
              submissionId: it.submissionId,
              recipientId: it.recipientId,
              kind: it.kind,
              top1: it.top1,
              tip: it.tip,
              top2: it.top2,
              language: it.language,
              createdAt: it.createdAt
            }))
          };

          try {
            const data = await fetchJson(apiUrl, {
              method: "POST",
              headers: { "Content-Type": "text/plain;charset=utf-8" },
              body: JSON.stringify(payload)
            });

            if (!data.ok) {
              if (data.code === "MEETING_CLOSED" || data.code === "INVALID_MEETING") {
                for (const item of chunk) { await markRejected(item, data.code); rejectedCount++; }
                if (data.code === "MEETING_CLOSED" && meetingId === activeMeetingId && api === activeApiId) activeMeetingClosed = true;
              } else {
                hadTransientFailure = true;
              }
              continue;
            }

            const resultMap = {};
            (data.results || []).forEach(r => { resultMap[r.submissionId] = r; });

            for (const item of chunk) {
              const r = resultMap[item.submissionId];
              if (r && (r.status === "SAVED" || r.status === "DUPLICATE")) {
                await markSynced(item); syncedCount++;
              } else if (r && r.status === "REJECTED") {
                await markRejected(item, r.code || "REJECTED"); rejectedCount++;
              } else {
                hadTransientFailure = true;
              }
            }
          } catch (_postErr) {
            const check = await verifyBatchViaGet(apiUrl, meetingId, publicKey, chunk);
            syncedCount += check.confirmedCount;
            if (!check.allConfirmed) hadTransientFailure = true;
          }
        }
      }
      if (!hadTransientFailure) backoffMs = 2000;
    } finally {
      isSyncing = false;
      updateConnection();
      await renderQueue();
    }

    if (activeMeetingClosed) {
      setNotice("meetingClosed");
      setFormEnabled(false);
    }

    const after = (await getAllSubmissions()).filter(it => it.status === "pending").length;
    if (resyncRequested && navigator.onLine) {
      resyncRequested = false;
      const next = await runSyncPass();
      return {
        offline: false,
        synced: syncedCount + next.synced,
        rejected: rejectedCount + next.rejected,
        remaining: next.remaining
      };
    }
    if (after > 0 && navigator.onLine) scheduleRetry();
    return { offline: false, synced: syncedCount, rejected: rejectedCount, remaining: after };
  }

  async function syncPending() {
    if (!db) {
      updateConnection();
      return { offline: !navigator.onLine, synced: 0, rejected: 0, remaining: 0 };
    }
    if (!navigator.onLine) {
      updateConnection();
      const rem = (await getAllSubmissions()).filter(it => it.status === "pending").length;
      return { offline: true, synced: 0, rejected: 0, remaining: rem };
    }
    if (isSyncing && syncPromise) {
      resyncRequested = true;
      return await syncPromise;
    }
    syncPromise = runSyncPass();
    try { return await syncPromise; }
    finally { syncPromise = null; }
  }

  function bindEvents() {
    $("language").addEventListener("change", e => {
      lang = e.target.value;
      try { localStorage.setItem("tm-language", lang); } catch (_err) {}
      applyLanguage();
    });
    const textFields = ["top1", "tip", "top2"];
    textFields.forEach((id, index) => {
      const jumpToNext = () => {
        if (index < textFields.length - 1) $(textFields[index + 1]).focus();
      };
      $(id).addEventListener("input", e => {
        // Fallback for keyboards whose beforeinput cannot be cancelled: strip the newline they inserted.
        const field = e.target;
        if (field.value.includes("\n")) {
          // A pasted or dropped multi-line text keeps its words: newlines become spaces and focus stays put.
          const pasted = e.inputType === "insertFromPaste" || e.inputType === "insertFromDrop";
          const caret = field.selectionStart;
          const removedBeforeCaret = (field.value.slice(0, caret).match(/\n/g) || []).length;
          field.value = field.value.replace(/\r?\n/g, pasted ? " " : "");
          const newCaret = pasted ? caret : caret - removedBeforeCaret;
          field.setSelectionRange(newCaret, newCaret);
          if (!pasted) jumpToNext();
        }
        updateCharHints();
      });
      // Enter moves to the next box (does nothing in the last one); newlines are never kept, Shift+Enter included.
      $(id).addEventListener("keydown", e => {
        if (e.key !== "Enter" || e.isComposing) return;
        e.preventDefault();
        jumpToNext();
      });
      // Android keyboards (Gboard) send Enter as key "Unidentified" or during composition, so keydown misses it.
      $(id).addEventListener("beforeinput", e => {
        if (e.inputType !== "insertLineBreak" && e.inputType !== "insertParagraph") return;
        e.preventDefault();
        jumpToNext();
      });
    });

    $("feedback-form").addEventListener("submit", async e => {
      e.preventDefault();
      if (!meetingData || !meetingData.recipients) return;

      const recipient = meetingData.recipients.find(p => p.id === $("recipient").value);
      const top1 = $("top1").value.trim();
      const tip = $("tip").value.trim();
      const top2 = $("top2").value.trim();

      if (!recipient || (!top1 && !tip && !top2)) { setFormMessage("required", "error"); return; }
      if (top1.length > MAX_TEXT_LEN || tip.length > MAX_TEXT_LEN || top2.length > MAX_TEXT_LEN) {
        setFormMessage("tooLong", "error"); return;
      }
      if (!top1 || !tip || !top2) {
        if (await showPopup("confirmEmpty", "warning", ["yes", "no"]) !== "yes") {
          $(textFields.find(id => !$(id).value.trim())).focus();
          return;
        }
      }

      const btn = $("submit-button");
      btn.disabled = true;
      let popupKey = "";
      try {
        const item = {
          submissionId: generateUuid(),
          meetingId: activeMeetingId,
          publicKey: activePublicKey,
          api: activeApiId,
          recipientId: recipient.id,
          recipientName: recipient.name,
          kind: "speech",
          top1, tip, top2,
          language: lang,
          status: "pending",
          createdAt: new Date().toISOString()
        };
        await putSubmission(item);
        $("feedback-form").reset();
        updateCharHints();
        setFormMessage("savedLocal", "ok");
        popupKey = "popupSaved";
        await renderQueue();

        if (navigator.onLine) {
          const outcome = await syncPending();
          if (outcome.rejected > 0) { setFormMessage("syncRejected", "error"); popupKey = ""; }
          else if (!outcome.offline && outcome.remaining === 0) { setFormMessage("savedAndSynced", "ok"); popupKey = "popupSent"; }
        }
      } catch (_saveErr) {
        setFormMessage("saveFailed", "error");
        popupKey = "";
      } finally {
        if ($("meeting-banner").dataset.noticeKey !== "meetingClosed") {
          btn.disabled = false;
        }
      }
      if (popupKey) await showPopup(popupKey, "ok", ["ok"]);
    });

    $("sync-button").addEventListener("click", async () => {
      backoffMs = 2000;
      setFormMessage("syncing", "");
      const outcome = await syncPending();
      if (outcome.offline) setFormMessage("syncOffline", "");
      else if (outcome.rejected > 0) setFormMessage("syncRejected", "error");
      else if (outcome.remaining === 0) setFormMessage("syncComplete", "ok");
      else setFormMessage("syncPartial", "");
    });

    window.addEventListener("online", () => {
      backoffMs = 2000;
      updateConnection();
      if (!meetingData || loadedFromCache) loadMeeting().catch(() => {});
      syncPending();
    });
    window.addEventListener("offline", updateConnection);
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible" && navigator.onLine) { backoffMs = 2000; syncPending(); }
    });
  }

  async function start() {
    bindEvents();
    applyLanguage();
    await openDb();
    await loadMeeting();
    updateConnection();
    await renderQueue();
    if ("serviceWorker" in navigator) navigator.serviceWorker.register("./sw.js").catch(() => {});
    if (navigator.onLine) syncPending();
  }

  if (typeof globalThis !== "undefined") {
    globalThis.__TM_APP__ = { STRINGS, generateUuid, start, loadMeeting, syncPending, renderQueue, applyLanguage };
  }
  if (typeof window !== "undefined" && !window.__TM_TEST_NO_AUTOSTART__) {
    start().catch(err => {
      meetingHeaderState = { mode: "key", text: "meetingError" };
      renderMeetingHeader();
      console.error(err);
    });
  }
})();
