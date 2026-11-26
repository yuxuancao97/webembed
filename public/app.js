/* WebEmbed: on-slide logic for the PowerPoint content add-in (loaded by embed.html).
 *
 * Each inserted add-in is its own instance with its own settings, so one deck
 * can hold many embeds. What gets stored (in the .pptx) is described in
 * core.js (upgrade). Outside PowerPoint (plain browser preview) the same code
 * runs against localStorage, so the UI can be developed without Office.
 */
import {
  MAX_INLINE_BYTES, DEFAULT_WIDTH, upgrade, layout, resolveUrl, hostOf, knownRefusal, storedBytes, formatBytes,
} from "./core.js";

const KEY = "webembed";

const SAMPLES = [
  { file: "samples/orbit.html", title: "Orbit", note: "Particles on a loop" },
  { file: "samples/kinetic.html", title: "Kinetic type", note: "Words that cycle in and out" },
  { file: "samples/bars.html", title: "Bar chart build", note: "A chart that builds itself" },
];

const URL_HINT = "Any https page. YouTube, Vimeo, Loom, Figma, Google Slides and Spotify links play in their own players.";

const ICONS = {
  url: '<svg viewBox="0 0 16 16"><circle cx="8" cy="8" r="5.5"/><path d="M2.5 8h11M8 2.5c1.6 1.5 2.4 3.3 2.4 5.5S9.6 12 8 13.5C6.4 12 5.6 10.2 5.6 8S6.4 4 8 2.5z"/></svg>',
  html: '<svg viewBox="0 0 16 16"><path d="M5.5 4.5 2 8l3.5 3.5M10.5 4.5 14 8l-3.5 3.5"/></svg>',
};

const $ = (sel) => document.querySelector(sel);
const stage = $("#stage");
const config = $("#config");
const bar = $("#bar");
const barLabel = $("#bar-label");
const urlInput = $("#url-input");
const urlKind = $("#url-kind");
const urlStatus = $("#url-status");
const htmlInput = $("#html-input");
const htmlSize = $("#html-size");
const widthSel = $("#page-width");
const applyBtn = $("#btn-apply");
const errorEl = $("#error");
const log = window.__wlog || (() => {});

let inOffice = false;
let state = null;
let activeTab = "url";
let htmlName = ""; // label for the HTML being edited: the file's or sample's name

/* ---------------- storage ---------------- */

const store = {
  load() {
    let raw = null;
    if (inOffice) raw = Office.context.document.settings.get(KEY);
    else try { raw = JSON.parse(localStorage.getItem(KEY)); } catch { /* preview only */ }
    return upgrade(raw, innerWidth);
  },
  save(value) {
    if (!inOffice) {
      try {
        value ? localStorage.setItem(KEY, JSON.stringify(value)) : localStorage.removeItem(KEY);
      } catch { /* preview only; ignore */ }
      return Promise.resolve();
    }
    return new Promise((resolve, reject) => {
      const s = Office.context.document.settings;
      value ? s.set(KEY, value) : s.remove(KEY);
      s.saveAsync((r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error));
    });
  },
};

/* ---------------- view mode (edit vs slideshow) ---------------- */

function setView(view) {
  // PowerPoint reports "edit" for Normal view and "read" for Slide Show.
  document.body.dataset.view = view === "read" ? "read" : "edit";
  log("view", view);
  fit(); // the bar comes and goes, so the stage changes height
}

function watchView() {
  const doc = Office.context.document;
  if (typeof doc.getActiveViewAsync === "function") {
    doc.getActiveViewAsync((r) => { if (r.status === "succeeded") setView(r.value); });
  }
  if (Office.EventType && Office.EventType.ActiveViewChanged && doc.addHandlerAsync) {
    try { doc.addHandlerAsync(Office.EventType.ActiveViewChanged, (e) => setView(e.activeView)); }
    catch { /* not supported: the bar just stays in the slideshow */ }
  }
}

/* ---------------- framing ---------------- */

// Asks the add-in server whether the site allows framing (X-Frame-Options /
// CSP). The browser can't tell: a refused frame still fires "load". On static
// hosting there is no server, so fall back to a list of well-known sites.
// Resolves to { embeddable: true|false|null, reason }.
// hasServer: whether the add-in is served with that check (npm start).
let hasServer = false;
fetch("api/check", { cache: "no-store" })
  .then((r) => { hasServer = (r.headers.get("content-type") || "").includes("json"); })
  .catch(() => {});

async function checkFraming(url) {
  try {
    const r = await fetch("api/check?url=" + encodeURIComponent(url) + "&origin=" + encodeURIComponent(location.origin), { cache: "no-store" });
    if (r.ok && (r.headers.get("content-type") || "").includes("json")) return await r.json();
  } catch { /* no server */ }
  const reason = knownRefusal(url);
  return reason ? { embeddable: false, reason } : { embeddable: null, reason: "" };
}

/* ---------------- rendering ---------------- */

function fit() {
  const f = stage.querySelector("iframe");
  if (!f || !state) return;
  const L = layout(state.width, stage.clientWidth, stage.clientHeight, innerWidth, innerHeight);
  if (!L) {
    f.style.width = f.style.height = f.style.transform = "";
    return;
  }
  f.style.width = L.width + "px";
  f.style.height = L.height + "px";
  f.style.transform = `translate(${L.x}px, ${L.y}px) scale(${L.scale})`;
}

// A page is shown once it fires "load" or after REVEAL_MS, whichever comes
// first ("load" waits for every image and script, and most pages are
// readable long before that). One that still hasn't loaded after
// LOAD_TIMEOUT_MS gets a strip on top; the page keeps loading underneath
// and the strip goes away if it arrives.
const REVEAL_MS = 2000;
const LOAD_TIMEOUT_MS = 15000;
let timers = [];
const clearTimers = () => { timers.forEach(clearTimeout); timers = []; };

function render() {
  clearTimers();
  stage.replaceChildren();
  document.body.classList.toggle("has-bar", !!state);
  bar.hidden = !state || !config.hidden;
  if (!state) return openConfig();

  $("#bar-kind").innerHTML = ICONS[state.mode];
  $("#btn-open").hidden = state.mode !== "url";

  const f = document.createElement("iframe");
  // Fade in. If the host isn't painting frames, the transition would sit at
  // its start (invisible), so drop it shortly after and jump to shown.
  const ready = () => {
    if (f.classList.contains("ready")) return;
    f.classList.add("ready");
    setTimeout(() => { f.style.transition = "none"; }, 600);
  };
  if (state.mode === "url") {
    const url = state.url;
    barLabel.textContent = hostOf(url);
    barLabel.title = url;
    // Only the author sees this; the slideshow stays empty until the page shows.
    const loading = document.createElement("div");
    loading.className = "loading edit-only";
    loading.textContent = `Loading ${hostOf(url)}`;
    stage.append(loading);
    f.src = url;
    f.allow = "autoplay; fullscreen; encrypted-media; picture-in-picture; clipboard-write";
    f.referrerPolicy = "strict-origin-when-cross-origin";
    f.title = url;
    f.addEventListener("load", () => {
      clearTimers();
      loading.remove();
      stage.querySelector(".card.late")?.remove();
      ready();
      log("iframe-load", url);
    });
    timers.push(setTimeout(ready, REVEAL_MS));
    timers.push(setTimeout(() => {
      if (state && state.url === url) showSlow(url);
    }, LOAD_TIMEOUT_MS));
  } else {
    barLabel.textContent = state.name || "HTML";
    barLabel.title = "";
    // No allow-same-origin: inline HTML runs with an opaque origin and
    // cannot reach the add-in or Office APIs.
    f.setAttribute("sandbox", "allow-scripts allow-popups");
    f.allow = "autoplay; fullscreen";
    f.addEventListener("load", ready);
    f.srcdoc = state.html;
    f.title = state.name || "Embedded HTML";
  }
  stage.append(f);
  fit();

  // A site that refuses framing renders as a silent white box. Re-check on
  // every render (headers can change) and show a clear card instead.
  if (state.mode === "url") {
    const url = state.url;
    checkFraming(url).then((v) => {
      if (v.embeddable === false && state && state.url === url) showRefused(url, v.reason);
    });
  }
}

function openInBrowser(url) {
  const ui = inOffice && Office.context.ui;
  if (ui && typeof ui.openBrowserWindow === "function") ui.openBrowserWindow(url);
  else window.open(url, "_blank", "noopener");
}

// overlay: put the card on top of the page instead of replacing it.
function showCard(url, title, why, { retry = false, overlay = false } = {}) {
  clearTimers();
  const card = document.createElement("div");
  card.className = "card" + (overlay ? " late" : "");
  card.innerHTML = `
    <strong></strong>
    <p class="why"></p>
    <div class="actions">
      <button type="button" class="quiet" data-act="retry" hidden>Try again</button>
      <button type="button" class="primary" data-act="open">Open in browser</button>
    </div>`;
  card.querySelector("strong").textContent = title;
  card.querySelector(".why").textContent = why;
  card.querySelector('[data-act="open"]').onclick = () => openInBrowser(url);
  const again = card.querySelector('[data-act="retry"]');
  again.hidden = !retry;
  again.onclick = render;
  if (overlay) stage.append(card);
  else stage.replaceChildren(card);
}

function showRefused(url, reason) {
  showCard(url, `${hostOf(url)} can't be shown inside a slide`, "Only the site's owner can change that.");
  log("blocked", `${url}: ${reason}`);
}

function showSlow(url) {
  stage.querySelector(".loading")?.remove();
  showCard(url, `${hostOf(url)} is still loading`, "", { retry: true, overlay: true });
  log("timeout", url);
}

/* ---------------- setup panel ---------------- */

function selectTab(tab) {
  activeTab = tab;
  config.dataset.tab = tab;
  for (const b of config.querySelectorAll("[role=tab]")) {
    const on = b.dataset.tab === tab;
    b.setAttribute("aria-selected", String(on));
    b.tabIndex = on ? 0 : -1;
  }
  for (const p of config.querySelectorAll(".pane")) p.hidden = p.dataset.pane !== tab;
  applyBtn.hidden = tab === "samples";
  showError("");
  updateApplyLabel();
  focusField();
  syncThumbs();
}

function focusField() {
  const el = activeTab === "url" ? urlInput : activeTab === "html" ? htmlInput : null;
  if (el && !config.hidden) requestAnimationFrame(() => el.focus());
}

function updateApplyLabel() {
  applyBtn.textContent = activeTab === "url" && urlInput.dataset.warned === currentUrl() ? "Embed anyway" : "Embed";
}

function currentUrl() {
  try { return resolveUrl(urlInput.value, location.protocol).url; } catch { return null; }
}

// Says what an address will become while it's typed: the player it maps to,
// or that the site is known to refuse embedding.
function describeUrl() {
  let r = null;
  try { if (urlInput.value.trim()) r = resolveUrl(urlInput.value, location.protocol); } catch { /* not yet an address */ }
  urlKind.hidden = !r?.kind;
  urlKind.textContent = r?.kind || "";
  // With the server, its check on Embed has the final say.
  const refusal = r && !hasServer && knownRefusal(r.url);
  if (refusal) setUrlStatus("warn", refusal + " The slide will show an Open in browser button instead.");
  else setUrlStatus("", URL_HINT);
  if (refusal) urlInput.dataset.warned = r.url;
  else delete urlInput.dataset.warned;
  updateApplyLabel();
}

function setUrlStatus(kind, text) {
  urlStatus.className = "hint" + (kind ? " " + kind : "");
  urlStatus.textContent = text;
}

function ensureWidthOption(w) {
  if ([...widthSel.options].some((o) => Number(o.value) === w)) return;
  const o = new Option(`Custom, ${w} px`, String(w));
  widthSel.add(o);
}

function openConfig() {
  $("#btn-cancel").hidden = !state;
  const w = Number(state?.width ?? DEFAULT_WIDTH) || 0;
  ensureWidthOption(w);
  widthSel.value = String(w);
  if (state?.mode === "url") urlInput.value = state.url;
  if (state?.mode === "html") { htmlInput.value = state.html; htmlName = state.name || ""; }
  describeUrl();
  updateSize();
  config.hidden = false;
  bar.hidden = true;
  selectTab(state?.mode || activeTab);
  syncThumbs();
}

function closeConfig() {
  config.hidden = true;
  bar.hidden = !state;
  showError("");
  syncThumbs();
}

function showError(msg) {
  errorEl.textContent = msg;
  errorEl.hidden = !msg;
}

function updateSize() {
  const n = htmlInput.value ? storedBytes(htmlInput.value) : 0;
  const over = n > MAX_INLINE_BYTES;
  htmlSize.textContent = !n ? "" : over
    ? `${formatBytes(n)}: too big to save in the deck (limit ${formatBytes(MAX_INLINE_BYTES)}). Host it and embed it by address instead.`
    : formatBytes(n);
  htmlSize.className = "hint" + (over ? " warn" : "");
}

async function commit(next) {
  log("commit", next ? next.mode + " " + (next.url || next.name) : "clear");
  try {
    await store.save(next);
    log("saved", "ok");
  } catch (e) {
    log("save-failed", e && (e.message || e));
    showError("Couldn't save to the deck. " + (e?.message || ""));
    return false;
  }
  state = next;
  closeConfig();
  render();
  return true;
}

const chosenWidth = () => Number(widthSel.value) || 0;

let busy = false;
async function applyUrl() {
  if (busy) return; // a check is already running
  let url;
  try { url = resolveUrl(urlInput.value, location.protocol).url; } catch (e) { return showError(e.message); }
  showError("");
  if (urlInput.dataset.warned !== url) {
    busy = true;
    applyBtn.disabled = true;
    applyBtn.classList.add("busy");
    applyBtn.textContent = "Checking…";
    const verdict = await checkFraming(url);
    busy = false;
    applyBtn.disabled = false;
    applyBtn.classList.remove("busy");
    if (verdict.embeddable === false) {
      urlInput.dataset.warned = url;
      setUrlStatus("warn", `${verdict.reason} The slide will show an Open in browser button instead.`);
      updateApplyLabel();
      return;
    }
    updateApplyLabel();
  }
  await commit({ mode: "url", url, width: chosenWidth() });
}

async function applyHtml(html, name) {
  if (!html.trim()) return showError("Paste some HTML or open a file first.");
  // The size line under the box already says why.
  if (storedBytes(html) > MAX_INLINE_BYTES) return htmlInput.focus();
  await commit({ mode: "html", html, name: name || "HTML", width: chosenWidth() });
}

async function loadFile(file) {
  if (!file) return;
  htmlInput.value = await file.text();
  htmlName = file.name.replace(/\.(html?|svg)$/i, "");
  updateSize();
  showError("");
}

// Samples are fetched once and copied into the deck when used, so an embed
// doesn't depend on the add-in's host. Thumbnails render the same text.
const sampleText = new Map();
function loadSample(s) {
  if (!sampleText.has(s.file)) {
    sampleText.set(s.file, fetch(s.file).then((r) => {
      if (!r.ok) throw new Error(`the server answered ${r.status}`);
      return r.text();
    }).catch((e) => { sampleText.delete(s.file); throw e; }));
  }
  return sampleText.get(s.file);
}

function buildSamples() {
  const list = $("#sample-list");
  for (const s of SAMPLES) {
    const li = document.createElement("li");
    li.innerHTML = `
      <button type="button">
        <span class="thumb"><iframe tabindex="-1" aria-hidden="true" sandbox="allow-scripts"></iframe></span>
        <span class="name"><span></span><small></small></span>
      </button>`;
    li.querySelector(".name > span").textContent = s.title;
    li.querySelector("small").textContent = s.note;
    li.sample = s;
    li.querySelector("button").onclick = async () => {
      let html;
      try { html = await loadSample(s); } catch (e) { return showError("Couldn't load the sample: " + e.message); }
      await applyHtml(html, s.title);
    };
    list.append(li);
  }
  // Scale the 640×360 thumbnails to the card width.
  const scaleThumbs = () => {
    for (const t of list.querySelectorAll(".thumb")) {
      t.firstElementChild.style.transform = `scale(${t.clientWidth / 640})`;
    }
  };
  new ResizeObserver(scaleThumbs).observe(list);
}

// Thumbnails run only while the Samples tab is showing.
function syncThumbs() {
  const on = !config.hidden && activeTab === "samples";
  for (const li of document.querySelectorAll("#sample-list li")) {
    const f = li.querySelector("iframe");
    if (!on) { f.removeAttribute("srcdoc"); continue; }
    if (f.hasAttribute("srcdoc")) continue;
    loadSample(li.sample).then((html) => {
      if (!config.hidden && activeTab === "samples") f.srcdoc = html;
    }, () => { /* the card still works; Use reports the error */ });
  }
}

function wireUi() {
  const tabs = [...config.querySelectorAll("[role=tab]")];
  for (const b of tabs) {
    b.onclick = () => selectTab(b.dataset.tab);
    b.onkeydown = (e) => {
      const d = e.key === "ArrowRight" ? 1 : e.key === "ArrowLeft" ? -1 : 0;
      if (!d) return;
      const next = tabs[(tabs.indexOf(b) + d + tabs.length) % tabs.length];
      selectTab(next.dataset.tab); next.focus();
    };
  }
  applyBtn.onclick = () => (activeTab === "url" ? applyUrl() : applyHtml(htmlInput.value, htmlName));
  $("#btn-cancel").onclick = closeConfig;
  $("#btn-edit").onclick = openConfig;
  $("#btn-reload").onclick = render;
  $("#btn-open").onclick = () => state?.url && openInBrowser(state.url);
  urlInput.addEventListener("keydown", (e) => { if (e.key === "Enter") applyUrl(); });
  urlInput.addEventListener("input", () => { showError(""); describeUrl(); });
  htmlInput.addEventListener("input", () => {
    if (!htmlInput.value.trim()) htmlName = ""; // cleared: whatever comes next is new
    updateSize();
    showError("");
  });
  htmlInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) applyHtml(htmlInput.value, htmlName);
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && state && !config.hidden) closeConfig();
  });
  $("#html-file").addEventListener("change", async (e) => {
    await loadFile(e.target.files[0]);
    e.target.value = "";
  });
  // Drop an .html file onto the HTML box.
  const drop = $(".drop");
  drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
  drop.addEventListener("dragleave", () => drop.classList.remove("over"));
  drop.addEventListener("drop", (e) => {
    drop.classList.remove("over");
    const file = e.dataTransfer?.files?.[0];
    if (!file) return;
    e.preventDefault();
    loadFile(file);
  });
  addEventListener("resize", fit);
  if (window.ResizeObserver) new ResizeObserver(fit).observe(stage);
  // Keep the bar's contents showing for a moment after the pointer was
  // last seen, so they don't flicker away while you reach for a button.
  let sleepTimer = 0;
  const wake = () => {
    clearTimeout(sleepTimer);
    document.body.classList.add("awake");
    sleepTimer = setTimeout(() => document.body.classList.remove("awake"), 2500);
  };
  for (const ev of ["pointermove", "pointerdown", "pointerup", "click"]) {
    document.addEventListener(ev, wake, true);
  }
  // The bar also shows while the box has focus (after a click into it).
  let focused = null;
  setInterval(() => {
    const now = document.hasFocus();
    if (now !== focused) document.body.classList.toggle("focused", (focused = now));
  }, 400);
  buildSamples();
}

/* ---------------- boot ---------------- */

let started = false;

function start(reason) {
  if (started) return;
  started = true;
  log("start", `${reason}; inOffice=${inOffice}`);
  try {
    stage.replaceChildren();
    wireUi();
    state = store.load();
    log("state", describe(state));
    render();
    log("rendered", `config ${config.hidden ? "hidden" : "shown"}, iframe ${stage.querySelector("iframe") ? "yes" : "no"}, ${innerWidth}x${innerHeight}`);
  } catch (e) {
    log("start-failed", e && (e.stack || e.message));
    throw e;
  }
}

function describe(s) {
  if (!s) return "empty -> setup panel";
  return `${s.mode} ${s.mode === "url" ? s.url : (s.name + ", " + s.html.length + " chars")} width=${s.width}`;
}

if (typeof Office !== "undefined" && Office.onReady) {
  log("office.js", "loaded, waiting for onReady");
  Office.onReady((info) => {
    inOffice = !!(info && info.host);
    log("onReady", `host=${info && info.host} platform=${info && info.platform}`);
    if (inOffice) watchView();
    start("onReady");
  });
  // If Office is slow to start, say so in Normal view. Don't fall back to
  // browser storage: the setup panel would show in the slideshow, and an
  // embed made then would not be saved in the deck.
  setTimeout(() => {
    if (started) return;
    log("warn", "onReady not fired after 5s");
    const wait = document.createElement("div");
    wait.className = "loading edit-only";
    wait.textContent = "Connecting to PowerPoint";
    stage.replaceChildren(wait);
  }, 5000);
} else if (/^(localhost|127\.0\.0\.1)$/.test(location.hostname)) {
  log("office.js", "not loaded");
  start("no office.js"); // offline browser preview
} else {
  // Microsoft's library didn't load (no connection, or blocked). Without it
  // the deck can't be read or saved, so say so instead of showing a form.
  log("office.js", "not loaded");
  const card = document.createElement("div");
  card.className = "card";
  card.innerHTML = "<strong>WebEmbed couldn't start</strong><p class=why>It needs a connection to load Microsoft's add-in library. Check the connection, then reload the add-in.</p>";
  stage.replaceChildren(card);
}
