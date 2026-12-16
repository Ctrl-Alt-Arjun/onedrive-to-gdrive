"use strict";
/*
 * OneDrive -> Google Drive copier that runs entirely in the browser.
 * Microsoft: OAuth 2 authorization code + PKCE (SPA). Google: Identity Services token client.
 * Files are streamed in 8-16 MB pieces: download a range from OneDrive, upload it to Google.
 * Progress is kept in IndexedDB so a closed tab can resume.
 */

const CFG = window.APP_CONFIG || {};
const GRAPH = "https://graph.microsoft.com/v1.0";
const MS_AUTH = "https://login.microsoftonline.com/consumers/oauth2/v2.0";
const MS_SCOPES = "Files.Read User.Read offline_access";
const G_SCOPE = "https://www.googleapis.com/auth/drive.file";
const G_API = "https://www.googleapis.com/drive/v3";
const G_UPLOAD = "https://www.googleapis.com/upload/drive/v3/files";
const FOLDER_MIME = "application/vnd.google-apps.folder";
const MOBILE = matchMedia("(pointer: coarse)").matches;
const MB = 1024 * 1024;
const CHUNK = (MOBILE ? 8 : 64) * MB; // piece size for big files; multiple of 256 KB, as Google requires
const SMALL_MAX = (MOBILE ? 8 : 16) * MB; // files up to this size go in one request
const WORKERS = MOBILE ? 4 : 16; // files copied at once
const MEM_BUDGET = (MOBILE ? 96 : 1024) * MB; // most file data held in memory at once
const SCAN_PARALLEL = 8; // OneDrive folders listed at once
const REDIRECT_URI = new URL("auth.html", location.href).href.split("?")[0];

const $ = (id) => document.getElementById(id);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const backoff = (n) => Math.min(1000 * 2 ** n, 60000) + Math.random() * 500;
const isSet = (v) => typeof v === "string" && v && !v.startsWith("PASTE");

function human(n) {
  const units = ["B", "KB", "MB", "GB", "TB"];
  let i = 0;
  while (n >= 1024 && i < units.length - 1) { n /= 1024; i++; }
  return i === 0 ? `${n} B` : `${n.toFixed(1)} ${units[i]}`;
}
function duration(s) {
  if (!isFinite(s)) return "…";
  const h = Math.floor(s / 3600), m = Math.round((s % 3600) / 60);
  return h ? `${h} h ${m} min` : m ? `${m} min` : "under a minute";
}
function b64url(bytes) {
  return btoa(String.fromCharCode(...bytes)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}
function retryAfter(r) {
  const s = Number(r.headers.get("Retry-After"));
  return s > 0 ? s * 1000 : null;
}

class HttpError extends Error {
  constructor(status, body, message) { super(message); this.status = status; this.body = body; }
}
class Paused extends Error {}
class Fatal extends Error {}

// ------------------------------------------------------------------ "action needed" banner
// When a sign-in expires mid-copy, every worker waits on the same promise until the
// user clicks the banner button (browsers only allow sign-in pop-ups after a click).

const reconnect = { pending: {} };
function needReconnect(which) {
  if (reconnect.pending[which]) return reconnect.pending[which];
  const label = which === "google" ? "Google" : "Microsoft";
  reconnect.pending[which] = new Promise((resolve) => {
    const btn = $("banner-btn");
    $("banner-text").textContent = `${label} needs you to confirm it's still you. Copying is paused.`;
    btn.textContent = `Continue with ${label}`;
    $("banner").hidden = false;
    document.title = "⚠ Action needed – OneDrive to Google Drive";
    btn.onclick = async () => {
      try {
        if (which === "google") await g.signIn("");
        else await ms.signIn();
        $("banner").hidden = true;
        document.title = "OneDrive to Google Drive";
        delete reconnect.pending[which];
        resolve();
      } catch (e) {
        $("banner-text").textContent = `Sign-in didn't finish (${e.message}). Try again.`;
      }
    };
  });
  return reconnect.pending[which];
}

// --------------------------------------------------------------------------- Microsoft

function openPopup() {
  const w = window.open("", "signin", "width=520,height=680");
  if (!w) throw new Error("Your browser blocked the sign-in window. Allow pop-ups for this site, then try again.");
  return w;
}

function waitForRedirect(w) {
  return new Promise((resolve, reject) => {
    const timer = setInterval(() => {
      if (w.closed) { clearInterval(timer); reject(new Error("the sign-in window was closed")); return; }
      let href;
      try { href = w.location.href; } catch { return; } // still on Microsoft's site
      if (href && href.startsWith(REDIRECT_URI)) {
        clearInterval(timer);
        w.close();
        resolve(new URL(href).searchParams);
      }
    }, 250);
  });
}

const ms = {
  token: null, refresh: null, expires: 0, user: null, refreshing: null,

  load() {
    try { Object.assign(this, JSON.parse(sessionStorage.getItem("ms") || "{}")); } catch {}
  },
  save() {
    sessionStorage.setItem("ms", JSON.stringify({ token: this.token, refresh: this.refresh, expires: this.expires }));
  },

  async signIn() {
    const w = openPopup(); // must open synchronously inside the click
    try {
      const verifier = b64url(crypto.getRandomValues(new Uint8Array(32)));
      const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier));
      const state = b64url(crypto.getRandomValues(new Uint8Array(16)));
      w.location.href = `${MS_AUTH}/authorize?` + new URLSearchParams({
        client_id: CFG.microsoftClientId,
        response_type: "code",
        response_mode: "query",
        redirect_uri: REDIRECT_URI,
        scope: MS_SCOPES,
        code_challenge: b64url(new Uint8Array(digest)),
        code_challenge_method: "S256",
        state,
        prompt: "select_account",
      });
      const params = await waitForRedirect(w);
      if (params.get("error")) throw new Error(params.get("error_description") || params.get("error"));
      if (params.get("state") !== state) throw new Error("sign-in response didn't match; please try again");
      await this.tokenRequest({
        grant_type: "authorization_code",
        code: params.get("code"),
        code_verifier: verifier,
        redirect_uri: REDIRECT_URI,
      });
    } catch (e) {
      if (!w.closed) w.close();
      throw e;
    }
  },

  async tokenRequest(fields) {
    const r = await fetch(`${MS_AUTH}/token`, {
      method: "POST",
      body: new URLSearchParams({ client_id: CFG.microsoftClientId, scope: MS_SCOPES, ...fields }),
    });
    const j = await r.json();
    if (!r.ok) throw new HttpError(r.status, j, j.error_description || "Microsoft sign-in failed");
    this.token = j.access_token;
    this.refresh = j.refresh_token || this.refresh;
    this.expires = Date.now() + (j.expires_in - 120) * 1000;
    this.save();
  },

  async getToken() {
    if (this.token && Date.now() < this.expires) return this.token;
    if (!this.refreshing) {
      this.refreshing = (async () => {
        try {
          if (!this.refresh) throw new Error("no refresh token");
          await this.tokenRequest({ grant_type: "refresh_token", refresh_token: this.refresh });
        } catch {
          await needReconnect("microsoft");
        } finally {
          this.refreshing = null;
        }
      })();
    }
    await this.refreshing;
    return this.token;
  },
};

async function graph(path, { raw = false } = {}) {
  const url = path.startsWith("https://") ? path : GRAPH + path;
  for (let attempt = 0; ; attempt++) {
    const token = await ms.getToken();
    let r;
    try {
      r = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    } catch (e) {
      if (attempt >= 6) throw new Error("can't reach OneDrive (check your internet connection)");
      await sleep(backoff(attempt));
      continue;
    }
    if (r.status === 401 && attempt < 2) { ms.expires = 0; continue; }
    if ([429, 500, 502, 503, 504].includes(r.status) && attempt < 8) {
      await sleep(retryAfter(r) ?? backoff(attempt));
      continue;
    }
    if (!r.ok) {
      const body = await r.text();
      let msg = `OneDrive error ${r.status}`;
      try { msg = JSON.parse(body).error.message || msg; } catch {}
      throw new HttpError(r.status, body, msg);
    }
    return raw ? r : r.json();
  }
}

// ------------------------------------------------------------------------------ Google

const g = {
  client: null, token: null, expires: 0, email: null, _resolve: null, _reject: null,

  load() {
    try { Object.assign(this, JSON.parse(sessionStorage.getItem("g") || "{}")); } catch {}
  },
  save() {
    sessionStorage.setItem("g", JSON.stringify({ token: this.token, expires: this.expires, email: this.email }));
  },

  init() {
    this.client = google.accounts.oauth2.initTokenClient({
      client_id: CFG.googleClientId,
      scope: G_SCOPE,
      callback: (resp) => {
        if (resp.error) return this._reject?.(new Error(resp.error_description || resp.error));
        if (!google.accounts.oauth2.hasGrantedAllScopes(resp, G_SCOPE)) {
          return this._reject?.(new Error("please tick the box that lets this app add files to your Google Drive"));
        }
        this.token = resp.access_token;
        this.expires = Date.now() + (Number(resp.expires_in) - 300) * 1000;
        this.save();
        this._resolve?.();
      },
      error_callback: (err) => this._reject?.(new Error(err.type === "popup_closed" ? "the sign-in window was closed" : err.message || err.type)),
    });
  },

  signIn(prompt) {
    if (!this.client) return Promise.reject(new Error("Google sign-in is still loading; try again in a moment"));
    return new Promise((resolve, reject) => {
      this._resolve = resolve;
      this._reject = reject;
      const opts = { prompt };
      if (this.email) opts.login_hint = this.email;
      this.client.requestAccessToken(opts);
    });
  },

  async getToken() {
    if (this.token && Date.now() < this.expires) return this.token;
    await needReconnect("google"); // Google tokens can't be renewed without a click
    return this.token;
  },
};

async function gfetch(url, opts = {}, { raw = false, okStatuses = [], retryNetwork = true } = {}) {
  for (let attempt = 0; ; attempt++) {
    const token = await g.getToken();
    let r;
    try {
      r = await fetch(url, { ...opts, headers: { ...(opts.headers || {}), Authorization: `Bearer ${token}` } });
    } catch (e) {
      if (!retryNetwork || attempt >= 6) throw new Error("can't reach Google Drive (check your internet connection)");
      await sleep(backoff(attempt));
      continue;
    }
    if (r.ok || okStatuses.includes(r.status)) return raw ? r : r.json();
    const body = await r.text();
    let reason = "", msg = `Google Drive error ${r.status}`;
    try {
      const e = JSON.parse(body).error;
      reason = e.errors?.[0]?.reason || e.status || "";
      msg = e.message || msg;
    } catch {}
    if (r.status === 401 && attempt < 3) { g.expires = 0; continue; }
    if (reason === "storageQuotaExceeded" || /quota/i.test(reason) && /storage/i.test(msg)) {
      throw new Fatal("Your Google Drive is full. Free up space or buy more storage, then press Resume.");
    }
    if (/uploadLimit|dailyLimit/i.test(reason) || /upload limit|750/i.test(msg)) {
      throw new Fatal("Google's daily upload limit (750 GB per account per day) has been reached. Come back in 24 hours and press Resume: it continues where it stopped.");
    }
    const retryable = r.status === 429 || r.status >= 500 ||
      (r.status === 403 && /rateLimit|userRateLimit|backendError/i.test(reason));
    if (retryable && attempt < 8) { await sleep(retryAfter(r) ?? backoff(attempt)); continue; }
    throw new HttpError(r.status, body, msg);
  }
}

const qEscape = (s) => s.replace(/\\/g, "\\\\").replace(/'/g, "\\'");

async function gFind(name, parentId, folder) {
  const q = `name = '${qEscape(name)}' and '${parentId}' in parents and trashed = false and ` +
    `mimeType ${folder ? "=" : "!="} '${FOLDER_MIME}'`;
  const res = await gfetch(`${G_API}/files?` + new URLSearchParams({ q, fields: "files(id,size)", pageSize: "10", spaces: "drive" }));
  return res.files || [];
}

async function gCreateFolder(name, parentId) {
  const body = { name, mimeType: FOLDER_MIME };
  if (parentId) body.parents = [parentId];
  const res = await gfetch(`${G_API}/files?fields=id`, {
    method: "POST", headers: { "Content-Type": "application/json; charset=UTF-8" }, body: JSON.stringify(body),
  });
  return res.id;
}

async function gFolderAlive(id) {
  try {
    const f = await gfetch(`${G_API}/files/${encodeURIComponent(id)}?fields=trashed`);
    return !f.trashed;
  } catch (e) {
    if (e.status === 404) return false;
    throw e;
  }
}

// ------------------------------------------------------------------------- local state

const store = {
  db: null, mem: new Map(),
  async open() {
    try {
      this.db = await new Promise((res, rej) => {
        const r = indexedDB.open("onedrive-to-gdrive", 1);
        r.onupgradeneeded = () => r.result.createObjectStore("kv");
        r.onsuccess = () => res(r.result);
        r.onerror = () => rej(r.error);
      });
    } catch {
      this.db = null; // private browsing etc.: works, but can't resume after closing the tab
    }
  },
  _req(mode, fn) {
    return new Promise((res, rej) => {
      const r = fn(this.db.transaction("kv", mode).objectStore("kv"));
      r.onsuccess = () => res(r.result);
      r.onerror = () => rej(r.error);
    });
  },
  get(k) { return this.db ? this._req("readonly", (s) => s.get(k)) : Promise.resolve(this.mem.get(k)); },
  set(k, v) { return this.db ? this._req("readwrite", (s) => s.put(v, k)) : (this.mem.set(k, v), Promise.resolve()); },
  keys(p) {
    if (!this.db) return Promise.resolve([...this.mem.keys()].filter((k) => k.startsWith(p)));
    return this._req("readonly", (s) => s.getAllKeys(IDBKeyRange.bound(p, p + "\uffff")));
  },
  clearPrefix(p) {
    if (!this.db) { for (const k of this.mem.keys()) if (k.startsWith(p)) this.mem.delete(k); return Promise.resolve(); }
    return this._req("readwrite", (s) => s.delete(IDBKeyRange.bound(p, p + "￿")));
  },
};

// ----------------------------------------------------------------------------- copying
// Finding files and copying them run at the same time: the folder scan feeds a queue
// that the copy workers drain, so copying starts within seconds.

const run = {
  scope: null, rootGid: null, files: [], pending: [], cursor: 0, waiters: [],
  skipped: [], doneBefore: 0, total: 0, sent: 0, done: 0, failed: [],
  running: false, stop: false, scanning: false, scanDone: false, foldersSeen: 0,
  folders: new Map(), newFolders: new Set(), listings: new Map(),
  startedAt: 0, sentAtStart: 0, active: new Set(),
};

function wake() { for (const r of run.waiters.splice(0)) r(); }

function addFile(f) {
  run.files.push(f);
  run.pending.push(f);
  run.total += f.item.size || 0;
  wake();
}

async function scan(startNodes) {
  run.scanning = true;
  run.scanDone = false;
  const prefix = `${run.scope}:f:`;
  const doneIds = new Set((await store.keys(prefix)).map((k) => k.slice(prefix.length)));
  const folderQ = startNodes.map((node) => ({ node, path: pathOf(node) }));
  let active = 0;

  async function listFolder({ node, path }) {
    let url = `/me/drive/items/${node.id}/children?$top=999`;
    try {
      while (url) {
        const data = await graph(url);
        const listedAt = Date.now();
        for (const it of data.value || []) {
          const p = path + it.name;
          if (it.remoteItem) run.skipped.push({ path: p, why: "shared with you by someone else" });
          else if (it.package) run.skipped.push({ path: p, why: "OneNote notebook – export it from OneNote" });
          else if (it.folder) { folderQ.push({ node: { id: it.id, name: it.name, parent: node }, path: p + "/" }); pump(); }
          else if (it.file) {
            if (doneIds.has(it.id)) run.doneBefore++;
            else addFile({ item: it, parent: node, path: p, sent: 0, dl: it["@microsoft.graph.downloadUrl"], dlAt: listedAt });
          } else run.skipped.push({ path: p, why: "not a regular file" });
        }
        url = data["@odata.nextLink"];
        render();
      }
    } catch (e) {
      run.skipped.push({ path: path || "/", why: `couldn't open this folder (${e.message})` });
    }
    run.foldersSeen++;
  }

  let finish;
  const finished = new Promise((r) => { finish = r; });
  function pump() {
    while (active < SCAN_PARALLEL && folderQ.length) {
      active++;
      listFolder(folderQ.shift()).finally(() => {
        active--;
        if (!active && !folderQ.length) finish();
        else pump();
      });
    }
  }
  pump();
  await finished;
  run.scanning = false;
  run.scanDone = true;
  wake();
  render();
}

function ensureFolder(node) {
  if (node.isRoot) return Promise.resolve(run.rootGid);
  let p = run.folders.get(node.id);
  if (!p) {
    p = (async () => {
      const key = `${run.scope}:d:${node.id}`;
      let gid = await store.get(key);
      if (gid) return gid;
      const parent = await ensureFolder(node.parent);
      const found = run.newFolders.has(parent) ? [] : await gFind(node.name, parent, true);
      if (found.length) gid = found[0].id;
      else { gid = await gCreateFolder(node.name, parent); run.newFolders.add(gid); }
      await store.set(key, gid);
      return gid;
    })();
    p.catch(() => run.folders.delete(node.id));
    run.folders.set(node.id, p);
  }
  return p;
}

// Files already in a Google folder (from an earlier, interrupted run): one listing per folder.
function existingFiles(parentGid) {
  let p = run.listings.get(parentGid);
  if (!p) {
    p = (async () => {
      const m = new Map();
      let pageToken = "";
      do {
        const params = {
          q: `'${parentGid}' in parents and trashed = false and mimeType != '${FOLDER_MIME}'`,
          fields: "nextPageToken,files(id,name,size)", pageSize: "1000", spaces: "drive",
        };
        if (pageToken) params.pageToken = pageToken;
        const res = await gfetch(`${G_API}/files?` + new URLSearchParams(params));
        for (const f of res.files || []) m.set(`${f.name}\u0000${f.size}`, f.id);
        pageToken = res.nextPageToken || "";
      } while (pageToken);
      return m;
    })();
    p.catch(() => run.listings.delete(parentGid));
    run.listings.set(parentGid, p);
  }
  return p;
}

async function downloadUrl(f, renew) {
  if (renew || !f.dl || Date.now() - f.dlAt > 30 * 60 * 1000) {
    const it = await graph(`/me/drive/items/${f.item.id}`);
    f.dl = it["@microsoft.graph.downloadUrl"];
    f.dlAt = Date.now();
    if (!f.dl) throw new Error("OneDrive won't let this file be downloaded");
  }
  return f.dl;
}

async function download(f, start, end) {
  if (end <= start) return new Blob([]);
  const whole = start === 0 && end === f.item.size;
  for (let attempt = 0; ; attempt++) {
    const url = await downloadUrl(f, attempt > 0);
    let r;
    try {
      r = await fetch(url, whole ? {} : { headers: { Range: `bytes=${start}-${end - 1}` } });
      if (r.ok) {
        const blob = await r.blob();
        if (blob.size === end - start) return blob;
        throw new Error(`got ${blob.size} bytes, expected ${end - start}`);
      }
      if (r.status === 429 || r.status >= 500) await sleep(retryAfter(r) ?? backoff(attempt));
    } catch (e) {
      if (attempt >= 5) throw new Error(`download failed (${e.message})`);
      await sleep(backoff(attempt));
      continue;
    }
    if (attempt >= 5) throw new Error(`download failed (HTTP ${r.status})`);
  }
}

function addSent(f, n) { f.sent += n; run.sent += n; render(); }

// Many files copy at once, so cap how much file data sits in memory: a download waits
// until enough earlier pieces have been sent to Google. One piece may always go ahead.
const mem = { used: 0, waiters: [] };
async function reserve(n) {
  while (mem.used > 0 && mem.used + n > MEM_BUDGET) await new Promise((r) => mem.waiters.push(r));
  mem.used += n;
}
function release(n) {
  mem.used -= n;
  for (const r of mem.waiters.splice(0)) r();
}
// Start downloading a piece (after reserving memory for it). Call .free() once it is
// no longer needed, whether it was used, failed or thrown away.
function piece(f, start, end) {
  const n = end - start;
  let freed = false;
  const p = (async () => { await reserve(n); return download(f, start, end); })();
  p.catch(() => {});
  p.free = () => { if (!freed) { freed = true; p.then(() => release(n), () => release(n)); } };
  return p;
}

async function uploadSmall(f, meta, mime) {
  const p = piece(f, 0, f.item.size);
  try { return await sendSmall(f, meta, mime, await p); } finally { p.free(); }
}

async function sendSmall(f, meta, mime, data) {
  const boundary = "----od2gd" + Math.random().toString(36).slice(2);
  const body = new Blob([
    `--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(meta)}\r\n`,
    `--${boundary}\r\nContent-Type: ${mime}\r\n\r\n`, data, `\r\n--${boundary}--`,
  ]);
  const res = await gfetch(`${G_UPLOAD}?uploadType=multipart&fields=id,size`, {
    method: "POST", headers: { "Content-Type": `multipart/related; boundary=${boundary}` }, body,
  });
  addSent(f, f.item.size);
  return res;
}

async function uploadLarge(f, meta, mime) {
  const size = f.item.size;
  const init = await gfetch(`${G_UPLOAD}?uploadType=resumable&fields=id,size`, {
    method: "POST",
    headers: { "Content-Type": "application/json; charset=UTF-8", "X-Upload-Content-Type": mime, "X-Upload-Content-Length": String(size) },
    body: JSON.stringify(meta),
  }, { raw: true });
  const session = init.headers.get("Location");
  if (!session) throw new Error("Google didn't return an upload address");

  const confirmed = (r) => { const h = r.headers.get("Range"); return h ? Number(h.split("-")[1]) + 1 : null; };
  let offset = 0;
  // Download the next piece while the current one uploads.
  let cur = null;
  let nextPiece = piece(f, 0, Math.min(CHUNK, size));
  const restartAt = (at) => { nextPiece.free(); nextPiece = piece(f, at, Math.min(at + CHUNK, size)); };
  try {
    for (let attempt = 0; offset < size;) {
      if (run.stop) throw new Paused();
      const end = Math.min(offset + CHUNK, size);
      cur?.free();
      cur = nextPiece;
      const data = await cur;
      nextPiece = end < size ? piece(f, end, Math.min(end + CHUNK, size)) : piece(f, 0, 0);
      let r;
      try {
        r = await gfetch(session, { method: "PUT", headers: { "Content-Range": `bytes ${offset}-${end - 1}/${size}` }, body: data },
          { raw: true, okStatuses: [308], retryNetwork: false });
      } catch (e) {
        if (e instanceof HttpError || e instanceof Fatal || attempt >= 6) throw e;
        // Connection dropped mid-piece: ask Google how much it actually received.
        await sleep(backoff(attempt++));
        const s = await gfetch(session, { method: "PUT", headers: { "Content-Range": `bytes */${size}` } }, { raw: true, okStatuses: [308] });
        if (s.status !== 308) return s.json();
        offset = confirmed(s) ?? 0;
        addSent(f, offset - f.sent);
        restartAt(offset);
        continue;
      }
      attempt = 0;
      if (r.status !== 308) { addSent(f, size - f.sent); return r.json(); }
      const got = confirmed(r) ?? end;
      addSent(f, got - f.sent);
      if (got !== end) restartAt(got); // Google kept less than we sent: re-read from where it stopped
      offset = got;
    }
  } finally { cur?.free(); nextPiece.free(); }
  throw new Error("upload ended early");
}

async function copyFile(f) {
  const { item } = f;
  const size = item.size || 0;
  const parentGid = await ensureFolder(f.parent);

  if (!run.newFolders.has(parentGid)) {
    const id = (await existingFiles(parentGid)).get(`${item.name}\u0000${size}`);
    if (id) {
      await store.set(`${run.scope}:f:${item.id}`, id);
      addSent(f, size - f.sent);
      return;
    }
  }

  const meta = { name: item.name, parents: [parentGid] };
  const modified = item.fileSystemInfo?.lastModifiedDateTime;
  if (modified) meta.modifiedTime = modified;
  const mime = item.file?.mimeType || "application/octet-stream";

  const res = size <= SMALL_MAX ? await uploadSmall(f, meta, mime) : await uploadLarge(f, meta, mime);
  if (res.size !== undefined && Number(res.size) !== size) {
    throw new Error(`Google has ${res.size} bytes, expected ${size}`);
  }
  await store.set(`${run.scope}:f:${item.id}`, res.id);
}

let wakeLock = null;
async function keepAwake(on) {
  try {
    if (on && !wakeLock && "wakeLock" in navigator && document.visibilityState === "visible") {
      wakeLock = await navigator.wakeLock.request("screen");
      wakeLock.addEventListener("release", () => { wakeLock = null; });
    } else if (!on && wakeLock) {
      await wakeLock.release();
    }
  } catch {}
}
document.addEventListener("visibilitychange", () => { if (run.running) keepAwake(true); });
window.addEventListener("beforeunload", (e) => { if (run.running) { e.preventDefault(); e.returnValue = ""; } });

async function prepare() {
  const dest = $("dest").value.trim();
  if (!dest) throw new Error("Please give the Google Drive folder a name.");
  const scope = `${ms.user.id}|${g.email}|${dest}`;
  // Find or create the destination folder; forget old progress if it was deleted.
  let rootGid = await store.get(`${scope}:root`);
  if (!rootGid || !(await gFolderAlive(rootGid))) {
    await store.clearPrefix(`${scope}:`);
    const found = await gFind(dest, "root", true);
    if (found.length) rootGid = found[0].id;
    else { rootGid = await gCreateFolder(dest, null); run.newFolders.add(rootGid); }
    await store.set(`${scope}:root`, rootGid);
  }
  run.scope = scope;
  run.rootGid = rootGid;
  scan(chosenFolders()).catch((e) => showError(`Couldn't look through OneDrive: ${e.message}`));
}

async function nextFile() {
  for (;;) {
    if (run.stop) return null;
    if (run.cursor < run.pending.length) return run.pending[run.cursor++];
    if (run.scanDone) return null;
    await new Promise((r) => run.waiters.push(r));
  }
}

async function startCopy() {
  showError("");
  run.running = true;
  run.stop = false;
  render();
  try {
    if (!run.scope) await prepare();
  } catch (e) {
    run.running = false;
    run.scope = null;
    showError(e.message);
    render();
    return;
  }
  run.failed = [];
  run.startedAt = Date.now();
  for (const f of run.files) if (!f.done) { run.sent -= f.sent; f.sent = 0; }
  run.sentAtStart = run.sent;
  run.pending = run.files.filter((f) => !f.done);
  run.cursor = 0;
  keepAwake(true);
  render();

  let fatal = null;
  const worker = async () => {
    for (let f; (f = await nextFile());) {
      run.active.add(f);
      render();
      try {
        await copyFile(f);
        f.done = true;
        run.done++;
      } catch (e) {
        run.sent -= f.sent;
        f.sent = 0;
        if (e instanceof Paused) { /* picked up again next Start */ }
        else if (e instanceof Fatal) { fatal = e; run.stop = true; wake(); }
        else run.failed.push({ path: f.path, why: e.message });
      } finally {
        run.active.delete(f);
        render();
      }
    }
  };
  await Promise.all(Array.from({ length: WORKERS }, worker));
  run.running = false;
  keepAwake(false);
  render();
  if (fatal) showError(fatal.message);
}
// ------------------------------------------------------------------------ folder picker
// A tree of OneDrive folders, loaded as they are opened. Ticked folders are copied with
// their full path, e.g. Pictures/2019 -> <dest>/Pictures/2019.

const picker = { root: null, selected: new Set(), nodes: [] };

function pathOf(node) {
  const parts = [];
  for (let n = node; n && !n.isRoot; n = n.parent) parts.unshift(n.name);
  return parts.length ? parts.join("/") + "/" : "";
}

function isInside(node, ancestor) {
  for (let n = node.parent; n; n = n.parent) if (n === ancestor) return true;
  return false;
}

// A folder is covered when a folder above it (not "Everything") is ticked.
function covered(node) {
  for (let n = node.parent; n && !n.isRoot; n = n.parent) if (picker.selected.has(n)) return true;
  return false;
}

async function loadFolders(node) {
  if (node.children) return node.children;
  const kids = [];
  let url = `/me/drive/items/${node.id}/children?$top=999&$select=id,name,folder,package,remoteItem`;
  while (url) {
    const d = await graph(url);
    for (const k of d.value || []) {
      if (k.folder && !k.package && !k.remoteItem) kids.push({ id: k.id, name: k.name, parent: node, count: k.folder.childCount });
    }
    url = d["@odata.nextLink"];
  }
  kids.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: "base" }));
  node.children = kids;
  return kids;
}

function pickerRow(node, depth) {
  const wrap = document.createElement("div");
  const row = document.createElement("div");
  row.className = "row";
  row.style.paddingLeft = `${8 + depth * 20}px`;

  const tw = document.createElement("button");
  tw.type = "button";
  tw.className = "twisty";
  tw.textContent = "▸";
  tw.setAttribute("aria-label", `Show folders inside ${node.name}`);
  if (node.isRoot || node.count === 0) tw.style.visibility = "hidden";

  const lab = document.createElement("label");
  const cb = document.createElement("input");
  cb.type = "checkbox";
  const name = document.createElement("span");
  name.textContent = node.isRoot ? "Everything in OneDrive" : `📁 ${node.name}`;
  if (node.isRoot) name.className = "everything";
  lab.append(cb, name);
  row.append(tw, lab);

  const kidsBox = document.createElement("div");
  kidsBox.hidden = true;
  wrap.append(row, kidsBox);
  node.cb = cb;
  picker.nodes.push(node);

  cb.onchange = () => toggleFolder(node, cb.checked);
  tw.onclick = async () => {
    if (!kidsBox.hidden) { kidsBox.hidden = true; tw.textContent = "▸"; return; }
    tw.textContent = "…";
    try {
      const kids = await loadFolders(node);
      if (!kidsBox.childElementCount) {
        if (!kids.length) {
          const empty = document.createElement("div");
          empty.className = "row empty";
          empty.style.paddingLeft = `${8 + (depth + 1) * 20 + 30}px`;
          empty.textContent = "No folders inside (its files are copied when you tick it)";
          kidsBox.append(empty);
        } else {
          kidsBox.append(...kids.map((k) => pickerRow(k, depth + 1)));
        }
      }
      kidsBox.hidden = false;
      tw.textContent = "▾";
      syncPicker();
    } catch (e) {
      tw.textContent = "▸";
      showError(`Couldn't open ${node.name}: ${e.message}`);
    }
  };
  return wrap;
}

function toggleFolder(node, on) {
  if (on) {
    if (node.isRoot) picker.selected.clear();
    else {
      picker.selected.delete(picker.root);
      for (const s of [...picker.selected]) if (isInside(s, node)) picker.selected.delete(s);
    }
    picker.selected.add(node);
  } else {
    picker.selected.delete(node);
  }
  resetRun();
  syncPicker();
}

function chosenFolders() {
  return [...picker.selected];
}

function syncPicker() {
  for (const n of picker.nodes) {
    const c = covered(n);
    n.cb.checked = picker.selected.has(n) || c;
    n.cb.disabled = c || run.running;
  }
  const chosen = chosenFolders();
  const out = $("picked");
  if (!chosen.length) out.textContent = "Tick the folders you want to copy. Use ▸ to look inside a folder.";
  else if (chosen.includes(picker.root)) out.textContent = "Copying everything in your OneDrive.";
  else out.textContent = `Copying ${chosen.length} folder${chosen.length > 1 ? "s" : ""}: ` +
    chosen.map((n) => pathOf(n).slice(0, -1)).sort().join(", ");
}

async function buildPicker(rootId) {
  picker.root = { id: rootId, isRoot: true, name: "OneDrive" };
  picker.selected = new Set([picker.root]);
  picker.nodes = [];
  const box = $("picker");
  box.replaceChildren(pickerRow(picker.root, 0));
  const kids = await loadFolders(picker.root);
  box.append(...kids.map((k) => pickerRow(k, 0)));
  syncPicker();
}

// ------------------------------------------------------------------------------------ UI

function showError(msg) {
  const box = $("setup-error");
  box.textContent = msg;
  box.hidden = !msg;
  if (msg) box.scrollIntoView({ behavior: "smooth", block: "center" });
}

function fillList(boxId, sumId, listId, items, label) {
  $(boxId).hidden = !items.length;
  $(sumId).textContent = `${items.length} ${label}`;
  const ul = $(listId);
  ul.replaceChildren(...items.slice(0, 2000).map(({ path, why }) => {
    const li = document.createElement("li");
    li.textContent = `${path} — ${why}`;
    return li;
  }));
}

let renderQueued = false;
function render() {
  if (renderQueued) return;
  renderQueued = true;
  requestAnimationFrame(() => {
    renderQueued = false;
    const ready = !!(ms.user && g.email);
    $("step-ms").classList.toggle("done", !!ms.user);
    $("step-g").classList.toggle("done", !!g.email);
    syncPicker();
    $("dest").disabled = !ready || run.running;

    const remaining = run.files.length - run.done;
    const finished = run.scanDone && !run.running && remaining === 0;
    const startBtn = $("start-btn");
    const nothing = !run.running && !run.scope && !picker.selected.size;
    startBtn.disabled = !ready || nothing || finished || (run.running && run.stop);
    startBtn.textContent = !ready ? "Connect both accounts first"
      : nothing ? "Tick at least one folder above"
      : run.running ? (run.stop ? "Pausing after current files…" : "Pause")
      : finished ? "All done"
      : run.scope ? `Resume${run.scanDone ? ` (${remaining} files left)` : ""}` : "Start copying";

    if (!run.scope) { $("progress").hidden = true; return; }
    $("progress").hidden = false;
    const pct = run.total ? (run.sent / run.total) * 100 : finished ? 100 : 0;
    $("bar-fill").style.width = `${Math.min(100, pct)}%`;

    const found = run.scanDone ? "" : ` · still finding files (${run.files.length + run.doneBefore} so far)`;
    let text = `${run.done} of ${run.files.length} files copied · ${human(run.sent)} of ${human(run.total)}${found}`;
    if (run.running) {
      const secs = (Date.now() - run.startedAt) / 1000;
      const rate = (run.sent - run.sentAtStart) / Math.max(secs, 1);
      if (secs > 10 && rate > 0) {
        text += ` · ${human(rate)}/s`;
        if (run.scanDone) text += ` · about ${duration((run.total - run.sent) / rate)} left`;
      }
    } else if (finished) {
      text = `Finished! All ${run.files.length + run.doneBefore} files are in Google Drive in “${$("dest").value}”.`;
    } else if (run.failed.length) {
      text += ` · ${run.failed.length} couldn't be copied (see below). Press Resume to try them again.`;
    }
    if (run.doneBefore && !finished) text += ` · ${run.doneBefore} already copied earlier`;
    $("progress-text").textContent = text;
    $("current").replaceChildren(...[...run.active].map((f) => {
      const li = document.createElement("li");
      li.textContent = `↑ ${f.path}`;
      return li;
    }));
    $("keep-open").hidden = !run.running;
    fillList("failed-box", "failed-sum", "failed-list", run.failed, "files couldn't be copied");
    fillList("skipped-box", "skipped-sum", "skipped-list", run.skipped, "items skipped");
  });
}

async function afterMsConnected() {
  const [me, root] = await Promise.all([
    graph("/me?$select=id,displayName,userPrincipalName"),
    graph("/me/drive/root?$select=id"),
  ]);
  ms.user = me;
  const who = me.displayName || me.userPrincipalName || "your account";
  $("ms-status").innerHTML = "Connected as <strong></strong>";
  $("ms-status").querySelector("strong").textContent = who;
  $("ms-btn").textContent = "Use a different account";
  $("ms-btn").classList.remove("primary");

  await buildPicker(root.id);
  resetRun();
}

async function afterGoogleConnected() {
  const about = await gfetch(`${G_API}/about?fields=user(emailAddress),storageQuota(limit,usage)`);
  g.email = about.user.emailAddress;
  g.quota = about.storageQuota;
  g.save();
  $("g-status").innerHTML = "Connected as <strong></strong>";
  $("g-status").querySelector("strong").textContent = g.email;
  if (g.quota?.limit) {
    $("g-status").append(` · ${human(g.quota.limit - g.quota.usage)} free`);
  }
  $("g-btn").textContent = "Use a different account";
  $("g-btn").classList.remove("primary");
  resetRun();
}

function resetRun() {
  if (run.running) return;
  Object.assign(run, {
    scope: null, files: [], pending: [], cursor: 0, skipped: [], doneBefore: 0, total: 0, sent: 0,
    done: 0, failed: [], scanning: false, scanDone: false, foldersSeen: 0,
    folders: new Map(), newFolders: new Set(), listings: new Map(),
  });
  $("failed-box").hidden = true;
  $("skipped-box").hidden = true;
  render();
}

function wire() {
  $("ms-btn").onclick = async () => {
    showError("");
    try { await ms.signIn(); await afterMsConnected(); }
    catch (e) { showError(`OneDrive sign-in didn't finish: ${e.message}`); }
  };
  $("g-btn").onclick = async () => {
    showError("");
    try { await g.signIn(g.email ? "select_account" : ""); await afterGoogleConnected(); }
    catch (e) { showError(`Google sign-in didn't finish: ${e.message}`); }
  };
  $("dest").oninput = resetRun;
  $("start-btn").onclick = () => {
    if (run.running) { run.stop = true; wake(); render(); }
    else startCopy();
  };
  setInterval(() => { if (run.running) render(); }, 2000);
}

async function boot() {
  wire();
  if (!isSet(CFG.microsoftClientId) || !isSet(CFG.googleClientId)) {
    showError("This site isn't set up yet: the app IDs in config.js still need filling in (see README.md).");
    $("ms-btn").disabled = $("g-btn").disabled = true;
    return;
  }
  await store.open();
  if (!store.db) showError("Your browser is in private mode, so progress can't be saved if this tab closes. It still works.");

  const s = document.createElement("script"); // Google sign-in library
  s.src = "https://accounts.google.com/gsi/client";
  s.async = true;
  s.onload = () => g.init();
  s.onerror = () => showError("Couldn't load Google sign-in. Check your connection or ad blocker, then reload.");
  document.head.append(s);

  // Same tab reloaded: keep the sign-ins.
  ms.load();
  g.load();
  if (ms.refresh) {
    const fresh = ms.token && Date.now() < ms.expires
      ? Promise.resolve()
      : ms.tokenRequest({ grant_type: "refresh_token", refresh_token: ms.refresh });
    fresh.then(afterMsConnected).catch(() => { Object.assign(ms, { token: null, refresh: null }); sessionStorage.removeItem("ms"); });
  }
  if (g.token && Date.now() < g.expires) afterGoogleConnected().catch(() => sessionStorage.removeItem("g"));
}

// Exposed only so the page can be tested with fake services.
window.__od2gd = { ms, g, run, store, copyFile, startCopy, gfetch, graph };

boot();
