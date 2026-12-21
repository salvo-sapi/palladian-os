/**
 * PALLADIAN OS — starter script (paste this once, it never needs to change).
 *
 * The real app lives in GitHub: app/Index.html (the screens) and app/server.js (reads and writes the Sheet).
 * This script downloads the latest version from there, so updates go live without copy-paste or redeploy.
 *
 * Settings (Project Settings ⚙ → Script Properties), all optional:
 *   GITHUB_TOKEN   only if the repository is private: a fine-grained token with read-only "Contents" access to it
 *   GITHUB_REPO    defaults to salvo-sapi/palladian-os
 *   GITHUB_BRANCH  defaults to main
 *
 * Open the app with ?refresh=1 at the end of its address to load a new version immediately
 * (otherwise it checks GitHub every 5 minutes). If GitHub can't be reached, the last good version keeps running.
 */

const FRESH_SECONDS = 300;      // how often to look for a new version

function doGet(e) {
  if (e && e.parameter && e.parameter.refresh) clearAppCache_();
  let html;
  try { html = appFile_('app/Index.html'); }
  catch (err) {
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">PALLADIAN OS couldn\'t load from GitHub: ' +
      String(err.message || err).replace(/</g, '&lt;') + '</p>').setTitle('Palladian OS');
  }
  return HtmlService.createHtmlOutput(html)
    .setTitle('Palladian OS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// The only function the app calls: api('getData', []), api('saveTrackFull', [...]), and so on.
function api(name, args) {
  const app = server_();
  if (typeof name !== 'string' || /_$/.test(name) || name === 'doGet' || typeof app[name] !== 'function') {
    throw new Error('Unknown action: ' + name);
  }
  return app[name].apply(null, args || []);
}

// Google only asks for the permissions it sees named in this file, and the app's code arrives from GitHub later.
// This function is never run: it just tells Google the app reads and writes this Sheet.
function permissions_() {
  SpreadsheetApp.getActiveSpreadsheet();
  LockService.getScriptLock();
}

/* ---------- loading the app from GitHub ---------- */

let SERVER_ = null;
function server_() {
  if (SERVER_) return SERVER_;
  const code = appFile_('app/server.js');
  // Every top-level function in server.js becomes callable through api().
  const names = [];
  code.replace(/^function\s+([A-Za-z_$][\w$]*)\s*\(/gm, function (m, n) { names.push(n); return m; });
  const exportsList = names.map(function (n) { return JSON.stringify(n) + ':' + n; }).join(',');
  SERVER_ = new Function(code + '\n;return {' + exportsList + '};')();
  return SERVER_;
}

function appFile_(path) {
  const cache = CacheService.getScriptCache();
  const fresh = getChunks_(cache, 'fresh:' + path);
  if (fresh !== null) return fresh;
  try {
    const text = fetchFromGitHub_(path);
    putChunks_(cache, 'fresh:' + path, text, FRESH_SECONDS);
    saveBackup_(path, text);
    return text;
  } catch (err) {
    const backup = loadBackup_(path);
    if (backup !== null) { putChunks_(cache, 'fresh:' + path, backup, 60); return backup; }
    throw err;
  }
}

// Tries raw.githubusercontent.com first (no request limit for Google's shared servers), then the GitHub API,
// each twice. A token (Script Properties → GITHUB_TOKEN) is only needed if the repository is private.
function fetchFromGitHub_(path) {
  const props = PropertiesService.getScriptProperties();
  const repo = props.getProperty('GITHUB_REPO') || 'salvo-sapi/palladian-os';
  const branch = props.getProperty('GITHUB_BRANCH') || 'main';
  const token = props.getProperty('GITHUB_TOKEN');
  const auth = token ? { Authorization: 'Bearer ' + token } : {};
  const sources = [
    { url: 'https://raw.githubusercontent.com/' + repo + '/' + branch + '/' + path + '?t=' + Date.now(), headers: auth },
    { url: 'https://api.github.com/repos/' + repo + '/contents/' + path + '?ref=' + encodeURIComponent(branch),
      headers: Object.assign({ Accept: 'application/vnd.github.raw+json', 'User-Agent': 'palladian-os' }, auth) }
  ];
  let last = '';
  for (let attempt = 0; attempt < 2; attempt++) {
    for (let i = 0; i < sources.length; i++) {
      try {
        const res = UrlFetchApp.fetch(sources[i].url, { headers: sources[i].headers, muteHttpExceptions: true });
        if (res.getResponseCode() === 200) return res.getContentText('UTF-8');
        last = 'GitHub answered ' + res.getResponseCode() + ' for ' + path;
      } catch (e) { last = String(e.message || e); }
    }
    Utilities.sleep(800);
  }
  throw new Error(last);
}

// The last good version is kept inside the script (Script Properties, in small pieces: each may hold at most 9 KB),
// so the app keeps working even if GitHub can't be reached for a while. Only rewritten when it changes.
function saveBackup_(path, text) {
  const props = PropertiesService.getScriptProperties();
  const key = 'APP:' + path, sig = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8));
  if (props.getProperty(key + ':sig') === sig) return;
  const size = 3000, parts = {};
  let n = 0;
  for (let i = 0; i < text.length; i += size) parts[key + ':' + (n++)] = text.slice(i, i + size);
  parts[key + ':n'] = String(n); parts[key + ':sig'] = sig;
  try { props.setProperties(parts, false); } catch (e) { /* storage full: the cache still covers short outages */ }
}
function loadBackup_(path) {
  const props = PropertiesService.getScriptProperties(), key = 'APP:' + path, n = Number(props.getProperty(key + ':n'));
  if (!n) return null;
  let out = '';
  for (let i = 0; i < n; i++) { const v = props.getProperty(key + ':' + i); if (v == null) return null; out += v; }
  return out;
}

// The script cache holds at most 100 KB per entry, so bigger files are stored in pieces.
function putChunks_(cache, key, text, seconds) {
  const size = 90000, parts = {};
  let n = 0;
  for (let i = 0; i < text.length; i += size) parts[key + ':' + (n++)] = text.slice(i, i + size);
  parts[key + ':n'] = String(n);
  try { cache.putAll(parts, seconds); } catch (e) { /* too big for the cache: it's simply fetched again next time */ }
}
function getChunks_(cache, key) {
  const n = Number(cache.get(key + ':n'));
  if (!n) return null;
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(key + ':' + i);
  const got = cache.getAll(keys);
  let out = '';
  for (let i = 0; i < n; i++) { if (got[keys[i]] == null) return null; out += got[keys[i]]; }
  return out;
}
function clearAppCache_() {
  const cache = CacheService.getScriptCache();
  ['app/Index.html', 'app/server.js'].forEach(function (p) {
    const k = 'fresh:' + p, n = Number(cache.get(k + ':n')) || 0, keys = [k + ':n'];
    for (let i = 0; i < n; i++) keys.push(k + ':' + i);
    cache.removeAll(keys);
  });
}
