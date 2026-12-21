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
 * (otherwise it checks GitHub every 5 minutes).
 */

const FRESH_SECONDS = 300;      // how often to look for a new version
const BACKUP_SECONDS = 21600;   // keep the last good version for 6 hours, in case GitHub can't be reached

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
    putChunks_(cache, 'backup:' + path, text, BACKUP_SECONDS);
    return text;
  } catch (err) {
    const backup = getChunks_(cache, 'backup:' + path);
    if (backup !== null) return backup;
    throw err;
  }
}

function fetchFromGitHub_(path) {
  const props = PropertiesService.getScriptProperties();
  const repo = props.getProperty('GITHUB_REPO') || 'salvo-sapi/palladian-os';
  const branch = props.getProperty('GITHUB_BRANCH') || 'main';
  const token = props.getProperty('GITHUB_TOKEN');
  const url = 'https://api.github.com/repos/' + repo + '/contents/' + path + '?ref=' + encodeURIComponent(branch);
  const headers = { Accept: 'application/vnd.github.raw+json', 'User-Agent': 'palladian-os' };
  if (token) headers.Authorization = 'Bearer ' + token;
  const res = UrlFetchApp.fetch(url, { headers: headers, muteHttpExceptions: true });
  const status = res.getResponseCode();
  if (status !== 200) {
    throw new Error('GitHub answered ' + status + ' for ' + path +
      (status === 404 ? ' (is the repository private? then add GITHUB_TOKEN in Script Properties)' : ''));
  }
  return res.getContentText('UTF-8');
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
