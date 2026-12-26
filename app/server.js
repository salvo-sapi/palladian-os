/**
 * Palladian OS — web app on top of the PALLADIAN OS Google Sheet.
 * Version 3.0: Home, Finances, Gigs, Music (Overview, Discography, Demos), Contacts and Balance.
 * Music reads Releases, Tracks, Tracklists and Splits; releases and tracks are read-only in the app, demos are editable.
 * Settle-ups are Money rows with Type = Settle-up.
 *
 * Install: in the Sheet, Extensions > Apps Script. Paste this into Code.gs,
 * add an HTML file called "Index" with the other file, then Deploy > New deployment > Web app.
 */

const TZ = () => SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();

// The page itself is served by setup/Code.gs (the starter script), which loads this file from GitHub.

/* ---------- helpers ---------- */

// The Money tab was renamed "Finances": either name works, so the app keeps running before and after the rename.
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = name === 'Money' ? (ss.getSheetByName('Finances') || ss.getSheetByName('Money')) : ss.getSheetByName(name);
  if (!sh) throw new Error('Tab "' + name + '" not found in the Sheet.');
  return sh;
}

// Map header text -> 0-based column index, so the app keeps working if columns move.
function headers_(sh) {
  const row = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const map = {};
  row.forEach(function (h, i) { map[String(h).trim()] = i; });
  return map;
}

function col_(map, name) {
  if (map[name] === undefined) throw new Error('Column "' + name + '" not found.');
  return map[name];
}

function iso_(d) {
  return d instanceof Date ? Utilities.formatDate(d, TZ(), 'yyyy-MM-dd') : '';
}

function toDate_(isoString) {
  const p = String(isoString).split('-').map(Number);
  if (p.length !== 3 || !p[0] || !p[1] || !p[2]) throw new Error('Please choose a valid date.');
  return new Date(p[0], p[1] - 1, p[2]);
}

function num_(v) {
  const n = Number(v);
  return isFinite(n) ? n : 0;
}

// First empty row below the header, judged by one column (formulas elsewhere don't count).
function firstEmptyRow_(sh, colIndex0, startRow) {
  startRow = startRow || 2;
  const max = sh.getMaxRows();
  if (max < startRow) return startRow;
  const vals = sh.getRange(startRow, colIndex0 + 1, max - startRow + 1, 1).getValues();
  let last = -1;
  for (let i = 0; i < vals.length; i++) if (vals[i][0] !== '' && vals[i][0] !== null) last = i;
  return startRow + last + 1;
}

/* ---------- read everything the app needs ---------- */

// One trip instead of two: run a save, then send the fresh data back in the same call.
function saveAndLoad(method, args) {
  const fns = { addEntry: addEntry, addRecord: addRecord, addSettle: addSettle, addSplitPair: addSplitPair, deleteEntry: deleteEntry,
    deleteRecord: deleteRecord, deleteSplitPair: deleteSplitPair, saveSetlist: saveSetlist, saveTrackFull: saveTrackFull,
    updateEntry: updateEntry, updateRecord: updateRecord, updateSplitPair: updateSplitPair, bulkUpdate: bulkUpdate,
    merchSale: merchSale, merchBuy: merchBuy, merchUndo: merchUndo };
  if (!fns[method]) throw new Error('Unknown action: ' + method);
  const result = fns[method].apply(null, args || []);
  return { result: result, data: getData() };
}

function getData() {
  const settings = sheet_('Settings');
  const sm = headers_(settings);
  const sRows = Math.max(settings.getLastRow() - 1, 0);
  const sVals = sRows ? settings.getRange(2, 1, sRows, settings.getLastColumn()).getValues() : [];
  const pick = function (name) {
    if (sm[name] === undefined) return [];
    return sVals.map(function (r) { return String(r[sm[name]]).trim(); }).filter(String);
  };

  const subs = {};
  if (sm['Subcategories'] !== undefined && sm['Belongs to'] !== undefined) {
    sVals.forEach(function (r) {
      const s = String(r[sm['Subcategories']]).trim();
      const b = String(r[sm['Belongs to']]).trim();
      if (s && b) (subs[b] = subs[b] || []).push(s);
    });
  }

  // Money rows
  const money = sheet_('Money');
  const mm = headers_(money);
  const mRows = Math.max(money.getLastRow() - 1, 0);
  const mVals = mRows ? money.getRange(2, 1, mRows, money.getLastColumn()).getValues() : [];
  const rows = [];
  mVals.forEach(function (r, i) {
    const date = r[col_(mm, 'Date')];
    const desc = r[col_(mm, 'Description')];
    if (!date && !desc) return;
    rows.push({
      row: i + 2,
      date: iso_(date),
      type: String(r[col_(mm, 'Type')]),
      cat: String(r[col_(mm, 'Category')]),
      sub: String(r[col_(mm, 'Subcategory')]),
      desc: String(desc),
      vendor: String(r[col_(mm, 'Vendor / payer')]),
      gabri: num_(r[col_(mm, 'Gabri (€)')]),
      salvo: num_(r[col_(mm, 'Salvo (€)')]),
      related: String(r[col_(mm, 'Related to')]),
      link: String(r[col_(mm, 'Link (receipt / proof)')]),
      notes: String(r[col_(mm, 'Notes')]),
      original: mm['Original amount'] === undefined ? '' : String(r[mm['Original amount']] || ''),
      // Status: empty or "Complete" = the money moved; "Pending" = expected / to pay, with an optional due date
      status: mm['Status'] === undefined ? '' : (function (x) { return x === 'Pending' || x === 'To check' ? x : 'Complete'; })(String(r[mm['Status']] || '').trim()),
      due: mm['Due date'] === undefined ? '' : iso_(r[mm['Due date']]),
      // Out of balance: counts in the totals, but not in what Gabri and Salvo owe each other
      nobal: mm['Out of balance'] !== undefined && /^(yes|true)$/i.test(String(r[mm['Out of balance']]).trim())
    });
  });

  // Balance (calculated by the Sheet itself)
  const bal = sheet_('Balance');
  const b = bal.getRange('A3:C8').getValues();
  // Settle-ups are Money rows with Type = Settle-up; the amount sits in the payer's column.
  const settle = rows.filter(function (r) { return r.type === 'Settle-up'; }).map(function (r) {
    const fromSalvo = r.salvo > 0;
    return { row: r.row, date: r.date, from: fromSalvo ? 'Salvo' : 'Gabri', to: fromSalvo ? 'Gabri' : 'Salvo', amount: r.salvo + r.gabri, note: r.notes || r.desc };
  });

  return {
    cats: pick('Categories'),
    subs: subs,
    related: pick('Related to (auto)'),
    rows: rows,
    balance: {
      result: String(b[5][1]),
      salvo: { paid: num_(b[1][1]), received: num_(b[2][1]), sent: num_(b[3][1]), got: num_(b[4][1]) },
      gabri: { paid: num_(b[1][2]), received: num_(b[2][2]), sent: num_(b[3][2]), got: num_(b[4][2]) }
    },
    settle: settle,
    tables: TABLES.map(readTable_),
    stats: readStats_(),
    sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl()
  };
}

// Latest Songstats copy (Stats tab) and the row before it, plus the newest platform numbers.
function readStats_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('Stats');
  if (!sh || sh.getLastRow() < 2) return null;
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues().filter(function (r, i) { return i === 0 || r[0] !== ''; });
  if (v.length < 2) return null;
  const out = { cols: v[0].map(String), last: v[v.length - 1].map(cell_), prev: v.length > 2 ? v[v.length - 2].map(cell_) : null, platforms: [] };
  const ps = ss.getSheetByName('Stats by platform');
  if (ps && ps.getLastRow() > 1) {
    const pv = ps.getRange(2, 1, ps.getLastRow() - 1, 5).getValues().filter(function (r) { return r[0] !== ''; });
    const newest = pv.reduce(function (m, r) { const d = iso_(r[0]); return d > m ? d : m; }, '');
    out.platforms = pv.filter(function (r) { return iso_(r[0]) === newest; }).map(function (r) { return { platform: String(r[1]), metric: String(r[2]), value: r[3], note: String(r[4]) }; });
    const before = pv.reduce(function (m, r) { const d = iso_(r[0]); return d < newest && d > m ? d : m; }, '');
    out.prevPlatforms = before ? pv.filter(function (r) { return iso_(r[0]) === before; }).map(function (r) { return { platform: String(r[1]), metric: String(r[2]), value: r[3] }; }) : [];
  }
  return out;
}

/* ---------- write ---------- */

// Check and write one Money row. The automatic Total column is never touched.
function writeRow_(money, mm, row, e) {
  if (['Income', 'Expense', 'Settle-up'].indexOf(e.type) < 0) throw new Error('Choose Expense, Income or Settle-up.');
  if (!e.cat && e.type !== 'Settle-up') throw new Error('Choose a category.');
  const g = num_(e.gabri), s = num_(e.salvo);
  if (g < 0 || s < 0) throw new Error('Amounts can\'t be negative.');
  if (g + s <= 0) throw new Error('Enter an amount for Gabri, Salvo or both.');
  if (e.type === 'Settle-up' && g > 0 && s > 0) throw new Error('A settle-up goes one way: fill in only the person who paid.');
  const isSettle = e.type === 'Settle-up';
  const values = {
    'Date': toDate_(e.date),
    'Type': e.type,
    'Category': isSettle ? '' : (e.cat || ''),
    'Subcategory': isSettle ? '' : (e.sub || ''),
    'Description': e.desc || (isSettle ? (g ? 'Gabri → Salvo' : 'Salvo → Gabri') : ''),
    'Vendor / payer': isSettle ? '' : (e.vendor || ''),
    'Gabri (€)': g || '',
    'Salvo (€)': s || '',
    'Related to': isSettle ? '' : (e.related || ''),
    'Link (receipt / proof)': e.link || '',
    'Notes': e.notes || '',
    'Status': e.status === 'To check' ? 'To check' : !isSettle && e.status === 'Pending' ? 'Pending' : 'Complete',
    'Due date': !isSettle && e.status === 'Pending' && e.due ? toDate_(e.due) : '',
    'Out of balance': !isSettle && e.nobal ? 'Yes' : ''
  };
  Object.keys(values).forEach(function (h) {
    if (mm[h] !== undefined) money.getRange(row, mm[h] + 1).setValue(values[h]);
  });
}

// Make sure the row still holds the entry the app showed, so a sort or edit in the Sheet can't make us change the wrong row.
function checkRow_(money, mm, row, orig) {
  row = Number(row);
  if (!row || row < 2 || row > money.getMaxRows()) throw new Error('This entry no longer exists. Reload the app.');
  const r = money.getRange(row, 1, 1, money.getLastColumn()).getValues()[0];
  const same = iso_(r[col_(mm, 'Date')]) === orig.date &&
    String(r[col_(mm, 'Description')]) === String(orig.desc) &&
    Math.abs(num_(r[col_(mm, 'Gabri (€)')]) - num_(orig.gabri)) < 0.005 &&
    Math.abs(num_(r[col_(mm, 'Salvo (€)')]) - num_(orig.salvo)) < 0.005;
  if (!same) throw new Error('This entry was changed in the Sheet meanwhile. Reload the app and try again.');
  return row;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function addEntry(e) {
  return withLock_(function () {
    const money = sheet_('Money');
    const mm = headers_(money);
    const row = firstEmptyRow_(money, col_(mm, 'Date'));
    if (row > money.getMaxRows()) money.insertRowsAfter(money.getMaxRows(), 100);
    vendorCompany_(e);
    writeRow_(money, mm, row, e);
    syncGigStatus_(e);
    SpreadsheetApp.flush();
    return true;
  });
}

// An income linked to a gig moves the gig along: pending → "Invoice sent", complete → "Paid".
function syncGigStatus_(e) {
  if (!e || e.type !== 'Income' || !/^Gig: /.test(String(e.related || ''))) return;
  const sh = sheet_('Gigs'), h = headers_(sh), last = sh.getLastRow(); if (last < 2 || h.Gig === undefined || h.Status === undefined) return;
  const label = String(e.related).replace(/^Gig: /, '').trim();
  const gigs = sh.getRange(2, h.Gig + 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < gigs.length; i++) {
    if (String(gigs[i][0]).trim() !== label) continue;
    const cell = sh.getRange(i + 2, h.Status + 1), cur = String(cell.getValue()).trim();
    if (e.status === 'Pending') { if (['', 'Offer', 'Negotiation', 'Confirmed', 'Played'].indexOf(cur) > -1) cell.setValue('Invoice sent'); }
    else if (['Confirmed', 'Played', 'Invoice sent'].indexOf(cur) > -1) cell.setValue('Paid');
    return;
  }
}

function updateEntry(row, orig, e) {
  return withLock_(function () {
    const money = sheet_('Money');
    const mm = headers_(money);
    if (!orig || typeof orig !== 'object' || orig.vendor === undefined || String(orig.vendor).trim() !== String(e.vendor || '').trim()) vendorCompany_(e);
    writeRow_(money, mm, checkRow_(money, mm, row, orig), e);
    syncGigStatus_(e);
    SpreadsheetApp.flush();
    return true;
  });
}

// A new vendor / payer becomes a company, unless it's already a company (or one of its other names), a person or an artist.
function vendorCompany_(e) {
  const n = String(e && e.vendor || '').trim(); if (!n || e.type === 'Settle-up') return;
  const has = function (tab, cols) { const sh = sheet_(tab); if (!sh || sh.getLastRow() < 2) return false; const h = headers_(sh);
    return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().some(function (r) {
      return cols.some(function (c) { return h[c] !== undefined && String(r[h[c]] || '').split(c === 'Also known as' ? ',' : '\u0000').some(function (x) { return akaClean_(x).toLowerCase() === n.toLowerCase(); }); }); }); };
  if (has('Companies', ['Company', 'Also known as']) || has('Contacts', ['Name']) || has('Artists', ['Artist', 'Also known as'])) return;
  addNames_([{ tab: 'Companies', name: n, note: 'Added from Finances' }]);
}

function deleteEntry(row, orig) {
  return withLock_(function () {
    const money = sheet_('Money');
    const mm = headers_(money);
    money.deleteRow(checkRow_(money, mm, row, orig));
    SpreadsheetApp.flush();
    return true;
  });
}

function addSettle(s) {
  const people = ['Salvo', 'Gabri'];
  if (people.indexOf(s.from) < 0 || people.indexOf(s.to) < 0 || s.from === s.to) throw new Error('Choose who paid whom.');
  const amount = num_(s.amount);
  if (amount <= 0) throw new Error('Enter an amount above zero.');
  // Recorded in Money: Type = Settle-up, amount in the column of whoever paid.
  return addEntry({
    type: 'Settle-up', date: s.date,
    gabri: s.from === 'Gabri' ? amount : 0,
    salvo: s.from === 'Salvo' ? amount : 0,
    desc: s.from + ' → ' + s.to, notes: s.note || ''
  });
}

/* ---------- generic tabs: Gigs, Tracks, Releases, Splits, Contacts ---------- */

const TABLES = ['Gigs', 'Tracks', 'Releases', 'Tracklists', 'Splits', 'Credits', 'Setlists', 'Artists', 'Companies', 'Roles', 'Contacts', 'Projects', 'Merch', 'Merch log', 'Vinyl'];
// The column that names each row: renaming it carries the new name everywhere it's used.
const KEY_COL = { Artists: 'Artist', Companies: 'Company', Contacts: 'Name', Projects: 'Project' };

function cell_(v) {
  if (v instanceof Date) return iso_(v);
  return v;
}

// Reads a tab: its columns (with dropdown options and types taken from row 2) and its rows.
function readTable_(name) {
  const sh = sheet_(name);
  const lastCol = sh.getLastColumn();
  const head = sh.getRange(1, 1, 1, lastCol);
  const headers = head.getValues()[0].map(function (h) { return String(h).trim(); });
  const formulas = head.getFormulas()[0];
  const cols = headers.map(function (h, i) { return { name: h, auto: !!formulas[i] }; });

  if (sh.getMaxRows() >= 2) {
    const r2 = sh.getRange(2, 1, 1, lastCol);
    // A column whose first row is a formula (e.g. Merch "Stock (auto)") is worked out by the Sheet: never written.
    r2.getFormulas()[0].forEach(function (f, i) { if (f) cols[i].auto = true; });
    const dvs = r2.getDataValidations()[0];
    const fmts = r2.getNumberFormats()[0];
    const C = SpreadsheetApp.DataValidationCriteria;
    dvs.forEach(function (v, i) {
      if (fmts[i] && fmts[i].indexOf('%') > -1) cols[i].fmt = 'percent';
      else if (fmts[i] && fmts[i].indexOf('€') > -1) cols[i].fmt = 'euro';
      if (!v) return;
      const t = v.getCriteriaType(), a = v.getCriteriaValues();
      if (t === C.VALUE_IN_RANGE) cols[i].options = a[0].getValues().map(function (r) { return String(r[0]).trim(); }).filter(String);
      else if (t === C.VALUE_IN_LIST) cols[i].options = a[0].map(String);
      else if (t === C.CHECKBOX) cols[i].type = 'bool';
      else if (t === C.DATE_IS_VALID_DATE || String(t).indexOf('DATE') === 0) cols[i].type = 'date';
      else if (String(t).indexOf('NUMBER') === 0) cols[i].type = 'number';
    });
  }

  const n = Math.max(sh.getLastRow() - 1, 0);
  const vals = n ? sh.getRange(2, 1, n, lastCol).getValues() : [];
  const rows = [];
  vals.forEach(function (r, i) {
    r.forEach(function (v, j) { if (v instanceof Date && !cols[j].type) cols[j].type = 'date'; });
    const empty = r.every(function (v, j) { return cols[j].auto || v === '' || v === null || v === false; });
    if (!empty) rows.push({ row: i + 2, v: r.map(cell_) });
  });
  return { name: name, cols: cols, rows: rows };
}

function table_(name) {
  if (TABLES.indexOf(name) < 0) throw new Error('Unknown tab: ' + name);
  return readTable_(name);
}

function writeRecord_(sh, cols, row, values) {
  cols.forEach(function (c, j) {
    if (c.auto || !(c.name in values)) return;
    let v = values[c.name];
    if (c.type === 'bool') v = !!v;
    else if (v === '' || v === null || v === undefined) v = '';
    else if (c.type === 'date') v = toDate_(v);
    else if (c.type === 'number' || c.fmt === 'euro' || c.fmt === 'percent') {
      const num = Number(v);
      if (!isFinite(num)) throw new Error('"' + c.name + '" must be a number.');
      v = num;
    }
    sh.getRange(row, j + 1).setValue(v);
  });
}

function checkRecord_(sh, t, row, orig) {
  row = Number(row);
  if (!row || row < 2 || row > sh.getMaxRows()) throw new Error('This item no longer exists. Reload the app.');
  const cur = sh.getRange(row, 1, 1, t.cols.length).getValues()[0].map(cell_);
  const same = t.cols.every(function (c, j) {
    if (c.auto) return true;
    const a = cur[j], b = orig[j];
    if (typeof a === 'number' || typeof b === 'number') return Math.abs(num_(a) - num_(b)) < 0.0005;
    if (typeof a === 'boolean' || typeof b === 'boolean') return !!a === !!b;
    return String(a == null ? '' : a) === String(b == null ? '' : b);
  });
  if (!same) throw new Error('This item was changed in the Sheet meanwhile. Reload the app and try again.');
  return row;
}

function addRecord(name, values) {
  return withLock_(function () {
    const t = table_(name), sh = sheet_(name);
    const key = t.cols.findIndex(function (c) { return !c.auto; });
    const row = firstEmptyRow_(sh, key);
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
    recordNames_(name, values);
    writeRecord_(sh, t.cols, row, values);
    if (name === 'Gigs') { addGigContacts_(values); gigCoords_(sh, row, values); }
    if (name === 'Tracks') defaultCredits_(values.Title, values.Artist, values['Remix by'], values.Status);
    SpreadsheetApp.flush();
    return true;
  });
}

// Default credits for PALLADIAN songs (PALLADIAN first in Artist) and PALLADIAN remixes of other artists' songs:
//   Produced by PALLADIAN · Written by Gabriele & Salvatore (originals only, not remixes) · Mixed by Gabriele & Salvatore (released songs only).
// Remixes of our songs by other artists get nothing. A role that already has credits on the song is left alone.
function defaultCredits_(title, artist, remixBy, status) {
  title = String(title || '').trim(); if (!title) return;
  const first = String(artist || 'PALLADIAN').split(',')[0].trim().toLowerCase() || 'palladian';
  const rx = String(remixBy || '').trim(), ourRemix = /^palladian$/i.test(rx);
  if (rx && !ourRemix) return;
  if (first !== 'palladian' && !ourRemix) return;
  const GS = ['Gabriele Mariotti', 'Salvatore Sapienza'], want = [['Produced by', ['PALLADIAN']]];
  if (!ourRemix) want.push(['Written by', GS]);
  if (/released/i.test(String(status || ''))) want.push(['Mixed by', GS]);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Credits'); if (!sh) return;
  const h = headers_(sh), last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues() : [];
  const has = function (role) { return rows.some(function (r) { return String(r[h['Track']]).trim().toLowerCase() === title.toLowerCase() && String(r[h['Role']]) === role; }); };
  const width = sh.getLastColumn(), out = [];
  want.forEach(function (w) { if (has(w[0])) return; w[1].forEach(function (n) { const row = new Array(width).fill(''); row[h['Track']] = title; row[h['Role']] = w[0]; row[h['Name']] = n; out.push(row); }); });
  if (!out.length) return;
  const start = firstEmptyRow_(sh, h['Track']);
  if (start + out.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), out.length + 50);
  sh.getRange(start, 1, out.length, width).setValues(out);
}

// A promoter or venue contact typed on a gig who isn't in Contacts yet is added there with that role.
// Puts a gig on the map: when the place changed (or there is no pin yet) and nobody typed coordinates,
// look up the venue in its city; with no venue, or if the venue isn't found, use the city itself.
function gigCoords_(sh, row, changed) {
  try {
    const h = headers_(sh); if (h.Coordinates === undefined) return;
    const get = function (k) { return h[k] === undefined ? '' : String(sh.getRange(row, h[k] + 1).getDisplayValue()).trim(); };
    const placeChanged = ['Venue', 'City', 'Country'].some(function (k) { return k in changed; });
    if ('Coordinates' in changed) return;
    if (get('Coordinates') && !placeChanged) return;
    const venue = get('Venue').replace(/\?+/g, '').trim(), city = get('City'), country = get('Country');
    if (!city && !country) return;
    const geo = Maps.newGeocoder();
    const look = function (q) { const res = geo.geocode(q); return res && res.status === 'OK' && res.results.length ? res.results[0].geometry.location : null; };
    const where = [city, country].filter(String).join(', ');
    const loc = (venue && look(venue + ', ' + where)) || look(where);
    if (loc) sh.getRange(row, h.Coordinates + 1).setValue(loc.lat.toFixed(5) + ', ' + loc.lng.toFixed(5));
  } catch (e) { /* the map just skips this gig */ }
}

// Artists and labels typed on a release or song that aren't in the Sheet yet get added (the app has already
// asked about likely typos). Runs before the row is written, so a new label passes the Label dropdown check.
function splitNames_(v) { return String(v || '').split(/\s*,\s*|\s+&\s+|\s+feat\.?\s+|\s+x\s+/i).map(function (x) { return x.trim(); }).filter(Boolean); }
// The artist itself as label (PALLADIAN, "PINES and Akacia") is a self-release: no label company is created.
function selfRelease_(l) {
  if (/^self[- ]?releas/i.test(l)) return true;
  const sh = sheet_('Artists'), hh = sh ? headers_(sh) : {}, h = hh.Artist, ak = hh['Also known as'], last = sh ? sh.getLastRow() : 0;
  const names = {}; if (h !== undefined && last > 1) sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues().forEach(function (r) {
    names[String(r[h]).trim().toLowerCase()] = 1;
    if (ak !== undefined) String(r[ak] || '').split(',').forEach(function (x) { x = akaClean_(x); if (x) names[x.toLowerCase()] = 1; });
  });
  const parts = String(l).split(/\s*(?:,|&|\band\b|\bx\b|\bfeat\.?)\s*/i).filter(String);
  return parts.length > 0 && parts.every(function (p) { p = p.trim().toLowerCase(); return p === 'palladian' || names[p]; });
}
function recordNames_(name, values) {
  const add = [];
  if (name === 'Releases') {
    splitNames_(values.Artist).forEach(function (n) { add.push({ tab: 'Artists', name: n, role: 'Collaborator', note: 'Added from the release ' + (values.Title || '') }); });
    // a self-release lists artists as the label ("PALLADIAN, Jeremy Ragheb"): that isn't a new label
    const lab = String(values.Label || '').trim();
    if (lab && !selfRelease_(lab)) add.push({ tab: 'Labels', name: lab, note: 'Added from the release ' + (values.Title || '') });
  }
  if (name === 'Tracks') {
    splitNames_(values.Artist).forEach(function (n) { add.push({ tab: 'Artists', name: n, role: 'Collaborator', note: 'Added from the song ' + (values.Title || '') }); });
    splitNames_(values['Remix by']).forEach(function (n) { add.push({ tab: 'Artists', name: n, role: 'Remixer', note: 'Added from the song ' + (values.Title || '') }); });
  }
  if (name === 'Projects' && values.Partner) {
    // a partner already known as an artist or label stays there; anyone else goes to Contacts
    const n = String(values.Partner).trim(), known = function (tab, col) { try { const sh = sheet_(tab), h = headers_(sh)[col], last = sh.getLastRow();
      return h !== undefined && last > 1 && sh.getRange(2, h + 1, last - 1, 1).getValues().some(function (r) { return String(r[0]).split(col === 'Also known as' ? ',' : '\u0000').some(function (x) { return akaClean_(x).toLowerCase() === n.toLowerCase(); }); }); } catch (e) { return false; } };
    if (n && !known('Artists', 'Artist') && !known('Artists', 'Also known as') && !known('Companies', 'Company') && !known('Companies', 'Also known as') && !known('Contacts', 'Name')) add.push({ tab: 'Companies', name: n, type: values.Type === 'Brand deal' ? 'Brand' : '', note: 'Added from the project ' + (values.Project || '') });
  }
  // A person linked in Roles is a real person: make sure they're in Contacts.
  if (name === 'Roles' && values.Person) {
    const r = String(values.Role || ''), map = { Member: 'Artist', Performer: 'Performer', Manager: 'Manager', 'Label manager': 'Label manager', Promoter: 'Promoter', Booker: 'Booker', Engineer: 'Engineer' };
    add.push({ tab: 'Contacts', name: values.Person, role: map[r] || '', note: 'Added from Roles (' + r + (values.At ? ' · ' + values.At : '') + ')' });
    // The place they work at gets its own page too: a band (Member) goes to Artists, anything else to Companies.
    const at = String(values.At || '').trim();
    if (at) {
      const has = function (tab, col) { try { const sh = sheet_(tab), h = headers_(sh)[col], last = sh.getLastRow();
        return h !== undefined && last > 1 && sh.getRange(2, h + 1, last - 1, 1).getValues().some(function (x) { return String(x[0]).split(col === 'Also known as' ? ',' : '\u0000').some(function (y) { return akaClean_(y).toLowerCase() === at.toLowerCase(); }); }); } catch (e) { return false; } };
      if (!has('Artists', 'Artist') && !has('Artists', 'Also known as') && !has('Companies', 'Company') && !has('Companies', 'Also known as'))
        add.push(r === 'Member' ? { tab: 'Artists', name: at, role: '', note: '' } : { tab: 'Companies', name: at, type: r === 'Promoter' ? 'Promoter' : r === 'Label manager' ? 'Label' : '', note: 'Added from Roles (' + values.Person + ' · ' + r + ')' });
    }
  }
  if (add.length) addNames_(add);
}

function addGigContacts_(values) {
  const gig = [values['Gig name'], values.Venue].filter(Boolean).join(' · ');
  const add = [];
  if (values.Promoter) add.push({ tab: 'Companies', name: values.Promoter, type: 'Promoter', note: 'Added from the gig ' + gig });
  if (values['Promoter contact']) add.push({ tab: 'Contacts', name: values['Promoter contact'], role: 'Promoter', at: values.Promoter || '', note: 'Added from the gig ' + gig });
  if (values['Venue contact']) add.push({ tab: 'Contacts', name: values['Venue contact'], role: 'Venue manager', at: values.Venue || '', note: 'Added from the gig ' + gig });
  addNames_(add);
  // Artists in "With" get their own artist page: new names go to the Artists tab.
  if (values.With) addNames_(String(values.With).split(/\s*,\s*|\s+&\s+/).filter(String).map(function (n) {
    return { tab: 'Artists', name: n, role: 'Played with', note: '' };
  }));
}

// One line in Roles (person · role · at), unless it's already there.
function addRole_(person, role, at) {
  const sh = sheet_('Roles'); if (!sh) return;
  const h = headers_(sh), last = sh.getLastRow(), k = function (x) { return String(x || '').trim().toLowerCase(); };
  if (last > 1 && sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues().some(function (r) { return k(r[h.Person]) === k(person) && k(r[h.Role]) === k(role) && k(r[h.At]) === k(at); })) return;
  const t = table_('Roles'), row = firstEmptyRow_(sh, h.Person);
  writeRecord_(sh, t.cols, row, { Person: person, Role: role, At: at });
}

// Two values from the Sheet / the app are the same (numbers within rounding, empty = empty, text trimmed).
function sameCell_(a, b) {
  const ea = a === '' || a == null, eb = b === '' || b == null;
  if (ea || eb) return ea && eb;
  if (typeof a === 'boolean' || typeof b === 'boolean') return String(a).toLowerCase() === String(b).toLowerCase();
  if (typeof a === 'number' || typeof b === 'number') { const na = Number(a), nb = Number(b); if (isFinite(na) && isFinite(nb)) return Math.abs(na - nb) < 0.0005; }
  return String(a).trim() === String(b).trim();
}

// Only the fields the user actually changed are written. A save is refused only if one of those same fields
// was changed in the Sheet meanwhile, or if the row now holds a different item (e.g. after sorting the tab).
function changedFields_(sh, t, row, orig, values, keyCol) {
  row = Number(row);
  if (!row || row < 2 || row > sh.getMaxRows()) throw new Error('This item no longer exists. Reload the app.');
  const cur = sh.getRange(row, 1, 1, t.cols.length).getValues()[0].map(cell_);
  const ki = t.cols.findIndex(function (c) { return c.name === keyCol; });
  if (ki > -1 && !sameCell_(cur[ki], orig[ki])) throw new Error('This item moved in the Sheet (was the tab sorted?). Reload the app and try again.');
  const out = {}, clash = [];
  t.cols.forEach(function (c, j) {
    if (c.auto || !(c.name in values)) return;
    if (sameCell_(values[c.name], orig[j])) return;
    if (!sameCell_(cur[j], orig[j]) && !sameCell_(cur[j], values[c.name])) clash.push(c.name);
    out[c.name] = values[c.name];
  });
  if (clash.length) throw new Error('"' + clash.join('", "') + '" ' + (clash.length > 1 ? 'were' : 'was') + ' changed in the Sheet meanwhile. Reload the app to see the new value, then try again.');
  return { row: row, values: out };
}

// Bulk edit: the same change on many rows, one by one through the normal save (so name checks,
// new names and conflict checks all still apply). A row that fails is reported, the others are saved.
function bulkUpdate(name, items) {
  if (!items || !items.length) throw new Error('Nothing selected.');
  if (items.length > 80) throw new Error('Too many at once: select 80 or fewer.');
  const out = { done: 0, failed: [] };
  items.forEach(function (it) {
    try { if (name === 'Money') updateEntry(it.row, it.orig, it.e); else updateRecord(name, it.row, it.orig, it.values); out.done++; }
    catch (e) { out.failed.push({ row: it.row, label: it.label || '', msg: e.message }); }
  });
  return out;
}

/* ---------- merch ---------- */
// Split a total between Gabri and Salvo: who = 'Gabri' | 'Salvo' | 'Split'.
function splitWho_(total, who) {
  total = Math.round(num_(total) * 100) / 100;
  if (who === 'Gabri') return { g: total, s: 0 };
  if (who === 'Salvo') return { g: 0, s: total };
  const g = Math.round(total * 50) / 100; return { g: g, s: Math.round((total - g) * 100) / 100 };
}
function merchLogRows_(date, items, type, gig) {
  const sh = sheet_('Merch log'), h = headers_(sh);
  items.forEach(function (it) {
    const q = Math.round(num_(it.qty)); if (!q) return;
    const row = firstEmptyRow_(sh, col_(h, 'Date')); if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
    const v = { 'Date': toDate_(date), 'Product': it.product, 'Variant': it.variant || '', 'Qty': type === 'Bought from Lost' ? q : -q, 'Type': type,
      'Price each (€)': it.price === '' || it.price == null ? '' : num_(it.price), 'Gig': gig || '', 'Notes': it.notes || '' };
    Object.keys(v).forEach(function (k) { if (h[k] !== undefined) sh.getRange(row, h[k] + 1).setValue(v[k]); });
  });
}
// Merch sold at a gig: stock goes down (Merch log), vinyl copies are taken from the next free numbers,
// and one Finances income line "Merch · <gig>" holds the total.
function merchSale(p) {
  return withLock_(function () {
    if (!p) throw new Error('Nothing to save.');
    // Each order has a key: the gig's label, or for a sale outside a gig "Sale <date> <code>".
    // It is written in the Merch log "Gig" column, on the vinyl copies and in the income's notes.
    const key = p.gig ? p.gig : (p.replace && /^Sale /.test(p.replace) ? p.replace : 'Sale ' + String(p.date || '') + ' ' + Math.random().toString(36).slice(2, 6));
    const items = (p.items || []).filter(function (it) { return Math.round(num_(it.qty)) > 0; });
    const vq = Math.round(num_(p.vinyl && p.vinyl.qty)), vp = num_(p.vinyl && p.vinyl.price);
    let total = items.reduce(function (t, it) { return t + Math.round(num_(it.qty)) * num_(it.price); }, 0) + vq * vp;
    // Editing an order: the old one is taken back first (stock, income, vinyl copies), then the new one is written.
    if (p.replace) { merchUndo_(p.replace); if (!items.length && !vq) return { total: 0, vinyl: [] }; }
    if (!items.length && !vq) throw new Error('Add at least one item.');
    merchLogRows_(p.date, items, p.gig ? 'Sold at gig' : 'Sold', key);
    let nums = [];
    if (vq) {
      const vs = sheet_('Vinyl'), vh = headers_(vs), n = vs.getLastRow() - 1;
      const data = vs.getRange(2, 1, n, vs.getLastColumn()).getValues();
      for (let i = 0; i < data.length && nums.length < vq; i++) {
        if (String(data[i][vh.Channel]).trim() || String(data[i][vh.Buyer] || '').trim()) continue;
        const r = i + 2, set = { 'Channel': 'Direct sale', 'Price': vp, 'Paid (€)': vp, 'Sold': 'Yes', 'Date': toDate_(p.date), 'Gig': key, 'Buyer': p.buyer || '' };
        Object.keys(set).forEach(function (k) { if (vh[k] !== undefined) vs.getRange(r, vh[k] + 1).setValue(set[k]); });
        nums.push(data[i][vh['#']]);
      }
      if (nums.length < vq) throw new Error('Only ' + nums.length + ' vinyl copies are still free.');
    }
    if (total > 0) {
      const money = sheet_('Money'), mm = headers_(money), row = firstEmptyRow_(money, col_(mm, 'Date'));
      if (row > money.getMaxRows()) money.insertRowsAfter(money.getMaxRows(), 100);
      const sp = splitWho_(total, p.who);
      const what = items.map(function (it) { return Math.round(num_(it.qty)) + '× ' + it.product + (it.variant && it.variant !== 'One size' ? ' ' + it.variant : ''); })
        .concat(vq ? [vq + '× Vinyl (#' + nums.join(', #') + ')'] : []).join(' · ');
      writeRow_(money, mm, row, { type: 'Income', cat: 'Merch', sub: '', gabri: sp.g, salvo: sp.s, date: p.date,
        desc: 'Merch · ' + (p.gig ? String(p.gigName || p.gig).trim() : 'Direct sale' + (p.buyer ? ' · ' + p.buyer : '')), related: p.gig ? 'Gig: ' + p.gig : '',
        notes: what + (p.gig ? '' : ' · ' + key), status: 'Complete' });
    }
    SpreadsheetApp.flush();
    return { total: total, vinyl: nums, key: key };
  });
}
// Undo the merch saved for a gig: removes its "Sold at gig" lines (stock comes back), the Finances income
// "Merch · …" linked to the gig, and frees the vinyl copies that income lists (#129, …). Copies imported from
// the old tracking sheet have no such income, so they are never touched.
function merchUndo(gig) { return withLock_(function () { return merchUndo_(gig); }); }
function merchUndo_(gig) {
  {
    if (!gig) throw new Error('No gig.');
    const out = { lines: 0, entries: 0, vinyl: 0 }, nums = {};
    const money = sheet_('Money'), mm = headers_(money), ml = money.getLastRow();
    if (ml > 1) {
      const mv = money.getRange(2, 1, ml - 1, money.getLastColumn()).getValues(), del = [];
      mv.forEach(function (r, i) {
        const mine = /^Sale /.test(gig) ? String(r[mm.Notes] || '').indexOf(gig) > -1 : String(r[mm['Related to']]).trim() === 'Gig: ' + gig;
        if (String(r[mm.Type]).trim() === 'Income' && String(r[mm.Category]).trim() === 'Merch' && mine && /^Merch · /.test(String(r[mm.Description]))) {
          (String(r[mm.Notes] || '').match(/#(\d+)/g) || []).forEach(function (x) { nums[x.slice(1)] = 1; });
          del.push(i + 2);
        }
      });
      del.sort(function (a, b) { return b - a; }).forEach(function (r) { money.deleteRow(r); out.entries++; });
    }
    const lg = sheet_('Merch log'), lh = headers_(lg), ll = lg.getLastRow();
    if (ll > 1) {
      const lv = lg.getRange(2, 1, ll - 1, lg.getLastColumn()).getValues(), del = [];
      lv.forEach(function (r, i) { if (/^Sold/.test(String(r[lh.Type]).trim()) && String(r[lh.Gig]).trim() === gig) del.push(i + 2); });
      del.sort(function (a, b) { return b - a; }).forEach(function (r) { lg.deleteRow(r); out.lines++; });
    }
    const keys = Object.keys(nums);
    if (keys.length) {
      const vs = sheet_('Vinyl'), vh = headers_(vs), vl = vs.getLastRow(), vv = vs.getRange(2, 1, vl - 1, vs.getLastColumn()).getValues();
      vv.forEach(function (r, i) {
        if (!nums[String(r[vh['#']])] || String(r[vh.Gig]).trim() !== gig) return;
        ['Channel', 'Price', 'Paid (€)', 'Sold', 'Date', 'Gig'].concat(/^Sale /.test(gig) ? ['Buyer'] : []).forEach(function (k) { if (vh[k] !== undefined) vs.getRange(i + 2, vh[k] + 1).setValue(''); });
        out.vinyl++;
      });
    }
    SpreadsheetApp.flush();
    return out;
  }
}

// Merch bought from Lost: stock goes up, and one Finances expense for the total.
function merchBuy(p) {
  return withLock_(function () {
    const items = (p.items || []).filter(function (it) { return Math.round(num_(it.qty)) > 0; });
    if (!items.length) throw new Error('Add at least one item.');
    merchLogRows_(p.date, items, 'Bought from Lost', '');
    const total = num_(p.total) || items.reduce(function (t, it) { return t + Math.round(num_(it.qty)) * num_(it.price); }, 0);
    if (total > 0) {
      const money = sheet_('Money'), mm = headers_(money), row = firstEmptyRow_(money, col_(mm, 'Date'));
      if (row > money.getMaxRows()) money.insertRowsAfter(money.getMaxRows(), 100);
      const sp = splitWho_(total, p.who);
      writeRow_(money, mm, row, { type: 'Expense', cat: 'Merch', sub: '', gabri: sp.g, salvo: sp.s, date: p.date, vendor: 'Lost Serigraphy',
        desc: 'Merch from Lost', notes: items.map(function (it) { return Math.round(num_(it.qty)) + '× ' + it.product + (it.variant && it.variant !== 'One size' ? ' ' + it.variant : ''); }).join(' · '), status: 'Complete' });
    }
    SpreadsheetApp.flush();
    return { total: total };
  });
}

function updateRecord(name, row, orig, values) {
  // __keepOld: an artist or company got a new name. Past items keep the name they were printed with
  // (the old name moved to "Also known as"); only who-works-where (Roles) follows the new name.
  const keepOld = !!(values && values.__keepOld); if (values) delete values.__keepOld;
  return withLock_(function () {
    const t = table_(name), sh = sheet_(name);
    const ch = changedFields_(sh, t, row, orig, values, KEY_COL[name] || (name === 'Gigs' ? 'Date' : 'Title'));
    const r = ch.row;
    const keyCol = KEY_COL[name] || 'Title';
    const ti = t.cols.findIndex(function (c) { return c.name === keyCol; });
    const oldTitle = ti > -1 ? String(orig[ti] || '').trim() : '';
    const gi = name === 'Gigs' ? t.cols.findIndex(function (c) { return c.name === 'Gig'; }) : -1;
    const oldGig = gi > -1 ? String(sh.getRange(r, gi + 1).getDisplayValue()) : '';
    recordNames_(name, ch.values);
    writeRecord_(sh, t.cols, r, ch.values);
    if (name === 'Gigs') { addGigContacts_(Object.assign({}, values, ch.values)); gigCoords_(sh, r, ch.values); }
    if (name === 'Tracks' && 'Status' in ch.values && /released/i.test(String(ch.values.Status))) {
      const full = {}; t.cols.forEach(function (c, j) { full[c.name] = c.name in values ? values[c.name] : orig[j]; });
      defaultCredits_(full.Title, full.Artist, full['Remix by'], 'Released');
    }
    values = ch.values;
    // A gig whose date or name changed keeps its money: "Related to" follows the new label.
    if (gi > -1) {
      SpreadsheetApp.flush();
      const newGig = String(sh.getRange(r, gi + 1).getDisplayValue());
      if (oldGig && newGig && oldGig !== newGig) renameEverywhere_('Gigs', oldGig, newGig);
    }
    // A renamed track or release keeps its links: tracklists, splits and money follow the new name.
    if (oldTitle && values[keyCol] && String(values[keyCol]).trim() !== oldTitle) {
      if (keepOld) renameRolesOnly_(oldTitle, String(values[keyCol]).trim());
      else renameEverywhere_(name, oldTitle, String(values[keyCol]).trim());
    }
    SpreadsheetApp.flush();
    return true;
  });
}

function renameRolesOnly_(oldT, newT) {
  const sh = sheet_('Roles'); if (!sh || sh.getLastRow() < 2) return; const c = headers_(sh).At; if (c === undefined) return;
  const rg = sh.getRange(2, c + 1, sh.getLastRow() - 1, 1), v = rg.getValues(); let ch = false;
  v.forEach(function (r) { if (String(r[0]).trim() === oldT) { r[0] = newT; ch = true; } }); if (ch) rg.setValues(v);
}
// "Old Name (until 2023)" → "Old Name": the note in brackets is for people, not for matching.
function akaClean_(x) { return String(x || '').replace(/\s*\([^)]*\)\s*$/, '').trim(); }

function renameEverywhere_(name, oldT, newT) {
  const tab = function (n) { const ss = SpreadsheetApp.getActiveSpreadsheet(); return n === 'Money' ? (ss.getSheetByName('Finances') || ss.getSheetByName('Money')) : ss.getSheetByName(n); };
  // Names also live inside lists like "PALLADIAN, Frameworks" or "Gabriele Mariotti, Salvatore Sapienza": swap only whole names.
  const swapIn = function (sheetName, colName, from, to) {
    const sh = tab(sheetName); if (!sh || sh.getLastRow() < 2) return;
    const c = headers_(sh)[colName]; if (c === undefined) return;
    const esc = from.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp('(^|,\\s*|\\s&\\s|\\sand\\s|\\sfeat\\.?\\s|\\sx\\s)' + esc + '(?=$|\\s*,|\\s&\\s|\\sand\\s|\\sfeat|\\sx\\s)', 'gi');
    const rg = sh.getRange(2, c + 1, sh.getLastRow() - 1, 1), v = rg.getValues();
    let changed = false;
    v.forEach(function (r) { const nv = String(r[0]).replace(re, function (m, pre) { return pre + to; }); if (nv !== String(r[0])) { r[0] = nv; changed = true; } });
    if (changed) rg.setValues(v);
  };
  const swap = function (sheetName, colName, from, to) {
    const sh = tab(sheetName); if (!sh || sh.getLastRow() < 2) return;
    const c = headers_(sh)[colName]; if (c === undefined) return;
    const rg = sh.getRange(2, c + 1, sh.getLastRow() - 1, 1), v = rg.getValues();
    let changed = false;
    v.forEach(function (r) { if (String(r[0]).trim() === from) { r[0] = to; changed = true; } });
    if (changed) rg.setValues(v);
  };
  if (name === 'Tracks') {
    swap('Tracklists', 'Track', oldT, newT);
    swap('Splits', 'Track', oldT, newT);
    swap('Credits', 'Track', oldT, newT);
    swap('Money', 'Related to', 'Track: ' + oldT, 'Track: ' + newT);
  } else if (name === 'Releases') {
    swap('Tracklists', 'Release', oldT, newT);
    swap('Money', 'Related to', 'Release: ' + oldT, 'Release: ' + newT);
  } else if (name === 'Projects') {
    swap('Money', 'Related to', 'Project: ' + oldT, 'Project: ' + newT);
  } else if (name === 'Gigs') {
    swap('Money', 'Related to', 'Gig: ' + oldT, 'Gig: ' + newT);
    swap('Setlists', 'Gig', oldT, newT);
  } else if (name === 'Artists') {
    swapIn('Tracks', 'Artist', oldT, newT); swapIn('Tracks', 'Remix by', oldT, newT); swapIn('Releases', 'Artist', oldT, newT);
    swap('Splits', 'Rights holder', oldT, newT);
    swap('Credits', 'Name', oldT, newT);
    swapIn('Gigs', 'With', oldT, newT); swap('Projects', 'Partner', oldT, newT);
    swap('Roles', 'At', oldT, newT); swap('Money', 'Vendor / payer', oldT, newT);
  } else if (name === 'Companies') {
    swapIn('Releases', 'Label', oldT, newT);
    swap('Splits', 'Rights holder', oldT, newT);
    swap('Gigs', 'Promoter', oldT, newT); swap('Projects', 'Partner', oldT, newT);
    swap('Roles', 'At', oldT, newT); swap('Money', 'Vendor / payer', oldT, newT);
  } else if (name === 'Contacts') {
    // A person renamed in Contacts keeps their splits, credits, roles, gigs and payments.
    swap('Splits', 'Rights holder', oldT, newT);
    swap('Credits', 'Name', oldT, newT);
    swapIn('Artists', 'Members (real names)', oldT, newT);
    swap('Roles', 'Person', oldT, newT);
    swap('Gigs', 'Promoter contact', oldT, newT); swap('Gigs', 'Venue contact', oldT, newT);
    swap('Money', 'Vendor / payer', oldT, newT);
  }
}

// New names typed in a song's splits or credits are added where they belong, so every name lives in one place:
// people → Contacts (with a role), labels → Labels, artists → Artists. Names already there are skipped.
// list: [{tab: 'Contacts'|'Labels'|'Artists', name, role, note}]
function addNames_(list) {
  if (!list || !list.length) return;
  const keyOf = { Contacts: 'Name', Companies: 'Company', Artists: 'Artist' };
  const known = {}; // each tab's names are read once per save, not once per name
  const namesOf = function (tabName) {
    if (!known[tabName]) { const sh0 = sheet_(tabName), h = headers_(sh0), k = h[keyOf[tabName]], a = h['Also known as'], last = sh0.getLastRow(); known[tabName] = {};
      if (k !== undefined && last > 1) sh0.getRange(2, 1, last - 1, sh0.getLastColumn()).getValues().forEach(function (r) {
        known[tabName][String(r[k]).trim().toLowerCase()] = 1;
        if (a !== undefined) String(r[a] || '').split(',').forEach(function (x) { x = akaClean_(x); if (x) known[tabName][x.toLowerCase()] = 1; });
      }); }
    return known[tabName];
  };
  list.forEach(function (p) {
    if (p.tab === 'Labels') { p = { tab: 'Companies', name: p.name, type: 'Label', note: p.note }; }
    const tabName = keyOf[p.tab] ? p.tab : 'Contacts', key = keyOf[tabName];
    // People have no role of their own: what they do is a line in Roles (person · role · at).
    if (tabName === 'Contacts' && p.role && p.at && String(p.name || '').trim()) addRole_(String(p.name).trim(), p.role, p.at);
    const n = String(p.name || '').trim(); if (!n) return;
    if (namesOf(tabName)[n.toLowerCase()]) return;
    namesOf(tabName)[n.toLowerCase()] = 1;
    const t = table_(tabName), sh = sheet_(tabName);
    const ki = t.cols.findIndex(function (c) { return c.name === key; }); if (ki < 0) return;
    const row = firstEmptyRow_(sh, ki);
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
    const v = {}; v[key] = n;
    if (tabName === 'Contacts') v.Role = p.role || '';
    if (tabName === 'Artists') v.Role = p.role || '';
    if (tabName === 'Companies' && p.type) v.Type = p.type;
    v.Notes = p.note || '';
    writeRecord_(sh, t.cols, row, v);
    SpreadsheetApp.flush();
  });
}

// Performance & Mechanical entered once: the app sends one form, the Sheet keeps two rows.
function pairValues_(values, type) { const v = {}; Object.keys(values).forEach(function (k) { v[k] = values[k]; }); v.Type = type; return v; }

function addSplitPair(values) {
  return withLock_(function () {
    const t = table_('Splits'), sh = sheet_('Splits');
    const key = t.cols.findIndex(function (c) { return !c.auto; });
    ['Performance', 'Mechanical'].forEach(function (type) {
      const row = firstEmptyRow_(sh, key);
      if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
      writeRecord_(sh, t.cols, row, pairValues_(values, type));
    });
    SpreadsheetApp.flush();
    return true;
  });
}

// Edits a Performance + Mechanical pair. With no second row, the edited row becomes the pair.
// Choosing a single type again splits the pair: the first row takes that type, the second is left as it was.
function updateSplitPair(row, orig, row2, orig2, values) {
  return withLock_(function () {
    const t = table_('Splits'), sh = sheet_('Splits');
    const r1 = checkRecord_(sh, t, row, orig), r2 = row2 ? checkRecord_(sh, t, row2, orig2) : null;
    if (values.Type !== 'Performance & Mechanical') { writeRecord_(sh, t.cols, r1, values); SpreadsheetApp.flush(); return true; }
    writeRecord_(sh, t.cols, r1, pairValues_(values, 'Performance'));
    if (r2) writeRecord_(sh, t.cols, r2, pairValues_(values, 'Mechanical'));
    else {
      const key = t.cols.findIndex(function (c) { return !c.auto; });
      const row3 = firstEmptyRow_(sh, key);
      if (row3 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
      writeRecord_(sh, t.cols, row3, pairValues_(values, 'Mechanical'));
    }
    SpreadsheetApp.flush();
    return true;
  });
}

function deleteSplitPair(row, orig, row2, orig2) {
  return withLock_(function () {
    const t = table_('Splits'), sh = sheet_('Splits');
    const r1 = checkRecord_(sh, t, row, orig), r2 = checkRecord_(sh, t, row2, orig2);
    sh.deleteRow(Math.max(r1, r2)); sh.deleteRow(Math.min(r1, r2));
    SpreadsheetApp.flush();
    return true;
  });
}

// Rows of one track in a tab (Splits, Credits): read as {row, values by header}.
function rowsFor_(sh, keyName, key) {
  const h = headers_(sh), last = sh.getLastRow(), kc = h[keyName];
  if (last < 2 || kc === undefined) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues().map(function (r, i) { return { row: i + 2, r: r }; })
    .filter(function (x) { return String(x.r[kc]).trim() === String(key).trim(); });
}
function sigOf_(sh, list, cols) {
  const h = headers_(sh);
  return list.map(function (x) { return cols.map(function (c) { const v = x.r[h[c]]; return typeof v === 'number' ? String(Math.round(v * 10000)) : String(v).trim().toLowerCase(); }).join('~'); }).sort().join('|');
}
function replaceRows_(sh, keyName, key, items) {
  const h = headers_(sh), width = sh.getLastColumn();
  rowsFor_(sh, keyName, key).map(function (x) { return x.row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
  if (!items.length) return;
  const out = items.map(function (it) { const row = new Array(width).fill(''); row[h[keyName]] = key; Object.keys(it).forEach(function (k) { if (h[k] !== undefined) row[h[k]] = it[k]; }); return row; });
  // first empty row in the key column (not getLastRow: a formula column like "Check (auto)" reaches the bottom of the tab)
  const start = firstEmptyRow_(sh, h[keyName]);
  if (start + out.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), out.length + 50);
  sh.getRange(start, 1, out.length, width).setValues(out);
}

// A track edited on its page: its fields, splits and credits saved together.
// sigS / sigC: the splits and credits the app showed, so a change made meanwhile isn't overwritten.
function saveTrackFull(row, orig, values, splits, credits, sigS, sigC, newPeople) {
  const title0 = String(orig[table_('Tracks').cols.findIndex(function (c) { return c.name === 'Title'; })] || '').trim();
  const sp = sheet_('Splits'), cr = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Credits');
  const holder = headers_(sp)['Rights holder'] !== undefined ? 'Rights holder' : 'Person';
  withLock_(function () {
    if (sigS !== null && sigOf_(sp, rowsFor_(sp, 'Track', title0), [holder, 'Share', 'Type']) !== sigS) throw new Error('The splits of this track were changed meanwhile. Reload and try again.');
    if (cr && sigC !== null && sigOf_(cr, rowsFor_(cr, 'Track', title0), ['Role', 'Name', 'Notes']) !== sigC) throw new Error('The credits of this track were changed meanwhile. Reload and try again.');
  });
  updateRecord('Tracks', row, orig, values);
  const title = String(values.Title || title0).trim();
  return withLock_(function () {
    addNames_(newPeople);
    if (splits) replaceRows_(sp, 'Track', title, splits.map(function (x) { const o = { Share: x.share, Type: x.type }; o[holder] = x.holder; return o; }));
    if (cr && credits) replaceRows_(cr, 'Track', title, credits.map(function (x) { return { Role: x.role, Name: x.name, Notes: x.notes || '' }; }));
    SpreadsheetApp.flush();
    return true;
  });
}

// Setlist of one gig, saved in one go: its old rows in the Setlists tab are replaced by the new order.
// items: [{track, notes}]. 'before' is the list the app showed, so two people editing at once don't overwrite each other.
function saveSetlist(gig, items, before) {
  return withLock_(function () {
    const sh = sheet_('Setlists'), h = headers_(sh), last = sh.getLastRow();
    const gc = h['Gig'], nc = h['#'], tc = h['Track'], oc = h['Notes'];
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues() : [];
    const mine = [];
    rows.forEach(function (r, i) { if (String(r[gc]).trim() === String(gig).trim()) mine.push({ row: i + 2, n: Number(r[nc]) || 0, track: String(r[tc]) }); });
    const now = mine.slice().sort(function (a, b) { return a.n - b.n; }).map(function (x) { return x.track; }).join('|');
    if (before !== undefined && before !== null && now !== String(before)) throw new Error('This setlist was changed meanwhile. Reload and try again.');
    // Songs typed in the setlist that aren't in Songs yet are saved there as demos first.
    const tt = table_('Tracks'), ti = tt.cols.findIndex(function (c) { return c.name === 'Title'; });
    const known = {}; tt.rows.forEach(function (r) { known[String(r.v[ti]).trim().toLowerCase()] = true; });
    const tsh = sheet_('Tracks');
    items.forEach(function (it) {
      const t = String(it.track || '').trim(); if (!t || /^-{3,}$/.test(t) || known[t.toLowerCase()]) return;  // "---" is a pause, not a song
      known[t.toLowerCase()] = true;
      const row = firstEmptyRow_(tsh, ti);
      if (row > tsh.getMaxRows()) tsh.insertRowsAfter(tsh.getMaxRows(), 50);
      writeRecord_(tsh, tt.cols, row, { Title: t, Artist: 'PALLADIAN', Status: 'Demo', Notes: 'Added from the setlist of ' + gig });
      defaultCredits_(t, 'PALLADIAN', '', 'Demo');
    });
    SpreadsheetApp.flush();
    mine.map(function (x) { return x.row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
    if (items.length) {
      const width = sh.getLastColumn(), out = items.map(function (it, i) {
        const row = new Array(width).fill('');
        row[gc] = gig; row[nc] = i + 1; row[tc] = it.track; if (oc !== undefined) row[oc] = it.notes || '';
        return row;
      });
      const start = firstEmptyRow_(sh, gc);
      if (start + out.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), out.length + 50);
      sh.getRange(start, 1, out.length, width).setValues(out);
    }
    SpreadsheetApp.flush();
    return true;
  });
}

function deleteRecord(name, row, orig) {
  return withLock_(function () {
    const t = table_(name), sh = sheet_(name);
    sh.deleteRow(checkRecord_(sh, t, row, orig));
    SpreadsheetApp.flush();
    return true;
  });
}
