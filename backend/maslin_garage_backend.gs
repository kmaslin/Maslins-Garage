/**
 * Maslin Garage — backend for the "Maslin Garage Backend" Google Sheet.
 * Bound script: open the sheet → Extensions → Apps Script, paste this file, Save.
 *
 * Everything needs the family password (Project Settings → Script Properties → FAMILY_PASSWORD):
 * reads are POST {action:'state', pw}; plain GET requests get nothing back.
 * EPA ratings are looked up from fueleconomy.gov when a car is added (needs permission to reach that site
 * the first time you deploy this version).
 * Car photos are kept privately in a "Photos" tab, split across cells (a cell holds 50,000 characters).
 *
 * Tabs: Cars, Fuel, Service, Schedule. Row 1 is the header; the first column is the key.
 */

var COLS = {
  Cars:     ['id','name','year','make','model','color','since','mode','cost','odoAdj','odoSet','city','factory','fuel'],
  Fuel:     ['id','car','kind','date','odo','miles','gal','price','city','partial','missed','brand','note','cost','t'],
  Service:  ['id','car','item','name','date','odo','cost','note','group'],
  Schedule: ['key','car','id','name','mi','mo','use','soft','oem','rec','order']
};
var DATE_COLS = { since: 1, date: 1 };
var BACKUP_FOLDER = 'Maslin Garage Backups';
var BACKUPS_KEPT = 8;

// ---------- helpers ----------
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(tab) {
  var sh = ss_().getSheetByName(tab);
  if (!sh) {
    sh = ss_().insertSheet(tab);
    sh.getRange(1, 1, 1, COLS[tab].length).setValues([COLS[tab]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  ensureHeader_(sh, tab);
  return sh;
}

// Returns the header row, adding any missing columns at the end. Columns come from COLS
// and from any new field the app sends, so new app features don't need a script update.
function ensureHeader_(sh, tab, extra) {
  var n = Math.max(sh.getLastColumn(), 1);
  var head = sh.getRange(1, 1, 1, n).getValues()[0].map(String).filter(function (h) { return h; });
  var add = COLS[tab].concat(extra || []).filter(function (k) { return head.indexOf(k) < 0; });
  if (add.length) {
    sh.getRange(1, head.length + 1, 1, add.length).setValues([add]).setFontWeight('bold');
    head = head.concat(add);
  }
  return head;
}

function ymd_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v || '');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function readTab_(tab) {
  var sh = sheet_(tab), v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  var head = v[0].map(String), out = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === '' || v[i][0] === null) continue;
    var o = {};
    for (var c = 0; c < head.length; c++) {
      var k = head[c]; if (!k) continue;
      o[k] = DATE_COLS[k] ? ymd_(v[i][c]) : v[i][c];
    }
    out.push(o);
  }
  return out;
}

function state_() {
  return {
    ok: true,
    cars: readTab_('Cars'),
    fuel: readTab_('Fuel'),
    service: readTab_('Service'),
    schedule: readTab_('Schedule'),
    at: new Date().toISOString()
  };
}

function rowFor_(head, obj) {
  return head.map(function (k) {
    var x = obj[k];
    if (x === true) return 1;
    if (x === false || x === null || x === undefined) return x === false ? 0 : '';
    return x;
  });
}

// Keep date columns as plain text so Sheets never turns them into date serials.
function textFormat_(sh, tab) {
  COLS[tab].forEach(function (k, i) {
    if (DATE_COLS[k]) sh.getRange(2, i + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
  });
}

function upsert_(tab, obj) {
  var sh = sheet_(tab), key = String(obj[COLS[tab][0]] || '');
  if (!key) throw new Error('missing key for ' + tab);
  var head = ensureHeader_(sh, tab, Object.keys(obj).filter(function (k) { return /^[A-Za-z][A-Za-z0-9_]*$/.test(k); }));
  var keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  var row = rowFor_(head, obj);
  for (var i = keys.length - 1; i >= 1; i--) {
    if (String(keys[i][0]) === key) { sh.getRange(i + 1, 1, 1, row.length).setValues([row]); return; }
  }
  var r = sh.getLastRow() + 1;
  head.forEach(function (k, c) { if (DATE_COLS[k]) sh.getRange(r, c + 1).setNumberFormat('@'); });
  sh.getRange(r, 1, 1, row.length).setValues([row]);
}

function delete_(tab, key) {
  var sh = sheet_(tab), keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (var i = keys.length - 1; i >= 1; i--) {
    if (String(keys[i][0]) === String(key)) { sh.deleteRow(i + 1); return; }
  }
}

function passwordOk_(pw) {
  var want = PropertiesService.getScriptProperties().getProperty('FAMILY_PASSWORD');
  return !want || String(pw || '') === String(want);
}

// ---------- web app ----------
function doGet(e) {
  return json_({ ok: false, error: 'locked', note: 'Maslin Garage needs the family password.' });
}

// ---------- photos (Photos tab: car id, version, then the image as base64 split over cells) ----------
var PHOTO_CHUNK = 45000;
function photoSheet_() {
  var sh = ss_().getSheetByName('Photos');
  if (!sh) { sh = ss_().insertSheet('Photos'); sh.getRange(1, 1, 1, 3).setValues([['car', 'v', 'parts']]).setFontWeight('bold'); }
  return sh;
}
function photoRow_(sh, car) {
  var v = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]) === car) return i + 1;
  return 0;
}
function savePhoto_(car, v, data) {
  var sh = photoSheet_(), r = photoRow_(sh, car) || sh.getLastRow() + 1, parts = [];
  for (var i = 0; i < data.length; i += PHOTO_CHUNK) parts.push(data.slice(i, i + PHOTO_CHUNK));
  sh.getRange(r, 1, 1, Math.max(sh.getLastColumn(), 3 + parts.length)).clearContent();
  sh.getRange(r, 1, 1, 3 + parts.length).setValues([[car, v, parts.length].concat(parts)]);
}
function getPhoto_(car) {
  var sh = photoSheet_(), r = photoRow_(sh, car);
  if (!r) return { ok: true, car: car, v: '', data: '' };
  var head = sh.getRange(r, 1, 1, 3).getValues()[0], n = Number(head[2]) || 0;
  var data = n ? sh.getRange(r, 4, 1, n).getValues()[0].join('') : '';
  return { ok: true, car: car, v: String(head[1]), data: data };
}

// ---------- EPA lookup (fueleconomy.gov, public US government data) ----------
// Finds the EPA city / highway / combined ratings for a year, make and model. Model names rarely match
// fueleconomy.gov exactly ("Golf GTI" is listed as "GTI", "Pilot TrailSport" as "Pilot TrailSport AWD"),
// so each listed model is scored on shared words and the best few are used. Returns every engine and
// transmission option for them; the app uses the first and lets you pick another.
var FE = 'https://www.fueleconomy.gov/ws/rest/vehicle/';
function feGet_(path) {
  var r = UrlFetchApp.fetch(FE + path, { headers: { Accept: 'application/json' }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return null;
  try { return JSON.parse(r.getContentText()); } catch (e) { return null; }
}
function feItems_(j) { var m = j && j.menuItem; return !m ? [] : Array.isArray(m) ? m : [m]; }
function words_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().split(' ').filter(String); }
function epa_(year, make, model) {
  year = String(year || '').trim(); if (!/^\d{4}$/.test(year)) return { ok: false, error: 'year' };
  var mk = feItems_(feGet_('menu/make?year=' + year)).map(function (x) { return String(x.value); });
  var mkHit = mk.filter(function (x) { return x.toLowerCase() === String(make || '').trim().toLowerCase(); })[0] ||
    mk.filter(function (x) { return x.toLowerCase().indexOf(String(make || '').trim().toLowerCase()) === 0; })[0];
  if (!mkHit) return { ok: true, list: [] };
  var want = words_(model), models = feItems_(feGet_('menu/model?year=' + year + '&make=' + encodeURIComponent(mkHit)))
    .map(function (x) { return String(x.value); });
  // Words that appear in many model names ("Golf", "Pilot") count for less than distinctive ones ("GTI", "TrailSport").
  var freq = {}; models.forEach(function (m) { words_(m).forEach(function (w) { freq[w] = (freq[w] || 0) + 1; }); });
  var scored = models.map(function (m) {
    var w = words_(m), s = 0;
    w.forEach(function (x) { if (want.indexOf(x) >= 0) s += 1 / freq[x]; else s -= 0.1; });
    if (want.join('') === w.join('')) s += 5;
    return { m: m, s: s };
  }).filter(function (x) { return x.s > 0; }).sort(function (a, b) { return b.s - a.s; });
  var top = scored.filter(function (x) { return x.s >= scored[0].s - 0.05; }).slice(0, 3), list = [];
  top.forEach(function (t) {
    feItems_(feGet_('menu/options?year=' + year + '&make=' + encodeURIComponent(mkHit) + '&model=' + encodeURIComponent(t.m))).slice(0, 6).forEach(function (o) {
      var v = feGet_(String(o.value));
      if (v && +v.comb08) list.push({ text: t.m + ' · ' + o.text, city: +v.city08, hwy: +v.highway08, comb: +v.comb08, id: String(o.value) });
    });
  });
  return { ok: true, make: mkHit, list: list };
}

/** Run once from the editor (Run ▶ with "authorize" selected) and choose Allow, so the script may reach
 *  fueleconomy.gov. The log shows a test lookup for a 2016 Volkswagen GTI. */
function authorize() { Logger.log(JSON.stringify(epa_(2016, 'Volkswagen', 'GTI'))); }

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'bad json' }); }
  if (!passwordOk_(body.pw)) return json_({ ok: false, error: 'bad password' });
  if (body.action === 'checkpw') return json_({ ok: true });
  if (body.action === 'state') return json_(state_());
  if (body.action === 'getphoto') return json_(getPhoto_(String(body.car || '')));
  if (body.action === 'epa') { try { return json_(epa_(body.year, body.make, body.model)); } catch (err) { return json_({ ok: false, error: 'epa: ' + String(err.message || err) }); } }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (body.action === 'photo') { savePhoto_(String(body.car || ''), String(body.v || ''), String(body.data || '')); return json_({ ok: true }); }
    var ops = body.action === 'batch' ? (body.ops || []) : [body];
    ops.forEach(function (op) {
      if (!COLS[op.tab]) throw new Error('unknown tab ' + op.tab);
      if (op.action === 'upsert') upsert_(op.tab, op.row || {});
      else if (op.action === 'delete') delete_(op.tab, op.key);
      else throw new Error('unknown action ' + op.action);
    });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, n: (body.ops || [1]).length });
}

// ---------- one-time setup & backups ----------
/** Run once from the editor: formats date columns as text and installs the weekly backup. */
function setup() {
  Object.keys(COLS).forEach(function (tab) { textFormat_(sheet_(tab), tab); });
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'backupWeekly') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('backupWeekly').timeBased().everyWeeks(1).onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
  backupWeekly();
}

/** Copies the whole sheet into "Maslin Garage Backups", keeping the newest 8. */
function backupWeekly() {
  var it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  DriveApp.getFileById(ss_().getId()).makeCopy('Maslin Garage Backup ' + stamp, folder);
  var files = [], f = folder.getFiles();
  while (f.hasNext()) files.push(f.next());
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(BACKUPS_KEPT).forEach(function (x) { x.setTrashed(true); });
}
