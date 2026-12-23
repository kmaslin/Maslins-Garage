// ============================================================
// MASLIN GARAGE BACKEND · v6.1 · 2026-12-22 23:58 CT
// (weekly NHTSA recall + complaint check for each car, shown in the app; run setupWeekly once)
// ============================================================
var SCRIPT_VERSION = 'v6.1 · 2026-12-22 23:58';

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
 * Pump & odometer photos: the app sends them here; they're saved to Drive ("Maslin Garage Photos") and read by
 * Google Gemini. Needs Script Properties → GEMINI_KEY (a key from aistudio.google.com). Optional GEMINI_MODEL.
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
var PHOTO_FOLDER = 'Maslin Garage Photos';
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
    at: new Date().toISOString(),
    script: SCRIPT_VERSION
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

// ---------- pump & odometer photos (saved to Drive, read by Gemini) ----------
// Paid tier (Dec 22 2026 timings): full Flash 1.2 s, Flash-Lite 0.5–1 s. The full model reads more accurately, so it
// goes first; Flash-Lite is the backup if it's busy. If a Flash-Lite reading doesn't hold together, the full model
// gets a second try. Set GEMINI_MODEL to put one model first.
var GEMINI_MODELS = ['gemini-3.6-flash', 'gemini-3.5-flash-lite', 'gemini-3.1-flash-lite'];
var GEMINI_SECOND = ['gemini-3.6-flash'];
var THINK = { 'gemini-3.6-flash': 'minimal', 'gemini-3-flash-preview': 'minimal' };   // lowest setting each model allows; others 'low'
function photoFolder_() {
  var it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}
function carFolder_(name) {
  var root = photoFolder_(), n = String(name || 'Other').replace(/[\\/:*?"<>|]/g, '').trim() || 'Other', it = root.getFoldersByName(n);
  return it.hasNext() ? it.next() : root.createFolder(n);
}
function savePic_(b64, name, car) {
  if (!b64) return '';
  var f = carFolder_(car).createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', name + '.jpg'));
  return f.getId();
}
function gemini_(parts, only) {
  var props = PropertiesService.getScriptProperties(), key = props.getProperty('GEMINI_KEY');
  if (!key) throw new Error('no Gemini key: add GEMINI_KEY in Script properties');
  var models = only || [props.getProperty('GEMINI_MODEL')].concat(GEMINI_MODELS).filter(Boolean), last = '';
  for (var i = 0; i < models.length; i++) {
    // Reading a display needs little "thinking", and thinking is most of the wait: ask for the low setting.
    // If a model doesn't accept that setting (400), ask the same model again without it.
    var t0 = Date.now(), r, code, txt;
    // High media resolution: the model looks at the photo in more detail (small seven-segment digits, dim dashes).
    // If a model rejects these settings (400), it's asked again without them.
    for (var low = 1; low >= 0; low--) {
      var cfg = { temperature: 0, responseMimeType: 'application/json' };
      if (low) { cfg.thinkingConfig = { thinkingLevel: THINK[models[i]] || 'low' }; cfg.mediaResolution = 'MEDIA_RESOLUTION_HIGH'; }
      r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', {
        method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true,
        payload: JSON.stringify({ contents: [{ parts: parts }], generationConfig: cfg })
      });
      code = r.getResponseCode(); txt = r.getContentText();
      if (!(low && code === 400 && /thinking|media/i.test(txt))) break;
    }
    Logger.log(models[i] + ' → ' + code + ' in ' + ((Date.now() - t0) / 1000).toFixed(1) + ' s');
    if (code === 200) {
      var j = JSON.parse(txt), c = j.candidates && j.candidates[0], out = '';
      ((c && c.content && c.content.parts) || []).forEach(function (p) { if (p.text && !p.thought) out += p.text; });
      out = out.replace(/^```(json)?|```$/g, '').trim();
      return { model: models[i], data: JSON.parse(out || '{}') };
    }
    last = models[i] + ' ' + code + ': ' + txt.slice(0, 160);
    if (code === 400 || code === 401 || code === 403) break;   // bad key or request: another model won't help
  }
  throw new Error('Gemini: ' + last);
}
function picStamp_(b) { return String(b.date || '') + ' ' + String(b.name || b.car || '') + ' ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HHmmss'); }
// Saves the photos to Drive. The app calls this separately, after the reading, so the reading comes back sooner.
function savePics_(b) {
  var stamp = picStamp_(b);
  return { ok: true, files: { pump: savePic_(b.pump, stamp + ' pump', b.name), odo: savePic_(b.odo, stamp + ' odometer', b.name) } };
}
// Do the numbers hold together? (Something read from each photo sent, and a price ending in 9 that gives the total.)
function readOk_(b, d) {
  var has = function (v) { return +v > 0; }, g = +d.gallons, t = +d.total, p = +d.price;
  if (b.pump && [d.gallons, d.price, d.total].filter(has).length < 2) return false;
  if (b.odo && !has(d.odometer)) return false;
  if (g > 0 && t > 0) {
    if (p > 10) return false;
    var base = Math.floor(t / g * 100) / 100, fit = [base - .001, base + .009, base + .019].some(function (c) { return c >= 1 && Math.abs(g * c - t) <= .011; });
    if (!fit) return false;
  }
  return true;
}
function readPump_(b) {
  var stamp = picStamp_(b);
  var files = b.nosave ? {} : { pump: savePic_(b.pump, stamp + ' pump', b.name), odo: savePic_(b.odo, stamp + ' odometer', b.name) };
  var parts = [{ text:
    'You read gas-station fuel pump displays and car odometers for a fuel log. Reply with JSON only, exactly these keys:\n' +
    '{"gallons": number|null, "price": number|null, "total": number|null, "grade": string|null, "brand": string|null, ' +
    '"odometer": number|null, "swapped": boolean, "pump_issue": string|null, "odo_issue": string|null, "notes": string}\n' +
    'The photos are labelled pump / odometer, but the person may have taken them the other way round: read each photo for what it actually shows, and set swapped=true if the "pump" photo is really the odometer (or the other way round). ' +
    'pump_issue is about whichever photo actually shows the pump, odo_issue about whichever shows the odometer: null when it was read fine or no such photo was sent; otherwise ONE of "glare", "blurry", "dark", "cut_off", "wrong_subject", "display_off" describing why numbers could not be read from it. ' +
    'Most pump screens show only the sale TOTAL (labelled Sale, Total, $ or Amount) and the GALLONS (Gallons, Volume, Gal); the price per gallon is often on a separate sign or not in the photo at all, so it is usually null. ' +
    'The total is the dollar amount and is larger than the price per gallon; a price per gallon is always between $1 and $10. Never put the sale total in price. ' +
    'gallons = volume dispensed (3 decimals if shown). price = price per gallon in dollars (e.g. 2.799; a trailing 9/10 means .9 of a cent: 2.79 9/10 -> 2.799). ' +
    'total = sale amount in dollars. grade = the selected/lit fuel grade or its octane (e.g. "87", "Premium 93", "Diesel"). ' +
    'brand = the gas station brand if a logo or name is visible (e.g. "Shell", "Buc-ee\'s", "H-E-B"), else null. ' +
    'odometer = the car\'s TOTAL lifetime miles, usually labelled ODO: a whole number, normally 5 or 6 digits. ' +
    'Never report a trip meter (TRIP, TRIP A/B, often with a decimal), miles to empty/range, outside temperature, speed or fuel economy as the odometer. ' +
    'If the only mileage shown is a trip meter, set odometer to null and odo_issue to "wrong_subject". Use null for anything you cannot read with confidence; never guess. ' +
    (b.lastOdo ? 'For context, this car\'s previous odometer reading was ' + b.lastOdo + ' miles, so the new reading should be a bit higher. ' : '') +
    (b.lastPrice ? 'Last fill-up price was about $' + b.lastPrice + '/gal. ' : '') +
    'notes = a few words on anything unclear.' }];
  if (b.pump) parts.push({ text: 'Photo 1: the fuel pump.' }, { inline_data: { mime_type: 'image/jpeg', data: b.pump } });
  if (b.odo) parts.push({ text: (b.pump ? 'Photo 2' : 'Photo') + ': the instrument cluster / odometer.' }, { inline_data: { mime_type: 'image/jpeg', data: b.odo } });
  var g = gemini_(parts), d = g.data || {};
  if (!readOk_(b, d) && GEMINI_SECOND.indexOf(g.model) < 0) {   // second look by the full model; keep whichever reading holds together better
    try {
      var g2 = gemini_(parts, GEMINI_SECOND), d2 = g2.data || {};
      var score = function (x) { return (readOk_(b, x) ? 10 : 0) + ['gallons', 'price', 'total', 'odometer'].filter(function (k) { return +x[k] > 0; }).length; };
      if (score(d2) >= score(d)) { g = g2; d = d2; }
    } catch (e) { Logger.log('second look failed: ' + e.message); }
  }
  if (d.swapped) {   // taken the other way round: fix the Drive names and the links
    var tmp = files.pump; files.pump = files.odo; files.odo = tmp;
    if (!b.nosave) try { if (files.pump) DriveApp.getFileById(files.pump).setName(stamp + ' pump.jpg'); if (files.odo) DriveApp.getFileById(files.odo).setName(stamp + ' odometer.jpg'); } catch (e) {}
  }
  return { ok: true, read: d, model: g.model, files: files };
}
// Sends one fill-up photo to the app (full size, or a small preview). Only files inside "Maslin Garage Photos"
// are ever sent, so a file id can't be used to read anything else in the Drive.
function inPhotoFolder_(file) {
  var rootId = photoFolder_().getId(), seen = 0, q = [file.getParents()];
  while (q.length && seen < 20) {
    var it = q.shift();
    while (it.hasNext()) { var f = it.next(); seen++; if (f.getId() === rootId) return true; q.push(f.getParents()); }
  }
  return false;
}
function getPic_(id, thumb) {
  var f;
  try { f = DriveApp.getFileById(String(id || '')); } catch (e) { return { ok: false, error: 'no such photo' }; }
  if (f.isTrashed() || !inPhotoFolder_(f)) return { ok: false, error: 'not a fill-up photo' };
  var blob = thumb ? (f.getThumbnail() || f.getBlob()) : f.getBlob();
  return { ok: true, id: id, mime: blob.getContentType() || 'image/jpeg', data: Utilities.base64Encode(blob.getBytes()) };
}
/** Optional, run once: moves photos saved before v5.8 into a folder per car (uses the car name in the file name). */
function sortPhotos() {
  var root = photoFolder_(), it = root.getFiles(), names = readTab_('Cars').map(function (c) { return String(c.name); }), n = 0;
  while (it.hasNext()) {
    var f = it.next(), hit = names.filter(function (nm) { return nm && f.getName().indexOf(' ' + nm + ' ') >= 0; })[0];
    if (hit) { f.moveTo(carFolder_(hit)); n++; }
  }
  Logger.log('Moved ' + n + ' photos');
}
// ---------- Recalls & owner complaints (NHTSA's free data, by year / make / model) ----------
// Kept in Script Properties per car ("safety_<id>") and shown on the app's Service tab. No email: it all lives in the app.
function nhtsa_(path) {
  var r = UrlFetchApp.fetch('https://api.nhtsa.gov/' + path, { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('NHTSA ' + r.getResponseCode());
  var j = JSON.parse(r.getContentText()); return j.results || j.Results || [];
}
function dmy_(s, dayFirst) {   // NHTSA dates: recalls DD/MM/YYYY, complaints MM/DD/YYYY
  var m = String(s || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); if (!m) return '';
  var d = dayFirst ? m[1] : m[2], mo = dayFirst ? m[2] : m[1];
  return m[3] + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}
function checkSafety_(c) {
  var q = 'make=' + encodeURIComponent(c.make) + '&model=' + encodeURIComponent(c.model) + '&modelYear=' + encodeURIComponent(c.year);
  var props = PropertiesService.getScriptProperties(), key = 'safety_' + c.id, old = {};
  try { old = JSON.parse(props.getProperty(key) || '{}'); } catch (e) {}
  var seen = {}; (old.recalls || []).forEach(function (r) { seen[r.id] = r.first; });
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var recalls = nhtsa_('recalls/recallsByVehicle?' + q).map(function (r) {
    return { id: r.NHTSACampaignNumber, date: dmy_(r.ReportReceivedDate, true), component: r.Component || '', summary: String(r.Summary || '').slice(0, 700),
      remedy: String(r.Remedy || '').slice(0, 400), park: !!(r.parkIt || r.parkOutSide), first: seen[r.NHTSACampaignNumber] || (old.at ? today : '') };
  }).sort(function (a, b) { return String(b.date).localeCompare(String(a.date)); });
  var comp = nhtsa_('complaints/complaintsByVehicle?' + q), tally = {};
  comp.forEach(function (x) { String(x.components || 'Other').split(',').forEach(function (k) { k = k.trim(); if (k) tally[k] = (tally[k] || 0) + 1; }); });
  var top = Object.keys(tally).map(function (k) { return [k, tally[k]]; }).sort(function (a, b) { return b[1] - a[1]; }).slice(0, 4);
  var out = { at: new Date().toISOString(), recalls: recalls, complaints: { count: comp.length, top: top } };
  var txt = JSON.stringify(out);
  while (txt.length > 8500 && out.recalls.some(function (r) { return r.summary.length > 200; })) {   // property size limit
    out.recalls.forEach(function (r) { r.summary = r.summary.slice(0, Math.max(200, r.summary.length - 150)); }); txt = JSON.stringify(out);
  }
  props.setProperty(key, txt);
  return out;
}
/** Weekly: checks every owned car. Set it up by running setupWeekly once. */
function weeklySafety() {
  readTab_('Cars').filter(function (c) { return c.status !== 'retired' && c.year && c.make && c.model; })
    .forEach(function (c) { try { checkSafety_(c); } catch (e) { Logger.log(c.name + ': ' + e.message); } });
}
/** Run once: adds the weekly check (Mondays, ~6 am) and runs it now. */
function setupWeekly() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'weeklySafety') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('weeklySafety').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(6).create();
  weeklySafety(); Logger.log('Weekly recall check set up and run once.');
}
function getSafety_(b) {
  var props = PropertiesService.getScriptProperties(), out = {};
  readTab_('Cars').forEach(function (c) { var v = props.getProperty('safety_' + c.id); if (v) try { out[c.id] = JSON.parse(v); } catch (e) {} });
  if (b.check) { var c = readTab_('Cars').filter(function (x) { return x.id === b.check; })[0]; if (c && c.year && c.make && c.model) out[c.id] = checkSafety_(c); }
  return { ok: true, safety: out };
}
/** Times each model once with a tiny question (look in the log). Shows which is quickest right now. */
function testGeminiAll() {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  GEMINI_MODELS.forEach(function (m) {
    var t0 = Date.now(), cfg = { temperature: 0, responseMimeType: 'application/json', thinkingConfig: { thinkingLevel: THINK[m] || 'low' } };
    var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true,
      payload: JSON.stringify({ contents: [{ parts: [{ text: 'Reply with JSON {"ok": true}' }] }], generationConfig: cfg })
    });
    Logger.log(m + ' → ' + r.getResponseCode() + ' in ' + ((Date.now() - t0) / 1000).toFixed(1) + ' s' + (r.getResponseCode() === 200 ? '' : '  ' + r.getContentText().slice(0, 120)));
  });
}
/** Run once from the editor after adding GEMINI_KEY: checks the key works (look in the log). */
function testGemini() { Logger.log('Script ' + SCRIPT_VERSION); Logger.log(JSON.stringify(gemini_([{ text: 'Reply with JSON {"ok": true}' }]))); }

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
  if (body.action === 'checkpw') return json_({ ok: true, script: SCRIPT_VERSION });
  if (body.action === 'state') return json_(state_());
  if (body.action === 'getphoto') return json_(getPhoto_(String(body.car || '')));
  if (body.action === 'safety') { try { return json_(getSafety_(body)); } catch (err) { return json_({ ok: false, error: String(err.message || err) }); } }
  if (body.action === 'savepics') return json_(savePics_(body));
  if (body.action === 'getpic') return json_(getPic_(body.id, body.thumb));
  if (body.action === 'readpump') { try { return json_(readPump_(body)); } catch (err) { return json_({ ok: false, error: String(err.message || err) }); } }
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
