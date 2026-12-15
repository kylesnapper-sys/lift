/**
 * Q4 Lift → Google Sheet sync (Apps Script web app) — v3 (food log).
 *
 * Daily, Sets, Raw, and SyncLog behave exactly as in v2.
 * v3 adds a "Food" tab merged by stable id (not by replacing a whole date),
 * and returns those rows on GET and POST so the phone can pull chat-logged meals.
 *
 * UPDATE AN EXISTING DEPLOYMENT (one time, on a computer):
 *  1. Open the "Lift App Sync" sheet → Extensions → Apps Script.
 *  2. Copy the SECRET line already in Code.gs. The SECRET below is a placeholder.
 *  3. Select all of Code.gs, paste this file, put your real SECRET back, Save.
 *  4. Deploy → Manage deployments → pencil icon on the existing Web app.
 *       Version: New version. Click Deploy.
 *     Do NOT choose "New deployment". A new deployment changes the /exec URL
 *     and the phone would need the sync link pasted again.
 *  5. Leave Execute as: Me, and Who has access: Anyone.
 *
 * FIRST-TIME SETUP (only if this project has never been deployed):
 *  1. Paste this file into Code.gs (with your SECRET), Save.
 *  2. Deploy → New deployment → gear → Web app.
 *       Execute as: Me.  Who has access: Anyone.
 *  3. Authorize, then copy the /exec URL and send it to your coach.
 *
 * The SECRET stops anyone else from writing to the sheet. Keep it private.
 * Do not commit the real SECRET to the public GitHub repo.
 */
const SECRET = 'PASTE_EXISTING_SECRET';
const SHEET_ID = '11ZEWNngx59Yp0_dOoAcxZCRcqRc9metXbPeUWmrX0zE';

const HEADERS = {
  // First 12 columns are unchanged since v1; newer columns are only ever appended (the script adds missing ones itself).
  Daily:   ['date','week','weekday','workout','creatine','lifted','bjj','protein_g','pt','bodyweight_lb','exercises_done','notes',
            'water_oz','steps','prayer_quiet','food_tracked','read','mood','pt_mobility','pt_strength','shoulder_feel',
            'journal','spanish','cold_sauna','visualization'],
  Sets:    ['date','week','day','exercise_id','exercise','set','weight_lb','reps','rpe','done','main_lift'],
  Raw:     ['synced_at','rev','json_chunk'],
  SyncLog: ['received_at','rev','days','sets','client_sent_at'],
  // Food is hand-written by the coach and by the phone. Merged by id. Never date-replaced.
  Food:    ['id','date','name','kcal','protein_g','carbs_g','fat_g','updated','source','deleted']
};

function doGet(e) {
  if (!authorized_(e, null)) return json_({ ok: false, error: 'unauthorized' });
  var food = [];
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    lock.waitLock(15000);
    locked = true;
    food = readFood_(sheetFood_(openSS_()));
  } catch (err) {
    food = [];
  } finally {
    if (locked) lock.releaseLock();
  }
  return json_({ ok: true, app: 'q4lift-sync', time: new Date().toISOString(), food: food });
}

function doPost(e) {
  var body;
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ ok: false, error: 'bad json' }); }
  if (!authorized_(e, body)) return json_({ ok: false, error: 'unauthorized' });
  if (body.app !== 'q4lift' || !Array.isArray(body.dates)) return json_({ ok: false, error: 'bad payload' });

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var ss = openSS_();
    var result = applySnapshot_(ss, body);
    // Food is best-effort: a food-tab problem must not fail the lift sync.
    var food = [];
    var foodError = null;
    try {
      if (Array.isArray(body.food) && body.food.length) food = mergeFood_(ss, body.food);
      else food = readFood_(sheetFood_(ss));
    } catch (err) {
      foodError = String(err && err.message || err);
      try { food = readFood_(sheetFood_(ss)); } catch (e2) { food = []; }
    }
    var out = Object.assign({ ok: true }, result, { food: food });
    if (foodError) out.foodError = foodError;
    return json_(out);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function authorized_(e, body) {
  var t = (e && e.parameter && e.parameter.token) || (body && body.token) || '';
  return typeof t === 'string' && t.length > 0 && t === SECRET;
}

function openSS_() {
  try { var a = SpreadsheetApp.getActiveSpreadsheet(); if (a) return a; } catch (err) {}
  return SpreadsheetApp.openById(SHEET_ID);
}

function sheet_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  var hdr = HEADERS[name];
  // Make sure the grid is wide enough, then (re)write the header row so columns added in newer app versions appear automatically.
  if (sh.getMaxColumns() < hdr.length) sh.insertColumnsAfter(sh.getMaxColumns(), hdr.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, hdr.length).setValues([hdr]);
  sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@'); // keep dates as plain YYYY-MM-DD text
  return sh;
}

function sheetFood_(ss) {
  var sh = ss.getSheetByName('Food');
  if (!sh) sh = ss.insertSheet('Food');
  var hdr = HEADERS.Food;
  if (sh.getMaxColumns() < hdr.length) sh.insertColumnsAfter(sh.getMaxColumns(), hdr.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, hdr.length).setValues([hdr]);
  sh.setFrozenRows(1);
  // id, date, and updated stay text so Sheets does not turn YYYY-MM-DD or ISO timestamps into Date values.
  var rows = Math.max(sh.getMaxRows(), 2);
  sh.getRange(1, 1, rows, 2).setNumberFormat('@');
  sh.getRange(1, 8, rows, 1).setNumberFormat('@');
  return sh;
}

function key_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v);
}

/** Calendar date in America/Chicago. Strings already starting with YYYY-MM-DD are kept as written. */
function keyDate_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v, 'America/Chicago', 'yyyy-MM-dd');
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : '';
}

function keyTime_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v.toISOString();
  return String(v == null ? '' : v).trim();
}

function timeMs_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v.getTime();
  var s = String(v == null ? '' : v).trim();
  if (!s) return 0;
  var t = Date.parse(s);
  return isNaN(t) ? 0 : t;
}

function numCell_(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (typeof v === 'number') return isFinite(v) ? v : '';
  var n = Number(String(v).trim());
  return isFinite(n) ? n : '';
}

function round1_(v) {
  if (v === '' || v == null) return '';
  var n = Number(v);
  if (!isFinite(n)) return '';
  return Math.round(n * 10) / 10;
}

function deletedCell_(v) {
  return v === true || v === 1 || String(v).trim().toUpperCase() === 'TRUE';
}

/** Replace all rows whose date is in `dates` with `newRows`; keep other dates; sort by date (stable). */
function upsert_(sh, ncol, dates, newRows) {
  var set = {};
  dates.forEach(function (d) { set[d] = true; });
  var last = sh.getLastRow();
  var keep = [];
  if (last > 1) {
    keep = sh.getRange(2, 1, last - 1, ncol).getValues()
      .filter(function (r) { var k = key_(r[0]); return k !== '' && !set[k]; })
      .map(function (r) { r[0] = key_(r[0]); return r; });
    sh.getRange(2, 1, last - 1, ncol).clearContent();
  }
  var rows = keep.concat(newRows.map(function (r) {
    var out = r.slice(0, ncol); while (out.length < ncol) out.push('');
    return out.map(function (v) { return v === null || v === undefined ? '' : v; });
  }));
  rows.forEach(function (r, i) { r.__i = i; });
  rows.sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : a.__i - b.__i; });
  var clean = rows.map(function (r) { return r.slice(0, ncol).map(safe_); });
  if (clean.length) sh.getRange(2, 1, clean.length, ncol).setValues(clean);
  return clean.length;
}

function applySnapshot_(ss, body) {
  var now = new Date().toISOString();
  var daily = sheet_(ss, 'Daily'), sets = sheet_(ss, 'Sets'), raw = sheet_(ss, 'Raw'), log = sheet_(ss, 'SyncLog');
  var dates = body.dates.map(String);
  var dRows = (body.daily || []).filter(function (r) { return r && r[0]; });
  var sRows = (body.sets || []).filter(function (r) { return r && r[0]; });
  // Only touch dates that are in this snapshot; dates missing from the phone are never deleted.
  var nDaily = upsert_(daily, HEADERS.Daily.length, dates, dRows);
  var nSets = upsert_(sets, HEADERS.Sets.length, dates, sRows);

  // Latest full snapshot (JSON split into 40k-char cells), only if it has data (protects against a wiped phone).
  if (body.raw && body.raw.days && Object.keys(body.raw.days).length) {
    var s = JSON.stringify(body.raw), chunks = [];
    for (var i = 0; i < s.length; i += 40000) chunks.push([now, body.rev || '', safe_(s.slice(i, i + 40000))]);
    var rl = raw.getLastRow();
    if (rl > 1) raw.getRange(2, 1, rl - 1, 3).clearContent();
    raw.getRange(2, 1, chunks.length, 3).setValues(chunks);
  }
  log.appendRow([now, body.rev || '', dates.length, sRows.length, body.sentAt || '']);
  var ll = log.getLastRow();
  if (ll > 501) log.deleteRows(2, ll - 501); // keep last 500 sync records
  return { days: nDaily, sets: nSets, rev: body.rev || null, at: now };
}

function rowToFood_(r) {
  var id = String(r[0] == null ? '' : r[0]).trim();
  if (!id) return null;
  var kcal = numCell_(r[3]);
  return {
    id: id,
    date: keyDate_(r[1]),
    name: String(r[2] == null ? '' : r[2]),
    kcal: kcal === '' ? '' : Math.round(kcal),
    protein_g: round1_(numCell_(r[4])),
    carbs_g: round1_(numCell_(r[5])),
    fat_g: round1_(numCell_(r[6])),
    updated: keyTime_(r[7]),
    source: String(r[8] == null ? '' : r[8]),
    deleted: deletedCell_(r[9])
  };
}

function normFoodIn_(raw) {
  if (!raw || typeof raw !== 'object') return null;
  var id = String(raw.id == null ? '' : raw.id).trim();
  if (!/^[A-Za-z0-9][A-Za-z0-9_-]{0,79}$/.test(id)) return null;
  var date = keyDate_(raw.date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return null;
  var kcal = numCell_(raw.kcal);
  if (kcal === '') return null;
  kcal = Math.round(kcal);
  if (kcal < 0 || kcal > 20000) return null;
  var source = String(raw.source || '');
  if (source !== 'phone' && source !== 'coach') source = 'phone';
  return {
    id: id,
    date: date,
    name: String(raw.name == null ? '' : raw.name).slice(0, 80),
    kcal: kcal,
    protein_g: round1_(numCell_(raw.protein_g)),
    carbs_g: round1_(numCell_(raw.carbs_g)),
    fat_g: round1_(numCell_(raw.fat_g)),
    updated: keyTime_(raw.updated),
    source: source,
    deleted: deletedCell_(raw.deleted)
  };
}

/** Pure id-merge used by mergeFood_. Newer updated wins; equal or older leaves the sheet row. */
function mergeMaps_(byId, incoming) {
  (incoming || []).forEach(function (raw) {
    var row = normFoodIn_(raw);
    if (!row) return;
    var cur = byId[row.id];
    if (!cur) {
      if (row.deleted) return;
      byId[row.id] = row;
    } else if (timeMs_(row.updated) > timeMs_(cur.updated)) {
      byId[row.id] = row;
    }
  });
  return byId;
}

function readFood_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, HEADERS.Food.length).getValues();
  var out = [];
  vals.forEach(function (r) {
    var row = rowToFood_(r);
    if (row && row.date) out.push(row);
  });
  return out;
}

/**
 * Merge phone rows into the sheet by id.
 * A newer `updated` replaces the row. Equal or older timestamps leave the sheet row
 * (so a coach edit is not clobbered by an echo of the phone's older copy).
 * Ids the phone has never seen stay on the sheet. Brand-new deleted ids are skipped.
 */
function mergeFood_(ss, incoming) {
  var sh = sheetFood_(ss);
  var byId = {};
  readFood_(sh).forEach(function (r) { byId[r.id] = r; });
  mergeMaps_(byId, incoming);
  var rows = Object.keys(byId).map(function (k) { return byId[k]; });
  rows.sort(function (a, b) {
    if (a.date < b.date) return -1;
    if (a.date > b.date) return 1;
    if ((a.updated || '') < (b.updated || '')) return -1;
    if ((a.updated || '') > (b.updated || '')) return 1;
    return a.id < b.id ? -1 : a.id > b.id ? 1 : 0;
  });
  var ncol = HEADERS.Food.length;
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, ncol).clearContent();
  if (rows.length) {
    var values = rows.map(function (r) {
      return [r.id, r.date, safe_(r.name), r.kcal, r.protein_g, r.carbs_g, r.fat_g, r.updated || '', safe_(r.source || ''), r.deleted ? true : false];
    });
    sh.getRange(2, 1, values.length, ncol).setValues(values);
  }
  return rows;
}

/** Text starting with = + - @ would be treated as a formula; a leading ' stores it as plain text. */
function safe_(v) {
  return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
