/**
 * toka-brewlog-backend.gs
 * Backend for the toka brewlog app: a Google Apps Script web app over the
 * spreadsheet it is bound to. Every app page has its own tab, named after
 * the page (First fermentation, Bottling, Labo, Sales, ...).
 *
 * Setup:
 *   1. Open the spreadsheet → Extensions → Apps Script.
 *   2. Delete any existing code, paste this file, Save.
 *   3. Deploy → New deployment → Web app → Execute as: Me →
 *      Who has access: Anyone → Deploy. Copy the /exec URL.
 *   4. Paste that URL into the app (DEFAULT_API_URL in index.html).
 *
 * Re-deploying after an update: Deploy → Manage deployments → edit
 * (pencil) → Version: NEW VERSION → Deploy. The URL stays the same.
 *
 * Units: sugar in kg; hot water, cold water and SCOBY in litres.
 * A tab is created with its headers the first time it's needed, and any
 * missing column is added automatically (see ensureSheet_).
 */

var SHEET_NAME = 'First fermentation';
var BOTTLES_SHEET = 'Bottling';
var INFUSIONS_SHEET = 'Infusion';
var READINGS_SHEET = 'Labo';
var PRODUCTION_SHEET = 'Production timeline';
var DAILY_OPS_SHEET = 'Daily operations';

var VERSION = '89 (top-up sugar per litre in the recipe)';

var HEADERS = [
  'batch_pk', 'batch_id', 'creation_date', 'vessel', 'total_l',
  'sugar_kg', 'sugar_source',
  'tea_g', 'tea_type', 'steep',
  'hot_l', 'cold_l', 'water_source',
  'scoby_l',
  'notes', 'archived',
  // Split-off branches: the batch this one was taken from, when, and how
  // many litres. Empty for normal batches.
  'parent_f1_pk', 'split_date', 'split_l',
  // The batch (usually a split-off jar) whose SCOBY started this one.
  'starter_f1_pk',
  // Continuous-brew tanks (CB-…): fresh sweet tea added over time, as JSON
  // [{date, l, teaG, sugarKg, notes}]. Empty for normal batches.
  'topups'
];

// Vessel display order. Used as the same-date tie-breaker.
var VESSEL_ORDER = [
  'TANK 1', 'TANK 2', 'TANK 3',
  'JAR 1', 'JAR 2', 'JAR 3', 'JAR 4', 'JAR 5', 'JAR 6', 'JAR 7', 'JAR 8'
];

// Columns for the bottling (second fermentation) sheet. The source batch's
// date is looked up live from batch_pk_fk (see batchDatesByUid_).
var BOTTLE_HEADERS = [
  'bottle_pk', 'bottle_id', 'batch_pk_fk', 'batch_id_ref',
  'bottling_date', 'fridge_date', 'volume_ml',
  'sugar_g', 'yeast_mg',
  'flavor1_name', 'flavor1_g', 'flavor2_name', 'flavor2_g',
  'flavor3_name', 'flavor3_g', 'flavor4_name', 'flavor4_g',
  'count', 'group_key', 'notes', 'archived',
  'syrup_ml'   // sugar syrup per bottle (ml); sugar_g then holds the sugar it contains
];
var MAX_FLAVORS = 4;

/* ---------- sheet helpers ---------- */

// Returns the tab, creating it with its headers if needed, and adds any
// missing header column at the end (existing data is never moved).
function ensureSheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    return sh;
  }
  var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  for (var h = 0; h < headers.length; h++) {
    if (hdr.indexOf(headers[h]) === -1) {
      var c = sh.getLastColumn() + 1;
      sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@');
      sh.getRange(1, c).setValue(headers[h]);
      hdr.push(headers[h]);
    }
  }
  return sh;
}

function getSheet_() { return ensureSheet_(SHEET_NAME, HEADERS); }

function headerMap_(sh) {
  var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var map = {};
  for (var i = 0; i < hdr.length; i++) map[hdr[i]] = i;
  return map;
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ymd_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return (val == null) ? '' : String(val);
}

function truthy_(v) {
  return v === true || String(v).toLowerCase() === 'yes' || String(v).toLowerCase() === 'true';
}

// Accepts a plain value, or a {v: value} object.
function plain_(x) {
  if (x && typeof x === 'object' && 'v' in x) return (x.v == null ? '' : x.v);
  return (x == null ? '' : x);
}

/* ---------- row <-> object ---------- */

function buildRow_(b, ncols, map) {
  b = b || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }

  set('batch_pk', b.uid || '');
  set('batch_id', b.id || '');
  set('creation_date', b.date || '');
  set('vessel', b.vessel || '');
  set('total_l', plain_(b.totalVolume));       // L (auto = hot+cold+starter, editable)
  set('sugar_kg', plain_(b.sugar));            // kg
  set('sugar_source', b.sugarSource || '');
  set('tea_g', (b.tea == null ? '' : b.tea));
  set('tea_type', b.teaType || '');
  set('steep', b.steep || '');
  set('hot_l', plain_(b.hotWater));            // L
  set('cold_l', plain_(b.coldWater));          // L
  set('water_source', b.waterSource || '');
  set('scoby_l', plain_(b.starter));           // L (SCOBY liquid)
  set('notes', b.notes || '');
  set('archived', b.archived ? 'yes' : '');
  set('parent_f1_pk', b.parentUid || '');
  set('split_date', b.splitDate || '');
  set('split_l', plain_(b.splitLitres));
  set('starter_f1_pk', b.starterUid || '');
  // Top-ups: sent as a list; an older client that doesn't send them keeps
  // what's in the sheet (topupsRaw, filled in by 'update').
  set('topups', Array.isArray(b.topups) ? (b.topups.length ? JSON.stringify(b.topups) : '') : (b.topupsRaw || ''));
  return row;
}

function vesselRank_(v) {
  return VESSEL_ORDER.indexOf(v); // -1 for unknown -> bottom within a date
}

function sortBatches_(a, b) {
  var da = String(a.date || ''), db = String(b.date || '');
  if (da !== db) return (da < db) ? 1 : -1;             // newer date on top
  return vesselRank_(b.vessel) - vesselRank_(a.vessel); // later vessel on top
}

function parseTopups_(v) {
  if (!v) return [];
  try { var a = JSON.parse(String(v)); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}

function readAll_() {
  var sh = getSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }

  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (!g(r, 'batch_pk') && !g(r, 'batch_id')) continue;
    out.push({
      uid: String(g(r, 'batch_pk')),
      id: g(r, 'batch_id'),
      date: ymd_(g(r, 'creation_date')),
      vessel: g(r, 'vessel'),
      totalVolume: g(r, 'total_l'),
      sugar: g(r, 'sugar_kg'),
      sugarSource: g(r, 'sugar_source'),
      tea: g(r, 'tea_g'),
      teaType: g(r, 'tea_type'),
      steep: g(r, 'steep'),
      hotWater: g(r, 'hot_l'),
      coldWater: g(r, 'cold_l'),
      waterSource: g(r, 'water_source'),
      starter: g(r, 'scoby_l'),
      notes: g(r, 'notes'),
      archived: truthy_(g(r, 'archived')),
      parentUid: String(g(r, 'parent_f1_pk') || ''),
      splitDate: ymd_(g(r, 'split_date')),
      splitLitres: g(r, 'split_l'),
      starterUid: String(g(r, 'starter_f1_pk') || ''),
      topups: parseTopups_(g(r, 'topups'))
    });
  }
  out.sort(sortBatches_);
  return out;
}

// Looks up each batch's date by its batch_pk, so bottles/infusions can
// resolve their source batch's date live instead of storing their own
// duplicate copy of it in a batch_date_ref column.
function batchDatesByUid_() {
  var batches = readAll_();
  var map = {};
  for (var i = 0; i < batches.length; i++) map[batches[i].uid] = batches[i].date;
  return map;
}

// Generic "find the row whose primary-key column equals val" helper,
// shared by the batches, bottles and readings sheets (each has its own
// pk column name: batch_pk / bottle_pk / reading_pk).
function findRowByKey_(sh, map, keyCol, val) {
  var data = sh.getDataRange().getValues();
  var kc = map[keyCol];
  if (kc == null) return -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][kc]) === String(val)) return i + 1;
  }
  return -1;
}

/* ---------- bottles (second fermentation) ---------- */

function getBottlesSheet_() { return ensureSheet_(BOTTLES_SHEET, BOTTLE_HEADERS); }

function buildBottleRow_(b, ncols, map) {
  b = b || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }

  set('bottle_pk', b.uid || '');
  set('bottle_id', b.bottleId || '');
  set('batch_pk_fk', b.relF1Uid || '');
  set('batch_id_ref', b.relF1Id || '');
  set('bottling_date', b.bottlingDate || '');
  set('fridge_date', b.fridgeDate || '');
  set('volume_ml', plain_(b.volumeMl));
  set('sugar_g', plain_(b.sugarG));
  set('yeast_mg', plain_(b.yeastMg));
  var fl = b.flavours || [];
  for (var f = 0; f < MAX_FLAVORS; f++) {
    var item = fl[f] || {};
    set('flavor' + (f + 1) + '_name', item.name || '');
    set('flavor' + (f + 1) + '_g', (item.g == null ? '' : item.g));
  }
  set('count', (b.count == null || b.count === '') ? '' : b.count);
  set('group_key', b.groupUid || '');
  set('notes', b.notes || '');
  set('archived', b.archived ? 'yes' : '');
  set('syrup_ml', plain_(b.syrupMl));
  return row;
}

function sortBottles_(a, b) {
  var da = String(a.bottlingDate || ''), db = String(b.bottlingDate || '');
  if (da !== db) return (da < db) ? 1 : -1;             // newer bottling date on top
  var ia = String(a.bottleId || ''), ib = String(b.bottleId || '');
  if (ia !== ib) return (ia < ib) ? 1 : -1;             // tie-break by bottle id desc
  return 0;
}

function readAllBottles_() {
  var sh = getBottlesSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }
  var batchDates = batchDatesByUid_();

  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (!g(r, 'bottle_pk') && !g(r, 'bottle_id')) continue;
    var flavours = [];
    for (var f = 0; f < MAX_FLAVORS; f++) {
      var nm = g(r, 'flavor' + (f + 1) + '_name');
      var gr = g(r, 'flavor' + (f + 1) + '_g');
      if ((nm !== '' && nm != null) || (gr !== '' && gr != null)) {
        flavours.push({ name: nm, g: gr });
      }
    }
    var relUid = g(r, 'batch_pk_fk');
    out.push({
      uid: String(g(r, 'bottle_pk')),
      bottleId: g(r, 'bottle_id'),
      relF1Uid: relUid,
      relF1Id: g(r, 'batch_id_ref'),
      relF1Date: batchDates[relUid] || '',
      bottlingDate: ymd_(g(r, 'bottling_date')),
      fridgeDate: ymd_(g(r, 'fridge_date')),
      volumeMl: g(r, 'volume_ml'),
      sugarG: g(r, 'sugar_g'),
      yeastMg: g(r, 'yeast_mg'),
      flavours: flavours,
      count: g(r, 'count'),
      groupUid: g(r, 'group_key'),
      notes: g(r, 'notes'),
      archived: truthy_(g(r, 'archived')),
      syrupMl: g(r, 'syrup_ml')
    });
  }
  out.sort(sortBottles_);
  return out;
}

/* ---------- infusions (spice steep between F1 and bottling) ---------- */

// The source batch's date is looked up live from batch_pk_fk; the strain
// date isn't stored — the app takes it from the bottling sourced from it.
var INFUSION_HEADERS = [
  'infusion_pk', 'infusion_id', 'batch_pk_fk', 'batch_id_ref',
  'vessel', 'volume_l', 'infusion_date',
  'flavor1_name', 'flavor1_g', 'flavor2_name', 'flavor2_g',
  'flavor3_name', 'flavor3_g', 'flavor4_name', 'flavor4_g',
  'notes', 'archived'
];

function getInfusionsSheet_() { return ensureSheet_(INFUSIONS_SHEET, INFUSION_HEADERS); }

function buildInfusionRow_(b, ncols, map) {
  b = b || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }

  set('infusion_pk', b.uid || '');
  set('infusion_id', b.id || '');
  set('batch_pk_fk', b.relF1Uid || '');
  set('batch_id_ref', b.relF1Id || '');
  set('vessel', b.vessel || '');
  set('volume_l', (b.volumeL == null ? '' : b.volumeL));
  set('infusion_date', b.startDate || '');
  var fl = b.flavours || [];
  for (var f = 0; f < MAX_FLAVORS; f++) {
    var item = fl[f] || {};
    set('flavor' + (f + 1) + '_name', item.name || '');
    set('flavor' + (f + 1) + '_g', (item.g == null ? '' : item.g));
  }
  set('notes', b.notes || '');
  set('archived', b.archived ? 'yes' : '');
  return row;
}

function sortInfusions_(a, b) {
  var da = String(a.startDate || ''), db = String(b.startDate || '');
  if (da !== db) return (da < db) ? 1 : -1;             // newer start date on top
  var ia = String(a.id || ''), ib = String(b.id || '');
  if (ia !== ib) return (ia < ib) ? 1 : -1;
  return 0;
}

function readAllInfusions_() {
  var sh = getInfusionsSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }
  var batchDates = batchDatesByUid_();

  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (!g(r, 'infusion_pk') && !g(r, 'infusion_id')) continue;
    var flavours = [];
    for (var f = 0; f < MAX_FLAVORS; f++) {
      var nm = g(r, 'flavor' + (f + 1) + '_name');
      var gr = g(r, 'flavor' + (f + 1) + '_g');
      if ((nm !== '' && nm != null) || (gr !== '' && gr != null)) {
        flavours.push({ name: nm, g: gr });
      }
    }
    var relUid = g(r, 'batch_pk_fk');
    out.push({
      uid: String(g(r, 'infusion_pk')),
      id: g(r, 'infusion_id'),
      relF1Uid: relUid,
      relF1Id: g(r, 'batch_id_ref'),
      relF1Date: batchDates[relUid] || '',
      vessel: g(r, 'vessel'),
      volumeL: g(r, 'volume_l'),
      startDate: ymd_(g(r, 'infusion_date')),
      flavours: flavours,
      notes: g(r, 'notes'),
      archived: truthy_(g(r, 'archived'))
    });
  }
  out.sort(sortInfusions_);
  return out;
}

/* ---------- readings (testing data) ---------- */

var READING_HEADERS = [
  'reading_pk', 'vessel_fk', 'vessel_id', 'test_date', 'brix', 'ph', 'temp', 'notes'
];

function getReadingsSheet_() { return ensureSheet_(READINGS_SHEET, READING_HEADERS); }

function buildReadingRow_(r, ncols, map) {
  r = r || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }
  set('reading_pk', r.uid || '');
  set('vessel_fk', r.batchUid || '');
  set('vessel_id', r.batchId || '');
  set('test_date', r.date || '');
  set('brix', plain_(r.brix));
  set('ph', plain_(r.ph));
  set('temp', plain_(r.temp));
  set('notes', r.notes || '');
  return row;
}

function sortReadings_(a, b) {
  var da = String(a.date || ''), db = String(b.date || '');
  if (da !== db) return (da < db) ? 1 : -1;        // newest reading on top
  var ia = String(a.batchId || ''), ib = String(b.batchId || '');
  if (ia !== ib) return (ia < ib) ? 1 : -1;
  return 0;
}

function readAllReadings_() {
  var sh = getReadingsSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }

  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (!g(r, 'reading_pk') && !g(r, 'vessel_fk') && !g(r, 'test_date')) continue;
    out.push({
      uid: String(g(r, 'reading_pk')),
      batchUid: g(r, 'vessel_fk'),
      batchId: g(r, 'vessel_id'),
      date: ymd_(g(r, 'test_date')),
      brix: g(r, 'brix'),
      ph: g(r, 'ph'),
      temp: g(r, 'temp'),
      notes: g(r, 'notes')
    });
  }
  out.sort(sortReadings_);
  return out;
}

/* ---------- daily operations (checklist + planned brews + planned
   infusions, all sharing one sheet) ----------
   These three Today-page features \u2014 the free-text checklist, "time to brew
   the next batch" cards, and "plan an infusion" cards \u2014 are all small,
   forward-looking planning items, so they live together in a single sheet
   with a `kind` column telling rows apart, instead of three sheets that are
   each mostly-empty columns for the other two kinds. Every column not used
   by a given kind is just left blank on that row. */

var DAILY_OPS_HEADERS = [
  'item_pk', 'kind', 'text', 'done',
  'plan_date', 'volume_l', 'source_f1_pk', 'vessel',
  'flavor1_name', 'flavor1_g', 'flavor2_name', 'flavor2_g',
  'flavor3_name', 'flavor3_g', 'flavor4_name', 'flavor4_g',
  'note_hot', 'note_tea', 'note_sugar', 'note_cold', 'note_starter',
  'linked_infusion_pk',
  'move_pill'   // planned brew: log the RAPT Pill as moved into the new batch when brewed (v83)
];

function getDailyOpsSheet_() { return ensureSheet_(DAILY_OPS_SHEET, DAILY_OPS_HEADERS); }

/* ---- checklist rows (kind = 'checklist') ---- */
function buildChecklistRow_(it, ncols, map) {
  it = it || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }
  set('item_pk', it.id || '');
  set('kind', 'checklist');
  set('text', it.text || '');
  set('done', it.done ? 'yes' : '');
  return row;
}

// No explicit sort — items stay in the order they were added.
function readAllChecklist_() {
  var sh = getDailyOpsSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (g(r, 'kind') !== 'checklist') continue;
    if (!g(r, 'item_pk') && !g(r, 'text')) continue;
    out.push({
      id: String(g(r, 'item_pk')),
      text: g(r, 'text'),
      done: truthy_(g(r, 'done'))
    });
  }
  return out;
}

/* ---- planned infusions (kind = 'infusion') ----
   A forward-looking counterpart to the infusions sheet: the user jots down
   an infusion they intend to do on some future date (litres, vessel, spice
   list) and checks it off once it's actually been done. Kept apart from the
   real `infusions` sheet rather than an early row there \u2014 a plan isn't a
   real infusion yet (no lineage links, no strain/bottle chain), so keeping
   it separate avoids half-populated rows in the real production data. */
function buildPlannedInfusionRow_(p, ncols, map) {
  p = p || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }
  set('item_pk', p.id || '');
  set('kind', 'infusion');
  set('plan_date', p.date || '');
  set('volume_l', (p.liters == null ? '' : p.liters));
  set('source_f1_pk', p.sourceF1Uid || '');
  set('vessel', p.vessel || '');
  var fl = p.flavours || [];
  for (var f = 0; f < MAX_FLAVORS; f++) {
    var item = fl[f] || {};
    set('flavor' + (f + 1) + '_name', item.name || '');
    set('flavor' + (f + 1) + '_g', (item.g == null ? '' : item.g));
  }
  set('done', p.done ? 'yes' : '');
  set('linked_infusion_pk', p.linkedInfusionUid || '');
  return row;
}

// No explicit sort here — the frontend sorts by planned date itself (same
// as it already does for planned brews), so plain append order is fine.
function readAllPlannedInfusions_() {
  var sh = getDailyOpsSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (g(r, 'kind') !== 'infusion') continue;
    if (!g(r, 'item_pk')) continue;
    var flavours = [];
    for (var f = 0; f < MAX_FLAVORS; f++) {
      var nm = g(r, 'flavor' + (f + 1) + '_name');
      var gr = g(r, 'flavor' + (f + 1) + '_g');
      if ((nm !== '' && nm != null) || (gr !== '' && gr != null)) {
        flavours.push({ name: nm, g: gr });
      }
    }
    out.push({
      id: String(g(r, 'item_pk')),
      date: ymd_(g(r, 'plan_date')),
      liters: g(r, 'volume_l'),
      sourceF1Uid: String(g(r, 'source_f1_pk') || ''),
      vessel: g(r, 'vessel'),
      flavours: flavours,
      done: truthy_(g(r, 'done')),
      linkedInfusionUid: String(g(r, 'linked_infusion_pk') || '')
    });
  }
  return out;
}

/* ---- planned brews (kind = 'brew') ----
   The "time to brew the next batch" cards — a target date, target volume,
   a free-text note per ingredient line, and a done flag. Same reasoning as
   planned infusions above: a plan, not a real batch row yet, and needs to
   be visible from any device (not just the one it was typed on). */
function buildPlannedBrewRow_(p, ncols, map) {
  p = p || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }
  var notes = p.notes || {};
  set('item_pk', p.id || '');
  set('kind', 'brew');
  set('plan_date', p.date || '');
  set('volume_l', (p.targetVolume == null ? '' : p.targetVolume));
  set('note_hot', notes.hot || '');
  set('note_tea', notes.tea || '');
  set('note_sugar', notes.sugar || '');
  set('note_cold', notes.cold || '');
  set('note_starter', notes.starter || '');
  set('done', p.done ? 'yes' : '');
  set('vessel', p.vessel || '');
  set('source_f1_pk', p.starterUid || '');   // SCOBY source batch
  set('move_pill', p.movePill ? 'yes' : '');
  return row;
}

// No explicit sort — the frontend sorts by planned date itself.
function readAllPlannedBrews_() {
  var sh = getDailyOpsSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (g(r, 'kind') !== 'brew') continue;
    if (!g(r, 'item_pk')) continue;
    out.push({
      id: String(g(r, 'item_pk')),
      date: ymd_(g(r, 'plan_date')),
      targetVolume: g(r, 'volume_l'),
      notes: {
        hot: g(r, 'note_hot'),
        tea: g(r, 'note_tea'),
        sugar: g(r, 'note_sugar'),
        cold: g(r, 'note_cold'),
        starter: g(r, 'note_starter')
      },
      done: truthy_(g(r, 'done')),
      vessel: g(r, 'vessel'),
      starterUid: g(r, 'source_f1_pk'),   // SCOBY source batch
      movePill: truthy_(g(r, 'move_pill'))
    });
  }
  return out;
}

/* ---------- ingredient purchases (Operations > Spice inventory) ----------
   One row per purchase of an ingredient (tea, sugar, a spice, yeast, ...):
   date, ingredient name, amount + unit as bought, notes. What's LEFT is
   never stored — the page works it out from these purchases minus what the
   batches / infusions / bottles have used since. */
var INGREDIENT_SHEET = 'Spice inventory';
var INGREDIENT_HEADERS = ['purchase_pk', 'purchase_date', 'ingredient', 'amount', 'unit', 'notes'];

function getIngredientSheet_() { return ensureSheet_(INGREDIENT_SHEET, INGREDIENT_HEADERS); }

function buildIngredientRow_(e, ncols, map) {
  e = e || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }
  set('purchase_pk', e.id || '');
  set('purchase_date', e.date || '');
  set('ingredient', e.ingredient || '');
  set('amount', (e.amount == null ? '' : e.amount));
  set('unit', e.unit || '');
  set('notes', e.notes || '');
  return row;
}

function readAllIngredientPurchases_() {
  var sh = getIngredientSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (!g(r, 'purchase_pk')) continue;
    out.push({
      id: String(g(r, 'purchase_pk')),
      date: ymd_(g(r, 'purchase_date')),
      ingredient: String(g(r, 'ingredient') || ''),
      amount: g(r, 'amount'),
      unit: String(g(r, 'unit') || ''),
      notes: String(g(r, 'notes') || '')
    });
  }
  return out;
}

/* ---------- Sales CRM (Business > Sales) ----------
   Three tabs:
   - "Customers":   one row per buyer (name, B2B/B2C, contact, phone, email,
                    address, optional "reorder every N days", notes).
   - "Sales":       one row per order (= one invoice): invoice number, date,
                    customer, channel, paid, whether it takes bottles out of
                    Bottle inventory, notes.
   - "Sales lines": one row per product on an order (size, flavour, qty,
                    price per bottle), linked to its order by order_fk.
   Saving an order replaces its lines and its automatic "sold" rows in
   Bottle inventory in one go, so the three never drift apart. Invoice
   numbers are TOKA-<year>-<NNN>, restarting at 001 each year. */
var SALES_SHEET = 'Sales';
var SALES_LINES_SHEET = 'Sales lines';
var CUSTOMERS_SHEET = 'Customers';
var ORDER_HEADERS = ['order_pk', 'invoice_no', 'order_date', 'customer_fk', 'customer_name', 'channel', 'paid', 'paid_date', 'deduct_stock', 'notes', 'complimentary', 'delivery', 'delivery_fee', 'shopify_order', 'courier_ref', 'courier_status', 'free_kind', 'payment', 'payout_date', 'delivered_by'];   // delivered_by (v84): '' = Veloz (default for a delivery), 'us' = delivered by toka itself   // payout_date: cash on delivery — the day Veloz paid it out to toka   // payment: how the customer pays — whish, cash, veloz (cash on delivery, Veloz pays out later), transfer   // free_kind (complimentary orders): 'complimentary' (a client) or 'sample' (a prospect)   // delivery_fee: paid to the courier, not toka revenue
var LINE_HEADERS = ['line_pk', 'order_fk', 'size', 'flavour', 'qty', 'unit_price', 'bottling', 'manual_price', 'free'];   // free (v88): 'yes' = complimentary bottles on a paid order (price 0, they leave stock as consumed)   // bottling: the batch sold (Bottle inventory key "<date>|<bottle IDs>"), empty = any
var CUSTOMER_HEADERS = ['customer_pk', 'name', 'alias', 'type', 'contact_person', 'phone', 'email', 'address', 'area', 'reorder_days', 'notes', 'created_date', 'reached_out'];   // reached_out: date we last reached out about a reorder

function rowFrom_(obj, ncols, map) {
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  for (var k in obj) if (map[k] != null) row[map[k]] = (obj[k] == null ? '' : obj[k]);
  return row;
}
function readSheetObjects_(sh, keyCol) {
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i], o = {};
    for (var k in map) o[k] = r[map[k]];
    if (!o[keyCol]) continue;
    out.push(o);
  }
  return out;
}
// Deletes every data row whose column `col` equals `val` (bottom-up).
function deleteRowsWhere_(sh, col, val) {
  var map = headerMap_(sh);
  if (map[col] == null || sh.getLastRow() < 2) return 0;
  var vals = sh.getRange(2, map[col] + 1, sh.getLastRow() - 1, 1).getValues();
  var n = 0;
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]) === String(val)) { sh.deleteRow(i + 2); n++; }
  }
  return n;
}

// ---- RAPT Pill moves (v80) ----
// One row per time the RAPT Pill (device Toka1) is moved into a batch, never
// overwritten: the RAPT script (other sheet) needs the history to know which
// batch the Pill was in at any moment. moved_at = Beirut local time as text
// 'YYYY-MM-DD HH:MM'. The current location = the latest moved_at per device.
var PILL_SHEET = 'Pill moves';
var PILL_HEADERS = ['move_pk', 'moved_at', 'batch_pk', 'batch_id', 'device', 'notes'];
var PILL_SEED = [
  ['2026-09-30 12:58', 'F1-20260927-TANK1'], ['2026-11-09 15:17', 'F1-20261102-TANK2'],
  ['2026-11-15 17:56', 'F1-20261115-TANK1'], ['2026-11-20 15:33', 'F1-20261120-TANK2'],
  ['2026-11-21 17:28', 'F1-20261120-TANK2-B'], ['2026-11-25 16:10', 'F1-20261125-TANK3'],
  ['2026-11-30 16:46', 'F1-20261130-TANK1'], ['2026-12-07 16:14', 'F1-20261207-TANK3'],
  ['2026-12-08 15:09', 'CB-20261201-TANK2']];
function getPillSheet_() {
  var sh = ensureSheet_(PILL_SHEET, PILL_HEADERS);
  // The existing history is written once, the first time the tab is used.
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('pill_seeded')) {
    props.setProperty('pill_seeded', '1');
    if (sh.getLastRow() < 2) {
      var pk = {};
      readAll_().forEach(function (b) { pk[String(b.id)] = b.uid; });
      var map = headerMap_(sh), n = sh.getLastColumn();
      var rows = PILL_SEED.map(function (r) {
        return rowFrom_({ move_pk: Utilities.getUuid(), moved_at: r[0], batch_pk: pk[r[1]] || '', batch_id: r[1], device: 'Toka1', notes: 'history (added at setup)' }, n, map);
      });
      sh.getRange(2, 1, rows.length, n).setNumberFormat('@').setValues(rows);
    }
  }
  return sh;
}
function readAllPillMoves_() {
  return readSheetObjects_(getPillSheet_(), 'move_pk').map(function (o) {
    var at = o.moved_at;
    if (at instanceof Date) at = Utilities.formatDate(at, 'Asia/Beirut', 'yyyy-MM-dd HH:mm');
    return { id: String(o.move_pk), movedAt: String(at || ''), batchUid: String(o.batch_pk || ''), batchId: String(o.batch_id || ''), device: String(o.device || 'Toka1'), notes: String(o.notes || '') };
  });
}

// ---- RAPT Pill readings (v81) ----
// The Pill's readings live in a separate Google Sheet (toka-raptlog, tab
// Rapt log — called Readings before v87, one row per hour): Timestamp | Date | Device | Batch | Temp (°C) |
// Gravity (SG) | Approx. Brix | Gravity velocity | Battery (%) | RSSI | Source.
// getAll gets a small daily summary, not the raw rows: per batch_id and day
// (Beirut time) the median Brix (recomputed from SG), median temperature,
// number of readings and the latest reading, each with its gravity (SG).
// Shown as measured: no offset, nothing converted (v82). Skipped: Batch "out of liquid" /
// "calibration" / empty, SG outside 0.98–1.20. Cached 5 minutes.
var RAPTLOG_ID = '1KY5VYoQWod5faPLQq3KT69Pgn-aOMipeLLTNA7uIils';
var RAPTLOG_TAB = 'Rapt log';   // v87: tab renamed from 'Readings' (still read as a fallback)
function sgToBrix_(sg) { return ((182.4601 * sg - 775.6821) * sg + 1262.7794) * sg - 669.5622; }
function median_(a) {
  if (!a.length) return null;
  var s = a.slice().sort(function (x, y) { return x - y; }), m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}
function readPillDaily_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('pill_daily_v2');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var ss_ = SpreadsheetApp.openById(RAPTLOG_ID);
  var sh = ss_.getSheetByName(RAPTLOG_TAB) || ss_.getSheetByName('Readings');
  if (!sh || sh.getLastRow() < 2) return [];
  var data = sh.getDataRange().getValues(), hdr = data[0].map(function (h) { return String(h).trim(); });
  function col(test) { for (var i = 0; i < hdr.length; i++) if (test(hdr[i])) return i; return -1; }
  var cTs = col(function (h) { return /^timestamp/i.test(h); }), cDate = col(function (h) { return /^date$/i.test(h); }),
      cBatch = col(function (h) { return /^batch/i.test(h); }), cTemp = col(function (h) { return /^temp/i.test(h); }),
      cSg = col(function (h) { return /^gravity\s*\(sg\)/i.test(h); });
  if (cBatch < 0 || cSg < 0) return [];
  var groups = {}, order = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i], bid = String(r[cBatch] || '').trim();
    if (!bid || /^(out of liquid|calibration)$/i.test(bid)) continue;
    var sg = parseFloat(r[cSg]);
    if (isNaN(sg) || sg < 0.98 || sg > 1.20) continue;
    var ts = cTs >= 0 ? r[cTs] : '', d = ts instanceof Date ? ts : (ts ? new Date(String(ts)) : null);
    if ((!d || isNaN(d.getTime())) && cDate >= 0 && r[cDate]) d = r[cDate] instanceof Date ? r[cDate] : new Date(String(r[cDate]));
    if (!d || isNaN(d.getTime())) continue;
    var day = Utilities.formatDate(d, 'Asia/Beirut', 'yyyy-MM-dd'), at = Utilities.formatDate(d, 'Asia/Beirut', 'yyyy-MM-dd HH:mm');
    var brix = sgToBrix_(sg), temp = cTemp >= 0 ? parseFloat(r[cTemp]) : NaN;
    var k = bid + '|' + day;
    if (!groups[k]) { groups[k] = { batchId: bid, date: day, brix: [], sg: [], temp: [], lastAt: '', lastBrix: null, lastSg: null, lastTemp: null }; order.push(k); }
    var g = groups[k];
    g.brix.push(brix); g.sg.push(sg);
    if (!isNaN(temp)) g.temp.push(temp);
    if (at >= g.lastAt) { g.lastAt = at; g.lastBrix = brix; g.lastSg = sg; g.lastTemp = isNaN(temp) ? null : temp; }
  }
  function r2(v) { return v == null ? null : Math.round(v * 100) / 100; }
  var out = order.map(function (k) {
    var g = groups[k];
    var m4 = function (v) { return v == null ? null : Math.round(v * 10000) / 10000; };
    return { batchId: g.batchId, date: g.date, n: g.brix.length, brix: r2(median_(g.brix)), sg: m4(median_(g.sg)), temp: r2(median_(g.temp)), lastAt: g.lastAt, lastBrix: r2(g.lastBrix), lastSg: m4(g.lastSg), lastTemp: r2(g.lastTemp) };
  });
  try { cache.put('pill_daily_v2', JSON.stringify(out), 300); } catch (e) {}
  return out;
}
// The "Pill Brix offset" setting was removed (v82): its row is taken out of
// the settings tab once.
function removePillOffsetSetting_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('pill_offset_removed')) return;
  props.setProperty('pill_offset_removed', '1');
  var sh = getSettingsSheet_(), last = sh.getLastRow();
  if (last < 1) return;
  var colA = sh.getRange(1, 1, last, 1).getValues();
  for (var i = colA.length - 1; i >= 0; i--) if (String(colA[i][0]).trim() === 'Pill Brix offset') sh.getRange(i + 1, 1, 1, 2).clearContent().setFontWeight('normal');
}
// Run once from the editor after pasting, so Google asks for permission to
// read the toka-raptlog sheet.
function authorizePillLog() { CacheService.getScriptCache().remove('pill_daily_v2'); Logger.log(JSON.stringify(readPillDaily_().slice(-5))); }

function getCustomersSheet_() { return ensureSheet_(CUSTOMERS_SHEET, CUSTOMER_HEADERS); }
function getSalesLinesSheet_() { return ensureSheet_(SALES_LINES_SHEET, LINE_HEADERS); }
function getOrdersSheet_() { return ensureSheet_(SALES_SHEET, ORDER_HEADERS); }

// Money page: one row each time a balance is counted (place = rev_eur,
// rev_usd, whish, cash, sales_cash, or eur_rate for the euro rate).
var MONEY_SHEET = 'Balance';
var MONEY_HEADERS = ['count_pk', 'count_date', 'place', 'amount', 'note'];
function getMoneySheet_() {
  // The tab was first called 'Money': rename it once.
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(MONEY_SHEET) && ss.getSheetByName('Money')) ss.getSheetByName('Money').setName(MONEY_SHEET);
  return ensureSheet_(MONEY_SHEET, MONEY_HEADERS);
}
function readMoneyCounts_() {
  return readSheetObjects_(getMoneySheet_(), 'count_pk').map(function (r) {
    return { id: String(r.count_pk), date: ymd_(r.count_date), place: String(r.place || ''), amount: r.amount === '' ? '' : Number(r.amount), note: String(r.note || '') };
  });
}

function nextInvoiceNo_(dateIso, existing) {
  var year = String(dateIso || ymd_(new Date())).slice(0, 4);
  var max = 0, re = new RegExp('^TOKA-' + year + '-(\\d+)$');
  existing.forEach(function (no) { var m = re.exec(String(no || '')); if (m) max = Math.max(max, parseInt(m[1], 10)); });
  var n = String(max + 1);
  while (n.length < 3) n = '0' + n;
  return 'TOKA-' + year + '-' + n;
}

// A phone like "+961 3 123 456" typed into a cell is read by Sheets as a
// formula (=+961 3 123 456) and shows #ERROR!. Phones are written as text
// (leading apostrophe), and cells that already turned into such a formula
// are turned back into the number as text.
function phoneText_(p) {
  p = String(p == null ? '' : p).replace(/\s+/g, '');   // saved without spaces: +96176343940
  return /^[+=\-]/.test(p) ? "'" + p : p;
}
function fixCustomerPhones_() {
  var sh = getCustomersSheet_(), map = headerMap_(sh), n = sh.getLastRow();
  if (n < 2 || map.phone == null) return;
  var rng = sh.getRange(2, map.phone + 1, n - 1, 1), f = rng.getFormulas();
  f.forEach(function (r, i) {
    var m = /^=\s*(\+[\d\s()+\-]+)$/.exec(String(r[0] || ''));
    if (m) sh.getRange(i + 2, map.phone + 1).setValue("'" + m[1].trim());
  });
}
function readAllCustomers_() {
  try { fixCustomerPhones_(); } catch (phoneErr) {}
  return readSheetObjects_(getCustomersSheet_(), 'customer_pk').map(function (c) {
    return {
      id: String(c.customer_pk), name: String(c.name || ''), alias: String(c.alias || ''), type: String(c.type || 'b2c').toLowerCase(),
      contact: String(c.contact_person || ''), phone: String(c.phone || ''), email: String(c.email || ''),
      address: String(c.address || ''), area: String(c.area || ''), reorderDays: c.reorder_days === '' ? '' : c.reorder_days,
      notes: String(c.notes || ''), created: ymd_(c.created_date), reachedOut: c.reached_out ? ymd_(c.reached_out) : ''
    };
  });
}
function readAllOrders_() {
  var osh = getOrdersSheet_();
  var lines = {};
  readSheetObjects_(getSalesLinesSheet_(), 'line_pk').forEach(function (l) {
    var k = String(l.order_fk);
    (lines[k] = lines[k] || []).push({ id: String(l.line_pk), size: String(l.size || ''), flavour: String(l.flavour || ''), qty: l.qty, unitPrice: l.unit_price, bottling: String(l.bottling || ''), manualPrice: truthy_(l.manual_price), free: truthy_(l.free) });
  });
  return readSheetObjects_(osh, 'order_pk').map(function (o) {
    return {
      id: String(o.order_pk), invoiceNo: String(o.invoice_no || ''), date: ymd_(o.order_date),
      customerId: String(o.customer_fk || ''), customerName: String(o.customer_name || ''),
      channel: String(o.channel || 'b2c').toLowerCase(), paid: truthy_(o.paid), paidDate: ymd_(o.paid_date),
      deductStock: truthy_(o.deduct_stock), notes: String(o.notes || ''), complimentary: truthy_(o.complimentary), freeKind: truthy_(o.complimentary) ? (String(o.free_kind || '').toLowerCase() === 'sample' ? 'sample' : 'complimentary') : '',
      delivery: String(o.delivery || ''), deliveryFee: o.delivery_fee === '' || o.delivery_fee == null ? '' : o.delivery_fee, shopifyOrder: String(o.shopify_order || ''),
      courierRef: String(o.courier_ref || ''), courierStatus: String(o.courier_status || ''), payment: String(o.payment || '').toLowerCase(), payoutDate: ymd_(o.payout_date), deliveredBy: String(o.delivered_by || '').toLowerCase() === 'us' ? 'us' : '',
      lines: lines[String(o.order_pk)] || []
    };
  });
}
function customerRow_(c) {
  return { customer_pk: c.id, name: c.name || '', alias: c.alias || '', type: String(c.type || 'b2c').toLowerCase(), contact_person: c.contact || '', phone: phoneText_(c.phone),
    email: c.email || '', address: c.address || '', area: c.area || '', reorder_days: (c.reorderDays == null ? '' : c.reorderDays), notes: c.notes || '',
    created_date: c.created || ymd_(new Date()), reached_out: c.reachedOut || '' };
}
function upsertCustomer_(c) {
  var sh = getCustomersSheet_(), map = headerMap_(sh), n = sh.getLastColumn();
  var row = rowFrom_(customerRow_(c), n, map);
  var r = findRowByKey_(sh, map, 'customer_pk', c.id);
  if (r === -1) sh.appendRow(row); else sh.getRange(r, 1, 1, n).setValues([row]);
}
function invSizeLabel_(size) {
  var s = String(size);
  if (s === '375') return 'small (375ml)';
  if (s === '750') return 'big (750ml)';
  return s ? s + ' ml' : '';
}
// Saves an order + its lines + its "sold" inventory rows, all replaced together.
function saveOrder_(o, customer) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (customer && customer.id) upsertCustomer_(customer);
    var osh = getOrdersSheet_(), omap = headerMap_(osh), on = osh.getLastColumn();
    if (!o.id) o.id = Utilities.getUuid();
    // Samples (free bottles for prospects, tastings, events) have no invoice number.
    var isSample = !!o.complimentary && o.freeKind === 'sample';
    if (isSample) o.invoiceNo = '';
    else if (!o.invoiceNo) {
      var existing = readSheetObjects_(osh, 'order_pk').map(function (x) { return x.invoice_no; });
      o.invoiceNo = nextInvoiceNo_(o.date, existing);
    }
    var orow = rowFrom_({ order_pk: o.id, invoice_no: o.invoiceNo, order_date: o.date || '', customer_fk: o.customerId || '',
      customer_name: o.customerName || '', channel: String(o.channel || 'b2c').toLowerCase(), paid: o.paid ? 'yes' : '', paid_date: o.paidDate || '',
      deduct_stock: o.deductStock ? 'yes' : '', notes: o.notes || '', complimentary: o.complimentary ? 'yes' : '', free_kind: o.complimentary ? (o.freeKind === 'sample' ? 'sample' : 'complimentary') : '',
      delivery: String(o.delivery || '').toLowerCase(), delivery_fee: (o.deliveryFee == null ? '' : o.deliveryFee), shopify_order: o.shopifyOrder || '', courier_ref: o.courierRef || '', courier_status: String(o.courierStatus || '').toLowerCase(), payment: String(o.payment || '').toLowerCase(), payout_date: o.payoutDate || '', delivered_by: o.deliveredBy === 'us' ? 'us' : '' }, on, omap);
    var r = findRowByKey_(osh, omap, 'order_pk', o.id);
    if (r === -1) osh.appendRow(orow); else osh.getRange(r, 1, 1, on).setValues([orow]);

    var lsh = getSalesLinesSheet_(), lmap = headerMap_(lsh), ln = lsh.getLastColumn();
    deleteRowsWhere_(lsh, 'order_fk', o.id);
    var lrows = (o.lines || []).map(function (l) {
      return rowFrom_({ line_pk: l.id || Utilities.getUuid(), order_fk: o.id, size: l.size || '', flavour: l.flavour || '', qty: l.qty, unit_price: l.unitPrice, bottling: l.bottling || '', manual_price: l.manualPrice ? 'yes' : '', free: l.free ? 'yes' : '' }, ln, lmap);
    });
    if (lrows.length) lsh.getRange(lsh.getLastRow() + 1, 1, lrows.length, ln).setValues(lrows);

    var ish = getBottleInvSheet_(), imap = headerMap_(ish), inN = ish.getLastColumn();
    deleteRowsWhere_(ish, 'order_fk', o.id);
    if (o.deductStock) {
      var irows = (o.lines || []).filter(function (l) { return parseFloat(l.qty) > 0; }).map(function (l) {
        // Complimentary bottles were given away, not sold: they leave the stock as 'consumed'
        // (a whole complimentary order, or a free line on a paid order, v88).
        var giftL = o.complimentary || !!l.free;
        return buildBottleInvRow_({ id: Utilities.getUuid(), stage: giftL ? 'consumed' : 'sold', date: o.date || '', size: invSizeLabel_(l.size), flavour: l.flavour || '',
          bottling: l.bottling || '', qty: -Math.abs(parseFloat(l.qty) || 0), notes: (giftL ? (o.complimentary && o.freeKind === 'sample' ? 'sample: ' : 'complimentary: ') : 'sold: ') + (o.invoiceNo ? o.invoiceNo + ((o.customerLabel || o.customerName) ? ' · ' + (o.customerLabel || o.customerName) : '') : (o.customerLabel || o.customerName || '')), auto: true, orderId: o.id }, inN, imap);
      });
      if (irows.length) ish.getRange(ish.getLastRow() + 1, 1, irows.length, inN).setValues(irows);
    }
    return { id: o.id, invoiceNo: o.invoiceNo };
  } finally {
    lock.releaseLock();
  }
}
function deleteOrder_(id) {
  deleteRowsWhere_(getOrdersSheet_(), 'order_pk', id);
  deleteRowsWhere_(getSalesLinesSheet_(), 'order_fk', id);
  deleteRowsWhere_(getBottleInvSheet_(), 'order_fk', id);
}

/* ---------- Shopify orders (read from the "new order" emails) ----------
   Shopify sends toka.beirut@gmail.com a staff email for every new order.
   A hidden block added to that email template ([[toka-order]] … [[/toka-order]],
   see CLAUDE-CONTEXT.md) lists the order in plain key=value lines; money in
   cents. syncShopifyEmails() reads new emails (every 15 minutes, plus the
   "sync shopify" button), turns each into a Sales order (b2c, prices as paid,
   stock from the oldest batch) and labels the email "toka-imported".
   An order whose Shopify number is already in Sales is skipped. */
var SHOPIFY_LABEL = 'toka-imported';
function decodeEntities_(t) {
  return String(t || '').replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'")
    .replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(parseInt(n, 10)); })
    .replace(/&#x([0-9a-f]+);/gi, function (m, n) { return String.fromCharCode(parseInt(n, 16)); })
    .replace(/&amp;/g, '&');
}
function parseShopifyBlock_(html) {
  var a = html.indexOf('[[toka-order]]'), b = html.indexOf('[[/toka-order]]');
  if (a === -1 || b === -1 || b < a) return null;
  var txt = html.slice(a + 14, b).replace(/<br\s*\/?>/gi, '\n').replace(/<\/(div|p|tr|li)>/gi, '\n').replace(/<[^>]+>/g, '');
  var o = { items: [] };
  decodeEntities_(txt).split(/\r?\n/).forEach(function (line) {
    var i = line.indexOf('=');
    if (i < 1) return;
    var k = line.slice(0, i).trim(), v = line.slice(i + 1).trim();
    if (k === 'item') {
      var p = v.split('|');
      o.items.push({ qty: parseFloat(p[0]) || 0, lineTotal: (parseFloat(p[1]) || 0) / 100, title: (p[2] || '').trim(), sku: (p[3] || '').trim() });
    } else o[k] = v;
  });
  ['delivery_fee', 'subtotal'].forEach(function (k) { o[k] = o[k] === '' || o[k] == null ? '' : (parseFloat(String(o[k]).replace(/[^\d.\-]/g, '')) || 0) / 100; });
  o.order = String(o.order || '').replace(/^#/, '');
  o.order_name = String(o.order_name || '').trim();
  return o.order ? o : null;
}
function shopifySize_(t) {
  t = String(t || '').toLowerCase();
  if (/750|big|large/.test(t)) return '750';
  if (/375|small/.test(t)) return '375';
  return '';
}
function shopifyFlavour_(t) {
  t = String(t || '').toLowerCase();
  if (/green\s*amber|cardamom|sumac/.test(t)) return 'cardamom sumac';   // "green amber" is its name in the shop
  if (/white\s*bloom|levant\s*bloom|orange\s*blossom/.test(t)) return 'orangeblossom';   // "white bloom" is its name in the shop
  return t.replace(/\s*-\s*.*$/, '').replace(/\b(375|750)\s*ml\b|\b(small|big|large)\b/g, '').replace(/\s+/g, ' ').trim();
}
function digits_(s) { return String(s || '').replace(/\D/g, ''); }
// Same number however it was typed: "03 566 464", "3566464", "+961 3 566 464" → "3566464".
function phoneKey_(s) {
  var d = digits_(String(s || '').replace(/\(0\)/g, ''));
  if (d.indexOf('00') === 0) d = d.slice(2);
  if (d.indexOf('961') === 0) d = d.slice(3);
  return d.replace(/^0+/, '');
}
// so = { order, date, name, email, phone, address, city, delivery, delivery_fee,
//        paid (Shopify payment status), gateway, note, subtotal, items[] }
function importShopifyOrder_(so, existingNos, customers) {
  if (!so || !so.order || existingNos[so.order]) return null;
  // Customer: a b2c customer with the same email, or same phone number (phoneKey_); otherwise a new b2c customer.
  var em = String(so.email || '').trim().toLowerCase(), ph = phoneKey_(so.phone), cust = null;
  for (var i = 0; i < customers.length && !cust; i++) {
    var c = customers[i];
    if (String(c.type || 'b2c').toLowerCase() === 'b2b') continue;   // Shopify is b2c only: never matched to a business
    if ((em && String(c.email || '').trim().toLowerCase() === em) || (ph.length >= 7 && phoneKey_(c.phone) === ph)) cust = c;
  }
  var newCust = null;
  if (!cust) {
    var nm = String(so.name || so.shipping_name || so.billing_name || em || 'shopify customer').trim();
    newCust = cust = { id: Utilities.getUuid(), name: nm, type: 'b2c', phone: so.phone || '', email: em,
      address: String(so.address || '').trim(), area: String(so.city || '').trim(), notes: 'from shopify', created: so.date || ymd_(new Date()) };
    customers.push(cust);
  }
  // Lines at the price actually paid: item totals scaled to the subtotal
  // (so order-wide discount codes are included), per bottle, rounded to cents.
  var sum = so.items.reduce(function (a, it) { return a + it.lineTotal; }, 0);
  var scale = (so.subtotal !== '' && sum > 0) ? so.subtotal / sum : 1;
  var lines = [], skipped = [];
  so.items.forEach(function (it) {
    var size = shopifySize_(it.title + ' ' + it.sku);
    if (!size || !it.qty) { skipped.push(it.title + ' ×' + it.qty); return; }
    lines.push({ size: size, flavour: shopifyFlavour_(it.title), qty: it.qty, unitPrice: Math.round(it.lineTotal * scale / it.qty * 100) / 100, bottling: '', manualPrice: true });
  });
  var paid = String(so.paid || '').toLowerCase() === 'paid';
  var notes = [];
  if (so.note) notes.push(so.note);
  // v86: no "payment: …" note any more — the payment field below holds it and the Sales paid pill shows it
  if (skipped.length) notes.push('not imported: ' + skipped.join(', '));
  var deliv = String(so.delivery || '').toLowerCase();
  var o = { invoiceNo: so.order_name || ('#' + so.order),   // Shopify's own order number is the invoice number
    date: so.date || ymd_(new Date()), customerId: cust.id, customerName: cust.name, channel: 'b2c',   // Shopify is only used for b2c
    paid: paid, paidDate: paid ? (so.date || '') : '', deductStock: true, notes: notes.join(' · '), lines: lines,
    delivery: deliv ? (/pick/.test(deliv) ? 'pickup' : 'delivery') : '', deliveryFee: so.delivery_fee, shopifyOrder: so.order,
    payment: /whish/i.test(so.gateway || '') ? 'whish' : (/cash on delivery|\bcod\b/i.test(so.gateway || '') ? 'veloz' : String(so.gateway || '').toLowerCase()) };   // any other gateway is kept as written
  var r = saveOrder_(o, newCust);
  existingNos[so.order] = 1;
  return r;
}
function shopifyContext_() {
  var nos = {};
  readSheetObjects_(getOrdersSheet_(), 'order_pk').forEach(function (o) { if (o.shopify_order) nos[String(o.shopify_order).replace(/^#/, '')] = 1; });
  return { nos: nos, customers: readAllCustomers_() };
}
function syncShopifyEmails() {
  var label = GmailApp.getUserLabelByName(SHOPIFY_LABEL) || GmailApp.createLabel(SHOPIFY_LABEL);
  var threads = GmailApp.search('(from:shopify.com OR "toka-order") -label:' + SHOPIFY_LABEL + ' newer_than:60d', 0, 50);
  var ctx = shopifyContext_(), added = [];
  threads.forEach(function (th) {
    var found = false;
    th.getMessages().forEach(function (m) {
      var so = parseShopifyBlock_(m.getBody());
      if (!so) return;
      found = true;
      var r = importShopifyOrder_(so, ctx.nos, ctx.customers);
      if (r) added.push('#' + so.order);
    });
    if (found) th.addLabel(label);   // other Shopify emails stay unlabelled and are just skipped
  });
  try { syncVelozEmails_(); } catch (vzErr) { Logger.log('veloz: ' + vzErr); }
  return added;
}

/* ---------- Shopify stock (app → Shopify) ----------
   The app's "ready to sell" count (approved bottles at the atelier + at
   Veloz) is the truth. When Bottle inventory is drawn, the app sends those
   numbers here and this sets Shopify's "available" stock to them, so a
   product shows "sold out" on the site by itself when it reaches 0.
   Shopify's bundles (six pack, four pack) follow the single bottles.
   First the Shopify order emails are read: an order placed on Shopify but
   not yet in Sales would otherwise be counted as still in stock. If new
   orders came in, nothing is sent and the app reloads and sends again.
   Login: the store's custom app "toka stock sync" (needs inventory access).
   In Project Settings → Script properties, either SHOPIFY_ADMIN_TOKEN (the
   app's Admin API access token, shpat_…) or SHOPIFY_CLIENT_ID +
   SHOPIFY_CLIENT_SECRET (Dev Dashboard credentials; the 24 h access token
   is fetched from them and kept in the script cache). */
var SHOPIFY_SHOP = 'kx4nqv-sr.myshopify.com';
var SHOPIFY_API_VERSION = '2026-01';
var SHOPIFY_LOCATION = 'gid://shopify/Location/94367908069';   // "Beirut"
var SHOPIFY_STOCK_ITEMS = {   // "<flavour>|<size>" → Shopify inventory item
  'cardamom sumac|small (375ml)': 'gid://shopify/InventoryItem/54926462976229',   // Green amber, 375ml
  'cardamom sumac|big (750ml)': 'gid://shopify/InventoryItem/54926463566053'      // Green amber, 750 ml
};
function shopifyToken_() {
  var cache = CacheService.getScriptCache(), t = cache.get('SHOPIFY_TOKEN');
  if (t) return t;
  var p = PropertiesService.getScriptProperties();
  var fixed = p.getProperty('SHOPIFY_ADMIN_TOKEN');   // an older admin-made app's token (shpat_…), if that's what we have
  if (fixed) return fixed;
  var id = p.getProperty('SHOPIFY_CLIENT_ID'), secret = p.getProperty('SHOPIFY_CLIENT_SECRET');
  if (!id || !secret) throw new Error('shopify login not set up yet (script properties SHOPIFY_CLIENT_ID / SHOPIFY_CLIENT_SECRET)');
  var r = UrlFetchApp.fetch('https://' + SHOPIFY_SHOP + '/admin/oauth/access_token', {
    method: 'post', payload: { grant_type: 'client_credentials', client_id: id, client_secret: secret }, muteHttpExceptions: true });
  var j = {};
  try { j = JSON.parse(r.getContentText() || '{}'); } catch (e) {}
  if (!j.access_token) throw new Error('shopify login failed (' + r.getResponseCode() + '): ' + String(r.getContentText()).slice(0, 200));
  cache.put('SHOPIFY_TOKEN', j.access_token, Math.max(60, Math.min(21600, (j.expires_in || 3600) - 600)));
  return j.access_token;
}
function shopifyGql_(query, variables) {
  var r = UrlFetchApp.fetch('https://' + SHOPIFY_SHOP + '/admin/api/' + SHOPIFY_API_VERSION + '/graphql.json', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'X-Shopify-Access-Token': shopifyToken_() },
    payload: JSON.stringify({ query: query, variables: variables || {} }) });
  if (r.getResponseCode() === 401) CacheService.getScriptCache().remove('SHOPIFY_TOKEN');
  var j = {};
  try { j = JSON.parse(r.getContentText() || '{}'); } catch (e) {}
  if (r.getResponseCode() !== 200 || j.errors) throw new Error('shopify (' + r.getResponseCode() + '): ' + JSON.stringify(j.errors || r.getContentText()).slice(0, 300));
  return j.data;
}
function shopifyAvailable_(itemId) {
  var d = shopifyGql_('query($id: ID!, $loc: ID!) { inventoryItem(id: $id) { inventoryLevel(locationId: $loc) { quantities(names: ["available"]) { name quantity } } } }',
    { id: itemId, loc: SHOPIFY_LOCATION });
  var lvl = d && d.inventoryItem && d.inventoryItem.inventoryLevel;
  if (!lvl) throw new Error('shopify: no stock level for ' + itemId);
  return lvl.quantities[0].quantity;
}
// stock: { "<flavour>|<size>": readyToSell }. Returns { stale, added } or { changed, same }.
function pushShopifyStock_(stock) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var added = syncShopifyEmails();
    if (added && added.length) return { stale: true, added: added };
    var changed = [], same = [], qs = [];
    Object.keys(SHOPIFY_STOCK_ITEMS).forEach(function (k) {
      if (stock == null || stock[k] == null || isNaN(stock[k])) return;
      var want = Math.max(0, Math.round(Number(stock[k])));
      var have = shopifyAvailable_(SHOPIFY_STOCK_ITEMS[k]);
      if (have === want) { same.push({ key: k, qty: want }); return; }
      changed.push({ key: k, from: have, to: want });
      qs.push({ inventoryItemId: SHOPIFY_STOCK_ITEMS[k], locationId: SHOPIFY_LOCATION, quantity: want, changeFromQuantity: have });
    });
    if (qs.length) {
      var d = shopifyGql_('mutation($input: InventorySetQuantitiesInput!) { inventorySetQuantities(input: $input) { userErrors { field message } } }',
        { input: { name: 'available', reason: 'correction', quantities: qs } });
      var ue = d && d.inventorySetQuantities && d.inventorySetQuantities.userErrors;
      if (ue && ue.length) throw new Error('shopify: ' + ue.map(function (u) { return u.message; }).join('; '));
    }
    return { changed: changed, same: same };
  } finally { lock.releaseLock(); }
}
// Run once in the editor after the script properties are set: checks the
// login and shows what Shopify has now (changes nothing).
function testShopifyStock() {
  Object.keys(SHOPIFY_STOCK_ITEMS).forEach(function (k) { Logger.log(k + ': ' + shopifyAvailable_(SHOPIFY_STOCK_ITEMS[k]) + ' available on Shopify'); });
}

/* ---------- Veloz (courier) emails ----------
   Veloz emails toka.beirut@gmail.com about each delivery, e.g. "Assigned to a
   driver … Order TOK-0012 (toka-1015)": TOK-0012 is Veloz's number, toka-1015
   ours. Every check reads the Veloz emails of the last 10 days (oldest first)
   and writes Veloz's number and the latest status onto our order (columns
   courier_ref / courier_status). Nothing is labelled: the same email read
   again changes nothing, and a later status email simply updates the status. */
var VELOZ_STATUSES = ['order received', 'assigned to a driver', 'picked up', 'on the way', 'out for delivery', 'delivered', 'cancelled', 'canceled', 'returned', 'failed'];
function parseVelozEmail_(html) {
  var txt = decodeEntities_(String(html || '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(div|p|tr|td|th|h\d|li)>/gi, '\n').replace(/<[^>]+>/g, ' ')).replace(/[ \t]+/g, ' ');
  var m = /\b([A-Z]{2,5}-\d{2,})\s*\(\s*(toka-\d+|#?\d{3,})\s*\)/i.exec(txt);
  if (!m) return null;
  var head = txt.slice(0, m.index).toLowerCase(), status = '';
  VELOZ_STATUSES.forEach(function (st) { var i = head.lastIndexOf(st); if (i !== -1 && (status === '' || i > head.lastIndexOf(status))) status = st; });
  if (status === 'canceled') status = 'cancelled';
  return { ref: m[1].toUpperCase(), ours: m[2].toLowerCase().replace(/^#/, ''), status: status };
}
function syncVelozEmails_() {
  var threads = GmailApp.search('from:withveloz.com newer_than:10d', 0, 50);
  var msgs = [];
  threads.forEach(function (th) { th.getMessages().forEach(function (m) { msgs.push(m); }); });
  if (!msgs.length) return 0;
  msgs.sort(function (a, b) { return a.getDate() - b.getDate(); });
  var sh = getOrdersSheet_(), map = headerMap_(sh), n = sh.getLastRow();
  if (n < 2 || map.courier_ref == null) return 0;
  var w = sh.getLastColumn(), vals = sh.getRange(2, 1, n - 1, w).getValues(), changed = 0;
  function rowFor(ours) {
    var digits = ours.replace(/\D/g, '');
    for (var i = 0; i < vals.length; i++) {
      var inv = String(vals[i][map.invoice_no] || '').toLowerCase(), so = String(vals[i][map.shopify_order] || '').toLowerCase().replace(/^#/, '');
      if (inv === ours || so === ours || (digits && so && so.replace(/\D/g, '') === digits)) return i;
    }
    return -1;
  }
  var latest = {};   // row → { ref, status } from the newest email about it
  msgs.forEach(function (m) {
    var v = parseVelozEmail_(m.getBody());
    if (!v) return;
    var i = rowFor(v.ours);
    if (i === -1) return;
    var cur = latest[i] = latest[i] || {};
    cur.ref = 'veloz ' + v.ref;
    if (v.status) cur.status = v.status;
  });
  Object.keys(latest).forEach(function (k) {
    var i = +k, v = latest[k];
    if (String(vals[i][map.courier_ref] || '') !== v.ref) { sh.getRange(i + 2, map.courier_ref + 1).setValue(v.ref); changed++; }
    if (v.status && map.courier_status != null && String(vals[i][map.courier_status] || '') !== v.status) { sh.getRange(i + 2, map.courier_status + 1).setValue(v.status); changed++; }
  });
  return changed;
}
// Run once from the Apps Script editor (select it, ▶ Run): asks for Gmail
// access and checks the inbox every 15 minutes from then on.
function setupShopifySync() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'syncShopifyEmails') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncShopifyEmails').timeBased().everyMinutes(15).create();
  return syncShopifyEmails();
}

/* ---------- bottle inventory (Operations > Bottle inventory) ----------
   One signed ledger. Each row has a stage (depot / atelier / filled / sold /
   consumed / recycled / other), a size, a flavour for filled stock, and a
   signed qty, so any stock count is the sum of its rows. bringFromDepot and
   fillBottles write their two matching rows in one request, and saving a
   Sales order writes its "sold" rows (linked by order_fk). */
var BOTTLE_INV_SHEET = 'Bottle inventory';

var BOTTLE_INV_HEADERS = ['entry_pk', 'stage', 'entry_date', 'size', 'flavour', 'qty', 'notes', 'auto', 'order_fk', 'bottling'];   // bottling: for sold/consumed, the batch they came from   // order_fk: the Sales order an automatic 'sold' row belongs to

function getBottleInvSheet_() { return ensureSheet_(BOTTLE_INV_SHEET, BOTTLE_INV_HEADERS); }

function buildBottleInvRow_(e, ncols, map) {
  e = e || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }
  set('entry_pk', e.id || '');
  set('stage', e.stage || '');
  set('entry_date', e.date || '');
  set('size', e.size || '');
  set('flavour', e.flavour || '');
  set('qty', (e.qty == null ? '' : e.qty));
  set('notes', e.notes || '');
  set('auto', e.auto ? 'yes' : '');
  set('order_fk', e.orderId || '');
  set('bottling', e.bottling || '');
  return row;
}

// Rows written as 'sold' for orders that are (now) complimentary become
// 'consumed' ("complimentary: <invoice>"), and back when an order stops
// being complimentary. Runs on every read; only writes when something differs.
function fixComplimentaryStock_() {
  var comp = {};
  var kind = {};
  readSheetObjects_(getOrdersSheet_(), 'order_pk').forEach(function (o) { comp[String(o.order_pk)] = truthy_(o.complimentary); kind[String(o.order_pk)] = String(o.free_kind || '').toLowerCase() === 'sample' ? 'sample: ' : 'complimentary: '; });
  var sh = getBottleInvSheet_(), map = headerMap_(sh), n = sh.getLastRow();
  if (n < 2 || map.order_fk == null || map.stage == null) return;
  var w = sh.getLastColumn(), vals = sh.getRange(2, 1, n - 1, w).getValues();
  vals.forEach(function (r, i) {
    var fk = String(r[map.order_fk] || ''), st = String(r[map.stage] || '');
    if (!fk || !(fk in comp) || (st !== 'sold' && st !== 'consumed')) return;
    var want = comp[fk] ? 'consumed' : 'sold', pre = comp[fk] ? kind[fk] : 'sold: ';
    var note = String(r[map.notes] || ''), newNote = note.replace(/^(sold|complimentary|sample): /, pre);
    if (st === want && newNote === note) return;
    if (st !== want) sh.getRange(i + 2, map.stage + 1).setValue(want);
    if (map.notes != null && newNote !== note) sh.getRange(i + 2, map.notes + 1).setValue(newNote);
  });
}
function readAllBottleInv_() {
  try { fixComplimentaryStock_(); } catch (fixErr) {}
  var sh = getBottleInvSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }
  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (!g(r, 'entry_pk')) continue;
    out.push({
      id: String(g(r, 'entry_pk')),
      stage: g(r, 'stage'),
      date: ymd_(g(r, 'entry_date')),
      size: g(r, 'size'),
      flavour: g(r, 'flavour'),
      qty: g(r, 'qty'),
      notes: g(r, 'notes'),
      auto: truthy_(g(r, 'auto')),
      orderId: String(g(r, 'order_fk') || ''),
      bottling: String(g(r, 'bottling') || '')
    });
  }
  return out;
}

/* ---------- production timeline (non-brewing tasks: logistics, labelling,
   procurement, etc. — a single best-case and worst-case milestone date each,
   optionally depending on any other task, picked manually) ---------- */

var PRODUCTION_HEADERS = [
  'task_pk', 'text', 'details', 'category', 'lead', 'depends_on', 'group_key',
  'date_best', 'date_worst',
  'done', 'sort_order'
];

function getProductionSheet_() { return ensureSheet_(PRODUCTION_SHEET, PRODUCTION_HEADERS); }

function buildProductionRow_(t, ncols, map) {
  t = t || {};
  var row = [];
  for (var i = 0; i < ncols; i++) row.push('');
  function set(name, value) { if (map[name] != null) row[map[name]] = value; }
  set('task_pk', t.id || '');
  set('text', t.text || '');
  set('details', t.details || '');
  set('category', t.category || '');
  set('lead', (t.leads && t.leads.length) ? t.leads.join(', ') : '');
  set('depends_on', t.dependsOn || '');
  set('group_key', t.groupKey || '');
  set('date_best', t.dateBest || '');
  set('date_worst', t.dateWorst || '');
  set('done', t.done ? 'yes' : '');
  set('sort_order', (t.sortOrder == null ? '' : t.sortOrder));
  return row;
}

function sortProductionTasks_(a, b) {
  var oa = (a.sortOrder == null || a.sortOrder === '') ? 999999 : Number(a.sortOrder);
  var ob = (b.sortOrder == null || b.sortOrder === '') ? 999999 : Number(b.sortOrder);
  return oa - ob;
}

function readAllProductionTasks_() {
  var sh = getProductionSheet_();
  var map = headerMap_(sh);
  var data = sh.getDataRange().getValues();
  function g(r, name) { var i = map[name]; return (i == null) ? '' : r[i]; }

  var out = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (!g(r, 'task_pk') && !g(r, 'text')) continue;
    out.push({
      id: String(g(r, 'task_pk')),
      text: g(r, 'text'),
      details: g(r, 'details'),
      category: g(r, 'category'),
      leads: String(g(r, 'lead') || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean),
      dependsOn: String(g(r, 'depends_on') || ''),
      groupKey: String(g(r, 'group_key') || ''),
      dateBest: ymd_(g(r, 'date_best')),
      dateWorst: ymd_(g(r, 'date_worst')),
      done: truthy_(g(r, 'done')),
      sortOrder: g(r, 'sort_order')
    });
  }
  out.sort(sortProductionTasks_);
  return out;
}

/* ---------- expenses (merged from the standalone toka-expenses-backend.gs) ----------
   Kept as its own flat request-body shape (action + top-level fields, not
   nested under body.expense like batches/bottles/tasks) to match every call
   site in the ported frontend — the add form, the inline cell editor, the
   edit modal, and the automatic "linked entry" reverse reconciliation all
   already agree on that shape, so this avoids reworking a feature with real
   money data on the strength of a naming-convention preference. Actions are
   suffixed with Expense/ExpenseDeposit/ExpenseRate throughout since 'add',
   'update', 'delete' and 'getDeposits' would otherwise collide with the
   existing batch actions ('create'/'update'/'delete') below. */
var EXPENSES_SHEET = 'Expenses';
var EXPENSES_SETTINGS_SHEET = 'settings';
var EXPENSES_DRIVE_FOLDER = 'toka-receipts';

function getExpensesSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(EXPENSES_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(EXPENSES_SHEET);
    sheet.appendRow([
      'id', 'date', 'buyer', 'category', 'name', 'vendor', 'notes',
      'amountUSD', 'amountLBP', 'rateAtEntry',
      'receiptUrl', 'receiptFileId', 'receiptName', 'receiptType',
      'createdAt', 'linkedTo', 'autoNote'
    ]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 17).setFontWeight('bold');
  }
  return sheet;
}

// Expense currency columns (v79): the amount as paid (amountPaid), its
// currency (USD / LBP / EUR) and, for euros, the EUR → USD rate used
// (eurRate). Added to the sheet the first time they're needed.
var EXPENSE_FX_COLS = ['currency', 'amountPaid', 'eurRate'];
function ensureExpenseFxCols_(sheet) {
  var h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  EXPENSE_FX_COLS.forEach(function (c) {
    if (h.indexOf(c) === -1) { sheet.getRange(1, h.length + 1).setValue(c).setFontWeight('bold'); h.push(c); }
  });
  return h;
}

function getOrCreateExpenseFolder_(name) {
  var folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(name);
}

function readAllExpenses_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(EXPENSES_SHEET);
  if (!sheet) return [];
  var rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  var headers = rows[0];
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      var h = headers[j];
      obj[h] = ((h === 'date' || h === 'paidBack') && row[j] instanceof Date) ? ymd_(row[j]) : row[j];
    }
    obj._rowIndex = i + 1;
    out.push(obj);
  }
  out.reverse(); // newest first, same as the original standalone app
  return out;
}

/* ---------- settings sheet (one tab for small settings + deposits) ----------
   Columns A:B are labelled settings, one per row:
     A1 Exchange rate (LBP per USD) | B1 value
     A2 Faucet rate                 | B2 value
     A3 Expense notes               | B3 text
   Columns D:G hold the Expenses deposits table (header row 1, one deposit per
   row below). The two blocks sit side by side so adding/removing a deposit
   never shifts a setting. */
var SETTINGS_ROWS_ = { rate: 1, faucet: 2, notes: 3 };
var SETTINGS_LABELS_ = ['Exchange rate (LBP per USD)', 'Faucet rate', 'Expense notes'];
var DEPOSIT_HEADERS_ = ['uid', 'date', 'amountUSD', 'note'];
var DEPOSIT_COL_ = 4;   // column D

function getSettingsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(EXPENSES_SETTINGS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(EXPENSES_SETTINGS_SHEET);
    sh.getRange(1, 1, 3, 1).setValues(SETTINGS_LABELS_.map(function (l) { return [l]; })).setFontWeight('bold');
    sh.getRange(3, 2).setNumberFormat('@');
    sh.getRange(1, DEPOSIT_COL_, 1, DEPOSIT_HEADERS_.length).setValues([DEPOSIT_HEADERS_]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function getSetting_(key) {
  return getSettingsSheet_().getRange(SETTINGS_ROWS_[key], 2).getValue();
}
function setSetting_(key, value, asText) {
  var r = getSettingsSheet_().getRange(SETTINGS_ROWS_[key], 2);
  if (asText) r.setNumberFormat('@');
  r.setValue(value);
}

// Invoice details (Sales > invoice PDF): one labelled row each in A:B,
// below the three settings above. Labels are written the first time.
var INVOICE_FIELDS_ = [
  ['businessName', 'Invoice: business name'],
  ['address', 'Invoice: street, building, floor'],
  ['phone', 'Invoice: phone'],
  ['email', 'Invoice: email'],
  ['taxId', 'Invoice: registration / tax no.'],
  ['payment', 'Invoice: payment details'],
  ['footer', 'Invoice: footer note'],
  ['taxRate', 'Invoice: tax rate (%)'],
  ['area', 'Invoice: neighbourhood, city']   // added later, so it sits last to keep the rows above in place
];
var INVOICE_FIRST_ROW_ = 5;
// Sugar syrup recipe (Daily operations): sugar g, water ml, total ml, method.
// Kept in the script properties, so every device sees the same recipe.
function getSyrupRecipe_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('SYRUP_RECIPE') || '{}') || {}; }
  catch (e) { return {}; }
}
function setSyrupRecipe_(r) {
  var keep = { sugarG: r.sugarG == null ? '' : String(r.sugarG), waterMl: r.waterMl == null ? '' : String(r.waterMl), totalMl: r.totalMl == null ? '' : String(r.totalMl), method: r.method == null ? '' : String(r.method) };
  PropertiesService.getScriptProperties().setProperty('SYRUP_RECIPE', JSON.stringify(keep));
}
// Brew recipe ratios (Daily operations > Planned batches): hotPct, starterPct,
// teaPerL, sugarPerL, steep, perBoil. Empty = the app's defaults.
var BREW_RECIPE_KEYS_ = ['hotPct', 'starterPct', 'teaPerL', 'sugarPerL', 'steep', 'perBoil', 'topupSugarPerL'];   // topupSugarPerL (v89): sugar g/L for a CB top-up
function getBrewRecipe_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('BREW_RECIPE') || '{}') || {}; }
  catch (e) { return {}; }
}
function setBrewRecipe_(r) {
  var keep = {};
  BREW_RECIPE_KEYS_.forEach(function (k) { var v = parseFloat(r[k]); if (!isNaN(v) && v >= 0) keep[k] = v; });
  PropertiesService.getScriptProperties().setProperty('BREW_RECIPE', JSON.stringify(keep));
}
function getInvoiceSettings_() {
  var sh = getSettingsSheet_();
  var vals = sh.getRange(INVOICE_FIRST_ROW_, 1, INVOICE_FIELDS_.length, 2).getValues();
  var out = {};
  INVOICE_FIELDS_.forEach(function (f, i) { out[f[0]] = (vals[i][1] == null ? '' : String(vals[i][1])); });
  return out;
}
function setInvoiceSettings_(obj) {
  var sh = getSettingsSheet_();
  var rows = INVOICE_FIELDS_.map(function (f) { return [f[1], obj[f[0]] == null ? '' : String(obj[f[0]])]; });
  var rng = sh.getRange(INVOICE_FIRST_ROW_, 1, rows.length, 2);
  sh.getRange(INVOICE_FIRST_ROW_, 2, rows.length, 1).setNumberFormat('@');
  rng.setValues(rows);
  sh.getRange(INVOICE_FIRST_ROW_, 1, rows.length, 1).setFontWeight('bold');
}

// Last row used in the deposits block (1 = header only).
function depositsLastRow_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return 1;
  var col = sh.getRange(1, DEPOSIT_COL_, last, 1).getValues();
  for (var i = col.length - 1; i >= 1; i--) if (String(col[i][0]) !== '') return i + 1;
  return 1;
}

function getExpenseDeposits_() {
  var sh = getSettingsSheet_();
  var last = depositsLastRow_(sh);
  if (last < 2) return json_({ ok: true, deposits: [] });
  var data = sh.getRange(2, DEPOSIT_COL_, last - 1, DEPOSIT_HEADERS_.length).getValues();
  var deposits = [];
  data.forEach(function (row) {
    if (String(row[0]) === '') return;
    var obj = {};
    for (var j = 0; j < DEPOSIT_HEADERS_.length; j++) obj[DEPOSIT_HEADERS_[j]] = row[j];
    if (obj.date instanceof Date) obj.date = ymd_(obj.date);
    deposits.push(obj);
  });
  return json_({ ok: true, deposits: deposits });
}

function addExpenseDeposit_(data) {
  var sh = getSettingsSheet_();
  var uid = Utilities.getUuid();
  var row = depositsLastRow_(sh) + 1;
  sh.getRange(row, DEPOSIT_COL_, 1, DEPOSIT_HEADERS_.length).setValues([[uid, data.date, data.amountUSD, data.note || '']]);
  return json_({ ok: true, uid: uid });
}

function deleteExpenseDeposit_(data) {
  var sh = getSettingsSheet_();
  var last = depositsLastRow_(sh);
  if (last >= 2) {
    var uids = sh.getRange(2, DEPOSIT_COL_, last - 1, 1).getValues();
    for (var i = 0; i < uids.length; i++) {
      if (String(uids[i][0]) === String(data.uid)) {
        // Only the deposit's own cells move up — the settings in A:B stay put.
        sh.getRange(i + 2, DEPOSIT_COL_, 1, DEPOSIT_HEADERS_.length).deleteCells(SpreadsheetApp.Dimension.ROWS);
        return json_({ ok: true });
      }
    }
  }
  return json_({ ok: false, error: 'deposit not found' });
}

/* ---------- Bottle Math ----------
   Each figure is its own row in the "Bottle math" tab, in a flat
   section|key|label|field1..field4 shape (a single number, a buy/amount
   pair, a user-added row, a label/price pair, a low/high price range, or a
   bundle). The app sends and receives the whole bmState object; it travels
   as a JSON string under `settings` / `bottleMathSettings`. */
var BOTTLE_MATH_SHEET = 'Bottle math';
var BOTTLE_MATH_HEADERS = ['section', 'key', 'label', 'field1', 'field2', 'field3', 'field4'];

function getBottleMathSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(BOTTLE_MATH_SHEET);
  if (!sh) {
    sh = ss.insertSheet(BOTTLE_MATH_SHEET);
    sh.getRange(1, 1, 1, BOTTLE_MATH_HEADERS.length).setValues([BOTTLE_MATH_HEADERS]);
  }
  return sh;
}

function bmNum_(v) { var n = parseFloat(v); return isNaN(n) ? 0 : n; }

// settings is the same shape as the frontend's bmState: { recipe, ingredients,
// packaging, customRows, oneOff, running, pricing, litresPerMonth }. Every
// save is a full overwrite of the sheet (same debounced-whole-state pattern
// the JSON blob already used), so there's no row-matching/diffing to get
// wrong.
function writeBottleMathSettings_(settings) {
  var rows = [];
  if (settings.recipe) {
    for (var rk in settings.recipe) rows.push(['recipe', rk, '', bmNum_(settings.recipe[rk]), '', '', '']);
  }
  if (settings.ingredients) {
    for (var ik in settings.ingredients) {
      var ing = settings.ingredients[ik] || {};
      rows.push(['ingredient', ik, '', bmNum_(ing.buy), bmNum_(ing.amount), '', '']);
    }
  }
  if (settings.packaging) {
    for (var pk in settings.packaging) {
      var pkg = settings.packaging[pk] || {};
      rows.push(['packaging', pk, '', bmNum_(pkg.buy), bmNum_(pkg.amount), '', '']);
    }
  }
  (settings.customRows || []).forEach(function (r) {
    var applies = [];
    if (r.applies && r.applies.bottle750) applies.push('bottle750');
    if (r.applies && r.applies.bottle375) applies.push('bottle375');
    rows.push(['custom', r.key, r.label || '', bmNum_(r.buy), bmNum_(r.amount), r.unit || '', applies.join(',')]);
  });
  (settings.oneOff || []).forEach(function (r) {
    rows.push(['oneOff', r.key, r.label || '', bmNum_(r.ours), '', '', '']);
  });
  (settings.running || []).forEach(function (r) {
    rows.push(['running', r.key, r.label || '', bmNum_(r.ours), '', '', '']);
  });
  if (settings.pricing) {
    for (var szk in settings.pricing) {
      ['wholesale', 'retail'].forEach(function (ch) {
        var p = (settings.pricing[szk] || {})[ch];
        if (!p) return;
        rows.push(['pricing', szk, ch, bmNum_(p.low), bmNum_(p.high), '', '']);
      });
      // Bundle price (e.g. 4 x 750 ml for $40): field1 = bottles, field2 = price.
      var bun = (settings.pricing[szk] || {}).bundle;
      if (bun) rows.push(['pricing', szk, 'bundle', bmNum_(bun.qty), bmNum_(bun.price), '', '']);
    }
  }
  if (settings.litresPerMonth != null) rows.push(['meta', 'litresPerMonth', '', bmNum_(settings.litresPerMonth), '', '', '']);

  var sh = getBottleMathSheet_();
  var lastRow = sh.getLastRow();
  if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, BOTTLE_MATH_HEADERS.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, BOTTLE_MATH_HEADERS.length).setValues(rows);
}

// Rebuilds the bmState-shaped object the app sends; null when the tab has
// no data rows yet (the app then uses its defaults).
function readBottleMathSettingsObj_() {
  var sh = getBottleMathSheet_();
  var lastRow = sh.getLastRow();
  if (lastRow < 2) return null;
  var rows = sh.getRange(2, 1, lastRow - 1, BOTTLE_MATH_HEADERS.length).getValues();
  var out = { recipe: {}, ingredients: {}, packaging: {}, customRows: [], oneOff: [], running: [], pricing: {} };
  rows.forEach(function (row) {
    var section = row[0], key = row[1], label = row[2], f1 = row[3], f2 = row[4], f3 = row[5], f4 = row[6];
    if (!section || !key) return;
    if (section === 'recipe') { out.recipe[key] = bmNum_(f1); return; }
    if (section === 'ingredient') { out.ingredients[key] = { buy: bmNum_(f1), amount: bmNum_(f2) }; return; }
    if (section === 'packaging') { out.packaging[key] = { buy: bmNum_(f1), amount: bmNum_(f2) }; return; }
    if (section === 'custom') {
      var appliesStr = String(f4 || '');
      out.customRows.push({
        key: String(key), label: String(label || ''), buy: bmNum_(f1), amount: bmNum_(f2), unit: String(f3 || ''),
        applies: { bottle750: appliesStr.indexOf('bottle750') !== -1, bottle375: appliesStr.indexOf('bottle375') !== -1 }
      });
      return;
    }
    if (section === 'oneOff') { out.oneOff.push({ key: String(key), label: String(label || ''), ours: bmNum_(f1) }); return; }
    if (section === 'running') { out.running.push({ key: String(key), label: String(label || ''), ours: bmNum_(f1) }); return; }
    if (section === 'pricing') {
      out.pricing[key] = out.pricing[key] || {};
      if (label === 'bundle') out.pricing[key].bundle = { qty: bmNum_(f1), price: bmNum_(f2) };
      else out.pricing[key][label] = { low: bmNum_(f1), high: bmNum_(f2) };
      return;
    }
    if (section === 'meta' && key === 'litresPerMonth') { out.litresPerMonth = bmNum_(f1); return; }
  });
  return out;
}


/* ---------- web app entry points ---------- */

// Access key: every request must carry the secret set in
// Project Settings → Script properties → ACCESS_KEY. Without it (or if no
// key is set yet) nothing is read or written. The key never lives in the
// app's code, so the public web-app link alone gives no access.
function keyOk_(k) {
  var want = PropertiesService.getScriptProperties().getProperty('ACCESS_KEY');
  return !!want && String(k || '') === String(want);
}
function denied_() { return json_({ ok: false, error: 'unauthorized' }); }

function doGet(e) {
  // Writes tunneled through GET so the response is readable cross-origin
  // (see the comment on handleAction_ above).
  if (e && e.parameter && e.parameter.payload) {
    var tunneledBody;
    try {
      tunneledBody = JSON.parse(e.parameter.payload);
    } catch (payloadErr) {
      return json_({ ok: false, error: 'bad json' });
    }
    if (!tunneledBody || !keyOk_(tunneledBody.key)) return denied_();
    delete tunneledBody.key;
    return handleOnce_(tunneledBody);
  }
  var action = (e && e.parameter && e.parameter.action) || '';
  if (action && !keyOk_(e.parameter.key)) return denied_();
  if (action === 'getBatches') {
    return json_({ ok: true, batches: readAll_() });
  }
  if (action === 'getBottles') {
    return json_({ ok: true, bottles: readAllBottles_() });
  }
  if (action === 'getInfusions') {
    return json_({ ok: true, infusions: readAllInfusions_() });
  }
  if (action === 'getReadings') {
    return json_({ ok: true, readings: readAllReadings_() });
  }
  if (action === 'getChecklist') {
    return json_({ ok: true, checklist: readAllChecklist_() });
  }
  if (action === 'getPlannedInfusions') {
    return json_({ ok: true, plannedInfusions: readAllPlannedInfusions_() });
  }
  if (action === 'getPlannedBrews') {
    return json_({ ok: true, plannedBrews: readAllPlannedBrews_() });
  }
  if (action === 'getProductionTasks') {
    return json_({ ok: true, productionTasks: readAllProductionTasks_() });
  }
  if (action === 'getIngredientPurchases') {
    return json_({ ok: true, ingredientPurchases: readAllIngredientPurchases_() });
  }
  if (action === 'getSales') {
    return json_({ ok: true, orders: readAllOrders_(), customers: readAllCustomers_(), invoiceSettings: getInvoiceSettings_() });
  }
  if (action === 'getBottleInventory') {
    return json_({ ok: true, bottleInventory: readAllBottleInv_() });
  }
  // ---- Money page: counted balances per place (Revolut EUR/USD, Whish,
  // cash, sales cash) and the euro rate, one row per count ----
  if (action === 'getMoney') return json_({ ok: true, counts: readMoneyCounts_() });
  if (action === 'getExpenses') {
    return json_({ ok: true, expenses: readAllExpenses_() });
  }
  if (action === 'getExpenseRate') {
    var erVal = getSetting_('rate');
    return json_({ ok: true, rate: erVal || 89550 });
  }
  // Expense notes and the faucet rate live in the settings tab too (B3, B2).
  if (action === 'getExpenseNotes') {
    return json_({ ok: true, notes: String(getSetting_('notes') || '') });
  }
  if (action === 'getFaucetRate') {
    var frVal = getSetting_('faucet');
    return json_({ ok: true, rate: frVal || 13.32 });
  }
  if (action === 'getBottleMathSettings') {
    var bmObj = readBottleMathSettingsObj_();
    return json_({ ok: true, settings: bmObj ? JSON.stringify(bmObj) : '' });
  }
  if (action === 'getExpenseDeposits') {
    return getExpenseDeposits_();
  }
  // Combined read: the app loads everything in one request at startup.
  // The single-sheet actions above are used to reload one page after a save.
  if (action === 'getAll') {
    try { removePillOffsetSetting_(); } catch (e) {}
    var gaBmObj = readBottleMathSettingsObj_();
    return json_({
      ok: true,
      batches: readAll_(),
      bottles: readAllBottles_(),
      infusions: readAllInfusions_(),
      readings: readAllReadings_(),
      productionTasks: readAllProductionTasks_(),
      dailyChecklist: readAllChecklist_(),
      plannedInfusions: readAllPlannedInfusions_(),
      plannedBrews: readAllPlannedBrews_(),
      bottleInventory: readAllBottleInv_(),
      pillMoves: readAllPillMoves_(),
      pillDaily: (function () { try { return readPillDaily_(); } catch (e) { return { error: String(e) }; } })(),
      orders: readAllOrders_(),
      customers: readAllCustomers_(),
      invoiceSettings: getInvoiceSettings_(),
      ingredientPurchases: readAllIngredientPurchases_(),
      bottleMathSettings: gaBmObj ? JSON.stringify(gaBmObj) : '',
      syrupRecipe: getSyrupRecipe_(),
      brewRecipe: getBrewRecipe_()
    });
  }
  return json_({ ok: true, status: 'toka-brewlog backend live', version: VERSION });
}

function doPost(e) {
  var body = {};
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad json' });
  }
  if (!body || !keyOk_(body.key)) return denied_();
  delete body.key;
  return handleOnce_(body);
}

// Apps Script's Web App only sends a browser-readable
// Access-Control-Allow-Origin header on doGet responses (they're served via
// a redirect through script.googleusercontent.com); doPost responses are
// served directly and come back with no CORS header at all, so cross-origin
// POST requests execute fine server-side but the browser blocks the caller
// from ever reading the result. To keep writes reliable from a page hosted
// on a different origin (e.g. GitHub Pages), the frontend tunnels most
// write payloads through a GET request instead (see apiPost() in the HTML
// file) — doGet below forwards those into this same handler. doPost stays
// in place for large payloads (receipt uploads) that don't fit in a URL.
// Every write from the app carries a reqId. A phone on a slow connection can
// send the same request twice, and after "save failed" (while the row was in
// fact written) the app retries with the same reqId. A reqId is carried out
// only once (remembered 6 hours); a repeat gets the first answer back.
function handleOnce_(body) {
  var reqId = body && body.reqId ? String(body.reqId) : '';
  if (!reqId) return handleAction_(body);
  delete body.reqId;
  var cache = CacheService.getScriptCache();
  var key = 'req_' + reqId;
  function claim_() {
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var v = cache.get(key);
      var stalePending = v && v.indexOf('pending:') === 0 && Date.now() - Number(v.slice(8)) > 90000;
      if (!v || stalePending) { cache.put(key, 'pending:' + Date.now(), 21600); return null; }
      return v;
    } finally { lock.releaseLock(); }
  }
  var seen = claim_();
  for (var i = 0; seen && seen.indexOf('pending:') === 0 && i < 50; i++) {
    Utilities.sleep(500);
    seen = cache.get(key) || claim_();
  }
  if (seen && seen.indexOf('pending:') === 0) seen = claim_();
  if (seen) {
    if (seen.indexOf('pending:') === 0) return json_({ ok: true, duplicate: true });
    return ContentService.createTextOutput(seen).setMimeType(ContentService.MimeType.JSON);
  }
  var out;
  try { out = handleAction_(body); } catch (err) { cache.remove(key); throw err; }
  var text = out && out.getContent ? out.getContent() : '';
  var ok = true;
  try { var parsed = JSON.parse(text); if (parsed && parsed.ok === false) ok = false; } catch (e) {}
  if (!ok) cache.remove(key);   // a failed save may be tried again
  else cache.put(key, text && text.length < 90000 ? text : '{"ok":true,"duplicate":true}', 21600);
  return out;
}

function handleAction_(body) {
  var action = body.action || '';

  // ---- Balance page: save / delete a counted balance (see getMoney in doGet) ----
  if (action === 'saveMoneyCount') {
    var mc = body.count || {};
    if (!mc.place) return json_({ ok: false, error: 'no place' });
    var msh = getMoneySheet_(), mmap = headerMap_(msh), mn = msh.getLastColumn();
    if (!mc.id) mc.id = Utilities.getUuid();
    var mrow = rowFrom_({ count_pk: mc.id, count_date: mc.date || ymd_(new Date()), place: String(mc.place), amount: mc.amount, note: mc.note || '' }, mn, mmap);
    var mr = findRowByKey_(msh, mmap, 'count_pk', mc.id);
    if (mr === -1) msh.appendRow(mrow); else msh.getRange(mr, 1, 1, mn).setValues([mrow]);
    return json_({ ok: true, id: mc.id });
  }
  // ---- RAPT Pill: log a move (append only) / delete a move logged by mistake ----
  if (action === 'addPillMove') {
    var pm = body.move || {};
    var at = String(pm.movedAt || '').replace('T', ' ').slice(0, 16);
    if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(at)) return json_({ ok: false, error: 'moved_at must be YYYY-MM-DD HH:MM' });
    if (!pm.batchId) return json_({ ok: false, error: 'no batch' });
    var psh = getPillSheet_(), pmap = headerMap_(psh), pn = psh.getLastColumn();
    var pid = pm.id || Utilities.getUuid();
    var prow = rowFrom_({ move_pk: pid, moved_at: at, batch_pk: pm.batchUid || '', batch_id: pm.batchId, device: pm.device || 'Toka1', notes: pm.notes || '' }, pn, pmap);
    var plast = psh.getLastRow() + 1;
    psh.getRange(plast, 1, 1, pn).setNumberFormat('@').setValues([prow]);
    return json_({ ok: true, id: pid });
  }
  if (action === 'deletePillMove') {
    deleteRowsWhere_(getPillSheet_(), 'move_pk', body.id);
    return json_({ ok: true });
  }
  if (action === 'deleteMoneyCount') {
    var dsh = getMoneySheet_();
    deleteRowsWhere_(dsh, 'count_pk', body.id);
    return json_({ ok: true });
  }

  // ---- expenses (see the block above readAllExpenses_ for why these keep
  // their own flat request-body shape instead of the {batch:{...}}-style
  // nesting used everywhere else below) ----
  if (action === 'getExpenseDeposits') return getExpenseDeposits_();
  if (action === 'addExpenseDeposit') return addExpenseDeposit_(body);
  if (action === 'deleteExpenseDeposit') return deleteExpenseDeposit_(body);

  if (action === 'setExpenseRate') {
    setSetting_('rate', body.rate);
    return json_({ ok: true });
  }

  if (action === 'setExpenseNotes') {
    // Stored as plain text so a note starting with "=" isn't read as a formula.
    setSetting_('notes', String(body.notes || ''), true);
    return json_({ ok: true });
  }

  if (action === 'setFaucetRate') {
    setSetting_('faucet', body.rate);
    return json_({ ok: true });
  }

  if (action === 'setBottleMathSettings') {
    writeBottleMathSettings_(body.settings || {});
    return json_({ ok: true });
  }

  if (action === 'deleteExpense') {
    var deSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EXPENSES_SHEET);
    if (!deSheet) return json_({ ok: false, error: 'Sheet not found' });
    var deRows = deSheet.getDataRange().getValues();
    var deHeaders = deRows[0];
    var deIdCol = deHeaders.indexOf('id');
    for (var dei = 1; dei < deRows.length; dei++) {
      if (String(deRows[dei][deIdCol]) === String(body.id)) {
        var deFileCol = deHeaders.indexOf('receiptFileId');
        var deFileId = deRows[dei][deFileCol];
        if (deFileId) { try { DriveApp.getFileById(deFileId).setTrashed(true); } catch (delErr) {} }
        deSheet.deleteRow(dei + 1);
        return json_({ ok: true });
      }
    }
    return json_({ ok: false, error: 'Row not found' });
  }

  // "Paid back" checkbox on Expenses: the date the person who paid was paid
  // back (column paidBack, added when first used), or '' to clear it.
  if (action === 'setExpensePaidBack') {
    var pbSheet = getExpensesSheet_();
    var pbHeaders = pbSheet.getRange(1, 1, 1, pbSheet.getLastColumn()).getValues()[0];
    var pbCol = pbHeaders.indexOf('paidBack');
    if (pbCol === -1) { pbCol = pbHeaders.length; pbSheet.getRange(1, pbCol + 1).setValue('paidBack').setFontWeight('bold'); }
    var pbIds = pbSheet.getRange(1, pbHeaders.indexOf('id') + 1, pbSheet.getLastRow(), 1).getValues();
    for (var pbi = 1; pbi < pbIds.length; pbi++) {
      if (String(pbIds[pbi][0]) === String(body.id)) {
        pbSheet.getRange(pbi + 1, pbCol + 1).setValue(body.paidBack ? String(body.paidBack) : '');
        return json_({ ok: true });
      }
    }
    return json_({ ok: false, error: 'Row not found' });
  }
  if (action === 'updateExpense') {
    var ueSheet = getExpensesSheet_();
    if (body.currency !== undefined) ensureExpenseFxCols_(ueSheet);
    var ueRows = ueSheet.getDataRange().getValues();
    var ueHeaders = ueRows[0];
    var ueIdCol = ueHeaders.indexOf('id');
    for (var uei = 1; uei < ueRows.length; uei++) {
      if (String(ueRows[uei][ueIdCol]) === String(body.id)) {
        var ueRowNum = uei + 1;
        (function setUpdateCols() {
          function setCol(name, value) {
            var col = ueHeaders.indexOf(name);
            if (col >= 0) ueSheet.getRange(ueRowNum, col + 1).setValue(value);
          }
          setCol('date', body.date);
          setCol('buyer', body.buyer);
          setCol('category', body.category);
          setCol('name', body.name);
          setCol('vendor', body.vendor || '');
          setCol('notes', body.notes || '');
          setCol('amountUSD', body.amountUSD);
          setCol('amountLBP', body.amountLBP);
          setCol('rateAtEntry', body.rateAtEntry);
          // only touch linkedTo/autoNote when the caller explicitly sends
          // them, so plain field edits never clobber an existing link
          if (body.currency !== undefined) {
            setCol('currency', body.currency || '');
            setCol('amountPaid', body.amountPaid === undefined ? '' : body.amountPaid);
            setCol('eurRate', body.eurRate || '');
          }
          if (body.linkedTo !== undefined) setCol('linkedTo', body.linkedTo || '');
          if (body.autoNote !== undefined) setCol('autoNote', body.autoNote || '');
          if (body.clearReceipt) {
            var oldFileId = ueRows[uei][ueHeaders.indexOf('receiptFileId')];
            if (oldFileId) { try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (clrErr) {} }
            setCol('receiptUrl', ''); setCol('receiptFileId', ''); setCol('receiptName', ''); setCol('receiptType', '');
          }
          if (body.receiptData && body.receiptName) {
            var oldFileId2 = ueRows[uei][ueHeaders.indexOf('receiptFileId')];
            if (oldFileId2) { try { DriveApp.getFileById(oldFileId2).setTrashed(true); } catch (repErr) {} }
            var ueFolder = getOrCreateExpenseFolder_(EXPENSES_DRIVE_FOLDER);
            var ueBlob = Utilities.newBlob(Utilities.base64Decode(body.receiptData.split(',')[1]), body.receiptType, body.receiptName);
            var ueFile = ueFolder.createFile(ueBlob);
            ueFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
            setCol('receiptUrl', ueFile.getUrl());
            setCol('receiptFileId', ueFile.getId());
            setCol('receiptName', body.receiptName);
            setCol('receiptType', body.receiptType);
          }
        })();
        return json_({ ok: true });
      }
    }
    return json_({ ok: false, error: 'Row not found' });
  }

  if (action === 'addExpense') {
    try {
      var aeSheet = getExpensesSheet_();
      var aeReceiptUrl = '', aeReceiptFileId = '';
      if (body.receiptData && body.receiptName) {
        var aeFolder = getOrCreateExpenseFolder_(EXPENSES_DRIVE_FOLDER);
        var aeBlob = Utilities.newBlob(Utilities.base64Decode(body.receiptData.split(',')[1]), body.receiptType, body.receiptName);
        var aeFile = aeFolder.createFile(aeBlob);
        aeFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        aeReceiptUrl = aeFile.getUrl();
        aeReceiptFileId = aeFile.getId();
      }
      var aeId = Date.now();
      aeSheet.appendRow([
        aeId, body.date, body.buyer, body.category, body.name,
        body.vendor || '', body.notes || '',
        body.amountUSD, body.amountLBP, body.rateAtEntry,
        aeReceiptUrl, aeReceiptFileId, body.receiptName || '', body.receiptType || '',
        new Date().toISOString()
      ]);
      if (body.currency) ensureExpenseFxCols_(aeSheet);
      var aeHeadersNow = aeSheet.getRange(1, 1, 1, aeSheet.getLastColumn()).getValues()[0];
      var aeExtraCols = ['linkedTo', 'autoNote'].concat(body.currency ? EXPENSE_FX_COLS : []);
      for (var aei = 0; aei < aeExtraCols.length; aei++) {
        var aeCol = aeHeadersNow.indexOf(aeExtraCols[aei]);
        if (aeCol >= 0) aeSheet.getRange(aeSheet.getLastRow(), aeCol + 1).setValue(body[aeExtraCols[aei]] || '');
      }
      return json_({ ok: true, id: aeId });
    } catch (aeErr) {
      return json_({ ok: false, error: String(aeErr) });
    }
  }

  // ---- daily checklist actions (free-text to-do list) ----
  // Checklist/planned-brew/planned-infusion rows all share the same
  // daily_operations sheet now (see getDailyOpsSheet_ above), keyed on the
  // same item_pk column — the client-generated ids are unique across all
  // three kinds, so a plain key lookup here is unambiguous.
  if (action === 'createChecklistItem' || action === 'updateChecklistItem' || action === 'deleteChecklistItem') {
    var clsh = getDailyOpsSheet_();
    var clmap = headerMap_(clsh);
    var clncols = clsh.getLastColumn();
    if (action === 'createChecklistItem') {
      clsh.appendRow(buildChecklistRow_(body.item || {}, clncols, clmap));
      return json_({ ok: true });
    }
    if (action === 'updateChecklistItem') {
      var clb = body.item || {};
      var clrow = findRowByKey_(clsh, clmap, 'item_pk', clb.id);
      if (clrow === -1) return json_({ ok: false, error: 'not found' });
      clsh.getRange(clrow, 1, 1, clncols).setValues([buildChecklistRow_(clb, clncols, clmap)]);
      return json_({ ok: true });
    }
    var cldr = findRowByKey_(clsh, clmap, 'item_pk', body.id);
    if (cldr === -1) return json_({ ok: false, error: 'not found' });
    clsh.deleteRow(cldr);
    return json_({ ok: true });
  }

  // ---- planned infusion actions (Daily operations page) ----
  if (action === 'createPlannedInfusion' || action === 'updatePlannedInfusion' || action === 'deletePlannedInfusion') {
    var pish = getDailyOpsSheet_();
    var pimap = headerMap_(pish);
    var pincols = pish.getLastColumn();
    if (action === 'createPlannedInfusion') {
      pish.appendRow(buildPlannedInfusionRow_(body.plan || {}, pincols, pimap));
      return json_({ ok: true });
    }
    if (action === 'updatePlannedInfusion') {
      var pib = body.plan || {};
      var pirow = findRowByKey_(pish, pimap, 'item_pk', pib.id);
      if (pirow === -1) return json_({ ok: false, error: 'not found' });
      pish.getRange(pirow, 1, 1, pincols).setValues([buildPlannedInfusionRow_(pib, pincols, pimap)]);
      return json_({ ok: true });
    }
    var pidr = findRowByKey_(pish, pimap, 'item_pk', body.id);
    if (pidr === -1) return json_({ ok: false, error: 'not found' });
    pish.deleteRow(pidr);
    return json_({ ok: true });
  }

  // ---- planned brew actions (Daily operations page) ----
  if (action === 'createPlannedBrew' || action === 'updatePlannedBrew' || action === 'deletePlannedBrew') {
    var pbsh = getDailyOpsSheet_();
    var pbmap = headerMap_(pbsh);
    var pbncols = pbsh.getLastColumn();
    if (action === 'createPlannedBrew') {
      pbsh.appendRow(buildPlannedBrewRow_(body.plan || {}, pbncols, pbmap));
      return json_({ ok: true });
    }
    if (action === 'updatePlannedBrew') {
      var pbb = body.plan || {};
      var pbrow = findRowByKey_(pbsh, pbmap, 'item_pk', pbb.id);
      if (pbrow === -1) return json_({ ok: false, error: 'not found' });
      pbsh.getRange(pbrow, 1, 1, pbncols).setValues([buildPlannedBrewRow_(pbb, pbncols, pbmap)]);
      return json_({ ok: true });
    }
    var pbdr = findRowByKey_(pbsh, pbmap, 'item_pk', body.id);
    if (pbdr === -1) return json_({ ok: false, error: 'not found' });
    pbsh.deleteRow(pbdr);
    return json_({ ok: true });
  }

  // ---- ingredient purchase actions (Operations > Spice inventory) ----
  if (action === 'createIngredientPurchase' || action === 'updateIngredientPurchase' || action === 'deleteIngredientPurchase') {
    var ish = getIngredientSheet_();
    var imap = headerMap_(ish);
    var incols = ish.getLastColumn();
    if (action === 'createIngredientPurchase') {
      var newP = body.purchase || {};
      if (!newP.id) newP.id = Utilities.getUuid();
      ish.appendRow(buildIngredientRow_(newP, incols, imap));
      return json_({ ok: true, id: newP.id });
    }
    if (action === 'updateIngredientPurchase') {
      var up = body.purchase || {};
      var iurow = findRowByKey_(ish, imap, 'purchase_pk', up.id);
      if (iurow === -1) return json_({ ok: false, error: 'not found' });
      ish.getRange(iurow, 1, 1, incols).setValues([buildIngredientRow_(up, incols, imap)]);
      return json_({ ok: true });
    }
    var idr = findRowByKey_(ish, imap, 'purchase_pk', body.id);
    if (idr === -1) return json_({ ok: false, error: 'not found' });
    ish.deleteRow(idr);
    return json_({ ok: true });
  }

  // ---- sales CRM actions (Business > Sales) ----
  if (action === 'saveOrder') {
    var so = saveOrder_(body.order || {}, body.customer || null);
    return json_({ ok: true, id: so.id, invoiceNo: so.invoiceNo });
  }
  if (action === 'deleteOrder') { deleteOrder_(body.id); return json_({ ok: true }); }
  if (action === 'importShopify') {
    var ictx = shopifyContext_(), iadded = [];
    (body.orders || []).forEach(function (so) {
      if (!so || !so.order) return;
      so.order = String(so.order).replace(/^#/, '');
      so.items = (so.items || []).map(function (it) { return { qty: parseFloat(it.qty) || 0, lineTotal: parseFloat(it.lineTotal) || 0, title: String(it.title || ''), sku: String(it.sku || '') }; });
      if (importShopifyOrder_(so, ictx.nos, ictx.customers)) iadded.push('#' + so.order);
    });
    return json_({ ok: true, added: iadded });
  }
  if (action === 'syncShopify') {
    try { return json_({ ok: true, added: syncShopifyEmails() }); }
    catch (shErr) { return json_({ ok: false, error: String(shErr && shErr.message || shErr) }); }
  }
  if (action === 'pushShopifyStock') {
    try { var pr = pushShopifyStock_(body.stock || {}); pr.ok = true; return json_(pr); }
    catch (psErr) { return json_({ ok: false, error: String(psErr && psErr.message || psErr) }); }
  }
  if (action === 'saveCustomer') { upsertCustomer_(body.customer || {}); return json_({ ok: true }); }
  if (action === 'deleteCustomer') { deleteRowsWhere_(getCustomersSheet_(), 'customer_pk', body.id); return json_({ ok: true }); }
  if (action === 'setInvoiceSettings') { setInvoiceSettings_(body.settings || {}); return json_({ ok: true }); }
  if (action === 'setSyrupRecipe') { setSyrupRecipe_(body.recipe || {}); return json_({ ok: true }); }
  if (action === 'setBrewRecipe') { setBrewRecipe_(body.recipe || {}); return json_({ ok: true }); }

  // ---- bottle inventory actions (Inventory > Bottle count) ----
  if (action === 'createBottleInvEntry' || action === 'updateBottleInvEntry' || action === 'deleteBottleInvEntry') {
    var bish = getBottleInvSheet_();
    var bimap = headerMap_(bish);
    var bincols = bish.getLastColumn();
    if (action === 'createBottleInvEntry') {
      var newE = body.entry || {};
      if (!newE.id) newE.id = Utilities.getUuid();
      bish.appendRow(buildBottleInvRow_(newE, bincols, bimap));
      return json_({ ok: true, id: newE.id });
    }
    if (action === 'updateBottleInvEntry') {
      var eb = body.entry || {};
      var erow = findRowByKey_(bish, bimap, 'entry_pk', eb.id);
      if (erow === -1) return json_({ ok: false, error: 'not found' });
      bish.getRange(erow, 1, 1, bincols).setValues([buildBottleInvRow_(eb, bincols, bimap)]);
      return json_({ ok: true });
    }
    var edr = findRowByKey_(bish, bimap, 'entry_pk', body.id);
    if (edr === -1) return json_({ ok: false, error: 'not found' });
    bish.deleteRow(edr);
    return json_({ ok: true });
  }

  // ---- bottle inventory: bring bottles from depot to atelier ----
  // Convenience action for the "Bring bottles from depot" form: writes a
  // depot-side row (negative — leaves the depot) and an atelier-side row
  // (positive — arrives at the atelier) for the same size, in the same
  // request, so a transfer can't end up debited from the depot without
  // also crediting the atelier (or vice versa). The depot-side row is the
  // system-generated consequence of the atelier-side row the user actually
  // asked for, so it's flagged auto:true (see bivRowHtml on the frontend
  // for how that's visualized in the movement log).
  if (action === 'bringFromDepot') {
    var bf = body.bring || {};
    var bfsh = getBottleInvSheet_();
    var bfmap = headerMap_(bfsh);
    var bfncols = bfsh.getLastColumn();
    var bfdate = bf.date || '';
    var bfqty = parseFloat(bf.qty) || 0;
    var bfnotes = bf.notes || '';
    bfsh.appendRow(buildBottleInvRow_({
      id: Utilities.getUuid(), stage: 'depot', date: bfdate, size: bf.size || '',
      qty: -bfqty, notes: bfnotes, auto: true
    }, bfncols, bfmap));
    bfsh.appendRow(buildBottleInvRow_({
      id: Utilities.getUuid(), stage: 'atelier', date: bfdate, size: bf.size || '',
      qty: bfqty, notes: bfnotes
    }, bfncols, bfmap));
    return json_({ ok: true });
  }

  // ---- bottle inventory: fill bottles ----
  // Convenience action for the "Fill bottles" form: writes an empty-stock
  // row (negative — consumes atelier stock of that size) and a filled-stock
  // row (positive — creates that flavour) in the same request, so the two
  // pools can't end up out of sync from one request succeeding and the
  // other failing. The empty-stock row is the system-generated consequence
  // of the filled-stock row the user actually asked for, so it's flagged
  // auto:true.
  if (action === 'fillBottles') {
    var f = body.fill || {};
    var fsh = getBottleInvSheet_();
    var fmap = headerMap_(fsh);
    var fncols = fsh.getLastColumn();
    var fdate = f.date || '';
    var fqty = parseFloat(f.qty) || 0;
    fsh.appendRow(buildBottleInvRow_({
      id: Utilities.getUuid(), stage: 'atelier', date: fdate, size: f.size || '',
      qty: -fqty, notes: (truthy_(f.auto) && f.notes) ? f.notes : ('filled: ' + (f.flavour || '')), auto: true
    }, fncols, fmap));
    fsh.appendRow(buildBottleInvRow_({
      id: Utilities.getUuid(), stage: 'filled', size: f.size || '', date: fdate, flavour: f.flavour || '',
      qty: fqty, notes: f.notes || '', auto: truthy_(f.auto)
    }, fncols, fmap));
    return json_({ ok: true });
  }

  // ---- reading actions (testing data sheet) ----
  if (action === 'createReading' || action === 'updateReading' || action === 'deleteReading') {
    var rsh = getReadingsSheet_();
    var rmap = headerMap_(rsh);
    var rncols = rsh.getLastColumn();
    if (action === 'createReading') {
      rsh.appendRow(buildReadingRow_(body.reading || {}, rncols, rmap));
      return json_({ ok: true });
    }
    if (action === 'updateReading') {
      var rb = body.reading || {};
      var rrow = findRowByKey_(rsh, rmap, 'reading_pk', rb.uid);
      if (rrow === -1) return json_({ ok: false, error: 'not found' });
      rsh.getRange(rrow, 1, 1, rncols).setValues([buildReadingRow_(rb, rncols, rmap)]);
      return json_({ ok: true });
    }
    var rdr = findRowByKey_(rsh, rmap, 'reading_pk', body.uid);
    if (rdr === -1) return json_({ ok: false, error: 'not found' });
    rsh.deleteRow(rdr);
    return json_({ ok: true });
  }

  // ---- bottling actions (separate sheet) ----
  if (action === 'createBottle' || action === 'updateBottle' || action === 'deleteBottle') {
    var bsh = getBottlesSheet_();
    var bmap = headerMap_(bsh);
    var bncols = bsh.getLastColumn();
    if (action === 'createBottle') {
      bsh.appendRow(buildBottleRow_(body.bottle || {}, bncols, bmap));
      return json_({ ok: true });
    }
    if (action === 'updateBottle') {
      var bb = body.bottle || {};
      var brow = findRowByKey_(bsh, bmap, 'bottle_pk', bb.uid);
      if (brow === -1) return json_({ ok: false, error: 'not found' });
      bsh.getRange(brow, 1, 1, bncols).setValues([buildBottleRow_(bb, bncols, bmap)]);
      return json_({ ok: true });
    }
    var bdr = findRowByKey_(bsh, bmap, 'bottle_pk', body.uid);
    if (bdr === -1) return json_({ ok: false, error: 'not found' });
    bsh.deleteRow(bdr);
    return json_({ ok: true });
  }

  // ---- infusion actions (spice steep between F1 and bottling) ----
  if (action === 'createInfusion' || action === 'updateInfusion' || action === 'deleteInfusion') {
    var ish = getInfusionsSheet_();
    var imap = headerMap_(ish);
    var incols = ish.getLastColumn();
    if (action === 'createInfusion') {
      ish.appendRow(buildInfusionRow_(body.infusion || {}, incols, imap));
      return json_({ ok: true });
    }
    if (action === 'updateInfusion') {
      var ib = body.infusion || {};
      var irow = findRowByKey_(ish, imap, 'infusion_pk', ib.uid);
      if (irow === -1) return json_({ ok: false, error: 'not found' });
      ish.getRange(irow, 1, 1, incols).setValues([buildInfusionRow_(ib, incols, imap)]);
      return json_({ ok: true });
    }
    var idr = findRowByKey_(ish, imap, 'infusion_pk', body.uid);
    if (idr === -1) return json_({ ok: false, error: 'not found' });
    ish.deleteRow(idr);
    return json_({ ok: true });
  }

  // ---- production timeline actions ----
  if (action === 'createProductionTask' || action === 'updateProductionTask' || action === 'deleteProductionTask') {
    var psh = getProductionSheet_();
    var pmap = headerMap_(psh);
    var pncols = psh.getLastColumn();
    if (action === 'createProductionTask') {
      var newT = body.task || {};
      if (newT.sortOrder == null || newT.sortOrder === '') {
        newT.sortOrder = Math.max(0, psh.getLastRow() - 1); // append at the end
      }
      psh.appendRow(buildProductionRow_(newT, pncols, pmap));
      return json_({ ok: true });
    }
    if (action === 'updateProductionTask') {
      var ut = body.task || {};
      var urow = findRowByKey_(psh, pmap, 'task_pk', ut.id);
      if (urow === -1) return json_({ ok: false, error: 'not found' });
      psh.getRange(urow, 1, 1, pncols).setValues([buildProductionRow_(ut, pncols, pmap)]);
      return json_({ ok: true });
    }
    var pdr = findRowByKey_(psh, pmap, 'task_pk', body.id);
    if (pdr === -1) return json_({ ok: false, error: 'not found' });
    psh.deleteRow(pdr);
    return json_({ ok: true });
  }

  // Persists a new top-to-bottom order for production tasks (drag/reorder
  // arrows) — takes the full ordered list of ids and stamps sort_order 0..n
  // onto each matching row.
  if (action === 'reorderProductionTasks') {
    var rsh = getProductionSheet_();
    var rmap = headerMap_(rsh);
    var order = body.order || [];
    var pkCol = rmap['task_pk'], soCol = rmap['sort_order'];
    if (pkCol != null && soCol != null && order.length) {
      var rdata = rsh.getDataRange().getValues();
      for (var oi = 0; oi < order.length; oi++) {
        for (var di = 1; di < rdata.length; di++) {
          if (String(rdata[di][pkCol]) === String(order[oi])) {
            rsh.getRange(di + 1, soCol + 1).setValue(oi);
            break;
          }
        }
      }
    }
    return json_({ ok: true });
  }

  // ---- batch actions ----
  var sh = getSheet_();
  var map = headerMap_(sh);
  var ncols = sh.getLastColumn();

  if (action === 'create') {
    sh.appendRow(buildRow_(body.batch || {}, ncols, map));
    return json_({ ok: true });
  }

  if (action === 'update') {
    var ub = body.batch || {};
    var ur = findRowByKey_(sh, map, 'batch_pk', ub.uid);
    if (ur === -1) return json_({ ok: false, error: 'not found' });
    if (!Array.isArray(ub.topups) && map.topups != null) ub.topupsRaw = sh.getRange(ur, map.topups + 1).getValue();
    sh.getRange(ur, 1, 1, ncols).setValues([buildRow_(ub, ncols, map)]);
    return json_({ ok: true });
  }

  if (action === 'delete') {
    var dr = findRowByKey_(sh, map, 'batch_pk', body.uid);
    if (dr === -1) return json_({ ok: false, error: 'not found' });
    sh.deleteRow(dr);
    return json_({ ok: true });
  }

  return json_({ ok: false, error: 'unknown action' });
}
