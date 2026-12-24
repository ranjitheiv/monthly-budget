/**
 * Monthly Budget API
 * Lives inside the "Monthly Budget" Google Sheet (Extensions > Apps Script).
 * The dashboard on GitHub Pages calls this to read the data and save flags.
 *
 * It changes Transactions, Budgets and Map only when you ask it to in the app
 * (reallocate, reconcile, publish, fix a transaction). Everything else it writes
 * goes to tabs it creates itself. Every change is recorded in the Change Log tab.
 */

// The archived sheet, "Monthly Budget (2022-2024)".
const ARCHIVE_ID = '16XuIX4RY4pScWKaxFFYqtNf3lP9yCLLqyPuNlcXiGfA';

const TAB_MERCHANT = 'Merchant';
const TAB_FLAGS = 'Flags';
const TAB_MARKERS = 'Markers';
const TAB_DRAFT = 'Plan Draft';
const TAB_LOG = 'Change Log';
const BACKUPS_KEPT = 5;

// Used only if the category order cannot be read from the Yearly Tracker tab.
const DEFAULT_ORDER = ['Food', 'Dining/Drinks', 'Entertainment', 'Shopping', 'Groceries',
  'Transportation', 'Petrol', 'Home Improv.', 'Gifts', 'Health & Beauty', 'Utilities',
  'Rent/Board', 'Other'];

/* ---------- One-time setup: run this once from the editor ---------- */

function setup() {
  const ss = SpreadsheetApp.getActive();
  ensureTab_(ss, TAB_MERCHANT, ['Description', 'Merchant', 'Source']);
  ensureTab_(ss, TAB_FLAGS, ['Year', 'Month', 'Category', 'Merchant', 'Reason', 'Note', 'Updated']);
  ensureTab_(ss, TAB_MARKERS, ['Date', 'Label']);
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('KEY')) {
    props.setProperty('KEY', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''));
  }
  const data = getData_();
  Logger.log('Setup finished.');
  Logger.log('Expense rows: ' + data.ex.length + ' (from ' + (data.ex[0] || [''])[0] + ' to ' +
    (data.ex[data.ex.length - 1] || [''])[0] + '), income rows: ' + data.inc.length +
    ', budget rows: ' + data.bud.length + ', merchants mapped: ' + Object.keys(data.mer).length);
  if (data.archive.error) Logger.log('ARCHIVE NOT READ: ' + data.archive.error);
  else Logger.log('Archive read: ' + data.archive.expenses + ' expense rows found, older ones added.');
  Logger.log('YOUR SECRET KEY (copy it, keep it private): ' + props.getProperty('KEY'));
}

/** Run this if you ever need to see the key again. */
function showKey() {
  Logger.log(PropertiesService.getScriptProperties().getProperty('KEY'));
}

/** Run this to replace the key. Every device then needs the new one. */
function resetKey() {
  PropertiesService.getScriptProperties()
    .setProperty('KEY', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''));
  showKey();
}

function ensureTab_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------- Web app entry points ---------- */

function doGet() {
  return out_({ ok: true, app: 'Monthly Budget API' });
}

function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents); } catch (err) { /* handled below */ }
  const key = PropertiesService.getScriptProperties().getProperty('KEY');
  if (!key || req.key !== key) return out_({ ok: false, error: 'unauthorised' });
  try {
    if (req.action === 'data') return out_({ ok: true, data: getData_() });
    if (req.action === 'saveFlags') return out_({ ok: true, flags: saveFlags_(req) });
    if (req.action === 'reallocate') return out_({ ok: true, result: reallocate_(req) });
    if (req.action === 'sweep') return out_({ ok: true, result: sweep_(req) });
    if (req.action === 'reconcile') {
      const result = reconcile_(req);
      // After the reconcile has saved and let go of its lock, so an email problem can't affect it.
      if (!req.dryRun) result.email = closingEmail_(Number(req.y), Number(req.m));
      return out_({ ok: true, result: result });
    }
    if (req.action === 'fixTx') return out_({ ok: true, result: fixTx_(req) });
    if (req.action === 'undoFix') return out_({ ok: true, changes: undoFix_(req) });
    if (req.action === 'saveSub') return out_({ ok: true, subs: saveSub_(req) });
    if (req.action === 'saveBill') return out_({ ok: true, bills: saveBill_(req) });
    if (req.action === 'saveScenario') return out_({ ok: true, scen: saveScenario_(req) });
    if (req.action === 'saveEveryday') return out_({ ok: true, everyday: saveEveryday_(req) });
    if (req.action === 'raiseBudget') return out_({ ok: true, result: raiseBudget_(req) });
    if (req.action === 'sendClosing') return out_({ ok: true, result: sendClosing_(req) });
    if (req.action === 'saveDraft') return out_({ ok: true, drafts: saveDraft_(req) });
    if (req.action === 'publish') return out_({ ok: true, result: publish_(req) });
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Reading the sheets ---------- */

function getData_() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const cur = readTransactions_(ss, tz);
  const arc = readArchive_(tz);
  // The archive only fills in history from before the current sheet starts, so
  // the overlap (2024) is never counted twice, even if a row was edited later.
  const ex = before_(arc.ex, cur.ex).concat(cur.ex);
  const inc = before_(arc.inc, cur.inc).concat(cur.inc);
  const sav = before_(arc.sav, cur.sav).concat(cur.sav);
  const bud = readBudgets_(ss, tz);

  const people = [];
  // Persona is column 5 of an expense row. The most recent rows decide the two names.
  const tally = {};
  ex.slice(-600).forEach(function (r) { if (r[5]) tally[r[5]] = (tally[r[5]] || 0) + 1; });
  Object.keys(tally).sort(function (a, b) { return tally[b] - tally[a]; })
    .forEach(function (p) { people.push(p); });

  const base = {
    generated: new Date().toISOString(),
    archive: { expenses: arc.ex.length, error: arc.error || '' },
    people: people.slice(0, 2),
    cats: categoryOrder_(ss, bud),
    ex: ex, inc: inc, sav: sav, bud: bud,
    mer: syncMerchants_(ss, ex),
    flags: readFlags_(ss),
    markers: readMarkers_(ss, tz),
    drafts: readDrafts_(ss)
  };
  return Object.assign(base, extras_(ss, tz, cur.ex.reduce(function (m, r) { return !m || r[0] < m ? r[0] : m; }, '')));
}

/**
 * Transactions tab layout (header on row 4, data from row 5):
 *   Expenses: D Date, E Card, F Description, G Amount, H Category, I Persona
 *   Income:   M Date, N Description, O Amount, P Category, Q Persona
 *   Savings:  U Date, V Description, W Amount, X Category, Y Persona
 */
function readTransactions_(ss, tz) {
  const sh = ss.getSheetByName('Transactions');
  const last = sh.getLastRow();
  if (last < 5) return { ex: [], inc: [], sav: [] };
  const v = sh.getRange(5, 1, last - 4, 25).getValues();
  const ex = [], inc = [], sav = [];
  v.forEach(function (r) {
    let d = date_(r[3], tz), a = num_(r[6]);
    // Expenses are negative in the sheet; the app works with positive spend.
    if (d && a !== null && r[5] !== '') ex.push([d, String(r[4]).trim(), String(r[5]).trim(), -a, String(r[7]).trim(), String(r[8]).trim()]);
    d = date_(r[12], tz); a = num_(r[14]);
    if (d && a !== null) inc.push([d, String(r[13]).trim(), a, String(r[15]).trim(), String(r[16]).trim()]);
    d = date_(r[20], tz); a = num_(r[22]);
    if (d && a !== null) sav.push([d, String(r[21]).trim(), a, String(r[23]).trim(), String(r[24]).trim()]);
  });
  return { ex: ex, inc: inc, sav: sav };
}

/** Budgets tab: B Date, C Planned (line name), D Amount, E Section, F Persona, H Notes. */
function readBudgets_(ss, tz) {
  const sh = ss.getSheetByName('Budgets');
  const last = sh.getLastRow();
  if (last < 5) return [];
  const out = [];
  sh.getRange(5, 2, last - 4, 7).getValues().forEach(function (r) {
    const d = date_(r[0], tz), a = num_(r[2]);
    if (!d || !r[1]) return;
    out.push([d, String(r[1]).trim(), a === null ? 0 : a, String(r[3]).trim(), String(r[4]).trim(), String(r[6] || '').trim()]);
  });
  return out;
}

function readArchive_(tz) {
  try {
    const out = readTransactions_(SpreadsheetApp.openById(ARCHIVE_ID), tz);
    out.error = '';
    return out;
  } catch (err) {
    return { ex: [], inc: [], sav: [], error: String(err) };
  }
}

/** Archive rows dated before the first row of the current sheet. Rows are sorted by date. */
function before_(archive, current) {
  if (!current.length) return archive.slice();
  let first = current[0][0];
  current.forEach(function (r) { if (r[0] < first) first = r[0]; });
  return archive.filter(function (r) { return r[0] < first; });
}

/** Category order as shown on the Yearly Tracker, then anything else that has a budget. */
function categoryOrder_(ss, bud) {
  let order = [];
  try {
    const sh = ss.getSheets().filter(function (s) { return s.getName().indexOf('Yearly Tracker') === 0; })[0];
    const col = sh.getRange(1, 2, Math.min(sh.getLastRow(), 120), 1).getValues().map(function (r) { return String(r[0]).trim(); });
    const start = col.indexOf('Status', col.indexOf('Expenses', 20));
    for (let i = start + 1; i < col.length && col[i]; i++) order.push(col[i]);
  } catch (err) { order = []; }
  if (order.length < 3) order = DEFAULT_ORDER.slice();
  bud.forEach(function (r) {
    if (r[3] === 'Expenses' && order.indexOf(r[1]) < 0) order.push(r[1]);
  });
  return order;
}

/* ---------- Merchant names ---------- */

const BRANDS = [
  [/AUTO (AND|&) GEN/, 'Auto & General'],
  [/WOOLWORTHS|WOOLIES|\bWW METRO/, 'Woolworths'], [/\bCOLES\b/, 'Coles'], [/\bALDI\b/, 'Aldi'],
  [/HARRIS FARM/, 'Harris Farm'], [/COSTCO/, 'Costco'], [/\bIGA\b/, 'IGA'],
  [/AMAZON|AMZN/, 'Amazon'], [/UBER\s*\*?\s*EATS|UBEREATS/, 'Uber Eats'], [/\bUBER\b/, 'Uber'],
  [/DOORDASH/, 'DoorDash'], [/MENULOG/, 'Menulog'], [/NETFLIX/, 'Netflix'], [/SPOTIFY/, 'Spotify'],
  [/DISNEY/, 'Disney+'], [/YOUTUBE/, 'YouTube'], [/ANTHROPIC|CLAUDE/, 'Anthropic'],
  [/GOOGLE/, 'Google'], [/APPLE\.COM|APPLE STORE|ITUNES/, 'Apple'], [/MICROSOFT/, 'Microsoft'],
  [/MCDONALD/, "McDonald's"], [/GUZMAN/, 'Guzman y Gomez'], [/\bKFC\b/, 'KFC'], [/SUBWAY/, 'Subway'],
  [/KMART/, 'Kmart'], [/\bTARGET\b/, 'Target'], [/BIG W\b/, 'Big W'], [/BUNNINGS/, 'Bunnings'],
  [/\bIKEA\b/, 'IKEA'], [/OFFICEWORKS/, 'Officeworks'], [/JB HI-?FI/, 'JB Hi-Fi'],
  [/HARVEY NORMAN/, 'Harvey Norman'], [/\bMYER\b/, 'Myer'], [/DAVID JONES/, 'David Jones'],
  [/UNIQLO/, 'Uniqlo'], [/\bASOS\b/, 'ASOS'], [/COTTON ON/, 'Cotton On'], [/THE ICONIC/, 'The Iconic'],
  [/BABY BUNTING/, 'Baby Bunting'], [/CHEMIST WAREHOUSE/, 'Chemist Warehouse'], [/PRICELINE/, 'Priceline'],
  [/\bMECCA\b/, 'Mecca'], [/FITNESS PASSPORT/, 'Fitness Passport'],
  [/DAN MURPHY/, "Dan Murphy's"], [/\bBWS\b/, 'BWS'],
  [/7-?ELEVEN/, '7-Eleven'], [/AMPOL/, 'Ampol'], [/^BP\b/, 'BP'], [/SPEEDWAY/, 'Speedway'],
  [/\bSHELL\b|COLES EXPRESS/, 'Shell'], [/CALTEX/, 'Caltex'],
  [/TRANSPORT ?FOR ?NSW|\bOPAL\b/, 'Opal'], [/LINKT/, 'Linkt'], [/QANTAS/, 'Qantas'], [/JETSTAR/, 'Jetstar'],
  [/TELSTRA/, 'Telstra'], [/OPTUS/, 'Optus'], [/VODAFONE/, 'Vodafone'], [/\bAGL\b/, 'AGL'],
  [/ORIGIN ENERGY/, 'Origin Energy'], [/SYDNEY WATER/, 'Sydney Water'], [/MORTGAGE/, 'Mortgage'],
  [/\bNRMA\b/, 'NRMA'], [/MEDIBANK/, 'Medibank'], [/\bBUPA\b/, 'Bupa'], [/\bATO\b/, 'ATO']
];

/** Turns a bank description into a merchant name. Known brands first, then a general tidy-up. */
function merchantName_(desc) {
  let s = String(desc).toUpperCase().trim();
  s = s.replace(/^(SQ|ZLR|SMP|LS|TST|PP|PAYPAL|DNH|EZI|SP|IZ|CKO|FS|SUMUP)\s*\*\s*/, '');
  for (let i = 0; i < BRANDS.length; i++) if (BRANDS[i][0].test(s)) return BRANDS[i][1];
  s = s.replace(/\b(PTY|LTD|LIMITED|PTY\.|P\/L|AUSTRALIA|AUS|AU|NSW|VIC|QLD)\b/g, ' ')
    .replace(/\S*\d\S*/g, ' ').replace(/[*_]/g, ' ').replace(/\s+/g, ' ').trim();
  const words = s.split(' ').filter(Boolean);
  let take = words[0] === 'THE' ? 2 : 2;
  if (words[take - 1] === '&') take++;
  const name = words.slice(0, take).join(' ') || String(desc).trim();
  return name.toLowerCase().replace(/(^|[\s&\-])([a-z])/g, function (m, a, b) { return a + b.toUpperCase(); });
}

/**
 * Keeps the Merchant tab complete. Any description that is not there yet gets a
 * row with an automatic name. To correct one, edit column B and set column C to
 * "manual"; this function never changes existing rows.
 */
function syncMerchants_(ss, ex) {
  const sh = ensureTab_(ss, TAB_MERCHANT, ['Description', 'Merchant', 'Source']);
  const map = {};
  const last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) {
      if (r[0] !== '') map[String(r[0]).trim()] = String(r[1]).trim();
    });
  }
  const add = [];
  ex.forEach(function (r) {
    const d = r[2];
    if (map[d] === undefined) {
      map[d] = merchantName_(d);
      add.push([d, map[d], 'auto']);
    }
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
  return map;
}

/* ---------- Flags and markers ---------- */

function readFlags_(ss) {
  const sh = ss.getSheetByName(TAB_FLAGS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues()
    .filter(function (r) { return r[0] !== '' && r[3] !== ''; })
    .map(function (r) { return [Number(r[0]), Number(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5])]; });
}

/** Replaces every flag for one category in one month with the list sent by the app. */
function saveFlags_(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ensureTab_(ss, TAB_FLAGS, ['Year', 'Month', 'Category', 'Merchant', 'Reason', 'Note', 'Updated']);
    const y = Number(req.y), m = Number(req.m), cat = String(req.cat);
    const last = sh.getLastRow();
    if (last > 1) {
      const rows = sh.getRange(2, 1, last - 1, 3).getValues();
      for (let i = rows.length - 1; i >= 0; i--) {
        if (Number(rows[i][0]) === y && Number(rows[i][1]) === m && String(rows[i][2]) === cat) sh.deleteRow(i + 2);
      }
    }
    const items = (req.items || []).filter(function (it) { return it.merchant && it.note; });
    if (items.length) {
      const now = new Date();
      sh.getRange(sh.getLastRow() + 1, 1, items.length, 7).setValues(items.map(function (it) {
        return [y, m, cat, String(it.merchant), String(it.reason || 'One-off'), String(it.note), now];
      }));
    }
    return readFlags_(ss);
  } finally {
    lock.releaseLock();
  }
}

function readMarkers_(ss, tz) {
  const sh = ss.getSheetByName(TAB_MARKERS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(function (r) { return [date_(r[0], tz), String(r[1]).trim()]; })
    .filter(function (r) { return r[0] && r[1]; });
}

/* ---------- Small helpers ---------- */

const MONTHS_ = { jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06', jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12' };

/** Returns yyyy-MM-dd, or '' when the cell is not a date. */
function date_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const m = String(v || '').match(/(\d{1,2})\D+([A-Za-z]{3})[A-Za-z]*\D+(\d{4})/);
  if (!m || !MONTHS_[m[2].toLowerCase()]) return '';
  return m[3] + '-' + MONTHS_[m[2].toLowerCase()] + '-' + ('0' + m[1]).slice(-2);
}

/** Returns a number, or null when the cell is empty or not numeric. */
function num_(v) {
  if (typeof v === 'number') return v;
  if (v === '' || v === null || v === undefined) return null;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? null : n;
}

/* ---------- Writing budgets: reallocate, drafts, publish ---------- */

/**
 * Budgets layout: B Date, C Planned (line), D Amount, E Section, F Persona, G blank, H Notes.
 * Rows are matched exactly on month + line + section + persona.
 */
function budgetIndex_(sh) {
  const tz = sh.getParent().getSpreadsheetTimeZone();
  const last = sh.getLastRow();
  const idx = {};
  if (last < 5) return { idx: idx, last: last };
  const v = sh.getRange(5, 2, last - 4, 5).getValues();
  v.forEach(function (r, i) {
    if (!(r[0] instanceof Date) || !r[1]) return;
    // Read the month in the sheet's own time zone; the script's zone can differ.
    const k = Utilities.formatDate(r[0], tz, 'yyyy-M') + '|' + String(r[1]).trim() + '|' +
      String(r[3]).trim() + '|' + String(r[4]).trim();
    if (!idx[k]) idx[k] = i + 5;
  });
  return { idx: idx, last: last };
}

function log_(ss, action, detail) {
  const sh = ensureTab_(ss, TAB_LOG, ['When', 'Action', 'Detail']);
  sh.appendRow([new Date(), action, detail]);
}

// A formula made only of numbers, + - ( ) and spaces, like "=-6000+1810+873".
const SIMPLE_SUM = /^=[\s()0-9.+\-]+$/;

function fmtAmt_(n) {
  return String(Math.round(Math.abs(n) * 100) / 100);
}

/** Adds n to a cell: appends to a simple-sum formula, otherwise writes the new value. */
function addTo_(cell, n) {
  const f = cell.getFormula();
  if (f) cell.setFormula(f + (n < 0 ? '-' : '+') + fmtAmt_(n));
  else cell.setValue((Number(cell.getValue()) || 0) + n);
}

/** Moves money from the December pot of a drawdown line into another month, per person. */
function reallocate_(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName('Budgets');
    const y = Number(req.y), m = Number(req.m), line = String(req.line), sec = String(req.section);
    if (m === 12) throw new Error('December is the pot itself; pick another month.');
    const bi = budgetIndex_(sh);
    // Check every row first, so a problem with one person changes nothing for either.
    const plan = [];
    (req.items || []).forEach(function (it) {
      const amt = Math.round(Number(it.amount) * 100) / 100;
      if (!amt) return;
      const per = String(it.person);
      const rm = bi.idx[y + '-' + m + '|' + line + '|' + sec + '|' + per];
      const rd = bi.idx[y + '-12|' + line + '|' + sec + '|' + per];
      if (!rm || !rd) throw new Error('No budget row found for ' + line + ' (' + per + ') in ' + (rm ? 'December' : 'that month') + ' ' + y + '.');
      [rm, rd].forEach(function (r) {
        const f = sh.getRange(r, 4).getFormula();
        if (f && !SIMPLE_SUM.test(f)) throw new Error('Row ' + r + ' holds a formula that is more than simple sums, so nothing was changed.');
      });
      plan.push({ per: per, amt: amt, rm: rm, rd: rd });
    });
    const changes = [];
    plan.forEach(function (p) {
      const cm = sh.getRange(p.rm, 4), cd = sh.getRange(p.rd, 4);
      const om = Number(cm.getValue()) || 0, od = Number(cd.getValue()) || 0;
      // Keep the running-sum style used in the sheet: "=-6000+1810+..." gets "+amount" (December)
      // or "-amount" (the month) added on the end, so the starting figure stays visible.
      p.om = om; p.od = od;
      addTo_(cm, -p.amt);
      addTo_(cd, p.amt);
      changes.push(p.per + ': ' + y + '-' + m + ' ' + om + ' -> ' + (om - p.amt) + ', Dec ' + od + ' -> ' + (od + p.amt));
      if (req.note) {
        const ch = sh.getRange(p.rm, 8), old = String(ch.getValue() || '').trim();
        if (old.indexOf(req.note) < 0) ch.setValue(old ? old + ', ' + req.note : req.note);
      }
    });
    if (!changes.length) throw new Error('Nothing to move.');
    // Read every changed cell back, so "done" is only reported when the sheet really changed.
    SpreadsheetApp.flush();
    const bad = [];
    plan.forEach(function (p) {
      const vm = Number(sh.getRange(p.rm, 4).getValue()) || 0, vd = Number(sh.getRange(p.rd, 4).getValue()) || 0;
      if (Math.abs(vm - (p.om - p.amt)) > 0.005) bad.push('row ' + p.rm);
      if (Math.abs(vd - (p.od + p.amt)) > 0.005) bad.push('row ' + p.rd);
    });
    if (bad.length) {
      log_(ss, 'Reallocate ' + line + ' NOT CONFIRMED', 'Expected changes missing in ' + bad.join(', ') + '. ' + changes.join(' | '));
      throw new Error('The sheet did not keep the change in ' + bad.join(' and ') + '. Is that cell open for editing in the sheet? Check the Change Log tab.');
    }
    log_(ss, 'Reallocate ' + line, changes.join(' | ') + (req.note ? ' | note: ' + req.note : ''));
    return changes;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Year-end close-out: moves what's left in December's line of a drawdown bucket into
 * December's Cash line (Savings), per person. The bucket line goes towards zero and Cash goes up.
 */
function sweep_(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName('Budgets');
    const y = Number(req.y), line = String(req.line), sec = String(req.section);
    const bi = budgetIndex_(sh);
    const plan = [];
    (req.items || []).forEach(function (it) {
      const amt = Math.round(Number(it.amount) * 100) / 100;
      if (!(amt > 0)) return;
      const per = String(it.person);
      const rd = bi.idx[y + '-12|' + line + '|' + sec + '|' + per];
      const rc = bi.idx[y + '-12|Cash|Savings|' + per];
      if (!rd || !rc) throw new Error('No December ' + (rd ? 'Cash' : line) + ' row found for ' + per + ' in ' + y + '.');
      [rd, rc].forEach(function (r) {
        const f = sh.getRange(r, 4).getFormula();
        if (f && !SIMPLE_SUM.test(f)) throw new Error('Row ' + r + ' holds a formula that is more than simple sums, so nothing was changed.');
      });
      plan.push({ per: per, amt: amt, rd: rd, rc: rc });
    });
    if (!plan.length) throw new Error('Nothing to move.');
    const changes = [];
    plan.forEach(function (p) {
      const cd = sh.getRange(p.rd, 4), cc = sh.getRange(p.rc, 4);
      p.od = Number(cd.getValue()) || 0; p.oc = Number(cc.getValue()) || 0;
      addTo_(cd, p.amt);
      addTo_(cc, p.amt);
      changes.push(p.per + ': Dec ' + line + ' ' + p.od + ' -> ' + (p.od + p.amt) + ', Dec Cash ' + p.oc + ' -> ' + (p.oc + p.amt));
    });
    SpreadsheetApp.flush();
    const bad = [];
    plan.forEach(function (p) {
      if (Math.abs((Number(sh.getRange(p.rd, 4).getValue()) || 0) - (p.od + p.amt)) > 0.005) bad.push('row ' + p.rd);
      if (Math.abs((Number(sh.getRange(p.rc, 4).getValue()) || 0) - (p.oc + p.amt)) > 0.005) bad.push('row ' + p.rc);
    });
    if (bad.length) {
      log_(ss, 'Close out ' + line + ' NOT CONFIRMED', 'Expected changes missing in ' + bad.join(', ') + '. ' + changes.join(' | '));
      throw new Error('The sheet did not keep the change in ' + bad.join(' and ') + '. Is that cell open for editing in the sheet? Check the Change Log tab.');
    }
    log_(ss, 'Close out ' + line + ' to Cash', changes.join(' | '));
    return changes;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Reconcile a month: the "Savings (Income - {Expenses + Investments})" Cash rows ---------- */

const SAVINGS_LABEL = 'Savings (Income - {Expenses + Investments})';

/**
 * For one calendar month and each person: income + expenses + every non-Cash savings row
 * (investments, travel), all as signed in the sheet, rounded to whole dollars.
 * With dryRun it only reports; otherwise it writes the Cash row (updating it if it exists).
 */
function reconcile_(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const tz = ss.getSpreadsheetTimeZone();
    const sh = ss.getSheetByName('Transactions');
    const y = Number(req.y), m = Number(req.m), ym = y + '-' + ('0' + m).slice(-2);
    const people = (req.persons || []).map(String);
    const last = sh.getLastRow();
    const v = sh.getRange(5, 1, Math.max(last - 4, 1), 25).getValues();
    const res = {};
    people.forEach(function (p) {
      res[p] = { person: p, income: 0, expenses: 0, investments: 0, travel: 0, other: 0, otherCash: 0, rows: [], existing: null };
    });
    let lastSavRow = 4;
    v.forEach(function (r, i) {
      const row = i + 5;
      const de = date_(r[3], tz), di = date_(r[12], tz), ds = date_(r[20], tz);
      if (ds) lastSavRow = row;
      if (de && de.slice(0, 7) === ym && res[String(r[8]).trim()]) res[String(r[8]).trim()].expenses += num_(r[6]) || 0;
      if (di && di.slice(0, 7) === ym && res[String(r[16]).trim()]) res[String(r[16]).trim()].income += num_(r[14]) || 0;
      if (ds && ds.slice(0, 7) === ym && res[String(r[24]).trim()]) {
        const o = res[String(r[24]).trim()], cat = String(r[23]).trim(), a = num_(r[22]);
        if (cat === 'Cash') {
          if (String(r[21]).trim().indexOf('Savings (') === 0) o.rows.push({ row: row, value: a });
          else o.otherCash += a || 0;
        } else if (cat === 'Investments') o.investments += a || 0;
        else if (cat === 'Travel') o.travel += a || 0;
        else o.other += a || 0;
      }
    });
    people.forEach(function (p) {
      const o = res[p];
      // Same test as the Yearly Tracker 'Check' row: income + expenses + savings rows - cash must come to zero.
      o.total = Math.round(o.income + o.expenses + o.investments + o.travel + o.other - o.otherCash);
      o.existing = o.rows.length ? o.rows[0].value : null;
      o.extraRows = Math.max(o.rows.length - 1, 0);
    });
    if (req.dryRun) return { month: ym, people: people.map(function (p) { return res[p]; }) };

    // Write: update the existing Cash row, or add one dated the 1st after the last savings row.
    const changes = [];
    let next = lastSavRow + 1;
    people.forEach(function (p) {
      const o = res[p];
      if (o.rows.length) {
        const c = sh.getRange(o.rows[0].row, 23);
        if (c.getFormula()) throw new Error('Row ' + o.rows[0].row + ' holds a formula, so it was left alone.');
        c.setValue(o.total);
        o.wrote = o.rows[0].row;
        changes.push(p + ': row ' + o.wrote + ' ' + (o.existing === null ? '(blank)' : o.existing) + ' -> ' + o.total);
      } else {
        const r = next++;
        sh.getRange(r, 21, 1, 5).setValues([[Utilities.parseDate(ym + '-01', tz, 'yyyy-MM-dd'), SAVINGS_LABEL, o.total, 'Cash', p]]);
        // FY and Month (S:T) are lookup formulas; copy them down if this row doesn't have them yet.
        if (!sh.getRange(r, 19).getFormula() && r > 5) sh.getRange(r - 1, 19, 1, 2).copyTo(sh.getRange(r, 19, 1, 2));
        if (r > 5) sh.getRange(r - 1, 21, 1, 5).copyTo(sh.getRange(r, 21, 1, 5), { formatOnly: true });
        o.wrote = r;
        changes.push(p + ': new row ' + r + ' -> ' + o.total);
      }
    });
    SpreadsheetApp.flush();
    const bad = people.filter(function (p) { return Math.abs((num_(sh.getRange(res[p].wrote, 23).getValue()) || 0) - res[p].total) > 0.005; });
    if (bad.length) {
      log_(ss, 'Reconcile ' + ym + ' NOT CONFIRMED', changes.join(' | '));
      throw new Error('The sheet did not keep the change for ' + bad.join(' and ') + '. Is that cell open for editing? Check the Change Log tab.');
    }
    log_(ss, 'Reconcile ' + ym, changes.join(' | '));
    return { month: ym, people: people.map(function (p) { return res[p]; }) };
  } finally {
    lock.releaseLock();
  }
}

function readDrafts_(ss) {
  const sh = ss.getSheetByName(TAB_DRAFT);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues()
    .filter(function (r) { return r[0] !== '' && r[3] !== ''; })
    .map(function (r) {
      return [Number(r[0]), String(r[1]), Number(r[2]), String(r[3]), String(r[4]), Number(r[5]) || 0, String(r[6] || ''),
        r[7] instanceof Date ? r[7].toISOString() : String(r[7] || '')];
    });
}

/** Replaces one person's draft for one year. Rows: [month, line, section, amount, note]. */
function saveDraft_(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ensureTab_(ss, TAB_DRAFT, ['Year', 'Persona', 'Month', 'Line', 'Section', 'Amount', 'Note', 'Saved']);
    const y = Number(req.y), per = String(req.person);
    const last = sh.getLastRow();
    if (last > 1) {
      const keep = sh.getRange(2, 1, last - 1, 8).getValues()
        .filter(function (r) { return !(Number(r[0]) === y && String(r[1]) === per); });
      sh.getRange(2, 1, last - 1, 8).clearContent();
      if (keep.length) sh.getRange(2, 1, keep.length, 8).setValues(keep);
    }
    const now = new Date();
    const rows = (req.rows || []).map(function (r) {
      return [y, per, Number(r[0]), String(r[1]), String(r[2]), Number(r[3]) || 0, String(r[4] || ''), now];
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
    return readDrafts_(ss);
  } finally {
    lock.releaseLock();
  }
}

/** Writes saved drafts into Budgets: updates matching rows, appends missing ones. Backs up first. */
function publish_(req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName('Budgets');
    const y = Number(req.y), people = (req.persons || []).map(String);
    const drafts = readDrafts_(ss).filter(function (r) { return r[0] === y && people.indexOf(r[1]) >= 0; });
    if (!drafts.length) throw new Error('No saved draft for ' + y + '.');

    // Backup, keeping only the most recent few.
    const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HHmm');
    const bak = sh.copyTo(ss).setName('Budgets backup ' + stamp);
    ss.setActiveSheet(bak); ss.moveActiveSheet(ss.getNumSheets());
    const olds = ss.getSheets().filter(function (x) { return x.getName().indexOf('Budgets backup ') === 0; })
      .sort(function (a, b) { return a.getName() < b.getName() ? 1 : -1; });
    olds.slice(BACKUPS_KEPT).forEach(function (x) { ss.deleteSheet(x); });

    const bi = budgetIndex_(sh);
    const n = Math.max(bi.last - 4, 0);
    const dCol = n ? sh.getRange(5, 4, n, 1) : null, hCol = n ? sh.getRange(5, 8, n, 1) : null;
    const dv = n ? dCol.getValues() : [], df = n ? dCol.getFormulas() : [], hv = n ? hCol.getValues() : [];
    let updated = 0, skipped = 0;
    const add = [];
    drafts.forEach(function (r) {
      const k = y + '-' + r[2] + '|' + r[3] + '|' + r[4] + '|' + r[1];
      const row = bi.idx[k];
      if (row) {
        const i = row - 5;
        if (df[i][0]) { skipped++; return; }
        dv[i][0] = r[5];
        if (r[6] && !String(hv[i][0] || '').trim()) hv[i][0] = r[6];
        updated++;
      } else {
        add.push(r);
      }
    });
    if (n) {
      dCol.setValues(dv.map(function (x, i) { return [df[i][0] || x[0]]; }));
      hCol.setValues(hv);
    }
    if (add.length) {
      // Same layout as existing years: one block per person, month by month.
      add.sort(function (a, b) {
        return people.indexOf(a[1]) - people.indexOf(b[1]) || a[2] - b[2];
      });
      const start = sh.getLastRow() + 1;
      const tz = ss.getSpreadsheetTimeZone();
      // Midnight on the 1st in the sheet's time zone, so the trackers' date ranges pick the rows up.
      const rows = add.map(function (r) {
        return [Utilities.parseDate(y + '-' + ('0' + r[2]).slice(-2) + '-01', tz, 'yyyy-MM-dd'), r[3], r[5], r[4], r[1], '', r[6]];
      });
      sh.getRange(start, 2, rows.length, 7).setValues(rows);
      if (start > 5) sh.getRange(start - 1, 2, 1, 7).copyTo(sh.getRange(start, 2, rows.length, 7), { formatOnly: true });
    }
    log_(ss, 'Publish ' + y, people.join(' + ') + ': ' + updated + ' updated, ' + add.length + ' added' +
      (skipped ? ', ' + skipped + ' formula cells left alone' : '') + '. Backup: ' + bak.getName());
    return { updated: updated, added: add.length, skipped: skipped, backup: bak.getName() };
  } finally {
    lock.releaseLock();
  }
}

/* ================= Version 2: fixes, bills, subscriptions, scenarios, emails ================= */

const TAB_SETTINGS = 'App Settings';
const TAB_NAMEFIX = 'Merchant Fixes';
const TAB_SUBS = 'Subscriptions';
const TAB_BILLS = 'Bills';
const TAB_SCEN = 'Scenarios';
const TAB_IMPORT = 'Import Log';
const TAB_REVIEW = 'Review';
const TAB_MAP = 'Map';
const APP_URL = 'https://ranjitheiv.github.io/monthly-budget/';
const EVERYDAY = ['Food', 'Dining/Drinks', 'Groceries', 'Shopping', 'Transportation', 'Entertainment', 'Petrol'];
// Yearly pots, and rent: never called out in the emails.
const QUIET = ['Baby', 'Home Improv.', 'Rent/Board'];

/** Everything version 2 of the app needs on top of the original data. */
function extras_(ss, tz, firstDate) {
  const props = PropertiesService.getScriptProperties().getProperties();
  const sent = {};
  Object.keys(props).forEach(function (k) { if (k.indexOf('SENT_') === 0) sent[k.slice(5)] = props[k]; });
  return {
    v: 2,
    first: firstDate || '',
    mfix: rows_(ss, TAB_NAMEFIX, 5).map(function (r) { return [date_(r[0], tz), String(r[1]), String(r[2]), Number(r[3]), String(r[4])]; }),
    subs: rows_(ss, TAB_SUBS, 6).map(function (r) { return [String(r[0]), String(r[1]), String(r[2]), day_(r[3], tz), Number(r[4]) || 0, day_(r[5], tz)]; }),
    bills: rows_(ss, TAB_BILLS, 7).map(function (r) { return [String(r[0]), day_(r[1], tz), String(r[2]), Number(r[3]) || 0, String(r[4]), String(r[5]), String(r[6])]; }),
    scen: rows_(ss, TAB_SCEN, 4).map(function (r) { return [Number(r[0]), String(r[1]), String(r[2]), day_(r[3], tz)]; }),
    everyday: everyday_(ss),
    imports: importState_(ss, tz),
    emails: { on: props.EMAILS_ON === '1', sent: sent },
    changes: readChanges_(ss)
  };
}

function rows_(ss, name, width) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues().filter(function (r) { return r[0] !== '' || r[1] !== ''; });
}

/** Like date_, but also accepts text such as 2026-11-29. */
function day_(v, tz) {
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v)) return v.slice(0, 10);
  return date_(v, tz);
}

function today_(tz) { return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'); }
function dayNo_(s) { return Math.round(Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10)) / 86400000); }
function cents_(n) { return Math.round(n * 100) / 100; }

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- App Settings tab: one setting per row, name in A, value in B ---------- */

function settings_(ss) {
  const o = {};
  rows_(ss, TAB_SETTINGS, 2).forEach(function (r) { o[String(r[0]).trim().toLowerCase()] = String(r[1]).trim(); });
  return o;
}

function putSetting_(ss, name, value) {
  const sh = ensureTab_(ss, TAB_SETTINGS, ['Setting', 'Value', 'What it does']);
  const last = sh.getLastRow();
  if (last > 1) {
    const v = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < v.length; i++) {
      if (String(v[i][0]).trim().toLowerCase() === name.toLowerCase()) { sh.getRange(i + 2, 2).setValue(value); return; }
    }
  }
  sh.appendRow([name, value, '']);
}

function everyday_(ss) {
  const s = settings_(ss)['everyday categories'];
  return s ? s.split(',').map(function (x) { return x.trim(); }).filter(Boolean) : EVERYDAY.slice();
}

function saveEveryday_(req) {
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive();
    const list = (req.list || []).map(String).filter(function (x) { return x.indexOf(',') < 0; });
    if (!list.length) throw new Error('Pick at least one category.');
    putSetting_(ss, 'Everyday categories', list.join(', '));
    return list;
  });
}

/* ---------- Small tabs the app owns: subscriptions, bills, scenarios ---------- */

/** Replaces the row whose first `keys` columns match, or adds one. */
function upsert_(sh, keys, row) {
  const last = sh.getLastRow();
  if (last > 1) {
    const v = sh.getRange(2, 1, last - 1, keys).getValues();
    for (let i = 0; i < v.length; i++) {
      if (v[i].every(function (x, k) { return String(x) === String(row[k]); })) {
        sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
        return;
      }
    }
  }
  sh.getRange(last + 1, 1, 1, row.length).setValues([row]);
}

function saveSub_(req) {
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
    const ok = ['Keep', 'Renegotiate', 'Cancel', 'Not a subscription'];
    if (ok.indexOf(req.decision) < 0 || !req.merchant) throw new Error('Pick a decision first.');
    const sh = ensureTab_(ss, TAB_SUBS, ['Merchant', 'Category', 'Decision', 'Remind on', 'Monthly amount then', 'Decided on']);
    upsert_(sh, 2, [String(req.merchant), String(req.cat || ''), req.decision, String(req.remind || ''), cents_(Number(req.amount) || 0), today_(tz)]);
    return extras_(ss, tz).subs;
  });
}

function saveBill_(req) {
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
    const sh = ensureTab_(ss, TAB_BILLS, ['Id', 'Date', 'Name', 'Amount', 'Category', 'Who', 'Repeats']);
    if (req.remove) {
      const v = rows_(ss, TAB_BILLS, 1);
      for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === String(req.remove)) sh.deleteRow(i + 2);
    } else {
      const amount = cents_(Number(req.amount) || 0);
      if (!req.name || (req.repeats !== 'Ignore' && (!(amount > 0) || !/^\d{4}-\d{2}-\d{2}$/.test(req.date)))) throw new Error('A bill needs a name, an amount and a date.');
      upsert_(sh, 1, [String(req.id || 'b' + Utilities.getUuid().slice(0, 8)), String(req.date || ''), String(req.name), amount, String(req.cat || 'Other'), String(req.who || 'Both'), String(req.repeats || 'Once')]);
    }
    SpreadsheetApp.flush();
    return extras_(ss, tz).bills;
  });
}

function saveScenario_(req) {
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
    const sh = ensureTab_(ss, TAB_SCEN, ['Year', 'Name', 'Changes', 'Saved']);
    if (!req.name) throw new Error('Give the scenario a name.');
    const json = JSON.stringify(req.changes || []);
    if (json.length > 40000) throw new Error('That scenario has too many changes to save.');
    if (req.remove) {
      const v = rows_(ss, TAB_SCEN, 2);
      for (let i = v.length - 1; i >= 0; i--) if (Number(v[i][0]) === Number(req.y) && String(v[i][1]) === String(req.name)) sh.deleteRow(i + 2);
    } else upsert_(sh, 2, [Number(req.y), String(req.name), json, today_(tz)]);
    return extras_(ss, tz).scen;
  });
}

/** Raises one month's budget line, per person. Used by "Adjust December" on the bills screen. */
function raiseBudget_(req) {
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Budgets'), bi = budgetIndex_(sh);
    const plan = [];
    (req.items || []).forEach(function (it) {
      const amt = cents_(Number(it.amount) || 0);
      if (!(amt > 0)) return;
      const row = bi.idx[Number(req.y) + '-' + Number(req.m) + '|' + req.line + '|Expenses|' + it.person];
      if (!row) throw new Error('No budget row found for ' + req.line + ' (' + it.person + ') that month.');
      const c = sh.getRange(row, 4), f = c.getFormula();
      if (f && !SIMPLE_SUM.test(f)) throw new Error('Row ' + row + ' holds a formula that is more than simple sums, so nothing was changed.');
      plan.push({ c: c, amt: amt, old: Number(c.getValue()) || 0, per: it.person, row: row });
    });
    if (!plan.length) throw new Error('Nothing to add.');
    plan.forEach(function (p) { addTo_(p.c, -p.amt); });
    SpreadsheetApp.flush();
    const text = plan.map(function (p) { return p.per + ': ' + p.old + ' -> ' + cents_(p.old - p.amt); }).join(' | ');
    if (plan.some(function (p) { return Math.abs((Number(p.c.getValue()) || 0) - (p.old - p.amt)) > 0.005; })) {
      log_(ss, 'Raise budget NOT CONFIRMED', req.line + ' ' + req.y + '-' + req.m + ' ' + text);
      throw new Error('The sheet did not keep the change. Check the Change Log tab.');
    }
    log_(ss, 'Raise budget ' + req.line + ' ' + req.y + '-' + req.m, text);
    return text;
  });
}

/* ---------- Fix a transaction ----------
 * Expenses block of Transactions: B FY, C Month and H Category are formulas; D Date, E Card,
 * F Description, G Amount and I Persona are typed. H looks the description up in Map.
 *   "just this one"  -> category is typed over H on that row; the name goes to Merchant Fixes
 *   "every payment"  -> category changes in Map (and on rows typed over); the name in Merchant
 * Rows are found by their contents, never by a remembered row number, because imports re-sort them.
 */

function txRows_(sh, tz) {
  const last = sh.getLastRow();
  if (last < 5) return [];
  const rg = sh.getRange(5, 2, last - 4, 8), v = rg.getValues(), f = rg.getFormulasR1C1();
  const out = [];
  v.forEach(function (r, i) {
    const d = date_(r[2], tz), a = num_(r[5]);
    if (!d || a === null || r[4] === '') return;
    out.push({ row: i + 5, date: d, card: String(r[3]).trim(), desc: String(r[4]).trim(), amt: a, cat: String(r[6]).trim(), per: String(r[7]).trim(), hf: f[i][6], gf: f[i][5] });
  });
  return out;
}

/** Finds the exact rows of one purchase. Throws if any part is missing. */
function findTx_(all, tx) {
  const used = {};
  return tx.rows.map(function (w) {
    const hit = all.filter(function (r) {
      return !used[r.row] && r.date === tx.date && r.card === tx.card && r.desc === tx.desc && r.per === w.per && Math.abs(-r.amt - w.amt) < 0.006 && (!tx.cat || r.cat === tx.cat);
    })[0];
    if (!hit) throw new Error('That transaction has changed in the sheet since the app loaded. Refresh and try again.');
    used[hit.row] = 1;
    return hit;
  });
}

function mapRow_(ss, desc) {
  const sh = ss.getSheetByName(TAB_MAP), last = sh.getLastRow(), want = desc.toLowerCase();
  const v = last < 5 ? [] : sh.getRange(5, 2, last - 4, 2).getValues();
  let end = 4;
  for (let i = 0; i < v.length; i++) {
    if (v[i][0] === '') continue;
    end = i + 5;
    if (String(v[i][0]).trim().toLowerCase() === want) return { sh: sh, row: i + 5, cat: String(v[i][1]).trim(), end: end };
  }
  return { sh: sh, row: 0, cat: '', end: end };
}

/** Changes who a purchase belongs to. rows = its current rows; to = 'Both' or a name. */
function setWho_(sh, tz, rows, to, persons, amounts) {
  const total = cents_(rows.reduce(function (s, r) { return s + r.amt; }, 0));
  if (to !== 'Both') {
    sh.getRange(rows[0].row, 7).setValue(total);
    sh.getRange(rows[0].row, 9).setValue(to);
    // Close the gap: the last row of the block moves into the spare one, because imports expect no blanks.
    rows.slice(1).sort(function (a, b) { return b.row - a.row; }).forEach(function (r) {
      const all = txRows_(sh, tz), last = all[all.length - 1].row;
      if (last !== r.row) sh.getRange(last, 2, 1, 8).copyTo(sh.getRange(r.row, 2, 1, 8));
      clearTx_(sh, last);
    });
    return;
  }
  if (rows.length > 1) return;
  // Odd cent goes to the first person, as the import does.
  const half = Math.round(Math.abs(total) * 100), sgn = total < 0 ? -1 : 1;
  const a = amounts ? amounts[0] : sgn * Math.ceil(half / 2) / 100, b = amounts ? amounts[1] : cents_(total - a);
  const all = txRows_(sh, tz), next = all[all.length - 1].row + 1, src = rows[0];
  if (next > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
  sh.getRange(src.row, 2, 1, 8).copyTo(sh.getRange(next, 2, 1, 8));
  sh.getRange(src.row, 7).setValue(a); sh.getRange(src.row, 9).setValue(persons[0]);
  sh.getRange(next, 7).setValue(b); sh.getRange(next, 9).setValue(persons[1]);
}

/** Empties the typed cells of a row and gives it back its category formula. */
function clearTx_(sh, row) {
  sh.getRange(row, 4, 1, 4).clearContent();
  sh.getRange(row, 9).clearContent();
  if (!sh.getRange(row, 8).getFormulaR1C1()) {
    const n = row < sh.getMaxRows() ? sh.getRange(row + 1, 8).getFormulaR1C1() : '';
    if (n) sh.getRange(row, 8).setFormulaR1C1(n); else sh.getRange(row, 8).clearContent();
  }
}

function setCell_(cell, o) { if (o.f) cell.setFormulaR1C1(o.f); else cell.setValue(o.v); }

function fixTx_(req) {
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), sh = ss.getSheetByName('Transactions');
    const tx = req.tx, every = req.scope === 'all', persons = (req.persons || []).map(String), steps = [], said = [];
    if (!tx || !tx.rows || !tx.rows.length) throw new Error('No transaction given.');
    let all = txRows_(sh, tz);
    const name = req.name ? String(req.name).trim() : '', cat = req.cat ? String(req.cat).trim() : '', who = req.who ? String(req.who) : '';
    // An archived payment can still be renamed for every match, but nothing else.
    const mine = (cat || who || (name && !every)) ? findTx_(all, tx) : [];
    if (who && who !== 'Both' && persons.indexOf(who) < 0) throw new Error('Unknown person.');
    if (who && mine.some(function (r) { return r.gf; })) throw new Error('The amount on that row is a formula, so it was left alone.');
    if (cat && categoryOrder_(ss, readBudgets_(ss, tz)).indexOf(cat) < 0) throw new Error('Unknown category.');

    try {
    if (cat) {
      if (every) {
        const m = mapRow_(ss, tx.desc), same = all.filter(function (r) { return r.desc.toLowerCase() === tx.desc.toLowerCase(); });
        const typed = same.filter(function (r) { return !r.hf && r.cat !== cat; });
        const step = { t: 'map', desc: tx.desc, was: m.row ? m.cat : null, now: cat, typed: typed.map(function (r) { return [r.date, r.amt, r.per, r.cat]; }) };
        if (JSON.stringify(step).length > 40000) throw new Error('Too many payments to change in one go. Change the category in the Map tab instead.');
        if (m.row) m.sh.getRange(m.row, 3).setValue(cat);
        else m.sh.getRange(m.end + 1, 2, 1, 2).setValues([[text_(tx.desc), cat]]);
        typed.forEach(function (r) { sh.getRange(r.row, 8).setValue(cat); });
        steps.push(step);
        said.push(tx.desc + ' category ' + tx.cat + ' -> ' + cat + ' on ' + same.length + ' rows and in Map');
      } else {
        steps.push({ t: 'cat', date: tx.date, card: tx.card, desc: tx.desc, now: cat, rows: mine.map(function (r) { return { per: r.per, amt: -r.amt, f: r.hf, v: r.cat }; }) });
        mine.forEach(function (r) { sh.getRange(r.row, 8).setValue(cat); });
        said.push(tx.date + ' ' + tx.desc + ' category ' + tx.cat + ' -> ' + cat);
      }
    }
    if (name) {
      if (every) {
        const ms = ensureTab_(ss, TAB_MERCHANT, ['Description', 'Merchant', 'Source']), mv = rows_(ss, TAB_MERCHANT, 3);
        let at = -1;
        mv.forEach(function (r, i) { if (at < 0 && String(r[0]).trim() === tx.desc) at = i; });
        steps.push({ t: 'mer', desc: tx.desc, was: at < 0 ? null : [String(mv[at][1]), String(mv[at][2])], now: name });
        putMerchant_(ms, tx.desc, name, 'manual');
      } else {
        const total = cents_(mine.reduce(function (s, r) { return s - r.amt; }, 0));
        const nf = ensureTab_(ss, TAB_NAMEFIX, ['Date', 'Card', 'Description', 'Amount', 'Merchant']);
        const was = rows_(ss, TAB_NAMEFIX, 5).filter(function (r) { return sameFix_(r, tx, total, tz); })[0];
        steps.push({ t: 'name', date: tx.date, card: tx.card, desc: tx.desc, total: total, was: was ? String(was[4]) : null, now: name });
        putNameFix_(nf, tx, total, name, tz);
      }
      said.push(tx.desc + ' shown as ' + name + (every ? '' : ' (' + tx.date + ' only)'));
    }
    if (who) {
      const now = mine.length > 1 ? 'Both' : mine[0].per;
      if (who !== now) {
        steps.push({ t: 'who', date: tx.date, card: tx.card, desc: tx.desc, was: now, now: who, amts: mine.map(function (r) { return r.amt; }), pers: mine.map(function (r) { return r.per; }) });
        setWho_(sh, tz, mine, who, persons);
        said.push(tx.date + ' ' + tx.desc + ' from ' + now + ' to ' + who);
      }
    }
    } catch (err) {
      // Nothing recorded yet means nothing was written; otherwise leave a trail.
      if (steps.length) log_(ss, 'Fix transaction STOPPED PARTWAY', tx.date + ' ' + tx.desc + ' | ' + String(err) + ' | ' + JSON.stringify(steps).slice(0, 5000));
      throw err;
    }
    if (!steps.length) throw new Error('Nothing was changed.');
    (req.flagMoves || []).forEach(function (f) {
      if (moveFlag_(ss, f.y, f.m, [f.cat, f.mer], [f.toCat, f.toMer])) steps.push({ t: 'flag', y: f.y, m: f.m, was: [f.cat, f.mer], now: [f.toCat, f.toMer] });
    });

    // Read back before saying it worked.
    SpreadsheetApp.flush();
    all = txRows_(sh, tz);
    const bad = [];
    if (cat && every && all.some(function (r) { return r.desc.toLowerCase() === tx.desc.toLowerCase() && r.cat !== cat; })) bad.push('category');
    if (cat || who) {
      const got = all.filter(function (r) { return r.date === tx.date && r.card === tx.card && r.desc === tx.desc && (!cat || r.cat === cat); });
      const want = tx.rows.reduce(function (s, r) { return s + r.amt; }, 0), pers = who === 'Both' ? persons : who ? [who] : tx.rows.map(function (r) { return r.per; });
      if (!pers.every(function (p) { return got.some(function (r) { return r.per === p; }); })) bad.push('person');
      if (-got.reduce(function (s, r) { return s + r.amt; }, 0) < want - 0.02 && want > 0) bad.push('amount');
    }
    const id = 'f' + Utilities.getUuid().slice(0, 8);
    const lg = ensureTab_(ss, TAB_LOG, ['When', 'Action', 'Detail']);
    lg.appendRow([new Date(), 'Fix transaction' + (bad.length ? ' NOT CONFIRMED' : ''), said.join(' | '), id, JSON.stringify(steps), '']);
    if (bad.length) throw new Error('The sheet did not keep the new ' + bad.join(' and ') + '. Check the Change Log tab.');
    return { id: id, said: said };
  });
}

/** Text that starts with = + - or ' would be read as a formula; an apostrophe keeps it as text. */
function text_(s) { return /^[=+\-']/.test(s) ? "'" + s : s; }

function putMerchant_(ms, desc, name, source) {
  const last = ms.getLastRow(), v = last > 1 ? ms.getRange(2, 1, last - 1, 1).getValues() : [];
  let hit = 0;
  v.forEach(function (r, i) { if (String(r[0]).trim() === desc) { ms.getRange(i + 2, 2, 1, 2).setValues([[text_(name), source]]); hit++; } });
  if (!hit) ms.getRange(last + 1, 1, 1, 3).setValues([[text_(desc), text_(name), source]]);
}

function sameFix_(r, tx, total, tz) {
  return day_(r[0], tz) === tx.date && String(r[1]) === tx.card && String(r[2]) === tx.desc && Math.abs(Number(r[3]) - total) < 0.02;
}

function putNameFix_(nf, tx, total, name, tz) {
  const last = nf.getLastRow(), v = last > 1 ? nf.getRange(2, 1, last - 1, 5).getValues() : [];
  for (let i = v.length - 1; i >= 0; i--) {
    if (!sameFix_(v[i], tx, total, tz)) continue;
    if (name === null) nf.deleteRow(i + 2); else nf.getRange(i + 2, 5).setValue(text_(name));
    return;
  }
  if (name !== null) nf.getRange(last + 1, 1, 1, 5).setValues([[Utilities.parseDate(tx.date, tz, 'yyyy-MM-dd'), tx.card, text_(tx.desc), total, text_(name)]]);
}

function moveFlag_(ss, y, m, from, to) {
  const sh = ss.getSheetByName(TAB_FLAGS);
  if (!sh || sh.getLastRow() < 2) return false;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  for (let i = 0; i < v.length; i++) {
    if (Number(v[i][0]) === Number(y) && Number(v[i][1]) === Number(m) && String(v[i][2]) === from[0] && String(v[i][3]) === from[1]) {
      sh.getRange(i + 2, 3, 1, 2).setValues([[to[0], text_(to[1])]]);
      return true;
    }
  }
  return false;
}

/** The last fixes, newest first: [id, when, detail, undone]. */
function readChanges_(ss) {
  return rows_(ss, TAB_LOG, 6).filter(function (r) { return r[3] && r[4] && String(r[1]) === 'Fix transaction'; }).slice(-15).reverse()
    .map(function (r) { return [String(r[3]), r[0] instanceof Date ? r[0].toISOString() : String(r[0]), String(r[2]), r[5] ? 1 : 0]; });
}

/** Reverses one fix. Only works while the sheet still shows what the fix wrote. */
function undoFix_(req) {
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), sh = ss.getSheetByName('Transactions');
    const lg = ss.getSheetByName(TAB_LOG), v = lg ? lg.getRange(1, 1, lg.getLastRow(), 6).getValues() : [];
    let at = -1;
    v.forEach(function (r, i) { if (String(r[3]) === String(req.id) && r[4]) at = i; });
    if (at < 0) throw new Error('That change was not found in the Change Log.');
    if (v[at][5]) throw new Error('That change has already been undone.');
    const steps = JSON.parse(v[at][4]).reverse(), later = 'Something has changed since, so nothing was undone. Fix it again instead.';
    const find = function (s, rows, cat) { try { return findTx_(txRows_(sh, tz), { date: s.date, card: s.card, desc: s.desc, cat: cat, rows: rows }); } catch (e) { throw new Error(later); } };

    // Check every step first.
    const catStep = steps.filter(function (s) { return s.t === 'cat'; })[0], whoStep = steps.filter(function (s) { return s.t === 'who'; })[0];
    const total = function (s) { return s.amts.reduce(function (a, b) { return a + b; }, 0); };
    let whoRows = null;
    if (whoStep) {
      const s = whoStep, hits = txRows_(sh, tz).filter(function (r) { return r.date === s.date && r.card === s.card && r.desc === s.desc; });
      if (s.now !== 'Both') whoRows = hits.filter(function (r) { return r.per === s.now && Math.abs(r.amt - total(s)) < 0.006; }).slice(0, 1);
      else {
        for (let i = 0; i < hits.length && !whoRows; i++) for (let j = 0; j < hits.length && !whoRows; j++) {
          if (hits[i].per !== hits[j].per && hits[i].per === s.pers[0] && Math.abs(hits[i].amt + hits[j].amt - total(s)) < 0.006) whoRows = [hits[i], hits[j]];
        }
      }
      if (!whoRows || !whoRows.length) throw new Error(later);
    } else if (catStep) find(catStep, catStep.rows, catStep.now);
    steps.forEach(function (s) {
      if (s.t === 'map' && mapRow_(ss, s.desc).cat !== s.now) throw new Error(later);
      if (s.t === 'mer' && !rows_(ss, TAB_MERCHANT, 2).some(function (r) { return String(r[0]).trim() === s.desc && String(r[1]) === s.now; })) throw new Error(later);
    });

    steps.forEach(function (s) {
      if (s.t === 'flag') moveFlag_(ss, s.y, s.m, s.now, s.was);
      if (s.t === 'who') {
        if (s.was === 'Both') setWho_(sh, tz, whoRows, 'Both', s.pers, s.amts);
        else setWho_(sh, tz, whoRows, s.was, []);
        SpreadsheetApp.flush();
      }
      if (s.t === 'name') putNameFix_(ensureTab_(ss, TAB_NAMEFIX, ['Date', 'Card', 'Description', 'Amount', 'Merchant']), s, s.total, s.was, tz);
      if (s.t === 'mer') putMerchant_(ss.getSheetByName(TAB_MERCHANT), s.desc, s.was ? s.was[0] : merchantName_(s.desc), s.was ? s.was[1] : 'auto');
      if (s.t === 'cat') {
        find(s, s.rows, s.now).forEach(function (r, i) { setCell_(sh.getRange(r.row, 8), s.rows[i]); });
      }
      if (s.t === 'map') {
        const m = mapRow_(ss, s.desc);
        if (s.was === null) m.sh.getRange(m.row, 2, 1, 2).clearContent(); else m.sh.getRange(m.row, 3).setValue(s.was);
        const left = txRows_(sh, tz).filter(function (r) { return !r.hf && r.desc.toLowerCase() === s.desc.toLowerCase(); });
        s.typed.forEach(function (w) {
          const k = left.findIndex(function (r) { return r.date === w[0] && r.per === w[2] && Math.abs(r.amt - w[1]) < 0.006; });
          if (k >= 0) sh.getRange(left.splice(k, 1)[0].row, 8).setValue(w[3]);
        });
      }
    });
    lg.getRange(at + 1, 6).setValue(new Date());
    SpreadsheetApp.flush();
    log_(ss, 'Undo fix', String(v[at][2]));
    return readChanges_(ss);
  });
}

/* ---------- Emails ----------
 * Run turnOnEmails once from this editor. It asks for permission, sets up a daily 7 am check
 * and sends one test to you. Who gets what is in the App Settings tab, never in this code.
 */

function turnOnEmails() {
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), s = settings_(ss);
  const me = Session.getEffectiveUser().getEmail();
  if (!s['import reminder to']) putSetting_(ss, 'Import reminder to', me);
  if (!s['summary emails to']) putSetting_(ss, 'Summary emails to', me);
  if (!s['remind after days without an import']) putSetting_(ss, 'Remind after days without an import', 10);
  removeTriggers_();
  ScriptApp.newTrigger('dailyEmails').timeBased().everyDays(1).atHour(7).inTimezone(tz).create();
  PropertiesService.getScriptProperties().setProperty('EMAILS_ON', '1');
  const now = settings_(ss);
  send_(now['import reminder to'], 'Monthly Budget emails are on', page_('Emails are on.', 'This is a test, sent only to you.',
    section_('What gets sent', line_('Halfway through the month', '') + line_('One week to go', '') + line_('When you reconcile a month', '')) +
    note_('Summaries go to ' + now['summary emails to'].split(',').map(function (x) { return esc_(x.trim()); }).join(' and ') + '. If nothing has been imported for more than ' + esc_(now['remind after days without an import']) + ' days, only you get a reminder instead. You can change all of this in the App Settings tab.'),
    'Open Monthly Budget', 'To stop them, run turnOffEmails in the Apps Script editor.'));
  Logger.log('Done. A test email is on its way to ' + now['import reminder to'] + '. Next step: Deploy > Manage deployments > pencil > New version > Deploy.');
}

function turnOffEmails() {
  removeTriggers_();
  PropertiesService.getScriptProperties().deleteProperty('EMAILS_ON');
  Logger.log('Emails are off.');
}

function removeTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyEmails') ScriptApp.deleteTrigger(t); });
}

function importState_(ss, tz) {
  let last = '';
  rows_(ss, TAB_IMPORT, 1).forEach(function (r) { const d = day_(r[0], tz); if (d > last) last = d; });
  const rv = rows_(ss, TAB_REVIEW, 9).filter(function (r) { return r[2] !== '' && String(r[5]) !== 'Ignore'; });
  return { last: last, waiting: rv.length };
}

/** Runs each morning. Sends at most one email a day, and each summary once. */
function dailyEmails() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('EMAILS_ON') !== '1') return;
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), today = today_(tz), s = settings_(ss);
  const imp = importState_(ss, tz), limit = Number(s['remind after days without an import']) || 10;
  const gap = imp.last ? dayNo_(today) - dayNo_(imp.last) : 0;
  if (gap > limit) {
    // Once when it goes past the limit, then weekly until something is imported.
    const prev = props.getProperty('REMINDED') || '';
    if (prev && prev > imp.last && dayNo_(today) - dayNo_(prev) < 7) return;
    send_(s['import reminder to'], 'Nothing imported for ' + gap + ' days', reminderPage_(imp, gap, today));
    props.setProperty('REMINDED', today);
    return;
  }
  const y = +today.slice(0, 4), m = +today.slice(5, 7), d = +today.slice(8, 10), dim = new Date(y, m, 0).getDate();
  if (d > dim - 2) return; // too late in the month for a summary to help
  const kind = d >= dim - 6 ? 'week' : d >= Math.floor(dim / 2) + 1 ? 'half' : '';
  if (!kind) return;
  const f = facts_(ss, tz, y, m, today);
  if (!f.b) return; // no budget published for this month yet, so nothing can be over
  sendOnce_(props, kind + '_' + today.slice(0, 7), function () {
    const e = progressEmail_(f, kind);
    send_(s['summary emails to'], e.subject, e.html);
  });
}

function sendOnce_(props, key, fn) {
  return withLock_(function () {
    if (props.getProperty('SENT_' + key)) return false;
    fn();
    props.setProperty('SENT_' + key, new Date().toISOString());
    return true;
  });
}

/** Called after a month is reconciled in the app. Never lets an email problem undo the reconcile. */
function closingEmail_(y, m) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('EMAILS_ON') !== '1') return 'off';
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), today = today_(tz);
  const prev = (+today.slice(0, 4)) * 12 + (+today.slice(5, 7)) - 2; // last finished month
  if (y * 12 + m - 1 !== prev) return 'not the last month';
  try {
    const sent = sendOnce_(props, 'closed_' + y + '-' + ('0' + m).slice(-2), function () {
      const e = closedEmail_(facts_(ss, tz, y, m, today), ss);
      send_(settings_(ss)['summary emails to'], e.subject, e.html);
    });
    return sent ? 'sent' : 'already sent';
  } catch (err) {
    log_(ss, 'Closing email FAILED', String(err));
    return 'failed';
  }
}

function sendClosing_(req) {
  const r = closingEmail_(Number(req.y), Number(req.m));
  if (r === 'off') throw new Error('Emails are not turned on yet.');
  if (r === 'failed') throw new Error('The email could not be sent. Check the Change Log tab.');
  return r;
}

function send_(to, subject, html) {
  if (!to) throw new Error('No email address in the App Settings tab.');
  MailApp.sendEmail({ to: to.split(/[,;]/).map(function (x) { return x.trim(); }).filter(Boolean).join(','), subject: subject, htmlBody: html,
    body: html.replace(/<style[\s\S]*?<\/style>/g, '').replace(/<\/(tr|p|h1|h2|div)>/g, '\n').replace(/<[^>]+>/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&nbsp;/g, ' ').replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim() + '\n' + APP_URL, name: 'Monthly Budget' });
}

/** One month's numbers, counted the same way as the app: expenses only, up to today. */
function facts_(ss, tz, y, m, today) {
  const ym = y + '-' + ('0' + m).slice(-2), t = readTransactions_(ss, tz), names = {}, fixes = rows_(ss, TAB_NAMEFIX, 5);
  rows_(ss, TAB_MERCHANT, 2).forEach(function (r) { names[String(r[0]).trim()] = String(r[1]).trim(); });
  const cats = {}, get = function (n) { return cats[n] || (cats[n] = { n: n, a: 0, b: 0, mer: {}, buys: {} }); };
  t.ex.forEach(function (r) {
    if (r[0].slice(0, 7) !== ym || r[0] > today || ['Travel', 'Investments', 'Cash'].indexOf(r[4]) >= 0) return;
    const c = get(r[4]);
    let mer = names[r[2]] || merchantName_(r[2]);
    fixes.forEach(function (x) { if (day_(x[0], tz) === r[0] && String(x[1]) === r[1] && String(x[2]) === r[2] && (Math.abs(Number(x[3]) - r[3]) < 0.02 || Math.abs(Number(x[3]) - 2 * r[3]) < 0.03)) mer = String(x[4]); });
    c.a += r[3];
    c.mer[mer] = (c.mer[mer] || 0) + r[3];
    const k = r[0] + r[2]; c.buys[k] = (c.buys[k] || 0) + r[3];
  });
  let cashB = 0;
  readBudgets_(ss, tz).forEach(function (r) {
    if (r[0].slice(0, 7) !== ym) return;
    if (r[3] === 'Expenses') get(r[1]).b += -r[2];
    if (r[3] === 'Savings' && r[1] === 'Cash') cashB += r[2];
  });
  const cash = {};
  t.sav.forEach(function (r) { if (r[0].slice(0, 7) === ym && r[3] === 'Cash') cash[r[4]] = (cash[r[4]] || 0) + r[2]; });
  const flags = readFlags_(ss).filter(function (f) { return f[0] === y && f[1] === m; });
  const list = Object.keys(cats).map(function (n) { return cats[n]; });
  return { y: y, m: m, ym: ym, day: +today.slice(8, 10), dim: new Date(y, m, 0).getDate(), cats: list, flags: flags, cash: cash, cashB: cashB, every: everyday_(ss),
    a: list.reduce(function (s, c) { return s + c.a; }, 0), b: list.reduce(function (s, c) { return s + c.b; }, 0) };
}

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
function money_(n) { const r = Math.round(Math.abs(n)); return (n < 0 && r ? '\u2212' : '') + '$' + String(r).replace(/\B(?=(\d{3})+$)/g, ','); }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function andList_(a) { return a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1]; }
function is_(a) { return a.length > 1 ? ' are' : ' is'; }

/** Why a category went over: your own notes if there are any, otherwise the two biggest merchants. */
function why_(f, c) {
  const n = f.flags.filter(function (x) { return x[2] === c.n && x[5]; }).map(function (x) { return x[5]; });
  if (n.length) return n.filter(function (x, i) { return n.indexOf(x) === i; }).slice(0, 4).join(', ');
  return Object.keys(c.mer).sort(function (a, b) { return c.mer[b] - c.mer[a]; }).slice(0, 2).map(function (k) { return k + ' ' + money_(c.mer[k]); }).join(', ');
}

function progressEmail_(f, kind) {
  const left = f.dim - f.day + 1, done = Math.max(1, f.day - 1), month = MONTH_NAMES[f.m - 1];
  const over = f.cats.filter(function (c) { return QUIET.indexOf(c.n) < 0 && c.a - c.b >= 20 && c.a > c.b * 1.05; }).sort(function (a, b) { return (b.a - b.b) - (a.a - a.b); });
  const fast = f.cats.filter(function (c) { return f.every.indexOf(c.n) >= 0 && over.indexOf(c) < 0; }).map(function (c) {
    // One big buy is not a habit, so it does not count towards the daily pace.
    const big = Object.keys(c.buys).reduce(function (s, k) { return s + (c.buys[k] >= 250 ? c.buys[k] : 0); }, 0);
    c.pace = Math.max(0, c.a - big) / done; c.left = Math.max(0, c.b - c.a); c.need = c.left / left; c.land = c.a + c.pace * left - c.b;
    return c;
  }).filter(function (c) { return c.land >= 20 && c.a + c.pace * left > c.b * 1.1; }).sort(function (a, b) { return b.land - a.land; }).slice(0, 4);
  const on = over.map(function (c) { return c.n; }), fn = fast.map(function (c) { return c.n; });
  let head, lead, subject;
  const when = left === 7 ? 'One week left' : left + (left === 1 ? ' day' : ' days') + ' left';
  if (kind === 'half') {
    subject = month + ' halfway: ' + (on.length ? andList_(on.slice(0, 2)) + is_(on.slice(0, 2)) + ' over' : fn.length ? andList_(fn.slice(0, 2)) + is_(fn.slice(0, 2)) + ' running fast' : 'nothing over');
    head = (on.length ? andList_(on.slice(0, 3)) + is_(on.slice(0, 3)) + ' over.' : 'Nothing is over yet.') + (fn.length ? ' ' + (fn.length === 1 ? fn[0] + ' is' : fn.length + (on.length ? ' more are' : ' are')) + ' heading that way.' : '');
    lead = 'You\u2019re halfway through ' + month + '. ' + (on.length || fn.length ? 'These are the only things that need attention.' : 'Nothing needs your attention.');
  } else {
    subject = when + ': ' + (fn.length ? fn[0] + ' is next to go over' : on.length ? andList_(on.slice(0, 2)) + is_(on.slice(0, 2)) + ' over' : 'nothing over');
    head = when + '. ' + (fn.length ? fn[0] + ' is next to go over.' : on.length ? andList_(on.slice(0, 3)) + is_(on.slice(0, 3)) + ' over.' : 'Nothing is over.');
    lead = on.length ? andList_(on) + is_(on) + ' already past budget.' : 'Every category is still inside its budget.';
  }
  let body = '';
  if (over.length) body += section_(kind === 'half' ? 'Already over' : 'Over budget', over.map(function (c) { return overRow_(f, c); }).join(''));
  if (fast.length) body += section_(kind === 'half' ? 'Slow down' : 'Still in your hands', fast.map(function (c) {
    return row_(esc_(c.n), money_(c.left) + ' left', c.left < 1 ? 'Nothing left. You\u2019ve been spending ' + money_(c.pace) + ' a day.' : 'Keep it to <strong style="color:#8a4b00">' + money_(c.need) + ' a day</strong>. You\u2019ve been spending ' + money_(c.pace) + '.', '');
  }).join(''));
  if (kind === 'week' && fast.length) body += note_('<strong>One thing to do this week:</strong> ' + (fast[0].left < 1 ? 'leave ' + esc_(fast[0].n) + ' until the 1st.' : 'keep ' + esc_(fast[0].n) + ' under ' + money_(fast[0].left) + ' until the 1st.'), true);
  return { subject: subject, html: page_(head, lead, body, kind === 'half' ? 'Open ' + month : 'See what\u2019s left', kind === 'half' ? left + ' days to go. Your next email comes when there\u2019s a week left.' : 'Your last ' + month + ' email comes once you\u2019ve reconciled the month.') };
}

function closedEmail_(f) {
  const month = MONTH_NAMES[f.m - 1], gap = f.a - f.b, saved = Object.keys(f.cash).reduce(function (s, p) { return s + f.cash[p]; }, 0);
  const over = f.cats.filter(function (c) { return QUIET.indexOf(c.n) < 0 && c.a - c.b >= 50 && c.a - c.b >= c.b * 0.1; }).sort(function (a, b) { return (b.a - b.b) - (a.a - a.b); });
  const cashText = saved >= 0 ? money_(saved) + ' saved' : 'cash down ' + money_(-saved);
  const head = month + (gap >= 1 ? ' went ' + money_(gap) + ' over.' : ' finished inside its budget.');
  const plan = f.cashB >= 0 ? 'a plan to save ' + money_(f.cashB) : 'a plan to use ' + money_(-f.cashB);
  let body = '';
  if (over.length) body += section_('What went over', over.map(function (c) { return overRow_(f, c); }).join(''));
  const spent = function (x) { const c = f.cats.filter(function (k) { return k.n === x[2]; })[0]; return c && c.mer[x[3]] ? money_(c.mer[x[3]]) : ''; };
  const back = f.flags.filter(function (x) { return x[4] === 'Recurs yearly'; }), low = f.flags.filter(function (x) { return x[4] === 'Budget too low'; });
  const tips = [];
  if (back.length) tips.push('<strong>Back next ' + month + ':</strong> ' + back.map(function (x) { return esc_(x[5] || x[3]) + (spent(x) ? ' (' + spent(x) + ')' : ''); }).join(', ') + '. Add ' + (back.length > 1 ? 'these' : 'it') + ' to the ' + (f.y + 1) + ' budget.');
  if (low.length) tips.push('<strong>Budget set too low:</strong> ' + andList_(low.map(function (x) { return x[2]; }).filter(function (x, i, a) { return a.indexOf(x) === i; }).map(esc_)) + '.');
  const un = over.filter(function (c) { return !f.flags.some(function (x) { return x[2] === c.n; }); });
  if (un.length) tips.push('<strong>Not explained yet:</strong> ' + andList_(un.map(function (c) { return esc_(c.n); })) + '. Tap below to say why, so next year\u2019s plan knows.');
  if (tips.length) body += section_('Be mindful next time', note_(tips.join('<br><br>'), true));
  body += section_('Recorded to savings', Object.keys(f.cash).sort().map(function (p) { return line_(esc_(p), money_(f.cash[p])); }).join(''));
  return { subject: month + ' closed: ' + (gap >= 1 ? money_(gap) + ' over, ' : '') + cashText,
    html: page_(head, (saved >= 0 ? 'You saved ' + money_(saved) : 'Your cash went down by ' + money_(-saved)) + ' against ' + plan + '.' + (over.length ? ' Here\u2019s what went over and why.' : ''), body, 'Open the full month', 'If ' + month + ' changes later, the app will ask you to reconcile again.') };
}

function reminderPage_(imp, gap, today) {
  const d = +imp.last.slice(8, 10) + ' ' + MONTH_NAMES[+imp.last.slice(5, 7) - 1];
  return page_('Nothing imported for ' + gap + ' days.', 'The last import was ' + d + ', so the app can\u2019t tell what\u2019s safe to spend.',
    note_(imp.waiting ? '<strong>' + imp.waiting + (imp.waiting === 1 ? ' transaction is' : ' transactions are') + ' already waiting in the Review tab.</strong> Check them, then ask Claude to commit the import.' : 'Download the latest transactions from each card and ask Claude to import them.', true),
    'Open Monthly Budget', 'You\u2019ll get this once a week until something is imported. Halfway and one-week emails wait until then.');
}

// Email building blocks. Tables and inline styles, because mail apps ignore most other layout.
function page_(head, lead, body, cta, foot) {
  return '<!doctype html><html><body style="margin:0;padding:0;background:#f4f5f8"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f4f5f8"><tr><td align="center" style="padding:20px 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;font-family:Inter,Arial,sans-serif;color:#15161a;font-size:16px;line-height:1.5"><tr><td style="background:#ffffff;border-radius:16px;padding:26px 24px">' +
    '<div style="font-size:14px;font-weight:600;color:#2f54eb">Monthly Budget</div><h1 style="margin:14px 0 0;font-size:26px;font-weight:600;line-height:1.2">' + esc_(head) + '</h1><p style="margin:10px 0 0;color:#3b3e47">' + esc_(lead) + '</p>' + body +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin-top:26px"><tr><td align="center" style="background:#2f54eb;border-radius:10px"><a href="' + APP_URL + '" style="display:block;padding:13px 16px;color:#ffffff;text-decoration:none;font-weight:600">' + esc_(cta) + '</a></td></tr></table>' +
    '</td></tr><tr><td style="padding:14px 24px;font-size:13px;color:#5d616c">' + esc_(foot) + '</td></tr></table></td></tr></table></body></html>';
}
function section_(t, inner) { return '<h2 style="margin:26px 0 4px;font-size:17px;font-weight:600">' + t + '</h2>' + inner; }
function row_(l, r, sub, subr, red) {
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-bottom:1px solid #e6e7ec"><tr><td style="padding:11px 0 0;font-weight:600">' + l + '</td><td align="right" style="padding:11px 0 0;font-weight:700;white-space:nowrap' + (red ? ';color:#b42318' : '') + '">' + r + '</td></tr><tr><td' + (subr ? '' : ' colspan="2"') + ' style="padding:0 12px 11px 0;font-size:14px;color:#5d616c">' + sub + '</td>' + (subr ? '<td align="right" valign="top" style="padding:0 0 11px;font-size:14px;color:#5d616c;white-space:nowrap">' + subr + '</td>' : '') + '</tr></table>';
}
function overRow_(f, c) { return row_(esc_(c.n), '+' + money_(c.a - c.b), esc_(why_(f, c)), money_(c.a) + ' of ' + money_(c.b), true); }
function line_(l, r) { return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-bottom:1px solid #e6e7ec"><tr><td style="padding:9px 0;font-size:15px">' + l + '</td><td align="right" style="padding:9px 0;font-size:15px;font-weight:600">' + r + '</td></tr></table>'; }
function note_(t, amber) { return '<div style="margin:14px 0 0;background:' + (amber ? '#fff3e0' : '#edf1ff') + ';border-radius:12px;padding:13px 14px;font-size:15px">' + t + '</div>'; }
