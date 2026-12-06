/**
 * KRS Scan Log - Scan Station script (v3, 2026-10-30: weight-only units + receiving photos / invoices)
 * Half A Pond LLC / Kentucky Rebel Scum
 *
 * INSTALL (one time, about 3 minutes):
 *   1. Open the KRS Scan Log sheet > Extensions > Apps Script.
 *   2. Delete the sample code, paste ALL of this file, click Save.
 *   3. Reload the sheet. A "KRS Scan" menu appears. Run KRS Scan > "Set up (run once)"
 *      and approve the Google permission prompt (this spreadsheet + Google Drive, for the photo folder).
 *   4. PHOTOS (iPad camera): Deploy > New deployment > type "Web app" > Execute as: Me >
 *      Who has access: Only myself > Deploy > authorize > copy the Web app URL.
 *      Back in the sheet: KRS Scan > "Photo app: save web app URL" and paste it (or re-run Set up).
 *      The blue CAMERA bar on the Scan Station (row 17) then opens the photo page in Safari.
 *
 * WHAT IT DOES
 *   - Scan Station tab: scan an action code, then the item code, type the weight,
 *     then scan POST (or use KRS Scan > Post scan). The script stamps date/time,
 *     looks up the tare from the Tare Table, computes net, checks the code format,
 *     rejects unknown codes, and appends ONE new row to the Scan Log.
 *   - It never overwrites Scan Log rows (append only). If someone hand-edits an
 *     existing Scan Log row, the old value is kept in a cell note and the row is flagged.
 *   - RECEIVE / RECEIVE-PACKAGING also start a row on Ingredients Received / Packaging
 *     Received; DEVIATION starts a row on Deviations; PRINT-BATCH-LABEL fills the Labels tab.
 *   - WEIGHT ONLY: the Unit cell accepts lb, oz, g or kg. Gallons, quarts, cups and fl oz are
 *     rejected. Every weight is converted to lb before it is written (Scan Log Unit is always lb);
 *     the number as typed is kept in Notes, e.g. "entered 2500 g".
 *   - RECEIVING PHOTOS: a small web page (served by this script, opened from the CAMERA bar) lets the
 *     iPad camera take the lot-code photo, the foodservice pick-label photo and the invoice page(s),
 *     plus Invoice # / date / supplier. Files go to Drive "KRS Scan Log Photos/Ingredients/<lot>/";
 *     one row per photo goes on the Attachments tab; Ingredients Received AC:AI show the invoice and
 *     clickable photo links. Photos are optional: logging never waits for them ("no photo" shows on the row).
 *     The Sheets iPad app cannot open script dialogs or menus, so the camera page runs in Safari.
 */

var CFG = {
  station: 'Scan Station', log: 'Scan Log', tare: 'Tare Table', actions: 'Action Codes',
  ing: 'Ingredients Received', pkg: 'Packaging Received', dev: 'Deviations',
  labels: 'Labels', batches: 'Batch Register', products: 'Products & Limits',
  defaultClient: 'KRS'
};

// Scan Station input cells
var IN = { client: 'B3', action: 'B4', code: 'B5', container: 'B6', gross: 'B7', unit: 'B8',
           qty: 'B9', linked: 'B10', reading: 'B11', ref: 'B12', initials: 'B13', notes: 'B14',
           invoice: 'B15', status: 'B16' };
var INPUT_ROWS = [4, 15]; // B4:B15 are scan/typing cells (B3 client is kept)

// Fixed code formats (see Code Formats tab). Client prefix = 3 capital letters (KRS today).
var RX = {
  BATCH:    /^[A-Z]{3}\d{7}$/,                          // KRS0012601
  BUCKET:   /^[A-Z]{3}\d{7}-B\d{1,2}$/,                 // KRS0012601-B3
  FINISHED: /^[A-Z]{3}\d{7}-[A-Z]{2,4}-[128]$/,         // KRS0012601-SA-8
  CARTON:   /^[A-Z]{3}\d{7}-[A-Z]{2,4}-[128]-C\d{2,3}$/,// KRS0012601-SA-8-C01
  INGLOT:   /^ING-\d{6}-\d{2}$/,                        // ING-260101-01
  PKGLOT:   /^PKG-\d{6}-\d{2}$/                         // PKG-261028-01
};

// What each action accepts and needs
var RULES = {
  'RECEIVE':             { types: ['INGLOT'], need: ['gross', 'container'], newCode: true },
  'RECEIVE-PACKAGING':   { types: ['PKGLOT'], need: ['qty'], newCode: true },
  'USE-IN-BATCH':        { types: ['INGLOT'], need: ['gross', 'container', 'linked'] },
  'START':               { types: ['BATCH', 'BUCKET', 'FINISHED'], need: [] },
  'STOP':                { types: ['BATCH', 'BUCKET', 'FINISHED'], need: [] },
  'BUCKET-OUT-COPACK':     { types: ['BUCKET'], need: [] },
  'BUCKET-OUT-INTERNAL': { types: ['BUCKET'], need: [] },
  'BUCKET-OUT-BLEND':    { types: ['BUCKET'], need: ['gross', 'container', 'linked'] },
  'BOTTLING-DONE':       { types: ['FINISHED'], need: ['qty'] },
  'PRINT-BATCH-LABEL':   { types: ['FINISHED', 'BUCKET', 'BATCH', 'CARTON'], need: [] },
  'CARTON-IN-SHIPPING':  { types: ['CARTON'], need: [] },
  'CARTON-EMPTY':        { types: ['CARTON'], need: [] },
  'SHIP':                { types: ['CARTON', 'FINISHED'], need: ['ref', 'qty'] },
  'DONE-LOT':            { types: ['INGLOT', 'PKGLOT'], need: [] },
  'PH-CHECK':            { types: ['BATCH', 'BUCKET', 'FINISHED'], need: ['reading'] },
  'TEMP-CHECK':          { types: ['BATCH', 'BUCKET', 'FINISHED'], need: ['reading'] },
  'DEVIATION':           { types: ['BATCH', 'BUCKET', 'FINISHED', 'CARTON', 'INGLOT', 'PKGLOT'], need: ['notes'] }
};
var CONTROL = ['POST', 'CLEAR'];

// Weight units only (co-packer rule). Factor converts the typed unit to lb.
var UNIT_TO_LB = { 'lb': 1, 'lbs': 1, 'oz': 1 / 16, 'g': 1 / 453.59237, 'kg': 2.20462262 };
var VOLUME_WORDS = /^(gal|gallon|gallons|qt|quart|quarts|pt|pint|pints|cup|cups|fl ?oz|floz|ml|l|liter|litre|liters|litres|tbsp|tsp)$/i;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('KRS Scan')
    .addItem('Post scan', 'postScan')
    .addItem('Clear Scan Station', 'clearStation')
    .addSeparator()
    .addItem('Photos for the current lot (dialog, computer only)', 'showPhotoDialog')
    .addItem('Link invoice email — selected receive row', 'linkSelectedInvoiceEmail')
    .addItem('Match pending invoice emails now', 'kitchenInvoiceEmailScanMenu')
    .addItem('Enable hourly invoice-email matching', 'installInvoiceEmailTrigger')
    .addItem('Photo app: save web app URL', 'setPhotoAppUrl')
    .addSeparator()
    .addItem('Set up (run once)', 'setupOnce')
    .addSeparator()
    .addItem('Section 31: set PIN', 's31SetPinMenu')
    .addItem('Section 31: sign out all sessions', 's31RevokeAllMenu')
    .addSeparator()
    .addItem('Hosted app: set API secret', 'krsHostedSetSecretMenu')
    .addItem('Hosted app: turn off API', 'krsHostedOffMenu')
    .addToUi();
}

/** Simple trigger: used only until "Set up (run once)" installs the owner-run trigger below. */
function onEdit(e) {
  if (PropertiesService.getDocumentProperties().getProperty('KRS_INSTALLED') === '1') return;
  routeEdit_(e);
}
/** Installable trigger (created by setupOnce, runs as the sheet owner so helpers can post to the protected log). */
function onEditInstalled(e) { routeEdit_(e); }

function routeEdit_(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  var name = sh.getName();
  if (name === CFG.station) return handleStationEdit_(e, sh);
  if (name === CFG.log) return auditLogEdit_(e, sh);
}

function handleStationEdit_(e, sh) {
  var r = e.range;
  if (r.getColumn() !== 2 || r.getNumRows() !== 1) return;
  var row = r.getRow();
  if (row < INPUT_ROWS[0] || row > INPUT_ROWS[1]) return;
  var v = String(r.getValue()).trim().toUpperCase();
  if (v === 'POST') { r.clearContent(); postScan(); return; }
  if (v === 'CLEAR') { r.clearContent(); clearStation(); return; }
  // An action code scanned into the wrong cell goes to the Action cell.
  if (RULES[v] && r.getA1Notation() !== IN.action) {
    r.clearContent();
    sh.getRange(IN.action).setValue(v);
    sh.getRange(IN.code).activate();
    return;
  }
  if (r.getA1Notation() === IN.action && RULES[v]) {
    setStatus_(sh, 'Action ' + v + ': now scan the code.', '#fff2cc');
  }
}

function auditLogEdit_(e, sh) {
  var row = e.range.getRow();
  if (row < 2) return;
  var stamped = sh.getRange(row, 1).getValue();
  if (!stamped) {
    // Hand-typed new row (fallback when not using the Scan Station): stamp it once.
    sh.getRange(row, 1).setValue(new Date()).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    if (!sh.getRange(row, 2).getValue()) sh.getRange(row, 2).setValue(CFG.defaultClient);
    var hu = String(sh.getRange(row, 11).getValue()).trim().toLowerCase();
    sh.getRange(row, 19).setValue('HAND-TYPED (not checked by Scan Station)' + (hu && hu !== 'lb' ? '; UNIT NOT lb - convert to lb' : ''));
    sh.getRange(row, 20).setValue(row - 1);
    return;
  }
  var old = (e.oldValue === undefined) ? '(blank)' : e.oldValue;
  var note = e.range.getNote();
  e.range.setNote((note ? note + '\n' : '') + 'Edited ' + now_() + ' - was: ' + old);
  var flag = sh.getRange(row, 19);
  if (String(flag.getValue()).indexOf('EDITED') < 0) {
    flag.setValue((flag.getValue() ? flag.getValue() + '; ' : '') + 'EDITED AFTER POSTING');
  }
}

function postScan() {
  var ss = SpreadsheetApp.getActive();
  var st = ss.getSheetByName(CFG.station);
  var lock = null;
  lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var f = readStation_(st);
    var res = validate_(ss, f);
    if (res.reject) {
      setStatus_(st, 'REJECTED - not posted: ' + res.reject, '#f4cccc');
      return;
    }
    var log = ss.getSheetByName(CFG.log);
    var entry = '';
    var rowVals = [
      new Date(), f.client, f.action, f.code, res.type, res.item, f.container,
      res.grossLb, res.tare, res.net, 'lb', num_(f.qty),
      res.lot, res.batch, num_(f.reading), f.ref, f.initials,
      [f.notes, res.entered, (f.action === 'RECEIVE' && f.invoice) ? 'invoice ' + f.invoice : ''].filter(String).join(' | '),
      res.flags.join('; '), entry
    ];
    // Write to the first row with an empty timestamp (column A). Columns U:V of the log hold
    // ARRAYFORMULA checks, so appendRow/getLastRow would land below them.
    var newRow = firstEmptyRow_(log);
    rowVals[19] = newRow - 1;
    log.getRange(newRow, 1, 1, rowVals.length).setValues([rowVals]);
    log.getRange(newRow, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    routeSideEffects_(ss, f, res, rowVals);
    clearStation(true);
    var msg = 'Posted ' + f.action + ' ' + f.code + ' as Scan Log row ' + newRow + ' at ' + now_();
    if (res.flags.length) msg += '  FLAG: ' + res.flags.join('; ');
    if (f.action === 'RECEIVE') msg += '  >> Now tap the CAMERA bar (row 17): lot code, pick label, invoice (optional).';
    setStatus_(st, msg, res.flags.length ? '#fce5cd' : '#d9ead3');
  } finally {
    try { if (lock) lock.releaseLock(); } catch (err) {}
  }
}

function readStation_(st) {
  var g = function (a1) { return String(st.getRange(a1).getDisplayValue()).trim(); };
  return {
    client: (g(IN.client) || CFG.defaultClient).toUpperCase(),
    action: g(IN.action).toUpperCase(), code: g(IN.code).toUpperCase(),
    container: g(IN.container), gross: g(IN.gross), unit: g(IN.unit) || 'lb',
    qty: g(IN.qty), linked: g(IN.linked).toUpperCase(), reading: g(IN.reading),
    ref: g(IN.ref), initials: g(IN.initials).toUpperCase(), notes: g(IN.notes),
    invoice: g(IN.invoice)
  };
}

function codeType_(code) {
  for (var k in RX) if (RX[k].test(code)) return k;
  return '';
}

function validate_(ss, f) {
  var out = { reject: '', flags: [], type: '', item: '', tare: '', net: '', lot: '', batch: '', grossLb: '', entered: '' };
  if (!f.action) { out.reject = 'no action code scanned'; return out; }
  var rule = RULES[f.action];
  if (!rule) { out.reject = 'unknown action code "' + f.action + '"'; return out; }
  if (!f.code) { out.reject = 'no item code scanned'; return out; }
  var type = codeType_(f.code);
  out.type = type;
  if (!type) { out.reject = 'code "' + f.code + '" does not match any fixed code format (see Code Formats tab)'; return out; }
  if (rule.types.indexOf(type) < 0) {
    out.reject = f.action + ' expects ' + rule.types.join(' or ') + ', but "' + f.code + '" is ' + type; return out;
  }
  // Required fields
  for (var i = 0; i < rule.need.length; i++) {
    var n = rule.need[i];
    if (!f[n]) { out.reject = f.action + ' needs ' + n; return out; }
  }
  if (f.linked && !RX.BATCH.test(f.linked)) { out.reject = 'linked batch "' + f.linked + '" is not a batch code like KRS0012601'; return out; }
  if (f.gross && isNaN(num_(f.gross))) { out.reject = 'gross weight is not a number'; return out; }
  var unit = String(f.unit || 'lb').trim().toLowerCase();
  if (VOLUME_WORDS.test(unit)) { out.reject = '"' + f.unit + '" is a VOLUME unit. Weight only: put it on the scale and enter lb, oz, g or kg'; return out; }
  if (!UNIT_TO_LB.hasOwnProperty(unit)) { out.reject = 'unit "' + f.unit + '" not allowed - weight only: lb, oz, g or kg'; return out; }
  if (f.gross) {
    out.grossLb = round_(num_(f.gross) * UNIT_TO_LB[unit]);
    if (unit !== 'lb' && unit !== 'lbs') out.entered = 'entered ' + f.gross + ' ' + unit + ' gross';
  }
  if (f.qty && isNaN(num_(f.qty))) { out.reject = 'qty is not a number'; return out; }
  if (f.action === 'PH-CHECK') {
    var ph = num_(f.reading);
    if (isNaN(ph) || ph <= 0 || ph >= 14) { out.reject = 'pH reading must be a number between 0 and 14'; return out; }
  }
  if (f.action === 'TEMP-CHECK' && isNaN(num_(f.reading))) { out.reject = 'temperature must be a number (deg F)'; return out; }

  // Known-code checks (never accept unknown codes; never reuse codes)
  var prefix = f.code.substring(0, 3);
  if (type !== 'INGLOT' && type !== 'PKGLOT' && prefix !== f.client) {
    out.reject = 'code prefix ' + prefix + ' does not match Client ' + f.client; return out;
  }
  if (type === 'INGLOT' || type === 'PKGLOT') {
    var sheet = ss.getSheetByName(type === 'INGLOT' ? CFG.ing : CFG.pkg);
    var hit = findInCol_(sheet, 1, f.code);
    out.lot = f.code;
    if (rule.newCode) {
      if (hit && hasReceipt_(sheet, hit, type)) { out.reject = f.code + ' was already received - codes are never reused. Use the next number.'; return out; }
      out.item = hit ? String(sheet.getRange(hit, type === 'INGLOT' ? 5 : 5).getValue()) : '(new lot - fill in details on ' + sheet.getName() + ')';
    } else {
      if (!hit) { out.reject = 'unknown lot ' + f.code + ' (not on ' + sheet.getName() + ')'; return out; }
      out.item = String(sheet.getRange(hit, 5).getValue());
    }
    if (f.linked) {
      if (!findInCol_(ss.getSheetByName(CFG.batches), 1, f.linked)) { out.reject = 'unknown linked batch ' + f.linked + ' - add it to the Batch Register'; return out; }
      out.batch = f.linked;
    }
  } else {
    var base = f.code.substring(0, 10);
    var reg = ss.getSheetByName(CFG.batches);
    var bhit = findInCol_(reg, 1, base);
    if (!bhit) { out.reject = 'unknown batch ' + base + ' - add it to the Batch Register tab first'; return out; }
    out.batch = base;
    var bProduct = String(reg.getRange(bhit, 4).getValue());
    out.item = bProduct ? bProduct + ' batch' : 'Batch';
    if (type === 'BUCKET') out.item = 'Bucket ' + f.code.split('-B')[1] + ' of ' + base;
    if (type === 'FINISHED' || type === 'CARTON') {
      var parts = f.code.split('-');
      var prod = parts[1], size = parts[2] + 'oz';
      var pr = findInCol_(ss.getSheetByName(CFG.products), 1, prod);
      if (!pr) { out.reject = 'unknown product code ' + prod + ' (see Products & Limits tab)'; return out; }
      out.item = f.client + '-' + prod + '|' + size + (type === 'CARTON' ? ' carton ' + parts[3] : '');
    }
    if (f.linked && !findInCol_(reg, 1, f.linked)) { out.reject = 'unknown linked batch ' + f.linked + ' - add it to the Batch Register'; return out; }
    if (f.action === 'BUCKET-OUT-BLEND' || f.action === 'USE-IN-BATCH') out.batch = f.linked || base;
    if (f.action === 'CARTON-EMPTY' && !logHas_(ss, 'CARTON-IN-SHIPPING', f.code)) out.flags.push('no CARTON-IN-SHIPPING scan for this carton');
    if (f.action === 'BOTTLING-DONE' && logHas_(ss, 'BOTTLING-DONE', f.code)) out.flags.push('this finished lot was already marked BOTTLING-DONE - check the count');
  }

  // Possible double scan (wedge scanner double-fire): same action + code + gross within 60 s
  var dup = recentDuplicate_(ss, f, out.grossLb);
  if (dup) out.flags.push('POSSIBLE DOUBLE SCAN of row ' + dup + ' (same action, code and weight within 60 s) - check');

  // Tare and net
  if (f.gross) {
    var t = tareFor_(ss, f.container);
    if (t === null) {
      out.flags.push('TARE MISSING for "' + (f.container || 'no container') + '" - net not computed');
    } else {
      var count = (f.action === 'RECEIVE' && f.qty) ? num_(f.qty) : 1;
      out.tare = round_(t * count);
      out.net = round_(out.grossLb - out.tare);
      if (out.net <= 0) out.flags.push('net weight is zero or negative - check tare/container');
    }
  }
  return out;
}

function hasReceipt_(sheet, row, type) {
  // A pre-typed lot row counts as "not yet received" if its received date is blank.
  return !!sheet.getRange(row, 3).getValue();
}

function routeSideEffects_(ss, f, res, rowVals) {
  var today = new Date();
  if (f.action === 'RECEIVE') {
    var ing = ss.getSheetByName(CFG.ing);
    var r = findInCol_(ing, 1, f.code) || firstEmptyRow_(ing);
    // A LotID, B Client, C Date received, D Supplier, H Containers, J Container type, K Gross, O Initials, P Notes
    ing.getRange(r, 1, 1, 4).setValues([[f.code, f.client, today, f.ref || ing.getRange(r, 4).getValue()]]);
    ing.getRange(r, 3).setNumberFormat('yyyy-mm-dd');
    if (f.qty) ing.getRange(r, 8).setValue(num_(f.qty));
    ing.getRange(r, 10, 1, 2).setValues([[f.container, res.grossLb]]);
    ing.getRange(r, 15, 1, 2).setValues([[f.initials, f.notes]]);
    // AC Invoice #, AD Invoice date: from the Scan Station, else from the photo page (Attachments)
    var inv = f.invoice, invDate = '';
    if (!inv) { var a = photoLatestInvoiceFor_(ss, f.code); inv = a.invoiceNo; invDate = a.invoiceDate; }
    if (inv && !ing.getRange(r, ING_COL.invoice).getValue()) ing.getRange(r, ING_COL.invoice).setNumberFormat('@').setValue(String(inv));
    if (invDate && !ing.getRange(r, ING_COL.invoiceDate).getValue()) ing.getRange(r, ING_COL.invoiceDate).setValue(invDate).setNumberFormat('yyyy-mm-dd');
  }
  if (f.action === 'RECEIVE-PACKAGING') {
    var pk = ss.getSheetByName(CFG.pkg);
    var p = findInCol_(pk, 1, f.code) || firstEmptyRow_(pk);
    // A LotID, B Client, C Date, D Supplier, J Count, N Initials, O Notes
    pk.getRange(p, 1, 1, 4).setValues([[f.code, f.client, today, f.ref || pk.getRange(p, 4).getValue()]]);
    pk.getRange(p, 3).setNumberFormat('yyyy-mm-dd');
    pk.getRange(p, 10).setValue(num_(f.qty));
    pk.getRange(p, 14, 1, 2).setValues([[f.initials, f.notes]]);
  }
  if (f.action === 'DEVIATION') {
    var dv = ss.getSheetByName(CFG.dev);
    var d = firstEmptyRow_(dv);
    var id = 'DEV-' + Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyMMdd') + '-' + ('0' + (d - 1)).slice(-2); // NN = running number on the Deviations tab
    // A ID, B Client, C Batch/Lot, D Date, E Issue, ... I Initials, ... N Scan timestamp
    dv.getRange(d, 1, 1, 5).setValues([[id, f.client, f.code, today, f.notes]]);
    dv.getRange(d, 4).setNumberFormat('yyyy-mm-dd');
    dv.getRange(d, 9).setValue(f.initials);
    dv.getRange(d, 13).setValue('N');
    dv.getRange(d, 14).setValue(rowVals[0]).setNumberFormat('yyyy-mm-dd hh:mm');
  }
  if (f.action === 'PRINT-BATCH-LABEL') {
    var lb = ss.getSheetByName(CFG.labels);
    lb.getRange('B4').setValue(f.code);
    lb.getRange('B5').setValue(f.qty ? num_(f.qty) : '');
    lb.getRange('B6').setValue(today).setNumberFormat('yyyy-mm-dd');
    if (res.net !== '') lb.getRange('B7').setValue(res.net);
  }
}

function clearStation(keepStatus) {
  var st = SpreadsheetApp.getActive().getSheetByName(CFG.station);
  var keepInitials = st.getRange(IN.initials).getValue();
  st.getRange('B' + INPUT_ROWS[0] + ':B' + INPUT_ROWS[1]).clearContent();
  st.getRange(IN.unit).setValue('lb');
  st.getRange(IN.qty).setValue(1);
  st.getRange(IN.initials).setValue(keepInitials);
  if (!st.getRange(IN.client).getValue()) st.getRange(IN.client).setValue(CFG.defaultClient);
  if (keepStatus !== true) setStatus_(st, 'Cleared. Scan an action code.', '#ffffff');
  st.getRange(IN.action).activate();
}

/** Run once from the KRS Scan menu (as the sheet owner):
 *  - installs an owner-run edit trigger so anyone can post from the Scan Station,
 *  - HARD-protects the Scan Log (only the owner can edit; the owner's hand edits are still noted and flagged),
 *  - warning-only protection on the formula tabs. */
function setupOnce() {
  var ss = SpreadsheetApp.getActive();
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'onEditInstalled'; });
  if (!has) ScriptApp.newTrigger('onEditInstalled').forSpreadsheet(ss).onEdit().create();
  PropertiesService.getDocumentProperties().setProperty('KRS_INSTALLED', '1');
  var logSh = ss.getSheetByName(CFG.log);
  logSh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
  var hard = logSh.protect().setDescription('Scan Log: append-only. Posts come from the Scan Station.');
  hard.setWarningOnly(false);
  hard.addEditor(Session.getEffectiveUser());
  hard.removeEditors(hard.getEditors().filter(function (u) { return u.getEmail() !== Session.getEffectiveUser().getEmail(); }));
  if (hard.canDomainEdit()) hard.setDomainEdit(false);
  var warn = ['Batch Use', 'Bucket Moves', 'Bottling', 'pH & Temp', 'Carton Windows',
              'Shipments', 'Costing', 'Volume', 'Monday Summary', 'Action Codes', 'Code Formats'];
  warn.forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) return;
    sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (q) { q.remove(); });
    var p = sh.protect().setDescription(n + ': formulas - edit with care');
    p.setWarningOnly(true);
  });
  clearStation();
  var photoMsg = photoSetup_(ss);
  SpreadsheetApp.getUi().alert('KRS Scan is set up. Use the Scan Station tab. Scan an action, then a code, then POST.\n\n' + photoMsg);
}

/* ---------- helpers ---------- */
function findInCol_(sheet, col, value) {
  if (!sheet) return 0;
  var last = sheet.getLastRow();
  if (last < 2) return 0;
  var vals = sheet.getRange(2, col, last - 1, 1).getDisplayValues();
  var want = String(value).toUpperCase();
  for (var i = 0; i < vals.length; i++) if (String(vals[i][0]).toUpperCase() === want) return i + 2;
  return 0;
}
function firstEmptyRow_(sheet) {
  var vals = sheet.getRange('A2:A').getDisplayValues();
  for (var i = 0; i < vals.length; i++) if (!vals[i][0]) return i + 2;
  return sheet.getLastRow() + 1;
}
function recentDuplicate_(ss, f, grossLb) {
  var log = ss.getSheetByName(CFG.log);
  var last = firstEmptyRow_(log) - 1;
  if (last < 2) return 0;
  var from = Math.max(2, last - 29);
  var v = log.getRange(from, 1, last - from + 1, 8).getValues();
  var now = new Date().getTime();
  for (var i = v.length - 1; i >= 0; i--) {
    var t = v[i][0] instanceof Date ? v[i][0].getTime() : 0;
    if (!t || now - t > 60000) continue;
    var sameGross = (String(v[i][7]) === String(grossLb)) || (v[i][7] === '' && grossLb === '');
    if (String(v[i][2]).toUpperCase() === f.action && String(v[i][3]).toUpperCase() === f.code && sameGross) return from + i;
  }
  return 0;
}
function logHas_(ss, action, code) {
  var log = ss.getSheetByName(CFG.log);
  var last = log.getLastRow();
  if (last < 2) return false;
  var v = log.getRange(2, 3, last - 1, 2).getDisplayValues();
  for (var i = 0; i < v.length; i++) if (v[i][0] === action && v[i][1] === code) return true;
  return false;
}
function tareFor_(ss, container) {
  if (!container) return null;
  var t = ss.getSheetByName(CFG.tare);
  var r = findInCol_(t, 1, container);
  if (!r) return null;
  var w = t.getRange(r, 3).getValue();
  return (w === '' || w === null || isNaN(Number(w))) ? null : Number(w);
}
function setStatus_(st, msg, color) {
  st.getRange(IN.status).setValue(msg).setBackground(color || '#ffffff');
}
function num_(v) { return (v === '' || v === null || v === undefined) ? '' : Number(String(v).replace(/[^0-9.\-]/g, '')); }
function round_(x) { return Math.round(x * 1000) / 1000; }
function now_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }

/* =====================================================================================
 * RECEIVING PHOTOS + INVOICES (v3, 2026-10-30)
 * Web page (doGet) for the iPad camera, plus a dialog for a computer. Generic record types:
 * ING (Ingredients, built now) and PKG (Packaging, wired but switched off until built).
 * ===================================================================================== */
var PHOTO = {
  tab: 'Attachments',
  kinds: ['LOT-CODE', 'PICK-LABEL', 'INVOICE', 'PACKING-SLIP'],
  types: {
    ING: { rx: /^ING-\d{6}-\d{2}$/, folder: 'Ingredients', sheet: 'Ingredients Received', enabled: true },
    PKG: { rx: /^PKG-\d{6}-\d{2}$/, folder: 'Packaging', sheet: 'Packaging Received', enabled: true }
  },
  // Attachments settings cells
  rootNameCell: 'V1', appUrlCell: 'V2', rootLinkCell: 'V3',
  defaultRootName: 'KRS Scan Log Photos'
};
// Attachments columns (1-based)
var ATT = { ts: 1, client: 2, rtype: 3, lot: 4, kind: 5, page: 6, inv: 7, invDate: 8, supplier: 9, status: 10,
            name: 11, url: 12, fileId: 13, folderUrl: 14, initials: 15, notes: 16, width: 16 };
// Ingredients Received columns used by the photo flow
var ING_COL = { supplier: 4, item: 5, received: 3, invoice: 29, invoiceDate: 30 };

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!krsHostedWebAllowed_()) return krsHostedWebBlocked_();
  if (String(p.page || '') === 'kitchen') return kitchenPage_();
  return photoPage_(String(p.lot || '').toUpperCase(), String(p.inv || ''), 'web', p.from === 'kitchen', String(p.initials || ''));
}
function showPhotoDialog() {
  var ss = SpreadsheetApp.getActive();
  var st = ss.getSheetByName(CFG.station);
  var lot = String(st.getRange(IN.code).getDisplayValue()).trim().toUpperCase();
  if (!PHOTO.types.ING.rx.test(lot)) lot = photoLastReceivedLot_(ss);
  var html = photoPage_(lot, String(st.getRange(IN.invoice).getDisplayValue()), 'dialog').setWidth(760).setHeight(900);
  SpreadsheetApp.getUi().showModalDialog(html, 'Receiving photos');
}
function photoPage_(lot, inv, mode, returnKitchen, operator) {
  var ss = photoSS_();
  var initials = '';
  try { initials = String(ss.getSheetByName(CFG.station).getRange(IN.initials).getDisplayValue()); } catch (err) {}
  if(operator&&/^[A-Z0-9]{1,6}$/.test(operator))initials=operator;
  var boot = { returnKitchen:!!returnKitchen, lot: lot, inv: inv, mode: mode, initials: initials, sheetUrl: returnKitchen ? ScriptApp.getService().getUrl()+'?page=kitchen' : ss.getUrl() + '#gid=' + ss.getSheetByName(CFG.station).getSheetId() };
  var bootJs = JSON.stringify(boot).replace(/</g, '\\u003c');
  var html = PHOTO_HTML.replace('/*BOOT*/{}', function () { return bootJs; });
  return HtmlService.createHtmlOutput(html).setTitle('KRS Receiving Photos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** The spreadsheet, also from the web app (script property set by Set up). */
function photoSS_() {
  var id = PropertiesService.getScriptProperties().getProperty('KRS_SS_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
}
function photoType_(lot) {
  for (var k in PHOTO.types) if (PHOTO.types[k].rx.test(lot)) return k;
  return '';
}
function photoCheckLot_(lot) {
  lot = String(lot || '').trim().toUpperCase();
  var t = photoType_(lot);
  if (!t) throw new Error('"' + lot + '" is not a lot code like ING-260101-01');
  if (!PHOTO.types[t].enabled) throw new Error(t + ' photos are not switched on yet (packaging comes later)');
  return { lot: lot, type: t };
}
function photoKind_(kind,lot) {
  kind = String(kind || '').toUpperCase();
  if (PHOTO.kinds.indexOf(kind) < 0) throw new Error('unknown photo type ' + kind);
  if(photoType_(lot)==='PKG'&&kind!=='INVOICE'&&kind!=='PACKING-SLIP')throw new Error('packaging accepts only invoice or packing-slip photos');
  return kind;
}
function photoAttRows_(ss) {
  var sh = ss.getSheetByName(PHOTO.tab);
  var last = firstEmptyRow_(sh) - 1;
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, ATT.width).getValues();
}
function photoAppend_(ss, vals) {
  var sh = ss.getSheetByName(PHOTO.tab);
  var r = firstEmptyRow_(sh);
  sh.getRange(r, ATT.inv).setNumberFormat('@');
  sh.getRange(r, 1, 1, ATT.width).setValues([vals]);
  sh.getRange(r, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(r, ATT.invDate).setNumberFormat('yyyy-mm-dd');
  return r;
}
function photoRow_(o) {
  var v = []; for (var i = 0; i < ATT.width; i++) v.push('');
  v[ATT.ts - 1] = new Date(); v[ATT.client - 1] = o.client || CFG.defaultClient;
  v[ATT.rtype - 1] = o.rtype; v[ATT.lot - 1] = o.lot; v[ATT.kind - 1] = o.kind; v[ATT.page - 1] = o.page || '';
  v[ATT.inv - 1] = o.inv || ''; v[ATT.invDate - 1] = o.invDate ? photoDate_(o.invDate) : ''; v[ATT.supplier - 1] = o.supplier || '';
  v[ATT.status - 1] = o.status; v[ATT.name - 1] = o.name || ''; v[ATT.url - 1] = o.url || ''; v[ATT.fileId - 1] = o.fileId || '';
  v[ATT.folderUrl - 1] = o.folderUrl || ''; v[ATT.initials - 1] = String(o.initials || '').toUpperCase(); v[ATT.notes - 1] = o.notes || '';
  return v;
}
function photoDate_(s) {
  if (s instanceof Date) return s;
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : String(s);
}
function photoCount_(rows, lot, kind) {
  var n = 0;
  rows.forEach(function (r) {
    if (String(r[ATT.lot - 1]) === lot && String(r[ATT.kind - 1]) === kind && /^(SAVED|LINKED)$/.test(String(r[ATT.status - 1]))) n++;
  });
  return n;
}
function photoLotRow_(ss, type, lot) {
  var sh = ss.getSheetByName(PHOTO.types[type].sheet);
  return { sh: sh, row: findInCol_(sh, 1, lot) };
}
function photoClient_(ss, type, lot) {
  var h = photoLotRow_(ss, type, lot);
  var c = h.row ? String(h.sh.getRange(h.row, 2).getValue()) : '';
  if (c) return c;
  try { return String(ss.getSheetByName(CFG.station).getRange(IN.client).getValue()) || CFG.defaultClient; } catch (err) { return CFG.defaultClient; }
}

/* ---------- Drive folders: <root>/Ingredients/<lot>/ ---------- */
function photoRoot_(ss) {
  // TEST mode (kitchenMode_) uses its own folder and its own saved ID so test photos can never land in the real folder.
  var test = (typeof KMODE !== 'undefined' && KMODE.test === true);
  var props = PropertiesService.getDocumentProperties();
  var key = test ? 'KRS_PHOTO_ROOT_ID_TEST' : 'KRS_PHOTO_ROOT_ID';
  var id = props.getProperty(key);
  if (id) { try { var f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) {} }
  var name = test ? PHOTO.defaultRootName + ' TEST' : String(ss.getSheetByName(PHOTO.tab).getRange(PHOTO.rootNameCell).getValue() || PHOTO.defaultRootName).trim();
  var parents = DriveApp.getFileById(ss.getId()).getParents();
  var parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  var it = parent.getFoldersByName(name);
  var root = it.hasNext() ? it.next() : parent.createFolder(name);
  props.setProperty(key, root.getId());
  if (!test) ss.getSheetByName(PHOTO.tab).getRange(PHOTO.rootLinkCell).setValue(root.getUrl());
  return root;
}

function photoSub_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function photoLotFolder_(ss, type, lot) {
  return photoSub_(photoSub_(photoRoot_(ss), PHOTO.types[type].folder), lot);
}

/* ---------- called from the page ---------- */
function photoGetLot(lot) {
  var ss = photoSS_();
  var c = photoCheckLot_(lot);
  var h = photoLotRow_(ss, c.type, c.lot);
  var rows = photoAttRows_(ss);
  var out = { lot: c.lot, onSheet: !!h.row, item: '', supplier: '', received: '', invoiceNo: '', invoiceDate: '', counts: {}, skipped: {}, folderUrl: '' };
  var tz = Session.getScriptTimeZone();
  if (h.row) {
    var v = h.sh.getRange(h.row, 1, 1, Math.max(ING_COL.invoiceDate, 5)).getValues()[0];
    out.item = String(v[ING_COL.item - 1] || '');
    out.supplier = String(v[ING_COL.supplier - 1] || '');
    out.received = v[ING_COL.received - 1] instanceof Date ? Utilities.formatDate(v[ING_COL.received - 1], tz, 'yyyy-MM-dd') : String(v[ING_COL.received - 1] || '');
    if (c.type === 'ING') {
      out.invoiceNo = String(v[ING_COL.invoice - 1] || '');
      var d = v[ING_COL.invoiceDate - 1];
      out.invoiceDate = d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
    }
  }
  if (!out.invoiceNo) { var a = photoLatestInvoiceFor_(ss, c.lot); out.invoiceNo = a.invoiceNo; out.invoiceDate = a.invoiceDate ? Utilities.formatDate(a.invoiceDate, tz, 'yyyy-MM-dd') : ''; if (!out.supplier) out.supplier = a.supplier; }
  PHOTO.kinds.forEach(function (k) { out.counts[k] = photoCount_(rows, c.lot, k); });
  rows.forEach(function (r) {
    if (String(r[ATT.lot - 1]) !== c.lot) return;
    if (String(r[ATT.status - 1]) === 'SKIPPED') out.skipped[String(r[ATT.kind - 1])] = true;
    if (String(r[ATT.status - 1]) === 'SAVED' && !out.folderUrl) out.folderUrl = String(r[ATT.folderUrl - 1]);
  });
  return out;
}

/** o = { lot, kind, dataUrl, initials, invoiceNo, invoiceDate, supplier } */
function photoDecodeImage_(dataUrl) {
  var m = /^data:(image\/[a-z0-9.+-]+);base64,(.+)$/i.exec(String(dataUrl || ''));
  if (!m) throw new Error('no photo data received');
  var bytes=Utilities.base64Decode(m[2]);
  if(bytes.length>6*1024*1024)throw new Error('photo exceeds the 6 MB upload limit');
  return {mime:m[1],bytes:bytes};
}
function photoUpload(o) {
  var ss = photoSS_();
  var c = photoCheckLot_(o.lot);
  var kind = photoKind_(o.kind,c.lot);
  var decoded=kitchenDecodeDocument_(o.dataUrl),bytes=decoded.bytes;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var rows = photoAttRows_(ss);
    var n = photoCount_(rows, c.lot, kind) + 1;
    var tz = Session.getScriptTimeZone();
    var stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss');
    var inv = String(o.invoiceNo || '').trim();
    var safeInv = inv.replace(/[^A-Za-z0-9-]/g, '');
    var ext = decoded.ext;
    var name = c.lot + '_' + kind + (kind === 'INVOICE' ? (safeInv ? '_' + safeInv : '') + '_p' + n : '_' + n) + '_' + stamp + '.' + ext;
    var folder = photoLotFolder_(ss, c.type, c.lot);
    var file = folder.createFile(Utilities.newBlob(bytes, decoded.mime, name));
    file.setDescription('KRS Scan Log ' + kind + ' photo for lot ' + c.lot + (inv ? ', invoice ' + inv : '') + '. Uploaded ' + stamp + ' by ' + (o.initials || '?') + '.');
    photoAppend_(ss, photoRow_({
      client: photoClient_(ss, c.type, c.lot), rtype: c.type, lot: c.lot, kind: kind, page: kind === 'INVOICE' ? n : '',
      inv: inv, invDate: o.invoiceDate, supplier: o.supplier, status: 'SAVED', name: name,
      url: file.getUrl(), fileId: file.getId(), folderUrl: folder.getUrl(), initials: o.initials
    }));
    if (kind === 'INVOICE') {
    if(inv) photoWriteInvoice_(ss, c, inv, o.invoiceDate, o.supplier);
    kitchenWriteInvoiceForLot_(ss,c.type,c.lot,{fileId:file.getId(),url:file.getUrl(),status:'invoice linked',match:'Photo on receiving screen'});
  }
    return { name: name, count: n, url: file.getUrl(), folderUrl: folder.getUrl() };
  } finally { lock.releaseLock(); }
}

function photoSkip(lot, kind, initials) {
  var ss = photoSS_();
  var c = photoCheckLot_(lot); kind = photoKind_(kind,c.lot);
  photoAppend_(ss, photoRow_({ client: photoClient_(ss, c.type, c.lot), rtype: c.type, lot: c.lot, kind: kind, status: 'SKIPPED', initials: initials, notes: 'no photo (skipped on the photo page)' }));
  return true;
}

function photoSaveInvoiceInfo(lot, inv, invDate, supplier, initials) {
  var ss = photoSS_();
  var c = photoCheckLot_(lot);
  inv = String(inv || '').trim();
  if (!inv) throw new Error('type the invoice # first');
  var wrote = photoWriteInvoice_(ss, c, inv, invDate, supplier);
  if (!wrote) {
    // Lot not on Ingredients Received yet: keep the info on Attachments; RECEIVE copies it to the lot row.
    photoAppend_(ss, photoRow_({ client: photoClient_(ss, c.type, c.lot), rtype: c.type, lot: c.lot, kind: 'INVOICE', inv: inv, invDate: invDate, supplier: supplier, status: 'INFO', initials: initials, notes: 'invoice info saved before the RECEIVE scan' }));
  }
  return { message: wrote ? 'Invoice ' + inv + ' saved on the Ingredients Received row' : 'Invoice ' + inv + ' saved (copies to the lot row when RECEIVE is posted)',
           existing: photoInvoicePages(inv, c.lot) };
}
/** Writes invoice # / date / supplier on the lot row. Never overwrites a different invoice # or supplier already there. */
function photoWriteInvoice_(ss, c, inv, invDate, supplier) {
  if (c.type !== 'ING' && c.type !== 'PKG') return false;
  var h = photoLotRow_(ss, c.type, c.lot);
  if (!h.row) return false;
  var invoiceColumn=c.type==='ING'?ING_COL.invoice:9;
  var cur = String(h.sh.getRange(h.row, invoiceColumn).getDisplayValue()).trim();
  if (!cur) h.sh.getRange(h.row, invoiceColumn).setNumberFormat('@').setValue(inv);
  else if (cur !== inv) {
    var nc = h.sh.getRange(h.row, 16); // P Notes
    if (String(nc.getValue()).indexOf('also invoice ' + inv) < 0) nc.setValue([nc.getValue(), 'also invoice ' + inv].filter(String).join('; '));
  }
  if (invDate && c.type === 'ING' && !h.sh.getRange(h.row, ING_COL.invoiceDate).getValue()) h.sh.getRange(h.row, ING_COL.invoiceDate).setValue(photoDate_(invDate)).setNumberFormat('yyyy-mm-dd');
  if (supplier && !String(h.sh.getRange(h.row, ING_COL.supplier).getValue()).trim()) h.sh.getRange(h.row, ING_COL.supplier).setValue(supplier);
  return true;
}

/** Pages already saved for this invoice # under OTHER lots (so one invoice is photographed once). */
function photoInvoicePages(inv, lot) {
  inv = String(inv || '').trim();
  var out = { invoiceNo: inv, pages: [], lots: [] };
  if (!inv) return out;
  var seen = {};
  photoAttRows_(photoSS_()).forEach(function (r) {
    if (String(r[ATT.inv - 1]).trim() !== inv || String(r[ATT.kind - 1]) !== 'INVOICE' || String(r[ATT.status - 1]) !== 'SAVED') return;
    if (String(r[ATT.lot - 1]) === String(lot || '').toUpperCase()) return;
    var id = String(r[ATT.fileId - 1]);
    if (seen[id]) return; seen[id] = 1;
    out.pages.push({ fileId: id, url: String(r[ATT.url - 1]), name: String(r[ATT.name - 1]), folderUrl: String(r[ATT.folderUrl - 1]), lot: String(r[ATT.lot - 1]), invDate: r[ATT.invDate - 1], supplier: String(r[ATT.supplier - 1]) });
    if (out.lots.indexOf(String(r[ATT.lot - 1])) < 0) out.lots.push(String(r[ATT.lot - 1]));
  });
  return out;
}

function photoLinkInvoice(lot, inv, initials) {
  var ss = photoSS_();
  var c = photoCheckLot_(lot);
  var ex = photoInvoicePages(inv, c.lot);
  if (!ex.pages.length) throw new Error('no saved pages for invoice ' + inv);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var rows = photoAttRows_(ss);
    var have = {};
    rows.forEach(function (r) { if (String(r[ATT.lot - 1]) === c.lot) have[String(r[ATT.fileId - 1])] = 1; });
    var n = photoCount_(rows, c.lot, 'INVOICE'), linked = 0;
    ex.pages.forEach(function (p) {
      if (have[p.fileId]) return;
      n++; linked++;
      photoAppend_(ss, photoRow_({ client: photoClient_(ss, c.type, c.lot), rtype: c.type, lot: c.lot, kind: 'INVOICE', page: n, inv: ex.invoiceNo, invDate: p.invDate, supplier: p.supplier,
        status: 'LINKED', name: p.name, url: p.url, fileId: p.fileId, folderUrl: p.folderUrl, initials: initials, notes: 'same invoice as lot ' + p.lot + ' (file kept in that lot folder)' }));
    });
    var first = ex.pages[0];
    photoWriteInvoice_(ss, c, ex.invoiceNo, first.invDate, first.supplier);
    kitchenWriteInvoiceForLot_(ss,c.type,c.lot,{fileId:first.fileId,url:first.url,status:'invoice linked',match:'Existing invoice attached; verify.'});
    return { linked: linked, count: n };
  } finally { lock.releaseLock(); }
}

/** Latest invoice info typed on the photo page for a lot (used when RECEIVE is posted after the photos). */
function photoLatestInvoiceFor_(ss, lot) {
  var out = { invoiceNo: '', invoiceDate: '', supplier: '' };
  var sh = ss.getSheetByName(PHOTO.tab);
  if (!sh) return out;
  var rows = photoAttRows_(ss);
  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    if (String(r[ATT.lot - 1]) === lot && String(r[ATT.inv - 1]).trim()) {
      out.invoiceNo = String(r[ATT.inv - 1]).trim();
      out.invoiceDate = r[ATT.invDate - 1] instanceof Date ? r[ATT.invDate - 1] : '';
      out.supplier = String(r[ATT.supplier - 1] || '');
      return out;
    }
  }
  return out;
}
function photoLastReceivedLot_(ss) {
  var log = ss.getSheetByName(CFG.log);
  var last = firstEmptyRow_(log) - 1;
  if (last < 2) return '';
  var v = log.getRange(2, 3, last - 1, 2).getDisplayValues();
  for (var i = v.length - 1; i >= 0; i--) if (v[i][0] === 'RECEIVE') return v[i][1];
  return '';
}

/* ---------- setup ---------- */
function photoSetup_(ss) {
  PropertiesService.getScriptProperties().setProperty('KRS_SS_ID', ss.getId());
  var msg = [];
  try { var root = photoRoot_(ss); msg.push('Photo folder: ' + root.getName() + ' (link on the Attachments tab, V3).'); }
  catch (err) { msg.push('Photo folder NOT created: ' + err.message); }
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (err) {}
  var cell = ss.getSheetByName(PHOTO.tab).getRange(PHOTO.appUrlCell);
  if (url && !cell.getValue()) cell.setValue(url);
  msg.push(cell.getValue() ? 'Photo app URL is set (Attachments V2).' :
    'Photo app not deployed yet: Extensions > Apps Script > Deploy > New deployment > Web app (Execute as: Me, Who has access: Only myself), then KRS Scan > "Photo app: save web app URL".');
  return msg.join('\n');
}
function setPhotoAppUrl() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActive();
  PropertiesService.getScriptProperties().setProperty('KRS_SS_ID', ss.getId());
  var guess = ''; try { guess = ScriptApp.getService().getUrl() || ''; } catch (err) {}
  var r = ui.prompt('Photo app URL', 'Paste the Web app URL from Deploy > Manage deployments (ends in /exec).' + (guess ? '\nDetected: ' + guess + '\n(leave blank to use it)' : ''), ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var url = String(r.getResponseText() || '').trim() || guess;
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) { ui.alert('That does not look like a web app URL ending in /exec. Nothing saved.'); return; }
  ss.getSheetByName(PHOTO.tab).getRange(PHOTO.appUrlCell).setValue(url);
  try { photoRoot_(ss); } catch (err) {}
  ui.alert('Saved. The CAMERA bar on the Scan Station now opens the photo page.');
}

/* Photo page HTML (source: photo-app.html in the build folder). */
var PHOTO_HTML = /*@HTML photo-app.html*/;

/*@INCLUDE invoice-email.gs*/
/*@INCLUDE kitchen-server.gs*/
/*@INCLUDE section31.gs*//*@INCLUDE hosted-api.gs*/

var KITCHEN_HTML = /*@HTML kitchen-app.html*/;
