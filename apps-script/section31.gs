/* =====================================================================================
 * SECTION 31 (2026-11-07): server-side PIN gate, protected recipe reads, shared append-only
 * Special Projects revisions. No PIN, PIN hash or recipe text lives in this file or the HTML. (Public copy: recipe sources removed.)
 * Owner sets the PIN once: KRS Scan menu -> "Section 31: set PIN" (stored hashed in Script Properties).
 * Every recipe/project call verifies a short-lived token. Fails closed.
 * ===================================================================================== */
var S31 = {
  tokenMs: 30 * 60 * 1000, maxFails: 5, lockMs: 15 * 60 * 1000,
  projectsTab: 'S31 Projects',
  projectHeaders: ['Timestamp', 'Project ID', 'Revision', 'Name', 'Base amount', 'Base unit', 'Ingredients JSON', 'Status', 'Entered by'],
  units: ['oz (wt)', 'lb', 'fl oz', 'cup', 'tbsp', 'tsp', 'pint', 'quart', 'gallon', 'g', 'kg', 'mL', 'L', 'each'],
  // PUBLIC COPY: the real recipe sources (a private Doc and Sheet) are not included. This list only names the
  // screens so the Section 31 menu renders. Every recipe below is a placeholder.
  meta: {
    'KRS Mash': { source: 'placeholder', base: { amount: 1, unit: 'gal', approx: true } },
    'Sauce A': { source: 'placeholder', base: { amount: 1, unit: 'gal' }, yield: { amount: 1, unit: 'gal' } },
    'Sauce B': { source: 'placeholder', base: { amount: 1, unit: 'gal' }, yield: { amount: 1, unit: 'gal' } },
    'Sauce C': { source: 'placeholder', base: { amount: 1, unit: 'gal' }, yield: { amount: 1, unit: 'gal' } }
  }
};
function s31Props_() { return PropertiesService.getScriptProperties(); }
function s31Hex_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function s31Err_(code, msg) { return new Error('S31_' + code + ': ' + msg); }
function s31SafeEq_(a, b) { a = String(a); b = String(b); if (a.length !== b.length) return false; var d = 0; for (var i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0; }

/* ---------- Owner setup (menu; never via chat) ---------- */
function s31SetPinMenu() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('Section 31', 'New Section 31 PIN (4-12 digits):', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var b = ui.prompt('Section 31', 'Type the same PIN again:', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  var msg = s31SetPin_(a.getResponseText(), b.getResponseText());
  ui.alert('Section 31', msg, ui.ButtonSet.OK);
}
function s31SetPin_(pin, again) {
  pin = String(pin || '').trim(); again = String(again || '').trim();
  if (!/^\d{4,12}$/.test(pin)) throw s31Err_('SETUP', 'PIN must be 4-12 digits.');
  if (pin !== again) throw s31Err_('SETUP', 'PINs did not match.');
  var salt = Utilities.getUuid(), p = s31Props_();
  p.setProperties({ S31_PIN_SALT: salt, S31_PIN_HASH: s31Hex_(salt + ':' + pin), S31_FAILS: '0', S31_LOCK_UNTIL: '0' });
  s31RevokeAll_();
  return 'PIN saved. All Section 31 sessions were signed out.';
}
function s31RevokeAllMenu() { s31RevokeAll_(); SpreadsheetApp.getUi().alert('Section 31', 'All Section 31 sessions signed out.', SpreadsheetApp.getUi().ButtonSet.OK); }
function s31RevokeAll_() { var p = s31Props_(), all = p.getProperties(); Object.keys(all).forEach(function (k) { if (k.indexOf('S31_TOK_') === 0) p.deleteProperty(k); }); }

/* ---------- Login / tokens ---------- */
function s31Login(o) {
  var pin = String((o && o.pin) || '').trim();
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var p = s31Props_(), now = Date.now(), all = p.getProperties();
    if (!all.S31_PIN_HASH || !all.S31_PIN_SALT) throw s31Err_('SETUP', 'Section 31 PIN is not set up. Owner: KRS Scan menu -> Section 31: set PIN.');
    var until = Number(all.S31_LOCK_UNTIL || 0);
    if (until > now) throw s31Err_('LOCKED', 'Too many wrong codes. Try again in ' + Math.ceil((until - now) / 60000) + ' min.');
    Object.keys(all).forEach(function (k) { if (k.indexOf('S31_TOK_') === 0 && Number(all[k]) <= now) p.deleteProperty(k); });
    if (!pin || !/^\d{1,12}$/.test(pin) || !s31SafeEq_(s31Hex_(all.S31_PIN_SALT + ':' + pin), all.S31_PIN_HASH)) {
      var fails = Number(all.S31_FAILS || 0) + 1;
      if (fails >= S31.maxFails) { p.setProperties({ S31_FAILS: '0', S31_LOCK_UNTIL: String(now + S31.lockMs) }); throw s31Err_('LOCKED', 'Too many wrong codes. Locked for 15 min.'); }
      p.setProperty('S31_FAILS', String(fails));
      throw s31Err_('DENIED', 'Authorization denied.');
    }
    var token = Utilities.getUuid() + Utilities.getUuid(), exp = now + S31.tokenMs;
    p.setProperties({ S31_FAILS: '0' });
    p.setProperty('S31_TOK_' + s31Hex_(token), String(exp));
    return { token: token, expires: exp };
  } finally { lock.releaseLock(); }
}
function s31Verify_(token) {
  token = String(token || '');
  if (!/^[0-9a-f-]{72}$/i.test(token)) throw s31Err_('AUTH', 'Not signed in.');
  var exp = Number(s31Props_().getProperty('S31_TOK_' + s31Hex_(token)) || 0);
  if (!(exp > Date.now())) throw s31Err_('AUTH', 'Session expired. Sign in again.');
  return true;
}
function s31Logout(o) { var t = String((o && o.token) || ''); if (/^[0-9a-f-]{72}$/i.test(t)) s31Props_().deleteProperty('S31_TOK_' + s31Hex_(t)); return { ok: true }; }

/* ---------- Source readers (read-only) ---------- */
function s31Lines_(text) { return String(text).split(/\r?\n/).map(function (l) { return l.replace(/\s+$/, ''); }); }
var S31_UNIT_RX = /^(ounces?|oz|gallons?|gal|quarts?|qt|pints?|pt|cups?|c|tbsp|tsp|lb|lbs|#|g|grams?|kg|ml|l|fl oz|bunch(es)?|bottles?)$/i;
function s31Amt_(s) {
  s = String(s || '').trim(); if (!s) return null;
  function one(x) { var m = /^(\d+\s+\d+\/\d+|\d+\/\d+|\d*\.\d+|\d+)\s*(.+)$/.exec(String(x).trim()); if (!m || !S31_UNIT_RX.test(m[2].trim())) return null; var n = m[1], v; if (/\//.test(n)) { var q = n.split(/\s+/), f = q.pop().split('/'); v = (q.length ? Number(q[0]) : 0) + Number(f[0]) / Number(f[1]); } else v = Number(n); return isFinite(v) && v > 0 ? { amount: v, unit: m[2].trim() } : null; }
  var a = one(s); if (a) return [a];
  var segs = s.split('/'); if (segs.length < 2) return null;
  var out = segs.map(one); return out.every(Boolean) ? out : null;
}
/** PUBLIC COPY STUB. The real function reads private recipe sources after the PIN token is verified. This one returns placeholder text. */
function s31Recipe(o) {
  s31Verify_(o && o.token);
  var name = String((o && o.name) || ''), m = S31.meta[name];
  if (!m) throw s31Err_('INPUT', 'Unknown recipe.');
  return { name: name, tables: [], asWritten: ['Placeholder. The real recipes are not part of this public copy.', 'Ingredient 1 - amount', 'Ingredient 2 - amount'],
    scale: null, ratio: null, ratioBasis: null, defaultQt: null, yield: m.yield || null, base: m.base || null,
    sourceName: 'Placeholder (public copy)', note: 'Placeholder data only.' };
}

/* ---------- Special Projects: shared, append-only revisions ---------- */
function s31ProjSheet_() { var ss = photoSS_(); var sh = ss.getSheetByName(S31.projectsTab); if (!sh) { sh = ss.insertSheet(S31.projectsTab); sh.getRange(1, 1, 1, S31.projectHeaders.length).setValues([S31.projectHeaders]); } return sh; }
function s31ProjRows_(sh) { var n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, S31.projectHeaders.length).getValues(); }
function s31ProjAll_() {
  var map = {};
  s31ProjRows_(s31ProjSheet_()).forEach(function (r) { var id = String(r[1]); if (!id) return; var ing = []; try { ing = JSON.parse(r[6]); } catch (e) {}
    (map[id] = map[id] || { id: id, name: String(r[3]), revisions: [] }).revisions.push({ rev: Number(r[2]), name: String(r[3]), date: String(r[0]).slice(0, 10), base: r[4] === '' ? null : { amount: Number(r[4]), unit: String(r[5]) }, ingredients: ing, status: String(r[7]), by: String(r[8]) }); });
  Object.keys(map).forEach(function (k) { map[k].revisions.sort(function (a, b) { return a.rev - b.rev; }); map[k].name = map[k].revisions[map[k].revisions.length - 1].name || map[k].name; });
  return map;
}
function s31Projects(o) { s31Verify_(o && o.token); var m = s31ProjAll_(); return Object.keys(m).map(function (k) { return m[k]; }); }
function s31Validate_(o) {
  var name = String(o.name || '').trim(); if (!name || name.length > 60) throw s31Err_('INPUT', 'Recipe name is required (max 60).');
  var base = null; if (o.base != null) { var ba = Number(o.base.amount); if (!(isFinite(ba) && ba > 0 && ba <= 1000) || ['qt', 'gal'].indexOf(o.base.unit) < 0) throw s31Err_('INPUT', 'Base batch needs an amount > 0 and qt or gal.'); base = { amount: ba, unit: o.base.unit }; }
  var ing = o.ingredients; if (!Array.isArray(ing) || !ing.length || ing.length > 60) throw s31Err_('INPUT', 'Add 1-60 ingredients.');
  ing = ing.map(function (i) { var n = String((i && i.name) || '').trim(), a = Number(i && i.amount), u = String((i && i.unit) || ''); if (!n || n.length > 80) throw s31Err_('INPUT', 'Each ingredient needs a name (max 80).'); if (!(isFinite(a) && a > 0 && a < 1e6)) throw s31Err_('INPUT', 'Each amount must be a number greater than 0.'); if (S31.units.indexOf(u) < 0) throw s31Err_('INPUT', 'Unknown unit.'); return { name: n, amount: a, unit: u }; });
  return { name: name, base: base, ingredients: ing };
}
function s31SaveProject(o) {
  s31Verify_(o && o.token); var v = s31Validate_(o || {}); var by = String((o && o.initials) || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 6);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = s31ProjSheet_(), all = s31ProjAll_(), id = o.id ? String(o.id) : Utilities.getUuid(), rev = 1;
    if (o.id) { if (!all[id]) throw s31Err_('INPUT', 'Project not found.'); rev = all[id].revisions[all[id].revisions.length - 1].rev + 1; }
    var ts = Utilities.formatDate(new Date(), 'America/Chicago', "yyyy-MM-dd HH:mm:ss");
    sh.appendRow([ts, id, rev, v.name, v.base ? v.base.amount : '', v.base ? v.base.unit : '', JSON.stringify(v.ingredients), 'experimental', by]);
    return { id: id, rev: rev };
  } finally { lock.releaseLock(); }
}
