
// ===================== KRS HOSTED API (kitchen.example.com) =====================
// JSON API for the hosted kitchen app. The Cloudflare Worker at kitchen.example.com
// (behind Cloudflare Access) forwards each RPC here with a shared secret.
// - Only the functions the kitchen screen already calls are allowed (KRS_HOSTED.rpc, generated at build time).
// - The secret is never stored in clear: Script Properties hold only its SHA-256 (menu: Hosted app: set API secret).
// - Arguments are never logged. Section 31 calls are never cached or audited with their arguments.
// - Writes carry an idempotency key; a replayed key returns the first result instead of posting twice.
// - The original Apps Script web app (doGet, google.script.run) keeps working unchanged as the fallback.
var KRS_HOSTED = {
  prop: 'KRS_HOSTED_SECRET_SHA256',
  guardProp: 'KRS_WEB_GUARD',
  audit: 'Kitchen API Audit',
  rpc: /*KRS_HOSTED_RPC*/[],
  reads: /*KRS_HOSTED_READS*/[]
};
var KRS_HOSTED_USER = '';
function krsHostedHash_(s) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
  return d.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function krsHostedEq_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var x = 0; for (var i = 0; i < a.length; i++) x |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return x === 0;
}
function krsHostedOut_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function krsHostedGlobal_() { return (typeof globalThis !== 'undefined') ? globalThis : (function () { return this; })(); }
function krsHostedAudit_(fn, user, key, ok, test) {
  try {
    var ss = photoSS_(), sh = ss.getSheetByName(KRS_HOSTED.audit);
    if (!sh) { sh = ss.insertSheet(KRS_HOSTED.audit); sh.getRange(1, 1, 1, 6).setValues([['Timestamp', 'Signed-in email', 'Call', 'Request / idempotency key', 'Result', 'Mode']]); }
    sh.getRange(firstEmptyRow_(sh), 1, 1, 6).setValues([[new Date(), String(user || '').substring(0, 120), fn, String(key || '').substring(0, 120), ok ? 'OK' : 'ERROR', test ? 'TEST' : '']]);
  } catch (e) {}
}
function doPost(e) {
  var req;
  try { req = JSON.parse((e && e.postData && e.postData.contents) || ''); } catch (x) { req = null; }
  if (!req || typeof req !== 'object') return krsHostedOut_({ ok: false, code: 'BAD_REQUEST', error: 'Bad request.' });
  var want = PropertiesService.getScriptProperties().getProperty(KRS_HOSTED.prop);
  if (!want || typeof req.secret !== 'string' || req.secret.length < 32 || !krsHostedEq_(krsHostedHash_(req.secret), want))
    return krsHostedOut_({ ok: false, code: 'UNAUTHORIZED', error: 'Not authorized.' });
  var fn = String(req.fn || ''), g = krsHostedGlobal_();
  if (fn === 'krsBatch') return krsHostedBatch_(req, g);
  if (KRS_HOSTED.rpc.indexOf(fn) < 0 || typeof g[fn] !== 'function') return krsHostedOut_({ ok: false, code: 'NOT_ALLOWED', error: 'That call is not available.' });
  var arg = req.arg === undefined ? null : req.arg, s31 = /^s31/.test(fn), read = KRS_HOSTED.reads.indexOf(fn) >= 0;
  var key = (!s31 && !read && typeof req.idem === 'string' && /^[A-Za-z0-9:_.-]{8,160}$/.test(req.idem)) ? 'krsidem:' + krsHostedHash_(req.idem) : '';
  var cache = null;
  if (key) {
    try { cache = CacheService.getScriptCache(); var hit = cache.get(key); if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON); } catch (x) { cache = null; }
  }
  KRS_HOSTED_USER = String(req.user || '');
  var out, ok = true;
  try { out = { ok: true, value: g[fn](arg) }; if (out.value === undefined) out.value = null; }
  catch (err) { ok = false; out = { ok: false, code: 'ERROR', error: String((err && err.message) || err) }; }
  finally { KRS_HOSTED_USER = ''; }
  var text = JSON.stringify(out);
  if (key && ok && cache) { try { if (text.length < 90000) cache.put(key, text, 21600); } catch (x) {} }
  if (!read) krsHostedAudit_(fn, req.user, s31 ? '' : (req.idem || (arg && arg.requestId) || ''), ok, !!(arg && arg.testMode));
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}
/** Several READ calls in ONE execution = one Worker -> Apps Script round trip; they also share the per-request Scan Log memo.
 *  Only allow-listed reads (never a write, never Section 31). Each call gets its own ok / error. Not audited (reads never are). */
function krsHostedBatch_(req, g) {
  var calls = (req.arg && Array.isArray(req.arg.calls)) ? req.arg.calls : null;
  if (!calls || !calls.length || calls.length > 8) return krsHostedOut_({ ok: false, code: 'BAD_REQUEST', error: 'Bad request.' });
  for (var i = 0; i < calls.length; i++) {
    var f = String((calls[i] && calls[i].fn) || '');
    if (/^s31/.test(f) || KRS_HOSTED.reads.indexOf(f) < 0 || KRS_HOSTED.rpc.indexOf(f) < 0 || typeof g[f] !== 'function') return krsHostedOut_({ ok: false, code: 'NOT_ALLOWED', error: 'That call is not available.' });
  }
  KRS_HOSTED_USER = String(req.user || '');
  var out = [], mode = null;
  try {
    for (var j = 0; j < calls.length; j++) {
      var a = calls[j].arg === undefined ? null : calls[j].arg, m = !!(a && typeof a === 'object' && a.testMode === true);
      if (mode !== null && m !== mode && typeof KMEMO !== 'undefined') KMEMO.rows = null; // TEST and real tabs never share the memo
      mode = m;
      try { var v = g[String(calls[j].fn)](a); out.push({ ok: true, value: v === undefined ? null : v }); }
      catch (err) { out.push({ ok: false, code: 'ERROR', error: String((err && err.message) || err) }); }
    }
  } finally { KRS_HOSTED_USER = ''; }
  return krsHostedOut_({ ok: true, value: out });
}
/** The old web page (doGet) only renders for a signed-in Google user (the owner on the "Only myself" deployment).
 *  The API deployment is "Anyone", so an anonymous visitor to its /exec URL gets a short notice, not the kitchen. */
function krsHostedWebAllowed_() {
  try { if (PropertiesService.getScriptProperties().getProperty(KRS_HOSTED.guardProp) === 'off') return true; } catch (e) {}
  try { return !!Session.getActiveUser().getEmail(); } catch (e) { return false; }
}
function krsHostedWebBlocked_() {
  return HtmlService.createHtmlOutput('<p style="font:16px sans-serif">KRS Kitchen: open <a href="https://kitchen.example.com" target="_top">kitchen.example.com</a>.</p>').setTitle('KRS Kitchen');
}
function krsHostedSetSecretMenu() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('Hosted app API secret', 'Paste the same secret you saved in Cloudflare as KRS_API_SECRET (32+ characters).\nLeave blank and press OK to make a new one.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var s = String(a.getResponseText() || '').trim(), made = false;
  if (!s) { s = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); made = true; }
  else {
    if (s.length < 32 || /\s/.test(s)) { ui.alert('Hosted app', 'Use at least 32 characters with no spaces. Nothing was changed.', ui.ButtonSet.OK); return; }
    var b = ui.prompt('Hosted app API secret', 'Paste the same secret again:', ui.ButtonSet.OK_CANCEL);
    if (b.getSelectedButton() !== ui.Button.OK) return;
    if (String(b.getResponseText() || '').trim() !== s) { ui.alert('Hosted app', 'The two did not match. Nothing was changed.', ui.ButtonSet.OK); return; }
  }
  PropertiesService.getScriptProperties().setProperty(KRS_HOSTED.prop, krsHostedHash_(s));
  if (made) ui.alert('Hosted app', 'New secret (shown once, copy it now):\n\n' + s + '\n\nIn Cloudflare: Workers & Pages > krs-kitchen-app > Settings > Variables and Secrets > KRS_API_SECRET (type Secret) > paste > Deploy.\nDo not email or text it.', ui.ButtonSet.OK);
  else ui.alert('Hosted app', 'Saved. The hosted app can now reach this sheet.', ui.ButtonSet.OK);
}
function krsHostedOffMenu() {
  PropertiesService.getScriptProperties().deleteProperty(KRS_HOSTED.prop);
  SpreadsheetApp.getUi().alert('Hosted app', 'API secret removed. kitchen.example.com can no longer read or write this sheet until a new secret is set.', SpreadsheetApp.getUi().ButtonSet.OK);
}
// =================== END KRS HOSTED API ===================
