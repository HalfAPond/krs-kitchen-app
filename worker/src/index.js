// KRS Kitchen hosted app: serves the PWA shell and proxies allow-listed RPCs to the Apps Script doPost API.
// Fails closed: without a valid Cloudflare Access token nothing is served and nothing is forwarded.
import INDEX from './index.html';
import SW from './sw.txt';
import MANIFEST from './manifest.txt';
import ICON180 from './icon-180.png';
import ICON192 from './icon-192.png';
import ICON512 from './icon-512.png';
import { RPC, READS, VERSION } from './rpc.js';
import { verifyAccess } from './access.js';

const RPC_SET = new Set(RPC);
const READ_SET = new Set(READS.filter(n => !/^s31/.test(n)));
const ETAG = '"' + VERSION + '"';
const MAX_BODY = 40 * 1024 * 1024;
const SEC = {
  'X-Content-Type-Options': 'nosniff',
  'Referrer-Policy': 'same-origin',
  'X-Frame-Options': 'DENY',
  'Permissions-Policy': 'web-share=(self), camera=(self), clipboard-write=(self)',
  'Strict-Transport-Security': 'max-age=31536000',
};
const STATIC = {
  '/': [INDEX, 'text/html; charset=utf-8', 'no-cache'],
  '/index.html': [INDEX, 'text/html; charset=utf-8', 'no-cache'],
  // 2026-11-24 : the home-screen app now starts at /k/ (manifest scope /k/), so /pdf/... opens in iOS's in-app Safari sheet
  // (Done + Share -> Open in Jadens) instead of filling the app window. '/' keeps serving the same page for older icons and Safari tabs.
  '/k/': [INDEX, 'text/html; charset=utf-8', 'no-cache'],
  '/k/index.html': [INDEX, 'text/html; charset=utf-8', 'no-cache'],
  '/sw.js': [SW, 'text/javascript; charset=utf-8', 'no-cache'],
  '/manifest.webmanifest': [MANIFEST, 'application/manifest+json', 'no-cache'],
  '/apple-touch-icon.png': [ICON180, 'image/png', 'public, max-age=604800'],
  '/icon-180.png': [ICON180, 'image/png', 'public, max-age=604800'],
  '/icon-192.png': [ICON192, 'image/png', 'public, max-age=604800'],
  '/icon-512.png': [ICON512, 'image/png', 'public, max-age=604800'],
};

function json(obj, status = 200) {
  return new Response(JSON.stringify(obj), { status, headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store', ...SEC } });
}
function page(status, title, text) {
  const html = `<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${title}</title><body style="background:#000;color:#f7b733;font:18px -apple-system,system-ui,sans-serif;padding:40px"><h1>${title}</h1><p>${text}</p></body>`;
  return new Response(html, { status, headers: { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store', ...SEC } });
}

// Local testing only: DEV_BYPASS_ACCESS lives in worker/.dev.vars, which is never uploaded (deploy script refuses it).
function devBypass(request, env) {
  return env.DEV_BYPASS_ACCESS === '1';
}

async function api(request, env, email) {
  if (request.headers.get('X-KRS-Kitchen') !== '1') return json({ ok: false, code: 'BAD_REQUEST', error: 'Bad request.' }, 400);
  const origin = request.headers.get('Origin');
  if (origin && origin !== new URL(request.url).origin) return json({ ok: false, code: 'BAD_ORIGIN', error: 'Bad origin.' }, 403);
  const len = Number(request.headers.get('Content-Length') || 0);
  if (len > MAX_BODY) return json({ ok: false, code: 'TOO_BIG', error: 'That file is too big to send.' }, 413);
  let body;
  try { body = await request.json(); } catch (e) { return json({ ok: false, code: 'BAD_REQUEST', error: 'Bad request.' }, 400); }
  const fn = String((body && body.fn) || '');
  if (fn === 'krsBatch') {
    // several allow-listed READS in one round trip (never writes, never Section 31)
    const calls = body && body.arg && Array.isArray(body.arg.calls) ? body.arg.calls : null;
    if (!calls || !calls.length || calls.length > 8 || !calls.every(c => c && typeof c.fn === 'string' && READ_SET.has(c.fn) && RPC_SET.has(c.fn))) return json({ ok: false, code: 'NOT_ALLOWED', error: 'That call is not available.' }, 403);
  } else if (!RPC_SET.has(fn)) return json({ ok: false, code: 'NOT_ALLOWED', error: 'That call is not available.' }, 403);
  const target = String(env.APPS_SCRIPT_URL || '').trim(), secret = env.KRS_API_SECRET;
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(target) && !devBypass(request, env)) return json({ ok: false, code: 'NOT_CONFIGURED', error: 'Kitchen server link is not set up yet (APPS_SCRIPT_URL).' }, 503);
  if (!secret || String(secret).length < 32) return json({ ok: false, code: 'NOT_CONFIGURED', error: 'Kitchen server key is not set up yet (KRS_API_SECRET).' }, 503);
  const idem = typeof body.idem === 'string' ? body.idem.slice(0, 160) : '';
  let up;
  try {
    // Apps Script answers POST /exec with a 302 to script.googleusercontent.com; fetch follows it as GET.
    up = await fetch(target, { method: 'POST', redirect: 'follow', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ v: 1, secret, fn, arg: body.arg === undefined ? null : body.arg, idem, user: email }) });
  } catch (e) { return json({ ok: false, code: 'UPSTREAM', error: 'Kitchen server not responding. Try again.' }, 502); }
  const text = await up.text();
  let out = null;
  try { out = JSON.parse(text); } catch (e) {}
  if (!out || typeof out !== 'object' || typeof out.ok !== 'boolean') return json({ ok: false, code: 'UPSTREAM', error: 'Kitchen server not responding (HTTP ' + up.status + '). Try again.' }, 502);
  if (out.code === 'UNAUTHORIZED') return json({ ok: false, code: 'NOT_CONFIGURED', error: 'Kitchen server key does not match. Set the same secret in Cloudflare and in the sheet menu.' }, 503);
  return json(out, 200);
}

// ---- Label PDF at a real https URL (2026-11-19, owner request) ----
// The old direct-link flow worked because Safari opened a real PDF document, so its Share sheet offered "Open in Jadens".
// The app uploads the label PDF it just made (POST /pdf, same Access sign-in + header check as /api); the Worker keeps it
// for 30 minutes in this data center's cache under an unguessable id and serves it at GET /pdf/<id>/<file>.pdf as an inline PDF.
// Nothing is sent to Apps Script; the file holds only what is printed on the label.
const PDF_MAX = 2 * 1024 * 1024, PDF_TTL = 1800;
const pdfKey = (url, id) => new Request(url.origin + '/__krs_pdf/' + id);
async function pdfPut(request, url) {
  if (request.headers.get('X-KRS-Kitchen') !== '1') return json({ ok: false, code: 'BAD_REQUEST', error: 'Bad request.' }, 400);
  const origin = request.headers.get('Origin');
  if (origin && origin !== url.origin) return json({ ok: false, code: 'BAD_ORIGIN', error: 'Bad origin.' }, 403);
  const name = String(request.headers.get('X-KRS-File') || 'KRS-label.pdf').replace(/[^A-Za-z0-9._-]/g, '').slice(0, 120);
  if (!/^[A-Za-z0-9][A-Za-z0-9._-]*\.pdf$/.test(name)) return json({ ok: false, code: 'BAD_REQUEST', error: 'Bad file name.' }, 400);
  const buf = await request.arrayBuffer();
  if (!buf.byteLength || buf.byteLength > PDF_MAX) return json({ ok: false, code: 'TOO_BIG', error: 'Bad PDF size.' }, 413);
  const head = new Uint8Array(buf, 0, 5);
  if (String.fromCharCode.apply(null, head) !== '%PDF-') return json({ ok: false, code: 'BAD_REQUEST', error: 'Not a PDF.' }, 400);
  const rnd = new Uint8Array(16); crypto.getRandomValues(rnd);
  const id = Array.from(rnd, b => b.toString(16).padStart(2, '0')).join('');
  await caches.default.put(pdfKey(url, id), new Response(buf, { headers: { 'Content-Type': 'application/pdf', 'Cache-Control': 'public, max-age=' + PDF_TTL } }));
  return json({ ok: true, url: '/pdf/' + id + '/' + name });
}
async function pdfGet(request, url) {
  const m = /^\/pdf\/([0-9a-f]{32})\/([A-Za-z0-9][A-Za-z0-9._-]*\.pdf)$/.exec(url.pathname);
  if (!m) return new Response('Not Found', { status: 404, headers: SEC });
  const hit = await caches.default.match(pdfKey(url, m[1]));
  if (!hit) return page(410, 'Label expired', 'This label PDF is older than 30 minutes. Tap Done (top left) to go back to the app, then tap Print labels again.');
  const body = await hit.arrayBuffer();
  return new Response(request.method === 'HEAD' ? null : body, { headers: { 'Content-Type': 'application/pdf', 'Content-Disposition': 'inline; filename="' + m[2] + '"', 'Content-Length': String(body.byteLength), 'Cache-Control': 'private, max-age=' + PDF_TTL, ...SEC } });
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    let who = { ok: false, why: 'x' };
    if (devBypass(request, env)) who = { ok: true, email: 'dev@localhost' };
    else who = await verifyAccess(request, env);
    if (!who.ok) {
      if (who.why === 'not-configured') return page(503, 'KRS Kitchen', 'Sign-in is not set up yet. Use the old kitchen app link for now.');
      if (url.pathname === '/api') return json({ ok: false, code: 'AUTH', error: 'Sign-in needed.' }, 401);
      return page(403, 'KRS Kitchen', 'Not signed in. Reload this page to sign in.');
    }
    if (url.pathname === '/api') {
      if (request.method !== 'POST') return json({ ok: false, code: 'METHOD', error: 'POST only.' }, 405);
      return api(request, env, who.email);
    }
    if (url.pathname === '/pdf') {
      if (request.method !== 'POST') return json({ ok: false, code: 'METHOD', error: 'POST only.' }, 405);
      return pdfPut(request, url);
    }
    if (url.pathname.startsWith('/pdf/') && (request.method === 'GET' || request.method === 'HEAD')) return pdfGet(request, url);
    if (request.method !== 'GET' && request.method !== 'HEAD') return new Response('Method Not Allowed', { status: 405, headers: { Allow: 'GET, HEAD', ...SEC } });
    if (url.pathname === '/k') return new Response(null, { status: 301, headers: { Location: '/k/' + url.search, ...SEC } });
    const hit = STATIC[url.pathname];
    if (!hit) return new Response('Not Found', { status: 404, headers: SEC });
    const [content, type, cache] = hit;
    const headers = { 'Content-Type': type, 'Cache-Control': cache, ...SEC };
    if (url.pathname === '/sw.js') headers['Service-Worker-Allowed'] = '/';
    if (cache === 'no-cache') {
      // Revalidation costs one tiny 304 instead of the whole page (the service worker checks for a new build in the background).
      headers.ETag = ETAG;
      const inm = request.headers.get('If-None-Match') || '';
      if (inm.split(',').map(s => s.trim().replace(/^W\//, '')).includes(ETAG)) return new Response(null, { status: 304, headers });
    }
    return new Response(request.method === 'HEAD' ? null : content, { headers });
  },
};
