// ---- Cloudflare Access JWT (RS256) ----
let JWKS = { url: '', at: 0, keys: {} };
function b64u(s) { s = s.replace(/-/g, '+').replace(/_/g, '/'); while (s.length % 4) s += '='; const b = atob(s); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; }
async function keyFor(team, kid) {
  const url = `https://${team}/cdn-cgi/access/certs`;
  if (JWKS.url !== url || Date.now() - JWKS.at > 3600e3 || !JWKS.keys[kid]) {
    const r = await fetch(url, { cf: { cacheTtl: 300 } });
    if (!r.ok) throw new Error('certs');
    const j = await r.json(), keys = {};
    for (const k of j.keys || []) keys[k.kid] = await crypto.subtle.importKey('jwk', k, { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }, false, ['verify']);
    JWKS = { url, at: Date.now(), keys };
  }
  return JWKS.keys[kid];
}
export async function verifyAccess(request, env) {
  const team = String(env.ACCESS_TEAM_DOMAIN || '').trim(), aud = String(env.ACCESS_AUD || '').trim();
  if (!team || !aud) return { ok: false, why: 'not-configured' };
  const tok = request.headers.get('Cf-Access-Jwt-Assertion') || '';
  const parts = tok.split('.');
  if (parts.length !== 3) return { ok: false, why: 'no-token' };
  try {
    const head = JSON.parse(new TextDecoder().decode(b64u(parts[0])));
    const body = JSON.parse(new TextDecoder().decode(b64u(parts[1])));
    if (head.alg !== 'RS256') return { ok: false, why: 'alg' };
    const key = await keyFor(team, head.kid);
    if (!key) return { ok: false, why: 'kid' };
    const good = await crypto.subtle.verify('RSASSA-PKCS1-v1_5', key, b64u(parts[2]), new TextEncoder().encode(parts[0] + '.' + parts[1]));
    if (!good) return { ok: false, why: 'sig' };
    const now = Date.now() / 1000;
    const auds = Array.isArray(body.aud) ? body.aud : [body.aud];
    if (!auds.includes(aud) || body.iss !== `https://${team}` || !(body.exp > now) || (body.nbf && body.nbf > now + 60)) return { ok: false, why: 'claims' };
    const email = String(body.email || '').toLowerCase();
    const allow = String(env.ALLOWED_EMAILS || '').toLowerCase().split(',').map(s => s.trim()).filter(Boolean);
    if (!email || (allow.length && !allow.includes(email))) return { ok: false, why: 'email' };
    return { ok: true, email };
  } catch (e) { return { ok: false, why: 'bad-token' }; }
}
