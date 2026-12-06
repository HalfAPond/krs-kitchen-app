/* KRS Kitchen service worker. Caches only the app shell. Never touches /api (no RPC, PIN or Section 31 data is ever cached here). */
const VERSION='/*BUILD*/';
const CACHE='krs-shell2-'+VERSION;   // 'krs-shell2-' = network-first era; 'krs-shell-' caches came from the old cache-first worker
const SHELL=['/','/manifest.webmanifest','/icon-180.png','/icon-192.png','/icon-512.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>Promise.all(SHELL.map(u=>fetch(u,{credentials:'same-origin',redirect:'manual',cache:'no-store'}).then(r=>{if(r.ok)return c.put(u,r);}).catch(()=>{})))).then(()=>self.skipWaiting()));});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>{
 const legacy=ks.some(k=>k.startsWith('krs-shell-'));
 return Promise.all(ks.filter(k=>(k.startsWith('krs-shell-')||k.startsWith('krs-shell2-'))&&k!==CACHE).map(k=>caches.delete(k))).then(()=>self.clients.claim()).then(()=>{
  // one time only, when replacing the old cache-first worker: the open page came from its stale cache and cannot check for builds itself, so reload it now
  if(legacy)return self.clients.matchAll({type:'window'}).then(cs=>Promise.all(cs.map(c=>{try{return c.navigate(c.url).catch(()=>{});}catch(x){}})));
 });}));});
function timeout(ms){return new Promise((_,rej)=>setTimeout(()=>rej(new Error('timeout')),ms));}
self.addEventListener('fetch',e=>{
 const req=e.request,url=new URL(req.url);
 if(url.origin!==self.location.origin||req.method!=='GET')return;           // /api is POST: never intercepted
 if(url.pathname.startsWith('/api')||url.pathname.startsWith('/cdn-cgi/'))return;
 if(req.mode==='navigate'){
  // NETWORK FIRST (2026-11-19): a new deployment shows on the very first open. The cached page is used only when the network
  // is down or slower than 2.5 s (the network answer still refreshes the cache for next time). An expired Access sign-in now
  // goes straight to the sign-in page (the navigation follows Access's redirect). /?signin=... is never handled here.
  if(url.searchParams.has('signin'))return;
  if(!/^\/(k\/)?(index\.html)?$/.test(url.pathname))return;   // '/' and '/k/' (2026-11-24 home-screen start page) are the same page
  const net=fetch(req).then(r=>{if(r.ok&&r.type==='basic'){const cp=r.clone();e.waitUntil(caches.open(CACHE).then(c=>c.put('/',cp)));}return r;});
  e.waitUntil(net.catch(()=>{}));
  e.respondWith(Promise.race([net,timeout(2500)]).catch(()=>caches.match('/').then(hit=>hit||net)));
  return;
 }
 if(SHELL.includes(url.pathname)){
  e.respondWith(caches.match(url.pathname).then(hit=>{const net=fetch(req).then(r=>{if(r.ok){const cp=r.clone();caches.open(CACHE).then(c=>c.put(url.pathname,cp));}return r;});return hit||net;}));
 }
});
