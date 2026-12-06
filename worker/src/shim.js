/* KRS hosted shim: google.script.run over /api for kitchen.example.com. Inside Apps Script it does nothing. */
(function(){
 if(window.google&&google.script&&google.script.run)return;
 var ALLOWED=/*RPC*/[],READS=/*READS*/[];
 var DB='krs-hosted',VER=1,dbp=null,flushing=null,state={waiting:0,failed:0,auth:false};
 function db(){if(dbp)return dbp;dbp=new Promise(function(res,rej){var r=indexedDB.open(DB,VER);r.onupgradeneeded=function(){var d=r.result;if(!d.objectStoreNames.contains('queue'))d.createObjectStore('queue',{keyPath:'seq',autoIncrement:true});if(!d.objectStoreNames.contains('failed'))d.createObjectStore('failed',{keyPath:'seq',autoIncrement:true});if(!d.objectStoreNames.contains('reads'))d.createObjectStore('reads');};r.onsuccess=function(){res(r.result);};r.onerror=function(){rej(r.error);};});dbp.catch(function(){dbp=null;});return dbp;}
 function tx(store,mode,fn){return db().then(function(d){return new Promise(function(res,rej){var t=d.transaction(store,mode),s=t.objectStore(store),out;var q=fn(s);if(q)q.onsuccess=function(){out=q.result;};t.oncomplete=function(){res(out);};t.onerror=t.onabort=function(){rej(t.error);};});});}
 function all(store){return tx(store,'readonly',function(s){return s.getAll();}).then(function(a){return a||[];});}
 function isRead(fn){return READS.indexOf(fn)>=0;}
 function idemOf(fn,arg){if(!arg||typeof arg!=='object'||/^s31/.test(fn)||isRead(fn))return '';var k=arg.requestId||arg.uploadId||'';return k?(fn+':'+k+(arg.uploadId&&arg.requestId?':'+arg.uploadId:'')).replace(/[^A-Za-z0-9:_.-]/g,'').slice(0,160):'';}
 function cacheKey(fn,arg){var a=Object.assign({},arg&&typeof arg==='object'?arg:{});return fn+'|'+JSON.stringify(a);}
 function err(msg,code){var e=new Error(msg);e.code=code||'';return e;}
 // ---- badge ----
 var badge=null;
 function paint(){if(!document.body)return;if(!badge){badge=document.createElement('button');badge.type='button';badge.id='krs-hosted-badge';badge.setAttribute('aria-live','polite');badge.style.cssText='position:fixed;left:10px;bottom:10px;z-index:2147483646;font:600 15px/1.2 -apple-system,system-ui,sans-serif;padding:9px 14px;border-radius:18px;border:2px solid #000;background:#f7b733;color:#000;box-shadow:0 2px 8px rgba(0,0,0,.5);display:none';badge.onclick=onBadge;document.body.appendChild(badge);}
  var t='';if(state.auth)t='Sign-in needed \u2013 tap to sign in';else if(state.waiting)t='\u21bb '+state.waiting+' waiting to send'+(navigator.onLine===false?' (offline)':'');if(!state.auth&&state.failed)t=(t?t+' \u00b7 ':'')+state.failed+' not saved \u2013 tap';
  badge.textContent=t;badge.style.display=t?'block':'none';badge.style.background=state.failed||state.auth?'#ff5a4e':'#f7b733';}
 function onBadge(){if(state.auth){location.href=(location.pathname.indexOf('/k/')===0?'/k/':'/')+'?signin='+Date.now();return;}
  all('failed').then(function(f){if(!f.length){flush();return;}var msg=f.map(function(x){return x.fn+' ('+new Date(x.ts).toLocaleString()+'): '+x.error;}).join('\n');
   if(confirm('These were NOT saved:\n\n'+msg+'\n\nRedo them in the app. Tap OK to clear this list.'))tx('failed','readwrite',function(s){return s.clear();}).then(refresh);}).catch(function(){});}
 function refresh(){return Promise.all([all('queue'),all('failed')]).then(function(r){state.waiting=r[0].length;state.failed=r[1].length;paint();}).catch(function(){paint();});}
 // ---- transport ----
 function post(fn,arg,idem){var ctl=typeof AbortController!=='undefined'?new AbortController():null,ms=/Upload|Ocr|Attach/.test(fn)?120000:60000,timer=ctl?setTimeout(function(){ctl.abort();},ms):0;
  return fetch('/api',{method:'POST',credentials:'same-origin',redirect:'manual',cache:'no-store',headers:{'Content-Type':'application/json','X-KRS-Kitchen':'1'},body:JSON.stringify({fn:fn,arg:arg===undefined?null:arg,idem:idem||''}),signal:ctl?ctl.signal:undefined})
  .then(function(res){clearTimeout(timer);
   if(res.type==='opaqueredirect'||res.status===401||res.status===403&&!/json/.test(res.headers.get('Content-Type')||'')){state.auth=true;paint();throw err('Sign-in needed: tap the red bar at the bottom to sign in again.','AUTH');}
   return res.text().then(function(t){var j=null;try{j=JSON.parse(t);}catch(x){}
    if(!j){throw err(res.status>=500?'Kitchen server not responding (HTTP '+res.status+'). Try again.':'Unexpected reply from the kitchen server (HTTP '+res.status+').',res.status>=500?'NET':'BAD');}
    if(state.auth){state.auth=false;paint();}
    if(j.ok)return j.value===undefined?null:j.value;
    throw err(j.error||'The kitchen server refused that call.',j.code==='UPSTREAM'||j.code==='NOT_CONFIGURED'?'NET':(j.code||'APP'));});},
  function(e){clearTimeout(timer);throw err('Network error: could not reach the kitchen server. Check Wi-Fi.','NET');});}
 function enqueue(fn,arg,idem){return all('queue').then(function(q){if(q.some(function(x){return x.idem===idem;}))return;return tx('queue','readwrite',function(s){return s.add({fn:fn,arg:arg,idem:idem,ts:Date.now()});});}).then(refresh);}
 function flush(){if(flushing)return flushing;flushing=(function loop(){return all('queue').then(function(q){if(!q.length)return true;q.sort(function(a,b){return a.seq-b.seq;});var x=q[0];
   return post(x.fn,x.arg,x.idem).then(function(){return tx('queue','readwrite',function(s){return s.delete(x.seq);}).then(refresh).then(loop);},
    function(e){if(e.code==='NET'||e.code==='AUTH')return false;return tx('queue','readwrite',function(s){s.delete(x.seq);}).then(function(){return tx('failed','readwrite',function(s){return s.add({fn:x.fn,idem:x.idem,ts:x.ts,error:String(e.message||e)});});}).then(refresh).then(loop);});});})()
  .catch(function(){return false;}).then(function(r){flushing=null;return r;});return flushing;}
 // Reads asked for in the same moment go out as ONE /api round trip (krsBatch): Apps Script runs them in one execution.
 // If the server is older and refuses krsBatch, every read is sent on its own again (and batching stays off for this page).
 var BQ=[],BT=0,BATCH_OK=true;
 function batched(fn,arg){return new Promise(function(res,rej){BQ.push({fn:fn,arg:arg,res:res,rej:rej});if(!BT)BT=setTimeout(sendBatch,8);});}
 function one(x){post(x.fn,x.arg,'').then(x.res,x.rej);}
 function sendBatch(){var q=BQ;BQ=[];BT=0;if(!BATCH_OK||q.length===1){q.forEach(one);return;}
  for(var i=0;i<q.length;i+=8)(function(chunk){if(chunk.length===1){one(chunk[0]);return;}
   post('krsBatch',{calls:chunk.map(function(x){return {fn:x.fn,arg:x.arg===undefined?null:x.arg};})},'').then(function(arr){
    if(!Array.isArray(arr)||arr.length!==chunk.length)throw err('Unexpected reply from the kitchen server.','BAD');
    chunk.forEach(function(x,j){var r=arr[j]||{};if(r.ok)x.res(r.value===undefined?null:r.value);else x.rej(err(r.error||'The kitchen server refused that call.',r.code||'APP'));});
   }).catch(function(e){if(e.code==='NET'||e.code==='AUTH'){chunk.forEach(function(x){x.rej(e);});return;}BATCH_OK=false;chunk.forEach(one);});})(q.slice(i,i+8));}
 function call(fn,arg){
  if(ALLOWED.indexOf(fn)<0)return Promise.reject(err('Not available in the hosted app: '+fn,'APP'));
  var idem=idemOf(fn,arg);
  if(idem){ // a write that can be replayed safely (same requestId / uploadId is never logged twice)
   var go=function(){return post(fn,arg,idem).catch(function(e){if(e.code!=='NET')throw e;return enqueue(fn,arg,idem).then(function(){throw err('Offline: saved on this iPad and will send by itself when Wi-Fi is back ('+state.waiting+' waiting). It will not be logged twice.','QUEUED');});});};
   return all('queue').catch(function(){return [];}).then(function(q){if(!q.length)return go();
    if(q.some(function(x){return x.idem===idem;}))return flush().then(function(done){if(done)return go();throw err('Offline: this is already saved on this iPad and waiting to send ('+state.waiting+' waiting).','QUEUED');});
    return flush().then(function(done){if(done)return go();return enqueue(fn,arg,idem).then(function(){throw err('Offline: saved on this iPad and will send by itself when Wi-Fi is back ('+state.waiting+' waiting). It will not be logged twice.','QUEUED');});});});
  }
  if(isRead(fn)&&!/^s31/.test(fn)){var k=cacheKey(fn,arg);
   return batched(fn,arg).then(function(v){tx('reads','readwrite',function(s){return s.put({v:v,t:Date.now()},k);}).catch(function(){});return v;},
    function(e){if(e.code!=='NET')throw e;return tx('reads','readonly',function(s){return s.get(k);}).catch(function(){return null;}).then(function(c){if(c&&c.v!==undefined)return c.v;throw e;});});}
  return post(fn,arg,'');
 }
 function runner(ok,fail,uo){return new Proxy({},{get:function(_,p){
  if(p==='withSuccessHandler')return function(f){return runner(f,fail,uo);};
  if(p==='withFailureHandler')return function(f){return runner(ok,f,uo);};
  if(p==='withUserObject')return function(u){return runner(ok,fail,u);};
  if(typeof p!=='string')return undefined;
  return function(a){call(p,a).then(function(v){if(ok)ok(v,uo);},function(e){if(fail)fail(e,uo);else setTimeout(function(){throw e;});});};}});}
 window.google=window.google||{};
 window.google.script={run:runner(null,null,undefined),host:{close:function(){},editor:{focus:function(){}},setHeight:function(){},setWidth:function(){}}};
 window.KRS_HOSTED={flush:flush,refresh:refresh,state:state};
 window.addEventListener('online',function(){flush();});
 document.addEventListener('visibilitychange',function(){if(document.visibilityState==='visible')flush();});
 setInterval(function(){if(state.waiting)flush();},20000);
 if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',function(){refresh().then(flush);});else refresh().then(flush);
 // New build check (2026-11-19): when the iPad resumes the app (or it opened from an old cached page), compare this page's build
 // with the server's ETag; if newer, reload once - but never while a field is being typed in, a job is open, or writes are queued.
 var BUILD='__KRS_BUILD__';
 function idle(){try{var a=document.activeElement;if(a&&/^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName))return false;}catch(e){}try{if(typeof job!=='undefined'&&job)return false;if(typeof busy!=='undefined'&&busy)return false;}catch(e){}return !state.waiting;}
 function checkBuild(){if(navigator.onLine===false)return;fetch('/',{method:'HEAD',cache:'no-store',credentials:'same-origin',redirect:'manual'}).then(function(r){
  var t=(r.headers.get('ETag')||'').replace(/^W\//,'').replace(/"/g,'');if(!r.ok||!t||t===BUILD)return;
  var k='krs-reloaded-'+t;try{if(sessionStorage.getItem(k))return;}catch(e){}
  if(!idle())return;try{sessionStorage.setItem(k,'1');}catch(e){}
  var go=function(){location.reload();};
  if(navigator.serviceWorker&&navigator.serviceWorker.getRegistration)navigator.serviceWorker.getRegistration().then(function(g){return g&&g.update();}).then(go,go);else go();
 }).catch(function(){});}
 window.KRS_HOSTED.build=BUILD;window.KRS_HOSTED.checkBuild=checkBuild;
 document.addEventListener('visibilitychange',function(){if(document.visibilityState==='visible')checkBuild();});
 setInterval(checkBuild,60000);
  // ---- label PDF (2026-11-19 , fixed 2026-11-24 ) ----
 // The shim uploads the label PDF and swaps the button's blob link for https://<host>/pdf/<id>/<file>.pdf (Safari's PDF viewer then
 // offers Share -> Open in Jadens, like the old Google link). On the iPad HOME-SCREEN app that link used to stay inside the app window
 // (same site, inside the app's scope "/"), so the PDF filled the screen with no Share, Print or Back: a dead end .
 // Now the app lives at /k/ (manifest start_url + scope = /k/), so /pdf/... is OUTSIDE the app's scope and iOS opens it in its in-app
 // Safari sheet (Done + Share -> Open in Jadens) which shares this app's sign-in. An icon added before this change still has scope "/":
 // there, and whenever the upload failed, the PDF opens in an in-app viewer with a big Back button instead (never a dead end).
 var PDF_REFRESH_MS=25*60*1000; // the Worker keeps a label PDF for 30 min; refresh the link before it expires
 function standalone(){try{return navigator.standalone===true||matchMedia('(display-mode: standalone)').matches||matchMedia('(display-mode: fullscreen)').matches;}catch(e){return false;}}
 function newScope(){return location.pathname.indexOf('/k/')===0;}
 function oldIcon(){return standalone()&&!newScope();}
 var pdfDone=typeof WeakSet==='function'?new WeakSet():null;
 function pdfUpload(a,blobUrl,name){a.dataset.pdf='wait';
  fetch(blobUrl).then(function(r){return r.arrayBuffer();}).then(function(buf){return fetch('/pdf',{method:'POST',credentials:'same-origin',redirect:'manual',cache:'no-store',headers:{'Content-Type':'application/pdf','X-KRS-Kitchen':'1','X-KRS-File':name.replace(/[^A-Za-z0-9._-]/g,'')},body:buf});})
  .then(function(r){return r.ok?r.json():null;}).then(function(j){if(!a.isConnected||a.href!==blobUrl)return;
   if(j&&j.ok&&/^\/pdf\/[0-9a-f]{32}\//.test(j.url)){a.href=j.url;a.removeAttribute('download');a.dataset.hosted='1';a.dataset.pdf='ready';var hint=document.getElementById('krs-pdf-wait');if(hint)hint.remove();
    setTimeout(function(){if(a.isConnected&&a.dataset.pdf==='ready'){a.href=blobUrl;a.dataset.hosted='';pdfUpload(a,blobUrl,name);}},PDF_REFRESH_MS);}
   else a.dataset.pdf='failed';})
  .catch(function(){if(a.isConnected&&a.href===blobUrl)a.dataset.pdf='failed';/* offline or signed out: the in-app viewer is used */});}
 function pdfLink(a){if(!a||!pdfDone||pdfDone.has(a)||!/^blob:/.test(a.href))return;pdfDone.add(a);a.dataset.blob=a.href;
  pdfUpload(a,a.href,(a.dataset&&a.dataset.file)||a.getAttribute('download')||'KRS-label.pdf');
  if(oldIcon()&&!document.getElementById('krs-readd-hint')){var row=a.closest('.row')||a,h=document.createElement('p');h.id='krs-readd-hint';h.className='notice';
   h.textContent='One-time fix so Print labels opens Share \u2192 Open in Jadens: this home-screen icon is out of date. Delete the KRS Kitchen icon, open kitchen.example.com/k/ in Safari, then tap Share \u2192 Add to Home Screen. (Check nothing is waiting to send first.) Until then Print labels shows the PDF here with a Back button.';
   row.parentNode.insertBefore(h,row.nextSibling);}}
 function pdfScan(){var a=document.getElementById('open-pdf-main');if(a)pdfLink(a);}
 function pdfViewer(src,why){var v=document.getElementById('krs-pdf-viewer');if(v)v.remove();
  v=document.createElement('div');v.id='krs-pdf-viewer';v.setAttribute('role','dialog');v.setAttribute('aria-label','Label PDF');
  v.style.cssText='position:fixed;left:0;top:0;right:0;bottom:0;z-index:2147483647;background:#000;display:flex;flex-direction:column';
  var bar=document.createElement('div');bar.style.cssText='display:flex;gap:12px;align-items:center;padding:calc(env(safe-area-inset-top, 0px) + 10px) 14px 10px;background:#111;border-bottom:3px solid #f7b733';
  var back=document.createElement('button');back.type='button';back.id='krs-pdf-back';back.textContent='\u2190 Back to app';
  back.style.cssText='flex:none;font:700 19px -apple-system,system-ui,sans-serif;min-height:52px;padding:0 22px;border-radius:26px;border:0;background:#f7b733;color:#000';
  back.onclick=function(){v.remove();};
  var msg=document.createElement('p');msg.id='krs-pdf-msg';msg.style.cssText='margin:0;flex:1;color:#f7b733;font:15px/1.3 -apple-system,system-ui,sans-serif';
  msg.textContent=why==='old'?'Share \u2192 Jadens can\u2019t open from this older home-screen icon. One-time fix: delete the icon, open kitchen.example.com/k/ in Safari, tap Share \u2192 Add to Home Screen.':'Can\u2019t reach the kitchen server, so Share \u2192 Jadens isn\u2019t available right now. Go back and use Browser print, or reconnect and tap Reprint.';
  bar.appendChild(back);bar.appendChild(msg);
  var f=document.createElement('iframe');f.id='krs-pdf-frame';f.title='Label PDF';f.src=src;f.style.cssText='flex:1;width:100%;border:0;background:#fff';
  v.appendChild(bar);v.appendChild(f);document.body.appendChild(v);try{back.focus();}catch(e){}}
 window.KRS_HOSTED.pdfViewer=pdfViewer;
 document.addEventListener('click',function(e){var a=e.target&&e.target.closest?e.target.closest('#open-pdf-main'):null;if(!a)return;
  var st=a.dataset.pdf||'',blob=a.dataset.blob||a.href;
  if(oldIcon()){e.preventDefault();pdfViewer(blob,'old');return;}
  if(st==='wait'){e.preventDefault();if(!document.getElementById('krs-pdf-wait')){var w=document.createElement('p');w.id='krs-pdf-wait';w.className='hint';w.textContent='Getting the label ready\u2026 tap Print labels again in a second.';var row=a.closest('.row')||a;row.parentNode.insertBefore(w,row.nextSibling);}return;}
  if(st==='failed'&&standalone()){e.preventDefault();pdfViewer(blob,'offline');return;}
  /* ready: the link opens /pdf/... (home-screen app: iOS in-app Safari sheet with Done + Share; Safari tab: a new tab). failed in a Safari tab: the blob link opens a new tab. */
 },true);
 if(typeof MutationObserver==='function')document.addEventListener('DOMContentLoaded',function(){new MutationObserver(pdfScan).observe(document.body,{childList:true,subtree:true});pdfScan();});
if('serviceWorker' in navigator)window.addEventListener('load',function(){navigator.serviceWorker.register('/sw.js',{scope:'/',updateViaCache:'none'}).then(function(g){try{var u=g.update();if(u&&u.catch)u.catch(function(){});}catch(e){}}).catch(function(){});setTimeout(checkBuild,1500);});
})();
