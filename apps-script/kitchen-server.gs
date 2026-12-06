/** KRS kitchen web API. Add alongside v3 core + photos; never writes Scan Station.
 * All writers share a script lock. Journal + Scan Log request markers make retries safe.
 * Kitchen Events are append-only in the existing 20-column Scan Log schema.
 */
var KITCHEN = {requests:'Kitchen Requests', upcs:'Kitchen UPCs', stock:'Kitchen Stock', lots:'Kitchen Lot Codes', employees:'Kitchen Employees', clock:'Kitchen Time Clock', version:'kitchen-2'};
var K_NEW = {
  'CREATE-BUCKET':['BUCKET'], 'BUCKET-OUT-COMBINE':['BUCKET'], 'COMBINE-BUCKET':['BUCKET'],
  'SPLIT-BUCKET':['BUCKET'], 'RETURN-TO-STOCK':['FINISHED'], 'WASTE':['BATCH','BUCKET','FINISHED','CARTON','INGLOT','PKGLOT'],
  'CORRECT-SCAN':['BATCH','BUCKET','FINISHED','CARTON','INGLOT','PKGLOT'],
  'PRINT-LABEL':['BATCH','BUCKET','FINISHED','CARTON','INGLOT','PKGLOT'],
  'HOLD-LOT':['BATCH','BUCKET','FINISHED','CARTON','INGLOT','PKGLOT'],
  'RELEASE-LOT':['BATCH','BUCKET','FINISHED','CARTON','INGLOT','PKGLOT']
};

/** TEST MODE: the same code runs against a parallel set of "TEST ..." tabs and a separate TEST Drive folder.
 *  kitchenMode_(o) runs first in every client-facing RPC and sets BOTH directions every time (Apps Script resets globals per
 *  call, but nothing here relies on that). Real tabs are never written while KMODE.test is on, and test tabs are never
 *  read while it is off. Shared read-only sources: Products & Limits, Tare Table, Action Codes, Kitchen UPCs, Kitchen Employees, invoice vendors.
 *  Test codes cannot collide with real ones: client prefix TST (batches, buckets, finished lots) and lot dates shifted +50 years (ING-76MMDD-NN). */
var KREAL = {log:'Scan Log', ing:'Ingredients Received', pkg:'Packaging Received', dev:'Deviations', batches:'Batch Register', att:'Attachments',
  requests:'Kitchen Requests', stock:'Kitchen Stock', lots:'Kitchen Lot Codes', clock:'Kitchen Time Clock', edit:'Receiving Edit History', voidlog:'Scan Void Log', pending:'Pending Receipts', batchEdit:'Batch Edit History', prodtime:'Production Time', bottleHold:'Bottling Holds', ingDef:'Ingredient Defaults', client:'KRS'};
var KTEST = {log:'TEST Scan Log', ing:'TEST Ingredients Received', pkg:'TEST Packaging Received', dev:'TEST Deviations', batches:'TEST Batch Register', att:'TEST Attachments',
  requests:'TEST Kitchen Requests', stock:'TEST Kitchen Stock', lots:'TEST Kitchen Lot Codes', clock:'TEST Kitchen Time Clock', edit:'TEST Receiving Edit History', voidlog:'TEST Scan Void Log', pending:'TEST Pending Receipts', batchEdit:'TEST Batch Edit History', prodtime:'TEST Production Time', bottleHold:'TEST Bottling Holds', ingDef:'TEST Ingredient Defaults', client:'TST'};
var KMODE = {test:false};
var KTEST_ROOT = {prop:'KRS_PHOTO_ROOT_ID_TEST', folder:'KRS Scan Log Photos TEST'};
function kitchenMode_(o) {
  var t=!!(o&&typeof o==='object'&&o.testMode===true), m=t?KTEST:KREAL;
  KMODE.test=t;
  CFG.log=m.log; CFG.ing=m.ing; CFG.pkg=m.pkg; CFG.dev=m.dev; CFG.batches=m.batches; CFG.defaultClient=m.client;
  KITCHEN.requests=m.requests; KITCHEN.stock=m.stock; KITCHEN.lots=m.lots; KITCHEN.clock=m.clock;
  if(typeof PHOTO!=='undefined'){PHOTO.tab=m.att;PHOTO.types.ING.sheet=m.ing;PHOTO.types.PKG.sheet=m.pkg;}
  if(typeof RECEIVE_EDIT!=='undefined')RECEIVE_EDIT.sheet=m.edit;
  KVOID.sheet=m.voidlog;
  CFG.batchEdit=m.batchEdit; CFG.prodtime=m.prodtime; CFG.bottleHold=m.bottleHold; CFG.ingDef=m.ingDef;
  kitchenEnsureProdTime_(photoSS_());
  kitchenEnsureBottleHold_(photoSS_());
  kitchenEnsureIngredientDefaults_(photoSS_());
  if(t)kitchenEnsureTestTabs_(photoSS_());
  return t;
}
/** Test tabs copy only the header rows of their real twin. No real data is ever copied. */
function kitchenEnsureTestTabs_(ss) {
  [['log',1],['ing',1],['pkg',1],['dev',1],['batches',4],['att',1]].forEach(function(p){
    var name=KTEST[p[0]];
    if(name.indexOf('TEST ')!==0)throw new Error('Test tab names must start with TEST.');
    if(ss.getSheetByName(name))return;
    var src=ss.getSheetByName(KREAL[p[0]]), dst=ss.insertSheet(name);
    if(src&&src.getLastColumn()>0)src.getRange(1,1,p[1],src.getLastColumn()).copyTo(dst.getRange(1,1));
    if(dst.setTabColor)dst.setTabColor('#e6007e');
  });
  kitchenTable_(ss,KTEST.requests,['Request ID','Status','Plan JSON','Result JSON','Updated']);
  kitchenTable_(ss,KTEST.lots,['Bottle date code (plain text)','Product code','Size (1, 2, 8)','Finished lot']);
  kitchenTable_(ss,KTEST.stock,['Timestamp','Finished lot','Bottle change','Reason','Request ID']);
  kitchenTable_(ss,KTEST.batchEdit,BATCH_EDIT.headers);
  kitchenTable_(ss,KTEST.bottleHold,BOTTLE_HOLD.headers);
  kitchenEnsurePendingReceipts_(ss);
  kitchenEnsureProdTime_(ss);
  kitchenEnsureBottleHold_(ss);
  kitchenEnsureIngredientDefaults_(ss);
}
/** VOID: a scan is never deleted. Scan Void Log keeps the original row, who/when/why; the Scan Log row is marked VOIDED and the
 *  app (and the sheet formulas that count by Action) stop counting it. */
var KVOID = {
  sheet:'Scan Void Log',
  headers:['Voided (Central)','Void ID','Scan Log entry #','Save group (request ID)','Original action','Code','Original row (JSON)','Reason','Voided by (initials)','Duty officer','Later scans that used it','Status'],
  blocked:['HOLD-LOT','RELEASE-LOT','DEVIATION','DEVIATION-ACTION','DEVIATION-DISPOSITION','DEVIATION-CLOSE','CORRECT-SCAN'],
  creates:{'RECEIVE':1,'RECEIVE-PACKAGING':1,'CREATE-BUCKET':1,'COMBINE-BUCKET':1,'BOTTLING-DONE':1,'RECEIVE-COPACK':1}
};
function kitchenVoidRows_(ss) {
  var sh=ss.getSheetByName(KVOID.sheet);
  return sh?kitchenRows_(sh,KVOID.headers.length):[];
}
function kitchenVoidSet_(ss) {
  var set={entries:{},codes:{}};
  kitchenVoidRows_(ss).forEach(function(r){
    var n=Number(r[2]);if(!n)return;
    set.entries[n]={time:r[0],voidId:String(r[1]),action:String(r[4]),code:String(r[5]),reason:String(r[7]),by:String(r[8]),duty:String(r[9])};
    if(KVOID.creates.hasOwnProperty(String(r[4])))set.codes[String(r[5]).toUpperCase()]=true;
  });
  return set;
}
function kitchenIsVoided_(set,r) { return !!set.entries[Number(r[19])]||String(r[2]).indexOf('VOIDED ')===0; }
function kitchenAssertNotVoided_(ss,lot) {
  if(kitchenVoidSet_(ss).codes[String(lot).toUpperCase()])throw new Error(lot+' was voided. It cannot be used, edited or reprinted.');
}
function kitchenPage_() {
  var output=typeof KITCHEN_HTML==='string'?HtmlService.createHtmlOutput(KITCHEN_HTML):HtmlService.createHtmlOutputFromFile('kitchen-app');
  // HtmlOutput.addMetaTag allowlist (Google docs): viewport, apple-mobile-web-app-capable, mobile-web-app-capable.
  return output.setTitle('KRS Kitchen')
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    .addMetaTag('apple-mobile-web-app-capable','yes')
    .addMetaTag('mobile-web-app-capable','yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
/** Per-request read cache for the Scan Log only. One RPC used to read the whole log 3-5 times; now once. Each call still gets its own copy
 *  of the rows (callers may edit them). Any write to the log bumps KMEMO.gen (post, void, bucket-count edit), the row count is part of the key,
 *  and an entry never lives longer than 5 s, so a stale read is not possible inside one request. */
var KMEMO = {gen:0, key:'', t:0, rows:null, width:0};
/** Save speed (2026-11-19): the invoice-column header check (invoice-email.gs) used 11 single-cell reads per receiving tab and ran twice per
 *  receive. Now one 11-cell read per tab, at most once per server call; the original still does any missing-header writes. */
var KINV_DONE = {};
if(typeof kitchenEnsureInvoiceColumns_==='function')kitchenEnsureInvoiceColumns_ = (function(orig){return function(ss){
  var key=(ss&&ss.getId?ss.getId():'')+'|'+CFG.ing+'|'+CFG.pkg; if(KINV_DONE[key]) return;
  var missing=[CFG.ing,CFG.pkg].some(function(name){var sh=ss.getSheetByName(name);if(!sh)return false;
    return sh.getRange(1,RECEIVE_COL.reference,1,11).getValues()[0].some(function(v){return !String(v).trim();});});
  if(missing||!ss.getSheetByName(INVOICE_EMAIL.vendors)) orig(ss);
  KINV_DONE[key]=1;
};})(kitchenEnsureInvoiceColumns_);
/** First empty Scan Log row from a fresh memo (same row count + generation) instead of another full column read. */
function kitchenLogFirstEmpty_(log) {
  if(KMEMO.rows && KMEMO.key===log.getLastRow()+'|'+KMEMO.gen && Date.now()-KMEMO.t<5000) return KMEMO.rows.length+2;
  return firstEmptyRow_(log);
}
/** After kitchenPost appends rows right after the memoized ones, read back ONLY the new rows (exact sheet values) and extend the memo,
 *  so side effects in the same request (batch status, totals) do not re-read the whole log. Otherwise the memo is dropped. */
function kitchenMemoAppend_(log, first, n, prevKey) {
  var fresh = KMEMO.rows && KMEMO.key===prevKey && KMEMO.width>=20 && Date.now()-KMEMO.t<5000 && first===KMEMO.rows.length+2;
  KMEMO.gen++;
  if(!fresh) { KMEMO.rows=null; return; }
  var add=log.getRange(first,1,n,KMEMO.width).getValues();
  KMEMO.rows=KMEMO.rows.concat(add); KMEMO.key=log.getLastRow()+'|'+KMEMO.gen; KMEMO.t=Date.now();
}
function kitchenRows_(sh, width) {
  var memo = !!sh && sh.getLastRow && String(sh.getName?sh.getName():sh.name)===CFG.log, key = '';
  if(memo) {
    key = sh.getLastRow()+'|'+KMEMO.gen;
    if(KMEMO.rows && KMEMO.key===key && KMEMO.width>=width && Date.now()-KMEMO.t<5000) return KMEMO.rows.map(function(r){return r.slice(0,width);});
  }
  var last = sh ? firstEmptyRow_(sh)-1 : 0;
  var out = last < 2 ? [] : sh.getRange(2,1,last-1,width).getValues();
  if(memo && !(KMEMO.rows && KMEMO.key===key && KMEMO.width>width && Date.now()-KMEMO.t<5000)) { KMEMO.key=key; KMEMO.width=width; KMEMO.t=Date.now(); KMEMO.rows=out.map(function(r){return r.slice();}); }
  return out;
}
function kitchenTable_(ss,name,headers) {
  var sh=ss.getSheetByName(name);
  if(!sh) { sh=ss.insertSheet(name); sh.getRange(1,1,1,headers.length).setValues([headers]); if(name.indexOf('TEST ')===0&&sh.setTabColor)sh.setTabColor('#e6007e'); }
  return sh;
}

var PENDING_RECEIPT_HEADERS=['Status','Pending ID','Type','Date','Supplier','Invoice #','Invoice date','Item','SKU','Brand','Pack','Qty','Qty unit','Ordered weight (lb)','Line total ($)','Notes','Lot ID','Confirmed','Source'];
/** Headers only. Never seeds invoice lines; those are written to the live tab when a shipment is preloaded. */
function kitchenEnsurePendingReceipts_(ss) {
  var name=KMODE.test?KTEST.pending:KREAL.pending;
  if(KMODE.test&&name.indexOf('TEST ')!==0)throw new Error('Test tab names must start with TEST.');
  kitchenTable_(ss,name,PENDING_RECEIPT_HEADERS);
}
function kitchenPendingSheet_(ss) {
  kitchenEnsurePendingReceipts_(ss);
  return ss.getSheetByName(KMODE.test?KTEST.pending:KREAL.pending);
}
function kitchenPendingDate_(v) {
  if(v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v,'America/Chicago','yyyy-MM-dd');
  var s=String(v==null?'':v).trim(), m=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if(m) return m[3]+'-'+('0'+m[1]).slice(-2)+'-'+('0'+m[2]).slice(-2);
  return s.slice(0,10);
}
/** Read-only list of still-open preloaded receipt lines for the current mode's tab. */
function kitchenPendingList_(ss) {
  var sh=kitchenPendingSheet_(ss), rows=kitchenRows_(sh,PENDING_RECEIPT_HEADERS.length), out=[];
  rows.forEach(function(r){
    if(String(r[0]).toUpperCase()!=='PENDING')return;
    var id=String(r[1]).trim(), type=String(r[2]).toUpperCase().trim();
    if(!id||(type!=='ING'&&type!=='PKG'))return;
    out.push({id:id,type:type,date:String(r[3]).trim(),supplier:String(r[4]).trim(),invoice:String(r[5]).trim(),invoiceDate:String(r[6]).trim(),item:String(r[7]).trim(),sku:String(r[8]).trim(),brand:String(r[9]).trim(),pack:String(r[10]).trim(),qty:r[11]===''||r[11]===null?'':Number(r[11])||String(r[11]).trim(),qtyUnit:String(r[12]).trim(),orderedWeight:r[13]===''||r[13]===null?'':Number(r[13])||String(r[13]).trim(),lineTotal:r[14]===''||r[14]===null?'':Number(r[14])||String(r[14]).trim(),notes:String(r[15]).trim()});
  });
  return out;
}
/** After a receive posts, mark the matching preloaded line RECEIVED and copy known price / ordered weight onto the lot row. Idempotent. */
function kitchenCompletePending_(ss,data,code) {
  var sh=kitchenPendingSheet_(ss), rows=kitchenRows_(sh,PENDING_RECEIPT_HEADERS.length);
  var type=String(code).indexOf('PKG-')===0?'PKG':'ING';
  var want=String((data&&data.pendingId)||'').trim().toUpperCase();
  var invoice=String((data&&data.invoice)||'').trim().toLowerCase();
  var sku=String((data&&data.sku)||'').trim().toLowerCase();
  var item=String((data&&data.item)||'').trim().toLowerCase();
  var hit=-1, i, status, id, rowType, rowInv, rowSku, rowItem, rowLot;
  for(i=0;i<rows.length;i++){
    status=String(rows[i][0]).toUpperCase();
    id=String(rows[i][1]).trim();
    rowType=String(rows[i][2]).toUpperCase().trim();
    rowInv=String(rows[i][5]).trim().toLowerCase();
    rowSku=String(rows[i][8]).trim().toLowerCase();
    rowItem=String(rows[i][7]).trim().toLowerCase();
    rowLot=String(rows[i][16]).trim();
    if(want){
      if(id.toUpperCase()!==want)continue;
      if(status==='RECEIVED'&&rowLot&&rowLot!==String(code))return; // already confirmed as a different lot
      hit=i;break;
    }
    if(status!=='PENDING'||rowType!==type)continue;
    if(invoice&&rowInv===invoice&&((sku&&rowSku===sku)||(!sku&&item&&rowItem===item))){hit=i;break;}
  }
  if(hit<0)return;
  var row=hit+2, curLot=String(sh.getRange(row,17).getValue()).trim(), curStatus=String(sh.getRange(row,1).getValue()).toUpperCase();
  if(curStatus==='RECEIVED'&&curLot&&curLot!==String(code))return;
  sh.getRange(row,1).setValue('RECEIVED');
  sh.getRange(row,17).setNumberFormat('@').setValue(kitchenSafe_(String(code)));
  if(!String(sh.getRange(row,18).getValue()).trim())sh.getRange(row,18).setValue(new Date());
  var recv=ss.getSheetByName(type==='PKG'?CFG.pkg:CFG.ing), rr=recv?findInCol_(recv,1,code):0;
  if(!rr)return;
  var ordered=sh.getRange(row,14).getValue(), paid=sh.getRange(row,15).getValue(), invDate=String(sh.getRange(row,7).getDisplayValue()||sh.getRange(row,7).getValue()||'').trim();
  if(type==='ING'){
    if(ordered!==''&&ordered!==null&&!String(recv.getRange(rr,9).getValue()).trim())recv.getRange(rr,9).setValue(ordered);
    if(paid!==''&&paid!==null&&!String(recv.getRange(rr,12).getValue()).trim())recv.getRange(rr,12).setValue(paid);
    if(invDate&&!String(recv.getRange(rr,30).getValue()).trim())recv.getRange(rr,30).setNumberFormat('@').setValue(kitchenSafe_(invDate));
  }
}
/** Run once in the bound editor. No PA values or UPCs are guessed. */
function kitchenSetup() {
  var ss=SpreadsheetApp.getActive();
  PropertiesService.getScriptProperties().setProperty('KRS_SS_ID',ss.getId());
  kitchenTable_(ss,KITCHEN.requests,['Request ID','Status','Plan JSON','Result JSON','Updated']);
  kitchenTable_(ss,KITCHEN.upcs,['UPC (plain text)','Product code','Size (1, 2, 8)']);
  ss.getSheetByName(KITCHEN.upcs).getRange('A2:A').setNumberFormat('@');
  kitchenTable_(ss,KITCHEN.lots,['Bottle date code (plain text)','Product code','Size (1, 2, 8)','Finished lot']);
  ss.getSheetByName(KITCHEN.lots).getRange('A2:A').setNumberFormat('@');
  kitchenTable_(ss,KITCHEN.stock,['Timestamp','Finished lot','Bottle change','Reason','Request ID']);
  var a=ss.getSheetByName(CFG.actions);
  Object.keys(K_NEW).forEach(function(code){
    if(!findInCol_(a,1,code)) a.getRange(firstEmptyRow_(a),1,1,3).setValues([[code,'Kitchen UI',K_NEW[code].join(' / ')]]);
  });
  kitchenEnsureClockSheets_(ss);
  kitchenEnsureInvoiceColumns_(ss);
  kitchenEnsurePendingReceipts_(ss);
  kitchenTable_(ss,KVOID.sheet,KVOID.headers);
  kitchenEnsureProdTime_(ss);
  return 'Kitchen ready. Configure Kitchen UPCs before returns; verify PA values in Products & Limits O:Q. Redeploy a new web-app version.';
}
function kitchenEnsureClockSheets_(ss) {
  var emp=kitchenTable_(ss,KITCHEN.employees,['Employee','Active','Added']);
  var seed=['Employee One','Employee Two'];
  if(emp.getLastRow()<2){
    var now=new Date(), rows=seed.map(function(n){return [n,'YES',now];});
    emp.getRange(2,1,rows.length,3).setValues(rows);
  } else {
    seed.forEach(function(n){
      if(!findInCol_(emp,1,n)) emp.getRange(firstEmptyRow_(emp),1,1,3).setValues([[n,'YES',new Date()]]);
    });
  }
  kitchenTable_(ss,KITCHEN.clock,['Timestamp','Employee','Direction','Duty Officer','Request ID']);
}
function kitchenEmployees_(ss) {
  kitchenEnsureClockSheets_(ss);
  var rows=kitchenRows_(ss.getSheetByName(KITCHEN.employees),3);
  return rows.filter(function(r){return String(r[0]).trim()&&String(r[1]).toUpperCase()!=='NO';})
    .map(function(r){return String(r[0]).trim();});
}
/** Last unpaired IN per employee (most recent event wins). */
function kitchenClockedIn_(ss) {
  kitchenEnsureClockSheets_(ss);
  var rows=kitchenRows_(ss.getSheetByName(KITCHEN.clock),5), state={};
  rows.forEach(function(r){
    var name=String(r[1]).trim(), dir=String(r[2]).toUpperCase();
    if(!name)return;
    if(dir==='IN')state[name]=true; else if(dir==='OUT')state[name]=false;
  });
  return Object.keys(state).filter(function(k){return state[k];}).sort();
}
function kitchenAddEmployee(o) {
  o=o||{};kitchenMode_(o);
  if(KMODE.test)throw new Error('Adding an employee changes the real list. Turn Test mode off first.');
  var name=kitchenText_(o.name,80);
  if(!name||name.length<2)throw new Error('Enter the employee full name.');
  if(!/^[A-Za-z][A-Za-z .'-]{1,79}$/.test(name))throw new Error('Use letters for the employee name.');
  var pretty=name.replace(/\s+/g,' ').trim().replace(/\b([a-z])/g,function(m,c){return c.toUpperCase();});
  var lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    var ss=photoSS_();
    kitchenEnsureClockSheets_(ss);
    var emp=ss.getSheetByName(KITCHEN.employees);
    var rows=kitchenRows_(emp,3), hit=0, i;
    for(i=0;i<rows.length;i++){
      if(String(rows[i][0]).trim().toLowerCase()===pretty.toLowerCase()){hit=i+2;break;}
    }
    if(hit){
      emp.getRange(hit,2).setValue('YES');
      return {ok:true,employees:kitchenEmployees_(ss),clockedIn:kitchenClockedIn_(ss),message:String(emp.getRange(hit,1).getValue())+' is already on the list.'};
    }
    emp.getRange(firstEmptyRow_(emp),1,1,3).setValues([[pretty,'YES',new Date()]]);
    return {ok:true,employees:kitchenEmployees_(ss),clockedIn:kitchenClockedIn_(ss),message:'Added '+pretty+'.'};
  } finally {lock.releaseLock();}
}
function kitchenClock(o) {
  o=o||{};kitchenMode_(o);
  var id=kitchenText_(o.requestId,80);
  if(!/^[A-Za-z0-9-]{16,80}$/.test(id))throw new Error('Missing request ID. Reload the kitchen page.');
  var name=kitchenText_(o.employee,80);
  var dir=kitchenCode_(o.direction);
  if(dir!=='IN'&&dir!=='OUT')throw new Error('Choose Clock In or Clock Out.');
  if(!name)throw new Error('Select an employee.');
  var initials=kitchenCode_(o.initials||'');
  if(initials&&!/^[A-Z0-9]{1,6}$/.test(initials))initials='';
  var lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    var ss=photoSS_();
    kitchenEnsureClockSheets_(ss);
    var emp=ss.getSheetByName(KITCHEN.employees);
    var known=kitchenEmployees_(ss), match='';
    known.forEach(function(n){if(n.toLowerCase()===name.toLowerCase())match=n;});
    if(!match)throw new Error('Unknown employee. Add them first.');
    name=match;
    var clock=ss.getSheetByName(KITCHEN.clock);
    var existing=findInCol_(clock,5,id);
    if(existing){
      return {ok:true,employees:kitchenEmployees_(ss),clockedIn:kitchenClockedIn_(ss),message:'Already recorded.',direction:String(clock.getRange(existing,3).getValue())};
    }
    var inNow=kitchenClockedIn_(ss).indexOf(name)>=0;
    if(dir==='IN'&&inNow)throw new Error(name+' is already clocked in.');
    if(dir==='OUT'&&!inNow)throw new Error(name+' is not clocked in.');
    var row=firstEmptyRow_(clock);
    clock.getRange(row,1,1,5).setValues([[new Date(),name,dir,initials||'',id]]);
    clock.getRange(row,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    var msg=name+(dir==='IN'?' clocked IN.':' clocked OUT.');
    return {ok:true,employees:kitchenEmployees_(ss),clockedIn:kitchenClockedIn_(ss),message:msg,direction:dir};
  } finally {lock.releaseLock();}
}
function kitchenText_(x,max) {
  var s=String(x===undefined||x===null?'':x).trim();
  if(s.length>(max||500)) throw new Error('Text is too long.');
  return s;
}
function kitchenCode_(x) { return kitchenText_(x,80).toUpperCase(); }
function kitchenPositive_(x,label,integer) {
  if(!/^(\d+(\.\d*)?|\.\d+)$/.test(String(x))) throw new Error(label+' must be a positive number.');
  var n=Number(x);
  if(!isFinite(n)||n<=0||(integer&&Math.floor(n)!==n)) throw new Error(label+' must be '+(integer?'a positive whole number.':'positive.'));
  return n;
}
function kitchenSafe_(s) { return typeof s==='string'&&/^[=+@\-]/.test(s) ? "'"+s : s; }
function kitchenProducts_(ss) {
  // Identify product rows by exact code + client, not by a fixed list of flavors.
  var sh=ss.getSheetByName(CFG.products);
  return sh.getRange(5,1,Math.max(1,sh.getLastRow()-4),17).getValues().filter(function(r){
    return /^[A-Z]{2,4}$/.test(String(r[0]))&&String(r[1])===KREAL.client&&String(r[0])!=='MASH';
  }).map(function(r){return {code:String(r[0]),name:String(r[2]),cook:kitchenTempValue_(r[14]),hold:kitchenTempValue_(r[15]),fill:kitchenTempValue_(r[16]),pa:String(r[8]||''),ph:r[5]||''};});
}
function kitchenTempValue_(n){return n!==''&&n!==null&&isFinite(Number(n))&&Number(n)>0?Number(n):null;}
function kitchenBootstrap(o) {
  kitchenMode_(o);
  var ss=photoSS_();
  if(!ss.getSheetByName(KITCHEN.requests)) throw new Error('Run kitchenSetup once in Apps Script, then redeploy.');
  var batches=ss.getSheetByName(CFG.batches).getRange(5,1,Math.max(1,ss.getSheetByName(CFG.batches).getLastRow()-4),4).getDisplayValues()
    .filter(function(r){return RX.BATCH.test(r[0]);}).map(function(r){return {code:r[0],product:r[3],kind:r[2]};});
  var tare=ss.getSheetByName(CFG.tare), containers=[];
  if(tare.getLastRow()>1) tare.getRange(2,1,tare.getLastRow()-1,3).getValues().forEach(function(r){
    if(r[0]&&r[2]!==''&&isFinite(Number(r[2]))) containers.push({code:String(r[0]),tare:Number(r[2])});
  });
  kitchenEnsureClockSheets_(ss);
  kitchenEnsureInvoiceColumns_(ss);
  kitchenEnsurePendingReceipts_(ss);
  return {version:KITCHEN.version,products:kitchenProducts_(ss),batches:batches,containers:containers,
    url:ScriptApp.getService().getUrl(),recent:kitchenRecent_(),zone:'America/Chicago',testMode:KMODE.test,
    employees:kitchenEmployees_(ss),clockedIn:kitchenClockedIn_(ss),pendingReceipts:kitchenPendingList_(ss),
    blendSources:kitchenBottlingSources_(ss),phTargets:kitchenPhTargets_(ss),productionOpen:kitchenOpenProduction_(ss),bottlingHolds:kitchenOpenBottlingHolds_(ss),openDeviations:kitchenOpenDeviationsNow_(ss)};
}
function kitchenRecent(o) { kitchenMode_(o); return kitchenRecent_(); }
/** READ-ONLY: mash batches and their buckets from recent Bucket → in-house blend entries, newest first.
 *  Uses the current mode's Scan Log only (TEST entries stay in test mode). Does not write anything.
 *  Batch comes from the row's linked batch when present, otherwise from the bucket barcode. */
function kitchenBottlingSources(o) {
  kitchenMode_(o);
  return kitchenBottlingSources_(photoSS_());
}
function kitchenBottlingSources_(ss) {
  var set=kitchenVoidSet_(ss);
  var rows=kitchenLogRows_(ss);
  var seen={}, batches=[], batchSheet=ss.getSheetByName(CFG.batches);
  function productOf(code){
    var hit=batchSheet?findInCol_(batchSheet,1,code):0;
    var p=hit?String(batchSheet.getRange(hit,4).getDisplayValue()||''):'';
    return p||'MASH';
  }
  function fmt(v){
    if(!v) return '';
    try { return Utilities.formatDate(v instanceof Date?v:new Date(v),'America/Chicago','MM/dd HH:mm'); }
    catch(e){ return String(v); }
  }
  for(var i=rows.length-1;i>=0;i--){
    var r=rows[i];
    if(String(r[2])!=='BUCKET-OUT-BLEND') continue;
    if(kitchenIsVoided_(set,r)) continue;
    var bucket=String(r[3]||'').trim().toUpperCase();
    if(!RX.BUCKET.test(bucket)) continue;
    var batch=String(r[13]||'').trim().toUpperCase()||kitchenBase_(bucket);
    if(!RX.BATCH.test(batch)) continue;
    var b=seen[batch];
    if(!b){ b=seen[batch]={code:batch,product:productOf(batch),time:fmt(r[0]),buckets:[]}; batches.push(b); }
    if(b.buckets.some(function(k){return k.code===bucket;})) continue;
    var data=kitchenData_(r);
    b.buckets.push({code:bucket,time:fmt(r[0]),emptied:data.emptied===true});
  }
  return {batches:batches,testMode:KMODE.test};
}
function kitchenRecent_() {
  var ss=photoSS_(), set=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(set,r);});
  return rows.slice(-5).reverse().map(function(r){var it={id:r[19],time:Utilities.formatDate(r[0], 'America/Chicago','MM/dd HH:mm'),action:String(r[2]),code:String(r[3]),notes:String(r[17])};kitchenHistoryExtra_(it,r);return it;});
}
/** READ-ONLY label lookup for the 4x2 label text. Writes nothing and logs nothing; reprints never create a record. */
function kitchenLabelInfo(o) {
  kitchenMode_(o);
  var list=(o&&Array.isArray(o.codes))?o.codes:[o&&o.code];
  if(list.length<1||list.length>20) throw new Error('Look up 1-20 codes at a time.');
  return kitchenLabelInfo_(photoSS_(),list,true);
}
/** Shared by kitchenLabelInfo and the history reads. Reads only Ingredients/Packaging Received, Batch Register and Products & Limits. */
function kitchenLabelInfo_(ss,list,withBucket) {
  var products=null, logCache={};
  function productName(code){
    if(String(code).toUpperCase()==='MASH') return 'Mash';
    if(!products) products=kitchenProducts_(ss);
    var p=products.filter(function(x){return x.code===String(code).toUpperCase();})[0];
    return p?p.name:String(code);
  }
  var kinds={BATCH:'Batch',BUCKET:'Bucket',FINISHED:'Finished lot',CARTON:'Carton',INGLOT:'Ingredient lot',PKGLOT:'Packaging lot'};
  return list.map(function(raw){
    var code=String(raw||'').trim().toUpperCase().slice(0,40), type=codeType_(code), name='', quantity='';
    if(!type) { var po={code:code,type:'',kind:'',name:''}; if(withBucket&&kitchenIsCopackCode_(code)){var pe=kitchenLabelEventDate_(ss,code,'COPACK',logCache);if(pe)po.eventDate=pe;} return po; }
    try {
      if(type==='INGLOT'||type==='PKGLOT') {
        var sh=ss.getSheetByName(type==='INGLOT'?CFG.ing:CFG.pkg), r=findInCol_(sh,1,code);
        if(r){name=String(sh.getRange(r,5).getDisplayValue()||'');quantity=String(sh.getRange(r,type==='INGLOT'?8:10).getDisplayValue()||'');}
      } else if(type==='BATCH'||type==='BUCKET') {
        var bsh=ss.getSheetByName(CFG.batches), br=findInCol_(bsh,1,kitchenBase_(code));
        if(br) { var pv=String(bsh.getRange(br,4).getDisplayValue()||''); name=pv?productName(pv):''; }
      } else {
        var parts=code.split('-'); name=productName(parts[1])+' '+parts[2]+' oz';
      }
    } catch(e) { name=''; }
    var out={code:code,type:type,kind:kinds[type],name:String(name).slice(0,80),quantity:quantity};
    if(withBucket&&type==='BUCKET') { var bx=kitchenBucketLabelExtra_(ss,code,logCache); for(var bk in bx) out[bk]=bx[bk]; if(bx.made) out.eventDate=bx.made; }
    else if(withBucket) { var ev=kitchenLabelEventDate_(ss,code,type,logCache); if(ev) out.eventDate=ev; }
    return out;
  });
}
/** READ-ONLY extras for the big 6x4 bucket label: official bucket count (Batch Register column F), made date, container size,
 *  initials, and whether this is a combined 30 gal bucket. Reads the Batch Register and the Scan Log tail only; never writes and never throws
 *  (any missing piece is simply left out and the label prints with what it has). Split buckets (-SPLIT) and bucket numbers above the
 *  official count (combine/split destinations) carry no "of N". */
function kitchenBucketLabelExtra_(ss,code,cache) {
  var out={};
  try {
    var base=kitchenBase_(code), bsh=ss.getSheetByName(CFG.batches), br=bsh?findInCol_(bsh,1,base):0, total=0;
    if(br) { total=Number(bsh.getRange(br,6).getDisplayValue()); if(!isFinite(total)||total<1) total=0; }
    if(total&&!kitchenIsSplitBucket_(code)) out.bucketTotal=total;
    if(!cache.rows) cache.rows=kitchenLogRows_(ss);
    var hit=null, i;
    for(i=0;i<cache.rows.length;i++) { var r=cache.rows[i]; if(String(r[3])===code&&(String(r[2])==='CREATE-BUCKET'||String(r[2])==='COMBINE-BUCKET')) { hit=r; break; } }
    if(hit) {
      var d=kitchenData_(hit), made=String(d.entryDate||'');
      if(!/^\d{4}-\d{2}-\d{2}$/.test(made)&&Object.prototype.toString.call(hit[0])==='[object Date]') made=Utilities.formatDate(hit[0],'America/Chicago','yyyy-MM-dd');
      if(/^\d{4}-\d{2}-\d{2}$/.test(made)) out.made=made;
      if(String(hit[2])==='COMBINE-BUCKET') { out.combined=true; out.capacity='30 gal'; }
      else if(d.capacity&&d.split!==true) out.capacity=String(d.capacity);
      if(hit[16]) out.initials=String(hit[16]).slice(0,6);
    } else if(br) {
      var bd=bsh.getRange(br,5).getValue();
      if(Object.prototype.toString.call(bd)==='[object Date]') out.made=Utilities.formatDate(bd,'America/Chicago','yyyy-MM-dd');
    }
  } catch(e) {}
  return out;
}
/** READ-ONLY. Data for the one-page paper batch sheet (backup record). Accepts a batch code or any of its bucket codes. Reads the Batch Register,
 *  Ingredients Received, Products & Limits and the Scan Log; writes and logs nothing, so reprinting never creates a record.
 *  It reports ONLY what was recorded for this batch (ingredient lots used, buckets, readings, deviation notes). No recipe or formula content. */
function kitchenBatchSheet(o) {
  o=o||{};kitchenMode_(o);var ss=photoSS_();
  var raw=kitchenCode_(o.batch||o.code);if(!raw) throw new Error('Choose a batch.');
  var batch=RX.BUCKET.test(raw)?kitchenBase_(raw):raw;
  kitchenKnownBatch_(ss,batch);
  return kitchenBatchSheet_(ss,batch);
}
function kitchenBatchSheet_(ss,batch) {
  function isDate(v){return Object.prototype.toString.call(v)==='[object Date]'&&isFinite(v.getTime());}
  function ymd(v){return isDate(v)?Utilities.formatDate(v,'America/Chicago','yyyy-MM-dd'):'';}
  function stamp(v){var d=isDate(v)?v:new Date(v);return isDate(d)?Utilities.formatDate(d,'America/Chicago','MM/dd HH:mm'):String(v||'');}
  function lb(n){n=Number(n);return isFinite(n)&&n>0?Math.round(n*100)/100:'';}
  function plain(s){s=String(s||'');var p=s.indexOf(' | KREQ=');if(p>=0)s=s.substring(0,p);p=s.indexOf(' | KDATA=');if(p>=0)s=s.substring(0,p);return s.replace(/^KREQ=.*$/,'').trim().slice(0,160);}
  var bsh=ss.getSheetByName(CFG.batches), br=findInCol_(bsh,1,batch), out={batch:batch,testMode:!!KMODE.test,product:'',productName:'',made:'',count:0,madeBy:'',ingredients:[],totalLbs:0,buckets:[],runs:[],temps:[],batchPh:[],deviations:[]};
  if(br){
    out.product=String(bsh.getRange(br,4).getDisplayValue()||'');
    var cnt=Number(bsh.getRange(br,6).getDisplayValue());if(isFinite(cnt)&&cnt>0)out.count=cnt;
    out.made=ymd(bsh.getRange(br,5).getValue());
  }
  if(String(out.product).toUpperCase()==='MASH'||!out.product) out.productName='Mash';
  else { try{ var pl=kitchenProducts_(ss).filter(function(x){return x.code===String(out.product).toUpperCase();})[0]; out.productName=pl?pl.name:String(out.product); }catch(e){out.productName=String(out.product);} }
  var vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var ing={}, ish=ss.getSheetByName(CFG.ing), ilast=ish?ish.getLastRow():0;
  if(ilast>1) ish.getRange(2,1,ilast-1,8).getValues().forEach(function(r){if(r[0])ing[String(r[0])]={item:String(r[4]||''),supplier:String(r[3]||''),supplierLot:String(r[5]||''),received:ymd(r[2])};});
  var byBucket={}, lots={}, lotOrder=[], madeDates=[], lastRun={}, phAll=[];
  function bucketOf(code,split){var b=byBucket[code];if(!b){b={code:code,num:kitchenBucketNum_(code),split:kitchenIsSplitBucket_(code),combined:false,capacity:'',weight:'',made:'',initials:'',dest:[],bottled:[],ph:{initial:null,d15:null,blend:null,other:[]}};byBucket[code]=b;}return b;}
  function short(c){return String(c).replace(/^[A-Z]{3}\d{7}-?/,'');}
  function stageOf(r,d){return String(r[15]||d.stage||'').toUpperCase().trim()||'OTHER';}
  rows.forEach(function(r){
    var a=String(r[2]), code=String(r[3]||'').toUpperCase(), d=null;
    if(a==='USE-IN-BATCH'&&String(r[13]).toUpperCase()===batch) {
      var l=lots[code];if(!l){l=lots[code]={lot:code,lbs:0,uses:0,last:''};lotOrder.push(code);}
      var n=Number(r[9]);if(isFinite(n)&&n>0){l.lbs+=n;out.totalLbs+=n;} l.uses++; l.last=ymd(r[0])||l.last;
      return;
    }
    if(a==='USE-IN-BLEND') {
      // 2026-11-24 : liquid a / liquid b lots scanned on Bucket -> in-house blend. Listed with the ingredients, never counted in lbs.
      d=kitchenData_(r);var bb=(Array.isArray(d.batches)?d.batches:[]).map(function(x){return String(x).toUpperCase();});
      if(String(r[13]).toUpperCase()===batch||bb.indexOf(batch)>=0){var bk='BLEND:'+code;var bl=lots[bk];if(!bl){bl=lots[bk]={lot:code,lbs:0,uses:0,last:'',blend:true,role:String(d.role||''),floz:0};lotOrder.push(bk);}
        bl.uses++;var fz=Number(d.floz);if(isFinite(fz)&&fz>0)bl.floz+=fz;bl.last=ymd(r[0])||bl.last;}
      return;
    }
    if(a==='BOTTLING-DONE') {
      // A bottling run belongs to this batch when its code or any of its source buckets does. Counts are the run's TOTAL.
      d=kitchenData_(r);var srcs=(Array.isArray(d.sources)?d.sources:[]).map(function(c){return String(c).toUpperCase();}).filter(function(c){return kitchenBase_(c)===batch;});
      if(kitchenBase_(code)===batch||srcs.length){
        var qn=Number(r[11]);var run={code:short(code),full:code,date:String(d.entryDate||'')||ymd(r[0]),qty:isFinite(qn)&&qn>0?qn:'',buckets:srcs,by:String(r[16]||'').slice(0,6),cook:'',fill:'',other:[],inverted:d.inverted===true,hold:d.hold===true,dateCode:String(d.dateCode||''),batchPh:[]};
        out.runs.push(run);lastRun[code]=run;
      }
      return;
    }
    if(a==='TEMP-CHECK'&&lastRun[code]) {
      d=kitchenData_(r);var tr=lastRun[code],st=stageOf(r,d),rv=String(r[14]===''||r[14]==null?'':r[14]);
      if(st==='COOK'&&tr.cook==='')tr.cook=rv;else if(st==='FILL'&&tr.fill==='')tr.fill=rv;else tr.other.push({stage:st,reading:rv});
      return;
    }
    if(a==='PH-CHECK'&&RX.FINISHED.test(code)) {
      d=kitchenData_(r);var pr2=null;
      for(var qi=out.runs.length-1;qi>=0;qi--){var cr=out.runs[qi];if(cr.full===code&&(!d.dateCode||!cr.dateCode||cr.dateCode===d.dateCode)){pr2=cr;break;}}
      if(pr2&&kitchenPhStageOf_(r)==='BATCH')pr2.batchPh.push({reading:String(r[14]===''||r[14]==null?'':r[14]),date:String(d.entryDate||'')||ymd(r[0]),by:String(r[16]||'').slice(0,6)});
      else if(pr2)pr2.other.push({stage:'pH',reading:String(r[14]===''||r[14]==null?'':r[14])});
      return;
    }
    if(kitchenBase_(code)!==batch) return;
    var isBkt=RX.BUCKET.test(code);
    if(a==='CREATE-BUCKET'&&isBkt) {
      d=kitchenData_(r);var b=bucketOf(code);
      if(!b.made)b.made=String(d.entryDate||'')||ymd(r[0]);
      if(d.capacity&&d.split!==true)b.capacity=String(d.capacity);
      if(d.split===true)b.split=true;
      if(lb(r[9])!=='')b.weight=lb(r[9]);
      if(!b.initials&&r[16])b.initials=String(r[16]).slice(0,6);
      if(!b.split&&b.made)madeDates.push(b.made);
      if(!out.madeBy&&!b.split&&r[16])out.madeBy=String(r[16]).slice(0,6);
    } else if(a==='COMBINE-BUCKET'&&isBkt) {
      d=kitchenData_(r);var cb=bucketOf(code);cb.combined=true;cb.capacity='30 gal';if(lb(r[9])!=='')cb.weight=lb(r[9]);
      cb.made=String(d.entryDate||'')||ymd(r[0]);if(r[16])cb.initials=String(r[16]).slice(0,6);
      cb.from=(d.sources||[]).map(String);
    } else if(a==='BUCKET-OUT-COMBINE'&&isBkt) {
      bucketOf(code).dest.push('Combined into '+String(r[15]||'').replace(/^[A-Z]{3}\d{7}-/,''));
    } else if(a==='SPLIT-BUCKET'&&isBkt) {
      d=kitchenData_(r);bucketOf(code).dest.push('Split into '+(d.destinations||[]).map(function(c){return String(c).replace(/^[A-Z]{3}\d{7}-/,'');}).join(' + '));
    } else if(a==='BUCKET-OUT-BLEND'&&isBkt) {
      bucketOf(code).dest.push('In-house blend');
    } else if(a==='BUCKET-OUT-COPACK'&&isBkt) {
      bucketOf(code).dest.push('Co-packer');
    } else if(a==='PH-CHECK') {
      // Stage (Initial / 15 Day / Blend / Batch) is saved on new rows. Rows saved before that have no stage and are never guessed into one.
      if(isBkt||RX.BATCH.test(code)) phAll.push({code:code,reading:String(r[14]===''||r[14]==null?'':r[14]),date:String(kitchenData_(r).entryDate||'')||ymd(r[0]),by:String(r[16]||'').slice(0,6),stage:kitchenPhStageOf_(r)});
    } else if(a==='TEMP-CHECK') {
      // not tied to a bottling run (scanned on a bucket / batch / finished-lot label): listed in the bottling section
      d=kitchenData_(r);out.temps.push({date:ymd(r[0]),code:isBkt?short(code):RX.BATCH.test(code)?'batch':short(code),bucket:isBkt?kitchenBucketNum_(code):0,stage:stageOf(r,d),reading:String(r[14]===''||r[14]==null?'':r[14]),by:String(r[16]||'').slice(0,6)});
    } else if(a==='DEVIATION') {
      if(isBkt||RX.BATCH.test(code)) out.deviations.push({time:stamp(r[0]),code:code,note:plain(r[17]),by:String(r[16]||'')});
    }
  });
  // Bottle counts per bucket: a run tied to ONE bucket is that bucket's count; a run from several buckets is shown on each as "run total" (never split or guessed).
  out.runs.forEach(function(run){
    run.buckets.forEach(function(c){var b=bucketOf(c);b.dest.push('Bottled '+run.code);
      b.bottled.push({line:run.code,qty:run.qty,date:run.date,shared:run.buckets.length>1?run.buckets.filter(function(x){return x!==c;}).map(function(x){return 'B'+kitchenBucketNum_(x);}):[]});});
  });
  // pH: a staged reading goes to its slot (Initial / 15 Day / Pre-Blend = stage Blend). A slot keeps the FIRST reading; extra readings and every
  // unstaged (older) reading are listed as "other recorded". Batch-stage readings on a bucket/batch code are kept apart.
  phAll.forEach(function(p){
    if(RX.BUCKET.test(p.code)){var b=bucketOf(p.code),rec={reading:p.reading,date:p.date,by:p.by},slot=p.stage==='INITIAL'?'initial':p.stage==='15DAY'?'d15':p.stage==='BLEND'?'blend':'';
      if(slot&&!b.ph[slot])b.ph[slot]=rec;else b.ph.other.push(slot?Object.assign({stage:KPH.short[p.stage]},rec):(p.stage==='BATCH'?Object.assign({stage:'Batch'},rec):rec));}
    else out.batchPh.push({reading:p.reading,date:p.date,by:p.by,stage:p.stage?KPH.short[p.stage]:''});
  });
  // buckets that exist only in the official count (older batches) still get a row
  for(var i=1;i<=Math.min(out.count,40);i++){var cc=kitchenBucketCode_(batch,i,false);if(!byBucket[cc])bucketOf(cc);}
  Object.keys(byBucket).forEach(function(k){var b=byBucket[k];b.dest=b.dest.filter(function(x,i,a){return a.indexOf(x)===i;}).join('; ');out.buckets.push(b);});
  out.buckets.sort(function(a,b){return (a.split-b.split)||(a.num-b.num);});
  if(!out.made&&madeDates.length)out.made=madeDates.sort()[0];
  if(madeDates.length)out.made=madeDates.sort()[0];
  lotOrder.forEach(function(c){var l=lots[c],m=ing[l.lot]||{};if(l.blend){out.ingredients.push({lot:l.lot,item:(m.item||(l.role==='LIQUID_A'?'Liquid A':l.role==='LIQUID_B'?'Liquid B':''))+' (blend'+(l.floz?' '+Math.round(l.floz*10)/10+' fl oz':'')+')',supplier:m.supplier||'',supplierLot:m.supplierLot||'',received:m.received||'',lbs:0,uses:l.uses,lastUsed:l.last,blend:true,role:l.role,floz:Math.round(l.floz*10)/10});return;}out.ingredients.push({lot:c,item:m.item||'',supplier:m.supplier||'',supplierLot:m.supplierLot||'',received:m.received||'',lbs:Math.round(l.lbs*100)/100,uses:l.uses,lastUsed:l.last});});
  out.totalLbs=Math.round(out.totalLbs*100)/100;
  out.runs=out.runs.slice(-30);out.temps=out.temps.slice(-20);out.batchPh=out.batchPh.slice(-8);out.deviations=out.deviations.slice(-8);
  // Bucket Finished: batch status for the records (Completed only when every bucket is finished or moved AND the BATCH-COMPLETE row stands)
  try{var bs=kitchenBucketStates_(ss,batch,rows);out.status=bs.status;out.finished=bs.finished;out.bucketTotal=bs.total;
    if(bs.status==='Completed'){out.completedBy=bs.completedBy;out.completedAt=kitchenStamp_(bs.completedAt);}
    out.buckets.forEach(function(b){var x=bs.buckets.filter(function(y){return y.code===b.code;})[0];b.finished=!!(x&&x.state==='finished');});
  }catch(e){out.status='';}
  return out;
}
/** READ-ONLY history lists. Allowlist: each kind names the code types and Scan Log actions it may show; the only tab
 *  read for history is CFG.log (Scan Log), then names come from kitchenLabelInfo_'s four existing tabs. Nothing is written,
 *  and a reprint (client-side only) never adds a record. Only the tail of the log is read, in 100-row chunks. */
var KITCHEN_HISTORY = {
  ING:     {types:['INGLOT'],               actions:['RECEIVE','PRINT-LABEL']},
  PKG:     {types:['PKGLOT'],               actions:['RECEIVE-PACKAGING','PRINT-LABEL']},
  BUCKET:  {types:['BUCKET','BATCH'],       actions:['CREATE-BUCKET','COMBINE-BUCKET','PRINT-LABEL']},
  FINISHED:{types:['FINISHED','CARTON'],    actions:['BOTTLING-DONE','RECEIVE-COPACK','PRINT-LABEL']},
  ALL:     {types:['INGLOT','PKGLOT','BUCKET','BATCH','FINISHED','CARTON'], actions:['RECEIVE','RECEIVE-PACKAGING','CREATE-BUCKET','COMBINE-BUCKET','BOTTLING-DONE','RECEIVE-COPACK','PRINT-LABEL']},
  SCANS:   {types:null,actions:null}
};
var KITCHEN_HISTORY_CHUNK = 100, KITCHEN_HISTORY_MAX_ROWS = 3000, KITCHEN_HISTORY_MAX_PAGE = 20, KITCHEN_HISTORY_MAX_SEEN = 2000;
function kitchenLabelHistory(o) {
  kitchenMode_(o);
  var kind=String((o&&o.kind)||'');
  if(kind==='SCANS'||!KITCHEN_HISTORY.hasOwnProperty(kind)) throw new Error('Unknown label history list.');
  return kitchenHistoryPage_(kind,o||{});
}
function kitchenScanHistory(o) { kitchenMode_(o); return kitchenHistoryPage_('SCANS',o||{}); }
function kitchenHistoryPage_(kind,o) {
  var def=KITCHEN_HISTORY[kind], limit=o.limit===undefined?5:Number(o.limit);
  if(!isFinite(limit)||Math.floor(limit)!==limit||limit<1||limit>KITCHEN_HISTORY_MAX_PAGE) throw new Error('Choose 1-'+KITCHEN_HISTORY_MAX_PAGE+' entries per page.');
  var ss=photoSS_(), sh=ss.getSheetByName(CFG.log);
  if(!sh) throw new Error('Scan Log not found.');
  var last=sh.getLastRow(), cursor=(o.cursor===undefined||o.cursor===null||o.cursor==='')?last+1:Number(o.cursor);
  if(!isFinite(cursor)||Math.floor(cursor)!==cursor||cursor<2||cursor>last+1) throw new Error('That history position is not valid. Reopen the list.');
  var seen={}, seenList=Array.isArray(o.seen)?o.seen:[];
  if(seenList.length>KITCHEN_HISTORY_MAX_SEEN) throw new Error('Too many entries already shown.');
  seenList.forEach(function(c){seen[String(c).trim().toUpperCase().slice(0,40)]=true;});
  var vset=kitchenVoidSet_(ss), showVoided=o.showVoided===true&&!def.types, found=[], row=cursor, scanned=0, next=cursor, effIdx=null;
  var effRows=kitchenLogRows_(ss);effIdx={};effRows.forEach(function(er){effIdx[Number(er[19])]=er;});
  // Optional search (Previous scans only): every word typed must appear somewhere in the row, any case. Read-only.
  var qWords=null, qNames=null, capped=false;
  if(o.q!==undefined&&o.q!==null&&String(o.q).trim()!==''&&!def.types) {
    if(typeof o.q!=='string') throw new Error('Search text is not valid.');
    qWords=o.q.trim().toLowerCase().replace(/\s+/g,' ').slice(0,80).split(' ');
    qNames=kitchenSearchNames_(ss);
  }
  while(row>2&&found.length<=limit&&scanned<KITCHEN_HISTORY_MAX_ROWS) {
    var from=Math.max(2,row-KITCHEN_HISTORY_CHUNK), n=row-from;
    var vals=sh.getRange(from,1,n,20).getValues();
    for(var i=n-1;i>=0&&found.length<=limit;i--) {
      var r=effIdx[Number(vals[i][19])]||vals[i], no=from+i, code=String(r[3]||'').trim().toUpperCase(), action=String(r[2]||'').trim();
      next=no; scanned++;
      if(!code&&r[0]==='') continue;
      var type=codeType_(code), voided=kitchenIsVoided_(vset,r);
      if(voided&&!showVoided) continue;
      if(def.types&&vset.codes[code]) continue;
      if(qWords&&!kitchenSearchHit_(r,qWords,qNames)) continue;
      if(def.types) {
        if(def.types.indexOf(type)<0||def.actions.indexOf(action)<0||seen[code]) continue;
        seen[code]=true;
      }
      found.push({row:no,id:String(r[19]),time:kitchenHistoryTime_(r[0]),action:action.replace(/^VOIDED /,''),code:code,notes:kitchenHistoryNotes_(r[17]),voided:voided,raw:r});
    }
    row=from;
  }
  var more;
  if(found.length>limit) { found.length=limit; next=found[limit-1].row; more=true; }
  else { more=next>2; if(qWords&&more&&scanned>=KITCHEN_HISTORY_MAX_ROWS) capped=true; }
  var info=found.length?kitchenLabelInfo_(ss,found.map(function(f){return f.code;})):[];
  return {kind:kind,more:more,cursor:next,searched:!!qWords,capped:capped,items:found.map(function(f,i){
    var it={id:f.id,time:f.time,action:f.action,code:f.code,notes:f.notes,type:info[i].type,kindLabel:info[i].kind,name:info[i].name};kitchenHistoryExtra_(it,f.raw);
    if(f.voided){var vi=vset.entries[Number(f.id)]||{};it.voided=true;it.voidInfo={reason:vi.reason||'',by:vi.by||'',duty:vi.duty||'',time:kitchenHistoryTime_(vi.time)};}
    return it;
  })};
}
/** Search support for Previous scans. Names of ingredient/packaging lots and batch products come from three small sheet reads, once per search. */
function kitchenSearchNames_(ss) {
  var m={};
  try {
    [CFG.ing,CFG.pkg].forEach(function(n){var sh=ss.getSheetByName(n);if(sh&&sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,5).getDisplayValues().forEach(function(r){if(r[0])m[String(r[0]).trim().toUpperCase()]=String(r[4]||'');});});
    var bsh=ss.getSheetByName(CFG.batches);
    if(bsh&&bsh.getLastRow()>1){var prods={};kitchenProducts_(ss).forEach(function(p){prods[p.code]=p.name;});
      bsh.getRange(2,1,bsh.getLastRow()-1,4).getDisplayValues().forEach(function(r){if(r[0]){var pv=String(r[3]||'').trim().toUpperCase();m[String(r[0]).trim().toUpperCase()]=(pv==='MASH'?'Mash':(prods[pv]||pv));}});}
  } catch(e) {}
  return m;
}
function kitchenSearchHit_(r,words,names) {
  var parts=[], t=r[0];
  if(Object.prototype.toString.call(t)==='[object Date]'&&isFinite(t.getTime())) ['MM/dd HH:mm','yyyy-MM-dd','M/d/yyyy','M/d/yy','MMMM d','MMM d'].forEach(function(f){parts.push(Utilities.formatDate(t,'America/Chicago',f));});
  else parts.push(String(t));
  for(var i=1;i<20;i++) { var v=r[i]; if(v===''||v===null||v===undefined) continue; parts.push(i===17?kitchenHistoryNotes_(v):String(v)); }
  var d=kitchenData_(r);
  for(var k in d) { var x=d[k]; if(x===null||x===undefined||typeof x==='object'&&!Array.isArray(x)) continue; parts.push(Array.isArray(x)?x.join(' '):String(x)); }
  var code=String(r[3]||'').trim().toUpperCase();
  if(names) { if(names[code]) parts.push(names[code]); var base=kitchenBase_(code); if(base!==code&&names[base]) parts.push(names[base]); }
  var hay=parts.join(' | ').toLowerCase();
  for(var w=0;w<words.length;w++) if(hay.indexOf(words[w])<0) return false;
  return true;
}
/** Use-in-batch progress for the Mash checklist. READ-ONLY and contains NO recipe data: the batch's official bucket count (Batch Register col F),
 *  container size, and what USE-IN-BATCH rows already logged to the batch (item, lbs). The app reads the recipe itself through the existing
 *  Section 31 recipe call, which enforces the Section 31 PIN session; nothing in this file touches Section 31 or its PIN. */
function kitchenBatchProgress(o) {
  o=o||{}; kitchenMode_(o);
  var ss=photoSS_(), raw=kitchenCode_(o.batch||o.code);
  if(!raw) throw new Error('Choose a batch.');
  var batch=RX.BUCKET.test(raw)?kitchenBase_(raw):raw;
  kitchenKnownBatch_(ss,batch);
  var sheet=kitchenBatchSheet_(ss,batch);
  if(sheet.productName&&String(sheet.productName).toLowerCase()!=='mash') throw new Error('The Mash checklist is for KRS Mash batches. '+batch+' is '+sheet.productName+'.');
  var info=kitchenBatchCountInfo_(ss,batch);
  return {batch:batch,testMode:!!KMODE.test,count:info.count||sheet.count||0,capacity:info.capacity||'7 gal',
    logged:sheet.ingredients.map(function(i){return {lot:i.lot,item:i.item,lbs:i.lbs,uses:i.uses,lastUsed:i.lastUsed};})};
}
/** BUCKET FINISHED. Every bucket of a mash batch is "finished" when someone taps Bucket Finished for it (append-only BUCKET-FINISHED row:
 *  batch, bucket, initials, time). A bucket that was combined / split / sent in-house counts as moved (nothing left to finish).
 *  When every bucket is finished or moved, the SAME save also appends one BATCH-COMPLETE row. Status is derived from the log
 *  (voided rows do not count), so voiding a BUCKET-FINISHED row (Correct a scan / Void, with reason + duty officer) reopens the batch.
 *  Batch Register L = Status, M = Completed (Central) mirror the log for the records.
 *  Buckets: official count (Batch Register col F) B1..Bn, plus split destinations and combined 30 gal buckets created for the batch. */
var KFIN = {statusCol:12, doneCol:13, statusHead:'Status', doneHead:'Completed (Central)'};
function kitchenBucketStates_(ss,batch,rows,info) {
  info=info||kitchenBatchCountInfo_(ss,batch);
  var closed={}, fin={}, extra={}, bottled={}, marks=[];
  rows.forEach(function(r){
    var a=String(r[2]), code=String(r[3]||'').trim().toUpperCase(), d;
    if(a==='BATCH-COMPLETE'&&code===batch){marks.push(r);return;}
    if(a==='BOTTLING-DONE'){d=kitchenData_(r);(Array.isArray(d.sources)?d.sources:[]).forEach(function(c){c=String(c).trim().toUpperCase();if(kitchenBase_(c)===batch)bottled[c]=1;});return;}
    if(!RX.BUCKET.test(code)||kitchenBase_(code)!==batch) return;
    d=kitchenData_(r);
    if(a==='CREATE-BUCKET'&&(d.split===true||kitchenIsSplitBucket_(code))) extra[code]=1;
    if(a==='COMBINE-BUCKET') extra[code]=1;
    if(a==='BUCKET-FINISHED') fin[code]={by:String(r[16]||'').slice(0,6),time:r[0],entry:Number(r[19])||0};
    if(/^(BUCKET-OUT-COMBINE|SPLIT-BUCKET)$/.test(a)||d.emptied===true) closed[code]=1;
  });
  var codes=[], seen={}, n, c, count=Number(info.count)||0;
  for(n=1;n<=Math.min(count,40);n++){c=kitchenBucketCode_(batch,n,false);seen[c]=1;codes.push(c);}
  Object.keys(extra).forEach(function(k){if(!seen[k]){seen[k]=1;codes.push(k);}});
  codes.sort(function(x,y){var dx=kitchenBucketNum_(x)-kitchenBucketNum_(y);return dx?dx:((kitchenIsSplitBucket_(x)?1:0)-(kitchenIsSplitBucket_(y)?1:0));});
  var buckets=codes.map(function(k){
    return {code:k,num:kitchenBucketNum_(k),split:kitchenIsSplitBucket_(k),state:fin[k]?'finished':closed[k]?'moved':'open',
      by:fin[k]?fin[k].by:'',time:fin[k]?fin[k].time:'',entry:fin[k]?fin[k].entry:0,held:kitchenHeld_(rows,k),bottled:!!bottled[k]};
  });
  var open=buckets.filter(function(b){return b.state==='open';}).length, finished=buckets.filter(function(b){return b.state==='finished';}).length;
  var complete=buckets.length>0&&open===0, mark=marks.length?marks[marks.length-1]:null;
  return {batch:batch,buckets:buckets,total:buckets.length,finished:finished,open:open,complete:complete,
    status:(complete&&mark)?'Completed':'Open',markEntry:mark?Number(mark[19])||0:0,completedBy:mark?String(mark[16]||'').slice(0,6):'',completedAt:mark?mark[0]:''};
}
function kitchenStamp_(v){var d=Object.prototype.toString.call(v)==='[object Date]'?v:new Date(v);return isFinite(d.getTime())?Utilities.formatDate(d,'America/Chicago','MM/dd HH:mm'):String(v||'');}
/** Keeps the Batch Register Status / Completed columns in step with the log. Safe to run any number of times. */
function kitchenSyncBatchStatus_(ss,batch) {
  batch=String(batch||'').toUpperCase(); if(!RX.BATCH.test(batch)) return null;
  var sh=ss.getSheetByName(CFG.batches), hit=sh?findInCol_(sh,1,batch):0; if(!hit) return null;
  var vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var st=kitchenBucketStates_(ss,batch,rows);
  if(!String(sh.getRange(4,KFIN.statusCol).getValue()||'').trim()) sh.getRange(4,KFIN.statusCol,1,2).setValues([[KFIN.statusHead,KFIN.doneHead]]);
  var cur=String(sh.getRange(hit,KFIN.statusCol).getValue()||'');
  if(st.status==='Completed'){
    sh.getRange(hit,KFIN.statusCol,1,2).setValues([['Completed',kitchenSafe_(kitchenStamp_(st.completedAt)+(st.completedBy?' '+st.completedBy:''))]]);
  } else if(cur==='Completed'||cur.indexOf('Reopened')===0){
    sh.getRange(hit,KFIN.statusCol,1,2).setValues([['Reopened '+Utilities.formatDate(new Date(),'America/Chicago','MM/dd'),'']]);
  }
  return st;
}
/** READ-ONLY. The buckets of one mash batch with finished / not finished state for the Bottling screen, and the batch status. */
function kitchenBatchBuckets(o) {
  o=o||{}; kitchenMode_(o);
  var ss=photoSS_(), raw=kitchenCode_(o.batch||o.code);
  if(!raw) throw new Error('Choose a batch.');
  var batch=RX.BUCKET.test(raw)?kitchenBase_(raw):raw;
  kitchenKnownBatch_(ss,batch);
  var vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var st=kitchenBucketStates_(ss,batch,rows), info=kitchenBatchCountInfo_(ss,batch);
  return {batch:batch,testMode:!!KMODE.test,count:info.count,capacity:info.capacity,total:st.total,finished:st.finished,open:st.open,complete:st.complete,status:st.status,
    completedBy:st.completedBy,completedAt:st.completedAt?kitchenStamp_(st.completedAt):'',
    buckets:st.buckets.map(function(b){return {code:b.code,num:b.num,split:b.split,state:b.state,by:b.by,time:b.time?kitchenStamp_(b.time):'',held:b.held,bottled:b.bottled};})};
}
/** READ-ONLY. Mash batches that still have at least one bucket not processed, newest first (Create batch screen chips).
 *  A bucket is PROCESSED when, on the effective Scan Log (corrections applied, voided rows ignored): it was transferred/closed (BUCKET-OUT-COMBINE or SPLIT-BUCKET,
 *  or any row on it with emptied=true: fully blended in-house, sent to Co-packer), it was a source of a BOTTLING-DONE run, it was marked DONE-LOT, or it is on hold.
 *  This is the same "closed" rule the scan screens use (kitchenBucketKnown_), plus bottled / done / held. Writes nothing. */
function kitchenOpenBatches(o) {
  o=o||{}; kitchenMode_(o);
  var ss=photoSS_(), vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var bsh=ss.getSheetByName(CFG.batches), last=bsh?bsh.getLastRow():0;
  if(last<5) return {batches:[],testMode:!!KMODE.test};
  var closed={}, bottled={}, done={}, created={}, createdMade={}, marked={};
  rows.forEach(function(r){
    var a=String(r[2]), code=String(r[3]||'').trim().toUpperCase(), d;
    if(a==='BATCH-COMPLETE'){marked[code]=1;return;}
    if(a==='BOTTLING-DONE'){ d=kitchenData_(r); (Array.isArray(d.sources)?d.sources:[]).forEach(function(c){bottled[String(c).trim().toUpperCase()]=1;}); return; }
    if(!RX.BUCKET.test(code)) return;
    if(a==='CREATE-BUCKET'||a==='COMBINE-BUCKET'){ created[code]=1; d=kitchenData_(r); if(d.entryDate&&!createdMade[kitchenBase_(code)]&&d.split!==true) createdMade[kitchenBase_(code)]=String(d.entryDate); }
    if(/^(BUCKET-OUT-COMBINE|SPLIT-BUCKET)$/.test(a)||kitchenData_(r).emptied===true) closed[code]=1;
    if(a==='DONE-LOT'||a==='BUCKET-FINISHED') done[code]=1;
  });
  var reg=bsh.getRange(5,1,last-4,6).getValues(), prods={};
  var out=[];
  for(var i=reg.length-1;i>=0&&out.length<60;i--) {
    var code=String(reg[i][0]||'').trim().toUpperCase(), prod=String(reg[i][3]||'').trim().toUpperCase();
    if(!RX.BATCH.test(code)||(prod&&prod!=='MASH')) continue;
    if(marked[code]&&kitchenBucketStates_(ss,code,rows).status==='Completed') continue;/* Bucket Finished on every bucket: the batch is Completed and leaves this list */
    var count=Number(reg[i][5]); if(!isFinite(count)||count<0) count=0;
    var universe={}, k;
    Object.keys(created).forEach(function(c){ if(kitchenBase_(c)===code) universe[c]=1; });
    for(k=1;k<=Math.min(count,40);k++) universe[kitchenBucketCode_(code,k,false)]=1;
    var active=0, n=0;
    Object.keys(universe).forEach(function(c){
      n++;
      if(closed[c]||bottled[c]||done[c]) return;
      if(kitchenHeld_(rows,c)) return;
      active++;
    });
    if(!active) continue;
    var made=createdMade[code]||'', rd=reg[i][4];
    if(!made) made=Object.prototype.toString.call(rd)==='[object Date]'&&isFinite(rd.getTime())?Utilities.formatDate(rd,'America/Chicago','yyyy-MM-dd'):String(rd||'');
    out.push({batch:code,count:count||n,active:active,made:made});
  }
  out.sort(function(a,b){return a.made<b.made?1:a.made>b.made?-1:(a.batch<b.batch?1:-1);});
  return {batches:out.slice(0,40),testMode:!!KMODE.test};
}
function kitchenHistoryTime_(t) {
  if(Object.prototype.toString.call(t)==='[object Date]'&&isFinite(t.getTime())) return Utilities.formatDate(t,'America/Chicago','MM/dd HH:mm');
  return String(t===null||t===undefined?'':t).slice(0,20);
}
function kitchenHistoryExtra_(it,r) {
  var a=String(r[2]);
  if(a==='PH-CHECK'){var st=kitchenPhStageOf_(r),d=kitchenData_(r);it.stage=st;it.stageLabel=st?KPH.short[st]:'Unstaged';it.target=String(r[3]);it.reading=String(r[14]);it.phKind=String(d.phKind||'');it.dateCode=String(d.dateCode||'');}
  var cd=kitchenData_(r);if((cd.corrected||[]).length)it.corrected=cd.corrected;
  if(a==='CORRECT-SCAN'&&cd.mode==='edit'){it.correctionOf=Number(cd.originalEntry);it.diff=cd.diff||[];it.reason=String(cd.reason||'');}
}
function kitchenHistoryNotes_(x) { var t=String(x||''), k=t.indexOf(' | KDATA='); if(k>=0) t=t.substring(0,k); return t.slice(0,200); }
// SEED-BEGIN
/** Public copy: the real type-ahead seed (supplier and item names from the shop's binders) is not included. Placeholder shape only. */
var KITCHEN_SEED = {
 "items": {
  "PKG": [{"v": "Example 2 oz bottle", "c": 1, "link": {"supplier": "Example Packaging Co"}}],
  "ING": [{"v": "Example ingredient", "c": 1, "link": {"supplier": "Example Produce Co"}}]
 },
 "suppliers": {
  "PKG": [{"v": "Example Packaging Co", "c": 1}],
  "ING": [{"v": "Example Produce Co", "c": 1}]
 }
};
// SEED-END
/** READ-ONLY type-ahead options for every free-text field. Reads only the tail of the Scan Log (100-row chunks, 1500-row cap),
 *  merges what was really used with KITCHEN_SEED (copied verbatim from the binder sheets), and writes nothing.
 *  Order: used in this app first (most used, then most recent), then seed-only values by how often the binder shows them. */
var KITCHEN_OPT = {chunk:100, maxRows:1500, perList:200, perCodes:40};
function kitchenFieldOptions(o) {
  kitchenMode_(o);
  var ss=photoSS_(), sh=ss.getSheetByName(CFG.log);
  return kitchenMergeOptions_(KITCHEN_SEED, sh?kitchenLearn_(sh,kitchenVoidSet_(ss)):kitchenLearn_(null));
}
function kitchenLearn_(sh,voidSet) {
  var L={items:{ING:{},PKG:{}},suppliers:{ING:{},PKG:{}},supplierLots:{},invoices:{},skus:{},dateCodes:{},refs:{},notes:{},initials:{},customers:{},qty:{PKG:{},BOTTLING:{}},codes:{},rowsRead:0,capped:false};
  if(!sh) return L;
  var last=sh.getLastRow(), row=last+1, rank=0;
  function add(map,val,r,extra) {
    var v=String(val===undefined||val===null?'':val).trim(); if(!v||v.length>200) return null;
    var k=v.toLowerCase(), e=map[k]; if(!e) e=map[k]={v:v,n:0,last:r};
    e.n++; if(r<e.last) e.last=r; if(extra) Object.keys(extra).forEach(function(x){ if(e[x]===undefined) e[x]=extra[x]; });
    return e;
  }
  while(row>2 && L.rowsRead<KITCHEN_OPT.maxRows) {
    var from=Math.max(2,row-KITCHEN_OPT.chunk), n=row-from, vals=sh.getRange(from,1,n,20).getValues();
    for(var i=n-1;i>=0;i--) {
      var r=vals[i], action=String(r[2]||'').trim(), code=String(r[3]||'').trim().toUpperCase(), ini=String(r[16]||'').trim().toUpperCase();
      L.rowsRead++; rank++;
      if(!action&&!code) continue;
      if(voidSet&&kitchenIsVoided_(voidSet,r)) continue; // voided scans never feed type-ahead / auto-fill
      var type=codeType_(code), data=kitchenData_(r), notesText=String(r[17]||'');
      if(/^[A-Z0-9]{1,6}$/.test(ini)) add(L.initials,ini,rank);
      if(type&&!/^VBL\d{7}$/.test(code)) { var cm=L.codes[type]||(L.codes[type]={}); if(Object.keys(cm).length<KITCHEN_OPT.perCodes||cm[code.toLowerCase()]) add(cm,code,rank,{sub:String(data.item||'').slice(0,80)}); }
      var seg=notesText.split(' | ')[0]; if(seg&&!/^(KREQ=|KDATA=|entered )/.test(seg)&&seg.length<=200) add(L.notes,seg,rank);
      if(action==='RECEIVE'||action==='RECEIVE-PACKAGING') {
        var kind=action==='RECEIVE'?'ING':'PKG', it=add(L.items[kind],data.item,rank);
        if(it) {
          if(!it.link) { var u=/ ([a-z]+)$/.exec(/entered [^|]*/.exec(notesText)?/entered [^|]*/.exec(notesText)[0].trim():'');
            it.link={supplier:String(data.supplier||''),sku:String(data.sku||''),materialType:String(data.materialType||''),packSize:String(data.size||''),unit:u?u[1]:''}; }
          if(kind==='PKG'&&r[11]!==''&&isFinite(Number(r[11]))) { (it.qtys||(it.qtys=[])).push(String(Number(r[11]))); }
        }
        add(L.suppliers[kind],data.supplier,rank);
        var lot=String(data.supplierLot||''); if(lot&&!/^(none|not provided|see lot photo)/i.test(lot)&&!/^NONE/.test(lot)) add(L.supplierLots,lot,rank);
        add(L.invoices,data.invoice,rank); add(L.skus,data.sku,rank); add(L.customers,data.customerNo,rank);
        if(kind==='PKG'&&r[11]!==''&&isFinite(Number(r[11]))) add(L.qty.PKG,String(Number(r[11])),rank);
      }
      if(action==='BOTTLING-DONE') { add(L.dateCodes,data.dateCode,rank); if(r[11]!==''&&isFinite(Number(r[11]))) add(L.qty.BOTTLING,String(Number(r[11])),rank); }
      if(action==='SHIP'||action==='BUCKET-OUT-COPACK') add(L.refs,r[15],rank);
    }
    row=from;
  }
  L.capped=row>2;
  return L;
}
function kitchenOrder_(list) {
  return list.sort(function(a,b){ return (b.n||0)-(a.n||0) || (a.last===undefined?1e9:a.last)-(b.last===undefined?1e9:b.last) || (b.s||0)-(a.s||0) || (a.v<b.v?-1:a.v>b.v?1:0); }).slice(0,KITCHEN_OPT.perList);
}
function kitchenMergeList_(seedList, learnedMap) {
  var by={}, out=[];
  (seedList||[]).forEach(function(e){ by[e.v.toLowerCase()]={v:e.v,n:0,s:e.c||0,link:e.link?Object.assign({},e.link):undefined}; });
  Object.keys(learnedMap||{}).forEach(function(k){
    var l=learnedMap[k], e=by[k];
    if(!e) e=by[k]={v:l.v,n:0,s:0};
    e.n=l.n; e.last=l.last; if(l.sub) e.sub=l.sub;
    if(l.link) { e.link=e.link||{}; Object.keys(l.link).forEach(function(f){ if(l.link[f]!=='') e.link[f]=l.link[f]; }); }
    if(l.qtys&&l.qtys.length) { var cnt={}, best='', bn=0, recent=l.qtys.slice(0,10); recent.forEach(function(q){ cnt[q]=(cnt[q]||0)+1; if(cnt[q]>bn){bn=cnt[q];best=q;} }); e.link=e.link||{}; e.link.qty=best; }
  });
  Object.keys(by).forEach(function(k){ out.push(by[k]); });
  return kitchenOrder_(out);
}
function kitchenMergeOptions_(seed, L) {
  seed=seed||{items:{},suppliers:{}};
  var items={ING:kitchenMergeList_((seed.items||{}).ING,L.items.ING),PKG:kitchenMergeList_((seed.items||{}).PKG,L.items.PKG)};
  var suppliers={ING:kitchenMergeList_((seed.suppliers||{}).ING,L.suppliers.ING),PKG:kitchenMergeList_((seed.suppliers||{}).PKG,L.suppliers.PKG)};
  var skuSeen={}, skus=[];
  ['PKG','ING'].forEach(function(k){ items[k].forEach(function(it){ var s=it.link&&it.link.sku; if(s&&!skuSeen[s.toLowerCase()]) { skuSeen[s.toLowerCase()]=1; skus.push({v:s,n:it.n,last:it.last,s:it.s,link:Object.assign({},it.link,{item:it.v,kind:k})}); } }); });
  Object.keys(L.skus).forEach(function(k){ if(!skuSeen[k]) skus.push({v:L.skus[k].v,n:L.skus[k].n,last:L.skus[k].last}); });
  function plain(map){ return kitchenOrder_(Object.keys(map||{}).map(function(k){return map[k];})); }
  var codes={}; Object.keys(L.codes).forEach(function(t){ codes[t]=plain(L.codes[t]).slice(0,KITCHEN_OPT.perCodes); });
  return {version:1,items:items,suppliers:suppliers,skus:kitchenOrder_(skus),supplierLots:plain(L.supplierLots),invoices:plain(L.invoices),customers:plain(L.customers),dateCodes:plain(L.dateCodes),refs:plain(L.refs),
    notes:plain(L.notes),initials:plain(L.initials),qty:{PKG:plain(L.qty.PKG),BOTTLING:plain(L.qty.BOTTLING)},codes:codes,meta:{rowsRead:L.rowsRead,capped:L.capped}};
}
/** Entered date for receiving / creation jobs: required, yyyy-MM-dd, a real date, not in the future (Central), not older than 400 days. */
var KITCHEN_DATED = {'VARIETY-BLEND':1,'RECEIVE':1,'RECEIVE-PACKAGING':1,'CREATE-BUCKET':1,'COMBINE-BUCKET':1,'SPLIT-BUCKET':1,'BOTTLING-DONE':1,'BOTTLING-HOLD':1,'PRINT-LABEL':1,'RECEIVE-COPACK':1,'CARTON-IN-SHIPPING':1,'CARTON-EMPTY':1};
function kitchenEntryDate_(x) {
  var s=kitchenText_(x,20);
  if(!s) throw new Error('Date is required.');
  var m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(s), t=m?Date.UTC(Number(m[1]),Number(m[2])-1,Number(m[3])):NaN;
  if(!m||!isFinite(t)||new Date(t).toISOString().slice(0,10)!==s) throw new Error('Enter a real date.');
  var today=Utilities.formatDate(new Date(),'America/Chicago','yyyy-MM-dd'), tp=/^(\d{4})-(\d{2})-(\d{2})$/.exec(today), tt=Date.UTC(Number(tp[1]),Number(tp[2])-1,Number(tp[3]));
  if(t>tt) throw new Error('The date cannot be in the future.');
  if(tt-t>400*86400000) throw new Error('That date is more than a year old. Check it.');
  return s;
}
function kitchenBase_(code){return String(code).substring(0,10);}
function kitchenIsCopackCode_(code){return /(?:-COPACK-C\d{2,3}|-COPACK)$/.test(String(code||''));}
function kitchenCopackVariety_(code){var p=String(code||'').split('-');return p[1]||'';}
function kitchenNextCopackCartons_(allRows,root,n){
  var used={}, out=[], c;
  (allRows||[]).forEach(function(r){var code=String(r[3]||'');if(code.indexOf(root+'-C')===0)used[code]=1;});
  c=1;
  while(out.length<n&&c<=999){
    var width=Math.max(2,String(c).length), candidate=root+'-C'+('00'+c).slice(-width);
    if(!used[candidate])out.push(candidate);
    c++;
  }
  if(out.length<n)throw new Error('Carton code space full for '+root+'.');
  return out;
}
function kitchenOpenCopackCartons_(rows,variety,except){
  var empty={}, seen={}, open=[];
  (rows||[]).forEach(function(r){
    var c=String(r[3]||'');
    if(!kitchenIsCopackCode_(c)||!RX.CARTON.test(c)||kitchenCopackVariety_(c)!==variety||c===except)return;
    if(String(r[2])==='CARTON-EMPTY')empty[c]=1;
  });
  (rows||[]).forEach(function(r){
    var c=String(r[3]||'');
    if(!kitchenIsCopackCode_(c)||!RX.CARTON.test(c)||empty[c]||seen[c]||kitchenCopackVariety_(c)!==variety||c===except)return;
    if(String(r[2])==='RECEIVE-COPACK'||String(r[2])==='PRINT-LABEL'||String(r[2])==='CARTON-IN-SHIPPING'){seen[c]=1;open.push(c);}
  });
  return open;
}
/** Open Co-packer cartons of the same variety still on the floor. Writes nothing. */
function kitchenCopackOpenInventory(o){
  o=o||{};kitchenMode_(o);
  var code=kitchenCode_(o.code);
  if(!kitchenIsCopackCode_(code))return {needed:false,open:[],count:0,variety:''};
  var ss=photoSS_(), vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var variety=kitchenCopackVariety_(code), open=kitchenOpenCopackCartons_(rows,variety,code);
  return {needed:open.length>0,variety:variety,open:open,count:open.length};
}

// Split destinations use BATCH-Bn-SPLIT (e.g. KRS0012601-B7-SPLIT, TST0012601-B7-SPLIT). Regular BATCH-Bn IDs stay valid.
if(typeof RX==='object'){RX.BUCKET=/^[A-Z]{3}\d{7}-B\d{1,2}(?:-SPLIT)?$/;RX.FINISHED=/^[A-Z]{3}\d{7}-[A-Z]{2,4}-[128](?:-COPACK)?$/;RX.CARTON=/^[A-Z]{3}\d{7}-[A-Z]{2,4}-[128](?:-COPACK)?-C\d{2,3}$/;RX.PRODTIME=/^PROD-[A-Z0-9]{4,24}$/;RX.BOTTLEHOLD=/^HOLD-[A-Z0-9]{4,24}$/;}
var PROD_JOBS=['Mash','Blend','Bottling','Cleaning','Other'];
var PRODTIME={headers:['Start','End','Minutes','Job','Batch','Initials','Duty officer','Session','Start request ID','Stop request ID','Status']};
function kitchenEnsureProdTime_(ss){
  var name=CFG.prodtime||(KMODE.test?KTEST.prodtime:KREAL.prodtime);
  if(!name)return null;
  if(KMODE.test&&name.indexOf('TEST ')!==0)throw new Error('Test tab names must start with TEST.');
  return kitchenTable_(ss,name,PRODTIME.headers);
}
function kitchenProdTimeSheet_(ss){return kitchenEnsureProdTime_(ss);}
function kitchenParseJobList_(o){
  var list=[],seen={},i,v,raw=o&&Array.isArray(o.jobs)?o.jobs:String((o&&(o.jobs||o.job))||'').split(',');
  for(i=0;i<raw.length;i++){
    v=kitchenText_(raw[i],40);
    if(!v)continue;
    if(PROD_JOBS.indexOf(v)<0){
      var hit=PROD_JOBS.filter(function(j){return j.toLowerCase()===v.toLowerCase();})[0];
      if(!hit)throw new Error('Choose Mash, Blend, Bottling, Cleaning, or Other.');
      v=hit;
    }
    if(seen[v])continue;seen[v]=1;list.push(v);
  }
  return list;
}
function kitchenParseBatchList_(ss,o){
  var list=[],seen={},i,v,raw=o&&Array.isArray(o.batches)?o.batches:String((o&&(o.batches||o.batch))||'').split(/[\s,]+/);
  for(i=0;i<raw.length;i++){
    v=kitchenCode_(raw[i]);
    if(!v)continue;
    if(!RX.BATCH.test(v))throw new Error(v+' is not a batch ID.');
    kitchenKnownBatch_(ss,v);
    if(seen[v])continue;seen[v]=1;list.push(v);
  }
  return list;
}
function kitchenProdSessionCode_(id){
  var s='PROD-'+String(id||'').toUpperCase().replace(/[^A-Z0-9]/g,'').slice(0,16);
  if(s.length<9)s=(s+'XXXXXXXX').slice(0,10);
  return s;
}
function kitchenProdTimeRows_(ss){
  var sh=kitchenProdTimeSheet_(ss);
  return sh?kitchenRows_(sh,PRODTIME.headers.length):[];
}
function kitchenOpenProduction_(ss){
  var sh=kitchenProdTimeSheet_(ss), rows=sh?kitchenRows_(sh,PRODTIME.headers.length):[], out=[];
  rows.forEach(function(r,i){
    if(String(r[10]||'')!=='Open'||r[1])return;
    out.push({row:i+2,session:String(r[7]||''),jobs:String(r[3]||'').split(/,\s*/).filter(String),batches:String(r[4]||'').split(/,\s*/).filter(String),job:String(r[3]||''),batch:String(r[4]||''),start:r[0],initials:String(r[5]||''),dutyOfficer:String(r[6]||''),requestId:String(r[8]||'')});
  });
  return out;
}
function kitchenProductionOpen(o){kitchenMode_(o);return {sessions:kitchenOpenProduction_(photoSS_()),testMode:KMODE.test};}
var BOTTLE_HOLD={headers:['Held','Hold ID','Mash batch','Sources','Product','Size','SKU','Date bottled','Initials','Duty officer','Request ID','Finish request ID','Status','Notes']};
function kitchenEnsureBottleHold_(ss){
  var name=CFG.bottleHold||(KMODE.test?KTEST.bottleHold:KREAL.bottleHold);
  if(!name)return null;
  if(KMODE.test&&name.indexOf('TEST ')!==0)throw new Error('Test tab names must start with TEST.');
  return kitchenTable_(ss,name,BOTTLE_HOLD.headers);
}
function kitchenBottleHoldSheet_(ss){return kitchenEnsureBottleHold_(ss);}
function kitchenBottleHoldRows_(ss){
  var sh=kitchenBottleHoldSheet_(ss);
  return sh?kitchenRows_(sh,BOTTLE_HOLD.headers.length):[];
}
function kitchenHoldCode_(id){
  var s='HOLD-'+String(id||'').toUpperCase().replace(/[^A-Z0-9]/g,'').slice(0,16);
  if(s.length<9)s=(s+'XXXXXXXX').slice(0,10);
  return s;
}
function kitchenHoldRecord_(r,i){
  return {row:i+2,held:r[0],holdId:String(r[1]||''),batch:String(r[2]||''),sources:String(r[3]||''),product:String(r[4]||''),size:String(r[5]||''),sku:String(r[6]||''),entryDate:String(r[7]||''),initials:String(r[8]||''),dutyOfficer:String(r[9]||''),requestId:String(r[10]||''),finishRequestId:String(r[11]||''),status:String(r[12]||''),notes:String(r[13]||'')};
}
function kitchenOpenBottlingHolds_(ss){
  var rows=kitchenBottleHoldRows_(ss), out=[];
  rows.forEach(function(r,i){
    if(String(r[12]||'')!=='Open')return;
    out.push(kitchenHoldRecord_(r,i));
  });
  out.sort(function(a,b){return new Date(b.held||0)-new Date(a.held||0);});
  return out;
}
function kitchenFindHold_(ss,holdId){
  var id=String(holdId||'').toUpperCase(), rows=kitchenBottleHoldRows_(ss), i;
  for(i=0;i<rows.length;i++) if(String(rows[i][1]||'').toUpperCase()===id) return kitchenHoldRecord_(rows[i],i);
  return null;
}
function kitchenFormatProdTime_(d){
  if(Object.prototype.toString.call(d)==='[object Date]'&&isFinite(d.getTime()))return Utilities.formatDate(d,'America/Chicago','yyyy-MM-dd HH:mm');
  return String(d||'');
}
function kitchenBucketNum_(code){var m=String(code||'').toUpperCase().match(/-B(\d{1,2})(?:-SPLIT)?$/);return m?Number(m[1]):0;}
function kitchenIsSplitBucket_(code){return /-B\d{1,2}-SPLIT$/.test(String(code||'').toUpperCase());}
function kitchenBucketCode_(batch,n,split){return String(batch)+'-B'+n+(split?'-SPLIT':'');}
function kitchenKnownBatch_(ss,code){if(!RX.BATCH.test(code)||!findInCol_(ss.getSheetByName(CFG.batches),1,code))throw new Error('Choose a registered batch.');return code;}
/** Batch code = client + day-of-year (3) + year (2) + daily sequence (2), taken from the CHOSEN date (yyyy-MM-dd), not today. */
function kitchenNewBatch_(ss,dateStr) {
  var when=dateStr?Utilities.parseDate(String(dateStr),'America/Chicago','yyyy-MM-dd'):new Date();
  var prefix=CFG.defaultClient+Utilities.formatDate(when,'America/Chicago','DDDyy');
  for(var i=1;i<=99;i++){var c=prefix+('0'+i).slice(-2);if(!findInCol_(ss.getSheetByName(CFG.batches),1,c)&&!kitchenRows_(ss.getSheetByName(CFG.log),4).some(function(r){return kitchenBase_(r[3])===c;}))return c;}
  throw new Error('Daily batch code space is full.');
}
/** Read-only preview of the batch ID for a chosen date. Nothing is reserved; the real ID is re-checked for uniqueness when the batch is saved. */
function kitchenPreviewBatch(o) {
  o=o||{};kitchenMode_(o);var ss=photoSS_(),date=kitchenEntryDate_(o.date);
  return {batch:kitchenNewBatch_(ss,date),date:date};
}
// Bottle date codes: "KRS <VARIETY> <DDD><YY><NN>". Always the KRS prefix (including test mode).
// DATE_CODE_DIGITS 'bottling-date' = julian day + year of the Date bottled field. Switch to 'mash-batch' to use the mash batch's 7 digits instead.
// NN is per variety per bottling date: reuse the existing code (usually 01) so 1/2/8 oz of the same run share it. Never auto-bump to 02; the user types 02 only to start a separate batch.
var DATE_CODE_PREFIX='KRS';
var DATE_CODE_DIGITS='bottling-date';
var DATE_CODE_VARIETY={
  SA:'SA', 'Sauce A':'SA',
  SB:'SB', 'Sauce B':'SB'
};
function kitchenDateCodeVariety_(product){
  var keys=[product&&product.code, product&&product.name], i, k, n, map=DATE_CODE_VARIETY;
  for(i=0;i<keys.length;i++){
    k=keys[i]; if(!k)continue;
    if(map[k])return map[k];
    n=String(k).toLowerCase();
    for(var name in map) if(name.toLowerCase()===n) return map[name];
  }
  return '';
}
function kitchenJulianDay_(iso){
  var m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(iso||'');
  if(!m)return 0;
  return Math.round((Date.UTC(Number(m[1]),Number(m[2])-1,Number(m[3]))-Date.UTC(Number(m[1]),0,0))/86400000);
}
function kitchenDateCodeStem_(iso){
  if(DATE_CODE_DIGITS==='mash-batch')return '';
  var j=kitchenJulianDay_(iso); if(!j)return '';
  return String(j).padStart(3,'0')+String(iso).slice(2,4);
}
function kitchenExistingDateCodes_(ss,variety,dateStr){
  var log=ss.getSheetByName(CFG.log), rows=log?kitchenLogRows_(ss):[], voidSet=kitchenVoidSet_(ss);
  var stem=kitchenDateCodeStem_(dateStr), found=[], seen={};
  if(!stem||!variety)return found;
  var re=new RegExp('^'+DATE_CODE_PREFIX+' '+variety+' '+stem+'\\d{2}$');
  rows.forEach(function(r){
    if(String(r[2])!=='BOTTLING-DONE')return;
    if(kitchenIsVoided_(voidSet,r))return;
    var d=kitchenData_(r);
    if(String(d.entryDate||'')!==dateStr)return;
    var code=kitchenText_(d.dateCode,40).toUpperCase();
    if(!re.test(code)||seen[code])return;
    seen[code]=1; found.push(code);
  });
  found.sort();
  return found;
}
function kitchenAssignDateCode_(ss,product,dateStr,typed){
  var variety=kitchenDateCodeVariety_(product);
  typed=kitchenText_(typed,40);
  if(!variety){
    if(!typed)throw new Error('Enter the bottle date code (this sauce has no variety code on file).');
    return typed;
  }
  var stem=kitchenDateCodeStem_(dateStr);
  if(!stem)throw new Error('Date is required.');
  var existing=kitchenExistingDateCodes_(ss,variety,dateStr);
  var fallback=DATE_CODE_PREFIX+' '+variety+' '+stem+'01';
  var def=existing[0]||fallback;
  var up=typed.toUpperCase();
  if(!typed||up===fallback||up===def)return def;
  return typed;
}
/** READ-ONLY preview of the bottle date code for a sauce and bottling date. Writes nothing. Test mode reads only TEST rows. */
function kitchenPreviewDateCode(o){
  o=o||{};kitchenMode_(o);
  var ss=photoSS_(), product=null, raw=kitchenCode_(o.product);
  try{if(raw)product=kitchenProduct_(ss,raw);}catch(e){product={code:raw,name:''};}
  if(!product)product={code:raw,name:''};
  var date=o.entryDate?kitchenEntryDate_(o.entryDate):Utilities.formatDate(new Date(),'America/Chicago','yyyy-MM-dd');
  var variety=kitchenDateCodeVariety_(product);
  if(!variety)return {dateCode:'',variety:'',date:date,reused:false,message:'No variety code is on file for this sauce.'};
  var resolved=kitchenAssignDateCode_(ss,product,date,'');
  return {dateCode:resolved,variety:variety,date:date,reused:kitchenExistingDateCodes_(ss,variety,date).indexOf(resolved)>=0};
}
var ING_DEF={
  headers:['Item key','Item name','Aliases','Per-bucket lb','Source','As of','Recipe lb','Notes'],
  // Public copy: the real per-bucket ingredient defaults are private and not included. One placeholder shows the shape.
  recipe:[
    {key:'example-ingredient',name:'Example Ingredient',aliases:'example',lb:1,need:['example']}
  ]
};
function kitchenIngDefName_(){
  var name=CFG.ingDef||(KMODE.test?KTEST.ingDef:KREAL.ingDef);
  if(KMODE.test&&name&&name.indexOf('TEST ')!==0)throw new Error('Test tab names must start with TEST.');
  return name;
}
function kitchenEnsureIngredientDefaults_(ss){
  if(!ss)return null;
  var name=kitchenIngDefName_();
  if(!name)return null;
  var sh=kitchenTable_(ss,name,ING_DEF.headers);
  kitchenIngSeedRecipe_(sh);
  return sh;
}
function kitchenIngSeedRecipe_(sh){
  var last=sh.getLastRow(), have={}, i, p, add=[];
  if(last>1)sh.getRange(2,1,last-1,1).getValues().forEach(function(r){if(r[0])have[String(r[0])]=true;});
  for(i=0;i<ING_DEF.recipe.length;i++){
    p=ING_DEF.recipe[i];
    if(have[p.key])continue;
    add.push([p.key,p.name,p.aliases,p.lb,'recipe','',p.lb,'']);
  }
  if(add.length)sh.getRange(sh.getLastRow()+1,1,add.length,8).setValues(add);
}
function kitchenIngNorm_(s){
  s=String(s||'').toLowerCase();
  try{s=s.normalize('NFD').replace(/[\u0300-\u036f]/g,'');}catch(e){s=s.replace(/jalape[^a-z]/g,'jalapen ').replace(/jalapeo/g,'jalapeno');}
  s=s.replace(/["“”']/g,'');
  s=s.replace(/^\s*\d{3,7}\b/,'');
  s=s.replace(/c\/o\s*usa/g,'');
  s=s.replace(/\b(\d+\s*#|\d+\s*lb\b|\d+\s*oz\b|\d+oz)\b/g,'');
  return s.replace(/[^a-z0-9]+/g,' ').replace(/\s+/g,' ').trim();
}
function kitchenIngHas_(norm,token){
  token=String(token||'').toLowerCase();
  if(!token||!norm)return false;
  if((' '+norm+' ').indexOf(' '+token+' ')>=0)return true;
  if(token.length>=5&&norm.indexOf(token)>=0)return true;
  return false;
}
function kitchenIngMatchRecipe_(norm){
  var i,p,ok,j;
  if(!norm)return null;
  for(i=0;i<ING_DEF.recipe.length;i++){
    p=ING_DEF.recipe[i];
    ok=true;
    for(j=0;j<(p.need||[]).length;j++)if(!kitchenIngHas_(norm,p.need[j])){ok=false;break;}
    if(ok&&p.any&&p.any.length){
      ok=false;
      for(j=0;j<p.any.length;j++)if(kitchenIngHas_(norm,p.any[j])){ok=true;break;}
    }
    if(ok&&p.exclude){
      for(j=0;j<p.exclude.length;j++)if(kitchenIngHas_(norm,p.exclude[j])){ok=false;break;}
    }
    if(ok)return p;
  }
  return null;
}
function kitchenIngItemName_(ss,code){
  var sh=ss.getSheetByName(CFG.ing), r=sh?findInCol_(sh,1,code):0;
  return r?String(sh.getRange(r,5).getDisplayValue()||'').trim():'';
}
function kitchenIngDefRows_(ss){
  var sh=kitchenEnsureIngredientDefaults_(ss);
  return sh&&sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,8).getValues():[];
}
function kitchenIngFindRow_(ss,key){
  var sh=kitchenEnsureIngredientDefaults_(ss), last=sh?sh.getLastRow():0, i, vals;
  if(!sh||last<2)return 0;
  vals=sh.getRange(2,1,last-1,1).getValues();
  for(i=0;i<vals.length;i++)if(String(vals[i][0])===key)return i+2;
  return 0;
}
function kitchenIngRow_(r){
  return {key:String(r[0]||''),name:String(r[1]||''),aliases:String(r[2]||''),lb:Number(r[3])||0,source:String(r[4]||'recipe'),asOf:String(r[5]||''),recipeLb:Number(r[6])||0};
}
function kitchenIngLookup_(ss,item){
  var norm=kitchenIngNorm_(item), rec=kitchenIngMatchRecipe_(norm), rows=kitchenIngDefRows_(ss), i, r, key;
  key=rec?rec.key:'';
  if(key){
    for(i=0;i<rows.length;i++)if(String(rows[i][0])===key)return kitchenIngRow_(rows[i]);
    return {key:rec.key,name:rec.name,lb:rec.lb,source:'recipe',asOf:'',recipeLb:rec.lb};
  }
  for(i=0;i<rows.length;i++){
    r=rows[i];
    if(norm&&(kitchenIngNorm_(r[1])===norm||kitchenIngNorm_(r[0])===norm||kitchenIngHas_(kitchenIngNorm_([r[1],r[2],r[0]].join(' ')),norm)))return kitchenIngRow_(r);
  }
  return null;
}
function kitchenFormatPerBucket_(lb){
  var n=Number(lb)||0, whole, oz;
  if(n<=0)return '0 lb';
  if(n<0.95){
    oz=Math.round(n*16);
    return oz?oz+' oz':(Math.round(n*1000)/1000)+' lb';
  }
  whole=Math.floor(n+1e-9);oz=Math.round((n-whole)*16);
  if(oz===16){whole++;oz=0;}
  if(oz)return whole+' lb '+oz+' oz';
  return whole+' lb';
}
function kitchenSplitWeightFields_(lb){
  var n=Number(lb)||0, whole, oz;
  if(n<=0)return {unit:'lb',gross:'',grossOz:''};
  if(n<0.95){
    oz=Math.round(n*16*1000)/1000;
    return {unit:'oz',gross:String(oz),grossOz:''};
  }
  whole=Math.floor(n+1e-9);oz=Math.round((n-whole)*16);
  if(oz===16){whole++;oz=0;}
  if(oz)return {unit:'lb + oz',gross:String(whole),grossOz:String(oz)};
  return {unit:'lb',gross:String(whole),grossOz:''};
}
function kitchenShortDate_(iso){
  var s=String(iso||'').trim(), m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if(m)return String(Number(m[2]))+'/'+String(Number(m[3]));
  m=/^(\d{1,2})\/(\d{1,2})\//.exec(s);
  if(m)return String(Number(m[1]))+'/'+String(Number(m[2]));
  if(s)return s;
  return Utilities.formatDate(new Date(),'America/Chicago','M/d');
}
function kitchenPreviewIngredientWeight(o){
  o=o||{};kitchenMode_(o);
  var ss=photoSS_(), code=kitchenCode_(o.code), batch=kitchenCode_(o.batch), item='', buckets=0, hit, total, fields, source, note;
  if(code&&!RX.INGLOT.test(code))return {ok:false,mapped:false,message:'Scan an ingredient lot barcode.'};
  if(code)item=kitchenIngItemName_(ss,code);
  if(batch&&batch!=='NEW'){
    try{kitchenKnownBatch_(ss,batch);buckets=kitchenBatchCountInfo_(ss,batch).count||0;}catch(e){return {ok:false,mapped:false,item:item,message:e.message};}
  }
  if(!code||!item)return {ok:true,mapped:false,item:item,buckets:buckets,note:code?'This lot has no item name on file. Enter the weight.':'Scan an ingredient to auto-fill the weight.'};
  if(!buckets)return {ok:true,mapped:false,item:item,buckets:0,note:'Set the batch first. Weight is the per-bucket amount times the official bucket count.'};
  hit=kitchenIngLookup_(ss,item);
  if(!hit||!(hit.lb>0))return {ok:true,mapped:false,item:item,buckets:buckets,note:'No recipe default for this ingredient. Enter the weight.'};
  total=hit.lb*buckets;
  source=hit.source==='measured'?'last measured '+kitchenShortDate_(hit.asOf):'recipe';
  note='Auto: '+buckets+' bucket'+(buckets===1?'':'s')+' × '+kitchenFormatPerBucket_(hit.lb)+' ('+source+')';
  // 2026-11-19 owner request: a 2nd (3rd...) lot of the SAME ingredient into the same batch pre-fills only what the amount still needs:
  // amount - lb already logged for that ingredient in this batch (any lot whose item maps to the same ingredient; voided rows excluded).
  var used=0, usedLots=[];
  try{(kitchenBatchSheet_(ss,batch).ingredients||[]).forEach(function(g){if(!(g.lbs>0)||!g.item)return;var h=kitchenIngLookup_(ss,g.item);if(h&&h.key===hit.key){used+=g.lbs;usedLots.push(g.lot);}});}catch(e){used=0;usedLots=[];}
  used=Math.round(used*1000000)/1000000;
  var left=Math.max(0,Math.round((total-used)*1000000)/1000000), fullLb=Math.round(total*1000000)/1000000;
  var base={ok:true,item:item,buckets:buckets,perBucketLb:hit.lb,perBucketText:kitchenFormatPerBucket_(hit.lb),fullLb:fullLb,usedLb:used,usedLots:usedLots,remainingLb:left,source:hit.source,asOf:hit.asOf||''};
  if(used>0){
    var usedTxt=kitchenFormatPerBucket_(used), fullTxt=kitchenFormatPerBucket_(fullLb);
    if(!(left>0))return Object.assign(base,{mapped:false,totalLb:0,note:'Already used '+usedTxt+' of '+fullTxt+' in this batch ('+usedLots.length+' lot'+(usedLots.length===1?'':'s')+'). Nothing left by the amount; enter a weight only if you are adding more.'});
    fields=kitchenSplitWeightFields_(left);
    return Object.assign(base,{mapped:true,totalLb:left,unit:fields.unit,gross:fields.gross,grossOz:fields.grossOz,
      note:'Left: '+kitchenFormatPerBucket_(left)+' = '+fullTxt+' for '+buckets+' bucket'+(buckets===1?'':'s')+' − '+usedTxt+' already used ('+usedLots.length+' lot'+(usedLots.length===1?'':'s')+')'});
  }
  fields=kitchenSplitWeightFields_(total);
  return Object.assign(base,{mapped:true,totalLb:fullLb,unit:fields.unit,gross:fields.gross,grossOz:fields.grossOz,note:note});
}
function kitchenIngRememberMeasured_(ss,code,batch,weight){
  var item=kitchenIngItemName_(ss,code), buckets, suggested, entered, hit, key, rec, sh, row, today, lb;
  if(!item||!weight||!(weight.net>0))return;
  buckets=kitchenBatchCountInfo_(ss,batch).count||0;
  if(!(buckets>0))return;
  entered=weight.net;
  hit=kitchenIngLookup_(ss,item);
  suggested=hit&&hit.lb>0?hit.lb*buckets:null;
  if(suggested!=null&&Math.abs(entered-suggested)<=0.02)return;
  lb=Math.round((entered/buckets)*1000000)/1000000;
  rec=kitchenIngMatchRecipe_(kitchenIngNorm_(item));
  key=(hit&&hit.key)||(rec&&rec.key)||kitchenIngNorm_(item).replace(/\s+/g,'-').slice(0,40);
  if(!key)return;
  sh=kitchenEnsureIngredientDefaults_(ss);
  row=kitchenIngFindRow_(ss,key);
  today=Utilities.formatDate(new Date(),'America/Chicago','yyyy-MM-dd');
  if(row){
    sh.getRange(row,4).setValue(lb);
    sh.getRange(row,5).setValue('measured');
    sh.getRange(row,6).setValue(today);
    if(!String(sh.getRange(row,2).getDisplayValue()||''))sh.getRange(row,2).setValue(item);
  }else{
    sh.getRange(sh.getLastRow()+1,1,1,8).setValues([[key,item,'',lb,'measured',today,'','']]);
  }
}

/** Running totals after an ingredient goes into a batch: every lot stays its own scan row (traceability); quantities add up per batch, including older rows that still have a bucket ID. */
function kitchenBatchTotalsMessage_(ss,rows,lot,batch,net){
  var items={},sh=ss.getSheetByName(CFG.ing),last=sh?sh.getLastRow():0;
  if(last>1)sh.getRange(2,1,last-1,5).getValues().forEach(function(r){if(r[0])items[String(r[0])]=String(r[4]||'');});
  var item=items[lot]||lot,inBatch=net,sameItem=net,lots={},sameLots={};lots[lot]=1;sameLots[lot]=1;
  rows.forEach(function(r){
    if(String(r[2])!=='USE-IN-BATCH')return;var n=Number(r[9]);if(!isFinite(n))return;
    if(String(r[13])!==batch)return;
    inBatch+=n;lots[String(r[3])]=1;
    if((items[String(r[3])]||String(r[3]))===item){sameItem+=n;sameLots[String(r[3])]=1;}
  });
  function f(x){return String(Math.round(x*1000)/1000);}
  return 'Saved. '+item+': '+f(sameItem)+' lb from '+Object.keys(sameLots).length+' lot'+(Object.keys(sameLots).length===1?'':'s')+' in this batch. Batch '+batch+' total: '+f(inBatch)+' lb from '+Object.keys(lots).length+' ingredient lot'+(Object.keys(lots).length===1?'':'s')+'.';
}
function kitchenNextLot_(ss,packaging){
  var ymd=Utilities.formatDate(new Date(),'America/Chicago','yyMMdd');if(KMODE.test)ymd=String(Number(ymd.slice(0,2))+50)+ymd.slice(2);
  var pre=(packaging?'PKG-':'ING-')+ymd+'-';
  var sh=ss.getSheetByName(packaging?CFG.pkg:CFG.ing);
  for(var i=1;i<=99;i++){var c=pre+('0'+i).slice(-2);if(!findInCol_(sh,1,c)&&!kitchenRows_(ss.getSheetByName(CFG.log),4).some(function(r){return r[3]===c;}))return c;}
  throw new Error('Daily lot code space is full.');
}
function kitchenBucketKnown_(ss,code,rows,allowClosed,allowFinished) {
  if(!RX.BUCKET.test(code))throw new Error('Scan a bucket barcode.');
  kitchenKnownBatch_(ss,kitchenBase_(code));
  var created=rows.some(function(r){return r[3]===code;});
  var br=ss.getSheetByName(CFG.batches), hit=findInCol_(br,1,kitchenBase_(code));
  var legacy=kitchenBucketNum_(code)<=Number(br.getRange(hit,6).getValue()||0);
  if(!created&&!legacy)throw new Error('Unknown bucket. Use Create batch first.');
  var closed=rows.some(function(r){return r[3]===code&&(/^(BUCKET-OUT-COMBINE|SPLIT-BUCKET)$/.test(r[2])||kitchenData_(r).emptied===true);});
  if(closed&&!allowClosed)throw new Error(code+' is already emptied/transferred. Scan its new destination code.');
  // Bucket Finished: a finished bucket is done and can no longer be a source (combine, split, in-house blend, Co-packer, bottling).
  // Other scans (hold, label reprint, pH, waste, finish itself) pass allowFinished. A void of the Finished row (Correct a scan) reopens it.
  if(!allowFinished&&rows.some(function(r){return r[3]===code&&r[2]==='BUCKET-FINISHED';}))throw new Error(code+' is marked finished, so it cannot be used as a source. If that was a mistake, void its Bucket Finished mark in Correct a scan.');
}
function kitchenNextBucket_(ss,batch,rows,reserved,split){
  var br=ss.getSheetByName(CFG.batches), hit=findInCol_(br,1,batch), legacy=hit?Number(br.getRange(hit,6).getValue()||0):0;
  reserved=reserved||{};
  for(var i=1;i<=99;i++){
    if(i<=legacy)continue;
    var regular=kitchenBucketCode_(batch,i,false), splitCode=kitchenBucketCode_(batch,i,true);
    if(reserved[regular]||reserved[splitCode])continue;
    if(rows.some(function(r){var c=String(r[3]||''),ref=String(r[15]||'');return c===regular||c===splitCode||ref===regular||ref===splitCode;}))continue;
    var c=kitchenBucketCode_(batch,i,!!split);
    reserved[c]=true;return c;
  }
  throw new Error('This batch has used its 99 bucket codes.');
}
function kitchenWeight_(ss,input){
  var n=kitchenPositive_(input.gross,'Gross weight'), u=String(input.unit||'lb').toLowerCase();
  if(!Object.prototype.hasOwnProperty.call(UNIT_TO_LB,u))throw new Error('Weight only: lb, oz, g or kg.');
  var t=tareFor_(ss,String(input.container||''));
  if(t===null)throw new Error('Choose a container with a measured tare in Tare Table.');
  var g=round_(n*UNIT_TO_LB[u]);if(g<=t)throw new Error('Gross weight must exceed the container tare.');
  return {gross:g,tare:t,net:round_(g-t),container:String(input.container),entered:n+' '+u};
}
function kitchenField_(o,key,label){var x=kitchenText_(o[key]);if(!x)throw new Error(label+' is required.');return x;}
function kitchenBottlingLines_(o){
  if(Array.isArray(o.lines)&&o.lines.length)return o.lines;
  return [{product:o.product,size:o.size,qty:o.qty,dateCode:o.dateCode,sku:o.sku}];
}
function kitchenProduct_(ss,code){var p=kitchenProducts_(ss).filter(function(p){return p.code===code;})[0];if(!p)throw new Error('Choose a product on Products & Limits.');return p;}
function kitchenResolveReturn_(ss,o,rows){
  var upc=kitchenText_(o.upc,20);if(!/^\d{8,14}$/.test(upc))throw new Error('Scan the bottle UPC (8–14 digits).');
  var matches=kitchenRows_(ss.getSheetByName(KITCHEN.upcs),3).filter(function(r){return String(r[0])===upc;});
  if(matches.length!==1)throw new Error('UPC not uniquely configured. Add its product and size to Kitchen UPCs (UPC as plain text).');
  var date=kitchenField_(o,'dateCode','Bottle date code');
  var candidates={};rows.forEach(function(r){
    if(r[2]!=='BOTTLING-DONE')return;
    var d=kitchenData_(r);
    var parts=String(r[3]).split('-');
    if(parts[1]===String(matches[0][1])&&parts[2]===String(matches[0][2])&&d.dateCode===date)candidates[r[3]]=true;
  });
  kitchenRows_(ss.getSheetByName(KITCHEN.lots),5).forEach(function(r){if(String(r[4]).toUpperCase()==='VOIDED')return;if(String(r[0])===date&&String(r[1])===String(matches[0][1])&&String(r[2])===String(matches[0][2]))candidates[String(r[3])]=true;});
  var codes=Object.keys(candidates).filter(function(c){var p=c.split('-');return RX.FINISHED.test(c)&&p[1]===String(matches[0][1])&&p[2]===String(matches[0][2]);});
  var requested=kitchenCode_(o.code);
  if(requested&&codes.indexOf(requested)<0)throw new Error('Scanned finished lot does not match this UPC and date code.');
  if(requested&&codes.indexOf(requested)>=0)return requested;
  if(codes.length!==1)throw new Error('Date code matches '+codes.length+' finished lots. Scan the exact finished-lot label too, or record the legacy lot/date mapping before returning.');
  return codes[0];
}
function kitchenLotPhotoList_(o){
  var list=[],seen={},docs=[],i;
  if(o&&o.lotPhotos&&o.lotPhotos.length)docs=docs.concat(o.lotPhotos);
  if(o&&o.lotPhoto)docs.push(o.lotPhoto);
  for(i=0;i<docs.length;i++){
    var doc=docs[i];if(!doc||!doc.fileId)continue;
    var id=kitchenText_(doc.fileId,100);if(!id||seen[id])continue;seen[id]=true;
    list.push({fileId:id,url:'https://drive.google.com/file/d/'+encodeURIComponent(id)+'/view',name:kitchenText_(doc.name,200),kind:'LOT-CODE',reused:doc.reused===true,lot:kitchenText_(doc.lot,80),bestBy:kitchenText_(doc.bestBy,10),note:kitchenText_(doc.note,500)});
  }
  return list;
}
function kitchenReceiveLot_(o,action){
  if(action==='RECEIVE-PACKAGING')return '';
  var lot=kitchenText_(o.supplierLot);
  if(!lot&&kitchenLotPhotoList_(o).length)lot='SEE LOT PHOTO';
  if(!lot)throw new Error('Supplier lot is required, or take a lot-code photo.');
  return lot;
}
/* ===== Bucket -> in-house blend: liquid a & liquid b lots (2026-11-24, owner request) =====
 * The blend screen scans the ingredient labels printed at receiving (ING-...). Same checks as Ingredient -> Batch: received, not voided,
 * not marked used up, not on hold. The role comes from the scan slot; a lot whose name says it is the OTHER one is refused. */
var KBLEND_ROLES={LIQUID_A:'Liquid A',LIQUID_B:'Liquid B'};
function kitchenBlendRole_(item){var t=String(item||'').toLowerCase();if(/liquid a/.test(t))return 'LIQUID_A';if(/liquid b/.test(t))return 'LIQUID_B';return '';}
function kitchenBlendLot_(ss,rows,vset,raw,role){
  var code=kitchenCode_(raw);
  if(!RX.INGLOT.test(code))throw new Error('Scan a received ingredient label (ING-…), not '+(code||'a blank')+'.');
  var sh=ss.getSheetByName(CFG.ing),r=sh?findInCol_(sh,1,code):0;
  if(!r)throw new Error(code+' is not a received ingredient.');
  if(vset.codes[code])throw new Error(code+' was voided and cannot be used.');
  if(rows.some(function(x){return x[3]===code&&x[2]==='DONE-LOT';}))throw new Error(code+' was marked used up.');
  if(kitchenHeld_(rows,code))throw new Error(code+' is on hold.');
  var v=sh.getRange(r,1,1,8).getDisplayValues()[0],found=kitchenBlendRole_(v[4]);
  if(role&&found&&found!==role)throw new Error(code+' is '+(v[4]||'another ingredient')+', not '+KBLEND_ROLES[role].toLowerCase()+'.');
  return {code:code,item:String(v[4]||''),supplier:String(v[3]||''),supplierLot:String(v[5]||''),received:String(v[2]||''),role:role||found};
}
/** READ-ONLY: look up one scanned ingredient lot (role filters liquid a / liquid b when set), or ({recent:true, role, batches}) list usable received lots — lots already used in those mash batches' in-house blends first, then the newest received lots. */
function kitchenPreviewBlendLot(o){
  kitchenMode_(o);o=o||{};
  var ss=photoSS_(),vset=kitchenVoidSet_(ss),rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);}),role=String(o.role||'').toUpperCase();
  if(role&&!KBLEND_ROLES[role])throw new Error('Unknown blend ingredient.');
  if(o.recent){
    var sh=ss.getSheetByName(CFG.ing),last=sh?sh.getLastRow():0,out=[],seen={};
    var want=Array.isArray(o.batches)?o.batches.map(function(x){return String(x||'').toUpperCase();}).filter(function(c){return RX.BATCH.test(c);}):[];
    if(want.length){
      rows.forEach(function(r){if(String(r[2])!=='USE-IN-BLEND')return;var c=String(r[3]||'').toUpperCase();if(!RX.INGLOT.test(c)||seen[c])return;
        var d=kitchenData_(r),bb=(Array.isArray(d.batches)?d.batches:[]).map(function(x){return String(x).toUpperCase();});
        var link=String(r[13]||'').toUpperCase();if(want.indexOf(link)<0&&!bb.some(function(b){return want.indexOf(b)>=0;}))return;
        try{var lot=kitchenBlendLot_(ss,rows,vset,c,role);lot.fromBlend=true;lot.blendBatches=bb.length?bb.filter(function(b){return want.indexOf(b)>=0;}): (want.indexOf(link)>=0?[link]:[]);
          seen[c]=true;out.push(lot);}catch(e){}});
    }
    if(last>1){var from=Math.max(2,last-399),vals=sh.getRange(from,1,last-from+1,8).getDisplayValues();
      for(var i=vals.length-1;i>=0&&out.length<(role?8:15)+Object.keys(seen).length;i--){var c=String(vals[i][0]||'').toUpperCase();if(!RX.INGLOT.test(c)||seen[c]||(role&&kitchenBlendRole_(vals[i][4])!==role))continue;
        try{out.push(kitchenBlendLot_(ss,rows,vset,c,role));seen[c]=true;}catch(e){}}}
    return {role:role,lots:out};
  }
  try{return Object.assign({ok:true},kitchenBlendLot_(ss,rows,vset,o.code,role));}catch(e){return {ok:false,code:kitchenCode_(o.code),role:role,error:String(e.message||e)};}
}
function kitchenBlendIngredients_(ss,rows,vset,o){
  var list=Array.isArray(o.blendIngredients)?o.blendIngredients:[],seen={},out=[],n={LIQUID_A:0,LIQUID_B:0};
  if(list.length>20)throw new Error('Scan at most 20 liquid a / liquid b lots.');
  list.forEach(function(x){x=x||{};var role=String(x.role||'').toUpperCase();if(!KBLEND_ROLES[role])throw new Error('Each blend lot must be liquid a or liquid b.');
    var lot=kitchenBlendLot_(ss,rows,vset,x.code,role);if(seen[lot.code])throw new Error(lot.code+' was scanned twice.');seen[lot.code]=true;
    var fz='';if(x.floz!==undefined&&x.floz!==null&&String(x.floz).trim()!==''){fz=Number(x.floz);if(!isFinite(fz)||fz<=0||fz>100000)throw new Error('Amount for '+lot.code+' must be a positive number of fl oz.');fz=round_(fz);}
    lot.floz=fz;n[role]++;out.push(lot);});
  out.counts=n;return out;
}
/* ===== Log variety blend (2026-11-24, owner request) =====
 * Before bottling, the variety batch is made from one or more in-house blended mash batches plus received ingredient lots.
 * Saved as one VARIETY-BLEND row (ID VBL + julian day + yy + 2-digit sequence, e.g. VBL3282601) plus one MASH-IN-VARIETY row per mash
 * batch and one USE-IN-VARIETY row per ingredient lot, all linked to the blend ID. BOTTLING-DONE rows then carry varietyBlend.
 * No quantities are suggested or filled in: amounts are whatever is typed (optional). */
var KVB_UNITS=['lb','oz','fl oz','gal','qt','cup','each'];
function kitchenVarietyRecords_(rows){
  var out={};
  rows.forEach(function(r){if(String(r[2])!=='VARIETY-BLEND')return;var c=String(r[3]||'').toUpperCase(),d=kitchenData_(r);
    out[c]={id:c,variety:String(d.variety||r[15]||''),varietyName:String(d.varietyName||''),mashBatches:Array.isArray(d.mashBatches)?d.mashBatches:[],
      ingredients:Array.isArray(d.ingredients)?d.ingredients:[],blendDate:String(d.entryDate||''),initials:String(r[16]||''),
      time:(r[0] instanceof Date)?Utilities.formatDate(r[0],'America/Chicago','HH:mm'):''};});
  return out;
}
function kitchenVarietyBlendPlan_(ss,rows,vset,o,entryDate,allRows){
  var product=kitchenProduct_(ss,kitchenCode_(o.variety||o.product));
  var list=Array.isArray(o.mashBatches)?o.mashBatches:String(o.mashBatches||'').split(/[\s,]+/);
  var batches=[];list.forEach(function(x){var c=kitchenCode_(x&&x.code!==undefined?x.code:x);if(!c)return;if(RX.BUCKET.test(c))c=kitchenBase_(c);if(batches.indexOf(c)>=0)throw new Error(c+' was added twice.');batches.push(c);});
  if(!batches.length)throw new Error('Add at least one blended mash batch.');
  if(batches.length>10)throw new Error('Add at most 10 mash batches.');
  var mash=batches.map(function(c){
    if(!RX.BATCH.test(c))throw new Error('Scan a mash batch or one of its bucket labels (for example KRS0012601-B1).');
    kitchenKnownBatch_(ss,c);
    if(kitchenHeld_(rows,c))throw new Error('Batch '+c+' is on hold.');
    var b=[];rows.forEach(function(r){if(String(r[2])==='BUCKET-OUT-BLEND'&&(String(r[13]).toUpperCase()===c||kitchenBase_(String(r[3]))===c)){var k=String(r[3]).toUpperCase();if(b.indexOf(k)<0)b.push(k);}});
    if(!b.length)throw new Error('Batch '+c+' has no buckets logged to an in-house blend yet (use Bucket → in-house blend first).');
    return {code:c,buckets:b};
  });
  var ings=Array.isArray(o.ingredients)?o.ingredients:[],seen={},out=[];
  if(ings.length>30)throw new Error('Add at most 30 ingredient lots.');
  ings.forEach(function(x){x=x||{};var lot=kitchenBlendLot_(ss,rows,vset,x.code,'');if(seen[lot.code])throw new Error(lot.code+' was added twice.');seen[lot.code]=true;
    var amt='',unit='';
    if(x.amount!==undefined&&x.amount!==null&&String(x.amount).trim()!==''){amt=Number(x.amount);if(!isFinite(amt)||amt<=0||amt>100000)throw new Error('Amount for '+lot.code+' must be a positive number.');amt=round_(amt);
      unit=String(x.unit||'').trim();if(KVB_UNITS.indexOf(unit)<0)throw new Error('Choose a unit for '+lot.code+'.');}
    out.push({code:lot.code,item:lot.item,supplier:lot.supplier,supplierLot:lot.supplierLot,amount:amt,unit:unit});});
  var stem='VBL'+String(kitchenJulianDay_(entryDate)).padStart(3,'0')+entryDate.slice(2,4),n=0;
  (allRows||rows).forEach(function(r){var c=String(r[3]||'');if(c.indexOf(stem)===0&&/^\d{2}$/.test(c.slice(stem.length)))n=Math.max(n,Number(c.slice(stem.length)));});
  if(n>=99)throw new Error('Too many variety blends today.');
  return {id:stem+String(n+1).padStart(2,'0'),product:product,mash:mash,ingredients:out};
}
/** READ-ONLY: variety blends logged on a day (default today), newest first; or {id} for one. */
function kitchenPreviewVarietyBlends(o){
  kitchenMode_(o);o=o||{};
  var ss=photoSS_(),vset=kitchenVoidSet_(ss),rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);}),recs=kitchenVarietyRecords_(rows);
  var id=kitchenCode_(o.id);if(id)return recs[id]?Object.assign({ok:true},recs[id]):{ok:false,error:id+' is not a logged variety blend.'};
  var day=/^\d{4}-\d{2}-\d{2}$/.test(String(o.date||''))?String(o.date):Utilities.formatDate(new Date(),'America/Chicago','yyyy-MM-dd');
  return {date:day,blends:Object.keys(recs).map(function(k){return recs[k];}).filter(function(b){return b.blendDate===day;}).reverse()};
}
function kitchenParseSources_(o){
  var list=String(o.sources||'').trim().toUpperCase().split(/[\s,]+/).filter(String);
  if(!list.length){var one=kitchenCode_(o.code);if(one)list=[one];}
  return list;
}
function kitchenSourceWeightEntries_(o){
  var out=[],seen={},i,w,code;
  if(o&&Array.isArray(o.sourceWeights)){
    for(i=0;i<o.sourceWeights.length;i++){
      w=o.sourceWeights[i]||{};code=kitchenCode_(w.code||w.bucket);
      if(!code||seen[code])continue;seen[code]=true;
      out.push({code:code,gross:w.gross,unit:w.unit,container:w.container,grossOz:w.grossOz});
    }
  }
  if(!out.length){
    var one=kitchenCode_(o&&o.code);
    if(one&&o&&o.gross!==undefined&&o.gross!=='')out.push({code:one,gross:o.gross,unit:o.unit,container:o.container,grossOz:o.grossOz});
  }
  return out;
}
function kitchenWeightForCode_(ss,entries,code){
  var i,w=null;for(i=0;i<entries.length;i++)if(entries[i].code===code){w=entries[i];break;}
  if(!w)throw new Error('Enter a weight for '+code+'.');
  return kitchenReceiveWeight_(ss,w);
}
function kitchenSumWeights_(weights){
  var g=0,i;for(i=0;i<weights.length;i++)g+=Number(weights[i].gross)||0;
  g=round_(g);
  return {gross:g,tare:0,net:g,container:'',entered:g+' lb'};
}
function kitchenWeightRecord_(w,code){return {code:code||'',entered:w.entered,gross:w.gross,unit:'lb'};}
function kitchenPlan_(ss,o,id) {
  // allRows still holds voided scans: code allocators must never hand a voided code out again. rows = active scans only.
  var allRows=kitchenLogRows_(ss), vset=kitchenVoidSet_(ss), rows=allRows.filter(function(r){return !kitchenIsVoided_(vset,r);}), action=kitchenCode_(o.action), code=kitchenCode_(o.code), initials=kitchenCode_(o.initials);
  if(!/^[A-Z0-9]{1,6}$/.test(initials))throw new Error('Set your initials first (1–6 letters/numbers).');
  if(['RECEIVE','RECEIVE-PACKAGING','CREATE-BUCKET','COMBINE-BUCKET','SPLIT-BUCKET','RETURN-TO-STOCK','BOTTLING-DONE','USE-IN-BATCH','BUCKET-OUT-INTERNAL','BUCKET-OUT-COPACK','PRINT-LABEL','CORRECT-SCAN','HOLD-LOT','RELEASE-LOT','WASTE','START','STOP','BOTTLING-HOLD','BOTTLING-HOLD-DISCARD','CARTON-IN-SHIPPING','CARTON-EMPTY','SHIP','DONE-LOT','PH-CHECK','TEMP-CHECK','DEVIATION','RECEIVE-COPACK','BUCKET-FINISHED','DEVIATION-ACTION','DEVIATION-DISPOSITION','DEVIATION-CLOSE','REVIEW-SIGNOFF','VARIETY-BLEND'].indexOf(action)<0)throw new Error('Unknown kitchen operation.');
  var plan={entries:[],side:[],result:{requestId:id,codes:[],print:[],message:'Saved.'}}, reserved={};
  var extra={}, weight=null, linked='', ref=kitchenText_(o.ref), qty='', notes=kitchenText_(o.notes,1000);
  var entryDate=KITCHEN_DATED.hasOwnProperty(action)?kitchenEntryDate_(o.entryDate):'';
  function emit(a,c,w,q,link,reference,data,flag){
    var type=codeType_(c); if(!type)throw new Error('Unrecognized barcode '+c);
    var dataNotes=[notes,'KREQ='+id,(w?'entered '+w.entered:''),'KDATA='+JSON.stringify(Object.assign({},entryDate?{entryDate:entryDate}:{},data||{},{requestId:id}))].filter(String).join(' | ');
    plan.entries.push([new Date().toISOString(),CFG.defaultClient,a,c,type,'',w?w.container:'',w?w.gross:'',w?w.tare:'',w?w.net:'','lb',q||'',/LOT$/.test(type)?c:'',link||(!/LOT$/.test(type)?kitchenBase_(c):''),'',reference||'',initials,dataNotes,flag||'',0]);
  }
  if(action==='RECEIVE'||action==='RECEIVE-PACKAGING') {
    code=kitchenNextLot_(ss,action==='RECEIVE-PACKAGING');
    extra={item:kitchenField_(o,'item','Ingredient / packaging name'),supplier:kitchenField_(o,'supplier','Supplier'),supplierLot:kitchenReceiveLot_(o,action),invoice:kitchenText_(o.invoice),materialType:kitchenText_(o.materialType),size:kitchenText_(o.packSize),sku:kitchenText_(o.sku,60),entryDate:entryDate};if(kitchenText_(o.pendingId,40))extra.pendingId=kitchenText_(o.pendingId,40);if(kitchenText_(o.customerNo,40))extra.customerNo=kitchenText_(o.customerNo,40);var invDate=kitchenText_(o.invoiceDate,10);if(invDate){if(!/^\d{4}-\d\d-\d\d$/.test(invDate)||isNaN(Date.parse(invDate+'T00:00:00Z')))throw new Error('Invoice date must be a real date.');extra.invoiceDate=invDate;}
    if(action==='RECEIVE'&&(extra.supplierLot==='SEE LOT PHOTO'||o.lotFromPhoto===true))extra.lotFromPhoto=true;
    qty=kitchenPositive_(o.qty===undefined||o.qty===''?1:o.qty,'Quantity received',true);
    if(qty>1000000)throw new Error('Quantity is too large.');
    extra.qty=qty;extra.qtyUnit=kitchenText_(o.qtyUnit|| (action==='RECEIVE'?'units':'pieces'),20);
    if(['units','bottles','jugs','bags','cases','boxes','pieces'].indexOf(extra.qtyUnit)<0)throw new Error('Choose a quantity unit.');
    extra.weightSkipped=action==='RECEIVE-PACKAGING'||o.skipWeight===true;
    ref=extra.supplier;
    if(action==='RECEIVE-PACKAGING'){extra.supplierLot='';delete extra.lotFromPhoto;delete extra.lotPhoto;delete extra.lotPhotos;}
    var doc=o.invoiceDocument||{};
    if(action==='RECEIVE'){
      // A food receive can explicitly defer proof. Packaging never gets a missing-invoice flag.
      if(!o.invoiceDeferred&&!doc.fileId)throw new Error('Take or choose the invoice photo, reuse the session invoice, or choose Invoice to follow.');
      if(doc.fileId){kitchenValidateInvoiceFile_(ss,kitchenText_(doc.fileId,100),id,!!doc.reused);doc.url='https://drive.google.com/file/d/'+encodeURIComponent(kitchenText_(doc.fileId,100))+'/view';extra.invoiceDocument={fileId:kitchenText_(doc.fileId,100),url:kitchenText_(doc.url,1000),reused:!!doc.reused,kind:'INVOICE'};}
      if(o.packingSlip&&o.packingSlip.fileId){kitchenValidateDocument_(ss,o.packingSlip,id,'PACKING-SLIP');o.packingSlip.url='https://drive.google.com/file/d/'+encodeURIComponent(kitchenText_(o.packingSlip.fileId,100))+'/view';extra.packingSlip={fileId:kitchenText_(o.packingSlip.fileId,100),url:kitchenText_(o.packingSlip.url,1000),kind:'PACKING-SLIP'};}
      extra.invoiceDeferred=!!o.invoiceDeferred&&!doc.fileId;
    }else if(o.invoiceDocument&&o.invoiceDocument.fileId){
      kitchenValidateInvoiceFile_(ss,kitchenText_(doc.fileId,100),id,!!doc.reused);doc.url='https://drive.google.com/file/d/'+encodeURIComponent(kitchenText_(doc.fileId,100))+'/view';extra.invoiceDocument={fileId:kitchenText_(doc.fileId,100),url:kitchenText_(doc.url,1000),reused:!!doc.reused,kind:'INVOICE'};
    }
    if(o.packingSlip&&o.packingSlip.fileId&&!extra.packingSlip){kitchenValidateDocument_(ss,o.packingSlip,id,'PACKING-SLIP');o.packingSlip.url='https://drive.google.com/file/d/'+encodeURIComponent(kitchenText_(o.packingSlip.fileId,100))+'/view';extra.packingSlip={fileId:kitchenText_(o.packingSlip.fileId,100),url:kitchenText_(o.packingSlip.url,1000),kind:'PACKING-SLIP'};}
    // Optional lot-code photo (evidence for the supplier lot) and the best-by date read from it. Packaging never has a supplier lot or lot-code photo.
    if(action==='RECEIVE'){
      var photos=kitchenLotPhotoList_(o);photos.forEach(function(p){kitchenValidateDocument_(ss,p,id,'LOT-CODE');});
      if(photos.length){extra.lotPhotos=photos;extra.lotPhoto={fileId:photos[0].fileId,url:photos[0].url,name:photos[0].name,kind:'LOT-CODE',note:'supplier lot as saved: '+extra.supplierLot+(photos.length>1?'; '+photos.length+' lot-code photos':'')};}
    }
    var bestBy=kitchenText_(o.bestBy,10);if(bestBy){if(!/^\d{4}-\d\d-\d\d$/.test(bestBy)||isNaN(Date.parse(bestBy+'T00:00:00Z')))throw new Error('Best-by date must be a real date.');extra.bestBy=bestBy;if(extra.lotPhoto)extra.lotPhoto.note+='; best by '+bestBy;}
    if(extra.lotPhotos&&extra.lotPhotos[0]&&extra.lotPhoto)extra.lotPhotos[0].note=extra.lotPhoto.note;
    if(action==='RECEIVE'&&!extra.weightSkipped)weight=kitchenReceiveWeight_(ss,o);else if(action==='RECEIVE-PACKAGING'){kitchenField_(o,'materialType','Material type');kitchenField_(o,'packSize','Packaging size');}
    emit(action,code,weight,qty,'',ref,extra,extra.weightSkipped?'WEIGHT SKIPPED':'');
    if(extra.weightSkipped)plan.entries[plan.entries.length-1][10]='';
    plan.result.receiveQty=qty;plan.result.qtyUnit=extra.qtyUnit;
    plan.side.push({kind:'receive',action:action,code:code,data:extra});
    // The slim invoice URL is only an optional lot-code / pick-label follow-up. The invoice itself is complete above.
    if(action==='RECEIVE'&&!KMODE.test)plan.result.photo=ScriptApp.getService().getUrl()+'?page=photos&lot='+encodeURIComponent(code)+'&inv='+encodeURIComponent(extra.invoice)+'&from=kitchen&initials='+encodeURIComponent(initials);
    plan.result.print=[code];
  } else if(action==='CREATE-BUCKET') {
    var batch=kitchenCode_(o.batch)||'NEW';
    var batchSide=null;
    if(batch==='NEW'){
      // Only mash is made here. The batch ID comes from the selected date and is checked again at save.
      batch=kitchenNewBatch_(ss,entryDate);
      batchSide={kind:'batch',code:batch,product:'MASH',type:'Mash'};
      plan.side.push(batchSide);
    } else kitchenKnownBatch_(ss,batch);
    var capacity=kitchenField_(o,'capacity','Container size');
    if(['7 gal','30 gal'].indexOf(capacity)<0)throw new Error('Choose a 7 gal or 30 gal container.');
    var nb=kitchenPositive_(o.bucketCount===undefined||o.bucketCount===''?1:o.bucketCount,'Number of buckets',true);
    if(nb>20)throw new Error('A batch can have at most 20 buckets at a time.');
    if(batchSide)batchSide.bucketCount=nb;
    var made=[];
    for(var bi=0;bi<nb;bi++){
      code=kitchenNextBucket_(ss,batch,allRows,reserved);made.push(code);
      emit(action,code,null,'',batch,'',{capacity:capacity,newEmpty:true,bucketCount:nb});
    }
    plan.result.print=made;plan.result.batch=batch;plan.result.message='Saved batch '+batch+' with '+nb+' bucket'+(nb===1?'':'s')+' ('+capacity+').';
  } else if(action==='COMBINE-BUCKET') {
    var sources=kitchenParseSources_(o);
    if(sources.length<2||sources.length>20)throw new Error('Scan 2–20 source buckets.');
    if(sources.some(function(c,i){return sources.indexOf(c)!==i;}))throw new Error('A source bucket was scanned twice.');
    var base=kitchenBase_(sources[0]);
    var sourceEntries=kitchenSourceWeightEntries_(o), sourceWeights=[];
    sources.forEach(function(c){kitchenBucketKnown_(ss,c,rows);if(kitchenHeld_(rows,c))throw new Error('Source '+c+' is on hold.');if(kitchenBase_(c)!==base)throw new Error('Combine only buckets of the SAME batch.');sourceWeights.push(kitchenWeightForCode_(ss,sourceEntries,c));});
    var total=kitchenSumWeights_(sourceWeights);weight=total;code=kitchenNextBucket_(ss,base,allRows,reserved);
    sources.forEach(function(c,i){emit('BUCKET-OUT-COMBINE',c,sourceWeights[i],'',base,code,{destination:code,wholeBucket:true,weight:sourceWeights[i].entered,total:total.entered});});
    emit(action,code,weight,'',base,'',{sources:sources,capacity:'30 gal',wholeBucket:true,total:total.entered,sourceWeights:sources.map(function(c,i){return kitchenWeightRecord_(sourceWeights[i],c);})});plan.result.print=[code];plan.result.message='Saved. Combined into '+code+' · 30-gal total '+total.entered+'.';
  } else if(action==='SPLIT-BUCKET') {
    kitchenBucketKnown_(ss,code,rows);if(kitchenHeld_(rows,code))throw new Error('Source is on hold.');var base=kitchenBase_(code), dst=[], splitW=[];
    ['first','second'].forEach(function(k){var w=kitchenReceiveWeight_(ss,o[k]||{});var c=kitchenNextBucket_(ss,base,allRows,reserved,true);dst.push(c);splitW.push(w);emit('CREATE-BUCKET',c,w,'',base,code,{source:code,split:true});});
    var splitTotal=kitchenSumWeights_(splitW);
    emit(action,code,null,'',base,'',{destinations:dst,wholeBucket:true,total:splitTotal.entered,weights:dst.map(function(c,i){return kitchenWeightRecord_(splitW[i],c);})});plan.result.print=dst;plan.result.message='Saved. Split into '+dst.join(' and ')+' · total '+splitTotal.entered+'.';
  } else if(action==='RETURN-TO-STOCK') {
    code=kitchenResolveReturn_(ss,o,rows);kitchenKnownCode_(ss,code,rows,false);qty=kitchenPositive_(o.qty,'Bottles returned',true);
    emit(action,code,null,qty,'','',{upc:String(o.upc),dateCode:String(o.dateCode),hold:!!o.hold});
  } else if(action==='BOTTLING-DONE') {
    var base=kitchenKnownBatch_(ss,kitchenCode_(o.batch));
    var sources=String(o.sources||o.source||'').trim().toUpperCase().split(/[\s,]+/).filter(Boolean);
    if(!sources.length)throw new Error('Choose at least one source bucket or barrel.');
    if(sources.length>20)throw new Error('Choose at most 20 source buckets.');
    if(sources.some(function(c,i){return sources.indexOf(c)!==i;}))throw new Error('A source bucket was selected twice.');
    sources.forEach(function(c){
      if(!RX.BUCKET.test(c))throw new Error('Choose a bucket or barrel barcode (for example KRS0012601-B1).');
      if(kitchenBase_(c)!==base)throw new Error(c+' belongs to batch '+kitchenBase_(c)+', not '+base+'.');
      // In-house blend often empties the bucket and the bucket is later washed away. Allow those sources.
      // A typed/scanned fallback still has to be a known bucket; combined-away buckets without a blend row stay rejected.
      var blended=rows.some(function(r){return String(r[2])==='BUCKET-OUT-BLEND'&&String(r[3])===c;});
      kitchenBucketKnown_(ss,c,rows,blended);
      if(kitchenHeld_(rows,c))throw new Error('Source '+c+' is on hold. Release only after authorized review.');
    });
    var source=sources[0];
    var holdId=kitchenCode_(o.holdId||o.holdID||'');
    if(holdId){
      var openHold=kitchenFindHold_(ss,holdId);
      if(!openHold||openHold.status!=='Open')throw new Error('That held bottling is not open.');
    }
    var newStyle=Array.isArray(o.lines)||o.confirmTemp!==undefined||o.confirmHeld!==undefined;
    var lines=kitchenBottlingLines_(o), seen={}, printCodes=[];
    var vbId=kitchenCode_(o.varietyBlend),vbRec=null;
    if(vbId){vbRec=kitchenVarietyRecords_(rows)[vbId];if(!vbRec)throw new Error(vbId+' is not a logged variety blend.');if(vbRec.mashBatches.indexOf(base)<0)throw new Error('Batch '+base+' is not in variety blend '+vbId+' ('+vbRec.mashBatches.join(', ')+').');}
    if(!lines.length)throw new Error('Pick a sauce and a bottle size.');
    lines.forEach(function(line){
      var product=kitchenProduct_(ss,kitchenCode_(line.product||o.product)), size=String(line.size||o.size||'');
      if(['1','2','8'].indexOf(size)<0)throw new Error('Choose 1, 2 or 8 oz.');
      var key=product.code+'-'+size;
      if(seen[key])throw new Error('The same sauce and size was added twice. Combine those bottle counts.');
      seen[key]=true;
      var lineQty=kitchenPositive_(line.qty!=null?line.qty:o.qty,'Bottle count',true);
      var lineCode=base+'-'+product.code+'-'+size;
      if(vbRec&&vbRec.variety!==product.code)throw new Error('Variety blend '+vbId+' is '+(vbRec.varietyName||vbRec.variety)+', not '+product.name+'.');
      var start,end,cook,fill;
      if(newStyle){
        start=kitchenText_(o.start||'');end=kitchenText_(o.end||'');
        if(!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}[+-]\d{2}:\d{2}$/.test(start)||!isFinite(Date.parse(start)))start='';
        if(!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}[+-]\d{2}:\d{2}$/.test(end)||!isFinite(Date.parse(end)))end='';
        cook=product.cook;fill=product.fill;
      }else{
        start=kitchenText_(o.start);end=kitchenText_(o.end);
        if(!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}[+-]\d{2}:\d{2}$/.test(start)||!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}[+-]\d{2}:\d{2}$/.test(end)||!isFinite(Date.parse(start))||!isFinite(Date.parse(end))||Date.parse(end)<Date.parse(start))throw new Error('Enter start and end times (end must follow start).');
        cook=kitchenPositive_(o.cook,'Cook temperature');fill=kitchenPositive_(o.fill,'Fill temperature');
      }
      extra={source:source,sources:sources,start:start,end:end,dateCode:kitchenAssignDateCode_(ss,product,entryDate,line.dateCode||o.dateCode),cook:cook,fill:fill,paCook:product.cook,paFill:product.fill,paHold:product.hold,paInvert:1,inverted:!!(o.inverted||o.confirmInvert),hold:!!o.hold,holdId:holdId||''};
      if(newStyle){extra.confirmTemp=!!o.confirmTemp;extra.confirmHeld=!!o.confirmHeld;}
      if(vbRec){extra.varietyBlend=vbId;extra.varietyMash=vbRec.mashBatches;}
      extra.phCheck=kitchenBottlingPhStamp_(ss,rows,base,sources,product.code);
      var deviates=newStyle?(product.cook===null||product.fill===null):(product.cook===null||product.fill===null||cook<product.cook||fill<product.fill);
      if(deviates&&!notes)throw new Error('Missing PA limits or below-limit temperature: explain in Notes and check Hold.');
      if(deviates&&!o.hold)throw new Error('Check Hold / quarantine for missing PA or below-limit temperatures.');
      emit(action,lineCode,null,lineQty,'',source,extra,deviates?'PA REVIEW REQUIRED; HOLD':o.hold?'HOLD':'');
      // Targets are not represented as actual thermometer readings. Checks below are explicitly marked operator-confirmed defaults.
      if(cook!==null&&cook!==undefined&&cook!==''){emit('TEMP-CHECK',lineCode,null,'','','COOK',{stage:'cook',operatorConfirmed:newStyle?!!o.confirmTemp:true});plan.entries[plan.entries.length-1][14]=cook;}
      if(fill!==null&&fill!==undefined&&fill!==''){emit('TEMP-CHECK',lineCode,null,'','','FILL',{stage:'fill',operatorConfirmed:newStyle?!!o.confirmTemp:true});plan.entries[plan.entries.length-1][14]=fill;}
      if(deviates)emit('DEVIATION',lineCode,null,'','','',{reason:'PA missing or below limit',details:extra},'HOLD');
      printCodes.push(lineCode);
      if(!code)code=lineCode;
      if(!qty)qty=lineQty;
    });
    plan.result.print=printCodes;plan.result.sources=sources;plan.result.sourceBatch=base;
    if(vbRec)plan.result.varietyBlend=vbId;
    if(holdId){
      plan.side.push({kind:'bottlehold',op:'finish',holdId:holdId,requestId:id});
      plan.result.holdId=holdId;
    }
    plan.result.bottlingHolds=kitchenOpenBottlingHolds_(ss).filter(function(h){return h.holdId!==holdId;});
  } else if(action==='VARIETY-BLEND') {
    var vb=kitchenVarietyBlendPlan_(ss,rows,vset,o,entryDate,allRows),mb=vb.mash.map(function(m){return m.code;});
    code=vb.id;
    emit('VARIETY-BLEND',vb.id,null,'',mb[0],vb.product.code,{variety:vb.product.code,varietyName:vb.product.name,mashBatches:mb,buckets:vb.mash,ingredients:vb.ingredients});
    vb.mash.forEach(function(m){emit('MASH-IN-VARIETY',m.code,null,'',vb.id,vb.product.code,{varietyBlend:vb.id,variety:vb.product.code,buckets:m.buckets});});
    vb.ingredients.forEach(function(x){emit('USE-IN-VARIETY',x.code,null,x.amount===''?'':x.amount,vb.id,vb.product.code,{varietyBlend:vb.id,variety:vb.product.code,item:x.item,supplierLot:x.supplierLot,amount:x.amount,unit:x.unit});});
    plan.result.varietyBlend=vb.id;plan.result.codes=[vb.id];
    plan.result.message='Variety blend '+vb.id+' saved: '+vb.product.name+' · mash '+mb.join(', ')+' · '+vb.ingredients.length+' ingredient lot'+(vb.ingredients.length===1?'':'s')+'.';
  } else if(action==='USE-IN-BATCH') {
    if(!RX.INGLOT.test(code)||!findInCol_(ss.getSheetByName(CFG.ing),1,code))throw new Error('Scan a received ingredient barcode.');
    if(vset.codes[code])throw new Error(code+' was voided and cannot be used.');
    if(rows.some(function(r){return r[3]===code&&r[2]==='DONE-LOT';}))throw new Error('This ingredient lot was marked used up.');
    if(kitchenHeld_(rows,code))throw new Error('This ingredient is on hold.');
    var batch=kitchenCode_(o.batch);
    if(!batch||batch==='NEW'){
      var legacyBucket=kitchenCode_(o.bucket);
      if(RX.BUCKET.test(legacyBucket))batch=kitchenBase_(legacyBucket);
    }
    if(!batch)throw new Error('Choose a batch.');
    linked=kitchenKnownBatch_(ss,batch);
    if(kitchenHeld_(rows,linked))throw new Error('This batch is on hold.');
    weight=kitchenReceiveWeight_(ss,o);
    kitchenIngRememberMeasured_(ss,code,linked,weight);
    // Ingredients go into the whole batch. Do not record a bucket ID on new rows; older rows that have one stay readable.
    emit(action,code,weight,'',linked,'',{});
    plan.result.message=kitchenBatchTotalsMessage_(ss,rows,code,linked,weight.net);
  } else if(action==='BUCKET-OUT-INTERNAL'||action==='BUCKET-OUT-COPACK') {
    var sources=kitchenParseSources_(o);
    if(sources.length<1||sources.length>20)throw new Error('Scan 1–20 buckets.');
    if(sources.some(function(c,i){return sources.indexOf(c)!==i;}))throw new Error('A source bucket was scanned twice.');
    var sourceEntries=kitchenSourceWeightEntries_(o), sourceWeights=[];
    sources.forEach(function(c){kitchenBucketKnown_(ss,c,rows);if(kitchenHeld_(rows,c))throw new Error((action==='BUCKET-OUT-INTERNAL'?'Source ':'')+c+' is on hold.');sourceWeights.push(kitchenWeightForCode_(ss,sourceEntries,c));});
    var total=kitchenSumWeights_(sourceWeights);
    sources.forEach(function(c,i){
      var w=sourceWeights[i], rowLink='';
      if(action==='BUCKET-OUT-INTERNAL')rowLink=kitchenKnownBatch_(ss,kitchenBase_(c));
      // Preserve v3 costing's BUCKET-OUT-BLEND query while presenting one in-house button. One Scan Log row per bucket so bottling pick lists still read BUCKET-OUT-BLEND.
      emit(action==='BUCKET-OUT-INTERNAL'?'BUCKET-OUT-BLEND':action,c,w,'',rowLink,ref,{destination:action==='BUCKET-OUT-INTERNAL'?'in-house':'Co-packer',emptied:!!o.emptied,weight:w.entered,total:total.entered,sources:sources});
    });
    plan.result.message='Saved '+sources.length+' bucket'+(sources.length===1?'':'s')+' · total '+total.entered+'.';
    if(action==='BUCKET-OUT-INTERNAL'){
      // One USE-IN-BLEND row per scanned liquid a / liquid b lot: lot code, linked mash batch, reference LIQUID_A / LIQUID_B, KDATA with the
      // buckets of this blend and the fl oz entered. The same request id ties them to the BUCKET-OUT-BLEND rows (bucket -> batch -> lots).
      var blendLots=kitchenBlendIngredients_(ss,rows,vset,o),batches=[];
      sources.forEach(function(c){var bb=kitchenBase_(c);if(batches.indexOf(bb)<0)batches.push(bb);});
      var blendLink=batches.length?kitchenKnownBatch_(ss,batches[0]):'';
      blendLots.forEach(function(x){emit('USE-IN-BLEND',x.code,null,'',blendLink,x.role,{role:x.role,floz:x.floz,item:x.item,supplierLot:x.supplierLot,sources:sources,batches:batches});});
      var bc=blendLots.counts;
      plan.result.message+=' Liquid A: '+(bc.LIQUID_A?bc.LIQUID_A+' lot'+(bc.LIQUID_A>1?'s':''):'none scanned')+' · Liquid B: '+(bc.LIQUID_B?bc.LIQUID_B+' lot'+(bc.LIQUID_B>1?'s':''):'none scanned')+'.';
    }
  } else if(action==='PRINT-LABEL') {
    if(o.labelKind==='New carton'){
      kitchenKnownCode_(ss,code,rows,false);if(!RX.FINISHED.test(code))throw new Error('Scan a finished-lot label for the new carton.');
      var root=code;code='';for(var c=1;c<=999;c++){var candidate=root+'-C'+('00'+c).slice(-Math.max(2,String(c).length));if(!allRows.some(function(r){return r[3]===candidate;})){code=candidate;break;}}
      if(!code)throw new Error('Carton code space full.');
    }
    var type=kitchenKnownCode_(ss,code,rows,false);
    var expected={Batch:'BATCH',Bucket:'BUCKET','Finished lot':'FINISHED',Carton:'CARTON',Ingredient:'INGLOT',Packaging:'PKGLOT'};
    if(expected[o.labelKind]&&expected[o.labelKind]!==type)throw new Error('That barcode is not a '+o.labelKind+' label.');
    var printCodes=Array.isArray(o.codes)?o.codes.map(kitchenCode_):[code];
    if(printCodes.length<1||printCodes.length>99)throw new Error('Print 1–99 codes per job.');
    var printQtys, i;
    if(Array.isArray(o.qtys)&&o.qtys.length){
      if(o.qtys.length!==printCodes.length)throw new Error('Give a label quantity for each code.');
      printQtys=o.qtys.map(function(n,idx){var q=Number(n);if(!isFinite(q)||q<0||q>100||q!==Math.floor(q))throw new Error('Label quantity for '+printCodes[idx]+' must be a whole number from 0 to 100.');return q;});
    } else {
      var count=kitchenPositive_(o.qty,'Label quantity',true);
      if(count>100)throw new Error('Print at most 100 labels at once.');
      printQtys=printCodes.map(function(){return count;});
    }
    var kept=[], keptQ=[];
    for(i=0;i<printCodes.length;i++) if(printQtys[i]>=1){kept.push(printCodes[i]);keptQ.push(printQtys[i]);}
    if(!kept.length)throw new Error('Enter at least 1 label for one code. Use 0 to skip a code.');
    kept.forEach(function(c,idx){var t=kitchenKnownCode_(ss,c,rows,false);emit(action,c,null,keptQ[idx],'','',{kind:t,requested:true});});
    plan.result.print=kept;plan.result.printQty=keptQ[0];plan.result.printQtys=keptQ;plan.result.message='Print job prepared. Use the print dialog; this does not prove labels printed.';
  } else if(action==='BUCKET-FINISHED') {
    // Bucket Finished: these buckets are empty / done (one code, or o.codes for the "Mark these buckets finished" offer after bottling).
    // One BUCKET-FINISHED row per bucket; when the last open bucket is finished, one BATCH-COMPLETE row in the SAME save.
    var finCodes=(Array.isArray(o.codes)&&o.codes.length?o.codes:[o.code]).map(kitchenCode_).filter(function(c,i,a){return c&&a.indexOf(c)===i;});
    if(!finCodes.length)finCodes=[kitchenCode_(o.code)];
    if(finCodes.length>40)throw new Error('Choose at most 40 buckets.');
    code=finCodes[0];
    finCodes.forEach(function(c){if(!RX.BUCKET.test(c))throw new Error('Choose a bucket of the batch (for example KRS0012601-B1).');});
    var finBatch=kitchenBase_(code);
    finCodes.forEach(function(c){if(kitchenBase_(c)!==finBatch)throw new Error('Mark buckets of ONE batch at a time ('+c+' is not in '+finBatch+').');kitchenKnownCode_(ss,c,rows,false);});
    var finSt=kitchenBucketStates_(ss,finBatch,rows);
    finCodes.forEach(function(c){
      var fb=finSt.buckets.filter(function(b){return b.code===c;})[0];
      if(!fb)throw new Error(c+' is not one of the buckets counted for '+finBatch+' (official count '+finSt.total+').');
      if(fb.state==='finished')throw new Error(c+' is already marked finished.');
      if(fb.state==='moved')throw new Error(c+' was already combined, split or sent in-house. There is nothing left to finish.');
      if(fb.held)throw new Error(c+' is on hold / quarantine. Release it before marking it finished.');
    });
    var stillOpen=finSt.buckets.filter(function(b){return b.state==='open'&&finCodes.indexOf(b.code)<0;}).length;
    finCodes.forEach(function(c,i){
      var fb=finSt.buckets.filter(function(b){return b.code===c;})[0];
      emit(action,c,null,'','','',{batch:finBatch,bucket:fb.num,split:fb.split,finished:finSt.finished+i+1,total:finSt.total,last:stillOpen===0&&i===finCodes.length-1});
    });
    if(stillOpen===0){
      var doneList=finSt.buckets.map(function(b){return b.code;});
      emit('BATCH-COMPLETE',finBatch,null,'','','',{batch:finBatch,buckets:doneList,total:finSt.total,lastBucket:finCodes[finCodes.length-1],reCompleted:finSt.markEntry>0});
    }
    var finNow=finSt.finished+finCodes.length;
    plan.side.push({kind:'batchStatus',batch:finBatch});
    plan.result.batch=finBatch;plan.result.bucket=code;plan.result.buckets=finCodes;plan.result.finished=finNow;plan.result.total=finSt.total;plan.result.batchComplete=stillOpen===0;
    var finWhat=finCodes.length===1?code:finCodes.length+' buckets ('+finCodes.join(', ')+')';
    plan.result.message=(stillOpen===0?'Marked '+finWhat+' finished. All '+finSt.total+' bucket'+(finSt.total===1?'':'s')+' are finished: batch '+finBatch+' is COMPLETE.':'Marked '+finWhat+' finished ('+finNow+' of '+finSt.total+').');
  } else if(/^DEVIATION-(ACTION|DISPOSITION|CLOSE)$/.test(action)) {
    // Deviation follow-up: corrective action / disposition / close-out. Append-only rows that point at the deviation entry.
    var dvEntry=Number(o.deviation), dv=kitchenDeviationList_(rows).filter(function(x){return x.entry===dvEntry;})[0];
    if(!dv)throw new Error('That deviation was not found.');
    code=dv.code;
    if(dv.closed)throw new Error('This deviation is already closed out.');
    var dvWho=Utilities.formatDate(new Date(),'America/Chicago','MM/dd')+' '+initials;
    if(action==='DEVIATION-ACTION'){
      notes=kitchenText_(o.text||o.notes,500);if(notes.length<3)throw new Error('Describe the corrective action taken.');
      emit(action,code,null,'','','',{deviation:dvEntry,text:notes});
      plan.side.push({kind:'devSheet',req:dv.req,col:7,text:dvWho+': '+notes});
      plan.result.message='Saved corrective action for deviation #'+dvEntry+'.';
    } else if(action==='DEVIATION-DISPOSITION') {
      var disp=kitchenCode_(o.disposition);if(!KDEV.dispositions[disp])throw new Error('Choose a disposition: Release, Rework or Dispose.');
      notes=kitchenText_(o.reason||o.notes,300);if(disp==='RELEASE'&&notes.length<3)throw new Error('Release needs a reason / authorization.');
      emit(action,code,null,'','','',{deviation:dvEntry,disposition:disp,reason:notes},disp==='RELEASE'?'':disp==='DISPOSE'?'DISPOSED / HOLD':'REWORK / HOLD');
      if(disp==='RELEASE'&&dv.held)emit('RELEASE-LOT',code,null,'','','',{hold:false,reason:notes,deviation:dvEntry},'RELEASED BY OPERATOR');
      plan.side.push({kind:'devSheet',req:dv.req,col:8,replace:true,text:KDEV.dispositions[disp]+(notes?': '+notes:'')+' ('+dvWho+')'});
      plan.result.disposition=disp;
      plan.result.message='Disposition for deviation #'+dvEntry+': '+KDEV.dispositions[disp]+'.'+(disp==='RELEASE'?(dv.held?' The lot is released from hold.':''):' The lot stays on hold.');
    } else {
      if(!dv.actions.length)throw new Error('Add at least one corrective action before closing out.');
      if(!dv.disposition)throw new Error('Choose a disposition before closing out.');
      var dvReviewer=kitchenField_(o,'dutyOfficer','Duty Officer on file');
      emit(action,code,null,'','','',{deviation:dvEntry,reviewer:dvReviewer,disposition:dv.disposition.value,notes:notes});
      plan.side.push({kind:'devSheet',req:dv.req,col:12,replace:true,text:dvReviewer+' '+Utilities.formatDate(new Date(),'America/Chicago','MM/dd')});
      plan.result.message='Deviation #'+dvEntry+' closed out (signed '+dvReviewer+').'+(dv.disposition.value!=='RELEASE'&&kitchenHeld_(rows,code)?' The lot stays on hold.':'');
    }
    plan.result.deviation=dvEntry;plan.result.devCode=code;
  } else if(action==='REVIEW-SIGNOFF') {
    // Record review sign-off by the Duty Officer on file. Missing items are listed on the row but never block.
    var rvRaw=kitchenCode_(o.batch||o.code), rvBatch=RX.BATCH.test(rvRaw)?rvRaw:kitchenBase_(rvRaw);
    if(!RX.BATCH.test(rvBatch))throw new Error('Choose the mash batch to review.');
    kitchenKnownBatch_(ss,rvBatch);code=rvBatch;
    var rvWho=kitchenField_(o,'dutyOfficer','Duty Officer on file'), rv=kitchenReviewState_(ss,rows,rvBatch);
    if(rv.signed&&rv.signed.changedSince===0)throw new Error('Batch '+rvBatch+' was already signed by '+rv.signed.reviewer+' at '+rv.signed.time+'. Nothing has changed since.');
    emit(action,rvBatch,null,'','','',{batch:rvBatch,reviewer:rvWho,warn:rv.warn,withOpen:rv.warn.length>0,open:rv.openDeviations.map(function(e){return e.entry;})},rv.warn.length?'REVIEWED WITH OPEN ITEMS':'');
    plan.result.batch=rvBatch;plan.result.warn=rv.warn;
    plan.result.message='Records for '+rvBatch+' signed by '+rvWho+'.'+(rv.warn.length?' Open items were listed on the sign-off ('+rv.warn.join(', ')+').':'');
  } else if(action==='HOLD-LOT'||action==='RELEASE-LOT') {
    kitchenKnownCode_(ss,code,rows,false);notes=kitchenField_(o,'notes','Reason / authorization');
    emit(action,code,null,'','','',Object.assign({hold:action==='HOLD-LOT',reason:notes},Number(o.deviation)?{deviation:Number(o.deviation)}:{}),action==='HOLD-LOT'?'HOLD':'RELEASED BY OPERATOR');
  } else if(action==='CORRECT-SCAN') {
    var entry=kitchenPositive_(o.entry,'Original entry ID',true), original=allRows.filter(function(r){return Number(r[19])===entry;})[0];
    if(!original)throw new Error('Original scan not found.');
    if(o.changes&&typeof o.changes==='object'&&kitchenCode_(o.mode)!=='NOTE') {
      var cr=kitchenCorrPlan_(ss,o,id,entry,original,allRows,rows,initials);
      code=cr.code;notes=cr.notes;
      emit(action,cr.code,null,'','','entry '+entry,cr.data,'CORRECTION APPLIED');
      plan.side.push(cr.side);
      plan.result.corrected=true;plan.result.entry=entry;plan.result.changes=cr.side.diff;plan.result.reprint=cr.side.reprint;plan.result.printed=cr.side.printed;plan.result.newCode=cr.code;plan.result.codeChanged=cr.code!==cr.side.oldCode;
      plan.result.message='Corrected scan #'+entry+' ('+cr.side.action+'): '+cr.side.diff.length+' change'+(cr.side.diff.length===1?'':'s')+' saved. The original row is kept and marked CORRECTED.';
    } else {
      code=String(original[3]);notes=kitchenField_(o,'notes','What was wrong and the correct value');
      emit(action,code,null,'','','entry '+entry,{originalEntry:entry,correction:notes,mode:'note'},'MANUAL RECONCILIATION REQUIRED');
    }
  } else if(action==='WASTE') {
    kitchenKnownCode_(ss,code,rows,true);notes=kitchenField_(o,'notes','Waste reason');
    weight=kitchenReceiveWeight_(ss,o);emit(action,code,weight,'','','',{reason:notes});
  } else if(action==='BOTTLING-HOLD'||action==='BOTTLING-HOLD-DISCARD') {
    var holdId=kitchenCode_(o.holdId||o.holdID||o.code||'');
    if(action==='BOTTLING-HOLD'){
      var batch=kitchenKnownBatch_(ss,kitchenCode_(o.batch));
      var sources=String(o.sources||o.source||'').trim().toUpperCase().split(/[\s,]+/).filter(Boolean);
      if(!sources.length)throw new Error('Choose at least one source bucket or barrel.');
      if(sources.length>20)throw new Error('Choose at most 20 source buckets.');
      if(sources.some(function(c,i){return sources.indexOf(c)!==i;}))throw new Error('A source bucket was selected twice.');
      sources.forEach(function(c){
        if(!RX.BUCKET.test(c))throw new Error('Choose a bucket or barrel barcode (for example KRS0012601-B1).');
        if(kitchenBase_(c)!==batch)throw new Error(c+' belongs to batch '+kitchenBase_(c)+', not '+batch+'.');
        var blended=rows.some(function(r){return String(r[2])==='BUCKET-OUT-BLEND'&&String(r[3])===c;});
        kitchenBucketKnown_(ss,c,rows,blended);
      });
      var productCode=kitchenCode_(o.product), size=String(o.size||''), sku=kitchenText_(o.sku,80), product=null;
      if(productCode||size){
        if(['1','2','8'].indexOf(size)<0)throw new Error('Choose 1, 2 or 8 oz.');
        product=kitchenProduct_(ss,productCode);
      }
      if(!holdId)holdId=kitchenHoldCode_(id);
      var prior=kitchenBottleHoldRows_(ss).filter(function(r){return String(r[10])===id;})[0];
      var existing=kitchenFindHold_(ss,holdId);
      if(prior){
        plan.result.holdId=String(prior[1]||holdId);plan.result.already=true;plan.result.bottlingHolds=kitchenOpenBottlingHolds_(ss);
        plan.result.message='This hold was already recorded.';
      } else if(existing&&existing.status!=='Open'){
        throw new Error('That held bottling is not open.');
      } else {
        code=holdId;
        extra={holdId:holdId,batch:batch,sources:sources,product:product?product.code:'',size:size,sku:sku,dutyOfficer:kitchenText_(o.dutyOfficer,60),open:true};
        emit('BOTTLING-HOLD',code,null,'',batch,'',extra);
        plan.side.push({kind:'bottlehold',op:existing?'update':'start',holdId:holdId,held:new Date(),batch:batch,sources:sources,product:product?product.code:'',size:size,sku:sku,entryDate:entryDate,initials:initials,dutyOfficer:extra.dutyOfficer,requestId:id,notes:notes});
        plan.result.holdId=holdId;
        plan.result.bottlingHolds=kitchenOpenBottlingHolds_(ss).filter(function(h){return h.holdId!==holdId;}).concat([{holdId:holdId,batch:batch,sources:sources.join(' '),product:product?product.code:'',size:size,sku:sku,entryDate:entryDate,initials:initials,status:'Open',requestId:id}]);
        plan.result.message='Held bottling for '+batch+' · '+sources.length+' bucket'+(sources.length===1?'':'s')+'.';
      }
    } else {
      if(!holdId)throw new Error('Choose which held bottling to discard.');
      var openHold=kitchenFindHold_(ss,holdId);
      var priorDisc=kitchenBottleHoldRows_(ss).filter(function(r){return String(r[11])===id;})[0];
      if(priorDisc){
        plan.result.holdId=String(priorDisc[1]||holdId);plan.result.already=true;plan.result.bottlingHolds=kitchenOpenBottlingHolds_(ss);
        plan.result.message='This discard was already recorded.';
      } else {
        if(!openHold||openHold.status!=='Open')throw new Error('That held bottling is not open.');
        code=holdId;
        extra={holdId:holdId,batch:openHold.batch,sources:String(openHold.sources||'').split(/[\s,]+/).filter(Boolean),open:false,discarded:true,dutyOfficer:kitchenText_(o.dutyOfficer,60)};
        emit('BOTTLING-HOLD-DISCARD',code,null,'',openHold.batch||'','',extra);
        plan.side.push({kind:'bottlehold',op:'discard',holdId:holdId,requestId:id});
        plan.result.holdId=holdId;
        plan.result.bottlingHolds=kitchenOpenBottlingHolds_(ss).filter(function(h){return h.holdId!==holdId;});
        plan.result.message='Discarded held bottling '+holdId+'.';
      }
    }
  } else if(action==='START'||action==='STOP') {
    var now=new Date(), sh=kitchenProdTimeSheet_(ss), sessions=kitchenOpenProduction_(ss);
    if(action==='START'){
      var jobs=kitchenParseJobList_(o); if(!jobs.length)throw new Error('Choose at least one job (Mash, Blend, Bottling, Cleaning, or Other).');
      var batches=kitchenParseBatchList_(ss,o);
      var session=kitchenProdSessionCode_(id), prior=kitchenProdTimeRows_(ss).filter(function(r){return String(r[8])===id;})[0];
      if(prior){
        plan.result.session=String(prior[7]||session);plan.result.already=true;plan.result.productionOpen=kitchenOpenProduction_(ss);
        plan.result.message='This start was already recorded.';
      } else {
        code=session;
        extra={jobs:jobs,batches:batches,job:jobs.join(', '),batch:batches.join(', '),start:now.toISOString(),dutyOfficer:kitchenText_(o.dutyOfficer,60),open:true,session:session};
        emit('START',code,null,'',batches[0]||'','',extra);
        plan.side.push({kind:'prodtime',op:'start',session:session,start:now,jobs:jobs,batches:batches,initials:initials,dutyOfficer:extra.dutyOfficer,requestId:id});
        plan.result.session=session;plan.result.productionOpen=kitchenOpenProduction_(ss).concat([{session:session,jobs:jobs,batches:batches,job:jobs.join(', '),batch:batches.join(', '),start:now,initials:initials,requestId:id}]);
        plan.result.message='Started: '+jobs.join(', ')+(batches.length?' · '+batches.join(', '):'')+'.';
      }
    } else {
      var session=kitchenCode_(o.session||o.code||o.sessionId);
      var priorStop=kitchenProdTimeRows_(ss).filter(function(r){return String(r[9])===id;})[0];
      if(priorStop){
        plan.result.session=String(priorStop[7]||session);plan.result.already=true;plan.result.minutes=Number(priorStop[2])||0;plan.result.productionOpen=kitchenOpenProduction_(ss);
        plan.result.message='This stop was already recorded.';
      } else {
        if(!session&&sessions.length===1)session=sessions[0].session;
        if(!session)throw new Error(sessions.length?'Choose which production session to stop.':'Nothing is in production.');
        var open=sessions.filter(function(s){return s.session===session;})[0];
        if(!open)throw new Error('That production session is not open.');
        var startAt=open.start instanceof Date?open.start:new Date(open.start);
        if(!(startAt instanceof Date)||!isFinite(startAt.getTime()))startAt=now;
        var minutes=Math.max(0,Math.round((now.getTime()-startAt.getTime())/60000));
        code=session;
        extra={jobs:open.jobs,batches:open.batches,job:open.job,batch:open.batch,start:startAt.toISOString(),end:now.toISOString(),minutes:minutes,dutyOfficer:kitchenText_(o.dutyOfficer,60)||open.dutyOfficer,open:false,session:session,startRequestId:open.requestId};
        emit('STOP',code,null,minutes,open.batches[0]||'','',extra);
        plan.side.push({kind:'prodtime',op:'stop',session:session,end:now,minutes:minutes,requestId:id,startRequestId:open.requestId});
        plan.result.session=session;plan.result.minutes=minutes;
        plan.result.productionOpen=sessions.filter(function(s){return s.session!==session;});
        plan.result.message='Stopped: '+open.job+(open.batch?' · '+open.batch:'')+' · '+minutes+' min.';
      }
    }
  } else if(action==='RECEIVE-COPACK') {
    var product=kitchenProduct_(ss,kitchenCode_(o.product)), size=String(o.size);
    if(['1','2','8'].indexOf(size)<0)throw new Error('Choose 1, 2 or 8 oz.');
    var boxes=Number(o.boxes), partial=Number(o.partial==null||o.partial===''?0:o.partial);
    if(!isFinite(boxes)||boxes!==Math.floor(boxes)||boxes<0||boxes>99)throw new Error('Enter the number of full 12-count boxes (0–99).');
    if(!isFinite(partial)||partial!==Math.floor(partial)||partial<0||partial>11)throw new Error('A partial box can have 0–11 bottles. 12 bottles is a full box.');
    var cartonCount=boxes+(partial>0?1:0);
    if(cartonCount<1)throw new Error('Enter at least one full box, or bottles in a partial box.');
    var variety=kitchenDateCodeVariety_(product);
    if(!variety)throw new Error('This sauce has no variety code on file.');
    var dateCode=kitchenAssignDateCode_(ss,product,entryDate,'');
    var nn=String(dateCode).slice(-2);
    var lot=CFG.defaultClient+kitchenDateCodeStem_(entryDate)+nn+'-'+variety+'-'+size+'-COPACK';
    var cartons=kitchenNextCopackCartons_(allRows,lot,cartonCount);
    var total=boxes*12+partial;
    extra={source:'Co-packer',supplier:"Co-packer",variety:variety,size:size,pack:12,boxes:boxes,partial:partial,dateCode:dateCode,cartons:cartons,total:total};
    emit(action,lot,null,total,'','Co-packer',extra);
    cartons.forEach(function(c,i){
      var n=i<boxes?12:partial;
      emit(action,c,null,n,lot,'Co-packer',Object.assign({},extra,{carton:c,cartonQty:n,partialCarton:i>=boxes}));
    });
    plan.result.print=cartons;plan.result.printQty=1;plan.result.printQtys=cartons.map(function(){return 1;});
    plan.result.codes=[lot].concat(cartons);plan.result.lot=lot;plan.result.dateCode=dateCode;plan.result.qty=total;
    plan.result.message='Saved. Received '+total+' bottle'+(total===1?'':'s')+' of '+product.name+' '+size+' oz from Co-packer in '+cartonCount+' carton'+(cartonCount===1?'':'s')+'.';
  } else if(action==='CARTON-IN-SHIPPING'||action==='CARTON-EMPTY') {
    if(!(RX.FINISHED.test(code)||RX.CARTON.test(code)))throw new Error('Scan a finished bottling label or a carton label (for example KRS0012601-SA-8 or KRS0012601-SA-8-C01). Bucket, batch and ingredient codes cannot be used here.');
    kitchenKnownCode_(ss,code,rows,false);
    if(action==='CARTON-EMPTY'&&kitchenIsCopackCode_(code))throw new Error('Co-packer cartons are not marked empty one at a time. Scan a new Co-packer carton into Carton in shipping and choose Clear out current Co-packer inventory, or Hold longer.');
    if(action==='CARTON-IN-SHIPPING'&&kitchenHeld_(rows,code))throw new Error('This lot is on hold / quarantine.');
    var copackCleared=[], copackChoice='';
    if(action==='CARTON-IN-SHIPPING'&&kitchenIsCopackCode_(code)){
      var copackVariety=kitchenCopackVariety_(code);
      var copackOpen=kitchenOpenCopackCartons_(rows,copackVariety,code);
      copackChoice=kitchenCode_(o.copackClear||'');
      if(copackOpen.length&&copackChoice!=='CLEAR'&&copackChoice!=='HOLD')throw new Error('Choose whether to clear out current Co-packer inventory or hold it longer.');
      if(copackOpen.length&&copackChoice==='CLEAR'){
        copackOpen.forEach(function(c){emit('CARTON-EMPTY',c,null,'','','',{source:'Co-packer',clearedBy:code,reason:'Cleared when a new Co-packer carton was scanned into shipping'});});
        copackCleared=copackOpen.slice();
      }
    }
    emit(action,code,null,'','','',kitchenIsCopackCode_(code)?{source:'Co-packer',copackClear:copackChoice,cleared:copackCleared}:{});
    plan.result.message=action==='CARTON-IN-SHIPPING'?'Saved. Carton / finished lot marked in shipping.':'Saved. Carton / finished lot marked empty.';
    plan.result.cleared=copackCleared;
    if(copackCleared.length)plan.result.message+=' Cleared '+copackCleared.length+' earlier Co-packer carton'+(copackCleared.length===1?'':'s')+' of '+kitchenCopackVariety_(code)+'.';
    else if(copackChoice==='HOLD'&&kitchenIsCopackCode_(code))plan.result.message+=' Earlier Co-packer cartons left open.';
  } else if(action==='PH-CHECK') {
    var phStage=kitchenPhStage_(o.stage||o.phStage), phReading=kitchenPositive_(o.reading,'pH'), phT=kitchenPhResolve_(ss,rows,o,phStage);
    var phLim=kitchenPhLimit_(ss,phT.kind==='BOTTLING'?String(phT.lot||'').split('-')[1]||'':'MASH'), phOver=Number(phReading)>phLim.limit;
    phT.codes.forEach(function(pc){
      var pv=validate_(ss,{client:CFG.defaultClient,action:'PH-CHECK',code:pc,container:'',gross:'',unit:'lb',qty:'',linked:'',reading:phReading,ref:phStage,initials:initials,notes:notes,invoice:''});
      if(pv.reject)throw new Error(pv.reject);
      emit('PH-CHECK',pc,null,'','',phStage,{stage:phStage,phKind:phT.kind,batch:phT.batch,lot:phT.lot||null,dateCode:phT.dateCode||null,group:phT.codes});
      plan.entries[plan.entries.length-1][14]=phReading;plan.entries[plan.entries.length-1][18]=pv.flags.concat(phOver?['PH OVER LIMIT (>'+phLim.limit+')']:[]).join('; ');
      if(!code)code=pc;
    });
    plan.result.stage=phStage;plan.result.targets=phT.codes;
    plan.result.message='Saved '+KPH.short[phStage]+' pH '+phReading+' for '+phT.codes.join(', ')+'.'+(phOver?' pH '+phReading+' is OVER the limit of '+phLim.limit+'.':'');
    if(phOver)plan.result.phOver={reading:phReading,limit:phLim.limit,source:phLim.source,code:code,codes:phT.codes,batch:phT.batch||'',stage:phStage,stageLabel:KPH.short[phStage]};
  } else {
    kitchenKnownCode_(ss,code,rows,action!=='DONE-LOT');
    if(!RULES[action])throw new Error('Unknown kitchen operation.');
    var f={client:CFG.defaultClient,action:action,code:code,container:'',gross:'',unit:'lb',qty:'',linked:'',reading:'',ref:ref,initials:initials,notes:notes,invoice:''};
    if(action==='SHIP'){if(kitchenHeld_(rows,code))throw new Error('This lot is on hold / quarantine. Do not ship.');f.qty=kitchenPositive_(o.qty,'Bottle count shipped',true);f.ref=kitchenField_(o,'ref','Order / shipment reference');}
    if(action==='DEVIATION'){f.notes=kitchenField_(o,'notes','Deviation details');if(Number(o.phEntry))extra.devData={phEntry:Number(o.phEntry),reading:kitchenText_(o.reading,10),limit:kitchenText_(o.limit,10)};}
    if(action==='PH-CHECK'||action==='TEMP-CHECK') {
      f.reading=kitchenPositive_(o.reading,action==='PH-CHECK'?'pH':'Temperature');
      if(action==='TEMP-CHECK')f.ref=kitchenField_(o,'stage','Cook / fill / other stage');
    }
    if(action==='TEMP-CHECK'){
      var p=kitchenProduct_(ss,kitchenCode_(o.product));
      if((RX.FINISHED.test(code)||RX.CARTON.test(code))&&code.split('-')[1]!==p.code)throw new Error('Selected product does not match the scanned lot.');
      var limit=f.ref==='COOK'?p.cook:f.ref==='FILL'?p.fill:null;
      if(limit!==null&&f.reading<limit){if(!notes)throw new Error('Below PA limit: enter the deviation in Notes.');extra.hold=true;extra.belowPA=true;}
    }
    var result=validate_(ss,f);if(result.reject)throw new Error(result.reject);
    emit(action,code,null,f.qty,'',f.ref,Object.assign({stage:f.ref,hold:!!extra.hold},extra.devData||{}));plan.entries[plan.entries.length-1][14]=f.reading;
    plan.entries[plan.entries.length-1][18]=result.flags.join('; ');
    if(extra.hold)emit('DEVIATION',code,null,'','','',{reason:notes},'HOLD');
  }
  if(action==='RECEIVE'&&extra.invoiceDeferred){plan.result.invoiceDeferred=true;plan.result.message='Saved. Invoice pending — attach it later from Last 5 scans or run invoice-email matching.';}
  if(action==='RECEIVE-PACKAGING')plan.result.message='Saved packaging.'+(extra.packingSlip?' Packing slip attached.':' No packing slip required.')+(extra.invoiceDocument?' Invoice attached.':'');
  plan.result.codes=plan.entries.map(function(e){return e[3];}).filter(function(c,i,a){return a.indexOf(c)===i;});
  plan.result.message=plan.result.message==='Saved.'?'Saved '+action+'.':plan.result.message;
  if(KMODE.test){plan.result.testMode=true;plan.result.message='TEST MODE - '+plan.result.message+' Nothing went to the real logs.';}
  return plan;
}
function kitchenKnownCode_(ss,code,rows,active){
  var t=codeType_(code);if(!t)throw new Error('Scan a KRS lot, batch, bucket or carton label.');
  if(!/LOT$/.test(t)&&String(code).substring(0,3)!==CFG.defaultClient)throw new Error('Wrong client prefix.');
  if(t==='BUCKET')kitchenBucketKnown_(ss,code,rows,active===false,true);
  else if(t==='INGLOT'||t==='PKGLOT'){if(!findInCol_(ss.getSheetByName(t==='INGLOT'?CFG.ing:CFG.pkg),1,code))throw new Error('Unknown incoming lot.');kitchenAssertNotVoided_(ss,code);}
  else {if(!kitchenIsCopackCode_(code))kitchenKnownBatch_(ss,kitchenBase_(code));if(t==='FINISHED'||t==='CARTON'){kitchenProduct_(ss,code.split('-')[1]);
    var root=String(code).replace(/-C\d+$/,'');
    if(kitchenVoidSet_(ss).codes[root]&&!rows.some(function(r){return r[3]===root&&(r[2]==='BOTTLING-DONE'||r[2]==='RECEIVE-COPACK');}))throw new Error(root+' was voided and cannot be used.');}}
  return t;
}
function kitchenData_(r){var text=String(r[17]),pos=text.lastIndexOf(' | KDATA=');if(pos<0)return {};try{return JSON.parse(text.substring(pos+9));}catch(e){return {};}}
function kitchenHeld_(rows,code){
  var states={},root=String(code).replace(/-C\d+$/,'');
  rows.forEach(function(r){if(r[3]!==code&&r[3]!==root&&r[3]!==kitchenBase_(code))return;
    if(r[2]==='RELEASE-LOT')states[r[3]]=false;else if(kitchenData_(r).hold||String(r[18]).indexOf('HOLD')>=0)states[r[3]]=true;
  });return Object.keys(states).some(function(k){return states[k];});
}
function kitchenRegisterRow_(sh){for(var r=5;r<=Math.max(5,sh.getLastRow()+1);r++)if(!sh.getRange(r,1).getValue())return r;return sh.getLastRow()+1;}
/** JPEG/PNG and PDF only, max 5 MB after client resize. Validate magic bytes, not just the supplied MIME. */
function kitchenDecodeDocument_(dataUrl){
 var m=/^data:(image\/jpeg|image\/png|application\/pdf);base64,([A-Za-z0-9+/=\r\n]+)$/.exec(String(dataUrl||''));
 if(!m)throw new Error('Choose a JPEG, PNG or PDF.');
 if(m[2].length>Math.ceil(5*1024*1024/3)*4+100)throw new Error('Attachment exceeds 5 MB.');
 var bytes=Utilities.base64Decode(m[2]);if(!bytes.length||bytes.length>5*1024*1024)throw new Error('Attachment exceeds 5 MB or is empty.');
 var b=function(i){return (bytes[i]+256)%256;},pdf=m[1]==='application/pdf',png=m[1]==='image/png';
 if(pdf?!(b(0)===37&&b(1)===80&&b(2)===68&&b(3)===70&&b(4)===45):png?!(b(0)===137&&b(1)===80&&b(2)===78&&b(3)===71):!(b(0)===255&&b(1)===216&&b(2)===255))throw new Error('The file contents do not match its type. Choose it again.');
 return {bytes:bytes,mime:m[1],ext:pdf?'pdf':png?'png':'jpg'};
}
/** Upload the durable invoice before allocating a receipt. Retry with the same request ID returns that file. */
function kitchenUploadInvoice(o){return kitchenStageDocument(Object.assign({},o,{kind:'INVOICE'}));}
function kitchenUploadPackingSlip(o){return kitchenStageDocument(Object.assign({},o,{kind:'PACKING-SLIP'}));}
function kitchenUploadLotPhoto(o){return kitchenStageDocument(Object.assign({},o,{kind:'LOT-CODE'}));}
function kitchenAttachInvoice(o){
  o=o||{};kitchenMode_(o);var id=kitchenText_(o.requestId,80);if(!/^[A-Za-z0-9-]{16,80}$/.test(id))throw new Error('Missing request ID.');
  var lot=kitchenCode_(o.code),c=photoCheckLot_(lot),initials=kitchenCode_(o.initials);
  if(!/^[A-Z0-9]{1,6}$/.test(initials))throw new Error('Set your initials first.');
  var invoice=kitchenText_(o.invoice),doc=o.invoiceDocument||{};if(!doc.fileId)throw new Error('Choose an invoice photo first.');
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var ss=photoSS_();kitchenAssertNotVoided_(ss,lot);kitchenValidateInvoiceFile_(ss,kitchenText_(doc.fileId,100),id,!!doc.reused);
    var d={fileId:kitchenText_(doc.fileId,100),url:kitchenText_(doc.url,1000),kind:'INVOICE',reused:!!doc.reused};
    // If no number was entered, keep provenance on the attachment row; do not add a guessed invoice number.
    if(invoice){photoWriteInvoice_(ss,c,invoice,'','');}
    kitchenCommitDocument_(ss,c.type,lot,d,initials,id);
    return {ok:true,message:'Invoice attached to '+lot+'.',rows:kitchenInvoiceRows(ss),code:lot,fileId:d.fileId,url:d.url};
  }finally{lock.releaseLock();}
}

/** Every retry uses the same UUID. A persisted plan fixes generated identifiers and exact payload.
 * One setValues writes the complete contiguous event group; side effects are repairable/upserted.
 */
function kitchenPost(o) {
  o=o||{};kitchenMode_(o);var id=kitchenText_(o.requestId,80);
  if(!/^[A-Za-z0-9-]{16,80}$/.test(id))throw new Error('Missing request ID. Reload the kitchen page.');
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try {
    var ss=photoSS_(), journal=ss.getSheetByName(KITCHEN.requests);
    if(!journal)throw new Error('Run kitchenSetup first.');
    // ONE read of the journal's ID + status columns answers: is this a retry, is another request unfinished, where is the first empty row.
    var jlast=journal.getLastRow(), jv=jlast<2?[]:journal.getRange(2,1,jlast-1,2).getDisplayValues(), jr=0, jopen=false, jempty=0, want=String(id).toUpperCase(), plan;
    for(var ji=0;ji<jv.length;ji++){var jid=String(jv[ji][0]);if(!jid){if(!jempty)jempty=ji+2;continue;}if(jid.toUpperCase()===want)jr=ji+2;else if(jv[ji][1]!=='DONE')jopen=true;}
    var fresh=!jr;
    if(jr){
      if(journal.getRange(jr,2).getValue()==='DONE')return JSON.parse(journal.getRange(jr,4).getValue());
      plan=JSON.parse(journal.getRange(jr,3).getValue());
    }else{
      if(jopen)throw new Error('Another kitchen request needs recovery first. Retry its original job; do not generate a new ID.');
      try{plan=kitchenPlan_(ss,o,id);}catch(validation){return {rejected:true,message:validation.message};}
      jr=jempty||jlast+1;
      journal.getRange(jr,1,1,5).setValues([[id,'PLANNED',JSON.stringify(plan),'',new Date()]]);
    }
    // A brand-new request ID cannot have log rows yet (its journal row was just written under this lock), so only a RETRY scans the log.
    var log=ss.getSheetByName(CFG.log), posted=fresh?[]:kitchenRows_(log,20).filter(function(r){return kitchenData_(r).requestId===id;});
    if(!posted.length && plan.entries.length){
      var prevKey=log.getLastRow()+'|'+KMEMO.gen, first=kitchenLogFirstEmpty_(log), vals=plan.entries.map(function(r,i){var v=r.slice();v[0]=new Date(v[0]);v[19]=first+i-1;return v.map(kitchenSafe_);});
      log.getRange(first,1,vals.length,20).setValues(vals);log.getRange(first,1,vals.length,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
      kitchenMemoAppend_(log,first,vals.length,prevKey);
      posted=vals;
    }else if(posted.length!==plan.entries.length){throw new Error('Incomplete event group. Do not resubmit as a new job; owner must reconcile request '+id);}
    kitchenEffects_(ss,plan,id);
    plan.result.entries=posted.map(function(r){return r[19];});
    journal.getRange(jr,4).setValue(JSON.stringify(plan.result));journal.getRange(jr,5).setValue(new Date());journal.getRange(jr,2).setValue('DONE');
    return plan.result;
  } finally {lock.releaseLock();}
}
function kitchenEffects_(ss,plan,id){
  plan.side.forEach(function(s){
    if(s.kind==='correct')kitchenCorrectEffects_(ss,s,id);
    if(s.kind==='batchStatus')kitchenSyncBatchStatus_(ss,s.batch);
    if(s.kind==='devSheet')kitchenDevSheetUpdate_(ss,s);
    if(s.kind==='correct'){var cb=String(s.newCode||s.oldCode||'').toUpperCase();if(RX.BUCKET.test(cb))kitchenSyncBatchStatus_(ss,kitchenBase_(cb));}
    if(s.kind==='batch'){
      var sh=ss.getSheetByName(CFG.batches),r=findInCol_(sh,1,s.code)||kitchenRegisterRow_(sh);
      sh.getRange(r,1,1,5).setValues([[s.code,CFG.defaultClient,s.type,s.product,new Date()]]);
      if(s.bucketCount)sh.getRange(r,6).setValue(Number(s.bucketCount));
    }
    if(s.kind==='receive'){
      var entry=plan.entries[0],f={action:s.action,code:s.code,client:CFG.defaultClient,ref:kitchenSafe_(s.data.supplier),qty:entry[11],container:entry[6],initials:entry[16],notes:kitchenSafe_(entry[17]),invoice:kitchenSafe_(s.data.invoice)};
      routeSideEffects_(ss,f,{grossLb:entry[7]},entry);
      var sh=ss.getSheetByName(s.action==='RECEIVE'?CFG.ing:CFG.pkg),r=findInCol_(sh,1,s.code);
      if(s.data.entryDate)sh.getRange(r,3).setValue(Utilities.parseDate(s.data.entryDate,'America/Chicago','yyyy-MM-dd'));
      sh.getRange(r,5).setValue(kitchenSafe_(s.data.item));sh.getRange(r,s.action==='RECEIVE'?6:8).setNumberFormat('@').setValue(kitchenSafe_(s.data.supplierLot));
      if(s.action==='RECEIVE-PACKAGING'){sh.getRange(r,6,1,4).setValues([[kitchenSafe_(s.data.materialType),kitchenSafe_(s.data.size),kitchenSafe_(s.data.supplierLot),kitchenSafe_(s.data.invoice)]]);}
      var type=s.action==='RECEIVE'?'ING':'PKG';
      kitchenWriteInvoiceForLot_(ss,type,s.code,{fileId:'',url:'',status:s.data.invoiceDocument?'invoice linked':s.data.invoiceDeferred?'invoice pending':'',match:''});
      sh.getRange(r,RECEIVE_COL.reference).setNumberFormat('@').setValue(kitchenSafe_(kitchenInvoiceReference_(s.data)));
      if(s.data.bestBy)sh.getRange(r,RECEIVE_COL.bestBy).setNumberFormat('@').setValue(s.data.bestBy);
      if(s.action==='RECEIVE'&&s.data.lotFromPhoto)sh.getRange(r,RECEIVE_COL.lotFromPhoto).setValue('Lot from photo, not transcribed');
      var photos=s.action==='RECEIVE'?kitchenLotPhotoList_(s.data):[];
      if(photos.length){sh.getRange(r,RECEIVE_COL.lotPhotoFileId).setNumberFormat('@').setValue(kitchenSafe_(photos.map(function(p){return p.fileId;}).join('\n')));sh.getRange(r,RECEIVE_COL.lotPhotoLink).setValue(kitchenSafe_(photos.map(function(p){return p.url;}).join('\n')));}
      if(s.action==='RECEIVE'&&s.data.invoiceDate&&!String(sh.getRange(r,30).getValue()).trim())sh.getRange(r,30).setNumberFormat('@').setValue(kitchenSafe_(s.data.invoiceDate));
      kitchenCommitDocument_(ss,type,s.code,s.data.invoiceDocument,entry[16],id);
      kitchenCommitDocument_(ss,type,s.code,s.data.packingSlip,entry[16],id);
      if(s.action==='RECEIVE')kitchenLotPhotoList_(s.data).forEach(function(p){kitchenCommitDocument_(ss,type,s.code,p,entry[16],id);});
      // If the invoice is not attached yet, email matching is deliberately best-effort after the durable receive.
      if(s.data.invoice&&!s.data.invoiceDocument&&!KMODE.test)try{kitchenInvoiceEmailProcess_(ss,s.code);}catch(emailError){}
      kitchenCompletePending_(ss,s.data,s.code);
      plan.result.rows=kitchenInvoiceRows(ss);
      plan.result.pendingReceipts=kitchenPendingList_(ss);
    }
  });
  plan.entries.filter(function(r){return r[2]==='BOTTLING-DONE';}).forEach(function(r){
    var data=kitchenData_(r),parts=String(r[3]).split('-'),lots=ss.getSheetByName(KITCHEN.lots);
    var found=kitchenRows_(lots,4).some(function(v){return String(v[0])===data.dateCode&&v[3]===r[3];});
    if(!found)lots.getRange(firstEmptyRow_(lots),1,1,4).setValues([[kitchenSafe_(data.dateCode),parts[1],parts[2],r[3]]]);
  });
  var stock=ss.getSheetByName(KITCHEN.stock),existing=kitchenRows_(stock,5).filter(function(r){return r[4]===id;});
  if(!existing.length){
    var changes=plan.entries.filter(function(r){return /^(BOTTLING-DONE|RETURN-TO-STOCK|SHIP|RECEIVE-COPACK)$/.test(r[2])&&!/-C\d+$/.test(String(r[3]));}).map(function(r){return [new Date(r[0]),String(r[3]).replace(/-C\d+$/,''),(r[2]==='SHIP'?-1:1)*Number(r[11]),r[2],id];});
    if(changes.length)stock.getRange(firstEmptyRow_(stock),1,changes.length,5).setValues(changes);
  }
  plan.entries.filter(function(r){return r[2]==='DEVIATION';}).forEach(function(r){
    var dev=ss.getSheetByName(CFG.dev);
    if(!kitchenRows_(dev,14).some(function(d){return String(d[4]).indexOf('KREQ='+id)>=0;}))routeSideEffects_(ss,{action:'DEVIATION',code:r[3],client:CFG.defaultClient,notes:r[17],initials:r[16]}, {}, [new Date(r[0])]);
  });
  plan.side.forEach(function(s){
    if(s.kind==='bottlehold'){
      var sh=kitchenBottleHoldSheet_(ss); if(!sh)return;
      var rows=kitchenRows_(sh,BOTTLE_HOLD.headers.length), hit=0, i;
      for(i=0;i<rows.length;i++) if(String(rows[i][1])===s.holdId){hit=i+2;break;}
      if(s.op==='start'||s.op==='update'){
        if(s.op==='start'&&!hit&&rows.some(function(r){return String(r[10])===s.requestId;}))return;
        var vals=[[s.held||new Date(),s.holdId,kitchenSafe_(s.batch),kitchenSafe_((s.sources||[]).join(' ')),kitchenSafe_(s.product||''),kitchenSafe_(s.size||''),kitchenSafe_(s.sku||''),kitchenSafe_(s.entryDate||''),kitchenSafe_(s.initials),kitchenSafe_(s.dutyOfficer||''),s.requestId,'','Open',kitchenSafe_(s.notes||'')]];
        if(hit){sh.getRange(hit,1,1,14).setValues(vals);sh.getRange(hit,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');}
        else {var first=firstEmptyRow_(sh);sh.getRange(first,1,1,14).setValues(vals);sh.getRange(first,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');}
        return;
      }
      if(!hit)return;
      if(s.op==='finish'){
        if(String(sh.getRange(hit,13).getValue()||'')!=='Open')return;
        sh.getRange(hit,12).setValue(s.requestId);
        sh.getRange(hit,13).setValue('Finished');
      }
      if(s.op==='discard'){
        if(String(sh.getRange(hit,13).getValue()||'')!=='Open')return;
        sh.getRange(hit,12).setValue(s.requestId);
        sh.getRange(hit,13).setValue('Discarded');
      }
      return;
    }
    if(s.kind!=='prodtime')return;
    var sh=kitchenProdTimeSheet_(ss); if(!sh)return;
    var rows=kitchenRows_(sh,PRODTIME.headers.length);
    if(s.op==='start'){
      if(rows.some(function(r){return String(r[8])===s.requestId||String(r[7])===s.session;}))return;
      var first=firstEmptyRow_(sh);
      sh.getRange(first,1,1,11).setValues([[s.start,'','',s.jobs.join(', '),s.batches.join(', '),kitchenSafe_(s.initials),kitchenSafe_(s.dutyOfficer||''),s.session,s.requestId,'','Open']]);
      sh.getRange(first,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    }
    if(s.op==='stop'){
      var hit=0,i;
      for(i=0;i<rows.length;i++) if(String(rows[i][7])===s.session&&String(rows[i][10])==='Open'){hit=i+2;break;}
      if(!hit)return;
      if(String(sh.getRange(hit,10).getValue()||'')===s.requestId)return;
      sh.getRange(hit,2).setValue(s.end).setNumberFormat('yyyy-mm-dd hh:mm:ss');
      sh.getRange(hit,3).setValue(s.minutes);
      sh.getRange(hit,10).setValue(s.requestId);
      sh.getRange(hit,11).setValue('Closed');
    }
  });
}

/** Owner recovery if an iPad loses its saved pending UUID. Run only from the editor. */
function kitchenRecoverPending() {
  var ss=photoSS_(), ids=kitchenRows_(ss.getSheetByName(KITCHEN.requests),5).filter(function(r){return r[1]!=='DONE';}).map(function(r){return String(r[0]);});
  return ids.map(function(id){return kitchenPost({requestId:id});});
}

/* ================= VOID A SCAN (never a delete) =================
 * 1) kitchenVoidPreview: read-only. Shows the whole save group that would be voided, later scans that used its codes, and refusals.
 * 2) kitchenVoidScan: appends the audit rows to "Scan Void Log" FIRST (whole original row kept), then marks the Scan Log rows VOIDED
 *    (Action becomes "VOIDED <action>", Flag + cell note carry who/when/why), then repairs the side tabs. Retrying the same void ID
 *    re-applies whatever is missing and never adds a second audit row.
 */
function kitchenVoidPlan_(ss,entry) {
  var all=kitchenRows_(ss.getSheetByName(CFG.log),20), set=kitchenVoidSet_(ss);
  var t=all.filter(function(r){return Number(r[19])===entry;})[0];
  if(!t)throw new Error('Scan #'+entry+' was not found.');
  if(kitchenIsVoided_(set,t))throw new Error('Scan #'+entry+' is already voided.');
  var action=String(t[2]), reqId=kitchenData_(t).requestId||'', blocked='';
  if(KVOID.blocked.indexOf(action)>=0)blocked=action+' records protect product (holds, releases, deviations and corrections). They cannot be voided here. Ask the owner to reverse it with a signed note.';
  var group=reqId?all.filter(function(r){return kitchenData_(r).requestId===reqId&&!kitchenIsVoided_(set,r);}):[t];
  var codes=[];
  group.forEach(function(r){if(KVOID.creates.hasOwnProperty(String(r[2]))&&codes.indexOf(String(r[3]))<0)codes.push(String(r[3]));});
  var ids={};group.forEach(function(r){ids[Number(r[19])]=true;});
  var first=Math.min.apply(null,group.map(function(r){return Number(r[19]);}));
  var deps=[];
  if(codes.length)all.forEach(function(r){
    var n=Number(r[19]);
    if(!n||n<=first||ids[n]||kitchenIsVoided_(set,r)||String(r[2])==='PRINT-LABEL')return;
    var c3=String(r[3]),c15=String(r[15]),text=String(r[17]),hit=codes.some(function(c){return c3===c||c3.indexOf(c+'-C')===0||c15===c||text.indexOf('"'+c+'"')>=0;});
    if(hit)deps.push(r);
  });
  var show=function(r){return {id:String(r[19]),time:kitchenHistoryTime_(r[0]),action:String(r[2]),code:String(r[3]),notes:kitchenHistoryNotes_(r[17])};};
  return {entry:entry,reqId:reqId,blocked:blocked,rows:group,codes:codes,dependents:deps,
    out:{ok:true,entry:entry,blocked:blocked,entries:group.map(show),codes:codes,dependentCount:deps.length,dependents:deps.slice(0,20).map(show),printed:codes.slice(),
      touches:{receive:group.some(function(r){return /^RECEIVE/.test(String(r[2]));}),stock:group.some(function(r){return /^(BOTTLING-DONE|RETURN-TO-STOCK|SHIP|RECEIVE-COPACK)$/.test(String(r[2]));})}}};
}
function kitchenVoidPreview(o) {
  o=o||{};kitchenMode_(o);
  var entry=kitchenPositive_(o.entry,'Scan number',true);
  return kitchenVoidPlan_(photoSS_(),entry).out;
}
function kitchenVoidLogRow_(sh,entry) {
  var row=entry+1;
  if(row>=2&&row<=sh.getLastRow()&&Number(sh.getRange(row,20).getValue())===entry)return row;
  var last=sh.getLastRow();if(last<2)return 0;
  var vals=sh.getRange(2,20,last-1,1).getValues();
  for(var i=0;i<vals.length;i++)if(Number(vals[i][0])===entry)return i+2;
  return 0;
}
/** Idempotent: safe to run again for the same audit rows. */
function kitchenVoidApply_(ss,auditRows,stamp) {
  var log=ss.getSheetByName(CFG.log), tz='America/Chicago', touchedBatches={};
  auditRows.forEach(function(a){
    var entry=Number(a[2]), action=String(a[4]), code=String(a[5]), reqId=String(a[3]), vid=String(a[1]), by=String(a[8]), reason=String(a[7]), duty=String(a[9]);
    var row=kitchenVoidLogRow_(log,entry);
    if(row){
      var cur=String(log.getRange(row,3).getValue());
      if(cur.indexOf('VOIDED ')!==0){
        var flag=log.getRange(row,19), oldFlag=String(flag.getValue()||'');
        KMEMO.gen++;
        log.getRange(row,3).setValue('VOIDED '+action).setNote('VOIDED '+stamp+' by '+by+' (duty officer '+duty+'). Reason: '+reason+'. Was: '+action+'. Void ID '+vid+'. Full original row kept on '+KVOID.sheet+'.');
        flag.setValue(kitchenSafe_('VOIDED '+stamp+' '+by+': '+reason.slice(0,80)+(oldFlag?' | was flag: '+oldFlag:'')));
      }
    }
    var orig={};try{orig=JSON.parse(String(a[6]));}catch(e){}
    if(action==='RECEIVE'||action==='RECEIVE-PACKAGING'){
      var type=action==='RECEIVE'?'ING':'PKG', h=photoLotRow_(ss,type,code);
      if(h.row){kitchenEnsureInvoiceColumns_(ss);var cell=h.sh.getRange(h.row,RECEIVE_COL.voided);if(!String(cell.getValue()).trim())cell.setValue(kitchenSafe_('VOIDED '+stamp+' '+by+': '+reason.slice(0,120)));}
    }
    if(/^(BOTTLING-DONE|RETURN-TO-STOCK|SHIP|RECEIVE-COPACK)$/.test(action)){
      var stock=ss.getSheetByName(KITCHEN.stock), key='VOID-'+vid+'-'+entry;
      if(stock&&!kitchenRows_(stock,5).some(function(r){return String(r[4])===key;})){
        var qty=Number(orig[11]);
        if(isFinite(qty)&&qty)stock.getRange(firstEmptyRow_(stock),1,1,5).setValues([[new Date(),code.replace(/-C\d+$/,''),(action==='SHIP'?1:-1)*qty,'VOID '+action,key]]);
      }
    }
    if(action==='BOTTLING-DONE'){
      var lots=ss.getSheetByName(KITCHEN.lots), fake=[];fake[17]=orig[17]||'';var dc=String(kitchenData_(fake).dateCode||'');
      if(lots){
        if(!String(lots.getRange(1,5).getValue()).trim())lots.getRange(1,5).setValue('Voided');
        kitchenRows_(lots,4).forEach(function(r,i){if(String(r[3])===code&&String(r[0])===dc)lots.getRange(i+2,5).setValue('VOIDED');});
      }
    }
    if(action==='BUCKET-FINISHED'||action==='BATCH-COMPLETE'){var tb=RX.BUCKET.test(code)?kitchenBase_(code):code;if(RX.BATCH.test(tb))touchedBatches[tb]=1;}
    if(action==='DEVIATION'&&reqId){
      var dev=ss.getSheetByName(CFG.dev);
      if(dev)kitchenRows_(dev,14).forEach(function(d,i){if(String(d[4]).indexOf('KREQ='+reqId)>=0&&String(d[4]).indexOf('VOIDED')<0)dev.getRange(i+2,5).setValue(kitchenSafe_(String(d[4])+' | VOIDED '+stamp+' '+by));});
    }
  });
  Object.keys(touchedBatches).forEach(function(b){kitchenSyncBatchStatus_(ss,b);});
}
function kitchenVoidScan(o) {
  o=o||{};kitchenMode_(o);
  var vid=kitchenText_(o.voidId,80);if(!/^[A-Za-z0-9-]{16,80}$/.test(vid))throw new Error('Missing void ID. Reopen the scan and try again.');
  var entry=kitchenPositive_(o.entry,'Scan number',true);
  var reason=kitchenText_(o.reason,300);if(reason.length<3)throw new Error('Say why this scan is being voided.');
  var initials=kitchenCode_(o.initials);if(!/^[A-Z0-9]{1,6}$/.test(initials))throw new Error('Set the Duty Officer initials first (1-6 letters or numbers).');
  var duty=kitchenText_(o.dutyOfficer,80);if(!duty)throw new Error('Set the Duty Officer first.');
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var ss=photoSS_(), audit=kitchenTable_(ss,KVOID.sheet,KVOID.headers), tz='America/Chicago';
    var prior=kitchenVoidRows_(ss).filter(function(r){return String(r[1])===vid;}), stamp=Utilities.formatDate(new Date(),tz,'MM/dd HH:mm');
    if(prior.length){
      kitchenVoidApply_(ss,prior,Utilities.formatDate(prior[0][0] instanceof Date?prior[0][0]:new Date(),tz,'MM/dd HH:mm'));
      return {ok:true,already:true,voided:prior.map(function(r){return String(r[2]);}),voidId:vid,codes:[],message:'Already voided. Nothing was added.'};
    }
    var plan=kitchenVoidPlan_(ss,entry);
    if(plan.blocked)throw new Error(plan.blocked);
    if(plan.dependents.length&&o.ackDependents!==true)throw new Error(plan.dependents.length+' later scan(s) used this. Confirm that you reviewed them before voiding.');
    var depText=plan.dependents.map(function(r){return '#'+r[19];}).slice(0,30).join(', ');
    var now=new Date();
    var rowsOut=plan.rows.map(function(r){
      return [now,vid,Number(r[19]),plan.reqId,String(r[2]),String(r[3]),JSON.stringify(r.map(function(c){return c instanceof Date?c.toISOString():c;})),reason,initials,duty,depText,'VOID'];
    }).map(function(v){return v.map(kitchenSafe_);});
    var at=firstEmptyRow_(audit);
    audit.getRange(at,1,rowsOut.length,KVOID.headers.length).setValues(rowsOut);
    audit.getRange(at,1,rowsOut.length,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    kitchenVoidApply_(ss,rowsOut.map(function(v){return v.map(function(c){return c;});}),stamp);
    return {ok:true,voided:plan.rows.map(function(r){return String(r[19]);}),voidId:vid,codes:plan.codes,dependentCount:plan.dependents.length,
      message:(KMODE.test?'TEST MODE - ':'')+'Voided '+plan.rows.length+' scan row'+(plan.rows.length===1?'':'s')+'. They stay in the Scan Log marked VOIDED with your reason, initials and the time.'};
  } finally {lock.releaseLock();}
}

/* ================= CLEAR TEST DATA (test only) =================
 * Deletes only the tabs named in KTEST (each must start with "TEST ") and trashes only the Drive folder whose ID was saved under the
 * TEST property after checking its exact name. Real tabs, real folder and every shared source are never touched.
 */
function kitchenClearTestData(o) {
  o=o||{};
  if(o.testMode!==true)throw new Error('Clearing test data only works while Test mode is ON.');
  kitchenMode_(o);
  if(String(o.confirm||'').trim().toUpperCase()!=='CLEAR TEST')throw new Error('Type CLEAR TEST to confirm.');
  var initials=kitchenCode_(o.initials);if(!/^[A-Z0-9]{1,6}$/.test(initials))throw new Error('Set the Duty Officer initials first.');
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var ss=photoSS_(), removed=[], realNames={};
    Object.keys(KREAL).forEach(function(k){realNames[KREAL[k]]=true;});
    Object.keys(KTEST).forEach(function(k){
      var name=KTEST[k];if(k==='client')return;
      if(name.indexOf('TEST ')!==0||realNames[name])throw new Error('Refusing to clear a tab that is not a TEST tab: '+name);
      var sh=ss.getSheetByName(name);if(sh){ss.deleteSheet(sh);removed.push(name);}
    });
    var props=PropertiesService.getDocumentProperties(), id=props.getProperty(KTEST_ROOT.prop), realId=props.getProperty('KRS_PHOTO_ROOT_ID'), folder=0;
    if(id&&id!==realId){
      try{var f=DriveApp.getFolderById(id);if(f.getName()===KTEST_ROOT.folder){f.setTrashed(true);folder=1;}}catch(e){}
      props.deleteProperty(KTEST_ROOT.prop);
    }
    return {ok:true,tabs:removed,folderTrashed:folder,message:'Test data cleared ('+removed.length+' test tab'+(removed.length===1?'':'s')+(folder?' and the TEST photo folder':'')+'). Real logs were not touched.'};
  } finally {lock.releaseLock();}
}

var BATCH_EDIT = {headers:['Edited (Central)','Batch','Field','Old value','New value','Reason','Edited by (initials)','Duty officer','Request ID','Payload JSON']};
function kitchenBatchEditSheet_(ss){
  var name=CFG.batchEdit||(KMODE.test?KTEST.batchEdit:KREAL.batchEdit);
  return kitchenTable_(ss,name,BATCH_EDIT.headers);
}
/** Official bucket count: Batch Register column 6 when set, otherwise the number of CREATE-BUCKET rows (not splits). Existing bucket codes and ingredient links are never deleted. */
function kitchenBatchCountInfo_(ss,batch){
  var log=ss.getSheetByName(CFG.log), rows=kitchenLogRows_(ss);
  var codes=[],capacity='',seen={};
  rows.forEach(function(r){
    if(String(r[2])!=='CREATE-BUCKET')return;
    if(kitchenBase_(r[3])!==batch)return;
    if(kitchenData_(r).split===true)return;
    if(seen[r[3]])return;seen[r[3]]=1;codes.push(String(r[3]));
    if(!capacity)capacity=kitchenData_(r).capacity||'';
  });
  codes.sort(function(a,b){return kitchenBucketNum_(a)-kitchenBucketNum_(b);});
  var br=ss.getSheetByName(CFG.batches), hit=findInCol_(br,1,batch);
  var stored=hit?Number(br.getRange(hit,6).getValue()||0):0;
  var lastEdit=hit?String(br.getRange(hit,7).getDisplayValue()||''):'';
  return {count:stored>0?stored:codes.length, stored:stored, codes:codes, capacity:capacity||'7 gal', row:hit, lastEdit:lastEdit};
}
/** READ-ONLY. Current official bucket count, existing bucket codes, and prior edits. Accepts a batch code or a bucket code. */
function kitchenBatchForEdit(o){
  o=o||{};kitchenMode_(o);var ss=photoSS_();
  var raw=kitchenCode_(o.batch||o.code);if(!raw)throw new Error('Choose a batch.');
  var batch=RX.BUCKET.test(raw)?kitchenBase_(raw):raw;
  kitchenKnownBatch_(ss,batch);
  var info=kitchenBatchCountInfo_(ss,batch);
  var sh=ss.getSheetByName(CFG.batchEdit||(KMODE.test?KTEST.batchEdit:KREAL.batchEdit));
  var hist=[];
  if(sh)hist=kitchenRows_(sh,BATCH_EDIT.headers.length).filter(function(r){return String(r[1])===batch;}).slice(-12).reverse().map(function(r){return {time:r[0] instanceof Date?Utilities.formatDate(r[0],'America/Chicago','yyyy-MM-dd HH:mm'):String(r[0]),field:String(r[2]),oldValue:String(r[3]),newValue:String(r[4]),reason:String(r[5]),by:String(r[6]),officer:String(r[7])};});
  return {batch:batch,count:info.count,buckets:info.codes,capacity:info.capacity,lastEdit:info.lastEdit,history:hist};
}
/** Change the official bucket count on an existing batch, up or down. Writes the audit row first. Increasing adds new CREATE-BUCKET rows for missing codes. Decreasing does not void labels or break ingredient links. Test mode writes only TEST tabs. */
/** Save speed: the answer carries the refreshed Batch setup (read after the lock is released, log still in this call's memo),
 *  so the iPad does not make a second round trip to redraw the screen. Older clients ignore the extra field. */
function kitchenEditBucketCount(o){
  var r=kitchenEditBucketCountCore_(o);
  if(r&&r.ok&&!r.already){try{r.setup=kitchenBatchSetup({batch:r.batch,testMode:!!(o&&o.testMode===true)});}catch(e){}}
  return r;
}
function kitchenEditBucketCountCore_(o){
  o=o||{};kitchenMode_(o);
  var id=kitchenText_(o.requestId,80);if(!/^[A-Za-z0-9-]{16,80}$/.test(id))throw new Error('Missing request ID. Reload the kitchen page.');
  var initials=kitchenCode_(o.initials);if(!/^[A-Z0-9]{1,6}$/.test(initials))throw new Error('Set your initials first (1–6 letters/numbers).');
  var officer=kitchenText_(o.dutyOfficer,60);
  var reason=kitchenText_(o.reason,300);
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var ss=photoSS_();
    var raw=kitchenCode_(o.batch||o.code);if(!raw)throw new Error('Choose a batch.');
    var batch=RX.BUCKET.test(raw)?kitchenBase_(raw):raw;
    kitchenKnownBatch_(ss,batch);
    var nb=kitchenPositive_(o.bucketCount,'Number of buckets',true);
    if(nb>99)throw new Error('A batch can have at most 99 buckets.');
    var audit=kitchenBatchEditSheet_(ss);
    var prior=kitchenRows_(audit,BATCH_EDIT.headers.length).filter(function(r){return String(r[8])===id;});
    if(prior.length){
      var priorPayload=JSON.parse(String(prior[0][9]||'')||'{}');
      kitchenEditBucketCountApply_(ss,batch,priorPayload,id,initials,String(prior[0][5]||''),prior[0][0] instanceof Date?prior[0][0]:new Date());
      var after=kitchenBatchCountInfo_(ss,batch);
      return {ok:true,already:true,batch:batch,count:after.count,oldCount:Number(priorPayload.oldCount),added:priorPayload.added||[],message:'This edit was already recorded.'};
    }
    var info=kitchenBatchCountInfo_(ss,batch);
    if(nb===info.count)throw new Error('The bucket count is already '+nb+'.');
    var added=[];
    if(nb>info.codes.length){
      var need=nb-info.codes.length;if(need>20)throw new Error('Add at most 20 buckets at a time.');
      var reserved={},allRows=kitchenLogRows_(ss);
      for(var i=0;i<need;i++)added.push(kitchenNextBucket_(ss,batch,allRows,reserved));
    }
    var payload={oldCount:info.count,newCount:nb,added:added,capacity:info.capacity};
    var now=new Date();
    var row=[now,batch,'Bucket count',String(info.count),String(nb),reason,initials,officer,id,JSON.stringify(payload)];
    var first=firstEmptyRow_(audit);
    audit.getRange(first,1,1,row.length).setValues([row.map(function(x,i){return i===0||i===9?x:kitchenSafe_(x);})]);
    audit.getRange(first,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    kitchenEditBucketCountApply_(ss,batch,payload,id,initials,reason,now);
    function nBuckets(n){return n+' bucket'+(n===1?'':'s');}
    var msg=nb>info.count?('Saved. Batch '+batch+' is now '+nBuckets(nb)+'. Added '+(added.join(', ')||'none')+'. Print labels for the new buckets if you need them.'):('Saved. Batch '+batch+' is now '+nBuckets(nb)+' (was '+info.count+'). Existing bucket labels were not voided, and ingredient links were not changed.');
    return {ok:true,batch:batch,count:nb,oldCount:info.count,added:added,message:msg};
  }finally{lock.releaseLock();}
}
function kitchenEditBucketCountApply_(ss,batch,payload,id,initials,reason,when){
  var info=kitchenBatchCountInfo_(ss,batch);
  var br=ss.getSheetByName(CFG.batches), hit=info.row||findInCol_(br,1,batch);
  if(!hit)throw new Error('Choose a registered batch.');
  var nb=Number(payload.newCount);
  br.getRange(hit,6).setValue(nb);
  var stamp=Utilities.formatDate(when||new Date(),'America/Chicago','yyyy-MM-dd HH:mm');
  br.getRange(hit,7).setValue(kitchenSafe_((initials||'')+' '+stamp+' · '+info.count+' → '+nb+(reason?' · '+reason.substring(0,80):'')));
  var log=ss.getSheetByName(CFG.log), all=kitchenRows_(log,20);
  var have={};all.forEach(function(r){if(r[3])have[String(r[3])]=1;});
  (payload.added||[]).forEach(function(code){
    if(have[code])return;
    var prevKey=log.getLastRow()+'|'+KMEMO.gen, first=kitchenLogFirstEmpty_(log);
    var dataNotes='KREQ='+id+' | KDATA='+JSON.stringify({capacity:payload.capacity||'7 gal',newEmpty:true,bucketCount:nb,requestId:id,edit:true});
    var row=[new Date(),CFG.defaultClient,'CREATE-BUCKET',code,codeType_(code)||'BUCKET','','','','','','lb','', '',batch,'','',initials,dataNotes,'',first-1];
    log.getRange(first,1,1,20).setValues([row.map(kitchenSafe_)]);
    log.getRange(first,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    kitchenMemoAppend_(log,first,1,prevKey);
    have[code]=1;
  });
  var already=all.some(function(r){return kitchenData_(r).requestId===id&&String(r[2])==='EDIT-BUCKET-COUNT';});
  if(!already){
    var prevKey=log.getLastRow()+'|'+KMEMO.gen, first=kitchenLogFirstEmpty_(log);
    var notes='KREQ='+id+' | KDATA='+JSON.stringify({oldCount:payload.oldCount,newCount:payload.newCount,added:payload.added||[],reason:reason||'',requestId:id});
    var row=[new Date(),CFG.defaultClient,'EDIT-BUCKET-COUNT',batch,'BATCH','','','','','','','','',batch,'','',initials,notes,'',first-1];
    log.getRange(first,1,1,20).setValues([row.map(kitchenSafe_)]);
    log.getRange(first,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    kitchenMemoAppend_(log,first,1,prevKey);
  }
  kitchenSyncBatchStatus_(ss,batch);
}

/** READ-ONLY. Everything the Batch setup screen (tap a batch on KRS Mash) needs in ONE call: official count, bucket codes and states,
 *  container size, made date / by, ingredient lots already logged (no recipe data), and the bucket-count edit history. Writes nothing. */
function kitchenBatchSetup(o){
  o=o||{};var e=kitchenBatchForEdit(o),ss=photoSS_(),batch=e.batch;
  var out={batch:batch,testMode:!!KMODE.test,count:e.count,codes:e.buckets,capacity:e.capacity,lastEdit:e.lastEdit,history:e.history,
    made:'',madeBy:'',productName:'',buckets:[],open:0,finished:0,status:'Open',logged:[],totalLbs:0};
  try{
    var vset=kitchenVoidSet_(ss),rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
    var st=kitchenBucketStates_(ss,batch,rows);
    out.buckets=st.buckets.map(function(b){return {code:b.code,state:b.state,held:!!b.held,bottled:!!b.bottled};});
    out.open=st.open;out.finished=st.finished;out.status=st.status;
  }catch(x){}
  try{
    var sh=kitchenBatchSheet_(ss,batch);
    out.made=sh.made||'';out.madeBy=sh.madeBy||'';out.productName=sh.productName||'';out.totalLbs=sh.totalLbs||0;
    out.logged=(sh.ingredients||[]).map(function(i){return {lot:i.lot,item:i.item,lbs:i.lbs};});
  }catch(x){}
  return out;
}

/* ================= pH stage + link (Initial / 15 Day / Blend / Batch) =================
 * New PH-CHECK rows keep the stage in KDATA.stage (and the Scan Log "Ref" column) and the link target in KDATA (phKind, batch, lot, dateCode).
 * Old rows have neither: they are "unstaged" and are never guessed into a stage. */
var KPH = {stages:['INITIAL','15DAY','BLEND','BATCH'], labels:{INITIAL:'Initial','15DAY':'15 Day',BLEND:'Blend (pre-blend)',BATCH:'Batch'}, short:{INITIAL:'Initial','15DAY':'15 Day',BLEND:'Pre-Blend',BATCH:'Batch'}};
function kitchenPhStage_(x) {
  var s=String(x||'').toUpperCase().replace(/[\s_-]+/g,'');
  if(s==='15'||s==='15DAYS')s='15DAY';
  if(s==='PREBLEND')s='BLEND';
  if(KPH.stages.indexOf(s)<0)throw new Error('Choose which pH test this is: Initial, 15 Day, Blend or Batch.');
  return s;
}
function kitchenPhStageOf_(r) {
  var d=kitchenData_(r), s=String(d.stage||'').toUpperCase();
  return KPH.stages.indexOf(s)>=0?s:'';
}
function kitchenPhResolve_(ss,rows,o,stage) {
  var kind=kitchenCode_(o.phKind||o.kind)||(stage==='BATCH'?'BOTTLING':'MASH');
  if(kind!=='MASH'&&kind!=='BOTTLING')throw new Error('Choose whether this pH is for a mash bucket or a bottling batch.');
  var scanned=kitchenCode_(o.code), out={kind:kind,batch:'',codes:[],lot:'',dateCode:''};
  if(kind==='MASH') {
    var list=Array.isArray(o.buckets)?o.buckets:String(o.buckets||o.bucket||'').split(/[\s,]+/);
    list=list.map(kitchenCode_).filter(Boolean);
    if(!list.length&&RX.BUCKET.test(scanned))list=[scanned];
    var batch=kitchenCode_(o.phBatch)||(RX.BATCH.test(scanned)?scanned:'')||(list[0]?kitchenBase_(list[0]):'');
    if(!batch)throw new Error('Pick or scan the mash batch (and bucket) this pH is for.');
    kitchenKnownBatch_(ss,batch);
    if(list.length>20)throw new Error('Choose at most 20 buckets.');
    if(list.some(function(c,i){return list.indexOf(c)!==i;}))throw new Error('A bucket was selected twice.');
    list.forEach(function(c){
      if(!RX.BUCKET.test(c))throw new Error('Choose a bucket barcode (for example KRS0012601-B1).');
      if(kitchenBase_(c)!==batch)throw new Error(c+' belongs to batch '+kitchenBase_(c)+', not '+batch+'.');
      kitchenBucketKnown_(ss,c,rows,true,true);
    });
    out.batch=batch;out.codes=list.length?list:[batch];
  } else {
    var lot=kitchenCode_(o.phLot||o.lot)||scanned;
    lot=lot.replace(/-C\d+$/,'');
    if(!RX.FINISHED.test(lot))throw new Error('Pick or scan a bottling batch (a finished-lot label such as KRS0012601-SA-8).');
    var runs=rows.filter(function(r){return String(r[2])==='BOTTLING-DONE'&&String(r[3])===lot;});
    if(!runs.length)throw new Error('That bottling batch was not logged with Log bottling yet.');
    var dc=kitchenText_(o.dateCode,40);
    if(dc&&!runs.some(function(r){return kitchenData_(r).dateCode===dc;}))throw new Error('No bottling run of '+lot+' has date code '+dc+'.');
    if(!dc)dc=String(kitchenData_(runs[runs.length-1]).dateCode||'');
    out.batch=kitchenBase_(lot);out.lot=lot;out.dateCode=dc;out.codes=[lot];
  }
  return out;
}
function kitchenPhTargets(o) { o=o||{};kitchenMode_(o);return kitchenPhTargets_(photoSS_()); }
/** READ-ONLY pick lists for the pH screen: recent mash batches with their buckets, recent bottling batches (lot + date code). */
function kitchenPhTargets_(ss) {
  var vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var bsh=ss.getSheetByName(CFG.batches), regs=[];
  if(bsh&&bsh.getLastRow()>=5)bsh.getRange(5,1,bsh.getLastRow()-4,4).getDisplayValues().forEach(function(r){if(RX.BATCH.test(String(r[0]))&&(String(r[3]).toUpperCase()==='MASH'||String(r[2]).toLowerCase()==='mash'))regs.push(String(r[0]));});
  var byB={};
  rows.forEach(function(r){
    var a=String(r[2]),c=String(r[3]||'').toUpperCase();
    if((a==='CREATE-BUCKET'||a==='COMBINE-BUCKET')&&RX.BUCKET.test(c)){var b=kitchenBase_(c);(byB[b]=byB[b]||{})[c]=1;if(regs.indexOf(b)<0)regs.push(b);}
  });
  var mash=regs.slice(-12).reverse().map(function(b){
    var codes=Object.keys(byB[b]||{}).sort(function(x,y){return kitchenBucketNum_(x)-kitchenBucketNum_(y);});
    if(!codes.length){var info=kitchenBatchCountInfo_(ss,b);for(var i=1;i<=Math.min(info.count,20);i++)codes.push(kitchenBucketCode_(b,i,false));}
    return {batch:b,buckets:codes};
  });
  var seen={}, bottling=[];
  for(var i=rows.length-1;i>=0&&bottling.length<30;i--) {
    var r=rows[i];
    if(String(r[2])!=='BOTTLING-DONE')continue;
    var d=kitchenData_(r), lot=String(r[3]), key=lot+'|'+String(d.dateCode||'');
    if(seen[key])continue;seen[key]=1;
    var parts=lot.split('-');
    bottling.push({lot:lot,dateCode:String(d.dateCode||''),date:String(d.entryDate||''),batch:kitchenBase_(lot),product:parts[1]||'',size:parts[2]||'',qty:Number(r[11])||0,sources:(Array.isArray(d.sources)?d.sources:[]).map(String)});
  }
  return {mash:mash,bottling:bottling};
}
function kitchenPhRecord_(r) {
  var d=kitchenData_(r), st=kitchenPhStageOf_(r), code=String(r[3]||'');
  return {entry:Number(r[19]),stage:st,stageLabel:st?KPH.short[st]:'Unstaged',reading:String(r[14]===''||r[14]==null?'':r[14]),date:String(d.entryDate||'')||kitchenCorrYmd_(r[0]),by:String(r[16]||'').slice(0,6),code:code,kind:String(d.phKind||(RX.FINISHED.test(code)?'BOTTLING':'MASH')),dateCode:String(d.dateCode||''),lot:String(d.lot||'')};
}
/** READ-ONLY. pH readings linked to a code from BOTH sides: a mash batch/bucket sees its own readings plus the Batch pH of the bottling runs
 *  made from it; a bottling lot (or carton) sees its Batch pH plus the readings of its source mash buckets (through BOTTLING-DONE sources). */
function kitchenPhLinks(o) {
  o=o||{};kitchenMode_(o);var ss=photoSS_();
  var code=kitchenCode_(o.code).replace(/-C\d+$/,''), type=codeType_(code);
  var vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var ph=rows.filter(function(r){return String(r[2])==='PH-CHECK';}).map(function(r){return kitchenPhRecord_(r);});
  var runs=rows.filter(function(r){return String(r[2])==='BOTTLING-DONE';}).map(function(r){var d=kitchenData_(r);return {lot:String(r[3]),dateCode:String(d.dateCode||''),date:String(d.entryDate||'')||kitchenCorrYmd_(r[0]),qty:Number(r[11])||0,sources:(Array.isArray(d.sources)?d.sources:[]).map(String)};});
  var out={code:code,type:type,readings:[],bottled:[],sources:[]};
  function batchPhFor(run){return ph.filter(function(p){return p.stage==='BATCH'&&p.code===run.lot&&(!p.dateCode||!run.dateCode||p.dateCode===run.dateCode);});}
  if(type==='BUCKET'||type==='BATCH') {
    out.readings=ph.filter(function(p){return type==='BUCKET'?p.code===code:(p.code===code||kitchenBase_(p.code)===code&&RX.BUCKET.test(p.code));});
    runs.filter(function(run){return run.sources.some(function(s){return type==='BUCKET'?s===code:kitchenBase_(s)===code;})||(type==='BATCH'&&kitchenBase_(run.lot)===code);}).forEach(function(run){
      out.bottled.push({lot:run.lot,dateCode:run.dateCode,date:run.date,qty:run.qty,batchPh:batchPhFor(run)});});
  } else if(type==='FINISHED') {
    out.readings=ph.filter(function(p){return p.code===code;});
    var seenS={};
    runs.filter(function(run){return run.lot===code;}).forEach(function(run){
      out.bottled.push({lot:run.lot,dateCode:run.dateCode,date:run.date,qty:run.qty,batchPh:batchPhFor(run)});
      run.sources.forEach(function(s){if(seenS[s])return;seenS[s]=1;out.sources.push({bucket:s,readings:ph.filter(function(p){return p.code===s&&p.stage;})});});
    });
  }
  return out;
}

/* ================= BOTTLING pH WARNING (never blocks bottling) =================
 * Before / after Log bottling the app asks: does the mash batch (or each source bucket) have a pH reading on file, and is the latest one
 * at or under the limit? The limit is the strictest number found in Products & Limits column F (this product, or MASH), else 4.6 (FDA acidified-food ceiling).
 * READ-ONLY. The pH itself is entered as a normal PH-CHECK row (stage + target), and edited only through Correct a scan. */
var KPH_CEILING = 4.6;
function kitchenPhLimit_(ss,productCode) {
  var best=null, src='';
  try{
    var sh=ss.getSheetByName(CFG.products);
    if(sh&&sh.getLastRow()>=5)sh.getRange(5,1,sh.getLastRow()-4,6).getValues().forEach(function(r){
      var c=String(r[0]);if(c!=='MASH'&&c!==productCode)return;
      var m=/(\d+(?:\.\d+)?)/.exec(String(r[5]||''));if(!m)return;var v=Number(m[1]);
      if(v>=2.5&&v<=KPH_CEILING&&(best===null||v<best)){best=v;src='Products & Limits ('+c+')';}
    });
  }catch(e){}
  return best===null?{limit:KPH_CEILING,source:'FDA acidified-food ceiling'}:{limit:best,source:src};
}
function kitchenBottlingPhState_(ss,rows,batch,sources,productCode) {
  var lim=kitchenPhLimit_(ss,productCode), limit=lim.limit;
  var ph=rows.filter(function(r){var c=String(r[3]||'');return String(r[2])==='PH-CHECK'&&(c===batch||(RX.BUCKET.test(c)&&kitchenBase_(c)===batch));}).map(kitchenPhRecord_);
  ph.sort(function(a,b){return a.entry-b.entry;});
  var targets=(sources||[]).filter(function(c){return RX.BUCKET.test(c)&&kitchenBase_(c)===batch;});
  if(!targets.length)targets=[batch];
  var items=[], entries=[], worst='ok';
  targets.forEach(function(t){
    var rel=ph.filter(function(p){return p.code===t||p.code===batch;});
    var st='ok';
    if(!rel.length)st='missing';else if(Number(rel[rel.length-1].reading)>limit)st='failed';
    if(st==='failed'||(st==='missing'&&worst!=='failed'))worst=st;
    rel.forEach(function(p){if(entries.indexOf(p.entry)<0)entries.push(p.entry);});
    items.push({target:t,label:t===batch?'Whole batch':'Bucket '+kitchenBucketNum_(t),status:st,
      readings:rel.map(function(p){return {entry:p.entry,stage:p.stage,stageLabel:p.stageLabel,reading:p.reading,date:p.date,by:p.by,code:p.code,pass:Number(p.reading)<=limit};})});
  });
  return {batch:batch,limit:limit,limitSource:lim.source,status:worst,items:items,entries:entries,
    buckets:targets.filter(function(t){return t!==batch;}),
    message:worst==='ok'?'pH is on file and within the limit.':worst==='missing'?'No pH reading is on file for this batch / these buckets.':'The latest pH is above the limit of '+limit+'.'};
}
/** READ-ONLY. For the Log bottling screen: o.batch, o.sources (bucket codes), o.product. Never throws for a bad pick; returns status 'none'. */
function kitchenBottlingPhStatus(o) {
  o=o||{};kitchenMode_(o);var ss=photoSS_(), batch=kitchenCode_(o.batch);
  if(!RX.BATCH.test(batch))return {status:'none',batch:batch,items:[],entries:[],buckets:[]};
  var vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var sources=(Array.isArray(o.sources)?o.sources:String(o.sources||'').split(/[\s,]+/)).map(kitchenCode_).filter(Boolean);
  return kitchenBottlingPhState_(ss,rows,batch,sources,kitchenCode_(o.product));
}
/** Small stamp saved on each BOTTLING-DONE row: what the pH looked like when it was bottled (warning only, never a block). */
function kitchenBottlingPhStamp_(ss,rows,batch,sources,productCode) {
  try{var s=kitchenBottlingPhState_(ss,rows,batch,sources,productCode);
  return {status:s.status,limit:s.limit,entries:s.entries,note:s.status==='ok'?'':'Bottled with pH '+s.status+' (warning shown; bottling was not blocked)'};}catch(e){return {status:'unknown',limit:KPH_CEILING,entries:[],note:''};}
}

/* ================= DEVIATIONS: hold, corrective action, disposition, close-out =================
 * A deviation is a DEVIATION row (Log a deviation, or the pH over-limit flow). It stays OPEN until it is closed out. Each step is its own
 * append-only row that points at the deviation by its entry number: DEVIATION-ACTION (corrective action taken), DEVIATION-DISPOSITION
 * (RELEASE with a reason / REWORK / DISPOSE), DEVIATION-CLOSE (needs at least one corrective action and a disposition; signed by the
 * Duty Officer on file). The Deviations tab gets Action Taken (G), Disposition (H) and Reviewer (L) filled in beside the original line.
 * REWORK and DISPOSE keep the lot on hold; RELEASE also writes a RELEASE-LOT row. None of these rows can be voided (same protection as holds). */
var KDEV = {dispositions:{RELEASE:'Release (use as is)',REWORK:'Rework / reprocess',DISPOSE:'Dispose'}};
function kitchenDeviationList_(rows) {
  var devs=[], by={};
  rows.forEach(function(r){
    var a=String(r[2]), d, e;
    if(a==='DEVIATION'){
      d=kitchenData_(r);
      e={entry:Number(r[19])||0,time:r[0],code:String(r[3]||''),note:kitchenCorrHuman_(r[17]),by:String(r[16]||'').slice(0,6),phEntry:Number(d.phEntry)||0,
        reading:d.reading===undefined?'':d.reading,limit:d.limit===undefined?'':d.limit,req:String(d.requestId||''),actions:[],disposition:null,closed:null};
      devs.push(e);by[e.entry]=e;return;
    }
    if(!/^DEVIATION-(ACTION|DISPOSITION|CLOSE)$/.test(a))return;
    d=kitchenData_(r);e=by[Number(d.deviation)];if(!e)return;
    if(a==='DEVIATION-ACTION')e.actions.push({entry:Number(r[19])||0,time:r[0],by:String(r[16]||'').slice(0,6),text:String(d.text||'')});
    else if(a==='DEVIATION-DISPOSITION')e.disposition={entry:Number(r[19])||0,time:r[0],by:String(r[16]||'').slice(0,6),value:String(d.disposition||''),reason:String(d.reason||'')};
    else e.closed={entry:Number(r[19])||0,time:r[0],by:String(r[16]||'').slice(0,6),reviewer:String(d.reviewer||''),notes:String(d.notes||'')};
  });
  devs.forEach(function(e){e.held=kitchenHeld_(rows,e.code);});
  return devs;
}
function kitchenDeviationView_(e) {
  return {entry:e.entry,time:kitchenStamp_(e.time),code:e.code,note:e.note,by:e.by,phEntry:e.phEntry,reading:e.reading,limit:e.limit,held:!!e.held,
    state:e.closed?'Closed':'Open',
    actions:e.actions.map(function(x){return {entry:x.entry,time:kitchenStamp_(x.time),by:x.by,text:x.text};}),
    disposition:e.disposition?{value:e.disposition.value,label:KDEV.dispositions[e.disposition.value]||e.disposition.value,reason:e.disposition.reason,by:e.disposition.by,time:kitchenStamp_(e.disposition.time)}:null,
    closed:e.closed?{by:e.closed.by,reviewer:e.closed.reviewer,time:kitchenStamp_(e.closed.time),notes:e.closed.notes}:null,
    needs:e.closed?[]:[].concat(e.actions.length?[]:['corrective action'],e.disposition?[]:['disposition'])};
}
/** READ-ONLY. Deviations (newest first). o.code limits to a code or its batch; o.open=true hides closed ones. */
function kitchenDeviations(o) {
  o=o||{};kitchenMode_(o);var ss=photoSS_(), vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var code=kitchenCode_(o.code), base=code?kitchenBase_(code):'';
  var list=kitchenDeviationList_(rows).filter(function(e){return !code||e.code===code||(base&&kitchenBase_(e.code)===base);});
  var open=list.filter(function(e){return !e.closed;}).length;
  if(o.open===true)list=list.filter(function(e){return !e.closed;});
  list=list.slice().reverse().slice(0,60);
  return {deviations:list.map(kitchenDeviationView_),open:open,testMode:!!KMODE.test};
}
function kitchenOpenDeviationCount_(rows){return kitchenDeviationList_(rows).filter(function(e){return !e.closed;}).length;}
function kitchenOpenDeviationsNow_(ss){try{var vset=kitchenVoidSet_(ss);return kitchenOpenDeviationCount_(kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);}));}catch(e){return 0;}}
function kitchenDevSheetUpdate_(ss,s) {
  var sh=ss.getSheetByName(CFG.dev); if(!sh||!s.req)return;
  var last=sh.getLastRow(); if(last<2)return;
  var vals=sh.getRange(2,1,last-1,14).getValues(), hit=0, i;
  for(i=0;i<vals.length;i++)if(String(vals[i][4]).indexOf('KREQ='+s.req)>=0){hit=i+2;break;}
  if(!hit)return;
  var cur=String(sh.getRange(hit,s.col).getValue()||''), add=kitchenSafe_(s.text);
  if(s.replace){sh.getRange(hit,s.col).setValue(add);return;}
  if(cur.indexOf(add)>=0)return;
  sh.getRange(hit,s.col).setValue(cur?cur+'\n'+add:add);
}

/* ================= RECORD REVIEW SIGN-OFF (Duty Officer on file) =================
 * One REVIEW-SIGNOFF row per mash batch records that the Duty Officer reviewed the batch records: pH on file and within the limit, bottling
 * temperatures / hold / invert confirmed, all buckets finished, no open deviation or hold. It only PROMPTS: anything missing is listed and
 * stamped on the row, never blocks. A later change to the batch's records marks the sign-off "records changed since". Voiding it (reason + Duty Officer) reopens the review. */
function kitchenReviewState_(ss,rows,batch) {
  var st=kitchenBucketStates_(ss,batch,rows), items=[], bottled=[], runs=[], signs=[];
  rows.forEach(function(r){
    var a=String(r[2]), c=String(r[3]||'').toUpperCase(), d;
    if(a==='REVIEW-SIGNOFF'&&c===batch){signs.push(r);return;}
    if(a==='BOTTLING-DONE'&&kitchenBase_(c)===batch){d=kitchenData_(r);runs.push({lot:c,data:d});(Array.isArray(d.sources)?d.sources:[]).forEach(function(b){b=String(b).toUpperCase();if(bottled.indexOf(b)<0)bottled.push(b);});}
  });
  var ph=kitchenBottlingPhState_(ss,rows,batch,bottled.length?bottled:st.buckets.map(function(b){return b.code;}),'MASH');
  items.push({key:'ph',label:'pH on file and within the limit',status:ph.status==='ok'?'ok':'warn',text:ph.status==='ok'?'Latest reading is at or under '+ph.limit+'.':ph.status==='missing'?'No pH reading is on file.':'Latest pH is above '+ph.limit+'.'});
  var tempsOk=runs.length>0&&runs.every(function(x){return x.data.confirmTemp===true&&x.data.confirmHeld!==false&&x.data.inverted!==false;});
  items.push({key:'bottling',label:'Bottling logged with temperatures / hold / invert confirmed',status:tempsOk?'ok':'warn',text:!runs.length?'No bottling is logged for this batch.':tempsOk?runs.length+' bottling run'+(runs.length===1?'':'s')+' logged.':'A bottling run is missing a temperature, hold or invert confirmation.'});
  items.push({key:'buckets',label:'Every bucket finished or moved',status:st.complete?'ok':'warn',text:st.complete?'All '+st.total+' bucket'+(st.total===1?'':'s')+' are finished or moved.':st.open+' of '+st.total+' bucket'+(st.total===1?'':'s')+' still open.'});
  var devs=kitchenDeviationList_(rows).filter(function(e){return kitchenBase_(e.code)===batch;}), openDevs=devs.filter(function(e){return !e.closed;});
  items.push({key:'dev',label:'No open deviations',status:openDevs.length?'warn':'ok',text:openDevs.length?openDevs.length+' open deviation'+(openDevs.length===1?'':'s')+'.':(devs.length?'All '+devs.length+' deviation'+(devs.length===1?'':'s')+' closed out.':'No deviations.')});
  var heldCodes=[batch].concat(st.buckets.map(function(b){return b.code;})).concat(runs.map(function(x){return x.lot;})).filter(function(c,i,a){return a.indexOf(c)===i&&kitchenHeld_(rows,c);});
  items.push({key:'hold',label:'Nothing on hold',status:heldCodes.length?'warn':'ok',text:heldCodes.length?'On hold: '+heldCodes.join(', ')+'.':'No holds.'});
  var sign=signs.length?signs[signs.length-1]:null, signed=null;
  if(sign){
    var sd=kitchenData_(sign), sEntry=Number(sign[19])||0;
    var changed=rows.filter(function(r){var a=String(r[2]),c=String(r[3]||'').toUpperCase();return (Number(r[19])||0)>sEntry&&kitchenBase_(c)===batch&&!/^(PRINT-LABEL|REVIEW-SIGNOFF|BATCH-COMPLETE)$/.test(a);}).length;
    signed={entry:sEntry,by:String(sign[16]||'').slice(0,6),reviewer:String(sd.reviewer||''),time:kitchenStamp_(sign[0]),withOpen:!!sd.withOpen,open:Array.isArray(sd.open)?sd.open:[],changedSince:changed};
  }
  return {batch:batch,items:items,warn:items.filter(function(x){return x.status!=='ok';}).map(function(x){return x.key;}),openDeviations:openDevs.map(kitchenDeviationView_),held:heldCodes,signed:signed,limit:ph.limit};
}
/** READ-ONLY. o.batch or any code of the batch (bucket, finished lot, carton). Returns the review checklist + sign-off state. */
function kitchenReviewStatus(o) {
  o=o||{};kitchenMode_(o);var ss=photoSS_(), raw=kitchenCode_(o.batch||o.code), batch=RX.BATCH.test(raw)?raw:kitchenBase_(raw);
  if(!RX.BATCH.test(batch))return {batch:'',status:'none',items:[],warn:[],openDeviations:[],held:[],signed:null};
  try{kitchenKnownBatch_(ss,batch);}catch(e){return {batch:batch,status:'none',items:[],warn:[],openDeviations:[],held:[],signed:null};}
  var vset=kitchenVoidSet_(ss), rows=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vset,r);});
  var out=kitchenReviewState_(ss,rows,batch);out.status='ok';out.testMode=!!KMODE.test;
  var devHeld=rows.filter(function(r){return String(r[2])==='BOTTLING-DONE'&&kitchenBase_(String(r[3]))===batch;}).length;out.bottled=devHeld;
  return out;
}

/* ================= CORRECT A SCAN: whole scan opens for editing; history is never erased =================
 * The original Scan Log row is kept exactly as written (only its Flag cell and a cell note mark it CORRECTED, pointing at the correction).
 * A CORRECT-SCAN row records the full corrected values, a field-by-field diff (old -> new), who, when and why.
 * Every reader of the Scan Log goes through kitchenLogRows_, which lays the corrections over the originals, so the Batch Register,
 * lot quantities, bucket counts, labels, the batch sheet and Previous scans all use the corrected values. */
var KCORR = {
  spec:{
    'RECEIVE':['item','supplier','invoice','supplierLot','qty','qtyUnit','weightGross','weightUnit','entryDate','bestBy','notes','initials'],
    'RECEIVE-PACKAGING':['item','supplier','invoice','materialType','packSize','qty','qtyUnit','entryDate','bestBy','notes','initials'],
    'CREATE-BUCKET':['bucketCount','capacity','entryDate','initials'],
    'COMBINE-BUCKET':['weightGross','weightUnit','entryDate','notes','initials'],
    'USE-IN-BATCH':['weightGross','weightUnit','notes','initials'],
    'BUCKET-OUT-BLEND':['weightGross','weightUnit','emptied','notes','initials'],
    'BUCKET-OUT-COPACK':['weightGross','weightUnit','ref','emptied','notes','initials'],
    'BOTTLING-DONE':['product','size','qty','entryDate','dateCode','confirmTemp','confirmHeld','inverted','hold','notes','initials'],
    'PH-CHECK':['phStage','target','reading','notes','initials'],
    'TEMP-CHECK':['tempStage','reading','notes','initials'],
    'DEVIATION':['notes','initials'],
    'WASTE':['weightGross','weightUnit','notes','initials'],
    'SHIP':['qty','ref','notes','initials'],
    'RETURN-TO-STOCK':['qty','dateCode','hold','notes','initials']
  },
  groupScope:{'CREATE-BUCKET':1},
  needNotes:{'DEVIATION':1,'WASTE':1},
  num:{qty:1,weightGross:1,reading:1,bucketCount:1},
  bool:{emptied:1,confirmTemp:1,confirmHeld:1,inverted:1,hold:1},
  units:['lb','oz','g','kg'],
  qtyUnits:['units','bottles','jugs','bags','cases','boxes','pieces'],
  materials:['Bottle','Cap','Label','Shrink band','Box','Other'],
  sizes:['1oz','2oz','8oz','all'],
  tempStages:['COOK','FILL','OTHER']
};
function kitchenCorrYmd_(v){return Object.prototype.toString.call(v)==='[object Date]'&&isFinite(v.getTime())?Utilities.formatDate(v,'America/Chicago','yyyy-MM-dd'):'';}
function kitchenCorrHuman_(t){t=String(t||'');var k=t.indexOf(' | KDATA=');if(k>=0)t=t.substring(0,k);if(t.indexOf('KREQ=')===0)return '';var q=t.indexOf(' | KREQ=');return (q<0?t:t.substring(0,q)).trim();}
/** Apply one patch ({cols,data,human,code,entered}) to a COPY of a Scan Log row array. */
function kitchenCorrPatchRow_(r,patch,corrId) {
  var out=r.slice(), text=String(out[17]||''), kp=text.lastIndexOf(' | KDATA='), head=kp<0?text:text.substring(0,kp), data={};
  if(kp>=0){try{data=JSON.parse(text.substring(kp+9));}catch(e){data={};}}
  Object.keys(patch.cols||{}).forEach(function(k){out[Number(k)]=patch.cols[k];});
  if(patch.code)out[3]=patch.code;
  Object.keys(patch.data||{}).forEach(function(k){if(patch.data[k]===null)delete data[k];else data[k]=patch.data[k];});
  var parts=head?head.split(' | '):[];
  if(patch.human!==undefined){
    var ki=-1;parts.forEach(function(p,i){if(ki<0&&p.indexOf('KREQ=')===0)ki=i;});
    var tail=ki<0?[]:parts.slice(ki);parts=(patch.human?[patch.human]:[]).concat(tail);
  }
  if(patch.entered!==undefined){var ei=-1;parts.forEach(function(p,i){if(ei<0&&p.indexOf('entered ')===0)ei=i;});if(ei>=0)parts[ei]='entered '+patch.entered;else parts.push('entered '+patch.entered);}
  data.corrected=(data.corrected||[]).concat([corrId]);
  out[17]=parts.concat(['KDATA='+JSON.stringify(data)]).join(' | ');
  return out;
}
/** Lay every edit-mode correction over the originals (later corrections win). Returns a new array; the sheet is never touched. */
function kitchenEffectiveRows_(ss,rows) {
  var corr=[];
  rows.forEach(function(r){if(String(r[2])==='CORRECT-SCAN'){var d=kitchenData_(r);if(d.mode==='edit'&&Array.isArray(d.targets))corr.push({id:Number(r[19]),targets:d.targets});}});
  if(!corr.length)return rows;
  var idx={};rows.forEach(function(r,i){idx[Number(r[19])]=i;});
  var out=rows.slice();
  corr.forEach(function(c){c.targets.forEach(function(t){var i=idx[Number(t.id)];if(i===undefined)return;out[i]=kitchenCorrPatchRow_(out[i],t,c.id);});});
  return out;
}
function kitchenLogRows_(ss) { return kitchenEffectiveRows_(ss,kitchenRows_(ss.getSheetByName(CFG.log),20)); }
function kitchenCorrText_(k,v) {
  if(KCORR.bool[k])return v===true||v==='true'?'Yes':'No';
  if(k==='weightGross')return v===''||v==null?'(none)':String(v);
  return v===''||v==null?'(blank)':String(v);
}
function kitchenCorrValues_(ss,r) {
  var a=String(r[2]),d=kitchenData_(r),code=String(r[3]||''),v={};
  var date=String(d.entryDate||'')||kitchenCorrYmd_(r[0]);
  v.initials=String(r[16]||'');v.notes=kitchenCorrHuman_(r[17]);
  if(KCORR.spec[a].indexOf('weightGross')>=0){var skipped=d.weightSkipped===true||r[7]===''||r[7]==null;v.weightGross=skipped?'':String(r[7]);v.weightUnit='lb';}
  switch(a){
    case 'RECEIVE':case 'RECEIVE-PACKAGING':
      v.item=String(d.item||'');v.supplier=String(d.supplier||'');v.invoice=String(d.invoice||'');v.qty=String(d.qty!==undefined?d.qty:r[11]);v.qtyUnit=String(d.qtyUnit||'');v.entryDate=date;v.bestBy=String(d.bestBy||'');
      if(a==='RECEIVE')v.supplierLot=String(d.supplierLot||'');else{v.materialType=String(d.materialType||'');v.packSize=String(d.size||'');}
      break;
    case 'CREATE-BUCKET':
      var br=ss.getSheetByName(CFG.batches),hit=br?findInCol_(br,1,kitchenBase_(code)):0,cnt=hit?Number(br.getRange(hit,6).getValue()||0):0;
      v.bucketCount=String(cnt>0?cnt:(d.bucketCount||''));v.capacity=String(d.capacity||'');v.entryDate=date;break;
    case 'COMBINE-BUCKET':v.entryDate=date;break;
    case 'BUCKET-OUT-BLEND':case 'BUCKET-OUT-COPACK':v.emptied=d.emptied===true;v.ref=String(r[15]||'');break;
    case 'BOTTLING-DONE':{var p=code.split('-');v.product=p[1]||'';v.size=p[2]||'';v.qty=String(r[11]);v.entryDate=date;v.dateCode=String(d.dateCode||'');v.confirmTemp=d.confirmTemp===true;v.confirmHeld=d.confirmHeld===true;v.inverted=d.inverted===true;v.hold=d.hold===true;break;}
    case 'PH-CHECK':v.phStage=kitchenPhStageOf_(r);v.target=code;v.reading=String(r[14]);break;
    case 'TEMP-CHECK':v.tempStage=String(r[15]||d.stage||'').toUpperCase();v.reading=String(r[14]);break;
    case 'WASTE':case 'DEVIATION':break;
    case 'SHIP':v.qty=String(r[11]);v.ref=String(r[15]||'');break;
    case 'RETURN-TO-STOCK':v.qty=String(r[11]);v.dateCode=String(d.dateCode||'');v.hold=d.hold===true;break;
  }
  return v;
}
function kitchenCorrDefs_(ss,a) {
  var L={item:['Item','text'],supplier:['Supplier','text',1],invoice:['Invoice / order #','text',1,1],supplierLot:['Supplier lot / date code','text'],qty:['Quantity','count',1],qtyUnit:['Quantity unit','select',1],
    weightGross:['Weight','number',1,1],weightUnit:['Scale unit','select',1],entryDate:['Date','date',1],bestBy:['Best-by date','date',0,1],notes:['Notes','textarea',0,1],initials:['Initials on the scan','text',1],
    materialType:['Material type','select',1],packSize:['Bottle size / all','select',1],bucketCount:['Buckets in this batch','count',1],capacity:['Container size','select',1],
    product:['Sauce','select',1],size:['Bottle size','select',1],dateCode:['Date code','text',0,1],confirmTemp:['Temperatures confirmed','checkbox'],confirmHeld:['Held to time confirmed','checkbox'],inverted:['Inverted','checkbox'],hold:['Hold / quarantine this lot','checkbox'],
    emptied:['These buckets are now empty','checkbox'],ref:['Reference','text'],reading:['Reading','number'],phStage:['Which pH test','select',1],target:['Linked to','select'],tempStage:['Which step','select',1]};
  if(a==='SHIP')L.ref=['Order / shipment reference','text',1];if(a==='BUCKET-OUT-COPACK')L.ref=['Destination / delivery reference','text'];
  if(a==='PH-CHECK')L.reading=['Measured pH','number'];if(a==='TEMP-CHECK')L.reading=['Temperature °F','number'];if(a==='WASTE')L.notes=['Why was it wasted?','textarea'];if(a==='DEVIATION')L.notes=['What happened?','textarea'];
  var prods=[];try{prods=kitchenProducts_(ss).map(function(p){return {value:p.code,label:p.name};});}catch(e){}
  var O={qtyUnit:KCORR.qtyUnits,weightUnit:KCORR.units,materialType:KCORR.materials,packSize:KCORR.sizes,capacity:['7 gal','30 gal'],product:prods,size:[{value:'1',label:'1 oz'},{value:'2',label:'2 oz'},{value:'8',label:'8 oz'}],
    phStage:KPH.stages.map(function(s){return {value:s,label:KPH.short[s]};}),tempStage:KCORR.tempStages};
  return KCORR.spec[a].map(function(k){var l=L[k]||[k,'text'];var def={key:k,label:l[0],type:l[1],half:!!l[2],optional:!!l[3]&&!(KCORR.needNotes[a]&&k==='notes')};if(O[k])def.options=O[k];return def;});
}
function kitchenCorrFind_(ss,entry) {
  var all=kitchenLogRows_(ss),vset=kitchenVoidSet_(ss),row=all.filter(function(r){return Number(r[19])===entry;})[0];
  if(!row)throw new Error('Original scan not found.');
  return {row:row,all:all,voided:kitchenIsVoided_(vset,row),vset:vset};
}
function kitchenCorrPrinted_(rawRows,codes) {
  var out={};
  rawRows.forEach(function(r){if(String(r[2])==='PRINT-LABEL'&&codes.indexOf(String(r[3]))>=0&&kitchenData_(r).requested===true)out[String(r[3])]=(out[String(r[3])]||0)+1;});
  return out;
}
/** READ-ONLY. Everything the edit form needs: the editable fields (same names the original entry used) prefilled with the CURRENT (effective) values. */
function kitchenScanForCorrection(o) {
  o=o||{};kitchenMode_(o);var ss=photoSS_(),entry=kitchenPositive_(o.entry,'Entry ID',true),f=kitchenCorrFind_(ss,entry),r=f.row,a=String(r[2]),d=kitchenData_(r);
  var out={entry:entry,action:a,code:String(r[3]),time:kitchenHistoryTime_(r[0]),editable:false,reason:'',fields:[],values:{},version:(d.corrected||[]).join(','),group:1,history:[],printed:{},targets:null};
  if(f.voided){out.reason='This scan was voided. Voided scans cannot be corrected.';return out;}
  if(!KCORR.spec[a]){out.reason=(a==='CORRECT-SCAN'?'This is a correction. ':'')+'This kind of scan has no editable fields. You can add a note, or void it and enter it again.';return out;}
  out.editable=true;out.fields=kitchenCorrDefs_(ss,a);out.values=kitchenCorrValues_(ss,r);
  if(KCORR.groupScope[a]){out.group=f.all.filter(function(x){return String(x[2])===a&&kitchenData_(x).requestId===d.requestId&&!kitchenIsVoided_(f.vset,x);}).length;out.groupNote='Container size, date and bucket count apply to all '+out.group+' bucket'+(out.group===1?'':'s')+' saved together.';}
  f.all.forEach(function(x){if(String(x[2])==='CORRECT-SCAN'){var cd=kitchenData_(x);if(cd.mode==='edit'&&Number(cd.originalEntry)===entry)out.history.push({entry:Number(x[19]),time:kitchenHistoryTime_(x[0]),by:String(x[16]||''),reason:String(cd.reason||''),diff:cd.diff||[]});}});
  out.printed=kitchenCorrPrinted_(kitchenRows_(ss.getSheetByName(CFG.log),20),[out.code]);
  if(a==='PH-CHECK')out.targets=kitchenPhTargets_(ss);
  return out;
}
function kitchenCorrNorm_(ss,a,k,raw,cur) {
  var x;
  if(KCORR.bool[k])return raw===true||raw==='true'||raw==='on';
  switch(k){
    case 'item':case 'supplier':x=kitchenText_(raw,200);if(!x)throw new Error(kitchenCorrLabel_(a,k)+' cannot be empty.');return x;
    case 'supplierLot':x=kitchenText_(raw,200);if(!x)throw new Error('Supplier lot cannot be empty. If there is none, type NONE.');return x;
    case 'invoice':return kitchenText_(raw,200);
    case 'notes':x=kitchenText_(raw,1000);if(KCORR.needNotes[a]&&!x)throw new Error(kitchenCorrLabel_(a,k)+' cannot be empty.');return x;
    case 'initials':x=kitchenCode_(raw);if(!/^[A-Z0-9]{1,6}$/.test(x))throw new Error('Initials on the scan must be 1-6 letters or numbers.');return x;
    case 'qty':x=kitchenPositive_(raw,'Quantity',true);if(x>1000000)throw new Error('Quantity is too large.');return String(x);
    case 'qtyUnit':x=kitchenText_(raw,20);if(KCORR.qtyUnits.indexOf(x)<0)throw new Error('Choose a quantity unit.');return x;
    case 'weightGross':x=kitchenText_(raw,20);if(x==='')return '';x=kitchenPositive_(x,'Weight');return String(x);
    case 'weightUnit':x=kitchenText_(raw,10).toLowerCase();if(KCORR.units.indexOf(x)<0)throw new Error('Weight only: lb, oz, g or kg.');return x;
    case 'entryDate':return kitchenEntryDate_(raw);
    case 'bestBy':x=kitchenText_(raw,10);if(x&&(!/^\d{4}-\d\d-\d\d$/.test(x)||isNaN(Date.parse(x+'T00:00:00Z'))))throw new Error('Best-by date must be a real date.');return x;
    case 'materialType':x=kitchenText_(raw,40);if(KCORR.materials.indexOf(x)<0)throw new Error('Choose a material type.');return x;
    case 'packSize':x=kitchenText_(raw,10);if(KCORR.sizes.indexOf(x)<0)throw new Error('Choose a bottle size.');return x;
    case 'capacity':x=kitchenText_(raw,10);if(['7 gal','30 gal'].indexOf(x)<0)throw new Error('Choose a 7 gal or 30 gal container.');return x;
    case 'bucketCount':x=kitchenPositive_(raw,'Number of buckets',true);if(x>99)throw new Error('A batch can have at most 99 buckets.');return String(x);
    case 'product':x=kitchenCode_(raw);kitchenProduct_(ss,x);return x;
    case 'size':x=kitchenText_(raw,5);if(['1','2','8'].indexOf(x)<0)throw new Error('Choose 1, 2 or 8 oz.');return x;
    case 'dateCode':x=kitchenText_(raw,40);return x;
    case 'ref':x=kitchenText_(raw,120);if(a==='SHIP'&&!x)throw new Error('Order / shipment reference is required.');return x;
    case 'reading':x=kitchenPositive_(raw,a==='PH-CHECK'?'pH':'Temperature');if(a==='PH-CHECK'&&x>=14)throw new Error('pH reading must be between 0 and 14.');return String(x);
    case 'phStage':return kitchenPhStage_(raw);
    case 'tempStage':x=kitchenCode_(raw);if(KCORR.tempStages.indexOf(x)<0)throw new Error('Choose COOK, FILL or OTHER.');return x;
    case 'target':x=kitchenCode_(raw);if(!(RX.BUCKET.test(x)||RX.BATCH.test(x)||RX.FINISHED.test(x)))throw new Error('Choose a mash bucket, mash batch or bottling batch for the pH.');return x;
  }
  throw new Error('That field cannot be edited here: '+k);
}
function kitchenCorrLabel_(a,k){var d=kitchenCorrDefs_({getSheetByName:function(){return null;}},a).filter(function(x){return x.key===k;})[0];return d?d.label:k;}
function kitchenCorrSame_(k,a,b){if(KCORR.num[k]&&a!==''&&b!==''&&a!=null&&b!=null)return Number(a)===Number(b);if(KCORR.bool[k])return (a===true||a==='true')===(b===true||b==='true');return String(a==null?'':a)===String(b==null?'':b);}
/** Validate the edit, build the diff, the per-row patches (the "effective" overlay) and the sheet follow-ups. Throws on anything wrong; writes nothing. */
function kitchenCorrPlan_(ss,o,id,entry,original,allRows,rows,initials) {
  var a=String(original[2]),vset=kitchenVoidSet_(ss);
  if(kitchenIsVoided_(vset,original))throw new Error('This scan was voided and cannot be corrected.');
  if(!KCORR.spec[a])throw new Error('This kind of scan cannot be edited. Use Add note only, or void it and enter it again.');
  var reason=kitchenText_(o.reason,300);if(reason.length<3)throw new Error('Say why this is being corrected (a short reason is required).');
  var d0=kitchenData_(original),version=(d0.corrected||[]).join(',');
  if(String(o.version===undefined?'':o.version)!==version)throw new Error('This scan was corrected by someone else since you opened it. Close it and open it again.');
  var changes=o.changes||{},spec=KCORR.spec[a],cur=kitchenCorrValues_(ss,original),neu=Object.assign({},cur),diff=[],i;
  Object.keys(changes).forEach(function(k){if(spec.indexOf(k)<0)throw new Error('That field cannot be edited here: '+k);});
  spec.forEach(function(k){
    if(!changes.hasOwnProperty(k))return;
    var nv=kitchenCorrNorm_(ss,a,k,changes[k],cur);
    if(!kitchenCorrSame_(k,nv,cur[k])){neu[k]=nv;}
  });
  var oldCode=String(original[3]),newCode=oldCode,P={cols:{},data:{}},human,entered,sideInfo={};
  var changed=spec.filter(function(k){return !kitchenCorrSame_(k,neu[k],cur[k]);});
  changed.forEach(function(k){
    var v=neu[k];
    switch(k){
      case 'item':P.data.item=v;break;
      case 'supplier':P.data.supplier=v;P.cols[15]=v;break;
      case 'supplierLot':P.data.supplierLot=v;if(v!=='SEE LOT PHOTO')P.data.lotFromPhoto=null;break;
      case 'invoice':P.data.invoice=v;break;
      case 'qty':P.cols[11]=Number(v);if(a==='RECEIVE'||a==='RECEIVE-PACKAGING')P.data.qty=Number(v);break;
      case 'qtyUnit':P.data.qtyUnit=v;break;
      case 'materialType':P.data.materialType=v;break;
      case 'packSize':P.data.size=v;break;
      case 'entryDate':P.data.entryDate=v;break;
      case 'bestBy':P.data.bestBy=v||null;break;
      case 'capacity':P.data.capacity=v;break;
      case 'bucketCount':P.data.bucketCount=Number(v);break;
      case 'dateCode':P.data.dateCode=v;break;
      case 'confirmTemp':case 'confirmHeld':case 'inverted':case 'hold':case 'emptied':P.data[k]=!!v;break;
      case 'ref':P.cols[15]=v;break;
      case 'reading':P.cols[14]=Number(v);break;
      case 'tempStage':P.cols[15]=v;P.data.stage=v.toLowerCase();break;
      case 'phStage':P.cols[15]=v;P.data.stage=v;break;
      case 'notes':human=v;break;
      case 'initials':P.cols[16]=v;break;
    }
  });
  // weight (gross + unit are one measurement; the container tare of the original is kept)
  var wTouched=changed.indexOf('weightGross')>=0||changed.indexOf('weightUnit')>=0;
  if(wTouched){
    if(neu.weightGross==='')throw new Error('Enter the weight.');
    var w=kitchenReceiveWeight_(ss,{gross:neu.weightGross,unit:neu.weightUnit,container:String(original[6]||'')});
    var oldLb=cur.weightGross===''?null:Number(cur.weightGross);
    changed=changed.filter(function(k){return k!=='weightGross'&&k!=='weightUnit';});
    if(oldLb===null||Math.abs(w.gross-oldLb)>=0.0005){
      P.cols[6]=w.container;P.cols[7]=w.gross;P.cols[8]=w.tare;P.cols[9]=w.net;P.cols[10]='lb';entered=w.entered;
      if(d0.weightSkipped===true){P.data.weightSkipped=false;P.cols[18]='';}
      sideInfo.weight={container:w.container,gross:w.gross};
      neu.weightGross=String(w.gross);neu.weightUnit='lb';changed.push('weightGross');
    } else {neu.weightGross=cur.weightGross;neu.weightUnit='lb';}
  }
  // bottling: a new sauce or size is a new finished-lot code
  if(a==='BOTTLING-DONE'&&(changed.indexOf('product')>=0||changed.indexOf('size')>=0)){
    newCode=kitchenBase_(oldCode)+'-'+neu.product+'-'+neu.size;
    if(!RX.FINISHED.test(newCode))throw new Error('That sauce and size do not make a valid lot code.');
  }
  if(a==='BOTTLING-DONE'&&(changed.indexOf('product')>=0||changed.indexOf('entryDate')>=0)&&changed.indexOf('dateCode')<0){
    var pr=kitchenProduct_(ss,neu.product);neu.dateCode=kitchenAssignDateCode_(ss,pr,neu.entryDate,'');P.data.dateCode=neu.dateCode;
  }
  if(a==='BOTTLING-DONE'&&neu.dateCode==='')throw new Error('Enter the bottle date code.');
  if(a==='PH-CHECK'&&changed.indexOf('target')>=0){
    newCode=neu.target;var phk=RX.FINISHED.test(newCode)?'BOTTLING':'MASH';
    var probe=kitchenPhResolve_(ss,rows,phk==='BOTTLING'?{phKind:'BOTTLING',phLot:newCode}:{phKind:'MASH',phBatch:kitchenBase_(newCode),buckets:RX.BUCKET.test(newCode)?[newCode]:[]},neu.phStage||kitchenPhStageOf_(original)||'BATCH');
    P.data.phKind=phk;P.data.batch=probe.batch;P.cols[13]=probe.batch;
    if(phk==='BOTTLING'){P.data.lot=probe.lot;P.data.dateCode=probe.dateCode;}else{P.data.lot=null;P.data.dateCode=null;}
  }
  if(!changed.length)throw new Error('Nothing was changed. Use Add note only to add a note without changing the scan.');
  // targets
  var targets=[],patch=function(t){var p={id:Number(t.id)};if(Object.keys(P.cols).length)p.cols=P.cols;if(Object.keys(P.data).length)p.data=P.data;if(human!==undefined)p.human=human;if(entered!==undefined)p.entered=entered;if(newCode!==oldCode)p.code=newCode;return p;};
  var group=[original];
  if(KCORR.groupScope[a]){group=rows.filter(function(x){return String(x[2])===a&&kitchenData_(x).requestId===d0.requestId&&!kitchenIsVoided_(vset,x);});if(!group.length)group=[original];}
  group.forEach(function(x){targets.push(patch({id:x[19]}));});
  if(newCode!==oldCode&&a==='BOTTLING-DONE'){
    rows.forEach(function(x){if(Number(x[19])!==entry&&kitchenData_(x).requestId===d0.requestId&&String(x[3])===oldCode&&/^(TEMP-CHECK|DEVIATION)$/.test(String(x[2])))targets.push({id:Number(x[19]),code:newCode});});
  }
  diff=changed.map(function(k){
    var x={field:k,label:kitchenCorrLabel_(a,k),oldValue:kitchenCorrText_(k,cur[k]),newValue:kitchenCorrText_(k,neu[k])};
    if(k==='weightGross'){x.oldValue=cur.weightGross===''?'(none)':cur.weightGross+' lb';x.newValue=neu.weightGross+' lb'+(entered?' (entered '+entered+')':'');}
    return x;
  });
  // bucket count follow-up (official count lives in the Batch Register)
  var follow={entry:entry,action:a,reason:reason,by:initials,officer:kitchenText_(o.dutyOfficer,60),oldCode:oldCode,newCode:newCode,targets:targets,diff:diff,cur:cur,neu:neu,weight:sideInfo.weight||null};
  if(a==='CREATE-BUCKET'&&changed.indexOf('bucketCount')>=0){
    var batch=kitchenBase_(oldCode),info=kitchenBatchCountInfo_(ss,batch),nb=Number(neu.bucketCount),added=[];
    if(nb>info.codes.length){var need=nb-info.codes.length;if(need>20)throw new Error('Add at most 20 buckets at a time.');var reserved={};for(i=0;i<need;i++)added.push(kitchenNextBucket_(ss,batch,allRows,reserved));}
    follow.bucketCount={batch:batch,oldCount:info.count,newCount:nb,added:added,capacity:neu.capacity||info.capacity};
  }
  // labels: warn when a label with the old values was printed
  var rawRows=kitchenRows_(ss.getSheetByName(CFG.log),20),codes=[];
  targets.forEach(function(t){var row=allRows.filter(function(x){return Number(x[19])===Number(t.id);})[0];if(row&&codes.indexOf(String(row[3]))<0)codes.push(String(row[3]));});
  var printed=kitchenCorrPrinted_(rawRows,codes);
  follow.printed=printed;
  var reprint=[];Object.keys(printed).forEach(function(c){reprint.push(newCode!==oldCode&&c===oldCode?newCode:c);});
  if(newCode!==oldCode&&reprint.indexOf(newCode)<0)reprint.push(newCode);
  follow.reprint=reprint.filter(function(c,ix,ar){return ar.indexOf(c)===ix;});
  var human2='CORRECTED #'+entry+' '+a+': '+diff.map(function(x){return x.label+' '+x.oldValue+' -> '+x.newValue;}).join('; ')+'. Reason: '+reason;
  return {code:newCode,notes:human2.slice(0,900),side:Object.assign({kind:'correct'},follow),
    data:{mode:'edit',originalEntry:entry,originalAction:a,originalCode:oldCode,fields:neu,diff:diff,reason:reason,by:initials,duty:follow.officer,targets:targets,changedCode:newCode!==oldCode}};
}
function kitchenCorrFlag_(ss,log,all,s,cid,stamp) {
  var idx={};all.forEach(function(r,i){idx[Number(r[19])]=i+2;});
  s.targets.forEach(function(t){
    var row=idx[Number(t.id)];if(!row)return;
    var cell=log.getRange(row,19),cur=String(cell.getValue()||'');
    if(cur.indexOf('CORRECTED -> #')<0){
      cell.setValue(kitchenSafe_('CORRECTED -> #'+cid+(cur?' | was flag: '+cur:'')));
      log.getRange(row,3).setNote('CORRECTED '+stamp+' by '+s.by+'. Reason: '+s.reason+'. Correction entry #'+cid+' holds the new values and the old-to-new list. This original row is kept as it was written.');
    }
  });
}
function kitchenCorrStock_(ss,id,list,label) {
  var stock=ss.getSheetByName(KITCHEN.stock);if(!stock||!list.length)return;
  var existing=kitchenRows_(stock,5).filter(function(r){return String(r[4]).indexOf(id+'-C')===0;});if(existing.length)return;
  var rows=list.map(function(x,i){return [new Date(),x.lot,x.change,label,id+'-C'+i];});
  stock.getRange(firstEmptyRow_(stock),1,rows.length,5).setValues(rows);
}
function kitchenCorrectEffects_(ss,s,id) {
  var log=ss.getSheetByName(CFG.log),all=kitchenRows_(log,20),stamp=Utilities.formatDate(new Date(),'America/Chicago','yyyy-MM-dd HH:mm');
  var mine=all.filter(function(r){return String(r[2])==='CORRECT-SCAN'&&kitchenData_(r).requestId===id;})[0],cid=mine?Number(mine[19]):0;
  kitchenCorrFlag_(ss,log,all,s,cid,stamp);
  var a=s.action,ch={};s.diff.forEach(function(x){ch[x.field]=x;});
  var lot=s.newCode.replace(/-C\d+$/,''),oldLot=s.oldCode.replace(/-C\d+$/,'');
  if(a==='RECEIVE'||a==='RECEIVE-PACKAGING') {
    var type=a==='RECEIVE'?'ING':'PKG',h=photoLotRow_(ss,type,s.oldCode);
    if(h&&h.row){
      var audit=kitchenEditAudit_(ss),cur=kitchenEditCurrent_(ss,type,s.oldCode),ops=[],labels=RECEIVE_EDIT.labels;
      ['item','supplier','supplierLot','invoice','qty','bestBy','materialType','packSize'].forEach(function(k){
        if(!ch[k]||RECEIVE_EDIT.fields[type].indexOf(k)<0)return;
        ops.push({field:k,nv:k==='qty'?String(Number(s.neu.qty)):s.neu[k],oldText:ch[k].oldValue,newText:ch[k].newValue});
      });
      if(ch.weightGross||ch.weightUnit)if(type==='ING'&&s.weight)ops.push({field:'weight',nv:{skip:false,container:s.weight.container,grossLb:s.weight.gross},oldText:(ch.weightGross||{}).oldValue||'',newText:(ch.weightGross||{}).newValue||''});
      var seen=kitchenEditAuditRows_(ss).some(function(r){return String(r[9])===id;});
      if(!seen&&ops.length){
        var now=new Date(),vals=ops.map(function(op){return [now,s.oldCode,type,labels[op.field]||op.field,op.oldText,op.newText,'Scan correction #'+cid+': '+s.reason,s.by,s.officer,id,JSON.stringify({k:op.field,v:op.nv})].map(function(x,i){return i===0||i===10?x:kitchenSafe_(x);});});
        var first=firstEmptyRow_(audit);audit.getRange(first,1,vals.length,vals[0].length).setValues(vals);audit.getRange(first,1,vals.length,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
      }
      ops.forEach(function(op){kitchenEditApply_(ss,type,s.oldCode,cur,op.field,op.nv,id,s.by);});
      if(ch.entryDate)cur.sh.getRange(cur.row,3).setValue(Utilities.parseDate(s.neu.entryDate,'America/Chicago','yyyy-MM-dd'));
      if(ops.length||ch.entryDate)cur.sh.getRange(cur.row,RECEIVE_COL.lastEdit).setValue(kitchenSafe_(s.by+' '+stamp+' - scan correction #'+cid+': '+s.reason.substring(0,100)));
    }
  }
  if(a==='CREATE-BUCKET') {
    var batch=kitchenBase_(s.oldCode),br=ss.getSheetByName(CFG.batches),hit=findInCol_(br,1,batch);
    if(s.bucketCount){
      var ba=kitchenBatchEditSheet_(ss),priorB=kitchenRows_(ba,BATCH_EDIT.headers.length).filter(function(r){return String(r[8])===id;});
      var payload={oldCount:s.bucketCount.oldCount,newCount:s.bucketCount.newCount,added:s.bucketCount.added,capacity:s.bucketCount.capacity};
      if(!priorB.length){var row=[new Date(),batch,'Bucket count',String(payload.oldCount),String(payload.newCount),'Scan correction #'+cid+': '+s.reason,s.by,s.officer,id,JSON.stringify(payload)];var f2=firstEmptyRow_(ba);ba.getRange(f2,1,1,row.length).setValues([row.map(function(x,i){return i===0||i===9?x:kitchenSafe_(x);})]);ba.getRange(f2,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');}
      kitchenEditBucketCountApply_(ss,batch,payload,id,s.by,'Scan correction #'+cid+': '+s.reason,new Date());
    }
    if(ch.entryDate&&hit){
      var other=all.some(function(r){return String(r[2])==='CREATE-BUCKET'&&kitchenBase_(r[3])===batch&&s.targets.every(function(t){return Number(t.id)!==Number(r[19]);})&&kitchenData_(r).split!==true;});
      if(!other)br.getRange(hit,5).setValue(Utilities.parseDate(s.neu.entryDate,'America/Chicago','yyyy-MM-dd'));
    }
  }
  if(a==='BOTTLING-DONE'||a==='SHIP'||a==='RETURN-TO-STOCK') {
    var oq=Number(s.cur.qty)||0,nq=Number(s.neu.qty)||0,sign=a==='SHIP'?-1:1,list=[];
    if(a==='BOTTLING-DONE'&&s.newCode!==s.oldCode){if(oq)list.push({lot:oldLot,change:-oq});if(nq)list.push({lot:lot,change:nq});}
    else if(nq!==oq)list.push({lot:lot,change:sign*(nq-oq)});
    kitchenCorrStock_(ss,id,list,'CORRECTION '+a+' #'+s.entry);
  }
  if(a==='BOTTLING-DONE'&&(ch.dateCode||s.newCode!==s.oldCode)) {
    var lots=ss.getSheetByName(KITCHEN.lots);
    if(lots){
      var eff=kitchenEffectiveRows_(ss,all),stillOld=eff.some(function(r){return String(r[2])==='BOTTLING-DONE'&&Number(r[19])!==s.entry&&String(r[3])===s.oldCode&&kitchenData_(r).dateCode===s.cur.dateCode;});
      var lr=kitchenRows_(lots,5);
      if(!stillOld)lr.forEach(function(r,i){if(String(r[0])===s.cur.dateCode&&String(r[3])===s.oldCode&&String(r[4]).toUpperCase()!=='VOIDED')lots.getRange(i+2,5).setValue('VOIDED');});
      var parts=s.newCode.split('-'),have=kitchenRows_(lots,5).some(function(r){return String(r[0])===s.neu.dateCode&&String(r[3])===s.newCode&&String(r[4]).toUpperCase()!=='VOIDED';});
      if(!have)lots.getRange(firstEmptyRow_(lots),1,1,4).setValues([[kitchenSafe_(s.neu.dateCode),parts[1],parts[2],s.newCode]]);
    }
  }
}

/** READ-ONLY. The date a label should carry: the event date from the log (received / made / bottled / carton made), after any correction.
 *  Returns '' when nothing is recorded; the label then says PRINTED with today's date. */
function kitchenLabelEventDate_(ss,code,type,cache) {
  try {
    if(!cache.eff){var vs=kitchenVoidSet_(ss);cache.eff=kitchenLogRows_(ss).filter(function(r){return !kitchenIsVoided_(vs,r);});}
    var rows=cache.eff,iso=/^\d{4}-\d{2}-\d{2}$/,i,r;
    function dateOf(r){var s=String(kitchenData_(r).entryDate||'');return iso.test(s)?s:kitchenCorrYmd_(r[0]);}
    if(type==='INGLOT'||type==='PKGLOT') {
      for(i=0;i<rows.length;i++){r=rows[i];if((String(r[2])==='RECEIVE'||String(r[2])==='RECEIVE-PACKAGING')&&String(r[3])===code){var d1=dateOf(r);if(d1)return d1;}}
      var sh=ss.getSheetByName(type==='INGLOT'?CFG.ing:CFG.pkg),hit=sh?findInCol_(sh,1,code):0;
      return hit?kitchenCorrYmd_(sh.getRange(hit,3).getValue()):'';
    }
    if(type==='BATCH') {
      for(i=0;i<rows.length;i++){r=rows[i];if(String(r[2])==='CREATE-BUCKET'&&String(r[13])===code&&kitchenData_(r).split!==true){var d2=dateOf(r);if(d2)return d2;}}
      var bsh=ss.getSheetByName(CFG.batches),bh=bsh?findInCol_(bsh,1,code):0;
      return bh?kitchenCorrYmd_(bsh.getRange(bh,5).getValue()):'';
    }
    if(type==='FINISHED') {
      for(i=rows.length-1;i>=0;i--){r=rows[i];if(String(r[2])==='BOTTLING-DONE'&&String(r[3])===code){var d3=dateOf(r);if(d3)return d3;}}
      return '';
    }
    if(type==='CARTON'||type==='COPACK') {
      for(i=0;i<rows.length;i++){r=rows[i];if(String(r[3])===code){var d4=dateOf(r);if(d4)return d4;}}
      return '';
    }
  } catch(e) {}
  return '';
}
