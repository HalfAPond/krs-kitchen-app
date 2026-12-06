/** Receiving-document uploads and read-only Gmail matching. Gmail is never used by deployment. */
var RECEIVE_COL={reference:36,fileId:37,driveLink:38,status:39,emailMatch:40,bestBy:41,lastEdit:42,voided:43,lotFromPhoto:44,lotPhotoFileId:45,lotPhotoLink:46};
var INVOICE_EMAIL={vendors:'Kitchen Invoice Vendors',days:14,maxRows:25};
function kitchenEnsureInvoiceColumns_(ss){
  [CFG.ing,CFG.pkg].forEach(function(name){
    var sh=ss.getSheetByName(name);if(!sh)return;
    ['Invoice reference','Invoice file ID','Invoice Drive link','Invoice status','Invoice email match','Best-by date','Last edit (initials, time, reason)','Voided (time, initials, reason)','Lot from photo','Lot photo file ID','Lot photo Drive link'].forEach(function(label,i){
      if(!String(sh.getRange(1,RECEIVE_COL.reference+i).getValue()).trim())sh.getRange(1,RECEIVE_COL.reference+i).setValue(label);
    });
  });
  kitchenTable_(ss,INVOICE_EMAIL.vendors,['Supplier (exact receive text)','Sender email address(es), comma separated','Active']);
}
function kitchenInvoiceRows(ss) {
  if(!ss||typeof ss.getSheetByName!=='function'){kitchenMode_(ss);ss=photoSS_();}
  kitchenEnsureInvoiceColumns_(ss);
  var out=[];
  [['ING',CFG.ing,'RECEIVE'],['PKG',CFG.pkg,'RECEIVE-PACKAGING']].forEach(function(p) {
    var sh=ss.getSheetByName(p[1]); if(!sh)return;
    kitchenRows_(sh,RECEIVE_COL.voided).forEach(function(r) {
      if(!String(r[0]))return;
      if(String(r[RECEIVE_COL.voided-1]).trim())return; // voided lots never appear in the attach / auto-match lists
      out.push({type:p[0],action:p[2],code:String(r[0]),received:r[2] instanceof Date?r[2].toISOString():String(r[2]),supplier:String(r[3]),item:String(r[4]),invoice:String(r[(p[0]==='ING'?29:9)-1]),status:String(r[RECEIVE_COL.status-1]),fileId:String(r[RECEIVE_COL.fileId-1]),driveLink:String(r[RECEIVE_COL.driveLink-1]),match:String(r[RECEIVE_COL.emailMatch-1])});
    });
  });
  return out.reverse();
}
/** Receiving weight: the scale holds the delivered goods only, so there is no container tare. A named container still works. */
function kitchenReceiveWeight_(ss,input) {
  var c=String((input&&input.container)||'').trim();
  if(!c||(c==='NONE'&&tareFor_(ss,c)===null)){
    var n=kitchenPositive_(input.gross,'Gross weight'),u=String(input.unit||'lb').toLowerCase();
    if(!Object.prototype.hasOwnProperty.call(UNIT_TO_LB,u))throw new Error('Weight only: lb, oz, g or kg.');
    var g=round_(n*UNIT_TO_LB[u]);if(!(g>0))throw new Error('Weight must be more than zero.');
    return {gross:g,tare:0,net:g,container:'',entered:n+' '+u};
  }
  return kitchenWeight_(ss,input);
}
function kitchenWriteInvoiceForLot_(ss,type,lot,info) {
  kitchenEnsureInvoiceColumns_(ss);
  var h=photoLotRow_(ss,type,lot);if(!h.row)return;
  h.sh.getRange(h.row,RECEIVE_COL.fileId).setValue(kitchenSafe_(info.fileId||''));
  h.sh.getRange(h.row,RECEIVE_COL.driveLink).setValue(kitchenSafe_(info.url||info.driveLink||''));
  h.sh.getRange(h.row,RECEIVE_COL.status).setValue(kitchenSafe_(info.status||''));
  h.sh.getRange(h.row,RECEIVE_COL.emailMatch).setValue(kitchenSafe_(info.match||''));
}
function kitchenInvoiceReference_(data){return String(data.supplier||'')+(data.invoice?' / '+data.invoice:'');}
function kitchenReceiveFiles_(ss,lot,kind) {
  return photoAttRows_(ss).filter(function(r){return String(r[ATT.lot-1])===lot&&String(r[ATT.kind-1])===kind&&/^(SAVED|LINKED)$/.test(String(r[ATT.status-1]));}).map(function(r){return {fileId:String(r[ATT.fileId-1]),url:String(r[ATT.url-1]),name:String(r[ATT.name-1])};});
}
/** Upload once, before a lot number exists. Only a file ID goes through the small idempotent receipt plan. */
function kitchenStageDocument(o) {
  o=o||{};kitchenMode_(o);var id=kitchenText_(o.requestId,80);
  if(!/^[A-Za-z0-9-]{16,80}$/.test(id))throw new Error('Missing request ID. Reload the kitchen page.');
  var kind=kitchenCode_(o.kind);if(['INVOICE','PACKING-SLIP','LOT-CODE'].indexOf(kind)<0)throw new Error('Unknown receiving document.');
  var initials=kitchenCode_(o.initials);if(!/^[A-Z0-9]{1,6}$/.test(initials))throw new Error('Set your initials first.');
  var uploadId=kitchenText_(o.uploadId,80);if(uploadId&&!/^[A-Za-z0-9-]{16,80}$/.test(uploadId))throw new Error('Invalid upload ID.');
  var ss=photoSS_(),token='KSTAGE='+id+'; '+kind+(uploadId?'; KUPLOAD='+uploadId:'');
  var old=photoAttRows_(ss).filter(function(r){return String(r[ATT.status-1])==='STAGED'&&String(r[ATT.notes-1]).indexOf(token)>=0;})[0];
  if(old)return {fileId:String(old[ATT.fileId-1]),url:String(old[ATT.url-1]),folderUrl:String(old[ATT.folderUrl-1]),name:String(old[ATT.name-1]),reused:!!old.reused};
  var decoded=kitchenDecodeDocument_(o.dataUrl),folder=photoSub_(photoRoot_(ss),'Invoice Inbox');
  if(kind==='LOT-CODE'){if(decoded.mime==='application/pdf')throw new Error('Lot-code evidence must be a photo, not a PDF.');if(decoded.bytes.length>LOT_OCR.maxBytes)throw new Error('Lot-code photo is over 2 MB. Take it again.');}
  var name='INVOICE-INBOX_'+id+'_'+kind+'_'+Utilities.formatDate(new Date(),'America/Chicago','yyyyMMdd-HHmmss')+'.'+decoded.ext;
  var file=folder.createFile(Utilities.newBlob(decoded.bytes,decoded.mime,name));
  file.setDescription('KRS receiving document for '+id+'; supplier '+String(o.supplier||'')+'; reference '+String(o.invoice||'')+'.');
  photoAppend_(ss,photoRow_({rtype:'INBOX',lot:'STAGED-'+id,kind:kind,inv:kitchenText_(o.invoice),supplier:kitchenText_(o.supplier),status:'STAGED',name:name,url:file.getUrl(),fileId:file.getId(),folderUrl:folder.getUrl(),initials:initials,notes:token}));
  return {fileId:file.getId(),url:file.getUrl(),folderUrl:folder.getUrl(),name:name};
}
function kitchenValidateInvoiceFile_(ss,file,id,reused) {
  var found=photoAttRows_(ss).filter(function(r){
    if(String(r[ATT.fileId-1])!==file)return false;
    return reused?/^(SAVED|LINKED)$/.test(String(r[ATT.status-1]))&&String(r[ATT.kind-1])==='INVOICE':String(r[ATT.status-1])==='STAGED'&&String(r[ATT.kind-1])==='INVOICE'&&String(r[ATT.notes-1]).indexOf('KSTAGE='+id+'; INVOICE')>=0;
  })[0];
  if(!found)throw new Error(reused?'The session invoice was not found. Take the photo again.':'The uploaded invoice was not found. Take it again.');
  var fileObj=DriveApp.getFileById(file);if(fileObj.isTrashed())throw new Error('That invoice photo is in the Drive trash.');
  return found;
}
function kitchenValidateDocument_(ss,doc,id,kind) {
  if(doc&&doc.reused===true){
    // A previously saved photo of this kind: linked by file ID only, never moved or copied.
    var prior=photoAttRows_(ss).filter(function(r){return String(r[ATT.fileId-1])===String(doc.fileId)&&String(r[ATT.kind-1])===kind&&/^(SAVED|LINKED)$/.test(String(r[ATT.status-1]));})[0];
    if(!prior)throw new Error('The earlier '+(kind==='LOT-CODE'?'lot-code':'packing-slip')+' photo was not found. Choose another or take a new one.');
    var pf=DriveApp.getFileById(String(doc.fileId));if(pf.isTrashed())throw new Error('That earlier photo is in the Drive trash.');
    return prior;
  }
  var found=photoAttRows_(ss).filter(function(r){return String(r[ATT.fileId-1])===String(doc.fileId)&&String(r[ATT.status-1])==='STAGED'&&String(r[ATT.kind-1])===kind&&String(r[ATT.notes-1]).indexOf('KSTAGE='+id+'; '+kind)>=0;})[0];
  if(!found)throw new Error('The uploaded '+(kind==='LOT-CODE'?'lot-code':'packing-slip')+' photo was not found. Take it again.');
  return found;
}
function kitchenCommitDocument_(ss,type,lot,doc,initials,id) {
  if(!doc||!doc.fileId)return;
  var rows=photoAttRows_(ss),r=doc.reused?null:rows.filter(function(x){return String(x[ATT.fileId-1])===String(doc.fileId)&&String(x[ATT.status-1])==='STAGED';})[0];
  // A reused receipt keeps its original lot folder; it is only linked, never moved or copied.
  if(!r) {
    var already=rows.filter(function(x){return String(x[ATT.fileId-1])===String(doc.fileId)&&String(x[ATT.lot-1])===lot&&String(x[ATT.kind-1])===doc.kind;})[0];
    if(already)return;
    if(!doc.reused)throw new Error('Staged receiving document not found. Attach it again.');
    r=rows.filter(function(x){return String(x[ATT.fileId-1])===String(doc.fileId)&&/^(SAVED|LINKED)$/.test(String(x[ATT.status-1]));})[0];
    if(!r)throw new Error(doc.kind==='LOT-CODE'?'The lot-code photo selected for reuse no longer exists.':'The invoice selected for reuse no longer exists.');
    if(doc.kind==='LOT-CODE'){
      photoAppend_(ss,photoRow_({rtype:type,lot:lot,kind:'LOT-CODE',page:'',inv:'',supplier:r[ATT.supplier-1],status:'LINKED',name:r[ATT.name-1],url:r[ATT.url-1],fileId:doc.fileId,folderUrl:r[ATT.folderUrl-1],initials:initials,notes:'same lot-code photo as '+r[ATT.lot-1]+'; KREQ='+id+(doc.note?'; '+String(doc.note).substring(0,200):'')}));
      return;
    }
    photoAppend_(ss,photoRow_({rtype:type,lot:lot,kind:'INVOICE',page:photoCount_(rows,lot,'INVOICE')+1,inv:r[ATT.inv-1],invDate:r[ATT.invDate-1],supplier:r[ATT.supplier-1],status:'LINKED',name:r[ATT.name-1],url:r[ATT.url-1],fileId:doc.fileId,folderUrl:r[ATT.folderUrl-1],initials:initials,notes:'same receipt as '+r[ATT.lot-1]+'; KREQ='+id}));
    kitchenWriteInvoiceForLot_(ss,type,lot,{fileId:doc.fileId,url:doc.url,status:'invoice linked',match:'Reused existing receipt'});
    return;
  }
  var folder=photoLotFolder_(ss,type,lot),file=DriveApp.getFileById(doc.fileId);
  try{file.moveTo(folder);}catch(e) {}
  photoAppend_(ss,photoRow_({rtype:type,lot:lot,kind:r[ATT.kind-1],page:r[ATT.kind-1]==='INVOICE'?photoCount_(rows,lot,'INVOICE')+1:'',inv:r[ATT.inv-1],invDate:r[ATT.invDate-1],supplier:r[ATT.supplier-1],status:'SAVED',name:r[ATT.name-1],url:file.getUrl(),fileId:doc.fileId,folderUrl:folder.getUrl(),initials:initials,notes:'committed '+id+(doc.note?'; '+String(doc.note).substring(0,200):'')}));
  if(r[ATT.kind-1]==='INVOICE') {
    if(r[ATT.inv-1])photoWriteInvoice_(ss,photoCheckLot_(lot),String(r[ATT.inv-1]),r[ATT.invDate-1],String(r[ATT.supplier-1]));
    kitchenWriteInvoiceForLot_(ss,type,lot,{fileId:doc.fileId,url:doc.url,status:'invoice linked',match:doc.reused?'Reused existing receipt':'Photo at receive'});
  }
}
/** ---- Lot-code photo reading (Drive OCR) ----
 * Needs the Drive advanced service switched on once (Services > Drive API). It uses the Drive scope DriveApp already holds,
 * so there is no new authorization prompt. Without it the photo is still saved as evidence and the lot stays typeable.
 */
var LOT_OCR={maxBytes:2*1024*1024};
var LOT_MONTHS={JAN:1,FEB:2,MAR:3,APR:4,MAY:5,JUN:6,JUL:7,AUG:8,SEP:9,OCT:10,NOV:11,DEC:12};
function kitchenOcrDigits_(s){return String(s).replace(/[OQ]/g,'0').replace(/[IL]/g,'1');}
function kitchenBestByFrom_(t) {
  var m=/\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\.?\s*([0-9OIL]{1,2})\s*[,.]?\s*((?:20)?[0-9OIL]{2})\b/.exec(t),mo,d,y;
  if(m){mo=LOT_MONTHS[m[1]];d=Number(kitchenOcrDigits_(m[2]));y=Number(kitchenOcrDigits_(m[3]));}
  else{
    m=/\b(0?[1-9]|1[0-2])\s*[\/.-]\s*(0?[1-9]|[12][0-9]|3[01])\s*[\/.-]\s*((?:20)?[0-9]{2})\b/.exec(t);
    if(!m)return '';
    mo=Number(m[1]);d=Number(m[2]);y=Number(m[3]);
  }
  if(y<100)y+=2000;
  if(!(mo>=1&&mo<=12&&d>=1&&d<=31&&y>=2000&&y<=2099))return '';
  var test=new Date(Date.UTC(y,mo-1,d));if(test.getUTCMonth()!==mo-1)return '';
  return y+'-'+('0'+mo).slice(-2)+'-'+('0'+d).slice(-2);
}
/** Pure text parser: returns {lot, candidates, bestBy}. Lot looks like A216301 11:23 or A216262 0912. */
function kitchenParseLotText_(text) {
  var raw=String(text||'').replace(/[\u2018\u2019]/g,"'").slice(0,4000),t=raw.toUpperCase().replace(/[\r\n\t]+/g,' / ').replace(/\s+/g,' ');
  var bestBy=kitchenBestByFrom_(t),year=bestBy?bestBy.substring(0,4):'',found=[],seen={};
  function add(code,time,score){
    var lot=code+(time?' '+time:'');if(seen[lot])return;seen[lot]=true;found.push({lot:lot,score:score+(time?2:0)});
  }
  var re=/\b([A-Z]{1,2})([0-9OILQ]{5,8})\b/g,m;
  while((m=re.exec(t))){
    var digits=kitchenOcrDigits_(m[2]);if((digits.match(/[0-9]/g)||[]).length<4||!/^\d+$/.test(digits))continue;
    var code=m[1]+digits,after=t.substring(re.lastIndex,re.lastIndex+14),time='',tm;
    if((tm=/^[\s\/\-]*([0-9OIL]{1,2})\s*[:.;]\s*([0-9OIL]{2})\b/.exec(after))){
      var hh=kitchenOcrDigits_(tm[1]),mm=kitchenOcrDigits_(tm[2]);
      if(Number(hh)<=24&&Number(mm)<60)time=hh+':'+mm;
    }else if((tm=/^[\s\/\-]*([0-9OIL]{4})\b/.exec(after))){
      var four=kitchenOcrDigits_(tm[1]);
      if(four!==year&&Number(four.substring(0,2))<=24&&Number(four.substring(2))<60)time=four;
    }
    add(code,time,1);
  }
  var lotWord=/\bLOT\s*(?:NO\.?|NUMBER|#)?\s*[:#]?\s*([A-Z0-9][A-Z0-9-]{3,13})\b/g;
  while((m=lotWord.exec(t))){if(/\d/.test(m[1])&&!/^(BEST|USED|DATE)/.test(m[1]))add(m[1],'',0);}
  found.sort(function(a,b){return b.score-a.score;});
  return {lot:found.length?found[0].lot:'',candidates:found.slice(0,4).map(function(x){return x.lot;}),bestBy:bestBy};
}
function kitchenOcrText_(blob) {
  if(typeof Drive==='undefined'||!Drive||!Drive.Files)return {needsService:true,error:'Photo reading is not switched on yet. The photo is saved; type the lot code. Owner: turn on Drive API under Services in Apps Script.'};
  var id='',text='',res;
  try{
    if(typeof Drive.Files.insert==='function')res=Drive.Files.insert({title:'KRS lot-code OCR temp',mimeType:blob.getContentType()},blob,{ocr:true,ocrLanguage:'en'});
    else res=Drive.Files.create({name:'KRS lot-code OCR temp',mimeType:'application/vnd.google-apps.document'},blob,{ocrLanguage:'en'});
    id=res.id;
    for(var i=0;i<4;i++){
      try{text=DocumentApp.openById(id).getBody().getText();break;}catch(e){if(i===3)throw e;Utilities.sleep(700*(i+1));}
    }
  }finally{if(id)try{DriveApp.getFileById(id).setTrashed(true);}catch(e){}}
  return {text:text};
}
/** Read a staged lot-code photo. Never throws for OCR trouble: the client keeps the photo and lets the owner type. */
function kitchenOcrLotCode(o) {
  o=o||{};kitchenMode_(o);var id=kitchenText_(o.requestId,80);
  if(!/^[A-Za-z0-9-]{16,80}$/.test(id))throw new Error('Missing request ID. Reload the kitchen page.');
  var fileId=kitchenText_(o.fileId,100),ss=photoSS_();kitchenValidateDocument_(ss,{fileId:fileId,reused:o.reused===true},id,'LOT-CODE');
  var file=DriveApp.getFileById(fileId);if(file.isTrashed())throw new Error('That lot-code photo is in the Drive trash. Take it again.');
  var blob=file.getBlob();
  if(blob.getBytes().length>LOT_OCR.maxBytes)return {ok:false,error:'Photo is over 2 MB so it cannot be read. It is saved; type the lot code or take it again.'};
  var r;try{r=kitchenOcrText_(blob);}catch(e){return {ok:false,error:'Could not read the photo ('+String(e&&e.message||e).substring(0,120)+'). It is saved; type the lot code.'};}
  if(r.needsService)return {ok:false,needsService:true,error:r.error};
  var p=kitchenParseLotText_(r.text);
  return {ok:true,lot:p.lot,candidates:p.candidates,bestBy:p.bestBy,text:String(r.text||'').replace(/\s+/g,' ').trim().substring(0,300),error:p.lot?'':'No lot code found in the photo. Try again closer, or type it.'};
}

/** ---- Receipt / invoice reading (same Drive OCR path as lot photos) ---- */
function kitchenNormName_(s){return String(s||'').toUpperCase().replace(/&/g,' AND ').replace(/[^A-Z0-9]+/g,' ').replace(/\b(THE|INC|LLC|LTD|CO|CORP|CORPORATION|COMPANY)\b/g,' ').replace(/\s+/g,' ').trim();}
function kitchenReceiptDate_(t) {
  var m=/\b(20[0-9]{2})-(0[1-9]|1[0-2])-(0[1-9]|[12][0-9]|3[01])\b/.exec(t);
  if(m)return m[1]+'-'+m[2]+'-'+m[3];
  return kitchenBestByFrom_(t);
}
/** Pure parser: returns {supplier, supplierMatched, invoice, invoiceDate, customerNo}. Never throws. Empty strings mean "not found". */
function kitchenParseReceiptText_(text,suppliers) {
  var raw=String(text||'').replace(/[\u2018\u2019]/g,"'").slice(0,8000);
  var t=raw.toUpperCase().replace(/[\r\n\t]+/g,' ').replace(/\s+/g,' ');
  var out={supplier:'',supplierMatched:false,invoice:'',invoiceDate:'',customerNo:''};
  // Supplier: a known supplier whose full normalized name (or its first distinctive word, 4+ letters) appears in the text.
  var norm=' '+kitchenNormName_(raw)+' ',best=null,list=(suppliers||[]).map(function(s){return String(s||'').trim();}).filter(function(s){return s;}).slice(0,200);
  list.forEach(function(s){
    var n=kitchenNormName_(s);if(!n)return;
    var score=0;
    if(norm.indexOf(' '+n+' ')>=0)score=100+n.length;
    else{
      var w=n.split(' ').filter(function(x){return x.length>=4;})[0];
      if(w&&norm.indexOf(' '+w+' ')>=0&&n.split(' ').length>=1&&w.length>=5)score=50+w.length;
      else if(n.length>=3&&n.length<=6&&n.indexOf(' ')<0&&norm.indexOf(' '+n+' ')>=0)score=40;
    }
    if(score&&(!best||score>best.score))best={score:score,name:s};
  });
  if(best){out.supplier=best.name;out.supplierMatched=true;}
  else{
    var lines=raw.split(/[\r\n]+/).map(function(x){return x.trim();}).filter(function(x){return x.length>=3;}).slice(0,6);
    for(var li=0;li<lines.length;li++){
      if(/\b(INC|LLC|LTD|CORP|COMPANY|FARMS?|PACKAGING|SUPPLY|SUPPLIES|FOODS?|BOTTLES?)\b/i.test(lines[li])&&!/INVOICE|PACKING|SLIP|BILL TO|SHIP TO|SOLD TO/i.test(lines[li])&&lines[li].length<=48){out.supplier=lines[li];break;}
    }
  }
  function tokenAfter(re,reject){
    var g=new RegExp(re.source,'g'),m;
    while((m=g.exec(t))){
      var v=String(m[1]||'').replace(/^[#:.\-]+|[.,;:]+$/g,'');
      if(v.length<3||v.length>20||!/[0-9]/.test(v)||/^(DATE|NO|NUMBER|TOTAL|PAGE|TERMS)$/.test(v)||(reject&&reject.test(v)))continue;
      if(/^\d{1,2}[\/.]\d{1,2}[\/.]\d{2,4}$/.test(v))continue;
      return v;
    }
    return '';
  }
  // Column layouts: all the labels come first and the values follow. Take the first number-like token after the label that is not a date.
  function looseAfter(re){
    var m=re.exec(t);if(!m)return '';
    var rest=t.substring(m.index+m[0].length,m.index+m[0].length+140),g=/\b([A-Z0-9][A-Z0-9\-]{3,19})\b/g,x;
    while((x=g.exec(rest))){var v=x[1];if(!/[0-9]/.test(v)||/^(20[0-9]{2})$/.test(v))continue;if(/^[0-9]{1,2}$/.test(v))continue;return v;}
    return '';
  }
  out.invoice=tokenAfter(/\b(?:TAX\s+)?INVOICE\s*(?:NO\.?|NUMBER|NUM\.?|#)?\s*[:#.]?\s*([A-Z0-9][A-Z0-9\-\/]{2,19})\b/)
    ||tokenAfter(/\bINV\.?\s*(?:NO\.?|NUMBER|#)?\s*[:#.]?\s*([A-Z0-9][A-Z0-9\-\/]{2,19})\b/)
    ||tokenAfter(/\b(?:SALES\s+|PURCHASE\s+|CUSTOMER\s+)?(?:ORDER|PO)\s*(?:NO\.?|NUMBER|NUM\.?|#)\s*[:#.]?\s*([A-Z0-9][A-Z0-9\-\/]{2,19})\b/)
    ||tokenAfter(/\bORDER\s*[:#]\s*([A-Z0-9][A-Z0-9\-\/]{2,19})\b/)
    ||looseAfter(/\b(?:INVOICE|INV)\s*(?:NO\.?|NUMBER|NUM\.?|#)\b/);
  out.customerNo=tokenAfter(/\b(?:CUSTOMER|CUST\.?|ACCOUNT|ACCT\.?)\s*(?:NO\.?|NUMBER|NUM\.?|ID|#)?\s*[:#.]?\s*([A-Z0-9][A-Z0-9\-]{2,19})\b/,/^(INVOICE|ORDER)$/);
  var pick='';
  var labelled=/\b(?:INVOICE|ORDER)\s+DATE\b\s*[:.]?\s*(.{0,24})/.exec(t)||/\bDATE\b\s*[:.]?\s*(.{0,24})/.exec(t);
  if(labelled)pick=kitchenReceiptDate_(labelled[1]);
  out.invoiceDate=pick||kitchenReceiptDate_(t);
  if(out.invoiceDate){var y=Number(out.invoiceDate.substring(0,4));if(y<2020||y>2099)out.invoiceDate='';}
  return out;
}
/** Read a just-uploaded (or earlier) receipt. Never throws for OCR trouble: the client keeps the photo and the owner types. */
function kitchenOcrReceipt(o) {
  o=o||{};kitchenMode_(o);var id=kitchenText_(o.requestId,80);
  if(!/^[A-Za-z0-9-]{16,80}$/.test(id))throw new Error('Missing request ID. Reload the kitchen page.');
  var fileId=kitchenText_(o.fileId,100),ss=photoSS_();
  kitchenValidateInvoiceFile_(ss,fileId,id,o.reused===true);
  var file=DriveApp.getFileById(fileId);if(file.isTrashed())return {ok:false,error:'That receipt is in the Drive trash. Take it again.'};
  var blob=file.getBlob(),mime=String(blob.getContentType()||'');
  if(blob.getBytes().length>(mime==='application/pdf'?5*1024*1024:LOT_OCR.maxBytes))return {ok:false,error:'The receipt file is too large to read automatically. It is saved; type the supplier, invoice # and date.'};
  var r;try{r=kitchenOcrText_(blob);}catch(e){return {ok:false,error:'Could not read the receipt ('+String(e&&e.message||e).substring(0,120)+'). It is saved; type the details.'};}
  if(r.needsService)return {ok:false,needsService:true,error:r.error};
  var sup=(o.suppliers&&o.suppliers.length)?o.suppliers.slice(0,200).map(function(s){return kitchenText_(s,80);}):[];
  var p=kitchenParseReceiptText_(r.text,sup);
  var found=!!(p.supplier||p.invoice||p.invoiceDate||p.customerNo);
  return {ok:true,supplier:p.supplier,supplierMatched:p.supplierMatched,invoice:p.invoice,invoiceDate:p.invoiceDate,customerNo:p.customerNo,text:String(r.text||'').replace(/\s+/g,' ').trim().substring(0,300),error:found?'':'Nothing could be read from the receipt. It is saved; type the supplier, invoice # and date.'};
}

/** ---- Reuse an earlier receipt (one Walmart receipt for several lots) ---- */
var RECEIPT_PICK={max:20};
function kitchenReceiptKnown_(rows,fileId) {
  return rows.some(function(r){return String(r[ATT.fileId-1])===fileId&&String(r[ATT.kind-1])==='INVOICE'&&/^(SAVED|LINKED)$/.test(String(r[ATT.status-1]));});
}
/** Read-only list of receipts already saved with a lot. Staged (never-saved) files are excluded. */
function kitchenReceiptEntries_(ss) {
  var rows=photoAttRows_(ss),byFile={},order=[],tz='America/Chicago';
  for(var i=rows.length-1;i>=0;i--){
    var r=rows[i];if(String(r[ATT.kind-1])!=='INVOICE'||!/^(SAVED|LINKED)$/.test(String(r[ATT.status-1])))continue;
    var fid=String(r[ATT.fileId-1]);if(!fid)continue;
    var e=byFile[fid];
    if(!e){
      var ts=r[ATT.ts-1],invDate=kitchenInvoiceDate_(r[ATT.invDate-1])||kitchenInvoiceDate_(ts);
      e=byFile[fid]={fileId:fid,url:'https://drive.google.com/file/d/'+encodeURIComponent(fid)+'/view',name:String(r[ATT.name-1]),date:invDate||(ts instanceof Date?Utilities.formatDate(ts,tz,'yyyy-MM-dd'):String(ts).substring(0,10)),vendor:String(r[ATT.supplier-1]),invoice:String(r[ATT.inv-1]),invoiceDate:invDate,customerNo:'',lots:[],pdf:/\.pdf$/i.test(String(r[ATT.name-1]))};
      order.push(fid);
    }
    var lot=String(r[ATT.lot-1]);if(/^(ING|PKG)-/.test(lot)&&e.lots.indexOf(lot)<0)e.lots.push(lot);
    if(!e.vendor&&r[ATT.supplier-1])e.vendor=String(r[ATT.supplier-1]);
    if(!e.invoice&&r[ATT.inv-1])e.invoice=String(r[ATT.inv-1]);
    if(!e.invoiceDate){var later=kitchenInvoiceDate_(r[ATT.invDate-1]);if(later)e.invoiceDate=later;}
  }
  var customers=kitchenInvoiceCustomers_(ss);
  order.forEach(function(fid){var e=byFile[fid];if(!e.customerNo&&e.invoice)e.customerNo=customers[String(e.invoice).toLowerCase()]||'';});
  // Newest receipt first; entries with no lot yet are still valid (email copies).
  return order.map(function(fid){var e=byFile[fid];e.lots=e.lots.slice(0,6);return e;});
}
function kitchenRecentReceipts(o) {
  kitchenMode_(o);
  return kitchenReceiptEntries_(photoSS_()).slice(0,RECEIPT_PICK.max);
}
/** Newest-first photos already uploaded to the app (read-only). kind INVOICE = receipts, LOT-CODE = lot-code photos. Paged for "Load more". */
var PHOTO_PICK={page:12,maxPage:24};
function kitchenRecentPhotos(o) {
  o=o||{};kitchenMode_(o);
  var kind=String(o.kind||'INVOICE');if(kind!=='INVOICE'&&kind!=='LOT-CODE')throw new Error('Unknown photo type.');
  var off=Math.max(0,Math.floor(Number(o.offset)||0)),lim=Math.min(PHOTO_PICK.maxPage,Math.max(1,Math.floor(Number(o.limit)||PHOTO_PICK.page)));
  var ss=photoSS_(),all;
  if(kind==='INVOICE')all=kitchenReceiptEntries_(ss);
  else{
    var rows=photoAttRows_(ss),seen={},tz='America/Chicago';all=[];
    for(var i=rows.length-1;i>=0;i--){
      var r=rows[i];if(String(r[ATT.kind-1])!=='LOT-CODE'||!/^(SAVED|LINKED)$/.test(String(r[ATT.status-1])))continue;
      var fid=String(r[ATT.fileId-1]);if(!fid)continue;
      var e=seen[fid];
      if(!e){var ts=r[ATT.ts-1];e=seen[fid]={fileId:fid,url:'https://drive.google.com/file/d/'+encodeURIComponent(fid)+'/view',name:String(r[ATT.name-1]),date:ts instanceof Date?Utilities.formatDate(ts,tz,'yyyy-MM-dd'):String(ts).substring(0,10),vendor:String(r[ATT.supplier-1]||''),invoice:'',lots:[],pdf:false};all.push(e);}
      var lot=String(r[ATT.lot-1]);if(/^(ING|PKG)-/.test(lot)&&e.lots.indexOf(lot)<0)e.lots.push(lot);
    }
    all.forEach(function(e){e.lots=e.lots.slice(0,4);});
  }
  return {items:all.slice(off,off+lim),hasMore:all.length>off+lim,total:all.length};
}
/** A few small thumbnails per call. Only files already saved as the requested kind can be fetched. */
function kitchenPhotoThumbs(o) {
  o=o||{};kitchenMode_(o);
  var kind=String(o.kind||'INVOICE');if(kind!=='INVOICE'&&kind!=='LOT-CODE')throw new Error('Unknown photo type.');
  var ids=(o.fileIds||[]).slice(0,4).map(function(x){return kitchenText_(x,100);}).filter(function(x){return x;});
  var rows=photoAttRows_(photoSS_()),out={};
  ids.forEach(function(fid){
    var known=rows.some(function(r){return String(r[ATT.fileId-1])===fid&&String(r[ATT.kind-1])===kind&&/^(SAVED|LINKED)$/.test(String(r[ATT.status-1]));});
    if(!known){out[fid]='';return;}
    try{
      var file=DriveApp.getFileById(fid);if(file.isTrashed()){out[fid]='';return;}
      var b=file.getThumbnail();if(!b){out[fid]='';return;}
      var bytes=b.getBytes();out[fid]=(!bytes.length||bytes.length>200*1024)?'':'data:'+(b.getContentType()||'image/png')+';base64,'+Utilities.base64Encode(bytes);
    }catch(e){out[fid]='';}
  });
  return {thumbs:out};
}
function kitchenInvoiceDate_(v) {
  if(v&&typeof v.getTime==='function'&&!isNaN(v.getTime()))return Utilities.formatDate(v,'America/Chicago','yyyy-MM-dd');
  var s=String(v==null?'':v).trim(), m=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s);
  if(m)return m[3]+'-'+('0'+m[1]).slice(-2)+'-'+('0'+m[2]).slice(-2);
  if(/^\d{4}-\d\d-\d\d/.test(s))return s.substring(0,10);
  return '';
}
function kitchenInvoiceCustomers_(ss) {
  var map={}, sh=ss.getSheetByName(CFG.log);
  if(!sh)return map;
  kitchenRows_(sh,20).forEach(function(r){
    var d=kitchenData_(r), inv=String((d&&d.invoice)||'').trim().toLowerCase(), c=String((d&&d.customerNo)||'').trim();
    if(inv&&c&&!map[inv])map[inv]=c;
  });
  return map;
}
/** Previous invoices, grouped by vendor + invoice # + invoice date. Read-only; never moves or copies files. Test mode reads TEST tabs. */
function kitchenRecentInvoices(o) {
  kitchenMode_(o);
  var ss=photoSS_(), rows=photoAttRows_(ss), customers=kitchenInvoiceCustomers_(ss);
  var groups={}, order=[], tz='America/Chicago', i, r, fid, inv, vendor, invDate, attDate, key, e, lot, kind;
  function take(g, field, val){if(val&&!g[field])g[field]=val;}
  for(i=rows.length-1;i>=0;i--){
    r=rows[i];kind=String(r[ATT.kind-1]);
    if(kind!=='INVOICE'||!/^(SAVED|LINKED)$/.test(String(r[ATT.status-1])))continue;
    fid=String(r[ATT.fileId-1]);if(!fid)continue;
    inv=String(r[ATT.inv-1]).trim();vendor=String(r[ATT.supplier-1]).trim();
    invDate=kitchenInvoiceDate_(r[ATT.invDate-1]);
    attDate=kitchenInvoiceDate_(r[ATT.ts-1]);
    key=inv?(vendor.toLowerCase()+'|'+inv.toLowerCase()+'|'+(invDate||attDate||'')):'file:'+fid;
    e=groups[key];
    if(!e){
      e=groups[key]={vendor:vendor,invoice:inv,invoiceDate:invDate||attDate||'',customerNo:customers[inv.toLowerCase()]||'',fileId:fid,url:'https://drive.google.com/file/d/'+encodeURIComponent(fid)+'/view',name:String(r[ATT.name-1]),lots:[],pdf:/\.pdf$/i.test(String(r[ATT.name-1])),date:attDate||invDate||''};
      order.push(key);
    }
    take(e,'vendor',vendor);take(e,'invoice',inv);if(!e.invoiceDate&&(invDate||attDate))e.invoiceDate=invDate||attDate;
    if(!e.customerNo&&inv)e.customerNo=customers[inv.toLowerCase()]||'';
    lot=String(r[ATT.lot-1]);if(/^(ING|PKG)-/.test(lot)&&e.lots.indexOf(lot)<0)e.lots.push(lot);
  }
  // Receive-tab invoice numbers with no attachment yet still appear so the vendor / number can be reused.
  [['ING',CFG.ing,29,30,4],['PKG',CFG.pkg,9,9,4]].forEach(function(spec){
    var sh=ss.getSheetByName(spec[1]);if(!sh)return;
    kitchenRows_(sh,Math.max(spec[2],spec[3],spec[4])).forEach(function(row){
      var invoice=String(row[spec[2]-1]||'').trim(), supp=String(row[spec[4]-1]||'').trim(), dated=spec[0]==='ING'?kitchenInvoiceDate_(row[spec[3]-1]):'', code=String(row[0]||'').trim();
      if(!invoice)return;
      var k=supp.toLowerCase()+'|'+invoice.toLowerCase()+'|'+(dated||'');
      if(!groups[k]){groups[k]={vendor:supp,invoice:invoice,invoiceDate:dated,customerNo:customers[invoice.toLowerCase()]||'',fileId:'',url:'',name:'',lots:[],pdf:false,date:dated};order.push(k);}
      var g=groups[k];take(g,'vendor',supp);if(!g.invoiceDate&&dated)g.invoiceDate=dated;
      if(/^(ING|PKG)-/.test(code)&&g.lots.indexOf(code)<0)g.lots.push(code);
    });
  });
  order.forEach(function(k){
    var g=groups[k];if(g.fileId||!g.invoice)return;
    var invKey=String(g.invoice).toLowerCase(), vend=String(g.vendor||'').toLowerCase(), hit=null, i2, o;
    for(i2=0;i2<order.length;i2++){o=groups[order[i2]];if(!o.fileId||String(o.invoice||'').toLowerCase()!==invKey)continue;if(vend&&String(o.vendor||'').toLowerCase()===vend){hit=o;break;}if(!hit)hit=o;}
    if(hit){g.fileId=hit.fileId;g.url=hit.url;g.name=hit.name;g.pdf=hit.pdf;}
  });
  return order.slice(0,40).map(function(k){var g=groups[k];g.lots=g.lots.slice(0,8);return g;});
}
/** One small thumbnail on demand. Only files already attached to a receive can be fetched. */
function kitchenReceiptThumb(o) {
  o=o||{};kitchenMode_(o);var fid=kitchenText_(o.fileId,100),ss=photoSS_();
  if(!kitchenReceiptKnown_(photoAttRows_(ss),fid))throw new Error('Unknown receipt.');
  var file=DriveApp.getFileById(fid);if(file.isTrashed())return {fileId:fid,missing:true};
  var b=null;try{b=file.getThumbnail();}catch(e){b=null;}
  if(!b)return {fileId:fid,thumb:''};
  var bytes=b.getBytes();if(!bytes.length||bytes.length>200*1024)return {fileId:fid,thumb:''};
  return {fileId:fid,thumb:'data:'+(b.getContentType()||'image/png')+';base64,'+Utilities.base64Encode(bytes)};
}
/** ---- Edit a saved receiving entry ----
 * The Scan Log is append-only and is never touched. The receiving tab (Ingredients/Packaging Received) is updated in place only after
 * every change is written to the "Receiving Edit History" tab: time, lot, field, old value, new value, reason, initials, duty officer, edit ID.
 * A change is refused if the cell changed since the edit screen was opened. Retrying the same edit ID never double-writes.
 */
var RECEIVE_EDIT={
  sheet:'Receiving Edit History',
  headers:['Edited (Central)','Lot','Type','Field','Old value','New value','Reason','Edited by (initials)','Duty officer','Edit ID','Technical value (JSON)'],
  cols:{
    ING:{item:5,supplier:4,supplierLot:6,qty:8,invoice:29,notes:16,container:10,grossLb:11,bestBy:41},
    PKG:{item:5,supplier:4,supplierLot:8,qty:10,invoice:9,notes:15,materialType:6,packSize:7,bestBy:41}
  },
  labels:{item:'Item',supplier:'Vendor',supplierLot:'Supplier lot',qty:'Quantity',invoice:'Invoice / order #',notes:'Notes',bestBy:'Best-by date',weight:'Weight',receipt:'Receipt',materialType:'Material type',packSize:'Bottle size'},
  fields:{ING:['item','supplier','supplierLot','qty','weight','bestBy','invoice','notes','receipt'],PKG:['item','supplier','supplierLot','qty','materialType','packSize','bestBy','invoice','notes','receipt']},
  units:['lb','oz','g','kg'],
  materials:['Bottle','Cap','Label','Shrink band','Box','Other'],
  sizes:['1oz','2oz','8oz','all']
};
function kitchenEditAudit_(ss) {
  var sh=kitchenTable_(ss,RECEIVE_EDIT.sheet,RECEIVE_EDIT.headers);
  return sh;
}
function kitchenEditAuditRows_(ss) {
  var sh=ss.getSheetByName(RECEIVE_EDIT.sheet);if(!sh)return [];
  return kitchenRows_(sh,RECEIVE_EDIT.headers.length);
}
function kitchenEditTime_(t){return t instanceof Date?Utilities.formatDate(t,'America/Chicago','yyyy-MM-dd HH:mm'):String(t);}
function kitchenEditCurrent_(ss,type,lot) {
  var h=photoLotRow_(ss,type,lot);if(!h.row)throw new Error('That lot is not on the receiving tab.');
  kitchenEnsureInvoiceColumns_(ss);
  var cols=RECEIVE_EDIT.cols[type],dv=h.sh.getRange(h.row,1,1,RECEIVE_COL.lastEdit).getDisplayValues()[0],raw=h.sh.getRange(h.row,1,1,RECEIVE_COL.lastEdit).getValues()[0],v={};
  Object.keys(cols).forEach(function(k){if(k!=='container'&&k!=='grossLb')v[k]=String(dv[cols[k]-1]).trim();});
  if(v.qty!=='')v.qty=String(Number(String(raw[cols.qty-1]).replace(/[^0-9.\-]/g,'')));
  // The saved notes cell ends with the machine trace (KREQ / KDATA). Show and edit only the human part; keep the trace.
  var nt=String(dv[cols.notes-1]),tk=nt.indexOf(' | KREQ='),tail=tk<0?'':nt.substring(tk);v.notes=(tk<0?nt:nt.substring(0,tk)).trim();
  var w=type==='ING'?{container:String(dv[cols.container-1]).trim(),grossLb:raw[cols.grossLb-1]===''?'':round_(Number(raw[cols.grossLb-1]))}:null;
  return {sh:h.sh,row:h.row,v:v,notesTail:tail,weight:w,receipt:{fileId:String(dv[RECEIVE_COL.fileId-1]).trim(),url:String(dv[RECEIVE_COL.driveLink-1]).trim(),status:String(dv[RECEIVE_COL.status-1]).trim()},date:dv[2],lastEdit:String(dv[RECEIVE_COL.lastEdit-1]).trim()};
}
function kitchenEditWeightText_(w){return !w||(w.container===''&&w.grossLb==='')?'none (weight skipped)':(w.container||'?')+' · '+(w.grossLb===''?'?':w.grossLb)+' lb';}
function kitchenEditFileName_(ss,fileId) {
  if(!fileId)return 'none';
  var r=photoAttRows_(ss).filter(function(x){return String(x[ATT.fileId-1])===fileId;})[0];
  return (r?String(r[ATT.name-1]):'file')+' ('+fileId+')';
}
/** READ-ONLY. Values the edit screen shows and the base values the server will compare against when saving. */
function kitchenReceiptForEdit(o) {
  o=o||{};kitchenMode_(o);var c=photoCheckLot_(kitchenCode_(o.code)),ss=photoSS_();kitchenAssertNotVoided_(ss,c.lot);var cur=kitchenEditCurrent_(ss,c.type,c.lot);
  var hist=kitchenEditAuditRows_(ss).filter(function(r){return String(r[1])===c.lot;}).slice(-12).reverse().map(function(r){return {time:kitchenEditTime_(r[0]),field:String(r[3]),oldValue:String(r[4]),newValue:String(r[5]),reason:String(r[6]),by:String(r[7]),officer:String(r[8])};});
  var att=cur.receipt.fileId?photoAttRows_(ss).filter(function(x){return String(x[ATT.fileId-1])===cur.receipt.fileId;})[0]:null;
  return {code:c.lot,type:c.type,fields:RECEIVE_EDIT.fields[c.type],values:cur.v,weight:cur.weight,weightText:c.type==='ING'?kitchenEditWeightText_(cur.weight):'',
    receipt:{fileId:cur.receipt.fileId,url:cur.receipt.fileId?'https://drive.google.com/file/d/'+encodeURIComponent(cur.receipt.fileId)+'/view':'',name:att?String(att[ATT.name-1]):(cur.receipt.fileId?'attached file':''),status:cur.receipt.status},
    date:cur.date,lastEdit:cur.lastEdit,history:hist,units:RECEIVE_EDIT.units,materials:RECEIVE_EDIT.materials,sizes:RECEIVE_EDIT.sizes};
}
function kitchenEditNorm_(field,type,raw) {
  var x,max=field==='notes'?1000:200;
  switch(field){
    case 'item':case 'supplier':x=kitchenText_(raw,max);if(!x)throw new Error(RECEIVE_EDIT.labels[field]+' cannot be empty.');return x;
    case 'supplierLot':x=kitchenText_(raw,max);if(!x){if(type==='PKG')return 'NONE / not provided';throw new Error('Supplier lot cannot be empty. If there is none, type NONE.');}return x;
    case 'invoice':case 'notes':return kitchenText_(raw,max);
    case 'qty':x=kitchenPositive_(raw,'Quantity',true);if(x>1000000)throw new Error('Quantity is too large.');return String(x);
    case 'bestBy':x=kitchenText_(raw,10);if(x&&(!/^\d{4}-\d\d-\d\d$/.test(x)||isNaN(Date.parse(x+'T00:00:00Z'))))throw new Error('Best-by date must be a real date.');return x;
    case 'materialType':x=kitchenText_(raw,40);if(RECEIVE_EDIT.materials.indexOf(x)<0)throw new Error('Choose a material type.');return x;
    case 'packSize':x=kitchenText_(raw,10);if(RECEIVE_EDIT.sizes.indexOf(x)<0)throw new Error('Choose a bottle size.');return x;
  }
  throw new Error('Unknown field.');
}
/** Turn client input into {field, nv (stored value), oldText, newText}, or null when nothing changed. */
function kitchenEditPrepare_(ss,type,cur,field,raw,id) {
  var label=RECEIVE_EDIT.labels[field];
  if(field==='weight'){
    if(type!=='ING')throw new Error('Packaging is counted, not weighed.');
    raw=raw||{};var old=cur.weight,nv;
    if(raw.skip===true){nv={skip:true,container:'',grossLb:''};if(old.container===''&&old.grossLb==='')return null;return {field:field,nv:nv,oldText:kitchenEditWeightText_(old),newText:'none (weight skipped)'};}
    var w=kitchenReceiveWeight_(ss,{gross:raw.gross,unit:raw.unit,container:raw.container});
    if(RECEIVE_EDIT.units.indexOf(String(raw.unit||'').toLowerCase())<0)throw new Error('Weight only: lb, oz, g or kg.');
    nv={skip:false,container:w.container,grossLb:w.gross};
    if(old.container===nv.container&&old.grossLb!==''&&Math.abs(old.grossLb-nv.grossLb)<0.0005)return null;
    return {field:field,nv:nv,oldText:kitchenEditWeightText_(old),newText:nv.container+' · '+nv.grossLb+' lb (entered '+w.entered+')'};
  }
  if(field==='receipt'){
    var d=raw||{},fid=kitchenText_(d.fileId,100);if(!fid)throw new Error('Choose a receipt.');
    if(fid===cur.receipt.fileId)return null;
    kitchenValidateInvoiceFile_(ss,fid,id,!!d.reused);
    return {field:field,nv:{fileId:fid,url:'https://drive.google.com/file/d/'+encodeURIComponent(fid)+'/view',reused:!!d.reused},oldText:kitchenEditFileName_(ss,cur.receipt.fileId),newText:kitchenEditFileName_(ss,fid)};
  }
  var n=kitchenEditNorm_(field,type,raw),o=cur.v[field]===undefined?'':cur.v[field];
  if(field==='qty'&&o!=='')o=String(Number(o));
  if(n===o)return null;
  return {field:field,nv:n,oldText:o,newText:n};
}
function kitchenEditApply_(ss,type,lot,cur,field,nv,id,initials) {
  var cols=RECEIVE_EDIT.cols[type],sh=cur.sh,row=cur.row;
  if(field==='weight'){sh.getRange(row,cols.container).setValue(nv.container);sh.getRange(row,cols.grossLb).setValue(nv.grossLb);return;}
  if(field==='receipt'){
    kitchenCommitDocument_(ss,type,lot,{fileId:nv.fileId,url:nv.url,kind:'INVOICE',reused:!!nv.reused},initials,id);
    kitchenWriteInvoiceForLot_(ss,type,lot,{fileId:nv.fileId,url:nv.url,status:'invoice linked',match:'Receipt replaced by edit '+id});return;
  }
  var c=sh.getRange(row,cols[field]);
  if(field==='qty')c.setValue(Number(nv));
  else if(field==='supplierLot'||field==='invoice'||field==='bestBy')c.setNumberFormat('@').setValue(kitchenSafe_(nv));
  else if(field==='notes')c.setValue(kitchenSafe_(nv)+cur.notesTail);
  else c.setValue(kitchenSafe_(nv));
}
function kitchenEditReceipt(o) {
  o=o||{};kitchenMode_(o);var id=kitchenText_(o.requestId,80);
  if(!/^[A-Za-z0-9-]{16,80}$/.test(id))throw new Error('Missing request ID. Reload the kitchen page.');
  var c=photoCheckLot_(kitchenCode_(o.code)),type=c.type,lot=c.lot;
  var initials=kitchenCode_(o.initials);if(!/^[A-Z0-9]{1,6}$/.test(initials))throw new Error('Initials are required (1-6 letters or numbers).');
  var reason=kitchenText_(o.reason,300);if(reason.length<3)throw new Error('Say why this is being changed.');
  var officer=kitchenText_(o.dutyOfficer,60);
  var lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    var ss=photoSS_();kitchenAssertNotVoided_(ss,lot);var audit=kitchenEditAudit_(ss),cur=kitchenEditCurrent_(ss,type,lot);
    var prior=kitchenEditAuditRows_(ss).filter(function(r){return String(r[9])===id;});
    var ops=[],result;
    if(prior.length){
      // Retry of an edit that was already recorded: finish applying exactly what was audited, add nothing new.
      prior.forEach(function(r){var j={};try{j=JSON.parse(String(r[10]));}catch(e){}if(j.k)kitchenEditApply_(ss,type,lot,cur,j.k,j.v,id,initials);});
      return {ok:true,already:true,count:prior.length,message:'This edit was already recorded.',changes:prior.map(function(r){return {field:String(r[3]),oldValue:String(r[4]),newValue:String(r[5])};})};
    }
    var changes=o.changes||{},base=o.base||{},allowed=RECEIVE_EDIT.fields[type];
    Object.keys(changes).forEach(function(k){if(allowed.indexOf(k)<0)throw new Error('That field cannot be edited here: '+k);});
    allowed.forEach(function(k){
      if(!changes.hasOwnProperty(k))return;
      var op=kitchenEditPrepare_(ss,type,cur,k,changes[k],id);if(!op)return;
      // Compare what the screen saw with the sheet now: never silently overwrite someone else's change.
      var curText=k==='weight'?kitchenEditWeightText_(cur.weight):k==='receipt'?cur.receipt.fileId:(cur.v[k]===undefined?'':cur.v[k]);
      if(!base.hasOwnProperty(k)||String(base[k])!==String(curText))throw new Error(RECEIVE_EDIT.labels[k]+' was changed by someone else since you opened this. Close and reopen the entry.');
      ops.push(op);
    });
    if(!ops.length)throw new Error('Nothing was changed.');
    var now=new Date(),rows=ops.map(function(op){return [now,lot,type,RECEIVE_EDIT.labels[op.field],op.oldText,op.newText,reason,initials,officer,id,JSON.stringify({k:op.field,v:op.nv})].map(function(x,i){return i===0||i===10?x:kitchenSafe_(x);});});
    var first=firstEmptyRow_(audit);
    audit.getRange(first,1,rows.length,rows[0].length).setValues(rows);audit.getRange(first,1,rows.length,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    ops.forEach(function(op){kitchenEditApply_(ss,type,lot,cur,op.field,op.nv,id,initials);});
    cur.sh.getRange(cur.row,RECEIVE_COL.lastEdit).setValue(kitchenSafe_(initials+' '+Utilities.formatDate(now,'America/Chicago','yyyy-MM-dd HH:mm')+' - '+reason.substring(0,120)));
    return {ok:true,count:ops.length,message:'Saved '+ops.length+' change'+(ops.length===1?'':'s')+' to '+lot+'. The history was recorded first.',changes:ops.map(function(op){return {field:RECEIVE_EDIT.labels[op.field],oldValue:op.oldText,newValue:op.newText};})};
  }finally{lock.releaseLock();}
}
function kitchenVendorAddresses_(ss,supplier) {
  var sh=ss.getSheetByName(INVOICE_EMAIL.vendors),out={};if(!sh)return [];
  kitchenRows_(sh,3).forEach(function(r){
    if(String(r[0]).toLowerCase()!==String(supplier).toLowerCase()||String(r[2]).toUpperCase()==='NO')return;
    String(r[1]).toLowerCase().split(',').forEach(function(a){a=a.trim();if(/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(a))out[a]=true;});
  });
  return Object.keys(out);
}
function kitchenEmailAddress_(from){var m=String(from).toLowerCase().match(/[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9.-]+/g);return m?m[0]:'';}
function kitchenEmailRefPresent_(text,ref){var escaped=String(ref).replace(/[.*+?^${}()|[\]\\]/g,'\\$&');return new RegExp('(^|[^a-z0-9])'+escaped+'([^a-z0-9]|$)','i').test(String(text));}
/** Exact sender, scoped Inbox search. Explicit invoice refs are mandatory in subject/body; no refs are review-only. */
function kitchenEmailCandidates_(row,ss) {
  var vendors=kitchenVendorAddresses_(ss,row.supplier);if(!vendors.length)return {error:'No verified sender mapping: '+row.supplier,candidates:[]};
  var ref=String(row.invoice||'').trim();
  if(!ref)return {error:'No invoice/order number: choose an email manually after review.',manualRequired:true,candidates:[]};
  var received=Date.parse(row.received)||new Date().getTime(),after=received-INVOICE_EMAIL.days*86400000,before=received+2*86400000;
  var q='in:inbox newer_than:30d ('+vendors.map(function(a){return 'from:'+a;}).join(' OR ')+') (subject:invoice OR subject:order OR subject:shipping OR subject:shipment OR subject:receipt OR subject:statement)';
  var out=[],seen={};
  GmailApp.search(q,0,100).forEach(function(thread){thread.getMessages().forEach(function(m){
    if(vendors.indexOf(kitchenEmailAddress_(m.getFrom()))<0||m.getDate().getTime()<after||m.getDate().getTime()>before||seen[m.getId()])return;
    seen[m.getId()]=true;
    if(kitchenEmailRefPresent_(m.getSubject(),ref)||kitchenEmailRefPresent_(m.getPlainBody(),ref))out.push({thread:thread,message:m,score:Math.abs(received-m.getDate().getTime())});
  });});out.sort(function(a,b){return a.score-b.score;});return {candidates:out};
}
function kitchenEmailSafe_(s){return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');}
function kitchenEmailDocuments_(ss,type,lot,candidate,ref) {
  var m=candidate.message,token='KGMAIL='+m.getId();
  var existing=photoAttRows_(ss).filter(function(r){return String(r[ATT.lot-1])===lot&&String(r[ATT.kind-1])==='INVOICE'&&String(r[ATT.notes-1]).indexOf(token)>=0;})[0];
  if(existing)return {created:0,fileId:String(existing[ATT.fileId-1]),url:String(existing[ATT.url-1])};
  var folder=photoLotFolder_(ss,type,lot),safe=String(m.getSubject()||'invoice').replace(/[^A-Za-z0-9 .#_-]/g,'').substring(0,90),files=[];
  var body=m.getBody().replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi,'').replace(/<img\b[^>]*>/gi,'');
  var html='<html><head><style>body{font:12pt Arial;max-width:700px;margin:32px}dt{font-weight:bold}dd{margin-bottom:10px;word-wrap:break-word}</style></head><body><h1>'+kitchenEmailSafe_(m.getSubject())+'</h1><dl><dt>From</dt><dd>'+kitchenEmailSafe_(m.getFrom())+'</dd><dt>To</dt><dd>'+kitchenEmailSafe_(m.getTo())+'</dd><dt>Date</dt><dd>'+m.getDate().toString()+'</dd><dt>Gmail message ID</dt><dd>'+m.getId()+'</dd></dl><hr>'+body+'</body></html>';
  var pdf=Utilities.newBlob(html,'text/html',safe+'.html').getAs('application/pdf');pdf.setName(lot+'_INVOICE-EMAIL_'+safe+'.pdf');files.push(folder.createFile(pdf));
  m.getAttachments().forEach(function(a){var n=String(a.getName()).replace(/[\/\\]/g,'_');files.push(folder.createFile(a.copyBlob().setName(lot+'_EMAIL-ATTACHMENT_'+a.getName())));});
  files.forEach(function(f,i){photoAppend_(ss,photoRow_({rtype:type,lot:lot,kind:'INVOICE',page:i+1,inv:ref||'',supplier:m.getFrom(),status:'SAVED',name:f.name,url:f.getUrl(),fileId:f.getId(),folderUrl:folder.getUrl(),initials:'EMAIL',notes:token+'; copied read-only Gmail'}));});
  return {created:files.length,fileId:files[0].getId(),url:files[0].getUrl()};
}
function kitchenInvoiceEmailProcess_(ss,onlyLot) {
  kitchenEnsureInvoiceColumns_(ss);var rows=kitchenInvoiceRows(ss).filter(function(r){return /^invoice pending/.test(r.status)&&(!onlyLot||r.code===onlyLot);}).slice(0,INVOICE_EMAIL.maxRows),result={linked:0,pending:0,errors:0,details:[]};
  rows.forEach(function(row){
    try{
      var found=kitchenEmailCandidates_(row,ss);if(found.error){result.pending++;result.details.push(row.code+': '+found.error);return;}
      if(found.candidates.length!==1){result.pending++;result.details.push(row.code+': '+(found.candidates.length?'Multiple matches; review manually.':'No exact reference match.'));return;}
      var message=found.candidates[0].message,saved=kitchenEmailDocuments_(ss,row.type,row.code,found.candidates[0],row.invoice);
      kitchenWriteInvoiceForLot_(ss,row.type,row.code,{fileId:saved.fileId,url:saved.url,status:'invoice linked',match:'Exact invoice/order reference; verify. '+message.getFrom()});
      result.linked++;result.details.push(row.code+': linked; verify.');
    }catch(e){result.errors++;result.details.push(row.code+': '+e.message);}
  });return result;
}
function kitchenInvoiceEmailScan(){var lock=LockService.getScriptLock();lock.waitLock(20000);try{return kitchenInvoiceEmailProcess_(photoSS_());}finally{lock.releaseLock();}}
function kitchenInvoiceEmailScanMenu(){var r=kitchenInvoiceEmailScan();SpreadsheetApp.getUi().alert('Linked: '+r.linked+'\nStill pending: '+r.pending+'\nErrors: '+r.errors+'\n\n'+r.details.join('\n'));}
function installInvoiceEmailTrigger(){var name='kitchenInvoiceEmailScan',exists=ScriptApp.getProjectTriggers().some(function(t){return t.getHandlerFunction()===name;});if(!exists)ScriptApp.newTrigger(name).timeBased().everyHours(1).create();SpreadsheetApp.getUi().alert(exists?'Hourly matching is already enabled.':'Hourly matching enabled. Gmail is read-only: no sending or deleting.');}
function linkSelectedInvoiceEmail(){
  var ss=SpreadsheetApp.getActive(),range=ss.getActiveRange(),sh=range.getSheet();if([CFG.ing,CFG.pkg].indexOf(sh.getName())<0||range.getRow()<2)throw new Error('Select a receive row first.');
  var code=kitchenCode_(sh.getRange(range.getRow(),1).getValue()),r=kitchenInvoiceEmailProcess_(ss,code);SpreadsheetApp.getUi().alert(r.details.join('\n')||'Already linked.');
}
function kitchenEmailReviewCandidates_(ss,lot) {
  var row=kitchenInvoiceRows(ss).filter(function(r){return r.code===lot;})[0];if(!row)throw new Error('Unknown receiving lot.');
  var vendors=kitchenVendorAddresses_(ss,row.supplier);if(!vendors.length)return {lot:lot,supplier:row.supplier,candidates:[],error:'Configure a verified vendor sender on '+INVOICE_EMAIL.vendors};
  var received=Date.parse(row.received)||new Date().getTime(),from=Utilities.formatDate(new Date(received-INVOICE_EMAIL.days*86400000),'America/Chicago','yyyy/MM/dd'),to=Utilities.formatDate(new Date(received+2*86400000),'America/Chicago','yyyy/MM/dd');
  var q='in:inbox after:'+from+' before:'+to+' ('+vendors.map(function(a){return 'from:'+a;}).join(' OR ')+') (subject:invoice OR subject:order OR subject:shipping OR subject:shipment OR subject:receipt OR subject:statement)',out=[],seen={};
  GmailApp.search(q,0,20).forEach(function(t){t.getMessages().forEach(function(m){var sender=kitchenEmailAddress_(m.getFrom());if(vendors.indexOf(sender)<0||seen[m.getId()])return;seen[m.getId()]=true;out.push({id:m.getId(),sender:sender,subject:m.getSubject(),date:m.getDate().toString()});});});
  return {lot:lot,supplier:row.supplier,candidates:out};
}
function kitchenEmailReview(o) {
  o=o||{};kitchenMode_(o);if(KMODE.test)throw new Error('Invoice-email search reads real mail and is switched off in Test mode.');var lot=kitchenCode_(o.code),c=photoCheckLot_(lot),message=kitchenText_(o.messageId,100);if(!message)return kitchenEmailReviewCandidates_(photoSS_(),lot);
  var ss=photoSS_(),row=kitchenInvoiceRows(ss).filter(function(r){return r.code===lot;})[0],vendors=kitchenVendorAddresses_(ss,row.supplier),m=GmailApp.getMessageById(message);
  if(!m||vendors.indexOf(kitchenEmailAddress_(m.getFrom()))<0)throw new Error('Sender does not match the configured vendor. Nothing saved.');
  var saved=kitchenEmailDocuments_(ss,c.type,lot,{message:m},row.invoice);
  kitchenWriteInvoiceForLot_(ss,c.type,lot,{fileId:saved.fileId,url:saved.url,status:'invoice linked',match:'Manually selected, verify. '+m.getFrom()});
  return {ok:true,message:'Selected invoice email attached to '+lot+'.'};
}
