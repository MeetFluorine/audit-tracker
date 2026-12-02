// Parsing, normalisation and matching engine (no DOM access)
const NOSER=new Set(['','-','--','NULL','N/A','NA','NONE','NIL']);
const norm=v=>String(v==null?'':v).normalize('NFKC').replace(/[\u200B-\u200D\u2060\uFEFF]/g,'').replace(/\u00A0/g,' ').replace(/\s+/g,' ').trim().toUpperCase();
const hasSer=s=>!NOSER.has(s);
// Rebuild logical audit rows from positioned PDF text. Rows are vertically centred on the S.No, so every
// text item is assigned to the nearest S.No; columns are identified by x position (layout of the i360 report).
// Column centres read from the report's own header row, so the parser adapts to any page width / zoom the i360 PDF was
// printed at. Returns null when the header row is not on the page (then the fixed legacy positions are used).
function colLayout(items){
 // Header words are matched by whole word, not by whole text item. The native i360 PDF emits
 // separate items ("No", "Description", "Serial", "Number", "Code", "Non"), but a Chrome
 // print-to-PDF merges them ("No.", "Item Description", "Serial Number", "Item Code",
 // "Non SR") — exact matching returned null for every page of such a file, which made the
 // parser fall back to fixed positions and find zero rows. Matching by word keeps both
 // layouts working; a merged item already spans its column, so its centre is used directly.
 // OCR (line-level boxes) merges harder still — "ItemDescription", "Quantity|QualityUOM" —
 // so split camelCase boundaries BEFORE upper-casing, and treat any non-alphanumeric as
 // a word separator. Data values are never matched this way, only header words.
 const words=i=>i.s.replace(/([a-z])([A-Z])/g,'$1 $2').toUpperCase().replace(/[^A-Z0-9 ]/g,' ').split(/\s+/).filter(Boolean);
 const has=(i,t)=>words(i).includes(t);
 const w=i=>i.w||0,mid=i=>i.x+w(i)/2,span=(a,b)=>(Math.min(a.x,b.x)+Math.max(a.x+w(a),b.x+w(b)))/2;
 const q=items.filter(i=>has(i,'QUANTITY'))[0];if(!q)return null;
 const band=a=>a.filter(i=>Math.abs(i.y-q.y)<35);
 // Pick the band item CLOSEST to the header baseline (q.y), not the first in pdf.js
 // order: on the A4 print the meta block ("Auditor Mobile Number:", y 699) sits within
 // 35pt of the header row (y 670) and precedes the real "Number" header in the stream,
 // so first-match picked the meta line and span(Serial, Number) returned null.
 const one=t=>band(items.filter(i=>has(i,t))).sort((a,b)=>(Math.abs(a.y-q.y)-Math.abs(b.y-q.y))||(a.x-b.x))[0];
 const leftOf=(t,ref)=>band(items.filter(i=>has(i,t))).filter(i=>i.x<ref.x).sort((x,y)=>y.x-x.x)[0];
 const no=band(items.filter(i=>has(i,'NO'))).sort((x,y)=>x.x-y.x)[0];
 const aud=one('AUDIT'),dat=one('DATE'),dsc=one('DESCRIPTION'),mod=one('MODEL'),ser=one('SERIAL'),num=one('NUMBER'),cod=one('CODE'),non=one('NON'),qual=one('QUALITY'),uom=one('UOM'),prod=one('PRODUCT'),cat=one('CATEGORY');
 if(![no,aud,dat,dsc,ser,num,cod,non,qual,uom,prod,cat].every(Boolean))return null;
 // Merged items ("Item Description", "Serial Number", "Item Code") already span the column;
 // split headers need the neighbouring word ("Item" left of "Description"/"Code",
 // "Number" right of "Serial") to form the same span.
 const dI=leftOf('ITEM',dsc),cI=leftOf('ITEM',cod);
 const descC=has(dsc,'ITEM')?mid(dsc):(dI?span(dI,dsc):null);
 const serC=has(ser,'NUMBER')?mid(ser):span(ser,num);
 const codeC=has(cod,'ITEM')?mid(cod):(cI?span(cI,cod):null);
 if(![descC,serC,codeC].every(v=>v!==null&&v!==undefined))return null;
 // A print variant may have NO Model column at all (Chrome print-to-PDF of the i360
 // report, e.g. Channapatna Dec 2026: S.No | Audit Date | Item Description | Serial
 // Number | Item Code | SR/Non SR | Quantity | Quality | UOM | Product Category).
 // The only "Model" words are then inside descriptions ("Model:Wifi..."), a row or
 // more below the header and left of the description centre. Accept a Model header
 // only when its word sits on the header baseline and between the Description and
 // Serial centres; otherwise build the layout without a Model column. (Verified
 // 2 Dec 2026: the Channapatna header has no Model word; the nearest "Model" is a
 // data word 14pt below the Quantity baseline.)
 const hasModel=!!(mod&&Math.abs(mod.y-q.y)<=8&&mid(mod)>descC&&mid(mod)<serC);
 // A mobile Chrome print merges "Quantity Quality UOM" into ONE text item. Using its
 // centre for all three columns makes the centres equal, which fails the monotonicity
 // check below and returns null — the whole file then falls back to fixed positions.
 // When several of those three words share one item, split it by word position instead:
 // the word's centre within the item approximates its column centre well enough for the
 // midpoint boundaries between columns (verified: qty 475, quality 498, UOM 516 on A4).
 const THREE=['QUANTITY','QUALITY','UOM'];
 const wordCentre=(it,wd)=>{const idx=it.s.toUpperCase().indexOf(wd);if(idx<0||!it.w)return mid(it);return it.x+it.w*(((idx+(idx+wd.length))/2)/it.s.length)};
 const colC=(it,wd)=>THREE.filter(t=>words(it).includes(t)).length>1?wordCentre(it,wd):mid(it);
 const c=hasModel?[mid(no),span(aud,dat),descC,mid(mod),serC,codeC,mid(non),colC(q,'QUANTITY'),colC(qual,'QUALITY'),colC(uom,'UOM'),span(prod,cat)]
  :[mid(no),span(aud,dat),descC,serC,codeC,mid(non),colC(q,'QUANTITY'),colC(qual,'QUALITY'),colC(uom,'UOM'),span(prod,cat)];
 for(let k=1;k<c.length;k++)if(!(c[k]>c[k-1]))return null;
 return{c,modelLeft:hasModel?mod.x:null,headerY:q.y,hasModel}}
// Rebuild logical audit rows from positioned PDF text. Rows are vertically centred on the S.No, so every
// text item is assigned to the nearest S.No; columns are identified by x position (header-based layout, or the legacy fixed layout).
function pageRows(items,L,isHeaderPage){
 const w=i=>i.w||0,cx=i=>i.x+w(i)/2,hq=items.find(i=>i.s==='Quantity'),top=L&&hq?hq.y-20:1e9,snX=L?(L.c[0]+L.c[1])/2:62;
 // On the A4 print the header row sits only ~19pt above the first data row, inside
 // the 28pt nearest-row tolerance — so header words ("Item Description", "Serial
 // Number", "Quantity Quality UOM", "SR / Non SR") were merged into record 1 and
 // poisoned its type. Drop everything at/above the header baseline (minus a 10pt
 // margin for the header's second line) before anchoring rows or assigning fields.
 // ONLY on the page that actually carries the header: continuation pages have no
 // header and their top rows sit above this y — applying the cut there dropped 42
 // real rows from both test PDFs.
 const hdrCut=L&&isHeaderPage&&L.headerY!==undefined?L.headerY-10:null;
 const sn=items.filter(i=>(L?cx(i)<snX:i.x<62)&&/^\d{1,5}$/.test(i.s)&&i.y<top&&(hdrCut===null||i.y<hdrCut)),snSet=new Set(sn);
 const rows=sn.map(i=>({no:+i.s,y:i.y,c:{dt:[],d:[],m:[],s:[],k:[],t:[],q:[],l:[],u:[],p:[]}}));
 // Without a Model column the layout has 10 centres, not 11 — the 'm' slot drops
 // out and every later column shifts one place left (NM has no 'm' then).
 const NM=L&&L.hasModel===false?['sn','dt','d','s','k','t','q','l','u','p']:['sn','dt','d','m','s','k','t','q','l','u','p'];
 const colOf=i=>{if(!L){const x=i.x;return x<100?'dt':x<560?'d':x<588?'m':x<700?'s':x<770?'k':x<815?'t':x<860?'q':x<895?'l':x<920?'u':'p'}
  const c=L.c;if(i.x+w(i)<c[1]+(c[2]-c[1])*0.1)return'dt';
  let k=2;while(k<c.length-1&&cx(i)>=(c[k]+c[k+1])/2)k++;
  if(k===3&&L.hasModel!==false&&i.x+w(i)<L.modelLeft)k=2;return NM[k]};
 for(const i of items){if(snSet.has(i)||(L?(cx(i)<snX||i.y>=top||(hdrCut!==null&&i.y>=hdrCut)):i.x<62))continue;let b=null,bd=1e9;
  for(const r of rows){const d=Math.abs(r.y-i.y);if(d<bd){bd=d;b=r}}
  if(!b||bd>(L?28:20))continue;
  b.c[colOf(i)].push(i)}
 return rows.map(r=>{const j=(a,v)=>a.sort((p,q)=>v?(q.y-p.y||p.x-q.x):p.x-q.x).map(i=>i.s).join(' ').trim(),c=r.c;
  return{auditNo:r.no,date:j(c.dt,1),desc:j(c.d,1),model:j(c.m),serial:j(c.s),code:j(c.k),type:j(c.t),qty:j(c.q),quality:j(c.l),uom:j(c.u),cat:j(c.p,1)}})}
function auditFromRaw(raw){return raw.map(r=>{const t=r.type.replace(/\s+/g,' ').toUpperCase(),sr=t==='SR'?'SR':t==='NON SR'?'NON-SR':'',ser=norm(r.serial),code=norm(r.code),q=parseFloat(r.qty.replace(/,/g,''));
 const bad=!sr?'Unrecognised SR / Non SR value "'+r.type+'"':(!code||code==='-')?'Missing Item Code':isNaN(q)?'Invalid quantity "'+r.qty+'"':(sr==='SR'&&!hasSer(ser))?'SR record without serial number':'';
 return{auditNo:r.auditNo,auditDate:r.date,itemDescription:r.desc,serialNumber:hasSer(ser)?ser:'',itemCode:code,srType:sr,quantity:isNaN(q)?0:q,quality:r.quality,uom:r.uom,productCategory:r.cat,bad}})}
// pages = array of positioned text items per PDF page. Uses the header-based column layout; the legacy fixed layout is
// kept as a fallback and is preferred only when it reads the file with fewer parsing issues than the header-based one.
function auditFromPages(pages){
 let L=null,hdrPage=-1;for(let i=0;i<pages.length;i++){L=colLayout(pages[i]);if(L){hdrPage=i;break}}
 const run=l=>auditFromRaw([].concat(...pages.map((p,i)=>pageRows(p,l,i===hdrPage)))),legacy=run(null);
 if(!L)return legacy;
 const hdr=run(L),bad=r=>r.filter(x=>x.bad).length;
 // Never let an empty legacy run win on "0 parsing issues": an empty run has no issues
 // only because it found nothing. Prefer the header run whenever the legacy run found
 // nothing, and otherwise prefer fewer parsing issues (header run wins on a tie).
 if(!hdr.length)return legacy;
 if(!legacy.length)return hdr;
 return bad(hdr)<=bad(legacy)?hdr:legacy}
function stockFromWb(wb){
 const key=h=>String(h).toLowerCase().replace(/[^a-z0-9]/g,'');
 const A={itemCode:['itemcode'],itemQty:['itemqnty','itemqty','itemquantity'],itemSNo:['itemsno','itemserialno','itemserialnumber','serialnumber','serialno'],itemDescription:['itemdescription'],inventoryStatus:['inventorystatus'],itemQuality:['itemquality'],itemUom:['itemuom'],itemLotNo:['itemlotno'],location:['location'],sub:['substorename']};
 for(const name of wb.SheetNames){
  const rows=XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,raw:false,defval:''});
  for(let h=0;h<Math.min(rows.length,30);h++){
   const keys=rows[h].map(key),col={};
   for(const f in A){const i=keys.findIndex(k=>A[f].includes(k));if(i>=0)col[f]=i}
   if(col.itemCode===undefined||col.itemQty===undefined)continue;
   const g=(r,f)=>col[f]===undefined?'':String(r[col[f]]==null?'':r[col[f]]).trim();
   const recs=[],subs={};
   for(let i=h+1;i<rows.length;i++){const r=rows[i],code=norm(g(r,'itemCode')),qs=g(r,'itemQty'),sno=norm(g(r,'itemSNo'));
    if(!code&&!qs&&!hasSer(sno))continue;
    const q=parseFloat(qs.replace(/,/g,''));
    recs.push({row:i+1,itemCode:code,inventoryStatus:g(r,'inventoryStatus'),itemDescription:g(r,'itemDescription'),itemUom:g(r,'itemUom'),itemQty:isNaN(q)?0:q,itemLotNo:g(r,'itemLotNo'),itemQuality:g(r,'itemQuality'),itemSNo:hasSer(sno)?sno:'',location:g(r,'location'),bad:!code?'Missing Item_Code':isNaN(q)?'Invalid Item_Qnty "'+qs+'"':''});
    const s=g(r,'sub');if(s)subs[s]=(subs[s]||0)+1}
   const sub=Object.keys(subs).sort((a,b)=>subs[b]-subs[a])[0]||'';
   return{sheet:name,col,headers:Object.keys(col).map(f=>rows[h][col[f]]),recs,sub};
  }}
 throw new Error('Unable to identify the Item_Code and Item_Qnty columns in any sheet of this Excel file.');
}
// OCR look-alike rescue (image-only PDFs only — never for text PDFs).
// OCR misreads look-alike characters in serials (0 as O, 1 as I, 8 as B, ...).
// An OCR'd serial that is not in the stock list is corrected ONLY when a single
// character swap (or removing one extra character) yields EXACTLY ONE stock
// serial. If zero or two stock serials fit, the serial is left as read — it is
// never a guess. The original reading is kept on r.ocrFixed so the variance
// sheet can show what OCR actually read.
// The O/C pair earned its place on 1 Dec 2026: the same Channapatna serial was
// read ANKCDC... in one OCR run and ANKODC... in the next, and both "extra"
// serials resolved uniquely to stock serials only once O/C was included.
const OCR_PAIRS=[['0','O'],['1','I'],['1','L'],['5','S'],['8','B'],['2','Z'],['9','G'],['7','T'],['O','C']];
function ocrVariants(s){
 const cands=new Set();
 for(let i=0;i<s.length;i++){
  for(const[a,b]of OCR_PAIRS){
   if(s[i]===a)cands.add(s.slice(0,i)+b+s.slice(i+1));
   else if(s[i]===b)cands.add(s.slice(0,i)+a+s.slice(i+1));
  }
  cands.add(s.slice(0,i)+s.slice(i+1));
 }
 return[...cands];
}
function rescueOcrSerials(auditRecs,stockSerials){
 const set=new Set(stockSerials);let fixed=0;const notes=[];
 for(const r of auditRecs){
  if(r.srType!=='SR'||!r.serialNumber||set.has(r.serialNumber))continue;
  const hits=[...new Set(ocrVariants(r.serialNumber))].filter(v=>set.has(v));
  if(hits.length===1){const from=r.serialNumber;notes.push({from,to:hits[0]});r.serialNumber=hits[0];r.ocrFixed=from;fixed++;}
 }
 return{fixed,notes};
}
// Same look-alike rescue for item codes: OCR reads "B0HSTBYT5" as "BOHSTBYT5",
// which would otherwise show as ITEM CODE MISMATCH on serial rows and as a
// phantom EXTRA / MISSING code on quantity rows. Same rule — unique stock code
// or leave it alone. The original reading is kept on r.ocrFixedCode.
function rescueOcrCodes(auditRecs,stockCodes){
 const set=new Set(stockCodes);let fixed=0;const notes=[];
 for(const r of auditRecs){
  if(!r.itemCode||set.has(r.itemCode))continue;
  const hits=[...new Set(ocrVariants(r.itemCode))].filter(v=>set.has(v));
  if(hits.length===1){notes.push({from:r.itemCode,to:hits[0]});r.itemCode=hits[0];r.ocrFixedCode=notes[notes.length-1].from;fixed++;}
 }
 return{fixed,notes};
}
function matchAll(st,au){
 const out=[],rd=n=>Math.round(n*1e6)/1e6;
 const mk=o=>{const r=Object.assign({status:'',detail:'',type:'SR',code:'',desc:'',inv:'',sQty:0,aQty:0,qual:'',sno:'',aCode:'',aSno:'',note:''},o);r.var=r.status==='PARSING ISSUE'?0:rd(r.aQty-r.sQty);out.push(r)};
 const grp=(a,k)=>{const m=new Map();for(const r of a){const x=m.get(r[k]);x?x.push(r):m.set(r[k],[r])}return m};
 const sSR=[],sNS=[],aSR=[],aNS=[];
 for(const r of st.recs){if(r.bad)mk({status:'PARSING ISSUE',type:r.itemSNo?'SR':'NON-SR',code:r.itemCode,desc:r.itemDescription,inv:r.inventoryStatus,sQty:r.itemQty,qual:r.itemQuality,sno:r.itemSNo,note:'Stock row '+r.row+': '+r.bad});else(r.itemSNo?sSR:sNS).push(r)}
 for(const r of au.recs){if(r.bad)mk({status:'PARSING ISSUE',type:r.srType||'?',code:r.itemCode,desc:r.itemDescription,aQty:r.quantity,qual:r.quality,aSno:r.serialNumber,aCode:r.itemCode,note:'Audit S.No '+r.auditNo+': '+r.bad});else(r.srType==='SR'?aSR:aNS).push(r)}
 const sM=grp(sSR,'itemSNo'),aM=grp(aSR,'serialNumber');
 for(const r of sSR){const a=aM.get(r.itemSNo),sd=sM.get(r.itemSNo).length>1,ad=a?a.length>1:false;
  const b={type:'SR',code:r.itemCode,desc:r.itemDescription,inv:r.inventoryStatus,sQty:r.itemQty,qual:r.itemQuality,sno:r.itemSNo};
  if(!a){mk(Object.assign(b,{status:'MISSING IN AUDIT',detail:'SERIAL NOT FOUND IN AUDIT'+(sd?' (DUPLICATE SERIAL IN STOCK '+sM.get(r.itemSNo).length+'x)':'')}));continue}
  b.aSno=a[0].serialNumber;b.aCode=a[0].itemCode;b.aQty=a.reduce((t,x)=>t+x.quantity,0);
  if(a[0].ocrFixed)b.note='OCR read serial as "'+a[0].ocrFixed+'"';
  if(a[0].ocrFixedCode)b.note=(b.note?b.note+'; ':'')+'OCR read code as "'+a[0].ocrFixedCode+'"';
  if(sd||ad){b.status='DUPLICATE SERIAL';b.detail=[sd?'DUPLICATE SERIAL IN STOCK ('+sM.get(r.itemSNo).length+'x)':'',ad?'DUPLICATE SERIAL IN AUDIT ('+a.length+'x)':''].filter(Boolean).join('; ')}
  else if(a[0].itemCode!==r.itemCode){b.status='ITEM CODE MISMATCH';b.detail='SERIAL MATCH / ITEM CODE MISMATCH (stock '+r.itemCode+', audit '+a[0].itemCode+')'}
  else if(rd(b.aQty)!==rd(r.itemQty)){b.status='QUANTITY VARIANCE';b.detail='SERIAL MATCHED, QUANTITY DIFFERS'}
  else b.status='MATCHED';
  mk(b)}
 for(const r of aSR){if(sM.has(r.serialNumber))continue;const n=aM.get(r.serialNumber).length;
  mk({status:n>1?'DUPLICATE SERIAL':'EXTRA IN AUDIT',detail:n>1?'DUPLICATE SERIAL IN AUDIT ('+n+'x); NOT IN STOCK':'SERIAL NOT IN STOCK',type:'SR',code:r.itemCode,desc:r.itemDescription,aQty:r.quantity,qual:r.quality,aCode:r.itemCode,aSno:r.serialNumber})}
 const sG=grp(sNS,'itemCode'),aG=grp(aNS,'itemCode'),uq=(a,f)=>[...new Set(a.map(r=>r[f]).filter(x=>x&&x!=='-'))];
 for(const c of [...sG.keys(),...[...aG.keys()].filter(k=>!sG.has(k))]){
  const s=sG.get(c)||[],a=aG.get(c)||[],sQ=s.reduce((t,r)=>t+r.itemQty,0),aQ=a.reduce((t,r)=>t+r.quantity,0),nt=[];
  for(const[l,v]of[['description',uq(s,'itemDescription')],['quality',uq(s,'itemQuality')],['UOM',uq(s,'itemUom')],['audit UOM',uq(a,'uom')]])if(v.length>1)nt.push(l+': '+v.join(' | '));
  const note=[s.length>1?s.length+' stock rows aggregated':'',a.length>1?a.length+' audit rows aggregated':'',nt.length?'MULTIPLE ATTRIBUTE VALUES ('+nt.join('; ')+')':''].filter(Boolean).join('; ');
  const d=rd(aQ-sQ);let status,detail;
  if(!s.length){status='EXTRA IN AUDIT';detail='ONLY IN AUDIT'}else if(!a.length){status='MISSING IN AUDIT';detail='NOT FOUND IN AUDIT'}
  else if(d===0){status='MATCHED';detail=''}else{status='QUANTITY VARIANCE';detail=d<0?'SHORT IN AUDIT':'EXCESS IN AUDIT'}
  mk({status,detail,type:'NON-SR',code:c,desc:(s[0]||a[0]).itemDescription,inv:uq(s,'inventoryStatus').join(' / '),sQty:sQ,aQty:aQ,qual:(s.length?uq(s,'itemQuality'):uq(a,'quality')).join(' / '),aCode:a.length?c:'',note})}
 const R=(f)=>out.filter(f).length,nsS=sNS.reduce((t,r)=>t+r.itemQty,0),nsA=aNS.reduce((t,r)=>t+r.quantity,0);
 const sum={stockRecords:st.recs.length,auditRecords:au.recs.length,srStock:sSR.length,srAudit:aSR.length,srMatched:R(r=>r.type==='SR'&&r.status==='MATCHED'),srMissing:R(r=>r.type==='SR'&&r.status==='MISSING IN AUDIT'),srExtra:R(r=>r.type==='SR'&&r.status==='EXTRA IN AUDIT'),
  nsStockQty:rd(nsS),nsAuditQty:rd(nsA),nsVar:rd(nsA-nsS),matches:R(r=>r.status==='MATCHED'),missing:R(r=>r.status==='MISSING IN AUDIT'),extra:R(r=>r.status==='EXTRA IN AUDIT'),qtyVar:R(r=>r.status==='QUANTITY VARIANCE'),mismatch:R(r=>r.status==='ITEM CODE MISMATCH'),dup:R(r=>r.status==='DUPLICATE SERIAL'),issues:R(r=>r.status==='PARSING ISSUE'),total:R(r=>r.status!=='MATCHED'),nsCodes:sG.size+[...aG.keys()].filter(k=>!sG.has(k)).length};
 return{rows:out,sum};
}
