// OCR support for image-only (scanned / "print to image") i360 audit PDFs.
// A normal PDF has a text layer that PDF.js can read. Some PDFs only contain pictures of the text, so
// PDF.js returns nothing. For those files the pages are rendered, read with Tesseract.js (in the browser,
// nothing is uploaded) and rebuilt into the same raw rows that core.js expects.
//
// Pure functions (no DOM): ocrRows, ocrSnap. Browser part: ocrAudit.

// Column positions as a fraction of the page width (taken from the i360 audit table).
// Each column is read on its own (inside the grid lines): one wide crop confuses the OCR layout analysis.
const OCR_DEFAULT=[.0304,.0598,.1054,.5228,.5543,.6685,.7283,.774,.8152,.851,.878,.975]; // vertical grid lines of the table, as page-width fractions
// The i360 table layout differs between print drivers, so the real grid lines are detected from the page image
// (ocrGridLines) and the default above is only a fallback. 11 columns = 12 lines:
// S.No | Date | Description | Model | Serial | Item code | SR/Non SR | Qty | Quality | UOM | Category
function ocrLayout(L){L=L&&L.length===12?L:OCR_DEFAULT;const m=.0035,c=(i,j)=>[L[i]+m,L[j]-m];
 return{lines:L,cols:{serial:[L[4],L[5]],code:[L[5],L[6]],type:[L[6],L[7]],qty:[L[7],L[8]],quality:[L[8],L[9]],uom:[L[9],L[10]]},
  crops:[['serial',...c(4,5),'A'],['code',...c(5,6),'A'],['type',...c(6,7),'A'],['qty',...c(7,8),'D'],['qu',L[8]+m,L[10]-m,'A']],sn:c(0,1),desc:c(2,3)}}
// prof[x] = share of dark pixels in column x over the table body. Returns the centres of the vertical lines (page-width fractions).
function ocrGridLines(prof){const W=prof.length,g=[];
 for(let x=0;x<W;x++)if(prof[x]>.4){const l=g[g.length-1];if(l&&x-l[l.length-1]<=3)l.push(x);else g.push([x])}
 return g.map(k=>k.reduce((a,b)=>a+b,0)/k.length/W)}
// Look-alike characters that OCR often swaps. Used only to correct against the stock report.
const OCR_LOOK=['0OQDCU','1ILT7','5S','8B369GRHK','2Z','PFE','MNW'].map(s=>new Set(s));
const look=(a,b)=>a===b||OCR_LOOK.some(s=>s.has(a)&&s.has(b));

// Word = {x,y,w,h,s} in page points, y measured from the top. Page = {W,H,main,sn,desc}.
function ocrOrder(ws){const a=ws.slice().sort((p,q)=>p.y+p.h/2-(q.y+q.h/2)),lines=[];
 for(const w of a){const l=lines[lines.length-1];if(l&&Math.abs(w.y+w.h/2-l.cy)<Math.max(w.h,5)*.6){l.ws.push(w);l.cy=(l.cy*(l.ws.length-1)+w.y+w.h/2)/l.ws.length}else lines.push({cy:w.y+w.h/2,ws:[w]})}
 return[].concat(...lines.map(l=>l.ws.sort((p,q)=>p.x-q.x)))}
function ocrShape(c){c=c.replace(/[^A-Z0-9]/g,'');
 if(/^BO[A-Z0-9]/.test(c))c='B0'+c.slice(2);
 const m=c.match(/^(TNL|NET|CPE|COP|DUM|ITEQ)(.*)$/);if(m)c=m[1]+m[2].replace(/O/g,'0');
 if(/^DUM0+$/.test(c))c='DUM000000';
 return c}
function ocrQty(s){return s.toUpperCase().replace(/[OQD]/g,'0').replace(/[ILT|]/g,'1').replace(/S/g,'5').replace(/B/g,'8').replace(/[^0-9.]/g,'')}
function ocrRows(pages){const out=[];let last=0;
 for(const pg of pages){const W=pg.W,COLS=pg.cols||ocrLayout().cols,clean=s=>s.toUpperCase().replace(/[^A-Z0-9]/g,''),
  colOf=w=>{const c=(w.x+w.w/2)/W;for(const k in COLS)if(c>=COLS[k][0]&&c<COLS[k][1])return k;return null},
  words=pg.main.map(w=>Object.assign({},w,{s:clean(w.s),c:colOf(w),cy:w.y+w.h/2})).filter(w=>w.s&&w.c);
 // One anchor per row = the item-code word (every row, serialised or not, has exactly one).
 const cl=[];for(const w of words.filter(w=>(w.c==='code'||w.c==='serial')&&w.s.length>=6).sort((a,b)=>a.cy-b.cy)){
  const l=cl[cl.length-1];if(l&&Math.abs(w.cy-l.cy)<Math.max(w.h,5)*.6){l.ws.push(w);l.cy=(l.cy*(l.ws.length-1)+w.cy)/l.ws.length}else cl.push({cy:w.cy,ws:[w]})}
 const ys=cl.map(a=>a.cy),lo=i=>i?(ys[i-1]+ys[i])/2:ys.length>1?ys[0]-(ys[1]-ys[0])/2:ys[0]-20,hi=i=>i<ys.length-1?(ys[i]+ys[i+1])/2:i?ys[i]+(ys[i]-ys[i-1])/2:ys[i]+20;
 const sn=pg.sn.map(w=>({n:parseInt(ocrQty(w.s),10),cy:w.y+w.h/2})).filter(w=>!isNaN(w.n));
 cl.forEach((a,i)=>{const L=lo(i),H=hi(i),inb=w=>w.cy>=L&&w.cy<H,col=k=>ocrOrder(words.filter(w=>w.c===k&&inb(w))).map(w=>w.s),
  code=ocrShape(ocrOrder(a.ws.filter(w=>w.c==='code')).map(w=>w.s).join('')),serial=col('serial').join(''),t=col('type').join(' ');
  const type=/N/.test(t)?'NON SR':t?'SR':serial?'SR':'';
  let qty=ocrQty(col('qty').join('')),note='';
  const q2=ocrQty(ocrOrder((pg.qty2||[]).map(w=>Object.assign({},w,{cy:w.y+w.h/2})).filter(inb)).map(w=>w.s).join(''));
  // Quantity is read twice (two image scales). A dropped digit is the common slip ("41" read as "4"), so when one read
  // is a subsequence of the other the longer one wins; otherwise the first read is kept and the row is flagged.
  const sub=(a,b)=>{let i=0;for(const ch of b)if(ch===a[i])i++;return i===a.length};
  if(q2&&q2!==qty){if(!qty||sub(qty,q2))qty=q2;else if(!sub(q2,qty))note='OCR: quantity read as '+qty+' and '+q2+', please verify'}
  const cell=(pg.cell||[]).filter(c=>c.cy>=L&&c.cy<H).map(c=>ocrQty(c.s)).filter(Boolean)[0];
  if(cell&&type==='NON SR'){if(cell!==qty&&cell!==q2)note=(note?note+'; ':'')+'OCR: quantity cell read as '+cell+' (column read '+qty+')';qty=cell}
  if(type==='SR')qty='1';
  const desc=ocrOrder(pg.desc.map(w=>Object.assign({},w,{cy:w.y+w.h/2})).filter(inb)).map(w=>w.s).join(' ').replace(/\s+/g,' ').trim();
  let no=last+1;const near=sn.filter(w=>Math.abs(w.cy-a.cy)<(H-L)/2+2).sort((p,q)=>Math.abs(p.cy-a.cy)-Math.abs(q.cy-a.cy))[0];
  if(near&&near.n>last&&near.n<=last+5)no=near.n;last=no;
  out.push({auditNo:no,date:'',desc,model:'',serial,code,type,qty,quality:col('quality').join(' '),uom:col('uom').join(' '),cat:'',note,y0:L,y1:H})})}
 return out}

// Corrects OCR slips against the loaded stock report, only when it is safe:
//  - an item code that is not in stock but equals a stock code apart from look-alike characters
//  - a serial that is not in stock but equals exactly ONE unclaimed stock serial apart from look-alike characters
// Serials that stay unmatched but are close to a stock serial get a hint instead of an automatic match.
function ocrSnap(au,st){
 const lev=(a,b)=>{const d=[];for(let i=0;i<=a.length;i++){d[i]=[i];for(let j=1;j<=b.length;j++)d[i][j]=i?Math.min(d[i-1][j]+1,d[i][j-1]+1,d[i-1][j-1]+(a[i-1]===b[j-1]?0:1)):j}return d[a.length][b.length]},
 fold=s=>s.replace(/[OQD]/g,'0').replace(/[IL]/g,'1').replace(/S/g,'5').replace(/Z/g,'2').replace(/B/g,'8').replace(/G/g,'6'),
 note=(r,t)=>{r.ocrNote=r.ocrNote?r.ocrNote+'; '+t:t},
 mis=(a,b,any)=>{if(a.length!==b.length)return 99;let n=0;for(let i=0;i<a.length;i++)if(a[i]!==b[i]){if(!any&&!look(a[i],b[i]))return 99;n++}return n};
 const codes=new Set(st.recs.filter(r=>!r.bad&&r.itemCode).map(r=>r.itemCode)),serCode=new Map();
 for(const r of st.recs)if(!r.bad&&r.itemSNo&&!serCode.has(r.itemSNo))serCode.set(r.itemSNo,r.itemCode);
 const stockSer=[...serCode.keys()],recs=au.recs.map(r=>Object.assign({},r)),rev={};let fixed=0,weak=0;
 const sr=recs.filter(r=>!r.bad&&r.srType==='SR'&&r.serialNumber),claimed=new Set(sr.map(r=>r.serialNumber).filter(s=>serCode.has(s)));
 let open=sr.filter(r=>!serCode.has(r.serialNumber)),go=true;
 while(go&&open.length){go=false;
  const cand=new Map(open.map(r=>[r,stockSer.filter(s=>!claimed.has(s)&&(mis(r.serialNumber,s)<=2||(Math.abs(r.serialNumber.length-s.length)===1&&lev(r.serialNumber,s)===1)))])),use=new Map();
  for(const[r,c]of cand)if(c.length===1)use.set(c[0],(use.get(c[0])||[]).concat(r));
  for(const[s,rs]of use)if(rs.length===1){const r=rs[0];note(r,'OCR: serial read as '+r.serialNumber);r.serialNumber=s;claimed.add(s);open=open.filter(x=>x!==r);fixed++;go=true}}
 // second tier: exactly one differing / inserted / dropped character, accepted only when the pair is unique in both directions
 {const near=(a,b)=>{a=fold(a);b=fold(b);return a.length===b.length?mis(a,b,1)<=1:Math.abs(a.length-b.length)===1&&lev(a,b)===1},
   c2=new Map(open.map(r=>[r,stockSer.filter(s=>!claimed.has(s)&&near(r.serialNumber,s))])),rv=new Map();
  for(const[r,c]of c2)for(const s of c)rv.set(s,(rv.get(s)||[]).concat(r));
  for(const[r,c]of c2)if(c.length===1&&rv.get(c[0]).length===1){note(r,'OCR: serial read as '+r.serialNumber+' (1 character differs from stock serial, please verify)');r.serialNumber=c[0];claimed.add(c[0]);open=open.filter(x=>x!==r);fixed++;weak++}}
 for(const r of open){const c=stockSer.filter(s=>!claimed.has(s)).map(s=>[s,Math.min(mis(r.serialNumber,s,1),lev(fold(r.serialNumber),fold(s)))]).filter(x=>x[1]<=2).sort((a,b)=>a[1]-b[1]);
  if(c.length&&(c.length===1||c[0][1]<c[1][1])){r.hint='Possible OCR misread: similar to stock serial '+c[0][0];rev[c[0][0]]=r.serialNumber}}
 // item codes: a serial that matches stock tells the true code; every other code is only snapped when exactly one stock code is close
 for(const r of recs){if(r.bad||!r.itemCode||codes.has(r.itemCode))continue;const sc=r.srType==='SR'&&serCode.get(r.serialNumber);
  if(sc){note(r,'OCR: item code read as '+r.itemCode);r.itemCode=sc;fixed++;continue}
  const c=[...codes].filter(x=>mis(r.itemCode,x)<=2||lev(r.itemCode,x)<=1);
  if(c.length===1){note(r,'OCR: item code read as '+r.itemCode);r.itemCode=c[0];fixed++}}
 return Object.assign({},au,{recs,rev,ocrFixed:fixed,ocrWeak:weak,ocrHints:open.filter(r=>r.hint).length})}

// ---- Browser part --------------------------------------------------------------------------------------
const TESS_URL='https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';
function loadScript(src){return new Promise((ok,no)=>{const s=document.createElement('script');s.src=src;s.onload=ok;s.onerror=()=>no(new Error('Could not load the OCR library. Check the internet connection and try again.'));document.head.appendChild(s)})}
const wordsOf=d=>d.words||[].concat(...(d.blocks||[]).map(b=>[].concat(...(b.paragraphs||[]).map(p=>[].concat(...(p.lines||[]).map(l=>l.words||[]))))));
// Page render scale (4 = 288 DPI) and the extra scale applied to each column crop.
const K=4,UP=1.5,ALNUM='ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
// Reads one page: renders it, detects the table grid lines when not yet known, and
// OCRs each column crop on its own. Returns the page data plus any grid layout and
// substore found (page 1 only). One worker reads one page at a time — a worker is
// never shared by two concurrent pages, because setParameters + recognize must not
// interleave across pages.
async function ocrPage(doc,n,worker,say,LY){
 say('OCR: rendering page '+n+' of '+doc.numPages+'...');
 const page=await doc.getPage(n),v1=page.getViewport({scale:1}),vp=page.getViewport({scale:K}),cv=document.createElement('canvas');
 cv.width=Math.ceil(vp.width);cv.height=Math.ceil(vp.height);const cx=cv.getContext('2d');cx.fillStyle='#fff';cx.fillRect(0,0,cv.width,cv.height);
 await page.render({canvasContext:cx,viewport:vp}).promise;
 let sub='';
 if(!LY){ // find the table's vertical grid lines on the first page that shows a full table
  const y0=Math.floor(cv.height*.3),hh=Math.floor(cv.height*.6),d=cx.getImageData(0,y0,cv.width,hh).data,prof=new Float32Array(cv.width);
  for(let y=0;y<hh;y+=2)for(let x=0;x<cv.width;x++)if(d[(y*cv.width+x)*4]<140)prof[x]++;
  for(let x=0;x<cv.width;x++)prof[x]/=hh/2;
  const gl=ocrGridLines(prof);if(gl.length===12)LY=ocrLayout(gl)}
 const L=LY||ocrLayout(),W=v1.width,H=v1.height,read=async(f,y0,y1,wl,psm,scale)=>{
  const x0=Math.floor(f[0]*cv.width),w=Math.floor((f[1]-f[0])*cv.width),t=Math.floor(y0*cv.height),h=Math.floor((y1-y0)*cv.height),c=document.createElement('canvas');
  c.width=Math.floor(w*scale);c.height=Math.floor(h*scale);const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.imageSmoothingQuality='high';g.drawImage(cv,x0,t,w,h,0,0,c.width,c.height);
  await worker.setParameters({tessedit_pageseg_mode:psm,tessedit_char_whitelist:wl});
  const{data}=await worker.recognize(c);
  return wordsOf(data).filter(x=>x.text&&x.text.trim()).map(x=>({x:(x0+x.bbox.x0/scale)/K,y:(t+x.bbox.y0/scale)/K,w:(x.bbox.x1-x.bbox.x0)/scale/K,h:(x.bbox.y1-x.bbox.y0)/scale/K,s:x.text.trim()}))};
 let main=[];
 for(const[k,a,b,wl]of L.crops){say('OCR: page '+n+' of '+doc.numPages+', reading '+({serial:'serial numbers',code:'item codes',type:'SR / Non SR',qty:'quantity',qu:'quality and UOM'})[k]+'...');
  main=main.concat(await read([a,b],.04,.98,wl==='D'?'0123456789':ALNUM,'6',UP))}
 const qty2=await read(L.crops[3].slice(1,3),.04,.98,'0123456789','6',3);
 say('OCR: page '+n+' of '+doc.numPages+', reading S.No and description...');
 const sn=await read(L.sn,.04,.98,'0123456789','6',UP),desc=await read(L.desc,.04,.98,'','6',1);
 if(n===1){const top=await read([0,1],0,.16,'','6',1),ln=top.length?ocrOrder(top).reduce((a,w)=>{const l=a[a.length-1];if(l&&Math.abs(l.y-w.y)<6)l.t.push(w.s);else a.push({y:w.y,t:[w.s]});return a},[]):[];
  const i=ln.findIndex(l=>/substore\s*name/i.test(l.t.join(' ')));
  if(i>=0){
   // The value may sit on the same line ("Substore Name : SFX-...") or on the
   // next line — check the same line first, then the next line's last word.
   const line=ln[i].t.join(' '),m=line.match(/substore\s*name\s*:?\s*(.+)$/i),same=m&&m[1].trim()?m[1].trim().split(/\s+/).pop():'';
   if(same&&/-/.test(same))sub=same;
   else if(ln[i+1])sub=ln[i+1].t[ln[i+1].t.length-1]}}
 const pg={W,H,main,qty2,sn,desc,cols:L.cols,cell:[]};
 // Non-serialised quantities decide the shortage, so each such quantity cell is re-read on its own (single line, digits only)
 const ns=ocrRows([pg]).filter(r=>r.type==='NON SR');
 for(let i=0;i<ns.length;i++){say('OCR: page '+n+' of '+doc.numPages+', checking quantities ('+(i+1)+'/'+ns.length+')...');
  const w=await read(L.crops[3].slice(1,3),Math.max(0,ns[i].y0/H),Math.min(1,ns[i].y1/H),'0123456789','7',4);
  if(w.length)pg.cell.push({cy:(ns[i].y0+ns[i].y1)/2,s:ocrOrder(w).map(x=>x.s).join('')})}
 cv.width=cv.height=0;page.cleanup();
 return{n,pg,LY,sub}}
async function ocrAudit(doc,say){
 if(!window.Tesseract){say('Loading OCR engine...');await loadScript(TESS_URL)}
 // OCR is CPU-bound and one page takes 60-90s, so read the pages in parallel with
 // up to 3 workers (one per CPU core, capped at 3). Page 1 goes first so its
 // detected grid lines are shared with the other pages; the remaining pages are
 // read in batches of 3 (one page per worker, never shared), then reassembled
 // in page order.
 const nW=Math.min(3,doc.numPages,navigator.hardwareConcurrency||3),workers=[];
 try{
  for(let i=0;i<nW;i++)workers.push(await Tesseract.createWorker('eng'));
  const first=await ocrPage(doc,1,workers[0],say,null);
  const LY=first.LY,pages=[first.pg];let done=1;
  say('OCR: page 1 of '+doc.numPages+' done ('+done+' of '+doc.numPages+' pages)...');
  for(let s=2;s<=doc.numPages;s+=nW){
   const batch=await Promise.all(Array.from({length:Math.min(nW,doc.numPages-s+1)},(_,i)=>ocrPage(doc,s+i,workers[i],say,LY)));
   batch.sort((a,b)=>a.n-b.n);
   for(const r of batch){pages.push(r.pg);done++;say('OCR: '+done+' of '+doc.numPages+' pages done...')}}
  return{raw:ocrRows(pages),sub:first.sub}
 }finally{for(const w of workers)await w.terminate()}}
