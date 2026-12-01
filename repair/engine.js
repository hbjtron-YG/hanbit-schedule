/* 한빛 수리내역 정리 엔진 — 브라우저 안에서만 동작. 단가는 사용자가 고른 엑셀의 'Board 단가' 시트에서 읽음.
   규칙을 고칠 때는 이 파일의 RULES/TYPES/PART_FOR 부분을 수정. */
var ENGINE = (function(){
'use strict';
const COLS=['요청일','지원 날짜','호기명','S/N','세부모델','회사','부서','라인','Model','증상','조치내용','구분','교체품목','Part No','수량','가격(원)','L Hr','T Hr','L + T(원)','Total(원)','워런티 여부'];
const COL={req:1,sup:2,host:3,sn:4,sub:5,company:6,dept:7,line:8,model:9,symptom:10,action:11,part:13,partno:14,qty:15,price:16,total:20,contract:21};

/* ---------- 엑셀 읽기 ---------- */
const val=c=>{let v=c&&c.value; if(v&&typeof v==='object'&&!(v instanceof Date)){ if('result' in v) v=v.result; else if(v.richText) v=v.richText.map(t=>t.text).join(''); else if('text' in v) v=v.text; } return v;};
const str=v=>v==null?'':String(v).trim();
const iso=d=>d instanceof Date?d.toISOString().slice(0,10):'';
const findSheet=(wb,key)=>wb.worksheets.find(w=>({
  main:n=>/계약/.test(n)&&/keysight/i.test(n)&&!/워런티|대상/.test(n),
  war:n=>/워런티/.test(n), tgt:n=>/계약대상/.test(n), price:n=>/단가/.test(n), cal:n=>/calibration/i.test(n)})[key](w.name));
function readBook(wb){
  const main=findSheet(wb,'main'), war=findSheet(wb,'war'), tgt=findSheet(wb,'tgt'), pr=findSheet(wb,'price'), cal=findSheet(wb,'cal');
  if(!main||!tgt||!pr) throw new Error("엑셀에 'Keysight…계약', '계약대상', 'Board 단가' 시트가 모두 있어야 해요");
  const units={}, fallback={};
  tgt.eachRow((r,i)=>{ if(i<2) return; const h=str(val(r.getCell(2))).toUpperCase(); if(!/^[A-Z0-9]{4,9}$/.test(h)||units[h]) return;
    units[h]={company:str(val(r.getCell(3))),loc:str(val(r.getCell(4))),model:val(r.getCell(5)),sn:str(val(r.getCell(6))),contract:str(val(r.getCell(7))),sub:val(r.getCell(13)),src:'계약대상'};});
  for(const ws of [main,war].filter(Boolean)) ws.eachRow((r,i)=>{ if(i<2) return; const h=str(val(r.getCell(3))).toUpperCase(); if(!h||units[h]||fallback[h]) return;
    fallback[h]={company:str(val(r.getCell(6))),loc:str(val(r.getCell(8))),model:val(r.getCell(9)),sn:str(val(r.getCell(4))),contract:'',sub:val(r.getCell(5)),src:ws.name};});
  if(cal) cal.eachRow(r=>{ const h=str(val(r.getCell(7))).toUpperCase(); if(!h||units[h]||fallback[h]||!/^JP/.test(str(val(r.getCell(8))))) return;
    fallback[h]={company:'',loc:str(val(r.getCell(5))),model:val(r.getCell(6)),sn:str(val(r.getCell(8))),contract:'',sub:val(r.getCell(6)),src:cal.name};});
  const prices=[];
  pr.eachRow(r=>{ const name=str(val(r.getCell(2))), pn=val(r.getCell(3)), p=val(r.getCell(5));
    if(!name||!str(pn)||name==='Description'||str(pn)==='Part No') return; prices.push({name,pn,price:typeof p==='number'?p:null});});
  const existing=[]; let last=1, maxSup=null;
  const scan=(ws,tag)=>ws.eachRow((r,i)=>{ if(i<2) return; const h=str(val(r.getCell(3))).toUpperCase(); if(!h) return; if(ws===main) last=i;
    const req=val(r.getCell(1)), sup=val(r.getCell(2)); if(sup instanceof Date&&ws===main&&(!maxSup||sup>maxSup)) maxSup=sup;
    existing.push({sheet:tag,row:i,req:iso(req),sup:iso(sup),host:h,action:str(val(r.getCell(11))),kind:str(val(r.getCell(12)))});});
  scan(main,'계약'); if(war) scan(war,'워런티');
  return {units,fallback,prices,existing,lastRow:last,maxSup:iso(maxSup),mainName:main.name,hosts:Object.keys(units).concat(Object.keys(fallback)).sort((a,b)=>b.length-a.length)};
}

/* ---------- 카톡 읽기 ---------- */
function parseKakao(text){
  const out=[]; let day=null, cur=null;
  for(const raw of text.replace(/\r/g,'').split('\n')){
    const h=raw.match(/^-{5,}\s*(\d{4})년 (\d{1,2})월 (\d{1,2})일/);
    if(h){day=`${h[1]}-${h[2].padStart(2,'0')}-${h[3].padStart(2,'0')}`;cur=null;continue;}
    const m=raw.match(/^\[(.+?)\] \[(오전|오후) (\d{1,2}):(\d{2})\] ?(.*)$/);
    if(m&&day){const hh=+m[3]%12+(m[2]==='오후'?12:0);cur={day,time:`${String(hh).padStart(2,'0')}:${m[4]}`,who:m[1],body:m[5]};out.push(cur);continue;}
    if(/(초대했습니다|나갔습니다|메시지가 삭제되었습니다)\.?\s*$/.test(raw)){cur=null;continue;}
    if(cur) cur.body+='\n'+raw;
  }
  return out;
}

/* ---------- 파트 종류 ---------- */
// 순서가 중요: 위에서부터 먼저 맞는 것을 씀
const TYPES=[
  ['CABLE_IL',/INTERLOCK/],
  ['SSMU_MF',/SSMU\s*MAIN\s*FRAME|SSMU\s*MAINFRAME/],
  ['SPGU',/SPGU/],
  ['HSCMU',/HSCMU|HPCMU|HSMCU/],
  ['HRPIN',/HR\s*PIN/],
  ['HRCHUCK',/HR\s*CHUCK/],
  ['CHUCK',/CHUCK/],
  ['CMU',/CMU\s*INPUT/],
  ['IPC',/MOTHER\s*BOARD|IPC\d?\s*MAIN/],
  ['LC',/LC\s*INPUT|\bLC\s*#|\bLC\b/],
  ['RELAY',/RELAY/],
  ['ADC',/ADC/],
  ['CPU',/CPU/],
  ['AUX',/AUX/],
  ['PIN',/PIN/],
  ['HPSMU',/HPSMU/],
  ['MPSMU',/MPSMU|MSPMU|\bSMU\b/],
  ['SSMU',/SSMU/],
  ['PSMU',/PSMU/],
  ['CABLE',/CABLE/],
];
const ACTION={PSMU:'PSMU #{n} 교체',SSMU:'SSMU Module #{n} 교체',SSMU_MF:'SSMU Main frame 교체',CABLE_IL:'SSMU Interlock cable 교체',MPSMU:'MPSMU #{n} 교체',HPSMU:'HPSMU #{n} 교체',
  PIN:'Pin board #{n} 교체',HRPIN:'HR Pin board #{n} 교체',LC:'LC Input board #{n} 교체',RELAY:'Relay test board #{n} 교체',ADC:'ADC board 교체',CPU:'CPU board 교체',AUX:'AUX Module 교체',
  HSCMU:'HSCMU 교체',CHUCK:'Chuck board 교체',HRCHUCK:'HR Chuck board 교체',CMU:'CMU input board 교체',IPC:'IPC3 main board 교체',SPGU:'SPGU Main frame 교체',CABLE:'Cable 교체',UNKNOWN:'{t}'};
const family=sub=>{const s=String(sub||''); return /^P9/.test(s)?'P9000':/^407/.test(s)?'4070':'4080';};
// 파트 종류 + 장비 계열 → 단가표 이름 (11월 정답 대조로 정한 규칙)
function PART_FOR(type,fam){
  switch(type){
    case 'PSMU': return 'Per-Pin Parametric Test Unit Module';
    case 'SSMU': return 'Medium Power Shared Source Measure Unit Module';
    case 'SSMU_MF': return 'Shared Source Measure Unit Main Frame';
    case 'MPSMU': return 'MPSMU';
    case 'HPSMU': return 'HPSMU';
    case 'PIN': return fam==='4070'?'Pin board(4070)':'Standard Pin Board(4080)';
    case 'LC': return 'Low current input board';
    case 'RELAY': return fam==='4070'?'Relay test board(4070)':'Relay test board(4080)';
    case 'ADC': return fam==='4070'?'High-resolution ADC board(4070)':'High-resolution ADC board(4080)';
    case 'CPU': return fam==='4080'?'Testhead CPU board(4080)(new)':null;
    case 'AUX': return 'AUX module(Auxiliary Module)(Old)';
    case 'HSCMU': return 'HSCMU';
    case 'CHUCK': return fam==='4070'?'Chuck connection pin board(4070)':'Standard Chuck Pin Board(4080)';
    case 'CMU': return 'CMU input board';
    case 'IPC': return 'IPC3 mother board';
    case 'SPGU': return 'SPGU Mainframe';
    default: return null;
  }
}
const NEEDS_SLOT={PSMU:1,SSMU:1,MPSMU:1,HPSMU:1,PIN:1,HRPIN:1,LC:1,RELAY:1};

const RE_SUP=/(전달\s*드렸|전달드렸|교체\s*하였|교체\s*했|입고\s*하였|교체\s*후)/;
const RE_DIRECT=/(교체\s*하였|교체\s*했|입고\s*하였|교체\s*후)/;
const RE_REQ=/요청|수급/;
const isSec=who=>/sec/i.test(who);

function bodyDate(md,headerDay){ // 'M/D' → YYYY-MM-DD (연도는 메시지 날짜 기준)
  const [y,hm]=[+headerDay.slice(0,4),+headerDay.slice(5,7)]; const m=+md[0], d=+md[1];
  const yr=(m>hm+1)?y-1:(m<hm-6?y+1:y); return `${yr}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`;
}
function findHost(line,hosts){
  const U=line.toUpperCase(); let best=null, at=1e9;
  for(const h of hosts){ const i=U.indexOf(h); if(i>=0&&(i<at||(i===at&&h.length>best.length))){ const after=U[i+h.length]; if(after&&/\d/.test(after)) continue; at=i; best=h; } }
  if(best) return {host:best,rest:line.slice(at+best.length),known:true};
  const m=U.match(/\b([A-Z][A-Z0-9]{2,5}\d{2,3})(?![0-9])/); // 목록에 없는 호기 (오타 가능)
  if(m&&!/^(DIAG|SLOT|PORT|PSMU|MPSMU|SSMU|IPC\d)/.test(m[1])) return {host:m[1],rest:line.slice(m.index+m[1].length),known:false};
  return null;
}
function itemsOf(seg){ // 한 덩어리 글 → [{type, slot}]
  const U=seg.toUpperCase(); const t=TYPES.find(([,re])=>re.test(U)); const type=t?t[0]:null;
  const slots=[]; const re=/(?:SLOT|PORT|#)\s*#?\s*(\d{1,2})(?!\d)|(?:PIN|LC|SMU|PSMU|MPSMU)#\s*(\d{1,2})/g; let m;
  while((m=re.exec(U))) slots.push(+(m[1]||m[2]));
  const bare=U.match(/^\s*(\d{1,2})(?!\s*[\/매])\b/); if(!slots.length&&bare) slots.push(+bare[1]);
  return {type,slots:[...new Set(slots)]};
}
// 메시지 하나 → 항목들
function itemsFromMessage(msg,hosts,skipFuture){
  const lines=msg.body.split('\n').map(l=>skipFuture&&/드리겠|예정/.test(l)?'':l); let date=msg.day, host=null, known=true, lastType=null; const items=[];
  for(let raw of lines){
    let line=raw.trim(); if(!line) continue;
    const dm=line.match(/^(\d{1,2})\/(\d{1,2})(?!\d)\s*(.*)$/);
    if(dm){ date=bodyDate([dm[1],dm[2]],msg.day); line=dm[3].trim(); host=null; lastType=null; if(!line) continue; }
    const fh=findHost(line,hosts);
    let rest=line;
    if(fh){ host=fh.host; known=fh.known; rest=fh.rest; lastType=null; }
    if(!host) continue;
    if(/^\s*[>→]/.test(rest)) rest=rest.replace(/^\s*[>→]\s*\S+/,''); // 'A > B' 는 A로
    const segs=rest.split(/,|，/); let any=false;
    for(const s of segs){
      const it=itemsOf(s); const type=it.type||(it.slots.length?lastType:null);
      if(!type) continue; any=true; lastType=type;
      const slots=NEEDS_SLOT[type]?(it.slots.length?it.slots:[null]):[null];
      for(const n of slots) items.push({date,host,known,type,slot:n,text:raw.trim()});
    }
    if(!any&&fh&&RE_REQ.test(msg.body)&&isSec(msg.who)&&/FAIL|불량|ERR|안됨|DROP/i.test(rest))
      items.push({date,host,known,type:'UNKNOWN',slot:null,text:raw.trim()});
  }
  return items;
}
const actionOf=it=>ACTION[it.type].replace('{n}',it.slot==null?'':it.slot).replace(' # ',' ').replace('{t}',it.text);

/* ---------- 요청 ↔ 지원 짝짓기 ---------- */
function extract(msgs,book,since){
  const reqs=[], sups=[], notes=[];
  msgs.forEach((m,mi)=>{
    const sec=isSec(m.who);
    if(sec&&/(취소|보류)/.test(m.body)&&!/\d{1,2}\/\d{1,2}/.test(m.body)){ // 취소/보류 → 같은 사람의 직전 요청
      const prev=[...reqs].reverse().find(r=>r.who===m.who&&r.mi<mi); if(!prev) return;
      const group=reqs.filter(r=>r.mi===prev.mi);
      const it=itemsOf(m.body); const named=TYPES.filter(([,re])=>re.test(m.body.toUpperCase())).map(t=>t[0]);
      const lines=m.body.split('\n').map(itemsOf).filter(x=>x.type);
      group.forEach(r=>{ if(!lines.length&&!named.length) r.cancel=true; else if(lines.some(l=>l.type===r.type&&(!l.slots.length||l.slots.includes(r.slot)))) r.cancel=true; });
      return;
    }
    if(!sec&&/원상\s*복구|미사용/.test(m.body)){ const fh=findHost(m.body,book.hosts); if(fh) reqs.filter(r=>r.host===fh.host&&r.mi<mi&&!r.sup).forEach(r=>r.cancel=true); return; }
    if(sec&&RE_REQ.test(m.body)&&!RE_SUP.test(m.body)){ itemsFromMessage(m,book.hosts).forEach(it=>reqs.push({...it,who:m.who,mi,day:m.day})); return; }
    if(!sec&&RE_SUP.test(m.body)&&!/드리겠|예정/.test(m.body.split('\n').filter(l=>RE_SUP.test(l)).join(' '))){
      const direct=RE_DIRECT.test(m.body);
      itemsFromMessage(m,book.hosts,true).forEach(it=>sups.push({...it,mi,day:m.day,direct,used:false}));
    }
  });
  const rows=[];
  const fits=(r,s,strict)=>s.host===r.host&&s.type===r.type&&s.mi>r.mi&&!s.used&&(!strict||s.slot===r.slot||r.slot==null||s.slot==null);
  const near=(a,b,days)=>Math.abs(new Date(a)-new Date(b))<=days*864e5;
  const oneOff=(a,b)=>a.length===b.length&&[...a].filter((c,i)=>c!==b[i]).length===1;
  for(const s of sups) if(!s.known){ const r=reqs.find(r=>!r.cancel&&r.type===s.type&&oneOff(r.host,s.host)&&r.mi<s.mi&&near(r.day,s.day,60)); if(r){ s.typo=s.host; s.host=r.host; s.known=true; } }
  for(const r of reqs){ if(r.cancel) continue; const s=sups.find(s=>fits(r,s,true)&&near(r.day,s.day,120)); if(s){ s.used=true; r.sup=s; } }
  for(const r of reqs){ if(r.cancel||r.sup) continue; const s=sups.find(s=>fits(r,s,false)&&near(r.day,s.day,60)); if(s){ s.used=true; r.sup=s; r.slotWarn=true; } }
  const out=[];
  for(const r of reqs){
    if(r.date<since&&!(r.sup&&r.sup.date>=since)) continue;
    const checks=[];
    if(r.cancel) continue;
    if(!r.known) checks.push(['host',`'${r.host}'은(는) 계약대상 시트에 없는 호기명이에요. 오타인지 확인 필요`]);
    if(r.slotWarn) checks.push(['action',`요청은 #${r.slot}, 지원 메시지는 #${r.sup.slot}로 번호가 달라요`]);
    if(r.sup&&r.sup.typo) checks.push(['host',`지원 메시지에는 '${r.sup.typo}'로 적혀 있어 ${r.host}로 맞췄어요`]);
    if(r.type==='UNKNOWN') checks.push(['part',`어떤 파트인지 알아내지 못했어요: "${r.text}"`]);
    out.push({req:r.date,sup:r.sup?r.sup.date:null,host:r.host,type:r.type,slot:r.slot,action:actionOf(r),checks,src:r.text,order:[r.mi,out.length]});
  }
  for(const s of sups){
    if(s.used||s.date<since) continue;
    const checks=[]; if(!s.known) checks.push(['host',`'${s.host}'은(는) 계약대상 시트에 없는 호기명이에요. 오타인지 확인 필요`]);
    if(!s.direct) checks.push(['req','지원 메시지는 있는데 짝이 되는 요청 메시지를 찾지 못했어요. 요청일 확인 필요']);
    out.push({req:s.date,sup:s.date,host:s.host,type:s.type,slot:s.slot,action:actionOf(s),checks,src:s.text,order:[s.mi,0]});
  }
  // 이미 엑셀에 있는 행 빼기
  const have=book.existing.filter(e=>e.kind!=='교정');
  const norm=a=>String(a).toUpperCase().replace(/\s+/g,'').replace(/교체$/,'');
  const fresh=out.filter(o=>!have.some(e=>e.host===o.host&&norm(e.action)===norm(o.action)&&(e.req===o.req||(o.sup&&e.sup===o.sup))));
  fresh.sort((a,b)=>a.req<b.req?-1:a.req>b.req?1:(a.order[0]-b.order[0])||(a.order[1]-b.order[1]));
  return fresh;
}

/* ---------- 엑셀 정보 채우기 ---------- */
function enrich(rows,book){
  return rows.map((x,idx)=>{
    const checks={}; const put=(f,why)=>{const c=COL[f]||3; checks[c]=checks[c]?checks[c]+' / '+why:why;};
    (x.checks||[]).forEach(([f,why])=>put(f,why));
    const host=String(x.host).toUpperCase(); let u=book.units[host];
    if(!u&&book.fallback[host]){u=book.fallback[host]; put('contract',`계약대상 시트에 ${host}이(가) 없어 '${u.src}' 시트 값으로 채움. 계약/워런티 여부 확인 필요`);}
    if(!u) u={company:'',loc:'',model:'',sn:'',contract:'',sub:''};
    const partName=x.type?PART_FOR(x.type,family(u.sub)):x.part;
    const p=partName?book.prices.find(p=>p.name===partName):null;
    if(x.type&&!partName&&x.type!=='UNKNOWN') put('part','단가표에서 맞는 품목을 정하지 못했어요. 교체품목·Part No·금액 확인 필요');
    if(partName&&!p) put('part',`'${partName}'이(가) 이 엑셀의 단가표에 없어요`);
    if(p&&p.price==null) put('price','단가표에 금액이 비어 있어요');
    const sup=x.sup||null;
    if(!sup) put('sup','아직 지원("전달 드렸습니다") 메시지가 없어요 → 지원되면 날짜 입력');
    const r={req:x.req,sup,host,sn:u.sn,sub:u.sub,company:u.company,dept:sup?'EDS그룹':'',line:str(u.loc).slice(0,4),model:u.model,symptom:'Diag fail',
      action:x.action,kind:'교체',part:p?p.name:null,partno:p?p.pn:'',qty:p?1:'',price:p?p.price:null,total:p?p.price:null,contract:u.contract||'대상'};
    return {id:idx+1,src:x.src||'',r,checks};
  });
}
function toCells(r){ const d=s=>s?new Date(s+'T00:00:00Z'):null;
  return [d(r.req),d(r.sup),r.host,r.sn,r.sub,r.company,r.dept,r.line,r.model,r.symptom,r.action,r.kind,r.part,r.partno,r.qty,r.price,null,null,null,r.total,r.contract]; }
function writeBook(wb,book,items){
  const ws=wb.getWorksheet(book.mainName); const tpl=ws.getRow(book.lastRow);
  items.forEach((it,i)=>{ const row=ws.getRow(book.lastRow+1+i);
    toCells(it.r).forEach((v,ci)=>{ const c=row.getCell(ci+1), t=tpl.getCell(ci+1);
      c.value=(v===''?null:v); c.style=JSON.parse(JSON.stringify(t.style||{}));
      const why=it.checks[ci+1];
      c.fill={type:'pattern',pattern:'solid',fgColor:{argb:why?'FFFF0000':'FFFFFF00'}};
      if(why) c.note={texts:[{text:'확인 필요: '+why}]};
    }); row.commit(); });
  return wb;
}
function run(text,wb,since){ const book=readBook(wb); const msgs=parseKakao(text); return {book,msgs,items:enrich(extract(msgs,book,since),book)}; }
return {COLS,parseKakao,readBook,extract,enrich,writeBook,toCells,iso,run};
})();
if(typeof module!=='undefined') module.exports=ENGINE;
