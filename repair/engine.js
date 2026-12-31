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

/* ---------- 카톡 읽기 ----------
   지원 형식: ① PC(윈도우) "--- 2026년 12월 1일 월요일 ---" + "[이름] [오후 3:05] 내용"
   ② 안드로이드 "2026년 12월 1일 오후 3:05, 이름 : 내용"  ③ 아이폰 "2026. 12. 1. 오후 3:05, 이름 : 내용" (24시간·영어 AM/PM도)
   ④ 맥 CSV "Date,User,Message" */
const p2=n=>String(n).padStart(2,'0');
const hour=(h,ap)=>{h=+h; if(!ap) return h; const pm=/오후|PM/i.test(ap); return h%12+(pm?12:0);};
function parseCsv(text){
  const rows=[]; let row=[], f='', q=false;
  for(let i=0;i<text.length;i++){const c=text[i];
    if(q){ if(c==='"'){ if(text[i+1]==='"'){f+='"';i++;} else q=false; } else f+=c; }
    else if(c==='"') q=true; else if(c===','){row.push(f);f='';} else if(c==='\n'){row.push(f);rows.push(row);row=[];f='';} else f+=c; }
  if(f||row.length){row.push(f);rows.push(row);} return rows;
}
function parseKakao(text){
  text=String(text||'').replace(/^\uFEFF/,'').replace(/\r\n?/g,'\n');
  const out=[];
  /* ④ 맥 CSV */
  if(/^\s*"?Date"?\s*,\s*"?User"?\s*,\s*"?Message"?/i.test(text)){
    parseCsv(text).slice(1).forEach(r=>{const m=String(r[0]||'').match(/(\d{4})-(\d{1,2})-(\d{1,2})\D+(\d{1,2}):(\d{2})/); if(!m||!r[1]) return;
      out.push({day:`${m[1]}-${p2(m[2])}-${p2(m[3])}`,time:`${p2(m[4])}:${m[5]}`,who:String(r[1]).trim(),body:String(r[2]||'')});});
    return out;
  }
  const RE_HEAD=/^-{3,}\s*(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일/;                 // ① 날짜 줄
  const RE_DAYLINE=/^(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일\s*[가-힣]요일\s*$/;       // 아이폰 날짜 줄
  const RE_PC=/^\[(.+?)\]\s*\[(오전|오후|AM|PM)?\s*(\d{1,2}):(\d{2})\s*(AM|PM)?\]\s?(.*)$/i;
  const RE_MOB=/^(\d{4})\s*[년.\-\/]\s*(\d{1,2})\s*[월.\-\/]\s*(\d{1,2})\s*[일.]?\s*(?:\([^)]*\)\s*|[가-힣]요일\s*)?(오전|오후|AM|PM)?\s*(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?\s*[,，]\s*(.+?)\s:\s?(.*)$/i;
  const RE_SYS=/^(\d{4})\s*[년.\-\/]\s*(\d{1,2})\s*[월.\-\/]\s*(\d{1,2})\s*[일.]?\s*(?:[가-힣]요일\s*)?(?:(오전|오후|AM|PM)?\s*\d{1,2}:\d{2}.*)?$/i; // 시간만 있는 줄·시스템 줄
  let day=null, cur=null;
  for(const raw of text.split('\n')){
    let h=raw.match(RE_HEAD)||raw.match(RE_DAYLINE);
    if(h){day=`${h[1]}-${p2(h[2])}-${p2(h[3])}`;cur=null;continue;}
    let m=raw.match(RE_MOB);
    if(m){day=`${m[1]}-${p2(m[2])}-${p2(m[3])}`;cur={day,time:`${p2(hour(m[5],m[4]||m[7]))}:${m[6]}`,who:m[8].trim(),body:m[9]};out.push(cur);continue;}
    m=raw.match(RE_PC);
    if(m&&day){cur={day,time:`${p2(hour(m[3],m[2]||m[5]))}:${m[4]}`,who:m[1],body:m[6]};out.push(cur);continue;}
    h=raw.match(RE_SYS);
    if(h&&/^\d{4}/.test(raw)){day=`${h[1]}-${p2(h[2])}-${p2(h[3])}`;cur=null;continue;}
    if(/(초대했습니다|나갔습니다|메시지가 삭제되었습니다|들어왔습니다|내보냈습니다)\.?\s*$/.test(raw)){cur=null;continue;}
    if(cur) cur.body+='\n'+raw;
  }
  out.forEach(x=>{x.body=x.body.replace(/\s+$/,'')});
  return out;
}
/* 파일 → 글자: UTF-8(BOM 포함)·UTF-16·옛 한글(EUC-KR/CP949) 자동 */
function decodeText(buf){
  const b=new Uint8Array(buf);
  if(b[0]===0xFF&&b[1]===0xFE) return new TextDecoder('utf-16le').decode(buf);
  if(b[0]===0xFE&&b[1]===0xFF) return new TextDecoder('utf-16be').decode(buf);
  try{ return new TextDecoder('utf-8',{fatal:true}).decode(buf); }catch(e){}
  try{ return new TextDecoder('euc-kr').decode(buf); }catch(e){ return new TextDecoder('utf-8').decode(buf); }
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
/* ---------- 엑셀 저장: 원본 파일은 그대로 두고 계약 시트에 행·색·메모만 덧붙임 ----------
   (엑셀 파일 전체를 다시 만들면 엑셀이 '내용에 문제가 있습니다'라고 하는 경우가 있어서 이 방식을 씀) */
async function writeXlsx(buf,book,items,env){
  const {JSZip,DOMParser,XMLSerializer}=env;
  const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main', RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships', PR='http://schemas.openxmlformats.org/package/2006/relationships';
  const zip=await JSZip.loadAsync(buf);
  const DECL='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const parse=async path=>new DOMParser().parseFromString(await zip.file(path).async('string'),'application/xml');
  const save=(path,doc)=>{ let x=new XMLSerializer().serializeToString(doc); x=x.replace(/^<\?xml[^>]*\?>\s*/,''); zip.file(path,DECL+x,{createFolders:false}); };
  const kids=(el,name)=>Array.from(el.childNodes).filter(n=>n.nodeType===1&&(n.localName||n.nodeName.replace(/^.*:/,''))===name);
  const kid=(el,name)=>kids(el,name)[0];
  const esc=t=>String(t).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  if(!items.length) return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
  // 1) 계약 시트 파일 찾기
  const wbDoc=await parse('xl/workbook.xml');
  const sheetEl=Array.from(wbDoc.getElementsByTagNameNS(NS,'sheet')).find(s=>s.getAttribute('name')===book.mainName);
  const rid=sheetEl.getAttributeNS(RNS,'id')||sheetEl.getAttribute('r:id');
  const wbRels=await parse('xl/_rels/workbook.xml.rels');
  let target=Array.from(wbRels.getElementsByTagNameNS(PR,'Relationship')).find(r=>r.getAttribute('Id')===rid).getAttribute('Target');
  const sheetPath=target.startsWith('/')?target.slice(1):'xl/'+target.replace(/^\.\//,'');
  const sheetDir=sheetPath.replace(/[^/]+$/,''), sheetFile=sheetPath.split('/').pop(), relsPath=sheetDir+'_rels/'+sheetFile+'.rels';
  // 2) 스타일: 템플릿 행의 칸 서식을 복사하고 채우기만 노랑/빨강으로
  const st=await parse('xl/styles.xml'); const fills=st.getElementsByTagNameNS(NS,'fills')[0], xfs=st.getElementsByTagNameNS(NS,'cellXfs')[0];
  const addFill=argb=>{ const f=st.createElementNS(NS,'fill'), p=st.createElementNS(NS,'patternFill'), fg=st.createElementNS(NS,'fgColor'), bg=st.createElementNS(NS,'bgColor');
    p.setAttribute('patternType','solid'); fg.setAttribute('rgb',argb); bg.setAttribute('indexed','64'); p.appendChild(fg); p.appendChild(bg); f.appendChild(p); fills.appendChild(f);
    const n=kids(fills,'fill').length; fills.setAttribute('count',String(n)); return n-1; };
  const fillY=addFill('FFFFFF00'), fillR=addFill('FFFF0000');
  const xfList=kids(xfs,'xf'); const styleCache={};
  const styled=(s,red)=>{ const key=s+(red?'r':'y'); if(key in styleCache) return styleCache[key];
    const base=xfList[+s]||xfList[0]; const x=base.cloneNode(true); x.setAttribute('fillId',String(red?fillR:fillY)); x.setAttribute('applyFill','1');
    xfs.appendChild(x); const n=kids(xfs,'xf').length; xfs.setAttribute('count',String(n)); return styleCache[key]=n-1; };
  // 3) 시트에 행 쓰기
  const sh=await parse(sheetPath); const sheetData=sh.getElementsByTagNameNS(NS,'sheetData')[0];
  const rowEls=kids(sheetData,'row'); const rowMap={}; rowEls.forEach(r=>rowMap[+r.getAttribute('r')]=r);
  const tpl=rowMap[book.lastRow]; const tplStyle={};
  if(tpl) kids(tpl,'c').forEach(c=>{ const col=colNum(c.getAttribute('r')); tplStyle[col]=c.getAttribute('s')||'0'; });
  let droppedFormula=false; const comments=[];
  items.forEach((it,i)=>{
    const rn=book.lastRow+1+i; let row=rowMap[rn];
    if(!row){ row=sh.createElementNS(NS,'row'); row.setAttribute('r',String(rn)); row.setAttribute('spans','1:21');
      if(tpl){ ['ht','customHeight'].forEach(a=>{ if(tpl.getAttribute(a)) row.setAttribute(a,tpl.getAttribute(a)); }); }
      const after=kids(sheetData,'row').find(r=>+r.getAttribute('r')>rn); sheetData.insertBefore(row,after||null); rowMap[rn]=row; }
    kids(row,'c').forEach(c=>{ if(colNum(c.getAttribute('r'))<=21){ if(kid(c,'f')) droppedFormula=true; row.removeChild(c); } });
    const rest=kids(row,'c')[0]||null;
    toCells(it.r).forEach((v,ci)=>{ const col=ci+1, ref=colName(col)+rn, why=it.checks[col];
      const c=sh.createElementNS(NS,'c'); c.setAttribute('r',ref); c.setAttribute('s',String(styled(tplStyle[col]||'0',!!why)));
      if(v instanceof Date){ const vv=sh.createElementNS(NS,'v'); vv.appendChild(sh.createTextNode(String(Math.round((v-Date.UTC(1899,11,30))/864e5)))); c.appendChild(vv); }
      else if(typeof v==='number'){ const vv=sh.createElementNS(NS,'v'); vv.appendChild(sh.createTextNode(String(v))); c.appendChild(vv); }
      else if(v!=null&&v!==''){ c.setAttribute('t','inlineStr'); const is=sh.createElementNS(NS,'is'), t=sh.createElementNS(NS,'t'); t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve'); t.appendChild(sh.createTextNode(String(v))); is.appendChild(t); c.appendChild(is); }
      row.insertBefore(c,rest);
      if(why) comments.push({ref,row:rn-1,col:ci,text:'확인 필요: '+why}); });
  });
  const dim=sh.getElementsByTagNameNS(NS,'dimension')[0];
  if(dim){ const m=(dim.getAttribute('ref')||'').match(/^([A-Z]+\d+):([A-Z]+)(\d+)$/); const last=book.lastRow+items.length;
    if(m&&+m[3]<last) dim.setAttribute('ref',`${m[1]}:${colNum(m[2]+'1')<21?'U':m[2]}${last}`); }
  // 4) 메모
  if(comments.length){
    const ws=sh.documentElement; let legacy=kids(ws,'legacyDrawing')[0];
    let rels=zip.file(relsPath)?await parse(relsPath):new DOMParser().parseFromString(`<Relationships xmlns="${PR}"></Relationships>`,'application/xml');
    const relEls=()=>Array.from(rels.getElementsByTagNameNS(PR,'Relationship'));
    const resolve=t=>t.startsWith('/')?t.slice(1):normPath(sheetDir+t);
    let commentsPath=null, vmlPath=null;
    const ct=await parse('[Content_Types].xml'); const CT='http://schemas.openxmlformats.org/package/2006/content-types';
    if(legacy){ const lid=legacy.getAttributeNS(RNS,'id')||legacy.getAttribute('r:id');
      relEls().forEach(r=>{ if(r.getAttribute('Id')===lid) vmlPath=resolve(r.getAttribute('Target')); if(/\/comments$/.test(r.getAttribute('Type'))) commentsPath=resolve(r.getAttribute('Target')); }); }
    const files=Object.keys(zip.files);
    const vmlIds=[]; for(const f of files.filter(f=>/\.vml$/i.test(f))){ const t=await zip.file(f).async('string'); (t.match(/idmap[^>]*data="([\d,]+)"/g)||[]).forEach(m=>m.replace(/data="([\d,]+)"/,(_,d)=>d.split(',').forEach(n=>vmlIds.push(+n)))); }
    const newId=()=>'rIdK'+(relEls().length+1)+Math.floor(Math.random()*1e4);
    if(!commentsPath){ let n=1; while(zip.file(`xl/comments${n}.xml`)) n++; commentsPath=`xl/comments${n}.xml`;
      zip.file(commentsPath,DECL+`<comments xmlns="${NS}"><authors><author>지원내역서 정리기</author></authors><commentList></commentList></comments>`,{createFolders:false});
      const r=rels.createElementNS(PR,'Relationship'); r.setAttribute('Id',newId()); r.setAttribute('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'); r.setAttribute('Target','../'+commentsPath.replace(/^xl\//,'')); rels.documentElement.appendChild(r);
      const o=ct.createElementNS(CT,'Override'); o.setAttribute('PartName','/'+commentsPath); o.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml'); ct.documentElement.appendChild(o); }
    let idBase;
    if(!vmlPath){ let n=1; while(zip.file(`xl/drawings/vmlDrawing${n}.vml`)) n++; vmlPath=`xl/drawings/vmlDrawing${n}.vml`;
      const idm=(vmlIds.length?Math.max(...vmlIds):0)+1; idBase=idm*1024;
      zip.file(vmlPath,`<xml xmlns:v="urn:schemas-microsoft-com:vml"\n xmlns:o="urn:schemas-microsoft-com:office:office"\n xmlns:x="urn:schemas-microsoft-com:office:excel">\n <o:shapelayout v:ext="edit">\n  <o:idmap v:ext="edit" data="${idm}"/>\n </o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202"\n  path="m,l,21600r21600,l21600,xe">\n  <v:stroke joinstyle="miter"/>\n  <v:path gradientshapeok="t" o:connecttype="rect"/>\n </v:shapetype></xml>`,{createFolders:false});
      const rid2=newId(); const r=rels.createElementNS(PR,'Relationship'); r.setAttribute('Id',rid2); r.setAttribute('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing'); r.setAttribute('Target','../'+vmlPath.replace(/^xl\//,'')); rels.documentElement.appendChild(r);
      legacy=sh.createElementNS(NS,'legacyDrawing'); legacy.setAttributeNS(RNS,'r:id',rid2);
      const AFTER=['legacyDrawingHF','drawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'];
      const before=Array.from(ws.childNodes).find(n=>n.nodeType===1&&AFTER.includes(n.localName||n.nodeName)); ws.insertBefore(legacy,before||null);
      if(!Array.from(ct.getElementsByTagNameNS(CT,'Default')).some(d=>/^vml$/i.test(d.getAttribute('Extension')))){ const d=ct.createElementNS(CT,'Default'); d.setAttribute('Extension','vml'); d.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.vmlDrawing'); ct.documentElement.insertBefore(d,ct.documentElement.firstChild); }
    } else { const t=await zip.file(vmlPath).async('string'); const ids=(t.match(/_x0000_s(\d+)/g)||[]).map(x=>+x.slice(8)); idBase=(ids.length?Math.max(...ids):(vmlIds.length?Math.max(...vmlIds):1)*1024); }
    // 메모 본문
    const cm=await parse(commentsPath); const list=cm.getElementsByTagNameNS(NS,'commentList')[0]; const authors=cm.getElementsByTagNameNS(NS,'authors')[0];
    let aId=kids(authors,'author').findIndex(a=>a.textContent==='지원내역서 정리기'); if(aId<0){ const a=cm.createElementNS(NS,'author'); a.appendChild(cm.createTextNode('지원내역서 정리기')); authors.appendChild(a); aId=kids(authors,'author').length-1; }
    let shapes=''; comments.forEach((c,k)=>{
      const el=cm.createElementNS(NS,'comment'); el.setAttribute('ref',c.ref); el.setAttribute('authorId',String(aId)); el.setAttribute('shapeId','0');
      const tx=cm.createElementNS(NS,'text'), t=cm.createElementNS(NS,'t'); t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve'); t.appendChild(cm.createTextNode(c.text)); tx.appendChild(t); el.appendChild(tx); list.appendChild(el);
      shapes+=`<v:shape id="_x0000_s${idBase+1+k}" type="#_x0000_t202" style='position:absolute;\n  margin-left:59.25pt;margin-top:1.5pt;width:220pt;height:70pt;z-index:${k+1};\n  visibility:hidden' fillcolor="#ffffe1" o:insetmode="auto">\n  <v:fill color2="#ffffe1"/>\n  <v:shadow color="black" obscured="t"/>\n  <v:path o:connecttype="none"/>\n  <v:textbox style='mso-direction-alt:auto'>\n   <div style='text-align:left'></div>\n  </v:textbox>\n  <x:ClientData ObjectType="Note">\n   <x:MoveWithCells/>\n   <x:SizeWithCells/>\n   <x:AutoFill>False</x:AutoFill>\n   <x:Row>${c.row}</x:Row>\n   <x:Column>${c.col}</x:Column>\n  </x:ClientData>\n </v:shape>`; });
    save(commentsPath,cm);
    let vt=await zip.file(vmlPath).async('string');
    const decl={v:'urn:schemas-microsoft-com:vml',o:'urn:schemas-microsoft-com:office:office',x:'urn:schemas-microsoft-com:office:excel'};
    const rootM=vt.match(/<xml\b[^>]*>/); if(rootM){ let root=rootM[0]; for(const [p,u] of Object.entries(decl)) if(!new RegExp('xmlns:'+p+'=').test(root)) root=root.replace(/^<xml/,`<xml xmlns:${p}="${u}"`); vt=vt.replace(rootM[0],root); }
    const at=vt.lastIndexOf('</xml>'); zip.file(vmlPath,vt.slice(0,at)+shapes+vt.slice(at),{createFolders:false});
    save(relsPath,rels); save('[Content_Types].xml',ct);
  }
  // 5) 지운 칸에 수식이 있었으면 계산 순서 파일을 지워 엑셀이 다시 만들게 함
  if(droppedFormula&&zip.file('xl/calcChain.xml')){ zip.remove('xl/calcChain.xml');
    const wr=wbRels; Array.from(wr.getElementsByTagNameNS(PR,'Relationship')).filter(r=>/calcChain/.test(r.getAttribute('Type'))).forEach(r=>r.parentNode.removeChild(r)); save('xl/_rels/workbook.xml.rels',wr);
    const ct=await parse('[Content_Types].xml'); Array.from(ct.getElementsByTagName('Override')).filter(o=>/calcChain/.test(o.getAttribute('PartName'))).forEach(o=>o.parentNode.removeChild(o)); save('[Content_Types].xml',ct); }
  save('xl/styles.xml',st); save(sheetPath,sh);
  return zip.generateAsync({type:'uint8array',compression:'DEFLATE',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
/* 읽기용 사본: 메모(comments)·메모 그림(vml) 연결을 빼서 엑셀 읽기 도구가 메모 형식 때문에 멈추지 않게 함 (원본은 그대로) */
async function readableCopy(buf,JSZip){
  const zip=await JSZip.loadAsync(buf);
  for(const name of Object.keys(zip.files)){
    if(/^xl\/worksheets\/_rels\/.*\.rels$/.test(name)){
      const t=await zip.file(name).async('string');
      zip.file(name,t.replace(/<Relationship\b[^>]*Type="[^"]*\/(comments|vmlDrawing)"[^>]*\/>/g,''),{createFolders:false});
    } else if(/^xl\/worksheets\/[^/]+\.xml$/.test(name)){
      const t=await zip.file(name).async('string');
      if(/<legacyDrawing\b/.test(t)) zip.file(name,t.replace(/<legacyDrawing\b[^>]*\/>/g,''),{createFolders:false});
    }
  }
  return zip.generateAsync({type:'arraybuffer'});
}
function colNum(ref){ const m=String(ref).match(/^([A-Z]+)/); let n=0; for(const ch of m[1]) n=n*26+ch.charCodeAt(0)-64; return n; }
function colName(n){ let s=''; while(n>0){ const r=(n-1)%26; s=String.fromCharCode(65+r)+s; n=Math.floor((n-1)/26); } return s; }
function normPath(p){ const out=[]; p.split('/').forEach(x=>{ if(x==='..') out.pop(); else if(x&&x!=='.') out.push(x); }); return out.join('/'); }
function run(text,wb,since){ const book=readBook(wb); const msgs=parseKakao(text); return {book,msgs,items:enrich(extract(msgs,book,since),book)}; }
return {COLS,parseKakao,decodeText,readBook,extract,enrich,writeBook,writeXlsx,readableCopy,toCells,iso,run};
})();
if(typeof module!=='undefined') module.exports=ENGINE;
