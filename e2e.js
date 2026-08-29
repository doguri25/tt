/**
 * 국토 체력마라톤 — 엔드투엔드 실행 시뮬레이션
 * 가짜 SpreadsheetApp 위에서 Code.gs를 실제로 돌린다.
 */
const fs = require('fs');

// ── 가짜 Apps Script 런타임 ────────────────────────────
function pad(n){return String(n).padStart(2,'0')}
function fmt(d){d=new Date(d);return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`}

class Sheet {
  constructor(name){this.name=name;this.data=[]}
  getName(){return this.name}
  clear(){this.data=[];return this}
  setFrozenRows(){return this}
  getLastRow(){
    let last=0;
    this.data.forEach((row,i)=>{ if(row&&row.some(c=>c!==''&&c!=null)) last=i+1; });
    return last;
  }
  _ensure(r,c){
    while(this.data.length<r) this.data.push([]);
    for(let i=0;i<r;i++){ while(this.data[i].length<c) this.data[i].push(''); }
  }
  getRange(r,c,nr=1,nc=1){
    const sh=this;
    return {
      setValues(v){ sh._ensure(r+v.length-1, c+v[0].length-1);
        v.forEach((row,i)=>row.forEach((val,j)=>{sh.data[r-1+i][c-1+j]=val})); return this; },
      getValues(){ sh._ensure(r+nr-1,c+nc-1);
        const out=[]; for(let i=0;i<nr;i++){const row=[];
          for(let j=0;j<nc;j++) row.push(sh.data[r-1+i][c-1+j]??''); out.push(row)} return out; },
      setValue(v){ sh._ensure(r+nr-1,c+nc-1);
        for(let i=0;i<nr;i++) for(let j=0;j<nc;j++) sh.data[r-1+i][c-1+j]=v; return this; },
      clearContent(){ sh._ensure(r+nr-1,c+nc-1);
        for(let i=0;i<nr;i++) for(let j=0;j<nc;j++) sh.data[r-1+i][c-1+j]=''; return this; },
      setFontWeight(){return this}, setBackground(){return this}
    };
  }
  appendRow(row){ this.data[this.getLastRow()]=row.slice(); }
}

class SS {
  constructor(){this.sheets=[]}
  getName(){return '체력마라톤 시트'}
  getSheetByName(n){return this.sheets.find(s=>s.name===n)||null}
  insertSheet(n){const s=new Sheet(n);this.sheets.push(s);return s}
  getSheets(){return this.sheets}
  deleteSheet(s){this.sheets=this.sheets.filter(x=>x!==s)}
}

const _ss = new SS();
const _props = {};
const _external = {};   // url → {name, tabs:{name: rows}}
global.SpreadsheetApp = {
  getActiveSpreadsheet:()=>_ss, openById:()=>_ss,
  openByUrl:(url)=>{
    const e=_external[url];
    if(!e) throw new Error('no access');
    return {
      getName:()=>e.name,
      getSheets:()=>[mkSheet(e, Object.keys(e.tabs)[0])],
      getSheetByName:(n)=>e.tabs[n]?mkSheet(e,n):null
    };
  }
};
function mkSheet(e,n){
  return { getName:()=>n, getDataRange:()=>({getValues:()=>e.tabs[n]}) };
}
global.__ext = _external;
global.PropertiesService = { getScriptProperties:()=>({
  getProperty:k=>_props[k]??null, setProperty:(k,v)=>{_props[k]=v}, deleteProperty:k=>{delete _props[k]}
})};
global.LockService = { getScriptLock:()=>({tryLock:()=>true, releaseLock:()=>{}}) };
global.__ai = { solar:null, gemini:null, calls:0, last:null };
function _aiBody(sys){
  if (sys.indexOf('인사') >= 0) return '{"인사":"안녕!"}';
  if (sys.indexOf('체력 카드') >= 0)
    return '{"잘하는점":"달리기를 참 잘해요!","키우면좋은점":"몸을 펴는 활동을 늘려요.","응원문구":"오늘도 한 걸음!"}';
  return '{"종류":"회복","제목":"함께 걷는 날","문구":"오늘 한 줄이라도 쓰면 다 같이 나아가요.",' +
    '"대상활동":["걷기"],"배율":1.4,"기간일수":3,"제안이유":"기록률이 낮습니다."}';
}
global.UrlFetchApp = { fetch:(url,opt)=>{
  __ai.calls++;
  const h = (opt && opt.headers) || {};
  const payload = JSON.parse(opt.payload);
  if (url.indexOf('upstage') >= 0) {
    __ai.last = { prov:'solar', auth:h.Authorization, model:payload.model, url };
    if (h.Authorization !== 'Bearer '+__ai.solar)
      return { getResponseCode:()=>401,
        getContentText:()=>'{"error":"invalid key '+String(h.Authorization).replace('Bearer ','')+'"}' };
    if (payload.model !== 'solar-pro2')
      return { getResponseCode:()=>404, getContentText:()=>'{"error":"no such model"}' };
    const sys = payload.messages[0].content;
    return { getResponseCode:()=>200,
      getContentText:()=>JSON.stringify({choices:[{message:{content:_aiBody(sys)}}]}) };
  }
  // 제미나이
  const model = (url.match(/models\/([^:]+):/)||[])[1];
  __ai.last = { prov:'gemini', key:h['x-goog-api-key'], model, url };
  if (url.indexOf('key=') >= 0)
    return { getResponseCode:()=>400, getContentText:()=>'{"error":"key in url"}' };
  if (h['x-goog-api-key'] !== __ai.gemini)
    return { getResponseCode:()=>400,
      getContentText:()=>'{"error":{"message":"API key not valid: '+h['x-goog-api-key']+'"}}' };
  if (model !== 'gemini-2.5-flash')
    return { getResponseCode:()=>404, getContentText:()=>'{"error":{"message":"model not found"}}' };
  const sys = payload.systemInstruction.parts[0].text;
  return { getResponseCode:()=>200, getContentText:()=>JSON.stringify({
    candidates:[{content:{parts:[{text:_aiBody(sys)}]}}] }) };
}};
global.Logger = { log:()=>{} };
global.ScriptApp = { getProjectTriggers:()=>[], newTrigger:()=>({timeBased:()=>({atHour:()=>({everyDays:()=>({create:()=>{}})})})}) };
global.HtmlService = {}; global.ContentService = {};
let _uuid=0;
global.Utilities = {
  getUuid:()=>'id'+(++_uuid),
  formatDate:(d)=>fmt(d),
  computeDigest:(a,s)=>{let h=0;for(const c of String(s))h=(h*31+c.charCodeAt(0))|0;
    return [(h>>24)&255,(h>>16)&255,(h>>8)&255,h&255]},
  DigestAlgorithm:{SHA_256:1}, Charset:{UTF_8:1}
};

// ── 실제 코드 로드 ─────────────────────────────────────
eval(fs.readFileSync(__dirname+'/Seed.gs','utf8'));
eval(fs.readFileSync(__dirname+'/Code.gs','utf8'));

// ── 실행 ───────────────────────────────────────────────
const ok=[], bad=[];
function must(name, cond, detail){
  if(cond) ok.push(name); else bad.push(name+(detail?' → '+detail:''));
  console.log(`  ${cond?'✓':'✗'} ${name}${detail&&!cond?'  ('+detail+')':''}`);
}
const fmtd=d=>{d=new Date(d);return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`};

console.log('\n════ 1. 시트 ════');
setup();
const ping=api('ping');
must('시트 준비', ping.ok && ping.data.준비됨, (ping.data&&ping.data.없는시트||[]).join(','));
must('도시 100곳', api('cities').data.도시.length===100, String(api('cities').data.도시.length));

console.log('\n════ 2. 로그인 ════');
const T=api('auth',{pin:'1234'}).data.token;
must('교사 PIN', !!T);
must('틀린 PIN 거부', !api('auth',{pin:'9999'}).ok);
must('토큰 없이 차단', !api('config',{}).ok);

console.log('\n════ 3. 세팅 (모둠 · 목표 30개 도시) ════');
const 시작=(()=>{const d=new Date();d.setDate(d.getDate()-19);return fmtd(d)})();
const su=api('setup.save',{token:T,학급명:'4학년 2반',학년:4,반:2,학년군:'3-4',인원:25,
  참여단위:'모둠',모둠수:5,목표도시수:30,시작일:시작,운영일수:80,활동량프리셋:'보통',학생입력허용:true});
must('세팅 저장', su.ok, su.ok?'':JSON.stringify(su.error));
console.log(`     배율 ${su.data.배율} · 목표거리 ${su.data.목표거리}km · 모둠당 하루 ${su.data.하루전진}km`);

console.log('\n════ 4. 학생 25명 · 인원이 다른 5모둠 ════');
const 별명=['초코','별하','바람','다온','하늘','소망','새롬','가온','나린','해든','슬기','예찬','도담',
  '시우','라온','미르','아리','두리','한별','온새','푸른','늘봄','지음','비담','고운'];
const 배정=[];[6,6,5,4,4].forEach((n,g)=>{for(let i=0;i<n;i++)배정.push(`${g+1}모둠`)});
const students=별명.map((n,i)=>({번호:i+1,별명:n,모둠:배정[i],
  활동목록:i===7?'휠체어 이동, 앉아서 상체 운동, 스트레칭':'',개별상한:'',중점관리:i===12}));
must('명단 저장', api('students.save',{token:T,rows:students}).ok);

console.log('\n════ 5. 시작 도시는 무작위 ════');
const st0=api('state').data;
const starts=st0.단위목록.map(u=>u.현재도시);
console.log('     '+st0.단위목록.map(u=>`${u.이름}→${u.현재도시}`).join('  '));
must('모든 모둠이 출발 도시를 받음', starts.every(Boolean));
must('시작 도시가 서로 다름', new Set(starts).size>=3, `${new Set(starts).size}종`);
must('다음 목적지가 자동으로 잡힘', st0.단위목록.every(u=>u.다음도시));

console.log('\n════ 6. 20일치 기록 ════');
for(let d=-19;d<=0;d++){
  const dt=new Date();dt.setDate(dt.getDate()+d);
  api('records.save',{token:T,date:fmtd(dt),rows:students.map(s=>
    s.활동목록?{번호:s.번호,활동:{'휠체어 이동':1500,'앉아서 상체 운동':40,'스트레칭':8},결석:false}
              :{번호:s.번호,활동:{'걷기':3000,'줄넘기':200,'스쿼트':30},결석:false})});
}
const st=api('state').data;
st.단위목록.forEach(u=>console.log(
  `     ${u.이름}(${u.인원}명) ${String(u.진행거리).padStart(7)}km  ${u.현재도시} → ${u.다음도시}  탐방 ${u.아이템수}곳`));
const kms=st.단위목록.map(u=>u.진행거리);
must('인원이 달라도 진행거리 동일', Math.max(...kms)-Math.min(...kms)<3,
  `최대-최소 ${(Math.max(...kms)-Math.min(...kms)).toFixed(2)}km`);
must('모둠마다 지나온 길이 다름',
  new Set(st.단위목록.map(u=>u.방문.join('>'))).size===st.단위목록.length);
must('탐방 도시가 쌓임', st.단위목록.every(u=>u.아이템수>=2));
must('같은 도시를 두 번 가지 않음',
  st.단위목록.every(u=>new Set(u.방문).size===u.방문.length));

console.log('\n════ 7. 다음 도시 고르기 ════');
const cand=api('path.candidates',{단위:'1모둠'}).data;
console.log(`     1모둠 현재 ${cand.현재도시} → 후보 ` +
  cand.후보.slice(0,5).map(c=>`${c.n}(${c.km}km)`).join(', '));
must('후보를 제시함', cand.후보.length>=5);
must('후보에 방문한 도시가 없음', cand.후보.every(c=>!cand.방문.includes(c.n)));
const pick=cand.후보[3];
const setr=api('path.setNext',{token:T,단위:'1모둠',도시명:pick.n});
must('교사가 다음 도시를 바꿈', setr.ok && setr.data.도시명===pick.n,
  setr.ok?'':JSON.stringify(setr.error));
must('바꾼 도시가 반영됨', api('state').data.단위목록[0].다음도시===pick.n);
must('이미 간 도시는 못 고름',
  api('path.setNext',{token:T,단위:'1모둠',도시명:cand.방문[0]}).data.실패);

console.log('\n════ 8. 학생 로그인 ════');
const bad1=api('student.auth',{학년:5,반:2,번호:1});
must('다른 학년은 거부', !bad1.ok, bad1.ok?'':bad1.error.message);
const bad2=api('student.auth',{학년:4,반:2,번호:99});
must('명단에 없는 번호 거부', !bad2.ok);
const sa=api('student.auth',{학년:4,반:2,번호:7});
must('학년·반·번호로 로그인', sa.ok, sa.ok?`${sa.data.별명}(${sa.data.모둠})`:'');
const ST=sa.data.token; const ST2=ST;
const me=api('me',{token:ST}).data;
console.log(`     ${me.별명} · ${me.단위} · 누적 ${me.내누적}km · 입력허용 ${me.입력허용}`);
must('내 정보 조회', me.번호===7);
const mysave=api('me.save',{token:ST,활동:{'걷기':4000,'줄넘기':300}});
must('학생이 자기 기록 입력', mysave.ok && mysave.data.오늘거리>0,
  mysave.ok?`${mysave.data.오늘거리}km`:'');
must('학생은 교사 화면 접근 불가', !api('config',{token:ST}).ok);
must('학생은 남의 모둠 경로 못 바꿈',
  !api('path.setNext',{token:ST,단위:'5모둠',도시명:'부산'}).ok);
const myUnit=me.단위;
const c2=api('path.candidates',{단위:myUnit}).data;
const own=api('path.setNext',{token:ST,도시명:c2.후보[0].n});
must('학생이 우리 모둠 다음 도시를 정함', own.ok && !own.data.실패,
  own.ok?`${myUnit} → ${own.data.도시명}`:'');

api('setup.save',{token:T,학급명:'4학년 2반',학년:4,반:2,학년군:'3-4',인원:25,
  참여단위:'모둠',모둠수:5,목표도시수:30,시작일:시작,운영일수:80,활동량프리셋:'보통',학생입력허용:false});
must('입력 허용을 끄면 학생 저장 거부',
  api('me.save',{token:ST,활동:{'걷기':1000}}).data.실패);

console.log('\n════ 9. 이벤트 가드레일 ════');
api('confirmArrival',{});
const ev=api('events',{token:T}).data;
console.log(`     지표: 기록률 ${Math.round(ev.지표.기록률*100)}% · 진도 ${Math.round(ev.지표.진도격차*100)}%`);
const a1=api('event.approve',{token:T,ID:'EVT_REST',종류:'해금',제목:'다 같이 한 걸음',
  문구:'오늘 한 가지라도 기록하면 다 같이 더 나아가요.',대상활동:'',배율:5,기간일수:30}).data;
must('배율 5배 → 2.0', a1.배율===2.0);
must('기간 30일 → 7일', (new Date(a1.종료일)-new Date(a1.시작일))/86400000===6);
must('당일 소급 금지', a1.시작일>fmtd(new Date()));
must('동시 2개 차단', api('event.approve',{token:T,ID:'EVT_X',종류:'회복',제목:'x',문구:'y',배율:1.2,기간일수:2}).data.실패);
must('학생 지목 거부', (()=>{api('event.cancel',{token:T,ID:'EVT_REST'});
  return api('event.approve',{token:T,ID:'EVT_Y',종류:'회복',제목:'힘내자',
    문구:'7번 학생이 제일 안 했어요',배율:1.2,기간일수:2}).data.실패})());
const dr=api('event.draft',{token:T}).data;
must('AI 초안 폴백', dr.초안||dr.사유, dr.초안?dr.초안.제목:dr.사유);

console.log('\n════ 10. PAPS ════');
const paps=api('paps.map',{token:T,rows:[
  {번호:1,심폐:4,유연성:3,근력:5,순발력:3,중점관리:false},
  {번호:8,심폐:4,유연성:3,근력:5,순발력:3,중점관리:false},
  {번호:5,심폐:1,유연성:1,근력:2,순발력:2,중점관리:false},
  {번호:6,심폐:'',유연성:'',근력:'',순발력:'',중점관리:false}]}).data;
paps.결과.forEach(r=>console.log(`     ${String(r.번호).padStart(2)}번 → ${r.추천.join(', ')}`));
must('미측정 건너뜀', paps.처리===3);
must('전원 2종 이상', paps.결과.every(r=>r.추천.length>=2));
must('휠체어 학생도 대체 활동',
  paps.결과.find(r=>r.번호===8).추천.every(a=>['휠체어 이동','앉아서 상체 운동','스트레칭'].includes(a)));
const dump=JSON.stringify(api('config',{token:T}).data);
must('등급·요인 이름 미저장',
  !['심폐지구력','유연성','근력','순발력','등급'].some(w=>dump.includes(w)));
must('카드 생성', api('card.make',{token:T}).data.생성>0);

console.log('\n════ 11. 반 모드 전환 ════');
api('setup.save',{token:T,학급명:'4학년 2반',학년:4,반:2,학년군:'3-4',인원:25,
  참여단위:'반',모둠수:5,목표도시수:30,시작일:시작,운영일수:80,활동량프리셋:'보통',단위변경:true});
const st2=api('state').data;
must('단위 1개', st2.단위목록.length===1);
console.log(`     ${st2.단위목록[0].이름}: ${st2.단위목록[0].진행거리}km · ${st2.단위목록[0].현재도시} → ${st2.단위목록[0].다음도시}`);
must('경로 초기화 후 새 출발 도시', !!st2.단위목록[0].현재도시);


console.log('\n════ 12. 모둠별 초기화 ════');
api('setup.save',{token:T,학급명:'4학년 2반',학년:4,반:2,학년군:'3-4',인원:25,
  참여단위:'모둠',모둠수:5,목표도시수:30,시작일:시작,운영일수:80,활동량프리셋:'보통',
  학생입력허용:true,단위변경:true});
for(let d=-9;d<=0;d++){
  const dt=new Date();dt.setDate(dt.getDate()+d);
  api('records.save',{token:T,date:fmtd(dt),rows:students.map(s=>
    ({번호:s.번호,활동:{'걷기':3000,'줄넘기':200},결석:false}))});
}
const b4=api('state').data.단위목록;
const t3=b4.find(u=>u.이름==='3모둠');
console.log(`     초기화 전 3모둠: ${t3.현재도시} · ${t3.아이템수}곳 · ${t3.진행거리}km`);
const rs=api('path.reset',{token:T,단위:'3모둠'});
must('모둠 하나만 초기화', rs.ok, rs.ok?'':JSON.stringify(rs.error));
const af=api('state').data.단위목록;
const t3b=af.find(u=>u.이름==='3모둠');
console.log(`     초기화 후 3모둠: ${t3b.현재도시} · ${t3b.아이템수}곳 · ${t3b.진행거리}km`);
must('걸어 둔 거리는 남음', Math.abs(t3b.진행거리-t3.진행거리)<0.01,
  `${t3.진행거리} → ${t3b.진행거리}`);
must('탐방 목록은 새로 시작', t3b.아이템수<=2, `${t3b.아이템수}곳`);
must('다른 모둠은 그대로', af.filter(u=>u.이름!=='3모둠')
  .every(u=>{const o=b4.find(x=>x.이름===u.이름);return u.아이템수===o.아이템수}));
const rs2=api('path.reset',{token:T,단위:'4모둠',기록도삭제:true});
must('기록까지 지우면 0km부터', rs2.ok && rs2.data.진행거리===0, JSON.stringify(rs2.data));
must('학생은 초기화 못 함', !api('path.reset',{token:ST2,단위:'5모둠'}).ok);

console.log('\n════ 13. 길 정하기 잠금 ════');
const sa1=api('student.auth',{학년:4,반:2,번호:1});      // 1모둠
const sa2=api('student.auth',{학년:4,반:2,번호:2});      // 같은 1모둠
const A=sa1.data.token, B=sa2.data.token;
const k1=api('path.candidates',{단위:'1모둠'}).data;
must('아직 아무도 안 정함 (자동)', k1.정한사람==='자동'||!k1.정한사람, k1.정한사람);
const p1=api('path.setNext',{token:A,도시명:k1.후보[1].n});
must('첫 사람이 정함', p1.ok && !p1.data.실패, p1.ok?p1.data.도시명:'');
const k2=api('path.candidates',{단위:'1모둠'}).data;
must('정한 사람 이름이 남음', k2.정한이름===sa1.data.별명, k2.정한이름);
const p2=api('path.setNext',{token:B,도시명:k1.후보[3].n});
must('같은 모둠 다른 사람은 못 바꿈', p2.ok && p2.data.실패, p2.ok?p2.data.실패:'');
const p3=api('path.setNext',{token:A,도시명:k1.후보[4].n});
must('정한 본인은 다시 바꿀 수 있음', p3.ok && !p3.data.실패);
const p4=api('path.setNext',{token:T,단위:'1모둠',도시명:k1.후보[5].n});
must('선생님은 풀어 줄 수 있음', p4.ok && !p4.data.실패);
must('선생님이 정하면 학생은 잠김',
  api('path.setNext',{token:A,도시명:k1.후보[6].n}).data.실패);

console.log('\n════ 14. 활동 목록 소스 ════');
const src0=api('config',{token:T}).data.설정;
must('기본은 직접 입력', src0.활동소스==='직접');
must('직접 모드에서 표 수정 가능',
  api('table.save',{token:T,rows:api('table').data.활동}).ok);
api('activity.source',{token:T,활동소스:'시트',활동시트URL:'https://example.com/x'});
must('시트 모드로 바뀜', api('config',{token:T}).data.설정.활동소스==='시트');
const blocked=api('table.save',{token:T,rows:api('table').data.활동});
must('시트 모드에선 앱 안 수정 차단', blocked.ok && blocked.data.실패, blocked.ok?blocked.data.실패:'');
const pull=api('activity.pull',{token:T});
must('잘못된 주소는 친절히 실패', pull.ok && pull.data.실패, pull.ok?pull.data.실패.slice(0,40):'');
api('activity.source',{token:T,활동소스:'직접'});
must('직접 모드로 되돌림', api('config',{token:T}).data.설정.활동소스==='직접');


console.log('\n════ 15. 학생 명단 시트 연동 ════');
api('setup.save',{token:T,학급명:'4학년 2반',학년:4,반:2,학년군:'3-4',인원:25,
  참여단위:'모둠',모둠수:5,목표도시수:30,시작일:시작,운영일수:80,활동량프리셋:'보통'});
api('students.save',{token:T,rows:students});
api('paps.map',{token:T,rows:[{번호:3,심폐:4,유연성:3,근력:5,순발력:3,중점관리:false}]});
api('card.make',{token:T});
const 카드전=api('config',{token:T}).data.학생.find(s=>s.번호===3);
console.log(`     3번 ${카드전.별명}: 추천 [${카드전.추천활동}] 카드 ${카드전.체력카드?'있음':'없음'}`);

__ext['https://sheet/students']={name:'4학년 명렬표',tabs:{'2반':[
  ['번호','별명','모둠','중점관리'],
  [1,'코코','1모둠',''],
  [2,'별하','1모둠',''],
  [3,'바람','3모둠','O'],
  [4,'다온','2모둠',''],
  [5,'새싹','2모둠',''],
  [26,'노을','3모둠','']
]}};
const sp=api('students.source',{token:T,학생소스:'시트',
  학생시트URL:'https://sheet/students',학생시트탭:'2반',바로가져오기:true}).data;
must('시트에서 명단 가져오기', sp.건수===6, JSON.stringify(sp).slice(0,120));
console.log(`     새로 ${sp.새로}명 · 그대로 ${sp.갱신}명 · 빠짐 ${(sp.사라짐||[]).length}명`);
const 후=api('config',{token:T}).data.학생;
must('번호 1번 이름이 바뀜', 후.find(s=>s.번호===1).별명==='코코');
must('번호 3번 모둠이 바뀜', 후.find(s=>s.번호===3).모둠==='3모둠');
must('번호 3번 중점관리 반영', 후.find(s=>s.번호===3).중점관리===true);
const 카드후=후.find(s=>s.번호===3);
must('앱이 만든 추천 활동 보존', 카드후.추천활동===카드전.추천활동,
  `${카드전.추천활동} → ${카드후.추천활동}`);
must('체력 카드 보존', !!카드후.체력카드);
must('새 학생(26번) 추가됨', !!후.find(s=>s.번호===26));
must('시트에 없는 학생은 빠짐', !후.find(s=>s.번호===10) && (sp.사라짐||[]).length>0);
must('시트 모드에선 앱 안 명단 수정 차단',
  api('students.save',{token:T,rows:후}).data.실패);
const nosheet=api('students.source',{token:T,학생소스:'시트',
  학생시트URL:'https://sheet/none',학생시트탭:'',바로가져오기:true}).data;
must('없는 시트는 친절히 실패', !!nosheet.실패, nosheet.실패?nosheet.실패.slice(0,36):'');
__ext['https://sheet/noname']={name:'x',tabs:{'a':[['번호','반'],[1,'2']]}};
const nonm=api('students.source',{token:T,학생소스:'시트',
  학생시트URL:'https://sheet/noname',학생시트탭:'',바로가져오기:true}).data;
must('이름 열 없으면 안내', !!nonm.실패, nonm.실패);
__ext['https://sheet/realname']={name:'명렬표',tabs:{'a':[['번호','이름'],[1,'김하늘'],[2,'박바다']]}};
const rn=api('students.source',{token:T,학생소스:'시트',
  학생시트URL:'https://sheet/realname',학생시트탭:'',바로가져오기:true}).data;
must('"이름" 열도 받되 주의 표시', rn.건수===2 && rn.실명주의===true, JSON.stringify(rn).slice(0,80));
api('students.source',{token:T,학생소스:'직접'});
must('직접 모드로 되돌림', api('config',{token:T}).data.설정.학생소스==='직접');

console.log('\n════ 16. 제주도 ════');
const cs=api('cities').data.도시;
must('도시 100곳', cs.length===100, String(cs.length));
const jj=cs.filter(c=>c.r==='제주도');
must('제주 2곳', jj.length===2, jj.map(c=>c.n).join(','));
console.log('     '+jj.map(c=>`${c.n}(${c.x},${c.y})`).join(' '));
must('제주가 지도 안에', jj.every(c=>c.y>820&&c.y<930));
must('모든 도시가 지도 범위 안', cs.every(c=>c.x>0&&c.x<600&&c.y>0&&c.y<930));


console.log('\n════ 17. 모둠 수 바꾸기 ════');
function setGroups(n,extra){
  return api('setup.save',Object.assign({token:T,학급명:'4학년 2반',학년:4,반:2,학년군:'3-4',
    인원:25,참여단위:'모둠',모둠수:n,목표도시수:30,시작일:시작,운영일수:80,
    활동량프리셋:'보통'},extra||{})).data;
}
api('students.source',{token:T,학생소스:'직접'});
api('students.save',{token:T,rows:students});   // 1~5모둠 배정
setGroups(5);
for(let d=-9;d<=0;d++){
  const dt=new Date();dt.setDate(dt.getDate()+d);
  api('records.save',{token:T,date:fmtd(dt),
    rows:students.map(s=>({번호:s.번호,활동:{'걷기':3000,'줄넘기':200},결석:false}))});
}
const g5=api('state').data.단위목록;
must('5모둠이면 단위 5개', g5.length===5, g5.map(u=>u.이름).join(','));
const 합5=g5.reduce((a,u)=>a+u.인원,0);
must('학생 25명이 모두 배정됨', 합5===25, String(합5));

const r3=setGroups(3);
const g3=api('state').data.단위목록;
must('3모둠으로 줄이면 단위 3개', g3.length===3, g3.map(u=>u.이름).join(','));
console.log('     '+g3.map(u=>`${u.이름}(${u.인원}명) ${u.현재도시}`).join('  '));
must('줄인 뒤에도 25명 모두 배정', g3.reduce((a,u)=>a+u.인원,0)===25,
  String(g3.reduce((a,u)=>a+u.인원,0)));
must('4·5모둠은 사라짐', !g3.find(u=>u.이름==='4모둠'||u.이름==='5모둠'));
must('남은 모둠은 가던 길 유지', g3.every(u=>u.현재도시));
must('진행거리가 살아 있음', g3.every(u=>u.진행거리>0), g3.map(u=>u.진행거리).join(','));

setGroups(6);
const g6=api('state').data.단위목록;
must('6모둠으로 늘리면 단위 6개', g6.length===6, g6.map(u=>u.이름).join(','));
must('재배정을 안 하면 새 모둠은 빈다', g6.find(u=>u.이름==='6모둠').인원===0,
  g6.map(u=>u.인원).join(','));
const r6=setGroups(6,{모둠재배정:true});
const g6b=api('state').data.단위목록;
console.log(`     재배정: ${g6b.map(u=>u.이름+' '+u.인원+'명').join('  ')}`);
must('재배정하면 6모둠에도 학생이 들어감', g6b.every(u=>u.인원>0),
  g6b.map(u=>u.인원).join(','));
must('재배정해도 25명 그대로', g6b.reduce((a,u)=>a+u.인원,0)===25);
must('가장 큰 모둠과 작은 모둠 차이가 1명 이내',
  Math.max(...g6b.map(u=>u.인원))-Math.min(...g6b.map(u=>u.인원))<=1);
must('학생 없는 모둠은 출발하지 않음', !g6.find(u=>u.이름==='6모둠').현재도시);
must('배정한 모둠은 모두 출발함', g6b.every(u=>u.현재도시), g6b.map(u=>u.현재도시).join(','));
must('모둠끼리 출발 도시가 겹치지 않음',
  new Set(g6b.map(u=>u.방문[0])).size===6, g6b.map(u=>u.방문[0]).join(','));

setGroups(5);
must('5로 되돌리면 단위 5개', api('state').data.단위목록.length===5);

console.log('\n════ 18. 초기화가 정말 저장되는가 ════');
const rb=api('state').data.단위목록.find(u=>u.이름==='2모둠');
console.log(`     전: ${rb.현재도시} · 탐방 ${rb.아이템수}곳 · ${rb.진행거리}km`);
const rr=api('path.reset',{token:T,단위:'2모둠'}).data;
console.log(`     초기화 응답: 출발 ${rr.출발도시} → ${rr.다음도시}`);
_cfgCache=null;                      // 새 요청처럼 캐시를 비우고 다시 읽는다
const ra=api('state').data.단위목록.find(u=>u.이름==='2모둠');
console.log(`     후: ${ra.현재도시} · 탐방 ${ra.아이템수}곳 · ${ra.진행거리}km`);
must('응답과 다시 읽은 값이 같음', ra.현재도시===rr.출발도시, `${rr.출발도시} vs ${ra.현재도시}`);
must('탐방 목록이 비워짐', ra.아이템수<=1, String(ra.아이템수));
must('걸어 둔 거리는 남음', Math.abs(ra.진행거리-rb.진행거리)<0.01);
const 이전들=api('state').data.단위목록;
must('다른 모둠은 손대지 않음',
  이전들.filter(u=>u.이름!=='2모둠').every(u=>u.현재도시&&u.진행거리>0));
const 경로 = objects_(SH.경로).filter(r=>String(r.단위)==='2모둠');
must('시트에 새 경로가 저장됨', 경로.length>=1 && 경로[0].도시명===rr.출발도시,
  경로.map(r=>r.도시명).join('>'));


console.log('\n════ 19. AI 키 ════');
const KEY='up_TESTKEY_1234567890abcdefXYZ';
__ai.solar = KEY;

const ai0x=api('ai.status',{token:T}).data;
must('처음엔 키 없음', !ai0x.키설정됨 && !ai0x.활성);

replaceAll_(SH.기록, []);   // 기록률 0 → 이벤트가 필요한 상황을 만든다
const drNo=api('event.draft',{token:T}).data;
must('키 없으면 기본 문구로 나옴', !!drNo.초안 && drNo.AI===false && drNo.AI가능===false,
  drNo.초안?drNo.초안.제목:'초안 없음');

must('짧은 키는 거부', !!api('ai.setKey',{token:T,key:'abc'}).data.실패);
const ai1=api('ai.setKey',{token:T,key:KEY}).data;
must('키 저장', ai1.키설정됨 && ai1.활성);
must('상태에는 뒷자리만', ai1.끝자리==='••••'+KEY.slice(-4), ai1.끝자리);

const drAi=api('event.draft',{token:T}).data;
must('AI가 이벤트 문구를 씀', !!drAi.초안 && drAi.AI===true,
  drAi.초안?drAi.초안.제목:'초안 없음');
console.log(`     AI 이벤트: "${drAi.초안.제목}" — ${drAi.초안.문구}`);
must('AI 문구도 배율 상한을 지킴', drAi.초안.배율<=2 && drAi.초안.기간일수<=7);

const 응답들=[
  ['ai.status', api('ai.status',{token:T})],
  ['ai.test',   api('ai.test',{token:T})],
  ['config',    api('config',{token:T})],
  ['state',     api('state')],
  ['table',     api('table')],
  ['cities',    api('cities')],
  ['events',    api('events',{token:T})],
  ['me',        api('me',{token:T,번호:1})]
];
const 샌 = 응답들.filter(([n,r])=>JSON.stringify(r).indexOf(KEY)>=0).map(([n])=>n);
must('어떤 응답에도 키 원문이 없음', 샌.length===0, 샌.join(','));

const 시트덤프 = Object.keys(HEADERS).map(n=>JSON.stringify(rows_(n))).join('');
must('시트 어디에도 키가 없음', 시트덤프.indexOf(KEY)<0);

const t1=api('ai.test',{token:T}).data;
must('연결 확인 성공', t1.성공===true, JSON.stringify(t1).slice(0,60));
must('요청에 Bearer 키가 실림', __ai.last.auth==='Bearer '+KEY);

console.log('\n     — AI가 실제로 쓰는지 —');
api('setup.save',{token:T,학급명:'4학년 2반',학년:4,반:2,학년군:'3-4',인원:25,
  참여단위:'모둠',모둠수:5,목표도시수:30,시작일:시작,운영일수:80,활동량프리셋:'보통'});
api('students.save',{token:T,rows:students});
api('paps.map',{token:T,rows:[{번호:1,심폐:2,유연성:4,근력:3,순발력:3,중점관리:false}]});
const mk=api('card.make',{token:T}).data;
must('체력 카드를 AI가 씀', mk.AI>0, JSON.stringify(mk).slice(0,80));
const 카드=api('config',{token:T}).data.학생.find(s=>s.번호===1).체력카드;
console.log(`     카드: "${카드.잘하는점}" / "${카드.키우면좋은점}"`);
must('카드에 AI 표시', 카드.AI===true);

console.log('\n     — 키가 틀렸을 때 —');
__ai.solar='up_DIFFERENT_KEY_0000000000';
const t2=api('ai.test',{token:T}).data;
must('틀린 키는 실패로 알림', !!t2.실패, t2.실패);
must('오류 메시지에 키가 없음', String(t2.실패).indexOf(KEY)<0, t2.실패);
const ai2=api('ai.status',{token:T}).data;
must('상태의 오류에도 키가 없음', String(ai2.최근오류).indexOf(KEY)<0, ai2.최근오류);
replaceAll_(SH.기록, []);
const dr2=api('event.draft',{token:T}).data;
must('AI가 실패해도 이벤트는 나옴', !!dr2.초안 && dr2.AI===false, dr2.초안?dr2.초안.제목:'초안 없음');

console.log('\n     — 끄고 지우기 —');
__ai.solar=KEY;
api('ai.on',{token:T,활성:false});
must('끄면 AI를 부르지 않음', (function(){
  const before=__ai.calls; api('event.draft',{token:T}); return __ai.calls===before;
})());
api('ai.on',{token:T,활성:true});
const del=api('ai.setKey',{token:T,삭제:true}).data;
must('키 지우면 꺼짐', !del.키설정됨 && !del.활성);
must('키 없으면 켜기 거부', !!api('ai.on',{token:T,활성:true}).data.실패);
must('학생은 AI 설정 못 봄', !api('ai.status',{token:ST}).ok);


console.log('\n════ 20. 제미나이 ════');
const GKEY='AIzaSyTEST_1234567890abcdefghijklmn';
__ai.gemini = GKEY; __ai.solar = KEY;

api('ai.setKey',{token:T,제공자:'solar',key:KEY,활성:true});
const ps=api('ai.status',{token:T}).data;
must('제공자 두 곳이 보임', ps.제공자목록.length===2,
  ps.제공자목록.map(p=>p.이름).join(', '));
must('기본은 업스테이지', ps.제공자==='solar' && ps.모델==='solar-pro2', ps.모델);

const gp=api('ai.provider',{token:T,제공자:'gemini'}).data;
must('제미나이로 바꿈', gp.제공자==='gemini' && gp.모델==='gemini-2.5-flash', gp.모델);
must('키가 없으면 자동으로 꺼짐', gp.활성===false);
must('업스테이지 키는 그대로 남음',
  gp.제공자목록.find(p=>p.id==='solar').키설정됨===true);

const gs=api('ai.setKey',{token:T,제공자:'gemini',key:GKEY,활성:true}).data;
must('제미나이 키 저장', gs.키설정됨 && gs.활성 && gs.제공자==='gemini');
must('두 곳 모두 키 등록됨', gs.제공자목록.every(p=>p.키설정됨));

const gt=api('ai.test',{token:T}).data;
must('제미나이 연결 확인', gt.성공===true, JSON.stringify(gt).slice(0,70));
must('제미나이 키는 헤더로 보냄', __ai.last.key===GKEY && __ai.last.url.indexOf('key=')<0);
must('주소에 키를 넣지 않음', __ai.last.url.indexOf(GKEY)<0);

replaceAll_(SH.기록, []);
const gdr=api('event.draft',{token:T}).data;
must('제미나이가 이벤트 문구를 씀', !!gdr.초안 && gdr.AI===true, gdr.초안?gdr.초안.제목:'');
api('paps.map',{token:T,rows:[{번호:2,심폐:2,유연성:4,근력:3,순발력:3,중점관리:false}]});
const gmk=api('card.make',{token:T}).data;
must('제미나이가 체력 카드를 씀', gmk.AI>0, JSON.stringify(gmk).slice(0,70));

const gm=api('ai.provider',{token:T,제공자:'gemini',모델:'gemini-없는모델'}).data;
must('모델을 바꿀 수 있음', gm.모델==='gemini-없는모델');
const bad모델=api('ai.test',{token:T}).data;
must('없는 모델은 404로 안내', !!bad모델.실패 && bad모델.실패.indexOf('404')>=0, bad모델.실패);
api('ai.provider',{token:T,제공자:'gemini',모델:''});

__ai.gemini='AIzaSy_OTHER_KEY_000000000000000';
const gbad=api('ai.test',{token:T}).data;
must('틀린 제미나이 키 안내', !!gbad.실패, gbad.실패);
must('제미나이 오류에도 키가 없음',
  String(gbad.실패).indexOf(GKEY)<0 && String(gbad.실패).indexOf(KEY)<0, gbad.실패);
__ai.gemini=GKEY;

const 응답2=[
  ['ai.status', api('ai.status',{token:T})],
  ['config',    api('config',{token:T})],
  ['state',     api('state')],
  ['events',    api('events',{token:T})]
];
const 샌2=응답2.filter(([n,r])=>{const j=JSON.stringify(r);
  return j.indexOf(GKEY)>=0||j.indexOf(KEY)>=0}).map(([n])=>n);
must('두 키 모두 응답에 안 나옴', 샌2.length===0, 샌2.join(','));
const 덤프2=Object.keys(HEADERS).map(n=>JSON.stringify(rows_(n))).join('');
must('두 키 모두 시트에 없음', 덤프2.indexOf(GKEY)<0 && 덤프2.indexOf(KEY)<0);

api('ai.setKey',{token:T,제공자:'gemini',삭제:true});
const aiEnd=api('ai.status',{token:T}).data;
must('제미나이 키만 지워짐',
  !aiEnd.제공자목록.find(p=>p.id==='gemini').키설정됨 &&
   aiEnd.제공자목록.find(p=>p.id==='solar').키설정됨);
api('ai.provider',{token:T,제공자:'solar'});
api('ai.on',{token:T,활성:true});
must('업스테이지로 돌아가면 다시 켜짐', api('ai.status',{token:T}).data.활성===true);

console.log('\n'+'═'.repeat(58));
console.log(`  통과 ${ok.length}  ·  실패 ${bad.length}`);
if(bad.length){console.log('\n  실패');bad.forEach(b=>console.log('   - '+b))}
console.log('═'.repeat(58)+'\n');
process.exit(bad.length?1:0);
