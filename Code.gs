/**
 * 국토 체력마라톤 — 백엔드
 *
 * 최초 1회: Apps Script 편집기에서 setup() 실행
 * 배포: 배포 > 새 배포 > 웹 앱 / 실행 계정=나 / 액세스=링크가 있는 모든 사용자
 */

var SH = {
  설정: '설정', 학생: '학생', 활동정의: '활동정의', 기록: '기록',
  도시: '도시', 경로: '경로', 이벤트: '이벤트', 이벤트로그: '이벤트로그', 진행: '진행'
};

var HEADERS = {
  설정: ['항목', '값'],
  학생: ['번호', '별명', '모둠', '활동목록', '개별상한', '추천활동', '프로필소스', '프로필갱신일',
        '중점관리', '강점문구', '체력카드'],
  활동정의: ['활동명', 'MET', '단위', '단위크기', '단위당km', '상한3_4', '상한5_6', '유형', '출처'],
  기록: ['ID', '날짜', '학생번호', '활동명', '수량', '유효수량', '환산km', '적용이벤트', '결석', '입력시각'],
  도시: ['도시명', '권역', '위도', '경도', '아이템명', '아이콘', '소개글'],
  경로: ['단위', '순서', '도시명', '구간거리', '누적거리', '도착일시', '확인여부', '정한사람'],
  이벤트: ['ID', '종류', '제목', '문구', '대상활동', '배율', '시작일', '종료일', '상태'],
  이벤트로그: ['이벤트ID', '트리거', '초안', '확정본', '승인시각', '결과'],
  진행: ['단위', '진행거리', '갱신시각']
};

// ═════════════════════════════════════════════════════════
// 시트 준비
// ═════════════════════════════════════════════════════════

function getSS_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('스프레드시트를 찾을 수 없습니다. 스프레드시트에서 [확장 프로그램 > Apps Script]로 다시 여시거나, ' +
    '스크립트 속성에 SHEET_ID를 등록해 주세요.');
}

function ensureSetup_() {
  var ss = getSS_();
  if (!ss.getSheetByName(SH.설정) || !ss.getSheetByName(SH.도시)) setup();
}

function setup() {
  var ss = getSS_();
  Object.keys(HEADERS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.clear();
    sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]])
      .setFontWeight('bold').setBackground('#E8F3FF');
    sh.setFrozenRows(1);
  });

  writeRows_(ss, SH.설정, [
    ['학급명', '우리 반'], ['학년', 4], ['반', 1], ['학년군', '3-4'], ['인원', 25],
    ['참여단위', '반'], ['모둠수', 5], ['목표도시수', DEFAULT_GOAL_CITIES],
    ['시작일', ''], ['운영일수', 80], ['활동량프리셋', '보통'],
    ['배율', 0.3], ['교사PIN', ''], ['학생입력허용', 'false'],
    ['활동소스', '직접'], ['활동시트URL', ''], ['활동시트탭', ''], ['마지막동기화', ''],
    ['학생소스', '직접'], ['학생시트URL', ''], ['학생시트탭', ''], ['학생동기화', ''],
    ['AI기능활성', 'false'], ['AI제공자', 'solar'], ['AI모델', ''],
    ['세팅완료', 'false']
  ]);
  writeRows_(ss, SH.활동정의, SEED_ACTIVITY);
  writeRows_(ss, SH.도시, SEED_CITY.map(function (c) {
    return [c[0], c[1], c[2], c[3], c[4], c[5], c[6]];
  }));
  writeRows_(ss, SH.이벤트, SEED_UNLOCK.map(function (u) {
    return [u[0], '해금', u[2], u[3], u[4], u[5], '', '', u[1] ? 'locked' : 'ready'];
  }));
  writeRows_(ss, SH.학생, [
    [1, '초코', '1모둠', '', '', '', '없음', '', false, '', ''],
    [2, '별하', '1모둠', '', '', '', '없음', '', false, '', ''],
    [3, '바람', '2모둠', '', '', '', '없음', '', false, '', '']
  ]);
  ss.getSheets().forEach(function (sh) {
    var n = sh.getName();
    if ((n === '시트1' || n === 'Sheet1') && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });
  _cfgCache = null;
  return '시트를 만들었습니다. 웹 앱 주소로 접속해 세팅 마법사를 진행하세요.';
}

function writeRows_(ss, name, rows) {
  if (!rows.length) return;
  ss.getSheetByName(name).getRange(2, 1, rows.length, rows[0].length).setValues(rows);
}

function 진단() {
  var out = [];
  try {
    var ss = getSS_();
    out.push('스프레드시트: ' + ss.getName());
    Object.keys(HEADERS).forEach(function (n) {
      var sh = ss.getSheetByName(n);
      out.push('  ' + n + ': ' + (sh ? (sh.getLastRow() - 1) + '행' : '없음 ← setup 실행 필요'));
    });
    out.push('세팅완료: ' + cfgGet_('세팅완료'));
  } catch (e) { out.push('오류: ' + e.message); }
  var msg = out.join('\n');
  Logger.log(msg);
  return msg;
}

// ═════════════════════════════════════════════════════════
// 라우팅
// ═════════════════════════════════════════════════════════

function doGet(e) {
  var action = e && e.parameter && e.parameter.action;
  if (!action) {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('국토 체력마라톤')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return json_(handle_(action, e.parameter));
}
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  return json_(handle_(body.action, body));
}
function api(action, payload) { return handle_(action, payload || {}); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function ok_(d) { return { ok: true, data: d }; }
function err_(c, m) { return { ok: false, error: { code: c, message: m } }; }

function handle_(action, p) {
  p = p || {};
  try {
    if (action === 'ping') {
      var ss = getSS_();
      var missing = Object.keys(HEADERS).filter(function (n) { return !ss.getSheetByName(n); });
      return ok_({ 시트: ss.getName(), 없는시트: missing, 준비됨: missing.length === 0 });
    }
    ensureSetup_();
    switch (action) {
      // 공개
      case 'state':   return ok_(getState_());
      case 'cities':  return ok_(getCities_());
      case 'table':   return ok_(getTable_());
      case 'confirmArrival': return ok_(confirmArrivals_());

      // 로그인
      case 'auth':          return authenticate_(p.pin);
      case 'student.auth':  return studentAuth_(p);

      // 교사
      case 'config':        return teacher_(p, getConfig_);
      case 'records':       return teacher_(p, function () { return getRecords_(p.date); });
      case 'records.save':  return teacher_(p, function () { return saveRecords_(p); });
      case 'setup.save':    return teacher_(p, function () { return saveSetup_(p); });
      case 'students.save': return teacher_(p, function () { return saveStudents_(p); });
      case 'table.save':    return teacher_(p, function () { return saveTable_(p); });
      case 'events':        return teacher_(p, getEvents_);
      case 'event.approve': return teacher_(p, function () { return approveEvent_(p); });
      case 'event.cancel':  return teacher_(p, function () { return cancelEvent_(p); });
      case 'event.draft':   return teacher_(p, function () { return draftEvent_(); });
      case 'paps.map':      return teacher_(p, function () { return mapPaps_(p); });
      case 'card.make':     return teacher_(p, function () { return makeCards_(); });
      case 'ai.status':     return teacher_(p, aiStatus_);
      case 'ai.setKey':     return teacher_(p, function () { return setAiKey_(p); });
      case 'ai.on':         return teacher_(p, function () { return setAiOn_(p); });
      case 'ai.provider':   return teacher_(p, function () { return setAiProvider_(p); });
      case 'ai.test':       return teacher_(p, aiTest_);

      // 경로 — 교사는 모든 단위, 학생은 자기 모둠만
      case 'path.candidates': return ok_(candidates_(p.단위));
      case 'path.setNext':    return setNext_(p);
      case 'path.reset':      return teacher_(p, function () { return resetPath_(p); });
      case 'activity.pull':   return teacher_(p, function () { return pullActivities_(); });
      case 'activity.source': return teacher_(p, function () { return setSource_(p); });
      case 'students.pull':   return teacher_(p, function () { return pullStudents_(); });
      case 'students.source': return teacher_(p, function () { return setStudentSource_(p); });

      // 학생
      case 'me':          return student_(p, function (no) { return getMe_(no); });
      case 'me.save':     return student_(p, function (no) { return saveMyRecord_(no, p); });

      default: return err_('VALIDATION', '알 수 없는 요청입니다: ' + action);
    }
  } catch (e) {
    return err_('SERVER', String(e && e.message ? e.message : e));
  }
}

function teacher_(p, fn) {
  var t = tokenInfo_(p.token);
  if (!t || t.role !== 'teacher') return err_('UNAUTHORIZED', '선생님으로 다시 로그인해 주세요.');
  return ok_(fn());
}
function student_(p, fn) {
  var t = tokenInfo_(p.token);
  if (!t) return err_('UNAUTHORIZED', '다시 로그인해 주세요.');
  if (t.role === 'teacher') return ok_(fn(Number(p.번호) || 0));
  return ok_(fn(t.no));
}

// ═════════════════════════════════════════════════════════
// 로그인
// ═════════════════════════════════════════════════════════

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function issue_(info) {
  var t = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('tok_' + t,
    JSON.stringify({ exp: Date.now() + 8 * 3600 * 1000, i: info }));
  return t;
}
function tokenInfo_(t) {
  if (!t) return null;
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('tok_' + t);
  if (!raw) return null;
  var o;
  try { o = JSON.parse(raw); } catch (e) { return null; }
  if (o.exp < Date.now()) { props.deleteProperty('tok_' + t); return null; }
  return o.i;
}

function authenticate_(pin) {
  if (!pin || !/^\d{4}$/.test(String(pin))) return err_('VALIDATION', 'PIN은 숫자 네 자리입니다.');
  var saved = cfgGet_('교사PIN');
  if (!saved) { cfgSet_('교사PIN', hash_(pin)); saved = hash_(pin); }
  if (hash_(pin) !== saved) return err_('UNAUTHORIZED', 'PIN이 맞지 않습니다.');
  return ok_({ token: issue_({ role: 'teacher' }), role: 'teacher' });
}

/** 학생 로그인: 학년 + 반 + 번호 */
function studentAuth_(p) {
  var cfg = cfgAll_();
  if (Number(p.학년) !== Number(cfg['학년']) || Number(p.반) !== Number(cfg['반'])) {
    return err_('UNAUTHORIZED', '우리 반이 아니에요. 학년과 반을 다시 확인해 주세요.');
  }
  var no = Number(p.번호);
  var me = objects_(SH.학생).filter(function (s) { return Number(s.번호) === no; })[0];
  if (!me) return err_('UNAUTHORIZED', no + '번 학생이 명단에 없어요.');
  return ok_({
    token: issue_({ role: 'student', no: no }), role: 'student',
    번호: no, 별명: me.별명, 모둠: String(me.모둠 || '')
  });
}

// ═════════════════════════════════════════════════════════
// 시트 헬퍼
// ═════════════════════════════════════════════════════════

function sheet_(name) {
  var sh = getSS_().getSheetByName(name);
  if (!sh) throw new Error('시트 "' + name + '"이 없습니다. Apps Script 편집기에서 setup을 실행해 주세요.');
  return sh;
}
function rows_(name) {
  var sh = sheet_(name), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS[name].length).getValues();
}
function objects_(name) {
  var head = HEADERS[name];
  return rows_(name).map(function (r) {
    var o = {}; head.forEach(function (h, i) { o[h] = r[i]; }); return o;
  });
}
function replaceAll_(name, rows) {
  var sh = sheet_(name), last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, HEADERS[name].length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, HEADERS[name].length).setValues(rows);
}

/** 시트 쓰기를 지금 반영한다. 잠금을 풀기 전에 불러야 다음 요청이 옛 값을 안 본다. */
function flush_() {
  try { SpreadsheetApp.flush(); } catch (e) {}
}

var _cfgCache = null;
function cfgAll_() {
  if (_cfgCache) return _cfgCache;
  _cfgCache = {};
  rows_(SH.설정).forEach(function (r) { if (r[0]) _cfgCache[r[0]] = r[1]; });
  return _cfgCache;
}
function cfgGet_(k) { return cfgAll_()[k]; }
function cfgSet_(k, v) {
  var sh = sheet_(SH.설정);
  var data = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 2).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0] === k) { sh.getRange(i + 2, 2).setValue(v); _cfgCache = null; return; }
  }
  sh.appendRow([k, v]); _cfgCache = null;
}

function ymd_(d) {
  if (!d) return '';
  if (typeof d === 'string') return d.slice(0, 10);
  return Utilities.formatDate(new Date(d), 'Asia/Seoul', 'yyyy-MM-dd');
}
function today_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'); }

var _cityCache = null;
function cityMap_() {
  if (_cityCache) return _cityCache;
  _cityCache = {};
  objects_(SH.도시).forEach(function (c) {
    if (!c.도시명) return;
    _cityCache[c.도시명] = {
      n: c.도시명, r: c.권역, lat: Number(c.위도), lng: Number(c.경도),
      item: c.아이템명, icon: c.아이콘, desc: c.소개글
    };
  });
  return _cityCache;
}
function cityList_() {
  var m = cityMap_();
  return Object.keys(m).map(function (k) { return m[k]; });
}

// ═════════════════════════════════════════════════════════
// 참여 단위
// ═════════════════════════════════════════════════════════

function groupCount_() {
  return Math.max(2, Math.min(8, Number(cfgGet_('모둠수')) || 5));
}

/**
 * 참여 단위 목록.
 * 모둠 모드에서는 설정한 모둠 수만큼 만든다.
 * 학생 배정에서 뽑으면 모둠 수를 바꿔도 화면이 그대로여서 이렇게 한다.
 */
function unitList_() {
  var cfg = cfgAll_();
  if (String(cfg['참여단위']) !== '모둠') return [String(cfg['학급명'] || '우리 반')];
  var n = groupCount_(), out = [];
  for (var i = 1; i <= n; i++) out.push(i + '모둠');
  return out;
}

/**
 * 학생이 속한 단위.
 * 배정이 비었거나 모둠 수를 넘어서면 번호 순으로 고르게 나눈다.
 * 시트 값을 덮어쓰지 않으므로, 모둠 수를 되돌리면 원래 배정이 살아난다.
 */
function unitOf_(s) {
  if (String(cfgGet_('참여단위')) !== '모둠') return String(cfgGet_('학급명') || '우리 반');
  var n = groupCount_();
  var m = String(s.모둠 || '').trim().match(/^(\d+)\s*모둠$/);
  if (m) {
    var g = Number(m[1]);
    if (g >= 1 && g <= n) return g + '모둠';
  }
  var no = Number(s.번호) || 1;
  return (((no - 1) % n) + 1) + '모둠';
}
/** 학생 번호 → 그 학생이 속한 단위 */
function unitOfNo_(no) {
  var s = objects_(SH.학생).filter(function (x) { return Number(x.번호) === Number(no); })[0];
  return s ? unitOf_(s) : unitList_()[0];
}

// ═════════════════════════════════════════════════════════
// 경로 — 단위마다 다른 길을 간다
// ═════════════════════════════════════════════════════════

function pathOf_(unit) {
  return objects_(SH.경로).filter(function (r) { return String(r.단위) === unit; })
    .map(function (r) {
      return {
        단위: String(r.단위), 순서: Number(r.순서), 도시명: r.도시명,
        구간거리: Number(r.구간거리) || 0, 누적거리: Number(r.누적거리) || 0,
        도착일시: r.도착일시 ? ymd_(r.도착일시) : '', 확인여부: r.확인여부 === true,
        정한사람: String(r.정한사람 || '')
      };
    }).sort(function (a, b) { return a.순서 - b.순서; });
}

function pathSave_(all) {
  replaceAll_(SH.경로, all.map(function (r) {
    return [r.단위, r.순서, r.도시명, r.구간거리, r.누적거리, r.도착일시 || '',
      r.확인여부 === true, r.정한사람 || ''];
  }));
}
function allPaths_() {
  var out = {};
  objects_(SH.경로).forEach(function (r) {
    var u = String(r.단위);
    if (!out[u]) out[u] = [];
    out[u].push({
      단위: u, 순서: Number(r.순서), 도시명: r.도시명,
      구간거리: Number(r.구간거리) || 0, 누적거리: Number(r.누적거리) || 0,
      도착일시: r.도착일시 ? ymd_(r.도착일시) : '', 확인여부: r.확인여부 === true,
      정한사람: String(r.정한사람 || '')
    });
  });
  Object.keys(out).forEach(function (u) { out[u].sort(function (a, b) { return a.순서 - b.순서; }); });
  return out;
}

/** 가까운 미방문 도시 후보. 너무 멀거나 너무 가까운 곳만 고르지 않도록 폭을 준다. */
function nearestUnvisited_(from, visited, n) {
  var m = cityMap_(), origin = m[from];
  if (!origin) return [];
  return cityList_()
    .filter(function (c) { return !visited[c.n]; })
    .map(function (c) { return { n: c.n, r: c.r, item: c.item, icon: c.icon, km: cityKm(origin, c) }; })
    .sort(function (a, b) { return a.km - b.km; })
    .slice(0, n || 6);
}

/**
 * 단위의 경로를 새로 시작한다. 시작 도시는 무작위.
 * baseKm 은 이미 걸어 둔 거리. 초기화해도 그 거리가 사라지지 않도록 기준점으로 삼는다.
 */
function startPath_(unit, baseKm, 피할도시) {
  baseKm = Number(baseKm) || 0;
  피할도시 = 피할도시 || {};
  var list = cityList_();
  // 다른 모둠과 같은 곳에서 출발하면 자동 선정이 같아서 똑같은 길을 간다
  var pool = list.filter(function (c) { return !피할도시[c.n]; });
  if (!pool.length) pool = list;
  var start = pool[Math.floor(Math.random() * pool.length)];
  var rows = [{
    단위: unit, 순서: 0, 도시명: start.n, 구간거리: 0, 누적거리: baseKm,
    도착일시: today_(), 확인여부: false, 정한사람: '시작'
  }];
  var visited = {}; visited[start.n] = 1;
  var next = nearestUnvisited_(start.n, visited, 1)[0];
  if (next) {
    rows.push({
      단위: unit, 순서: 1, 도시명: next.n, 구간거리: next.km, 누적거리: baseKm + next.km,
      도착일시: '', 확인여부: false, 정한사람: '자동'
    });
  }
  return rows;
}

/** 모든 단위의 경로를 확인하고, 없으면 만든다. */
function ensurePaths_(baseMap) {
  var units = unitList_();
  var paths = allPaths_();
  var changed = false, all = [];
  var 쓰인시작 = {};
  units.forEach(function (u) {
    if (paths[u] && paths[u].length) 쓰인시작[paths[u][0].도시명] = 1;
  });
  // 학생이 아직 없는 모둠은 길을 내지 않는다. 배정하면 그때 출발한다.
  var 인원 = {};
  objects_(SH.학생).forEach(function (s) {
    if (s.번호 === '' || s.번호 == null) return;
    var u = unitOf_(s); 인원[u] = (인원[u] || 0) + 1;
  });
  units.forEach(function (u) {
    if (!paths[u] || !paths[u].length) {
      if (!인원[u]) return;
      var row = startPath_(u, baseMap ? baseMap[u] : 0, 쓰인시작);
      쓰인시작[row[0].도시명] = 1;
      all = all.concat(row); changed = true;
    } else all = all.concat(paths[u]);
  });
  Object.keys(paths).forEach(function (u) {
    if (units.indexOf(u) < 0) changed = true;   // 사라진 모둠의 경로는 버린다
  });
  if (changed) pathSave_(all);
  return changed ? allPaths_() : paths;
}

/**
 * 다음 목적지를 바꾼다.
 * 모둠에서 누군가 한 번 정하면 그 구간은 잠긴다. 도착하면 다시 열린다.
 * 선생님은 언제든 바꿀 수 있다 (잘못 정한 걸 풀어 줘야 하므로).
 */
function setNext_(p) {
  var t = tokenInfo_(p.token);
  if (!t) return err_('UNAUTHORIZED', '다시 로그인해 주세요.');
  var unit = String(p.단위 || '');
  if (t.role === 'student') {
    var mine = unitOfNo_(t.no);
    if (unit && unit !== mine) return err_('UNAUTHORIZED', '우리 모둠 것만 정할 수 있어요.');
    unit = mine;
  }
  if (!unit) return err_('VALIDATION', '단위를 알 수 없습니다.');

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('잠시 후 다시 시도해 주세요.');
  try {
    var paths = ensurePaths_();
    var path = paths[unit] || [];
    var arrived = path.filter(function (r) { return r.도착일시; });
    if (!arrived.length) return ok_({ 실패: '아직 출발하지 않았어요.' });

    var pending = path.filter(function (r) { return !r.도착일시; })[0];
    if (t.role === 'student' && pending) {
      var by = String(pending.정한사람 || '');
      if (by && by !== '자동' && by !== String(t.no)) {
        var who = by === '선생님' ? '선생님이' : (nickOf_(by) + '님이');
        return ok_({ 실패: who + ' 이미 정했어요. 다음 도시에 도착하면 다시 정할 수 있어요.' });
      }
    }

    var m = cityMap_();
    if (!m[p.도시명]) return ok_({ 실패: '그런 도시는 없어요.' });
    var visited = {}; arrived.forEach(function (r) { visited[r.도시명] = 1; });
    if (visited[p.도시명]) return ok_({ 실패: '이미 다녀온 도시예요.' });

    var last = arrived[arrived.length - 1];
    var km = cityKm(m[last.도시명], m[p.도시명]);
    var rest = [];
    Object.keys(paths).forEach(function (u) { if (u !== unit) rest = rest.concat(paths[u]); });
    var mine2 = arrived.slice();
    mine2.push({
      단위: unit, 순서: last.순서 + 1, 도시명: p.도시명,
      구간거리: km, 누적거리: last.누적거리 + km, 도착일시: '', 확인여부: false,
      정한사람: t.role === 'teacher' ? '선생님' : String(t.no)
    });
    pathSave_(rest.concat(mine2));
    recompute_();
    flush_();
    return ok_({ 도시명: p.도시명, 거리: km, 정한사람: t.role === 'teacher' ? '선생님' : String(t.no) });
  } finally { lock.releaseLock(); }
}

function nickOf_(no) {
  var s = objects_(SH.학생).filter(function (x) { return String(x.번호) === String(no); })[0];
  return s ? s.별명 : (no + '번');
}

/** 모둠 하나만 처음부터 다시. 선생님만. */
function resetPath_(p) {
  var unit = String(p.단위 || '');
  if (!unit) return { 실패: '어느 모둠인지 알 수 없어요.' };
  if (unitList_().indexOf(unit) < 0) return { 실패: '그런 모둠이 없어요.' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('잠시 후 다시 시도해 주세요.');
  try {
    if (p.기록도삭제) {
      var nos = {};
      objects_(SH.학생).forEach(function (s) {
        if (s.번호 !== '' && unitOf_(s) === unit) nos[Number(s.번호)] = 1;
      });
      replaceAll_(SH.기록, rows_(SH.기록).filter(function (r) { return !nos[Number(r[2])]; }));
    }
    var paths = allPaths_(), rest = [];
    Object.keys(paths).forEach(function (u) { if (u !== unit) rest = rest.concat(paths[u]); });
    pathSave_(rest);   // 비워 두면 recompute_ 가 다른 모둠과 겹치지 않는 새 도시를 뽑는다
    replaceAll_(SH.진행, rows_(SH.진행).filter(function (r) { return String(r[0]) !== unit; }));
    flush_();
    recompute_();
    flush_();

    var 새경로 = pathOf_(unit);
    var 출발 = 새경로.length ? 새경로[0].도시명 : '';
    return {
      단위: unit, 출발도시: 출발,
      다음도시: (새경로.filter(function (r) { return !r.도착일시; })[0] || {}).도시명 || '',
      진행거리: progressMap_()[unit] || 0, 기록삭제: !!p.기록도삭제
    };
  } finally { lock.releaseLock(); }
}

function candidates_(unit) {
  var paths = ensurePaths_();
  var units = unitList_();
  var u = unit && paths[unit] ? unit : units[0];
  var path = paths[u] || [];
  var arrived = path.filter(function (r) { return r.도착일시; });
  var visited = {}; arrived.forEach(function (r) { visited[r.도시명] = 1; });
  var last = arrived.length ? arrived[arrived.length - 1].도시명 : cityList_()[0].n;
  var pending = path.filter(function (r) { return !r.도착일시; })[0];
  var by = pending ? String(pending.정한사람 || '') : '';
  return {
    단위: u, 현재도시: last,
    다음도시: pending ? pending.도시명 : null,
    다음까지: pending ? pending.구간거리 : 0,
    정한사람: by,
    정한이름: (!by || by === '자동') ? '' : (by === '선생님' ? '선생님' : nickOf_(by)),
    방문: Object.keys(visited),
    후보: nearestUnvisited_(last, visited, 8)
  };
}

// ═════════════════════════════════════════════════════════
// 계산 엔진
// ═════════════════════════════════════════════════════════

function gradeInfo_() {
  return GRADE_PRESET[String(cfgGet_('학년군') || '3-4')] || GRADE_PRESET['3-4'];
}
function activityMap_() {
  var col = gradeInfo_().상한열, m = {};
  objects_(SH.활동정의).forEach(function (a) {
    if (!a.활동명) return;
    m[a.활동명] = {
      활동명: a.활동명, MET: Number(a.MET), 단위: a.단위,
      단위크기: Number(a.단위크기) || 1, 단위당km: Number(a.단위당km) || 0,
      상한: Number(a[col]) || 0, 유형: a.유형, 출처: a.출처
    };
  });
  return m;
}
function activeEvent_(dateStr) {
  var d = dateStr || today_(), found = null;
  objects_(SH.이벤트).forEach(function (e) {
    if (e.상태 !== 'active') return;
    var s = ymd_(e.시작일), t = ymd_(e.종료일);
    if (s && d >= s && (!t || d <= t)) found = e;
  });
  return found;
}
function matchEvent_(evt, name) {
  var t = String(evt.대상활동 || '').trim();
  if (!t) return true;
  return t.split(',').map(function (s) { return s.trim(); }).indexOf(name) >= 0;
}
function parseLimits_(s) {
  var o = {};
  String(s || '').split(',').forEach(function (p) {
    var kv = p.split(':');
    if (kv.length === 2 && kv[0].trim()) o[kv[0].trim()] = Number(kv[1]);
  });
  return o;
}

/** 하루치 환산. 순서: 활동별 상한 → 이벤트 배율 → 개인 1일 총 상한 */
function convertDay_(entries, student, actMap, evt) {
  var 총상한 = gradeInfo_().총상한;
  var 개별 = parseLimits_(student && student.개별상한);
  var 누적활동 = {}, 누적거리 = 0, out = [];
  entries.forEach(function (en) {
    var a = actMap[en.활동명]; if (!a) return;
    var qty = Number(en.수량) || 0; if (qty <= 0) return;
    var lim = 개별[en.활동명] != null ? 개별[en.활동명] : a.상한;
    var used = 누적활동[en.활동명] || 0;
    var 유효 = lim > 0 ? Math.max(0, Math.min(qty, lim - used)) : qty;
    누적활동[en.활동명] = used + 유효;
    var km = a.단위당km * (유효 / a.단위크기), evtId = '';
    if (evt && matchEvent_(evt, en.활동명)) { km *= (Number(evt.배율) || 1); evtId = evt.ID; }
    km = Math.max(0, Math.min(km, 총상한 - 누적거리));
    누적거리 += km;
    out.push({
      활동명: en.활동명, 수량: qty, 유효수량: 유효,
      환산km: Math.round(km * 1000) / 1000, 적용이벤트: evtId,
      상한초과: lim > 0 && qty > lim
    });
  });
  return { rows: out, 합계: Math.round(누적거리 * 1000) / 1000, 총상한도달: 누적거리 >= 총상한 - 0.001 };
}

/** 단위별 진행거리 재계산 + 도착 처리 + 다음 목적지 자동 선정 */
function recompute_() {
  var 배율 = Number(cfgGet_('배율')) || 0;
  var 모둠모드 = String(cfgGet_('참여단위')) === '모둠';
  var units = unitList_();
  var byNo = {}, size = {};
  units.forEach(function (u) { size[u] = 0; });
  objects_(SH.학생).forEach(function (s) {
    if (s.번호 === '' || s.번호 == null) return;
    var u = unitOf_(s); byNo[Number(s.번호)] = u; size[u] = (size[u] || 0) + 1;
  });
  var 전체 = Object.keys(byNo).length || 1;
  var 평균 = 모둠모드 ? (전체 / Math.max(1, units.length)) : 1;

  var sum = {};
  units.forEach(function (u) { sum[u] = 0; });
  rows_(SH.기록).forEach(function (r) {
    var u = byNo[Number(r[2])]; if (u == null) return;
    sum[u] = (sum[u] || 0) + (Number(r[6]) || 0);
  });

  var base = {};
  units.forEach(function (u) {
    var b = 모둠모드 ? (평균 / Math.max(1, size[u] || 1)) : 1;
    base[u] = Math.round((sum[u] || 0) * b * 배율 * 100) / 100;
  });
  var paths = ensurePaths_(base);
  var m = cityMap_(), out = [], allRows = [], changed = false;

  units.forEach(function (u) {
    var km = base[u];
    out.push([u, km, new Date()]);

    var path = (paths[u] || []).slice();
    if (!path.length) return;   // 아직 학생이 없어 출발하지 않은 모둠
    var guard = 0;
    while (guard++ < 200) {
      var pending = null;
      for (var i = 0; i < path.length; i++) if (!path[i].도착일시) { pending = path[i]; break; }
      if (!pending) {
        // 다음 목적지가 없으면 가장 가까운 미방문 도시를 자동으로 잡는다
        var visited = {}; path.forEach(function (r) { visited[r.도시명] = 1; });
        var last = path[path.length - 1];
        var nx = nearestUnvisited_(last.도시명, visited, 1)[0];
        if (!nx) break;
        path.push({
          단위: u, 순서: last.순서 + 1, 도시명: nx.n, 구간거리: nx.km,
          누적거리: last.누적거리 + nx.km, 도착일시: '', 확인여부: false, 정한사람: '자동'
        });
        changed = true;
        continue;
      }
      if (km >= pending.누적거리) { pending.도착일시 = today_(); changed = true; continue; }
      break;
    }
    allRows = allRows.concat(path);
  });

  Object.keys(paths).forEach(function (u) {
    if (units.indexOf(u) < 0) changed = true;   // 사라진 단위는 버린다
  });
  if (changed) pathSave_(allRows);
  replaceAll_(SH.진행, out);
  unlockEvents_(allRows);
  return out;
}

/** 어느 단위든 그 도시에 닿으면 지역 이벤트가 학급 전체에 열린다 */
function unlockEvents_(pathRows) {
  var cities = {};
  pathRows.forEach(function (r) { if (r.도착일시) cities[r.도시명] = 1; });
  var sh = sheet_(SH.이벤트);
  rows_(SH.이벤트).forEach(function (r, i) {
    if (r[8] !== 'locked') return;
    var seed = SEED_UNLOCK.filter(function (u) { return u[0] === r[0]; })[0];
    if (seed && cities[seed[1]]) sh.getRange(i + 2, 9).setValue('ready');
  });
}

function progressMap_() {
  var m = {};
  rows_(SH.진행).forEach(function (r) { if (r[0]) m[r[0]] = Number(r[1]) || 0; });
  unitList_().forEach(function (u) { if (m[u] == null) m[u] = 0; });
  return m;
}

// ═════════════════════════════════════════════════════════
// 조회
// ═════════════════════════════════════════════════════════

function getCities_() {
  return {
    도시: cityList_().map(function (c) {
      return { n: c.n, r: c.r, x: cityX(c.lng), y: cityY(c.lat, c.r),
        item: c.item, icon: c.icon, desc: c.desc };
    })
  };
}

function getState_() {
  var cfg = cfgAll_();
  var prog = progressMap_();
  var paths = ensurePaths_();
  var t = today_(), m = cityMap_();

  var 인원 = {}, 오늘 = {}, byNo = {};
  objects_(SH.학생).forEach(function (s) {
    if (s.번호 === '' || s.번호 == null) return;
    var u = unitOf_(s); byNo[Number(s.번호)] = u; 인원[u] = (인원[u] || 0) + 1;
  });
  rows_(SH.기록).forEach(function (r) {
    if (ymd_(r[1]) !== t) return;
    var u = byNo[Number(r[2])]; if (u == null) return;
    오늘[u] = (오늘[u] || 0) + (Number(r[6]) || 0);
  });

  var 배율 = Number(cfg['배율']) || 0;
  var 미확인 = [];

  var 단위목록 = unitList_().map(function (u, i) {
    var km = prog[u] || 0;
    var path = paths[u] || [];
    var arrived = path.filter(function (r) { return r.도착일시; });
    var pending = path.filter(function (r) { return !r.도착일시; })[0] || null;
    var last = arrived.length ? arrived[arrived.length - 1] : null;

    arrived.forEach(function (r) {
      if (r.확인여부) return;
      var c = m[r.도시명] || {};
      미확인.push({
        단위: u, 도시명: r.도시명, 아이템명: c.item, 아이콘: c.icon, 소개글: c.desc, 권역: c.r
      });
    });

    var 위치 = last ? { x: cityX(m[last.도시명].lng), y: cityY(m[last.도시명].lat, m[last.도시명].r) }
                    : { x: 0, y: 0 };
    if (last && pending && pending.구간거리 > 0) {
      var f = Math.max(0, Math.min(1, (km - last.누적거리) / pending.구간거리));
      var a = m[last.도시명], b = m[pending.도시명];
      위치 = { x: cityX(a.lng) + (cityX(b.lng) - cityX(a.lng)) * f,
               y: cityY(a.lat, a.r) + (cityY(b.lat, b.r) - cityY(a.lat, a.r)) * f };
    }
    return {
      이름: u, 색: UNIT_COLORS[i % UNIT_COLORS.length], 인원: 인원[u] || 0,
      진행거리: km, 오늘전진: Math.round((오늘[u] || 0) * 배율 * 100) / 100,
      현재도시: last ? last.도시명 : null,
      다음도시: pending ? pending.도시명 : null,
      다음까지: pending ? Math.round((pending.누적거리 - km) * 10) / 10 : 0,
      구간진행률: (last && pending && pending.구간거리 > 0)
        ? Math.round((km - last.누적거리) / pending.구간거리 * 1000) / 10 : 0,
      방문: arrived.map(function (r) { return r.도시명; }),
      정한사람: pending ? String(pending.정한사람 || '') : '',
      정한이름: (function () {
        var b = pending ? String(pending.정한사람 || '') : '';
        return (!b || b === '자동') ? '' : (b === '선생님' ? '선생님' : nickOf_(b));
      })(),
      아이템수: arrived.length, 단계: Math.min(5, Math.floor(arrived.length / 5)),
      x: Math.round(위치.x * 10) / 10, y: Math.round(위치.y * 10) / 10
    };
  });

  var 시작일 = ymd_(cfg['시작일']);
  var 경과일 = 시작일 ? Math.max(0, Math.floor((new Date(t) - new Date(시작일)) / 86400000)) : 0;
  var evt = activeEvent_(t);

  return {
    학급명: cfg['학급명'], 학년: Number(cfg['학년']) || 4, 반: Number(cfg['반']) || 1,
    학년군: cfg['학년군'], 참여단위: cfg['참여단위'] || '반',
    세팅완료: String(cfg['세팅완료']) === 'true',
    학생입력허용: String(cfg['학생입력허용']) === 'true',
    활동소스: cfg['활동소스'] || '직접',
    목표도시수: Number(cfg['목표도시수']) || DEFAULT_GOAL_CITIES,
    총도시수: cityList_().length,
    운영일수: Number(cfg['운영일수']) || 80, 경과일: 경과일,
    단위목록: 단위목록,
    활성이벤트: evt ? { ID: evt.ID, 제목: evt.제목, 문구: evt.문구,
      배율: Number(evt.배율), 종료일: ymd_(evt.종료일) } : null,
    미확인도착: 미확인
  };
}

function confirmArrivals_() {
  var sh = sheet_(SH.경로), last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 7, last - 1, 1).setValue(true);
  return { ok: true };
}

function getTable_() {
  var g = gradeInfo_();
  return {
    학년군: cfgGet_('학년군'),
    활동소스: cfgGet_('활동소스') || '직접',
    마지막동기화: cfgGet_('마지막동기화') ? ymd_(cfgGet_('마지막동기화')) : '',
    활동: objects_(SH.활동정의).filter(function (a) { return a.활동명; }).map(function (a) {
      return {
        활동명: a.활동명, MET: Number(a.MET), 단위: a.단위, 단위크기: Number(a.단위크기),
        단위당km: Number(a.단위당km), 상한: Number(a[g.상한열]) || 0,
        상한3_4: Number(a.상한3_4) || 0, 상한5_6: Number(a.상한5_6) || 0,
        유형: a.유형, 출처: a.출처
      };
    }),
    총상한: g.총상한
  };
}

function getConfig_() {
  var cfg = cfgAll_();
  return {
    설정: {
      학급명: cfg['학급명'], 학년: Number(cfg['학년']) || 4, 반: Number(cfg['반']) || 1,
      학년군: cfg['학년군'], 인원: Number(cfg['인원']),
      시작일: ymd_(cfg['시작일']), 운영일수: Number(cfg['운영일수']),
      활동량프리셋: cfg['활동량프리셋'], 배율: Number(cfg['배율']),
      참여단위: cfg['참여단위'] || '반', 모둠수: Number(cfg['모둠수']) || 5,
      목표도시수: Number(cfg['목표도시수']) || DEFAULT_GOAL_CITIES,
      학생입력허용: String(cfg['학생입력허용']) === 'true',
      활동소스: cfg['활동소스'] || '직접',
      활동시트URL: String(cfg['활동시트URL'] || ''),
      활동시트탭: String(cfg['활동시트탭'] || ''),
      마지막동기화: cfg['마지막동기화'] ? ymd_(cfg['마지막동기화']) : '',
      학생소스: cfg['학생소스'] || '직접',
      학생시트URL: String(cfg['학생시트URL'] || ''),
      학생시트탭: String(cfg['학생시트탭'] || ''),
      학생동기화: cfg['학생동기화'] ? ymd_(cfg['학생동기화']) : '',
      AI: aiStatus_(),
      세팅완료: String(cfg['세팅완료']) === 'true'
    },
    학생: objects_(SH.학생).filter(function (s) { return s.번호 !== '' && s.번호 != null; })
      .map(function (s) {
        return {
          번호: Number(s.번호), 별명: s.별명, 모둠: String(s.모둠 || ''),
          활동목록: String(s.활동목록 || ''), 개별상한: String(s.개별상한 || ''),
          추천활동: String(s.추천활동 || ''), 프로필소스: s.프로필소스 || '없음',
          중점관리: s.중점관리 === true || s.중점관리 === 'TRUE',
          강점문구: String(s.강점문구 || ''),
          체력카드: s.체력카드 ? JSON.parse(s.체력카드) : null
        };
      })
  };
}

function getRecords_(date) {
  var d = date || today_(), out = {};
  rows_(SH.기록).forEach(function (r) {
    if (ymd_(r[1]) !== d) return;
    var n = Number(r[2]);
    if (!out[n]) out[n] = { 활동: {}, 결석: false };
    if (r[8] === true || r[8] === 'TRUE') out[n].결석 = true;
    else out[n].활동[r[3]] = Number(r[4]);
  });
  return { 날짜: d, 기록: out };
}

// ═════════════════════════════════════════════════════════
// 저장
// ═════════════════════════════════════════════════════════

function saveRecords_(body) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('잠시 후 다시 저장해 주세요.');
  try {
    var date = body.date || today_();
    var actMap = activityMap_(), evt = activeEvent_(date);
    var students = {};
    objects_(SH.학생).forEach(function (s) { if (s.번호 !== '') students[Number(s.번호)] = s; });
    var keep = rows_(SH.기록).filter(function (r) { return ymd_(r[1]) !== date; });
    var 경고 = [], newRows = [];
    (body.rows || []).forEach(function (item) {
      var no = Number(item.번호), st = students[no];
      if (!st) return;
      if (item.결석) {
        newRows.push([Utilities.getUuid(), date, no, '', 0, 0, 0, '', true, new Date()]);
        return;
      }
      var entries = Object.keys(item.활동 || {}).map(function (k) {
        return { 활동명: k, 수량: item.활동[k] };
      });
      var res = convertDay_(entries, st, actMap, evt);
      res.rows.forEach(function (r) {
        newRows.push([Utilities.getUuid(), date, no, r.활동명, r.수량, r.유효수량,
          r.환산km, r.적용이벤트, false, new Date()]);
        if (r.상한초과) 경고.push({ 번호: no, 별명: st.별명, 활동: r.활동명, 유형: '상한' });
      });
      if (res.총상한도달) 경고.push({ 번호: no, 별명: st.별명, 활동: '', 유형: '총량' });
    });
    replaceAll_(SH.기록, keep.concat(newRows));
    recompute_();
    flush_();
    return { 진행: progressMap_(), 저장건수: newRows.length, 경고: 경고 };
  } finally { lock.releaseLock(); }
}

/** 학생 본인 기록. 오늘 것만, 자기 번호만. */
function saveMyRecord_(no, body) {
  if (String(cfgGet_('학생입력허용')) !== 'true') {
    return { 실패: '지금은 선생님이 대신 입력하고 있어요.' };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('잠시 후 다시 저장해 주세요.');
  try {
    var date = today_();
    var st = objects_(SH.학생).filter(function (s) { return Number(s.번호) === no; })[0];
    if (!st) return { 실패: '명단에 없는 번호예요.' };
    var res = convertDay_(
      Object.keys(body.활동 || {}).map(function (k) { return { 활동명: k, 수량: body.활동[k] }; }),
      st, activityMap_(), activeEvent_(date));
    var keep = rows_(SH.기록).filter(function (r) {
      return !(ymd_(r[1]) === date && Number(r[2]) === no);
    });
    var mine = res.rows.map(function (r) {
      return [Utilities.getUuid(), date, no, r.활동명, r.수량, r.유효수량,
        r.환산km, r.적용이벤트, false, new Date()];
    });
    replaceAll_(SH.기록, keep.concat(mine));
    recompute_();
    return { 오늘거리: res.합계, 총상한도달: res.총상한도달, 진행: progressMap_() };
  } finally { lock.releaseLock(); }
}

function getMe_(no) {
  var st = objects_(SH.학생).filter(function (s) { return Number(s.번호) === no; })[0];
  if (!st) return { 실패: '명단에 없어요.' };
  var d = today_(), 활동 = {};
  rows_(SH.기록).forEach(function (r) {
    if (ymd_(r[1]) === d && Number(r[2]) === no && r[3]) 활동[r[3]] = Number(r[4]);
  });
  var 누적 = 0;
  rows_(SH.기록).forEach(function (r) { if (Number(r[2]) === no) 누적 += Number(r[6]) || 0; });
  return {
    번호: no, 별명: st.별명, 모둠: String(st.모둠 || ''), 단위: unitOfNo_(no),
    활동목록: String(st.활동목록 || ''), 개별상한: String(st.개별상한 || ''),
    추천활동: String(st.추천활동 || ''),
    체력카드: st.체력카드 ? JSON.parse(st.체력카드) : null,
    오늘활동: 활동, 내누적: Math.round(누적 * 10) / 10,
    입력허용: String(cfgGet_('학생입력허용')) === 'true'
  };
}

function saveSetup_(body) {
  var 옛단위 = String(cfgGet_('참여단위') || '반');
  var 옛모둠수 = Number(cfgGet_('모둠수')) || 5;
  var g = GRADE_PRESET[body.학년군] || GRADE_PRESET['3-4'];
  var 예상 = g[body.활동량프리셋] || g['보통'];
  var 인원 = Math.max(1, Number(body.인원) || 25);
  var 일수 = Math.max(1, Number(body.운영일수) || 80);
  var 모둠모드 = body.참여단위 === '모둠';
  var 모둠수 = Math.max(2, Math.min(8, Number(body.모둠수) || 5));
  var 목표 = Math.max(5, Math.min(90, Number(body.목표도시수) || DEFAULT_GOAL_CITIES));
  var 기준인원 = 모둠모드 ? (인원 / 모둠수) : 인원;

  var prog = progressMap_(), 최대 = 0;
  Object.keys(prog).forEach(function (k) { 최대 = Math.max(최대, prog[k]); });
  var 목표거리 = 목표 * AVG_HOP_KM;
  var 잔여거리 = Math.max(1, 목표거리 - 최대);
  var 시작 = body.시작일 || today_();
  var 경과 = Math.max(0, Math.floor((new Date(today_()) - new Date(시작)) / 86400000));
  var 잔여일수 = Math.max(1, 일수 - 경과);
  var 배율 = Math.max(0.01, Math.round((잔여거리 / (예상 * 기준인원 * 잔여일수)) * 100) / 100);

  cfgSet_('학급명', body.학급명 || '우리 반');
  cfgSet_('학년', Math.max(1, Math.min(6, Number(body.학년) || 4)));
  cfgSet_('반', Math.max(1, Number(body.반) || 1));
  cfgSet_('학년군', body.학년군);
  cfgSet_('인원', 인원);
  cfgSet_('참여단위', 모둠모드 ? '모둠' : '반');
  cfgSet_('모둠수', 모둠수);
  cfgSet_('목표도시수', 목표);
  cfgSet_('시작일', 시작);
  cfgSet_('운영일수', 일수);
  cfgSet_('활동량프리셋', body.활동량프리셋);
  cfgSet_('배율', 배율);
  if (body.학생입력허용 != null) cfgSet_('학생입력허용', body.학생입력허용 ? 'true' : 'false');
  cfgSet_('세팅완료', 'true');
  _cfgCache = null;

  // 모둠 수를 바꾸면 학생을 번호 순으로 고르게 다시 나눌 수 있다.
  // 시트에서 명단을 가져오는 중이면 시트 값을 덮지 않는다.
  var 재배정 = 0;
  if (모둠모드 && body.모둠재배정 && String(cfgGet_('학생소스')) !== '시트') {
    var sh = sheet_(SH.학생), data = rows_(SH.학생);
    data.forEach(function (r, i) {
      if (r[0] === '' || r[0] == null) return;
      sh.getRange(i + 2, 3).setValue(((재배정++ % 모둠수) + 1) + '모둠');
    });
  }

  // 단위 자체가 바뀌면 경로를 처음부터 다시 짠다
  var 모둠수변경 = 모둠모드 && Number(옛모둠수) !== 모둠수;
  if (body.단위변경 || body.경로초기화 || 옛단위 !== (모둠모드 ? '모둠' : '반')) {
    replaceAll_(SH.경로, []); replaceAll_(SH.진행, []);
  } else if (모둠수변경) {
    // 모둠 수만 바뀌면 남는 모둠의 경로만 버리고 나머지는 지킨다
    var 살릴단위 = {};
    unitList_().forEach(function (u) { 살릴단위[u] = 1; });
    var keep = [];
    var all = allPaths_();
    Object.keys(all).forEach(function (u) { if (살릴단위[u]) keep = keep.concat(all[u]); });
    pathSave_(keep);
    replaceAll_(SH.진행, rows_(SH.진행).filter(function (r) { return 살릴단위[String(r[0])]; }));
  }
  flush_();
  recompute_();
  flush_();
  return {
    배율: 배율, 참여단위: 모둠모드 ? '모둠' : '반', 모둠수: 모둠수,
    단위: unitList_(), 모둠수변경: 모둠수변경, 재배정: 재배정,
    인원별: (function () {
      var c = {};
      objects_(SH.학생).forEach(function (st) {
        if (st.번호 === '' || st.번호 == null) return;
        var u = unitOf_(st); c[u] = (c[u] || 0) + 1;
      });
      return c;
    })(),
    하루전진: Math.round(예상 * 기준인원 * 배율 * 10) / 10, 목표거리: 목표거리
  };
}

function saveStudents_(body) {
  if (String(cfgGet_('학생소스')) === '시트') {
    return { 실패: '지금은 구글 시트에서 명단을 가져오고 있어요. 시트를 고치고 "지금 가져오기"를 눌러 주세요.' };
  }
  var exist = {};
  objects_(SH.학생).forEach(function (s) { if (s.번호 !== '') exist[Number(s.번호)] = s; });
  var rows = (body.rows || []).filter(function (r) { return r.번호 && r.별명; }).map(function (r) {
    var old = exist[Number(r.번호)] || {};
    return [
      Number(r.번호), r.별명, r.모둠 || '', r.활동목록 || '', r.개별상한 || '',
      old.추천활동 || '', old.프로필소스 || '없음', old.프로필갱신일 || '',
      r.중점관리 === true, old.강점문구 || '', old.체력카드 || ''
    ];
  });
  replaceAll_(SH.학생, rows);
  cfgSet_('인원', rows.length);
  _cfgCache = null;
  recompute_();
  flush_();
  return { 인원: rows.length, 단위: unitList_() };
}

/**
 * 활동 목록을 다른 구글 시트에서 가져온다.
 * 시트 첫 줄은 머리글이어야 하고, 활동명·단위·단위크기·단위당km 네 열은 반드시 있어야 한다.
 */
/** 다른 구글 시트를 연다. 실패 이유를 사람이 읽을 수 있게 돌려준다. */
function openSheet_(url, tab) {
  url = String(url || '').trim();
  if (!url) return { 실패: '가져올 구글 시트 주소를 먼저 넣어 주세요.' };
  var src;
  try { src = SpreadsheetApp.openByUrl(url); }
  catch (e) {
    return { 실패: '시트를 열 수 없어요. 주소가 맞는지, 그리고 이 앱을 만든 계정에게 ' +
      '보기 권한을 주었는지 확인해 주세요.' };
  }
  tab = String(tab || '').trim();
  var sh = tab ? src.getSheetByName(tab) : src.getSheets()[0];
  if (!sh) return { 실패: '"' + tab + '" 탭을 찾을 수 없어요.' };
  var data = sh.getDataRange().getValues();
  if (data.length < 2) return { 실패: '시트에 내용이 없어요.' };
  var col = {};
  data[0].forEach(function (h, i) { col[String(h).trim()] = i; });
  return { src: src, sh: sh, data: data, col: col };
}

/**
 * 학생 명단을 다른 구글 시트에서 가져온다.
 * 번호로 맞춰서 이름과 모둠만 갱신하고, 앱이 만든 추천 활동·체력 카드는 그대로 둔다.
 */
function pullStudents_() {
  var o = openSheet_(cfgGet_('학생시트URL'), cfgGet_('학생시트탭'));
  if (o.실패) return o;

  if (o.col['번호'] == null) return { 실패: '"번호" 열이 없어요. 첫 줄을 머리글로 만들어 주세요.' };
  var 이름열 = o.col['별명'] != null ? '별명' : (o.col['이름'] != null ? '이름' : null);
  if (!이름열) return { 실패: '"별명"(또는 "이름") 열이 없어요.' };

  var 기존 = {};
  objects_(SH.학생).forEach(function (s) {
    if (s.번호 !== '' && s.번호 != null) 기존[Number(s.번호)] = s;
  });

  function cell(r, key, dflt) {
    if (o.col[key] == null) return dflt;
    var v = r[o.col[key]];
    return (v === '' || v == null) ? dflt : v;
  }

  var rows = [], 본번호 = {}, 새로 = 0, 갱신 = 0;
  o.data.slice(1).forEach(function (r) {
    var no = Number(r[o.col['번호']]);
    if (!no || 본번호[no]) return;
    var name = String(r[o.col[이름열]] || '').trim();
    if (!name) return;
    본번호[no] = 1;
    var old = 기존[no] || {};
    if (기존[no]) 갱신++; else 새로++;
    rows.push([
      no, name,
      String(cell(r, '모둠', old.모둠 || '')).trim(),
      String(cell(r, '활동목록', old.활동목록 || '')).trim(),
      String(cell(r, '개별상한', old.개별상한 || '')).trim(),
      // 아래는 앱이 만든 값. 시트에 없으므로 그대로 지킨다.
      old.추천활동 || '', old.프로필소스 || '없음', old.프로필갱신일 || '',
      (function () {
        var v = cell(r, '중점관리', null);
        if (v == null) return old.중점관리 === true || old.중점관리 === 'TRUE';
        return v === true || String(v).trim() === 'TRUE' || String(v).trim() === 'O' ||
               String(v).trim() === 'Y' || String(v).trim() === '1' || String(v).trim() === '중점';
      })(),
      old.강점문구 || '', old.체력카드 || ''
    ]);
  });
  if (!rows.length) return { 실패: '가져올 학생이 없어요. 번호와 이름이 채워져 있는지 봐 주세요.' };

  var 사라짐 = Object.keys(기존).filter(function (n) { return !본번호[Number(n)]; })
    .map(function (n) { return 기존[Number(n)].별명; });

  rows.sort(function (a, b) { return a[0] - b[0]; });
  replaceAll_(SH.학생, rows);
  cfgSet_('인원', rows.length);
  cfgSet_('학생동기화', new Date());
  _cfgCache = null;
  recompute_();
  return {
    건수: rows.length, 새로: 새로, 갱신: 갱신, 사라짐: 사라짐,
    시트: o.src.getName(), 탭: o.sh.getName(),
    실명주의: 이름열 === '이름'
  };
}

function setStudentSource_(body) {
  var 소스 = body.학생소스 === '시트' ? '시트' : '직접';
  cfgSet_('학생소스', 소스);
  if (body.학생시트URL != null) cfgSet_('학생시트URL', String(body.학생시트URL).trim());
  if (body.학생시트탭 != null) cfgSet_('학생시트탭', String(body.학생시트탭).trim());
  _cfgCache = null;
  if (소스 === '시트' && body.바로가져오기) return pullStudents_();
  return { 학생소스: 소스 };
}

function pullActivities_() {
  var o = openSheet_(cfgGet_('활동시트URL'), cfgGet_('활동시트탭'));
  if (o.실패) return o;
  var src = o.src, sh = o.sh, data = o.data, col = o.col;
  var 필수 = ['활동명', '단위', '단위크기', '단위당km'];
  var 없음 = 필수.filter(function (k) { return col[k] == null; });
  if (없음.length) return { 실패: '이 열이 없어요: ' + 없음.join(', ') + '. 첫 줄을 머리글로 만들어 주세요.' };

  var 기존 = {};
  objects_(SH.활동정의).forEach(function (a) { if (a.활동명) 기존[a.활동명] = a; });

  var rows = [], 이름들 = {};
  data.slice(1).forEach(function (r) {
    var name = String(r[col['활동명']] || '').trim();
    if (!name || 이름들[name]) return;
    이름들[name] = 1;
    var old = 기존[name] || {};
    var 크기 = Number(r[col['단위크기']]) || Number(old.단위크기) || 1;
    function pick(key, fallback) {
      if (col[key] != null && r[col[key]] !== '' && r[col[key]] != null) return Number(r[col[key]]);
      return fallback;
    }
    var 상한공통 = pick('하루최대', null);
    rows.push([
      name,
      pick('MET', Number(old.MET) || 0),
      String(r[col['단위']] || old.단위 || '회'),
      크기,
      Math.round((Number(r[col['단위당km']]) || Number(old.단위당km) || 0) * 1000) / 1000,
      pick('상한3_4', 상한공통 != null ? 상한공통 : (Number(old.상한3_4) || 크기 * 100)),
      pick('상한5_6', 상한공통 != null ? 상한공통 : (Number(old.상한5_6) || 크기 * 100)),
      String((col['유형'] != null && r[col['유형']]) || old.유형 || '지구력'),
      '시트 연동 (' + today_().slice(5) + ')'
    ]);
  });
  if (!rows.length) return { 실패: '가져올 활동이 없어요.' };

  replaceAll_(SH.활동정의, rows);
  cfgSet_('마지막동기화', new Date());
  _cfgCache = null;
  recompute_();
  return { 건수: rows.length, 시트: src.getName(), 탭: sh.getName() };
}

function setSource_(body) {
  var 소스 = body.활동소스 === '시트' ? '시트' : '직접';
  cfgSet_('활동소스', 소스);
  if (body.활동시트URL != null) cfgSet_('활동시트URL', String(body.활동시트URL).trim());
  if (body.활동시트탭 != null) cfgSet_('활동시트탭', String(body.활동시트탭).trim());
  _cfgCache = null;
  if (소스 === '시트' && body.바로가져오기) return pullActivities_();
  return { 활동소스: 소스 };
}

function saveTable_(body) {
  if (String(cfgGet_('활동소스')) === '시트') {
    return { 실패: '지금은 구글 시트에서 가져오는 중이에요. 시트를 고치고 "지금 가져오기"를 눌러 주세요.' };
  }
  var rows = (body.rows || []).filter(function (r) { return r.활동명; }).map(function (r) {
    return [r.활동명, Number(r.MET) || 0, r.단위, Number(r.단위크기) || 1,
      Math.round((Number(r.단위당km) || 0) * 1000) / 1000,
      Number(r.상한3_4) || 0, Number(r.상한5_6) || 0,
      r.유형 || '지구력', r.출처 || '교사 수정 (' + today_().slice(5) + ')'];
  });
  replaceAll_(SH.활동정의, rows);
  recompute_();
  return { 건수: rows.length };
}

// ═════════════════════════════════════════════════════════
// 이벤트
// ═════════════════════════════════════════════════════════

var MAX_MULT = 2.0, MAX_DAYS = 7;

function metrics_() {
  var students = objects_(SH.학생).filter(function (s) { return s.번호 !== ''; });
  var 인원 = students.length || 1;
  var t = new Date(today_()), recent = {}, lastSeen = {};
  rows_(SH.기록).forEach(function (r) {
    var d = ymd_(r[1]); if (!d) return;
    var diff = Math.floor((t - new Date(d)) / 86400000), no = Number(r[2]);
    if (diff >= 0 && diff < 3) recent[no] = true;
    if (lastSeen[no] == null || diff < lastSeen[no]) lastSeen[no] = diff;
  });
  var 미기록 = 0;
  students.forEach(function (s) {
    var d = lastSeen[Number(s.번호)];
    if (d == null || d >= 5) 미기록++;
  });
  var cfg = cfgAll_(), 시작일 = ymd_(cfg['시작일']);
  var 경과 = 시작일 ? Math.max(1, Math.floor((t - new Date(시작일)) / 86400000)) : 1;
  var 목표거리 = (Number(cfg['목표도시수']) || DEFAULT_GOAL_CITIES) * AVG_HOP_KM;
  var 예정 = 목표거리 * (경과 / (Number(cfg['운영일수']) || 80));
  var pm = progressMap_(), 진행 = 0;
  Object.keys(pm).forEach(function (k) { 진행 = Math.max(진행, pm[k]); });
  return {
    기록률: Math.round((Object.keys(recent).length / 인원) * 100) / 100,
    장기미기록: 미기록,
    진도격차: 예정 > 0 ? Math.round((진행 / 예정) * 100) / 100 : 1,
    인원: 인원
  };
}

function getEvents_() {
  return {
    이벤트: objects_(SH.이벤트).filter(function (e) { return e.ID; }).map(function (e) {
      return { ID: e.ID, 종류: e.종류, 제목: e.제목, 문구: e.문구, 대상활동: e.대상활동,
        배율: Number(e.배율), 시작일: ymd_(e.시작일), 종료일: ymd_(e.종료일), 상태: e.상태 };
    }),
    활성: activeEvent_(today_()), 지표: metrics_()
  };
}

function nextDay_(d) { return addDays_(d, 1); }
function addDays_(d, n) {
  var x = new Date(d); x.setDate(x.getDate() + n);
  return Utilities.formatDate(x, 'Asia/Seoul', 'yyyy-MM-dd');
}

function approveEvent_(body) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('잠시 후 다시 시도해 주세요.');
  try {
    var sh = sheet_(SH.이벤트), data = rows_(SH.이벤트);
    for (var i = 0; i < data.length; i++) {
      if ((data[i][8] === 'active' || data[i][8] === 'scheduled') && data[i][0] !== body.ID) {
        return { 실패: '이미 진행 중인 이벤트가 있습니다. 먼저 꺼 주세요.' };
      }
    }
    if (/[0-9]+\s*번|[가-힣]{2,4}\s*학생/.test(String(body.문구 || ''))) {
      return { 실패: '이벤트 문구에 특정 학생을 지목할 수 없습니다.' };
    }
    var 배율 = Math.min(MAX_MULT, Math.max(1, Number(body.배율) || 1));
    var 일수 = Math.min(MAX_DAYS, Math.max(1, Number(body.기간일수) || 3));
    var 시작 = body.시작일 || nextDay_(today_());
    if (시작 <= today_()) 시작 = nextDay_(today_());
    var 종료 = addDays_(시작, 일수 - 1);
    var idx = -1;
    for (var j = 0; j < data.length; j++) if (data[j][0] === body.ID) idx = j;
    var row = [body.ID, body.종류 || '해금', body.제목, body.문구, body.대상활동 || '', 배율, 시작, 종료, 'active'];
    if (idx >= 0) sh.getRange(idx + 2, 1, 1, 9).setValues([row]); else sh.appendRow(row);
    sheet_(SH.이벤트로그).appendRow([body.ID, JSON.stringify(metrics_()),
      JSON.stringify(body.초안 || {}), JSON.stringify(row), new Date(), '승인']);
    return { 시작일: 시작, 종료일: 종료, 배율: 배율 };
  } finally { lock.releaseLock(); }
}

function cancelEvent_(body) {
  var sh = sheet_(SH.이벤트), data = rows_(SH.이벤트);
  for (var i = 0; i < data.length; i++) {
    if (data[i][0] === body.ID) {
      var seed = SEED_UNLOCK.filter(function (u) { return u[0] === body.ID; })[0];
      sh.getRange(i + 2, 9).setValue(seed ? 'ready' : 'cancelled');
      if (seed) { sh.getRange(i + 2, 7).setValue(''); sh.getRange(i + 2, 8).setValue(''); }
      return { ID: body.ID };
    }
  }
  return { 실패: '이벤트를 찾을 수 없습니다.' };
}

// ═════════════════════════════════════════════════════════
// PAPS — 등급도 요인 이름도 저장하지 않는다
// ═════════════════════════════════════════════════════════

function mapPaps_(body) {
  var sh = sheet_(SH.학생), data = rows_(SH.학생), idx = {};
  data.forEach(function (r, i) { idx[Number(r[0])] = i; });
  var actMap = activityMap_(), 결과 = [];

  (body.rows || []).forEach(function (r) {
    var i = idx[Number(r.번호)];
    if (i == null) return;
    var 등급 = { '심폐지구력': Number(r.심폐), '유연성': Number(r.유연성),
      '근력': Number(r.근력), '순발력': Number(r.순발력) };
    var 유효 = Object.keys(등급).filter(function (k) { return 등급[k] >= 1 && 등급[k] <= 5; });
    if (!유효.length) return;

    var 약한 = 유효.filter(function (k) { return 등급[k] >= 4; })
      .sort(function (a, b) { return 등급[b] - 등급[a]; }).slice(0, 2);
    if (!약한.length) 약한 = 유효.filter(function (k) { return 등급[k] === 3; }).slice(0, 1);
    if (!약한.length) 약한 = ['유연성'];
    var 강한 = 유효.filter(function (k) { return 등급[k] <= 2; })
      .sort(function (a, b) { return 등급[a] - 등급[b]; }).slice(0, 1);

    var 허용 = String(data[i][3] || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean);
    function 가능_(a) {
      if (!actMap[a] || !actMap[a].상한) return false;
      return !허용.length || 허용.indexOf(a) >= 0;
    }
    var pools = 약한.map(function (f) { return (PAPS_MAP[f] || []).filter(가능_); });
    var 추천 = [], guard = 0;
    while (추천.length < 3 && guard++ < 30) {
      var moved = false;
      for (var p = 0; p < pools.length && 추천.length < 3; p++) {
        if (!pools[p].length) continue;
        var a = pools[p].shift();
        if (추천.indexOf(a) < 0) { 추천.push(a); moved = true; }
      }
      if (!moved) break;
    }
    if (추천.length < 2) {
      유효.filter(function (k) { return 등급[k] === 3; })
        .concat(['유연성', '심폐지구력', '근력', '순발력'])
        .forEach(function (f) {
          (PAPS_MAP[f] || []).filter(가능_).forEach(function (a) {
            if (추천.length < 3 && 추천.indexOf(a) < 0) 추천.push(a);
          });
        });
    }
    if (r.중점관리) {
      var 심폐 = PAPS_MAP['심폐지구력'];
      if (!추천.some(function (a) { return 심폐.indexOf(a) >= 0; })) {
        추천.unshift(심폐.filter(가능_)[0] || '걷기');
        추천 = 추천.slice(0, 3);
      }
    }
    sh.getRange(i + 2, 6).setValue(추천.join(','));
    sh.getRange(i + 2, 7).setValue('PAPS');
    sh.getRange(i + 2, 8).setValue(today_());
    sh.getRange(i + 2, 9).setValue(r.중점관리 === true);
    // 요인 이름은 등급에서 나온 정보다. 완성된 칭찬 문장만 남긴다.
    sh.getRange(i + 2, 10).setValue(strongLine_(강한[0], Number(r.번호) || 0));
    결과.push({ 번호: Number(r.번호), 약한: 약한, 강한: 강한, 추천: 추천 });
  });
  return { 처리: 결과.length, 결과: 결과 };
}

function buildFallbackProfiles() {
  var actMap = activityMap_();
  var students = objects_(SH.학생).filter(function (s) { return s.번호 !== ''; });
  var byType = {};
  students.forEach(function (s) { byType[Number(s.번호)] = { 지구력: 0, 근력: 0, 순발력: 0, 유연성: 0 }; });
  rows_(SH.기록).forEach(function (r) {
    var a = actMap[r[3]]; if (!a) return;
    var b = byType[Number(r[2])]; if (!b) return;
    b[a.유형] = (b[a.유형] || 0) + (Number(r[6]) || 0);
  });
  var types = ['지구력', '근력', '순발력', '유연성'], median = {};
  types.forEach(function (t) {
    var v = students.map(function (s) { return byType[Number(s.번호)][t] || 0; })
      .sort(function (a, b) { return a - b; });
    median[t] = v.length ? v[Math.floor(v.length / 2)] : 0;
  });
  var sh = sheet_(SH.학생);
  rows_(SH.학생).forEach(function (r, i) {
    if (r[6] === 'PAPS') return;
    var b = byType[Number(r[0])]; if (!b) return;
    var 약한 = types.filter(function (t) { return b[t] < median[t] * 0.5; }).slice(0, 2);
    if (!약한.length) 약한 = ['유연성'];
    var 추천 = [];
    Object.keys(actMap).forEach(function (name) {
      if (약한.indexOf(actMap[name].유형) >= 0 && 추천.length < 3) 추천.push(name);
    });
    sh.getRange(i + 2, 6).setValue(추천.join(','));
    sh.getRange(i + 2, 7).setValue('활동기록');
    sh.getRange(i + 2, 8).setValue(today_());
  });
  return students.length;
}

// ═════════════════════════════════════════════════════════
// AI — 키가 없으면 폴백 문구로 동작
// ═════════════════════════════════════════════════════════

/* ── AI 키는 스크립트 속성에만 둔다. 시트에도, 응답에도, 코드에도 넣지 않는다. ── */

var AI_PROVIDERS = {
  solar:  { 이름: '업스테이지 Solar', 키속성: 'SOLAR_API_KEY',  기본모델: 'solar-pro2',
            발급처: 'console.upstage.ai', 예시키: 'up_ 으로 시작하는 키' },
  gemini: { 이름: '구글 Gemini',     키속성: 'GEMINI_API_KEY', 기본모델: 'gemini-2.5-flash',
            발급처: 'aistudio.google.com/apikey', 예시키: 'AIza 로 시작하는 키' }
};

function aiProvider_() {
  var p = String(cfgGet_('AI제공자') || 'solar');
  return AI_PROVIDERS[p] ? p : 'solar';
}
function aiModel_() {
  var m = String(cfgGet_('AI모델') || '').trim();
  return m || AI_PROVIDERS[aiProvider_()].기본모델;
}
function aiKeyOf_(prov) {
  return PropertiesService.getScriptProperties().getProperty(AI_PROVIDERS[prov].키속성);
}
function aiKey_() { return aiKeyOf_(aiProvider_()); }
function aiOn_() { return !!aiKey_() && String(cfgGet_('AI기능활성')) === 'true'; }

/** 로그나 오류 메시지에 키가 섞여 나가지 않도록 지운다. */
function mask_(text, key) {
  var s = String(text == null ? '' : text);
  if (key) s = s.split(key).join('••••••');
  // 혹시 다른 제공자 키가 섞여도 지운다
  Object.keys(AI_PROVIDERS).forEach(function (p) {
    var k = aiKeyOf_(p);
    if (k) s = s.split(k).join('••••••');
  });
  return s.slice(0, 220);
}

function aiStatus_() {
  var props = PropertiesService.getScriptProperties();
  var prov = aiProvider_();
  var 제공자 = Object.keys(AI_PROVIDERS).map(function (p) {
    var k = aiKeyOf_(p);
    return {
      id: p, 이름: AI_PROVIDERS[p].이름, 기본모델: AI_PROVIDERS[p].기본모델,
      발급처: AI_PROVIDERS[p].발급처, 예시키: AI_PROVIDERS[p].예시키,
      키설정됨: !!k, 끝자리: k ? ('••••' + k.slice(-4)) : ''
    };
  });
  return {
    제공자: prov, 제공자목록: 제공자, 모델: aiModel_(),
    모델직접: String(cfgGet_('AI모델') || ''),
    키설정됨: !!aiKey_(),
    끝자리: aiKey_() ? ('••••' + aiKey_().slice(-4)) : '',
    활성: String(cfgGet_('AI기능활성')) === 'true',
    최근성공: props.getProperty('AI_OK') || '',
    최근오류: props.getProperty('AI_ERR') || ''
  };
}

function setAiKey_(body) {
  var props = PropertiesService.getScriptProperties();
  var prov = AI_PROVIDERS[body.제공자] ? body.제공자 : aiProvider_();
  if (body.삭제) {
    props.deleteProperty(AI_PROVIDERS[prov].키속성);
    props.deleteProperty('AI_ERR'); props.deleteProperty('AI_OK');
    if (prov === aiProvider_()) cfgSet_('AI기능활성', 'false');
    return aiStatus_();
  }
  var k = String(body.key || '').trim();
  if (!k) return { 실패: '키를 넣어 주세요.' };
  if (k.length < 20) return { 실패: '키가 너무 짧아요. 복사할 때 빠진 부분이 없는지 봐 주세요.' };
  props.setProperty(AI_PROVIDERS[prov].키속성, k);
  props.deleteProperty('AI_ERR');
  cfgSet_('AI제공자', prov);
  if (body.모델 != null) cfgSet_('AI모델', String(body.모델).trim());
  cfgSet_('AI기능활성', body.활성 === false ? 'false' : 'true');
  _cfgCache = null;
  return aiStatus_();
}

/** 제공자나 모델만 바꾼다 */
function setAiProvider_(body) {
  var prov = AI_PROVIDERS[body.제공자] ? body.제공자 : aiProvider_();
  cfgSet_('AI제공자', prov);
  if (body.모델 != null) cfgSet_('AI모델', String(body.모델).trim());
  if (!aiKeyOf_(prov)) cfgSet_('AI기능활성', 'false');
  PropertiesService.getScriptProperties().deleteProperty('AI_ERR');
  _cfgCache = null;
  return aiStatus_();
}

function setAiOn_(body) {
  if (body.활성 && !aiKey_()) {
    return { 실패: AI_PROVIDERS[aiProvider_()].이름 + ' 키를 먼저 넣어 주세요.' };
  }
  cfgSet_('AI기능활성', body.활성 ? 'true' : 'false');
  _cfgCache = null;
  return aiStatus_();
}

/** 키가 실제로 통하는지 한 번 불러 본다. 키는 돌려주지 않는다. */
function aiTest_() {
  if (!aiKey_()) return { 실패: AI_PROVIDERS[aiProvider_()].이름 + ' 키를 먼저 넣어 주세요.' };
  var r = callAI_('JSON만 출력한다. 형식: {"인사":"12자 이내"}',
    '초등학생에게 건넬 짧은 인사말 하나만.');
  if (!r) {
    return { 실패: PropertiesService.getScriptProperties().getProperty('AI_ERR') ||
      '응답을 받지 못했어요. 키와 모델 이름을 확인해 주세요.' };
  }
  return { 성공: true, 제공자: AI_PROVIDERS[aiProvider_()].이름, 모델: aiModel_(),
    응답: String(r.인사 || JSON.stringify(r)).slice(0, 40) };
}

/** 제공자에 맞게 부른다. 어느 쪽이든 JSON 객체를 돌려주거나 null. */
function callAI_(system, user) {
  var prov = aiProvider_(), key = aiKey_(), model = aiModel_();
  var props = PropertiesService.getScriptProperties();
  if (!key) { props.setProperty('AI_ERR', '키가 없습니다.'); return null; }
  try {
    var r = (prov === 'gemini')
      ? fetchGemini_(system, user, key, model)
      : fetchSolar_(system, user, key, model);
    if (r.err) { props.setProperty('AI_ERR', mask_(r.err, key)); return null; }
    var out = JSON.parse(String(r.text).replace(/```json|```/g, '').trim());
    props.setProperty('AI_OK', today_() + ' · ' + AI_PROVIDERS[prov].이름);
    props.deleteProperty('AI_ERR');
    return out;
  } catch (e) {
    props.setProperty('AI_ERR', mask_(e && e.message ? e.message : e, key));
    return null;
  }
}

function fetchSolar_(system, user, key, model) {
  var res = UrlFetchApp.fetch('https://api.upstage.ai/v1/chat/completions', {
    method: 'post', contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + key },
    payload: JSON.stringify({ model: model, temperature: 0.7,
      messages: [{ role: 'system', content: system }, { role: 'user', content: user }] }),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode(), body = res.getContentText();
  if (code !== 200) return { err: solarErr_(code, body, model) };
  return { text: JSON.parse(body).choices[0].message.content };
}

function solarErr_(code, body, model) {
  if (code === 401) return '업스테이지 키가 올바르지 않아요 (401).';
  if (code === 404) return '"' + model + '" 모델을 찾을 수 없어요 (404). 모델 이름을 확인해 주세요.';
  if (code === 429) return '요청이 너무 많아요. 잠시 뒤에 다시 해 주세요 (429).';
  return '업스테이지 응답 코드 ' + code + ' · ' + body;
}

/** 제미나이는 키를 주소가 아니라 헤더에 싣는다. 주소에 넣으면 기록에 남을 수 있다. */
function fetchGemini_(system, user, key, model) {
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
    encodeURIComponent(model) + ':generateContent';
  var res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({
      systemInstruction: { parts: [{ text: system }] },
      contents: [{ role: 'user', parts: [{ text: user }] }],
      generationConfig: { temperature: 0.7, responseMimeType: 'application/json' }
    }),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode(), body = res.getContentText();
  if (code !== 200) return { err: geminiErr_(code, body, model) };
  var j = JSON.parse(body);
  if (!j.candidates || !j.candidates.length) {
    return { err: '제미나이가 답을 만들지 못했어요. 잠시 뒤에 다시 해 주세요.' };
  }
  var parts = j.candidates[0].content && j.candidates[0].content.parts;
  if (!parts || !parts.length) return { err: '제미나이 응답이 비어 있어요.' };
  return { text: parts[0].text };
}

function geminiErr_(code, body, model) {
  if (code === 400) return '제미나이 키가 올바르지 않거나 요청이 잘못됐어요 (400). 키를 다시 확인해 주세요.';
  if (code === 403) return '이 키로는 제미나이를 쓸 수 없어요 (403). 키에 권한이 있는지 봐 주세요.';
  if (code === 404) return '"' + model + '" 모델을 찾을 수 없어요 (404). 모델 이름을 확인해 주세요.';
  if (code === 429) return '요청이 너무 많아요. 잠시 뒤에 다시 해 주세요 (429).';
  return '제미나이 응답 코드 ' + code + ' · ' + body;
}

var BANNED = ['살', '체중', '몸무게', '비만', '뚱뚱', '날씬', '다이어트', '식단', '칼로리',
  'BMI', '등급', '순위', '1등', '꼴찌', '부족', '미달', '못해', '못하', '뒤처'];
function clean_(text) {
  var s = String(text || '');
  for (var i = 0; i < BANNED.length; i++) if (s.indexOf(BANNED[i]) >= 0) return null;
  return s;
}

var EVT_SYSTEM = [
  '너는 초등학교 체육 활동 앱의 이벤트 기획자다. 아래 규칙을 반드시 지킨다.',
  '- 초등학생 안전 범위를 넘는 운동량을 제안하지 않는다',
  '- 체중, 체지방, 식단, 칼로리, 외모를 언급하지 않는다',
  '- 특정 학생을 지목하거나 학생 간 비교를 유도하지 않는다',
  '- 배율은 2.0을, 기간은 7일을 넘지 않는다',
  '- 회복 이벤트는 많이 한 사람이 아니라 참여한 사람 수를 기준으로 설계한다',
  '- 초등 3학년이 읽을 수 있는 어휘로 쓴다',
  'JSON만 출력한다. 형식: {"종류":"회복|협동|막판","제목":"20자 이내","문구":"60자 이내",' +
  '"대상활동":["활동명"],"배율":1.5,"기간일수":3,"제안이유":"교사용 근거 1문장"}'
].join('\n');

function draftEvent_() {
  var m = metrics_(), st = getState_();
  var u0 = (st.단위목록 && st.단위목록[0]) ||
    { 다음까지: 0, 오늘전진: 0, 현재도시: '서울', 다음도시: null };
  var 종류 = null;
  if (m.기록률 < 0.6 || m.장기미기록 >= 3) 종류 = '회복';
  else if (m.진도격차 < 0.85) 종류 = '협동';
  else if (u0.다음까지 > 0 && u0.다음까지 <= u0.오늘전진 * 1.5) 종류 = '막판';
  if (!종류) return { 초안: null, 지표: m, 사유: '지금은 이벤트가 필요한 상황이 아닙니다.' };

  var actNames = Object.keys(activityMap_());
  var draft = aiOn_() ? callAI_(EVT_SYSTEM, JSON.stringify({
    학년군: cfgGet_('학년군'), 인원: m.인원, 최근3일기록률: m.기록률,
    장기미기록자수: m.장기미기록, 진도격차: m.진도격차,
    현재위치: u0.현재도시, 다음도시: u0.다음도시, 다음도시까지km: u0.다음까지,
    사용가능활동: actNames, 필요한이벤트종류: 종류
  })) : null;
  if (draft) {
    draft.제목 = clean_(draft.제목); draft.문구 = clean_(draft.문구);
    if (!draft.제목 || !draft.문구) draft = null;
    else {
      draft.배율 = Math.min(MAX_MULT, Math.max(1, Number(draft.배율) || 1.3));
      draft.기간일수 = Math.min(MAX_DAYS, Math.max(1, Number(draft.기간일수) || 3));
      draft.대상활동 = (draft.대상활동 || []).filter(function (a) { return actNames.indexOf(a) >= 0; });
    }
  }
  var ai만듦 = !!draft;
  if (!draft) draft = fallbackEvent_(종류, u0);
  draft.ID = 'EVT_' + Date.now();
  draft.종류 = 종류;
  return { 초안: draft, 지표: m, AI: ai만듦, AI가능: aiOn_() };
}

function fallbackEvent_(종류, u0) {
  if (종류 === '회복') return {
    제목: '다 같이 한 걸음', 문구: '오늘 한 가지라도 기록하면 다 같이 더 나아가요.',
    대상활동: [], 배율: 1.4, 기간일수: 3,
    제안이유: '최근 기록률이 낮아 참여 문턱을 낮추는 이벤트를 제안합니다.'
  };
  if (종류 === '막판') return {
    제목: (u0.다음도시 || '다음 도시') + '까지 조금만',
    문구: (u0.다음도시 || '다음 도시') + '까지 ' + u0.다음까지 + 'km 남았어요. 오늘 계단 오르기가 더 멀리 갑니다.',
    대상활동: ['계단 오르기'], 배율: 1.5, 기간일수: 2,
    제안이유: '다음 도시 도착이 임박해 마무리 이벤트를 제안합니다.'
  };
  return {
    제목: '우리 반 다 함께', 문구: '오늘 기록을 남긴 사람 수만큼 우리 반이 더 나아갑니다.',
    대상활동: [], 배율: 1.3, 기간일수: 3,
    제안이유: '예정보다 진도가 느려 협동 이벤트를 제안합니다.'
  };
}

var STRONG_LINE = {
  '심폐지구력': ['오래 달리는 힘이 좋아요!', '숨이 길어서 멀리까지 갈 수 있어요!'],
  '유연성':     ['몸이 참 부드러워요!', '쭉쭉 잘 늘어나는 몸을 가졌어요!'],
  '근력':       ['버티는 힘이 튼튼해요!', '힘이 야무져요!'],
  '순발력':     ['쌩 하고 튀어 나가는 힘이 좋아요!', '순간적인 힘이 빨라요!']
};
var GENERIC_LINE = ['꾸준히 참여하는 힘이 좋아요!', '빠지지 않고 잘 따라와 줘요!',
  '하나씩 해내는 모습이 멋져요!', '매일 조금씩 쌓아 가고 있어요!'];
var CHEER = ['오늘도 한 걸음!', '천천히, 그렇지만 꾸준히!', '어제의 나보다 한 뼘 더!',
  '할 수 있어요!', '오늘도 화이팅!'];

function strongLine_(요인, 번호) {
  var lines = STRONG_LINE[요인], i = Math.abs(Number(번호) || 0);
  return lines ? lines[i % lines.length] : GENERIC_LINE[i % GENERIC_LINE.length];
}

var CARD_SYSTEM = [
  '너는 초등학생에게 체력 카드를 써 주는 선생님이다. 규칙을 반드시 지킨다.',
  '- 체중, 체지방, BMI, 식단, 칼로리, 외모를 언급하지 않는다',
  '- 등급, 순위, 다른 학생과의 비교를 언급하지 않는다',
  '- 부족하다/못한다/낮다가 아니라 키우면 좋다로 표현한다',
  '- 강점을 먼저 말하고 보완점을 나중에 말한다',
  '- 초등 3학년이 읽을 수 있는 어휘로 쓴다',
  'JSON만 출력한다. 형식: {"잘하는점":"40자 이내","키우면좋은점":"40자 이내","응원문구":"30자 이내"}'
].join('\n');

function makeCards_() {
  var sh = sheet_(SH.학생), actMap = activityMap_(), 만든수 = 0, AI수 = 0;
  rows_(SH.학생).forEach(function (r, i) {
    var 추천 = String(r[5] || '').split(',').filter(Boolean);
    if (!추천.length) return;
    var 소스 = r[6] || '없음', 강점문구 = String(r[9] || ''), 번호 = Number(r[0]) || 0;
    var 유형 = 추천.map(function (a) { return actMap[a] ? actMap[a].유형 : ''; })
      .filter(Boolean)[0] || '';
    var card = null;
    if (aiOn_()) {
      card = callAI_(CARD_SYSTEM, JSON.stringify({
        학년군: cfgGet_('학년군'), 프로필소스: 소스,
        잘하는점: 강점문구, 키울힘: TYPE_LABEL[유형] || '', 추천활동: 추천
      }));
      if (card) {
        card.잘하는점 = clean_(card.잘하는점);
        card.키우면좋은점 = clean_(card.키우면좋은점);
        card.응원문구 = clean_(card.응원문구);
        if (!card.잘하는점 || !card.키우면좋은점) card = null;
      }
    }
    if (card) { card.AI = true; AI수++; } else card = fallbackCard_(소스, 유형, 강점문구, 번호);
    card.추천 = 추천.map(function (a) { return { 활동: a, 분량: 권장분량_(a, actMap) }; });
    sh.getRange(i + 2, 11).setValue(JSON.stringify(card));
    만든수++;
  });
  flush_();
  return { 생성: 만든수, AI: AI수, AI가능: aiOn_(),
    오류: PropertiesService.getScriptProperties().getProperty('AI_ERR') || '' };
}

function fallbackCard_(소스, 유형, 강점문구, 번호) {
  var i = Math.abs(Number(번호) || 0), cheer = CHEER[i % CHEER.length];
  if (소스 === 'PAPS') return {
    잘하는점: 강점문구 || GENERIC_LINE[i % GENERIC_LINE.length],
    키우면좋은점: (TYPE_LABEL[유형] || '여러 가지 활동') + '을 조금씩 늘리면 더 좋겠어요.',
    응원문구: cheer
  };
  return {
    잘하는점: ['해 본 활동을 꾸준히 이어 왔어요!', '기록을 빠짐없이 남기고 있어요!',
      '자기 속도로 잘 가고 있어요!'][i % 3],
    키우면좋은점: '아직 안 해 본 ' + (TYPE_LABEL[유형] || '활동') + '도 한번 해 볼까요?',
    응원문구: cheer
  };
}

function 권장분량_(name, actMap) {
  var a = actMap[name];
  if (!a) return '';
  var q = Math.max(1, Math.round((a.상한 || a.단위크기 * 5) * 0.15 / a.단위크기)) * a.단위크기;
  return q + ' ' + a.단위.replace(/^\d+/, '');
}

// ═════════════════════════════════════════════════════════
// 일일 트리거
// ═════════════════════════════════════════════════════════

function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyCheck').timeBased().atHour(16).everyDays(1).create();
}

function dailyCheck() {
  var sh = sheet_(SH.이벤트), t = today_();
  rows_(SH.이벤트).forEach(function (r, i) {
    if (r[8] === 'active' && ymd_(r[7]) && ymd_(r[7]) < t) {
      var seed = SEED_UNLOCK.filter(function (u) { return u[0] === r[0]; })[0];
      sh.getRange(i + 2, 9).setValue(seed ? 'ready' : 'ended');
    }
  });
  if (String(cfgGet_('학생소스')) === '시트') {
    try { pullStudents_(); } catch (e) {}
  }
  if (String(cfgGet_('활동소스')) === '시트') {
    try { pullActivities_(); } catch (e) {}   // 실패해도 나머지는 돌아야 한다
  }
  recompute_();
  var 시작 = ymd_(cfgGet_('시작일'));
  if (시작 && Math.floor((new Date(t) - new Date(시작)) / 86400000) >= 10) buildFallbackProfiles();
}
