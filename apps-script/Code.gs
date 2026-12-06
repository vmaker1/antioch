/**
 * 안디옥 모임방 — 신우회 · 초중고등부 출석 / 공지 / 기도제목 / 달란트 은행
 * 구글시트 + Apps Script 웹앱
 *
 * 설치: 빈 구글시트 → 확장 프로그램 → Apps Script → 이 파일(Code.gs)만 붙여넣기
 *       → 함수 목록에서 setup 실행(권한 허용) → 배포 → 새 배포 → 웹 앱
 *       (실행: 나 / 액세스 권한: 모든 사용자) → 나온 주소를 index.html 맨 위 API_URL에 넣기
 *       → index.html을 GitHub Pages에 올리고 그 주소를 공유 (?s=school / ?s=sinwoo)
 */

const TZ = 'Asia/Seoul';
const S = {
  SET: '설정', TIME: '예배시간', MEM: '회원', ATT: '출석',
  ITEM: '달란트항목', DEN: '달란트', NOTICE: '공지', PRAY: '기도제목', KAKAO: '카톡방', LOG: '기록로그'
};
const HEADERS = {
  '설정': ['항목', '값', '설명'],
  '예배시간': ['요일', '시작', '끝', '이름', '대상'],
  '회원': ['ID', '이름', '부서', '역할', '연락처', 'PIN', '부대', '계급', '입대일', '전역일', '등록일', '상태', '메모',
           '생년월일', '거주지역', '입대전교회', '세례', '봉사경험', '재능'],
  '출석': ['ID', '날짜', '회원ID', '이름', '부서', '상태', '입력시각', '처리', '종류'],
  '달란트항목': ['코드', '항목', '점수', '입력', '하루최대', '주최대', '가능요일', '이후시각', '사용', '연결예배', '기록'],
  '달란트': ['ID', '날짜', '회원ID', '이름', '코드', '항목', '점수', '상태', '입력자', '입력시각', '메모'],
  '공지': ['ID', '날짜', '부서', '제목', '내용', '게시', '링크'],
  '카톡방': ['ID', '이름', '부서', '링크'],
  '기록로그': ['시각', '누가', '권한', '대상', '부서', '동작', '항목', '내용'],
  '기도제목': ['ID', '날짜', '회원ID', '이름', '부서', '내용', '공개']
};
const ALL_DEPTS = ['신우회', '초중고등부'];
// 공간: 회원 화면은 공간별 링크(?s=school / ?s=sinwoo)로 완전히 나뉜다
const SPACES = {
  school: { label: '초중고등부', title: '안디옥 초중고등부', depts: ['초중고등부'] },
  sinwoo: { label: '신우회', title: '안디옥 신우회', depts: ['신우회'] }
};
function spaceOf_(dept) { return SPACES.sinwoo.depts.indexOf(dept) >= 0 ? 'sinwoo' : 'school'; }
function labelOf_(dept) { return SPACES[spaceOf_(dept)].label; }
const ATT_KINDS = ['예배', '모임'];   // 신우회 출석 종류
const ATT_CODE = 'W1';          // 초중고등부는 '학생예배 출석' 승인 건을 출석으로 셈
const DEN_DEPT = '초중고등부';

/* ───────── 1. 처음 한 번 실행 ───────── */
// 예전 이름으로 만든 시트 (달란트 → 달란트)
const OLD_NAMES = { '달란트항목': '데나리온항목', '달란트': '데나리온' };
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(OLD_NAMES).forEach(function (n) {
    const old = ss.getSheetByName(OLD_NAMES[n]);
    if (old && !ss.getSheetByName(n)) old.setName(n);
  });
  Object.keys(HEADERS).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange('A:Z').setNumberFormat('@');
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]])
        .setFontWeight('bold').setBackground('#e8eef7');
      sh.setFrozenRows(1);
    } else {
      // 이미 쓰던 시트: 새로 생긴 칸 이름만 오른쪽 끝에 이어 붙인다 (기존 데이터는 그대로)
      const have = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
      const miss = HEADERS[name].filter(function (h) { return have.indexOf(h) < 0; });
      if (miss.length) {
        sh.getRange(1, have.length + 1, 1, miss.length).setValues([miss]).setFontWeight('bold').setBackground('#e8eef7');
        sh.getRange(2, have.length + 1, Math.max(sh.getMaxRows() - 1, 1), miss.length).setNumberFormat('@');
      }
    }
  });
  seed_(S.SET, [
    ['최고관리자비밀번호', pw_(), '신우회·초중고등부를 모두 보는 최고 관리자 (본인만 알고 있기)'],
    ['목사님비밀번호', pw_(), '목사님용 — 신우회·초중고등부 모두 보기·승인·공지 가능 / 회원정보 수정·비번 초기화·십일조·카톡방은 불가. 목사님이 바뀌면 이 값만 바꾸기'],
    ['목사님이름', '', '관리자 화면 위에 표시 (예: 홍길동 목사님)'],
    ['초중고등부관리자비밀번호', pw_(), '초중고등부 선생님용 — 초중고등부만 보임'],
    ['신우회관리자비밀번호', pw_(), '신우회 담당자용 — 신우회만 보임'],
    ['정착기준', '3', '누적 출석 몇 회부터 정착 대상으로 표시할지'],
    ['십일조비율', '0.1', '달란트 월 십일조 비율 (소수점 아래 버림)'],
    ['목표구간', '40-60,100-120,160-180', '달란트 판에 색으로 표시할 구간'],
    ['QR비밀값', Utilities.getUuid(), 'QR 출석 코드를 만드는 값 (바꾸면 그날 QR도 바뀜)'],
    ['경고문구', '지금은 예배 시간이에요 📵 휴대폰은 가방에 넣고 하나님께 집중해요. 예배가 끝나면 다시 열 수 있어요.', '예배 시간에 화면을 덮는 문구']
  ]);
  ensureSettings_(SETTING_DEFAULTS);
  seed_(S.TIME, [
    ['일', '10:00', '10:40', '초중고등부 예배', '초중고등부'],
    ['일', '11:00', '12:00', '대예배', '전체'],
    ['일', '13:00', '13:30', '오후 예배', '전체']
  ]);
  // 코드, 항목, 점수, 입력(학생/교사), 하루최대, 주최대, 가능요일, 이후시각(안 씀), 사용, 연결예배, 기록
  //  연결예배: 그 예배 10분 전~시작, 끝나고 20분 안에만 본인 인증 / 기록: Y면 한 줄 기록 필수
  seed_(S.ITEM, [
    ['W1', '학생예배 출석', '8', '학생', '1', '1', '일', '', 'Y', '초중고등부 예배', 'Y'],
    ['W2', '주일 대예배', '3', '학생', '1', '1', '일', '', 'Y', '대예배', ''],
    ['W3', '오후 예배', '3', '학생', '1', '1', '일', '', 'Y', '오후 예배', ''],
    ['B1', '헌금 준비', '1', '학생', '1', '1', '일', '', 'Y', '초중고등부 예배', ''],
    ['L1', '성경 읽기·큐티', '3', '학생', '1', '5', '', '', 'Y', '', 'Y'],
    ['L2', '한 주 미션 완료', '5', '교사', '1', '1', '', '', 'Y', '', ''],
    ['T1', '앞자리(1~2째 줄) 모범', '2', '교사', '1', '1', '일', '', 'Y', '', ''],
    ['T2', '예배 준비(찬양팀·방송팀)', '3', '교사', '1', '1', '', '', 'Y', '', ''],
    ['T3', '대표기도', '3', '교사', '1', '1', '', '', 'Y', '', ''],
    ['T4', '예배 중 졸음 (주의 후)', '-2', '교사', '', '', '', '', 'Y', '', ''],
    ['T5', '특별행사 참여', '10', '교사', '', '', '', '', 'Y', '', '']
  ]);
  fillItemDefaults_();
  const today = today_();
  const base = [['신주안', '학생'], ['최누리', '학생'], ['최마리', '학생'], ['홍이레', '학생'], ['최찬목', '학생'], ['홍이든', '학생'],
                ['이명지', '교사'], ['구자윤', '교사'], ['최희주', '교사']];
  seed_(S.MEM, base.map(function (b, i) {
    return ['M' + (1001 + i), b[0], '초중고등부', b[1], '', '', '', '', '', '', today, '정착', ''];
  }));
  Object.keys(HEADERS).forEach(dropCache_);
  const def = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  SpreadsheetApp.flush();
}

// 나중에 생긴 설정값: 시트에 없으면 아래에 추가 (있으면 그대로)
const SETTING_DEFAULTS = [
  ['인증전분', '0', '예배 시작 몇 분 전부터 인증 가능 (0이면 예배가 끝난 뒤에만)'],
  ['인증후분', '20', '예배 끝나고 몇 분 안까지 인증 가능'],
  ['신우회예배시간', '대예배', "신우회 '예배 출석'이 연결된 예배 이름 ('예배시간' 시트의 이름)"],
  ['신우회모임시간', '', "신우회 '모임 출석'이 연결된 시간 이름. 비우면 시간 제한 없이 그날만"]
];
function ensureSettings_(list) {
  const sh = sh_(S.SET), have = rows_(S.SET).map(function (r) { return r['항목']; });
  const add = list.filter(function (r) { return have.indexOf(r[0]) < 0; });
  if (add.length) { sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add); dropCache_(S.SET); }
}
// 예전에 만든 항목 줄에 새 칸(연결예배·기록) 기본값 채우기 — 비어 있을 때만
function fillItemDefaults_() {
  const D = { W1: ['초중고등부 예배', 'Y'], W2: ['대예배', ''], W3: ['오후 예배', ''], B1: ['초중고등부 예배', ''], L1: ['', 'Y'] };
  const sh = sh_(S.ITEM), v = sh.getDataRange().getValues(), h = v[0].map(String);
  const ci = h.indexOf('코드'), cl = h.indexOf('연결예배'), cn = h.indexOf('기록'), cname = h.indexOf('항목');
  if (cl < 0) return;
  for (let r = 1; r < v.length; r++) {
    const d = D[String(v[r][ci])]; if (!d) continue;
    if (!String(v[r][cl])) sh.getRange(r + 1, cl + 1).setValue(d[0]);
    if (cn >= 0 && !String(v[r][cn])) sh.getRange(r + 1, cn + 1).setValue(d[1]);
    if (String(v[r][ci]) === 'L1' && String(v[r][cname]) === '성경 1장 읽기·큐티 묵상') sh.getRange(r + 1, cname + 1).setValue('성경 읽기·큐티');
  }
  dropCache_(S.ITEM);
}
function pw_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 8); }   // 처음 비밀번호는 무작위 — '설정' 시트에서 확인·변경
function seed_(name, data) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (sh.getLastRow() > 1 || !data.length) return;
  sh.getRange(2, 1, data.length, data[0].length).setValues(data);
}

/* ───────── 2. API 창구 ─────────
 * 화면(index.html)은 GitHub Pages에 올리고, 여기는 데이터만 주고받는다.
 * 그래서 Apps Script 위쪽 안내 배너가 나오지 않는다.
 */
const API = {
  apiBoot: apiBoot, apiStart: apiStart, apiRegister: apiRegister, apiLogin: apiLogin, apiMy: apiMy, apiCheckIn: apiCheckIn,
  apiDen: apiDen, apiPray: apiPray, apiProfile: apiProfile, apiQr: apiQr,
  apiAdmin: apiAdmin, apiAdminStats: apiAdminStats, apiDecide: apiDecide, apiAdminDen: apiAdminDen, apiTithe: apiTithe,
  apiNotice: apiNotice, apiNoticeShow: apiNoticeShow, apiMemberStatus: apiMemberStatus, apiResetPin: apiResetPin,
  apiKakao: apiKakao, apiKakaoDel: apiKakaoDel, apiSaveMember: apiSaveMember, apiClearCache: apiClearCache, apiDenEdit: apiDenEdit, apiAdminBulk: apiAdminBulk
};
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = API[req.fn];
    if (!fn) throw new Error('알 수 없는 요청이에요.');
    MEMO = {};
    const args = req.args || [];
    out = { ok: true, data: fn.apply(null, args) };
    // 한 번 요청으로 바뀐 화면 데이터까지 같이 돌려준다 (왕복 횟수 줄이기)
    if (req.refresh === 'my') out.my = apiMy(args[0], args[1]);
    if (req.refresh === 'admin') out.admin = apiAdmin(args[0]);
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, msg: '안디옥 모임방 API가 켜져 있어요.' })).setMimeType(ContentService.MimeType.JSON);
}

/* ───────── 공통 도우미 ───────── */
function sh_(n) {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName(n) || (OLD_NAMES[n] && ss.getSheetByName(OLD_NAMES[n]));
  if (!s) throw new Error('먼저 setup 함수를 실행해 주세요 (' + n + ' 시트 없음)');
  return s;
}
function str_(v) {
  if (v instanceof Date) {
    if (v.getFullYear() < 1900) return Utilities.formatDate(v, TZ, 'HH:mm');
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  }
  return v === null || v === undefined ? '' : String(v).trim();
}
// 시트 읽기 캐시: 같은 요청 안에서는 MEMO, 요청 사이에는 CacheService(최대 6시간).
// 앱에서 쓰거나 고치면 그 시트 캐시는 바로 지워진다.
// 구글시트를 손으로 직접 고쳤다면: 관리자 화면 '시트 새로 읽기' 버튼, 또는 Apps Script에서 clearCache 실행.
let MEMO = {};
const CACHE_SEC = 21600;
function cacheKey_(n) { return 'rows:' + n; }
function rows_(n) {
  if (MEMO[n]) return MEMO[n];
  const c = CacheService.getScriptCache();
  try { const hit = c.get(cacheKey_(n)); if (hit) return (MEMO[n] = JSON.parse(hit)); } catch (e) {}
  const out = readRows_(n);
  MEMO[n] = out;
  try { c.put(cacheKey_(n), JSON.stringify(out), CACHE_SEC); } catch (e) {}   // 100KB 넘으면 캐시 없이 동작
  return out;
}
function clearCache() { Object.keys(HEADERS).forEach(dropCache_); }
function apiClearCache(pw) { admin_(pw); clearCache(); return true; }
function dropCache_(n) { delete MEMO[n]; try { CacheService.getScriptCache().remove(cacheKey_(n)); } catch (e) {} }
function readRows_(n) {
  const v = sh_(n).getDataRange().getValues();
  const h = v.shift();
  const out = [];
  v.forEach(function (r) {
    const o = {};
    let any = false;
    h.forEach(function (k, j) { o[k] = str_(r[j]); if (o[k] !== '') any = true; });
    if (any) out.push(o);
  });
  return out;
}
function append_(n, o) {
  dropCache_(n);
  sh_(n).appendRow(HEADERS[n].map(function (k) { return o[k] === undefined ? '' : String(o[k]); }));
}
function patch_(n, id, p) {
  dropCache_(n);
  const s = sh_(n), h = HEADERS[n], last = s.getLastRow();
  if (last < 2) throw new Error('항목을 찾을 수 없어요');
  const ids = s.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      Object.keys(p).forEach(function (k) {
        const c = h.indexOf(k);
        if (c >= 0) s.getRange(i + 2, c + 1).setValue(String(p[k]));
      });
      return;
    }
  }
  throw new Error('항목을 찾을 수 없어요');
}
function uid_(p) { return p + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function hm_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm'); }
function pad_(t) {
  if (!t) return '';
  const a = String(t).split(':');
  return ('0' + a[0]).slice(-2) + ':' + ('0' + (a[1] || '0')).slice(-2);
}
function ymd_(d) { const a = d.split('-').map(Number); return new Date(Date.UTC(a[0], a[1] - 1, a[2])); }
function dow_(d) { return '일월화수목금토'[ymd_(d).getUTCDay()]; }
function addDays_(d, n) { const t = ymd_(d); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }
function weekStart_(d) { return addDays_(d, -ymd_(d).getUTCDay()); }   // 주일 시작
function settings_() {
  const o = {};
  try { rows_(S.SET).forEach(function (r) { o[r['항목']] = r['값']; }); } catch (e) {}
  return o;
}
function timesFor_(space) {
  const lab = SPACES[space].label;
  return rows_(S.TIME).filter(function (r) { return !r['대상'] || r['대상'] === '전체' || r['대상'] === lab; });
}
function worshipNow_(dept) {
  const d = dow_(today_()), t = hm_();
  const w = timesFor_(spaceOf_(dept)).find(function (r) { return r['요일'] === d && t >= pad_(r['시작']) && t < pad_(r['끝']); });
  return w ? w['이름'] : '';
}
function noWorship_(dept) {
  const w = worshipNow_(dept);
  if (w) throw new Error('지금은 ' + w + ' 시간이에요 📵 예배가 끝난 뒤에 체크해 주세요.');
}
function locked_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}
function me_(id, pin) {
  const m = rows_(S.MEM).find(function (r) { return r.ID === String(id); });
  if (!m) throw new Error('회원 정보를 찾을 수 없어요. 다시 로그인해 주세요.');
  if (!m.PIN || m.PIN !== String(pin)) throw new Error('비밀번호가 맞지 않아요.');
  if (m['상태'] === '비활성') throw new Error('사용이 중지된 계정이에요. 선생님께 말씀해 주세요.');
  return m;
}
// 관리자 권한: 최고 관리자는 전부, 초중고등부/신우회 관리자는 자기 공간만
// 관리자 요청은 '비밀번호\u0001이름' 형태로 온다 (이름은 기록로그용)
function admin_(pw) {
  const parts = String(pw || '').split('\u0001'), name = String(parts[1] || '').trim().slice(0, 20);
  const sc = teacherScope_(name, parts[0]) || adminScope_(parts[0]);
  sc.who = sc.who || name || sc.label;
  return sc;
}
// 선생님 개인 비밀번호: 회원 시트에서 역할이 '교사'인 사람은 자기 이름 + 자기 4자리로 그 부서 관리자 화면에 들어온다
function teacherScope_(name, pin) {
  if (!name || !pin) return null;
  const m = rows_(S.MEM).find(function (r) { return r['이름'] === name && r['역할'] === '교사' && r['상태'] !== '비활성' && r.PIN && r.PIN === String(pin); });
  if (!m) return null;
  const k = spaceOf_(m['부서']);
  return { super: false, limited: false, label: m['부서'] + ' 선생님', who: name, spaces: [k], depts: SPACES[k].depts.slice() };
}
function adminScope_(p) {
  const st = settings_();
  if (p && (p === st['최고관리자비밀번호'] || p === st['관리자비밀번호']))
    return { super: true, limited: false, label: '최고 관리자', spaces: ['school', 'sinwoo'], depts: ALL_DEPTS.slice() };
  if (p && p === st['목사님비밀번호'])
    return { super: false, limited: true, label: st['목사님이름'] || '목사님', spaces: ['school', 'sinwoo'], depts: ALL_DEPTS.slice() };
  if (p && p === st['초중고등부관리자비밀번호']) return { super: false, limited: false, label: '초중고등부 관리자', spaces: ['school'], depts: SPACES.school.depts.slice() };
  if (p && p === st['신우회관리자비밀번호']) return { super: false, limited: false, label: '신우회 관리자', spaces: ['sinwoo'], depts: SPACES.sinwoo.depts.slice() };
  throw new Error('이름이나 비밀번호가 맞지 않아요. 선생님은 회원 명단의 내 이름과 내 4자리 비밀번호로 들어와요.');
}
// 기록로그: 신청·승인·반려·수정·선생님 입력·십일조를 모두 남긴다
// 시트가 아직 없으면 (setup 전) 만들어 둔다
function ensureSheet_(n) {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName(n)) return;
  const sh = ss.insertSheet(n);
  sh.getRange('A:Z').setNumberFormat('@');
  sh.getRange(1, 1, 1, HEADERS[n].length).setValues([HEADERS[n]]).setFontWeight('bold').setBackground('#e8eef7');
  sh.setFrozenRows(1);
}
function log_(who, role, m, action, item, detail) {
  try { ensureSheet_(S.LOG); } catch (e) { return; }
  append_(S.LOG, { '시각': now_(), '누가': who, '권한': role, '대상': m ? m['이름'] : '', '부서': m ? m['부서'] : '',
    '동작': action, '항목': item || '', '내용': detail || '' });
}
// 선생님 기록(역할 '교사')은 최고 관리자만 승인·수정할 수 있다
function canTouch_(sc, m) {
  if (!m || sc.depts.indexOf(m['부서']) < 0) throw new Error('이 관리자 권한으로는 처리할 수 없는 기록이 있어요.');
  if (m['역할'] === '교사' && !sc.super) throw new Error('선생님 기록은 최고 관리자만 처리할 수 있어요.');
}
// 공지·카톡방 대상: 부서 이름 또는 공간 이름
function targets_(sc) {
  const out = [];
  sc.spaces.forEach(function (k) { const sp = SPACES[k]; if (out.indexOf(sp.label) < 0) out.push(sp.label); sp.depts.forEach(function (d) { if (out.indexOf(d) < 0) out.push(d); }); });
  return out;
}
function full_(sc) { if (sc.limited) throw new Error('목사님 권한으로는 할 수 없는 일이에요. 담당 선생님이나 최고 관리자에게 부탁해 주세요.'); return sc; }
function inScope_(sc, deptOrTarget) { return targets_(sc).indexOf(deptOrTarget) >= 0; }
function seesTarget_(dept, target) { return target === dept || target === labelOf_(dept); }
function memberIn_(sc, id) {
  const m = rows_(S.MEM).find(function (r) { return r.ID === String(id); });
  if (!m) throw new Error('회원을 찾을 수 없어요.');
  if (sc.depts.indexOf(m['부서']) < 0) throw new Error('이 관리자 권한으로는 볼 수 없는 회원이에요.');
  return m;
}
function bal_(dens) {
  return dens.reduce(function (s, r) { return s + (r['상태'] === '승인' ? Number(r['점수']) || 0 : 0); }, 0);
}
function attCount_(m, att, den) {
  if (m['부서'] === DEN_DEPT) {
    return den.filter(function (r) { return r['회원ID'] === m.ID && r['코드'] === ATT_CODE && r['상태'] === '승인'; }).length;
  }
  const days = {};
  att.forEach(function (r) { if (r['회원ID'] === m.ID && r['상태'] === '승인') days[r['날짜']] = true; });
  return Object.keys(days).length;   // 예배·모임 중 하루라도 나온 날 수
}
function attKind_(att, id, kind) {
  return att.filter(function (r) { return r['회원ID'] === id && r['상태'] === '승인' && (r['종류'] || '예배') === kind; }).length;
}
// 학생은 잔액 많은 순, 선생님은 맨 뒤에 시트 순서대로 (이명지 → 구자윤 → 최희주)
function board_(mem, den) {
  const all = mem.filter(function (m) { return m['부서'] === DEN_DEPT && m['상태'] !== '비활성'; })
    .map(function (m, i) {
      return { id: m.ID, name: m['이름'], role: m['역할'], i: i, bal: bal_(den.filter(function (r) { return r['회원ID'] === m.ID; })) };
    });
  return all.filter(function (b) { return b.role !== '교사'; }).sort(function (a, b) { return b.bal - a.bal || a.i - b.i; })
    .concat(all.filter(function (b) { return b.role === '교사'; }));
}
// 주별 점수(최근 8주) + 분류별 합계 — 승인된 것만
function cat_(code) {
  if (code === 'TITHE') return '십일조';
  if (/^W/.test(code)) return '예배 참석';
  if (/^L/.test(code)) return '삶의 예배';
  if (code === 'T2' || code === 'T6') return '예배 준비';
  if (code === 'T5') return '특별행사';
  return '예배 태도';
}
function stats_(dens) {
  const ok = dens.filter(function (r) { return r['상태'] === '승인'; });
  const thisWeek = weekStart_(today_()), weeks = [];
  for (let i = 7; i >= 0; i--) {
    const ws = addDays_(thisWeek, -7 * i), we = addDays_(ws, 6);
    weeks.push({ start: ws, sum: ok.filter(function (r) { return r['코드'] !== 'TITHE' && r['날짜'] >= ws && r['날짜'] <= we; })
      .reduce(function (a, r) { return a + (Number(r['점수']) || 0); }, 0) });
  }
  const cats = {};
  ok.forEach(function (r) { const c = cat_(r['코드']); cats[c] = (cats[c] || 0) + (Number(r['점수']) || 0); });
  return { weeks: weeks, cats: cats };
}
function apiAdminStats(pw, id) {
  const m = memberIn_(admin_(pw), id);
  const den = rows_(S.DEN).filter(function (r) { return r['회원ID'] === m.ID; });
  return { name: m['이름'], balance: bal_(den), stats: stats_(den),
    role: m['역할'],
    history: den.slice(-30).reverse().map(function (r) { return { id: r.ID, date: r['날짜'], item: r['항목'], pt: Number(r['점수']), status: r['상태'], by: r['입력자'], memo: r['메모'] }; }) };
}
function checkDen_(m, it, date, dens, byTeacher, skipAfter) {
  const t = today_();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('날짜를 확인해 주세요.');
  if (date > t) throw new Error('앞으로 올 날짜는 체크할 수 없어요.');
  if (!byTeacher && date < addDays_(t, -6)) throw new Error('최근 7일 안의 기록만 직접 체크할 수 있어요. 더 지난 건 선생님께 말씀해 주세요.');
  if (it['가능요일'] && dow_(date) !== it['가능요일']) throw new Error(it['항목'] + '은(는) ' + it['가능요일'] + '요일에만 체크할 수 있어요.');
  const mine = dens.filter(function (r) { return r['회원ID'] === m.ID && r['코드'] === it['코드'] && r['상태'] !== '반려'; });
  const dmax = Number(it['하루최대'] || 0), wmax = Number(it['주최대'] || 0);
  if (dmax && mine.filter(function (r) { return r['날짜'] === date; }).length >= dmax) throw new Error('그날 ' + it['항목'] + '은(는) 이미 체크했어요.');
  if (wmax) {
    const ws = weekStart_(date), we = addDays_(ws, 6);
    if (mine.filter(function (r) { return r['날짜'] >= ws && r['날짜'] <= we; }).length >= wmax) throw new Error(it['항목'] + '은(는) 한 주에 ' + wmax + '번까지예요.');
  }
}

/* ───────── 3. 회원용 API ───────── */
// space: 'school'(초중고등부 링크) 또는 'sinwoo'(신우회 링크). 그 공간의 사람·공지만 보낸다.
function apiBoot(space) {
  const st = settings_(), k = SPACES[space] ? space : 'school', sp = SPACES[k];
  return {
    space: k,
    title: sp.title,
    depts: sp.depts,
    warn: st['경고문구'] || '',
    times: timesFor_(k).map(function (r) { return { d: r['요일'], s: pad_(r['시작']), e: pad_(r['끝']), n: r['이름'] }; }),
    win: { before: Number(st['인증전분'] || 0), after: Number(st['인증후분'] || 20) },
    sw: { '예배': st['신우회예배시간'] || '', '모임': st['신우회모임시간'] || '' },
    ads: rows_(S.NOTICE).filter(function (n) { return n['게시'] === 'P' && (n['부서'] === sp.label || sp.depts.indexOf(n['부서']) >= 0); })
      .reverse().slice(0, 5).map(function (n) { return { date: n['날짜'], dept: n['부서'], title: n['제목'], body: n['내용'], link: n['링크'] }; }),
    members: rows_(S.MEM).filter(function (m) { return m['상태'] !== '비활성' && sp.depts.indexOf(m['부서']) >= 0; })
      .map(function (m) { return { id: m.ID, name: m['이름'], dept: m['부서'], hasPin: !!m.PIN }; })
  };
}

// 처음 열 때 한 번에: 화면 기본 정보 + (로그인돼 있으면) 내 정보
function apiStart(space, id, pin) {
  const out = { boot: apiBoot(space) };
  if (id) { try { out.my = apiMy(id, pin); } catch (e) { out.myError = String(e.message || e); } }
  return out;
}

// 신우회 개인정보 칸 (본인·담당 관리자만 봄)
const SOLDIER_MAP = { unit: '부대', rank: '계급', inDate: '입대일', outDate: '전역일', birth: '생년월일',
  city: '거주지역', church: '입대전교회', baptism: '세례', serve: '봉사경험', talent: '재능' };
function soldierIn_(f) {
  const p = {};
  Object.keys(SOLDIER_MAP).forEach(function (k) { p[SOLDIER_MAP[k]] = String((f && f[k]) || '').trim().slice(0, 200); });
  return p;
}
function soldierOut_(m) {
  const o = {};
  Object.keys(SOLDIER_MAP).forEach(function (k) { o[k] = m[SOLDIER_MAP[k]] || ''; });
  return o;
}

function apiRegister(f) {
  return locked_(function () {
    const name = String(f.name || '').trim();
    if (!name) throw new Error('이름을 적어 주세요.');
    if (ALL_DEPTS.indexOf(f.dept) < 0) throw new Error('부서를 골라 주세요.');
    if (!/^\d{4}$/.test(f.pin || '')) throw new Error('비밀번호는 숫자 4자리로 정해 주세요.');
    if (rows_(S.MEM).some(function (m) { return m['이름'] === name && m['부서'] === f.dept; }))
      throw new Error('같은 부서에 같은 이름이 이미 있어요. 목록에서 골라 로그인하거나 선생님께 말씀해 주세요.');
    const id = uid_('M');
    append_(S.MEM, Object.assign(f.dept === '신우회' ? soldierIn_(f) : {}, {
      ID: id, '이름': name, '부서': f.dept, '역할': f.dept === '신우회' ? '신우' : '학생',
      '연락처': f.phone || '', PIN: f.pin, '등록일': today_(), '상태': '새가족'
    }));
    return { id: id };
  });
}

function apiLogin(id, pin) {
  return locked_(function () {
    const m = rows_(S.MEM).find(function (r) { return r.ID === String(id); });
    if (!m) throw new Error('회원 정보를 찾을 수 없어요.');
    if (!m.PIN) {
      if (!/^\d{4}$/.test(pin || '')) throw new Error('처음 들어왔어요. 앞으로 쓸 숫자 4자리를 정해서 입력해 주세요.');
      patch_(S.MEM, m.ID, { PIN: pin });
      return { first: true };
    }
    if (m.PIN !== String(pin)) throw new Error('비밀번호가 맞지 않아요.');
    return { first: false };
  });
}

function apiMy(id, pin) {
  const m = me_(id, pin), st = settings_(), dept = m['부서'];
  const att = rows_(S.ATT).filter(function (r) { return r['회원ID'] === m.ID; });
  const den = rows_(S.DEN).filter(function (r) { return r['회원ID'] === m.ID; });
  const out = {
    profile: Object.assign(soldierOut_(m), { id: m.ID, name: m['이름'], dept: dept, role: m['역할'], phone: m['연락처'],
               status: m['상태'], space: spaceOf_(dept) }),
    attCount: attCount_(m, att, den),
    crit: Number(st['정착기준'] || 3),
    attendance: (dept === DEN_DEPT
      ? den.filter(function (r) { return r['코드'] === ATT_CODE; })
      : att).slice(-30).reverse().map(function (r) { return { date: r['날짜'], status: r['상태'], kind: r['종류'] || (r['코드'] ? '' : '예배') }; }),
    attKinds: dept === DEN_DEPT ? null : { '예배': attKind_(att, m.ID, '예배'), '모임': attKind_(att, m.ID, '모임') },
    notices: rows_(S.NOTICE).filter(function (n) { return n['게시'] !== 'N' && seesTarget_(dept, n['부서']); })
      .reverse().slice(0, 30).map(function (n) { return { date: n['날짜'], dept: n['부서'], title: n['제목'], body: n['내용'], link: n['링크'] }; }),
    kakao: rows_(S.KAKAO).filter(function (k) { return k['링크'] && seesTarget_(dept, k['부서']); })
      .map(function (k) { return { name: k['이름'], link: k['링크'] }; }),
    prays: rows_(S.PRAY).filter(function (p) { return p['부서'] === dept && (p['회원ID'] === m.ID || p['공개'] === 'Y'); })
      .reverse().slice(0, 50).map(function (p) { return { date: p['날짜'], name: p['이름'], text: p['내용'], mine: p['회원ID'] === m.ID, pub: p['공개'] === 'Y' }; }),
    worship: worshipNow_(dept),
    today: today_()
  };
  if (dept === DEN_DEPT) {
    const all = rows_(S.DEN);
    out.den = {
      balance: bal_(den),
      pending: den.filter(function (r) { return r['상태'] === '대기'; }).length,
      history: den.slice(-50).reverse().map(function (r) { return { date: r['날짜'], item: r['항목'], pt: Number(r['점수']), status: r['상태'], by: r['입력자'], memo: r['메모'] }; }),
      items: rows_(S.ITEM).filter(function (i) { return i['사용'] !== 'N' && i['입력'] === '학생'; })
        .map(function (i) { return { code: i['코드'], name: i['항목'], pt: Number(i['점수']), day: i['가능요일'], wmax: i['주최대'], link: i['연결예배'] || '', note: i['기록'] === 'Y' }; }),
      board: board_(rows_(S.MEM), all).map(function (b) { return { name: b.name, role: b.role, bal: b.bal }; }),
      bands: st['목표구간'] || '',
      stats: stats_(den),
      guide: rows_(S.ITEM).filter(function (i) { return i['사용'] !== 'N'; })
        .map(function (i) { return { code: i['코드'], name: i['항목'], pt: Number(i['점수']), by: i['입력'], link: i['연결예배'] || '', wmax: i['주최대'], day: i['가능요일'], note: i['기록'] === 'Y' }; }),
      // 내 기록표용: [날짜, 코드, 점수, 상태(1 승인 / 0 대기)] — 반려는 뺌
      all: den.filter(function (r) { return r['상태'] !== '반려'; })
        .map(function (r) { return [r['날짜'], r['코드'], Number(r['점수']) || 0, r['상태'] === '승인' ? 1 : 0]; }),
      names: itemNames_()
    };
  } else {
    out.attAll = att.filter(function (r) { return r['상태'] !== '반려'; })
      .map(function (r) { return [r['날짜'], r['종류'] || '예배', r['상태'] === '승인' ? 1 : 0]; });
  }
  return out;
}
function itemNames_() {
  const o = { TITHE: '십일조' };
  rows_(S.ITEM).forEach(function (i) { o[i['코드']] = i['항목']; });
  return o;
}

function apiCheckIn(id, pin, date, kind) {
  return locked_(function () {
    const m = me_(id, pin);
    if (m['부서'] === DEN_DEPT) throw new Error('초중고등부는 달란트 탭에서 ‘학생예배 출석’을 체크해 주세요.');
    noWorship_(m['부서']);
    kind = ATT_KINDS.indexOf(kind) >= 0 ? kind : '예배';
    const st = settings_(), link = st[kind === '예배' ? '신우회예배시간' : '신우회모임시간'] || '';
    if (link) checkWindow_(link, 'sinwoo', kind + ' 출석');
    const t = today_();
    date = t;   // 본인 인증은 그날, 그 시간에만
    if (rows_(S.ATT).some(function (r) { return r['회원ID'] === m.ID && r['날짜'] === date && (r['종류'] || '예배') === kind && r['상태'] !== '반려'; }))
      throw new Error('이 날짜 ' + kind + ' 출석은 이미 체크했어요.');
    append_(S.ATT, { ID: uid_('A'), '날짜': date, '회원ID': m.ID, '이름': m['이름'], '부서': m['부서'], '상태': '대기', '입력시각': now_(), '종류': kind });
    log_(m['이름'], '본인', m, '신청', kind + ' 출석', date);
    return true;
  });
}

function apiDen(id, pin, code, date, memo) {
  return locked_(function () {
    const m = me_(id, pin);
    if (m['부서'] !== DEN_DEPT) throw new Error('달란트는 초중고등부만 쓸 수 있어요.');
    noWorship_(m['부서']);
    const it = rows_(S.ITEM).find(function (i) { return i['코드'] === code && i['사용'] !== 'N'; });
    if (!it) throw new Error('없는 항목이에요.');
    if (it['입력'] !== '학생') throw new Error('이 항목은 선생님이 확인해서 넣어 줘요.');
    date = today_();   // 본인 인증은 오늘 것만
    if (it['연결예배']) checkWindow_(it['연결예배'], 'school', it['항목']);
    memo = String(memo || '').trim().slice(0, 500);
    if (it['기록'] === 'Y' && memo.replace(/\[[^\]]*\]\s*/g, '').length < (it['코드'] === ATT_CODE ? 10 : 5))
      throw new Error(it['코드'] === ATT_CODE ? '이번 주 실천할 일과 지킬 일을 구체적으로 적어 주세요.' : '무엇을 했는지 5자 이상 적어 주세요.');
    checkDen_(m, it, date, rows_(S.DEN), false);
    append_(S.DEN, { ID: uid_('D'), '날짜': date, '회원ID': m.ID, '이름': m['이름'], '코드': it['코드'], '항목': it['항목'],
      '점수': it['점수'], '상태': '대기', '입력자': '본인', '입력시각': now_(), '메모': memo });
    log_(m['이름'], '본인', m, '신청', it['항목'], date + ' · +' + it['점수'] + '점' + (memo ? ' · ' + memo : ''));
    return true;
  });
}

function apiPray(id, pin, text, pub) {
  return locked_(function () {
    const m = me_(id, pin);
    text = String(text || '').trim();
    if (!text) throw new Error('기도제목을 적어 주세요.');
    if (text.length > 500) throw new Error('500자 안으로 적어 주세요.');
    append_(S.PRAY, { ID: uid_('P'), '날짜': today_(), '회원ID': m.ID, '이름': m['이름'], '부서': m['부서'], '내용': text, '공개': pub ? 'Y' : 'N' });
    return true;
  });
}

function apiProfile(id, pin, f) {
  return locked_(function () {
    const m = me_(id, pin);
    const p = { '연락처': f.phone || '' };
    if (m['부서'] === '신우회') Object.assign(p, soldierIn_(f));
    if (f.newPin) {
      if (!/^\d{4}$/.test(f.newPin)) throw new Error('새 비밀번호는 숫자 4자리예요.');
      p.PIN = f.newPin;
    }
    patch_(S.MEM, m.ID, p);
    return true;
  });
}

/* ───────── 4. 선생님·관리자 API (권한 범위 안의 것만) ───────── */
function apiAdmin(pw) {
  const sc = admin_(pw);
  const inD = function (d) { return sc.depts.indexOf(d) >= 0; };
  const st = settings_();
  const mem = rows_(S.MEM).filter(function (m) { return inD(m['부서']); });
  const ids = {}, teacherIds = {}; mem.forEach(function (m) { ids[m.ID] = true; if (m['역할'] === '교사') teacherIds[m.ID] = true; });
  const att = rows_(S.ATT).filter(function (r) { return ids[r['회원ID']]; });
  const den = rows_(S.DEN).filter(function (r) { return ids[r['회원ID']]; });
  const crit = Number(st['정착기준'] || 3);
  const members = mem.map(function (m) {
    return Object.assign(soldierOut_(m), { id: m.ID, name: m['이름'], dept: m['부서'], role: m['역할'], status: m['상태'], phone: m['연락처'],
      reg: m['등록일'],
      memo: m['메모'], att: attCount_(m, att, den), pin: !!m.PIN,
      attW: m['부서'] === DEN_DEPT ? null : attKind_(att, m.ID, '예배'), attM: m['부서'] === DEN_DEPT ? null : attKind_(att, m.ID, '모임') });
  });
  const tithe = den.filter(function (r) { return r['코드'] === 'TITHE'; }).map(function (r) { return r['날짜'].slice(0, 7); });
  const tg = targets_(sc), today = today_();
  return {
    pledges: (function () {
      const o = {};
      // 학생마다 최근 다짐 2개: cur(가장 최근, 지난주 점검 포함) / prev(그 전 주 약속)
      den.forEach(function (r) {
        if (r['코드'] === ATT_CODE && r['메모'] && r['상태'] !== '반려') {
          const x = o[r['회원ID']] || {};
          o[r['회원ID']] = { prev: x.cur || null, cur: { date: r['날짜'], memo: r['메모'] } };
        }
      });
      return o;
    })(),
    logs: (function () { try { ensureSheet_(S.LOG); } catch (e) {} return rows_(S.LOG); })().filter(function (l) { return sc.depts.indexOf(l['부서']) >= 0; }).slice(-150).reverse()
      .map(function (l) { return [l['시각'], l['누가'], l['권한'], l['대상'], l['부서'], l['동작'], l['항목'], l['내용']]; }),
    scope: { super: sc.super, limited: !!sc.limited, who: sc.who, label: sc.label, depts: sc.depts, targets: tg },
    crit: crit,
    today: today,
    pendAtt: att.filter(function (r) { return r['상태'] === '대기'; })
      .map(function (r) { return { id: r.ID, date: r['날짜'], name: r['이름'], dept: r['부서'], kind: r['종류'] || '예배', at: r['입력시각'] }; }),
    pendDen: den.filter(function (r) { return r['상태'] === '대기' && (sc.super || !teacherIds[r['회원ID']]); })
      .map(function (r) { return { id: r.ID, date: r['날짜'], name: r['이름'], item: r['항목'], pt: Number(r['점수']), at: r['입력시각'], memo: r['메모'] }; }),
    members: members,
    settle: members.filter(function (m) { return m.status === '새가족' && m.att >= crit; }),
    items: inD(DEN_DEPT) ? rows_(S.ITEM).filter(function (i) { return i['사용'] !== 'N'; })
      .map(function (i) { return { code: i['코드'], name: i['항목'], pt: Number(i['점수']), by: i['입력'] }; }) : [],
    board: inD(DEN_DEPT) ? board_(mem, den) : [],
    bands: st['목표구간'] || '',
    lastTithe: tithe.length ? tithe.sort().pop() : '',
    recentDen: den.slice(-30).reverse().map(function (r) { return { id: r.ID, date: r['날짜'], name: r['이름'], item: r['항목'], pt: Number(r['점수']), status: r['상태'], by: r['입력자'], memo: r['메모'], teacher: !!teacherIds[r['회원ID']] }; }),
    recentAtt: att.slice(-30).reverse().map(function (r) { return { id: r.ID, date: r['날짜'], name: r['이름'], dept: r['부서'], kind: r['종류'] || '예배', status: r['상태'], by: r['처리'] }; }),
    notices: rows_(S.NOTICE).filter(function (n) { return tg.indexOf(n['부서']) >= 0; }).reverse().slice(0, 40)
      .map(function (n) { return { id: n.ID, date: n['날짜'], dept: n['부서'], title: n['제목'], body: n['내용'], link: n['링크'], show: n['게시'] !== 'N', pub: n['게시'] === 'P' }; }),
    kakao: rows_(S.KAKAO).filter(function (k) { return k['링크'] && tg.indexOf(k['부서']) >= 0; })
      .map(function (k) { return { id: k.ID, name: k['이름'], dept: k['부서'], link: k['링크'] }; }),
    links: sc.spaces.map(function (k) { return { space: k, label: SPACES[k].label, token: token_(today, k) }; }),
    // 출석부 표용: 최근 12주 기록 [회원ID, 날짜, 코드/종류, 점수, 상태(1 승인 / 0 대기)]
    table: (function () {
      const from = addDays_(weekStart_(today), -7 * 11);
      return {
        from: from,
        names: itemNames_(),
        den: den.filter(function (r) { return r['상태'] !== '반려' && r['날짜'] >= from; })
          .map(function (r) { return [r['회원ID'], r['날짜'], r['코드'], Number(r['점수']) || 0, r['상태'] === '승인' ? 1 : 0]; }),
        att: att.filter(function (r) { return r['상태'] !== '반려' && r['날짜'] >= from; })
          .map(function (r) { return [r['회원ID'], r['날짜'], r['종류'] || '예배', 0, r['상태'] === '승인' ? 1 : 0]; })
      };
    })(),
    prays: rows_(S.PRAY).filter(function (p) { return inD(p['부서']); }).reverse().slice(0, 100)
      .map(function (p) { return { date: p['날짜'], name: p['이름'], dept: p['부서'], text: p['내용'], pub: p['공개'] === 'Y' }; })
  };
}

function apiDecide(pw, kind, ids, status) {
  const sc = admin_(pw);
  if (['승인', '반려'].indexOf(status) < 0) throw new Error('처리 상태가 이상해요.');
  return locked_(function () {
    const n = kind === 'att' ? S.ATT : S.DEN;
    const all = rows_(n), mem = rows_(S.MEM);
    (ids || []).forEach(function (id) {
      const r = all.find(function (x) { return x.ID === String(id); });
      const m = r && mem.find(function (x) { return x.ID === r['회원ID']; });
      canTouch_(sc, m);
      const p = { '상태': status };
      if (kind === 'att') p['처리'] = now_();
      patch_(n, id, p);
      const was = r['상태'];
      log_(sc.who, sc.label, m, was === '승인' && status === '반려' ? '취소' : status,
        kind === 'att' ? (r['종류'] || '예배') + ' 출석' : r['항목'],
        r['날짜'] + (kind === 'att' ? '' : ' · ' + r['점수'] + '점') + ' (' + was + ' → ' + status + ')');
    });
    return true;
  });
}

function apiAdminDen(pw, memberId, code, date, points, memo) {
  const sc = admin_(pw);
  return locked_(function () {
    const m = memberIn_(sc, memberId);
    if (m['부서'] !== DEN_DEPT) throw new Error('초중고등부 회원을 골라 주세요.');
    canTouch_(sc, m);
    const it = rows_(S.ITEM).find(function (i) { return i['코드'] === code; });
    if (!it) throw new Error('항목을 골라 주세요.');
    date = date || today_();
    checkDen_(m, it, date, rows_(S.DEN), true);
    let pt = Number(it['점수']);
    if (points !== '' && points !== null && points !== undefined && !isNaN(Number(points)) && (code === 'T5' || Number(points) !== 0)) pt = Number(points);
    if (code === 'T5' && !pt) throw new Error('특별행사는 줄 점수를 적어 주세요.');
    append_(S.DEN, { ID: uid_('D'), '날짜': date, '회원ID': m.ID, '이름': m['이름'], '코드': it['코드'], '항목': it['항목'],
      '점수': pt, '상태': '승인', '입력자': '교사', '입력시각': now_(), '메모': memo || '' });
    log_(sc.who, sc.label, m, '선생님 입력', it['항목'], date + ' · ' + (pt > 0 ? '+' : '') + pt + '점' + (memo ? ' · ' + memo : ''));
    return true;
  });
}

function apiTithe(pw) {
  const sc = full_(admin_(pw));
  if (sc.depts.indexOf(DEN_DEPT) < 0) throw new Error('십일조는 초중고등부 관리자만 처리할 수 있어요.');
  return locked_(function () {
    const month = today_().slice(0, 7);
    const den = rows_(S.DEN);
    if (den.some(function (r) { return r['코드'] === 'TITHE' && r['날짜'].slice(0, 7) === month; }))
      throw new Error(month + ' 십일조는 이미 처리했어요.');
    const rate = Number(settings_()['십일조비율'] || 0.1);
    const done = [];
    rows_(S.MEM).filter(function (m) { return m['부서'] === DEN_DEPT && m['상태'] !== '비활성'; }).forEach(function (m) {
      const b = bal_(den.filter(function (r) { return r['회원ID'] === m.ID; }));
      const cut = Math.floor(b * rate);
      if (cut > 0) {
        append_(S.DEN, { ID: uid_('D'), '날짜': today_(), '회원ID': m.ID, '이름': m['이름'], '코드': 'TITHE', '항목': '십일조',
          '점수': -cut, '상태': '승인', '입력자': '자동', '입력시각': now_(), '메모': month + ' 십일조 (' + b + ' → ' + (b - cut) + ')' });
        done.push(m['이름'] + ' -' + cut);
        log_(sc.who, sc.label, m, '십일조', '십일조', month + ' · ' + b + ' → ' + (b - cut));
      }
    });
    return done;
  });
}

function apiNotice(pw, target, title, body, link, pub) {
  const sc = admin_(pw);
  if (!String(title || '').trim()) throw new Error('제목을 적어 주세요.');
  if (!inScope_(sc, target)) throw new Error('올릴 대상을 골라 주세요.');
  return locked_(function () {
    append_(S.NOTICE, { ID: uid_('N'), '날짜': today_(), '부서': target, '제목': String(title).trim(), '내용': String(body || '').trim(), '게시': pub ? 'P' : 'Y', '링크': cleanLink_(link) });
    return true;
  });
}

function apiNoticeShow(pw, id, show) {
  const sc = admin_(pw);
  return locked_(function () {
    const n = rows_(S.NOTICE).find(function (x) { return x.ID === String(id); });
    if (!n || !inScope_(sc, n['부서'])) throw new Error('이 관리자 권한으로는 바꿀 수 없는 공지예요.');
    patch_(S.NOTICE, id, { '게시': show ? (show === 'P' ? 'P' : 'Y') : 'N' });
    return true;
  });
}

function apiMemberStatus(pw, id, status) {
  const sc = admin_(pw);
  if (['새가족', '정착', '인계완료', '전역', '비활성'].indexOf(status) < 0) throw new Error('상태 값이 이상해요.');
  if (status === '비활성') full_(sc);
  return locked_(function () { memberIn_(sc, id); patch_(S.MEM, id, { '상태': status }); return true; });
}

function apiResetPin(pw, id) {
  const sc = full_(admin_(pw));
  return locked_(function () { memberIn_(sc, id); patch_(S.MEM, id, { PIN: '' }); return true; });
}

/* ───────── 5. QR 출석 · 카톡방 · 회원 관리 ───────── */
function token_(date, space) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(settings_()['QR비밀값'] || 'antioch') + '|' + date + '|' + space);
  return raw.slice(0, 5).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function cleanLink_(l) {
  l = String(l || '').trim();
  if (!l) return '';
  if (!/^https?:\/\//i.test(l)) throw new Error('링크는 http:// 또는 https:// 로 시작해야 해요.');
  return l;
}

// QR을 찍고 들어오면: 그날·그 공간 코드가 맞을 때만 바로 '승인'으로 출석 처리
function apiQr(id, pin, token, kind) {
  return locked_(function () {
    const m = me_(id, pin), t = today_();
    if (String(token || '') !== token_(t, spaceOf_(m['부서']))) throw new Error('오늘 우리 모임 QR이 아니에요. 교회에 있는 오늘 QR을 다시 찍어 주세요.');
    noWorship_(m['부서']);
    if (m['부서'] === DEN_DEPT) {
      const it = rows_(S.ITEM).find(function (i) { return i['코드'] === ATT_CODE; });
      if (!it) throw new Error('학생예배 출석 항목이 없어요.');
      if (it['연결예배']) checkWindow_(it['연결예배'], 'school', it['항목']);
      checkDen_(m, it, t, rows_(S.DEN), false, true);
      append_(S.DEN, { ID: uid_('D'), '날짜': t, '회원ID': m.ID, '이름': m['이름'], '코드': it['코드'], '항목': it['항목'],
        '점수': it['점수'], '상태': '승인', '입력자': 'QR', '입력시각': now_() });
      log_(m['이름'], 'QR', m, 'QR 출석', it['항목'], t + ' · +' + it['점수'] + '점');
      return { msg: '학생예배 출석 +' + it['점수'] + ' 달란트! 예배 잘 드려요 🙏' };
    }
    kind = ATT_KINDS.indexOf(kind) >= 0 ? kind : '예배';
    const lk = settings_()[kind === '예배' ? '신우회예배시간' : '신우회모임시간'] || '';
    if (lk) checkWindow_(lk, 'sinwoo', kind + ' 출석');
    if (rows_(S.ATT).some(function (r) { return r['회원ID'] === m.ID && r['날짜'] === t && (r['종류'] || '예배') === kind && r['상태'] !== '반려'; }))
      throw new Error('오늘 ' + kind + ' 출석은 이미 했어요 😊');
    append_(S.ATT, { ID: uid_('A'), '날짜': t, '회원ID': m.ID, '이름': m['이름'], '부서': m['부서'], '상태': '승인', '입력시각': now_(), '처리': 'QR', '종류': kind });
    log_(m['이름'], 'QR', m, 'QR 출석', kind + ' 출석', t);
    return { msg: kind + ' 출석 완료! 반가워요 🙌' };
  });
}

function apiKakao(pw, name, target, link) {
  const sc = full_(admin_(pw));
  if (!String(name || '').trim()) throw new Error('카톡방 이름을 적어 주세요.');
  if (!inScope_(sc, target)) throw new Error('보일 곳을 골라 주세요.');
  const l = cleanLink_(link);
  if (!l) throw new Error('카톡방 링크를 넣어 주세요.');
  return locked_(function () { append_(S.KAKAO, { ID: uid_('K'), '이름': String(name).trim(), '부서': target, '링크': l }); return true; });
}
function apiKakaoDel(pw, id) {
  const sc = full_(admin_(pw));
  return locked_(function () {
    const k = rows_(S.KAKAO).find(function (x) { return x.ID === String(id); });
    if (!k || !inScope_(sc, k['부서'])) throw new Error('이 관리자 권한으로는 뺄 수 없는 카톡방이에요.');
    patch_(S.KAKAO, id, { '링크': '' });
    return true;
  });
}

// 선생님이 회원 추가·수정 (id가 없으면 새로 추가) — 자기 권한 부서만
function apiSaveMember(pw, f) {
  const sc = full_(admin_(pw));
  return locked_(function () {
    const name = String(f.name || '').trim();
    if (!name) throw new Error('이름을 적어 주세요.');
    if (sc.depts.indexOf(f.dept) < 0) throw new Error('부서를 골라 주세요.');
    if (['학생', '교사', '신우'].indexOf(f.role) < 0) throw new Error('역할을 골라 주세요.');
    if (f.id) memberIn_(sc, f.id);
    const p = Object.assign(soldierIn_(f.dept === '신우회' ? f : {}), { '이름': name, '부서': f.dept, '역할': f.role, '연락처': f.phone || '', '메모': f.memo || '' });
    const mem = rows_(S.MEM);
    if (mem.some(function (m) { return m['이름'] === name && m['부서'] === f.dept && m.ID !== f.id; }))
      throw new Error('같은 부서에 같은 이름이 있어요. 구분되게 적어 주세요 (예: 김민준B).');
    if (f.pin) {
      if (!sc.super) throw new Error('비밀번호는 최고 관리자만 정할 수 있어요.');
      if (!/^\d{4}$/.test(String(f.pin))) throw new Error('비밀번호는 숫자 4자리예요.');
      p.PIN = String(f.pin);
    }
    if (f.id) { patch_(S.MEM, f.id, p); log_(sc.who, sc.label, Object.assign({}, p, { '이름': name, '부서': f.dept }), '회원 수정', '', f.pin ? '비밀번호 새로 정함' : ''); return true; }
    p.ID = uid_('M'); p['등록일'] = today_(); p['상태'] = f.status || (f.role === '교사' ? '정착' : '새가족');
    append_(S.MEM, p);
    return true;
  });
}

/* ───────── 6. 인증 시간 ───────── */
function addMin_(hm, n) { const a = hm.split(':').map(Number); let t = a[0] * 60 + a[1] + n; t = Math.max(0, Math.min(t, 1439)); return ('0' + Math.floor(t / 60)).slice(-2) + ':' + ('0' + t % 60).slice(-2); }
// 연결된 예배의 '시작 10분 전 ~ 시작' 또는 '끝 ~ 끝나고 20분' 안에만 본인 인증
function checkWindow_(timeName, space, what) {
  const st = settings_(), before = Number(st['인증전분'] || 0), after = Number(st['인증후분'] || 20);
  const d = dow_(today_()), now = hm_();
  const list = timesFor_(space).filter(function (r) { return r['이름'] === timeName; });
  if (!list.length) return;   // 시간표에 없는 이름이면 제한 없음
  const today = list.filter(function (r) { return r['요일'] === d; });
  const txt = list.map(function (r) { const s = pad_(r['시작']), e = pad_(r['끝']); return r['요일'] + ' ' + (before > 0 ? addMin_(s, -before) + '~' + s + ', ' : '') + e + '~' + addMin_(e, after); }).join(' / ');
  const ok = today.some(function (r) {
    const s = pad_(r['시작']), e = pad_(r['끝']);
    return (before > 0 && now >= addMin_(s, -before) && now < s) || (now >= e && now <= addMin_(e, after));
  });
  if (!ok) throw new Error(what + '은(는) ' + txt + '에만 인증할 수 있어요.');
}

/* ───────── 7. 선생님이 학생 점수 고치기 (기록로그에 남음) ───────── */
function apiDenEdit(pw, id, points, reason) {
  const sc = admin_(pw);
  return locked_(function () {
    const r = rows_(S.DEN).find(function (x) { return x.ID === String(id); });
    if (!r) throw new Error('기록을 찾을 수 없어요.');
    const m = rows_(S.MEM).find(function (x) { return x.ID === r['회원ID']; });
    canTouch_(sc, m);
    if (r['코드'] === 'TITHE') throw new Error('십일조 기록은 고칠 수 없어요.');
    const pt = Number(points);
    if (points === '' || isNaN(pt) || Math.abs(pt) > 100) throw new Error('점수를 숫자로 적어 주세요 (-100 ~ 100).');
    reason = String(reason || '').trim().slice(0, 100);
    if (!reason) throw new Error('고치는 이유를 적어 주세요.');
    const before = Number(r['점수']);
    patch_(S.DEN, id, { '점수': pt, '메모': (r['메모'] ? r['메모'] + ' / ' : '') + '수정 ' + before + '→' + pt + ' (' + reason + ')' });
    log_(sc.who, sc.label, m, '수정', r['항목'], r['날짜'] + ' · ' + before + ' → ' + pt + '점 · ' + reason);
    return true;
  });
}

/* ───────── 8. 선생님 한꺼번에 넣기 (지난 기록·못 체크한 아이들) ───────── */
function appendMany_(n, objs) {
  if (!objs.length) return;
  dropCache_(n);
  const sh = sh_(n), h = HEADERS[n];
  sh.getRange(sh.getLastRow() + 1, 1, objs.length, h.length)
    .setValues(objs.map(function (o) { return h.map(function (k) { return o[k] === undefined ? '' : String(o[k]); }); }));
}
// dept: 초중고등부 → code는 달란트 항목 코드 / 신우회 → code는 '예배' 또는 '모임'
function apiAdminBulk(pw, dept, code, date, ids, points, memo) {
  const sc = admin_(pw);
  if (sc.depts.indexOf(dept) < 0) throw new Error('이 부서는 넣을 수 없어요.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date || ''))) throw new Error('날짜를 골라 주세요.');
  if (date > today_()) throw new Error('앞으로 올 날짜는 넣을 수 없어요.');
  if (!ids || !ids.length) throw new Error('넣을 사람을 골라 주세요.');
  memo = String(memo || '').trim().slice(0, 200);
  return locked_(function () {
    const mem = rows_(S.MEM), out = { added: [], skipped: [] }, logs = [], recs = [];
    if (dept === DEN_DEPT) {
      const it = rows_(S.ITEM).find(function (i) { return i['코드'] === code; });
      if (!it) throw new Error('항목을 골라 주세요.');
      let pt = Number(it['점수']);
      if (code === 'T5' && points !== '' && points !== null && points !== undefined && !isNaN(Number(points))) pt = Number(points);
      const dens = rows_(S.DEN).slice();
      ids.forEach(function (id, k) {
        const m = mem.find(function (x) { return x.ID === String(id); });
        try { canTouch_(sc, m); if (m['부서'] !== DEN_DEPT) throw new Error('초중고등부가 아니에요'); checkDen_(m, it, date, dens, true); }
        catch (e) { out.skipped.push((m ? m['이름'] : id) + ' — ' + e.message); return; }
        const r = { ID: uid_('D') + k, '날짜': date, '회원ID': m.ID, '이름': m['이름'], '코드': it['코드'], '항목': it['항목'],
          '점수': pt, '상태': '승인', '입력자': '교사', '입력시각': now_(), '메모': memo };
        recs.push(r); dens.push(r); out.added.push(m['이름']);
        logs.push(logObj_(sc, m, '선생님 입력', it['항목'], date + ' · ' + (pt > 0 ? '+' : '') + pt + '점 (한꺼번에)' + (memo ? ' · ' + memo : '')));
      });
      appendMany_(S.DEN, recs);
    } else {
      const kind = ATT_KINDS.indexOf(code) >= 0 ? code : '예배';
      const att = rows_(S.ATT);
      ids.forEach(function (id, k) {
        const m = mem.find(function (x) { return x.ID === String(id); });
        try { canTouch_(sc, m); if (m['부서'] !== dept) throw new Error(dept + '가 아니에요'); }
        catch (e) { out.skipped.push((m ? m['이름'] : id) + ' — ' + e.message); return; }
        if (att.concat(recs).some(function (r) { return r['회원ID'] === m.ID && r['날짜'] === date && (r['종류'] || '예배') === kind && r['상태'] !== '반려'; })) {
          out.skipped.push(m['이름'] + ' — 이미 들어가 있어요'); return;
        }
        const r = { ID: uid_('A') + k, '날짜': date, '회원ID': m.ID, '이름': m['이름'], '부서': m['부서'], '상태': '승인', '입력시각': now_(), '처리': '선생님', '종류': kind };
        recs.push(r); out.added.push(m['이름']);
        logs.push(logObj_(sc, m, '선생님 입력', kind + ' 출석', date + ' (한꺼번에)'));
      });
      appendMany_(S.ATT, recs);
    }
    try { ensureSheet_(S.LOG); appendMany_(S.LOG, logs); } catch (e) {}
    return out;
  });
}
function logObj_(sc, m, action, item, detail) {
  return { '시각': now_(), '누가': sc.who, '권한': sc.label, '대상': m['이름'], '부서': m['부서'], '동작': action, '항목': item || '', '내용': detail || '' };
}
