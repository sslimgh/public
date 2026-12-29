/**
 * 바른글 원정대 — 서버 (구글 앱스 스크립트)
 * 1.0 (2026-11-24): 반 선택 입장 · 기록 저장(저장 번호 + 합치기) · 하루 백업 · 기록 지킴이 · 선생님 화면 · 순위표 · 게시판 · 선생님 선물 · 바르미 교환(처음엔 꺼짐)
 *
 * 수학 대륙 RPG · 헬로 모모 아일랜드에서 겪은 문제를 처음부터 막아 두었어요.
 *  - 오래된 창·기기의 기록이 새 기록을 덮지 못해요 (저장 번호 + 서버에서 합치기, 도감·바르미·배지·모은 동전은 절대 줄지 않아요)
 *  - 선생님이 지운 학생의 기록이 예전 기기에서 되살아나지 않아요
 *  - 반 전체가 한꺼번에 저장해도 밀리지 않아요 (이미 줄이 있는 학생은 잠금 없이 저장)
 *  - 기록 조각 앞에 ' 를 붙여 시트가 수식·날짜로 바꾸지 못해요. 비밀번호 0123도 그대로 지켜요
 *  - 반마다 탭을 따로 써서, 다른 반 초기화가 우리 반에 번지지 않아요
 *  - 학생마다 하루 한 칸 백업(21일). 선생님 화면에서 「기록 점검·되돌리기」
 *
 * 쓰는 법
 * 1) 새 구글 시트 → 확장 프로그램 → Apps Script → 이 코드를 그대로 붙여 넣기
 * 2) 배포 → 새 배포 → 유형: 웹 앱 → 실행: 나 / 액세스: 모든 사용자 → 배포
 * 3) 나온 웹 앱 주소를 게임 index.html 맨 위의 GAME_API 줄에 붙여 넣기
 * 4) 시트를 새로고침하면 「🌿 바른글 원정대」 메뉴가 생겨요 (학생별 자동 로그인 주소 · 반별 비밀번호 보기)
 */
const APPV = '1.4.1';   // 게임 index.html의 APPV와 같아야 해요. 다르면 선생님 화면에 빨간 글씨로 알려 줘요

/* ===== 여러 반 =====
 * 「반 목록」 탭 첫 줄의 반이 기본 반(4학년 2반)이에요. 첫 줄 반 담임 비밀번호로는 모든 반을 볼 수 있어요.
 * 다른 반은 「진도표 [4학년 1반]」처럼 반 이름이 붙은 탭을 따로 써요. */
var CLS = '';
function C(cls, fn, args) {
  const M = { vacMine: vacMine, vacSum: vacSum, adminVac: adminVac, getClasses: getClasses, teacherCheck: teacherCheck, getConfig: getConfig, getRoster: getRoster, loadState: loadState, saveProgress: saveProgress,
    hasPw: hasPw, setMyPw: setMyPw, getBoard: getBoard, getPosts: getPosts, postBoard: postBoard, likePost: likePost, getGifts: getGifts,
    tradeBox: tradeBox, tradeOffer: tradeOffer, tradeAnswer: tradeAnswer, tradeCancel: tradeCancel,
    adminData: adminData, adminSet: adminSet, adminPin: adminPin, adminTeachers: adminTeachers, adminClasses: adminClasses, adminPwList: adminPwList, adminPwSet: adminPwSet,
    adminDelete: adminDelete, adminResetAll: adminResetAll, adminGuard: adminGuard, adminRestore: adminRestore, adminGiftSend: adminGiftSend, adminGiftList: adminGiftList,
    adminPostDel: adminPostDel, adminBoardOpen: adminBoardOpen, adminTrades: adminTrades, adminTradeCancel: adminTradeCancel, adminStudent: adminStudent, classGoal: classGoal, adminGoalStart: adminGoalStart, adminNickFix: adminNickFix,
    pvpList: pvpList, pvpHost: pvpHost, pvpRooms: pvpRooms, pvpJoin: pvpJoin, pvpPoll: pvpPoll, pvpMove: pvpMove, pvpLeave: pvpLeave };
  if (!M[fn]) throw new Error('없는 기능이에요');
  CLS = clsKey_(cls);
  /* 손님(이름이 '손님'으로 시작)은 보기만: 저장·기록하는 기능은 막아요 */
  const RO = { getClasses: 1, teacherCheck: 1, getConfig: 1, getRoster: 1, getBoard: 1, getPosts: 1, hasPw: 1, classGoal: 1 };
  const a0 = (args || [])[0], nm = String(a0 && typeof a0 === 'object' ? a0.name || '' : a0 || '');
  if (!RO[fn] && /^(\d+번 )?손님/.test(nm)) return { ok: false, why: 'guest' };
  return M[fn].apply(null, args || []);
}
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
var CLASSES_ = null;
function classes_() {
  if (CLASSES_) return CLASSES_;
  let sh = ss_().getSheetByName('반 목록');
  if (!sh) {
    sh = ss_().insertSheet('반 목록');
    sh.getRange(1, 1, 1, 2).setValues([['반 이름', '설명']]).setFontWeight('bold').setBackground('#fff2cc');
    sh.getRange(2, 1, 3, 2).setValues([['4학년 2반', '첫 줄의 반이 기본 반이에요. 첫 줄 반 담임 비밀번호로는 모든 반을 볼 수 있어요.'], ['4학년 1반', '다른 반은 반 이름만 쓰면 돼요. 그 반 탭은 학생이 처음 들어올 때 저절로 생겨요.'], ['4학년 3반', '반을 빼려면 이 줄을 지우면 돼요.']]);
    sh.setColumnWidth(1, 160); sh.setColumnWidth(2, 560); sh.setFrozenRows(1);
  }
  const n = sh.getLastRow();
  const L = n < 2 ? [] : sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0] == null ? '' : r[0]).trim().replace(/[\[\]]/g, '').slice(0, 20)).filter(String);
  CLASSES_ = L.length ? L : ['4학년 2반'];
  return CLASSES_;
}
function clsKey_(c) { const L = classes_(); c = String(c == null ? '' : c).trim(); if (!c || c === L[0] || L.indexOf(c) < 0) return ''; return c; }
function nm_(t) { return CLS ? t + ' [' + CLS + ']' : t; }
function getClasses() { return classes_(); }
function tab_(name, head) {
  name = nm_(name);
  let sh = ss_().getSheetByName(name);
  if (!sh) { sh = ss_().insertSheet(name); sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fff2cc'); sh.setFrozenRows(1); }
  else if (sh.getLastColumn() < head.length) sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fff2cc');
  return sh;
}
function findRow_(sh, name) { const n = sh.getLastRow(); if (n < 2) return 0; const v = sh.getRange(2, 1, n - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (String(v[i][0]).replace(/^'/, '') === name) return i + 2; return 0; }
function clean_(v, n) { return String(v == null ? '' : v).replace(/[|\r\n]/g, ' ').trim().slice(0, n || 40); }
function safe_(v, n) { const s = clean_(v, n || 300); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function isTeacher_(n) { return /^0번 /.test(String(n || '')); }
function today_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'); }
function fmt_(d, f) { try { return d instanceof Date ? Utilities.formatDate(d, 'Asia/Seoul', f || 'M/d HH:mm') : String(d == null ? '' : d).replace(/^'/, ''); } catch (e) { return ''; } }
function ds_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v == null ? '' : v).replace(/^'/, ''); }
function esc_(s) { return String(s).replace(/[^\w ]/g, c => '\\u' + ('000' + c.charCodeAt(0).toString(16)).slice(-4)); }

/* ===== 게임 앱(GitHub)에서 오는 요청 ===== */
function doPost(e) {
  let p = null; try { p = JSON.parse(e.postData.contents); } catch (err) {}
  let out;
  if (p && p.rpc) {
    try { if (p.app && /^https:\/\/[\w.-]+\.github\.io\//.test(p.app)) { const P = PropertiesService.getScriptProperties(); if (P.getProperty('appUrl') !== p.app) P.setProperty('appUrl', p.app); } } catch (err) {}
    try { out = { ok: true, r: C(p.c || '', String(p.f || ''), p.a || []) }; }
    catch (err) { out = { ok: false, err: String(err && err.message || err) }; }
  } else out = { ok: false, err: '잘못된 요청이에요' };
  return ContentService.createTextOutput(JSON.stringify(out, (k, v) => v instanceof Date ? v.toISOString() : v)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  let url = ''; try { url = PropertiesService.getScriptProperties().getProperty('appUrl') || ''; } catch (e) {}
  return HtmlService.createHtmlOutput('<div style="font-family:sans-serif;padding:20px"><h2>바른글 원정대 서버가 켜져 있어요 (v' + APPV + ')</h2><p>게임은 앱 주소로 들어가요' + (url ? ': <a href="' + url + '">' + url + '</a>' : '') + '</p></div>').setTitle('바른글 원정대 서버');
}

/* ===== 설정 (반마다) =====
 * 「설정」 탭: 2줄 선생님 비밀번호 · 3줄 담임 선생님 이름 · 4줄 게임 설정(게임 안 선생님 화면에서 바꿔요) */
const T0 = { '': '임근홍', '4학년 1반': '남윤수', '4학년 3반': '강하은' };
function cfgSheet_() {
  let sh = ss_().getSheetByName(nm_('설정'));
  if (!sh) {
    sh = ss_().insertSheet(nm_('설정'));
    sh.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']]).setFontWeight('bold').setBackground('#fff2cc');
    sh.getRange(2, 2, 3, 1).setNumberFormat('@');
    sh.getRange(2, 1, 3, 3).setValues([
      ['선생님 비밀번호', String(1000 + Math.floor(Math.random() * 9000)), '게임에서 「0번 ' + (T0[CLS] || '이름') + '」으로 들어올 때 넣는 비밀번호예요. 게임 안 선생님 화면에서 바꿀 수 있어요.' + (CLS ? '' : ' 이 반(첫 줄 반) 비밀번호로는 모든 반을 볼 수 있으니 꼭 바꿔 주세요.')],
      ['담임 선생님 이름', T0[CLS] || '', '이름과 비밀번호가 둘 다 맞아야 선생님 화면이 열려요.'],
      ['게임 설정', '{}', '게임 안 선생님 화면 → 게임 설정에서 바꿔요. 여기는 건드리지 마세요.']]);
    sh.setColumnWidth(1, 160); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 520);
  }
  return sh;
}
function cfgPin_() { return String(cfgSheet_().getRange(2, 2).getValue() == null ? '' : cfgSheet_().getRange(2, 2).getValue()).replace(/^'/, '').trim(); }
function cfgName_() { return String(cfgSheet_().getRange(3, 2).getValue() || '').replace(/\s+/g, '').trim(); }
function pinEq_(a, b) { a = String(a == null ? '' : a).replace(/^'/, '').trim(); b = String(b == null ? '' : b).replace(/^'/, '').trim(); return a !== '' && b !== '' && (a === b || (/^\d+$/.test(a) && /^\d+$/.test(b) && Number(a) === Number(b))); } /* 시트가 0123을 123으로 바꿔도 맞게 */
/* 게임은 「이름|비밀번호」를 보내요 */
function tok_(t) { t = String(t || ''); const i = t.indexOf('|'); return i < 0 ? { name: '', pin: t.trim() } : { name: t.slice(0, i).replace(/^0번\s*/, '').replace(/\s+/g, '').trim(), pin: t.slice(i + 1).trim() }; }
function clsPinOk_(t) { const k = tok_(t); if (!pinEq_(k.pin, cfgPin_())) return false; const n = cfgName_(); return !n || k.name === n; }
function mainPinOk_(t) { const keep = CLS; CLS = ''; try { return clsPinOk_(t); } finally { CLS = keep; } }
function pinOk_(t) { return mainPinOk_(t) || (CLS !== '' && clsPinOk_(t)); }
function teacherCheck(t) { const main = mainPinOk_(t), ok = main || (CLS !== '' && clsPinOk_(t)); return { ok: ok, main: main, cls: CLS || classes_()[0], teacher: cfgName_(), appv: APPV }; }
let CFGC_ = {};
function getConfig() {
  const ck = 'cfg_' + (CLS || 'main'); if (CFGC_[ck]) return CFGC_[ck];
  try { const c = CacheService.getScriptCache().get(ck); if (c) return (CFGC_[ck] = JSON.parse(c)); } catch (e) {}
  let o = {}; try { o = JSON.parse(String(cfgSheet_().getRange(4, 2).getValue() || '{}').replace(/^'/, '')) || {}; } catch (e) { o = {}; }
  const out = { appv: APPV, cfg: o, nf: nickFix_() };
  try { CacheService.getScriptCache().put(ck, JSON.stringify(out), 30); } catch (e) {}
  return (CFGC_[ck] = out);
}
function gcfg_(k, d) { const c = getConfig().cfg || {}; return c[k] === undefined ? d : c[k]; }
function adminSet(t, cfg) {
  if (!pinOk_(t)) return { ok: false };
  if (!cfg || typeof cfg !== 'object') return { ok: false };
  const s = JSON.stringify(cfg); if (s.length > 20000) return { ok: false, why: 'big' };
  delete cfg.pin;
  cfgSheet_().getRange(4, 2).setNumberFormat('@').setValue("'" + JSON.stringify(cfg));
  const ck = 'cfg_' + (CLS || 'main'); delete CFGC_[ck]; try { CacheService.getScriptCache().remove(ck); } catch (e) {}
  return { ok: true, cfg: getConfig() };
}
/* 비밀번호·담임 이름 바꾸기: 담임은 자기 반만, 첫 줄 반 담임은 모든 반 */
function adminPin(t, cls, pin, name) {
  const main = mainPinOk_(t);
  if (!main && !(CLS !== '' && clsPinOk_(t))) return { ok: false, why: 'auth' };
  const target = main ? clsKey_(cls == null ? CLS : cls) : CLS;
  pin = String(pin == null ? '' : pin).trim(); if (pin && !/^\d{4,8}$/.test(pin)) return { ok: false, why: 'form' };
  const keep = CLS; CLS = target;
  try { const sh = cfgSheet_(); if (pin) sh.getRange(2, 2).setNumberFormat('@').setValue("'" + pin); if (main && name != null) sh.getRange(3, 2).setValue(String(name).replace(/\s+/g, '').slice(0, 10)); }
  finally { CLS = keep; }
  if (!main) return { ok: true };
  if (pin && target === '') t = tok_(t).name + '|' + pin;  /* 내 비밀번호를 바꿨으면 새 비밀번호로 목록을 읽어요 */
  return adminTeachers(t);
}
function adminTeachers(t) {
  if (!mainPinOk_(t)) return { ok: false };
  const keep = CLS, L = classes_();
  try { return { ok: true, list: L.map((c, i) => { CLS = i === 0 ? '' : c; return { cls: c, teacher: cfgName_(), pin: cfgPin_(), main: i === 0 }; }) }; } finally { CLS = keep; }
}
function adminClasses(t, list) {
  if (!mainPinOk_(t)) return { ok: false, why: 'main' };
  const main = classes_()[0];
  let L = (list || []).map(x => String(x == null ? '' : x).trim().replace(/[\[\]]/g, '').slice(0, 20)).filter(String);
  L = [main].concat(L.filter((x, i) => x !== main && L.indexOf(x) === i)).slice(0, 30);
  const sh = ss_().getSheetByName('반 목록');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).clearContent();
  sh.getRange(2, 1, L.length, 1).setValues(L.map(x => [x]));
  CLASSES_ = null;
  return adminTeachers(t);
}

/* ===== 학생 명단 · 비밀번호 ===== */
function getRoster() {
  const sh = ss_().getSheetByName(nm_('학생 명단')); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().map(r => { const n = String(r[0]).replace(/\D/g, ''), nm = String(r[1]).replace(/\s+/g, ''); return n && nm ? Number(n) + '번 ' + nm : ''; }).filter(Boolean);
}
function pwSheet_() { return tab_('비밀번호', ['번호·이름', '비밀번호', '바꾼 때', '바꾼 사람']); }
function pwOf_(name) { const sh = ss_().getSheetByName(nm_('비밀번호')); if (!sh || sh.getLastRow() < 2) return ''; const r = findRow_(sh, clean_(name, 20)); if (!r) return ''; const v = sh.getRange(r, 2).getValue(); return String(v == null ? '' : v).replace(/^'/, '').trim(); }
function pwOk_(name, pw) { const p = pwOf_(name); return !p || String(pw == null ? '' : pw).trim() === p; }
function pwSet_(name, pw, who) {
  const sh = pwSheet_(); name = clean_(name, 20); let r = findRow_(sh, name);
  if (!pw) { if (r) sh.deleteRow(r); return; }
  if (!r) r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, 4).setValues([[safe_(name, 20), "'" + pw, new Date(), who || '']]);
}
function hasPw(name) { return { has: !!pwOf_(name), req: !!gcfg_('pwReq', false) }; }
function setMyPw(name, oldPw, newPw) {
  if (!name || isTeacher_(name)) return { ok: false, why: 'teacher' };
  newPw = String(newPw == null ? '' : newPw).trim(); if (newPw && !/^\d{4}$/.test(newPw)) return { ok: false, why: 'form' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { if (!pwOk_(name, oldPw)) return { ok: false, why: 'old' }; pwSet_(name, newPw, '학생'); return { ok: true, has: !!newPw }; } finally { lock.releaseLock(); }
}
function adminPwList(t) {
  if (!pinOk_(t)) return { ok: false };
  const names = {}; getRoster().forEach(n => names[n] = 1); students_().forEach(s => names[s.name] = 1);
  const sh = ss_().getSheetByName(nm_('비밀번호')), pw = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => { const n = String(r[0] || '').replace(/^'/, ''); if (!n) return; names[n] = 1; pw[n] = { pw: String(r[1]).replace(/^'/, ''), at: fmt_(r[2]), who: String(r[3] || '') }; });
  return { ok: true, list: Object.keys(names).filter(n => !isTeacher_(n)).sort((a, b) => (parseInt(a) || 0) - (parseInt(b) || 0)).map(n => ({ name: n, pw: pw[n] ? pw[n].pw : '', at: pw[n] ? pw[n].at : '', who: pw[n] ? pw[n].who : '' })) };
}
function adminPwSet(t, name, pw) {
  if (!pinOk_(t)) return { ok: false };
  pw = String(pw == null ? '' : pw).trim(); if (pw && !/^\d{4}$/.test(pw)) return { ok: false, why: 'form' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { pwSet_(name, pw, '선생님'); } finally { lock.releaseLock(); }
  return adminPwList(t);
}

/* ===== 기록 저장 =====
 * 저장 칸: 번호·이름 | 저장 시각 | 진행 상황(40,000자씩 6칸) | 저장 번호 */
const ST_SH = '저장(건드리지 마세요)', ST_N = 6, ST_W = 40000;
const ST_HEAD = ['번호·이름', '저장 시각'].concat(['진행 상황'], Array(ST_N - 1).fill('(이어서)'), ['저장 번호']);
const PHEAD = ['번호·이름', '마지막 접속', '만난 몬', '데려온 몬', '가진 바르미', '진화한 바르미', '가장 높은 레벨', '소대장 배지', '맞힌 문제', '틀린 문제', '정답률(%)', '동전', '등급', '등급 점수', '출석 일수', '마지막 날짜', '탐험가 이름', '실력 평가(처음/최고)', '레벨 합계', '카드(자동)', '대전 팀(자동)', '원정 훈장', '놀이터 기록(자동)'];
function joinParts_(arr) { let P = arr.map(x => String(x == null ? '' : x)); if (P[0].charAt(0) === "'") P = P.map(x => x.replace(/^'/, '')); return P.join(''); }
function stateRow_(name) { const sh = ss_().getSheetByName(nm_(ST_SH)); if (!sh) return null; const r = findRow_(sh, name); if (!r) return null; return { sh: sh, row: r, v: sh.getRange(r, 1, 1, ST_HEAD.length).getValues()[0] }; }
function stateOf_(name) { const x = stateRow_(name); if (!x) return null; const s = joinParts_(x.v.slice(2, 2 + ST_N)); if (!s) return null; try { return JSON.parse(s); } catch (e) { return { broken: 1 }; } }
function writeState_(name, obj, row, rev) {
  const sh = tab_(ST_SH, ST_HEAD);
  const st = BG_MERGE.slim(obj, ST_N * ST_W - 500);
  if (st.length > ST_N * ST_W) throw new Error('기록이 너무 커요');
  if (!row) row = findRow_(sh, name) || sh.getLastRow() + 1;
  const parts = []; for (let i = 0; i < ST_N; i++) { const p = st.slice(i * ST_W, (i + 1) * ST_W); parts.push(p ? "'" + p : ''); }  /* ' 를 붙여 글자로만 저장 (수식으로 바뀌지 않게) */
  sh.getRange(row, 1, 1, ST_HEAD.length).setValues([[safe_(name, 20), new Date()].concat(parts, [rev])]);
  return row;
}
function resetTsOf_(cur) { return cur && cur.reset ? Number(cur.ts) || 1 : 0; }
function loadState(name, pw) {
  name = clean_(name, 20);
  if (isTeacher_(name) ? !pinOk_(name + '|' + pw) : !pwOk_(name, pw)) return { pw: pw ? 'wrong' : 'need' };
  const x = stateRow_(name); if (!x) return { s: null, v: 0 };
  return { s: joinParts_(x.v.slice(2, 2 + ST_N)) || null, v: Number(x.v[2 + ST_N]) || 0 };
}
/* 저장: 서버 기록과 합친 뒤 저장 번호를 하나 올려요. 이미 줄이 있는 학생은 잠금 없이 바로 저장 */
function saveProgress(p) {
  if (!p || !p.name) return { ok: false };
  const name = clean_(p.name, 20);
  /* 선생님 탐험 기록(0번 이름)은 선생님 비밀번호로 저장해요. 순위·반 목표·학생 목록에는 안 들어가요 */
  if (isTeacher_(name) ? !pinOk_(name + '|' + p.pw) : !pwOk_(name, p.pw)) return { ok: false, why: 'pw' };
  let r = save_(name, p, false); if (r !== 'lock') return r;
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try { return save_(name, p, true); } finally { lock.releaseLock(); }
}
function save_(name, p, locked) {
  const ssh = ss_().getSheetByName(nm_(ST_SH)), psh = ss_().getSheetByName(nm_('진도표'));
  if (!locked && (!ssh || !psh || !findRow_(ssh, name) || !findRow_(psh, name))) return 'lock';
  let inc; try { inc = JSON.parse(String(p.state || '')); } catch (e) { return { ok: false, why: 'bad' }; }
  if (!inc || typeof inc !== 'object') return { ok: false, why: 'bad' };
  const x = stateRow_(name), rev = x ? Number(x.v[2 + ST_N]) || 0 : 0;
  let cur = null; if (x) { const s = joinParts_(x.v.slice(2, 2 + ST_N)); if (s) { try { cur = JSON.parse(s); } catch (e) { cur = null; } } }
  /* 선생님이 지운 학생: 지운 뒤에 받아들인 기기(rs가 지운 시각 이후)에서 온 기록만 받아요 */
  const rt = resetTsOf_(cur); if (rt && (Number(inc.rs) || 0) < rt) return { ok: false, why: 'reset', ts: rt };
  let merged = inc;
  if (cur && !cur.reset && !cur.broken) {
    merged = BG_MERGE.merge(cur, inc);
    const dr = BG_MERGE.drops(merged, inc);  /* 합친 결과보다 줄어든 기록이 들어왔다 = 예전 기기 */
    if (dr.length) guardLog_(name, dr.map(d => d.what).join(', '), dr.map(d => d.had).join(', '), dr.map(d => d.got).join(', '), '예전 기기의 기록이라 서버 기록과 합쳐 저장');
  }
  merged.ts = Math.max(Number(merged.ts) || 0, Date.now() - 1000);
  const nv = rev + 1;
  if (x) { try { if (ds_(x.v[1]) !== today_() && cur && !cur.reset) backup_(name, cur, '하루 첫 저장'); } catch (e) {} }
  writeState_(name, merged, x ? x.row : 0, nv);
  summary_(name, merged, p);
  const changed = BG_MERGE.differs(merged, inc);
  return { ok: true, v: nv, st: changed ? JSON.stringify(merged) : null };
}
function testSum_(s) {
  const T = (s && s.tests) || {};
  return Object.keys(T).sort().map(k => k.slice(0, 1) + '~' + k.slice(1, 2) + k.slice(2) + ' ' + (Number(T[k].first) || 0) + '/' + (Number(T[k].best) || 0)).join(', ');
}
function card_(s) { try { if (!s || !s.shareCard) return ''; const t = (s && s.team) || [], L = t[0] || {}; return "'" + JSON.stringify({ h: String(s.hero || ''), sp: String(L.sp || ''), st: Number(L.stage) || 1, lv: Number(L.lv) || 1, nm: String(L.nick || '').slice(0, 12), hat: String(s.hat || ''), sh: L.shiny ? 1 : 0 }); } catch (e) { return ''; } }
function pgCol_(s) { try { const r = (s && s.pgRec) || {}, o = {}; ['run', 'guard', 'fish'].forEach(k => { const x = r[k]; if (x) o[k] = { b: Number(x.b) || 0, t: Number(x.t) || 0, d: Number(x.d) || 0 }; }); return "'" + JSON.stringify(o); } catch (e) { return ''; } }
function medalN_(s) { try { return Math.max(Number(s && s.medalN) || 0, Object.keys((s && s.medal) || {}).filter(k => k !== '_init').length); } catch (e) { return 0; } }
function lvSum_(s) { return ((s && s.team) || []).concat((s && s.box) || []).reduce((a, m) => a + (Number(m && m.lv) || 0), 0); }
function summary_(name, s, p) {
  const sh = tab_('진도표', PHEAD); let row = findRow_(sh, name);
  const st = BG_MERGE.stat(s), tot = st.ok + st.ng, old = row ? sh.getRange(row, 1, 1, PHEAD.length).getValues()[0] : null;
  const days = Math.max(Number(p.days) || 0, old ? Number(old[14]) || 0 : 0);
  const vals = [safe_(name, 20), new Date(), st.seen, st.caught, st.mons, st.evo, st.lvMax, st.badges, st.ok, st.ng, tot ? Math.round(st.ok / tot * 100) : 0, st.coin, safe_(p.grade || '', 20), Number(p.score) || 0, days, "'" + today_(), safe_(s && s.nick || '', 12), testSum_(s), lvSum_(s), card_(s), pvpCol_(s, st), medalN_(s), pgCol_(s)];
  if (!row) row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, PHEAD.length).setValues([vals]);
}
function students_() {
  const sh = ss_().getSheetByName(nm_('진도표')); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, PHEAD.length).getValues().filter(r => r[0]).map(r => ({ name: String(r[0]).replace(/^'/, ''), last: fmt_(r[1]), seen: Number(r[2]) || 0, caught: Number(r[3]) || 0, mons: Number(r[4]) || 0, lvSum: Number(r[18]) || 0,
    evo: Number(r[5]) || 0, lvMax: Number(r[6]) || 0, badges: Number(r[7]) || 0, ok: Number(r[8]) || 0, ng: Number(r[9]) || 0, acc: Number(r[10]) || 0, coin: Number(r[11]) || 0, grade: String(r[12] || ''), score: Number(r[13]) || 0, days: Number(r[14]) || 0, lastDay: ds_(r[15]), nick: String(r[16] || '').replace(/^'/, ''), card: (() => { try { return JSON.parse(String(r[19] || '').replace(/^'/, '')) } catch (e) { return null } })(), pvp: (() => { try { return JSON.parse(String(r[20] || '').replace(/^'/, '')) } catch (e) { return null } })(), md: Number(r[21]) || 0, pg: (() => { try { return JSON.parse(String(r[22] || '').replace(/^'/, '')) } catch (e) { return null } })() }));
}
/* ===== 우리 반 목표: 진도표의 '맞힌 문제'를 모두 더해요 (손님·선생님 빼고) ===== */
function classOk_() { return students_().filter(s => !isTeacher_(s.name) && !/^(\d+번 )?손님/.test(s.name)).reduce((a, s) => a + (s.ok || 0), 0); }
function classGoal() {
  const c = getConfig().cfg || {}; if (c.goalOn === false) return { ok: true, on: false };
  const ck = 'goal_' + (CLS || 'main'); let sum = null;
  try { const v = CacheService.getScriptCache().get(ck); if (v != null) sum = Number(v); } catch (e) {}
  if (sum == null) { sum = classOk_(); try { CacheService.getScriptCache().put(ck, String(sum), 120); } catch (e) {} }
  return { ok: true, on: true, sum: Math.max(0, sum - (Number(c.goalBase) || 0)), need: Number(c.goalN) || 500, orb: c.goalOrb == null ? 3 : Number(c.goalOrb), round: Number(c.goalRound) || 1 };
}
function adminGoalStart(t) {
  if (!pinOk_(t)) return { ok: false };
  const c = Object.assign({}, getConfig().cfg || {}); c.goalBase = classOk_(); c.goalRound = (Number(c.goalRound) || 1) + 1;
  try { CacheService.getScriptCache().remove('goal_' + (CLS || 'main')); } catch (e) {}
  const r = adminSet(t, c); return { ok: !!(r && r.ok), cfg: c };
}
/* ===== 탐험가 이름: 선생님이 고친 이름 (반마다 따로) ===== */
function nickFix_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('nf_' + (CLS || 'main')) || '{}') || {}; } catch (e) { return {}; } }
function adminNickFix(t, name, nk) {
  if (!pinOk_(t)) return { ok: false };
  nk = String(nk || '').replace(/\s/g, ''); if (!/^[가-힣]{2,6}$/.test(nk)) return { ok: false, why: 'bad' };
  const m = nickFix_(); m[clean_(name, 20)] = { n: nk, v: Date.now() };
  PropertiesService.getScriptProperties().setProperty('nf_' + (CLS || 'main'), JSON.stringify(m));
  const ck = 'cfg_' + (CLS || 'main'); delete CFGC_[ck]; try { CacheService.getScriptCache().remove(ck); } catch (e) {}
  return { ok: true };
}
/* ===== 순위표 ===== */
function getBoard(name) {
  if (!gcfg_('rank', true) && !isTeacher_(name)) return { off: true, list: [] };
  const nk = gcfg_('nickRank', false);
  return { list: students_().filter(s => !isTeacher_(s.name)).map(s => ({ name: s.name, nick: nk ? s.nick : '', caught: s.caught, evo: s.evo, score: s.score, grade: s.grade, badges: s.badges, lvMax: s.lvMax, lvSum: s.lvSum, mons: s.mons, seen: s.seen, ok: s.ok, acc: s.acc, tot: s.ok + s.ng, days: s.days, coin: s.coin, card: s.card, md: s.md, pg: s.pg })) };
}

/* ===== 🛟 기록 지킴이: 하루 한 칸 백업(21일) · 점검 · 되돌리기 ===== */
const BK_SH = '백업(건드리지 마세요)', BK_DAYS = 21;
const BK_HEAD = ['번호·이름', '날짜', '백업한 시각', '이유', '데려온 몬', '가진 바르미', '배지'].concat(['진행 상황'], Array(ST_N - 1).fill('(이어서)'));
function backup_(name, obj, why) {
  const st = BG_MERGE.stat(obj), j = BG_MERGE.slim(obj, ST_N * ST_W - 500), sh = tab_(BK_SH, BK_HEAD);
  const parts = []; for (let i = 0; i < ST_N; i++) { const p = j.slice(i * ST_W, (i + 1) * ST_W); parts.push(p ? "'" + p : ''); }
  sh.appendRow([safe_(name, 20), "'" + today_(), new Date(), why || '', st.caught, st.mons, st.badges].concat(parts));
  /* 오래된 백업 지우기 */
  const cut = Utilities.formatDate(new Date(Date.now() - BK_DAYS * 864e5), 'Asia/Seoul', 'yyyy-MM-dd'), n = sh.getLastRow();
  if (n > 2) { const v = sh.getRange(2, 1, n - 1, 2).getValues(); for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]).replace(/^'/, '') === name && ds_(v[i][1]) < cut) sh.deleteRow(i + 2); }
}
/* 백업 시트를 한 번만 읽어 학생별로 나눠요(점검·되돌리기를 빠르게) */
function bkAll_() {
  const sh = ss_().getSheetByName(nm_(BK_SH)), M = {}; if (!sh || sh.getLastRow() < 2) return M;
  sh.getRange(2, 1, sh.getLastRow() - 1, BK_HEAD.length).getValues().forEach(r => { const n = String(r[0]).replace(/^'/, ''); (M[n] = M[n] || []).push(r); });
  return M;
}
function backupsOf_(name, M) {
  const L = []; ((M || bkAll_())[name] || []).forEach(r => { try { const o = JSON.parse(joinParts_(r.slice(7, 7 + ST_N))); if (o && !o.reset) L.push(o); } catch (e) {} });
  return L;
}
const GD_SH = '기록 지킴이';
function guardLog_(name, what, had, got, how) {
  try { const sh = tab_(GD_SH, ['시각', '번호·이름', '무엇', '서버에 있던 값', '들어온 값', '처리']); sh.appendRow([new Date(), safe_(name, 20), String(what), "'" + had, "'" + got, how]); if (sh.getLastRow() > 3000) sh.deleteRows(2, 500); } catch (e) {}
}
function bestOf_(cur, snaps) { let best = cur && !cur.broken && !cur.reset ? cur : null; const rs = best ? best.rs || 0 : 0; snaps.forEach(b => { if ((b.rs || 0) < rs) return; best = best ? BG_MERGE.merge(b, best) : b; }); return best; }
function adminGuard(t) {
  if (!pinOk_(t)) return { ok: false };
  const sh = ss_().getSheetByName(nm_(ST_SH)), list = [], BM = bkAll_();
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(r => {
    const n = String(r[0]).replace(/^'/, ''); if (!n || isTeacher_(n)) return; const cur = stateOf_(n); if (!cur || cur.reset) return;
    const best = bestOf_(cur, backupsOf_(n, BM)); if (!best) return;
    const dr = cur.broken ? [{ what: '저장 기록이 깨짐', had: '-', got: '-' }] : BG_MERGE.drops(best, cur);
    list.push({ name: n, ok: !dr.length, lost: dr.map(d => d.what + ' ' + d.had + '→' + d.got), now: cur.broken ? {} : BG_MERGE.stat(cur), best: BG_MERGE.stat(best) });
  });
  const g = ss_().getSheetByName(nm_(GD_SH)); let log = [];
  if (g && g.getLastRow() > 1) { const k = Math.min(30, g.getLastRow() - 1); log = g.getRange(g.getLastRow() - k + 1, 1, k, 6).getValues().reverse().map(r => [fmt_(r[0]), String(r[1]), String(r[2]), String(r[3]).replace(/^'/, ''), String(r[4]).replace(/^'/, ''), String(r[5])]); }
  list.sort((a, b) => (a.ok - b.ok) || String(a.name).localeCompare(String(b.name), 'ko', { numeric: true }));
  return { ok: true, list: list, log: log };
}
function adminRestore(t, names) {
  if (!pinOk_(t)) return { ok: false };
  const lock = LockService.getScriptLock(); lock.waitLock(20000); const done = [];
  try {
    const L = names === 'all' ? adminGuard(t).list.filter(x => !x.ok).map(x => x.name) : [].concat(names || []), BM = bkAll_();
    L.forEach(n => { const x = stateRow_(n); if (!x) return; const cur = stateOf_(n); if (!cur || cur.reset) return; const best = bestOf_(cur, backupsOf_(n, BM)); if (!best) return;
      best.ts = Date.now(); backup_(n, cur.broken ? best : cur, '되돌리기 전'); writeState_(n, best, x.row, (Number(x.v[2 + ST_N]) || 0) + 1); summary_(n, best, {}); guardLog_(n, '되돌리기', '-', '-', '백업과 합쳐 되돌림'); done.push(n); });
  } finally { lock.releaseLock(); }
  return { ok: true, done: done };
}
/* 학생 지우기 · 모두 초기화: '지움' 표시를 남겨 예전 기기의 기록이 되살아나지 않게 해요 */
function wipeName_(name) {
  const x = stateRow_(name), cur = x ? stateOf_(name) : null;
  if (cur && !cur.reset) try { backup_(name, cur, '지우기 전'); } catch (e) {}
  writeState_(name, { name: name, reset: 1, ts: Date.now() }, x ? x.row : 0, x ? (Number(x.v[2 + ST_N]) || 0) + 1 : 1);
  const p = ss_().getSheetByName(nm_('진도표')); if (p) { const r = findRow_(p, name); if (r) p.deleteRow(r); }
}
function adminDelete(t, name) { if (!pinOk_(t)) return { ok: false }; name = clean_(name, 20); const lock = LockService.getScriptLock(); lock.waitLock(20000); try { wipeName_(name); } finally { lock.releaseLock(); } return { ok: true }; }
function adminResetAll(t) {
  if (!pinOk_(t)) return { ok: false };
  const lock = LockService.getScriptLock(); lock.waitLock(25000); let n = 0;
  try { const sh = ss_().getSheetByName(nm_(ST_SH)); if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).replace(/^'/, '')).filter(x => x && !isTeacher_(x)).forEach(x => { wipeName_(x); n++; }); }
  finally { lock.releaseLock(); }
  return { ok: true, n: n };
}

/* ===== 선생님 화면: 학생 목록 · 규칙별 정답률 · 많이 틀린 문제 ===== */
function adminData(t) {
  if (!pinOk_(t)) return { ok: false };
  const sh = ss_().getSheetByName(nm_(ST_SH)), rules = {}, wrong = {}, tests = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, ST_HEAD.length).getValues().forEach(r => {
    const n = String(r[0]).replace(/^'/, ''); if (!n || isTeacher_(n)) return; let s; try { s = JSON.parse(joinParts_(r.slice(2, 2 + ST_N))); } catch (e) { return; } if (!s || s.reset) return;
    Object.keys(s.mast || {}).forEach(k => { const a = rules[k] || (rules[k] = { k: k, ok: 0, n: 0, weak: [] }); const L = s.mast[k] || []; const ok = L.filter(x => x).length; a.ok += ok; a.n += L.length; if (L.length >= 3 && ok / L.length < 0.5) a.weak.push(n); });
    if (s.tests) tests[n] = s.tests;
    (s.notes || []).forEach(x => { if (x.st >= 2) return; const w = wrong[x.q] || (wrong[x.q] = { q: x.q, n: 0, who: [] }); w.n++; if (w.who.length < 30) w.who.push(n); });
  });
  return { ok: true, students: students_().filter(s => !isTeacher_(s.name)), roster: getRoster(), rules: Object.keys(rules).map(k => rules[k]), wrong: Object.keys(wrong).map(k => wrong[k]).sort((a, b) => b.n - a.n).slice(0, 30), cfg: getConfig(), appv: APPV, today: today_(), tests: tests };
}
function adminStudent(t, name) {
  if (!pinOk_(t)) return { ok: false };
  const s = stateOf_(clean_(name, 20)); if (!s || s.reset || s.broken) return { ok: true, none: true };
  return { ok: true, nick: s.nick || '', mast: s.mast || {}, diff: s.diff || {}, notes: (s.notes || []).slice(-40), dex: s.dex || {}, team: (s.team || []).concat(s.box || []).map(m => ({ sp: m.sp, lv: m.lv, stage: m.stage, nick: m.nick || '' })), log: s.log || {}, subB: s.subB || {}, tests: s.tests || {}, req: s.req ? { total: Number(s.req.total) || 0, allDay: Number(s.req.allDay) || 0 } : null, md: medalN_(s) };
}

/* ===== 🎁 선생님 선물 =====
 * 학생 게임은 「받은 선물 번호」를 기록에 남겨요(gIn). 선물을 받고 저장 전에 창을 닫아도, 다음에 들어오면 다시 채워져요(두 번 받지는 않아요). */
const GFHEAD = ['번호', '보낸 때', '받는 사람', '선물', '수량', '한마디', '상태', '받은 때'];
function adminGiftSend(t, names, item, qty, msg) {
  if (!pinOk_(t)) return { ok: false };
  item = String(item || ''); if (!/^(coin|orb|potion|candy|sp_[a-z]\d{1,3})$/.test(item)) return { ok: false, why: 'bad' };
  qty = /^sp_/.test(item) ? 1 : Math.max(1, Math.min(item === 'coin' ? 200 : 20, parseInt(qty, 10) || 1)); msg = clean_(msg, 40).replace(/^[=+\-@]/, "'$&");
  const to = (Array.isArray(names) ? names : [names]).map(n => clean_(n, 20)).filter(n => n && !isTeacher_(n));
  if (!to.length) return { ok: false, why: 'who' };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = tab_('선물', GFHEAD), n = sh.getLastRow(); let id = n > 1 ? Math.max.apply(null, sh.getRange(2, 1, n - 1, 1).getValues().map(r => Number(r[0]) || 0)) : 0; const now = new Date();
    const rows = to.map(x => [++id, now, safe_(x, 20), item, qty, msg, '대기', '']);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, GFHEAD.length).setValues(rows);
    return { ok: true, n: rows.length, list: adminGiftList(t).list };
  } finally { lock.releaseLock(); }
}
function adminGiftList(t) {
  if (!pinOk_(t)) return { ok: false };
  const sh = tab_('선물', GFHEAD), n = sh.getLastRow(); if (n < 2) return { ok: true, list: [] };
  return { ok: true, list: sh.getRange(Math.max(2, n - 79), 1, Math.min(80, n - 1), GFHEAD.length).getValues().reverse().map(r => ({ at: fmt_(r[1]), to: String(r[2]).replace(/^'/, ''), item: String(r[3]), qty: Number(r[4]) || 1, msg: String(r[5] || ''), st: String(r[6]), got: fmt_(r[7]) })) };
}
function getGifts(name, pw) {
  name = clean_(name, 20); if (!name || isTeacher_(name) || !pwOk_(name, pw)) return { ok: false };
  const sh = ss_().getSheetByName(nm_('선물')); if (!sh || sh.getLastRow() < 2) return { ok: true, list: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, GFHEAD.length).getValues(), out = [], mark = [];
  v.forEach((r, i) => { if (String(r[2]).replace(/^'/, '') !== name) return; out.push({ id: Number(r[0]), item: String(r[3]), qty: Number(r[4]) || 1, msg: String(r[5] || '') }); if (String(r[6]) === '대기') mark.push(i + 2); });
  if (mark.length) { const now = new Date(); mark.forEach(rw => sh.getRange(rw, 7, 1, 2).setValues([['받음', now]])); }
  return { ok: true, list: out.slice(-200) };
}

/* ===== 💬 우리 반 게시판 ===== */
const BAD_ = ['씨발', '시발', 'ㅅㅂ', 'ㅆㅂ', '병신', 'ㅂㅅ', '븅신', '개새', '새끼', 'ㅅㄲ', '지랄', 'ㅈㄹ', '닥쳐', '꺼져', '미친', 'ㅁㅊ', '존나', '졸라', 'ㅈㄴ', 'fuck', 'shit', '바보', '멍청', '등신', '찐따', '죽어', '엿먹'];
function badOk_(t) { const s = String(t).replace(/\s/g, '').toLowerCase(); return !BAD_.some(w => s.indexOf(w) >= 0); }
function bSheet_() { return tab_('게시판', ['번호', '시각', '이름', '글', '좋아요', '숨김']); }
function bOpen_() { return gcfg_('board', true) !== false; }
function getPosts() {
  const sh = bSheet_(), n = sh.getLastRow(), open = bOpen_(); if (n < 2) return { open: open, posts: [] };
  const st = Math.max(2, n - 79), v = sh.getRange(st, 1, n - st + 1, 6).getValues();
  return { open: open, posts: v.filter(r => r[0] && !r[5]).map(r => { let L = []; try { L = JSON.parse(r[4] || '[]'); } catch (e) {} return { id: Number(r[0]), at: fmt_(r[1]), name: String(r[2]).replace(/^'/, ''), text: String(r[3]).replace(/^'/, ''), likes: L }; }).reverse() };
}
function postBoard(name, pw, text) {
  name = clean_(name, 20); text = String(text || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 80);
  if (!/^\d+번 /.test(name) || !text) return { ok: false, why: 'empty' };
  if (!isTeacher_(name) && !pwOk_(name, pw)) return { ok: false, why: 'pw' };
  if (!bOpen_() && !isTeacher_(name)) return { ok: false, why: 'closed' };
  if (!badOk_(text)) return { ok: false, why: 'bad' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache(), ck = 'bp_' + (CLS || 'main') + '_' + name;
    if (cache.get(ck) && !isTeacher_(name)) return { ok: false, why: 'fast' };
    const sh = bSheet_(), n = sh.getLastRow(), id = n > 1 ? (Number(sh.getRange(n, 1).getValue()) || n) + 1 : 1;
    sh.appendRow([id, new Date(), safe_(name, 20), safe_(text, 80), '[]', '']); cache.put(ck, '1', 20);
    return Object.assign({ ok: true }, getPosts());
  } finally { lock.releaseLock(); }
}
function likePost(id, name) {
  name = clean_(name, 20); const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = bSheet_(), n = sh.getLastRow(); if (n < 2) return getPosts();
    const v = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < v.length; i++) if (Number(v[i][0]) === Number(id)) { const c = sh.getRange(i + 2, 5); let L = []; try { L = JSON.parse(c.getValue() || '[]'); } catch (e) {} const k = L.indexOf(name); if (k >= 0) L.splice(k, 1); else L.push(name); c.setValue(JSON.stringify(L)); break; }
    return getPosts();
  } finally { lock.releaseLock(); }
}
function adminPostDel(t, id) {
  if (!pinOk_(t)) return { ok: false };
  const sh = bSheet_(), n = sh.getLastRow();
  if (n > 1) { const v = sh.getRange(2, 1, n - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (Number(v[i][0]) === Number(id)) { sh.getRange(i + 2, 6).setValue('숨김'); break; } }
  return Object.assign({ ok: true }, getPosts());
}
function adminBoardOpen(t, open) {
  if (!pinOk_(t)) return { ok: false };
  const c = Object.assign({}, getConfig().cfg || {}); c.board = !!open; adminSet(t, c);
  return Object.assign({ ok: true }, getPosts());
}

/* ===== 🔁 바르미 교환 (선생님이 켜야 해요. 처음에는 꺼져 있어요) =====
 * 1) 보내는 친구가 바르미 하나를 내놓아요 (서버가 그 친구 기록에 정말 그 바르미가 있는지 확인)
 * 2) 받는 친구가 자기 바르미 하나를 골라 바꾸면 끝, 거절하면 돌아가요. 보내는 친구는 받기 전까지 취소할 수 있어요
 * 3) 게임은 교환 번호를 기록에 남겨서(tIn·tOut·tBack) 두 번 받거나 잃어버리지 않아요 */
const TRHEAD = ['번호', '보낸 때', '보낸 친구', '받는 친구', '보낸 바르미', '받은 바르미', '상태', '끝난 때'];
function trSheet_() { return tab_('교환', TRHEAD); }
function trRows_() { const sh = trSheet_(), n = sh.getLastRow(); if (n < 2) return []; return sh.getRange(2, 1, n - 1, TRHEAD.length).getValues().map((r, i) => { let a = null, b = null; try { a = JSON.parse(String(r[4]).replace(/^'/, '') || 'null'); } catch (e) {} try { b = JSON.parse(String(r[5]).replace(/^'/, '') || 'null'); } catch (e) {} return { row: i + 2, id: Number(r[0]), at: r[1], from: String(r[2]).replace(/^'/, ''), to: String(r[3]).replace(/^'/, ''), a: a, b: b, st: String(r[6]), done: r[7] }; }); }
function trOn_() { return !!gcfg_('trade', false); }
function trLimit_() { const n = Number(gcfg_('tradeN', 1)); return n > 0 ? n : 1; }
function monIn_(s, uid) { if (!s || !uid) return null; const L = (s.team || []).concat(s.box || []); for (let i = 0; i < L.length; i++) if (L[i] && L[i].uid === uid) return L[i]; return null; }
function monClean_(m) { return { uid: String(m.uid).slice(0, 40), sp: String(m.sp).slice(0, 8), lv: Math.max(1, Math.min(999, Number(m.lv) || 1)), xp: Math.max(0, Number(m.xp) || 0), stage: Math.max(1, Math.min(3, Number(m.stage) || 1)), shiny: !!m.shiny, got: Number(m.got) || 0, nick: clean_(m.nick || '', 8) }; }
function trView_(r) { return { id: r.id, at: fmt_(r.at), from: r.from, to: r.to, a: r.a, b: r.b, st: r.st }; }
function tradeBox(name, pw) {
  name = clean_(name, 20); if (!name || isTeacher_(name) || !pwOk_(name, pw)) return { ok: false };
  const L = trRows_().filter(r => r.from === name || r.to === name);
  const t = today_(), sent = L.filter(r => r.from === name && ds_(r.at) === t && r.st !== '취소').length;
  const names = {}; getRoster().forEach(n => names[n] = 1); students_().forEach(s => names[s.name] = 1); delete names[name];
  return { ok: true, on: trOn_(), limit: trLimit_(), left: Math.max(0, trLimit_() - sent), list: L.slice(-100).map(trView_), friends: Object.keys(names).filter(n => !isTeacher_(n)).sort((a, b) => (parseInt(a) || 0) - (parseInt(b) || 0)) };
}
function tradeOffer(name, pw, to, uid, p) {
  name = clean_(name, 20); to = clean_(to, 20);
  if (!name || isTeacher_(name) || !pwOk_(name, pw)) return { ok: false, why: 'pw' };
  if (!trOn_()) return { ok: false, why: 'off' };
  if (!to || to === name || isTeacher_(to)) return { ok: false, why: 'who' };
  const names = {}; getRoster().forEach(n => names[n] = 1); students_().forEach(s => names[s.name] = 1); if (!names[to]) return { ok: false, why: 'who' };
  let sv = null; if (p && p.name === name) { const r = saveProgress(p); if (!r || !r.ok) return { ok: false, why: 'save' }; sv = r; }
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const s = stateOf_(name), m = monIn_(s, uid); if (!m) return { ok: false, why: 'nomon' };
    if ((s.team || []).concat(s.box || []).length <= 1) return { ok: false, why: 'last' };
    const L = trRows_(), t = today_();
    if (L.some(r => r.st === '대기' && r.a && r.a.uid === uid)) return { ok: false, why: 'dup' };
    if (L.filter(r => r.from === name && ds_(r.at) === t && r.st !== '취소').length >= trLimit_()) return { ok: false, why: 'limit' };
    const id = L.reduce((mx, r) => Math.max(mx, r.id || 0), 0) + 1;
    trSheet_().appendRow([id, new Date(), safe_(name, 20), safe_(to, 20), "'" + JSON.stringify(monClean_(m)), '', '대기', '']);
    return { ok: true, id: id, box: tradeBox(name, pw), sv: sv };
  } finally { lock.releaseLock(); }
}
function tradeAnswer(name, pw, id, yes, uid, p) {
  name = clean_(name, 20); if (!name || isTeacher_(name) || !pwOk_(name, pw)) return { ok: false, why: 'pw' };
  if (yes && !trOn_()) return { ok: false, why: 'off' };
  let sv = null; if (yes && p && p.name === name) { const r = saveProgress(p); if (!r || !r.ok) return { ok: false, why: 'save' }; sv = r; }
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const r = trRows_().find(x => x.id === Number(id)); if (!r || r.to !== name || r.st !== '대기') return { ok: false, why: 'gone' };
    if (!yes) { trSheet_().getRange(r.row, 7, 1, 2).setValues([['거절', new Date()]]); return { ok: true, box: tradeBox(name, pw) }; }
    const s = stateOf_(name), m = monIn_(s, uid); if (!m) return { ok: false, why: 'nomon' };
    trSheet_().getRange(r.row, 6, 1, 3).setValues([["'" + JSON.stringify(monClean_(m)), '완료', new Date()]]);
    return { ok: true, box: tradeBox(name, pw), sv: sv };
  } finally { lock.releaseLock(); }
}
function tradeCancel(name, pw, id) {
  name = clean_(name, 20); if (!pwOk_(name, pw)) return { ok: false, why: 'pw' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { const r = trRows_().find(x => x.id === Number(id)); if (!r || r.from !== name || r.st !== '대기') return { ok: false, why: 'gone' }; trSheet_().getRange(r.row, 7, 1, 2).setValues([['취소', new Date()]]); return { ok: true, box: tradeBox(name, pw) }; }
  finally { lock.releaseLock(); }
}
function adminTrades(t) { if (!pinOk_(t)) return { ok: false }; return { ok: true, list: trRows_().slice(-100).reverse().map(trView_) }; }
function adminTradeCancel(t, id) {
  if (!pinOk_(t)) return { ok: false };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { const r = trRows_().find(x => x.id === Number(id)); if (r && r.st === '대기') trSheet_().getRange(r.row, 7, 1, 2).setValues([['취소', new Date()]]); } finally { lock.releaseLock(); }
  return adminTrades(t);
}

/* ===== 시트 메뉴 ===== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🌿 바른글 원정대').addItem('학생별 자동 로그인 주소 만들기', 'makeLinks').addItem('반 목록 · 반별 비밀번호 보기', 'showPins').addToUi();
}
function showPins() {
  const L = classes_(), lines = L.map((name, i) => { CLS = i === 0 ? '' : name; return name + ' : 0번 ' + (cfgName_() || '(이름 없음)') + ' · 비밀번호 ' + cfgPin_() + (i === 0 ? '  (모든 반을 볼 수 있어요)' : ''); });
  CLS = '';
  SpreadsheetApp.getUi().alert('반별 선생님 비밀번호\n\n' + lines.join('\n') + '\n\n다른 반 선생님께는 그 반 비밀번호만 알려 주세요. 첫 줄 반 비밀번호는 다른 반과 다르게 바꿔 두세요.');
}
function makeLinks() {
  const ui = SpreadsheetApp.getUi();
  let url = ''; try { url = PropertiesService.getScriptProperties().getProperty('appUrl') || ''; } catch (e) {}
  if (!url) { ui.alert('게임 앱에 한 번 들어간 뒤에 다시 눌러 주세요. (앱 주소를 알아야 만들 수 있어요)'); return; }
  const L = classes_(), made = [], empty = [];
  L.forEach((name, i) => {
    CLS = i === 0 ? '' : name;
    let sh = ss_().getSheetByName(nm_('학생 명단'));
    if (!sh) { tab_('학생 명단', ['번호', '이름', '자동 로그인 주소', 'QR']); empty.push(name); return; }
    if (sh.getLastRow() < 2) { empty.push(name); return; }
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    const out = v.map((r, k) => { const n = String(r[0]).replace(/\D/g, ''), nm = String(r[1]).replace(/\s+/g, ''); if (!n || !nm) return ['', '']; const link = url + '?c=' + encodeURIComponent(name) + '&u=' + encodeURIComponent(Number(n) + '번 ' + nm); return [link, '=IMAGE("https://quickchart.io/qr?size=200&margin=1&text=" & ENCODEURL(C' + (k + 2) + '))']; });
    sh.getRange(2, 3, out.length, 2).setValues(out); sh.setColumnWidth(3, 420); sh.setColumnWidth(4, 130); made.push(name);
  });
  CLS = '';
  ui.alert((made.length ? made.join(', ') + ' 학생별 주소와 QR을 만들었어요.\n' : '') + (empty.length ? empty.join(', ') + '은(는) 명단이 비어 있어요. 「학생 명단」 탭(다른 반은 「학생 명단 [반 이름]」)의 A열에 번호, B열에 이름을 쓰고 다시 눌러 주세요.' : ''));
}

/*MERGE-BEGIN*/
/* 기록 합치기 — 서버(Code.gs)와 게임이 똑같은 규칙을 써요.
 * - 도감·업적·배지·라이벌·퀘스트처럼 늘기만 하는 것은 합쳐요 (절대 줄지 않아요)
 * - 바르미는 저마다 번호(uid)가 있어서, 한쪽 기기에만 있는 바르미도 사라지지 않아요
 *   (교환으로 보낸 바르미는 gone에 남아서 되살아나지 않아요)
 * - 동전·구슬·회복약·사탕은 「모은 양」과 「쓴 양」을 따로 세어 합쳐요 (예전 기기가 보내도 되돌아가지 않아요)
 * - 나머지(지도 위치, 설정 등)는 더 나중에 저장된 쪽 */
var BG_MERGE = (function () {
  var LGK = ['coin', 'items.orb', 'items.potion', 'items.candy'];
  function isO(x) { return !!x && typeof x === 'object' && !Array.isArray(x); }
  function num(x) { return typeof x === 'number' && isFinite(x); }
  function cp(x) { return x == null ? x : JSON.parse(JSON.stringify(x)); }
  function maxDeep(x, y) {
    if (num(x) && num(y)) return Math.max(x, y);
    if (isO(x) && isO(y)) { var o = {}, k; for (k in x) o[k] = cp(x[k]); for (k in y) o[k] = (k in x) ? maxDeep(x[k], y[k]) : cp(y[k]); return o; }
    if (x === true || y === true) return true;
    return y === undefined || y === null ? cp(x) : cp(y);
  }
  function getP(s, k) { var p = k.split('.'), v = s; for (var i = 0; i < p.length; i++) { if (!isO(v)) return undefined; v = v[p[i]]; } return v; }
  function setP(s, k, v) { var p = k.split('.'), o = s; for (var i = 0; i < p.length - 1; i++) { if (!isO(o[p[i]])) o[p[i]] = {}; o = o[p[i]]; } o[p[p.length - 1]] = v; }
  /* 장부: 지난번보다 늘었으면 「모은 양」, 줄었으면 「쓴 양」에 더해요 */
  function tick(s) {
    if (!isO(s)) return s; if (!isO(s.lg)) s.lg = {};
    LGK.forEach(function (k) { var v = getP(s, k); if (!num(v)) return; var L = s.lg[k]; if (!isO(L) || !num(L.e) || !num(L.s) || !num(L.p)) { s.lg[k] = { e: v, s: 0, p: v }; return; } var d = v - L.p; if (d > 0) L.e += d; else if (d < 0) L.s -= d; L.p = v; });
    return s;
  }
  function monKey(m) { return m && m.uid ? m.uid : null; }
  function monMax(a, b) { var m = cp(b); if (num(a.lv) && num(b.lv)) m.lv = Math.max(a.lv, b.lv); if (num(a.xp) && num(b.xp)) m.xp = Math.max(a.xp, b.xp); if (num(a.stage) && num(b.stage)) m.stage = Math.max(a.stage, b.stage); if (a.shiny || b.shiny) m.shiny = true; return m; }
  /* 팀·상자: 나중 기록의 순서를 따르고, 예전 기록에만 있는 바르미는 상자에 더해요 */
  function mons(N, O, gone) {
    var team = [], box = [], seen = {}, oldBy = {};
    (O.team || []).concat(O.box || []).forEach(function (m) { var k = monKey(m); if (k) oldBy[k] = m; });
    function put(list, m) { var k = monKey(m); if (!k) { list.push(cp(m)); return; } if (seen[k] || gone[k]) return; seen[k] = 1; list.push(oldBy[k] ? monMax(oldBy[k], m) : cp(m)); }
    (N.team || []).forEach(function (m) { put(team, m); });
    (N.box || []).forEach(function (m) { put(box, m); });
    (O.team || []).concat(O.box || []).forEach(function (m) { var k = monKey(m); if (k && !seen[k] && !gone[k]) { seen[k] = 1; box.push(cp(m)); } });
    if (!team.length && box.length) team.push(box.shift());
    while (team.length > 3) box.unshift(team.pop());
    return { team: team, box: box };
  }
  function notes(a, b) {
    var by = {}; (a || []).concat(b || []).forEach(function (n) { if (!n || n.q == null) return; var o = by[n.q]; if (!o || (n.st || 0) > (o.st || 0) || ((n.st || 0) === (o.st || 0) && (n.day || 0) > (o.day || 0))) by[n.q] = cp(n); });
    var L = Object.keys(by).map(function (k) { return by[k]; }); L.sort(function (x, y) { return (x.day || 0) - (y.day || 0); });
    return L.slice(-60);
  }
  var UNIONO = { dex: 1, ach: 1, quests: 1, subB: 1, gone: 1, gIn: 1, tIn: 1, tOut: 1, tBack: 1, log: 1, rival: 1, stamp: 1, days: 1, tests: 1, tm: 1 };
  var MAXN = { badges: 1, steps: 1, rs: 1 };
  function merge(a, b) {
    if (!isO(a) || a.reset) return cp(b); if (!isO(b) || b.reset) return cp(a);
    a = tick(cp(a)); b = tick(cp(b));
    var bN = (b.ts || 0) >= (a.ts || 0), N = bN ? b : a, O = bN ? a : b, m = {}, k;
    for (k in O) m[k] = cp(O[k]); for (k in N) m[k] = cp(N[k]);
    for (k in UNIONO) if (isO(a[k]) && isO(b[k])) m[k] = maxDeep(a[k], b[k]);
    for (k in MAXN) if (num(a[k]) && num(b[k])) m[k] = Math.max(a[k], b[k]);
    var gone = isO(m.gone) ? m.gone : {}; m.gone = gone;
    var mm = mons(N, O, gone); m.team = mm.team; m.box = mm.box;
    m.notes = notes(a.notes, b.notes);
    if (isO(a.vac) || isO(b.vac)) { var va = a.vac, vb = b.vac; if (!isO(va) || !isO(vb)) m.vac = cp(isO(va) ? va : vb); else if (va.s !== vb.s) m.vac = cp(va.s > vb.s ? va : vb); else { var nv = cp(isO(N.vac) ? N.vac : va); nv.st = Math.max(va.st || 0, vb.st || 0); nv.last = Math.max(va.last || 0, vb.last || 0); nv.cert = Math.max(va.cert || 0, vb.cert || 0); nv.d = Math.max(va.d || 0, vb.d || 0); nv.n = Math.max(va.d === nv.d ? va.n || 0 : 0, vb.d === nv.d ? vb.n || 0 : 0); m.vac = nv; } }
    if (isO(a.mast) && isO(b.mast)) { m.mast = cp(N.mast); }
    if (isO(a.maps) && isO(b.maps)) { m.maps = cp(O.maps); for (k in N.maps) m.maps[k] = cp(N.maps[k]); for (k in m.maps) if (O.maps[k] && N.maps[k] && O.maps[k].fog && N.maps[k].fog) { var fa = O.maps[k].fog, fb = N.maps[k].fog; if (fa.length === fb.length) m.maps[k].fog = fb.map(function (v, i) { return v || fa[i] ? 1 : 0; }); } }
    var la = a.lg || {}, lb = b.lg || {}; m.lg = {};
    LGK.forEach(function (key) {
      var A = la[key], B = lb[key]; if (!A && !B) return;
      var e = Math.max(A ? A.e : 0, B ? B.e : 0), s = Math.max(A ? A.s : 0, B ? B.s : 0), v = Math.max(0, e - s);
      m.lg[key] = { e: e, s: s, p: v }; setP(m, key, v);
    });
    m.ts = Math.max(a.ts || 0, b.ts || 0); m.rs = Math.max(a.rs || 0, b.rs || 0);
    delete m.map;
    return m;
  }
  /* 기록 요약 (진도표·순위표·점검용) */
  function stat(s) {
    s = isO(s) ? s : {}; var d = s.dex || {}, seen = 0, caught = 0;
    for (var k in d) { if (/^k\d+$/.test(k)) continue; if (d[k] && d[k].seen) seen++; if (d[k] && d[k].caught) caught++; }
    var all = (s.team || []).concat(s.box || []), evo = 0, lvMax = 0;
    all.forEach(function (m) { if ((m.stage || 1) >= 2) evo++; if ((m.lv || 0) > lvMax) lvMax = m.lv; });
    var L = isO(s.lg) && isO(s.lg.coin) ? s.lg.coin : null, lg = s.log || {};
    return { seen: seen, caught: caught, mons: all.length, evo: evo, lvMax: lvMax, badges: Object.keys(s.subB || {}).length, coin: num(s.coin) ? s.coin : 0,
      earned: L ? L.e : (num(s.coin) ? s.coin : 0), ok: lg.ok || 0, ng: lg.ng || 0, ach: Object.keys(s.ach || {}).length };
  }
  var WATCH = [['seen', '만난 몬'], ['caught', '데려온 몬'], ['mons', '가진 바르미'], ['evo', '진화한 바르미'], ['badges', '배지'], ['earned', '모은 동전'], ['ok', '맞힌 문제']];
  function drops(a, b) { var A = stat(a), B = stat(b), out = []; WATCH.forEach(function (w) { if (B[w[0]] < A[w[0]]) out.push({ k: w[0], what: w[1], had: A[w[0]], got: B[w[0]] }); }); return out; }
  function sortK(o) { if (Array.isArray(o)) return o.map(sortK); if (!isO(o)) return o; var r = {}; Object.keys(o).sort().forEach(function (k) { r[k] = sortK(o[k]); }); return r; }
  function differs(m, b) { if (!isO(m) || !isO(b)) return false; var x = cp(m), y = cp(b); [x, y].forEach(function (o) { delete o.ts; delete o.rs; delete o.lg; delete o.map; delete o.rev; }); return JSON.stringify(sortK(x)) !== JSON.stringify(sortK(y)); }
  /* 기록이 너무 크면 지나간 지도 안개부터 줄여요 (저장이 멈추지 않게) */
  function slim(s, max) { var j = JSON.stringify(s); if (j.length <= max) return j; s = cp(s); if (isO(s.maps)) for (var k in s.maps) if (k !== s.area) delete s.maps[k]; return JSON.stringify(s); }
  return { merge: merge, tick: tick, stat: stat, drops: drops, differs: differs, slim: slim };
})();
/*MERGE-END*/



/* ===== ⚔️ 친구 대전 (1.4) =====
 * 친구 팀과 겨루기: 「대전 허락」을 켠 학생의 팀(최대 3마리)을 진도표 '대전 팀(자동)' 칸에 적어 두고, 컴퓨터가 대신 싸워요.
 * 실시간 대전: 「대전방」 탭에 방을 만들고, 두 사람이 한 판씩 결과(맞혔는지·피해)를 적으면 서로 읽어 가요. */
function pvpTeam_(t) { return (Array.isArray(t) ? t : []).slice(0, 3).map(m => ({ sp: String(m && m.sp || '').slice(0, 8), st: Math.max(1, Math.min(3, Number(m && (m.st || m.stage)) || 1)), lv: Math.max(1, Math.min(100, Number(m && m.lv) || 1)), sh: m && (m.sh || m.shiny) ? 1 : 0, nk: clean_(m && (m.nk || m.nick) || '', 12) })).filter(m => /^[a-z]\d+$/.test(m.sp)); }
function pvpCol_(s, st) {
  try { if (!s || !s.pvpOk) return ''; const tot = st.ok + st.ng; const tm = pvpTeam_(((s.team || []).filter(m => m && m.sp)).map(m => ({ sp: m.sp, st: m.stage, lv: m.lv, sh: m.shiny, nk: m.nick })));
    if (!tm.length) return ''; return "'" + JSON.stringify({ h: String(s.hero || ''), hat: String(s.hat || ''), acc: tot ? Math.round(st.ok / tot * 100) : 60, team: tm }); } catch (e) { return ''; }
}
function pvpOn_() { return gcfg_('pvpOn', true) !== false; }
function pvpList(name, pw) {
  name = clean_(name, 20); if (!name || !(isTeacher_(name) ? true : pwOk_(name, pw))) return { ok: false, why: 'pw' };
  if (!pvpOn_()) return { ok: false, why: 'off' };
  const all = students_().filter(s => !isTeacher_(s.name)), nk = gcfg_('nickRank', false);
  return { ok: true, hidden: all.filter(s => !s.pvp && s.name !== name).length, list: all.filter(s => s.pvp && s.name !== name).map(s => ({ name: s.name, nick: nk ? s.nick : '', h: s.pvp.h, hat: s.pvp.hat, acc: s.pvp.acc, team: s.pvp.team })) };
}
const PVHEAD = ['번호', '만든 시각', '방장', '상대', '상태', '방장 팀', '상대 팀'];
/* 실시간 대전은 빠르게: 한 판 기록·살아 있음 표시는 시트 대신 캐시(6시간)에 적어요. 방 만들기·들어가기만 시트에 남겨요 */
function pvC_() { return CacheService.getScriptCache(); }
function pvK_(id, k) { return 'pv|' + (CLS || 'main') + '|' + id + '|' + k; }
function pvSh_() { return tab_('대전방', PVHEAD); }
function pvRows_(sh) { const n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, PVHEAD.length).getValues().map((r, i) => ({ row: i + 2, id: Number(r[0]) || 0, at: r[1], a: String(r[2] || ''), b: String(r[3] || ''), st: String(r[4] || ''), aT: pj_(r[5], {}), bT: pj_(r[6], {}) })); }
function pj_(v, d) { try { const s = String(v == null ? '' : v).replace(/^'/, ''); return s ? JSON.parse(s) : d; } catch (e) { return d; } }
function pvMetaPut_(x) { try { pvC_().put(pvK_(x.id, 'M'), JSON.stringify({ id: x.id, a: x.a, b: x.b, st: x.st, aT: x.aT, bT: x.bT }), 21600); } catch (e) {} }
function pvMeta_(id) { id = Number(id); try { const c = pvC_().get(pvK_(id, 'M')); if (c) return JSON.parse(c); } catch (e) {} const x = pvRows_(pvSh_()).find(r => r.id === id); if (x) pvMetaPut_(x); return x || null; }
function pvOut_(x, name) {
  const C = pvC_(), g = C.getAll(['aL', 'bL', 'aU', 'bU', 'S'].map(k => pvK_(x.id, k))), v = k => g[pvK_(x.id, k)], now = Date.now();
  const S = v('S'), aU = Number(v('aU')) || 0, bU = Number(v('bU')) || 0;
  return { ok: true, id: x.id, st: S || x.st, me: x.a === name ? 'a' : 'b', a: x.a, b: x.b, aT: x.aT, bT: x.bT, aL: pj_(v('aL'), []), bL: pj_(v('bL'), []), aAgo: aU ? now - aU : 99999, bAgo: bU ? now - bU : 99999 };
}
function pvBeat_(id, side) { try { pvC_().put(pvK_(id, side + 'U'), String(Date.now()), 21600); } catch (e) {} }
/* 대전 중에는 1~2초마다 확인하므로, 비밀번호 확인 결과를 5분 동안 기억해 시트를 덜 읽어요 */
function pvAuth_(name, pw) {
  name = clean_(name, 20); if (!name) return ''; if (isTeacher_(name)) return name;
  const k = 'pva|' + (CLS || 'main') + '|' + name, p = String(pw == null ? '' : pw).trim();
  try { const c = pvC_().get(k); if (c !== null && c === 'ok:' + p) return name; } catch (e) {}
  if (!pwOk_(name, pw)) return '';
  try { pvC_().put(k, 'ok:' + p, 300); } catch (e) {} return name;
}
function pvInfo_(o) { o = o || {}; return { h: clean_(o.h, 12), hat: clean_(o.hat, 12), team: pvpTeam_(o.team) }; }
function pvpHost(name, pw, info) {
  name = pvAuth_(name, pw); if (!name) return { ok: false, why: 'pw' }; if (!pvpOn_() || gcfg_('pvpRt', true) === false) return { ok: false, why: 'off' };
  const I = pvInfo_(info); if (!I.team.length) return { ok: false, why: 'team' };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = pvSh_(), L = pvRows_(sh), now = Date.now();
    /* 하루 지난 방과 내가 만든 대기 방 지우기 */
    L.filter(x => (x.at instanceof Date && now - x.at.getTime() > 6 * 3600e3) || (x.a === name && x.st === '대기')).map(x => x.row).sort((p, q) => q - p).forEach(r => sh.deleteRow(r));
    const id = Math.max(L.reduce((m, x) => Math.max(m, x.id), 0), Number(PropertiesService.getScriptProperties().getProperty('pvId_' + (CLS || 'main'))) || 0) + 1;
    PropertiesService.getScriptProperties().setProperty('pvId_' + (CLS || 'main'), String(id));
    sh.appendRow([id, new Date(), safe_(name, 20), '', '대기', "'" + JSON.stringify(I), '']);
    const x = { id: id, a: name, b: '', st: '대기', aT: I, bT: {} }; pvMetaPut_(x); pvBeat_(id, 'a');
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}
function pvpRooms(name, pw) {
  name = pvAuth_(name, pw); if (!name) return { ok: false, why: 'pw' }; if (!pvpOn_() || gcfg_('pvpRt', true) === false) return { ok: false, why: 'off' };
  const now = Date.now(), nk = gcfg_('nickRank', false), S = {}; if (nk) students_().forEach(s => S[s.name] = s.nick);
  const W = pvRows_(pvSh_()).filter(x => x.st === '대기' && x.a !== name); if (!W.length) return { ok: true, list: [] };
  const g = pvC_().getAll(W.map(x => pvK_(x.id, 'aU')).concat(W.map(x => pvK_(x.id, 'M'))));
  return { ok: true, list: W.filter(x => { const m = pj_(g[pvK_(x.id, 'M')], null); return now - (Number(g[pvK_(x.id, 'aU')]) || 0) < 20000 && (!m || m.st === '대기'); }).map(x => ({ id: x.id, name: x.a, nick: S[x.a] || '', h: x.aT.h, hat: x.aT.hat, team: x.aT.team })) };
}
function pvpJoin(name, pw, id, info) {
  name = pvAuth_(name, pw); if (!name) return { ok: false, why: 'pw' }; const I = pvInfo_(info); if (!I.team.length) return { ok: false, why: 'team' };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = pvSh_(), x = pvRows_(sh).find(r => r.id === Number(id)), m = x ? pvMeta_(x.id) : null;
    if (!x || x.st !== '대기' || (m && m.st !== '대기') || Date.now() - (Number(pvC_().get(pvK_(x.id, 'aU'))) || 0) > 20000) return { ok: false, why: 'gone' };
    if (x.a === name) return { ok: false, why: 'self' };
    sh.getRange(x.row, 4, 1, 4).setValues([[safe_(name, 20), '대전', "'" + JSON.stringify(x.aT), "'" + JSON.stringify(I)]]);
    x.b = name; x.st = '대전'; x.bT = I; pvMetaPut_(x); pvBeat_(x.id, 'b'); pvBeat_(x.id, 'a');
    return pvOut_(x, name);
  } finally { lock.releaseLock(); }
}
function pvpPoll(name, pw, id) {
  name = pvAuth_(name, pw); if (!name) return { ok: false, why: 'pw' };
  const x = pvMeta_(id); if (!x || (x.a !== name && x.b !== name)) return { ok: false, why: 'gone' };
  pvBeat_(x.id, x.a === name ? 'a' : 'b'); return pvOut_(x, name);
}
function pvpMove(name, pw, id, mv) {
  name = pvAuth_(name, pw); if (!name) return { ok: false, why: 'pw' };
  const x = pvMeta_(id); if (!x || (x.a !== name && x.b !== name)) return { ok: false, why: 'gone' };
  /* 내 칸에는 나만 적으니 잠글 필요가 없어요 → 여러 쌍이 동시에 해도 밀리지 않아요 */
  const me = x.a === name ? 'a' : 'b', C = pvC_(), key = pvK_(x.id, me + 'L'), L = pj_(C.get(key), []);
  const m = { r: Math.max(1, Math.min(999, Number(mv && mv.r) || 1)), ok: mv && mv.ok ? 1 : 0, d: Math.max(0, Math.min(60, Number(mv && mv.d) || 0)), i: Math.max(0, Math.min(2, Number(mv && mv.i) || 0)), hp: Math.max(0, Math.min(999, Number(mv && mv.hp) || 0)), k: String(mv && mv.k || 'b').slice(0, 1) };
  if (!L.some(o => o.r === m.r)) L.push(m); while (L.length > 40) L.shift();
  C.put(key, JSON.stringify(L), 21600); pvBeat_(x.id, me);
  return pvOut_(x, name);
}
function pvpLeave(name, pw, id, why) {
  name = pvAuth_(name, pw); if (!name) return { ok: false };
  const x = pvMeta_(id); if (!x || (x.a !== name && x.b !== name)) return { ok: true };
  const me = x.a === name ? 'a' : 'b', op = me === 'a' ? 'b' : 'a', C = pvC_();
  if (x.st === '대기') { x.st = '닫힘'; pvMetaPut_(x); try { const sh = pvSh_(), r = pvRows_(sh).find(o => o.id === x.id); if (r) sh.deleteRow(r.row); } catch (e) {} return { ok: true }; }
  const cur = C.get(pvK_(x.id, 'S')) || '';
  if (!cur) C.put(pvK_(x.id, 'S'), why === 'end' ? '끝' : why === 'gone' ? '나감:' + op : '나감:' + me, 21600);
  return { ok: true };
}

/* ===== ⛄ 입구의 겨울방학 탭 =====
 * 날마다 출석과 접속 시간(분)만 읽어서 보내요. 학생 기록은 읽기만 하고 바꾸지 않아요.
 * 학생: vacMine(자기 것만), vacSum(3등까지 뽑을 때 쓰는 합계) · 선생님: adminVac(비밀번호가 맞을 때만 모두) */
function vacRange_(a, b) { return /^\d{4}-\d{2}-\d{2}$/.test(String(a)) && /^\d{4}-\d{2}-\d{2}$/.test(String(b)) && a <= b && (new Date(b) - new Date(a)) / 864e5 <= 120; }
/* 출석은 days{20270107:1}, 접속 시간은 tm{20270107:초} */
function vacDays_(s, from, to) { const o = {}, T = s.tm || {}; Object.keys(Object.assign({}, s.days || {}, T)).forEach(k => { if (!/^\d{8}$/.test(k)) return; const d = k.slice(0, 4) + '-' + k.slice(4, 6) + '-' + k.slice(6); if (d >= from && d <= to) o[d] = Math.round((Number(T[k]) || 0) / 60); }); return o; }
function vacAll_(from, to) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nm_('저장(건드리지 마세요)')), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(sh.getLastColumn(), 2 + ST_N)).getValues().forEach(r => {
    const n = String(r[0] || '').replace(/^'/, ''); if (!/^\d+번 /.test(n) || /^0번 /.test(n) || /^\d+번 손님/.test(n)) return;
    let s; try { s = JSON.parse(r.slice(2).map(x => String(x == null ? '' : x).replace(/^'/, '')).join('')); } catch (e) { return; }
    if (s && !s.reset) out[n] = vacDays_(s, from, to);
  });
  return out;
}
function vacMine(name, from, to) {
  if (!vacRange_(from, to)) return { ok: false, why: 'range' };
  name = clean_(name, 20).slice(0, 20); if (/^0번 /.test(name)) return { ok: true, days: {} };
  let s = null; try { s = stateOf_(name); if (s && s.broken) s = null; } catch (e) { s = null; }
  return { ok: true, days: s && !s.reset ? vacDays_(s, from, to) : {} };
}
/* 순위용 합계: 날마다 몇 분인지는 빼고, 출석한 날과 모두 더한 시간만 (10분 동안 기억) */
function vacSum(from, to) {
  if (!vacRange_(from, to)) return { ok: false, why: 'range' };
  const ck = 'vacsum_' + (CLS || 'main') + '_' + from + '_' + to; let C = null;
  try { C = CacheService.getScriptCache(); const c = C.get(ck); if (c) return JSON.parse(c); } catch (e) {}
  const A = vacAll_(from, to), out = { ok: true, list: Object.keys(A).map(n => ({ name: n, d: Object.keys(A[n]), m: Object.keys(A[n]).reduce((t, k) => t + A[n][k], 0) })).filter(x => x.d.length) };
  try { C.put(ck, JSON.stringify(out), 600); } catch (e) {}
  return out;
}
function adminVac(t, from, to) {
  if (!pinOk_(t)) return { ok: false };
  if (!vacRange_(from, to)) return { ok: false, why: 'range' };
  return { ok: true, days: vacAll_(from, to), roster: getRoster() };
}
