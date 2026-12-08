/**
 * 바른글 원정대 — 서버 불러오기 (2026-12-08)
 * 진짜 서버 코드는 GitHub의 sslimgh/public 저장소 server/Code.gs에 있어요.
 * GitHub에 새 코드를 올리면 5분 안에 저절로 바뀌어요. 「새 버전 배포」는 필요 없어요.
 * 이 파일은 고치지 마세요. (GitHub에 닿지 않으면 마지막으로 받은 코드로 계속 돌아가요)
 */
var SRC_URL = 'https://raw.githubusercontent.com/sslimgh/public/main/server/Code.gs';
var SRC_MIN = 5;
function src_cache_get_(C) { var n = +C.get('src_n'); if (!n) return null; var k = []; for (var i = 0; i < n; i++) k.push('src_' + i); var g = C.getAll(k), s = ''; for (var j = 0; j < n; j++) { if (g['src_' + j] == null) return null; s += g['src_' + j]; } return s; }
function src_cache_put_(C, s) { var o = {}, n = Math.ceil(s.length / 20000); for (var i = 0; i < n; i++) o['src_' + i] = s.slice(i * 20000, (i + 1) * 20000); o.src_n = String(n); C.putAll(o, SRC_MIN * 60); }
function src_backup_put_(P, s) { var h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8)); if (P.getProperty('bk_h') === h) return; var old = +P.getProperty('bk_n') || 0, n = Math.ceil(s.length / 2500), o = {}; for (var i = 0; i < n; i++) o['bk_' + i] = s.slice(i * 2500, (i + 1) * 2500); o.bk_n = String(n); o.bk_h = h; o.bk_at = new Date().toISOString(); P.setProperties(o, false); for (var j = n; j < old; j++) P.deleteProperty('bk_' + j); }
function src_backup_get_(P) { var n = +P.getProperty('bk_n'); if (!n) return null; var s = ''; for (var i = 0; i < n; i++) s += P.getProperty('bk_' + i) || ''; return s; }
function src_load_() {
  var C = null, P = null, s = null;
  try { C = CacheService.getScriptCache(); s = src_cache_get_(C); } catch (e) {}
  if (s) return s;
  try { var r = UrlFetchApp.fetch(SRC_URL + '?t=' + Date.now(), { muteHttpExceptions: true }); if (r.getResponseCode() === 200) { var t = r.getContentText('UTF-8'); if (t.length > 1000 && t.indexOf('function doPost') >= 0) s = t; } } catch (e) {}
  try { P = PropertiesService.getScriptProperties(); if (s) src_backup_put_(P, s); else s = src_backup_get_(P); } catch (e) {}
  if (s && C) { try { src_cache_put_(C, s); } catch (e) {} }
  return s;
}
var SRC_ERR = '';
(function () { var s = src_load_(); if (!s) { SRC_ERR = '서버 코드를 불러오지 못했어요'; return; } try { (0, eval)(s); } catch (e) { SRC_ERR = String(e && e.message || e); } })();
if (typeof doPost !== 'function') { globalThis.doPost = function () { return ContentService.createTextOutput(JSON.stringify({ ok: false, why: 'server', err: SRC_ERR })).setMimeType(ContentService.MimeType.JSON); }; }
/* 바로 새 코드 받기: 편집기에서 이 함수를 실행하면 5분을 기다리지 않고 바로 바뀌어요 */
function 지금_새코드_받기() { var C = CacheService.getScriptCache(); C.remove('src_n'); var s = src_load_(); Logger.log(s ? '새 코드 ' + s.length + '자를 받았어요' : '받지 못했어요'); }
/* 권한 목록(지우지 마세요): GitHub 코드가 쓰는 구글 기능을 미리 알려 주는 줄이에요 */
function 권한_목록_() { return [SpreadsheetApp, LockService, CacheService, PropertiesService, Utilities, HtmlService, ContentService, UrlFetchApp]; }
