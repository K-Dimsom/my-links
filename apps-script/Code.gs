/**
 * 내 링크 - 구글 시트 저장소
 *
 * 시트 구성
 *  - "사용자" 탭: 개인 코드별 링크 목록 (앱이 자동으로 씀, 직접 고치지 마세요)
 *  - "공용" 탭 : 모든 사람 앱 맨 위에 뜨는 링크. 여기에 한 줄씩 적으면 됩니다.
 *               그룹 | 이름 | 주소 | 아이콘(이모지나 글자, 비워두면 자동) | 본인 링크
 *               "본인 링크" 칸에 '예'라고 적으면, 주소는 나눠 주지 않고 빈 칸으로 넣어 각자 본인 링크를 넣게 안내합니다.
 */

var SHEET_USERS = '사용자';
var SHEET_SHARED = '공용';
var MAX_DATA = 45000; // 셀 한 칸 한도(5만 자)보다 작게

function setup() {
  var ss = ss_();
  ensureSheets_(ss);
  Logger.log('시트 주소: ' + ss.getUrl());
  return ss.getUrl();
}

function ss_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SS_ID');
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.create('내 링크 저장소');
  props.setProperty('SS_ID', ss.getId());
  return ss;
}

function ensureSheets_(ss) {
  var users = ss.getSheetByName(SHEET_USERS);
  if (!users) {
    users = ss.insertSheet(SHEET_USERS);
    users.appendRow(['코드', '데이터', '마지막 저장', '링크 수']);
    users.setFrozenRows(1);
    users.getRange('A:A').setNumberFormat('@');
    users.setColumnWidth(2, 300);
  }
  var shared = ss.getSheetByName(SHEET_SHARED);
  if (!shared) {
    shared = ss.insertSheet(SHEET_SHARED, 0);
    shared.appendRow(['그룹', '이름', '주소', '아이콘', '본인 링크']);
    shared.appendRow(['공용', '네이버', 'https://www.naver.com', '']);
    shared.setFrozenRows(1);
    shared.getRange('1:1').setFontWeight('bold');
    shared.setColumnWidth(3, 320);
  }
  var def = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);
  return { users: users, shared: shared };
}

function doGet() {
  return json_({ ok: true, app: 'my-links' });
}

function doPost(e) {
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var ss = ss_();
    var sh = ensureSheets_(ss);
    switch (req.a) {
      case 'load': return json_(load_(sh, req.code));
      case 'save': return json_(save_(sh, req.code, req.data));
      case 'shared': return json_({ ok: true, shared: shared_(sh.shared) });
      case 'title': return json_(title_(req.url));
      default: return json_({ ok: false, error: 'unknown' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function normCode_(code) {
  var c = String(code || '').replace(/[^가-힣0-9]/g, '');
  return /^[가-힣]{4,8}([0-9]{4}|[0-9]{6})$/.test(c) ? c : ''; // 숫자 4자리(예전)·6자리(새 코드)
}

// 같은 이름(글자 부분)으로 5번 연속 틀리면 10분 동안 불러오기 막기
var FAIL_MAX = 5, LOCK_SEC = 600;
function wordOf_(c) { return c.replace(/[0-9]/g, ''); }
function isLocked_(c) { return !!CacheService.getScriptCache().get('lock:' + wordOf_(c)); }
function addFail_(c) {
  var cache = CacheService.getScriptCache(), w = wordOf_(c);
  var n = Number(cache.get('fail:' + w) || 0) + 1;
  if (n >= FAIL_MAX) { cache.put('lock:' + w, '1', LOCK_SEC); cache.remove('fail:' + w); }
  else cache.put('fail:' + w, String(n), LOCK_SEC);
}
function clearFail_(c) { CacheService.getScriptCache().remove('fail:' + wordOf_(c)); }

function findRow_(sheet, code) {
  var cell = sheet.getRange('A:A').createTextFinder(code).matchEntireCell(true).findNext();
  return cell ? cell.getRow() : 0;
}

function load_(sh, code) {
  var c = normCode_(code);
  var shared = shared_(sh.shared);
  if (!c) return { ok: false, error: 'badcode', shared: shared };
  if (isLocked_(c)) return { ok: false, error: 'locked', shared: shared };
  var row = findRow_(sh.users, c);
  if (!row) { addFail_(c); return { ok: false, error: 'notfound', shared: shared }; }
  clearFail_(c);
  var data = sh.users.getRange(row, 2).getValue();
  return { ok: true, data: data ? JSON.parse(data) : null, shared: shared };
}

function save_(sh, code, data) {
  var c = normCode_(code);
  if (!c) return { ok: false, error: 'badcode' };
  var text = JSON.stringify(data || {});
  if (text.length > MAX_DATA) return { ok: false, error: 'toolarge' };
  var count = (data && data.links && data.links.length) || 0;
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var row = findRow_(sh.users, c);
    var values = [[c, text, new Date(), count]];
    if (row) sh.users.getRange(row, 1, 1, 4).setValues(values);
    else sh.users.appendRow(values[0]);
  } finally {
    lock.releaseLock();
  }
  clearFail_(c); // 새 코드를 막 만든 사람이 저장 전에 불러와 틀린 횟수가 쌓이지 않게
  return { ok: true };
}

function shared_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var rows = sheet.getRange(2, 1, last - 1, 5).getDisplayValues();
  var out = [];
  rows.forEach(function (r) {
    var url = String(r[2] || '').trim();
    var name = String(r[1] || '').trim();
    var g = String(r[0] || '공용').trim() || '공용';
    // 본인 링크 칸: 주소는 나눠 주지 않고 빈 칸으로 (각자 본인 링크를 넣음)
    if (String(r[4] || '').trim()) { if (name) out.push({ g: g, t: name, u: '', i: String(r[3] || '').trim(), p: 1 }); return; }
    if (!url) return;
    if (!/^https?:\/\//i.test(url)) url = 'https://' + url;
    out.push({ g: g, t: name, u: url, i: String(r[3] || '').trim() });
  });
  return out;
}

function title_(url) {
  url = String(url || '');
  if (!/^https?:\/\//i.test(url)) return { ok: false };
  try {
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    var html = res.getContentText().slice(0, 200000);
    var m = html.match(/<meta[^>]+property=["']og:title["'][^>]+content=["']([^"']+)["']/i) ||
            html.match(/<title[^>]*>([^<]*)<\/title>/i);
    var t = m ? m[1].replace(/\s+/g, ' ').trim() : '';
    t = t.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
         .replace(/&quot;/g, '"').replace(/&#0?39;/g, "'");
    return { ok: !!t, title: t.slice(0, 60) };
  } catch (err) {
    return { ok: false };
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
