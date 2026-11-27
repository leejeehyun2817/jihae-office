/**
 * 지해 비서실 v3 · 실시간 동기화 백엔드 (Google Apps Script)
 * ---------------------------------------------------------------
 * 폰과 PC가 같은 상황실 보고·메모를 보도록 시트를 읽고 쓰는 웹앱입니다.
 *
 * 시트: 지해_비서실_실시간_DB
 *   https://docs.google.com/spreadsheets/d/1X5lVypwJo1GfKf6ispOS85K777dQh-qY6ISPM_6RoV0/edit
 *
 * 쓰는 법 (5분)
 *   1) script.google.com → 새 프로젝트 → 이 파일 내용을 Code.gs 에 모두 붙여넣고 저장
 *   2) 배포 → 새 배포 → 유형 '웹앱'
 *      · 실행 계정: 나
 *      · 액세스 권한: 모든 사용자
 *      → 배포 → 권한 승인
 *   3) 나온 웹앱 URL(.../exec)을 지해 비서실 앱의 [설정 → 구글 시트 실시간 동기화]에 붙여넣고 [연결 테스트]
 *
 * 통신 규약
 *   GET  ?type=all|reports|memos&callback=cb   → JSON (또는 JSONP)
 *   POST Content-Type: text/plain  body = {"ops":[{"op":"upsert","type":"reports","items":[...]}]}
 *        op: upsert | delete | clear
 *   모든 응답은 { ok, serverTime, ... } 형태이며, 브라우저 fetch 가 CORS 없이 읽도록
 *   text/plain POST(프리플라이트 없음) + JSONP 콜백을 함께 지원합니다.
 */

var SHEET_ID = '1X5lVypwJo1GfKf6ispOS85K777dQh-qY6ISPM_6RoV0';
var TABS = { reports: 'reports', memos: 'memos' };
var HEADERS = ['id', 'createdAt', 'updatedAt', 'agent', 'engine', 'title', 'summary', 'body', 'status', 'source'];
var MAX_ITEMS_PER_CALL = 80;

/* ───────── 웹앱 진입점 ───────── */

function doGet(e) {
  var p = (e && e.parameter) || {};
  var out = { ok: true, app: 'jihae-office', version: 3, serverTime: nowIso(), sheetId: SHEET_ID };
  try {
    var type = p.type || 'all';
    if (type === 'reports' || type === 'all') out.reports = readTab('reports');
    if (type === 'memos' || type === 'all') out.memos = readTab('memos');
    if (!out.reports && !out.memos) out.hint = 'type=all|reports|memos';
  } catch (err) {
    out = { ok: false, error: errText(err), serverTime: nowIso() };
  }
  return reply(out, p);
}

function doPost(e) {
  var out = { ok: true, serverTime: nowIso() };
  try {
    var raw = (e && e.postData && e.postData.contents) || '{}';
    // 폼 전송으로 들어온 경우(payload=...)도 받아 줍니다.
    if (raw.indexOf('payload=') === 0) raw = decodeURIComponent(raw.slice(8));
    var req = JSON.parse(raw);
    var ops = req.ops || (req.op ? [req] : []);

    var lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      out.applied = { upsert: 0, delete: 0, clear: 0, skipped: 0 };
      for (var i = 0; i < ops.length; i++) {
        applyOp(ops[i], out.applied);
      }
      out.counts = { reports: readTab('reports').length, memos: readTab('memos').length };
      if (req.echo) {
        out.reports = readTab('reports');
        out.memos = readTab('memos');
      }
    } finally {
      try { lock.releaseLock(); } catch (ignore) {}
    }
  } catch (err) {
    out = { ok: false, error: errText(err), serverTime: nowIso() };
  }
  return reply(out, (e && e.parameter) || {});
}

/* ───────── op 처리 ───────── */

function applyOp(op, counter) {
  if (!op || !op.op) return;
  var type = op.type || op.tab || 'reports';
  if (op.op === 'clear') {
    var sh = getTab(type);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).clearContent();
    counter.clear++;
    return;
  }
  if (op.op === 'delete') {
    var ids = op.ids || (op.id ? [op.id] : []);
    for (var d = 0; d < ids.length; d++) {
      if (deleteRow(type, String(ids[d]))) counter.delete++;
      else counter.skipped++;
    }
    return;
  }
  if (op.op === 'upsert') {
    var items = (op.items || []).slice(0, MAX_ITEMS_PER_CALL);
    upsertRows(type, items, counter);
  }
}

function upsertRows(type, items, counter) {
  if (!items.length) return;
  var sh = getTab(type);
  var last = sh.getLastRow();
  var index = {}; // id -> row number
  if (last > 1) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var r = 0; r < ids.length; r++) {
      var key = String(ids[r][0] || '');
      if (key) index[key] = r + 2;
    }
  }
  var appended = [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i] || {};
    var id = String(it.id || '');
    if (!id) { counter.skipped++; continue; }
    var row = toRow(it);
    var at = index[id];
    if (at) {
      // 같은 id 는 더 새로운 updatedAt 이 이깁니다.
      var cur = sh.getRange(at, 1, 1, HEADERS.length).getValues()[0];
      var curUpdated = String(cur[2] || '');
      if (curUpdated && String(row[2] || '') && String(row[2]) < curUpdated) { counter.skipped++; continue; }
      sh.getRange(at, 1, 1, HEADERS.length).setValues([row]);
      counter.upsert++;
    } else {
      appended.push(row);
      counter.upsert++;
    }
  }
  if (appended.length) {
    sh.getRange(sh.getLastRow() + 1, 1, appended.length, HEADERS.length).setValues(appended);
  }
}

function deleteRow(type, id) {
  var sh = getTab(type);
  var last = sh.getLastRow();
  if (last < 2) return false;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var r = ids.length - 1; r >= 0; r--) {
    if (String(ids[r][0]) === id) { sh.deleteRow(r + 2); return true; }
  }
  return false;
}

function toRow(it) {
  return [
    String(it.id || ''),
    String(it.createdAt || ''),
    String(it.updatedAt || nowIso()),
    String(it.agent || ''),
    String(it.engine || ''),
    String(it.title || ''),
    String(it.summary || ''),
    String(it.body || ''),
    String(it.status || ''),
    String(it.source || '')
  ];
}

/* ───────── 시트 읽기 ───────── */

function readTab(type) {
  var sh = getTab(type);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var v = values[i];
    if (!String(v[0] || '').trim()) continue;
    var o = {};
    for (var c = 0; c < HEADERS.length; c++) o[HEADERS[c]] = v[c] == null ? '' : String(v[c]);
    o.type = type;
    out.push(o);
  }
  return out;
}

function getTab(type) {
  var name = TABS[type];
  if (!name) throw new Error('알 수 없는 type: ' + type);
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ───────── 응답 ───────── */

function reply(obj, param, noJsonp) {
  var body = JSON.stringify(obj);
  if (!noJsonp && param && param.callback) {
    var cb = String(param.callback).replace(/[^A-Za-z0-9_.$]/g, '').slice(0, 60) || 'cb';
    return ContentService.createTextOutput(cb + '(' + body + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function nowIso() { return new Date().toISOString(); }
function errText(err) { return String((err && err.message) || err); }

/* ───────── 설치 확인용 (편집기에서 한 번 실행) ───────── */

function testSetup() {
  var counts = { reports: readTab('reports').length, memos: readTab('memos').length };
  Logger.log('지해 비서실 DB 연결 OK · reports %s건 · memos %s건', counts.reports, counts.memos);
  return counts;
}
