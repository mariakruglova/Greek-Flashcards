// Синхронизация прогресса флэшкарт между устройствами — версия 2 (ноябрь 2026).
//
// Каждое слово хранится отдельной строкой листа «Progress2»:
//   A — слово (для удобства чтения), B — JSON {"k": слово, "v": прогресс}.
// Версия 1 держала весь прогресс одной строкой в ячейке A1 листа «Progress»,
// а ячейка Google Таблицы вмещает максимум 50 000 символов — при большом словаре запись падала.
// При первом запуске данные из старой ячейки A1 переносятся автоматически (сама A1 не трогается).
//
// Как обновить: вставить этот код вместо старого → 💾 Сохранить →
// Развернуть → Управление развёртываниями → ✏️ → Версия: «Новая версия» → Развернуть.
// Адрес веб-приложения при этом не меняется.

var SHEET_V2 = 'Progress2';
var SHEET_V1 = 'Progress';
var CELL_V1 = 'A1';

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_V2);
  if (!sh) {
    sh = ss.insertSheet(SHEET_V2);
    sh.getRange('A:B').setNumberFormat('@');
    var old = ss.getSheetByName(SHEET_V1);
    if (old) {
      var d = {};
      try { d = JSON.parse(old.getRange(CELL_V1).getValue() || '{}'); } catch (e) { d = {}; }
      writeAll_(sh, d);
    }
  }
  return sh;
}

function readAll_(sh) {
  var out = {};
  var n = sh.getLastRow();
  if (n < 1) return out;
  var v = sh.getRange(1, 2, n, 1).getValues();
  for (var i = 0; i < v.length; i++) {
    if (!v[i][0]) continue;
    try { var r = JSON.parse(v[i][0]); if (r && r.k) out[r.k] = r.v || {}; } catch (e) {}
  }
  return out;
}

function writeAll_(sh, d) {
  var keys = Object.keys(d);
  sh.clearContents();
  if (!keys.length) return;
  var rows = keys.map(function (k) { return [k, JSON.stringify({ k: k, v: d[k] })]; });
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
}

// Слияние прогресса одного слова — та же логика, что в приложении:
//   уровни повторения (rBox/rDue/… для r,w,a,f,i) — с той стороны, где отвечали позже (rRev);
//   история ответов (hist) — с той стороны, где слово видели больше раз;
//   дата последнего верного ответа (lastDay) — с той стороны, где больше верных;
//   остальные числа — максимум; прочие поля — новое значение.
function mergeWord_(x, y) {
  x = x || {}; y = y || {};
  var m = {}, handled = {}, keys = {}, f;
  for (f in x) keys[f] = 1;
  for (f in y) keys[f] = 1;
  var SRS = ['Box', 'Due', 'Rev', 'Intro', 'Old'];
  ['r', 'w', 'a', 'f', 'i'].forEach(function (p) {
    SRS.forEach(function (s) { handled[p + s] = 1; });
    var fx = x[p + 'Box'] !== undefined, fy = y[p + 'Box'] !== undefined;
    if (!fx && !fy) return;
    var rx = x[p + 'Rev'] || 0, ry = y[p + 'Rev'] || 0;
    var src = !fy ? x : !fx ? y : (rx > ry || (rx === ry && (x[p + 'Box'] || 0) >= (y[p + 'Box'] || 0))) ? x : y;
    SRS.forEach(function (s) { if (src[p + s] !== undefined) m[p + s] = src[p + s]; });
  });
  ['', 'w', 'a', 'f', 'i'].forEach(function (q) {
    var seenF = q ? q + 'Seen' : 'seen', corF = q ? q + 'Correct' : 'correct';
    var hF = q ? q + 'Hist' : 'hist', dF = q ? q + 'LastDay' : 'lastDay';
    handled[hF] = 1; handled[dF] = 1;
    var h = ((x[seenF] || 0) >= (y[seenF] || 0) ? x[hF] : y[hF]) || x[hF] || y[hF];
    if (h) m[hF] = h;
    var d = ((x[corF] || 0) >= (y[corF] || 0) ? x[dF] : y[dF]) || x[dF] || y[dF];
    if (d) m[dF] = d;
  });
  for (f in keys) {
    if (handled[f]) continue;
    var vx = x[f], vy = y[f];
    if (typeof vx === 'number' || typeof vy === 'number') m[f] = Math.max(+vx || 0, +vy || 0);
    else m[f] = (vy !== undefined ? vy : vx);
  }
  return m;
}

function accept_(raw) {
  var newData = JSON.parse(raw || '{}');
  // старый формат лог-синка (поля greek/translation/ts) — это не прогресс, не трогаем таблицу
  if (newData.hasOwnProperty('greek') || newData.hasOwnProperty('translation') || newData.hasOwnProperty('ts')) {
    return { ok: false, ignored: 'log-format' };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sheet_();
    var cur = readAll_(sh);
    for (var k in newData) cur[k] = mergeWord_(cur[k], newData[k]);
    writeAll_(sh, cur);
    return { ok: true, count: Object.keys(cur).length };
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// GET без параметров — отдать весь прогресс; GET ?data=<json> — принять порцию и слить
// (приложение шлёт через GET: POST до Apps Script доходит не всегда).
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.data) return json_(accept_(e.parameter.data));
    return json_(readAll_(sheet_()));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    return json_(accept_((e && e.postData && e.postData.contents) || '{}'));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}
