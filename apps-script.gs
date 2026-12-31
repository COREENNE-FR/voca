/**
 * COREENNE — Vocabulaire TOPIK : API de classement (Apps Script)
 * Onglet "점수" créé automatiquement : id | 닉네임 | 반코드 | 급수 | 습득단어 | 주간점수 | 주차 | 총점 | 최근학습 | 생성일
 *
 * GET  ?cls=XXXX&scope=week|all        → top 50 (JSON)
 * POST body JSON {id,nick,cls,grade,learned,pts}  → upsert + JSON {ok,rank}
 */
var SHEET = '점수';
var MAX_PTS_PER_DAY = Infinity; // pas de plafond journalier (mettre un nombre, ex. 1000, pour en activer un)
var CACHE_SEC = 60;          // cache du classement
var PROG_COL = 13, PROG_CHUNKS = 8, CHUNK = 45000; // progression (JSON découpé en cellules de 45 000 caractères)
function readProg_(sh, row) {
  var cells = sh.getRange(row, PROG_COL, 1, PROG_CHUNKS).getValues()[0];
  var txt = cells.map(function (c) { return c ? String(c) : ''; }).join('');
  try { return txt ? JSON.parse(txt) : {}; } catch (e) { return {}; }
}
function writeProg_(sh, row, prog) {
  var txt = JSON.stringify(prog), cells = [];
  for (var i = 0; i < PROG_CHUNKS; i++) cells.push(txt.substring(i * CHUNK, (i + 1) * CHUNK));
  sh.getRange(row, PROG_COL, 1, PROG_CHUNKS).setValues([cells]);
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['id','닉네임','반코드','급수','습득단어','주간점수','주차','총점','최근학습','생성일','오늘점수','오늘','진도1','진도2','진도3','진도4','진도5','진도6','진도7','진도8']);
    sh.setFrozenRows(1);
  }
  if (!sh.getRange(1, PROG_COL).getValue()) sh.getRange(1, PROG_COL, 1, PROG_CHUNKS).setValues([['진도1','진도2','진도3','진도4','진도5','진도6','진도7','진도8']]);
  return sh;
}
function weekKey_(d) {
  d = new Date(d.getTime());
  d.setHours(0,0,0,0);
  d.setDate(d.getDate() + 3 - ((d.getDay() + 6) % 7)); // jeudi ISO
  var y = d.getFullYear();
  var w = 1 + Math.round(((d - new Date(y,0,4)) / 864e5 - 3 + ((new Date(y,0,4).getDay() + 6) % 7)) / 7);
  return y + '-W' + (w < 10 ? '0' + w : w);
}
function dayKey_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function clean_(s, n) { return String(s || '').replace(/[\r\n\t<>]/g, '').trim().slice(0, n); }

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.prog && p.id) {
    var id0 = clean_(p.id, 40), sh0 = sheet_(), n0 = sh0.getLastRow();
    var ids0 = n0 > 1 ? sh0.getRange(2, 1, n0 - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    var i0 = ids0.indexOf(id0);
    if (i0 < 0) return out_({ ok: false, err: 'inconnu' });
    return out_({ ok: true, nick: sh0.getRange(i0 + 2, 2).getValue(), prog: readProg_(sh0, i0 + 2) });
  }
  var cls = clean_(p.cls, 20).toUpperCase();
  var scope = p.scope === 'all' ? 'all' : 'week';
  var key = 'rank:' + cls + ':' + scope;
  var cache = CacheService.getScriptCache();
  var hit = cache.get(key);
  if (hit) return out_(JSON.parse(hit));

  var sh = sheet_();
  var rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues() : [];
  var wk = weekKey_(new Date());
  var list = rows
    .filter(function (r) { return !cls || String(r[2]).toUpperCase() === cls; })
    .map(function (r) {
      return { nick: r[1], cls: r[2], grade: r[3], learned: r[4],
               pts: scope === 'week' ? (r[6] === wk ? r[5] : 0) : r[7],
               last: r[8] instanceof Date ? dayKey_(r[8]) : String(r[8]) };
    })
    .filter(function (x) { return x.pts > 0 || scope === 'all'; })
    .sort(function (a, b) { return b.pts - a.pts || b.learned - a.learned; })
    .slice(0, 50);
  var res = { ok: true, scope: scope, week: wk, cls: cls, at: new Date().toISOString(), top: list };
  cache.put(key, JSON.stringify(res), CACHE_SEC);
  return out_(res);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var b = JSON.parse(e.postData.contents || '{}');
    var id = clean_(b.id, 40), nick = clean_(b.nick, 20), cls = clean_(b.cls, 20).toUpperCase();
    var grade = Math.max(1, Math.min(6, parseInt(b.grade, 10) || 1));
    var learned = Math.max(0, parseInt(b.learned, 10) || 0);
    var pts = Math.max(0, parseInt(b.pts, 10) || 0);
    if (!id || !nick) return out_({ ok: false, err: 'id/nick' });

    var sh = sheet_();
    var now = new Date(), wk = weekKey_(now), dk = dayKey_(now);
    var n = sh.getLastRow();
    var ids = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    var i = ids.indexOf(id);
    var row;
    if (i < 0) {
      row = [id, nick, cls, grade, learned, 0, wk, 0, now, now, 0, dk];
      sh.appendRow(row);
      i = sh.getLastRow();
    } else {
      i = i + 2;
      row = sh.getRange(i, 1, 1, 12).getValues()[0];
    }
    var weekly = row[6] === wk ? Number(row[5]) : 0;
    var todayPts = row[11] === dk ? Number(row[10]) : 0;
    var allowed = Math.max(0, Math.min(pts, MAX_PTS_PER_DAY - todayPts));
    weekly += allowed;
    var total = Number(row[7]) + allowed;
    sh.getRange(i, 2, 1, 11).setValues([[nick, cls, grade, learned, weekly, wk, total, now, row[9] || now, todayPts + allowed, dk]]);
    if (b.delta && typeof b.delta === 'object') {
      var prog = readProg_(sh, i), k, v, cnt = 0;
      for (k in b.delta) { v = b.delta[k]; if (/^[1-6]-\d{1,5}$/.test(k) && v && v.length === 2) { prog[k] = [Math.max(0, Math.min(6, +v[0] || 0)), +v[1] || 0]; cnt++; } if (cnt > 20000) break; }
      writeProg_(sh, i, prog);
    }

    var cache = CacheService.getScriptCache();
    cache.removeAll(['rank:' + cls + ':week', 'rank:' + cls + ':all', 'rank::week', 'rank::all']);
    return out_({ ok: true, weekly: weekly, total: total, added: allowed });
  } catch (err) {
    return out_({ ok: false, err: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** Exécuter une fois à la main pour créer l'onglet et déclencher l'autorisation. */
function setup() { sheet_(); }
