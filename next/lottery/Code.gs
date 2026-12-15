/**
 * APIA トークショー抽選システム（Google Apps Script）
 * スプレッドシートに紐づけて使用します。ログイン不要で動作します。
 *
 * シート:
 *   events  : id, name, status(open/closed), prizes, counter, created
 *   tickets : event, number, token, time
 *   winners : event, number, prize, time, state(ok/void)
 *
 * 管理操作は ADMIN_PIN（スクリプトプロパティ）が必要です。
 */

const TZ = 'Asia/Tokyo';

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name, header) {
  var s = ss_().getSheetByName(name);
  if (!s) { s = ss_().insertSheet(name); s.appendRow(header); s.setFrozenRows(1); }
  return s;
}
function EV() { return sheet_('events', ['id', 'name', 'status', 'prizes', 'counter', 'created']); }
function TK() { return sheet_('tickets', ['event', 'number', 'token', 'time']); }
function WN() { return sheet_('winners', ['event', 'number', 'prize', 'time', 'state']); }

/** 最初に1回だけ実行（シート作成と権限承認） */
function setup() {
  EV(); TK(); WN();
  var pin = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  Logger.log(pin ? 'ADMIN_PIN は設定済みです。' : '【要設定】プロジェクトの設定 > スクリプト プロパティ に ADMIN_PIN を追加してください。');
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function pad_(n) { return ('000' + n).slice(-3); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var a = p.action || 'status';
    if (a === 'status') return json_(status_(p.e));
    if (a === 'join') return json_(join_(p.e, p.t));
    if (a === 'admin') return json_(admin_(p));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function findEvent_(id) {
  var s = EV(), v = s.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(id)) {
      return { row: i + 1, id: String(v[i][0]), name: String(v[i][1]), status: String(v[i][2]), prizes: Number(v[i][3]) || 0, counter: Number(v[i][4]) || 0 };
    }
  }
  return null;
}

function winners_(id) {
  var s = WN(), n = s.getLastRow();
  var out = [], all = [];
  if (n < 2) return { ok: out, all: all };
  var v = s.getRange(2, 1, n - 1, 5).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]) !== String(id)) continue;
    all.push(String(v[i][1]));
    if (String(v[i][4]) !== 'void') out.push({ number: String(v[i][1]), prize: Number(v[i][2]) });
  }
  out.sort(function (a, b) { return a.prize - b.prize; });
  return { ok: out, all: all };
}

function status_(id) {
  if (!id) return { ok: false, error: 'no event' };
  var cache = CacheService.getScriptCache(), key = 'st_' + id;
  var hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var ev = findEvent_(id);
  if (!ev) return { ok: false, error: 'event not found' };
  var w = winners_(id);
  var res = { ok: true, id: ev.id, name: ev.name, status: ev.status, prizes: ev.prizes, count: ev.counter, winners: w.ok };
  cache.put(key, JSON.stringify(res), 3);
  return res;
}
function bust_(id) { CacheService.getScriptCache().remove('st_' + id); }

function validToken_(t) { return typeof t === 'string' && /^[A-Za-z0-9]{8,64}$/.test(t); }

function findTicket_(id, token) {
  var s = TK(), n = s.getLastRow();
  if (n < 2) return null;
  var v = s.getRange(2, 1, n - 1, 3).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]) === String(id) && String(v[i][2]) === token) return String(v[i][1]);
  }
  return null;
}

/** 番号の発行（同じ端末には同じ番号を返す） */
function join_(id, token) {
  if (!id || !validToken_(token)) return { ok: false, error: 'bad request' };
  var ev = findEvent_(id);
  if (!ev) return { ok: false, error: 'event not found' };
  var ex = findTicket_(id, token);
  if (ex) return { ok: true, number: ex, name: ev.name, status: ev.status, again: true };
  if (ev.status !== 'open') return { ok: false, error: 'closed', name: ev.name };

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    ev = findEvent_(id);                       // 最新の状態を再取得
    ex = findTicket_(id, token);
    if (ex) return { ok: true, number: ex, name: ev.name, status: ev.status, again: true };
    if (ev.status !== 'open') return { ok: false, error: 'closed', name: ev.name };
    var n = ev.counter + 1;
    EV().getRange(ev.row, 5).setValue(n);
    TK().appendRow([id, pad_(n), token, now_()]);
    bust_(id);
    return { ok: true, number: pad_(n), name: ev.name, status: ev.status };
  } finally {
    lock.releaseLock();
  }
}

function pin_(p) {
  var pin = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!pin) throw new Error('ADMIN_PIN が未設定です');
  if (String(p.pin) !== String(pin)) throw new Error('PINが違います');
}

function admin_(p) {
  pin_(p);
  var op = p.op, id = p.e;

  if (op === 'ping') return { ok: true };

  if (op === 'list') {
    var v = EV().getDataRange().getValues(), list = [];
    for (var i = 1; i < v.length; i++) list.push({ id: String(v[i][0]), name: String(v[i][1]), status: String(v[i][2]), prizes: Number(v[i][3]) || 0, count: Number(v[i][4]) || 0 });
    return { ok: true, events: list };
  }

  if (op === 'create') {
    if (!/^[a-z0-9-]{1,30}$/.test(id || '')) return { ok: false, error: 'IDは半角英小文字・数字・ハイフン（30字以内）' };
    var lock0 = LockService.getScriptLock(); lock0.waitLock(10000);
    try {
      if (findEvent_(id)) return { ok: false, error: '同じIDが既にあります' };
      var pr = Math.max(1, Math.min(20, Number(p.prizes) || 5));
      EV().appendRow([id, String(p.name || id).slice(0, 80), 'open', pr, 0, now_()]);
    } finally { lock0.releaseLock(); }
    return { ok: true };
  }

  var ev = findEvent_(id);
  if (!ev) return { ok: false, error: 'event not found' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (op === 'open' || op === 'close') {
      EV().getRange(ev.row, 3).setValue(op === 'open' ? 'open' : 'closed');
    } else if (op === 'prizes') {
      EV().getRange(ev.row, 4).setValue(Math.max(1, Math.min(20, Number(p.prizes) || 1)));
    } else if (op === 'draw') {
      var w = winners_(id);
      if (w.ok.length >= ev.prizes) { return { ok: false, error: '景品の数だけ抽選済みです' }; }
      var s = TK(), n = s.getLastRow(), pool = [];
      if (n >= 2) {
        var v = s.getRange(2, 1, n - 1, 2).getValues();
        for (var i = 0; i < v.length; i++) {
          if (String(v[i][0]) === String(id) && w.all.indexOf(String(v[i][1])) < 0) pool.push(String(v[i][1]));
        }
      }
      if (!pool.length) return { ok: false, error: '抽選対象の番号がありません' };
      EV().getRange(ev.row, 3).setValue('closed');        // 抽選時に受付を締め切る
      var pick = pool[Math.floor(Math.random() * pool.length)];
      var prize = w.ok.length + 1;
      WN().appendRow([id, pick, prize, now_(), 'ok']);
      bust_(id);
      return { ok: true, number: pick, prize: prize };
    } else if (op === 'void') {                           // 直近の当選を無効（欠席など）
      var ws = WN(), m = ws.getLastRow(), done = false;
      if (m >= 2) {
        var vv = ws.getRange(2, 1, m - 1, 5).getValues();
        for (var j = vv.length - 1; j >= 0; j--) {
          if (String(vv[j][0]) === String(id) && String(vv[j][4]) === 'ok') {
            ws.getRange(j + 2, 5).setValue('void'); done = true; break;
          }
        }
      }
      if (!done) return { ok: false, error: '取り消せる当選がありません' };
      // 欠番になった賞番号を詰め直す
      var vv2 = ws.getRange(2, 1, ws.getLastRow() - 1, 5).getValues(), k = 0;
      for (var q = 0; q < vv2.length; q++) {
        if (String(vv2[q][0]) === String(id) && String(vv2[q][4]) === 'ok') { k++; ws.getRange(q + 2, 3).setValue(k); }
      }
    } else if (op === 'reset') {                           // 練習後のやり直し用
      var t = TK(), x = t.getLastRow();
      for (var a = x; a >= 2; a--) if (String(t.getRange(a, 1).getValue()) === String(id)) t.deleteRow(a);
      var wsh = WN(), y = wsh.getLastRow();
      for (var b = y; b >= 2; b--) if (String(wsh.getRange(b, 1).getValue()) === String(id)) wsh.deleteRow(b);
      EV().getRange(ev.row, 5).setValue(0);
      EV().getRange(ev.row, 3).setValue('open');
    } else {
      return { ok: false, error: 'unknown op' };
    }
  } finally {
    lock.releaseLock();
  }
  bust_(id);
  return { ok: true };
}
