/**
 * 特別清掃アプリの共有用スクリプト（Google Apps Script）
 * 専用の新しいスプレッドシートの「拡張機能 → Apps Script」に貼り付けて使います。
 * 先に「初期設定」を1回実行すると、合言葉が作られて実行ログに出ます。
 */
const HEAD = {
  records: ['id', 'round', 'room', 'date', 'staff', 'at', 'deleted', 'ts', 'rev'],
  rounds: ['id', 'start', 'end', 'leader', 'hotel', 'memo', 'weeks', 'deleted', 'ts', 'rev']
};
const SHEET = { records: '記録', rounds: '期間' };

function 初期設定() {
  const p = PropertiesService.getScriptProperties();
  p.setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
  if (!p.getProperty('KEY')) p.setProperty('KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  sheet_('records'); sheet_('rounds');
  Logger.log('合言葉: ' + p.getProperty('KEY'));
}

function sheet_(t) {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  let s = ss.getSheetByName(SHEET[t]);
  if (!s) {
    s = ss.insertSheet(SHEET[t]);
    s.getRange(1, 1, s.getMaxRows(), HEAD[t].length).setNumberFormat('@');
    s.getRange(1, 1, 1, HEAD[t].length).setValues([HEAD[t]]);
    s.setFrozenRows(1);
  }
  return s;
}

function doGet() { return json_({ ok: true, app: '特別清掃' }); }

function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (x) { return json_({ error: 'format' }); }
  const p = PropertiesService.getScriptProperties();
  const key = p.getProperty('KEY');
  if (!key || q.key !== key) return json_({ error: 'key' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ error: 'busy' });
  try {
    let rev = Number(p.getProperty('REV') || 0);
    const since = Number(q.since) || 0;
    const input = { records: clean_('records', q.records), rounds: clean_('rounds', q.rounds) };
    const has = input.records.length + input.rounds.length > 0;
    if (!has && since === rev) return json_({ ok: true, rev: rev, records: [], rounds: [] });
    if (has) p.setProperty('REV', String(++rev));
    const out = { ok: true, rev: rev };
    ['records', 'rounds'].forEach(function (t) { out[t] = merge_(t, input[t], since, rev); });
    SpreadsheetApp.flush();
    return json_(out);
  } catch (x) {
    console.error(x);
    return json_({ error: 'server' });
  } finally { lock.releaseLock(); }
}

function merge_(t, items, since, rev) {
  const s = sheet_(t), H = HEAD[t], n = s.getLastRow() - 1;
  const rows = n > 0 ? s.getRange(2, 1, n, H.length).getDisplayValues() : [];
  const at = {}, add = [], iTs = H.indexOf('ts');
  rows.forEach(function (r, i) { at[r[0]] = i; });
  items.forEach(function (x) {
    x.rev = rev;
    const row = H.map(function (h) { return String(x[h]); }), i = at[x.id];
    if (i === undefined) { at[x.id] = rows.length; rows.push(row); add.push(row); }
    else if (x.ts > Number(rows[i][iTs])) { rows[i] = row; if (i < Math.max(n, 0)) write_(s, i + 2, [row]); else add[i - Math.max(n, 0)] = row; }
  });
  if (add.length) {
    const start = Math.max(n, 0) + 2, need = start + add.length - 1 - s.getMaxRows();
    if (need > 0) s.insertRowsAfter(s.getMaxRows(), need + 200);
    write_(s, start, add);
  }
  return rows.filter(function (r) { return Number(r[H.length - 1]) > since; }).map(function (r) {
    const o = {};
    H.forEach(function (h, i) { o[h] = r[i]; });
    o.ts = Number(o.ts); o.deleted = String(o.deleted).toLowerCase() === 'true'; delete o.rev;
    if (t === 'rounds') { try { o.weeks = JSON.parse(o.weeks); } catch (x) { o.weeks = []; } }
    return o;
  });
}

function write_(s, row, values) {
  s.getRange(row, 1, values.length, values[0].length).setNumberFormat('@').setValues(values);
}

// 形式の合わないデータは保存しない
function clean_(t, list) {
  if (!Array.isArray(list)) return [];
  const D = /^\d{4}-\d{2}-\d{2}$/, I = /^[\w-]{1,40}$/;
  const txt = function (v, n) { return String(v == null ? '' : v).replace(/^[=+@']+/, '').slice(0, n); };
  return list.slice(0, 300).filter(function (x) {
    if (!x || !I.test(x.id) || !(Number(x.ts) > 0)) return false;
    return t === 'records' ? I.test(x.round) && validRoom_(x.room) && D.test(x.date) : D.test(x.start) && D.test(x.end);
  }).map(function (x) {
    const b = { id: x.id, ts: Number(x.ts), deleted: x.deleted === true };
    if (t === 'records') return Object.assign(b, { round: x.round, room: String(x.room), date: x.date, staff: txt(x.staff, 20), at: txt(x.at, 30) });
    const w = Array.isArray(x.weeks) ? x.weeks : [];
    return Object.assign(b, { start: x.start, end: x.end, leader: txt(x.leader, 20), hotel: txt(x.hotel, 20), memo: txt(x.memo, 600), weeks: JSON.stringify([0, 1, 2, 3, 4].map(function (i) { return txt(w[i], 10); })) });
  });
}

function validRoom_(v) {
  const n = Number(v), f = Math.floor(n / 100), r = n % 100;
  return /^\d{3,4}$/.test(String(v)) && f >= 7 && f <= 17 && r >= 1 && r <= (f === 17 ? 11 : f === 8 ? 28 : 36);
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
