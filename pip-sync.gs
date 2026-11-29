/**
 * RILO journal sync (Google Apps Script).
 * Paste this into Extensions > Apps Script of your "RILO Journal" Google Sheet.
 * RILO fills in your private key below when you use its "Copy script" button.
 * Anyone without this key is refused.
 */
const PIP_KEY = 'PASTE-YOUR-PIP-KEY-HERE';

function doGet() {
  return out_({ ok: true, app: 'pip-sync', version: 1 });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  if (!req || req.key !== PIP_KEY || PIP_KEY.indexOf('PASTE-') === 0) return out_({ ok: false, error: 'bad_key' });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_('Records', ['kind', 'id', 'updatedAt', 'deleted', 'json']);
    var data = sh.getDataRange().getValues();
    var idx = {};
    for (var i = 1; i < data.length; i++) idx[data[i][0] + '|' + data[i][1]] = i;
    var changed = false, tradesChanged = false;
    (req.changes || []).forEach(function (c) {
      if (!c || !c.kind || !c.id) return;
      var k = c.kind + '|' + c.id;
      var row = [String(c.kind), String(c.id), Number(c.updatedAt) || 0, !!c.deleted, c.deleted ? '' : JSON.stringify(c.data == null ? null : c.data)];
      if (k in idx) {
        if (Number(data[idx[k]][2]) < row[2]) { data[idx[k]] = row; changed = true; if (c.kind === 'trade') tradesChanged = true; }
      } else {
        idx[k] = data.length; data.push(row); changed = true; if (c.kind === 'trade') tradesChanged = true;
      }
    });
    if (changed) {
      sh.getRange(1, 1, data.length, 5).setNumberFormat('@');
      sh.getRange(1, 3, data.length, 2).setNumberFormat('General');
      sh.getRange(1, 1, data.length, 5).setValues(data);
    }
    var records = data.slice(1).map(function (r) {
      var parsed = null;
      if (r[4] !== '' && r[4] != null) { try { parsed = JSON.parse(r[4]); } catch (err) { parsed = null; } }
      return { kind: String(r[0]), id: String(r[1]), updatedAt: Number(r[2]) || 0, deleted: r[3] === true || r[3] === 'TRUE', data: parsed };
    });
    if (tradesChanged) writeTradesView_(records);
    return out_({ ok: true, records: records, serverTime: Date.now() });
  } finally {
    lock.releaseLock();
  }
}

// A readable "Trades" tab, rebuilt from the records. Edit trades in RILO, not here.
function writeTradesView_(records) {
  var head = ['Opened', 'Pair', 'Market', 'Direction', 'Leverage', 'Setup', 'Entry', 'Stop', 'Target', 'Position (USDT)',
              'Closed', 'Exit', 'Funding (USDT)', 'How it ended', 'Result (USDT)', 'Result (PHP)', 'R', 'Session', 'Why I took it', 'What I learned', 'Trade id'];
  var rows = records.filter(function (r) { return r.kind === 'trade' && !r.deleted && r.data; }).map(function (r) {
    var t = r.data;
    return [t.date || '', t.pair || '', t.market || '', t.side || '', t.lev == null ? '' : t.lev, t.setup || '', num_(t.entry), num_(t.stop), num_(t.target), num_(t.size),
            t.xdate || '', num_(t.exit), num_(t.funding), t.how || '', num_(t.pnlUSDT), num_(t.pnlPHP), num_(t.r),
            t.inSession === true ? 'in session' : t.inSession === false ? 'outside' : '', t.reason || '', t.lesson || '', r.id];
  });
  rows.sort(function (a, b) { return String(b[0]).localeCompare(String(a[0])); });
  var sh = sheet_('Trades', head);
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), head.length).clearContent();
  if (rows.length) {
    sh.getRange(2, 1, rows.length, head.length).setNumberFormat('@');
    sh.getRange(2, 7, rows.length, 4).setNumberFormat('General');
    sh.getRange(2, 12, rows.length, 2).setNumberFormat('General');
    sh.getRange(2, 15, rows.length, 3).setNumberFormat('General');
    sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  }
}

function num_(x) { return x == null || x === '' || isNaN(x) ? '' : Number(x); }

function sheet_(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); }
  if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
