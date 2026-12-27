/**
 * 経費ログ｜月次集計キット 無料体験版 v1.0（20件まで・CSV出力なし）
 *
 * 役割: 記録と集計の下準備だけを行う。税務判断・税額計算・申告書作成は行わない。
 *
 * シート構成:
 *  - 経費ログ: 日付 / 内容 / 科目 / 金額 / 按分率(%) / 証憑リンク / メモ
 *  - 設定: 科目 / 科目別按分率(%)   （行の按分率が空のときに使う）
 *  - 出力_月次集計 / 出力_科目別集計 / 出力_要確認 / 出力_CSV用
 */

// ===== 純粋ロジック（テスト対象）=====

function parseDate_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (typeof v !== 'string') return null;
  var m = v.trim().match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (!m) return null;
  var d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return isNaN(d.getTime()) ? null : d;
}

function monthKey_(d) {
  var m = d.getMonth() + 1;
  return d.getFullYear() + '-' + (m < 10 ? '0' + m : '' + m);
}

/**
 * rows: [{date, content, category, amount, rate, evidence, memo}]
 * categoryRates: {科目: 按分率%}
 * 戻り値: { monthly, byCategory, warnings, csvRows }
 *  - エラー行（日付不正・金額不正・科目なし）は集計から外し、要確認へ
 *  - 注意行（証憑なし・重複候補）は集計に入れたまま、要確認へも出す
 *  - 按分後の金額は切り捨て
 */
function aggregateExpenses(rows, categoryRates, targetYear) {
  var monthly = {};    // "YYYY-MM" -> {科目: 按分後金額}
  var byCategory = {}; // 科目 -> {件数, 金額(按分前), 按分後金額}
  var warnings = [];   // {row, level, reason}
  var csvRows = [];    // 対象年の正常＋注意行
  var seen = {};       // 重複判定キー

  rows.forEach(function (r, i) {
    var rowNo = i + 2; // シート上の行番号（1行目は見出し）
    var d = parseDate_(r.date);
    var amount = Number(r.amount);
    var errors = [];
    if (!d) errors.push('日付が読めない');
    if (!r.category || String(r.category).trim() === '') errors.push('科目が空');
    if (!isFinite(amount) || amount <= 0) errors.push('金額が正の数でない');

    if (errors.length) {
      warnings.push({ row: rowNo, level: 'エラー', reason: errors.join('／') });
      return;
    }

    var rate = (r.rate === '' || r.rate === null || r.rate === undefined)
      ? (categoryRates[r.category] != null ? Number(categoryRates[r.category]) : 100)
      : Number(r.rate);
    if (!isFinite(rate) || rate < 0 || rate > 100) rate = 100;
    var applied = Math.floor(amount * rate / 100);

    var notes = [];
    if (!r.evidence || String(r.evidence).trim() === '') notes.push('証憑リンクなし');
    var dupKey = monthKey_(d) + '|' + d.getDate() + '|' + amount + '|' + String(r.content || '').trim();
    if (seen[dupKey]) notes.push('重複候補（' + seen[dupKey] + '行目と同日・同額・同内容）');
    else seen[dupKey] = rowNo;
    if (notes.length) warnings.push({ row: rowNo, level: '注意', reason: notes.join('／') });

    var mk = monthKey_(d);
    if (!monthly[mk]) monthly[mk] = {};
    monthly[mk][r.category] = (monthly[mk][r.category] || 0) + applied;

    if (!byCategory[r.category]) byCategory[r.category] = { count: 0, gross: 0, applied: 0 };
    byCategory[r.category].count += 1;
    byCategory[r.category].gross += amount;
    byCategory[r.category].applied += applied;

    if (!targetYear || d.getFullYear() === targetYear) {
      csvRows.push([mk, r.category, String(r.content || ''), amount, rate, applied, String(r.evidence || '')]);
    }
  });

  return { monthly: monthly, byCategory: byCategory, warnings: warnings, csvRows: csvRows };
}

// ===== シート操作（GAS実行時にだけ使う）=====

var SHEET_LOG = '経費ログ';
var SHEET_CONF = '設定';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('経費キット')
    .addItem('集計を実行', 'runAggregate')
    .addItem('CSVをDriveへ出力', 'exportCsv')
    .addItem('シートを初期化', 'initSheets')
    .addToUi();
}

function readInputs_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = ss.getSheetByName(SHEET_LOG).getDataRange().getValues();
  var rows = [];
  for (var i = 1; i < log.length; i++) {
    if (log[i].join('') === '') continue;
    rows.push({ date: log[i][0], content: log[i][1], category: log[i][2], amount: log[i][3], rate: log[i][4], evidence: log[i][5], memo: log[i][6] });
  }
  var rates = {};
  var conf = ss.getSheetByName(SHEET_CONF);
  if (conf) {
    var cv = conf.getDataRange().getValues();
    for (var j = 1; j < cv.length; j++) if (cv[j][0]) rates[cv[j][0]] = cv[j][1];
  }
  return { rows: rows.slice(0, 20), rates: rates };
}

function writeSheet_(name, header, data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  sh.getRange(1, 1, 1, header.length).setValues([header]);
  if (data.length) sh.getRange(2, 1, data.length, header.length).setValues(data);
}

function runAggregate() {
  var inp = readInputs_();
  var year = new Date().getFullYear();
  var res = aggregateExpenses(inp.rows, inp.rates, year);

  var mData = [];
  Object.keys(res.monthly).sort().forEach(function (mk) {
    Object.keys(res.monthly[mk]).sort().forEach(function (cat) {
      mData.push([mk, cat, res.monthly[mk][cat]]);
    });
  });
  writeSheet_('出力_月次集計', ['月', '科目', '按分後金額'], mData);

  var cData = Object.keys(res.byCategory).sort().map(function (cat) {
    var c = res.byCategory[cat];
    return [cat, c.count, c.gross, c.applied];
  });
  writeSheet_('出力_科目別集計', ['科目', '件数', '金額(按分前)', '按分後金額'], cData);

  var wData = res.warnings.map(function (w) { return [w.row, w.level, w.reason]; });
  writeSheet_('出力_要確認', ['行番号', 'レベル', '理由'], wData);

  writeSheet_('出力_CSV用', ['月', '科目', '内容', '金額', '按分率(%)', '按分後金額', '証憑リンク'], res.csvRows);
  SpreadsheetApp.getUi().alert('集計が終わりました。要確認は ' + res.warnings.length + ' 件です。');
}

function exportCsv() {
  SpreadsheetApp.getUi().alert('無料体験版ではCSV出力は使えません。製品版で使えます。');
  return;
  runAggregate();
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('出力_CSV用');
  var values = sh.getDataRange().getValues();
  var csv = values.map(function (row) {
    return row.map(function (c) {
      var s = String(c == null ? '' : c);
      return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    }).join(',');
  }).join('\n');
  var file = DriveApp.createFile('keihi-export-' + new Date().getTime() + '.csv', csv, MimeType.CSV);
  SpreadsheetApp.getUi().alert('CSVを作りました: ' + file.getUrl());
}

function initSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEET_LOG)) {
    var log = ss.insertSheet(SHEET_LOG);
    log.getRange(1, 1, 1, 7).setValues([['日付', '内容', '科目', '金額', '按分率(%)', '証憑リンク', 'メモ']]);
  }
  if (!ss.getSheetByName(SHEET_CONF)) {
    var conf = ss.insertSheet(SHEET_CONF);
    conf.getRange(1, 1, 1, 2).setValues([['科目', '按分率(%)']]);
    conf.getRange(2, 1, 3, 2).setValues([['家賃', 50], ['水道光熱費', 50], ['通信費', 80]]);
  }
}
