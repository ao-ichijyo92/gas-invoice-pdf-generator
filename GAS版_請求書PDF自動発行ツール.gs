/**
 * 請求書PDF自動発行ツール（Google Apps Script版）
 *
 * 使い方: スプレッドシートの「拡張機能 > Apps Script」にこのコードを貼り付けて保存 →
 *         再読み込みすると、上部に「【自社ツール】請求書発行」メニューが出ます。
 * ・「請求データ」シートの明細行を請求番号ごとにまとめ、請求書PDFを一括作成してGoogleドライブに保存します。
 * ・請求先へのGmail「下書き」（PDF添付）も作成できます。※送信は行いません。内容を確認して手動で送信してください。
 * ・発行済みの請求番号は「発行ログ」に記録し、二重発行を防ぎます。
 */

var MENU_NAME = '【自社ツール】請求書発行';
var DATA_SHEET = '請求データ';
var SETTING_SHEET = '設定';
var LOG_SHEET = '発行ログ';
var REQUIRED = ['請求番号', '請求日', '支払期限', '顧客名', '顧客メール', '品目', '数量', '単価'];
var TAX_RATE = 0.1;
var HEADER_COLOR = '#1f4e78';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(MENU_NAME)
    .addItem('① 請求書PDFを作成（Driveに保存）', 'issuePdfOnly')
    .addItem('② 請求書PDFを作成 + Gmail下書きも作成', 'issuePdfAndDraft')
    .addItem('③ サンプルデータ生成（テスト用）', 'createSampleData')
    .addToUi();
}

// ---------- 純粋関数（シート・Drive操作なし。単体テスト可能） ----------

function str_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return fmtDate_(v);
  return String(v).normalize('NFKC').trim();
}

function fmtDate_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return v.getFullYear() + '年' + (v.getMonth() + 1) + '月' + v.getDate() + '日';
  }
  var s = String(v).normalize('NFKC').trim();
  var m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/);
  return m ? m[1] + '年' + Number(m[2]) + '月' + Number(m[3]) + '日' : s;
}

function yen_(n) {
  return '¥' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function isEmail_(s) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s);
}

function escHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/**
 * values: 2次元配列（1行目が見出し）
 * 戻り値: {invoices: [...], errors: [{row, reason}]}
 * 請求番号ごとに明細をまとめ、小計・消費税（切り捨て）・合計を計算する。
 */
function groupInvoices_(values) {
  var errors = [];
  if (!values || values.length < 2) return { invoices: [], errors: [{ row: 0, reason: 'データがありません' }] };
  var heads = values[0].map(str_);
  var idx = {};
  var missing = [];
  REQUIRED.forEach(function (h) {
    var i = heads.indexOf(h);
    if (i < 0) missing.push(h); else idx[h] = i;
  });
  if (missing.length) return { invoices: [], errors: [{ row: 1, reason: '見出しが不足: ' + missing.join(', ') }] };

  var map = {};
  var order = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var no = str_(row[idx['請求番号']]);
    if (no === '' && str_(row[idx['品目']]) === '') continue; // 空行
    if (no === '') { errors.push({ row: r + 1, reason: '請求番号が空です' }); continue; }
    var qtyRaw = str_(row[idx['数量']]);
    var priceRaw = str_(row[idx['単価']]);
    var qty = Number(qtyRaw.replace(/,/g, ''));
    var price = Number(priceRaw.replace(/[,¥￥]/g, ''));
    var item = str_(row[idx['品目']]);
    if (item === '' || qtyRaw === '' || priceRaw === '' || !isFinite(qty) || !isFinite(price)) {
      errors.push({ row: r + 1, reason: '品目・数量・単価に不備があります（請求番号 ' + no + '）' });
      continue;
    }
    if (!(no in map)) {
      map[no] = {
        no: no,
        date: fmtDate_(row[idx['請求日']]),
        due: fmtDate_(row[idx['支払期限']]),
        customer: str_(row[idx['顧客名']]),
        email: str_(row[idx['顧客メール']]),
        items: []
      };
      order.push(no);
    }
    map[no].items.push({ name: item, qty: qty, price: price, amount: Math.round(qty * price) });
  }
  var invoices = order.map(function (no) {
    var inv = map[no];
    inv.subtotal = inv.items.reduce(function (s, it) { return s + it.amount; }, 0);
    inv.tax = Math.floor(inv.subtotal * TAX_RATE);
    inv.total = inv.subtotal + inv.tax;
    return inv;
  });
  return { invoices: invoices, errors: errors };
}

/** 請求書HTML（PDF変換用）。issuer: {name, address, tel, bank} */
function buildInvoiceHtml_(inv, issuer) {
  var rows = inv.items.map(function (it) {
    return '<tr><td>' + escHtml_(it.name) + '</td><td class="r">' + it.qty + '</td><td class="r">' + yen_(it.price)
      + '</td><td class="r">' + yen_(it.amount) + '</td></tr>';
  }).join('');
  return '<html><head><meta charset="utf-8"><style>'
    + 'body{font-family:sans-serif;font-size:11pt;color:#222;margin:30px}'
    + 'h1{text-align:center;letter-spacing:8px;border-bottom:3px solid #1f4e78;padding-bottom:6px}'
    + 'table{border-collapse:collapse;width:100%;margin-top:14px}'
    + 'th{background:#1f4e78;color:#fff;padding:6px;border:1px solid #1f4e78}'
    + 'td{padding:6px;border:1px solid #999}.r{text-align:right}'
    + '.box{margin-top:16px;font-size:14pt;font-weight:bold;border:2px solid #1f4e78;padding:8px}'
    + '.sum{width:45%;margin-left:55%}.small{font-size:9.5pt;color:#555;margin-top:20px}'
    + '</style></head><body>'
    + '<h1>請 求 書</h1>'
    + '<table style="border:none"><tr><td style="border:none;width:55%">'
    + '<b style="font-size:14pt">' + escHtml_(inv.customer) + ' 御中</b><br>'
    + '請求番号: ' + escHtml_(inv.no) + '<br>請求日: ' + escHtml_(inv.date) + '<br>支払期限: ' + escHtml_(inv.due)
    + '</td><td style="border:none">' + escHtml_(issuer.name) + '<br>' + escHtml_(issuer.address) + '<br>TEL: ' + escHtml_(issuer.tel)
    + '</td></tr></table>'
    + '<div class="box">ご請求金額（税込） ' + yen_(inv.total) + '</div>'
    + '<table><tr><th>品目</th><th>数量</th><th>単価</th><th>金額</th></tr>' + rows + '</table>'
    + '<table class="sum"><tr><td>小計</td><td class="r">' + yen_(inv.subtotal) + '</td></tr>'
    + '<tr><td>消費税（' + Math.round(TAX_RATE * 100) + '%）</td><td class="r">' + yen_(inv.tax) + '</td></tr>'
    + '<tr><td><b>合計</b></td><td class="r"><b>' + yen_(inv.total) + '</b></td></tr></table>'
    + '<p class="small">お振込先: ' + escHtml_(issuer.bank) + '<br>※本書はサンプルです（架空のデータです）。</p>'
    + '</body></html>';
}

// ---------- シート / Drive / Gmail 操作 ----------

function issuePdfOnly() { issue_(false); }
function issuePdfAndDraft() { issue_(true); }

function readIssuer_(ss) {
  var sh = ss.getSheetByName(SETTING_SHEET);
  var def = { name: '（発行元名）', address: '（住所）', tel: '（電話番号）', bank: '（振込先）' };
  if (!sh) return def;
  var map = { '発行元名': 'name', '住所': 'address', '電話番号': 'tel', '振込先': 'bank' };
  sh.getDataRange().getValues().forEach(function (r) {
    var k = map[str_(r[0])];
    if (k && str_(r[1]) !== '') def[k] = str_(r[1]);
  });
  return def;
}

function issuedNumbers_(ss) {
  var sh = ss.getSheetByName(LOG_SHEET);
  var set = {};
  if (!sh || sh.getLastRow() < 2) return set;
  sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(function (r) {
    if (String(r[4]) === '発行済み') set[str_(r[1])] = true; // 正常に発行済みの請求番号
  });
  return set;
}

function appendLog_(ss, rows) {
  var sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET);
    sh.getRange(1, 1, 1, 6).setValues([['日時', '請求番号', '顧客名', '合計（税込）', '結果', 'PDF / 備考']])
      .setBackground(HEADER_COLOR).setFontColor('#ffffff').setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 6).setNumberFormat('@').setValues(rows);
}

function issue_(withDraft) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var data = ss.getSheetByName(DATA_SHEET);
  if (!data) { ui.alert('「' + DATA_SHEET + '」シートがありません。メニュー③でサンプルを作成するか、同名のシートを用意してください。'); return; }

  var res = groupInvoices_(data.getDataRange().getValues());
  var done = issuedNumbers_(ss);
  var targets = res.invoices.filter(function (inv) { return !done[inv.no]; });
  var skipped = res.invoices.length - targets.length;
  if (!targets.length) {
    ui.alert('新しく発行する請求書がありません。\n（発行済みでスキップ: ' + skipped + '件 / データの不備: ' + res.errors.length + '件）');
    return;
  }
  var ok = ui.alert('発行の確認', targets.length + '件の請求書PDFを作成します。' + (withDraft ? '\nGmailに下書きも作成します（送信はされません）。' : '')
    + '\nよろしいですか？', ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;

  var issuer = readIssuer_(ss);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  var folder = DriveApp.createFolder('請求書PDF_' + stamp);
  var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  var logRows = [];
  var nPdf = 0, nDraft = 0, nErr = 0;

  targets.forEach(function (inv) {
    try {
      var html = buildInvoiceHtml_(inv, issuer);
      var pdf = Utilities.newBlob(html, 'text/html', inv.no + '.html').getAs('application/pdf')
        .setName('請求書_' + inv.no + '_' + inv.customer + '.pdf');
      var file = folder.createFile(pdf);
      nPdf++;
      var note = file.getUrl();
      if (withDraft) {
        if (isEmail_(inv.email)) {
          GmailApp.createDraft(inv.email, '【請求書】' + inv.no + '（' + inv.date + '付）',
            inv.customer + ' ご担当者様\n\nいつもお世話になっております。\n請求書（' + inv.no + '）を添付いたします。\n'
            + 'ご請求金額: ' + yen_(inv.total) + '（税込）／お支払期限: ' + inv.due + '\n\nご確認のほど、よろしくお願いいたします。\n\n' + issuer.name,
            { attachments: [file.getAs('application/pdf')] });
          nDraft++;
          note += ' / 下書き作成済み';
        } else {
          note += ' / メールアドレス不正のため下書きなし';
        }
      }
      logRows.push([now, inv.no, inv.customer, yen_(inv.total), '発行済み', note]);
    } catch (e) {
      nErr++;
      logRows.push([now, inv.no, inv.customer, yen_(inv.total), 'エラー', String(e)]);
    }
  });
  res.errors.forEach(function (e) {
    logRows.push([now, '（行' + e.row + '）', '', '', 'エラー', e.reason]);
  });
  appendLog_(ss, logRows);

  ui.alert('完了しました。\n\nPDF作成: ' + nPdf + '件' + (withDraft ? '\nGmail下書き: ' + nDraft + '件' : '')
    + '\n発行済みでスキップ: ' + skipped + '件\nエラー: ' + (nErr + res.errors.length) + '件'
    + '\n\n保存先フォルダ: ' + folder.getName() + '（マイドライブ）\n詳細は「' + LOG_SHEET + '」シートを確認してください。');
}

// ---------- サンプルデータ（すべて架空） ----------
function createSampleData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  [DATA_SHEET, SETTING_SHEET].forEach(function (n) {
    var old = ss.getSheetByName(n);
    if (old) ss.deleteSheet(old);
  });
  var data = ss.insertSheet(DATA_SHEET);
  var rows = [
    REQUIRED,
    ['INV-2026-001', '2026-12-01', '2026-12-31', '株式会社サンプル商事', 'billing@sample-shoji.example.com', 'Webサイト保守（12月分）', 1, 30000],
    ['INV-2026-001', '2026-12-01', '2026-12-31', '株式会社サンプル商事', 'billing@sample-shoji.example.com', 'データ集計作業', 5, 4000],
    ['INV-2026-002', '2026-12-01', '2026-12-31', '架空工業株式会社', 'keiri@kakuu-kogyo.example.com', 'スプレッドシート自動化 設計・実装', 1, 80000],
    ['INV-2026-003', '2026-12-02', '2027-01-15', 'テスト食品株式会社', 'info@test-foods.example.com', '営業リスト整備', 3, 12500],
    ['INV-2026-003', '2026-12-02', '2027-01-15', 'テスト食品株式会社', 'info@test-foods.example.com', '納品物マニュアル作成', 1, 8000],
    ['INV-2026-004', '2026-12-02', '2027-01-15', 'ダミー物産株式会社', 'メールアドレス未登録', 'データ入力代行', 10, 1500],
    ['INV-2026-005', '2026-12-03', '2027-01-15', 'モック電機株式会社', 'mock@mock-denki.example.com', '資料整理', 'あとで確認', 5000]
  ];
  data.getRange(1, 1, rows.length, REQUIRED.length).setNumberFormat('@').setValues(rows);
  data.getRange(1, 1, 1, REQUIRED.length).setBackground(HEADER_COLOR).setFontColor('#ffffff').setFontWeight('bold');
  data.setFrozenRows(1);
  data.autoResizeColumns(1, REQUIRED.length);

  var set = ss.insertSheet(SETTING_SHEET);
  set.getRange(1, 1, 4, 2).setValues([
    ['発行元名', '株式会社サンプル（架空）'],
    ['住所', '東京都千代田区サンプル1-2-3'],
    ['電話番号', '03-0000-0000'],
    ['振込先', 'サンプル銀行 本店 普通 0000000 カ）サンプル']
  ]);
  set.getRange(1, 1, 4, 1).setFontWeight('bold');
  set.autoResizeColumns(1, 2);
  ss.setActiveSheet(data);
  SpreadsheetApp.getUi().alert('サンプルを作成しました（「' + DATA_SHEET + '」「' + SETTING_SHEET + '」）。\n'
    + 'メニュー①または②を実行してください。\n'
    + '期待値: 請求書4件を発行（合計 INV-001: ¥55,000 / 002: ¥88,000 / 003: ¥50,050 / 004: ¥16,500）\n'
    + 'INV-2026-005 は数量が不正のためエラー行としてログに記録されます。\n'
    + '②の場合、INV-004 はメールアドレス不正のため下書きは作成されません。');
}
