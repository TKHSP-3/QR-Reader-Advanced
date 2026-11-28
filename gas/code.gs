// =====================================================================
// イベント受付 GAS(固定の受付番号版)  ※動作未確認の試作
// 貼る場所: 回答シートの「拡張機能 → Apps Script」の コード.gs に、全部置き換える
// (今のコードは、控えとしてコピーしてから)
//
// 先生の作業(これだけ):
//   1. このコードを貼る
//   2. 関数 setup を、1回だけ実行する(許可の画面が出たら許可)
//      → 「受付番号」「受付状況」「受付時刻」の列が、無ければ右端に作られる
//      → フォーム送信時の自動実行が、無ければ設定される
//      → すでに申込がある行に、受付番号が入る
//   3. デプロイ → デプロイを管理 → 新バージョン(初めてなら、新しいデプロイ → ウェブアプリ
//      次のユーザーとして実行: 自分 / アクセスできるユーザー: 所属の教職員)
//
// 決まっていること:
//   ・受付番号は 連番+ランダム(例 No-0001-K7Q2)。列に書いて固定するので、並び替えてもずれない
//   ・受付済みの印は「入場済」
//   ・QRのURLの末尾に &v=2 が付く(読み取り画面が、結果を右1/3に出す合図)
// =====================================================================

// 空のままでOK(デプロイ済みのURLを自動で使う)。違うURLが出たら、デプロイのURL(末尾 /exec)を貼る
const BASE_URL = '';
// 回答シートの名前。空なら、いちばん左のシートを使う
const SHEET_NAME = '';
// メールに入る学校名(ここを、自分の学校名に書き換える)。件名では「高等学校」を「高校」と表記する。
const SCHOOL_NAME = '○○高等学校';

const DONE_LABEL = '入場済';
const ID_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

// 見出しを名前で探す。見つからない列や候補が複数の列は 0 を返す。
const COLS = {
  email:  ['メールアドレス', 'メール', 'Email', 'E-mail'],
  name:   ['お名前', '名前', '氏名', '参加者のお名前', '参加者氏名'],
  kana:   ['ふりがな', 'フリガナ', '氏名ふりがな', '氏名フリガナ'],
  school: ['中学校名', '中学校', '在籍中学校名', '在籍中学校', '出身中学校名'],
  items:  ['参加希望', '参加希望項目'],
  clubs:  ['部活動体験', '部活動体験希望', '部活動体験希望種目'],
  id:     ['受付番号'],
  status: ['受付状況'],
  time:   ['受付時刻']
};
const TRACKED_COLS = ['id', 'status', 'time'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
}

function normalizeHeader_(value) {
  // 空白とカギ括弧(「」『』【】)を無視して比べる
  return String(value).normalize('NFKC').replace(/[\s「」『』【】]/g, '').toLowerCase();
}

// 中学校・参加希望・部活動体験は、見出しが「その言葉で始まる」場合も読む(例: 部活動体験(複数選択可))
const LOOSE_COLS = ['school', 'items', 'clubs'];

function headerMatches_(label, aliases, loose) {
  return aliases.some(alias => {
    const key = normalizeHeader_(alias);
    return label === key || label.startsWith(key + '(') || (loose && label.startsWith(key));
  });
}

function cols_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const head = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(normalizeHeader_);
  const c = {};
  Object.keys(COLS).forEach(key => {
    const matches = [];
    head.forEach((label, i) => {
      const matched = TRACKED_COLS.includes(key)
        ? label === normalizeHeader_(COLS[key][0])
        : headerMatches_(label, COLS[key], LOOSE_COLS.includes(key));
      if (matched) matches.push(i + 1);
    });
    if (TRACKED_COLS.includes(key) && matches.length > 1) {
      throw new Error('見出し「' + COLS[key][0] + '」が複数あります。1列にしてください。');
    }
    c[key] = matches.length === 1 ? matches[0] : 0;
  });
  return c;
}

function requireName_(c) {
  if (!c.name) throw new Error('「お名前」または「名前」の列を1列だけ用意してください。');
}

function ensureCols_(sheet) {
  const c = cols_(sheet);
  requireName_(c);
  TRACKED_COLS.forEach(key => {
    if (!c[key]) {
      const col = sheet.getLastColumn() + 1;
      sheet.getRange(1, col).setValue(COLS[key][0]);
      c[key] = col;
    }
  });
  return c;
}

// 次の受付番号を作る(連番+ランダム4文字)
function nextId_(sheet, c) {
  let max = 0;
  const n = sheet.getLastRow() - 1;
  if (n > 0 && c.id) {
    sheet.getRange(2, c.id, n, 1).getValues().forEach(r => {
      const m = String(r[0]).match(/^No-(\d+)-/);
      if (m) max = Math.max(max, Number(m[1]));
    });
  }
  let rnd = '';
  for (let i = 0; i < 4; i++) rnd += ID_CHARS.charAt(Math.floor(Math.random() * ID_CHARS.length));
  return 'No-' + ('0000' + (max + 1)).slice(-4) + '-' + rnd;
}

function baseUrl_() {
  if (BASE_URL) return BASE_URL;
  const u = ScriptApp.getService().getUrl();
  if (!u) throw new Error('デプロイされていません。先に「デプロイ → 新しいデプロイ → ウェブアプリ」を行ってください');
  return u;
}

// ===============================
// 最初に1回だけ実行する
// ===============================
function setup() {
  const sheet = sheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const c = ensureCols_(sheet);
    // すでに申込がある行で、受付番号が空の行に、番号を入れる
    const n = sheet.getLastRow() - 1;
    for (let r = 2; r <= n + 1; r++) {
      if (!sheet.getRange(r, c.name).getValue() && !(c.email && sheet.getRange(r, c.email).getValue())) continue;
      if (!String(sheet.getRange(r, c.id).getValue()).trim()) {
        sheet.getRange(r, c.id).setValue(nextId_(sheet, c));
      }
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  const has = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'sendQRCode');
  if (!has) ScriptApp.newTrigger('sendQRCode').forSpreadsheet(SpreadsheetApp.getActive()).onFormSubmit().create();
  Logger.log('準備ができました。次は「デプロイ → デプロイを管理 → 新バージョン」です');
}

// ===============================
// ① フォーム送信時: 受付番号を作り、QRつきメールを送る
// ===============================
function sendQRCode(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();

  let id;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const c = ensureCols_(sheet);
    id = String(sheet.getRange(row, c.id).getValue()).trim();
    if (!id) {
      id = nextId_(sheet, c);
      sheet.getRange(row, c.id).setValue(id);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const c2 = cols_(sheet);
  const val = k => (c2[k] ? sheet.getRange(row, c2[k]).getValue() : '');
  const email = val('email');
  if (!c2.email) throw new Error('「メールアドレス」の列を1列だけ用意してください。');
  if (!email) return;
  const name = val('name');
  const club = val('items');
  const clubExperience = val('clubs');

  const accessUrl = baseUrl_() + '?id=' + encodeURIComponent(id) + '&v=2';
  const qrURL = 'https://api.qrserver.com/v1/create-qr-code/?size=300x300&data=' + encodeURIComponent(accessUrl);

  const htmlBody = `
<div style="font-family:sans-serif; line-height:1.8;">
  <p>${esc_(name)} 様</p>
  <p>この度は、${esc_(SCHOOL_NAME)}の行事へお申し込みいただき、ありがとうございます。</p>
  <p>当日の受付で使用するQRコードをご案内いたします。</p>
  <hr>
  <p><strong>■ 受付番号</strong><br>${esc_(id)}</p>
  <p><strong>■ 参加希望項目</strong><br>${esc_(club)}</p>
  <p><strong>■ 部活動体験</strong><br>${esc_(clubExperience)}</p>
  <p><strong>■ QRコード</strong></p>
  <p><img src="${qrURL}"></p>
  <hr>
  <p style="font-size:16px;">当日は受付にてこちらのQRコードをご提示ください。<br>スムーズな受付のため、事前に画面の保存をお願いいたします。</p>
  <p style="color:red;">※通信状況によりQRコードの表示に時間がかかる場合があります。</p>
  <hr>
  <p style="font-size:14px;color:#555;">${esc_(SCHOOL_NAME)}</p>
</div>`;

  MailApp.sendEmail({
    to: email,
    subject: '【' + SCHOOL_NAME.replace(/高等学校$/, '高校') + '】受付QRコードのご案内',
    htmlBody: htmlBody
  });
}

// ===============================
// 画面・データの入口
// ===============================
function doGet(e) {
  const p = (e && e.parameter) || {};
  const mode = p.mode || '';

  // 本部モニター(これまでどおり)
  if (mode === 'status') return statusPage_();

  // 係用画面向けのデータ(集計と一覧)
  if (mode === 'data') return json_(dataAll_(), p.callback);

  const id = String(p.id || '').trim();
  const out = checkin_(id);

  // 読み取り画面(v=2)向け: 結果を、JSONで返す
  if (p.format === 'json') return json_(out, p.callback);

  // そのほか(URLを、ふつうに開いたとき)
  return HtmlService.createHtmlOutput(resultHtml_(out));
}

function json_(obj, cb) {
  if (cb && /^[A-Za-z0-9_]{1,64}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + JSON.stringify(obj) + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function fmtTime_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, 'Asia/Tokyo', 'MM/dd HH:mm');
  }
  return String(v);
}

// ===============================
// ② 受付(番号で探して「入場済」と時刻を書く)
// ===============================
function checkin_(id) {
  if (!id) return { status: 'ng', message: '受付番号がありません' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = sheet_();
    const c = cols_(sheet);
    if (!c.id || !c.status || !c.time || !c.name) return { status: 'ng', message: '台帳の準備ができていません(setup を実行してください)' };
    const n = sheet.getLastRow() - 1;
    if (n < 1) return { status: 'ng', message: '申込がありません' };
    const lastCol = sheet.getLastColumn();
    const values = sheet.getRange(2, 1, n, lastCol).getValues();
    const get = (row, k) => (c[k] ? row[c[k] - 1] : '');

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      if (String(get(row, 'id')).trim() !== id) continue;   // 行の位置ではなく番号で探す

      const sheetRow = i + 2;
      const already = String(get(row, 'status')).trim() === DONE_LABEL;
      let time;
      if (already) {
        time = fmtTime_(get(row, 'time'));
      } else {
        const now = new Date();
        sheet.getRange(sheetRow, c.time).setNumberFormat('MM/dd HH:mm').setValue(now);
        sheet.getRange(sheetRow, c.status).setValue(DONE_LABEL);
        SpreadsheetApp.flush();
        time = fmtTime_(now);
      }
      return {
        status: already ? 'dup' : 'ok',
        id: id,
        name: String(get(row, 'name')),
        kana: String(get(row, 'kana')),
        school: String(get(row, 'school')),
        items: String(get(row, 'items')),
        clubs: String(get(row, 'clubs')),
        time: time
      };
    }
    return { status: 'ng', message: '受付番号が見つかりません。係の者にお声がけください。' };
  } finally {
    lock.releaseLock();
  }
}

// ===============================
// ③ 集計と一覧(メールアドレスは含めない)
// ===============================
function dataAll_() {
  const sheet = sheet_();
  const c = cols_(sheet);
  requireName_(c);
  const n = sheet.getLastRow() - 1;
  const rows = [];
  let checked = 0;
  if (n >= 1) {
    const values = sheet.getRange(2, 1, n, sheet.getLastColumn()).getValues();
    values.forEach(row => {
      const get = k => (c[k] ? row[c[k] - 1] : '');
      if (!String(get('name')).trim() && !String(get('id')).trim()) return;
      const done = String(get('status')).trim() === DONE_LABEL;
      if (done) checked++;
      rows.push({
        id: String(get('id')), name: String(get('name')), kana: String(get('kana')),
        school: String(get('school')), items: String(get('items')), clubs: String(get('clubs')),
        status: String(get('status')), time: fmtTime_(get('time'))
      });
    });
  }
  const total = rows.length;
  return {
    total: total,
    checked: checked,
    remaining: total - checked,
    rate: total > 0 ? ((checked / total) * 100).toFixed(1) : '0.0',
    rows: rows
  };
}

// ===============================
// 本部モニター(集計だけの大きな画面。これまでどおり)
// ===============================
function statusPage_() {
  const d = dataAll_();
  return HtmlService.createHtmlOutput(`
<html><head><meta charset="UTF-8"><meta http-equiv="refresh" content="10">
<title>受付状況</title>
<style>
body{font-family:sans-serif;text-align:center;background:#f5f5f5;margin-top:50px}
.item{margin:40px}.label{font-size:42px;color:#555}.value{font-size:90px;font-weight:bold}
</style></head><body>
<h1 style="font-size:80px;color:#1976d2;">📊 受付状況</h1>
<div class="item"><div class="label">総申込数</div><div class="value">${d.total}人</div></div>
<div class="item"><div class="label">受付済</div><div class="value" style="color:green;">${d.checked}人</div></div>
<div class="item"><div class="label">未受付</div><div class="value" style="color:red;">${d.remaining}人</div></div>
<div class="item"><div class="label">受付率</div><div class="value" style="color:#ff6f00;">${d.rate}%</div></div>
</body></html>`);
}

// ===============================
// URLをふつうに開いたときの結果画面
// ===============================
function resultHtml_(r) {
  if (r.status === 'ng') {
    return `<html><head><meta charset="UTF-8"></head><body style="text-align:center;font-family:sans-serif;">
<h1 style="color:red;font-size:60px;">✖ 受付できません</h1><h2 style="font-size:36px;">${esc_(r.message)}</h2></body></html>`;
  }
  if (r.status === 'dup') {
    return `<html><head><meta charset="UTF-8"></head><body style="text-align:center;font-family:sans-serif;">
<h1 style="color:red;font-size:60px;">✖ すでに受付が完了しています</h1>
<h2 style="font-size:50px;">${esc_(r.name)} さん</h2>
<h2 style="font-size:32px;">※個別対応が必要な場合は紙受付名簿をご確認ください。</h2>
<p style="font-size:30px;">受付時刻:${esc_(r.time)}</p></body></html>`;
  }
  return `<html><head><meta charset="UTF-8"></head><body style="text-align:center;font-family:sans-serif;">
<h1 style="color:green;font-size:80px;">✅ 受付完了</h1>
<h2 style="font-size:50px;">${esc_(r.name)} さん</h2>
<h2 style="font-size:30px;">${esc_(r.items)}</h2>
<h3 style="font-size:30px;">部活動体験:${esc_(r.clubs)}</h3>
<p style="font-size:30px;color:#666;">受付時刻:${esc_(r.time)}</p></body></html>`;
}

function esc_(t) {
  return String(t == null ? '' : t).replace(/[&<>"']/g, ch => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
}
