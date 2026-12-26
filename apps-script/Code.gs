/**
 * オフィス飯大賞 2026 — 投票の保存と集計（Google Apps Script）
 * スプレッドシートの「拡張機能 > Apps Script」に貼り付けて使います。手順は README.md。
 * @OnlyCurrentDoc
 */
const VOTES = '投票';
const SETTINGS = '設定';

/** 最初に一度だけ実行します。「投票」と「設定」のシートを作ります。 */
function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book.getSheetByName(VOTES)) {
    const sheet = book.insertSheet(VOTES);
    sheet.getRange('A:F').setNumberFormat('@'); // 名前が日付や数値に変換されるのを防ぐ
    sheet.appendRow(['投票者ID', '名前', '1位', '2位', '3位', '更新日時']);
  }
  if (!book.getSheetByName(SETTINGS)) {
    const sheet = book.insertSheet(SETTINGS);
    sheet.getRange('B:B').setNumberFormat('@');
    sheet.appendRow(['受付（「締切」にすると投票を止めます）', '受付中']);
  }
}

/** 「設定」シートの「受付」の行が「受付中」なら true。 */
function isOpen() {
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SETTINGS).getDataRange().getValues();
  const row = rows.find(r => String(r[0]).startsWith('受付'));
  return !!row && String(row[1]).trim() === '受付中';
}

function readVotes(sheet) {
  return sheet.getDataRange().getValues().slice(1);
}

function normalize(value) {
  return String(value).normalize('NFKC').replace(/\s+/g, '').toLowerCase();
}

function json(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}

/** 集計と、投票者ごとの名前・投票内容を返します。投票者IDは返しません（票の書き換えに使えるため）。 */
function doGet() {
  const rows = readVotes(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VOTES));
  const counts = {};
  rows.forEach(row => [row[2], row[3], row[4]].forEach((shop, i) => {
    if (!counts[shop]) counts[shop] = [0, 0, 0];
    counts[shop][i]++;
  }));
  const votes = rows.map(row => ({ name: String(row[1]), picks: [row[2], row[3], row[4]] }));
  return json({ voters: rows.length, counts: counts, votes: votes, open: isOpen() });
}

function doPost(e) {
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    data = null;
  }
  if (!data || typeof data !== 'object') return json({ error: '送信内容が正しくありません。' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({ error: '混み合っています。少し待ってから、もう一度お試しください。' });
  try {
    const error = saveVote(data);
    return json(error ? { error: error } : { ok: true });
  } finally {
    lock.releaseLock();
  }
}

/** 保存できたら空文字、できなければ理由を返します。 */
function saveVote(data) {
  if (!isOpen()) return '投票は締め切りました。';
  const name = typeof data.name === 'string' ? data.name.trim() : '';
  if (!normalize(name) || name.length > 30) return 'お名前を30文字以内で入力してください。';
  // 記号で始まる文字列は、シート側で数式として扱われるため受け付けない
  if (/^[=+\-@']/.test(name.normalize('NFKC'))) return 'お名前の先頭に記号は使えません。';
  const picks = data.picks;
  if (!Array.isArray(picks) || picks.length !== 3 || new Set(picks).size !== 3 ||
      !picks.every(p => typeof p === 'string' && /^s\d{2,3}$/.test(p))) {
    return '1位から3位まで、別々のお店を選んでください。';
  }
  if (typeof data.voter !== 'string' || !/^v[0-9a-f]{32}$/.test(data.voter)) return 'ページを再読み込みしてください。';

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VOTES);
  const rows = readVotes(sheet);
  const key = normalize(name);
  if (rows.some(row => row[0] !== data.voter && normalize(row[1]) === key)) {
    return 'このお名前は投票済みです。変更は、最初に投票したブラウザから行えます。同姓の方はフルネームで入力してください。';
  }
  const at = rows.findIndex(row => row[0] === data.voter);
  const line = at < 0 ? rows.length + 2 : at + 2;
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  sheet.getRange(line, 1, 1, 6).setNumberFormat('@').setValues([[data.voter, name].concat(picks, now)]);
  return '';
}
