// クレドの振り返りアンケート：フォームから送られた回答を「回答」シートに1行ずつ追加する
// 置き場所：医院アカウント（katoudental2686）のスプシ「クレドの振り返りアンケート 回答」→ 拡張機能 → Apps Script
// ウェブアプリとして公開（自分として実行・アクセスできるユーザーは全員）。URLは index.html の SEND_URL
const SHEET_NAME = '回答';

// 数式として読まれないように、=・+・-・@ で始まる文字の頭に ' を付ける
function safe(v) {
  if (v === undefined || v === null) return '';
  const s = String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const id = sh.getLastRow(); // 1行目は見出しなので、1件目の回答IDは1
    sh.appendRow([
      new Date(),
      id,
      safe(d.clinic),
      safe(d.dept),
      safe(d.years),
      safe(d.memory),
      safe(d.aware),
      safe(d.lastread),
      safe(d.patient),
      safe(d.staff),
      safe(d.rooted),
      safe(d.root_reason),
      safe((d.jobs || []).join('、'))
    ]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
