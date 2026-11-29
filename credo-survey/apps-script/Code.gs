// クレドの振り返りアンケート：回答フォームと管理者画面の受け口
// 置き場所：医院アカウント（katoudental2686）のスプシ「クレドの振り返りアンケート 回答」→ 拡張機能 → Apps Script
// ウェブアプリとして公開（自分として実行・アクセスできるユーザーは全員）。URLは index.html の SEND_URL と、管理者画面の GAS_URL
//
// シート
//   回答          … 1回目のフォーム（URLに ?r= がないフォーム）の回答。1人1行（今までどおり）
//   回            … 管理者画面で作った回。1回1行（回の番号・期間・締め切り・中身）
//   回答（回ごと） … 管理者画面で作った回の回答。1つの答えにつき1行（回の番号・回答ID・質問ID・質問文・答え）
const SHEET_NAME = '回答';
const ROUND_SHEET = '回';
const ROUND_ANSWER_SHEET = '回答（回ごと）';

// 数式として読まれないように、=・+・-・@ で始まる文字の頭に ' を付ける
function safe(v) {
  if (v === undefined || v === null) return '';
  const s = String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// 管理者画面だけが使う操作（読み込み・回の作成・締め切り）は合言葉を確かめる
// 合言葉は「プロジェクトの設定 → スクリプト プロパティ」の ADMIN_KEY（コードには書かない）
function isAdmin(key) {
  const k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  return !!k && key === k;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// シートがなければ見出しつきで作る
function sheet(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}
function roundSheet() { return sheet(ROUND_SHEET, ['回の番号', '作成日時', '開始日', '終了日', '締め切り', '中身']); }
function roundAnswerSheet() { return sheet(ROUND_ANSWER_SHEET, ['日時', '回の番号', '回答ID', '質問ID', '質問', '答え']); }

// 回の行を探す（なければ0）
function findRound(sh, id) {
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  return 0;
}

// 回答フォームが回の中身を読み込む：GET ?action=round&id=回の番号
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'round') {
    const sh = roundSheet();
    const row = findRound(sh, p.id);
    if (!row) return json({ ok: false, error: 'notfound' });
    const v = sh.getRange(row, 1, 1, 6).getValues()[0];
    let round = {};
    try { round = JSON.parse(v[5]); } catch (err) { round = {}; }
    return json({ ok: true, round: round, closed: v[4] === true || v[4] === 'TRUE' });
  }
  // 管理者画面：回と回答をまとめて読み込む（合言葉が必要）
  if (p.action === 'dashboard') {
    if (!isAdmin(p.key)) return json({ ok: false, error: 'forbidden' });
    const rs = roundSheet().getDataRange().getValues().slice(1);
    const rounds = rs.filter(function (v) { return v[0]; }).map(function (v) {
      let round = {};
      try { round = JSON.parse(v[5]); } catch (err) { round = {}; }
      return { id: String(v[0]), created: v[1], start: String(v[2]), end: String(v[3]), closed: v[4] === true || String(v[4]) === 'TRUE', round: round };
    });
    const as = roundAnswerSheet().getDataRange().getValues().slice(1);
    const answers = {};
    as.forEach(function (v) {
      const rid = String(v[1]), aid = String(v[2]);
      if (!rid) return;
      answers[rid] = answers[rid] || {};
      const a = answers[rid][aid] = answers[rid][aid] || { t: v[0], items: {} };
      a.items[String(v[3])] = String(v[5]);
    });
    return json({ ok: true, rounds: rounds, answers: answers });
  }
  return json({ ok: false, error: 'unknown' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);

    // 管理者画面：回を作る
    if ((d.action === 'createRound' || d.action === 'closeRound') && !isAdmin(d.key)) return json({ ok: false, error: 'forbidden' });
    if (d.action === 'createRound') {
      const r = d.round || {};
      const sh = roundSheet();
      if (findRound(sh, r.id)) return json({ ok: false, error: 'exists' });
      sh.appendRow([safe(r.id), new Date(), safe(r.start), safe(r.end), false, JSON.stringify(r)]);
      return json({ ok: true });
    }

    // 管理者画面：回を締め切る
    if (d.action === 'closeRound') {
      const sh = roundSheet();
      const row = findRound(sh, d.id);
      if (!row) return json({ ok: false, error: 'notfound' });
      sh.getRange(row, 5).setValue(true);
      return json({ ok: true });
    }

    // 管理者画面で作った回の回答：1つの答えにつき1行
    if (d.action === 'answer') {
      const rs = roundSheet();
      const row = findRound(rs, d.round);
      if (!row) return json({ ok: false, error: 'notfound' });
      const v = rs.getRange(row, 1, 1, 5).getValues()[0];
      const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
      const endDay = v[3] instanceof Date ? Utilities.formatDate(v[3], 'Asia/Tokyo', 'yyyy-MM-dd') : String(v[3]); // セルは日付の形に変わることがある
      if (v[4] === true || String(v[4]) === 'TRUE' || (endDay && today > endDay)) return json({ ok: false, error: 'closed' });
      const sh = roundAnswerSheet();
      const now = new Date();
      const aid = Utilities.getUuid().slice(0, 8); // 1人分の回答をまとめる番号
      const rows = (d.answers || []).map(function (a) {
        const val = Array.isArray(a.value) ? a.value.join('、') : a.value;
        return [now, safe(d.round), aid, safe(a.id), safe(a.q), safe(val)];
      });
      if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
      return json({ ok: true });
    }

    // 1回目のフォーム（?r= なし）：今までどおり「回答」シートに1人1行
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
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
