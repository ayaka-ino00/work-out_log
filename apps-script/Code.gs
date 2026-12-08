/**
 * @OnlyCurrentDoc
 * （このスクリプトが触れるのは、このスプレッドシートだけに限定されます）
 */

/**
 * 筋トレログ → Googleスプレッドシート 同期用スクリプト
 *
 * 使い方：このコードをスプレッドシートの「拡張機能 → Apps Script」に貼り付け、
 * 「デプロイ → 新しいデプロイ → ウェブアプリ」（実行ユーザー：自分 / アクセス：全員）で公開し、
 * 表示されたURLをアプリの「データ → スプレッドシート連携」に貼り付けます。
 *
 * シート「記録」に 1セット1行 で書き込みます。
 * 同じ記録（log_id）が再送されたときは、古い行を消して書き直します。
 * 「出典」列が app の行だけをアプリが管理します。
 * それ以外の行（筋トレMemoからの過去分など）は、アプリの「全件を送り直す」でも消えません。
 */

const SHEET_NAME = "記録";
const HEADERS = ["log_id", "日付", "部位", "種目", "セット", "重量", "単位", "回数", "重量kg", "推定1RM_kg", "更新日時", "出典"];
const APP_SOURCE = "app";
const LB = 0.45359237;

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sheet = getSheet_();
    let written = 0, deleted = 0;
    (body.ops || []).forEach(function (op) {
      if (op.type === "replaceAll") {
        deleted += clearAppRows_(sheet);
        const rows = [];
        (op.logs || []).forEach(function (log) { rows.push.apply(rows, toRows_(log)); });
        appendRows_(sheet, rows);
        written += rows.length;
      } else if (op.type === "upsert") {
        deleted += deleteLog_(sheet, op.log.logId);
        const rows = toRows_(op.log);
        appendRows_(sheet, rows);
        written += rows.length;
      } else if (op.type === "delete") {
        deleted += deleteLog_(sheet, op.logId);
      }
    });
    sortByDate_(sheet);
    return json_({ ok: true, written: written, deleted: deleted });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ブラウザでURLを開いたときの動作確認用
function doGet() {
  const sheet = getSheet_();
  return json_({ ok: true, sheet: SHEET_NAME, rows: Math.max(0, sheet.getLastRow() - 1) });
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  } else if (sheet.getRange(1, HEADERS.length).getValues()[0][0] !== HEADERS[HEADERS.length - 1]) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
  }
  return sheet;
}

function toRows_(log) {
  const now = new Date();
  return (log.sets || []).map(function (s, i) {
    const kg = s.u === "lbs" ? s.w * LB : s.w;
    const rm = kg * (1 + s.reps / 40);
    return [log.logId, log.date, log.category || "", log.exercise, i + 1, s.w, s.u, s.reps,
            Math.round(kg * 100) / 100, Math.round(rm * 100) / 100, now, APP_SOURCE];
  });
}

function appendRows_(sheet, rows) {
  if (!rows.length) return;
  const start = sheet.getLastRow() + 1;
  // 日付は文字列のまま保つ（自動で日付型に変換されないように）
  sheet.getRange(start, 2, rows.length, 1).setNumberFormat("@");
  sheet.getRange(start, 1, rows.length, HEADERS.length).setValues(rows);
}

function deleteLog_(sheet, logId) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  let n = 0;
  // 下から消すと行番号がずれない。連続した行はまとめて消す
  let i = ids.length - 1;
  while (i >= 0) {
    if (ids[i][0] === logId) {
      let j = i;
      while (j - 1 >= 0 && ids[j - 1][0] === logId) j--;
      sheet.deleteRows(j + 2, i - j + 1);
      n += i - j + 1;
      i = j - 1;
    } else i--;
  }
  return n;
}

// アプリが書いた行（出典が app、または旧版で出典が空）だけを消す
function clearAppRows_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const src = sheet.getRange(2, HEADERS.length, last - 1, 1).getValues();
  let n = 0, i = src.length - 1;
  while (i >= 0) {
    const isApp = function (k) { return src[k][0] === APP_SOURCE || src[k][0] === "" || src[k][0] === undefined; };
    if (isApp(i)) {
      let j = i;
      while (j - 1 >= 0 && isApp(j - 1)) j--;
      sheet.deleteRows(j + 2, i - j + 1);
      n += i - j + 1; i = j - 1;
    } else i--;
  }
  return n;
}

function sortByDate_(sheet) {
  const last = sheet.getLastRow();
  if (last < 3) return;
  sheet.getRange(2, 1, last - 1, HEADERS.length).sort([{ column: 2, ascending: true }, { column: 4, ascending: true }, { column: 5, ascending: true }]);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
