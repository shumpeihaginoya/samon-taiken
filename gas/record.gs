// 地理的プロファイリング体験（https://shumpeihaginoya.github.io/samon-taiken/）の記録の受け口。
// このスプレッドシートの「拡張機能 → Apps Script」に貼り、エディタで setup を一度実行してから、
// ウェブアプリとして公開する（次のユーザーとして実行：自分、アクセスできるユーザー：全員）。
// ページから届いた記録を、シート「記録」に1件1行で書き込む。シート「まとめ」は、学籍番号ごとに
// 今の各課題（EXERCISES）を最初に終えた時刻を並べる。届くのは学籍番号・課題・できごと（開始／完了）・時刻・結果（課題３は書いた回答も）だけ。

const SHEET = '記録';
const SUMMARY = 'まとめ';
const HEAD = ['受信時刻', '学籍番号', '課題', 'できごと', '端末の時刻', '結果', '端末', 'ページの版', '記録の番号'];
const EXERCISES = {cpt: '1 犯罪パターン理論', sds: '2 空間分布法', pds: '3 確率距離法'};
const EVENTS = {start: '開始', done: '完了'};
const ID_RE = /^[0-9A-Z]{5,12}$/;
const MAX_ITEMS = 20;        // 1回に受け取る記録の数
const MAX_PER_MINUTE = 30;   // 1台の端末から1分に受け取る回数
const MAX_RESULT = 1200;     // 結果の文字数（課題３の回答は800字まで）

function doPost(e) {
  let out;
  try {
    const body = JSON.parse(e.postData.contents);
    const device = String(body.device || '').slice(0, 40);
    const version = String(body.v || '').slice(0, 20);
    if (tooMany(device)) return reply({ok: false, error: 'busy'});
    const items = Array.isArray(body.items) ? body.items.slice(0, MAX_ITEMS) : [];
    const now = new Date(), rows = [], keys = [];
    items.forEach(function (it) {
      it = it || {};
      const k = String(it.k || '').slice(0, 60);
      keys.push(k);
      const id = String(it.id || '').toUpperCase();
      if (!ID_RE.test(id) || !EXERCISES[it.ex] || !EVENTS[it.type]) return;   // 形の合わないものは書かない
      const t = Number(it.t);
      rows.push([now, id, EXERCISES[it.ex], EVENTS[it.type], t > 0 ? new Date(t) : '',
                 String(it.result || '').slice(0, MAX_RESULT), device, version, k]);
    });
    if (rows.length) {
      const lock = LockService.getScriptLock();
      lock.waitLock(30000);
      try {
        const sh = recordSheet();
        sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
      } finally {
        lock.releaseLock();
      }
    }
    out = {ok: true, keys: keys, written: rows.length};
  } catch (err) {
    out = {ok: false, error: String((err && err.message) || err)};
  }
  return reply(out);
}

function doGet() {
  return reply({ok: true, sheet: SHEET});
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// このスプレッドシートを開く。ウェブアプリとして動くときは getActiveSpreadsheet() が使えないので、
// setup() で覚えておいたスプレッドシートの番号で開く。
function book() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('not set up: run setup() in the editor first');
  return ss;
}

function recordSheet() {
  const ss = book();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) sh = ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    formatColumns(sh);
  }
  return sh;
}

// 時刻の列は日時に、ほかの列は書式なしテキストにする。学籍番号の先頭の0が消えたり、
// 「2026-12-13」が日付に変わったりしないように（数と文字が混ざると「まとめ」の QUERY が一部を落とす）。
function formatColumns(sh) {
  sh.getRange('A:A').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  sh.getRange('E:E').setNumberFormat('yyyy/mm/dd hh:mm:ss');
  sh.getRange('B:D').setNumberFormat('@');
  sh.getRange('F:I').setNumberFormat('@');
}

function tooMany(device) {
  if (!device) return false;
  const cache = CacheService.getScriptCache(), key = 'n:' + device;
  const n = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(n), 60);
  return n > MAX_PER_MINUTE;
}

// エディタで一度だけ実行する：このスプレッドシートの番号を覚え、シート「記録」と「まとめ」を作る
// （受け口を直したときにもう一度実行すると、見出しと書式をそろえ直す。記録は消さない）。
// 「まとめ」の列は今の課題だけにする。課題の名前を変える前の行が「記録」に残っていても、その列は出さない。
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  const sh = recordSheet();
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  formatColumns(sh);
  let sum = ss.getSheetByName(SUMMARY);
  if (!sum) sum = ss.insertSheet(SUMMARY);
  const current = Object.keys(EXERCISES).map(function (k) { return 'C = \'' + EXERCISES[k] + '\''; }).join(' or ');
  sum.getRange('A1').setFormula(
    '=IFERROR(QUERY(' + SHEET + '!A:D,"select B, min(A) where D = \'完了\' and B is not null and (' + current + ') group by B pivot C",1),"まだ完了の記録がありません")');
  sum.getRange('B:Z').setNumberFormat('yyyy/mm/dd hh:mm:ss');   // QUERY の結果は時刻の書式を引き継がない
}
