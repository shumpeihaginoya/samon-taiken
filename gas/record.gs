// 地理的プロファイリング体験（https://shumpeihaginoya.github.io/samon-taiken/）の記録の受け口。
// このスプレッドシートの「拡張機能 → Apps Script」に貼り、エディタで setup を一度実行してから、
// ウェブアプリとして公開する（次のユーザーとして実行：自分、アクセスできるユーザー：全員）。
// ページから届いた記録を、シート「記録」に1件1行で書き足す。シート「まとめ」は、学籍番号ごとに
// 今の各課題（EXERCISES）を最初に終えた時刻と、完了率（学生の画面の一覧に出る全体の進み具合の％）を並べる。
// シート「受け付け」のチェックを外すと一時停止：ページは課題の代わりに「いまは開いていません」と出し、
// 届いた記録も書き込まない。チェックを入れると再開する（どちらも30秒ほどで反映。記録とまとめは消えない）。
// 届くのは学籍番号・課題・できごと（開始／完了／進み具合）・時刻・結果（課題３は書いた回答も）・進み具合の％だけ。

const SHEET = '記録';
const SUMMARY = 'まとめ';
const SWITCH = '受け付け';    // 一時停止のシート：B2 のチェックが入っていれば受け付ける
const HEAD = ['受信時刻', '学籍番号', '課題', 'できごと', '端末の時刻', '結果', '端末', 'ページの版', '記録の番号', '進み具合（%）'];
const EXERCISES = {cpt: '1 犯罪パターン理論', sds: '2 空間分布法', pds: '3 確率距離法'};
const ALL = '全体';           // 進み具合の記録（ex: 'all'）の「課題」
const EVENTS = {start: '開始', done: '完了', progress: '進み具合'};
const ID_RE = /^[0-9A-Z]{5,12}$/;
const MAX_ITEMS = 20;        // 1回に受け取る記録の数
const MAX_PER_MINUTE = 30;   // 1台の端末から1分に受け取る回数
const MAX_RESULT = 1200;     // 結果の文字数（課題３の回答は800字まで）
const OPEN_FOR = 30;         // 受け付けのチェックを読み直す間隔（秒）
const SEEN_FOR = 21600;      // 書いた記録の番号を覚えておく時間（秒、6時間）：送り直された記録を二度書かない
const ROWS = 5000;           // 「記録」に前もって用意して書式をそろえておく行の数

function doPost(e) {
  let out;
  try {
    const body = JSON.parse(e.postData.contents);
    const device = String(body.device || '').slice(0, 40);
    const version = String(body.v || '').slice(0, 20);
    if (!isOpen()) return reply({ok: false, error: 'paused', open: false});
    if (tooMany(device)) return reply({ok: false, error: 'busy'});
    const items = Array.isArray(body.items) ? body.items.slice(0, MAX_ITEMS) : [];
    const now = new Date(), rows = [], keys = [];
    items.forEach(function (it) {
      it = it || {};
      const k = String(it.k || '').slice(0, 60);
      keys.push(k);
      const id = String(it.id || '').toUpperCase();
      const ex = it.type === 'progress' && it.ex === 'all' ? ALL : EXERCISES[it.ex];
      if (!ID_RE.test(id) || !ex || !EVENTS[it.type]) return;   // 形の合わないものは書かない
      const t = Number(it.t);
      // 進み具合の％：学生の画面の一覧に出る全体の％（0〜100、正解・不正解は問わない）。ないときは空欄
      const pct = typeof it.pct === 'number' && it.pct >= 0 && it.pct <= 100 ? Math.round(it.pct) : '';
      rows.push({k: k, values: [now, id, ex, EVENTS[it.type], t > 0 ? new Date(t) : '',
                 String(it.result || '').slice(0, MAX_RESULT), device, version, k, pct]});
    });
    out = {ok: true, keys: keys, written: write(rows)};
  } catch (err) {
    out = {ok: false, error: String((err && err.message) || err)};
  }
  return reply(out);
}

// 記録を「記録」の最後に1行ずつ書き足す。appendRow は1行ずつ確実に最後へ足すので、送信の順番待ち
// （スクリプトの鍵）は使わない：1つの書き込みが止まっても、ほかの送信は待たずに書ける。
// ページは答えが来ないと同じ記録を送り直すので、書いた記録の番号は6時間覚えておき、二度は書かない。
function write(rows) {
  const cache = CacheService.getScriptCache();
  const named = rows.filter(function (r) { return r.k; }).map(function (r) { return 'k:' + r.k; });
  const seen = Object.assign({}, named.length ? cache.getAll(named) : {});
  const fresh = rows.filter(function (r) {
    if (!r.k) return true;
    if (seen['k:' + r.k]) return false;
    seen['k:' + r.k] = '1';            // 同じ番号が1回の送信に2つあっても1行だけ
    return true;
  });
  if (!fresh.length) return 0;
  const sh = recordSheet(), done = {};
  let n = 0;
  try {
    fresh.forEach(function (r) {
      sh.appendRow(r.values); n += 1;
      if (r.k) done['k:' + r.k] = '1';
    });
  } finally {
    if (n) cache.putAll(done, SEEN_FOR);   // 途中で失敗しても、書けた行は二度書かない
  }
  return n;
}

// ページは開いたときに、受け付けているかを尋ねる（一時停止なら、課題の代わりにお知らせを出す）
function doGet() {
  let open = true;
  try { open = isOpen(); } catch (err) { /* 読めないときは受け付けているとみなす */ }
  return reply({ok: true, open: open});
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// 受け付けているか：シート「受け付け」の B2 のチェック（外れていれば一時停止）。シートがなければ受け付ける。
// 送信のたびにシートを読まないよう、30秒覚えておく。
function isOpen() {
  const cache = CacheService.getScriptCache(), c = cache.get('open');
  if (c) return c === '1';
  const sh = book().getSheetByName(SWITCH);
  const open = !sh || sh.getRange('B2').getValue() !== false;
  cache.put('open', open ? '1' : '0', OPEN_FOR);
  return open;
}

// エディタから実行してもよい：受け付けを止める／再開する（「受け付け」のチェックを外す／入れるのと同じで、すぐに反映する）
function pause() { setOpen(false); }
function resume() { setOpen(true); }
function setOpen(open) {
  switchSheet(book()).getRange('B2').setValue(open);
  CacheService.getScriptCache().remove('open');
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
  sh.getRange('J:J').setNumberFormat('0');
}

// シート「受け付け」を作る（あれば、今のチェックをそのまま残す）
function switchSheet(ss) {
  let sh = ss.getSheetByName(SWITCH);
  if (sh) return sh;
  sh = ss.insertSheet(SWITCH);
  sh.getRange('A1').setValue('記録の受け付け').setFontWeight('bold');
  sh.getRange('A2').setValue('受け付ける');
  sh.getRange('B2').insertCheckboxes().setValue(true);
  sh.getRange('A4').setValue('チェックを外すと一時停止します。ページは課題の代わりに「いまは開いていません」と出し、届いた記録も書き込みません。');
  sh.getRange('A5').setValue('チェックを入れると再開します（どちらも30秒ほどで反映）。「記録」と「まとめ」は消えません。');
  return sh;
}

function tooMany(device) {
  if (!device) return false;
  const cache = CacheService.getScriptCache(), key = 'n:' + device;
  const n = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(n), 60);
  return n > MAX_PER_MINUTE;
}

// エディタで一度だけ実行する：このスプレッドシートの番号を覚え、シート「記録」「まとめ」「受け付け」を作る
// （受け口を直したときにもう一度実行すると、見出しと書式と「まとめ」の式をそろえ直す。記録と受け付けの設定は消さない）。
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  const sh = recordSheet();
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  if (sh.getMaxRows() < ROWS) sh.insertRowsAfter(sh.getMaxRows(), ROWS - sh.getMaxRows());
  formatColumns(sh);
  let sum = ss.getSheetByName(SUMMARY);
  if (!sum) sum = ss.insertSheet(SUMMARY);
  summarySheet(sum);
  switchSheet(ss);
  CacheService.getScriptCache().remove('open');
}

// 「まとめ」：今の課題の記録がある学籍番号ごとに、各課題を最初に終えた時刻と、完了率（%）を並べる。
// 列は今の課題だけ（課題の名前を変える前の行が「記録」に残っていても、その列は出さない）。
// 完了率は、その学籍番号の記録の「進み具合（%）」の最大（学生の画面の一覧に出る全体の％。正解・不正解は問わない）。
function summarySheet(sum) {
  const names = Object.keys(EXERCISES).map(function (k) { return EXERCISES[k]; });
  const cols = names.length + 2;
  sum.getRange(1, 1, sum.getMaxRows(), cols).clearContent();
  sum.getRange(1, 1, 1, cols).setValues([['学籍番号'].concat(names, ['完了率（%）'])]).setFontWeight('bold');
  sum.setFrozenRows(1);
  const known = '{' + names.concat([ALL]).map(function (n) { return '"' + n + '"'; }).join(',') + '}';
  sum.getRange(2, 1).setFormula('=IFERROR(SORT(UNIQUE(FILTER(' + SHEET + '!B2:B,' + SHEET + '!B2:B<>"",' +
    'ISNUMBER(MATCH(' + SHEET + '!C2:C,' + known + ',0))))),"")');
  names.forEach(function (n, j) {
    sum.getRange(2, j + 2).setFormula('=ARRAYFORMULA(IF(A2:A="","",IFERROR(VLOOKUP(A2:A,QUERY(' + SHEET +
      '!A:D,"select B, min(A) where D = \'完了\' and C = \'' + n + '\' and B is not null group by B",1),2,FALSE),"")))');
  });
  sum.getRange(2, cols).setFormula('=ARRAYFORMULA(IF(A2:A="","",IFERROR(VLOOKUP(A2:A,QUERY(' + SHEET +
    '!B:J,"select B, max(J) where B is not null and J is not null group by B",1),2,FALSE),"")))');
  sum.getRange(2, 2, sum.getMaxRows() - 1, names.length).setNumberFormat('yyyy/mm/dd hh:mm:ss');
  sum.getRange(2, cols, sum.getMaxRows() - 1, 1).setNumberFormat('0');
}
