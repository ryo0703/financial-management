/**
 * 資金管理 ⇄ スプレッドシート 中継（Google Apps Script）
 *
 * 置き方
 *   1. このスプレッドシートで「拡張機能」→「Apps Script」を開き、このコードを全部貼りつけて保存する
 *   2. 上の関数の選択で「setup」を選んで「実行」→ 権限を許可する（シートと集計の式ができる）
 *   3. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *        次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 *   4. 表示された「ウェブアプリのURL」（…/exec で終わる）を、資金管理アプリの設定に入れる
 *
 * 注意：URLを知っている人は誰でも読み書きできます。URLは公開リポジトリやSNSに書かないでください。
 *
 * しくみ
 *   ・アプリは、前回からの差分（追加・変更・削除）だけを送り、最新の全データを受け取る
 *   ・ウィジェットは「記録」シートに行を足すだけ（取り消しは、金額をマイナスにした行を足す）
 *   ・口座の残高は「基準額 ＋ 記録の合計」を式で出すので、どちらが書いても数字がずれない
 *   ・ウィジェットが足した「予定の支払い」「取り消し」の行は、ここで片づける（アプリが同期したときと、1時間ごと）
 */

const TZ = 'Asia/Tokyo';
const ACC = { name: '口座', head: ['id', '名前', '基準額', '順番', '削除', '更新', '残高'], fmt: ['@', '@', '0', '0', '@', '0', '0'] };
const PLAN = { name: '予定', head: ['id', '種類', '名前', '金額', '日付', '毎月', '日', 'メモ', '口座', '削除', '更新'], fmt: ['@', '@', '@', '0', '@', '@', '0', '@', '@', '@', '0'] };
const REC = { name: '記録', head: ['id', '時刻', '日付', '種類', '金額', '口座', '移動元', '移動先', 'カテゴリ', 'メモ', '月', '予定ID', '取消ID'], fmt: ['@', '0', '@', '@', '0', '@', '@', '@', '@', '@', '@', '@', '@'] };
const SUM = { name: '集計' };
const KINDS = ['out', 'in', 'move', 'adj'];

/* ===== はじめに1回だけ実行 ===== */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  ss.setRecalculationInterval(SpreadsheetApp.RecalculationInterval.HOUR);
  prep_(ss, ACC, 200);
  prep_(ss, PLAN, 500);
  prep_(ss, REC, 5000);
  const sum = ss.getSheetByName(SUM.name) || ss.insertSheet(SUM.name);
  sum.getRange('A1:B3').setValues([
    ['今月の支出', `=SUMIFS('${REC.name}'!E:E,'${REC.name}'!D:D,"out",'${REC.name}'!K:K,TEXT(TODAY(),"yyyy-mm"))`],
    ['今月の収入', `=SUMIFS('${REC.name}'!E:E,'${REC.name}'!D:D,"in",'${REC.name}'!K:K,TEXT(TODAY(),"yyyy-mm"))`],
    ['今日', '=TEXT(TODAY(),"yyyy-mm-dd")'],
  ]);
  sum.getRange('B1:B2').setNumberFormat('0');
  // 最初からある空のシートは消す
  ss.getSheets().forEach((sh) => {
    if ([ACC.name, PLAN.name, REC.name, SUM.name].indexOf(sh.getName()) < 0 && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });
  // 1時間ごとの片づけ
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'tidyHourly').forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('tidyHourly').timeBased().everyHours(1).create();
  formulas_(ss);
  SpreadsheetApp.flush();
  Logger.log('準備ができました。次は「デプロイ」→「新しいデプロイ」でウェブアプリにしてください。');
}

function prep_(ss, def, rows) {
  const sh = ss.getSheetByName(def.name) || ss.insertSheet(def.name);
  sh.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  def.fmt.forEach((f, i) => sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1).setNumberFormat(f));
}

/* ===== 受け口 ===== */
function doGet() {
  return out_({ ok: true, app: 'shikin-kanri' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (_) {
    return out_({ ok: false, error: 'busy' });
  }
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss.getSheetByName(REC.name)) return out_({ ok: false, error: 'setup を先に実行してください' });
    tidy_(ss);
    if (req.changes) apply_(ss, req.changes);
    formulas_(ss);
    SpreadsheetApp.flush();
    return out_({ ok: true, app: 'shikin-kanri', state: state_(ss), at: Date.now() });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    lock.releaseLock();
  }
}

function tidyHourly() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    tidy_(ss);
    formulas_(ss);
  } finally {
    lock.releaseLock();
  }
}

const out_ = (o) => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

/* ===== 値の読み書き ===== */
const p2 = (n) => (n < 10 ? '0' : '') + n;
function txt_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v == null ? '' : String(v).trim();
}
function month_(v) {
  return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM') : txt_(v);
}
function num_(v) {
  if (typeof v === 'number') return Math.round(v);
  const s = String(v == null ? '' : v).replace(/[^0-9.\-]/g, '');
  const n = Math.round(Number(s));
  return isFinite(n) ? n : 0;
}
const today_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const uid_ = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

/** データのある行だけを {row, r} で返す（行番号は2から） */
function rows_(sh, width) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, width).getValues()
    .map((r, i) => ({ row: i + 2, r }))
    .filter((x) => txt_(x.r[0]) !== '');
}

/** 行をまとめて書く。文字の列は書く前に「書式なしテキスト」にして、日付などに化けないようにする */
function write_(sh, def, row, values) {
  const rng = sh.getRange(row, 1, values.length, def.head.length);
  rng.setNumberFormats(values.map(() => def.fmt));
  rng.setValues(values);
}
function appendRows_(sh, def, values) {
  if (!values.length) return;
  const at = Math.max(sh.getLastRow(), 1) + 1;
  const need = at + values.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 100);
  write_(sh, def, at, values);
}

/* ===== 片づけ：ウィジェットが足した「取り消し」と「予定の支払い」 ===== */
function nextMonth_(s, day) {
  let y = +s.slice(0, 4), m = +s.slice(5, 7) + 1;
  if (m > 12) { m = 1; y += 1; }
  const leap = y % 4 === 0 && (y % 100 !== 0 || y % 400 === 0);
  const dim = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1];
  return `${y}-${p2(m)}-${p2(Math.min(day || +s.slice(8, 10), dim))}`;
}
function nextOccurrence_(date, day, today) {
  let n = nextMonth_(date, day), guard = 0;
  while (n < today && guard++ < 36) n = nextMonth_(n, day);
  return n;
}

function tidy_(ss) {
  const rs = ss.getSheetByName(REC.name), ps = ss.getSheetByName(PLAN.name);
  const recs = rows_(rs, REC.head.length);
  if (!recs.length) return;
  const byId = {};
  recs.forEach((x) => { byId[txt_(x.r[0])] = x; });
  const del = {};
  // 取り消し：取り消しの行と、取り消された行を両方消す（金額は打ち消し合っているので残高は変わらない）
  recs.forEach((x) => {
    const target = txt_(x.r[12]);
    if (!target) return;
    del[x.row] = true;
    const o = byId[target];
    if (o && !txt_(o.r[12])) del[o.row] = true;
  });
  // 予定の支払い：予定を消し、毎月の予定なら次の分を足す
  const today = today_();
  let plans = null;
  const newPlans = [];
  recs.forEach((x) => {
    if (del[x.row]) return;
    const pid = txt_(x.r[11]);
    if (!pid) return;
    plans = plans || rows_(ps, PLAN.head.length);
    const p = plans.find((y) => txt_(y.r[0]) === pid);
    if (p && txt_(p.r[9]) !== '1') {
      p.r[9] = '1';
      ps.getRange(p.row, 10, 1, 2).setValues([['1', Date.now()]]);
      const date = txt_(p.r[4]);
      if (txt_(p.r[5]) === '1' && /^\d{4}-\d{2}-\d{2}$/.test(date)) {
        const day = num_(p.r[6]) || +date.slice(8, 10);
        newPlans.push([uid_(), txt_(p.r[1]), txt_(p.r[2]), num_(p.r[3]), nextOccurrence_(date, day, today), '1', day, txt_(p.r[7]), txt_(x.r[5]), '', Date.now()]);
      }
    }
    rs.getRange(x.row, 12).setValue('');
  });
  appendRows_(ps, PLAN, newPlans);
  Object.keys(del).map(Number).sort((a, b) => b - a).forEach((r) => rs.deleteRow(r));
}

/* ===== アプリから届いた差分を書く ===== */
function apply_(ss, ch) {
  const now = Date.now();
  const as = ss.getSheetByName(ACC.name), ps = ss.getSheetByName(PLAN.name), rs = ss.getSheetByName(REC.name);

  // 口座：削除は「削除=1」の印（アプリが元に戻したら印を消す）
  if (ch.accounts) {
    const rows = rows_(as, ACC.head.length), at = {};
    rows.forEach((x) => { at[txt_(x.r[0])] = x.row; });
    const add = [];
    (ch.accounts.upsert || []).forEach((a) => {
      const v = [String(a.id), String(a.label || ''), num_(a.base), num_(a.order), '', now, ''];
      if (at[a.id]) write_(as, ACC, at[a.id], [v]); else add.push(v);
    });
    appendRows_(as, ACC, add);
    (ch.accounts.remove || []).forEach((id) => { if (at[id]) as.getRange(at[id], 5, 1, 2).setValues([['1', now]]); });
  }

  // 予定：ウィジェットで払い済みになった予定は、アプリの古い内容で生き返らせない
  if (ch.plans) {
    const rows = rows_(ps, PLAN.head.length), at = {};
    rows.forEach((x) => { at[txt_(x.r[0])] = x; });
    const add = [];
    (ch.plans.upsert || []).forEach((p) => {
      const v = [String(p.id), p.kind === 'in' ? 'in' : 'out', String(p.label || ''), num_(p.amount), String(p.date || ''), p.repeat ? '1' : '', num_(p.day), String(p.memo || ''), String(p.acc || ''), '', now];
      const x = at[p.id];
      if (!x) add.push(v);
      else if (txt_(x.r[9]) !== '1') write_(ps, PLAN, x.row, [v]);
    });
    appendRows_(ps, PLAN, add);
    (ch.plans.remove || []).forEach((id) => { const x = at[id]; if (x) ps.getRange(x.row, 10, 1, 2).setValues([['1', now]]); });
  }

  // 記録：追加・上書き・削除
  if (ch.records) {
    const rows = rows_(rs, REC.head.length), at = {};
    rows.forEach((x) => { at[txt_(x.r[0])] = x; });
    const add = [];
    (ch.records.upsert || []).forEach((h) => {
      if (KINDS.indexOf(h.kind) < 0 || !/^\d{4}-\d{2}-\d{2}$/.test(String(h.date))) return;
      const v = [String(h.id), num_(h.ts), String(h.date), h.kind, num_(h.amount), String(h.acc || ''), String(h.from || ''), String(h.to || ''), String(h.cat || ''), String(h.memo || ''), String(h.date).slice(0, 7), '', ''];
      const x = at[h.id];
      if (x) { v[11] = txt_(x.r[11]); v[12] = txt_(x.r[12]); write_(rs, REC, x.row, [v]); } else add.push(v);
    });
    appendRows_(rs, REC, add);
    (ch.records.remove || []).map((id) => at[id] && at[id].row).filter(Boolean).sort((a, b) => b - a).forEach((r) => rs.deleteRow(r));
  }
}

/* ===== 口座の残高の式（基準額 ＋ 記録の合計） ===== */
function formulas_(ss) {
  const as = ss.getSheetByName(ACC.name);
  const last = as.getLastRow();
  if (last < 2) return;
  const R = `'${REC.name}'!`;
  const f = [];
  for (let i = 2; i <= last; i++) {
    const s = (kind, col) => `SUMIFS(${R}$E:$E,${R}$D:$D,"${kind}",${R}$${col}:$${col},$A${i})`;
    f.push([`=IF($A${i}="","",$C${i}-${s('out', 'F')}+${s('in', 'F')}+${s('adj', 'F')}-${s('move', 'G')}+${s('move', 'H')})`]);
  }
  as.getRange(2, 7, f.length, 1).setFormulas(f);
}

/* ===== 最新の全データ ===== */
function state_(ss) {
  const accounts = rows_(ss.getSheetByName(ACC.name), ACC.head.length)
    .filter((x) => txt_(x.r[4]) !== '1')
    .map((x) => ({ id: txt_(x.r[0]), label: txt_(x.r[1]), base: num_(x.r[2]), order: num_(x.r[3]) }));
  const plans = rows_(ss.getSheetByName(PLAN.name), PLAN.head.length)
    .filter((x) => txt_(x.r[9]) !== '1')
    .map((x) => ({ id: txt_(x.r[0]), kind: txt_(x.r[1]) === 'in' ? 'in' : 'out', label: txt_(x.r[2]), amount: num_(x.r[3]), date: txt_(x.r[4]), repeat: txt_(x.r[5]) === '1', day: num_(x.r[6]), memo: txt_(x.r[7]), acc: txt_(x.r[8]) }));
  const records = rows_(ss.getSheetByName(REC.name), REC.head.length)
    .map((x) => ({ id: txt_(x.r[0]), ts: num_(x.r[1]), date: txt_(x.r[2]), kind: txt_(x.r[3]), amount: num_(x.r[4]), acc: txt_(x.r[5]), from: txt_(x.r[6]), to: txt_(x.r[7]), cat: txt_(x.r[8]), memo: txt_(x.r[9]) }))
    .filter((h) => KINDS.indexOf(h.kind) >= 0 && /^\d{4}-\d{2}-\d{2}$/.test(h.date));
  return { accounts, plans, records };
}
