/**
 * キット配布記録 — 同期用サーバー（Google Apps Script）
 *
 * 使い方（初回のみ・PCで）
 *  1. https://script.new を開き、このファイルの中身をすべて貼り付けて保存
 *  2. 上部の関数選択で「setup」を選んで「実行」→ Googleの許可画面で許可
 *  3. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *       次のユーザーとして実行：自分 / アクセスできるユーザー：全員 →「デプロイ」
 *     表示される「ウェブアプリのURL」（末尾が /exec）をコピー
 *  4. 関数選択で「showToken」を選んで「実行」→ 実行ログに出る「合言葉」をコピー
 *  5. アプリの「設定」→「同期」に URL と 合言葉 を貼り付けて「接続する」
 *
 * 合言葉を変えたいときは「resetToken」を実行し、各端末で新しい合言葉を入れ直してください。
 * データはこのスクリプトが作るスプレッドシート「キット配布記録データ」に保存されます。
 * URLと合言葉を知っている人は記録を読み書きできるので、他人に渡さないでください。
 */

const SHEET_REC = '記録';
const SHEET_CONF = '設定';
const HEAD = ['id', '日付', '施設', '場所', '製品', '数', 'メモ', '更新日時'];

function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  const id = props.getProperty('SHEET_ID');
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('キット配布記録データ');
    props.setProperty('SHEET_ID', ss.getId());
  }
  let rec = ss.getSheetByName(SHEET_REC);
  if (!rec) {
    rec = ss.getSheets()[0];
    rec.setName(SHEET_REC);
  }
  rec.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  rec.getRange('A:H').setNumberFormat('@'); // 文字のまま保存（日付のずれ防止）
  rec.getRange('F:F').setNumberFormat('0');
  rec.setFrozenRows(1);
  if (!ss.getSheetByName(SHEET_CONF)) ss.insertSheet(SHEET_CONF).getRange('A1').setValue('{}');
  if (!props.getProperty('TOKEN')) props.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  Logger.log('準備できました。スプレッドシート: ' + ss.getUrl());
  Logger.log('次に「デプロイ」→「新しいデプロイ」でウェブアプリとして公開し、そのあと showToken を実行してください。');
}

function showToken() {
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (!token) { Logger.log('先に setup を実行してください。'); return; }
  Logger.log('合言葉（アプリの「設定」→「同期」→「合言葉」に貼り付け。他人に見せないでください）:');
  Logger.log(token);
  Logger.log('URLは「デプロイ」→「デプロイを管理」に表示される、末尾が /exec のものを使ってください（/dev は使えません）。');
}

function resetToken() {
  PropertiesService.getScriptProperties().setProperty('TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  Logger.log('合言葉を作り直しました。古い合言葉は使えなくなりました。');
  showToken();
}

function doGet() {
  return json({ ok: true, app: 'kitlog' });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'bad request' }); }
  const props = PropertiesService.getScriptProperties();
  if (!body || body.token !== props.getProperty('TOKEN')) return json({ ok: false, error: 'unauthorized' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
    const rec = ss.getSheetByName(SHEET_REC);
    const conf = ss.getSheetByName(SHEET_CONF);
    const map = readAll(rec);
    let meta = JSON.parse(conf.getRange('A1').getValue() || '{}');
    let changed = false;

    (body.ops || []).forEach(function (op) {
      if (op.op === 'upsert' && op.rec && op.rec.id) {
        const cur = map.get(op.rec.id);
        if (!cur || String(op.rec.updatedAt || '') >= String(cur.updatedAt || '')) { map.set(op.rec.id, clean(op.rec)); changed = true; }
      } else if (op.op === 'delete' && op.id) {
        if (map.delete(op.id)) changed = true;
      } else if (op.op === 'replaceAll' && Array.isArray(op.recs)) {
        map.clear(); op.recs.forEach(function (r) { if (r.id) map.set(r.id, clean(r)); }); changed = true;
      } else if (op.op === 'meta' && op.meta) {
        meta = op.meta; conf.getRange('A1').setValue(JSON.stringify(meta));
      }
    });

    const recs = Array.from(map.values()).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
    if (changed) writeAll(rec, recs);
    return json({ ok: true, recs: recs, meta: meta, serverTime: new Date().toISOString() });
  } finally {
    lock.releaseLock();
  }
}

function clean(r) {
  return {
    id: String(r.id), date: String(r.date || ''), fac: String(r.fac || ''), loc: String(r.loc || ''),
    prod: String(r.prod || ''), qty: Number(r.qty) || 0, memo: String(r.memo || ''), updatedAt: String(r.updatedAt || '')
  };
}

function readAll(sh) {
  const map = new Map();
  const n = sh.getLastRow() - 1;
  if (n < 1) return map;
  sh.getRange(2, 1, n, HEAD.length).getDisplayValues().forEach(function (v) {
    if (!v[0]) return;
    map.set(v[0], { id: v[0], date: v[1], fac: v[2], loc: v[3], prod: v[4], qty: Number(v[5]) || 0, memo: v[6], updatedAt: v[7] });
  });
  return map;
}

function writeAll(sh, recs) {
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, HEAD.length).clearContent();
  if (!recs.length) return;
  sh.getRange(2, 1, recs.length, HEAD.length).setValues(recs.map(function (r) {
    return [r.id, r.date, r.fac, r.loc, r.prod, r.qty, r.memo, r.updatedAt];
  }));
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
