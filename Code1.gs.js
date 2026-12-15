// 訪問履歴マップ（Apps Script版 / PWA API対応）
// データはスプレッドシートの「データ」シート、権限・合言葉は「設定」シートに置く。
const SHEET_DATA = 'データ', SHEET_CONF = '設定', CHUNK = 40000;
const COLS = ['areas', 'pins', 'records'];

// 最初に1回だけ、エディタで実行する（既存データには上書きせず、PWA用の合言葉欄を追加する）
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  let d = ss.getSheetByName(SHEET_DATA) || ss.insertSheet(SHEET_DATA);
  d.getRange('A:D').setNumberFormat('@');
  if (!d.getRange('A1').getValue()) {
    d.getRange(1, 1, 1, 4).setValues([['種類', 'ID', '番号', '内容']]);
  }
  let c = ss.getSheetByName(SHEET_CONF) || ss.insertSheet(SHEET_CONF);
  c.getRange('A:B').setNumberFormat('@');
  c.getRange('F:H').setNumberFormat('@');
  if (!c.getRange('A1').getValue()) {
    c.getRange(1, 1, 1, 2).setValues([['管理者（メールアドレス）', '閲覧のみ（メールアドレス）']]);
  }
  c.getRange('D1').setValue('更新番号');
  if (!c.getRange('D2').getValue()) c.getRange('D2').setValue(1);

  // PWA用：共通の合言葉（F2:管理者、G2:一般、H2:閲覧のみ）
  c.getRange(1, 6, 1, 3).setValues([['管理者用合言葉', '一般用合言葉', '閲覧用合言葉']]);
  if (!c.getRange('F2').getValue()) c.getRange('F2').setValue('admin1234');
  if (!c.getRange('G2').getValue()) c.getRange('G2').setValue('user1234');
  if (!c.getRange('H2').getValue()) c.getRange('H2').setValue('view1234');

  const me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (me && !c.getRange('A2').getValue()) c.getRange('A2').setValue(me);
  return '初期設定が終わりました。設定シートのF2〜H2で合言葉を変更してください。';
}

function doGet() {
  try {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('訪問履歴マップ')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (e) {
    return ContentService.createTextOutput('訪問履歴マップ API 稼働中');
  }
}

// PWA（外部サーバー）からの通信を受け取る窓口
function doPost(e) {
  const out = obj => ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const ss = ss_();
    const me = authByPass_(ss, body.pass, body.name);
    if (!me) return out({ ok: false, authError: true, error: '合言葉が違います' });
    if (body.action === 'getAll') {
      const ver = body.ver == null ? -1 : Number(body.ver);
      return out(Object.assign({ ok: true }, getAllCore_(ss, me, ver)));
    }
    if (body.action === 'saveBatch') {
      return out(Object.assign({ ok: true }, saveBatchCore_(ss, me, body.ops || [])));
    }
    return out({ ok: false, error: '不明なリクエストです' });
  } catch (err) {
    return out({ ok: false, error: (err && err.message) ? err.message : String(err) });
  }
}

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (!id) throw new Error('初期設定（setup）が済んでいません');
  return SpreadsheetApp.openById(id);
}

// 合言葉で権限を判定（設定シートの F2:管理者 / G2:一般 / H2:閲覧のみ）
function authByPass_(ss, pass, name) {
  const p = String(pass || '').trim();
  if (!p) return null;
  const c = ss.getSheetByName(SHEET_CONF);
  const vals = c.getRange(2, 6, 1, 3).getValues()[0].map(v => String(v || '').trim());
  const adminPass = vals[0], genPass = vals[1], viewPass = vals[2];
  let role = '';
  if (adminPass && p === adminPass) role = 'admin';
  else if (genPass && p === genPass) role = 'general';
  else if (viewPass && p === viewPass) role = 'viewer';
  if (!role) return null;
  const who = String(name || '').trim().slice(0, 30) || '名前未設定';
  return { email: who, role: role };
}

function who_(ss) {
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  const c = ss.getSheetByName(SHEET_CONF);
  const n = Math.max(c.getLastRow() - 1, 0);
  const list = col => n ? c.getRange(2, col, n, 1).getValues().map(r => String(r[0]).trim().toLowerCase()).filter(Boolean) : [];
  const admins = list(1), viewers = list(2);
  if (!admins.length) throw new Error('管理者が未設定です（設定シートのA2に入れてください）');
  let role = 'general';
  if (!email) role = 'viewer';
  else if (admins.indexOf(email) >= 0) role = 'admin';
  else if (viewers.indexOf(email) >= 0) role = 'viewer';
  return { email: email, role: role };
}

function getVer_(ss) { return Number(ss.getSheetByName(SHEET_CONF).getRange('D2').getValue()) || 1; }

const TYPE_JA = { met: '会えた', abs: '会えなかった', post: 'ポスティング', vac: '空き家', ref: '訪問拒否', nv: '訪問不要' };
function sum_(j) {
  try {
    const o = JSON.parse(j);
    if (o.rec) { const r = o.rec; return '部屋' + r.r + ' ' + (TYPE_JA[r.t] || r.t) + ' ' + r.d + (r.m ? ' ' + String(r.m).slice(0, 20) : ''); }
    if (o.pin) return o.pin.name + '（部屋' + (o.pin.rooms || []).length + '）';
    if (o.area) return o.area.name;
  } catch (e) {}
  return '';
}

// 毎日、自動で呼ばれる：スプレッドシートのコピーを、持ち主のドライブに残す（トリガーで設定）
function backup() {
  const ss = ss_();
  const d = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  ss.copy(ss.getName() + ' バックアップ ' + d);
}

function log_(ss, rows) {
  try {
    if (!rows.length) return;
    const lg = ss.getSheetByName('操作ログ') || ss.insertSheet('操作ログ');
    if (lg.getLastRow() < 1) lg.getRange(1, 1, 1, 6).setValues([['日時', '名前/メール', '操作', '種類', 'ID', '内容']]);
    const start = lg.getLastRow() + 1;
    lg.getRange(start, 1, rows.length, 6).setValues(rows);
    const n = lg.getLastRow();
    if (n > 3500) lg.deleteRows(2, n - 3000);
  } catch (e) {}
}

function getAll(ver) {
  const ss = ss_(), me = who_(ss);
  return getAllCore_(ss, me, ver);
}

function getAllCore_(ss, me, ver) {
  const cur = getVer_(ss);
  if (ver === cur) return { same: true, ver: cur, role: me.role, email: me.email };
  const sh = ss.getSheetByName(SHEET_DATA), n = Math.max(sh.getLastRow() - 1, 0);
  const vals = n ? sh.getRange(2, 1, n, 4).getValues() : [];
  const m = {}, order = [];
  vals.forEach(r => {
    const k = r[0] + '|' + r[1];
    if (!m[k]) { m[k] = { c: r[0], id: r[1], parts: [] }; order.push(k); }
    m[k].parts.push([Number(r[2]), String(r[3])]);
  });
  const rows = order.map(k => ({
    c: m[k].c, id: m[k].id,
    j: m[k].parts.sort((a, b) => a[0] - b[0]).map(p => p[1]).join('')
  }));
  return { ver: cur, role: me.role, email: me.email, rows: rows };
}

function saveBatch(ops) {
  const ss = ss_(), me = who_(ss);
  return saveBatchCore_(ss, me, ops);
}

function saveBatchCore_(ss, me, ops) {
  const last = {};
  ops.forEach(o => { last[o.c + '|' + o.id] = o; });
  const list = Object.keys(last).map(k => last[k]);
  list.forEach(o => {
    if (COLS.indexOf(o.c) < 0) throw new Error('不正な種類です');
    const ok = me.role === 'admin' || (me.role === 'general' && o.c === 'records');
    if (!ok) throw new Error(me.role === 'viewer' ? '閲覧のみの権限です' : '管理者だけができる操作です');
  });
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = ss.getSheetByName(SHEET_DATA);
    const n = Math.max(sh.getLastRow() - 1, 0);
    const idv = n ? sh.getRange(2, 1, n, 2).getValues() : [];
    const idx = {};
    idv.forEach((r, i) => { (idx[r[0] + '|' + r[1]] = idx[r[0] + '|' + r[1]] || []).push(i + 2); });
    const add = [], del = [], logs = [], now = new Date();
    list.forEach(o => {
      const ex = idx[o.c + '|' + o.id] || [];
      if (o.op === 'del') {
        let old = '';
        if (ex.length && o.c !== 'areas') { try { old = String(sh.getRange(ex[0], 4).getValue()); } catch (e) {} }
        logs.push([now, me.email, '削除', o.c, o.id, sum_(old)]);
        ex.forEach(x => del.push(x));
        return;
      }
      logs.push([now, me.email, '保存', o.c, o.id, sum_(String(o.j || ''))]);
      const j = String(o.j || ''), parts = [];
      for (let p = 0; p < j.length || p === 0; p += CHUNK) parts.push(j.substr(p, CHUNK));
      parts.forEach((txt, i) => {
        if (i < ex.length) sh.getRange(ex[i], 1, 1, 4).setValues([[o.c, o.id, i, txt]]);
        else add.push([o.c, o.id, i, txt]);
      });
      for (let i = parts.length; i < ex.length; i++) del.push(ex[i]);
    });
    del.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
    if (add.length) {
      const start = sh.getLastRow() + 1, need = start + add.length - 1;
      if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
      sh.getRange(start, 1, add.length, 4).setValues(add);
    }
    log_(ss, logs);
    const ver = getVer_(ss) + 1;
    ss.getSheetByName(SHEET_CONF).getRange('D2').setValue(ver);
    SpreadsheetApp.flush();
    return { ver: ver };
  } finally { lock.releaseLock(); }
}