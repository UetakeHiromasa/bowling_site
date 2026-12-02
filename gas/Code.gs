/**
 * ボウリング大会 参加登録・スコア管理 API（Google Apps Script）
 *
 * GitHub Pages のページから POST（本文は JSON 文字列、Content-Type: text/plain）で呼ばれます。
 * データはこのスクリプトを紐付けたスプレッドシートに保存します。
 *   - シート「参加者」  : 1行1人（id, token, 名前, 最高スコア, レベル, チーム, ハンデ, 登録日時, 更新日時）
 *   - シート「大会データ」: A1 に設定・レーン・スコアを JSON で保存
 *   - シート「結果」    : 幹事ページで保存するたびに最新の順位表を書き出し（見る用）
 *
 * 幹事パスワードは「プロジェクトの設定 → スクリプト プロパティ」に ADMIN_PASSWORD として登録します。
 */

const SHEET_PLAYERS = '参加者';
const SHEET_STATE = '大会データ';
const SHEET_RESULT = '結果';
const HEADERS = ['id', 'token', '名前', '最高スコア', 'レベル', 'チーム', 'ハンデ', '登録日時', '更新日時'];
const KEYS = ['id', 'token', 'name', 'best', 'level', 'team', 'hd', 'createdAt', 'updatedAt'];
const MAX_PLAYERS = 300;
const MODES = ['random', 'mix', 'team', 'skill'];
const DEFAULT_STATE = {
  title: '研究室ボウリング大会', open: true, games: 3, laneCount: 3, laneStart: 1,
  mode: 'skill', lanes: [], scores: {},
};

/* ---------- 最初に一度だけ手動で実行 ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_PLAYERS) || ss.insertSheet(SHEET_PLAYERS);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.getRange('A:C').setNumberFormat('@'); // id・token・名前は文字列として保存（日付などへの自動変換を防ぐ）
  sh.getRange('F:F').setNumberFormat('@');
  sh.setFrozenRows(1);
  sh.hideColumns(2); // token 列は見えなくしておく
  let st = ss.getSheetByName(SHEET_STATE) || ss.insertSheet(SHEET_STATE);
  st.getRange('A1').setNumberFormat('@');
  if (!st.getRange('A1').getValue()) st.getRange('A1').setValue(JSON.stringify(DEFAULT_STATE));
  st.getRange('A2').setValue('↑ このセルはサイトが使うデータです。手で書き換えないでください。');
  ss.getSheetByName(SHEET_RESULT) || ss.insertSheet(SHEET_RESULT);
  const first = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (first && ss.getSheets().length > 1 && first.getLastRow() === 0) ss.deleteSheet(first);
  if (!PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD')) {
    Logger.log('⚠ スクリプト プロパティ ADMIN_PASSWORD を設定してください');
  }
  Logger.log('準備できました');
}

/* ---------- 入口 ---------- */
function doGet() {
  return json_({ ok: true, message: 'ボウリング大会 API は動いています' });
}

function doPost(e) {
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return fail_(400, 'リクエストの形式が正しくありません'); }
  const action = String(req.action || '');
  try {
    if (action === 'players') return json_(publicPlayers_());
    if (action === 'myEntry') return json_(myEntry_(req));
    if (action === 'register' || action === 'withdraw') return withLock_(() => (action === 'register' ? register_(req) : withdraw_(req)));
    if (action.indexOf('admin.') === 0) {
      const err = checkAdmin_(req.key);
      if (err) return fail_(401, err);
      if (action === 'admin.get') return json_({ ok: true, state: getState_(), players: listPlayers_().map(withoutToken_) });
      return withLock_(() => admin_(action.slice(6), req));
    }
    return fail_(400, '不明な操作です');
  } catch (err) {
    if (err && err.status) return fail_(err.status, err.message);
    console.error(err);
    return fail_(500, 'サーバーでエラーが起きました');
  }
}

/* ---------- 参加者向け ---------- */
function publicPlayers_() {
  const st = getState_();
  const ps = listPlayers_();
  return { ok: true, title: st.title, open: st.open, count: ps.length, names: ps.map((p) => p.name) };
}

function own_(id, token) {
  if (!id || !token) return null;
  const p = listPlayers_().filter((x) => x.id === String(id))[0];
  return p && p.token === String(token) ? p : null;
}

function myEntry_(req) {
  const p = own_(req.id, req.token);
  if (!p) throw status_(404, '登録が見つかりません');
  return { ok: true, player: withoutToken_(p) };
}

function register_(req) {
  const st = getState_();
  if (!st.open) throw status_(403, '受付は締め切られました。幹事に連絡してください');
  const v = validateEntry_(req);
  const all = listPlayers_();
  if (req.id) {
    const p = own_(req.id, req.token);
    if (!p) throw status_(404, '登録が見つかりません。もう一度登録してください');
    if (all.some((x) => x.id !== p.id && sameName_(x.name, v.name))) throw status_(409, '同じ名前の人がすでに登録しています');
    const upd = Object.assign({}, p, v, { updatedAt: Date.now() });
    putPlayer_(upd);
    return { ok: true, id: upd.id, token: upd.token, player: withoutToken_(upd) };
  }
  if (all.length >= MAX_PLAYERS) throw status_(403, '定員に達しました');
  if (all.some((x) => sameName_(x.name, v.name))) throw status_(409, '同じ名前の人がすでに登録しています。別の表記（フルネームなど）にしてください');
  const p = Object.assign({ id: newId_(), token: Utilities.getUuid(), team: '', hd: 0, createdAt: Date.now(), updatedAt: '' }, v);
  putPlayer_(p);
  return { ok: true, id: p.id, token: p.token, player: withoutToken_(p) };
}

function withdraw_(req) {
  if (!getState_().open) throw status_(403, '受付は締め切られました。取り消しは幹事に連絡してください');
  const p = own_(req.id, req.token);
  if (!p) throw status_(404, '登録が見つかりません');
  delPlayer_(p.id);
  return { ok: true };
}

/* ---------- 幹事向け ---------- */
function admin_(op, req) {
  if (op === 'saveState') {
    const ids = {};
    listPlayers_().forEach((p) => (ids[p.id] = true));
    const st = sanitizeState_(req.state || {}, ids);
    setState_(st);
    writeResults_(st);
    return { ok: true, state: st };
  }
  if (op === 'updatePlayer') {
    const p = listPlayers_().filter((x) => x.id === String(req.id))[0];
    if (!p) throw status_(404, '参加者が見つかりません');
    const upd = applyPatch_(p, req.patch || {});
    putPlayer_(upd);
    return { ok: true, player: withoutToken_(upd) };
  }
  if (op === 'deletePlayer') {
    delPlayer_(String(req.id));
    return { ok: true };
  }
  if (op === 'addPlayers') {
    const list = Array.isArray(req.players) ? req.players.slice(0, 200) : [];
    const existing = listPlayers_();
    const added = [], skipped = [];
    let t = Date.now();
    list.forEach((x) => {
      const name = cleanText_(x.name, 30);
      if (!name) return;
      if (existing.concat(added).some((e) => sameName_(e.name, name))) { skipped.push(name); return; }
      const p = applyPatch_({ id: newId_(), token: Utilities.getUuid(), name: name, best: 0, level: 1, team: '', hd: 0, createdAt: t++, updatedAt: '' }, x);
      putPlayer_(p);
      added.push(p);
    });
    return { ok: true, added: added.map(withoutToken_), skipped: skipped };
  }
  if (op === 'reset') {
    const sh = sheet_(SHEET_PLAYERS);
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    setState_(DEFAULT_STATE);
    sheet_(SHEET_RESULT).clear();
    return { ok: true };
  }
  throw status_(400, '不明な操作です');
}

function checkAdmin_(key) {
  const pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pw) return 'ADMIN_PASSWORD が設定されていません（スクリプト プロパティに追加してください）';
  if (String(key || '') !== pw) {
    Utilities.sleep(800); // 総当たり対策で少し待つ
    return 'パスワードが違います';
  }
  return null;
}

/* ---------- シート読み書き ---------- */
function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw status_(500, 'シート「' + name + '」がありません。setup を実行してください');
  return sh;
}

function listPlayers_() {
  const sh = sheet_(SHEET_PLAYERS);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, KEYS.length).getValues()
    .filter((r) => r[0])
    .map((r) => {
      const o = {};
      KEYS.forEach((k, i) => (o[k] = r[i]));
      o.id = String(o.id); o.token = String(o.token); o.name = String(o.name); o.team = String(o.team || '');
      o.best = Number(o.best) || 0; o.level = Number(o.level) || 1; o.hd = Number(o.hd) || 0;
      o.createdAt = o.createdAt instanceof Date ? o.createdAt.getTime() : Number(o.createdAt) || 0;
      o.updatedAt = o.updatedAt instanceof Date ? o.updatedAt.getTime() : Number(o.updatedAt) || 0;
      return o;
    })
    .sort((a, b) => a.createdAt - b.createdAt);
}

function rowOf_(id) {
  const sh = sheet_(SHEET_PLAYERS);
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return -1;
}

function putPlayer_(p) {
  const sh = sheet_(SHEET_PLAYERS);
  const row = KEYS.map((k) => (k === 'createdAt' || k === 'updatedAt') ? (p[k] ? new Date(p[k]) : '') : (p[k] == null ? '' : p[k]));
  const r = rowOf_(p.id);
  if (r > 0) sh.getRange(r, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function delPlayer_(id) {
  const r = rowOf_(id);
  if (r > 0) sheet_(SHEET_PLAYERS).deleteRow(r);
}

function getState_() {
  const raw = sheet_(SHEET_STATE).getRange('A1').getValue();
  let s = {};
  try { s = raw ? JSON.parse(raw) : {}; } catch (e) { s = {}; }
  return Object.assign({}, DEFAULT_STATE, s);
}

function setState_(s) {
  sheet_(SHEET_STATE).getRange('A1').setValue(JSON.stringify(s));
}

// 見る用の順位表をシート「結果」に書き出す
function writeResults_(st) {
  const sh = sheet_(SHEET_RESULT);
  const g = st.games;
  const rows = listPlayers_().map((p) => {
    const v = (st.scores[p.id] || []).slice(0, g).filter((x) => x !== '' && x != null).map(Number);
    const raw = v.reduce((a, b) => a + b, 0);
    const total = raw + (p.hd || 0) * v.length;
    const games = [];
    for (let i = 0; i < g; i++) games.push(st.scores[p.id] && st.scores[p.id][i] !== undefined ? st.scores[p.id][i] : '');
    return { p: p, n: v.length, total: total, avg: v.length ? Math.round(raw / v.length * 10) / 10 : '', high: v.length ? Math.max.apply(null, v) : '', games: games };
  }).sort((a, b) => b.total - a.total || (b.high || 0) - (a.high || 0));
  let rank = 0, prev = null;
  const out = rows.map((x, i) => {
    if (x.total !== prev) { rank = i + 1; prev = x.total; }
    return [x.n ? rank : '', x.p.name, x.p.team, x.p.level, x.p.best].concat(x.games, [x.p.hd || '', x.n ? x.total : '', x.avg, x.high]);
  });
  const head = ['順位', '名前', 'チーム', 'レベル', '最高(登録)'];
  for (let i = 1; i <= g; i++) head.push(i + 'G');
  head.push('ハンデ', '合計', '平均', 'ハイゲーム');
  sh.clear();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (out.length) sh.getRange(2, 1, out.length, head.length).setValues(out);
  sh.getRange(1, head.length + 2).setValue('更新: ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'M/d HH:mm:ss'));
}

/* ---------- 入力チェックなど ---------- */
function validateEntry_(b) {
  const name = cleanText_(b.name, 30);
  const best = int_(b.best, 0, 300);
  const level = int_(b.level, 1, 10);
  if (!name) throw status_(400, '名前を入力してください');
  if (best == null) throw status_(400, '最高スコアは 0〜300 の整数で入力してください');
  if (level == null) throw status_(400, '経験レベルを 1〜10 から選んでください');
  return { name: name, best: best, level: level };
}

function applyPatch_(p, patch) {
  const out = Object.assign({}, p);
  if ('name' in patch) { const n = cleanText_(patch.name, 30); if (n) out.name = n; }
  if ('best' in patch) { const n = int_(patch.best, 0, 300); if (n != null) out.best = n; }
  if ('level' in patch) { const n = int_(patch.level, 1, 10); if (n != null) out.level = n; }
  if ('team' in patch) out.team = cleanText_(patch.team, 20);
  if ('hd' in patch) { const n = int_(patch.hd, -100, 100); out.hd = n == null ? 0 : n; }
  out.updatedAt = Date.now();
  return out;
}

function sanitizeState_(s, ids) {
  const st = {
    title: cleanText_(s.title, 60) || DEFAULT_STATE.title,
    open: !!s.open,
    games: int_(s.games, 1, 10) || 3,
    laneCount: int_(s.laneCount, 1, 60) || 3,
    laneStart: int_(s.laneStart, 1, 99) || 1,
    mode: MODES.indexOf(s.mode) >= 0 ? s.mode : 'skill',
    lanes: (Array.isArray(s.lanes) ? s.lanes : []).slice(0, 60).map((l) => (Array.isArray(l) ? l.filter((id) => ids[id]) : [])),
    scores: {},
  };
  const sc = s.scores && typeof s.scores === 'object' ? s.scores : {};
  Object.keys(sc).forEach((id) => {
    if (!ids[id] || !Array.isArray(sc[id])) return;
    st.scores[id] = sc[id].slice(0, 10).map((v) => { const n = int_(v, 0, 300); return n == null ? '' : n; });
  });
  return st;
}

function cleanText_(s, max) {
  return String(s == null ? '' : s).replace(/[\u0000-\u001f\u007f]/g, '').replace(/\s+/g, ' ').trim().slice(0, max)
    .replace(/^[=+\-@]/, "'$&"); // 数式として解釈されないように
}
function int_(v, min, max) {
  if (v === '' || v == null) return null;
  const n = Number(v);
  return n % 1 === 0 && n >= min && n <= max ? n : null;
}
function sameName_(a, b) {
  const f = (s) => String(s).replace(/\s/g, '').toLowerCase();
  return f(a) === f(b);
}
function newId_() { return 'p' + Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function withoutToken_(p) { const o = Object.assign({}, p); delete o.token; return o; }
function status_(code, msg) { const e = new Error(msg); e.status = code; return e; }

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_(503, '混み合っています。少し待ってからもう一度お試しください');
  try { return json_(fn()); }
  catch (err) { if (err && err.status) return fail_(err.status, err.message); console.error(err); return fail_(500, 'サーバーでエラーが起きました'); }
  finally { lock.releaseLock(); }
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(status, error) { return json_({ ok: false, status: status, error: error }); }
