/**
 * 尚美線上排班 — Google 試算表後端
 * 貼到「尚美線上排班（系統資料）」試算表的 擴充功能 → Apps Script，再部署成網頁應用程式。
 * 這裡不用填密碼：到試算表「帳號」分頁的「設定新密碼」欄輸入，系統會立刻加密並清空。
 */
const SH = { data: '資料', log: '修改紀錄', acct: '帳號' };
const TZ = 'Asia/Taipei', CHUNK = 40000, DC = 4, LC = 7, LOGS = 100;
const MGR = ['最高管理者', '主管'], ROLES = ['最高管理者', '主管', '助理', '醫師'];
// 同事之間只看得到「請假」的假別
const PRIVATE = ['生理假', '家庭照顧假', '公傷假', '產檢假', '陪產假', '安胎假', '病假', '事假', '喪假', '公假', '婚假', '產假'];

/** 第一次安裝時，在上方選這個函式按「執行」，完成授權。 */
function authorize() {
  const f = outFolder_();
  UrlFetchApp.getRequest('https://docs.google.com/');
  Logger.log('授權完成，班表會匯出到雲端硬碟資料匣：' + f.getName());
}

function doGet() { return out_({ ok: true, msg: '尚美線上排班後端運作中' }); }

function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: '資料格式錯誤' }); }
  const d = q.data || {};
  try {
    if (q.action === 'login') return out_(login_(d));
    const me = auth_(q.token);
    if (!me) return out_({ ok: false, error: 'auth' });
    if (q.action === 'sync') return out_(sync_(me, Number(d.since)));
    if (q.action === 'export') { boss_(me); return out_(export_(d)); }
    if (q.action === 'accounts') { boss_(me); return out_({ ok: true, list: accounts_() }); }
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (q.action === 'write') return out_(write_(me, d));
      if (q.action === 'passwd') return out_(passwd_(me, d));
      if (q.action === 'account') { boss_(me); return out_(account_(me, d)); }
    } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
    return out_({ ok: false, error: '未知的動作' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- 帳號 ----------
 * 欄位：帳號｜設定新密碼｜身分｜對應編號｜狀態｜密碼(加密)｜最後登入｜需改密碼 */
function acctRows_() {
  const v = sheet_(SH.acct).getDataRange().getValues();
  return v.slice(1).map((r, i) => ({ row: i + 2, user: String(r[0]).trim(), raw: String(r[1]), role: String(r[2]).trim(), id: String(r[3]).trim(), status: String(r[4]).trim() || '啟用', hash: String(r[5]), last: String(r[6] || ''), must: String(r[7] || '') === '是' })).filter(a => a.user);
}
/** 在試算表「設定新密碼」欄輸入後，立刻加密並清空。 */
function onEdit(e) {
  const r = e && e.range;
  if (!r || r.getSheet().getName() !== SH.acct || r.getColumn() > 2 || r.getLastColumn() < 2) return;
  acctRows_().forEach(seal_);
}
function seal_(a) {
  if (a.raw === '') return a;
  if (a.raw.length < 6) return a;
  a.hash = hash_(a.raw); a.raw = ''; a.must = false;
  const sh = sheet_(SH.acct);
  sh.getRange(a.row, 6).setValue(a.hash);
  sh.getRange(a.row, 8).setValue('');
  sh.getRange(a.row, 2).setValue('');
  return a;
}
function hex_(b) { return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join(''); }
function stretch_(pass, salt) {
  let h = salt + ':' + pass;
  for (let i = 0; i < 200; i++) h = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + h, Utilities.Charset.UTF_8));
  return h;
}
function hash_(pass) { const salt = Utilities.getUuid().replace(/-/g, ''); return salt + '$' + stretch_(String(pass), salt); }
function check_(pass, hash) { const p = String(hash).split('$'); return p.length === 2 && same_(stretch_(String(pass), p[0]), p[1]); }
function same_(a, b) { if (a.length !== b.length) return false; let x = 0; for (let i = 0; i < a.length; i++) x |= a.charCodeAt(i) ^ b.charCodeAt(i); return x === 0; }
function secret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRET', s); }
  return s;
}
function sign_(body, hash) { return hex_(Utilities.computeHmacSha256Signature(body + '.' + hash, secret_(), Utilities.Charset.UTF_8)); }
function token_(a) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify({ u: a.user, x: Date.now() + 90 * 864e5 }), Utilities.Charset.UTF_8);
  return body + '.' + sign_(body, a.hash);
}
function who_(a) {
  if (ROLES.indexOf(a.role) < 0 || a.status !== '啟用' || !a.hash) return null;
  const me = { name: a.user, role: a.role, mgr: MGR.indexOf(a.role) >= 0, owner: a.role === '最高管理者', id: a.id, row: a.row, hash: a.hash, must: a.must };
  if (!me.mgr) {
    const p = load_().docs[(a.role === '助理' ? 'staff/' : 'doctors/') + a.id];
    if (!p || p.v.del) return null;
  }
  return me;
}
function auth_(tok) {
  const p = String(tok || '').split('.');
  if (p.length !== 2) return null;
  let b; try { b = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p[0])).getDataAsString('UTF-8')); } catch (e) { return null; }
  if (!(b.x > Date.now())) return null;
  const a = acctRows_().filter(r => r.user === b.u)[0];
  return a && a.hash && same_(sign_(p[0], a.hash), p[1]) ? who_(a) : null;
}
function pub_(me) { return { name: me.name, role: me.role, mgr: me.mgr, owner: me.owner, id: me.id, must: me.must }; }
function login_(d) {
  const user = String(d.user || '').trim(), c = CacheService.getScriptCache(), k = 'f_' + hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, user, Utilities.Charset.UTF_8));
  const n = Number(c.get(k) || 0);
  if (n >= 8) return { ok: false, error: '密碼錯太多次，請 10 分鐘後再試' };
  let a = acctRows_().filter(r => r.user === user)[0];
  if (a && a.raw) { if (a.raw.length < 6) return { ok: false, error: '試算表裡設定的密碼太短，至少要 6 個字' }; a = seal_(a); }
  if (!a || !check_(d.pass, a.hash)) { c.put(k, String(n + 1), 600); return { ok: false, error: '帳號或密碼不對' }; }
  const me = who_(a);
  if (!me) return { ok: false, error: '這個帳號已停用，請找主管' };
  c.remove(k);
  sheet_(SH.acct).getRange(a.row, 7).setValue("'" + now_());
  return Object.assign(sync_(me, -1), { token: token_(a) });
}
function setPass_(a, pass, must) {
  if (String(pass || '').length < 6) throw new Error('密碼至少 6 個字');
  a.hash = hash_(pass);
  const sh = sheet_(SH.acct);
  sh.getRange(a.row, 6).setValue(a.hash);
  sh.getRange(a.row, 2).setValue('');
  sh.getRange(a.row, 8).setValue(must ? '是' : '');
}
function passwd_(me, d) {
  const a = acctRows_().filter(r => r.row === me.row)[0];
  if (!check_(d.old, a.hash)) throw new Error('目前的密碼不對');
  setPass_(a, d.pass, false);
  return { ok: true, token: token_(a) };
}
function accounts_() {
  const docs = load_().docs, rows = acctRows_(), seen = {};
  const list = rows.map(a => { seen[a.id] = 1; return { user: a.user, role: a.role, id: a.id, on: a.status === '啟用', set: !!(a.hash || a.raw), last: a.last }; });
  Object.keys(docs).forEach(p => {
    const t = p.split('/'); if ((t[0] !== 'staff' && t[0] !== 'doctors') || seen[t[1]] || docs[p].v.del) return;
    list.push({ user: docs[p].v.name, role: t[0] === 'staff' ? '助理' : '醫師', id: t[1], on: true, set: false, last: '', none: true });
  });
  return list.filter(a => { const p = docs[(a.role === '助理' ? 'staff/' : 'doctors/') + a.id]; return MGR.indexOf(a.role) >= 0 || (p && !p.v.del); });
}
function account_(me, d) {
  const rows = acctRows_(); let a = rows.filter(r => r.user === String(d.user))[0];
  if (!a) {
    const p = load_().docs[(d.role === '助理' ? 'staff/' : 'doctors/') + d.id];
    if (['助理', '醫師'].indexOf(d.role) < 0 || !p || p.v.del) throw new Error('找不到這個人');
    const old = rows.filter(r => r.id === String(d.id))[0];
    if (old) a = old;
    else { const sh = sheet_(SH.acct), row = sh.getLastRow() + 1; sh.getRange(row, 1, 1, 8).setValues([[clean_(p.v.name), '', d.role, "'" + d.id, '啟用', '', '', '']]); a = { row: row, user: p.v.name, role: d.role, id: d.id }; }
  }
  if (MGR.indexOf(a.role) >= 0 && !me.owner && a.row !== me.row) throw new Error('只有最高管理者可以改主管的帳號');
  if ('on' in d) { if (a.row === me.row) throw new Error('不能停用自己的帳號'); sheet_(SH.acct).getRange(a.row, 5).setValue(d.on ? '啟用' : '停用'); }
  if (d.pass) setPass_(a, d.pass, true);
  SpreadsheetApp.flush();
  return { ok: true, list: accounts_() };
}
function boss_(me) { if (!me.mgr) throw new Error('只有主管可以做這件事'); }

/* ---------- 讀取 ---------- */
let DB_ = null;
function load_() {
  if (DB_) return DB_;
  const v = sheet_(SH.data).getDataRange().getValues(), docs = {}, w = v[0].length;
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    docs[String(v[i][0])] = { row: i + 1, ver: Number(v[i][1]) || 0, v: JSON.parse(v[i].slice(DC).join('')) };
  }
  return DB_ = { docs: docs, width: w };
}
function rev_(set) {
  const p = PropertiesService.getScriptProperties();
  if (set) { p.setProperty('REV', String(set)); return set; }
  return Number(p.getProperty('REV') || 1);
}
function logs_() {
  const sh = sheet_(SH.log), last = sh.getLastRow(); if (last < 2) return {};
  const n = Math.min(LOGS, last - 1), v = sh.getRange(last - n + 1, 1, n, sh.getLastColumn()).getValues(), o = {};
  v.forEach(r => { if (!r[5]) return; let j = {}; try { j = JSON.parse(r.slice(LC).join('') || '{}'); } catch (e) {} o['logs/' + r[5]] = { t: Number(r[6]), by: String(r[1]), title: String(r[2]), lines: j.lines || [], more: j.more || 0, before: j.before || null, ym: j.ym || '' }; });
  return o;
}
function hide_(s) { return PRIVATE.reduce((a, t) => a.split(t).join('請假'), String(s)); }
function sync_(me, since) {
  const rev = rev_();
  if (since === rev) return { ok: true, same: true, rev: rev, me: pub_(me) };
  const src = load_().docs, docs = {}, lg = logs_(), L = {};
  Object.keys(src).forEach(p => { const v = me.mgr ? src[p].v : view_(me, p, src[p].v); if (v) docs[p] = [src[p].ver, v]; });
  Object.keys(lg).forEach(p => { const l = me.mgr ? lg[p] : viewLog_(me, lg[p]); if (l) L[p] = l; });
  return { ok: true, rev: rev, docs: docs, logs: L, me: pub_(me) };
}
/** 助理、醫師看得到的內容：已發布的班表、自己的申請和確認；同事的假別只顯示「請假」。 */
function view_(me, path, v) {
  const t = path.split('/');
  if (t[0] === 'reqs') return v.s === me.id || v.to === me.id ? v : null;
  if (t[0] === 'acks') return t[1].slice(-(me.id.length + 1)) === '_' + me.id ? v : null;
  if (t[0] !== 'months') return v;
  if (v.status !== 'pub') return null;
  const m = JSON.parse(JSON.stringify(v));
  Object.keys(m.cells || {}).forEach(i => { if (i !== me.id) m.cells[i] = m.cells[i].map(c => PRIVATE.indexOf(c) >= 0 ? '請假' : c); });
  Object.keys(m.sl || {}).forEach(d => Object.keys(m.sl[d]).forEach(i => { const l = m.sl[d][i]; if (i !== me.id && PRIVATE.indexOf(l.t) >= 0) l.t = '請假'; }));
  ['adj', 'car'].forEach(k => Object.keys(m[k] || {}).forEach(i => { if (i !== me.id && m[k][i]) m[k][i].why = ''; }));
  return m;
}
function viewLog_(me, l) {
  const own = l.title.indexOf(me.name) >= 0, lines = l.lines.filter(x => x.indexOf(me.name) >= 0);
  if (!own && !lines.length) return null;
  return { t: l.t, by: l.by, title: own ? l.title : hide_(l.title), lines: lines, more: 0, before: null, ym: l.ym };
}

/* ---------- 寫入 ---------- */
function write_(me, d) {
  const ops = d.ops || [], db = load_(), start = rev_(), rev = start + 1, vers = {};
  if (!ops.length || ops.length > 40) throw new Error('沒有要儲存的內容');
  ops.forEach(o => {
    const t = String(o.path).split('/');
    if (!/^(staff|doctors|months|reqs|acks|logs|conf)\/[\w-]{1,60}$/.test(o.path)) throw new Error('資料格式錯誤');
    if (t[0] === 'logs') { if (!me.mgr || !o.v) throw new Error('沒有權限'); return; }
    const cur = db.docs[o.path];
    if (!me.mgr) {
      if (t[0] === 'acks' && o.v && t[1].slice(-(me.id.length + 1)) === '_' + me.id) { o.v = { t: Date.now() }; return; }
      if (t[0] === 'reqs' && !o.v && cur && cur.v.s === me.id && cur.v.st === 'wait') return;
      if (t[0] === 'reqs' && o.v && !cur) {
        const r = o.v; if (!/^\d{4}-\d{2}$/.test(r.ym || '') || !(r.d >= 1 && r.d <= 31)) throw new Error('請確認日期');
        o.v = { ym: r.ym, type: clean_(r.type), d: Number(r.d), d2: Number(r.d2) || Number(r.d), to: clean_(r.to), note: clean_(r.note), s: me.id, st: 'wait', t: Date.now() };
        if (me.role === '醫師') o.v.doc = 1;
        return;
      }
      throw new Error('沒有權限');
    }
    if ((cur ? cur.ver : 0) !== Number(o.base || 0)) throw new Error('conflict');
  });
  ops.forEach(o => { if (o.path.indexOf('logs/') === 0) putLog_(me, o.path.slice(5), o.v); else { put_(db, o.path, o.v, rev, me.name); if (o.v) vers[o.path] = rev; } });
  rev_(rev);
  const out = { ok: true, rev: rev, vers: vers };
  if (Number(d.since) !== start) { DB_ = null; SpreadsheetApp.flush(); Object.assign(out, sync_(me, -1)); }
  return out;
}
function chunks_(s) { const a = []; for (let i = 0; i < s.length; i += CHUNK) a.push(s.slice(i, i + CHUNK)); return a; }
function put_(db, path, v, ver, by) {
  const sh = sheet_(SH.data), cur = db.docs[path];
  if (!v) {
    if (!cur) return;
    sh.deleteRow(cur.row); delete db.docs[path];
    Object.keys(db.docs).forEach(p => { if (db.docs[p].row > cur.row) db.docs[p].row--; });
    return;
  }
  const c = chunks_(JSON.stringify(v)), n = Math.max(1, db.width - DC, c.length), row = cur ? cur.row : sh.getLastRow() + 1;
  grow_(sh, DC + n);
  while (c.length < n) c.push('');
  sh.getRange(row, 1, 1, DC + n).setValues([[path, ver, "'" + now_(), clean_(by)].concat(c)]);
  db.docs[path] = { row: row, ver: ver, v: v };
}
function putLog_(me, id, l) {
  const sh = sheet_(SH.log), lines = (l.lines || []).map(String).slice(0, 60);
  const c = chunks_(JSON.stringify({ lines: lines, more: Number(l.more) || 0, before: l.before || null, ym: l.ym || '' }));
  grow_(sh, LC + c.length);
  sh.getRange(sh.getLastRow() + 1, 1, 1, LC + c.length).setValues([["'" + now_(), clean_(me.name), safe_(l.title).slice(0, 300), safe_(lines.join('\n')).slice(0, 40000), "'" + (l.ym || ''), "'" + id, Date.now()].concat(c)]);
}

/* ---------- 匯出到雲端硬碟「線上排班」 ---------- */
function folder_() {
  const p = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents();
  while (p.hasNext()) { const f = p.next(); if (f.getName() === '線上排班') return f; }
  const it = DriveApp.getFoldersByName('線上排班');
  return it.hasNext() ? it.next() : DriveApp.createFolder('線上排班');
}
/** 匯出的班表放在「線上排班／尚美排班表」，可以單獨分享；系統資料留在外層，不會一起分享出去。 */
const OUT = '尚美排班表';
function outFolder_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('OUT_FOLDER');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const root = folder_(), it = root.getFoldersByName(OUT), f = it.hasNext() ? it.next() : root.createFolder(OUT);
  p.setProperty('OUT_FOLDER', f.getId());
  return f;
}
function sheetIn_(folder, name) {
  const it = folder.getFilesByName(name);
  while (it.hasNext()) { const f = it.next(); if (f.getMimeType() === 'application/vnd.google-apps.spreadsheet') return f; }
  return null;
}
function export_(d) {
  if (!/^\d{4}-\d{2}$/.test(d.ym || '') || !Array.isArray(d.sheets) || !d.sheets.length) throw new Error('沒有可以匯出的班表');
  const folder = outFolder_(), name = '尚美排班表_' + d.ym;
  let file = sheetIn_(folder, name), ss;
  if (!file && (file = sheetIn_(folder_(), name))) file.moveTo(folder);
  if (file) ss = SpreadsheetApp.openById(file.getId());
  else { ss = SpreadsheetApp.create(name); file = DriveApp.getFileById(ss.getId()); file.moveTo(folder); ss.setSpreadsheetTimeZone(TZ); }
  const old = ss.getSheets(), tag = '~' + Date.now();
  old.forEach((s, i) => s.setName(tag + i));
  d.sheets.forEach((x, i) => fill_(ss.insertSheet(clean_(x.name), i), x));
  old.forEach(s => ss.deleteSheet(s));
  ss.setActiveSheet(ss.getSheets()[0]);
  SpreadsheetApp.flush();
  const id = file.getId(), out = { ok: true, name: name, url: 'https://docs.google.com/spreadsheets/d/' + id + '/edit', folder: folder.getUrl(), at: now_() };
  if (d.file) {
    const r = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (r.getResponseCode() === 200) out.xlsx = Utilities.base64Encode(r.getContent());
  }
  return out;
}
function fill_(sh, x) {
  const R = x.rows.length, C = Math.max.apply(null, x.rows.map(r => r.length)), pad = (r, v) => r.concat(Array(C - r.length).fill(v));
  const val = x.rows.map(r => pad(r, '')), bg = x.bg.map(r => pad(r, '#ffffff').map(c => c || '#ffffff'));
  const g = sh.getRange(1, 1, R, C);
  g.setNumberFormats(val.map(r => r.map(c => typeof c === 'number' ? '0.##' : '@'))).setValues(val.map(r => r.map(c => typeof c === 'number' ? c : String(c)))).setBackgrounds(bg)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true).setFontSize(11);
  g.offset(x.head, 0, R - x.head).setBorder(true, true, true, true, true, true, '#c9d5e5', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(1, 1, 1, C).setFontSize(14).setFontWeight('bold').setHorizontalAlignment('left').setWrap(false);
  sh.getRange(2, 1, 1, C).setHorizontalAlignment('left').setWrap(false);
  sh.getRange(x.head + 1, 1, 1, C).setFontWeight('bold');
  if (x.fg) x.fg.forEach((r, i) => { if (r) sh.getRange(i + 1, 1, 1, r.length).setFontColors([r]); });
  (x.red || []).forEach(p => sh.getRange(p[0], p[1]).setFontColor('#ffffff'));
  (x.w || []).forEach((w, i) => sh.setColumnWidth(i + 1, w));
  (x.bd || []).forEach(p => sh.getRange(p[0], p[1]).setFontWeight('bold'));
  (x.mg || []).forEach(m => sh.getRange(m[0], m[1], m[2], m[3]).merge());
  (x.bx || []).forEach(m => sh.getRange(m[0], m[1], m[2], m[3]).setBorder(true, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM));
  sh.setFrozenRows(x.head + 1); sh.setFrozenColumns(x.fc || 1);
}

/* ---------- 小工具 ---------- */
function sheet_(n) { const s = SpreadsheetApp.getActive().getSheetByName(n); if (!s) throw new Error('找不到分頁：' + n); return s; }
function grow_(sh, n) { const m = sh.getMaxColumns(); if (n > m) sh.insertColumnsAfter(m, n - m); }
function safe_(s) { s = String(s == null ? '' : s); return /^[=+\-@']/.test(s) ? "'" + s : s; }
function clean_(s) { return safe_(String(s == null ? '' : s).trim().slice(0, 120)); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
