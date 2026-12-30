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
  ScriptApp.getProjectTriggers();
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
    if (q.action === 'badge') return out_(badge_(me));
    if (q.action === 'pull') { boss_(me); return out_(pull_(d)); }
    if (q.action === 'vapid') return out_({ ok: true, key: vapid_().pub });
    if (q.action === 'pushtest') { if (!me.mgr) throw new Error('沒有權限'); return out_({ ok: true, sent: notify_(null, me.name) }); }
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let res = null;
    try {
      if (q.action === 'write') res = write_(me, d);
      else if (q.action === 'push') res = pushSet_(me, d);
      else if (q.action === 'passwd') res = passwd_(me, d);
      else if (q.action === 'account') { boss_(me); res = account_(me, d); }
    } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
    if (!res) return out_({ ok: false, error: '未知的動作' });
    if (PUSH_) { try { notify_(PUSH_.skip); } catch (err) { console.warn('通知沒送出', err); } }
    return out_(res);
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
let PUSH_ = null;
function write_(me, d) {
  let ev = 0;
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
        ev = 2;
        return;
      }
      throw new Error('沒有權限');
    }
    if ((cur ? cur.ver : 0) !== Number(o.base || 0)) throw new Error('conflict');
    if (t[0] === 'reqs' && cur && cur.v.st === 'wait' && (!o.v || o.v.st !== 'wait') && !ev) ev = 1;
    if (t[0] === 'reqs' && !cur && o.v && o.v.st === 'wait') ev = 2;
  });
  ops.forEach(o => { if (o.path.indexOf('logs/') === 0) putLog_(me, o.path.slice(5), o.v); else { put_(db, o.path, o.v, rev, me.name); if (o.v) vers[o.path] = rev; } });
  rev_(rev);
  if (ev) PUSH_ = { skip: ev === 1 ? me.name : null };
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
  const P = PropertiesService.getScriptProperties(), done = t => P.setProperty('EXP_' + d.ym, JSON.stringify({ t: t, id: file.getId() }));
  // 同一份檔、版面沒變：只改線上有變的格子，而且別人剛在試算表改過的格子不蓋掉
  const inc = inc_(ss, d.sheets, !!d.merged);
  if (inc) { dv_(ss, d.sheets); trig_(d.ym, file.getId()); done(inc.pend ? 0 : Date.now()); return exportOut_(file, folder, name, d); }
  const meta = JSON.parse(P.getProperty('EXP_' + d.ym) || 'null');
  if (meta && !d.force && ss.getSheetByName(SNAP) && file.getLastUpdated().getTime() > meta.t + 10000) throw new Error('sheet_changed');
  const old = ss.getSheets(), tag = '~' + Date.now();
  old.forEach((s, i) => s.setName(tag + i));
  d.sheets.forEach((x, i) => fill_(ss.insertSheet(clean_(x.name), i), x));
  old.forEach(s => ss.deleteSheet(s));
  dv_(ss, d.sheets);
  trig_(d.ym, file.getId());
  snap_(ss);
  ss.setActiveSheet(ss.getSheets()[0]);
  SpreadsheetApp.flush();
  done(Date.now());
  return exportOut_(file, folder, name, d);
}
function exportOut_(file, folder, name, d) {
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
  (x.fx || []).forEach(f => { const v = String(f[2] || ''); if (v.charAt(0) === '=' && v.length < 2000 && !/IMPORT|HYPERLINK|WEBSERVICE|IMAGE|QUERY|GOOGLEFINANCE/i.test(v)) sh.getRange(f[0], f[1]).setNumberFormat('0.##').setFormula(v); });
  (x.bx || []).forEach(m => sh.getRange(m[0], m[1], m[2], m[3]).setBorder(true, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM));
  sh.setFrozenRows(x.head + 1); sh.setFrozenColumns(x.fc || 1);
}

/* ---------- 雲端試算表改過的地方，交給 App 比對後同步回來 ---------- */
const SNAP = '_同步用（請勿修改）';
function grid_(ss) {
  const o = {};
  ss.getSheets().forEach(sh => { const n = sh.getName(); if (n.charAt(0) !== '_' && n.charAt(0) !== '~') o[n] = sh.getDataRange().getDisplayValues(); });
  return o;
}
function snapGet_(ss) { const sn = ss.getSheetByName(SNAP); if (!sn) return null; try { return JSON.parse(sn.getRange(1, 1, 1, sn.getLastColumn()).getValues()[0].join('')); } catch (e) { return null; } }
function snapPut_(ss, o) {
  const sn = ss.getSheetByName(SNAP), c = chunks_(JSON.stringify(o));
  sn.clearContents(); sn.getRange(1, 1, 1, c.length).setNumberFormat('@').setValues([c]);
}
/** 逐格更新。版面不同（列數或分頁不一樣）就回傳 null，改成整份重做。 */
function inc_(ss, sheets, merged) {
  const S = snapGet_(ss); if (!S) return null;
  const W = sheets.map(x => {
    const sh = ss.getSheetByName(String(x.name)), B = S[x.name];
    if (!sh || !B || B.length !== x.rows.length) return null;
    const C = Math.max.apply(null, x.rows.map(r => r.length)); if ((B[0] || []).length !== C) return null;
    return { x: x, sh: sh, B: B, C: C };
  });
  if (W.some(w => !w)) return null;
  let n = 0, pend = 0; const todo = [];
  W.forEach(w => {
    const x = w.x, cur = w.sh.getRange(1, 1, x.rows.length, w.C).getDisplayValues(), key = (r, c) => r + ',' + c;
    const fx = {}; (x.fx || []).forEach(f => { fx[key(f[0], f[1])] = 1; });
    const bd = {}; (x.bd || []).forEach(p => { bd[key(p[0], p[1])] = 1; });
    const wh = {}; (x.red || []).forEach(p => { wh[key(p[0], p[1])] = 1; });
    for (let r = 0; r < x.rows.length; r++) for (let c = 0; c < w.C; c++) {
      const now = cur[r][c], was = merged ? now : w.B[r][c];
      if (fx[key(r + 1, c + 1)]) continue;
      const v = x.rows[r][c] === undefined ? '' : x.rows[r][c], sv = String(v);
      if (sv === now) { if (w.B[r][c] !== sv) { w.B[r][c] = sv; n++; } continue; }
      if (now !== was) { pend++; continue; } // 試算表上剛被改過：留給下次同步，不蓋掉
      todo.push([w, r, c, v, (x.bg[r] || [])[c] || '#ffffff', wh[key(r + 1, c + 1)] ? '#ffffff' : ((x.fg && x.fg[r]) || [])[c] || '#000000', bd[key(r + 1, c + 1)] || r === x.head]);
      w.B[r][c] = sv; n++;
    }
  });
  if (todo.length > 400) return null;
  todo.forEach(t => { const g = t[0].sh.getRange(t[1] + 1, t[2] + 1); g.setValue(typeof t[3] === 'number' ? t[3] : String(t[3])).setBackground(t[4]).setFontColor(t[5]).setFontWeight(t[6] ? 'bold' : 'normal'); });
  if (n) { SpreadsheetApp.flush(); snapPut_(ss, S); }
  return { n: n, pend: pend };
}
function snap_(ss) {
  const old = ss.getSheetByName(SNAP); if (old) ss.deleteSheet(old);
  SpreadsheetApp.flush();
  const c = chunks_(JSON.stringify(grid_(ss))), sh = ss.insertSheet(SNAP, ss.getSheets().length);
  sh.getRange(1, 1, 1, c.length).setNumberFormat('@').setValues([c]);
  sh.hideSheet();
}
function pull_(d) {
  const P = PropertiesService.getScriptProperties();
  (d.ack || []).slice(0, 12).forEach(a => { const k = 'EXP_' + a.ym, m = JSON.parse(P.getProperty(k) || 'null'); if (m && /^\d{4}-\d{2}$/.test(a.ym)) { m.t = Math.max(m.t, Number(a.mod) || 0); P.setProperty(k, JSON.stringify(m)); } });
  const list = [];
  (d.yms || []).slice(0, 6).forEach(ym => {
    if (!/^\d{4}-\d{2}$/.test(ym)) return;
    const m = JSON.parse(P.getProperty('EXP_' + ym) || 'null'); if (!m) return;
    let f; try { f = DriveApp.getFileById(m.id); if (f.isTrashed()) return; } catch (e) { return; }
    const mod = f.getLastUpdated().getTime(); if (!d.all && mod <= m.t + 10000) return;
    const ss = SpreadsheetApp.openById(m.id), sn = ss.getSheetByName(SNAP); if (!sn) return;
    let before = {}; try { before = JSON.parse(sn.getRange(1, 1, 1, sn.getLastColumn()).getValues()[0].join('')); } catch (e) { if (!d.all) return; }
    list.push({ ym: ym, mod: mod, before: before, now: grid_(ss) });
  });
  return { ok: true, list: list };
}

/* ---------- 週分工表：助理下拉選單、重複變紅色、選了別格的人自動對調 ---------- */
const DVS = '_下拉選單（請勿修改）';
function dv_(ss, sheets) {
  const old = ss.getSheetByName(DVS); if (old) ss.deleteSheet(old);
  sheets.forEach(x => {
    const sh = ss.getSheetByName(String(x.name)); if (!sh) return;
    const L = (x.dv || []).filter(v => Array.isArray(v[2]) && v[2].length);
    if (L.length) {
      const rMax = Math.max.apply(null, L.map(v => v[0])), cMax = Math.max.apply(null, L.map(v => v[1]));
      const g = Array.from({ length: rMax }, () => Array(cMax).fill(null));
      const B = {}; L.forEach(v => { const k = v[2].join('|') + '#' + (v[3] || ''); g[v[0] - 1][v[1] - 1] = B[k] || (B[k] = SpreadsheetApp.newDataValidation().requireValueInList(v[2].map(t => String(t).slice(0, 60)).slice(0, 40), true).setAllowInvalid(true).setHelpText(v[3] || '選這一班的助理；選了別格的人，兩人會自動對調').build()); });
      sh.getRange(1, 1, rMax, cMax).setDataValidations(g);
    }
    const C2 = (x.cf2 || []).map(b => { const rg = sh.getRange(b.r, b.c, b.h, b.w); let q = SpreadsheetApp.newConditionalFormatRule().setRanges([rg]); q = b.p ? q.whenTextStartsWith(b.p) : q.whenTextEqualTo(b.t); if (b.bg) q = q.setBackground(b.bg); if (b.fg) q = q.setFontColor(b.fg); return q.build(); });
    if (C2.length && !(x.cf && x.cf.length)) sh.setConditionalFormatRules(C2);
    if (x.cf && x.cf.length) {
      const rules = C2.concat(x.cf.map(b => { const c = colL_(b[1]), a = c + b[0], z = c + '$' + b[0] + ':' + c + '$' + (b[0] + b[2] - 1);
        return SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(' + a + '<>"",' + a + '<>"還沒排",COUNTIF(' + z + ',REGEXREPLACE(' + a + ',"（.*$","")&"*")>1)').setBackground('#f8c7c7').setFontColor('#b00020').setRanges([sh.getRange(b[0], b[1], b[2], 1)]).build(); }));
      sh.setConditionalFormatRules(rules);
    }
  });
}
function colL_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
/** 每個月的排班表裝一個「有人編輯時」的觸發器；只留最近 12 個月，避免超過 Google 的數量上限。 */
function trig_(ym, id) {
  try {
    const P = PropertiesService.getScriptProperties(), M = JSON.parse(P.getProperty('TRIG') || '{}'), T = ScriptApp.getProjectTriggers();
    if (!T.some(t => t.getHandlerFunction() === 'onSheetEdit' && t.getTriggerSourceId() === id)) ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(id).onEdit().create();
    M[ym] = id; const keep = Object.keys(M).sort().slice(-12), ids = keep.map(k => M[k]);
    Object.keys(M).forEach(k => { if (keep.indexOf(k) < 0) delete M[k]; });
    ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'onSheetEdit' && ids.indexOf(t.getTriggerSourceId()) < 0) ScriptApp.deleteTrigger(t); });
    P.setProperty('TRIG', JSON.stringify(M));
    return true;
  } catch (e) { console.warn('觸發器沒裝上（可能還沒授權）', e); return false; }
}
/** 在月班表改了某人某天的班：週分工表那天先跟著改（少的班把名字拿掉、多的班放進「支援（未安排）」），App 同步時再重新分工。 */
function monthEdit_(e, sh, row, col) {
  if (row < 4 || col < 3) return;
  const md = String(sh.getRange(row, 1).getDisplayValue()).trim(), name = String(sh.getRange(3, col).getDisplayValue()).trim();
  if (!/^\d+\/\d+$/.test(md) || !name || name === '備註' || /班人數$/.test(name)) return;
  const sft = v => { v = String(v || ''); return /[早午晚]/.test(v) && !/休|假/.test(v) ? ['早', '午', '晚'].filter(x => v.indexOf(x) >= 0) : []; };
  const was = sft(e.oldValue), now = sft(e.value == null ? sh.getRange(row, col).getDisplayValue() : e.value);
  const gone = was.filter(x => now.indexOf(x) < 0), add = now.filter(x => was.indexOf(x) < 0);
  if (!gone.length && !add.length) return;
  sh.getParent().getSheets().forEach(w => {
    if (w.getName().indexOf('第') !== 0) return;
    const H = w.getRange(3, 1, 1, w.getLastColumn()).getDisplayValues()[0];
    const lc = H.findIndex(t => String(t).indexOf(md + '（') === 0); if (lc < 0) return;
    const L = lc + 1, C = lc + 2, last = w.getLastRow(), A = w.getRange(1, 1, last, 1).getDisplayValues().map(x => String(x[0]).trim());
    const LV = w.getRange(1, L, last, 1).getDisplayValues().map(x => String(x[0]).trim()), CV = w.getRange(1, C, last, 1).getDisplayValues().map(x => String(x[0]).trim());
    const block = s => { const a = A.indexOf(s); if (a < 0) return null; let b = last; for (let i = a + 1; i < last; i++) if (A[i]) { b = i; break; } return [a, b]; };
    gone.forEach(s => { const k = block(s); if (!k) return; for (let i = k[0]; i < k[1]; i++) if (base_(CV[i]) === name) { w.getRange(i + 1, C).setValue(''); CV[i] = ''; } });
    add.forEach(s => {
      const k = block(s); if (!k) return;
      if (CV.slice(k[0], k[1]).some(v => base_(v) === name)) return;
      const sp = LV.slice(k[0], k[1]).findIndex(v => v.indexOf('支援') === 0); if (sp < 0) return;
      for (let i = k[0] + sp; i < k[1]; i++) if (!CV[i] && (i === k[0] + sp || !LV[i])) { w.getRange(i + 1, C).setValue(name); CV[i] = name; return; }
    });
  });
}
const base_ = v => String(v || '').replace(/（.*$/, '').trim();
/** 在週分工表選了同一班別格的人：把原本這格的人換到那一格（像拖拉交換）。 */
function onSheetEdit(e) {
  const r = e && e.range; if (!r || r.getNumRows() !== 1 || r.getNumColumns() !== 1) return;
  const sh = r.getSheet(), col = r.getColumn(), row = r.getRow();
  if (sh.getName() === '月班表') return monthEdit_(e, sh, row, col);
  if (sh.getName().indexOf('第') !== 0 || col < 3 || col % 2 !== 1) return;
  const nv = String(e.value == null ? r.getDisplayValue() : e.value), ov = String(e.oldValue == null ? '' : e.oldValue);
  if (!nv || base_(nv) === base_(ov)) return;
  const A = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map(x => String(x[0]).trim());
  let s0 = -1; for (let i = row - 1; i >= 0; i--) if (A[i]) { s0 = i + 1; break; }
  if (s0 < 0 || ['早', '午', '晚'].indexOf(A[s0 - 1]) < 0) return;
  let s1 = A.length; for (let i = s0; i < A.length; i++) if (A[i]) { s1 = i; break; }
  const V = sh.getRange(s0, col, s1 - s0 + 1, 1).getDisplayValues();
  for (let i = 0; i < V.length; i++) {
    const rr = s0 + i; if (rr === row || base_(V[i][0]) !== base_(nv)) continue;
    const g = sh.getRange(rr, col); let put = '';
    if (ov) { put = base_(ov); const dv = g.getDataValidation(), list = dv && dv.getCriteriaValues && dv.getCriteriaValues()[0]; if (Array.isArray(list)) { const hit = list.filter(t => base_(t) === base_(ov))[0]; if (hit) put = hit; } }
    g.setValue(put);
  }
}

/* ---------- 小工具 ---------- */
function sheet_(n) { const s = SpreadsheetApp.getActive().getSheetByName(n); if (!s) throw new Error('找不到分頁：' + n); return s; }
function grow_(sh, n) { const m = sh.getMaxColumns(); if (n > m) sh.insertColumnsAfter(m, n - m); }
function safe_(s) { s = String(s == null ? '' : s); return /^[=+\-@']/.test(s) ? "'" + s : s; }
function clean_(s) { return safe_(String(s == null ? '' : s).trim().slice(0, 120)); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- 手機通知（Web Push，不帶內容，App 收到後再來問有幾筆） ---------- */
const N0_ = BigInt(0), N1_ = BigInt(1), N2_ = BigInt(2), N3_ = BigInt(3), N4_ = BigInt(4), N8_ = BigInt(8), N255_ = BigInt(255);
const EC_P = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
const EC_N = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
const EC_G = [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5'), N1_];
function md_(a, m) { const r = a % m; return r < N0_ ? r + m : r; }
function pw_(b, e, m) { let r = N1_; b = md_(b, m); while (e > N0_) { if (e & N1_) r = r * b % m; b = b * b % m; e >>= N1_; } return r; }
function inv_(a, m) { return pw_(a, m - N2_, m); }
function dbl_(A) {
  if (!A || A[1] === N0_) return null;
  const P = EC_P, X = A[0], Y = A[1], Z = A[2], dl = Z * Z % P, gm = Y * Y % P, bt = X * gm % P;
  const al = N3_ * md_(X - dl, P) % P * ((X + dl) % P) % P, X3 = md_(al * al - N8_ * bt, P);
  const Z3 = md_((Y + Z) * (Y + Z) - gm - dl, P), Y3 = md_(al * md_(N4_ * bt - X3, P) - N8_ * gm % P * gm, P);
  return [X3, Y3, Z3];
}
function add_(A, B) {
  if (!A) return B; if (!B) return A;
  const P = EC_P, z1 = A[2] * A[2] % P, z2 = B[2] * B[2] % P, u1 = A[0] * z2 % P, u2 = B[0] * z1 % P;
  const s1 = A[1] * B[2] % P * z2 % P, s2 = B[1] * A[2] % P * z1 % P, h = md_(u2 - u1, P), r = md_(s2 - s1, P);
  if (h === N0_) return r === N0_ ? dbl_(A) : null;
  const h2 = h * h % P, h3 = h * h2 % P, v = u1 * h2 % P, X3 = md_(r * r - h3 - N2_ * v, P);
  return [X3, md_(r * md_(v - X3, P) - s1 * h3, P), h * A[2] % P * B[2] % P];
}
function mul_(k, A) { let R = null, Q = A; while (k > N0_) { if (k & N1_) R = add_(R, Q); Q = dbl_(Q); k >>= N1_; } return R; }
function aff_(A) { const zi = inv_(A[2], EC_P), z2 = zi * zi % EC_P; return [A[0] * z2 % EC_P, A[1] * z2 % EC_P * zi % EC_P]; }
function big_(b) { let x = N0_; b.forEach(v => { x = (x << N8_) | BigInt(v & 255); }); return x; }
function bytes_(x, n) { const o = []; for (let i = 0; i < n; i++) { o.unshift(Number(x & N255_)); x >>= N8_; } return o.map(v => v > 127 ? v - 256 : v); }
function b64u_(b) { return Utilities.base64EncodeWebSafe(b).replace(/=+$/, ''); }
function rnd_() { let k = N0_; while (k === N0_) k = md_(big_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, [Utilities.getUuid(), Utilities.getUuid(), Utilities.getUuid(), Date.now()].join('|'), Utilities.Charset.UTF_8)), EC_N); return k; }
function vapid_() {
  const p = PropertiesService.getScriptProperties();
  let d = p.getProperty('VAPID_D'), pub = p.getProperty('VAPID_PUB');
  if (!d || !pub) {
    const k = rnd_(), Q = aff_(mul_(k, EC_G));
    d = k.toString(16); pub = b64u_([4].concat(bytes_(Q[0], 32), bytes_(Q[1], 32)));
    p.setProperty('VAPID_D', d); p.setProperty('VAPID_PUB', pub);
  }
  return { d: BigInt('0x' + d), pub: pub };
}
function es256_(input, d) {
  const z = big_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input, Utilities.Charset.UTF_8));
  for (;;) {
    const k = rnd_(), r = md_(aff_(mul_(k, EC_G))[0], EC_N); if (r === N0_) continue;
    const s = md_(inv_(k, EC_N) * (z + r * d), EC_N); if (s === N0_) continue;
    return b64u_(bytes_(r, 32).concat(bytes_(s, 32)));
  }
}
function jwt_(aud) {
  const c = CacheService.getScriptCache(), key = 'jwt_' + aud.replace(/\W/g, '').slice(-200), hit = c.get(key);
  if (hit) return hit;
  const v = vapid_(), enc = o => b64u_(Utilities.newBlob(JSON.stringify(o)).getBytes());
  const head = enc({ typ: 'JWT', alg: 'ES256' }) + '.' + enc({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'https://shangmei-schedule.web.app' });
  const t = head + '.' + es256_(head, v.d);
  c.put(key, t, 6 * 3600);
  return t;
}
function subs_(v) { const p = PropertiesService.getScriptProperties(); if (v) { p.setProperty('SUBS', JSON.stringify(v)); return v; } try { return JSON.parse(p.getProperty('SUBS') || '{}'); } catch (e) { return {}; } }
function pushSet_(me, d) {
  if (!me.mgr) throw new Error('只有主管可以開啟申請通知');
  const S = subs_(), e = String(d.sub && d.sub.endpoint || '');
  if (d.on) {
    if (!/^https:\/\/[\w.-]+\//.test(e) || e.length > 1000) throw new Error('通知設定不正確，請再試一次');
    S[e] = { u: me.name, t: Date.now() };
  } else Object.keys(S).forEach(k => { if (k === e || (!e && S[k].u === me.name)) delete S[k]; });
  subs_(Object.keys(S).length ? S : { _: 0 });
  return { ok: true, n: Object.keys(S).filter(k => S[k] && S[k].u === me.name).length };
}
/** 送通知給開了通知的主管；skip＝不用通知的人（自己處理的） */
function notify_(skip, only) {
  const S = subs_(), L = Object.keys(S).filter(e => S[e] && S[e].u && S[e].u !== skip && (!only || S[e].u === only));
  if (!L.length) return 0;
  const pub = vapid_().pub;
  const reqs = L.map(e => ({ url: e, method: 'post', payload: '', muteHttpExceptions: true, headers: { Authorization: 'vapid t=' + jwt_(e.match(/^https:\/\/[^/]+/)[0]) + ', k=' + pub, TTL: '86400', Urgency: 'high' } }));
  const res = UrlFetchApp.fetchAll(reqs);
  let gone = 0, ok = 0;
  res.forEach((r, i) => { const c = r.getResponseCode(); if (c === 404 || c === 410) { delete S[L[i]]; gone++; } else if (c < 300) ok++; });
  if (gone) subs_(Object.keys(S).length ? S : { _: 0 });
  return ok;
}
function badge_(me) {
  if (!me.mgr) return { ok: true, n: 0 };
  const docs = load_().docs, W = Object.keys(docs).filter(p => p.indexOf('reqs/') === 0 && docs[p].v.st === 'wait').map(p => docs[p].v).sort((a, b) => b.t - a.t);
  const r = W[0], who = r && ((docs[(r.doc ? 'doctors/' : 'staff/') + r.s] || {}).v || {}).name;
  return { ok: true, n: W.length, last: r ? (who || '有人') + (r.doc ? '醫師' : '') + ' 申請 ' + Number(r.ym.slice(5)) + '/' + r.d + (r.d2 > r.d ? '～' + r.d2 : '') + ' ' + r.type : '' };
}
