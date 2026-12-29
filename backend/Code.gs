/**
 * PRIM Site ควบคุมงานก่อสร้าง: ฐานข้อมูล ล็อกอิน สิทธิ์ และที่เก็บไฟล์ (Google Apps Script)
 * ติดตั้ง: วางไฟล์นี้ใน script.google.com → เรียกใช้ setup 1 ครั้ง → Deploy เป็น Web app
 *   Execute as: Me / Who has access: Anyone → คัดลอก URL ที่ลงท้าย /exec ไปใส่ใน config.js
 * แยกจาก PRIM เดิม ใช้คนละโครงการสคริปต์และคนละ Google Sheet
 */
const SHEET_ID = '';  // ว่างไว้ = สร้าง Google Sheet "PRIM Site Database" ให้อัตโนมัติในบัญชีที่ติดตั้งสคริปต์
const CHUNK = 45000;                       // ขนาดข้อความต่อเซลล์ (เซลล์รับได้ไม่เกิน 50,000 ตัวอักษร)
const TOKEN_DAYS = 14;                     // อายุการเข้าสู่ระบบ (วัน)

let SS_ = null;
function ss_() { return SS_ || (SS_ = ssOpen_()); }
function ssOpen_() {
  const p = PropertiesService.getScriptProperties(); const id = p.getProperty('sheetId') || SHEET_ID;
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const act = SpreadsheetApp.getActiveSpreadsheet(); if (act) { p.setProperty('sheetId', act.getId()); return act; }
  const ss = SpreadsheetApp.create('PRIM Site Database'); p.setProperty('sheetId', ss.getId()); return ss;
}
function sheet_(name, header) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh && name === 'data') { const f = ss.getSheets()[0]; if (f && String(f.getRange(1, 1).getValue()) === 'key') { f.setName('data'); sh = f; } }
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold'); sh.setFrozenRows(1); }
  else if (sh.getLastColumn() < header.length) sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  return sh;
}
const DATA_H = ['key', 'updatedAt', 'updatedBy', 'deleted', 'json'];
const USER_H = ['username', 'displayName', 'role', 'salt', 'passHash', 'active', 'createdAt', 'lastLogin', 'status', 'note', 'memberId', 'org', 'pos', 'party', 'want'];
const LOG_H = ['time', 'user', 'action', 'key'];

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(e) { return out_({ ok: true, app: 'PRIM Site', time: Date.now(), hint: 'POST only' }); }
function doPost(e) {
  let req = {}; MEM_ = null;
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'bad_json' }); }
  try { return out_(route_(req)); } catch (err) { return out_({ ok: false, error: String(err && err.message || err) }); }
}

function hash_(salt, pass) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pass, Utilities.Charset.UTF_8);
  return d.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
// สิทธิ์: admin = ผู้ดูแลระบบ · manager = ทุกโครงการ · member = เฉพาะโครงการที่อยู่ในทีม · viewer = ดูอย่างเดียว (เฉพาะโครงการที่อยู่ในทีม)
// บุคคลภายนอก (งานควบคุมงาน): contractor = ผู้รับจ้าง · owner = ผู้ว่าจ้าง — เห็นเฉพาะโครงการควบคุมงานที่ถูกเพิ่มชื่อ และไม่เห็นบุคลากรของบริษัท
const ROLES = ['admin', 'manager', 'member', 'viewer', 'contractor', 'designer', 'owner'];
const PW_MIN = 8;                          // ความยาวขั้นต่ำของรหัสผ่านที่ตั้งใหม่
function role_(r) { r = String(r || ''); return r === 'editor' || !r ? 'member' : ROLES.indexOf(r) >= 0 ? r : 'viewer'; }   // 'editor' (รุ่นเดิม) → member
function users_() {
  const sh = sheet_('users', USER_H); const v = sh.getDataRange().getValues(); const out = [];
  for (let i = 1; i < v.length; i++) if (v[i][0]) out.push({ row: i + 1, username: String(v[i][0]), displayName: String(v[i][1]), role: role_(v[i][2]), salt: String(v[i][3]), passHash: String(v[i][4]), active: v[i][5] !== false && String(v[i][5]).toUpperCase() !== 'FALSE', createdAt: v[i][6], lastLogin: v[i][7], status: String(v[i][8] || ''), note: String(v[i][9] || ''), memberId: String(v[i][10] || ''), org: String(v[i][11] || ''), pos: String(v[i][12] || ''), party: String(v[i][13] || ''), want: String(v[i][14] || '') });
  return out;
}
function tokGet_(tok) { if (!/^[a-f0-9]{40,80}$/.test(tok)) return null; const c = cache_(), v = c.get('tk_' + tok) || PropertiesService.getScriptProperties().getProperty('tk_' + tok); if (v) c.put('tk_' + tok, v, 21600); try { return v ? JSON.parse(v) : null; } catch (e) { return null; } }
function tokPut_(tok, u) {
  const p = PropertiesService.getScriptProperties(); const now = Date.now(); const all = p.getProperties();
  Object.keys(all).forEach(k => { if (k.indexOf('tk_') === 0) { try { if (JSON.parse(all[k]).exp < now) p.deleteProperty(k); } catch (e) { p.deleteProperty(k); } } });
  p.setProperty('tk_' + tok, JSON.stringify({ u: u, exp: now + TOKEN_DAYS * 864e5 }));
}
function auth_(token) {
  if (!token) throw new Error('not_logged_in');
  const t = tokGet_(String(token)); if (!t || t.exp < Date.now()) throw new Error('not_logged_in');
  const u = users_().find(x => x.username === t.u && x.active); if (!u) throw new Error('not_logged_in');
  return u;
}
function log_(user, action, key) { try { sheet_('log', LOG_H).appendRow([new Date(), user, action, key || '']); } catch (e) {} }
function pub_(u) { return { username: u.username, displayName: u.displayName, role: u.role, active: u.active, lastLogin: u.lastLogin, status: u.status || '', note: u.note || '', createdAt: u.createdAt, memberId: u.memberId || '', org: u.org, pos: u.pos, party: u.party, want: u.want }; }

/* ═══════ ที่เก็บข้อมูล: อ่านเฉพาะแถวที่ใช้ และจำไว้ระหว่างทำงาน 1 คำสั่ง ═══════ */
let MEM_ = null;                           // ข้อมูลทั้งแผ่น data ของคำสั่งนี้
const cache_ = () => CacheService.getScriptCache();
function rowDoc_(r) {
  let json = ''; for (let c = 4; c < r.length; c++) json += String(r[c] == null ? '' : r[c]); const del = r[3] === true || String(r[3]).toUpperCase() === 'TRUE';
  return { key: String(r[0]), updatedAt: Number(r[1]) || 0, updatedBy: String(r[2] || ''), deleted: del, data: json && !del ? JSON.parse(json) : null };
}
function readAll_(since) {
  if (!MEM_ && since) { // มีของใหม่ไม่กี่แถว → อ่านเฉพาะแถวนั้น
    const sh = sheet_('data', DATA_H), n = sh.getLastRow(); if (n < 2) return [];
    const T = sh.getRange(2, 1, n - 1, 2).getValues(), hit = []; T.forEach((r, i) => { if (r[0] && Number(r[1]) > since) hit.push(i + 2); });
    if (hit.length <= 25) { const w = sh.getLastColumn(); return hit.map(i => rowDoc_(sh.getRange(i, 1, 1, w).getValues()[0])); }
  }
  if (!MEM_) MEM_ = sheet_('data', DATA_H).getDataRange().getValues();
  const out = []; for (let i = 1; i < MEM_.length; i++) { const r = MEM_[i]; if (r[0] && !(since && (Number(r[1]) || 0) <= since)) out.push(rowDoc_(r)); }
  return out;
}
function rowOf_(sh, key) { const n = sh.getLastRow(); if (n < 2) return 0; const K = sh.getRange(1, 1, n, 1).getValues(); for (let i = 1; i < K.length; i++) if (String(K[i][0]) === key) return i + 1; return 0; }
function doc_(key) {
  if (MEM_) { for (let i = 1; i < MEM_.length; i++) if (String(MEM_[i][0]) === key) return rowDoc_(MEM_[i]); return null; }
  const sh = sheet_('data', DATA_H), row = rowOf_(sh, key); return row ? rowDoc_(sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0]) : null;
}
function split_(json) { // ตัดเป็นช่วงให้พอดีเซลล์ และไม่ให้ช่วงใดขึ้นต้นด้วย ' ซึ่ง Google Sheets จะตัดทิ้ง
  const out = []; let i = 0; while (i < json.length) { let e = Math.min(json.length, i + CHUNK); while (e < json.length && json[e] === "'" && e > i + 1) e--; out.push(json.slice(i, e)); i = e; } return out.length ? out : [''];
}
function write_(key, data, by, del) {
  const sh = sheet_('data', DATA_H), row = rowOf_(sh, key) || sh.getLastRow() + 1, parts = split_(del ? '' : JSON.stringify(data)), ts = Date.now();
  const width = Math.max(sh.getLastColumn(), 4 + parts.length), vals = [key, ts, by, !!del].concat(parts); while (vals.length < width) vals.push('');
  if (width > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns()); if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  const g = sh.getRange(row, 1, 1, width); g.setNumberFormat('@'); sh.getRange(row, 2).setNumberFormat('0'); g.setValues([vals.map((v, i) => i === 1 ? v : i === 3 ? (v ? 'TRUE' : 'FALSE') : String(v))]);
  SpreadsheetApp.flush(); if (MEM_) { while (MEM_.length < row) MEM_.push(['']); MEM_[row - 1] = vals; } bump_(); return ts;
}
function bump_() { cache_().put('lw', String(Date.now()), 21600); }   // เวลาที่ข้อมูลเปลี่ยนล่าสุด: ถ้าไม่มีอะไรใหม่ไม่ต้องอ่านชีต

/* ═══════ เอกสาร: ส่งเฉพาะรายการที่เปลี่ยน หลายคนแก้คนละเอกสารพร้อมกันได้ ═══════ */
function docsPatch_(cur, p) {
  const J = x => JSON.stringify(x === undefined ? null : x), n = JSON.parse(J(cur)), bad = () => { throw new Error('conflict'); };
  [['docs', 'ch'], ['rq', 'rq']].forEach(([f, k]) => { arr_(p[k]).forEach(([id, was, now]) => { const L = n[f] = arr_(n[f]), i = L.findIndex(x => x.id === id), c = i < 0 ? null : L[i];
    if (J(c) === J(now)) return; if (J(c) !== J(was)) bad(); if (now && now.id !== id) bad(); if (f === 'docs' && now && !c && L.some(x => x.no === now.no)) bad();
    if (!now) L.splice(i, 1); else if (i < 0) L.push(now); else L[i] = now; }); });
  arr_(p.cfg).forEach(([k, was, now]) => { if (['flows', 'def', 'au', 'np', 'forms', 'wet', 'lg', 'on', 'ow', 'px', 'fx'].indexOf(k) < 0) bad(); if (J(n[k]) === J(now)) return; if (n[k] !== undefined && J(n[k]) !== J(was)) bad(); n[k] = now; });
  return n;
}
function docs_(u, q) {
  const id = String(q.key || '').replace(/^sdocs\//, ''), pr = doc_('projects/' + id); if (!pr || !pr.data || pr.deleted || !(full_(u) || guest_(u, pr.data))) return { ok: false, error: 'forbidden' };
  const od = doc_('sdocs/' + id), was = od && !od.deleted ? od.data : null; let n = q.data;
  if (was) { try { if (!q.patch) throw new Error('conflict'); n = docsPatch_(was, q.patch); } catch (e) { if (e.message !== 'conflict') throw e; return { ok: true, conflict: true, updatedAt: od.updatedAt, data: was }; } }
  else if (!n) return { ok: false, error: 'คนกลางต้องตั้งค่าเอกสารของโครงการก่อน' };
  const er = docsGuard_(u, was, n); if (er) return { ok: false, error: er };
  const ts = write_('sdocs/' + id, n, u.username, false); log_(u.username, 'docs', id); return { ok: true, updatedAt: ts, data: n };
}

/* ═══════ ไฟล์ (รูป แบบ เอกสารแนบ) เก็บใน Google Drive โฟลเดอร์ "PRIM Site Files" แยกตามโครงการ ═══════ */
const FILE_H = ['id', 'driveId', 'project', 'mime', 'name', 'size', 'by', 'at'], FILE_MAX = 20 * 1024 * 1024;
function folder_(pid) {
  const P = PropertiesService.getScriptProperties(), get = (k, name, par) => { const id = P.getProperty(k); if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} } const f = par ? par.createFolder(name) : DriveApp.createFolder(name); P.setProperty(k, f.getId()); return f; };
  const root = get('fRoot', 'PRIM Site Files'); if (!pid) return root; const pr = doc_('projects/' + pid), p = pr && pr.data || {};
  return get('f_' + pid, String([p.code, p.name].filter(Boolean).join(' ') || pid).slice(0, 120), root);
}
function fileRow_(id) {
  const c = cache_().get('fl_' + id); if (c) return JSON.parse(c); const sh = sheet_('files', FILE_H), row = rowOf_(sh, id); if (!row) return null;
  const r = sh.getRange(row, 1, 1, FILE_H.length).getValues()[0], o = { id: id, d: String(r[1]), pid: String(r[2]), mime: String(r[3]), name: String(r[4]), size: +r[5] || 0, by: String(r[6]) }; cache_().put('fl_' + id, JSON.stringify(o), 21600); return o;
}
const FILE_ID = /^(ph|dw|dt|fl)[a-z0-9]{6,40}$/;
function fileUp_(u, q) {
  const id = String(q.id), pid = String(q.pid || ''), b = String(q.b64 || ''); if (!FILE_ID.test(id) || !b) return { ok: false, error: 'ข้อมูลไฟล์ไม่ถูกต้อง' };
  if (u.role === 'viewer' || (pid ? !site_ok_(u, pid) : !full_(u))) return { ok: false, error: 'forbidden' }; if (b.length * 0.75 > FILE_MAX + 4) return { ok: false, error: 'ไฟล์ใหญ่เกิน 20 MB' };
  const was = fileRow_(id); if (was) return was.by === u.username ? { ok: true } : { ok: false, error: 'forbidden' };
  const mime = /^[\w.+-]+\/[\w.+-]+$/.test(String(q.mime)) ? String(q.mime) : 'application/octet-stream', name = String(q.name || id).replace(/[\\\/:*?"<>|\u0000-\u001f]+/g, '_').slice(0, 160);
  const f = folder_(pid).createFile(Utilities.newBlob(Utilities.base64Decode(b), mime, name));
  sheet_('files', FILE_H).appendRow([id, f.getId(), pid, mime, "'" + name, f.getSize(), u.username, new Date()]); return { ok: true };
}
function canFile_(u, r) { // คนภายนอกเปิดได้เฉพาะไฟล์ที่อยู่ในข้อมูลที่ตัวเองมีสิทธิ์เห็น
  if (full_(u) || r.by === u.username) return true; if (!ext_(u)) return false; const k = 'cf_' + u.username + '_' + r.id, c = cache_(); if (c.get(k)) return true;
  const id = r.id.indexOf('dt') === 0 ? 'dw' + r.id.slice(2) : r.id, ok = syncExt_(u, 0).docs.some(d => d.data && JSON.stringify(d.data).indexOf('"' + id + '"') >= 0); if (ok) c.put(k, '1', 300); return ok;
}
function fileGet_(u, q) {
  const id = String(q.id), r = FILE_ID.test(id) ? fileRow_(id) : null; if (!r) return { ok: false, error: 'ไม่พบไฟล์' }; if (!canFile_(u, r)) return { ok: false, error: 'forbidden' };
  return { ok: true, mime: r.mime, name: r.name, b64: Utilities.base64Encode(DriveApp.getFileById(r.d).getBlob().getBytes()) };
}

/* ═══════ ติดตั้งและสำรองข้อมูล ═══════ */
function setup() { // กด "เรียกใช้" 1 ครั้งตอนติดตั้ง: ขอสิทธิ์ สร้างชีตและโฟลเดอร์ ตั้งสำรองข้อมูลทุกคืน
  sheet_('data', DATA_H); sheet_('users', USER_H); sheet_('log', LOG_H); sheet_('files', FILE_H); folder_('');
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'backupNightly')) ScriptApp.newTrigger('backupNightly').timeBased().atHour(2).everyDays(1).create();
  backupNightly(); const m = 'ติดตั้งเรียบร้อย ฐานข้อมูล: ' + ss_().getUrl(); console.log(m); return m;
}
function backupNightly() { // เก็บสำเนาฐานข้อมูล 30 วันล่าสุด (รูปและไฟล์อยู่ใน Drive อยู่แล้ว)
  const P = PropertiesService.getScriptProperties(); let b = null; try { b = DriveApp.getFolderById(P.getProperty('fBackup')); } catch (e) {} if (!b) { b = folder_('').createFolder('Backup ฐานข้อมูล'); P.setProperty('fBackup', b.getId()); }
  DriveApp.getFileById(ss_().getId()).makeCopy('PRIM Site Database ' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HHmm'), b);
  const L = [], it = b.getFiles(); while (it.hasNext()) L.push(it.next()); L.sort((x, y) => y.getDateCreated() - x.getDateCreated()).slice(30).forEach(f => f.setTrashed(true));
}

/* ═══════ สิทธิ์เข้าถึงข้อมูล (กรองที่ฝั่งฐานข้อมูล ไม่ใช่แค่ซ่อนหน้าจอ) ═══════ */
const full_ = u => u.role === 'admin' || u.role === 'manager';
const pid_ = key => String(key).replace(/^projects\//, '');
const arr_ = a => Array.isArray(a) ? a : [];
function assigned_(t, mid) { return !!mid && (arr_(t.assignees).indexOf(mid) >= 0 || Object.keys(t.daily || {}).some(d => arr_(t.daily[d]).indexOf(mid) >= 0)); }
function inProject_(p, mid) { return !!mid && (arr_(p.team).some(x => x && x.id === mid) || arr_(p.tasks).some(t => assigned_(t, mid))); }
const isSite_ = p => !!p && p.kind === 'site';
const ext_ = u => u.role === 'contractor' || u.role === 'owner' || u.role === 'designer';
const guest_ = (u, p) => ext_(u) && isSite_(p) && arr_(p.guests).some(g => g && g.u === u.username);
const planOpen_ = p => !isSite_(p) || !p.sv || p.sv.state === 'draft';   // งานควบคุมงาน: แก้แผนได้เฉพาะตอนเป็นร่าง
function leads_(u, p) { return planOpen_(p) && u.role === 'member' && !!u.memberId && arr_(p.team).some(x => x && x.id === u.memberId && x.lead === true); }
function conPlan_(u, p) { return false; }   // แก้แผนหลักได้เฉพาะคนกลาง (admin)
function canPlan_(u, p) { return full_(u) || leads_(u, p); }
function members_() { const d = doc_('team/main'); return d && d.data ? arr_(d.data.members) : []; }

// โครงการที่ผู้ใช้ไม่มีสิทธิ์เห็น → ส่งเฉพาะข้อมูลวันเวลาเพื่อคำนวณ "ไม่ว่าง" (ไม่มีชื่อโครงการ ชื่องาน หรือ % ใด ๆ ที่ระบุตัวโครงการได้)
function shadow_(p) {
  return { id: 'x_' + hash_('shadow', String(p.id)).slice(0, 12), shadow: true, name: 'โครงการอื่น', code: '', color: '#98a1b2', startDate: p.startDate, workdays: p.workdays, holidays: p.holidays, status: p.status, updatedAt: p.updatedAt, createdAt: 0, team: [],
    tasks: arr_(p.tasks).map(t => ({ id: t.id, type: t.type, parent: t.parent, name: 'ไม่ว่าง', dur: t.dur, plannedStart: t.plannedStart, actualStart: t.actualStart, actualFinish: t.actualFinish, pct: t.pct, dp: t.dp, preds: t.preds, assignees: t.assignees, daily: t.daily, slots: t.slots, pslots: t.pslots })) };
}
function sync_(u, since, scope) {
  const time = Date.now(); const links = {};
  if (ext_(u)) return syncExt_(u, since, scope);
  if (full_(u)) {
    const guests = []; users_().forEach(x => { if (x.memberId) links[x.memberId] = x.username; if (ext_(x) && x.active) guests.push({ u: x.username, name: x.displayName, role: x.role }); });
    const sc = u.role + '|' + u.memberId; const isFull = !since || (scope !== undefined && scope !== sc);
    return { ok: true, time: time, full: isFull, scope: sc, docs: readAll_(isFull ? 0 : since), user: pub_(u), links: links, guests: guests, staff: staff_() };
  }
  const all = readAll_(0); const team = all.find(d => d.key === 'team/main'); const members = team && team.data ? arr_(team.data.members) : [];
  const mid = members.some(m => m.id === u.memberId) ? u.memberId : '';
  const P = all.filter(d => d.key.indexOf('projects/') === 0 && !d.deleted && d.data);
  const vis = P.filter(d => inProject_(d.data, mid)); const led = vis.filter(d => leads_(u, d.data)); const hid = P.filter(d => vis.indexOf(d) < 0);
  const sc = hash_('scope', [u.role, mid, vis.map(d => d.key).join(','), led.map(d => d.key).join(',')].join('|'));
  const isFull = !since || scope !== sc;
  const docs = vis.filter(d => isFull || d.updatedAt > since);
  const teamCh = !!team && team.updatedAt > since;
  if (team && (isFull || docs.length || teamCh)) {
    const near = {}, mine = {}; if (mid) { near[mid] = 1; mine[mid] = 1; }
    vis.forEach(d => { const L = led.indexOf(d) >= 0; const add = id => { near[id] = 1; if (L) mine[id] = 1; };
      arr_(d.data.team).forEach(x => add(x.id)); arr_(d.data.tasks).forEach(t => { arr_(t.assignees).forEach(add); Object.keys(t.daily || {}).forEach(k => arr_(t.daily[k]).forEach(add)); }); });
    // เบอร์โทร/อีเมล เห็นเฉพาะของตัวเอง หรือคนในโครงการที่ตัวเองเป็นหัวหน้า
    const list = members.filter(m => near[m.id] || (led.length && m.active !== false)).map(m => { const o = Object.assign({}, m); if (!mine[m.id]) { delete o.phone; delete o.email; } return o; });
    docs.push({ key: 'team/main', updatedAt: team.updatedAt, updatedBy: '', deleted: false, data: { members: list } });
  }
  const out = { ok: true, time: time, full: isFull, scope: sc, docs: docs, user: Object.assign(pub_(u), { memberId: mid }) };
  if (isFull || hid.some(d => d.updatedAt > since)) out.shadow = led.length ? hid.filter(d => d.data.status !== 'closed' && !isSite_(d.data)).map(d => shadow_(d.data)) : [];
  return out;
}

/* ═══════ % ความก้าวหน้า + ประวัติการแก้ไข ═══════ */
const LOG_MAX = 40;
const isDate_ = s => typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s);
function dpKeys_(t) { return Object.keys(t && t.dp || {}).filter(isDate_).sort(); }
function pctOf_(t) { const k = dpKeys_(t); return k.length ? Math.min(100, Math.round(k.reduce((s, d) => s + (+t.dp[d] || 0), 0) * 10) / 10) : (+(t && t.pct) || 0); }
function plog_(t, u, from, to, date, note) { t.plog = arr_(t.plog).concat([{ at: Date.now(), by: u.displayName || u.username, d: date || '', from: from, to: to, note: note || '' }]).slice(-LOG_MAX); }
function dpInit_(t, est, d) { // งานเดิมที่มีแค่ % สะสม → ใช้ค่ากระจายรายวันที่โปรแกรมคำนวณมา (ตรวจผลรวมก่อนใช้)
  if (dpKeys_(t).length) return; const from = pctOf_(t); t.dp = {}; if (!(from > 0)) return;
  Object.keys(est || {}).filter(isDate_).forEach(k => { const n = +est[k]; if (isFinite(n) && n >= 0) t.dp[k] = n; });
  if (Math.abs(dpKeys_(t).reduce((s, k) => s + t.dp[k], 0) - from) > 0.5) { t.dp = {}; t.dp[isDate_(t.actualStart) && t.actualStart <= d ? t.actualStart : d] = from; }
}
function dpSync_(t) {
  let c = 0, hit = ''; const ks = dpKeys_(t); ks.forEach(k => { c += +t.dp[k] || 0; if (!hit && c >= 99.995) hit = k; });
  t.pct = Math.min(100, Math.round(c * 10) / 10); const first = ks.find(k => +t.dp[k] > 0);
  if (first && (!t.actualStart || first < t.actualStart)) t.actualStart = first; t.actualFinish = hit || '';
}
function progress_(u, q) {
  if (u.role === 'viewer' || ext_(u)) return { ok: false, error: 'read_only' };
  const key = String(q.key); const ex = /^projects\//.test(key) ? doc_(key) : null; if (!ex || !ex.data) return { ok: false, error: 'forbidden' };
  const p = ex.data; if (isSite_(p)) return { ok: false, error: 'โครงการนี้เป็นงานควบคุมงาน — บันทึก % ผ่านหน้าตรวจความก้าวหน้า' };
  const t = arr_(p.tasks).find(x => +x.id === +q.taskId && x.type !== 'summary');
  if (!t || !(canPlan_(u, p) || (assigned_(t, u.memberId) && members_().some(m => m.id === u.memberId)))) return { ok: false, error: 'forbidden' };
  const d = String(q.date), v0 = Number(q.value); const max = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  if (!isDate_(d) || d > max || !isFinite(v0) || v0 < 0 || v0 > 100) return { ok: false, error: 'วันที่หรือ % ไม่ถูกต้อง' };
  const from = pctOf_(t);
  dpInit_(t, q.est, d);
  const other = dpKeys_(t).reduce((s, k) => k === d ? s : s + (+t.dp[k] || 0), 0);
  t.dp[d] = Math.round(Math.max(0, Math.min(v0, 100 - other)) * 100) / 100;
  dpSync_(t);
  plog_(t, u, from, t.pct, d, String(q.note || '').trim().slice(0, 500)); p.updatedAt = Date.now();
  const ts = write_(key, p, u.username, false); log_(u.username, 'progress', key + '#' + t.id + ' ' + from + '→' + t.pct);
  return { ok: true, doc: { key: key, updatedAt: ts, updatedBy: u.username, deleted: false, data: p } };
}
// ร่างแผนเริ่มต้นของโครงการที่ผู้ควบคุมงานคนนี้สร้างเอง และยังไม่ได้ส่งให้คนกลางอนุมัติ
const drOwn_ = (u, p) => u.role === 'manager' && isSite_(p) && !p.draftOf && !!p.mk && p.mk === u.username && (p.sv || {}).state === 'draft' && !arr_((p.sv || {}).base).length;
function mgrKeep_(u, old, d) { // สิ่งที่ผู้ควบคุมงานกำหนดเองไม่ได้: ผู้ใช้ภายนอก ความก้าวหน้า สถานะการจ่ายเงิน และการแก้ไขสัญญา
  if (!isSite_(d) || d.draftOf) return 'forbidden'; if (!String(d.name || '').trim()) return 'กรุณาระบุชื่อโครงการ'; d.guests = arr_(old && old.guests);
  const c = d.contract = Object.assign({}, d.contract); c.ext = []; c.inst = arr_(c.inst).map(x => { const o = Object.assign({}, x); ['st', 'at', 'ded'].forEach(k => delete o[k]); return o; }); const f = finClean_(c.fin || {}); if (typeof f === 'string') return f; c.fin = f;
  const was = {}; arr_(old && old.tasks).forEach(t => { was[t.id] = t; }); arr_(d.tasks).forEach(t => { const o = was[t.id] || {}; t.pct = +o.pct || 0; t.actualStart = o.actualStart || ''; t.actualFinish = o.actualFinish || ''; if (o.dp) t.dp = o.dp; else delete t.dp; }); return '';
}
function set_(u, q) {
  const key = String(q.key), del = q.action === 'delete', isP = key.indexOf('projects/') === 0; const ex = doc_(key); const old = ex && !ex.deleted ? ex.data : null;
  const con = !!old && conPlan_(u, old) && isP && !del;
  const mgr = isP && !del && (old ? drOwn_(u, old) : u.role === 'manager' && !ex); // ผู้ควบคุมงานสร้างโครงการได้ และแก้ได้เฉพาะร่างแผนเริ่มต้นของโครงการที่ตัวเองสร้าง
  if (u.role !== 'admin' && !mgr) return { ok: false, error: 'forbidden' };
  if (del) { const ts = write_(key, null, u.username, true); log_(u.username, 'delete', key); return { ok: true, updatedAt: ts }; }
  if (!q.data || typeof q.data !== 'object') return { ok: false, error: 'bad_data' };
  // กันบันทึกทับ: ถ้ามีคนอื่นบันทึกหลังจากที่เครื่องนี้โหลดไป ให้ส่งข้อมูลล่าสุดกลับไปรวมก่อน
  if (ex && q.base === undefined) return { ok: false, error: 'โปรแกรมเป็นรุ่นเก่า กรุณารีเฟรชหน้าเว็บ (Ctrl+F5)' };
  if (ex && Number(q.base) !== ex.updatedAt) return { ok: true, conflict: true, doc: view_(u, ex) };
  const data = con ? conMerge_(old, q.data) : q.data;
  if (isP) {
    if (mgr) { const er = mgrKeep_(u, old, data); if (er) return { ok: false, error: er }; }
    if (old ? old.mk : u.username) data.mk = old ? old.mk : u.username; else delete data.mk;
    siteKeep_(u, old, data);
    const was = {}; arr_(old && old.tasks).forEach(t => { was[t.id] = t; });
    arr_(data.tasks).forEach(t => { const o = was[t.id]; if (o && o.plog) t.plog = o.plog; else delete t.plog; const a = pctOf_(o), b = pctOf_(t); if (t.type !== 'summary' && a !== b) plog_(t, u, a, b); });
    if (!full_(u) && !con) { const L = {}; arr_(old.team).forEach(x => { if (x.lead === true) L[x.id] = 1; }); // หัวหน้าโครงการแต่งตั้งหัวหน้าเพิ่มเองไม่ได้
      data.team = arr_(data.team).map(x => { const o = Object.assign({}, x); if (L[x.id]) o.lead = true; else delete o.lead; return o; }); }
  }
  const ts = write_(key, data, u.username, false); log_(u.username, 'set', key); return { ok: true, updatedAt: ts };
}

/* ═══════ งานควบคุมงานก่อสร้าง (kind = 'site') ═══════
 * sv.state: draft = ร่างแผน · sent = รออนุมัติ · ok = อนุมัติแล้ว (ล็อก)
 * sv.base[]: แผนที่อนุมัติแต่ละ Rev. {rev, at, by, reason, plan: {taskId: [วันเริ่ม, วันเสร็จ, น้ำหนัก]}}
 * sv.rounds[]: รอบรายสัปดาห์ {id: วันตัดรอบ, items: {taskId: {c: % เสนอ, q: ปริมาณ, n: หมายเหตุ, s: d|s|ok|adj|ret, v: % รับรอง, rn: เหตุผล, p: ครั้งก่อน}}}
 * sv.amend (ในร่าง): สัญญาแก้ไขเพิ่มเติม {no, date, days: เพิ่ม/ลดวัน, value: มูลค่าสัญญาใหม่} → เมื่ออนุมัติจะต่อท้าย contract.ext[]
 * base[k].end: ภาพของแผนเดิม ณ วันที่เลิกใช้ {at, date, ver, con, cal, t[]} ใช้เปิดดูย้อนหลัง · base[k].from = [% ก่อนเปลี่ยน, % หลังคิดใหม่] · base[k].carry = {taskId: [% เดิม, % ใหม่]}
 * % ในแผนงาน (dp/pct) = ค่าที่รับรองแล้วเท่านั้น และเปลี่ยนได้เฉพาะตอนปิดรอบโดยผู้ดูแลระบบ/ผู้จัดการ */
const today_ = () => Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
const addDay_ = (d, n) => new Date(Date.parse(d + 'T00:00:00Z') + n * 864e5).toISOString().slice(0, 10);
function nextCut_(sv) {
  const last = arr_(sv.rounds).filter(x => x.closedAt).map(x => x.id).sort().pop() || ''; let d = today_(); if (last >= d) d = addDay_(last, 1);
  const cut = isFinite(+sv.cut) ? +sv.cut : 6; for (let i = 0; i < 7; i++) { if (new Date(d + 'T00:00:00Z').getUTCDay() === cut) break; d = addDay_(d, 1); } return d;
}
const w_ = t => t.weight !== '' && t.weight != null && isFinite(+t.weight) ? +t.weight : Math.max(1, +t.dur || 0);
const leaf_ = p => arr_(p.tasks).filter(t => t.type !== 'summary');
function total_(p, fn) { let w = 0, a = 0; leaf_(p).forEach(t => { const k = w_(t); w += k; a += k * fn(t) / 100; }); return w ? Math.round(a / w * 10000) / 100 : 0; }
const PLAN_F = ['id', 'type', 'parent', 'name', 'abbr', 'wbs', 'dur', 'plannedStart', 'weight', 'note', 'preds', 'qty', 'unit'];
const num_ = v => v !== '' && v != null && isFinite(+v) && +v > 0 ? +v : 0;
// % ของงานเดิมเมื่อเนื้องานเปลี่ยน: มีปริมาณ → ปริมาณที่ทำแล้ว/ปริมาณใหม่ · ไม่มีปริมาณแต่มูลค่าเปลี่ยน → มูลค่างานที่ทำแล้ว/มูลค่าใหม่ · นอกนั้นคง % เดิม
function carry_(o, n) {
  const pct = pctOf_(o), q0 = num_(o.qty), q1 = num_(n.qty), w0 = num_(o.weight), w1 = num_(n.weight);
  if (q0 && q1 && String(o.unit || '') === String(n.unit || '')) { if (q0 === q1) return { pct: pct, same: true }; const done = pct * q0 / 100; return { pct: Math.min(100, Math.round(done / q1 * 10000) / 100), over: done > q1 * 1.002, done: done }; }
  if (w0 && w1 && w0 !== w1) return { pct: Math.min(100, Math.round(pct * w0 / w1 * 100) / 100) };
  return { pct: pct, same: q0 === q1 };
}
function rescale_(t, v) { // ปรับ % สะสมรายวันให้รวมเท่าค่าใหม่ โดยคงวันที่ทำงานเดิม
  const ks = dpKeys_(t), from = ks.reduce((s, k) => s + (+t.dp[k] || 0), 0); if (!(v > 0)) { delete t.dp; t.pct = 0; t.actualFinish = ''; return; }
  if (!ks.length || !(from > 0)) { t.pct = Math.round(v * 10) / 10; if (v < 99.995) t.actualFinish = ''; return; }
  let sum = 0; ks.forEach(k => { t.dp[k] = Math.round(t.dp[k] * v / from * 100) / 100; sum += t.dp[k]; }); const z = ks[ks.length - 1]; t.dp[z] = Math.round((t.dp[z] + v - sum) * 100) / 100; dpSync_(t);
}
function snapEnd_(p, now, ver) {
  const keep = ['id', 'type', 'parent', 'name', 'wbs', 'dur', 'plannedStart', 'weight', 'qty', 'unit', 'preds', 'pct', 'dp', 'actualStart', 'actualFinish', 'rb'];
  return JSON.parse(JSON.stringify({ at: now, date: today_(), ver: ver, con: p.contract || {}, cal: { startDate: p.startDate, workdays: p.workdays, holidays: p.holidays }, t: arr_(p.tasks).map(t => { const o = {}; keep.forEach(k => { const v = t[k]; if (v !== undefined && v !== '' && v !== null && !(Array.isArray(v) && !v.length)) o[k] = v; }); return o; }) }));
}
// คำนวณเงินประกันผลงานและหักคืนเงินล่วงหน้าต่องวด (โค้ดเดียวกันทั้งหน้าจอและฐานข้อมูล) งวดที่ขอเบิกแล้วใช้ยอดที่ล็อกไว้ใน ded
function finCalc_(c, val) {
  const RT = x => { const a = c.fin && c.fin.adv || {}; return a.each ? +(a.recs || {})[x.id] || 0 : +a.rec || 0; }, r2 = n => Math.round((+n || 0) * 100) / 100, f = c && c.fin || {}, L = c && Array.isArray(c.inst) ? c.inst : [], R = f.ret && f.ret.on ? +f.ret.pct || 0 : 0, A = f.adv && f.adv.on, adv = A ? r2(f.adv.amt || val * (+f.adv.pct || 0) / 100) : 0;
  let left = r2(adv - L.reduce((s, x) => s + (x.st && x.ded ? +x.ded.a || 0 : 0), 0)); const open = L.filter(x => !x.st), last = open[open.length - 1];
  const rows = L.map(x => { const g = +x.amt || 0; let r = 0, a = 0; if (x.st) { r = x.ded ? +x.ded.r || 0 : 0; a = x.ded ? +x.ded.a || 0 : 0; } else { r = r2(g * R / 100); a = Math.max(0, r2(Math.min(left, x === last ? g - r : g * RT(x) / 100, g - r))); left = r2(left - a); } return { r: r, a: a, net: r2(g - r - a) }; });
  return { adv: adv, rows: rows, ret: r2(rows.reduce((s, x) => s + x.r, 0)), left: Math.max(0, left) };
}
function accClean_(p, a) { const o = { tasks: {}, f: '', f0: '' }, T = a && a.tasks || {}; Object.keys(T).forEach(k => { const t = leaf_(p).find(z => +z.id === +k), n = Math.round(Number(T[k].rem)); if (t && n >= 0 && n <= 3650) o.tasks[k] = { rem: n, from: Math.round(Number(T[k].from) || 0), m: String(T[k].m || '').trim().slice(0, 200) }; }); if (!Object.keys(o.tasks).length) return 'ยังไม่ได้เลือกงานที่จะเร่ง'; if (Object.keys(o.tasks).some(k => !o.tasks[k].m)) return 'ใส่มาตรการของทุกงานที่เร่ง'; ['f', 'f0'].forEach(k => { if (isDate_(a[k])) o[k] = a[k]; }); return o; }
const conVal_ = c => arr_(c && c.ext).reduce((v, x) => +x.value > 0 ? +x.value : v, +(c && c.value) || 0);
function finClean_(f) { const r = f.ret || {}, a = f.adv || {}, k = v => isFinite(+v) && +v > 0 && +v <= 100, o = { ret: { on: !!r.on, pct: +r.pct || 0, days: Math.max(0, Math.round(+r.days || 0)) }, adv: { on: !!a.on, pct: +a.pct || 0, rec: +a.rec || 0 } }; if (a.each) { o.adv.each = true; o.adv.recs = {}; Object.keys(a.recs || {}).forEach(i => { const v = +a.recs[i] || 0; if (v >= 0 && v <= 100) o.adv.recs[i] = v; }); } if ((r.on && !k(r.pct)) || (a.on && (!k(a.pct) || (!a.each && !k(a.rec))))) return 'ตัวเลือกการเงินต้องอยู่ระหว่าง 0–100%'; return o; }
// เงื่อนไขการจ่ายงวดงาน: pct = ความคืบหน้ารวม, task = งานที่เลือกเสร็จครบ, and / or = ใช้ทั้งสองอย่าง
function instClean_(x, amt) { const c = ['pct', 'task', 'and', 'or'].indexOf(x.cond) >= 0 ? x.cond : 'pct', o = { id: String(x.id), name: String(x.name || '').trim().slice(0, 200), cond: c, pct: c === 'task' ? '' : Number(x.pct), tks: c === 'pct' ? [] : arr_(x.tks).map(Number).filter(n => n > 0), amt: amt }; return c !== 'pct' && !o.tks.length ? 'งวดงานยังไม่ได้เลือกงานที่ต้องเสร็จ' : o; }
function under_(p, id) { const T = arr_(p.tasks), t = T.find(k => +k.id === +id); if (!t) return []; if (t.type !== 'summary') return [t]; return T.filter(k => +k.parent === +id).reduce((a, k) => a.concat(under_(p, k.id)), []); }
function instMet_(p, x) { const c = x.cond || 'pct', P = total_(p, pctOf_) >= (+x.pct || 0) - 0.01, K = arr_(x.tks), T = K.length > 0 && K.every(id => { const L = under_(p, id); return L.length > 0 && L.every(t => pctOf_(t) >= 99.95); }); return c === 'pct' ? P : c === 'task' ? T : c === 'and' ? P && T : P || T; }
function amend_(a) { // ตรวจข้อมูลสัญญาแก้ไขเพิ่มเติม; คืนค่า null = ไม่แก้สัญญา, ข้อความ = ไม่ถูกต้อง
  if (!a) return null; const days = a.days === '' || a.days == null ? 0 : Number(a.days), value = a.value === '' || a.value == null ? '' : Number(a.value);
  if (!isFinite(days) || Math.round(days) !== days || Math.abs(days) > 3650) return 'จำนวนวันที่ขยายไม่ถูกต้อง'; if (value !== '' && !(isFinite(value) && value > 0)) return 'มูลค่าสัญญาใหม่ไม่ถูกต้อง';
  if (a.date && !isDate_(a.date)) return 'วันที่แก้ไขสัญญาไม่ถูกต้อง'; const o = { no: String(a.no || '').trim().slice(0, 60), date: a.date || '', days: days, value: value };
  if (Array.isArray(a.inst)) { o.inst = []; for (const x of a.inst) { const pct = Number(x.pct), amt = Number(x.amt); if (!(pct >= 0 && pct <= 100) || !(amt > 0)) return 'ข้อมูลงวดงานไม่ถูกต้อง'; const y = instClean_(x, amt); if (typeof y === 'string') return y; if (x.st) { y.st = String(x.st); y.at = String(x.at || ''); if (x.ded) y.ded = x.ded; } o.inst.push(y); } }
  if (a.fin) { o.fin = finClean_(a.fin); if (typeof o.fin === 'string') return o.fin; }
  return o;
}
function conMerge_(old, inp) { // ผู้รับจ้างแก้ได้เฉพาะข้อมูลแผน ส่วนอื่นใช้ค่าในฐานข้อมูล
  const d = JSON.parse(JSON.stringify(old)); const was = {}; arr_(old.tasks).forEach(t => { was[t.id] = t; });
  d.tasks = arr_(inp.tasks).map(t => { const o = Object.assign({ actualStart: '', actualFinish: '', pct: 0, assignees: [], daily: {}, slots: ['AM', 'PM'], pslots: {} }, was[t.id] ? JSON.parse(JSON.stringify(was[t.id])) : {}); PLAN_F.forEach(k => { if (t[k] !== undefined) o[k] = t[k]; }); return o; });
  ['startDate', 'workdays', 'holidays', 'nextTask'].forEach(k => { if (inp[k] !== undefined) d[k] = inp[k]; }); d.updatedAt = Date.now(); return d;
}
function siteKeep_(u, old, data) { // สิ่งที่เปลี่ยนผ่านการบันทึกแผนปกติไม่ได้
  if (!isSite_(old)) { if (isSite_(data)) data.sv = Object.assign({ mode: 'portal', cut: 6 }, data.sv || {}, { state: 'draft', base: [], rounds: [] }); return; }
  if (data.kind !== 'site' && !(full_(u) && data.kind === 'team' && !arr_(old.sv && old.sv.base).length)) data.kind = 'site';
  if (data.kind !== 'site') return;
  const n = data.sv || {}; data.sv = JSON.parse(JSON.stringify(old.sv || { state: 'draft', base: [], rounds: [] }));
  if (full_(u)) { if (n.mode === 'portal' || n.mode === 'self') data.sv.mode = n.mode; if (n.cut !== undefined && +n.cut >= 0 && +n.cut <= 6) data.sv.cut = +n.cut; }
  ['contract', 'guests', 'draftOf'].forEach(k => { if (k === 'draftOf' || !full_(u) || data[k] === undefined) { if (old[k] === undefined) delete data[k]; else data[k] = old[k]; } });
  if (arr_(old.sv && old.sv.base).length) { // อนุมัติแผนแล้ว: เนื้องาน เวลา และการแก้ไขสัญญา เปลี่ยนได้ผ่านการออก Rev. ใหม่เท่านั้น
    data.tasks = JSON.parse(JSON.stringify(arr_(old.tasks))); ['startDate', 'workdays', 'holidays', 'nextTask'].forEach(k => { data[k] = old[k]; });
    if (data.contract) data.contract = Object.assign({}, data.contract, { ext: arr_(old.contract && old.contract.ext), inst: arr_(old.contract && old.contract.inst), value: old.contract && old.contract.value, start: old.contract && old.contract.start, end: old.contract && old.contract.end }); if (data.contract) { const oc = old.contract || {}, of = oc.fin || {}, lk = (of.adv && of.adv.st) || (of.ret && of.ret.st) || arr_(oc.inst).some(x => x.st), nf = lk ? of : finClean_(data.contract.fin || {}); data.contract.fin = typeof nf === 'string' ? of : nf; }
  }
  if (data.sv.state === 'ok' || !full_(u)) { const was = {}; arr_(old.tasks).forEach(t => { was[t.id] = t; });
    arr_(data.tasks).forEach(t => { const o = was[t.id] || {}; ['pct', 'actualStart', 'actualFinish'].forEach(k => { t[k] = o[k] === undefined ? (k === 'pct' ? 0 : '') : o[k]; }); if (o.dp) t.dp = o.dp; else delete t.dp; }); }
}
function view_(u, d) { // ข้อมูลที่บุคคลภายนอกเห็น
  if (!d || !d.data || !ext_(u)) return d; if (['sdocs/', 'ssig/', 'sdraw/', 'sday/', 'svday/', 'sman/', 'sncr/', 'seot/', 'swk/'].some(k => d.key.indexOf(k) === 0)) return d; const p = JSON.parse(JSON.stringify(d.data)); const own = u.role !== 'contractor';
  if (u.role === 'designer' && p.contract && !p.contract.desMoney) { delete p.contract.fin; const nz = L => { const t = arr_(L).reduce((s, k) => s + (k.type === 'summary' ? 0 : w_(k)), 0) || 1; arr_(L).forEach(k => { if (k.type !== 'summary') k.weight = Math.round(w_(k) / t * 1e8) / 1e6; }); }; nz(p.tasks); arr_(p.sv && p.sv.base).forEach(b => { const K = Object.keys(b.plan || {}), t = K.reduce((s, k) => s + b.plan[k][2], 0) || 1; K.forEach(k => { b.plan[k][2] = Math.round(b.plan[k][2] / t * 1e8) / 1e6; }); if (b.end) nz(b.end.t); }); p.contract = Object.assign({}, p.contract, { ext: arr_(p.contract.ext).map(x => { const o = Object.assign({}, x); delete o.value; return o; }) }); delete p.contract.value; delete p.contract.inst; arr_(p.sv && p.sv.base).forEach(b => { if (b.end && b.end.con) { delete b.end.con.value; delete b.end.con.inst; delete b.end.con.fin; } }); }
  p.team = []; p.owner = ''; p.guests = arr_(p.guests).filter(g => g.u === u.username);
  arr_(p.tasks).forEach(t => { t.assignees = []; t.daily = {}; t.pslots = {}; delete t.plog; });
  const sv = p.sv || {}; arr_(sv.base).forEach(b => { delete b.by; });
  sv.rounds = arr_(sv.rounds).filter(x => !own || x.closedAt).map(x => { delete x.prev; delete x.closedBy;
    if (own) { delete x.claim; delete x.sentBy; delete x.sentAt; delete x.log; Object.keys(x.items || {}).forEach(k => { const i = x.items[k]; if (i.s === 'ret' || i.v === undefined) delete x.items[k]; else x.items[k] = { v: i.v, p: i.p, s: 'ok' }; }); }
    else Object.keys(x.items || {}).forEach(k => { const i = x.items[k]; if (i.s === 'ok' || i.s === 'adj') { if (!x.closedAt && i.c === undefined) delete x.items[k]; } });
    return x; });
  if (own) { delete sv.note; delete sv.sentBy; } p.sv = sv;
  return { key: d.key, updatedAt: d.updatedAt, updatedBy: '', deleted: false, data: p };
}
const staff_ = () => users_().filter(x => x.active && (x.role === 'admin' || x.role === 'manager')).map(x => ({ u: x.username, name: x.displayName, role: x.role }));
// ตรวจการแก้เอกสารเทียบกับของเดิม: คืนข้อความเมื่อไม่อนุญาต
function docsGuard_(u, o, n) {
  const J = x => JSON.stringify(x === undefined ? null : x), adm = u.role === 'admin', full = full_(u), W = { contractor: 'con', designer: 'des', owner: 'own' }[u.role] || 'pfm', no = 'forbidden';
  if (!Array.isArray(n.docs) || !Array.isArray(n.flows)) return 'ข้อมูลเอกสารไม่ครบ';
  if (!o) { if (adm) return ''; if (!full || n.docs.length || arr_(n.rq).length || Object.keys(n.au || {}).length) return 'คนกลางต้องตั้งค่าเอกสารของโครงการก่อน'; o = n; }
  if (!adm && ['flows', 'def', 'au', 'np', 'forms', 'wet', 'lg', 'on', 'ow', 'px', 'fx'].some(k => J(o[k]) !== J(n[k]))) return no;
  if (['px', 'fx'].some(k => !(n[k] >= 1 && n[k] <= 60))) return 'จำนวนวันต้องอยู่ระหว่าง 1 ถึง 60';
  const ow = arr_(n.ow); if (!ow.length || ow.length > 10 || ow.some((x, i) => x.w !== 'own' || x.g || !x.t || !(x.d >= 1) || (i && x.t === ow[i - 1].t) || (x.ck && (!x.ck.A || (!x.ck.C && !x.ck.D))))) return 'ขั้นตอนผู้ว่าจ้างไม่ถูกต้อง'; const exp = f => f.s.reduce((a, x) => a.concat(x.g ? ow : [x]), []);
  if (n.flows.some(f => !Array.isArray(f.s) || !f.s.length || f.s.some((x, i) => ['pfm', 'des', 'own'].indexOf(x.w) < 0 || (i && !x.g && !f.s[i - 1].g && x.w === f.s[i - 1].w && (!x.t || x.t === f.s[i - 1].t)) || (x.g ? x.w !== 'own' : !(x.d >= 1))))) return 'สายอนุมัติไม่ถูกต้อง';
  // คำขอเพิ่มเอกสาร: ผู้ควบคุมงานขอหรือยกเลิกคำขอที่ยังไม่ตอบ ผู้รับจ้างตอบว่าเพิ่มแล้วหรือชี้แจง
  if (J(arr_(o.rq)) !== J(arr_(n.rq))) { const A = {}, B = {}; arr_(o.rq).forEach(x => { A[x.id] = x; }); arr_(n.rq).forEach(x => { B[x.id] = x; }); if (arr_(n.rq).length > 300 || Object.keys(B).length !== arr_(n.rq).length) return no;
    for (const k in B) { const a = A[k], b = B[k]; if (J(a) === J(b)) continue; if (!a) { if (!full || b.s !== 'new' || b.u !== u.username || !String(b.n || '').trim() || !String(b.m || '').trim()) return no; continue; }
      const c = x => J(['id', 't', 'k', 'n', 'm', 'u', 'un', 'at'].map(z => x[z])); if (W !== 'con' || c(a) !== c(b)) return no; if (b.s === 'ok' ? !n.docs.some(d => d.id === b.doc) : b.s === 'no' ? !String(b.re || '').trim() : b.s !== 'new') return no; }
    for (const k in A) if (!B[k] && !(full && A[k].s === 'new')) return no; }
  const nd = L => J(arr_(L).map(x => Object.assign({}, x, { d: 0 }))), dayOk = L => arr_(L).every(x => x.d >= 1 && x.d <= 60), // เวลาเฉพาะเอกสาร: คนกลางเท่านั้น
    inFlow = d => n.flows.some(f => f.id === d.fi && (J(exp(f)) === J(d.rt) || (adm && nd(exp(f)) === nd(d.rt) && dayOk(d.rt)))), old = {}; arr_(o.docs).forEach(d => { old[d.id] = d; });
  const sign = l => { // ผู้ลงนามต้องเป็นบัญชีที่ล็อกอิน มีสิทธิ์ และมีลายเซ็นจริงถ้าเซ็นดิจิทัล
    if (!l || l.u !== u.username) return 'ลงนามแทนผู้อื่นไม่ได้'; if ((n.au || {})[u.username] !== 1) return 'บัญชีนี้ไม่ได้รับสิทธิ์ลงนามในโครงการนี้';
    if (l.how === 'wet') return l.file ? '' : 'เซ็นสดต้องแนบฉบับที่เซ็นแล้ว'; if (l.how !== 'on' || n.wet) return 'โครงการนี้ต้องเซ็นสดเท่านั้น'; const s = doc_('ssig/' + u.username); return s && s.data && arr_(s.data.v)[l.sv] ? '' : 'ยังไม่ได้ลงทะเบียนลายเซ็น'; };
  const core = (d, x) => { const c = Object.assign({}, d); ['r', 'pre'].concat(x || []).forEach(k => { delete c[k]; }); return J(c); };
  for (const d of n.docs) {
    const p = old[d.id]; delete old[d.id];
    if (!p) { if (W !== 'con' && !full) return no; const free = !d.plan && (d.t === 'RFI' || d.t === 'IR' || !!(d.xp && String(d.xp.m || '').trim())); /* นอกแผนต้องมีคำชี้แจง */ if (arr_(d.r).length || arr_(d.pre).length || (d.ps === 'ok') !== free || !inFlow(d) || (!full && d.fi !== (n.def || {})[d.t])) return 'รายการเอกสารใหม่ไม่ถูกต้อง'; continue; }
    if (core(p) !== core(d)) {
      if (W === 'des' || W === 'own') return no;
      if (!adm && ((J(p.dx) !== J(d.dx) && d.dx !== undefined) || J(p.tl) !== J(d.tl))) return no;
      if (!full && (J(p.rt) !== J(d.rt) || p.no !== d.no || (d.ps === 'ok' && (p.ps !== 'ok' || p.r.length || p.plan || core(p, ['n']) !== core(d, ['n']))))) return no;
      if (J(p.rt) !== J(d.rt) && !inFlow(d)) return 'สายอนุมัติไม่ถูกต้อง'; if (d.r.length && p.no !== d.no) return 'เอกสารที่ยื่นแล้วเปลี่ยนเลขที่ไม่ได้';
    }
    const Q = arr_(p.pre), N = arr_(d.pre); // ตรวจความครบถ้วนก่อนยื่น
    if (J(Q) !== J(N)) { const a = Q[Q.length - 1], b = N[N.length - 1], same = k => J(Q.slice(0, k)) === J(N.slice(0, k)), sub = ['s', 'ref', 'note', 'file', 'fid', 'at']; if (arr_(p.r).length || arr_(d.r).length || d.ps !== 'ok') return no;
      if (W === 'con' && N.length === Q.length + 1 && same(Q.length) && (!a || (a.b && a.v === 'fix')) && !b.b && !b.v && isDate_(b.s)) { /* ส่งตรวจ */ }
      else if (W === 'con' && N.length === Q.length - 1 && same(N.length) && !a.b) { /* ถอนการส่ง */ }
      else if (W === 'pfm' && full && N.length === Q.length && same(N.length - 1) && sub.every(k => J(a[k]) === J(b[k])) && (!a.b ? b.b && b.u === u.username && b.ck : a.u === u.username && !b.b)) { if (b.b) { const c = [b.ck.at, b.ck.ct], fx = c.some(z => z && z.v === 'fix'); if (c.some(z => !z || (z.v !== 'ok' && z.v !== 'fix') || (z.v === 'fix' && !z.m)) || b.v !== (fx ? 'fix' : 'ok')) return 'ผลตรวจความครบถ้วนไม่ตรงกับหัวข้อที่ตรวจ'; } }
      else return 'ยังไม่ถึงขั้นของคุณ'; }
    const A = arr_(p.r), B = arr_(d.r); if (Math.abs(A.length - B.length) > 1) return no;
    if (B.length > A.length) { const x = B[B.length - 1], z = A[A.length - 1]; if (!z) { const k = arr_(p.pre).slice(-1)[0]; if (!k || k.v !== 'ok') return 'ต้องผ่านการตรวจความครบถ้วนก่อนยื่น'; } if (W !== 'con' || d.ps !== 'ok' || arr_(x.L).length || x.b || (z && !z.b) || J(x.rt) !== J(d.rt)) return no; const e = sign(x.sb); if (e) return e; }
    if (B.length < A.length) { const x = A[A.length - 1]; if (W !== 'con' || arr_(x.L).length || !x.sb || x.sb.u !== u.username) return 'เอกสารถูกตรวจแล้ว ย้อนกลับไม่ได้'; }
    for (let i = 0; i < Math.min(A.length, B.length); i++) { const a = A[i], b = B[i]; if (J(a) === J(b)) continue;
      if (adm && !a.b && !b.b && J(a.rt) !== J(b.rt)) { if (nd(a.rt) === nd(b.rt) && dayOk(b.rt) && J(Object.assign({}, a, { rt: 0 })) === J(Object.assign({}, b, { rt: 0 })) && arr_(a.L).every((_, k) => a.rt[k].d === b.rt[k].d)) continue; return no; }
      if (['s', 'file', 'fid', 'sb', 'rt', 'fc', 'fv'].some(k => J(a[k]) !== J(b[k]))) return no;
      if (J(a.L) === J(b.L)) { if (W !== 'con' || a.b !== b.b || a.v !== b.v || a.m !== b.m) return no; continue; }
      if (b.L.length === a.L.length + 1 && J(b.L.slice(0, -1)) === J(a.L)) { const l = b.L[b.L.length - 1], st = b.rt[a.L.length]; if (a.b || !st || st.w !== W || l.w !== W) return 'ยังไม่ถึงขั้นของคุณ'; if (st.u && st.u !== u.username) return 'ขั้นนี้กำหนดผู้ลงนามไว้แล้ว'; const e = sign(l); if (e) return e;
        if (['A', 'B', 'C', 'D'].indexOf(l.v) < 0 || (st.ck && !st.ck[l.v]) || (l.v !== 'A' && !l.m)) return 'ใส่ผลและความเห็นให้ครบ'; const end = l.v === 'C' || l.v === 'D' || b.L.length === b.rt.length, v = l.v === 'A' && b.L.some(x => x.v === 'B') ? 'B' : l.v; if (end ? b.v !== v || !b.b : b.v || b.b) return 'ผลเอกสารไม่ตรงกับขั้นตอน'; continue; }
      if (a.L.length === b.L.length + 1 && J(a.L.slice(0, -1)) === J(b.L) && a.L[a.L.length - 1].u === u.username && !b.b && !b.v && i === B.length - 1) continue; // ย้อนผลของตัวเอง
      return no; }
  }
  for (const k in old) if (arr_(old[k].r).length || (W !== 'con' && !full)) return 'ลบเอกสารที่ยื่นแล้วไม่ได้';
  return '';
}
// กำหนดโครงการที่เข้าได้และสิทธิ์ลงนามของผู้ใช้ (คนกลางเท่านั้น เรียกจาก saveUser_)
function access_(name, dn, role, acc, by) {
  const ext = ['contractor', 'designer', 'owner'].indexOf(role) >= 0;
  readAll_(0).forEach(d => { if (d.deleted || !d.data || d.key.indexOf('projects/') !== 0 || d.data.draftOf || !isSite_(d.data)) return;
    const id = d.key.slice(9), a = acc[id] || {}, p = d.data, was = arr_(p.guests), g = was.filter(x => x.u !== name); if (ext && a.in) g.push({ u: name, name: dn, role: role });
    if (JSON.stringify(was.slice().sort((x, y) => x.u < y.u ? -1 : 1)) !== JSON.stringify(g.slice().sort((x, y) => x.u < y.u ? -1 : 1))) { p.guests = g; p.updatedAt = Date.now(); write_(d.key, p, by, false); }
    const s = doc_('sdocs/' + id); if (!s || !s.data) return; const au = Object.assign({}, s.data.au), on = !!a.sign && (role === 'manager' || (ext && a.in));
    if ((au[name] === 1) !== on) { if (on) au[name] = 1; else delete au[name]; s.data.au = au; write_('sdocs/' + id, s.data, by, false); } });
}
// ภาพประจำสัปดาห์: เพิ่ม แก้คำบรรยาย ลบ ได้เฉพาะผู้ควบคุมงานและคนกลาง
function photo_(u, q) {
  const id = String(q.key || '').replace(/^sphoto\//, ''), pr = doc_('projects/' + id); if (!full_(u) || !pr || !pr.data || pr.deleted || !isSite_(pr.data)) return { ok: false, error: 'forbidden' };
  const k = 'sphoto/' + id, o = doc_(k), L = arr_(o && o.data && o.data.items).slice(), x = q.item || {}, i = L.findIndex(z => z.id === q.id);
  if (q.op === 'add') { if (!/^ph[a-z0-9]{6,40}$/.test(String(x.id)) || !isDate_(x.w) || !(x.k === 'front' || arr_(pr.data.tasks).some(t => String(t.id) === String(x.k)))) return { ok: false, error: 'ข้อมูลภาพไม่ถูกต้อง' }; L.push({ id: x.id, w: x.w, k: String(x.k), cap: String(x.cap || '').slice(0, 200), iw: +x.iw || 0, ih: +x.ih || 0, by: u.displayName, at: today_() }); }
  else if (i < 0) return { ok: false, error: 'ไม่พบภาพนี้' }; else if (q.op === 'cap') L[i] = Object.assign({}, L[i], { cap: String(q.cap || '').slice(0, 200) }); else if (q.op === 'del') L.splice(i, 1); else return { ok: false, error: 'unknown_op' };
  const ts = write_(k, { items: L }, u.username, false); log_(u.username, 'photo_' + q.op, id); return { ok: true, updatedAt: ts, data: { items: L } };
}
const site_ok_ = (u, id) => { const pr = doc_('projects/' + id); return pr && pr.data && !pr.deleted && isSite_(pr.data) && !pr.data.draftOf && (full_(u) || arr_(pr.data.guests).some(g => g.u === u.username)) ? pr.data : null; };
const days_ = (id, sv) => readAll_(0).filter(d => !d.deleted && d.data && d.key.indexOf((sv ? 'svday/' : 'sday/') + id + '/') === 0);
// แบบและรายการประกอบแบบ: คนกลางและผู้ควบคุมงานเพิ่ม ตั้งชื่อ เปลี่ยน Rev. ได้ แบบที่ใช้ในรายงานแล้วเลิกใช้ได้แต่ไม่ลบ
function draw_(u, q) {
  const id = String(q.key || '').replace(/^sdraw\//, ''); if (!full_(u) || !site_ok_(u, id)) return { ok: false, error: 'forbidden' };
  const k = 'sdraw/' + id, o = doc_(k); let L = arr_(o && o.data && o.data.items).slice(); const S = (v, n) => String(v || '').trim().slice(0, n), at = today_();
  const V = v => /^dw[a-z0-9]{6,40}$/.test(String(v && v.f)) && +v.w > 0 && +v.h > 0 ? { f: v.f, w: Math.round(+v.w), h: Math.round(+v.h), rev: S(v.rev, 12) || '0', src: S(v.src, 160), pg: +v.pg || 1, by: u.displayName, at: at } : null;
  if (q.op === 'add') { const N = arr_(q.items).map(x => ({ id: String(x.id), k: x.k === 'spec' ? 'spec' : 'dwg', c: S(x.c, 4), no: S(x.no, 40), nm: S(x.nm, 160), V: [V(arr_(x.V)[0])] })); if (!N.length || N.some(x => !/^sh[a-z0-9]{6,40}$/.test(x.id) || !x.V[0] || L.some(y => y.id === x.id))) return { ok: false, error: 'ข้อมูลแบบไม่ถูกต้อง' }; L = L.concat(N); }
  else if (q.op === 'set') { const m = {}; arr_(q.items).forEach(x => { m[x.id] = x; }); L = L.map(x => m[x.id] ? Object.assign({}, x, { c: S(m[x.id].c, 4), no: S(m[x.id].no, 40), nm: S(m[x.id].nm, 160) }) : x); }
  else { const i = L.findIndex(x => x.id === q.id); if (i < 0) return { ok: false, error: 'ไม่พบแบบแผ่นนี้' };
    if (q.op === 'rev') { const v = V(q.v); if (!v) return { ok: false, error: 'ข้อมูลแบบไม่ถูกต้อง' }; if (L[i].V.some(z => z.rev === v.rev)) return { ok: false, error: 'มี Rev. นี้แล้ว' }; L[i] = Object.assign({}, L[i], { V: L[i].V.concat([v]) }); }
    else if (q.op === 'del') { if (days_(id).concat(days_(id, 1)).some(d => arr_(d.data.mk).some(m => m.s === q.id))) L[i] = Object.assign({}, L[i], { off: 1 }); else L.splice(i, 1); }
    else if (q.op === 'on') { L[i] = Object.assign({}, L[i]); delete L[i].off; } else return { ok: false, error: 'unknown_op' }; }
  const ts = write_(k, { items: L }, u.username, false); log_(u.username, 'draw_' + q.op, id); return { ok: true, updatedAt: ts, data: { items: L } };
}
// รายงานประจำวัน 2 ชุดแยกกัน
//   sday/  ผู้รับจ้างเขียนและส่ง → ผู้ควบคุมงานตรวจรับหรือส่งกลับ (ผู้ควบคุมงานแก้เนื้อหาไม่ได้)
//   svday/ ผู้ควบคุมงานเขียน ดึงข้อมูลจากชุดแรกมาเลือกใส่ได้ → รับรองแล้วผู้ว่าจ้างเห็น แก้ได้เมื่อคนกลางเปิดให้แก้พร้อมเหตุผล
function daily_(u, q) {
  const M = /^(sday|svday)\/(.+)\/(\d{4}-\d{2}-\d{2})$/.exec(String(q.key || '')), full = full_(u), con = u.role === 'contractor'; if (!M || !isDate_(M[3]) || !(full || con) || !site_ok_(u, M[2])) return { ok: false, error: 'forbidden' };
  const sv = M[1] === 'svday', pid = M[2], day = M[3]; if (sv && !full) return { ok: false, error: 'forbidden' };
  if (day > today_()) return { ok: false, error: 'ทำรายงานล่วงหน้าไม่ได้' };
  const o = doc_(q.key), was = o && !o.deleted && o.data || null, st = was ? was.st || '' : '', me = { u: u.username, n: u.displayName, at: today_() }; let d = was ? Object.assign({}, was) : { st: '', log: [] }; d.kd = sv ? 'sv' : 'con';
  if (+q.base !== (o ? o.updatedAt : 0)) return { ok: false, error: 'conflict' };
  const S = (v, n) => String(v == null ? '' : v).slice(0, n), N = v => v === '' || v == null || !isFinite(+v) ? '' : Math.max(0, Math.min(1e9, +v)), log = (t, m) => { d.log = arr_(d.log).concat([{ t: t, n: me.n, at: Date.now(), m: S(m, 500) }]).slice(-60); };
  const bad = () => { const A = arr_(d.act), k = A.findIndex(a => !String(a.d || '').trim()); if (k >= 0) return 'งานของผู้ควบคุมงานรายการที่ ' + (k + 1) + ' ยังไม่มีรายละเอียด'; const t = arr_(d.ot).findIndex(r => !r.a || !r.b || !(r.h > 0) || !(r.q > 0)); if (t >= 0) return 'OT ช่วงที่ ' + (t + 1) + ' ใส่เวลาเริ่ม เวลาเลิก ชั่วโมง และจำนวนคนให้ครบ'; if (d.off) return ''; const L = arr_(d.wk), i = L.findIndex(w => !w.k && (!w.t || w.t === '-'));
    return i >= 0 ? 'งานที่ ' + (i + 1) + ' ยังไม่ได้เลือกงาน เลือกงานหรือลบรายการนี้ก่อน' : !L.length && !A.length ? (sv ? 'ใส่งานก่อสร้างหรืองานของผู้ควบคุมงานอย่างน้อย 1 รายการ หรือเลือก "วันนี้ไม่มีการทำงาน"' : 'ใส่งานที่ทำอย่างน้อย 1 รายการ หรือเลือก "วันนี้ไม่มีการทำงาน"') : ''; };
  const put = x => { x = x || {}; const row = (r, ks, ns) => { const z = {}; ks.forEach(k => { z[k] = S(r[k], 300); }); ns.forEach(k => { z[k] = N(r[k]); }); if (sv && r.o) z.o = S(r.o, 40); return z; };
    const hm = s => { const m = /^([01]\d|2[0-3]):([0-5]\d)$/.exec(String(s || '')); return m ? +m[1] * 60 + +m[2] : null; }; d.ot = arr_(x.ot).slice(0, 6).map(r => row(r, ['a', 'b', 'n'], ['h', 'q'])); const H = {}; for (let h = 8; h < 17; h++) H[h] = 1; // เก็บอากาศเฉพาะชั่วโมงปกติ 8 ถึง 17 น. และชั่วโมง OT
    d.ot.forEach(r => { const a = hm(r.a), b = hm(r.b); if (a == null || b == null) return; const e = b <= a ? b + 1440 : b; for (let h = Math.floor(a / 60); h * 60 < e; h++) H[h] = 1; }); d.hr = {}; Object.keys(x.hr || {}).forEach(h => { if (H[h] && ['sun', 'cloud', 'rain', 'storm'].indexOf(x.hr[h]) >= 0) d.hr[h] = x.hr[h]; }); d.lost = N(x.lost); ['why', 'prob', 'ord', 'nxt'].forEach(k => { d[k] = S(x[k], 4000); }); d.off = x.off ? 1 : 0;
    d.lab = arr_(x.lab).slice(0, 60).map(r => row(r, ['n'], ['q'])); d.eq = arr_(x.eq).slice(0, 60).map(r => row(r, ['n'], ['q'])); d.mt = arr_(x.mt).slice(0, 60).map(r => row(r, ['n', 'u', 'doc'], ['q'])); d.wk = arr_(x.wk).slice(0, 40).map(r => row(r, ['id', 'k', 't', 'loc', 'u'], ['q', 'c']));
    if (sv) { d.team = S(x.team, 500); d.act = arr_(x.act).slice(0, 26).map(r => Object.assign(row(r, ['id', 'ty', 'loc', 'tm'], ['c']), { d: S(r.d, 2000), r: ['ok', 'fix', 'fol'].indexOf(r.r) >= 0 ? r.r : '' })); if (x.src) d.src = { n: N(x.src.n), pick: arr_(x.src.pick).slice(0, 400).map(k => S(k, 40)) }; }
    d.pic = arr_(x.pic).slice(0, 80).filter(p => /^ph[a-z0-9]{6,40}$/.test(String(p.id))).map(p => row(p, ['id', 'wk', 'cap'], ['iw', 'ih']));
    const W = {}; d.wk.concat(d.act || []).forEach(w => { W[w.id] = 1; }); const dr = {}; arr_((doc_('sdraw/' + pid) || { data: {} }).data.items).forEach(z => { dr[z.id] = z.V.length; });
    d.mk = arr_(x.mk).slice(0, 300).filter(m => W[m.w] && dr[m.s] > +m.v && ['pin', 'brush', 'poly'].indexOf(m.t) >= 0 && Array.isArray(m.p) && m.p.length >= 2 && m.p.length <= 1200 && m.p.every(n => isFinite(n))).map(m => ({ id: S(m.id, 40), s: m.s, v: +m.v, w: m.w, t: m.t, p: m.p.map(n => Math.round(n)), b: N(m.b) })); };
  // ยอดสะสมก่อนวันนี้ ชุดผู้ควบคุมงานใช้ฉบับของตัวเองก่อน วันไหนไม่มีจึงใช้ของผู้รับจ้างที่ส่งแล้ว
  const cum = () => { const B = {}; days_(pid).forEach(z => { if (!sv || z.data.st) B[z.key.slice(-10)] = z.data; }); if (sv) days_(pid, 1).forEach(z => { B[z.key.slice(-10)] = z.data; }); d.wk = arr_(d.wk).map(w => w.k ? Object.assign({}, w, { cm: Object.keys(B).filter(k => k < day).reduce((s, k) => s + arr_(B[k].wk).reduce((a, y) => a + (y.k === w.k ? +y.q || 0 : 0), 0), 0) + (+w.q || 0) }) : w); };
  const sign = () => { const s = doc_('ssig/' + u.username), au = (doc_('sdocs/' + pid) || { data: {} }).data.au || {}; return Object.assign({}, me, au[u.username] === 1 && s && s.data && arr_(s.data.v).length ? { sv: s.data.v.length - 1 } : {}); };
  if (q.op === 'save') { if (!(sv ? st !== 'ok' : con && st === '')) return { ok: false, error: sv ? 'รายงานนี้รับรองแล้ว แก้ไม่ได้' : full ? 'รายงานของผู้รับจ้างแก้แทนไม่ได้ ส่งกลับให้แก้ได้' : 'รายงานนี้ส่งแล้ว แก้ไม่ได้' }; put(q.data); d.by = d.by || me; d.ed = me; }
  else if (q.op === 'send') { if (sv || !con || st !== '' || !was) return { ok: false, error: 'ส่งไม่ได้ในสถานะนี้' }; if (bad()) return { ok: false, error: bad() }; d.st = 'sent'; d.sb = me; d.note = ''; d.sn = (+d.sn || 0) + 1; cum(); log('ส่งรายงาน'); }
  else if (q.op === 'back') { if (sv || st !== 'sent') return { ok: false, error: 'ส่งกลับไม่ได้ในสถานะนี้' }; if (con && d.sb.u !== u.username) return { ok: false, error: 'forbidden' }; if (full && !String(q.note || '').trim()) return { ok: false, error: 'ใส่สิ่งที่ต้องแก้' }; d.st = ''; d.note = full ? S(q.note, 1000) : ''; log(full ? 'ส่งกลับให้แก้' : 'ดึงรายงานกลับ', q.note); }
  else if (q.op === 'ok') { if (!full || !was || st === 'ok' || (!sv && st !== 'sent')) return { ok: false, error: 'forbidden' }; if (bad()) return { ok: false, error: bad() }; if (sv) cum(); d.st = 'ok'; d.note = ''; d.ok = sign(); log(sv ? 'รับรองรายงาน' : 'ตรวจรับรายงาน'); }
  else if (q.op === 'open') { if (u.role !== 'admin' || st !== 'ok') return { ok: false, error: 'forbidden' }; if (!String(q.note || '').trim()) return { ok: false, error: 'ใส่เหตุผลที่เปิดให้แก้' }; d.st = ''; d.note = S(q.note, 1000); delete d.ok; log('เปิดให้แก้ไข', q.note); }
  else return { ok: false, error: 'unknown_op' };
  const ts = write_(q.key, d, u.username, false); log_(u.username, 'day_' + q.op, q.key); return { ok: true, updatedAt: ts, data: d };
}
// แผนกำลังคน: ผู้รับจ้างทำและส่ง ผู้ควบคุมงานอนุมัติหรือส่งกลับ ฉบับที่อนุมัติแล้วไม่ถูกแก้ ต้องทำฉบับใหม่
function man_(u, q) {
  const id = String(q.key || '').replace(/^sman\//, ''), full = full_(u), con = u.role === 'contractor', pr = site_ok_(u, id); if (!(full || con) || !pr) return { ok: false, error: 'forbidden' };
  const k = 'sman/' + id, o = doc_(k), d = o && !o.deleted && o.data ? JSON.parse(JSON.stringify(o.data)) : { V: [], ask: null }, S = (v, n) => String(v == null ? '' : v).trim().slice(0, n), me = { u: u.username, n: u.displayName, at: today_() }, B = arr_(pr.sv && pr.sv.base), b = B[B.length - 1]; let L = d.V[d.V.length - 1];
  if (!b) return { ok: false, error: 'ทำแผนกำลังคนได้หลังแผนงานอนุมัติแล้ว' }; if (+q.base !== (o ? o.updatedAt : 0)) return { ok: false, error: 'conflict' };
  const log = (t, m) => { L.log = arr_(L.log).concat([{ t: t, n: me.n, at: me.at, m: S(m, 500) }]).slice(-40); };
  if (q.op === 'save') { if (!con || (L && L.st === 'sent')) return { ok: false, error: 'แผนนี้ส่งแล้ว แก้ไม่ได้' }; if (!L || L.st === 'ok') { L = { n: d.V.length, st: '', log: [] }; d.V.push(L); }
    const x = q.data || {}, seen = {}; L.tr = arr_(x.tr).slice(0, 20).map(t => ({ id: S(t.id, 20), n: S(t.n, 60) })).filter(t => /^t\w+$/.test(t.id) && !seen[t.id] && (seen[t.id] = 1)); L.c = {}; const ok = { all: 1 }; Object.keys(b.plan).forEach(i => { ok[i] = 1; });
    Object.keys(x.c || {}).forEach(r => { if (!ok[r]) return; L.tr.forEach(t => { const v = Math.round(+(x.c[r] || {})[t.id]); if (v > 0 && v <= 2000) (L.c[r] = L.c[r] || {})[t.id] = v; }); }); L.rm = S(x.rm, 1000); L.by = L.by || me; L.ed = me; }
  else if (!L) return { ok: false, error: 'ยังไม่มีแผนกำลังคน' };
  else if (q.op === 'send') { if (!con || L.st !== '') return { ok: false, error: 'ส่งไม่ได้ในสถานะนี้' }; if (!Object.keys(L.c).length) return { ok: false, error: 'ใส่จำนวนคนอย่างน้อย 1 งาน' }; if (L.tr.some(t => !t.n)) return { ok: false, error: 'ใส่ชื่อตำแหน่งให้ครบ' };
    L.b = b.rev; L.t = {}; arr_(pr.tasks).forEach(t => { const a = b.plan[t.id]; if (a) L.t[t.id] = [a[0], a[1], S(t.name, 160)]; }); L.st = 'sent'; L.sb = me; L.note = ''; d.ask = null; log('ส่งแผนกำลังคน'); }
  else if (q.op === 'undo') { if (!con || L.st !== 'sent') return { ok: false, error: 'ดึงกลับไม่ได้ในสถานะนี้' }; L.st = ''; log('ดึงกลับมาแก้'); }
  else if (q.op === 'back') { if (!full || L.st !== 'sent') return { ok: false, error: 'forbidden' }; if (!S(q.note, 9)) return { ok: false, error: 'ใส่สิ่งที่ต้องแก้' }; L.st = ''; L.note = S(q.note, 1000); log('ส่งกลับให้แก้', q.note); }
  else if (q.op === 'ok') { if (!full || L.st !== 'sent') return { ok: false, error: 'forbidden' }; L.st = 'ok'; L.ok = me; log('อนุมัติ'); }
  else if (q.op === 'ask') { if (!full || L.st !== 'ok') return { ok: false, error: 'ขอฉบับใหม่ได้เมื่อฉบับปัจจุบันอนุมัติแล้ว' }; if (!S(q.note, 9)) return { ok: false, error: 'ใส่เหตุผล' }; d.ask = Object.assign({ m: S(q.note, 1000) }, me); }
  else return { ok: false, error: 'unknown_op' };
  const ts = write_(k, d, u.username, false); log_(u.username, 'man_' + q.op, id); return { ok: true, updatedAt: ts, data: d };
}
// ── NCR / งานแก้ไข ทะเบียนขยายเวลาและค่าปรับ รายงานประจำสัปดาห์ ──
const s_ = (v, n) => String(v == null ? '' : v).trim().slice(0, n), int_ = (v, m) => { const n = Math.round(Number(v)); return isFinite(n) && n > 0 ? Math.min(m, n) : 0; };
const pics_ = L => arr_(L).slice(0, 20).filter(p => /^ph[a-z0-9]{6,40}$/.test(String(p && p.id))).map(p => ({ id: p.id, cap: s_(p.cap, 200) }));
const files_ = L => arr_(L).slice(0, 10).filter(p => /^fl[a-z0-9]{6,40}$/.test(String(p && p.id))).map(p => ({ id: p.id, n: s_(p.n, 160) || 'ไฟล์แนบ' }));
const last_ = L => L[L.length - 1];
// NCR (ncr): ออก → ผู้รับจ้างเสนอแนวทาง → เห็นชอบ → แก้ → แจ้งแก้แล้ว → ตรวจซ้ำ → ปิด   งานแก้ไข (def): ออก → แก้ → แจ้งแก้แล้ว → ตรวจซ้ำ → ปิด
function ncr_(u, q) {
  const id = String(q.key || '').replace(/^sncr\//, ''), full = full_(u), con = u.role === 'contractor', pr = site_ok_(u, id); if (!(full || con) || !pr) return { ok: false, error: 'forbidden' };
  const k = 'sncr/' + id, o = doc_(k), L = JSON.parse(JSON.stringify(arr_(o && o.data && o.data.items))), me = { u: u.username, n: u.displayName, at: today_() }, no = e => ({ ok: false, error: e || 'ทำรายการนี้ไม่ได้ในสถานะปัจจุบัน' });
  if (+q.base !== (o ? o.updatedAt : 0)) return no('conflict');
  const d = q.data || {}, put = x => { x.t = s_(d.t, 200); x.d = s_(d.d, 4000); x.ref = s_(d.ref, 300); x.k = s_(d.k, 20); x.loc = s_(d.loc, 300); x.due = String(d.due || ''); x.pic = pics_(d.pic);
    const dr = {}; arr_((doc_('sdraw/' + id) || { data: {} }).data.items).forEach(z => { dr[z.id] = z.V.length; }); x.mk = arr_(d.mk).slice(0, 40).filter(m => dr[m.s] > +m.v && ['pin', 'brush', 'poly'].indexOf(m.t) >= 0 && arr_(m.p).length >= 2 && m.p.length <= 1200 && m.p.every(n => isFinite(n))).map(m => ({ id: s_(m.id, 40), s: m.s, v: +m.v, w: 'n', t: m.t, p: m.p.map(n => Math.round(n)), b: +m.b || 0 })); };
  const bad = x => !x.t ? 'ใส่หัวข้อ' : !x.d ? 'ใส่รายละเอียดสิ่งที่พบ' : x.ty === 'ncr' && !x.ref ? 'NCR ต้องระบุแบบหรือข้อกำหนดที่ไม่เป็นไปตาม' : !isDate_(x.due) ? 'ใส่กำหนดแก้ไข' : x.k && !arr_(pr.tasks).some(t => String(t.id) === x.k) ? 'ไม่พบงานนี้ในแผน' : '';
  let x; const log = (t, m) => { x.log = arr_(x.log).concat([{ t: t, n: me.n, at: Date.now(), m: s_(m, 500) }]).slice(-60); };
  if (q.op === 'add') { if (!full) return no('forbidden'); const ty = d.ty === 'ncr' ? 'ncr' : 'def'; x = { id: String(d.id), ty: ty, n: L.reduce((m, z) => z.ty === ty ? Math.max(m, z.n) : m, 0) + 1, st: 'open', by: me, P: [], R: [], log: [] }; if (!/^nc[a-z0-9]{6,40}$/.test(x.id) || L.some(z => z.id === x.id)) return no('ข้อมูลไม่ถูกต้อง'); put(x);
    if (d.dy && isDate_(d.dy.d)) { x.dy = { d: d.dy.d, i: s_(d.dy.i, 40) }; if (L.some(z => z.st !== 'void' && z.dy && z.dy.d === x.dy.d && z.dy.i === x.dy.i)) return no('ออกรายการจากงานนี้ไปแล้ว'); } const e = bad(x); if (e) return no(e); log(ty === 'ncr' ? 'ออก NCR' : 'แจ้งงานแก้ไข'); L.push(x); }
  else { x = L.find(z => z.id === q.id); if (!x) return no('ไม่พบรายการนี้'); const N = s_(q.note, 1000), ncr = x.ty === 'ncr', R = x.R, P = x.P;
    if (q.op === 'edit') { if (!full) return no('forbidden'); if (x.st !== 'open' || R.length || P.length) return no('ผู้รับจ้างดำเนินการแล้ว แก้เนื้อหาไม่ได้'); put(x); const e = bad(x); if (e) return no(e); log('แก้เนื้อหา'); }
    else if (q.op === 'due') { if (!full) return no('forbidden'); if (['ok', 'void'].indexOf(x.st) >= 0) return no(); if (!isDate_(q.due) || !N) return no('ใส่กำหนดใหม่และเหตุผล'); log('เปลี่ยนกำหนดแก้ไข', x.due + ' เป็น ' + q.due + ': ' + N); x.due = q.due; }
    else if (q.op === 'plan') { if (!con) return no('forbidden'); if (!ncr || x.st !== 'open') return no(); const p = { cause: s_(d.cause, 2000), fix: s_(d.fix, 2000), prev: s_(d.prev, 2000), end: isDate_(d.end) ? d.end : '', u: me.u, n: me.n, at: me.at }; if (!p.cause || !p.fix) return no('ใส่สาเหตุและวิธีแก้ไข'); P.push(p); x.st = 'plan'; x.note = ''; log('เสนอแนวทางแก้ไข'); }
    else if (q.op === 'planok' || q.op === 'planback') { if (!full) return no('forbidden'); if (x.st !== 'plan') return no(); const p = last_(P), ok = q.op === 'planok'; if (!ok && !N) return no('ใส่สิ่งที่ต้องแก้'); p.v = ok ? 'ok' : 'back'; p.m = N; p.vn = me.n; p.vat = me.at; x.st = ok ? 'fix' : 'open'; x.note = ok ? '' : N; log(ok ? 'เห็นชอบแนวทางแก้ไข' : 'ไม่เห็นชอบแนวทาง', N); }
    else if (q.op === 'done') { if (!con) return no('forbidden'); if (x.st !== (ncr ? 'fix' : 'open')) return no(); const m = s_(d.m, 2000); if (!m) return no('ใส่สิ่งที่แก้ไขแล้ว'); R.push({ m: m, pic: pics_(d.pic), u: me.u, n: me.n, at: me.at }); x.st = 'done'; x.note = ''; log('แจ้งแก้ไขแล้ว'); }
    else if (q.op === 'undo') { if (!con) return no('forbidden'); if (x.st === 'done' && last_(R).u === u.username) { R.pop(); x.st = ncr ? 'fix' : 'open'; } else if (x.st === 'plan' && last_(P).u === u.username) { P.pop(); x.st = 'open'; } else return no(); log('ดึงกลับมาแก้'); }
    else if (q.op === 'ok' || q.op === 'back') { if (!full) return no('forbidden'); if (x.st !== 'done') return no(); const r = last_(R), ok = q.op === 'ok'; if (!ok && !N) return no('ใส่สิ่งที่ยังต้องแก้'); r.v = ok ? 'ok' : 'back'; r.vm = N; r.vn = me.n; r.vat = me.at; if (ok) { x.st = 'ok'; x.cl = me; } else { x.st = ncr ? 'fix' : 'open'; x.note = N; if (isDate_(q.due)) x.due = q.due; } log(ok ? 'ตรวจผ่าน ปิดรายการ' : 'ตรวจซ้ำแล้วยังไม่ผ่าน', N); }
    else if (q.op === 'void') { if (!full) return no('forbidden'); if (['ok', 'void'].indexOf(x.st) >= 0) return no(); if (!N) return no('ใส่เหตุผลที่ยกเลิก'); x.st = 'void'; x.note = N; log('ยกเลิกรายการ', N); }
    else if (q.op === 'open') { if (u.role !== 'admin') return no('forbidden'); if (x.st !== 'ok') return no(); if (!N) return no('ใส่เหตุผลที่เปิดใหม่'); x.st = ncr ? 'fix' : 'open'; x.note = N; delete x.cl; if (isDate_(q.due)) x.due = q.due; log('เปิดรายการใหม่', N); }
    else return no('unknown_op'); }
  const ts = write_(k, { items: L }, u.username, false); log_(u.username, 'ncr_' + q.op, id); return { ok: true, updatedAt: ts, data: { items: L } };
}
// ทะเบียนขยายเวลาและค่าปรับ: ผู้รับจ้างหรือผู้ควบคุมงานลงรายการได้ บันทึกผลได้เฉพาะคนกลาง พร้อมอ้างการประชุมหรือเลขที่หนังสือ
function eot_(u, q) {
  const id = String(q.key || '').replace(/^seot\//, ''), full = full_(u), adm = u.role === 'admin', con = u.role === 'contractor', pr = site_ok_(u, id); if (!(full || con) || !pr) return { ok: false, error: 'forbidden' };
  const k = 'seot/' + id, o = doc_(k), D = Object.assign({ items: [], nd: 15 }, JSON.parse(JSON.stringify(o && o.data || {}))), L = D.items, me = { u: u.username, n: u.displayName, at: today_(), r: u.role }, d = q.data || {}, no = e => ({ ok: false, error: e || 'ทำรายการนี้ไม่ได้ในสถานะปัจจุบัน' }), dt = v => isDate_(v) ? v : '';
  if (+q.base !== (o ? o.updatedAt : 0)) return no('conflict');
  let x; const log = (t, m) => { x.log = arr_(x.log).concat([{ t: t, n: me.n, at: Date.now(), m: s_(m, 500) }]).slice(-60); };
  const put = () => { x.ty = d.ty === 'pen' ? 'pen' : 'ext'; x.c = s_(d.c, 60); x.t = s_(d.t, 200); x.d = s_(d.d, 4000); x.a = dt(d.a); x.b = dt(d.b); x.na = dt(d.na); x.nl = s_(d.nl, 120); x.rq = int_(d.rq, 3650); x.fl = files_(d.fl); return !x.t ? 'ใส่เรื่องที่ขอ' : !x.a ? 'ใส่วันที่เริ่มเกิดเหตุ' : x.b && x.b < x.a ? 'วันที่เหตุสิ้นสุดอยู่ก่อนวันที่เริ่ม' : !x.rq ? 'ใส่จำนวนวันที่ขอ' : ''; };
  if (q.op === 'cfg') { if (!adm) return no('forbidden'); const n = int_(q.nd, 365); if (!n) return no('ใส่จำนวนวัน 1 ถึง 365'); D.nd = n; }
  else if (q.op === 'add') { x = { id: String(d.id), n: L.reduce((m, z) => Math.max(m, z.n), 0) + 1, st: 'new', by: me, log: [] }; if (!/^eo[a-z0-9]{6,40}$/.test(x.id) || L.some(z => z.id === x.id)) return no('ข้อมูลไม่ถูกต้อง'); const e = put(); if (e) return no(e); log('ลงทะเบียน'); L.push(x); }
  else { x = L.find(z => z.id === q.id); if (!x) return no('ไม่พบรายการนี้'); const own = full || x.by.u === u.username;
    if (q.op === 'edit') { if (!own) return no('forbidden'); if (x.st !== 'new') return no('บันทึกผลแล้ว แก้คำขอไม่ได้'); const e = put(); if (e) return no(e); log('แก้รายละเอียด'); }
    else if (q.op === 'del') { if (!own) return no('forbidden'); if (x.st !== 'new') return no('บันทึกผลแล้ว ลบไม่ได้'); L.splice(L.indexOf(x), 1); }
    else if (q.op === 'res') { if (!adm) return no('บันทึกผลได้เฉพาะคนกลาง'); if (x.ap) return no('รวมในแก้ไขสัญญาแล้ว แก้ผลไม่ได้'); const v = ['ok', 'part', 'no'].indexOf(d.v) >= 0 ? d.v : '', r = { v: v, at: dt(d.at), days: v === 'no' ? 0 : int_(d.days, 3650), mt: s_(d.mt, 200), ma: dt(d.ma), ln: s_(d.ln, 120), la: dt(d.la), who: s_(d.who, 200), m: s_(d.m, 2000), fl: files_(d.fl), by: me };
      if (!v) return no('เลือกผลการพิจารณา'); if (!r.at) return no('ใส่วันที่มีผลพิจารณา'); if (r.at > today_()) return no('วันที่มีผลอยู่ในอนาคต'); if (v !== 'no' && !r.days) return no('ใส่จำนวนวันที่อนุมัติ'); if (!r.mt && !r.ln) return no('ใส่การประชุมหรือเลขที่หนังสืออย่างน้อย 1 อย่าง'); if (v !== 'ok' && !r.m) return no('ใส่เหตุผลของผลพิจารณา');
      if (x.res) { if (!s_(q.note, 9)) return no('ใส่เหตุผลที่แก้ผล'); x.old = arr_(x.old).concat([x.res]).slice(-10); } x.res = r; x.st = v; log(x.old && x.old.length ? 'แก้ผลการพิจารณา' : 'บันทึกผลการพิจารณา', q.note); }
    else if (q.op === 'ap') { if (!adm) return no('forbidden'); if (x.ty !== 'ext' || ['ok', 'part'].indexOf(x.st) < 0) return no(); const c = pr.contract || {}, e = arr_(c.ext).find(z => String(z.no) === String(q.no)); if (q.no && !e) return no('ไม่พบแก้ไขสัญญาครั้งนี้'); if (e) { x.ap = String(e.no); log('รวมในแก้ไขสัญญาครั้งที่ ' + x.ap); } else { delete x.ap; log('ยกเลิกการรวมในแก้ไขสัญญา'); } }
    else return no('unknown_op'); }
  const ts = write_(k, D, u.username, false); log_(u.username, 'eot_' + q.op, id); return { ok: true, updatedAt: ts, data: D };
}
// รายงานประจำสัปดาห์: เฉพาะคนกลางและผู้ควบคุมงาน รับรองแล้วเก็บข้อมูล ณ วันรับรองไว้ ตัวเลขไม่เปลี่ยนตามข้อมูลภายหลัง
function week_(u, q) {
  const M = /^swk\/(.+)\/(\d{4}-\d{2}-\d{2})$/.exec(String(q.key || '')); if (!M || !isDate_(M[2]) || !full_(u) || !site_ok_(u, M[1])) return { ok: false, error: 'forbidden' };
  const o = doc_(q.key), was = o && !o.deleted && o.data || null, d = was ? JSON.parse(JSON.stringify(was)) : { st: '', log: [] }, me = { u: u.username, n: u.displayName, at: today_() }, x = q.data || {}, no = e => ({ ok: false, error: e }), log = (t, m) => { d.log = arr_(d.log).concat([{ t: t, n: me.n, at: Date.now(), m: s_(m, 500) }]).slice(-40); };
  if (+q.base !== (o ? o.updatedAt : 0)) return no('conflict');
  if (q.op === 'save') { if (d.st === 'ok') return no('รายงานนี้รับรองแล้ว แก้ไม่ได้'); ['sum', 'prob', 'rec', 'nxt'].forEach(k => { d[k] = String(x[k] == null ? '' : x[k]).slice(0, 4000); }); d.off = {}; Object.keys(x.off || {}).slice(0, 20).forEach(k => { if (x.off[k]) d.off[s_(k, 10)] = 1; }); d.by = d.by || me; d.ed = me; }
  else if (q.op === 'ok') { if (!was || d.st === 'ok') return no('รับรองไม่ได้ในสถานะนี้'); if (!s_(d.sum, 9)) return no('ใส่สรุปงานประจำสัปดาห์'); const z = q.snap, n = JSON.stringify(z || '').length; if (!z || typeof z !== 'object' || n > 400000) return no('ข้อมูลรายงานใหญ่เกินไป'); d.snap = z; const s = doc_('ssig/' + u.username), au = (doc_('sdocs/' + M[1]) || { data: {} }).data.au || {}; d.ok = Object.assign({}, me, au[u.username] === 1 && s && s.data && arr_(s.data.v).length ? { sv: s.data.v.length - 1 } : {}); d.st = 'ok'; d.note = ''; log('รับรองรายงาน'); }
  else if (q.op === 'open') { if (u.role !== 'admin' || d.st !== 'ok') return no('forbidden'); if (!s_(q.note, 9)) return no('ใส่เหตุผลที่เปิดให้แก้'); d.st = ''; d.note = s_(q.note, 1000); delete d.ok; delete d.snap; log('เปิดให้แก้ไข', q.note); }
  else return no('unknown_op');
  const ts = write_(q.key, d, u.username, false); log_(u.username, 'week_' + q.op, q.key); return { ok: true, updatedAt: ts, data: d };
}
function syncExt_(u, since, scope) {
  const time = Date.now(); const vis = readAll_(0).filter(d => d.key.indexOf('projects/') === 0 && !d.deleted && d.data && guest_(u, d.data) && !(u.role !== 'contractor' && d.data.draftOf));
  const seen = {}; vis.forEach(d => { seen[d.key.slice(9)] = 1; }); readAll_(0).forEach(d => { if (d.key.indexOf('sdocs/') === 0 && !d.deleted && seen[d.key.slice(6)]) vis.push(d); if (d.key.indexOf('sdraw/') === 0 && !d.deleted && seen[d.key.slice(6)]) vis.push(d); if (d.key.indexOf('sman/') === 0 && !d.deleted && seen[d.key.slice(5)] && u.role !== 'designer') { if (u.role === 'contractor') vis.push(d); else vis.push(Object.assign({}, d, { data: { V: arr_(d.data.V).filter(v => v.st === 'ok').map(v => Object.assign({}, v, { log: [], note: '' })), ask: null } })); } if ((d.key.indexOf('sncr/') === 0 || d.key.indexOf('seot/') === 0) && !d.deleted && seen[d.key.slice(5)] && u.role !== 'designer') vis.push(d); if (d.key.indexOf('sday/') === 0 && !d.deleted && seen[d.key.slice(5, -11)] && u.role === 'contractor') vis.push(d); if (d.key.indexOf('svday/') === 0 && !d.deleted && seen[d.key.slice(6, -11)] && u.role === 'owner' && d.data.st === 'ok') vis.push(d); });
  const who = {}; staff_().forEach(x => { who[x.u] = 1; }); vis.forEach(d => { if (d.key.indexOf('projects/') === 0) arr_(d.data.guests).forEach(g => { who[g.u] = 1; }); }); readAll_(0).forEach(d => { if (d.key.indexOf('ssig/') === 0 && !d.deleted && who[d.key.slice(5)]) vis.push(d); });
  const sc = hash_('scope', u.role + '|' + vis.map(d => d.key).join(',')); const isFull = !since || scope !== sc;
  return { ok: true, time: time, full: isFull, scope: sc, docs: vis.filter(d => isFull || d.updatedAt > since).map(d => view_(u, d)).concat(isFull ? [{ key: 'team/main', updatedAt: 1, updatedBy: '', deleted: false, data: { members: [] } }] : []), user: Object.assign(pub_(u), { memberId: '' }), shadow: [], staff: staff_() };
}
function site_(u, q) {
  const bad = m => ({ ok: false, error: m }); const key = String(q.key), op = String(q.op); const ex = doc_(key); const p = ex && !ex.deleted && ex.data;
  if (!isSite_(p) || !(full_(u) || guest_(u, p))) return bad('forbidden');
  const sv = p.sv = p.sv || { state: 'draft' }; sv.base = arr_(sv.base); sv.rounds = arr_(sv.rounds);
  const full = full_(u), con = u.role === 'contractor', who = u.displayName || u.username, now = Date.now(), byId = {}; leaf_(p).forEach(t => { byId[t.id] = t; });
  const txt = (x, n) => String(x || '').trim().slice(0, n || 500);
  const done = extra => { p.updatedAt = now; const ts = write_(key, p, u.username, false); log_(u.username, 'site_' + op, key + (extra ? ' ' + extra : '')); return { ok: true, doc: view_(u, { key: key, updatedAt: ts, updatedBy: u.username, deleted: false, data: p }) }; };
  if (['planSend', 'planReturn', 'planApprove', 'revise', 'amend', 'discard', 'reqClose'].indexOf(op) >= 0 && u.role !== 'admin' && !(op === 'planSend' && drOwn_(u, p))) return bad('แก้แผนหลักและสัญญาได้เฉพาะคนกลาง');
  if (op === 'request') { if (!con || p.draftOf) return bad('forbidden'); if (!txt(q.reason)) return bad('กรุณาระบุเหตุผล'); const n = Math.round(Number(q.days) || 0); if (n < 0 || n > 3650) return bad('จำนวนวันไม่ถูกต้อง'); const k = q.kind === 'acc' ? 'acc' : 'con', ac = k === 'acc' ? accClean_(p, q.acc) : null; if (typeof ac === 'string') return bad(ac);
    sv.reqs = arr_(sv.reqs).concat([{ id: 'r' + now, at: now, by: who, kind: k, days: k === 'con' ? n : 0, value: k === 'con' ? Number(q.value) || 0 : 0, work: k === 'con' ? txt(q.work) : '', acc: ac || undefined, reason: txt(q.reason), s: 'new' }]); return done(); }
  if (op === 'reqClose') { const x = arr_(sv.reqs).find(z => z.id === q.id); if (!x || x.s !== 'new') return bad('ไม่พบคำขอ'); x.s = 'no'; x.note = txt(q.reason); return done(); }
  if (op === 'inst') { const x = arr_(p.contract && p.contract.inst).find(z => z.id === q.id), st = String(q.st || ''), cur = x && x.st || ''; if (!x || p.draftOf || sv.state !== 'ok') return bad('ไม่พบงวดงาน');
    const ok = st === 'sub' ? con && !cur && instMet_(p, x) : st === 'ok' ? full && cur === 'sub' : st === '' ? full && cur === 'sub' : st === 'paid' ? u.role === 'admin' && cur === 'ok' : false;
    if (!ok) return bad('เปลี่ยนสถานะงวดนี้ไม่ได้'); if (st === 'sub') { const w = finCalc_(p.contract, conVal_(p.contract)).rows[p.contract.inst.indexOf(x)]; x.ded = { r: w.r, a: w.a }; }
    if (st) { x.st = st; x.at = today_(); } else { delete x.st; delete x.at; delete x.ded; } return done(x.id + ' ' + st); }
  if (op === 'fin') { if (u.role !== 'admin' || p.draftOf || sv.state !== 'ok') return bad('บันทึกได้เฉพาะคนกลาง'); const c = p.contract || {}, f = c.fin || {}, K = finCalc_(c, conVal_(c));
    if (q.id === 'adv') { if (!f.adv || !f.adv.on || f.adv.st) return bad('ไม่มีเงินล่วงหน้าที่รอจ่าย'); f.adv.amt = K.adv; f.adv.st = 'paid'; f.adv.at = today_(); }
    else if (q.id === 'ret') { if (!(K.ret > 0) || (f.ret && f.ret.st) || !arr_(c.inst).every(z => z.st === 'paid')) return bad('คืนเงินประกันผลงานได้เมื่อจ่ายครบทุกงวดแล้ว'); f.ret = Object.assign({}, f.ret, { st: 'paid', at: today_() }); }
    else return bad('ไม่ถูกต้อง'); c.fin = f; p.contract = c; return done(String(q.id)); }
  // ── แผน ──
  if (op === 'planSend') { if (!con && !full) return bad('forbidden'); if (sv.state !== 'draft') return bad('แผนนี้ส่งไปแล้ว'); if (!leaf_(p).length) return bad('ยังไม่มีงานในแผน');
    sv.state = 'sent'; sv.sentAt = now; sv.sentBy = who; sv.note = txt(q.note); delete sv.ret; return done(); }
  if (op === 'planReturn') { if (!full) return bad('forbidden'); if (sv.state !== 'sent') return bad('ไม่มีแผนรออนุมัติ'); if (!txt(q.reason)) return bad('กรุณาระบุเหตุผล'); sv.state = 'draft'; sv.ret = { at: now, by: who, reason: txt(q.reason) }; return done(); }
  if (op === 'planApprove') {
    if (!full) return bad('forbidden'); if (Number(q.base) !== ex.updatedAt) return bad('แผนมีการแก้ไขระหว่างนี้ — ตรวจแผนล่าสุดแล้วอนุมัติอีกครั้ง');
    const snap = {}; for (const id in byId) { const a = (q.plan || {})[id]; if (!Array.isArray(a) || !isDate_(a[0]) || !isDate_(a[1]) || a[1] < a[0]) return bad('คำนวณวันของงาน "' + byId[id].name + '" ไม่ได้ — ตรวจงานก่อนหน้าที่วนซ้ำ'); snap[id] = [a[0], a[1], w_(byId[id])]; }
    if (!Object.keys(snap).length) return bad('ยังไม่มีงานในแผน');
    if (!p.draftOf) { const rev = sv.base.length; if (rev) return bad('แผนนี้อนุมัติแล้ว ใช้ "ปรับแผน / แก้สัญญา" เพื่อออก Rev. ใหม่'); sv.base.push({ rev: rev, at: now, by: who, reason: txt(q.reason) || 'แผนเริ่มต้น', plan: snap }); sv.state = 'ok'; delete sv.ret; delete sv.note; return done('Rev.' + rev); }
    const pk = 'projects/' + p.draftOf, pex = doc_(pk), par = pex && !pex.deleted && pex.data; if (!isSite_(par)) return bad('ไม่พบโครงการหลัก');
    const has = {}; arr_(p.tasks).forEach(t => { has[t.id] = t; }); const lost = leaf_(par).filter(t => pctOf_(t) > 0 && (!has[t.id] || has[t.id].type === 'summary')); if (lost.length) return bad('แผนใหม่ไม่มีงานที่รับรองความก้าวหน้าไปแล้ว: ' + lost.slice(0, 3).map(t => t.name).join(', ') + ' — ให้คงงานไว้แล้วลดปริมาณหรือมูลค่าเท่าที่ทำจริง');
    const cv = {}, chg = {}; for (const o of leaf_(par)) { const n = byId[o.id]; if (!n) { chg[o.id] = 1; continue; } const c = carry_(o, n); if (!c.same) chg[o.id] = 1; if (!(pctOf_(o) > 0) || c.same) continue;
      if (c.over) return bad('ปริมาณใหม่ของ "' + o.name + '" น้อยกว่าที่รับรองไปแล้ว (' + Math.round(c.done * 100) / 100 + ' ' + (o.unit || '') + ')'); let v = c.pct; const m = (q.carry || {})[o.id]; if (m !== undefined && m !== '') { v = Number(m); if (!isFinite(v) || v < 0 || v > 100) return bad('% คิดใหม่ของ "' + o.name + '" ต้องอยู่ระหว่าง 0–100'); v = Math.round(v * 100) / 100; } cv[o.id] = [pctOf_(o), v]; }
    const ord = arr_(par.sv && par.sv.rounds).find(x => !x.closedAt); if (ord) for (const k of Object.keys(ord.items || {})) { if (!chg[k]) continue; const i = ord.items[k], n = byId[k]; if (i.s === 's' || i.s === 'ok' || i.s === 'adj') return bad('รอบปัจจุบันมีรายการของงานที่เนื้องานเปลี่ยน ให้ตรวจและปิดรอบก่อน แล้วค่อยอนุมัติ Rev. ใหม่');
      const nq = n ? num_(n.qty) : 0; if (n && i.q !== undefined && nq && i.q <= nq) i.c = Math.round(i.q / nq * 1000) / 10; else delete ord.items[k]; }
    if (sv.kind !== 'acc' && !sv.amend) return bad('ทำแผนใหม่ได้ 2 กรณี: แผนเร่งรัดงาน หรือเปลี่ยนแปลงสัญญา');
    if (sv.kind === 'acc') { const A = leaf_(par), same = A.length === leaf_(p).length && A.every(o => { const n = byId[o.id]; return n && num_(o.qty) === num_(n.qty) && String(o.unit || '') === String(n.unit || '') && Math.abs(w_(o) - w_(n)) < 0.005; }); if (!same) return bad('แผนเร่งรัดเปลี่ยนเนื้องาน ปริมาณ หรือมูลค่าไม่ได้ ถ้าต้องเปลี่ยนให้ใช้การเปลี่ยนแปลงสัญญา'); }
    const iv = arr_(sv.amend && sv.amend.inst || par.contract && par.contract.inst).findIndex(x => !x.st && arr_(x.tks).some(id => !has[id])); if (iv >= 0) return bad('งวดที่ ' + (iv + 1) + ' อ้างถึงงานที่ไม่มีในแผนใหม่ ให้เลือกงานของงวดนี้ใหม่ก่อนอนุมัติ');
    const raw = () => { let w = 0, a = 0; leaf_(par).forEach(t => { const k = w_(t); w += k; a += k * pctOf_(t); }); return w ? Math.round(a / w * 1e4) / 1e4 : 0; }, vOld = raw(), endSnap = snapEnd_(par, now, vOld), was = {}; arr_(par.tasks).forEach(t => { was[t.id] = t; });
    par.tasks = arr_(p.tasks).map(t => { const o = was[t.id], n = Object.assign({}, t); ['pct', 'actualStart', 'actualFinish', 'dp', 'plog', 'assignees', 'daily', 'pslots', 'slots'].forEach(k => { if (o && o[k] !== undefined) n[k] = o[k]; else if (k === 'dp' || k === 'plog') delete n[k]; else if (k === 'pct') n[k] = 0; else if (k === 'actualStart' || k === 'actualFinish') n[k] = ''; }); return n; });
    ['startDate', 'workdays', 'holidays', 'nextTask'].forEach(k => { par[k] = p[k]; }); par.sv.base = arr_(par.sv.base); const rev = par.sv.base.length;
    leaf_(par).forEach(t => { const c = cv[t.id]; if (!c || c[0] === c[1]) return; rescale_(t, c[1]); plog_(t, u, c[0], pctOf_(t), today_(), 'คิดใหม่ตามเนื้องาน Rev.' + rev); });
    const why = [sv.reason, txt(q.reason)].filter((z, i, A) => z && A.indexOf(z) === i).join(' · ').slice(0, 1000), nb = { rev: rev, at: now, by: who, reason: why, plan: snap, from: [vOld, raw()] }; if (Object.keys(cv).length) nb.carry = cv; nb.kind = sv.kind === 'acc' ? 'acc' : 'con'; if (sv.kind === 'acc') nb.acc = sv.acc;
    if (rev) par.sv.base[rev - 1].end = endSnap;
    if (sv.amend) { const am = Object.assign({}, sv.amend, { reason: why, rev: rev }); if (am.value === '') delete am.value; par.contract = Object.assign({}, par.contract || {});
      if (am.inst) { const was = arr_(par.contract.inst), lk = was.filter(x => x.st); // งวดที่ขอเบิก/รับรอง/จ่ายแล้ว ใช้ค่าในฐานข้อมูลเสมอ
        par.contract.inst = am.inst.map(x => was.find(z => z.id === x.id && z.st) || instClean_(x, x.amt)); if (am.fin) { const w = par.contract.fin || {}, n = am.fin; if (w.adv && w.adv.st) n.adv = w.adv; if (w.ret && w.ret.st) n.ret = w.ret; par.contract.fin = n; delete am.fin; } lk.forEach(x => { if (!par.contract.inst.some(z => z.id === x.id)) par.contract.inst.push(x); }); delete am.inst; } par.contract.ext = arr_(par.contract.ext).concat([am]); }
    par.sv.base.push(nb); par.updatedAt = now;
    const ts = write_(pk, par, u.username, false); write_(key, null, u.username, true); log_(u.username, 'site_planApprove', pk + ' Rev.' + rev);
    return { ok: true, doc: { key: pk, updatedAt: ts, updatedBy: u.username, deleted: false, data: par }, gone: key };
  }
  if (op === 'revise') {
    if (!con && !full) return bad('forbidden'); if (p.draftOf || sv.state !== 'ok') return bad('ปรับแผนได้หลังจากแผนเดิมอนุมัติแล้ว'); if (!txt(q.reason)) return bad('กรุณาระบุเหตุผลที่ขอปรับแผน');
    const am = full ? amend_(q.amend) : null; if (typeof am === 'string') return bad(am); const ac = q.kind === 'acc' ? accClean_(p, q.acc) : null; if (typeof ac === 'string') return bad(ac); if (!ac === !am) return bad('ทำแผนใหม่ได้ 2 กรณี: แผนเร่งรัดงาน หรือเปลี่ยนแปลงสัญญา');
    const id = String(p.id) + '-r' + sv.base.length, dk = 'projects/' + id, dx = doc_(dk); if (dx && !dx.deleted) return bad('มีแผนที่กำลังปรับอยู่แล้ว');
    const d = JSON.parse(JSON.stringify(p)); d.id = id; d.draftOf = p.id; d.createdAt = now; d.updatedAt = now; d.sv = { state: 'draft', mode: sv.mode, cut: sv.cut, reason: txt(q.reason), rev: sv.base.length, base: [], rounds: [] }; d.sv.kind = ac ? 'acc' : 'con'; if (ac) d.sv.acc = ac; if (am) d.sv.amend = am; if (q.mv) d.sv.mv = q.mv;
    if (q.req) { const x = arr_(sv.reqs).find(z => z.id === q.req); if (x) { x.s = 'ok'; p.updatedAt = now; write_(key, p, u.username, false); } }
    const ts = write_(dk, d, u.username, false); log_(u.username, 'site_revise', dk); return { ok: true, doc: view_(u, { key: dk, updatedAt: ts, updatedBy: u.username, deleted: false, data: d }) };
  }
  if (op === 'amend') { if (!full) return bad('forbidden'); if (!p.draftOf) return bad('แก้ข้อมูลสัญญาได้เฉพาะในร่าง Rev. ใหม่'); const am = amend_(q.amend); if (typeof am === 'string') return bad(am); if (!txt(q.reason)) return bad('กรุณาระบุเหตุผล'); sv.reason = txt(q.reason); if (sv.kind === 'acc') { const ac = accClean_(p, q.acc); if (typeof ac === 'string') return bad(ac); sv.acc = ac; delete sv.amend; } else { if (!am) return bad('ร่างนี้เป็นการเปลี่ยนแปลงสัญญา'); sv.amend = am; } if (q.mv) sv.mv = q.mv; return done(); }
  if (op === 'discard') { if (!p.draftOf || !(full || (con && sv.state === 'draft'))) return bad('forbidden'); write_(key, null, u.username, true); log_(u.username, 'site_discard', key); return { ok: true, gone: key }; }
  // ── รอบรายสัปดาห์ ──
  if (p.draftOf || sv.state !== 'ok') return bad('ต้องอนุมัติแผนก่อนจึงบันทึกความก้าวหน้าได้');
  let rd = sv.rounds.find(x => !x.closedAt); const open = () => { if (!rd) { rd = { id: nextCut_(sv), items: {} }; sv.rounds.push(rd); } rd.items = rd.items || {}; return rd; };
  if (q.round && rd && rd.id !== q.round) return bad('รอบนี้ปิดแล้ว — โหลดข้อมูลล่าสุด');
  if (op === 'claim') {
    if (!con) return bad('forbidden'); if (sv.mode === 'self') return bad('โครงการนี้ผู้ควบคุมงานเป็นผู้กรอก'); open();
    for (const id in q.items || {}) { const t = byId[id], x = q.items[id]; if (!t) continue; const i = rd.items[id] || {}; if (i.s && i.s !== 'd' && i.s !== 'ret') return bad('"' + t.name + '" ส่งให้ตรวจแล้ว แก้ไม่ได้');
      if (x === null) { if (i.s === 'd') delete rd.items[id]; continue; } let c = Number(x.c); const qn = x.q === '' || x.q == null ? null : Number(x.q);
      if (qn !== null) { if (!isFinite(qn) || qn < 0 || !(+t.qty > 0) || qn > +t.qty) return bad('ปริมาณของ "' + t.name + '" ไม่ถูกต้อง'); c = Math.round(qn / +t.qty * 1000) / 10; }
      if (!isFinite(c) || c < 0 || c > 100) return bad('% ของ "' + t.name + '" ต้องอยู่ระหว่าง 0–100'); const o = { c: c, n: txt(x.n), s: 'd' }; if (qn !== null) o.q = qn; if (i.rn) o.rn = i.rn; rd.items[id] = o; }
    let n = 0; if (q.send) { Object.keys(rd.items).forEach(k => { if (rd.items[k].s === 'd') { rd.items[k].s = 's'; n++; } }); if (!n) return bad('ยังไม่มีรายการที่จะส่ง'); rd.sentAt = now; rd.sentBy = who; }
    return done(rd.id + (q.send ? ' ส่ง ' + n : '')); }
  if (!full) return bad('forbidden');   // ตรวจ/รับรอง/ปิดรอบ: เฉพาะผู้ดูแลระบบและผู้จัดการ
  if (op === 'verify') {
    open();
    for (const id in q.items || {}) { const t = byId[id], x = q.items[id]; if (!t) continue; const i = rd.items[id] || {};
      if (x === null) { if (i.c === undefined) delete rd.items[id]; else { delete i.v; i.s = 's'; delete i.rn; } continue; }
      if (x.s === 'ret') { if (i.c === undefined) return bad('รายการนี้ผู้รับจ้างยังไม่ได้ส่ง'); if (!txt(x.rn)) return bad('กรุณาระบุเหตุผลที่ส่งกลับ'); i.s = 'ret'; i.rn = txt(x.rn); delete i.v; continue; }
      const v = Number(x.v); if (!isFinite(v) || v < 0 || v > 100) return bad('% ของ "' + t.name + '" ต้องอยู่ระหว่าง 0–100'); const adj = i.c !== undefined && i.s !== 'd' && Math.abs(v - i.c) > 0.01;
      if (i.s === 'd') { delete i.c; delete i.q; delete i.n; } if ((adj || v < pctOf_(t) - 0.01) && !txt(x.rn)) return bad('กรุณาระบุเหตุผลที่ปรับ % ของ "' + t.name + '"');
      i.v = Math.round(v * 100) / 100; i.s = adj ? 'adj' : 'ok'; if (txt(x.rn)) i.rn = txt(x.rn); else delete i.rn; rd.items[id] = i; }
    return done(rd.id); }
  if (op === 'close') {
    if (!rd) { open(); } const I = rd.items; if (Object.keys(I).some(k => I[k].s === 's')) return bad('ยังมีรายการรอตรวจ'); const at = rd.id < today_() ? rd.id : today_();
    rd.claim = total_(p, t => { const i = I[t.id]; return i && i.c !== undefined && i.s !== 'd' ? i.c : i && i.v !== undefined ? i.v : pctOf_(t); }); rd.prev = {}; const carry = {};
    Object.keys(I).forEach(k => { const t = byId[k], i = I[k]; if (!t) { delete I[k]; return; } i.p = pctOf_(t); if (i.s === 'd') { carry[k] = i; delete I[k]; return; } if (i.s === 'ret') { carry[k] = { c: i.c, n: i.n, s: 'ret', rn: i.rn }; if (i.q !== undefined) carry[k].q = i.q; return; }
      rd.prev[k] = [t.dp || null, t.pct || 0, t.actualStart || '', t.actualFinish || '']; dpInit_(t, (q.est || {})[k], at); let sum = dpKeys_(t).reduce((s, d) => s + (+t.dp[d] || 0), 0); const from = pctOf_(t);
      if (i.v >= sum) t.dp[at] = Math.round(((+t.dp[at] || 0) + i.v - sum) * 100) / 100; else { let cut = sum - i.v; dpKeys_(t).reverse().forEach(d => { const x = Math.min(cut, +t.dp[d] || 0); t.dp[d] = Math.round((t.dp[d] - x) * 100) / 100; cut -= x; if (!t.dp[d]) delete t.dp[d]; }); }
      if (!dpKeys_(t).length) { delete t.dp; t.pct = 0; t.actualFinish = ''; } else dpSync_(t); if (from !== pctOf_(t)) plog_(t, u, from, pctOf_(t), at, 'ปิดรอบ ' + rd.id + (i.rn ? ' — ' + i.rn : '')); });
    rd.ver = total_(p, pctOf_); rd.closedAt = now; rd.closedBy = who; rd.at = at; rd.remark = txt(q.remark, 2000);
    if (Object.keys(carry).length) sv.rounds.push({ id: nextCut_(sv), items: carry }); return done(rd.id + ' ' + rd.ver + '%'); }
  if (op === 'reopen') {
    if (!txt(q.reason)) return bad('กรุณาระบุเหตุผลที่เปิดรอบใหม่'); const L = sv.rounds.filter(x => x.closedAt), last = L[L.length - 1]; if (!last) return bad('ยังไม่มีรอบที่ปิด'); if (sv.base.length > 1 && last.closedAt <= sv.base[sv.base.length - 1].at) return bad('รอบนี้ปิดก่อนเปลี่ยนเป็น Rev.' + (sv.base.length - 1) + ' เปิดแก้ไขไม่ได้ ให้ปรับ % ในรอบปัจจุบันแทน');
    if (rd && Object.keys(rd.items || {}).some(k => rd.items[k].s !== 'ret' && rd.items[k].s !== 'd')) return bad('รอบถัดไปมีรายการส่งหรือตรวจแล้ว เปิดรอบก่อนหน้าไม่ได้');
    Object.keys(last.prev || {}).forEach(k => { const t = byId[k], a = last.prev[k]; if (!t) return; const from = pctOf_(t); if (a[0]) t.dp = a[0]; else delete t.dp; t.pct = a[1]; t.actualStart = a[2]; t.actualFinish = a[3]; plog_(t, u, from, pctOf_(t), last.at, 'เปิดรอบ ' + last.id + ' ใหม่ — ' + txt(q.reason)); });
    if (rd) { Object.keys(rd.items || {}).forEach(k => { if (rd.items[k].s === 'd' && !last.items[k]) last.items[k] = rd.items[k]; }); sv.rounds = sv.rounds.filter(x => x !== rd); }
    last.log = arr_(last.log).concat([{ at: now, by: who, reason: txt(q.reason), ver: last.ver }]); ['closedAt', 'closedBy', 'prev', 'claim', 'ver', 'at'].forEach(k => { delete last[k]; }); return done(last.id); }
  return bad('unknown_action');
}

/* ═══════ เชื่อมบัญชีผู้ใช้ ↔ บุคลากร ═══════ */
function saveMembers_(list, by) { return write_('team/main', { members: list, updatedAt: Date.now() }, by, false); }
function resolveLink_(q, username, by) { // คืนค่า undefined = ไม่เปลี่ยน, '' = ไม่เชื่อม, id = เชื่อม
  if (q.newMember) {
    const n = q.newMember, name = String(n.name || '').trim().slice(0, 80); if (!name) throw new Error('กรุณาระบุชื่อบุคลากร');
    const list = members_(); const id = 'm_' + Utilities.getUuid().replace(/-/g, '').slice(0, 14);
    list.push({ id: id, name: name, abbr: '', role: String(n.role || '').slice(0, 80), dept: String(n.dept || '').slice(0, 80), phone: '', email: '', active: true, color: /^#[0-9a-f]{6}$/i.test(n.color) ? n.color : '#2f6fed', leaves: [] });
    saveMembers_(list, by); return id;
  }
  if (q.memberId === undefined) return undefined; const id = String(q.memberId || ''); if (!id) return '';
  if (!members_().some(m => m.id === id)) throw new Error('ไม่พบบุคลากรที่เลือก');
  const other = users_().find(x => x.memberId === id && x.username !== username); if (other) throw new Error('บุคลากรคนนี้เชื่อมกับผู้ใช้ ' + other.username + ' อยู่แล้ว');
  return id;
}
function mergeMembers_(u, from, to) {
  const list = members_(), a = list.find(m => m.id === from), b = list.find(m => m.id === to); if (!a || !b || from === to) return { ok: false, error: 'ไม่พบบุคลากรที่เลือก' };
  const us = users_(), ua = us.find(x => x.memberId === from), ub = us.find(x => x.memberId === to);
  if (ua && ub) return { ok: false, error: 'ทั้งสองชื่อเชื่อมกับบัญชีผู้ใช้อยู่ (' + ua.username + ', ' + ub.username + ') — ยกเลิกการเชื่อมหนึ่งบัญชีก่อน' };
  const sw = ids => { const o = []; arr_(ids).forEach(x => { const y = x === from ? to : x; if (o.indexOf(y) < 0) o.push(y); }); return o; }; let n = 0;
  readAll_(0).forEach(d => {
    if (d.key.indexOf('projects/') !== 0 || d.deleted || !d.data || !(inProject_(d.data, from) || JSON.stringify(d.data).indexOf(from) >= 0)) return; const p = d.data;
    const ta = arr_(p.team).find(x => x.id === from), tb = arr_(p.team).find(x => x.id === to);
    if (ta && tb) { if (ta.lead) tb.lead = true; if (!tb.role) tb.role = ta.role; p.team = p.team.filter(x => x !== ta); } else if (ta) ta.id = to;
    arr_(p.tasks).forEach(t => { t.assignees = sw(t.assignees); Object.keys(t.daily || {}).forEach(k => { t.daily[k] = sw(t.daily[k]); });
      Object.keys(t.pslots || {}).forEach(k => { const i = k.indexOf('|'); if (k.slice(i + 1) !== from) return; const nk = k.slice(0, i + 1) + to; if (!t.pslots[nk]) t.pslots[nk] = t.pslots[k]; delete t.pslots[k]; }); });
    p.updatedAt = Date.now(); write_(d.key, p, u.username, false); n++;
  });
  ['abbr', 'role', 'dept', 'phone', 'email'].forEach(k => { if (!b[k] && a[k]) b[k] = a[k]; });
  b.leaves = arr_(b.leaves).concat(arr_(a.leaves)).filter((x, i, z) => z.indexOf(x) === i).sort();
  if (ua) sheet_('users', USER_H).getRange(ua.row, 11).setValue(to);
  saveMembers_(list.filter(m => m.id !== from), u.username); log_(u.username, 'merge_member', a.name + ' → ' + b.name);
  return { ok: true, projects: n };
}

// ลงทะเบียนลายเซ็น: บันทึกได้เฉพาะของบัญชีตัวเอง และเก็บทุกเวอร์ชัน
function sign_(u, q) {
    const x = q.data || {}, img = String(x.img || ''), n = String(x.n || '').trim().slice(0, 120), ps = String(x.p || '').trim().slice(0, 120); if (u.role === 'viewer') return { ok: false, error: 'forbidden' };
    if (!/^data:image\/png;base64,[A-Za-z0-9+\/=]+$/.test(img) || img.length > 150000) return { ok: false, error: 'รูปลายเซ็นใช้ไม่ได้หรือใหญ่เกินไป' }; if (!n || !ps) return { ok: false, error: 'ใส่ชื่อและตำแหน่งให้ครบ' };
    const k = 'ssig/' + u.username, o = doc_(k), v = arr_(o && o.data && o.data.v).concat([{ img: img, n: n, p: ps, at: today_() }]); const ts = write_(k, { v: v }, u.username, false); log_(u.username, 'sign', k); return { ok: true, updatedAt: ts, data: { v: v } };
}
function route_(q) {
  const a = q.action;
  if (a === 'ping') return { ok: true, time: Date.now(), needSetup: users_().length === 0 };
  if (a === 'login') {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const us = users_(); const name = String(q.username || '').trim().toLowerCase(); const pass = String(q.password || '');
      if (!name || !pass) return { ok: false, error: 'กรอกชื่อผู้ใช้และรหัสผ่าน' };
      const cache = CacheService.getScriptCache(), fk = 'fail_' + hash_('f', name).slice(0, 24), fails = Number(cache.get(fk)) || 0;
      if (fails >= 8) return { ok: false, error: 'ใส่รหัสผ่านผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่' };
      let u = us.find(x => x.username.toLowerCase() === name);
      if (!us.length) { // first user becomes admin
        if (!/^[a-z][a-z0-9._-]{1,39}$/.test(name)) return { ok: false, error: 'ชื่อผู้ใช้ต้องขึ้นต้นด้วย a-z และใช้ได้เฉพาะ a-z 0-9 . _ -' }; if (pass.length < PW_MIN) return { ok: false, error: 'รหัสผ่านต้องมีอย่างน้อย ' + PW_MIN + ' ตัวอักษร' };
        const salt = Utilities.getUuid(); sheet_('users', USER_H).appendRow([name, q.displayName || name, 'admin', salt, hash_(salt, pass), true, new Date(), new Date()]);
        u = users_()[0]; log_(name, 'create_admin');
      } else if (!u || hash_(u.salt, pass) !== u.passHash) { cache.put(fk, String(fails + 1), 600); return { ok: false, error: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' }; }
      else if (u.status === 'pending') return { ok: false, error: 'บัญชีนี้ส่งคำขอแล้ว กำลังรอผู้ดูแลระบบอนุมัติ' };
      else if (u.status === 'rejected') return { ok: false, error: 'คำขอสมัครใช้งานนี้ไม่ได้รับอนุมัติ — ติดต่อผู้ดูแลระบบ' };
      else if (!u.active) return { ok: false, error: 'บัญชีนี้ถูกปิดการใช้งาน — ติดต่อผู้ดูแลระบบ' };
      cache.remove(fk);
      const tok = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); tokPut_(tok, u.username);
      sheet_('users', USER_H).getRange(u.row, 8).setValue(new Date()); log_(u.username, 'login');
      return { ok: true, token: tok, user: pub_(u) };
    } finally { lock.releaseLock(); }
  }
  if (a === 'register') {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const us = users_(); if (!us.length) return { ok: false, error: 'ระบบยังไม่มีผู้ดูแล — กรุณาสร้างบัญชีผู้ดูแลระบบจากหน้าเข้าสู่ระบบก่อน' };
      const name = String(q.username || '').trim().toLowerCase(), T = v => String(v || '').trim().replace(/^[=+\-@'\s]+/, ''); const dn = T(q.displayName).slice(0, 80);
      if (!/^[a-z][a-z0-9._-]{1,39}$/.test(name)) return { ok: false, error: 'ชื่อผู้ใช้ต้องขึ้นต้นด้วย a-z และใช้ได้เฉพาะ a-z 0-9 . _ - (2 ถึง 40 ตัว)' };
      if (!dn) return { ok: false, error: 'กรุณากรอกชื่อ-นามสกุล' };
      if (String(q.password || '').length < PW_MIN) return { ok: false, error: 'รหัสผ่านต้องมีอย่างน้อย ' + PW_MIN + ' ตัวอักษร' };
      if (us.some(x => x.username.toLowerCase() === name)) return { ok: false, error: 'ชื่อผู้ใช้นี้มีผู้ใช้แล้ว กรุณาเลือกชื่ออื่น' };
      if (us.filter(x => x.status === 'pending').length >= 50) return { ok: false, error: 'มีคำขอรออนุมัติจำนวนมาก กรุณาติดต่อผู้ดูแลระบบ' };
      const salt = Utilities.getUuid();
      sheet_('users', USER_H).appendRow([name, dn, 'viewer', salt, hash_(salt, String(q.password)), false, new Date(), '', 'pending', '', '', T(q.org).slice(0, 120), T(q.pos).slice(0, 120), ['contractor', 'manager', 'designer', 'owner'].indexOf(q.party) >= 0 ? q.party : '', T(q.want).slice(0, 200)]);
      log_(name, 'register'); return { ok: true };
    } finally { lock.releaseLock(); }
  }
  const u = auth_(q.token);
  if (a === 'me') return { ok: true, user: pub_(u) };
  if (a === 'pendingCount') return { ok: true, count: u.role === 'admin' ? users_().filter(x => x.status === 'pending').length : 0 };
  if (a === 'logout') { PropertiesService.getScriptProperties().deleteProperty('tk_' + q.token); cache_().remove('tk_' + q.token); return { ok: true }; }
  if (a === 'all') return sync_(u, 0);
  if (a === 'since') {
    const t = Date.now(), lw = Number(cache_().get('lw')) || 0, since = Number(q.since) || 0;
    if (since && q.scope && lw && lw < since && (full_(u) || ext_(u))) return { ok: true, time: t, scope: q.scope, docs: [], user: ext_(u) ? Object.assign(pub_(u), { memberId: '' }) : pub_(u) };
    if (!lw) bump_(); return sync_(u, since, q.scope);
  }
  if (a === 'changePassword') {
    if (hash_(u.salt, String(q.oldPassword || '')) !== u.passHash) return { ok: false, error: 'รหัสผ่านเดิมไม่ถูกต้อง' };
    if (String(q.newPassword || '').length < PW_MIN) return { ok: false, error: 'รหัสผ่านใหม่ต้องมีอย่างน้อย ' + PW_MIN + ' ตัวอักษร' };
    const salt = Utilities.getUuid(); sheet_('users', USER_H).getRange(u.row, 4, 1, 2).setValues([[salt, hash_(salt, String(q.newPassword))]]); log_(u.username, 'change_password');
    return { ok: true };
  }
  if (a === 'set' || a === 'delete' || a === 'progress' || a === 'site') {
    if (u.role === 'viewer') return { ok: false, error: 'read_only' };
    if (!/^(projects\/[\w.:@+~-]+|team\/main)$/.test(String(q.key))) return { ok: false, error: 'bad_key' };
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { return a === 'progress' ? progress_(u, q) : a === 'site' ? site_(u, q) : set_(u, q); } finally { lock.releaseLock(); }
  }
  if (a === 'file') return fileGet_(u, q);
  if (a === 'fileUp') return fileUp_(u, q);
  const W = { docs: docs_, photo: photo_, draw: draw_, daily: daily_, man: man_, ncr: ncr_, eot: eot_, week: week_, sign: sign_ }[a];
  if (W) { const lock = LockService.getScriptLock(); lock.waitLock(25000); try { return W(u, q); } finally { lock.releaseLock(); } }
  if (a === 'users') { if (u.role !== 'admin') return { ok: false, error: 'admin_only' }; return { ok: true, users: users_().map(pub_) }; }
  if (a === 'saveUser' || a === 'mergeMembers') {
    if (u.role !== 'admin') return { ok: false, error: 'admin_only' };
    const lock = LockService.getScriptLock(); lock.waitLock(25000);
    try { return a === 'mergeMembers' ? mergeMembers_(u, String(q.from), String(q.to)) : saveUser_(u, q); } finally { lock.releaseLock(); }
  }
  return { ok: false, error: 'unknown_action' };
}
function saveUser_(u, q) {
    const short = p => String(p || '').length < PW_MIN;
    const name = String(q.username || '').trim().toLowerCase(); if (!/^[a-z][a-z0-9._-]{1,39}$/.test(name)) return { ok: false, error: 'ชื่อผู้ใช้ต้องขึ้นต้นด้วย a-z และใช้ได้เฉพาะ a-z 0-9 . _ - (2 ถึง 40 ตัว)' };
    const role = role_(q.role);
    const sh = sheet_('users', USER_H); const ex = users_().find(x => x.username === name);
    if (ex) {
      if (ex.username === u.username && (role !== 'admin' || q.active === false)) return { ok: false, error: 'เปลี่ยนสิทธิ์หรือปิดบัญชีของตัวเองไม่ได้' };
      if (q.password && short(q.password)) return { ok: false, error: 'รหัสผ่านต้องมีอย่างน้อย ' + PW_MIN + ' ตัวอักษร' };
      const mid = q.decision === 'reject' ? undefined : role === 'contractor' || role === 'owner' ? '' : resolveLink_(q, name, u.username); if (mid !== undefined) sh.getRange(ex.row, 11).setValue(mid);
      sh.getRange(ex.row, 2, 1, 2).setValues([[q.displayName || name, role]]); sh.getRange(ex.row, 6).setValue(q.active !== false);
      if (q.decision === 'approve') { sh.getRange(ex.row, 6).setValue(true); sh.getRange(ex.row, 9).setValue(''); }
      else if (q.decision === 'reject') { sh.getRange(ex.row, 6).setValue(false); sh.getRange(ex.row, 9).setValue('rejected'); }
      else if (ex.status === 'pending') sh.getRange(ex.row, 6).setValue(false);
      if (q.password) { const salt = Utilities.getUuid(); sh.getRange(ex.row, 4, 1, 2).setValues([[salt, hash_(salt, String(q.password))]]); }
    } else {
      if (short(q.password)) return { ok: false, error: 'ต้องกำหนดรหัสผ่านเริ่มต้น (อย่างน้อย ' + PW_MIN + ' ตัวอักษร)' };
      const mid = role === 'contractor' || role === 'owner' ? '' : resolveLink_(q, name, u.username) || '';
      const salt = Utilities.getUuid(); sh.appendRow([name, q.displayName || name, role, salt, hash_(salt, String(q.password)), true, new Date(), '', '', '', mid]);
    }
    if (q.access) access_(name, q.displayName || name, role, q.decision === 'reject' || (!q.decision && q.active === false) ? {} : q.access, u.username);
    log_(u.username, q.decision ? q.decision + '_user' : 'save_user', name); bump_(); return { ok: true, users: users_().map(pub_) };
}
