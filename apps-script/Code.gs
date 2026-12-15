/**
 * 助理請假紀錄 — Google 試算表後端
 * 貼到「助理請假紀錄」試算表的 擴充功能 → Apps Script，然後部署成網頁應用程式。
 * 只需要改下面這兩行：最高管理者的帳號和密碼。
 */
const OWNER_USER = '品中';
const PASSCODE = '請改成你的通行碼';

const SH = { clinic: '診所', staff: '助理名單', leave: '請假紀錄', admin: '管理員' };
const TZ = 'Asia/Taipei';
const OWNER_ONLY = ['addClinic', 'delClinic', 'addAdmin', 'setAdmin', 'delAdmin'];

/** 第一次使用請假證明前，在 Apps Script 上方選這個函式按「執行」，完成雲端硬碟授權。 */
function authorizeDrive() {
  const f = proofFolder_();
  Logger.log('授權完成，照片會存在雲端硬碟資料夾：' + f.getName());
}

function doGet() {
  return out_({ ok: true, msg: '助理請假紀錄後端運作中' });
}

function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: '資料格式錯誤' }); }
  const me = auth_(req);
  if (!me) return out_({ ok: false, error: 'bad_pass' });
  if (req.action === 'list') return out_(reply_(me, {}));
  if (req.action === 'getProof') { try { return out_(Object.assign({ ok: true }, getProof_(me, req.data || {}))); } catch (err) { return out_({ ok: false, error: String(err.message || err) }); } }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const fn = ACTIONS[req.action];
    if (!fn) return out_({ ok: false, error: '未知的動作' });
    guard_(me, req.action, req.data || {});
    const res = fn(req.data || {});
    SpreadsheetApp.flush();
    return out_(reply_(me, res || {}));
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 權限 ---------- */
function auth_(req) {
  const user = String(req.user || '').trim(), pass = String(req.pass || '');
  if (!pass) return null;
  if (!user) return null;
  if (user === String(OWNER_USER)) return pass === String(PASSCODE) ? { name: user, role: 'owner', clinics: null } : null;
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.admin);
  if (!sh) return null;
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) !== user) continue;
    if (String(v[i][4]) === '停用') return null;
    if (String(v[i][1]) !== hash_(user, pass)) return null;
    const cl = String(v[i][3] || '全部');
    return { name: user, role: String(v[i][2]) === '可修改' ? 'editor' : 'viewer', clinics: cl === '全部' ? null : cl.split(',').map(s => s.trim()).filter(String) };
  }
  return null;
}
function guard_(me, action, d) {
  if (me.role === 'owner') return;
  if (me.role === 'viewer') throw new Error('你的帳號只能查看，沒有修改權限');
  if (OWNER_ONLY.indexOf(action) >= 0) throw new Error('只有最高管理者可以做這件事');
  if (!me.clinics) return;
  const ok = c => me.clinics.indexOf(String(c)) >= 0;
  const staffClinic = id => String(find_(SH.staff, id).vals[6] || '');
  let cs = [];
  if (action === 'addStaff') cs = [d.clinic];
  if (action === 'setStaff' || action === 'delStaff') { cs = [staffClinic(d.id)]; if ('clinic' in d) cs.push(d.clinic); }
  if (action === 'addLeave') cs = [staffClinic(d.aid)];
  if (action === 'delLeave' || action === 'addProof' || action === 'delProof') cs = [staffClinic(String(find_(SH.leave, d.id).vals[1]))];
  if (cs.some(c => !ok(c))) throw new Error('你沒有這間診所的權限');
}
function reply_(me, extra) {
  const all = listAll_();
  if (me.clinics) {
    const set = me.clinics;
    all.clinics = all.clinics.filter(c => set.indexOf(c.name) >= 0);
    all.staff = all.staff.filter(s => set.indexOf(s.clinic) >= 0);
    const ids = all.staff.map(s => s.id);
    all.leaves = all.leaves.filter(l => ids.indexOf(l.aid) >= 0);
  }
  const out = Object.assign({ ok: true }, extra, { all: all, me: me });
  if (me.role === 'owner') out.admins = listAdmins_();
  return out;
}
function adminSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.admin);
  if (!sh) { sh = ss.insertSheet(SH.admin); sh.getRange(1, 1, 1, 6).setValues([['帳號', '密碼(加密)', '權限', '可看診所', '狀態', '建立時間']]); sh.setFrozenRows(1); }
  return sh;
}
function listAdmins_() {
  const v = adminSheet_().getDataRange().getValues();
  return v.slice(1).filter(r => r[0] !== '').map(r => ({ user: String(r[0]), role: String(r[2]) === '可修改' ? 'editor' : 'viewer', clinics: String(r[3] || '全部'), status: String(r[4] || '啟用') }));
}
function findAdmin_(user) {
  const v = adminSheet_().getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(user)) return i + 1;
  return 0;
}
function hash_(user, pass) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'leave:' + user + ':' + pass, Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function clinicsCell_(c) { if (!c || c === '全部' || (Array.isArray(c) && !c.length)) return '全部'; return (Array.isArray(c) ? c : String(c).split(',')).map(s => clean_(s)).filter(String).join(','); }

const ACTIONS = {
  list: () => ({}),
  addClinic: d => {
    const name = clean_(d.name);
    if (!name) throw new Error('請輸入診所名稱');
    if (rows_(SH.clinic).some(r => r[1] === name)) throw new Error('已經有「' + name + '」了');
    sheet_(SH.clinic).appendRow(["'" + uid_('C'), name, "'" + now_()]);
  },
  delClinic: d => {
    const r = find_(SH.clinic, d.id);
    const n = rows_(SH.staff).filter(s => s[6] === r.vals[1]).length;
    if (n) throw new Error(r.vals[1] + ' 還有 ' + n + ' 位助理，請先移走或刪除');
    sheet_(SH.clinic).deleteRow(r.row);
  },
  addStaff: d => {
    const name = clean_(d.name), clinic = clean_(d.clinic);
    if (!clinic) throw new Error('請選擇診所');
    if (!name || !/^\d{4}-\d{2}-\d{2}$/.test(d.hire || '')) throw new Error('請填姓名和到職日期');
    const over = d.over === '' || d.over == null ? '' : Number(d.over);
    const sh = sheet_(SH.staff), row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 13).setValues([["'" + uid_('A'), name, d.hire, over, '在職', "'" + now_(), clinic, num_(d.grade), num_(d.labor), num_(d.health), note_(d.note), '', Math.min(3, Math.max(0, Number(d.dep) || 0))]]);
  },
  setStaff: d => {
    const r = find_(SH.staff, d.id), sh = sheet_(SH.staff);
    if (/^\d{4}-\d{2}-\d{2}$/.test(d.hire || '')) sh.getRange(r.row, 3).setValue(d.hire);
    if ('over' in d) sh.getRange(r.row, 4).setValue(d.over === '' ? '' : Number(d.over));
    if ('clinic' in d) sh.getRange(r.row, 7).setValue(clean_(d.clinic));
    if ('grade' in d) sh.getRange(r.row, 8, 1, 3).setValues([[num_(d.grade), num_(d.labor), num_(d.health)]]);
    if ('note' in d) sh.getRange(r.row, 11).setValue(note_(d.note));
    if ('dep' in d) sh.getRange(r.row, 13).setValue(Math.min(3, Math.max(0, Number(d.dep) || 0)));
    if (d.status === '離職' || d.status === '在職') {
      sh.getRange(r.row, 5).setValue(d.status);
      sh.getRange(r.row, 12).setValue(/^\d{4}-\d{2}-\d{2}$/.test(d.left || '') ? d.left : '');
    }
  },
  delStaff: d => {
    const r = find_(SH.staff, d.id);
    const lsh = sheet_(SH.leave), lv = lsh.getDataRange().getValues();
    for (let i = lv.length - 1; i >= 1; i--) if (String(lv[i][1]) === String(d.id)) lsh.deleteRow(i + 1);
    sheet_(SH.staff).deleteRow(r.row);
  },
  addLeave: d => {
    const s = find_(SH.staff, d.aid);
    const days = Number(d.days);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d.start || '') || !(days > 0)) throw new Error('請確認日期與天數');
    const end = d.end || d.start;
    if (end < d.start) throw new Error('結束日期不能早於開始日期');
    const NODATE = ['特休折現', '特休補登'];
    if (NODATE.indexOf(d.type) < 0) {
      const mine = sess_(d.half);
      const hit = listAll_().leaves.filter(l => l.aid === String(d.aid) && NODATE.indexOf(l.type) < 0 && l.start <= end && l.end >= d.start && sess_(l.half).some(x => mine.indexOf(x) >= 0));
      if (hit.length) throw new Error('這些日期和診次已經請過假，不能重複登記：' + hit.map(l => l.start + ' ' + l.type).join('、'));
    }
    const sh = sheet_(SH.leave), row = sh.getLastRow() + 1;
    const pf = saveProofs_(d.proofs, s.vals[1], d.start, d.type, s.vals[6]);
    sh.getRange(row, 1, 1, 11).setValues([["'" + uid_('L'), "'" + d.aid, s.vals[1], d.start, end, clean_(d.type), clean_(d.half) || '全天', days, clean_(d.why), "'" + now_(), pf.length ? JSON.stringify(pf) : '']]);
  },
  delLeave: d => {
    const r = find_(SH.leave, d.id);
    proofsOf_(r.vals).forEach(p => trash_(p.id));
    sheet_(SH.leave).deleteRow(r.row);
  },
  addProof: d => {
    const r = find_(SH.leave, d.id), list = proofsOf_(r.vals);
    if (list.length + (d.proofs || []).length > 6) throw new Error('每筆最多 6 張證明');
    const add = saveProofs_(d.proofs, r.vals[2], dayStr_(r.vals[3]), r.vals[5], find_(SH.staff, String(r.vals[1])).vals[6]);
    sheet_(SH.leave).getRange(r.row, 11).setValue(JSON.stringify(list.concat(add)));
    if ('why' in d) sheet_(SH.leave).getRange(r.row, 9).setValue(clean_(d.why));
  },
  delProof: d => {
    const r = find_(SH.leave, d.id), list = proofsOf_(r.vals), keep = list.filter(p => p.id !== d.fid);
    if (keep.length === list.length) throw new Error('找不到這張照片');
    trash_(d.fid);
    sheet_(SH.leave).getRange(r.row, 11).setValue(keep.length ? JSON.stringify(keep) : '');
  },
  addAdmin: d => {
    const user = clean_(d.user), pass = String(d.pass || '');
    if (!user) throw new Error('請輸入帳號');
    if (user === String(OWNER_USER)) throw new Error('這是最高管理者的帳號，請換一個');
    if (pass.length < 4) throw new Error('密碼至少 4 個字');
    if (findAdmin_(user)) throw new Error('已經有「' + user + '」這個帳號了');
    adminSheet_().appendRow([user, hash_(user, pass), d.role === 'editor' ? '可修改' : '只能看', clinicsCell_(d.clinics), '啟用', "'" + now_()]);
  },
  setAdmin: d => {
    const row = findAdmin_(d.user); if (!row) throw new Error('找不到這個帳號');
    const sh = adminSheet_();
    if ('role' in d) sh.getRange(row, 3).setValue(d.role === 'editor' ? '可修改' : '只能看');
    if ('clinics' in d) sh.getRange(row, 4).setValue(clinicsCell_(d.clinics));
    if (d.status === '啟用' || d.status === '停用') sh.getRange(row, 5).setValue(d.status);
    if (d.pass) { if (String(d.pass).length < 4) throw new Error('密碼至少 4 個字'); sh.getRange(row, 2).setValue(hash_(String(d.user), String(d.pass))); }
  },
  delAdmin: d => {
    const row = findAdmin_(d.user); if (!row) throw new Error('找不到這個帳號');
    adminSheet_().deleteRow(row);
  }
};

function listAll_() {
  const day = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '');
  return {
    clinics: rows_(SH.clinic).map(r => ({ id: String(r[0]), name: String(r[1]) })),
    staff: rows_(SH.staff).map(r => ({ id: String(r[0]), name: String(r[1]), hire: day(r[2]), over: r[3] === '' ? '' : String(r[3]), clinic: String(r[6] || ''), grade: r[7] === '' || r[7] == null ? '' : Number(r[7]), labor: r[8] === '' || r[8] == null ? '' : Number(r[8]), health: r[9] === '' || r[9] == null ? '' : Number(r[9]), note: String(r[10] || ''), status: String(r[4] || '在職'), left: day(r[11]), dep: Number(r[12]) || 0 })),
    leaves: rows_(SH.leave).map(r => ({ id: String(r[0]), aid: String(r[1]), name: String(r[2]), start: day(r[3]), end: day(r[4]) || day(r[3]), type: String(r[5]), half: String(r[6] || '全天'), days: Number(r[7]) || 0, why: String(r[8] || ''), proofs: proofsOf_(r).map(p => ({ id: p.id, t: p.t })) }))
  };
}

/* ---------- 請假證明（存在擁有者的雲端硬碟，不公開） ---------- */
function proofFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PROOF_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('助理請假證明');
  props.setProperty('PROOF_FOLDER', f.getId());
  return f;
}
function proofsOf_(row) { try { const v = JSON.parse(String(row[10] || '[]')); return Array.isArray(v) ? v : []; } catch (e) { return []; } }
function saveProofs_(proofs, name, start, type, clinic) {
  if (!Array.isArray(proofs) || !proofs.length) return [];
  if (proofs.length > 6) throw new Error('每筆最多 6 張證明');
  const folder = staffFolder_(clinic, name);
  return proofs.map((p, i) => {
    const data = String(p.data || '');
    if (!data || data.length > 8000000) throw new Error('照片太大或格式錯誤');
    const blob = Utilities.newBlob(Utilities.base64Decode(data), 'image/jpeg', name + '_' + start + '_' + type + '_' + now_().replace(/\D/g, '') + '_' + (i + 1) + '.jpg');
    const file = folder.createFile(blob);
    const t = String(p.thumb || '');
    return { id: file.getId(), t: /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(t) && t.length < 12000 ? t : '' };
  });
}
function subFolder_(parent, name) {
  name = String(name || '未分類').replace(/[\\/]/g, '-').trim() || '未分類';
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
/** 助理請假證明 / 診所 / 助理姓名 */
function staffFolder_(clinic, name) { return subFolder_(subFolder_(proofFolder_(), clinic), name); }
/** 把已經上傳、還放在最外層的證明照片，搬到「診所／助理」資料夾。可在 Apps Script 選這個函式按「執行」。 */
function organizeProofs() {
  const root = proofFolder_(), staff = {}, v = sheet_(SH.leave).getDataRange().getValues();
  rows_(SH.staff).forEach(r => staff[String(r[0])] = { name: String(r[1]), clinic: String(r[6] || '') });
  let n = 0;
  for (let i = 1; i < v.length; i++) {
    const s = staff[String(v[i][1])] || { name: String(v[i][2]), clinic: '' };
    proofsOf_(v[i]).forEach(p => {
      try {
        const f = DriveApp.getFileById(p.id), ps = f.getParents();
        if (ps.hasNext() && ps.next().getId() === root.getId()) { f.moveTo(staffFolder_(s.clinic, s.name)); n++; }
      } catch (e) {}
    });
  }
  Logger.log('已整理 ' + n + ' 張證明照片');
}
function trash_(id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
function getProof_(me, d) {
  const v = sheet_(SH.leave).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (!proofsOf_(v[i]).some(p => p.id === d.fid)) continue;
    if (me.clinics) { const c = String(find_(SH.staff, String(v[i][1])).vals[6] || ''); if (me.clinics.indexOf(c) < 0) throw new Error('你沒有這間診所的權限'); }
    const b = DriveApp.getFileById(d.fid).getBlob();
    return { mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
  }
  throw new Error('找不到這張照片');
}
function dayStr_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || ''); }
function sheet_(n) { const s = SpreadsheetApp.getActive().getSheetByName(n); if (!s) throw new Error('找不到分頁：' + n); return s; }
function rows_(n) { const v = sheet_(n).getDataRange().getValues(); return v.slice(1).filter(r => r[0] !== '' && r[1] !== ''); }
function find_(n, id) {
  const v = sheet_(n).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) return { row: i + 1, vals: v[i] };
  throw new Error('找不到這筆資料，可能已被刪除，請重新整理');
}
function sess_(h) {
  h = String(h || '全天');
  if (h === '全天') return ['早', '午'];
  if (h === '上午') return ['早'];
  if (h === '下午') return ['午'];
  if (h === '晚上') return ['晚'];
  const r = ['早', '午', '晚'].filter(x => h.indexOf(x) >= 0);
  return r.length ? r : ['早', '午'];
}
function num_(v) { if (v === '' || v == null) return ''; const n = Number(String(v).replace(/[,$\s]/g, '')); return isNaN(n) ? '' : n; }
function note_(s) { s = String(s == null ? '' : s).trim().slice(0, 3000); return s ? "'" + s : ''; }
function clean_(s) { return String(s == null ? '' : s).trim().slice(0, 80).replace(/^[=+\-@]/, "'$&"); }
function uid_(p) { return p + Date.now().toString(36) + Math.random().toString(36).slice(2, 5); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
