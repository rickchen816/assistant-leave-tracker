/**
 * 助理請假紀錄 — Google 試算表後端
 * 貼到「助理請假紀錄」試算表的 擴充功能 → Apps Script，然後部署成網頁應用程式。
 * 只需要改下面這一行：通行碼。
 */
const PASSCODE = '請改成你的通行碼';

const SH = { clinic: '診所', staff: '助理名單', leave: '請假紀錄' };
const TZ = 'Asia/Taipei';

function doGet() {
  return out_({ ok: true, msg: '助理請假紀錄後端運作中' });
}

function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: '資料格式錯誤' }); }
  if (String(req.pass || '') !== String(PASSCODE)) return out_({ ok: false, error: 'bad_pass' });
  if (req.action === 'list') return out_({ ok: true, all: listAll_() });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const fn = ACTIONS[req.action];
    if (!fn) return out_({ ok: false, error: '未知的動作' });
    const res = fn(req.data || {});
    SpreadsheetApp.flush();
    return out_(Object.assign({ ok: true }, res || {}, { all: listAll_() }));
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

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
    sh.getRange(row, 1, 1, 10).setValues([["'" + uid_('L'), "'" + d.aid, s.vals[1], d.start, end, clean_(d.type), clean_(d.half) || '全天', days, clean_(d.why), "'" + now_()]]);
  },
  delLeave: d => {
    const r = find_(SH.leave, d.id);
    sheet_(SH.leave).deleteRow(r.row);
  }
};

function listAll_() {
  const day = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '');
  return {
    clinics: rows_(SH.clinic).map(r => ({ id: String(r[0]), name: String(r[1]) })),
    staff: rows_(SH.staff).map(r => ({ id: String(r[0]), name: String(r[1]), hire: day(r[2]), over: r[3] === '' ? '' : String(r[3]), clinic: String(r[6] || ''), grade: r[7] === '' || r[7] == null ? '' : Number(r[7]), labor: r[8] === '' || r[8] == null ? '' : Number(r[8]), health: r[9] === '' || r[9] == null ? '' : Number(r[9]), note: String(r[10] || ''), status: String(r[4] || '在職'), left: day(r[11]), dep: Number(r[12]) || 0 })),
    leaves: rows_(SH.leave).map(r => ({ id: String(r[0]), aid: String(r[1]), name: String(r[2]), start: day(r[3]), end: day(r[4]) || day(r[3]), type: String(r[5]), half: String(r[6] || '全天'), days: Number(r[7]) || 0, why: String(r[8] || '') }))
  };
}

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
