/**
 * Jigsaw Micro-present – backend (Google Apps Script), v4: nhiều lớp, 2 kiểu thuyết trình, kết quả trực tiếp.
 *
 * v4 so với v3:
 *   - Hai kiểu buổi: "jigsaw" (mỗi nhóm một chủ đề, xoay vòng) và "ab" (hai dãy A/B, mỗi lượt 2 chủ đề).
 *     Backend không cần biết kiểu: phân công vẫn là rotation[lượt][bàn đích] = { presenterId, fromGroup, topic }.
 *   - Phiếu chấm chỉ mở sau khi người trình bày nói xong (GV/đồng hồ gọi openScoring).
 *   - Action "live": điểm trung bình chạy trực tiếp kiểu Mentimeter (GV: mọi bàn; SV trình bày: điểm của mình;
 *     SV đã chấm: điểm của khách tại bàn mình). Đọc từ CacheService, chỉ dựng lại từ Sheet khi cache trống.
 *   - Mã buổi có hậu tố ngẫu nhiên → bốc thăm lại / dạy lại cùng ngày không lẫn điểm.
 * v4.1: submitScore / live chỉ đọc các dòng của buổi hiện tại (TextFinder) thay vì cả sheet Scores,
 *   để cả lớp gửi phiếu cùng lúc sau phần trình bày mà không bị "Lock timeout"; cache lớp của SV 2 phút.
 * v4.2: action "classHistory" (GV, bỏ qua các buổi trình duyệt đã cache) cho tổng kết học kỳ và bốc thăm ưu tiên người chưa đi đủ lần;
 *   SV chỉ nhận phân công tới lượt đang chạy (không biết trước lượt sau ai đi).
 * v5: gộp app Điểm danh QR. Dùng chung lớp + tài khoản SV.
 *   - Classes thêm cột start (giờ vào lớp HH:MM) và days (thứ học, "1,3" = T2,T4; 0 = CN).
 *   - Sheet Attendance: mỗi SV mỗi buổi một dòng (sửa tại chỗ, không xoá dòng).
 *   - Mã QR của SV đổi mỗi 20 giây: "AT1|MSSV|cửa sổ|chữ ký", chữ ký = HMAC(khoá riêng của SV, cửa sổ).
 *     Khoá riêng = HMAC(ATT_SECRET, MSSV) chỉ gửi cho chính SV đã đăng nhập → ảnh chụp màn hình hết hạn sau ~40 giây.
 *   - Tab "ĐD – <tên lớp>": bảng điểm danh cả học kỳ, tự cập nhật khi GV bấm Xong (và từ menu).
 *   - v5.1: điện thoại GV (quét) báo lớp + kiểu điểm danh qua "att.live"; máy tính (màn chiếu) đọc lại trong "att.day" và tự chuyển theo.
 *
 * CÀI ĐẶT / CẬP NHẬT:
 * 1. Mở Google Sheet → Tiện ích mở rộng → Apps Script → dán đè toàn bộ file này → Lưu.
 * 2. Chạy hàm setup() một lần (cấp quyền nếu được hỏi). setup() tự chuyển dữ liệu của bản cũ (1 lớp) sang lớp đầu tiên.
 * 3. Project Settings → Script properties:
 *      TEACHER_EMAIL     email GV dùng để đăng nhập (nhiều email cách nhau bằng dấu phẩy)
 *      TEACHER_PASSWORD  mật khẩu GV (≥ 6 ký tự)
 *      SHOW_TEACHER_SCORE  "true" nếu muốn SV thấy điểm GV chấm mình (mặc định ẩn)
 * 4. Deploy → Manage deployments → Edit → Who has access: Anyone → Version: New version → Deploy.
 *
 * Mô hình dữ liệu:
 *   Classes  : mỗi lớp một dòng (mã lớp riêng, số nhóm, mở/khoá đăng ký, lưu trữ)
 *   Accounts : mỗi SV một tài khoản (MSSV + mật khẩu), dùng chung cho mọi lớp
 *   Members  : SV thuộc lớp nào, nhóm nào (một SV có thể học nhiều lớp)
 *   State    : phân công từng buổi (mỗi buổi thuộc một lớp)
 *   Scores   : mỗi phiếu chấm một dòng
 */

const SH = { state: 'State', scores: 'Scores', accounts: 'Accounts', sessions: 'Sessions', classes: 'Classes', members: 'Members', att: 'Attendance' };
const SCORE_HEADERS = [
  'timestamp', 'sessionId', 'round', 'raterId', 'raterName', 'raterGroup',
  'presenterId', 'presenterName', 'presenterGroup', 'topic',
  'detail', 'total', 'comment', 'role'
];
const ACC_HEADERS = ['studentId', 'name', 'hash', 'salt', 'createdAt', 'lastLogin', 'group'];   // cột group: chỉ dữ liệu bản cũ
const SES_HEADERS = ['token', 'role', 'userId', 'expiresAt'];
const CLASS_HEADERS = ['classId', 'name', 'semester', 'code', 'groups', 'maxPerGroup', 'open', 'status', 'createdAt', 'start', 'days', 'end'];
const ATT_HEADERS = ['classId', 'date', 'studentId', 'name', 'status', 'level', 'time', 'method', 'updatedAt'];
const MEM_HEADERS = ['classId', 'studentId', 'name', 'group', 'joinedAt', 'addedBy', 'dob'];   // addedBy: gv = GV nhập sẵn, sv = SV tự đăng ký
const STATE_HEADERS = ['key', 'json', 'updatedAt'];
const COL = {}; SCORE_HEADERS.forEach((h, i) => { COL[h] = i; });
const LEVELS = [1, 0.75, 0.5, 0.25];
const MAX_CRITERIA = 12;
const SESSION_TTL_MS = 12 * 60 * 60 * 1000;
const MIN_PW = 6;

/* ================= Cài đặt ================= */

function setup() {
  ensureSheet_(SH.state, STATE_HEADERS);
  ensureSheet_(SH.scores, SCORE_HEADERS);
  ensureSheet_(SH.accounts, ACC_HEADERS);
  ensureSheet_(SH.classes, CLASS_HEADERS);
  ensureSheet_(SH.members, MEM_HEADERS);
  ensureSheet_(SH.sessions, SES_HEADERS).hideSheet();
  ensureSheet_(SH.att, ATT_HEADERS);
  ensureHeaders_(SH.classes, CLASS_HEADERS);
  ensureHeaders_(SH.members, MEM_HEADERS);
  attSecret_();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('TEACHER_EMAIL')) p.setProperty('TEACHER_EMAIL', Session.getEffectiveUser().getEmail() || '');
  if (p.getProperty('TEACHER_PASSWORD') === null) p.setProperty('TEACHER_PASSWORD', '');
  if (p.getProperty('SHOW_TEACHER_SCORE') === null) p.setProperty('SHOW_TEACHER_SCORE', 'false');
  migrateLegacy_();
}

/** Bản cũ chỉ có 1 lớp (CLASS_CONFIG + cột group trong Accounts) → tạo lớp đầu tiên và Members */
function migrateLegacy_() {
  const csh = ensureSheet_(SH.classes, CLASS_HEADERS);
  if (csh.getLastRow() > 1) return;
  const p = PropertiesService.getScriptProperties();
  const raw = p.getProperty('CLASS_CONFIG');
  const accRows = ensureSheet_(SH.accounts, ACC_HEADERS).getDataRange().getValues().slice(1);
  if (!raw && !accRows.length) return;
  const c = raw ? JSON.parse(raw) : {};
  const classId = 'C' + Date.now().toString(36);
  csh.appendRow([classId, c.name || 'Lớp 1', '', String(c.code || 'LOP-1').toUpperCase(), Number(c.groups) || 6, Number(c.maxPerGroup) || 0, !!c.open, 'active', new Date()]);
  const msh = ensureSheet_(SH.members, MEM_HEADERS);
  accRows.forEach(r => { if (r[0]) msh.appendRow([classId, String(r[0]), r[1], Number(r[6]) || 0, r[4] || new Date()]); });
  p.setProperty('LEGACY_CLASS_ID', classId);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Jigsaw')
    .addItem('Cập nhật bảng Tổng hợp điểm (mọi lớp)', 'buildSummary')
    .addItem('Cập nhật bảng Điểm danh (mọi lớp)', 'buildAttendanceSummary')
    .addToUi();
}

/* ================= HTTP ================= */

function doGet(e) {
  return json_({ ok: true, app: 'jigsaw', version: 5 });
}

function doPost(e) {
  let b;
  try { b = JSON.parse((e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ ok: false, error: 'Dữ liệu gửi lên không hợp lệ.' }); }

  const PUBLIC = { ping: 1, classInfo: 1, 'auth.lookup': 1, 'auth.studentLogin': 1, 'auth.studentSignup': 1, 'auth.teacherLogin': 1 };
  const TEACHER = { importRoster: 1, 'att.live': 1, 'att.scan': 1, 'att.mark': 1, 'att.day': 1, 'att.finish': 1, 'att.history': 1, setState: 1, setRound: 1, openScoring: 1, teacherScore: 1, scores: 1, accounts: 1, resetStudent: 1,
                    listClasses: 1, saveClass: 1, classSessions: 1, classHistory: 1, removeMember: 1, clearRoster: 1 };
  const WRITES = { importRoster: 1, 'att.scan': 1, 'att.mark': 1, 'att.finish': 1, 'auth.studentSignup': 1, 'auth.changePassword': 1, setState: 1, setRound: 1, openScoring: 1,
                   teacherScore: 1, submitScore: 1, resetStudent: 1, saveClass: 1, removeMember: 1, clearRoster: 1 };

  const lock = WRITES[b.action] ? LockService.getScriptLock() : null;
  try {
    // Hàng đợi ghi đầy (nhiều thao tác cùng lúc) → báo BUSY để trình duyệt tự thử lại, không văng lỗi tiếng Anh
    if (lock && !lock.tryLock(25000)) return json_({ ok: false, error: 'BUSY' });
    let ctx = null;
    if (!PUBLIC[b.action]) {
      ctx = getSession_(b.token);
      if (!ctx) return json_({ ok: false, error: 'SESSION_EXPIRED' });
      if (TEACHER[b.action] && ctx.role !== 'teacher') return json_({ ok: false, error: 'Chỉ giảng viên mới làm được thao tác này.' });
    }
    switch (b.action) {
      case 'ping':                return json_({ ok: true });
      case 'classInfo':           return json_(classInfo_(b.classCode));
      case 'auth.studentSignup':  return json_(studentSignup_(b));
      case 'auth.lookup':         return json_(lookupStudent_(b.studentId));
      case 'importRoster':        return json_(importRoster_(b));
      case 'auth.studentLogin':   return json_(studentLogin_(b));
      case 'auth.teacherLogin':   return json_(teacherLogin_(b));
      case 'auth.changePassword': return json_(changePassword_(ctx, b));
      case 'auth.logout':         deleteSession_(b.token); return json_({ ok: true });
      case 'state':               return json_(stateFor_(ctx, b));
      case 'submitScore':         return json_(submitScore_(b, 'peer', ctx));
      case 'myHistory':           return json_(myHistory_(ctx));
      case 'live':                return json_(live_(ctx, b));
      case 'att.key':             return json_(attKey_(ctx));
      case 'att.mine':            return json_(attMine_(ctx, b));
      case 'att.scan':            return json_(attScan_(b, ctx));
      case 'att.live':            return json_(attSetLive_(ctx, b.classId, b.mode));
      case 'att.mark':            return json_(attMark_(b));
      case 'att.day':             return json_(attDay_(b.classId, b.date, ctx));
      case 'att.finish':          return json_(attFinish_(b));
      case 'att.history':         return json_(attHistory_(b.classId));
      // ---- GV ----
      case 'listClasses':   return json_({ ok: true, classes: listClasses_() });
      case 'saveClass':     return json_(saveClass_(b.cls));
      case 'classSessions': return json_({ ok: true, sessions: classSessions_(b.classId) });
      case 'classHistory':  return json_(classHistory_(b.classId, b.skip));
      case 'setState':      return json_(saveState_(b.state));
      case 'setRound': {
        const st = getState_(b.sessionId);
        if (!st) return json_({ ok: false, error: 'no_session' });
        st.currentRound = Math.max(0, Math.min(Number(b.round) || 0, st.rounds));
        return json_(saveState_(st));
      }
      case 'openScoring': {                 // mở phiếu chấm của lượt (khi người trình bày nói xong)
        const st = getState_(b.sessionId);
        if (!st) return json_({ ok: false, error: 'no_session' });
        st.openRound = Math.max(Number(st.openRound) || 0, Number(b.round) || 0);
        return json_(saveState_(st));
      }
      case 'teacherScore':  return json_(submitScore_(b, 'teacher', ctx));
      case 'scores':        return json_({ ok: true, rows: readScores_(b.sessionId) });
      case 'accounts':      return json_({ ok: true, rows: listMembers_(b.classId) });
      case 'resetStudent':  return json_(resetStudent_(b.studentId));
      case 'removeMember':  return json_(removeMember_(b.classId, b.studentId));
      case 'clearRoster':   return json_(clearRoster_(b.classId));
      default:              return json_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    if (lock) try { lock.releaseLock(); } catch (_) {}
  }
}

/* ================= Lớp học ================= */

function listClasses_() {
  migrateLegacy_();
  const cnt = {};
  ensureSheet_(SH.members, MEM_HEADERS).getDataRange().getValues().slice(1).forEach(r => { cnt[r[0]] = (cnt[r[0]] || 0) + 1; });
  return ensureSheet_(SH.classes, CLASS_HEADERS).getDataRange().getValues().slice(1).filter(r => r[0]).map(r => ({
    classId: String(r[0]), name: r[1], semester: r[2], code: String(r[3]), groups: Number(r[4]) || 6,
    maxPerGroup: Number(r[5]) || 0, open: r[6] === true || r[6] === 'TRUE', status: r[7] || 'active', students: cnt[r[0]] || 0,
    start: hhmm_(r[9]), end: hhmm_(r[11]), days: String(r[10] === undefined ? '' : r[10]).split(',').map(x => x.trim()).filter(x => /^[0-6]$/.test(x)).map(Number)
  }));
}

function findClass_(pred) { return listClasses_().find(pred) || null; }

function saveClass_(cls) {
  if (!cls) return { ok: false, error: 'Thiếu thông tin lớp.' };
  const name = String(cls.name || '').trim().slice(0, 80);
  const code = String(cls.code || '').trim().toUpperCase();
  if (!name) return { ok: false, error: 'Nhập tên lớp.' };
  if (!/^[A-Z0-9-]{4,16}$/.test(code)) return { ok: false, error: 'Mã lớp gồm 4–16 ký tự chữ/số.' };
  if (listClasses_().some(c => c.code === code && c.classId !== cls.classId)) return { ok: false, error: 'Mã lớp này đã dùng cho lớp khác.' };
  const row = [cls.classId || ('C' + Date.now().toString(36)), name, String(cls.semester || '').slice(0, 40), code,
    Math.max(2, Math.min(8, Number(cls.groups) || 6)), Math.max(0, Number(cls.maxPerGroup) || 0), !!cls.open,
    cls.status === 'archived' ? 'archived' : 'active', new Date(),
    hhmm_(cls.start), (Array.isArray(cls.days) ? cls.days : []).map(Number).filter((d, i, a) => d >= 0 && d <= 6 && a.indexOf(d) === i).join(',')];
  row.push(hhmm_(cls.end));
  if (cls.start && !row[9]) return { ok: false, error: 'Giờ vào lớp dạng HH:MM, vd 07:00.' };
  if (cls.end && !row[11]) return { ok: false, error: 'Giờ tan lớp dạng HH:MM, vd 09:30.' };
  const sh = ensureSheet_(SH.classes, CLASS_HEADERS);
  ensureHeaders_(SH.classes, CLASS_HEADERS);
  const hit = cls.classId ? findRow_(sh, 0, cls.classId) : null;
  if (hit) { row[8] = hit.values[8]; sh.getRange(hit.row, 1, 1, row.length).setValues([row]); }
  else sh.appendRow(row);
  return { ok: true, cls: findClass_(c => c.classId === row[0]) };
}

function groupCounts_(classId) {
  const cnt = {};
  ensureSheet_(SH.members, MEM_HEADERS).getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[0]) !== String(classId)) return;
    const g = Number(r[3]) || 0; if (g) cnt[g] = (cnt[g] || 0) + 1;
  });
  return cnt;
}

/** Trang đăng ký gọi khi SV nhập mã lớp */
function classInfo_(code) {
  const c = findClass_(x => x.code === String(code || '').trim().toUpperCase());
  if (!c || c.status !== 'active') return { ok: false, error: 'Mã lớp không đúng.' };
  if (!c.open) return { ok: false, error: 'Lớp đã khoá đăng ký. Liên hệ giảng viên.' };
  const cnt = groupCounts_(c.classId);
  const groups = [];
  for (let g = 1; g <= c.groups; g++) groups.push({ group: g, count: cnt[g] || 0, max: c.maxPerGroup });
  return { ok: true, name: c.name, groups: groups };
}

/** SV gọi "state" mỗi 5–10 giây → cache 2 phút, khỏi đọc Classes + Members mỗi lần. fresh = bỏ qua cache. */
const memKey_ = id => 'mem_' + normId_(id);
function membershipsOf_(studentId, fresh) {
  const key = normId_(studentId);
  const cache = CacheService.getScriptCache();
  if (!fresh) { const hit = cache.get(memKey_(key)); if (hit) { try { return JSON.parse(hit); } catch (e) {} } }
  const classes = listClasses_();
  const out = ensureSheet_(SH.members, MEM_HEADERS).getDataRange().getValues().slice(1)
    .filter(r => normId_(r[1]) === key)
    .map(r => { const c = classes.find(x => x.classId === String(r[0])); return c ? { classId: c.classId, name: c.name, group: Number(r[3]) || 0, status: c.status } : null; })
    .filter(Boolean);
  cache.put(memKey_(key), JSON.stringify(out), 120);
  return out;
}

function listMembers_(classId) {
  const acc = {};
  ensureSheet_(SH.accounts, ACC_HEADERS).getDataRange().getValues().slice(1).forEach(r => { acc[normId_(r[0])] = r; });
  return ensureSheet_(SH.members, MEM_HEADERS).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]) === String(classId))
    .map(r => {
      const a = acc[normId_(r[1])];
      return { studentId: String(r[1]), name: r[2], group: Number(r[3]) || 0, hasAccount: !!a, addedBy: String(r[5] || 'sv'), dob: dobStr_(r[6]),
               lastLogin: a && a[5] instanceof Date ? a[5].toISOString() : (a ? a[5] : '') };
    });
}

function removeMember_(classId, studentId) {
  const sh = ensureSheet_(SH.members, MEM_HEADERS);
  const v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) {
    if (String(v[i][0]) === String(classId) && normId_(v[i][1]) === normId_(studentId)) {
      sh.deleteRow(i + 1); CacheService.getScriptCache().remove(memKey_(studentId)); return { ok: true };
    }
  }
  return { ok: false, error: 'Không tìm thấy SV trong lớp.' };
}

/** Xoá toàn bộ danh sách SV của một lớp (giữ tài khoản SV, điểm danh và điểm đã có). Ghi lại sheet một lần. */
function clearRoster_(classId) {
  classId = String(classId || '');
  if (!classId) return { ok: false, error: 'Chưa chọn lớp.' };
  const sh = ensureSheet_(SH.members, MEM_HEADERS);
  const v = sh.getDataRange().getValues();
  if (v.length <= 1) return { ok: true, removed: 0 };
  const keep = [], gone = [];
  v.slice(1).forEach(r => (String(r[0]) === classId ? gone : keep).push(r));
  if (!gone.length) return { ok: true, removed: 0 };
  sh.getRange(2, 1, v.length - 1, v[0].length).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, v[0].length).setValues(keep);
  const cache = CacheService.getScriptCache();
  const keys = gone.map(r => memKey_(r[1]));
  for (let i = 0; i < keys.length; i += 100) cache.removeAll(keys.slice(i, i + 100));
  return { ok: true, removed: gone.length };
}

/* ================= Đăng ký / đăng nhập ================= */

/* ---------- Danh sách lớp do GV nhập sẵn ---------- */

/** GV dán MSSV, họ tên, nhóm (nhóm có thể trống). Có rồi → cập nhật tên/nhóm; chưa có → thêm (addedBy = gv). */
function importRoster_(b) {
  const c = findClass_(x => x.classId === String(b.classId || ''));
  if (!c) return { ok: false, error: 'Chưa chọn lớp.' };
  const rows = Array.isArray(b.rows) ? b.rows : [];
  if (!rows.length) return { ok: false, error: 'Danh sách trống.' };
  ensureHeaders_(SH.members, MEM_HEADERS);
  const sh = ensureSheet_(SH.members, MEM_HEADERS);
  const v = sh.getDataRange().getValues();
  const at = {}; for (let i = 1; i < v.length; i++) if (String(v[i][0]) === c.classId) at[normId_(v[i][1])] = i + 1;
  const bad = [], add = []; let updated = 0;
  const seen = {};
  rows.forEach(r => {
    const id = String(r.id || '').trim(), name = String(r.name || '').trim().replace(/\s+/g, ' ');
    const dob = dobStr_(r.dob);
    const g = Number(r.group) || 0;
    if (!/^[A-Za-z0-9]{4,20}$/.test(id) || name.length < 3 || g < 0 || g > c.groups || seen[normId_(id)]) { bad.push(id || name || '?'); return; }
    seen[normId_(id)] = 1;
    const row = at[normId_(id)];
    if (row) {
      sh.getRange(row, 3).setValue(name);
      if (g) sh.getRange(row, 4).setValue(g);
      updated++;
      if (dob) sh.getRange(row, 7).setNumberFormat('@').setValue(dob);
    } else add.push([c.classId, id, name, g || '', '', 'gv', dob]);
    CacheService.getScriptCache().remove(memKey_(id));
  });
  if (add.length) { const r0 = sh.getLastRow() + 1; sh.getRange(r0, 7, add.length, 1).setNumberFormat('@'); sh.getRange(r0, 1, add.length, add[0].length).setValues(add); }
  // Tên chuẩn theo danh sách GV cho các tài khoản đã có
  const ash = ensureSheet_(SH.accounts, ACC_HEADERS);
  const av = ash.getDataRange().getValues();
  rows.forEach(r => {
    for (let i = 1; i < av.length; i++) if (normId_(av[i][0]) === normId_(r.id) && r.name && av[i][1] !== r.name) { ash.getRange(i + 1, 2).setValue(String(r.name).trim()); break; }
  });
  return { ok: true, added: add.length, updated: updated, bad: bad };
}

/** Ngày sinh dạng dd/mm/yyyy (nhận dd/mm/yyyy, d-m-yy, yyyy-mm-dd hoặc ô ngày của Sheet) */
function dobStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'dd/MM/yyyy');
  const t = String(v || '').trim();
  let m = t.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2}|\d{4})$/);
  if (m) { const y = m[3].length === 2 ? (Number(m[3]) > 50 ? '19' : '20') + m[3] : m[3]; return ('0' + m[1]).slice(-2) + '/' + ('0' + m[2]).slice(-2) + '/' + y; }
  m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return ('0' + m[3]).slice(-2) + '/' + ('0' + m[2]).slice(-2) + '/' + m[1];
  return '';
}

/** Các dòng của SV trong danh sách lớp (lớp đang dạy) */
function rosterRowsOf_(studentId) {
  const key = normId_(studentId), classes = listClasses_();
  return ensureSheet_(SH.members, MEM_HEADERS).getDataRange().getValues().slice(1)
    .filter(r => normId_(r[1]) === key)
    .map(r => { const c = classes.find(x => x.classId === String(r[0])); return c && c.status === 'active' ? { cls: c, name: String(r[2] || ''), group: Number(r[3]) || 0, by: String(r[5] || 'sv') } : null; })
    .filter(Boolean);
}
/** Lớp có danh sách GV nhập sẵn → chỉ SV có tên trong danh sách mới đăng ký được */
function classHasRoster_(classId) {
  return ensureSheet_(SH.members, MEM_HEADERS).getDataRange().getValues().slice(1).some(r => String(r[0]) === String(classId) && String(r[5]) === 'gv');
}

/** Bước 1 đăng ký: SV nhập MSSV → biết họ tên + các lớp GV đã xếp (để SV xác nhận đúng là mình) */
function lookupStudent_(studentId) {
  const id = String(studentId || '').trim();
  if (!/^[A-Za-z0-9]{4,20}$/.test(id)) return { ok: false, error: 'MSSV chỉ gồm chữ và số (4–20 ký tự).' };
  const hasAccount = !!findRow_(ensureSheet_(SH.accounts, ACC_HEADERS), 0, id);
  const rows = rosterRowsOf_(id).filter(r => r.by === 'gv');
  if (!rows.length) return { ok: true, found: false, hasAccount: hasAccount };
  return { ok: true, found: true, hasAccount: hasAccount, name: rows[0].name,
           classes: rows.map(r => ({ classId: r.cls.classId, name: r.cls.name, group: r.group, groups: r.cls.groups, maxPerGroup: r.cls.maxPerGroup })) };
}

/** Đăng ký.
 *  (1) Không mã lớp: MSSV phải có trong danh sách GV nhập → họ tên lấy theo danh sách, vào mọi lớp có tên mình.
 *  (2) Có mã lớp (lớp không nhập danh sách): như cũ, SV tự nhập họ tên + chọn nhóm. */
function studentSignup_(b) {
  const id = String(b.studentId || '').trim();
  const pw = String(b.password || '');
  if (!/^[A-Za-z0-9]{4,20}$/.test(id)) return { ok: false, error: 'MSSV chỉ gồm chữ và số (4–20 ký tự).' };
  if (pw.trim().length < MIN_PW) return { ok: false, error: 'Mật khẩu phải có ít nhất 6 ký tự.' };
  const ash = ensureSheet_(SH.accounts, ACC_HEADERS);
  const hit = findRow_(ash, 0, id);

  if (!String(b.classCode || '').trim()) {
    if (hit) return { ok: false, error: 'MSSV này đã có tài khoản. Hãy đăng nhập (quên mật khẩu thì báo giảng viên).' };
    const rows = rosterRowsOf_(id).filter(r => r.by === 'gv');
    if (!rows.length) return { ok: false, error: 'MSSV chưa có trong danh sách lớp nào. Kiểm tra lại MSSV hoặc báo giảng viên.' };
    const msh = ensureSheet_(SH.members, MEM_HEADERS);
    const mv = msh.getDataRange().getValues();
    const picks = b.groups || {};
    for (const r of rows) {
      if (r.group) continue;
      const g = Number(picks[r.cls.classId]);
      if (!(g >= 1 && g <= r.cls.groups)) return { ok: false, error: 'Chọn nhóm cho lớp ' + r.cls.name + '.' };
      if (r.cls.maxPerGroup && (groupCounts_(r.cls.classId)[g] || 0) >= r.cls.maxPerGroup) return { ok: false, error: 'Nhóm ' + g + ' lớp ' + r.cls.name + ' đã đủ người.' };
    }
    for (let i = 1; i < mv.length; i++) {
      if (normId_(mv[i][1]) !== normId_(id)) continue;
      const r = rows.find(x => x.cls.classId === String(mv[i][0])); if (!r) continue;
      if (!r.group) msh.getRange(i + 1, 4).setValue(Number(picks[r.cls.classId]));
      msh.getRange(i + 1, 5).setValue(new Date());
    }
    const salt = Utilities.getUuid();
    ash.appendRow([id, rows[0].name, hash_(salt, pw), salt, new Date(), new Date(), '']);
    CacheService.getScriptCache().remove(memKey_(id));
    return loginResult_('student', { id: id, name: rows[0].name });
  }

  const c = findClass_(x => x.code === String(b.classCode || '').trim().toUpperCase());
  if (!c || c.status !== 'active') return { ok: false, error: 'Mã lớp không đúng.' };
  if (!c.open) return { ok: false, error: 'Lớp đã khoá đăng ký. Liên hệ giảng viên.' };
  const name = String(b.name || '').trim().replace(/\s+/g, ' ');
  const group = Number(b.group);
  if (classHasRoster_(c.classId)) return { ok: false, error: 'Lớp này đăng ký theo danh sách của giảng viên. Bỏ trống mã lớp, chỉ nhập MSSV.' };
  if (name.length < 3) return { ok: false, error: 'Nhập đầy đủ họ và tên.' };
  if (!(group >= 1 && group <= c.groups)) return { ok: false, error: 'Chọn nhóm.' };
  if (membershipsOf_(id, true).some(m => m.classId === c.classId)) return { ok: false, error: 'Bạn đã ở trong lớp này. Hãy đăng nhập.' };
  if (c.maxPerGroup && (groupCounts_(c.classId)[group] || 0) >= c.maxPerGroup) return { ok: false, error: 'Nhóm ' + group + ' đã đủ người. Chọn nhóm khác.' };
  if (hit) {
    if (hash_(hit.values[3], pw) !== hit.values[2]) return { ok: false, error: 'MSSV này đã có tài khoản. Nhập đúng mật khẩu hiện tại để tham gia thêm lớp.' };
  } else {
    const salt = Utilities.getUuid();
    ash.appendRow([id, name, hash_(salt, pw), salt, new Date(), new Date(), '']);
  }
  ensureSheet_(SH.members, MEM_HEADERS).appendRow([c.classId, id, name, group, new Date(), 'sv']);
  CacheService.getScriptCache().remove(memKey_(id));
  return loginResult_('student', { id: hit ? String(hit.values[0]) : id, name: hit ? hit.values[1] : name });
}

function studentLogin_(b) {
  const id = normId_(b.studentId);
  const pw = String(b.password || '');
  if (!id || !pw) return { ok: false, error: 'Vui lòng nhập đầy đủ thông tin.' };
  const sh = ensureSheet_(SH.accounts, ACC_HEADERS);
  const hit = findRow_(sh, 0, id);
  if (!hit) return { ok: false, error: 'MSSV chưa đăng ký. Chọn “Đăng ký” và nhập mã lớp.' };
  if (hash_(hit.values[3], pw) !== hit.values[2]) return { ok: false, error: 'MSSV hoặc mật khẩu không đúng.' };
  sh.getRange(hit.row, 6).setValue(new Date());
  return loginResult_('student', { id: String(hit.values[0]), name: hit.values[1] });
}

function changePassword_(ctx, b) {
  if (ctx.role !== 'student') return { ok: false, error: 'Chỉ dành cho sinh viên.' };
  const sh = ensureSheet_(SH.accounts, ACC_HEADERS);
  const hit = findRow_(sh, 0, ctx.userId);
  if (!hit) return { ok: false, error: 'Không tìm thấy tài khoản.' };
  if (hash_(hit.values[3], String(b.oldPassword || '')) !== hit.values[2]) return { ok: false, error: 'Mật khẩu hiện tại không đúng.' };
  const pw = String(b.newPassword || '');
  if (pw.trim().length < MIN_PW) return { ok: false, error: 'Mật khẩu mới phải có ít nhất 6 ký tự.' };
  const salt = Utilities.getUuid();
  sh.getRange(hit.row, 3, 1, 2).setValues([[hash_(salt, pw), salt]]);
  return { ok: true };
}

function teacherLogin_(b) {
  const p = PropertiesService.getScriptProperties();
  const real = String(p.getProperty('TEACHER_PASSWORD') || '');
  const emails = String(p.getProperty('TEACHER_EMAIL') || '').toLowerCase().split(',').map(s => s.trim()).filter(Boolean);
  const email = String(b.email || '').trim().toLowerCase();
  if (real.length < MIN_PW || emails.indexOf(email) === -1 || String(b.password || '') !== real)
    return { ok: false, error: 'Email hoặc mật khẩu giảng viên không đúng.' };
  return loginResult_('teacher', { id: email, name: 'Giảng viên' });
}

function loginResult_(role, person) {
  const token = issueSession_(role, String(person.id));
  return { ok: true, data: { token: token, id: person.id, name: person.name } };
}

/** SV quên mật khẩu: GV đặt lại mật khẩu = chính MSSV; SV đăng nhập sẽ được yêu cầu đổi */
function resetStudent_(studentId) {
  const sh = ensureSheet_(SH.accounts, ACC_HEADERS);
  const hit = findRow_(sh, 0, normId_(studentId));
  if (!hit) return { ok: false, error: 'SV này chưa có tài khoản.' };
  const salt = Utilities.getUuid();
  sh.getRange(hit.row, 3, 1, 2).setValues([[hash_(salt, String(hit.values[0])), salt]]);
  return { ok: true };
}

/* ---------- Phiên đăng nhập (token) ---------- */

function issueSession_(role, userId) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const exp = Date.now() + SESSION_TTL_MS;
  const sh = ensureSheet_(SH.sessions, SES_HEADERS);
  purgeSessions_(sh);
  sh.appendRow([token, role, userId, exp]);
  CacheService.getScriptCache().put('tok_' + token, JSON.stringify({ role: role, userId: userId, exp: exp }), 21600);
  return token;
}

function getSession_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  let s = cache.get('tok_' + token);
  if (s) { s = JSON.parse(s); return s.exp > Date.now() ? s : null; }
  const hit = findRow_(ensureSheet_(SH.sessions, SES_HEADERS), 0, String(token));
  if (!hit) return null;
  s = { role: hit.values[1], userId: String(hit.values[2]), exp: Number(hit.values[3]) };
  if (s.exp <= Date.now()) return null;
  cache.put('tok_' + token, JSON.stringify(s), 21600);
  return s;
}

function deleteSession_(token) {
  if (!token) return;
  CacheService.getScriptCache().remove('tok_' + token);
  const sh = ensureSheet_(SH.sessions, SES_HEADERS);
  const hit = findRow_(sh, 0, String(token));
  if (hit) sh.deleteRow(hit.row);
}

/** Xoá phiên hết hạn bằng MỘT lần ghi (trước đây xoá từng dòng → đăng nhập chậm dần khi Sessions nhiều dòng) */
function purgeSessions_(sh) {
  const v = sh.getDataRange().getValues();
  if (v.length <= 1) return;
  const now = Date.now();
  const keep = v.slice(1).filter(r => r[0] && Number(r[3]) > now);
  if (keep.length === v.length - 1) return;
  sh.getRange(2, 1, v.length - 1, v[0].length).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, keep[0].length).setValues(keep);
}

/* ================= Buổi học (State) ================= */

const legacyClassId_ = () => PropertiesService.getScriptProperties().getProperty('LEGACY_CLASS_ID') || '';
const currentKey_ = classId => '__current__|' + classId;

function saveState_(st) {
  if (!st || !st.sessionId || !st.classId || !Array.isArray(st.groups)) return { ok: false, error: 'bad_state' };
  st.updatedAt = new Date().toISOString();
  const sh = ensureSheet_(SH.state, STATE_HEADERS);
  const text = JSON.stringify(st);
  upsertKey_(sh, st.sessionId, text);
  upsertKey_(sh, currentKey_(st.classId), st.sessionId);
  CacheService.getScriptCache().putAll({ ['st_' + st.sessionId]: text, ['cur_' + st.classId]: st.sessionId }, 21600);
  return { ok: true, sessionId: st.sessionId, currentRound: st.currentRound, openRound: st.openRound || 0, updatedAt: st.updatedAt };
}

function getState_(sessionId) {
  if (!sessionId) return null;
  const c = CacheService.getScriptCache();
  let text = c.get('st_' + sessionId);
  if (!text) {
    const hit = findRow_(ensureSheet_(SH.state, STATE_HEADERS), 0, sessionId);
    if (!hit) return null;
    text = hit.values[1];
    c.put('st_' + sessionId, text, 21600);
  }
  const st = JSON.parse(text);
  if (!st.classId) st.classId = legacyClassId_();
  return st;
}

function currentSessionId_(classId) {
  const c = CacheService.getScriptCache();
  const hit = c.get('cur_' + classId);
  if (hit) return hit;
  const row = findRow_(ensureSheet_(SH.state, STATE_HEADERS), 0, currentKey_(classId))
    || (classId === legacyClassId_() ? findRow_(ensureSheet_(SH.state, STATE_HEADERS), 0, '__current__') : null);
  if (!row) return '';
  c.put('cur_' + classId, row.values[1], 21600);
  return String(row.values[1]);
}

/** SV: buổi hiện tại của lớp mình (mặc định lớp có buổi cập nhật gần nhất) + danh sách lớp để đổi */
/** Lớp đang trong giờ học: đúng thứ, từ 30 phút trước giờ vào đến giờ tan (chưa đặt giờ tan → vào + 3 giờ) */
function scheduledNow_(c) {
  if (!c || !c.start || !(c.days || []).length) return false;
  const dow = Number(Utilities.formatDate(new Date(), tz_(), 'u')) % 7;          // u: 1 = T2 … 7 = CN → 0 = CN
  if (c.days.indexOf(dow) === -1) return false;
  const [h, m] = c.start.split(':').map(Number), st = h * 60 + m;
  const en = c.end ? (([a, z]) => a * 60 + z)(c.end.split(':').map(Number)) : st + 180;
  const [nh, nm] = nowTime_().split(':').map(Number), now = nh * 60 + nm;
  return now >= st - 30 && now <= en;
}

function stateFor_(ctx, b) {
  if (ctx.role !== 'student') {
    const st = getState_(b.sessionId);
    return st ? { ok: true, state: st } : { ok: false, error: 'no_session' };
  }
  const mine = membershipsOf_(ctx.userId).filter(m => m.status === 'active');
  if (!mine.length) return { ok: false, error: 'Bạn chưa thuộc lớp nào. Đăng ký bằng mã lớp.' };
  const withState = mine.map(m => ({ m: m, st: getState_(currentSessionId_(m.classId)) }));
  let pick = withState.find(x => x.m.classId === b.classId);
  // Một lớp SV học nhiều môn với cùng GV → ưu tiên môn đang trong giờ học
  if (!pick) { const all = listClasses_(); pick = withState.find(x => x.st && scheduledNow_(all.find(c => c.classId === x.m.classId))); }
  if (!pick && !withState.some(x => x.st)) { const all = listClasses_(); pick = withState.find(x => scheduledNow_(all.find(c => c.classId === x.m.classId))); }
  if (!pick) pick = withState.filter(x => x.st).sort((a, z) => String(z.st.updatedAt).localeCompare(String(a.st.updatedAt)))[0] || withState[0];
  const classes = mine.map(m => ({ classId: m.classId, name: m.name, group: m.group }));
  if (!pick.st) return { ok: false, error: 'no_session', classes: classes, classId: pick.m.classId };
  return { ok: true, state: hideAhead_(pick.st), classes: classes, classId: pick.m.classId };
}

function classSessions_(classId) {
  const legacy = legacyClassId_();
  const out = [];
  ensureSheet_(SH.state, STATE_HEADERS).getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0] || String(r[0]).indexOf('__current__') === 0) return;
    let st; try { st = JSON.parse(r[1]); } catch (e) { return; }
    if ((st.classId || legacy) !== classId) return;
    out.push({ sessionId: st.sessionId, sessionName: st.sessionName || st.sessionId, date: dateOf_(st.sessionId), updatedAt: st.updatedAt || '' });
  });
  return out.sort((a, b) => String(b.date).localeCompare(String(a.date)) || String(b.updatedAt).localeCompare(String(a.updatedAt)));
}

/** SV chỉ nhận phân công tới lượt đang chạy: không ai biết trước mình có bị gọi ở lượt sau → ai cũng phải chuẩn bị */
function hideAhead_(st) {
  const k = Number(st.currentRound) || 0, rot = {};
  Object.keys(st.rotation || {}).forEach(r => { if (Number(r) <= k) rot[r] = st.rotation[r]; });
  st.rotation = rot;
  return st;
}

/** Cả học kỳ của một lớp (GV): các buổi (chỉ các lượt đã chạy), mọi phiếu điểm, danh sách SV.
 *  Trình duyệt tự tính: số lần trình bày (bốc thăm ưu tiên), tổng kết người trình bày & người chấm. */
function classHistory_(classId, skip) {
  if (!classId) return { ok: false, error: 'Chưa chọn lớp.' };
  const legacy = legacyClassId_();
  const sessions = [], sids = {}, known = {};
  (Array.isArray(skip) ? skip : []).forEach(id => { known[id] = 1; });   // buổi cũ trình duyệt đã lưu sẵn → không gửi lại
  ensureSheet_(SH.state, STATE_HEADERS).getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0] || String(r[0]).indexOf('__current__') === 0) return;
    let st; try { st = JSON.parse(r[1]); } catch (e) { return; }
    if ((st.classId || legacy) !== classId || known[st.sessionId]) return;
    sids[st.sessionId] = sessions.length;
    sessions.push({ sessionId: st.sessionId, sessionName: st.sessionName || st.sessionId, date: dateOf_(st.sessionId),
                    currentRound: Number(st.currentRound) || 0, rotation: st.rotation || {},
                    groups: (st.groups || []).map(g => ({ topic: g.topic, members: (g.members || []).map(m => ({ id: m.id, name: m.name })) })) });
  });
  const scores = [];
  ensureSheet_(SH.scores, SCORE_HEADERS).getDataRange().getValues().slice(1).forEach(v => {
    const i = sids[v[COL.sessionId]];
    if (i === undefined) return;
    const round = Number(v[COL.round]);
    if (round > sessions[i].currentRound) sessions[i].currentRound = round;   // buổi bản cũ chưa lưu currentRound
    scores.push({ sessionId: v[COL.sessionId], round: round, raterId: String(v[COL.raterId]), presenterId: String(v[COL.presenterId]),
                  total: Number(v[COL.total]), role: v[COL.role], detail: String(v[COL.detail] || '') });
  });
  sessions.forEach(s => {
    const rot = {};
    Object.keys(s.rotation).forEach(k => { if (Number(k) <= s.currentRound) rot[k] = s.rotation[k]; });
    s.rotation = rot;
  });
  return { ok: true, sessions: sessions, scores: scores, members: listMembers_(classId) };
}

const dateOf_ = sid => (String(sid).match(/(\d{4}-\d{2}-\d{2})/) || [])[1] || '';

/* ================= Chấm điểm ================= */

function submitScore_(b, role, ctx) {
  const st = getState_(b.sessionId);
  if (!st) return { ok: false, error: 'no_session' };
  const round = Number(b.round);
  if (!(round >= 1 && round <= st.currentRound)) return { ok: false, error: 'round_not_open' };
  if (role === 'peer' && st.openRound !== undefined && Number(st.openRound) < round) return { ok: false, error: 'scoring_not_open' };

  const presenter = findMember_(st, b.presenterId);
  if (!presenter) return { ok: false, error: 'presenter_not_found' };
  const slots = (st.rotation && st.rotation[String(round)]) || [];
  const pslot = slots.find(s => s && normId_(s.presenterId) === normId_(presenter.id));

  let rater;
  if (role === 'peer') {
    rater = findMember_(st, ctx.userId);
    if (!rater) return { ok: false, error: 'rater_not_found' };
    if (slots.some(s => s && String(s.presenterId) === String(rater.id))) return { ok: false, error: 'rater_away' };
    const slot = slots[rater.groupIndex];
    if (!slot || String(slot.presenterId) !== String(presenter.id)) return { ok: false, error: 'wrong_presenter' };
  } else {
    if (!slots.some(s => s && String(s.presenterId) === String(presenter.id))) return { ok: false, error: 'wrong_presenter' };
    rater = { id: 'GV', name: 'Giảng viên', groupIndex: -1 };
  }

  const crit = st.criteria || [];
  if (!crit.length || crit.length > MAX_CRITERIA) return { ok: false, error: 'bad_scores' };
  const scores = Array.isArray(b.scores) ? b.scores.map(Number) : [];
  if (scores.length !== crit.length) return { ok: false, error: 'bad_scores' };
  for (let i = 0; i < crit.length; i++) {
    const allowed = LEVELS.map(l => round2_(crit[i].max * l));
    if (allowed.indexOf(round2_(scores[i])) === -1) return { ok: false, error: 'bad_scores' };
  }
  const maxSum = crit.reduce((a, c) => a + Number(c.max), 0);
  const total = Math.round(scores.reduce((a, x) => a + x, 0) / maxSum * 100) / 10;
  const detail = {}; crit.forEach((c, i) => { detail[c.name] = scores[i]; });

  const row = [
    new Date(), st.sessionId, round, rater.id, rater.name,
    rater.groupIndex >= 0 ? 'N' + (rater.groupIndex + 1) : '',
    presenter.id, presenter.name, 'N' + (presenter.groupIndex + 1),
    (pslot && pslot.topic) || st.groups[presenter.groupIndex].topic || '',
    JSON.stringify(detail), total, String(b.comment || '').slice(0, 300), role
  ];

  // Chỉ đọc khối dòng của buổi này (không đọc cả sheet điểm của học kỳ) → giữ khoá ngắn khi cả lớp gửi cùng lúc
  const sh = ensureSheet_(SH.scores, SCORE_HEADERS);
  const blk = sessionBlock_(sh, st.sessionId);
  const values = blk.values;
  let updated = false;
  for (let i = 0; i < values.length; i++) {
    const v = values[i];
    if (v[COL.sessionId] === st.sessionId && Number(v[COL.round]) === round &&
        String(v[COL.raterId]) === String(rater.id) && String(v[COL.presenterId]) === String(presenter.id)) {
      sh.getRange(blk.start + i, 1, 1, row.length).setValues([row]);
      values[i] = row; updated = true;
      break;
    }
  }
  if (!updated) { sh.appendRow(row); values.push(row); }
  // Dựng lại bảng điểm trực tiếp của lượt từ dữ liệu vừa đọc (không đọc Sheet thêm lần nào)
  putLive_(st.sessionId, round, buildLive_(st, round, values));
  return { ok: true, updated: updated, total: total };
}

/* ================= Kết quả trực tiếp (kiểu Mentimeter) ================= */

const liveKey_ = (sid, round) => 'lv_' + sid + '|' + round;
function putLive_(sid, round, agg) {
  try { CacheService.getScriptCache().put(liveKey_(sid, round), JSON.stringify(agg), 21600); } catch (e) {}
}

/** Các dòng điểm của một buổi: { start: số dòng (1-based) của values[0], values } (không có dòng tiêu đề).
 *  TextFinder tìm trên cột sessionId ở phía Sheet; chỉ đọc khối từ dòng đầu đến dòng cuối của buổi. */
function sessionBlock_(sh, sid) {
  const last = sh.getLastRow();
  if (last < 2 || !sid) return { start: last + 1, values: [] };
  const hits = sh.getRange(2, COL.sessionId + 1, last - 1, 1)
    .createTextFinder(String(sid)).matchEntireCell(true).matchCase(true).findAll();
  if (!hits.length) return { start: last + 1, values: [] };
  let start = Infinity, end = 0;
  hits.forEach(r => { const n = r.getRow(); if (n < start) start = n; if (n > end) end = n; });
  return { start: start, values: sh.getRange(start, 1, end - start + 1, SCORE_HEADERS.length).getValues() };
}

/** { presenterId(normalized): { n, sum, c:[tổng theo tiêu chí], cm:[góp ý], r:[người đã chấm] } } – chỉ phiếu SV.
 *  values: các dòng điểm, không có dòng tiêu đề. */
function buildLive_(st, round, values) {
  const crit = st.criteria || [];
  const out = {};
  for (let i = 0; i < values.length; i++) {
    const v = values[i];
    if (v[COL.sessionId] !== st.sessionId || Number(v[COL.round]) !== round || v[COL.role] !== 'peer') continue;
    const pid = normId_(v[COL.presenterId]);
    const a = out[pid] || (out[pid] = { n: 0, sum: 0, c: crit.map(() => 0), cm: [], r: [] });
    let d = {}; try { d = JSON.parse(v[COL.detail] || '{}'); } catch (e) {}
    a.n++; a.sum += Number(v[COL.total]) || 0;
    crit.forEach((c, j) => { a.c[j] += Number(d[c.name]) || 0; });
    const cm = String(v[COL.comment] || '').trim();
    if (cm) a.cm.push(cm);
    a.r.push(normId_(v[COL.raterId]));
  }
  return out;
}

function getLive_(st, round) {
  const cache = CacheService.getScriptCache(), key = liveKey_(st.sessionId, round);
  const read = () => { const hit = cache.get(key); if (hit) { try { return JSON.parse(hit); } catch (e) {} } return null; };
  let agg = read();
  if (agg) return agg;
  // Cache trống: dựng lại từ Sheet. Phải giữ khoá, nếu không một phiếu gửi đúng lúc này có thể bị bản cũ ghi đè trong cache.
  const lock = LockService.getScriptLock();
  const locked = lock.tryLock(5000);
  try {
    if (locked && (agg = read())) return agg;
    agg = buildLive_(st, round, sessionBlock_(ensureSheet_(SH.scores, SCORE_HEADERS), st.sessionId).values);
    if (locked) putLive_(st.sessionId, round, agg);
    return agg;
  } finally { if (locked) lock.releaseLock(); }
}

/** GV: mọi người trình bày của lượt. SV trình bày: điểm của mình (kèm góp ý ẩn danh).
 *  SV đã gửi phiếu: điểm của khách tại bàn mình (không kèm góp ý). Còn lại: không thấy gì. */
function live_(ctx, b) {
  const st = getState_(b.sessionId);
  if (!st) return { ok: false, error: 'no_session' };
  const round = Number(b.round) || Number(st.currentRound) || 0;
  const meta = { sessionId: st.sessionId, currentRound: Number(st.currentRound) || 0, openRound: Number(st.openRound) || 0, round: round };
  const done = rows => Object.assign({ ok: true }, meta, rows);
  if (!round) return done({ role: ctx.role, rows: [] });

  const agg = getLive_(st, round);
  const slots = (st.rotation && st.rotation[String(round)]) || [];
  const away = {}; slots.forEach(s => { if (s) away[normId_(s.presenterId)] = 1; });
  const rows = [];
  slots.forEach((s, dest) => {
    if (!s) return;
    const p = findMember_(st, s.presenterId); if (!p) return;
    const a = agg[normId_(p.id)] || { n: 0, sum: 0, c: [], cm: [], r: [] };
    rows.push({
      dest: dest, presenterId: p.id, name: p.name, fromGroup: p.groupIndex,
      topic: s.topic || st.groups[p.groupIndex].topic || '',
      n: a.n, expected: st.groups[dest].members.filter(m => !away[normId_(m.id)]).length,
      avg: a.n ? round2_(a.sum / a.n) : null,
      crit: (st.criteria || []).map((c, j) => ({ name: c.name, max: Number(c.max), avg: a.n ? round2_((a.c[j] || 0) / a.n) : null })),
      comments: a.cm, raters: a.r
    });
  });
  const strip = (r, keepComments) => { const x = Object.assign({}, r); delete x.raters; if (!keepComments) delete x.comments; return x; };

  if (ctx.role === 'teacher') return done({ role: 'teacher', rows: rows.map(r => strip(r, true)) });
  const me = normId_(ctx.userId);
  const mine = rows.find(r => normId_(r.presenterId) === me);
  if (mine) return done({ role: 'presenter', rows: [strip(mine, true)] });
  const rater = findMember_(st, ctx.userId);
  const table = rater ? rows.find(r => r.dest === rater.groupIndex) : null;
  if (table && table.raters.indexOf(me) !== -1) return done({ role: 'rater', rows: [strip(table, false)] });
  return done({ role: 'none', rows: [] });
}

/** SV xem: mình đã chấm ai, và mình được chấm bao nhiêu (ẩn danh người chấm) */
function myHistory_(ctx) {
  if (ctx.role !== 'student') return { ok: false, error: 'Chỉ dành cho sinh viên.' };
  const me = String(ctx.userId).toLowerCase();
  const showGv = String(PropertiesService.getScriptProperties().getProperty('SHOW_TEACHER_SCORE')) === 'true';
  const names = sessionNames_();
  const given = [], received = [];
  readScores_().forEach(r => {
    const base = { sessionId: r.sessionId, sessionName: names[r.sessionId] || r.sessionId, round: r.round, detail: r.detail, total: r.total, comment: r.comment, timestamp: r.timestamp };
    if (String(r.raterId).toLowerCase() === me && r.role === 'peer') {
      given.push(Object.assign({ presenterName: r.presenterName, presenterGroup: r.presenterGroup, topic: r.topic }, base));
    } else if (String(r.presenterId).toLowerCase() === me && (r.role === 'peer' || showGv)) {
      received.push(Object.assign({ role: r.role, topic: r.topic }, base));
    }
  });
  return { ok: true, given: given, received: received, showTeacherScore: showGv };
}

function sessionNames_() {
  const out = {};
  ensureSheet_(SH.state, STATE_HEADERS).getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0] || String(r[0]).indexOf('__current__') === 0) return;
    try { const st = JSON.parse(r[1]); out[st.sessionId] = st.sessionName || st.sessionId; } catch (e) {}
  });
  return out;
}

function readScores_(sessionId) {
  const values = ensureSheet_(SH.scores, SCORE_HEADERS).getDataRange().getValues();
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const v = values[i];
    if (sessionId && v[COL.sessionId] !== sessionId) continue;
    const o = {};
    SCORE_HEADERS.forEach((h, j) => { o[h] = v[j] instanceof Date ? v[j].toISOString() : v[j]; });
    out.push(o);
  }
  return out;
}

/* ================= Tổng hợp cuối kỳ (mỗi lớp một tab "TH – <tên lớp>") ================= */

function buildSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const legacy = legacyClassId_();
  const states = [];
  ensureSheet_(SH.state, STATE_HEADERS).getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0] || String(r[0]).indexOf('__current__') === 0) return;
    try { const st = JSON.parse(r[1]); st.classId = st.classId || legacy; states.push(st); } catch (e) {}
  });
  const scoreRows = ensureSheet_(SH.scores, SCORE_HEADERS).getDataRange().getValues().slice(1);
  const members = ensureSheet_(SH.members, MEM_HEADERS).getDataRange().getValues().slice(1);
  const avg = a => a.length ? a.reduce((x, y) => x + y, 0) / a.length : null;

  listClasses_().forEach(cls => {
    const sessions = states.filter(s => s.classId === cls.classId)
      .map(s => ({ id: s.sessionId, name: s.sessionName || s.sessionId, date: dateOf_(s.sessionId) }))
      .sort((a, b) => a.date.localeCompare(b.date) || a.name.localeCompare(b.name, 'vi'));
    const sids = {}; sessions.forEach(s => { sids[s.id] = 1; });
    const students = new Map();
    members.filter(r => String(r[0]) === cls.classId).forEach(r => students.set(normId_(r[1]), { id: String(r[1]), name: r[2], group: r[3] ? 'N' + r[3] : '' }));
    const acc = {}, given = {};
    scoreRows.forEach(v => {
      if (!sids[v[COL.sessionId]]) return;
      const k = v[COL.sessionId] + '|' + normId_(v[COL.presenterId]);
      acc[k] = acc[k] || { peer: [], gv: [] };
      (v[COL.role] === 'teacher' ? acc[k].gv : acc[k].peer).push(Number(v[COL.total]));
      if (v[COL.role] === 'peer') given[normId_(v[COL.raterId])] = (given[normId_(v[COL.raterId])] || 0) + 1;
      if (!students.has(normId_(v[COL.presenterId]))) students.set(normId_(v[COL.presenterId]), { id: String(v[COL.presenterId]), name: v[COL.presenterName], group: v[COL.presenterGroup] });
    });
    const header = ['Nhóm', 'MSSV', 'Họ tên'].concat(
      sessions.map(s => s.name + (s.date ? ' (' + s.date + ')' : '')),
      ['Số buổi có điểm', 'TB MP (bỏ buổi vắng)', 'TB MP (vắng = 0)', 'Số phiếu đã chấm bạn']);
    const out = [header];
    Array.from(students.values())
      .sort((a, b) => String(a.group).localeCompare(String(b.group)) || String(a.name).localeCompare(String(b.name), 'vi'))
      .forEach(s => {
        const cells = sessions.map(se => {
          const x = acc[se.id + '|' + normId_(s.id)];
          if (!x) return '';
          const p = avg(x.peer), g = avg(x.gv);
          const mp = p === null ? g : g === null ? p : 0.6 * p + 0.4 * g;
          return mp === null ? '' : round2_(mp);
        });
        const got = cells.filter(c => c !== '');
        out.push([s.group, s.id, s.name].concat(cells, [
          got.length, got.length ? round2_(avg(got)) : '',
          sessions.length ? round2_(avg(cells.map(c => (c === '' ? 0 : c)))) : '',
          given[normId_(s.id)] || 0]));
      });
    const title = ('TH – ' + cls.name).replace(/[\[\]\*\?\/\\:]/g, ' ').slice(0, 90);
    let sh = ss.getSheetByName(title);
    if (!sh) sh = ss.insertSheet(title);
    sh.clearContents();
    sh.getRange(1, 1, out.length, header.length).setValues(out);
    sh.setFrozenRows(1); sh.setFrozenColumns(3);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold').setWrap(true);
  });
}

/* ================= Điểm danh QR ================= */

const ATT_STEP_MS = 20000;            // mã SV đổi mỗi 20 giây
const ATT_LEVELS = { late10: 'Muộn ≤10′', late20: 'Muộn ≤20′', 'late>20': 'Muộn >20′' };
const ATT_STATUS = { present: 1, late: 1, absent: 1, excused: 1, '': 1 };
const tz_ = () => Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';
const today_ = () => Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
const nowTime_ = () => Utilities.formatDate(new Date(), tz_(), 'HH:mm:ss');
const hex_ = bytes => bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
const hexBytes_ = h => { const out = []; for (let i = 0; i < h.length; i += 2) { const v = parseInt(h.substr(i, 2), 16); out.push(v > 127 ? v - 256 : v); } return out; };
const validDate_ = d => /^\d{4}-\d{2}-\d{2}$/.test(String(d || '')) ? String(d) : today_();

function hhmm_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'HH:mm');
  const m = String(v || '').trim().match(/^(\d{1,2}):(\d{2})$/);
  return m && +m[1] < 24 && +m[2] < 60 ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}

/** Cột mới (start, days) cho sheet đã tạo từ bản cũ */
function ensureHeaders_(name, headers) {
  const sh = ensureSheet_(name, headers);
  const have = sh.getRange(1, 1, 1, headers.length).getValues()[0];
  if (headers.some((h, i) => have[i] !== h)) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
}

function attSecret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('ATT_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('ATT_SECRET', s); }
  return s;
}
const attKeyBytes_ = id => Utilities.computeHmacSha256Signature('att|' + normId_(id), attSecret_());
function attSig_(keyBytes, w) {
  return hex_(Utilities.computeHmacSha256Signature(Utilities.newBlob(String(w)).getBytes(), keyBytes)).slice(0, 16);
}

/** SV: khoá riêng để tự sinh mã đổi mỗi 20 giây (không cần mạng sau khi tải) + giờ máy chủ để bù lệch đồng hồ */
function attKey_(ctx) {
  if (ctx.role !== 'student') return { ok: false, error: 'Chỉ dành cho sinh viên.' };
  return { ok: true, key: hex_(attKeyBytes_(ctx.userId)), step: ATT_STEP_MS, now: Date.now() };
}

/* ---- Dữ liệu một buổi: cache { mssv: { s, l, t, m, u, row } }, khoá theo lớp + ngày ---- */
const attKey2_ = (classId, date) => 'att_' + classId + '|' + date;
function attLoad_(classId, date) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(attKey2_(classId, date));
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const out = { recs: {}, done: false };
  const v = ensureSheet_(SH.att, ATT_HEADERS).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) !== String(classId) || attDateStr_(v[i][1]) !== date) continue;
    out.recs[normId_(v[i][2])] = { s: String(v[i][4] || ''), l: String(v[i][5] || ''), t: timeStr_(v[i][6]), m: String(v[i][7] || ''),
                                    u: v[i][8] instanceof Date ? v[i][8].getTime() : Number(v[i][8]) || 0, row: i + 1 };
  }
  const st = findRow_(ensureSheet_(SH.state, STATE_HEADERS), 0, 'att_done|' + classId + '|' + date);
  out.done = !!(st && st.values[1] === 'true');
  attPut_(classId, date, out);
  return out;
}
function attPut_(classId, date, d) { try { CacheService.getScriptCache().put(attKey2_(classId, date), JSON.stringify(d), 21600); } catch (e) {} }
function attDateStr_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'yyyy-MM-dd') : String(v || ''); }
function timeStr_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'HH:mm:ss') : String(v || ''); }

function rosterOf_(classId) {
  return ensureSheet_(SH.members, MEM_HEADERS).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]) === String(classId))
    .map(r => ({ id: String(r[1]), name: r[2], group: Number(r[3]) || 0 }));
}

/** Ghi một SV (ghi đè dòng cũ nếu có). status '' = xoá điểm danh (giữ dòng, để trống) */
function attWrite_(cls, date, stu, status, level, method) {
  const d = attLoad_(cls.classId, date);
  const key = normId_(stu.id);
  const t = status ? nowTime_() : '';
  const now = new Date();
  const row = [cls.classId, date, stu.id, stu.name, status, level || '', t, method, now];
  const sh = ensureSheet_(SH.att, ATT_HEADERS);
  const old = d.recs[key];
  let rowNo;
  if (old && old.row) { rowNo = old.row; sh.getRange(rowNo, 1, 1, row.length).setValues([row]); }
  else { sh.appendRow(row); rowNo = sh.getLastRow(); }
  // Dòng nhập dạng văn bản để Sheet không tự đổi ngày/giờ
  sh.getRange(rowNo, 2).setNumberFormat('@').setValue(date);
  sh.getRange(rowNo, 7).setNumberFormat('@').setValue(t);
  d.recs[key] = { s: status, l: level || '', t: t, m: method, u: now.getTime(), row: rowNo };
  attPut_(cls.classId, date, d);
  return d.recs[key];
}

function lateLevel_(cls) {
  if (!cls.start) return '';
  const [h, m] = cls.start.split(':').map(Number);
  const [nh, nm, ns] = nowTime_().split(':').map(Number);
  const diff = nh * 60 + nm + ns / 60 - (h * 60 + m);
  if (diff <= 0) return '';
  return diff <= 10 ? 'late10' : diff <= 20 ? 'late20' : 'late>20';
}

/** GV quét mã của SV. mode: "late" (đầu giờ – tính đi muộn theo giờ vào lớp) | "roll" (điểm danh – chỉ ghi có mặt) */
/* ---- Hai máy của cùng một GV: điện thoại (quét) báo lớp + kiểu đang quét; máy tính (màn chiếu) đi theo ---- */
const liveKeyGv_ = ctx => 'attlive_' + normId_(ctx.userId);
function attSetLive_(ctx, classId, mode) {
  if (!classId) return { ok: false, error: 'Chưa chọn lớp.' };
  const live = { classId: String(classId), mode: mode === 'late' ? 'late' : 'roll', at: Date.now() };
  CacheService.getScriptCache().put(liveKeyGv_(ctx), JSON.stringify(live), 21600);
  return { ok: true, live: live };
}
function attGetLive_(ctx) {
  const hit = CacheService.getScriptCache().get(liveKeyGv_(ctx));
  try { return hit ? JSON.parse(hit) : null; } catch (e) { return null; }
}

function attScan_(b, ctx) {
  const cls = findClass_(c => c.classId === String(b.classId || ''));
  if (!cls) return { ok: false, error: 'Chưa chọn lớp.' };
  const parts = String(b.code || '').trim().split('|');
  if (parts[0] !== 'AT1' || parts.length !== 4) return { ok: false, error: 'bad_code' };
  const id = parts[1], w = Number(parts[2]), sig = String(parts[3]).toLowerCase();
  const nowW = Math.floor(Date.now() / ATT_STEP_MS);
  if (!(w >= nowW - 2 && w <= nowW + 1)) return { ok: false, error: 'code_expired', studentId: id };
  if (attSig_(attKeyBytes_(id), w) !== sig) return { ok: false, error: 'bad_code' };
  const stu = rosterOf_(cls.classId).find(s => normId_(s.id) === normId_(id));
  if (!stu) return { ok: false, error: 'not_in_class', studentId: id };
  const date = today_();
  const d = attLoad_(cls.classId, date);
  const old = d.recs[normId_(id)];
  if (old && (old.s === 'present' || old.s === 'late'))
    return { ok: true, already: true, studentId: stu.id, name: stu.name, status: old.s, level: old.l, time: old.t };
  const live = attGetLive_(ctx);
  if (!live || live.classId !== cls.classId || live.mode !== (b.mode === 'late' ? 'late' : 'roll')) attSetLive_(ctx, cls.classId, b.mode);
  const level = b.mode === 'late' ? lateLevel_(cls) : '';
  const rec = attWrite_(cls, date, stu, level ? 'late' : 'present', level, 'qr');
  return { ok: true, already: false, studentId: stu.id, name: stu.name, status: rec.s, level: rec.l, time: rec.t };
}

/** GV sửa tay (nhập MSSV hoặc bấm vào ô trong lưới) */
function attMark_(b) {
  const cls = findClass_(c => c.classId === String(b.classId || ''));
  if (!cls) return { ok: false, error: 'Chưa chọn lớp.' };
  const status = String(b.status || '');
  if (!ATT_STATUS[status]) return { ok: false, error: 'Trạng thái không hợp lệ.' };
  const level = status === 'late' ? (ATT_LEVELS[b.level] ? b.level : (lateLevel_(cls) || 'late10')) : '';
  const stu = rosterOf_(cls.classId).find(s => normId_(s.id) === normId_(b.studentId));
  if (!stu) return { ok: false, error: 'not_in_class', studentId: b.studentId };
  const rec = attWrite_(cls, validDate_(b.date), stu, status, level, 'tay');
  return { ok: true, studentId: stu.id, name: stu.name, status: rec.s, level: rec.l, time: rec.t };
}

/** GV: danh sách lớp + trạng thái từng SV trong ngày (màn chiếu hỏi mỗi 2–3 giây → đọc từ cache) */
function attDay_(classId, dateIn, ctx) {
  const cls = findClass_(c => c.classId === String(classId || ''));
  if (!cls) return { ok: false, error: 'Chưa chọn lớp.' };
  const date = validDate_(dateIn);
  const d = attLoad_(cls.classId, date);
  const recs = {};
  Object.keys(d.recs).forEach(k => { const r = d.recs[k]; if (r.s) recs[k] = { s: r.s, l: r.l, t: r.t, m: r.m, u: r.u }; });
  return { ok: true, date: date, today: today_(), now: nowTime_(), done: d.done, start: cls.start, roster: rosterOf_(cls.classId), recs: recs,
           live: ctx ? attGetLive_(ctx) : null };
}

/** GV bấm Xong: ai chưa có mặt tính là vắng (không ghi dòng, chỉ đánh dấu buổi) + cập nhật tab tổng hợp */
function attFinish_(b) {
  const cls = findClass_(c => c.classId === String(b.classId || ''));
  if (!cls) return { ok: false, error: 'Chưa chọn lớp.' };
  const date = validDate_(b.date);
  const done = b.finished !== false;
  upsertKey_(ensureSheet_(SH.state, STATE_HEADERS), 'att_done|' + cls.classId + '|' + date, done ? 'true' : 'false');
  const d = attLoad_(cls.classId, date); d.done = done; attPut_(cls.classId, date, d);
  try { buildAttendanceSummary(cls.classId); } catch (e) {}
  return { ok: true, done: done };
}

/** Toàn bộ điểm danh của một lớp theo ngày (cho bảng học kỳ / CSV) */
function attMatrix_(cls) {
  const v = ensureSheet_(SH.att, ATT_HEADERS).getDataRange().getValues();
  const dates = {}, cell = {};
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) !== cls.classId) continue;
    const date = attDateStr_(v[i][1]); dates[date] = 1;
    if (v[i][4]) cell[normId_(v[i][2]) + '|' + date] = { s: String(v[i][4]), l: String(v[i][5] || '') };
  }
  const done = {};
  ensureSheet_(SH.state, STATE_HEADERS).getDataRange().getValues().slice(1).forEach(r => {
    const k = String(r[0]); const pre = 'att_done|' + cls.classId + '|';
    if (k.indexOf(pre) === 0 && r[1] === 'true') { done[k.slice(pre.length)] = 1; dates[k.slice(pre.length)] = 1; }
  });
  return { dates: Object.keys(dates).sort(), cell: cell, done: done, roster: rosterOf_(cls.classId) };
}

function attHistory_(classId) {
  const cls = findClass_(c => c.classId === String(classId || ''));
  if (!cls) return { ok: false, error: 'Chưa chọn lớp.' };
  const m = attMatrix_(cls);
  return { ok: true, dates: m.dates, done: Object.keys(m.done), cell: m.cell, roster: m.roster };
}

/** Mỗi lớp một tab "ĐD – <tên lớp>": hàng = SV, cột = buổi. Buổi đã bấm Xong: ô trống = Vắng */
function buildAttendanceSummary(onlyClassId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sym = r => !r ? '' : r.s === 'present' ? 'C' : r.s === 'late' ? ({ late10: 'M10', late20: 'M20', 'late>20': 'M>20' }[r.l] || 'M')
    : r.s === 'absent' ? 'V' : r.s === 'excused' ? 'P' : '';
  listClasses_().forEach(cls => {
    if (onlyClassId && cls.classId !== onlyClassId) return;
    const m = attMatrix_(cls);
    if (!m.dates.length) return;
    const header = ['Nhóm', 'MSSV', 'Họ tên'].concat(m.dates, ['Có mặt', 'Đi muộn', 'Vắng', 'Có phép']);
    const out = [header];
    m.roster.slice().sort((a, b) => (a.group - b.group) || String(a.name).localeCompare(String(b.name), 'vi')).forEach(s => {
      const cnt = { C: 0, M: 0, V: 0, P: 0 };
      const cells = m.dates.map(d => {
        let x = sym(m.cell[normId_(s.id) + '|' + d]);
        if (!x && m.done[d]) x = 'V';
        if (x) cnt[x[0]]++;
        return x;
      });
      out.push([s.group ? 'N' + s.group : '', s.id, s.name].concat(cells, [cnt.C + cnt.M, cnt.M, cnt.V, cnt.P]));
    });
    const title = ('ĐD – ' + cls.name).replace(/[\[\]\*\?\/\\:]/g, ' ').slice(0, 90);
    let sh = ss.getSheetByName(title);
    if (!sh) sh = ss.insertSheet(title);
    sh.clearContents();
    sh.getRange(1, 1, out.length, header.length).setNumberFormat('@').setValues(out);
    sh.setFrozenRows(1); sh.setFrozenColumns(3);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
  });
}

/** SV: hôm nay đã được điểm danh ở lớp nào (hỏi vài giây/lần khi đang mở mã) + (full) số buổi theo lớp */
function attMine_(ctx, b) {
  if (ctx.role !== 'student') return { ok: false, error: 'Chỉ dành cho sinh viên.' };
  const me = normId_(ctx.userId), date = today_();
  const mine = membershipsOf_(ctx.userId).filter(m => m.status === 'active');
  const today = [];
  mine.forEach(m => {
    const r = attLoad_(m.classId, date).recs[me];
    if (r && r.s) today.push({ classId: m.classId, className: m.name, status: r.s, level: r.l, time: r.t });
  });
  const out = { ok: true, date: date, today: today };
  if (b && b.full) {
    out.classes = mine.map(m => {
      const cls = findClass_(c => c.classId === m.classId);
      const x = attMatrix_(cls);
      const c = { present: 0, late: 0, absent: 0, excused: 0, sessions: x.dates.length };
      x.dates.forEach(d => {
        const r = x.cell[me + '|' + d];
        if (r) c[r.s] = (c[r.s] || 0) + 1; else if (x.done[d]) c.absent++;
      });
      return Object.assign({ classId: m.classId, name: m.name, now: scheduledNow_(cls) }, c);
    });
  }
  return out;
}

/* ================= Tiện ích ================= */

function findMember_(st, id) {
  const key = normId_(id);
  if (!key) return null;
  for (let g = 0; g < st.groups.length; g++) {
    const m = st.groups[g].members.find(x => normId_(x.id) === key);
    if (m) return { id: m.id, name: m.name, groupIndex: g };
  }
  return null;
}

function findRow_(sh, col, value) {
  const v = sh.getDataRange().getValues();
  const key = String(value).toLowerCase();
  for (let i = 1; i < v.length; i++) if (String(v[i][col]).toLowerCase() === key) return { row: i + 1, values: v[i] };
  return null;
}

function upsertKey_(sh, key, value) {
  const hit = findRow_(sh, 0, key);
  if (hit) sh.getRange(hit.row, 2, 1, 2).setValues([[value, new Date()]]);
  else sh.appendRow([key, value, new Date()]);
}

function ensureSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); sh.setFrozenRows(1); }
  return sh;
}

function hash_(salt, pw) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

const normId_ = id => String(id || '').trim().toLowerCase();
function round2_(x) { return Math.round(Number(x) * 100) / 100; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
