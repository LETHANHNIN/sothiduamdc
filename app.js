// =========================================================================
// SỔ THI ĐUA TRỰC TUYẾN — THPT MỸ ĐỨC C
// Giao diện + lưu trữ. Toàn bộ công thức nằm ở core.js (khớp từng sheet Excel).
// =========================================================================
let DB = null;
let currentUser = null;
let nkPage = 0, nkEditId = null, nkMissingOnly = false, dmPage = 0, sdbViewNo = 1;
const NK_PAGE = 100, DM_PAGE = 200;
const STORE_KEY = 'SO_THI_DUA_DB_V2', OLD_KEY = 'SO_THI_DUA_DB_V1';

const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const clone = o => JSON.parse(JSON.stringify(o));
const isAdmin = () => currentUser && currentUser.role === 'ADMIN';
const canEnter = () => currentUser && currentUser.role !== 'XEM_BAO_CAO';

// NHAP_LIEU được sửa/xóa lượt vi phạm do tài khoản NHAP_LIEU nhập (của bất kỳ tài khoản NHAP_LIEU nào)
// trong vòng NK_EDIT_HOURS giờ kể từ lúc nhập. Dòng do ADMIN nhập thì NHAP_LIEU không sửa/xóa được.
// (Đây chỉ là kiểm tra ở giao diện; quy tắc thật nằm ở RLS trong supabase/migration_nhap_lieu_48h.sql)
const NK_EDIT_HOURS = 48;
function nkEditDeadline(r) {
  if (!r) return null;
  const t = r.taoLuc ? new Date(r.taoLuc).getTime() : Date.now();   // dòng vừa nhập, chưa có giờ từ máy chủ
  return t + NK_EDIT_HOURS * 3600 * 1000;
}
function canModifyNK(r) {
  if (!currentUser || !r) return false;
  if (isAdmin()) return true;
  if (currentUser.role !== 'NHAP_LIEU') return false;
  if (r.vaiTroNhap !== 'NHAP_LIEU') return false;   // dòng do ADMIN nhập (hoặc không rõ người nhập)
  return Date.now() <= nkEditDeadline(r);
}
// Điểm sổ đầu bài (bảng diem_sdb): cùng quy tắc với nhật ký — NHAP_LIEU chỉ sửa/xóa ô do NHAP_LIEU nhập trong 48 giờ,
// ô do ADMIN nhập hoặc quá hạn thì bị khóa. Ô còn trống thì nhập mới được. Quy tắc thật: supabase/migration_v40_bao_mat.sql
function canModifySDB(row, tuan) {
  if (!currentUser || !row) return false;
  if (isAdmin()) return true;
  if (currentUser.role !== 'NHAP_LIEU') return false;
  if (row.scores[tuan] === undefined) return true;            // ô trống: nhập mới
  const m = row.meta && row.meta[tuan];
  if (!m || m.vaiTro !== 'NHAP_LIEU') return false;           // do ADMIN nhập (hoặc không rõ người nhập)
  const t = m.taoLuc ? new Date(m.taoLuc).getTime() : Date.now();
  return Date.now() <= t + NK_EDIT_HOURS * 3600 * 1000;
}
function sdbCellTitle(row, tuan) {
  if (!currentUser || currentUser.role !== 'NHAP_LIEU' || row.scores[tuan] === undefined) return '';
  return canModifySDB(row, tuan) ? 'Điểm do NHAP_LIEU nhập: còn sửa/xóa được trong vòng ' + nkRemainText({ taoLuc: row.meta[tuan].taoLuc })
    : 'Ô bị khóa: do ADMIN nhập hoặc đã quá 48 giờ — chỉ ADMIN sửa được';
}
function markSDBEntered(row, tuan, wasEmpty) {                 // phản chiếu trigger trên máy chủ để giao diện khóa đúng ngay
  row.meta = row.meta || {};
  if (wasEmpty) row.meta[tuan] = { taoLuc: new Date().toISOString(), vaiTro: currentUser.role };
  else if (isAdmin() && row.meta[tuan]) row.meta[tuan].vaiTro = 'ADMIN';
}
function nkRemainText(r) {
  const left = nkEditDeadline(r) - Date.now();
  if (left <= 0) return '';
  const h = Math.floor(left / 3600000), m = Math.floor((left % 3600000) / 60000);
  return h > 0 ? `${h} giờ ${m} phút` : `${m} phút`;
}
const fmt = v => (v === null || v === undefined || v === '') ? '<span class="text-muted">-</span>' : String(Core.round2(v));
const lopList = () => Object.keys(DB.nhomLop);
const fmtVN = Core.fmtVN;

// =========================================================================
// LƯU TRỮ & CHUẨN HÓA DỮ LIỆU
// =========================================================================
function initStorage() {
  DB = clone(INITIAL_EXCEL_DATA);   // bản tạm; sau khi đăng nhập sẽ thay bằng dữ liệu đám mây
  ensureDB();
}

// Bổ sung trường còn thiếu + chuẩn hóa như các công thức trong Excel
function ensureDB() {
  const I = INITIAL_EXCEL_DATA;
  DB.config = Object.assign({}, I.config, DB.config || {});
  if (!DB.gvCfg) DB.gvCfg = clone(I.gvCfg);
  DB.gvCfg.nguong = Object.assign(clone(I.gvCfg.nguong), DB.gvCfg.nguong || {});
  if (!DB.diemTuanGhiDe) DB.diemTuanGhiDe = clone(I.diemTuanGhiDe || {});
  if (!Array.isArray(DB.gvcn)) DB.gvcn = [];   // danh sách GVCN chỉ lấy từ Supabase, không có bản mặc định trong mã nguồn
  DB.gvcn.forEach(g => { if (!g.tcTay) g.tcTay = {}; });
  ['dmLoi', 'dsHocSinh', 'nhatKy', 'diemSoDauBai'].forEach(k => { if (!Array.isArray(DB[k])) DB[k] = clone(I[k]); });
  if (!DB.nhomLop || !Object.keys(DB.nhomLop).length) DB.nhomLop = clone(I.nhomLop);
  normalizeDB();
}

function normalizeDB() {
  ensureIds();
  const N = Core.norm;
  const canonLop = {}; lopList().forEach(l => canonLop[N(l)] = l);
  const canonLoi = {}; DB.dmLoi.forEach(l => canonLoi[N(l.tenLoi)] = l);
  const cnt = {}, one = {};
  DB.dsHocSinh.forEach(h => { const k = N(h.lop) + '|' + N(h.hoTen); cnt[k] = (cnt[k] || 0) + 1; one[k] = h; });
  DB.nhatKy.forEach(r => {
    r.lop = canonLop[N(r.lop)] || String(r.lop || '').trim();
    r.hoTen = String(r.hoTen || '').trim();
    const dm = canonLoi[N(r.loi)];
    if (dm) { r.loi = dm.tenLoi; if (r.diemTru === undefined || r.diemTru === null || r.diemTru === '') r.diemTru = dm.diemTru; }
    r.diemTru = Number(r.diemTru) || 0;
    r.ngaySinh = r.ngaySinh || '';
    r.ghiChu = r.ghiChu || '';
    const k = N(r.lop) + '|' + N(r.hoTen);
    if (!r.ngaySinh && cnt[k] === 1) r.ngaySinh = one[k].ngaySinh;   // E: tự điền ngày sinh khi không trùng tên
  });
  DB.diemSoDauBai.forEach(r => { r.scores = r.scores || {}; r.meta = r.meta || {}; });
  lopList().forEach(l => { if (!DB.diemSoDauBai.find(x => x.lop === l)) DB.diemSoDauBai.push({ lop: l, scores: {}, meta: {} }); });
}

function ensureIds() {   // mỗi dòng nhật ký / học sinh / lỗi cần một ID duy nhất (UUID) để ghi lên đám mây
  [DB.nhatKy, DB.dsHocSinh, DB.dmLoi].forEach(arr => arr.forEach(r => { r.id = r.id ? String(r.id) : crypto.randomUUID(); }));
}

function saveStorage() {
  ensureIds();
  dirty = true;
  setSync('pending');
  if (sb && currentUser) scheduleFlush();
}

function setSync(state, msg) {
  const b = $('syncStatus'); if (!b) return;
  const view = {
    pending: ['bi-hourglass-split text-warning', 'Đang chờ ghi lên đám mây...'],
    busy:    ['bi-arrow-repeat text-primary', 'Đang ghi lên đám mây...'],
    ok:      ['bi-cloud-check-fill text-success', `Đã ghi đám mây (${new Date().toLocaleTimeString('vi-VN')})`],
    err:     ['bi-cloud-slash text-danger', 'Lỗi ghi đám mây: ' + (msg || '')]
  }[state];
  b.innerHTML = `<i class="bi ${view[0]} me-1"></i>${esc(view[1])}`;
}

// =========================================================================
// ĐÁM MÂY (Supabase / PostgreSQL): mỗi thay đổi được ghi thành lệnh riêng theo bảng
// =========================================================================
let sb = null;                 // Supabase client
let dirty = false, flushing = false, flushAgain = false, flushTimer = null, retryTimer = null, realtimeOn = false;
const snap = {};               // ảnh chụp bản đã có trên đám mây: { bảng: Map(khóa → JSON) }
const reloadTimers = {};
const CFG_KEYS = ['config', 'nhomLop', 'gvCfg', 'gvcn', 'diemTuanGhiDe'];

// rows(): dữ liệu trong bộ nhớ · to(): sang cột SQL · from(): từ cột SQL · setRows(): ghi lại vào bộ nhớ
const DB_TABLES = {
  cau_hinh: {
    pk: 'key', order: 'key',
    rows: () => CFG_KEYS.map(k => ({ key: k, value: DB[k] })),
    setRows: v => v.forEach(r => { DB[r.key] = r.value; }),
    to: r => ({ key: r.key, value: r.value }),
    from: d => ({ key: d.key, value: d.value })
  },
  nhat_ky: {
    pk: 'id', order: 'created_at',
    rows: () => DB.nhatKy,
    setRows: v => { DB.nhatKy = v; },
    to: r => ({ id: r.id, ngay: r.ngay, lop: r.lop, ho_ten: r.hoTen, ngay_sinh: r.ngaySinh || '',
      loi: r.loi, diem_tru: r.diemTru || 0, ghi_chu: r.ghiChu || '' }),
    from: d => ({ id: d.id, ngay: d.ngay, lop: d.lop, hoTen: d.ho_ten, ngaySinh: d.ngay_sinh || '',
      loi: d.loi, diemTru: d.diem_tru, ghiChu: d.ghi_chu || '', taoLuc: d.created_at, nguoiNhap: d.nguoi_nhap || '', vaiTroNhap: d.vai_tro_nhap || '' })
  },
  ds_hoc_sinh: {
    pk: 'id', order: 'stt',
    rows: () => DB.dsHocSinh,
    setRows: v => { DB.dsHocSinh = v; },
    to: h => ({ id: h.id, stt: h.stt || 0, lop: h.lop, ho_ten: h.hoTen, ngay_sinh: h.ngaySinh || '',
      gioi_tinh: h.gioiTinh || '', sdt: h.sdt || '' }),
    from: d => ({ id: d.id, stt: d.stt, lop: d.lop, hoTen: d.ho_ten, ngaySinh: d.ngay_sinh || '',
      gioiTinh: d.gioi_tinh || '', sdt: d.sdt || '' })
  },
  dm_loi: {
    pk: 'id', order: 'thu_tu',
    rows: () => DB.dmLoi,
    setRows: v => { DB.dmLoi = v; },
    to: (l, i) => ({ id: l.id, thu_tu: i, ten_loi: l.tenLoi, diem_tru: l.diemTru || 0, ghi_chu: l.ghiChu || '' }),
    from: d => ({ id: d.id, tenLoi: d.ten_loi, diemTru: d.diem_tru, ghiChu: d.ghi_chu || '' })
  },
  diem_sdb: {
    pk: 'id', order: 'id',
    rows: () => DB.diemSoDauBai.flatMap(row => Object.keys(row.scores || {})
      .filter(t => row.scores[t] !== null && row.scores[t] !== undefined && row.scores[t] !== '')
      .map(t => ({ lop: row.lop, tuan: Number(t), diem: Number(row.scores[t]) }))),
    setRows: v => {
      DB.diemSoDauBai = Object.keys(DB.nhomLop).map(lop => ({ lop, scores: {}, meta: {} }));
      v.forEach(r => { const row = DB.diemSoDauBai.find(x => x.lop === r.lop); if (row) { row.scores[r.tuan] = r.diem; row.meta[r.tuan] = { taoLuc: r.taoLuc, vaiTro: r.vaiTro }; } });
    },
    to: r => ({ id: r.lop + '|' + r.tuan, lop: r.lop, tuan: r.tuan, diem: r.diem }),
    from: d => ({ lop: d.lop, tuan: d.tuan, diem: Number(d.diem), taoLuc: d.created_at, vaiTro: d.vai_tro_nhap || '' })
  }
};

const chunk = (arr, n) => { const out = []; for (let i = 0; i < arr.length; i += n) out.push(arr.slice(i, i + n)); return out; };

function takeSnap(name) {
  const t = DB_TABLES[name];
  snap[name] = new Map(t.rows().map((r, i) => { const d = t.to(r, i); return [d[t.pk], JSON.stringify(d)]; }));
}

// Máy chủ từ chối vì không đủ quyền (RLS / trigger): mã 42501
const isRLSError = e => !!e && (e.code === '42501' || /row-level security|permission denied/i.test(e.message || ''));
const DENIED_MSG = 'Một số thay đổi bị máy chủ từ chối (dòng do ADMIN nhập, đã quá 48 giờ kể từ lúc nhập, hoặc không đủ quyền) — đã tải lại dữ liệu đúng từ máy chủ.';

// So với ảnh chụp: dòng mới → INSERT, dòng đổi → UPDATE, dòng bị xóa → DELETE. Trả về thông báo nếu có dòng bị từ chối.
async function flushTable(name) {
  const t = DB_TABLES[name];
  const cur = new Map();
  t.rows().forEach((r, i) => { const d = t.to(r, i); cur.set(d[t.pk], { d, j: JSON.stringify(d) }); });
  const prev = snap[name] || new Map();
  const ups = [...cur.values()].filter(v => prev.get(v.d[t.pk]) !== v.j);
  const dels = [...prev.keys()].filter(k => !cur.has(k));
  let denied = false;
  for (const part of chunk(ups, 500)) {
    const { error } = await sb.from(name).upsert(part.map(v => v.d), { onConflict: t.pk });
    if (!error) { part.forEach(v => prev.set(v.d[t.pk], v.j)); continue; }
    if (!isRLSError(error)) throw new Error(`${name}: ${error.message}`);
    for (const v of part) {          // 1 dòng bị từ chối làm hỏng cả lô → thử lại từng dòng để vẫn lưu phần được phép
      const r = await sb.from(name).upsert([v.d], { onConflict: t.pk });
      if (!r.error) prev.set(v.d[t.pk], v.j);
      else if (isRLSError(r.error)) denied = true;
      else throw new Error(`${name}: ${r.error.message}`);
    }
  }
  for (const part of chunk(dels, 200)) {
    const { data, error } = await sb.from(name).delete().in(t.pk, part).select(t.pk);
    if (error) throw new Error(`${name}: ${error.message}`);
    const gone = new Set((data || []).map(d => String(d[t.pk])));
    part.forEach(k => { if (gone.has(String(k))) prev.delete(k); });
    if (gone.size < part.length) denied = true;   // máy chủ từ chối (không đủ quyền / dòng do ADMIN nhập / quá hạn 48 giờ)
  }
  snap[name] = prev;
  if (denied) { scheduleReload(name); return DENIED_MSG; }   // tải lại đúng dữ liệu trên đám mây, bỏ phần bị từ chối
  return '';
}

function scheduleFlush() { clearTimeout(flushTimer); flushTimer = setTimeout(flushCloud, 400); }

async function flushCloud() {
  if (!sb || !currentUser) return;
  if (flushing) { flushAgain = true; return; }
  flushing = true;
  setSync('busy');
  let notice = '';
  try {
    do {
      flushAgain = false;
      dirty = false;
      for (const name of Object.keys(DB_TABLES)) { const n = await flushTable(name); if (n) notice = n; }
    } while (flushAgain);
    if (notice) { setSync('err', notice); alert(notice); } else setSync('ok');
  } catch (err) {
    dirty = true;
    setSync('err', err.message);
    console.error(err);
    clearTimeout(retryTimer); retryTimer = setTimeout(scheduleFlush, 15000);   // thử lại sau 15 giây
  } finally {
    flushing = false;
  }
}

async function reloadTable(name) {
  const t = DB_TABLES[name];
  const all = [];
  for (let from = 0; ; from += 1000) {                       // Supabase trả tối đa 1000 dòng mỗi lần
    const { data, error } = await sb.from(name).select('*').order(t.order).order(t.pk).range(from, from + 999);
    if (error) throw new Error(`${name}: ${error.message}`);
    all.push(...data);
    if (data.length < 1000) break;
  }
  t.setRows(all.map(t.from));
}

function scheduleReload(name) {
  clearTimeout(reloadTimers[name]);
  reloadTimers[name] = setTimeout(() => reloadNow(name), 400);
}
async function reloadNow(name) {
  if (flushing || dirty) return setTimeout(() => reloadNow(name), 1000);   // còn thay đổi chưa gửi thì chờ
  try {
    await reloadTable(name); ensureDB(); takeSnap(name);
    initFormDropdowns(); renderAll();
  } catch (err) { console.warn('Tải lại thất bại:', err); }
}

function subscribeRealtime() {
  if (realtimeOn) return; realtimeOn = true;
  Object.keys(DB_TABLES).forEach(name => {
    sb.channel('rt_' + name)
      .on('postgres_changes', { event: '*', schema: 'public', table: name }, () => scheduleReload(name))
      .subscribe();
  });
}

window.onload = async function () {
  initStorage();
  if (typeof supabase === 'undefined') { showLoginError('Không tải được thư viện Supabase. Kiểm tra kết nối mạng rồi tải lại trang.'); return; }
  sb = supabase.createClient(APP_CONFIG.supabaseUrl, APP_CONFIG.supabaseAnonKey,
    { auth: { persistSession: true, detectSessionInUrl: true } });
  const { data: { session } } = await sb.auth.getSession();
  if (session) await onSignedIn(session);
};

function loginWithGoogle() {
  sb.auth.signInWithOAuth({ provider: 'google', options: { redirectTo: window.location.origin + window.location.pathname } });
}

async function onSignedIn(session) {
  const email = (session.user.email || '').toLowerCase();
  const { data: acc, error } = await sb.from('allowed_users').select('email, role, name').eq('email', email).maybeSingle();
  if (error || !acc) {
    await sb.auth.signOut();
    return showLoginError(`Tài khoản Gmail <b>${esc(email)}</b> chưa được Admin cấp quyền truy cập!`);
  }
  currentUser = { email, name: acc.name, role: acc.role };
  try {
    await loadOrInitCloud();
  } catch (err) {
    currentUser = null;
    await sb.auth.signOut();
    return showLoginError('Không tải được dữ liệu từ đám mây: ' + esc(err.message));
  }
  $('loginError').classList.add('d-none');
  subscribeRealtime();
  enterApp();
}

async function loadOrInitCloud() {
  const { data: cfg, error } = await sb.from('cau_hinh').select('key').eq('key', 'config').maybeSingle();
  if (error) throw new Error(error.message);
  if (cfg) {                                             // đã khởi tạo → tải toàn bộ dữ liệu
    for (const name of Object.keys(DB_TABLES)) await reloadTable(name);
    ensureDB();
    Object.keys(DB_TABLES).forEach(takeSnap);
    return;
  }
  // Chưa có dữ liệu trên đám mây: chỉ ADMIN được khởi tạo từ bản gốc trích từ Excel
  if (currentUser.role !== 'ADMIN') throw new Error('hệ thống chưa khởi tạo dữ liệu. ADMIN hãy đăng nhập trước.');
  DB = clone(INITIAL_EXCEL_DATA); ensureDB();
  Object.keys(DB_TABLES).forEach(name => { snap[name] = new Map(); });   // ảnh chụp rỗng → ghi toàn bộ lên
  dirty = true; scheduleFlush();
}

function showLoginError(msg) { const b = $('loginError'); b.innerHTML = msg; b.classList.remove('d-none'); }
async function logout() { if (sb) await sb.auth.signOut(); location.reload(); }

// Tuần từ Thứ Hai đến Chủ nhật chứa ngày d. Trả về chuỗi yyyy-mm-dd theo giờ địa phương.
function weekMonSunRange(d) {
  const pad = n => String(n).padStart(2, '0');
  const ymd = x => `${x.getFullYear()}-${pad(x.getMonth() + 1)}-${pad(x.getDate())}`;
  const dow = (d.getDay() + 6) % 7;           // Thứ Hai = 0 … Chủ nhật = 6
  const mon = new Date(d.getFullYear(), d.getMonth(), d.getDate() - dow);
  const sun = new Date(d.getFullYear(), d.getMonth(), d.getDate() - dow + 6);
  return { from: ymd(mon), to: ymd(sun) };
}

function enterApp() {
  $('loginScreen').classList.add('d-none');
  $('mainApp').classList.remove('d-none');
  $('navUserName').innerText = `${currentUser.name} (${currentUser.email})`;
  $('navRoleBadge').innerText = currentUser.role;

  document.querySelectorAll('.admin-only').forEach(el => { if (!isAdmin()) el.classList.add('d-none'); });
  document.querySelectorAll('.enter-only').forEach(el => { if (!canEnter()) el.classList.add('d-none'); });
  if (!canEnter()) { $('cardNhapViPham').classList.add('d-none'); $('colBangNhatKy').className = 'col-12'; }

  // Ngày mặc định (lấy theo file Excel gốc)
  $('inpNgay').value = new Date().toISOString().split('T')[0];
  // Các ô "Từ ngày … Đến ngày" tự đặt theo tuần chứa ngày hôm nay (Thứ Hai → Chủ nhật); người dùng tự chọn lại nếu cần
  const wk = weekMonSunRange(new Date());
  ['btdFrom', 'nkFrom', 'tlFrom', 'thsFrom', 'xhsFrom', 'xhlFrom'].forEach(id => $(id).value = wk.from);
  ['btdTo', 'nkTo', 'tlTo', 'thsTo', 'xhsTo', 'xhlTo'].forEach(id => $(id).value = wk.to);
  // Ô thi đua GVCN giữ đợt đã lưu trong hệ thống (không đổi theo tuần)
  $('gvFrom').value = DB.gvCfg.tuNgay; $('gvTo').value = DB.gvCfg.denNgay;
  $('cfgTuan1').value = DB.config.tuanDauThu2;
  $('cfgNamHoc').value = DB.config.namHoc;
  $('hdBody').innerHTML = huongDanHTML();

  initFormDropdowns();
  renderAll();
}

// =========================================================================
// DROPDOWN DÙNG CHUNG
// =========================================================================
function fillSelect(id, options, selected) {   // options: [[value,label],...]
  const el = $(id); if (!el) return;
  const prev = selected !== undefined ? selected : el.value;
  el.innerHTML = options.map(([v, l]) => `<option value="${esc(v)}">${esc(l)}</option>`).join('');
  if (options.some(o => String(o[0]) === String(prev))) el.value = prev;
}
function weekLabel(w) { return `Tuần ${w.t} (${fmtVN(w.from).slice(0, 5)} → ${fmtVN(w.to).slice(0, 5)})`; }

function initFormDropdowns() {
  const lops = lopList();
  const lopOpts = lops.map(l => [l, l]);
  const loiAll = [['Tất cả các lỗi', 'Tất cả các lỗi']].concat(DB.dmLoi.map(l => [l.tenLoi, l.tenLoi]));
  fillSelect('selLop', lopOpts);
  onSelectLop();
  fillSelect('selLoi', DB.dmLoi.map(l => [l.tenLoi, `${l.tenLoi} (-${l.diemTru}đ)`]));
  if (nkEditId === null) onSelectLoi();
  ['tlLoi', 'thsLoi', 'xhsLoi', 'xhlLoi'].forEach(id => fillSelect(id, loiAll));
  fillSelect('thsLop', [['Tất cả', 'Tất cả']].concat(lopOpts));
  fillSelect('xhsLop', [['Tất cả', 'Tất cả']].concat(lopOpts));
  const khoi = [...new Set(lops.map(l => 'Khối ' + l.slice(0, 2)))].sort();
  fillSelect('xhlKhoi', [['Tất cả', 'Tất cả']].concat(khoi.map(k => [k, k])));
  fillSelect('dmLopFilter', [['', 'Tất cả lớp']].concat(lopOpts));
  fillSelect('newHSLop', lopOpts);
  const weeks = Core.getWeeks(DB);
  // Mặc định: tuần chứa ngày hôm nay (Thứ Hai → Chủ nhật); ngoài năm học thì tuần 12
  const curSdbWeek = weeks.find(w => w.from === weekMonSunRange(new Date()).from);
  fillSelect('sdbTuanSelect', weeks.map(w => [w.t, weekLabel(w)]), $('sdbTuanSelect').value || (curSdbWeek ? curSdbWeek.t : 12));
  const ky = weeks.map(w => ['w' + w.t, weekLabel(w)]).concat(Core.MONTHS.map(m => ['m' + m, 'Tháng ' + m]));
  // Mặc định: tuần chứa ngày hôm nay (cùng quy tắc Thứ Hai → Chủ nhật); nếu ngoài năm học thì chọn tháng 11
  const curWeek = weeks.find(w => w.from === weekMonSunRange(new Date()).from);
  fillSelect('ttKy', ky, $('ttKy').value || (curWeek ? 'w' + curWeek.t : 'm11'));
}

// =========================================================================
// 1. NHẬT KÝ VI PHẠM (NhatKy_ViPham)
// =========================================================================
function onSelectLop() {
  const lop = $('selLop').value;
  const cnt = {}; DB.dsHocSinh.forEach(h => { if (h.lop === lop) cnt[Core.norm(h.hoTen)] = (cnt[Core.norm(h.hoTen)] || 0) + 1; });
  const opts = [];
  DB.dsHocSinh.forEach((h, i) => { if (h.lop === lop) opts.push([i, cnt[Core.norm(h.hoTen)] > 1 ? `${h.hoTen} (${h.ngaySinh})` : h.hoTen]); });
  fillSelect('selHocSinh', opts, opts.length ? opts[0][0] : '');
  onSelectHS();
}
function onSelectHS() {
  const h = DB.dsHocSinh[Number($('selHocSinh').value)];
  $('inpNgaySinh').value = h ? h.ngaySinh : '';
}
function onSelectLoi() {
  const found = DB.dmLoi.find(l => l.tenLoi === $('selLoi').value);
  $('inpDiemTru').value = found ? found.diemTru : 0;
}

function submitViPham(e) {
  e.preventDefault();
  if (!canEnter()) return alert('Bạn không có quyền thêm dữ liệu!');
  const h = DB.dsHocSinh[Number($('selHocSinh').value)];
  const diem = Number($('inpDiemTru').value);
  if (!h) return alert('Lớp này chưa có học sinh — hãy thêm học sinh ở tab 10.');
  const item = { ngay: $('inpNgay').value, lop: $('selLop').value, hoTen: h.hoTen, ngaySinh: h.ngaySinh,
    loi: $('selLoi').value, diemTru: isNaN(diem) ? 0 : diem, ghiChu: $('inpGhiChu').value.trim() };
  if (nkEditId !== null) {
    const row = DB.nhatKy.find(x => x.id === nkEditId);
    if (!canModifyNK(row)) { cancelEditNK(); return alert('Bạn không còn quyền sửa dòng này (chỉ sửa được dòng do NHAP_LIEU nhập trong vòng 48 giờ).'); }
    Object.assign(row, item);
    cancelEditNK(true);
  } else {
    DB.nhatKy.push(Object.assign({ id: crypto.randomUUID(), taoLuc: new Date().toISOString(), nguoiNhap: currentUser.email, vaiTroNhap: currentUser.role }, item));
  }
  saveStorage();
  $('inpGhiChu').value = '';
  renderAll();
}
// Cho bảng nhật ký cao vừa hết phần màn hình còn lại (thay cho chiều cao cố định 520px)
function fitNKTable() {
  const el = $('nkScroll');
  if (!el || el.offsetParent === null) return;            // tab đang ẩn
  const top = el.getBoundingClientRect().top + window.scrollY;
  const h = window.innerHeight - top - 75;                 // chừa chỗ cho thanh phân trang bên dưới
  el.style.maxHeight = Math.max(280, h) + 'px';
}
window.addEventListener('resize', fitNKTable);

// Xem bảng nhật ký toàn màn hình (ẩn cả thanh địa chỉ, nút bấm...). ESC hoặc nút "Thoát" để quay lại.
// Trình duyệt không hỗ trợ (ví dụ iPhone) thì phủ kín cửa sổ web thay thế.
let nkFull = false;
function setNKFull(on) {
  nkFull = on;
  $('nkCard').classList.toggle('nk-full', on);
  document.body.style.overflow = on ? 'hidden' : '';
  if (on) $('nkScroll').scrollTop = 0; else fitNKTable();
}
async function enterNKFull() {
  const el = $('nkCard');
  try {
    if (el.requestFullscreen) await el.requestFullscreen({ navigationUI: 'hide' });
    else if (el.webkitRequestFullscreen) el.webkitRequestFullscreen();
  } catch (e) { /* không vào được chế độ toàn màn hình thật → dùng chế độ phủ kín cửa sổ */ }
  setNKFull(true);
}
function exitNKFull() {
  const fs = document.fullscreenElement || document.webkitFullscreenElement;
  if (fs) { try { (document.exitFullscreen || document.webkitExitFullscreen).call(document); } catch (e) {} }
  setNKFull(false);
}
function toggleNKFull() { if (nkFull) return exitNKFull(); return enterNKFull(); }

// ---- Toàn màn hình cho các tab có bảng khác (tab nào cũng có nút "Xem toàn màn hình" ở thanh công cụ trên cùng) ----
const FULL_TABS = ['tabBTD', 'tabTT', 'tabSDB', 'tabTH', 'tabGV', 'tabTL', 'tabTHS', 'tabXH', 'tabDM'];
let fullPane = null;
function setPaneFull(el) {
  if (fullPane) fullPane.classList.remove('pane-full');
  fullPane = el || null;
  if (fullPane) { fullPane.classList.add('pane-full'); fullPane.scrollTop = 0; }
  document.body.style.overflow = (fullPane || nkFull) ? 'hidden' : '';
}
async function enterPaneFull(id) {
  const el = $(id);
  try {
    if (el.requestFullscreen) await el.requestFullscreen({ navigationUI: 'hide' });
    else if (el.webkitRequestFullscreen) el.webkitRequestFullscreen();
  } catch (e) { /* dùng chế độ phủ kín cửa sổ */ }
  setPaneFull(el);
}
function exitPaneFull() {
  const fs = document.fullscreenElement || document.webkitFullscreenElement;
  if (fs) { try { (document.exitFullscreen || document.webkitExitFullscreen).call(document); } catch (e) {} }
  setPaneFull(null);
}
function initPaneFullButtons() {
  FULL_TABS.forEach(id => {
    const pane = $(id); if (!pane) return;
    const bar = pane.querySelector(':scope > .no-print') || pane.insertAdjacentElement('afterbegin', Object.assign(document.createElement('div'), { className: 'd-flex flex-wrap gap-2 mb-2 no-print' }));
    bar.insertAdjacentHTML('afterbegin',
      `<button class="btn btn-sm btn-primary pane-enter-btn" onclick="enterPaneFull('${id}')"><i class="bi bi-fullscreen me-1"></i>Xem toàn màn hình</button>` +
      `<button class="btn btn-sm btn-danger pane-exit-btn" onclick="exitPaneFull()"><i class="bi bi-fullscreen-exit me-1"></i>Thoát (Esc)</button>`);
  });
}
initPaneFullButtons();

// ESC / thoát toàn màn hình thật bằng cách khác → trả giao diện về như cũ (dùng chung cho mọi chế độ)
['fullscreenchange', 'webkitfullscreenchange'].forEach(ev => document.addEventListener(ev, () => {
  if (!(document.fullscreenElement || document.webkitFullscreenElement)) { if (nkFull) setNKFull(false); if (fullPane) setPaneFull(null); }
}));
document.addEventListener('keydown', e => {
  if (e.key === 'Escape' && !(document.fullscreenElement || document.webkitFullscreenElement)) { if (nkFull) setNKFull(false); if (fullPane) setPaneFull(null); }
});
function editNK(id) {
  const r = DB.nhatKy.find(x => x.id === id); if (!r) return;
  if (!canModifyNK(r)) return alert('Bạn chỉ được sửa dòng do NHAP_LIEU nhập trong vòng 48 giờ (không sửa được dòng do ADMIN nhập).');
  nkEditId = id;
  $('inpNgay').value = r.ngay;
  $('selLop').value = r.lop; onSelectLop();
  const idx = DB.dsHocSinh.findIndex(h => h.lop === r.lop && Core.norm(h.hoTen) === Core.norm(r.hoTen) && (!r.ngaySinh || Core.norm(h.ngaySinh) === Core.norm(r.ngaySinh)));
  if (idx >= 0) { $('selHocSinh').value = idx; onSelectHS(); }
  $('selLoi').value = r.loi;
  $('inpDiemTru').value = r.diemTru; $('inpGhiChu').value = r.ghiChu;
  $('nkFormTitle').innerText = 'SỬA DÒNG NHẬT KÝ'; $('nkSubmitText').innerText = 'CẬP NHẬT';
  $('nkCancelEdit').classList.remove('d-none');
  if (nkFull) exitNKFull();   // đang xem toàn màn hình thì thoát ra để sửa
  $('cardNhapViPham').scrollIntoView({ behavior: 'smooth' });
}
function cancelEditNK(silent) {
  nkEditId = null;
  $('nkFormTitle').innerText = 'GHI NHẬN VI PHẠM'; $('nkSubmitText').innerText = 'LƯU VI PHẠM & TÍNH ĐIỂM';
  $('nkCancelEdit').classList.add('d-none');
  if (!silent) { onSelectLoi(); $('inpGhiChu').value = ''; }
}
// ===== XÓA LƯỢT VI PHẠM: BẮT BUỘC NHẬP LÝ DO, LƯU LỊCH SỬ TRƯỚC KHI XÓA =====
let pendingNKDeleteId = null;
function deleteViPham(id) {
  const r = DB.nhatKy.find(x => x.id === id);
  if (!r) return;
  if (!canModifyNK(r)) return alert('Bạn chỉ được xóa dòng do NHAP_LIEU nhập trong vòng 48 giờ (không xóa được dòng do ADMIN nhập).');
  pendingNKDeleteId = id;
  $('xoaNKInfo').innerHTML = `Học sinh: <b>${esc(r.hoTen)}</b> — lớp <b>${esc(r.lop)}</b>, ngày vi phạm ${esc(r.ngay)}`
    + `<div class="mt-1">Lỗi: <b>${esc(r.loi)}</b> (-${r.diemTru || 0}đ)</div>`;
  $('xoaNKLyDo').value = '';
  $('xoaNKErr').classList.add('d-none');
  bootstrap.Modal.getOrCreateInstance($('modalXoaNK')).show();
  setTimeout(() => $('xoaNKLyDo').focus(), 300);
}

async function confirmDeleteNK() {
  const err = msg => { $('xoaNKErr').innerText = msg; $('xoaNKErr').classList.remove('d-none'); };
  const reason = $('xoaNKLyDo').value.trim();
  if (reason.length < 5) return err('Vui lòng nhập lý do xóa (tối thiểu 5 ký tự).');
  const r = DB.nhatKy.find(x => x.id === pendingNKDeleteId);
  if (!r) return err('Không tìm thấy lượt vi phạm này (có thể đã bị xóa). Hãy đóng và thử lại.');
  if (!canModifyNK(r)) return err('Không xóa được: dòng do ADMIN nhập hoặc đã quá 48 giờ kể từ lúc nhập.');
  const btn = $('btnXacNhanXoaNK');
  btn.disabled = true;
  const { error } = await sb.from('nhat_ky_da_xoa').insert({
    nk_id: r.id, ngay: r.ngay, lop: r.lop, ho_ten: r.hoTen, ngay_sinh: r.ngaySinh || '',
    loi: r.loi, diem_tru: r.diemTru || 0, ghi_chu: r.ghiChu || '', ly_do: reason
  });
  btn.disabled = false;
  if (error) return err('Không lưu được lịch sử xóa, lượt này CHƯA bị xóa: ' + error.message);
  DB.nhatKy = DB.nhatKy.filter(x => x.id !== r.id);
  saveStorage(); renderAll();
  bootstrap.Modal.getOrCreateInstance($('modalXoaNK')).hide();
}

async function fetchDeletedNK() {
  if (!sb) return [];
  const { data, error } = await sb.from('nhat_ky_da_xoa').select('*').order('thoi_gian', { ascending: false });
  if (error) throw new Error(error.message);
  return data || [];
}

async function openDeletedNK() {
  bootstrap.Modal.getOrCreateInstance($('modalNKDaXoa')).show();
  const body = $('tblNKDaXoaBody'), status = $('nkDaXoaStatus');
  body.innerHTML = ''; status.innerText = 'Đang tải...';
  try {
    const rows = await fetchDeletedNK();
    body.innerHTML = rows.length ? rows.map(r => `<tr><td>${esc(new Date(r.thoi_gian).toLocaleString('vi-VN'))}</td>
      <td>${esc(r.nguoi_xoa || '')}</td><td>${esc(r.ngay || '')}</td><td>${esc(r.lop || '')}</td>
      <td class="ten-nguoi">${esc(r.ho_ten || '')}</td><td>${esc(r.loi || '')}</td><td class="text-center">${r.diem_tru}</td>
      <td>${esc(r.ly_do)}</td></tr>`).join('')
      : '<tr><td colspan="8" class="text-center text-muted">Chưa có lượt vi phạm nào bị xóa</td></tr>';
    status.innerText = `Tổng: ${rows.length} lượt đã xóa`;
  } catch (e) { status.innerText = 'Lỗi tải dữ liệu: ' + e.message; }
}
// ===== LỊCH SỬ SỬA LƯỢT VI PHẠM (trigger trong database tự ghi, xem supabase/migration_nhat_ky_da_sua.sql) =====
const NK_SUA_FIELDS = [['ngay', 'Ngày VP'], ['lop', 'Lớp'], ['ho_ten', 'Họ tên'], ['ngay_sinh', 'Ngày sinh'],
  ['loi', 'Lỗi'], ['diem_tru', 'Điểm trừ'], ['ghi_chu', 'Ghi chú']];
// Danh sách "Nhãn: cũ → mới" chỉ gồm các trường thực sự đổi
function nkSuaChanges(r) {
  const v = x => (x === null || x === undefined || x === '') ? '(trống)' : String(x);
  return NK_SUA_FIELDS.filter(([k]) => String(r[k + '_cu'] ?? '') !== String(r[k + '_moi'] ?? ''))
    .map(([k, label]) => ({ label, cu: v(r[k + '_cu']), moi: v(r[k + '_moi']) }));
}
async function fetchEditedNK() {
  if (!sb) return [];
  const { data, error } = await sb.from('nhat_ky_da_sua').select('*').order('thoi_gian', { ascending: false });
  if (error) throw new Error(error.message);
  return data || [];
}
async function openEditedNK() {
  bootstrap.Modal.getOrCreateInstance($('modalNKDaSua')).show();
  const body = $('tblNKDaSuaBody'), status = $('nkDaSuaStatus');
  body.innerHTML = ''; status.innerText = 'Đang tải...';
  try {
    const rows = await fetchEditedNK();
    body.innerHTML = rows.length ? rows.map(r => `<tr><td>${esc(new Date(r.thoi_gian).toLocaleString('vi-VN'))}</td>
      <td>${esc(r.nguoi_sua || '')}</td><td>${esc(r.lop_moi || r.lop_cu || '')}</td><td class="ten-nguoi">${esc(r.ho_ten_moi || r.ho_ten_cu || '')}</td>
      <td>${nkSuaChanges(r).map(c => `<div><b>${esc(c.label)}:</b> <span class="text-danger">${esc(c.cu)}</span> → <span class="text-success">${esc(c.moi)}</span></div>`).join('')}</td></tr>`).join('')
      : '<tr><td colspan="5" class="text-center text-muted">Chưa có lượt vi phạm nào bị sửa</td></tr>';
    status.innerText = `Tổng: ${rows.length} lần sửa`;
  } catch (e) { status.innerText = 'Lỗi tải dữ liệu: ' + e.message + ' (đã chạy migration_nhat_ky_da_sua.sql chưa?)'; }
}
function nkGo(d) { nkPage = Math.max(0, nkPage + d); renderNhatKy(); }
function toggleMissing() { nkMissingOnly = !nkMissingOnly; nkPage = 0; renderNhatKy(); }

// ===== MÀU THEO LỚP VÀ THEO LỖI (dùng chung cho web và file Excel) =====
// Lớp: nền đậm, tươi; chữ đen đậm.
const LOP_COLORS = ['#FFB74D', '#81C784', '#4FC3F7', '#F06292', '#BA68C8', '#4DB6AC',
  '#FFD54F', '#AED581', '#FF8A65', '#9FA8DA', '#E57373', '#A1887F'];
// Lỗi: nền nhạt, chữ đậm cùng tông màu với nền.
const LOI_COLORS = [
  { bg: '#FFCDD2', fg: '#B71C1C' }, { bg: '#FFE0B2', fg: '#E65100' }, { bg: '#FFF9C4', fg: '#F57F17' },
  { bg: '#C8E6C9', fg: '#1B5E20' }, { bg: '#B2DFDB', fg: '#004D40' }, { bg: '#BBDEFB', fg: '#0D47A1' },
  { bg: '#E1BEE7', fg: '#4A148C' }, { bg: '#F8BBD0', fg: '#880E4F' }, { bg: '#E0E0E0', fg: '#212121' },
  { bg: '#C5CAE9', fg: '#1A237E' }, { bg: '#D7CCC8', fg: '#3E2723' }, { bg: '#B2EBF2', fg: '#006064' }
];
function hashStr(s) { let h = 0; for (const ch of String(s)) h = (h * 31 + ch.charCodeAt(0)) >>> 0; return h; }
function colorMaps() {
  // Lớp: đánh màu theo thứ tự A→Z nên các lớp liền kề luôn khác màu
  const lops = [...new Set([...Object.keys(DB.nhomLop || {}), ...DB.dsHocSinh.map(h => h.lop), ...DB.nhatKy.map(r => r.lop)])]
    .filter(Boolean).sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
  const lopMap = {}; lops.forEach((l, i) => { lopMap[l] = LOP_COLORS[i % LOP_COLORS.length]; });
  // Lỗi: đánh màu theo thứ tự trong danh mục lỗi
  const loiMap = {}; DB.dmLoi.forEach((l, i) => { loiMap[l.tenLoi] = LOI_COLORS[i % LOI_COLORS.length]; });
  return {
    lop: l => lopMap[l] || LOP_COLORS[hashStr(l) % LOP_COLORS.length],
    loi: l => loiMap[l] || LOI_COLORS[hashStr(l) % LOI_COLORS.length]   // trả về { bg, fg }
  };
}

function renderNhatKy() {
  const q = ($('searchNK').value || '').toLowerCase().trim();
  const from = $('nkFrom').value, to = $('nkTo').value;
  const missing = new Set(Core.dupNoDob(DB).map(r => r.id));
  const warn = $('nkWarn');
  if (missing.size) {
    warn.classList.remove('d-none');
    warn.innerHTML = `⚠ Có <b>${missing.size}</b> dòng nhật ký của học sinh <b>trùng tên</b> nhưng chưa có ngày sinh nên chưa được tính cho ai trong các bảng xếp hạng theo học sinh. ` +
      `<a href="#" onclick="toggleMissing();return false;">${nkMissingOnly ? 'Hiện tất cả' : 'Chỉ xem các dòng này'}</a>` + (isAdmin() ? ' — bấm nút <i class="bi bi-pencil"></i> để chọn đúng học sinh.' : '');
  } else { warn.classList.add('d-none'); nkMissingOnly = false; }

  let list = DB.nhatKy.map((r, i) => ({ r, i }));
  list = list.filter(({ r }) => (!from || r.ngay >= from) && (!to || r.ngay <= to) && (!nkMissingOnly || missing.has(r.id)) &&
    (!q || (r.hoTen + ' ' + r.lop + ' ' + r.loi + ' ' + r.ghiChu).toLowerCase().includes(q)));
  // Sắp xếp theo lựa chọn; các tiêu chí phụ đều là ngày vi phạm mới nhất trước
  const byNgayMoi = (a, b) => (b.r.ngay > a.r.ngay ? 1 : b.r.ngay < a.r.ngay ? -1 : b.i - a.i);
  const byText = (f) => (a, b) => (String(f(a.r)).localeCompare(String(f(b.r)), 'vi') || byNgayMoi(a, b));
  const sortKey = $('nkSort') ? $('nkSort').value : 'ngayMoi';
  const sorters = {
    ngayMoi: byNgayMoi,
    nhapMoi: (a, b) => b.i - a.i,                 // i = thứ tự ghi vào hệ thống (cũ → mới)
    lop: byText(r => r.lop),
    loi: byText(r => r.loi),
    hoTen: byText(r => r.hoTen),
    diemTru: (a, b) => (b.r.diemTru - a.r.diemTru) || byNgayMoi(a, b)
  };
  list.sort(sorters[sortKey] || byNgayMoi);
  const pages = Math.max(1, Math.ceil(list.length / NK_PAGE));
  if (nkPage >= pages) nkPage = pages - 1;
  const slice = list.slice(nkPage * NK_PAGE, (nkPage + 1) * NK_PAGE);
  $('nkTotalCount').innerText = DB.nhatKy.length;
  $('nkFilteredNote').innerText = list.length !== DB.nhatKy.length ? `, đang lọc ${list.length}` : '';
  $('nkPageInfo').innerText = `Trang ${nkPage + 1}/${pages} • hiển thị ${slice.length} / ${list.length} dòng`;
  const cm = colorMaps();
  $('tblNhatKy').querySelector('tbody').innerHTML = slice.map(({ r, i }) => `
    <tr class="${missing.has(r.id) ? 'table-warning' : ''}">
      <td>${i + 1}</td><td class="fw-bold" style="color:#0d47a1">${fmtVN(r.ngay)}</td>
      <td class="fw-bold" style="background:${cm.lop(r.lop)};color:#111">${esc(r.lop)}</td>
      <td class="ten-nguoi">${esc(r.hoTen)}</td>
      <td style="color:#000">${r.ngaySinh ? esc(r.ngaySinh) : '<span class="text-danger small">chưa có</span>'}</td>
      <td class="fw-bold" style="background:${cm.loi(r.loi).bg};color:${cm.loi(r.loi).fg}">${esc(r.loi)}</td>
      <td class="text-center text-danger fw-bold">-${r.diemTru}</td>
      <td class="fw-bold" style="color:#7b1fa2">${esc(r.ghiChu)}</td>
      <td class="no-print">${canModifyNK(r) ? `<button class="btn btn-sm btn-outline-primary py-0 px-1 me-1" title="Sửa${isAdmin() ? '' : ' (còn ' + nkRemainText(r) + ')'}" onclick="editNK('${r.id}')"><i class="bi bi-pencil"></i></button><button class="btn btn-sm btn-outline-danger py-0 px-1" title="Xóa${isAdmin() ? '' : ' (còn ' + nkRemainText(r) + ')'}" onclick="deleteViPham('${r.id}')"><i class="bi bi-trash"></i></button>` : ''}</td>
    </tr>`).join('');
  fitNKTable();
}

// =========================================================================
// TÍNH TOÁN & HIỂN THỊ — mỗi hàm tương ứng 1 sheet Excel
// =========================================================================
const RENDERERS = {
  nk: () => renderNhatKy(), btd: () => renderBangThiDua(), tt: () => renderTuanThang(), sdb: () => renderSDBAll(),
  th: () => renderTongHopThangHK(), gv: () => renderThiDuaGVCN(), tl: () => renderTheoLop(), ths: () => renderTheoHS(),
  xh: () => { renderXepHangHS(); renderXepHangLop(); }, dm: () => renderDanhMuc()
};
function renderAll(skip) { Object.keys(RENDERERS).forEach(k => { if (!skip || !skip.includes(k)) RENDERERS[k](); }); }
const rankCls = h => h === 1 ? 'rank1' : h === 2 ? 'rank2' : h === 3 ? 'rank3' : '';

// ---- 2. Bảng thi đua (Bang_ThiDua) ---------------------------------------
function renderBangThiDua() {
  const from = $('btdFrom').value, to = $('btdTo').value;
  const res = Core.bangThiDua(DB, from, to);
  $('btdWeekCount').innerText = res.soTuan;
  let rows = res.rows.slice();   // mặc định: thứ tự lớp như trong danh sách
  const mode = $('btdSort').value;
  if (mode === 'hang') {
    rows.sort((a, b) => a.hang - b.hang);
  } else if (mode === 'nhomHang') {
    // Lớp đồng chất lượng lên trên, lớp thường xuống dưới; trong mỗi nhóm xếp theo thứ hạng toàn trường
    const groupOrder = r => (r.nhom === 'Đồng chất lượng' ? 0 : 1);
    rows.sort((a, b) => groupOrder(a) - groupOrder(b) || a.hang - b.hang);
  }
  // Chế độ "Đồng chất lượng trước": hạng hiển thị đánh lại từ 1 trong từng nhóm (hòa hạng thì giữ hạng bằng nhau)
  const hangShow = r => mode === 'nhomHang'
    ? 1 + res.rows.filter(x => x.nhom === r.nhom && x.hang < r.hang).length
    : r.hang;
  $('tblBangThiDua').querySelector('thead').innerHTML = `<tr><th>STT</th><th>LỚP</th><th>Nhóm</th><th class="wrap">ĐIỂM SỔ<br>ĐẦU BÀI (TB)</th>` +
    DB.dmLoi.map(l => `<th class="wrap">${esc(l.tenLoi)}<br>(-${l.diemTru}đ)</th>`).join('') + `<th class="wrap">TỔNG TRỪ</th><th class="wrap">TỔNG ĐIỂM</th><th>XẾP HẠNG</th></tr>`;
  $('tblBangThiDua').querySelector('tbody').innerHTML = rows.map((r, i) => `<tr>
    <td>${i + 1}</td><td class="fw-bold">${esc(r.lop)}</td>
    <td><span class="badge ${r.nhom === 'Đồng chất lượng' ? 'bg-info text-dark' : 'bg-light text-dark border'}">${esc(r.nhom)}</span></td>
    <td class="text-primary fw-bold text-center">${Core.round2(r.sdb)}</td>
    ${r.byLoi.map(p => `<td class="text-center ${p > 0 ? 'text-danger fw-bold bg-danger-subtle' : 'text-muted'}">${p}</td>`).join('')}
    <td class="text-center fw-bold text-danger">${r.tongTru}</td>
    <td class="text-center fw-bold text-success fs-6">${Core.round2(r.tong)}</td>
    <td class="text-center fw-bold ${rankCls(hangShow(r))}">${hangShow(r)}</td></tr>`).join('');
}

// ---- 3. Thi đua tuần / tháng chia 2 khối (BangThiDua_TuanThang) ----------
function renderTuanThang() {
  const v = $('ttKy').value || 'm11';
  const kind = v[0] === 'w' ? 'tuan' : 'thang', idx = Number(v.slice(1));
  const res = Core.bangTuanThang(DB, kind, idx);
  $('ttTitle').innerText = `ĐIỂM ${kind === 'tuan' ? 'TUẦN ' + idx : 'THÁNG ' + idx} (${fmtVN(res.kyFrom).slice(0, 5)} - ${fmtVN(res.kyTo).slice(0, 5)})`;
  let html = '', lastG = 0;
  res.items.forEach(it => {
    if (it.g !== lastG) { html += `<tr class="grp-row"><td colspan="3">${it.g === 1 ? 'KHỐI LỚP ĐỒNG CHẤT LƯỢNG' : 'KHỐI LỚP THƯỜNG'}</td></tr>`; lastG = it.g; }
    html += `<tr><td class="fw-bold">${esc(it.lop)}</td><td class="text-center">${typeof it.v === 'number' ? Core.round2(it.v) : ''}</td><td class="text-center fw-bold ${rankCls(it.hang)}">${it.hang}</td></tr>`;
  });
  $('tblTuanThang').querySelector('tbody').innerHTML = html;
}

// ---- 4. Sổ đầu bài (DiemSoDauBai_Tuan) & Điểm tuần (DiemTuan) -----------
function sdbView(n) {
  sdbViewNo = n;
  [1, 2, 3].forEach(i => {
    $('sdbV' + i).classList.toggle('d-none', i !== n);
    $('sdbBtn' + i).className = 'btn ' + (i === n ? 'btn-primary' : 'btn-outline-primary');
  });
  renderSDBAll();
}
function renderSDBAll() { if (sdbViewNo === 1) renderSoDauBai(); else if (sdbViewNo === 2) renderSDBMatrix(); else renderDiemTuan(); }

function renderSoDauBai() {
  const tuan = $('sdbTuanSelect').value || '12';
  const dt = Core.diemTuanMatrix(DB);
  $('tblSoDauBai').querySelector('tbody').innerHTML = DB.diemSoDauBai.map((row, idx) => {
    const val = row.scores[tuan] !== undefined ? row.scores[tuan] : '';
    const entered = Object.values(row.scores);
    const avg = entered.length ? (entered.reduce((a, b) => a + b, 0) / entered.length) : null;
    const d = dt[row.lop] ? dt[row.lop][Number(tuan) - 1] : null;
    return `<tr><td>${idx + 1}</td><td class="fw-bold">${esc(row.lop)}</td>
      <td><input type="number" step="0.1" class="form-control form-control-sm sdb-input" data-lop="${esc(row.lop)}" value="${val}" ${canModifySDB(row, tuan) ? '' : 'disabled'} title="${esc(sdbCellTitle(row, tuan))}"></td>
      <td class="fw-bold ${d !== null && d < 90 ? 'text-danger' : 'text-success'}">${d === null ? '-' : Core.round2(d)}</td>
      <td class="fw-bold text-primary">${avg === null ? '-' : Core.round2(avg)}</td>
      <td class="small text-muted">${entered.length} tuần đã nhập</td></tr>`;
  }).join('');
}
function saveSoDauBaiTuan() {
  if (!canEnter()) return;
  const tuan = $('sdbTuanSelect').value, locked = [];
  document.querySelectorAll('.sdb-input').forEach(inp => {
    const obj = DB.diemSoDauBai.find(x => x.lop === inp.getAttribute('data-lop'));
    if (!obj) return;
    const had = obj.scores[tuan] !== undefined, nv = inp.value === '' ? undefined : Number(inp.value);
    if (nv === obj.scores[tuan]) return;                       // không đổi
    if (!canModifySDB(obj, tuan)) { locked.push(obj.lop); return; }
    if (nv === undefined) { delete obj.scores[tuan]; delete obj.meta[tuan]; }
    else { obj.scores[tuan] = nv; markSDBEntered(obj, tuan, !had); }
  });
  saveStorage(); renderAll();
  alert(`Đã lưu điểm Sổ đầu bài Tuần ${tuan} và tự động cập nhật toàn bộ bảng tổng hợp!`
    + (locked.length ? `\n\nKhông sửa được lớp: ${locked.join(', ')} (điểm do ADMIN nhập hoặc đã quá 48 giờ — chỉ ADMIN sửa được).` : ''));
}
function renderSDBMatrix() {
  const weeks = Core.getWeeks(DB);
  $('tblSDBMatrix').querySelector('thead').innerHTML =
    `<tr><th class="sticky-col" style="min-width:46px">STT</th><th class="sticky-col2" style="min-width:64px">LỚP</th>${weeks.map(w => `<th class="text-center">Tuần ${w.t}<br><span class="fw-normal hint">${fmtVN(w.from).slice(0, 5)}</span></th>`).join('')}</tr>`;
  $('tblSDBMatrix').querySelector('tbody').innerHTML = DB.diemSoDauBai.map((row, i) =>
    `<tr><td class="sticky-col">${i + 1}</td><td class="sticky-col2 fw-bold">${esc(row.lop)}</td>` + weeks.map(w => {
      const v = row.scores[String(w.t)];
      return `<td class="p-0" style="background:#fffde7"><input class="cell-input form-control form-control-sm border-0 bg-transparent" type="number" step="0.1" ${canModifySDB(row, String(w.t)) ? '' : 'disabled'} title="${esc(sdbCellTitle(row, String(w.t)))}" value="${v === undefined ? '' : v}" onchange="setSDB(${i},${w.t},this.value)"></td>`;
    }).join('') + '</tr>').join('');
}
function setSDB(i, t, v) {
  if (!canEnter()) return;
  const row = DB.diemSoDauBai[i], k = String(t), had = row.scores[k] !== undefined;
  if (!canModifySDB(row, k)) { renderAll(); return alert('Ô này do ADMIN nhập hoặc đã quá 48 giờ — chỉ ADMIN sửa được.'); }
  if (v === '') { delete row.scores[k]; delete row.meta[k]; } else { row.scores[k] = Number(v); markSDBEntered(row, k, !had); }
  saveStorage(); renderAll(['sdb']);
}
function renderDiemTuan() {
  const weeks = Core.getWeeks(DB), dt = Core.diemTuanMatrix(DB);
  $('tblDiemTuan').querySelector('thead').innerHTML =
    `<tr><th class="sticky-col" style="min-width:46px">STT</th><th class="sticky-col2" style="min-width:64px">LỚP</th>${weeks.map(w => `<th class="text-center">Tuần ${w.t}<br><span class="fw-normal hint">${fmtVN(w.from).slice(0, 5)}</span></th>`).join('')}</tr>`;
  $('tblDiemTuan').querySelector('tbody').innerHTML = DB.diemSoDauBai.map((row, i) => {
    const gd = DB.diemTuanGhiDe[row.lop] || {};
    return `<tr><td class="sticky-col">${i + 1}</td><td class="sticky-col2 fw-bold">${esc(row.lop)}</td>` + weeks.map(w => {
      const v = dt[row.lop][w.t - 1], over = gd[String(w.t)] !== undefined;
      return `<td class="text-center ${over ? 'cell-over' : ''}" ${isAdmin() ? `onclick="overrideDT('${esc(row.lop)}',${w.t})"` : ''} title="${over ? 'Điểm gõ đè' : ''}">${v === null ? '' : Core.round2(v)}</td>`;
    }).join('') + '</tr>';
  }).join('');
}
function overrideDT(lop, t) {
  const gd = DB.diemTuanGhiDe[lop] || {};
  const cur = gd[String(t)];
  const ans = prompt(`Điểm tuần ${t} của lớp ${lop}.\nNhập số để GÕ ĐÈ lên công thức (đầu bài − điểm trừ).\nĐể trống rồi OK = xóa ghi đè, trở về tự tính.`, cur === undefined ? '' : cur);
  if (ans === null) return;
  if (ans.trim() === '') { if (DB.diemTuanGhiDe[lop]) { delete DB.diemTuanGhiDe[lop][String(t)]; if (!Object.keys(DB.diemTuanGhiDe[lop]).length) delete DB.diemTuanGhiDe[lop]; } }
  else { const n = Number(ans.replace(',', '.')); if (isNaN(n)) return alert('Giá trị không hợp lệ'); (DB.diemTuanGhiDe[lop] = DB.diemTuanGhiDe[lop] || {})[String(t)] = n; }
  saveStorage(); renderAll();
}
function saveTuan1() {
  const v = $('cfgTuan1').value; if (!v || !isAdmin()) return;
  if (Core.parseISO(v).getUTCDay() !== 1 && !confirm('Ngày này không phải thứ Hai. Vẫn tiếp tục?')) { $('cfgTuan1').value = DB.config.tuanDauThu2; return; }
  DB.config.tuanDauThu2 = v; saveStorage(); initFormDropdowns(); renderAll();
}

// ---- 5. Tổng hợp tháng / HK / năm (TongHop_ThiDua) -----------------------
function saveNamHoc() {
  const v = Number($('cfgNamHoc').value); if (!v || !isAdmin()) return;
  DB.config.namHoc = v; saveStorage(); renderAll();
}
function setNhom(lop, v) { if (!isAdmin()) return; DB.nhomLop[lop] = v; saveStorage(); renderAll(); }
function renderTongHopThangHK() {
  const view = $('thView').value;
  const th = Core.tongHopThiDua(DB);
  const heads = Core.MONTHS.map(m => 'T' + m).concat(['HỌC KỲ I', 'HỌC KỲ II', 'CẢ NĂM']);
  $('tblTongHopHK').querySelector('thead').innerHTML = `<tr><th>STT</th><th>Lớp</th><th>Nhóm lớp</th>${heads.map(h => `<th>${view === 'diem' ? h : 'Hạng ' + h}</th>`).join('')}</tr>`;
  $('tblTongHopHK').querySelector('tbody').innerHTML = th.rows.map((r, i) => {
    const cells = th.keys.map(k => {
      if (view === 'diem') { const v = typeof k === 'number' ? r.m[k] : r[k]; return `<td class="text-center ${typeof k === 'string' ? 'fw-bold text-primary' : ''}">${fmt(v)}</td>`; }
      const h = view === 'hang' ? r.hang[k] : r.hangNhom[k];
      return `<td class="text-center fw-bold ${rankCls(h)}">${h === '' ? '<span class="text-muted">-</span>' : h}</td>`;
    }).join('');
    const nhom = isAdmin()
      ? `<select class="form-select form-select-sm py-0" style="width:150px" onchange="setNhom('${esc(r.lop)}',this.value)"><option ${r.nhom === 'Đồng chất lượng' ? 'selected' : ''}>Đồng chất lượng</option><option ${r.nhom === 'Thường' ? 'selected' : ''}>Thường</option></select>`
      : `<span class="badge ${r.nhom === 'Đồng chất lượng' ? 'bg-info text-dark' : 'bg-light text-dark border'}">${esc(r.nhom)}</span>`;
    return `<tr><td>${i + 1}</td><td class="fw-bold">${esc(r.lop)}</td><td>${nhom}</td>${cells}</tr>`;
  }).join('');
}

// ---- 6. Thi đua giáo viên chủ nhiệm (TINH_DIEM_THI_DUA_GIAO_VIEN) --------
function saveGVDates() {
  const f = $('gvFrom').value, t = $('gvTo').value; if (!f || !t) return;
  DB.gvCfg.tuNgay = f; DB.gvCfg.denNgay = t; saveStorage(); renderThiDuaGVCN();
}
function toggleGVCfg() {
  const box = $('gvCfgBox'); box.classList.toggle('d-none');
  const names = { TC12: 'TC12 Vi phạm nội quy nghiêm trọng (HTL+MTĐN+ATGT+VPNQ)', TC13: 'TC13 Vệ sinh lớp', TC14: 'TC14 Đi muộn + Bỏ tiết', TC15: 'TC15 Nghỉ học không phép', TC16: 'TC16 Đồng phục + Dép + Nhuộm tóc', TC17: 'TC17 Điện thoại trong giờ học' };
  box.innerHTML = `<div class="small fw-bold mb-1">Ngưỡng số lượt: ≤ ngưỡng 5đ → 5 điểm; ≤ ngưỡng 3đ → 3 điểm; ≤ ngưỡng 1đ → 1 điểm; vượt → 0 điểm.</div>
    <table class="table table-sm table-bordered mb-0" style="max-width:640px"><thead class="table-light"><tr><th>Tiêu chí</th><th>Ngưỡng 5đ (≤)</th><th>Ngưỡng 3đ (≤)</th><th>Ngưỡng 1đ (≤)</th></tr></thead><tbody>` +
    Object.keys(names).map(k => `<tr><td>${names[k]}</td>${[0, 1, 2].map(i => `<td><input type="number" class="form-control form-control-sm" value="${DB.gvCfg.nguong[k][i]}" onchange="setNguong('${k}',${i},this.value)"></td>`).join('')}</tr>`).join('') + '</tbody></table>';
}
function setNguong(k, i, v) { DB.gvCfg.nguong[k][i] = Number(v); saveStorage(); renderThiDuaGVCN(); }
function setGVTC(i, t, v) { const g = DB.gvcn[i]; if (v === '') delete g.tcTay[t]; else g.tcTay[t] = Number(v); saveStorage(); renderThiDuaGVCN(); }
function setGVThuong(i, v) { DB.gvcn[i].thuong = Number(v) || 0; saveStorage(); renderThiDuaGVCN(); }
function setGVName(i, v) { DB.gvcn[i].hoTen = v.trim(); saveStorage(); }
function setGVLop(i, v) { DB.gvcn[i].lop = v; saveStorage(); renderThiDuaGVCN(); }
function renderThiDuaGVCN() {
  const from = $('gvFrom').value, to = $('gvTo').value;
  const res = Core.thiDuaGVCN(DB, from, to);
  $('gvTitle').innerText = `ĐỢT (${fmtVN(from)} → ${fmtVN(to)})`;
  const AUTO = [12, 13, 14, 15, 16, 17];
  let th = '<tr><th>STT</th><th>HỌ VÀ TÊN</th><th>LỚP</th>';
  for (let t = 1; t <= 20; t++) th += `<th class="text-center ${AUTO.includes(t) ? 'bg-success' : ''}">TC${t}</th>`;
  th += '<th>MÔ TẢ (số lượt vi phạm trong đợt)</th><th>ĐIỂM THƯỞNG</th><th>TỔNG ĐIỂM</th><th>XẾP LOẠI</th></tr>';
  $('tblThiDuaGV').querySelector('thead').innerHTML = th;
  const lops = lopList();
  $('tblThiDuaGV').querySelector('tbody').innerHTML = res.rows.map((r, i) => {
    let tds = '';
    for (let t = 1; t <= 20; t++) {
      if (AUTO.includes(t)) tds += `<td class="text-center cell-auto fw-bold ${r.tc[t] < 5 ? 'text-danger' : ''}">${r.tc[t]}</td>`;
      else tds += canEnter() ? `<td class="p-0"><input type="number" class="cell-input form-control form-control-sm border-0 text-primary" value="${r.tc[t]}" onchange="setGVTC(${i},${t},this.value)"></td>` : `<td class="text-center text-primary">${r.tc[t]}</td>`;
    }
    const name = canEnter() ? `<input class="form-control form-control-sm ten-nguoi" style="width:180px" value="${esc(r.hoTen)}" onchange="setGVName(${i},this.value)">` : `<b class="ten-nguoi">${esc(r.hoTen)}</b>`;
    const lop = isAdmin() ? `<select class="form-select form-select-sm py-0" style="width:80px" onchange="setGVLop(${i},this.value)">${lops.map(l => `<option ${l === r.lop ? 'selected' : ''}>${l}</option>`).join('')}</select>` : `<b>${esc(r.lop)}</b>`;
    const thuong = canEnter() ? `<input type="number" class="cell-input form-control form-control-sm" value="${r.thuong}" onchange="setGVThuong(${i},this.value)">` : r.thuong;
    const cls = r.xepLoai === 'A' ? 'bg-success' : r.xepLoai === 'B' ? 'bg-primary' : r.xepLoai === 'C' ? 'bg-warning text-dark' : 'bg-danger';
    return `<tr><td>${r.stt}</td><td>${name}</td><td class="text-center">${lop}</td>${tds}<td class="small">${esc(r.moTa)}</td><td class="text-center">${thuong}</td><td class="text-center fw-bold text-primary">${r.tong}</td><td class="text-center"><span class="badge ${cls}">${r.xepLoai}</span></td></tr>`;
  }).join('');
  $('tblGVKhoi').querySelector('tbody').innerHTML = res.tbKhoi.map(k => `<tr><td class="fw-bold">${k.khoi}</td><td>${k.soGV}</td><td class="fw-bold">${Core.round2(k.tb)}</td></tr>`).join('');
  $('gvNotes').innerHTML = 'TC12 (vi phạm nghiêm trọng): 0 lượt = 5đ; 1 = 3đ; 2 = 1đ; &gt;2 = 0đ. TC13 (vệ sinh): 0 = 5đ; 1–2 = 3đ; 3–4 = 1đ. TC14 (đi muộn + bỏ tiết): ≤5 = 5đ; 6–10 = 3đ; 11–15 = 1đ. TC15 (nghỉ học không phép): ≤30 = 5đ; 31–50 = 3đ; 51–70 = 1đ. TC16 (đồng phục + dép + tóc): ≤5 = 5đ; 6–10 = 3đ; 11–15 = 1đ. TC17 (điện thoại): 0 = 5đ; 1–3 = 3đ; 4–5 = 1đ. Mỗi dòng nhật ký = 1 lượt; lỗi "Vi phạm khác" không tính vào tiêu chí nào. Tổng điểm = Σ 20 tiêu chí + điểm thưởng.';
}

// ---- 7. Tổng hợp theo lớp (TongHop_TheoLop) ------------------------------
function renderTheoLop() {
  const r = Core.tongHopTheoLop(DB, $('tlFrom').value, $('tlTo').value, $('tlLoi').value);
  const tt = r.lops.reduce((a, x) => ({ tru: a.tru + x.tru, luot: a.luot + x.luot }), { tru: 0, luot: 0 });
  $('tblTL').querySelector('tbody').innerHTML = r.lops.map(x => `<tr><td class="fw-bold">${esc(x.lop)}</td><td class="text-center ${x.tru ? 'text-danger fw-bold' : 'text-muted'}">${x.tru}</td><td class="text-center">${x.luot}</td></tr>`).join('') +
    `<tr class="table-dark fw-bold"><td>TỔNG CỘNG</td><td class="text-center">${tt.tru}</td><td class="text-center">${tt.luot}</td></tr>`;
  $('tblTLStat').querySelector('tbody').innerHTML = r.stats.map(s => `<tr><td>${esc(s.loi)}</td><td class="text-center">${s.luot}</td><td class="text-center">${s.hs}</td><td class="text-center text-danger">${s.tru}</td></tr>`).join('') +
    `<tr class="table-dark fw-bold"><td>TỔNG CỘNG</td><td class="text-center">${r.tong.luot}</td><td class="text-center">${r.tong.hs}</td><td class="text-center">${r.tong.tru}</td></tr>`;
}

// ---- 8. Tổng hợp theo học sinh (TongHop_TheoHS) --------------------------
function renderTheoHS() {
  const lop = $('thsLop').value || 'Tất cả';
  const r = Core.tongHopTheoHS(DB, lop, $('thsFrom').value, $('thsTo').value, $('thsLoi').value);
  $('thsCount').innerText = r.list.length;
  $('thsStatTitle').innerText = 'THỐNG KÊ THEO TỪNG LỖI – ' + (lop === 'Tất cả' ? 'toàn trường' : 'lớp ' + lop);
  $('tblTHS').querySelector('tbody').innerHTML = r.list.map(x => `<tr><td class="fw-bold">${esc(x.lop)}</td><td class="ten-nguoi">${esc(x.hoTen)}</td><td>${esc(x.ngaySinh)}</td><td class="text-center ${x.tru ? 'text-danger fw-bold' : 'text-muted'}">${x.tru}</td><td class="text-center">${x.luot}</td></tr>`).join('');
  $('tblTHSStat').querySelector('tbody').innerHTML = r.stats.map(s => `<tr><td>${esc(s.loi)}</td><td class="text-center">${s.luot}</td><td class="text-center">${s.hs}</td><td class="text-center text-danger">${s.tru}</td></tr>`).join('') +
    `<tr class="table-dark fw-bold"><td>TỔNG CỘNG</td><td class="text-center">${r.tong.luot}</td><td class="text-center">${r.tong.hs}</td><td class="text-center">${r.tong.tru}</td></tr>`;
}

// ---- 9. Xếp hạng học sinh & lớp theo lỗi (XepHang_*_TheoLoi) -------------
function renderXepHangHS() {
  const r = Core.xepHangHS(DB, $('xhsFrom').value, $('xhsTo').value, $('xhsLop').value || 'Tất cả', $('xhsLoi').value);
  const miss = Core.dupNoDob(DB).length;
  $('xhsWarn').innerText = miss ? `⚠ Có ${miss} dòng nhật ký của học sinh TRÙNG TÊN chưa nhập ngày sinh nên chưa được tính cho ai (sửa ở tab 1).` : '';
  $('xhsSummary').innerText = `Có ${r.list.length} học sinh vi phạm – tổng ${r.tongLuot} lượt, ${r.tongTru} điểm trừ` + (r.list.length > 500 ? ' (chỉ hiện 500 học sinh đầu bảng)' : '');
  $('tblXH_HS').querySelector('tbody').innerHTML = r.list.slice(0, 500).map(h => `<tr><td class="text-center ${rankCls(h.hang)}">${h.hang}</td><td class="fw-bold">${esc(h.lop)}</td><td class="ten-nguoi">${esc(h.hoTen)}</td><td>${esc(h.ngaySinh)}</td><td class="text-center fw-bold">${h.luot}</td><td class="text-center text-danger fw-bold">${h.tru}</td><td class="small text-muted">${h.trung ? 'Trùng cả tên và ngày sinh' : ''}</td></tr>`).join('');
}
function renderXepHangLop() {
  const r = Core.xepHangLop(DB, $('xhlFrom').value, $('xhlTo').value, $('xhlLoi').value, $('xhlKhoi').value || 'Tất cả');
  $('xhlSummary').innerText = `Tổng cộng ${r.tongLuot} lượt vi phạm, ${r.tongTru} điểm trừ`;
  $('tblXH_Lop').querySelector('tbody').innerHTML = r.list.map(l => `<tr><td class="text-center ${rankCls(l.hang)}">${l.hang}</td><td class="fw-bold">${esc(l.lop)}</td><td class="text-center">${l.siSo}</td><td class="text-center fw-bold">${l.luot}</td><td class="text-center text-danger fw-bold">${l.tru}</td><td class="text-center">${l.tl === null ? '' : l.tl.toFixed(1)}</td></tr>`).join('');
}

// ---- 10. Danh mục học sinh & danh mục lỗi (DS_HocSinh, DM_Loi) -----------
function dmGo(d) { dmPage = Math.max(0, dmPage + d); renderDanhMuc(); }
function renderDanhMuc() {
  const lopF = $('dmLopFilter').value, q = Core.norm($('dmSearch').value);
  let list = DB.dsHocSinh.map((h, i) => ({ h, i })).filter(({ h }) => (!lopF || h.lop === lopF) && (!q || Core.norm(h.hoTen + ' ' + h.sdt).includes(q)));
  const pages = Math.max(1, Math.ceil(list.length / DM_PAGE));
  if (dmPage >= pages) dmPage = pages - 1;
  const slice = list.slice(dmPage * DM_PAGE, (dmPage + 1) * DM_PAGE);
  $('dmHSCount').innerText = `${list.length} / ${DB.dsHocSinh.length} học sinh`;
  $('dmPageInfo').innerText = `Trang ${dmPage + 1}/${pages}`;
  const A = isAdmin();
  $('tblDSHS').querySelector('tbody').innerHTML = slice.map(({ h, i }) => A ? `<tr><td>${h.stt}</td><td class="fw-bold">${esc(h.lop)}</td>
      <td><input class="form-control form-control-sm ten-nguoi" style="min-width:170px" value="${esc(h.hoTen)}" onchange="updateHS(${i},'hoTen',this.value)"></td>
      <td><input class="form-control form-control-sm" style="width:100px" value="${esc(h.ngaySinh)}" onchange="updateHS(${i},'ngaySinh',this.value)"></td>
      <td><select class="form-select form-select-sm py-0" style="width:75px" onchange="updateHS(${i},'gioiTinh',this.value)"><option ${h.gioiTinh === 'Nam' ? 'selected' : ''}>Nam</option><option ${h.gioiTinh === 'Nữ' ? 'selected' : ''}>Nữ</option><option value="" ${!h.gioiTinh ? 'selected' : ''}></option></select></td>
      <td><input class="form-control form-control-sm" style="width:110px" value="${esc(h.sdt)}" onchange="updateHS(${i},'sdt',this.value)"></td>
      <td class="no-print"><button class="btn btn-sm btn-outline-danger py-0 px-1" onclick="deleteHS(${i})"><i class="bi bi-trash"></i></button></td></tr>`
    : `<tr><td>${h.stt}</td><td class="fw-bold">${esc(h.lop)}</td><td class="ten-nguoi">${esc(h.hoTen)}</td><td>${esc(h.ngaySinh)}</td><td>${esc(h.gioiTinh)}</td><td>${esc(h.sdt)}</td></tr>`).join('');
  $('tblDMLoi').querySelector('tbody').innerHTML = DB.dmLoi.map((l, i) => A ? `<tr>
      <td><input class="form-control form-control-sm" value="${esc(l.tenLoi)}" onchange="updateLoi(${i},'tenLoi',this.value)"></td>
      <td><input type="number" step="0.5" class="form-control form-control-sm text-danger fw-bold" value="${l.diemTru}" onchange="updateLoi(${i},'diemTru',this.value)"></td>
      <td><input class="form-control form-control-sm" value="${esc(l.ghiChu)}" onchange="updateLoi(${i},'ghiChu',this.value)"></td>
      <td class="no-print"><button class="btn btn-sm btn-outline-danger py-0 px-1" onclick="deleteLoi(${i})"><i class="bi bi-trash"></i></button></td></tr>`
    : `<tr><td class="fw-bold">${esc(l.tenLoi)}</td><td class="text-danger fw-bold text-center">-${l.diemTru}</td><td>${esc(l.ghiChu)}</td></tr>`).join('');
}
function renumberHS() { DB.dsHocSinh.forEach((h, i) => h.stt = i + 1); }
function addHS() {
  if (!isAdmin()) return;
  const lop = $('newHSLop').value, name = $('newHSName').value.trim(), dob = $('newHSDob').value.trim();
  if (!name || !/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(dob)) return alert('Nhập họ tên và ngày sinh dạng dd/mm/yyyy.');
  if (DB.dsHocSinh.some(h => h.lop === lop && Core.norm(h.hoTen) === Core.norm(name) && Core.norm(h.ngaySinh) === Core.norm(dob))) return alert('Học sinh này đã có trong lớp (trùng cả tên và ngày sinh).');
  let pos = DB.dsHocSinh.length; for (let i = DB.dsHocSinh.length - 1; i >= 0; i--) if (DB.dsHocSinh[i].lop === lop) { pos = i + 1; break; }
  DB.dsHocSinh.splice(pos, 0, { stt: 0, lop, hoTen: name, ngaySinh: dob.split('/').map((p, i) => i < 2 ? p.padStart(2, '0') : p).join('/'), gioiTinh: $('newHSGender').value, sdt: $('newHSPhone').value.trim() });
  renumberHS(); saveStorage(); $('newHSName').value = ''; $('newHSDob').value = ''; $('newHSPhone').value = '';
  initFormDropdowns(); renderAll();
}
function updateHS(i, field, v) {
  const h = DB.dsHocSinh[i], old = { hoTen: h.hoTen, ngaySinh: h.ngaySinh };
  v = v.trim();
  if ((field === 'hoTen' || field === 'ngaySinh') && v !== h[field]) {
    const affected = DB.nhatKy.filter(r => r.lop === h.lop && Core.norm(r.hoTen) === Core.norm(old.hoTen) && Core.norm(r.ngaySinh) === Core.norm(old.ngaySinh));
    h[field] = v;
    if (affected.length && confirm(`Học sinh này có ${affected.length} lượt vi phạm trong nhật ký. Cập nhật theo tên / ngày sinh mới?`)) affected.forEach(r => { r[field] = v; });
  } else h[field] = v;
  saveStorage(); initFormDropdowns(); renderAll();
}
// ===== XÓA HỌC SINH: BẮT BUỘC NHẬP LÝ DO, LƯU LỊCH SỬ TRƯỚC KHI XÓA =====
let pendingDeleteId = null;
const countViPhamOf = h => DB.nhatKy.filter(r => r.lop === h.lop && Core.norm(r.hoTen) === Core.norm(h.hoTen) && Core.norm(r.ngaySinh) === Core.norm(h.ngaySinh)).length;

function deleteHS(i) {
  if (!isAdmin()) return;
  const h = DB.dsHocSinh[i];
  if (!h) return;
  const n = countViPhamOf(h);
  pendingDeleteId = h.id;
  $('xoaHSInfo').innerHTML = `Học sinh: <b>${esc(h.hoTen)}</b> — lớp <b>${esc(h.lop)}</b>, ngày sinh ${esc(h.ngaySinh || '')}`
    + (n ? `<div class="text-danger mt-1">Họ có ${n} lượt vi phạm trong nhật ký. Các lượt này vẫn được giữ lại.</div>` : '');
  $('xoaHSLyDo').value = '';
  $('xoaHSErr').classList.add('d-none');
  bootstrap.Modal.getOrCreateInstance($('modalXoaHS')).show();
  setTimeout(() => $('xoaHSLyDo').focus(), 300);
}

async function confirmDeleteHS() {
  const err = msg => { $('xoaHSErr').innerText = msg; $('xoaHSErr').classList.remove('d-none'); };
  const reason = $('xoaHSLyDo').value.trim();
  if (reason.length < 5) return err('Vui lòng nhập lý do xóa (tối thiểu 5 ký tự).');
  const i = DB.dsHocSinh.findIndex(x => x.id === pendingDeleteId);
  if (i < 0) return err('Không tìm thấy học sinh này (có thể đã bị xóa). Hãy đóng và thử lại.');
  const h = DB.dsHocSinh[i];
  const btn = $('btnXacNhanXoaHS');
  btn.disabled = true;
  const { error } = await sb.from('hs_da_xoa').insert({
    ho_ten: h.hoTen, lop: h.lop, ngay_sinh: h.ngaySinh || '', gioi_tinh: h.gioiTinh || '', sdt: h.sdt || '',
    so_luot_vi_pham: countViPhamOf(h), ly_do: reason
  });
  btn.disabled = false;
  if (error) return err('Không lưu được lịch sử xóa, học sinh CHƯA bị xóa: ' + error.message);
  DB.dsHocSinh.splice(i, 1); renumberHS(); saveStorage(); initFormDropdowns(); renderAll();
  bootstrap.Modal.getOrCreateInstance($('modalXoaHS')).hide();
}

async function fetchDeletedHS() {
  if (!sb) return [];
  const { data, error } = await sb.from('hs_da_xoa').select('*').order('thoi_gian', { ascending: false });
  if (error) throw new Error(error.message);
  return data || [];
}

async function openDeletedHS() {
  bootstrap.Modal.getOrCreateInstance($('modalHSDaXoa')).show();
  const body = $('tblHSDaXoaBody'), status = $('hsDaXoaStatus');
  body.innerHTML = ''; status.innerText = 'Đang tải...';
  try {
    const rows = await fetchDeletedHS();
    body.innerHTML = rows.length ? rows.map(r => `<tr><td>${esc(new Date(r.thoi_gian).toLocaleString('vi-VN'))}</td>
      <td>${esc(r.nguoi_xoa || '')}</td><td>${esc(r.lop)}</td><td class="ten-nguoi">${esc(r.ho_ten)}</td>
      <td>${esc(r.ngay_sinh || '')}</td><td class="text-center">${r.so_luot_vi_pham}</td><td>${esc(r.ly_do)}</td></tr>`).join('')
      : '<tr><td colspan="7" class="text-center text-muted">Chưa có học sinh nào bị xóa</td></tr>';
    status.innerText = `Tổng: ${rows.length} học sinh đã xóa`;
  } catch (e) { status.innerText = 'Lỗi tải dữ liệu: ' + e.message; }
}

function addLop() {
  if (!isAdmin()) return;
  const name = $('newLopName').value.trim().toUpperCase();
  if (!/^\d{2}[A-Z]\d+$/.test(name)) return alert('Mã lớp dạng 10A10, 12D8...');
  if (DB.nhomLop[name]) return alert('Lớp này đã tồn tại.');
  DB.nhomLop[name] = $('newLopGroup').value;
  DB.diemSoDauBai.push({ lop: name, scores: {}, meta: {} });
  saveStorage(); $('newLopName').value = ''; initFormDropdowns(); renderAll();
  alert(`Đã thêm lớp ${name}. Hãy thêm học sinh cho lớp ở bảng bên dưới; nếu có GVCN, thêm vào tab 6.`);
}
function updateLoi(i, field, v) {
  const l = DB.dmLoi[i];
  if (field === 'tenLoi') {
    v = v.trim(); if (!v || v === l.tenLoi) return;
    if (DB.dmLoi.some((x, j) => j !== i && Core.norm(x.tenLoi) === Core.norm(v))) { alert('Tên lỗi đã tồn tại.'); return renderDanhMuc(); }
    DB.nhatKy.forEach(r => { if (r.loi === l.tenLoi) r.loi = v; });
    l.tenLoi = v;
  } else if (field === 'diemTru') {
    const n = Number(v); if (isNaN(n) || n < 0) return renderDanhMuc();
    const cnt = DB.nhatKy.filter(r => r.loi === l.tenLoi && r.diemTru !== n).length;
    l.diemTru = n;
    if (cnt && confirm(`Áp dụng điểm trừ mới (-${n}đ) cho cả ${cnt} lượt đã ghi của lỗi "${l.tenLoi}"? (Giống Excel: điểm trừ tự cập nhật theo DM_Loi)`)) DB.nhatKy.forEach(r => { if (r.loi === l.tenLoi) r.diemTru = n; });
  } else l[field] = v;
  saveStorage(); initFormDropdowns(); renderAll();
}
function addLoi() { DB.dmLoi.push({ tenLoi: 'Lỗi mới ' + (DB.dmLoi.length + 1), diemTru: 2, ghiChu: '-2đ/lượt' }); saveStorage(); initFormDropdowns(); renderAll(); }
function deleteLoi(i) {
  const l = DB.dmLoi[i], n = DB.nhatKy.filter(r => r.loi === l.tenLoi).length;
  if (!confirm(`Xóa lỗi "${l.tenLoi}"?` + (n ? `\n${n} lượt đã ghi vẫn được giữ trong nhật ký nhưng sẽ không còn hiện ở các bảng theo từng lỗi.` : '') + '\nLưu ý: thứ tự lỗi được dùng để tính thi đua GVCN.')) return;
  DB.dmLoi.splice(i, 1); saveStorage(); initFormDropdowns(); renderAll();
}

// =========================================================================
// XUẤT / NHẬP EXCEL (.xlsx)
// =========================================================================
// ---- Xuất Excel có định dạng (ExcelJS) ----
const XL_BORDER = { top: { style: 'thin', color: { argb: 'FFBFBFBF' } }, left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
  bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } }, right: { style: 'thin', color: { argb: 'FFBFBFBF' } } };
const xlFill = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const xlIsEmpty = v => v === '' || v === null || v === undefined;

// Dòng tiêu đề: các ô chữ, không có dấu ":" cuối (nhãn thông tin), không bắt đầu bằng số (ngày/giá trị)
function xlDetectHeader(aoa) {
  const i = aoa.findIndex(row => {
    const vals = row.filter(v => !xlIsEmpty(v));
    return vals.length >= 2 && vals.every(v => typeof v === 'string' && !/[:：]\s*$/.test(v) && !/^\s*\d/.test(v));
  });
  return i < 0 ? 0 : i;
}

const XL_NUM_FACTOR = 3;   // cột số: rộng = 3 × độ dài dữ liệu dài nhất
const xlIsNumStr = v => typeof v === 'number' || (typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v.trim()));
function xlColInfo(aoa, c, hdr) {
  const vals = aoa.slice(hdr + 1).map(row => row[c]).filter(v => !xlIsEmpty(v));
  const isNum = vals.length > 0 && vals.every(xlIsNumStr);
  const dataLen = vals.reduce((m, v) => Math.max(m, String(v).length), 0);
  return { isNum, dataLen };
}
function xlAutoWidth(aoa, c, hdr) {
  const { isNum, dataLen } = xlColInfo(aoa, c, hdr);
  if (isNum) return Math.min(24, Math.max(6, dataLen * XL_NUM_FACTOR));
  const head = hdr >= 0 ? String(aoa[hdr][c] ?? '') : '';
  const longestWord = head.split(/\s|\n/).reduce((m, w) => Math.max(m, w.length), 0);
  return Math.min(40, Math.max(10, dataLen + 3, Math.min(longestWord, 14) + 3));
}

// sheets: [{ name, aoa, widths?, hdr?, colFill?, colFont? }]  — hdr: chỉ số dòng tiêu đề (0-based), -1 nếu không có
// Tự động phối màu theo tên cột, dùng cho mọi sheet (cùng bảng màu với web)
function xlAutoStyle(aoa, hdr, cm) {
  const colFill = {}, colFont = {};
  if (hdr < 0) return { colFill, colFont };
  aoa[hdr].forEach((h, c) => {
    const x = String(h || '').toLowerCase().replace(/\n/g, ' ').replace(/\s+/g, ' ').trim();
    if (x === 'lớp') colFill[c] = v => cm.lop(v);
    else if (x.includes('lỗi') && !x.includes('số')) {
      colFill[c] = v => cm.loi(v).bg;
      colFont[c] = v => ({ bold: true, color: { argb: 'FF' + cm.loi(v).fg.slice(1) } });
    }
    else if (/điểm trừ|tổng trừ|^trừ$/.test(x)) colFont[c] = { bold: true, color: { argb: 'FFC62828' } };
    else if (x.includes('ghi chú')) colFont[c] = { bold: true, color: { argb: 'FF7B1FA2' } };
    else if (/^ngày( vi phạm)?$/.test(x)) colFont[c] = { bold: true, color: { argb: 'FF0D47A1' } };
  });
  return { colFill, colFont };
}

const SHEET_ORDER = ['NhatKy_ViPham', 'Bang_ThiDua', 'BangThiDua_TuanThang', 'DiemSoDauBai_Tuan',
  'TongHop_ThiDua', 'DiemTuan', 'TINH_DIEM_THI_DUA_GIAO_VIEN'];
async function saveStyledWorkbook(sheetList, fileName) {
  const sheets = [...sheetList].sort((a, b) => {
    const ra = SHEET_ORDER.indexOf(a.name), rb = SHEET_ORDER.indexOf(b.name);
    return (ra < 0 ? 999 : ra) - (rb < 0 ? 999 : rb);   // các sheet còn lại giữ thứ tự gốc
  });
  if (typeof ExcelJS === 'undefined') return alert('Chưa tải được thư viện xuất Excel. Kiểm tra mạng rồi thử lại.');
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Sổ thi đua MDC';
  wb.created = new Date();
  sheets.forEach(sh => {
    const aoa = sh.aoa;
    const hdr = sh.hdr !== undefined ? sh.hdr : xlDetectHeader(aoa);
    const ncol = Math.max(1, ...aoa.map(r => r.length));
    const nameCols = new Set();   // các cột "Họ và tên" / "Họ tên" trên mọi sheet
    if (hdr >= 0) aoa[hdr].forEach((v, c) => { if (/h[ọo]\s*(v[àa]\s*)?t[êe]n/i.test(String(v || '').replace(/\n/g, ' '))) nameCols.add(c); });
    const ws = wb.addWorksheet(sh.name, {
      views: hdr >= 0 ? [{ state: 'frozen', ySplit: hdr + 1, xSplit: 0 }] : [],
      pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 }
    });
    const auto = xlAutoStyle(aoa, hdr, colorMaps());
    const colFill = { ...auto.colFill, ...(sh.colFill || {}) };
    const colFont = { ...auto.colFont, ...(sh.colFont || {}) };
    ws.columns = Array.from({ length: ncol }, (_, c) => ({ width: sh.fixedWidths && sh.widths && sh.widths[c] ? sh.widths[c] : xlAutoWidth(aoa, c, hdr) }));

    aoa.forEach((row, r) => {
      const xr = ws.getRow(r + 1);
      const filled = row.filter(v => !xlIsEmpty(v));
      const isTotal = row.some(v => typeof v === 'string' && v.includes('TỔNG CỘNG'));

      // Tiêu đề và dòng ghi chú phía trên bảng
      const hFrom = sh.hdrFrom !== undefined ? sh.hdrFrom : hdr;
      if (hdr >= 0 && r < hFrom) {
        row.forEach((v, c) => { if (!xlIsEmpty(v)) xr.getCell(c + 1).value = v; });
        if (r === 0 && filled.length === 1 && ncol > 1) {
          ws.mergeCells(r + 1, 1, r + 1, ncol);
          xr.getCell(1).font = { bold: true, size: 14, color: { argb: 'FF1A237E' } };
          xr.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };
          xr.height = 24;
        } else {
          xr.eachCell(c => { if (!xlIsEmpty(c.value)) c.font = { size: 10, italic: r > 0 && filled.length === 1, color: { argb: 'FF555555' } }; });
        }
        return;
      }

      // Dòng tiêu đề bảng: nền xanh, chữ trắng, đậm
      if (hdr >= 0 && r >= hFrom && r <= hdr) {
        const vertical = row.map((v, c) => r === hdr && !xlIsEmpty(v) && xlColInfo(aoa, c, hdr).isNum);   // cột số: tiêu đề xoay dọc
        const longest = row.reduce((m, v, c) => Math.max(m, vertical[c] ? String(v).length : 0), 0);
        xr.height = longest ? Math.min(180, longest * 7 + 14) : (row.some(v => typeof v === 'string' && v.includes('\n')) ? 36 : 24);
        row.forEach((v, c) => {
          const cell = xr.getCell(c + 1);
          if (!xlIsEmpty(v)) cell.value = vertical[c] ? String(v).replace(/\n/g, ' ') : v;
          if (!xlIsEmpty(v)) {
            cell.fill = xlFill('FF1565C0');
            cell.font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
            cell.alignment = vertical[c]
              ? { textRotation: 90, horizontal: 'center', vertical: 'middle', wrapText: false }
              : { horizontal: 'center', vertical: 'middle', wrapText: true };
            cell.border = XL_BORDER;
          }
        });
        return;
      }

      // Dòng dữ liệu
      row.forEach((v, c) => {
        const cell = xr.getCell(c + 1);
        if (xlIsEmpty(v)) return;
        cell.value = v;
        const fxSpec = colFont[c];
        const nameFont = nameCols.has(c) && !isTotal ? { bold: true, color: { argb: 'FF1F6FEB' } } : null;
        const fx = typeof fxSpec === 'function' ? fxSpec(v) : fxSpec;
        cell.font = Object.assign({ size: 10, bold: true }, nameFont || {}, fx || {});   // chữ in đậm
        cell.alignment = { vertical: 'middle', horizontal: (typeof v === 'number' || v instanceof Date || String(v).length <= 14) ? 'center' : 'left' };
        cell.border = XL_BORDER;
        if (typeof v === 'number' && !Number.isInteger(v)) cell.numFmt = '0.00';
        if (v instanceof Date) cell.numFmt = 'dd/mm/yy';
        if (!isTotal && (r - hdr) % 2 === 0) cell.fill = xlFill('FFF7F9FC');          // sọc xen kẽ
        const cf = colFill[c];
        if (!isTotal && cf) { const col = cf(v); if (col) cell.fill = xlFill('FF' + col.slice(1)); }
        if (isTotal) cell.fill = xlFill('FFDDEBF7');
      });
    });

    (sh.merges || []).forEach(m => ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1));
    if (hdr >= 0 && aoa.length > hdr + 1) {
      ws.autoFilter = { from: { row: hdr + 1, column: 1 }, to: { row: aoa.length, column: ncol } };
    }
  });

  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = fileName; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

// Xuất một bảng trên màn hình ra Excel có định dạng
// Dựng một sheet từ bảng trên màn hình (ô gộp, ô nhập, tiêu đề như bảng Excel tổng)
function buildTableSheet(tableId, sheetName) {
  const t = $(tableId);
  if (!t) return null;
  const label = sheetName.replace(/_/g, ' ');
  const cellText = c => { const f = c.querySelector('input, select, textarea'); return f ? f.value : c.innerText.trim(); };
  const toCell = x => (/^-?\d+(\.\d+)?$/.test(x) ? Number(x) : x);

  const grid = [], merges = [];
  [...t.querySelectorAll('tr')].forEach((tr, r) => {
    grid[r] = grid[r] || [];
    let c = 0;
    [...tr.children].forEach(cell => {
      while (grid[r][c] !== undefined) c++;
      const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
      const val = toCell(cellText(cell));
      for (let dr = 0; dr < rs; dr++) {
        grid[r + dr] = grid[r + dr] || [];
        for (let dc = 0; dc < cs; dc++) grid[r + dr][c + dc] = (dr === 0 && dc === 0) ? val : '';
      }
      if (rs > 1 || cs > 1) merges.push({ r1: r, c1: c, r2: r + rs - 1, c2: c + cs - 1 });
      c += cs;
    });
  });
  const ncol = Math.max(1, ...grid.map(row => row.length));
  const body = grid.map(row => Array.from({ length: ncol }, (_, c) => (row[c] === undefined ? '' : row[c])));

  const OFF = 2;
  const aoa = [[`${APP_CONFIG.schoolName} — ${label}`], [`Năm học ${APP_CONFIG.schoolYear}`], ...body];
  const nHead = t.tHead ? t.tHead.rows.length : 0;
  const hdr = nHead > 0 ? OFF + nHead - 1 : xlDetectHeader(aoa);
  const hdrFrom = nHead > 0 ? OFF : undefined;
  return {
    name: sheetName.slice(0, 31), aoa, hdr, hdrFrom,
    merges: merges.map(m => ({ r1: m.r1 + OFF, c1: m.c1, r2: m.r2 + OFF, c2: m.c2 }))
  };
}

// Xuất một bảng riêng lẻ
async function exportTable(tableId, sheetName) {
  const sh = buildTableSheet(tableId, sheetName);
  if (!sh) return;
  await saveStyledWorkbook([sh], `${sheetName}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

// Xuất nhiều bảng (ví dụ bảng chính + bảng thống kê) vào cùng một file, mỗi bảng một sheet
async function exportTables(tableIds, sheetNames) {
  const sheets = tableIds.map((id, k) => buildTableSheet(id, sheetNames[k])).filter(Boolean);
  if (!sheets.length) return;
  await saveStyledWorkbook(sheets, `${sheetNames[0]}_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

async function exportToExcelFile() {
  const sheets = [];
  const add = (name, aoa, widths, opts) => sheets.push({ name: name.slice(0, 31), aoa, widths, ...(opts || {}) });
  const weeks = Core.getWeeks(DB);
  const r2 = Core.round2, blank = v => (v === null || v === undefined) ? '' : r2(v);

  // NhatKy_ViPham (cùng bố cục file Excel gốc: tiêu đề dòng 3, dữ liệu từ dòng 4)
  // Sắp xếp theo ngày vi phạm mới nhất → cũ nhất; cùng ngày thì dòng ghi sau lên trước.
  // Cột "Thứ tự nhập" giữ thứ tự ghi gốc để khi nạp lại file, dữ liệu vẫn đúng thứ tự cũ.
  const nkExport = DB.nhatKy.map((r, i) => ({ r, i }))
    .sort((a, b) => (b.r.ngay > a.r.ngay ? 1 : b.r.ngay < a.r.ngay ? -1 : b.i - a.i));
  const cm = colorMaps();
  add('NhatKy_ViPham', [[''], ['Hướng dẫn: chọn Lớp → chọn học sinh → chọn Lỗi vi phạm (điểm trừ lấy theo DM_Loi).'],
    ['STT', 'Ngày vi phạm', 'Lớp', 'Họ và tên', 'Ngày sinh', 'Lỗi vi phạm', 'Điểm trừ', 'Ghi chú', 'Thứ tự nhập']]
    .concat(nkExport.map((x, k) => [k + 1, xlDateObj(x.r.ngay), x.r.lop, x.r.hoTen, x.r.ngaySinh, x.r.loi, x.r.diemTru, x.r.ghiChu, x.i + 1])), [6, 12, 8, 26, 12, 40, 9, 30, 12], {
    fixedWidths: true,
    colFill: { 2: v => cm.lop(v), 5: v => cm.loi(v).bg },
    colFont: {
      1: { bold: true, color: { argb: 'FF0D47A1' } },                 // Ngày: xanh đậm
      2: { bold: true, color: { argb: 'FF111111' } },                 // Lớp: chữ đậm
      3: { bold: true, color: { argb: 'FF1F6FEB' } },                 // Họ tên: xanh 1F6FEB
      4: { color: { argb: 'FF000000' } },                             // Ngày sinh: đen
      5: v => ({ bold: true, color: { argb: 'FF' + cm.loi(v).fg.slice(1) } }),   // Lỗi: cùng tông nền
      6: { bold: true, color: { argb: 'FFC62828' } },                 // Điểm trừ: đỏ đậm
      7: { bold: true, color: { argb: 'FF7B1FA2' } },                 // Ghi chú: tím đậm
      8: { color: { argb: 'FF888888' } }                              // Thứ tự nhập: xám
    }
  });
  add('DS_HocSinh', [['STT', 'Lớp', 'Họ và tên', 'Ngày sinh', 'Giới tính', 'SĐT liên hệ']].concat(DB.dsHocSinh.map(h => [h.stt, h.lop, h.hoTen, h.ngaySinh, h.gioiTinh, h.sdt])), [6, 8, 28, 12, 10, 14]);
  add('DM_Loi', [['LỖI VI PHẠM', 'ĐIỂM TRỪ', 'GHI CHÚ']].concat(DB.dmLoi.map(l => [l.tenLoi, l.diemTru, l.ghiChu])), [44, 10, 40]);

  // DiemSoDauBai_Tuan (dòng 4 = thứ Hai, dòng 5 = Chủ nhật, dữ liệu từ dòng 6)
  add('DiemSoDauBai_Tuan', [['ĐIỂM SỔ ĐẦU BÀI THEO TUẦN'], [''], ['STT', 'LỚP'].concat(weeks.map(w => 'Tuần ' + w.t)),
    ['', ''].concat(weeks.map(w => fmtVN(w.from))), ['', ''].concat(weeks.map(w => fmtVN(w.to)))]
    .concat(DB.diemSoDauBai.map((r, i) => [i + 1, r.lop].concat(weeks.map(w => r.scores[String(w.t)] === undefined ? '' : r.scores[String(w.t)])))));
  const dt = Core.diemTuanMatrix(DB);
  add('DiemTuan', [['ĐIỂM THI ĐUA TỪNG TUẦN = ĐIỂM SỔ ĐẦU BÀI TUẦN − ĐIỂM TRỪ TUẦN'], [''], ['STT', 'LỚP'].concat(weeks.map(w => 'Tuần ' + w.t)),
    ['', ''].concat(weeks.map(w => fmtVN(w.from))), ['', ''].concat(weeks.map(w => fmtVN(w.to)))]
    .concat(DB.diemSoDauBai.map((r, i) => [i + 1, r.lop].concat(dt[r.lop].map(blank)))));

  // Bang_ThiDua
  const btd = Core.bangThiDua(DB, $('btdFrom').value, $('btdTo').value);
  add('Bang_ThiDua', [['BẢNG THEO DÕI THI ĐUA'], ['Từ ngày:', fmtVN($('btdFrom').value), 'Đến ngày:', fmtVN($('btdTo').value), 'Số tuần tính:', btd.soTuan],
    ['STT', 'LỚP', 'ĐIỂM SĐB (TB)'].concat(DB.dmLoi.map(l => `${l.tenLoi} (-${l.diemTru}đ)`), ['TỔNG TRỪ', 'TỔNG ĐIỂM', 'XẾP HẠNG'])]
    .concat(btd.rows.map((r, i) => [i + 1, r.lop, r2(r.sdb)].concat(r.byLoi, [r.tongTru, r2(r.tong), r.hang]))));

  // TongHop_ThiDua
  const th = Core.tongHopThiDua(DB);
  const thHead = Core.MONTHS.map(m => 'Tháng ' + m).concat(['HỌC KỲ I', 'HỌC KỲ II', 'CẢ NĂM']);
  add('TongHop_ThiDua', [['TỔNG HỢP THI ĐUA THEO THÁNG – HỌC KỲ – NĂM HỌC'], ['Năm học bắt đầu:', DB.config.namHoc],
    ['STT', 'LỚP', 'NHÓM LỚP'].concat(thHead, thHead.map(h => 'Hạng ' + h), thHead.map(h => 'Hạng nhóm ' + h))]
    .concat(th.rows.map((r, i) => [i + 1, r.lop, r.nhom].concat(th.keys.map(k => blank(typeof k === 'number' ? r.m[k] : r[k])), th.keys.map(k => r.hang[k]), th.keys.map(k => r.hangNhom[k])))));

  // BangThiDua_TuanThang (kỳ đang chọn)
  const v = $('ttKy').value || 'm11', tt = Core.bangTuanThang(DB, v[0] === 'w' ? 'tuan' : 'thang', Number(v.slice(1)));
  add('BangThiDua_TuanThang', [['TỔNG HỢP THI ĐUA'], ['Kỳ:', v[0] === 'w' ? 'Tuần ' + v.slice(1) : 'Tháng ' + v.slice(1), fmtVN(tt.kyFrom) + ' - ' + fmtVN(tt.kyTo)], ['LỚP', 'ĐIỂM', 'XẾP HẠNG (trong nhóm)', 'NHÓM']]
    .concat(tt.items.map(it => [it.lop, blank(it.v), it.hang, it.g === 1 ? 'Đồng chất lượng' : 'Thường'])));

  // Theo lớp / theo HS
  const tl = Core.tongHopTheoLop(DB, $('tlFrom').value, $('tlTo').value, $('tlLoi').value);
  // Hai bảng cạnh nhau (trái | cách 1 cột | phải), mỗi bên có dòng TỔNG CỘNG ngay sau dữ liệu của bên đó
  const sideBySide = (left, leftTot, right, rightTot) => {
    const lw = left.length ? left[0].length : leftTot.length, rw = right.length ? right[0].length : rightTot.length;
    const nL = left.length + (leftTot ? 1 : 0), nR = right.length + (rightTot ? 1 : 0);
    return Array.from({ length: Math.max(nL, nR) }, (_, k) => {
      const l = k < left.length ? left[k] : (leftTot && k === left.length ? leftTot : Array(lw).fill(''));
      const r = k < right.length ? right[k] : (rightTot && k === right.length ? rightTot : Array(rw).fill(''));
      return [...l, '', ...r];
    });
  };
  const tlBody = sideBySide(
    tl.lops.map(x => [x.lop, x.tru, x.luot]),
    ['TỔNG CỘNG', tl.lops.reduce((a, x) => a + x.tru, 0), tl.lops.reduce((a, x) => a + x.luot, 0)],
    tl.stats.map(x => [x.loi, x.luot, x.hs, x.tru]),
    ['TỔNG CỘNG', tl.tong.luot, tl.tong.hs, tl.tong.tru]);
  add('TongHop_TheoLop', [['TỔNG HỢP ĐIỂM TRỪ THEO LỚP'], ['Từ ngày:', fmtVN($('tlFrom').value), 'Đến ngày:', fmtVN($('tlTo').value), 'Lỗi:', $('tlLoi').value],
    ['Lớp', 'Tổng điểm trừ', 'Số lượt vi phạm', '', 'Lỗi vi phạm', 'Số lượt', 'Số HS vi phạm', 'Tổng điểm trừ']].concat(tlBody));
  const lopSel = $('thsLop').value || 'Tất cả', ths = Core.tongHopTheoHS(DB, lopSel, $('thsFrom').value, $('thsTo').value, $('thsLoi').value);
  // Bảng học sinh (bên trái) và bảng thống kê theo từng lỗi (bên phải), giống màn hình
  const thsBody = sideBySide(
    ths.list.map(x => [x.lop, x.hoTen, x.ngaySinh, x.tru, x.luot]),
    ['TỔNG CỘNG', '', '', ths.list.reduce((a, x) => a + x.tru, 0), ths.list.reduce((a, x) => a + x.luot, 0)],
    ths.stats.map(x => [x.loi, x.luot, x.hs, x.tru]),
    ['TỔNG CỘNG', ths.tong.luot, ths.tong.hs, ths.tong.tru]);
  add('TongHop_TheoHS', [['TỔNG HỢP VI PHẠM THEO HỌC SINH'], ['Lớp:', lopSel, 'Từ:', fmtVN($('thsFrom').value), 'Đến:', fmtVN($('thsTo').value), 'Lỗi:', $('thsLoi').value],
    ['Lớp', 'Họ và tên', 'Ngày sinh', 'Tổng điểm trừ', 'Số lượt vi phạm', '', 'Lỗi vi phạm', 'Số lượt', 'Số HS vi phạm', 'Tổng điểm trừ']]
    .concat(thsBody), [8, 26, 12, 14, 14, 3, 40, 10, 14, 14]);

  // GVCN
  const gv = Core.thiDuaGVCN(DB, $('gvFrom').value, $('gvTo').value);
  add('TINH_DIEM_THI_DUA_GIAO_VIEN', [['TRƯỜNG THPT MỸ ĐỨC C'], ['TỔNG HỢP THI ĐUA GIÁO VIÊN CHỦ NHIỆM'], ['Từ ngày:', fmtVN($('gvFrom').value), 'Đến ngày:', fmtVN($('gvTo').value)],
    ['STT', 'HỌ VÀ TÊN', 'CHỦ NHIỆM LỚP'].concat(Array.from({ length: 20 }, (_, i) => 'TC' + (i + 1)), ['MÔ TẢ', 'ĐIỂM THƯỞNG', 'TỔNG ĐIỂM', 'XẾP LOẠI'])]
    .concat(gv.rows.map(r => [r.stt, r.hoTen, r.lop].concat(Array.from({ length: 20 }, (_, i) => r.tc[i + 1]), [r.moTa, r.thuong, r.tong, r.xepLoai]))));

  // Xếp hạng
  const xhs = Core.xepHangHS(DB, $('xhsFrom').value, $('xhsTo').value, $('xhsLop').value || 'Tất cả', $('xhsLoi').value);
  add('XepHang_HS_TheoLoi', [['XẾP HẠNG HỌC SINH VI PHẠM THEO LỖI'], ['Lỗi:', $('xhsLoi').value, 'Lớp:', $('xhsLop').value, 'Từ:', fmtVN($('xhsFrom').value), 'Đến:', fmtVN($('xhsTo').value)], ['Hạng', 'Lớp', 'Họ và tên', 'Ngày sinh', 'Số lượt vi phạm', 'Tổng điểm trừ', 'Ghi chú']]
    .concat(xhs.list.map(h => [h.hang, h.lop, h.hoTen, h.ngaySinh, h.luot, h.tru, h.trung ? 'Trùng cả tên và ngày sinh' : ''])));
  const xhl = Core.xepHangLop(DB, $('xhlFrom').value, $('xhlTo').value, $('xhlLoi').value, $('xhlKhoi').value || 'Tất cả');
  add('XepHang_Lop_TheoLoi', [['XẾP HẠNG LỚP VI PHẠM THEO LỖI'], ['Lỗi:', $('xhlLoi').value, 'Khối:', $('xhlKhoi').value, 'Từ:', fmtVN($('xhlFrom').value), 'Đến:', fmtVN($('xhlTo').value)], ['Hạng', 'Lớp', 'Sĩ số', 'Số lượt vi phạm', 'Tổng điểm trừ', 'Lượt / 100 HS']]
    .concat(xhl.list.map(l => [l.hang, l.lop, l.siSo, l.luot, l.tru, l.tl === null ? '' : Math.round(l.tl * 10) / 10])));

  try {
    const removedNK = await fetchDeletedNK();
    add('NK_Da_Xoa', [['Thời gian xóa', 'Người xóa', 'Ngày VP', 'Lớp', 'Họ và tên', 'Ngày sinh', 'Lỗi', 'Điểm trừ', 'Ghi chú', 'Lý do xóa'],
      ...removedNK.map(r => [new Date(r.thoi_gian).toLocaleString('vi-VN'), r.nguoi_xoa || '', r.ngay || '', r.lop || '', r.ho_ten || '', r.ngay_sinh || '', r.loi || '', r.diem_tru, r.ghi_chu || '', r.ly_do])],
      [20, 28, 12, 8, 24, 12, 36, 10, 24, 50]);
  } catch (e) { console.warn('Không xuất được lịch sử lượt đã xóa:', e); }
  try {
    const removed = await fetchDeletedHS();
    add('HS_Da_Xoa', [['Thời gian xóa', 'Người xóa', 'Lớp', 'Họ và tên', 'Ngày sinh', 'Giới tính', 'SĐT', 'Số lượt VP', 'Lý do xóa'],
      ...removed.map(r => [new Date(r.thoi_gian).toLocaleString('vi-VN'), r.nguoi_xoa || '', r.lop, r.ho_ten, r.ngay_sinh || '', r.gioi_tinh || '', r.sdt || '', r.so_luot_vi_pham, r.ly_do])],
      [20, 28, 8, 24, 12, 10, 14, 12, 50]);
  } catch (e) { console.warn('Không xuất được lịch sử xóa học sinh:', e); }
  try {
    const edited = await fetchEditedNK();
    add('Nhat_ky_da_sua', [['Thời gian sửa', 'Người sửa', 'Lớp', 'Họ và tên', 'Nội dung đã đổi (trước → sau)'],
      ...edited.map(r => [new Date(r.thoi_gian).toLocaleString('vi-VN'), r.nguoi_sua || '', r.lop_moi || r.lop_cu || '', r.ho_ten_moi || r.ho_ten_cu || '',
        nkSuaChanges(r).map(c => `${c.label}: ${c.cu} → ${c.moi}`).join(' | ')])],
      [20, 28, 8, 24, 80]);
  } catch (e) { console.warn('Không xuất được lịch sử sửa:', e); }
  await saveStyledWorkbook(sheets, `SO_THI_DUA_XUAT_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

// ---- Nhập từ file Excel (đúng bố cục file SO_THI_DUA gốc hoặc file do web xuất) ----
function xlDate(v) {   // → 'YYYY-MM-DD' | ''
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  const s = String(v).trim(), m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : '';
}
// 'YYYY-MM-DD' → ngày thật của Excel (theo UTC để không lệch múi giờ)
const xlDateObj = s => { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(s || '')); return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : (s || ''); };
const xlDob = v => { const d = xlDate(v); return d ? Core.fmtVN(d) : (v == null ? '' : String(v).trim()); };
const colIndex = (hdr, name) => hdr.findIndex(c => c !== null && Core.norm(c) === Core.norm(name));
function findHeader(aoa, name, maxRows = 12) { for (let r = 0; r < Math.min(aoa.length, maxRows); r++) if (aoa[r] && aoa[r].some(c => c !== null && Core.norm(c) === Core.norm(name))) return r; return -1; }

function importFromExcelFile(e) {
  const file = e.target.files[0]; if (!file) return;
  if (!isAdmin()) return alert('Chỉ ADMIN được nạp dữ liệu từ Excel.');
  const reader = new FileReader();
  reader.onload = function (evt) {
    try {
      const wb = XLSX.read(new Uint8Array(evt.target.result), { type: 'array' });
      const aoaOf = n => wb.Sheets[n] ? XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }) : null;
      const log = [];
      let a;

      if ((a = aoaOf('DM_Loi'))) {
        const h = findHeader(a, 'LỖI VI PHẠM');
        if (h >= 0) { const list = []; for (let r = h + 1; r < a.length; r++) { const row = a[r]; if (row && row[0] && typeof row[1] === 'number') list.push({ tenLoi: String(row[0]).trim(), diemTru: row[1], ghiChu: row[2] || '' }); }
          if (list.length) { DB.dmLoi = list; log.push(`${list.length} loại lỗi`); } }
      }
      if ((a = aoaOf('DS_HocSinh'))) {
        const h = findHeader(a, 'Họ và tên');
        if (h >= 0) { const H = a[h], ic = { lop: colIndex(H, 'Lớp'), ten: colIndex(H, 'Họ và tên'), ns: colIndex(H, 'Ngày sinh'), gt: colIndex(H, 'Giới tính'), sdt: colIndex(H, 'SĐT liên hệ') };
          const list = []; for (let r = h + 1; r < a.length; r++) { const row = a[r]; if (row && row[ic.ten]) list.push({ stt: list.length + 1, lop: String(row[ic.lop]).trim(), hoTen: String(row[ic.ten]).trim(), ngaySinh: xlDob(row[ic.ns]), gioiTinh: row[ic.gt] || '', sdt: row[ic.sdt] == null ? '' : String(row[ic.sdt]).replace(/^(\d{9})$/, '0$1') }); }
          if (list.length) { DB.dsHocSinh = list; log.push(`${list.length} học sinh`); } }
      }
      if ((a = aoaOf('TongHop_ThiDua'))) {
        const h = findHeader(a, 'NHÓM LỚP');
        if (h >= 0) { const H = a[h], ic = colIndex(H, 'LỚP'), ig = colIndex(H, 'NHÓM LỚP'), nh = {};
          for (let r = h + 1; r < a.length; r++) { const row = a[r]; if (row && row[ic] && row[ig] && /^\d{2}/.test(String(row[ic]))) nh[String(row[ic]).trim()] = String(row[ig]).trim(); }
          if (Object.keys(nh).length) { DB.nhomLop = nh; log.push(`${Object.keys(nh).length} lớp (nhóm lớp)`); }
          const yr = a[1] && a[1][2]; if (typeof yr === 'number' && yr > 2000) DB.config.namHoc = yr; }
      }
      if ((a = aoaOf('DiemSoDauBai_Tuan'))) {
        const h = findHeader(a, 'LỚP');
        if (h >= 0) { const d = xlDate(a[h + 1] && a[h + 1][2]); if (d) DB.config.tuanDauThu2 = d;
          const list = []; for (let r = h + 3; r < a.length; r++) { const row = a[r]; if (!row || !row[1] || !/^\d{2}/.test(String(row[1]))) continue;
            const sc = {}; for (let t = 1; t <= 38; t++) { const v = row[1 + t]; if (typeof v === 'number') sc[String(t)] = v; } list.push({ lop: String(row[1]).trim(), scores: sc }); }
          if (list.length) { DB.diemSoDauBai = list; log.push(`điểm sổ đầu bài ${list.length} lớp`); } }
      }
      if ((a = aoaOf('NhatKy_ViPham'))) {
        const h = findHeader(a, 'Họ và tên');
        if (h >= 0) { const H = a[h], ic = { ngay: colIndex(H, 'Ngày vi phạm'), lop: colIndex(H, 'Lớp'), ten: colIndex(H, 'Họ và tên'), ns: colIndex(H, 'Ngày sinh'), loi: colIndex(H, 'Lỗi vi phạm'), diem: colIndex(H, 'Điểm trừ'), gc: colIndex(H, 'Ghi chú'), tt: colIndex(H, 'Thứ tự nhập') };
          const list = []; for (let r = h + 1; r < a.length; r++) { const row = a[r]; if (!row || !row[ic.ten] || !row[ic.ngay]) continue;
            list.push({ _tt: ic.tt >= 0 && typeof row[ic.tt] === 'number' ? row[ic.tt] : list.length + 1, id: list.length + 1, ngay: xlDate(row[ic.ngay]), lop: String(row[ic.lop] || '').trim(), hoTen: String(row[ic.ten]).trim(), ngaySinh: xlDob(row[ic.ns]), loi: String(row[ic.loi] || '').trim(), diemTru: typeof row[ic.diem] === 'number' ? row[ic.diem] : '', ghiChu: row[ic.gc] || '' }); }
          if (ic.tt >= 0) list.sort((a, b) => a._tt - b._tt);
          list.forEach(x => delete x._tt);
          DB.nhatKy = list; log.push(`${list.length} dòng nhật ký`); }
      }
      if ((a = aoaOf('TINH_DIEM_THI_DUA_GIAO_VIEN'))) {
        const h = findHeader(a, 'HỌ VÀ TÊN', 8);
        if (h >= 0) { const list = []; for (let r = h + 1; r < a.length; r++) { const row = a[r]; if (!row || !row[1] || !/^\d{2}/.test(String(row[2] || ''))) continue;
            const tcTay = {}; [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 18, 19, 20].forEach(t => { if (typeof row[2 + t] === 'number') tcTay[t] = row[2 + t]; });
            list.push({ hoTen: String(row[1]).trim(), lop: String(row[2]).trim(), tcTay, thuong: typeof row[24] === 'number' ? row[24] : 0 }); }
          if (list.length) { DB.gvcn = list; log.push(`${list.length} GVCN`); }
          const k1 = xlDate(a[0] && a[0][10]), k2 = xlDate(a[1] && a[1][10]); if (k1 && k2) { DB.gvCfg.tuNgay = k1; DB.gvCfg.denNgay = k2; }
          const ng = DB.gvCfg.nguong, thr = c => [0, 1, 2].map(i => a[i] && a[i][c]);
          const map = { TC14: 29, TC15: 30, TC16: 31, TC13: 32, TC17: 36, TC12: 38 };
          Object.keys(map).forEach(k => { const v = thr(map[k]); if (v.every(x => typeof x === 'number')) ng[k] = v; }); }
      }
      ensureDB(); saveStorage();
      $('gvFrom').value = DB.gvCfg.tuNgay; $('gvTo').value = DB.gvCfg.denNgay; $('cfgTuan1').value = DB.config.tuanDauThu2; $('cfgNamHoc').value = DB.config.namHoc;
      initFormDropdowns(); renderAll();
      alert(log.length ? 'Đã nạp từ Excel: ' + log.join(', ') + '.' : 'Không tìm thấy sheet nào đúng định dạng (NhatKy_ViPham, DS_HocSinh, DM_Loi, DiemSoDauBai_Tuan, TongHop_ThiDua, TINH_DIEM_THI_DUA_GIAO_VIEN).');
    } catch (err) { alert('Không đọc được file Excel: ' + err.message); }
    e.target.value = '';
  };
  reader.readAsArrayBuffer(file);
}

// =========================================================================
// SAO LƯU / ĐỒNG BỘ GITHUB
// =========================================================================
function downloadBackupJSON() {
  const blob = new Blob([JSON.stringify(DB, null, 2)], { type: 'application/json' });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `backup_so_thi_dua_${new Date().toISOString().slice(0, 10)}.json`; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
function applyLoadedDB(obj) {
  if (!obj || !Array.isArray(obj.nhatKy) || !obj.nhomLop) throw new Error('File không đúng định dạng sao lưu của Sổ thi đua.');
  DB = obj; ensureDB(); saveStorage();
  $('gvFrom').value = DB.gvCfg.tuNgay; $('gvTo').value = DB.gvCfg.denNgay; $('cfgTuan1').value = DB.config.tuanDauThu2; $('cfgNamHoc').value = DB.config.namHoc;
  initFormDropdowns(); renderAll();
}
function restoreBackupJSON(e) {
  const f = e.target.files[0]; if (!f || !isAdmin()) return;
  if (!confirm('Khôi phục sẽ GHI ĐÈ toàn bộ dữ liệu hiện tại. Tiếp tục?')) return;
  const rd = new FileReader();
  rd.onload = () => { try { applyLoadedDB(JSON.parse(rd.result)); alert('Đã khôi phục dữ liệu.'); } catch (err) { alert('Lỗi: ' + err.message); } e.target.value = ''; };
  rd.readAsText(f);
}
function resetToExcelData() {
  if (!isAdmin() || !confirm('Đặt lại TOÀN BỘ dữ liệu về bản gốc trích từ file Excel (mất mọi thay đổi đã nhập trên trình duyệt này)?')) return;
  const keepGV = DB.gvcn;   // danh sách GVCN không có trong bản gốc → giữ nguyên
  DB = clone(INITIAL_EXCEL_DATA); DB.gvcn = keepGV; ensureDB(); saveStorage(); initFormDropdowns(); renderAll();
}
const ghHeaders = token => ({ Authorization: `token ${token}`, Accept: 'application/vnd.github+json' });
async function syncToGitHubRepo() {
  const token = $('ghToken').value.trim(), repo = $('ghRepo').value.trim(), path = 'backup_so_thi_dua.json';
  if (!isAdmin()) return alert('Chỉ ADMIN được đồng bộ.');
  if (!token || !repo) return alert('Vui lòng nhập GitHub Token và tên Repository (vd: tenban/so-thi-dua)!');
  const apiUrl = `https://api.github.com/repos/${repo}/contents/${path}`;
  const content = btoa(unescape(encodeURIComponent(JSON.stringify(DB, null, 2))));
  try {
    let sha = null;
    const g = await fetch(apiUrl, { headers: ghHeaders(token) });
    if (g.ok) sha = (await g.json()).sha;
    const p = await fetch(apiUrl, { method: 'PUT', headers: Object.assign({ 'Content-Type': 'application/json' }, ghHeaders(token)),
      body: JSON.stringify(Object.assign({ message: `Cập nhật dữ liệu Sổ Thi Đua (${new Date().toLocaleString('vi-VN')})`, content }, sha ? { sha } : {})) });
    alert(p.ok ? '✅ Đã đồng bộ toàn bộ dữ liệu lên GitHub thành công!' : '❌ Lỗi đồng bộ GitHub. Kiểm tra lại Token hoặc quyền ghi Repo.');
  } catch (err) { alert('❌ Lỗi kết nối GitHub: ' + err.message); }
}
async function pullFromGitHubRepo() {
  const token = $('ghToken').value.trim(), repo = $('ghRepo').value.trim();
  if (!isAdmin()) return alert('Chỉ ADMIN được đồng bộ.');
  if (!token || !repo) return alert('Vui lòng nhập GitHub Token và tên Repository!');
  if (!confirm('Tải dữ liệu từ GitHub sẽ GHI ĐÈ dữ liệu hiện có trên máy này. Tiếp tục?')) return;
  try {
    const g = await fetch(`https://api.github.com/repos/${repo}/contents/backup_so_thi_dua.json`, { headers: ghHeaders(token) });
    if (!g.ok) return alert('❌ Không tìm thấy backup_so_thi_dua.json trong repo (hãy "Đẩy dữ liệu lên" trước).');
    const j = await g.json();
    applyLoadedDB(JSON.parse(decodeURIComponent(escape(atob(j.content.replace(/\n/g, ''))))));
    alert('✅ Đã tải dữ liệu từ GitHub.');
  } catch (err) { alert('❌ Lỗi: ' + err.message); }
}

function switchTab(id, btn) {
  document.querySelectorAll('#mainNav .nav-link, #mainNav .dropdown-item').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  const group = btn.closest('.dropdown');
  if (group) group.querySelector('.dropdown-toggle').classList.add('active');
  document.querySelectorAll('.tab-pane-custom').forEach(p => p.classList.add('d-none'));
  $(id).classList.remove('d-none');
  if (id === 'tabNK') fitNKTable();
}

// =========================================================================
// HƯỚNG DẪN (tương ứng sheet HuongDan trong Excel)
// =========================================================================
function huongDanHTML() {
  return `<h6 class="fw-bold text-primary">HƯỚNG DẪN SỬ DỤNG</h6>
  <ol>
    <li><b>Nhật ký vi phạm (tab 1):</b> chọn Ngày → Lớp → Học sinh (ngày sinh tự điền; lớp có 2 bạn trùng tên thì chọn theo ngày sinh trong ngoặc) → Lỗi (điểm trừ tự lấy theo danh mục lỗi, có thể chỉnh). Mỗi lần ghi nhận 1 lỗi; vi phạm nhiều lỗi thì ghi thêm dòng. ADMIN sửa/xóa được mọi dòng; tài khoản NHAP_LIEU chỉ sửa/xóa được dòng <b>do NHAP_LIEU nhập trong vòng 48 giờ</b> (của bất kỳ tài khoản NHAP_LIEU nào), <b>không</b> đụng được dòng do ADMIN nhập (xóa vẫn phải nhập lý do).</li>
    <li><b>Bảng thi đua (tab 2):</b> chọn khoảng ngày. Các cột điểm trừ tự cộng theo loại lỗi; <b>Tổng điểm = trung bình điểm các tuần</b> trong khoảng (tuần tính theo ngày thứ Hai). Đặt đúng 1 tuần để xem chi tiết lỗi của tuần đó.</li>
    <li><b>Thi đua tuần/tháng 2 khối (tab 3):</b> chọn Tuần 1…38 hoặc Tháng 9…5 → bảng chia "Đồng chất lượng" và "Thường", xếp từ cao xuống thấp, có hạng trong nhóm. Đổi nhóm của lớp ở tab 5.</li>
    <li><b>Sổ đầu bài & điểm tuần (tab 4):</b> cuối mỗi tuần nhập điểm sổ đầu bài từng lớp (theo tuần hoặc bảng 38 tuần). <b>Điểm tuần = Điểm sổ đầu bài − Điểm trừ trong tuần.</b> Tuần chưa nhập thì không tính vào trung bình. Chỉ cần đặt ngày thứ Hai của Tuần 1. Tài khoản NHAP_LIEU chỉ sửa/xóa được điểm <b>do NHAP_LIEU nhập trong 48 giờ</b>; ô do ADMIN nhập hoặc quá 48 giờ bị khóa (ô xám, rê chuột để xem lý do).</li>
    <li><b>Tổng hợp tháng/HK/năm (tab 5):</b> Điểm tháng = TB các tuần trong tháng; HK I = TB T9–T1; HK II = TB T2–T5; Cả năm = TB (HK I, HK II). Có xếp hạng toàn trường và xếp hạng theo nhóm lớp (đồng hạng khi bằng điểm).</li>
    <li><b>Thi đua GVCN (tab 6):</b> TC12→TC17 tự tính từ nhật ký vi phạm của lớp chủ nhiệm trong đợt (sửa 2 ô ngày để đổi đợt; nút "Ngưỡng điểm" để đổi ngưỡng). TC1→TC11, TC18→TC20 và điểm thưởng do bộ phận phụ trách chấm (mặc định 5đ). Xếp loại: ≥90 A; ≥70 B; ≥50 C; còn lại "Không xét".</li>
    <li><b>Tổng hợp theo lớp / theo học sinh (tab 7, 8):</b> lọc theo khoảng ngày và theo lỗi; có bảng thống kê từng lỗi (số lượt, số học sinh vi phạm, điểm trừ). "Số học sinh vi phạm" đếm số người khác nhau theo Lớp + Họ tên + Ngày sinh.</li>
    <li><b>Xếp hạng học sinh & lớp (tab 9):</b> chọn Lỗi (hoặc tất cả), Lớp/Khối, khoảng ngày. Xếp theo số lượt; bằng lượt thì theo tổng điểm trừ; hạng 1–3 được tô màu. Dòng "Lớp 10A1…" (lỗi chung của cả lớp) không đưa vào xếp hạng học sinh. Dòng nhật ký của học sinh trùng tên chưa có ngày sinh sẽ chưa được tính cho ai — có cảnh báo ở tab 1 và tab 9.</li>
    <li><b>DS học sinh & lỗi (tab 10):</b> ADMIN thêm/sửa/xóa học sinh, thêm lớp mới, sửa tên lỗi/điểm trừ/ghi chú, thêm lỗi. Các bảng khác tự cập nhật.</li>
    <li><b>Xuất / Nạp Excel:</b> "Xuất Excel" tạo file nhiều sheet giống file gốc (giá trị đã tính). "Nạp Excel" (ADMIN) đọc file có cùng bố cục file SO_THI_DUA gốc để cập nhật nhật ký, học sinh, lỗi, sổ đầu bài, nhóm lớp, GVCN. Mỗi bảng có nút "Xuất bảng" và nút In.</li>
  </ol>
  <div class="hint">Phân quyền: ADMIN (toàn quyền) • NHAP_LIEU (ghi vi phạm, nhập điểm sổ đầu bài, sửa/xóa dòng vi phạm và điểm sổ đầu bài do NHAP_LIEU nhập trong 48 giờ, không đụng được dữ liệu của ADMIN; sửa tên GVCN, điểm nhập tay và điểm thưởng ở tab 6) • XEM_BAO_CAO (chỉ xem).</div>`;
}

// ===== IN TỪNG BẢNG (chỉ bảng, giữ màu nền và định dạng) =====
function printTable(tableId, title) {
  const t = $(tableId);
  if (!t) return;
  const clone = t.cloneNode(true);
  clone.querySelectorAll('.no-print').forEach(e => e.remove());        // bỏ cột nút sửa/xóa
  clone.querySelectorAll('.sticky-top').forEach(e => e.classList.remove('sticky-top'));
  const head = [...document.querySelectorAll('head link[rel="stylesheet"], head style')].map(e => e.outerHTML).join('\n');
  const w = window.open('', '_blank');
  if (!w) return alert('Trình duyệt đang chặn cửa sổ in. Hãy cho phép cửa sổ bật lên cho trang này.');
  w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>${esc(title)}</title>${head}
    <style>
      @page { size: A4 landscape; margin: 10mm; }
      * { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
      body { background: #fff; padding: 8px; }
      h3 { font-size: 15px; font-weight: 700; color: #1a237e; margin: 0 0 8px; }
      table { font-size: 11px; }
      .table-responsive { overflow: visible !important; }
    </style></head><body>
    <h3>${esc(title)} — ${esc(APP_CONFIG.schoolName)} — Năm học ${esc(APP_CONFIG.schoolYear)}</h3>
    ${clone.outerHTML}
    <script>window.onload = function () {
      var t = document.querySelector('table');
      if (t) { var z = Math.min(1, 1000 / t.scrollWidth); if (z < 1) document.body.style.zoom = z; }
      setTimeout(function () { window.print(); }, 300);
    };<\/script>
    </body></html>`);
  w.document.close();
}
