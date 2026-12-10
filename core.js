// =========================================================================
// LÕI TÍNH TOÁN — mô phỏng đúng công thức các sheet trong SO_THI_DUA_30_11.xlsx
// (không đụng tới giao diện, có thể chạy thử bằng Node.js)
// =========================================================================
const Core = (function () {
  const pad = n => String(n).padStart(2, '0');
  const parseISO = s => { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };
  const toISO = d => d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate());
  const addDays = (s, n) => { const d = parseISO(s); d.setUTCDate(d.getUTCDate() + n); return toISO(d); };
  const round2 = x => (x === null || x === undefined || isNaN(x)) ? null : Math.round(Number((x * 100).toPrecision(14))) / 100;   // làm tròn kiểu Excel
  const avg = arr => { const a = arr.filter(v => typeof v === 'number' && !isNaN(v)); return a.length ? a.reduce((s, v) => s + v, 0) / a.length : null; };
  const inRange = (d, from, to) => d && (!from || d >= from) && (!to || d <= to);
  const fmtVN = s => s ? s.split('-').reverse().join('/') : '';

  // Số hạng kiểu RANK() của Excel (đồng hạng, giảm dần). Bỏ qua giá trị rỗng.
  function rankOf(v, list) {
    if (typeof v !== 'number') return '';
    const q = n => Math.round(n * 1e9);   // bỏ sai số dấu phẩy động để đồng hạng đúng như Excel
    return list.filter(x => typeof x === 'number' && q(x) > q(v)).length + 1;
  }

  // ---- Tuần / Tháng ----------------------------------------------------
  function getWeeks(DB) {
    const n = (DB.config && DB.config.soTuan) || 38;
    const start = DB.config.tuanDauThu2;
    const out = [];
    for (let t = 1; t <= n; t++) { const from = addDays(start, 7 * (t - 1)); out.push({ t, from, to: addDays(from, 6) }); }
    return out;
  }
  const MONTHS = [9, 10, 11, 12, 1, 2, 3, 4, 5];
  function monthRange(DB, m) {
    const y = m >= 9 ? DB.config.namHoc : DB.config.namHoc + 1;
    const from = `${y}-${pad(m)}-01`;
    const last = new Date(Date.UTC(y, m, 0)).getUTCDate();
    return { from, to: `${y}-${pad(m)}-${pad(last)}` };
  }

  // ---- Chỉ mục nhật ký --------------------------------------------------
  function dsKeyMap(DB) {            // khóa học sinh: lớp|tên|ngày sinh
    const keys = new Map(); let i = 0;
    DB.dsHocSinh.forEach(h => { const k = hsKey(h); if (!keys.has(k)) keys.set(k, i); i++; });
    return keys;
  }
  const norm = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();   // Excel so khớp không phân biệt hoa/thường
  const hsKey = h => `${norm(h.lop)}|${norm(h.hoTen)}|${norm(h.ngaySinh)}`;
  const nkKey = r => r.ngaySinh ? hsKey(r) : null;
  function dupNoDob(DB) {            // dòng nhật ký của HS trùng tên mà chưa chọn ngày sinh
    const cnt = {};
    DB.dsHocSinh.forEach(h => { const k = h.lop + '|' + h.hoTen; cnt[k] = (cnt[k] || 0) + 1; });
    return DB.nhatKy.filter(r => r.hoTen && !r.ngaySinh && cnt[r.lop + '|' + r.hoTen] > 1);
  }
  const sumPts = rows => rows.reduce((s, r) => s + (r.diemTru || 0), 0);

  // ---- Điểm tuần (sheet DiemTuan) ---------------------------------------
  function diemTuanMatrix(DB) {
    const weeks = getWeeks(DB);
    const byLop = {}; DB.nhatKy.forEach(r => { (byLop[r.lop] = byLop[r.lop] || []).push(r); });
    const res = {};
    DB.diemSoDauBai.forEach(row => {
      const rows = byLop[row.lop] || [];
      const gd = (DB.diemTuanGhiDe && DB.diemTuanGhiDe[row.lop]) || {};
      res[row.lop] = weeks.map(w => {
        if (gd[String(w.t)] !== undefined && gd[String(w.t)] !== null) return gd[String(w.t)];   // điểm tuần gõ tay đè
        const sdb = row.scores[String(w.t)];
        if (sdb === undefined || sdb === null || sdb === '') return null;
        return sdb - sumPts(rows.filter(r => inRange(r.ngay, w.from, w.to)));
      });
    });
    return res;
  }

  // ---- Sheet Bang_ThiDua ------------------------------------------------
  function bangThiDua(DB, from, to) {
    const weeks = getWeeks(DB);
    const act = weeks.filter(w => w.from >= from && w.from <= to);   // tuần tính theo ngày thứ Hai
    const dt = diemTuanMatrix(DB);
    const nk = DB.nhatKy.filter(r => inRange(r.ngay, from, to));
    const rows = Object.keys(DB.nhomLop).map(lop => {
      const sdbRow = DB.diemSoDauBai.find(x => x.lop === lop);
      const sdb = sdbRow ? avg(act.map(w => sdbRow.scores[String(w.t)])) : null;
      const lopNK = nk.filter(r => r.lop === lop);
      const byLoi = DB.dmLoi.map(l => sumPts(lopNK.filter(r => r.loi === l.tenLoi)));
      const tong = (dt[lop] ? avg(act.map(w => dt[lop][w.t - 1])) : null);
      return { lop, nhom: DB.nhomLop[lop], sdb: sdb === null ? 0 : sdb, byLoi, tongTru: byLoi.reduce((a, b) => a + b, 0), tong: tong === null ? 0 : tong };
    });
    const all = rows.map(r => r.tong);
    rows.forEach(r => r.hang = rankOf(r.tong, all));
    return { soTuan: act.length, rows };
  }

  // ---- Sheet TongHop_ThiDua --------------------------------------------
  function tongHopThiDua(DB) {
    const weeks = getWeeks(DB), dt = diemTuanMatrix(DB);
    const rows = Object.keys(DB.nhomLop).map(lop => {
      const m = {};
      MONTHS.forEach(mo => {
        const r = monthRange(DB, mo);
        const ws = weeks.filter(w => w.from >= r.from && w.from <= r.to);
        m[mo] = dt[lop] ? avg(ws.map(w => dt[lop][w.t - 1])) : null;
      });
      const hk1 = avg([9, 10, 11, 12, 1].map(x => m[x]));
      const hk2 = avg([2, 3, 4, 5].map(x => m[x]));
      const nam = avg([hk1, hk2]);
      return { lop, nhom: DB.nhomLop[lop], m, hk1, hk2, nam };
    });
    const keys = [...MONTHS, 'hk1', 'hk2', 'nam'];
    const val = (r, k) => typeof k === 'number' ? r.m[k] : r[k];
    rows.forEach(r => {
      r.hang = {}; r.hangNhom = {};
      keys.forEach(k => {
        const v = val(r, k);
        r.hang[k] = rankOf(v, rows.map(x => val(x, k)));
        r.hangNhom[k] = rankOf(v, rows.filter(x => x.nhom === r.nhom).map(x => val(x, k)));
      });
    });
    return { rows, keys };
  }

  // ---- Sheet BangThiDua_TuanThang --------------------------------------
  // kind: 'tuan' (idx 1..38) hoặc 'thang' (idx là số tháng 9..5)
  function bangTuanThang(DB, kind, idx) {
    const weeks = getWeeks(DB);
    let kyFrom, kyTo, getVal;
    if (kind === 'tuan') {
      const dt = diemTuanMatrix(DB);
      kyFrom = weeks[idx - 1].from; kyTo = weeks[idx - 1].to;
      getVal = lop => dt[lop] ? dt[lop][idx - 1] : null;
    } else {
      const th = tongHopThiDua(DB);
      const r = monthRange(DB, idx); kyFrom = r.from; kyTo = r.to;
      getVal = lop => { const row = th.rows.find(x => x.lop === lop); return row ? row.m[idx] : null; };
    }
    const items = Object.keys(DB.nhomLop).map((lop, i) => ({ lop, i, g: DB.nhomLop[lop] === 'Đồng chất lượng' ? 1 : 2, v: getVal(lop) }));
    items.forEach(it => it.hang = rankOf(it.v, items.filter(x => x.g === it.g).map(x => x.v)));
    items.sort((a, b) => (a.g - b.g) || ((typeof b.v === 'number' ? b.v : -1e99) - (typeof a.v === 'number' ? a.v : -1e99)) || (a.i - b.i));
    return { kyFrom, kyTo, items };
  }

  // ---- Sheet TongHop_TheoLop -------------------------------------------
  function distinctHS(rows) { return new Set(rows.map(nkKey).filter(Boolean)).size; }
  function tongHopTheoLop(DB, from, to, loi) {
    const nk = DB.nhatKy.filter(r => inRange(r.ngay, from, to));
    const sel = loi && loi !== 'Tất cả các lỗi' ? nk.filter(r => r.loi === loi) : nk;
    const lops = Object.keys(DB.nhomLop).map(l => { const rs = sel.filter(r => r.lop === l); return { lop: l, tru: sumPts(rs), luot: rs.length }; });
    const stats = DB.dmLoi.map(l => { const rs = nk.filter(r => r.loi === l.tenLoi); return { loi: l.tenLoi, luot: rs.length, hs: distinctHS(rs), tru: sumPts(rs) }; });
    const tong = { luot: nk.length, hs: distinctHS(nk), tru: sumPts(nk) };
    return { lops, stats, tong };
  }

  // ---- Sheet TongHop_TheoHS --------------------------------------------
  function tongHopTheoHS(DB, lop, from, to, loi) {
    const nk = DB.nhatKy.filter(r => inRange(r.ngay, from, to));
    const sel = loi && loi !== 'Tất cả các lỗi' ? nk.filter(r => r.loi === loi) : nk;
    const map = new Map();
    sel.forEach(r => { const k = nkKey(r); if (!k) return; const o = map.get(k) || { tru: 0, luot: 0 }; o.tru += r.diemTru || 0; o.luot++; map.set(k, o); });
    const list = DB.dsHocSinh.filter(h => lop === 'Tất cả' || h.lop === lop).map(h => {
      const o = map.get(hsKey(h)) || { tru: 0, luot: 0 };
      return { lop: h.lop, hoTen: h.hoTen, ngaySinh: h.ngaySinh, tru: o.tru, luot: o.luot };
    });
    const nkLop = nk.filter(r => lop === 'Tất cả' || r.lop === lop);
    const stats = DB.dmLoi.map(l => { const rs = nkLop.filter(r => r.loi === l.tenLoi); return { loi: l.tenLoi, luot: rs.length, hs: distinctHS(rs), tru: sumPts(rs) }; });
    return { list, stats, tong: { luot: nkLop.length, hs: distinctHS(nkLop), tru: sumPts(nkLop) } };
  }

  // ---- Sheet XepHang_HS_TheoLoi ----------------------------------------
  // Dòng 'Lớp 10A1' trong DS_HocSinh là mục ghi lỗi chung của cả lớp (vd. vệ sinh) — Excel không đưa vào xếp hạng HS.
  const isLopEntry = h => norm(h.hoTen) === norm('Lớp ' + h.lop);
  function xepHangHS(DB, from, to, lop, loi) {
    const dsKeys = dsKeyMap(DB);
    const dupDs = {}; DB.dsHocSinh.forEach(h => { const k = hsKey(h); dupDs[k] = (dupDs[k] || 0) + 1; });
    const map = new Map();
    DB.nhatKy.forEach(r => {
      if (!inRange(r.ngay, from, to)) return;
      if (loi && loi !== 'Tất cả các lỗi' && r.loi !== loi) return;
      if (lop && lop !== 'Tất cả' && r.lop !== lop) return;
      if (isLopEntry(r)) return;
      const k = nkKey(r); if (!k || !dsKeys.has(k)) return;
      const o = map.get(k) || { lop: r.lop, hoTen: r.hoTen, ngaySinh: r.ngaySinh, luot: 0, tru: 0, ord: dsKeys.get(k), trung: dupDs[k] > 1 };
      o.luot++; o.tru += r.diemTru || 0; map.set(k, o);
    });
    const list = [...map.values()].sort((a, b) => (b.luot - a.luot) || (b.tru - a.tru) || (a.ord - b.ord));
    list.forEach(o => o.hang = 1 + list.filter(x => x.luot > o.luot).length + list.filter(x => x.luot === o.luot && x.tru > o.tru).length);
    return { list, tongLuot: list.reduce((s, x) => s + x.luot, 0), tongTru: list.reduce((s, x) => s + x.tru, 0) };
  }

  // ---- Sheet XepHang_Lop_TheoLoi ---------------------------------------
  function xepHangLop(DB, from, to, loi, khoi) {
    const nk = DB.nhatKy.filter(r => inRange(r.ngay, from, to) && (!loi || loi === 'Tất cả các lỗi' || r.loi === loi));
    let list = Object.keys(DB.nhomLop).map((l, i) => {
      const rs = nk.filter(r => r.lop === l);
      const si = DB.dsHocSinh.filter(h => h.lop === l).length;
      return { lop: l, ord: i, siSo: si, luot: rs.length, tru: sumPts(rs), tl: si ? rs.length / si * 100 : null };
    }).filter(o => !khoi || khoi === 'Tất cả' || 'Khối ' + o.lop.slice(0, 2) === khoi);
    list.sort((a, b) => (b.luot - a.luot) || (b.tru - a.tru) || (a.ord - b.ord));
    list.forEach(o => o.hang = 1 + list.filter(x => x.luot > o.luot).length + list.filter(x => x.luot === o.luot && x.tru > o.tru).length);
    return { list, tongLuot: list.reduce((s, x) => s + x.luot, 0), tongTru: list.reduce((s, x) => s + x.tru, 0) };
  }

  // ---- Sheet TINH_DIEM_THI_DUA_GIAO_VIEN -------------------------------
  // Ánh xạ lỗi theo VỊ TRÍ trong DM_Loi, đúng như công thức Excel (đổi tên lỗi vẫn nhận).
  const GV_MAP = {
    DHM: [2, 4],        // Đi muộn + Bỏ tiết
    NH: [3],            // Nghỉ học không phép
    DP: [0, 1, 5],      // Đồng phục + Dép + Nhuộm tóc
    VS: [12],           // Không vệ sinh
    HTL: [6], MTDN: [9], ATGT: [8], DT: [13],
    VPNQ: [7, 10, 11]   // Vô lễ + Phá hoại + Hung khí
  };
  function bacDiem(v, ng) { return v <= ng[0] ? 5 : v <= ng[1] ? 3 : v <= ng[2] ? 1 : 0; }
  function xepLoaiGV(t) { return t >= 90 ? 'A' : t >= 70 ? 'B' : t >= 50 ? 'C' : 'Không xét'; }
  function thiDuaGVCN(DB, from, to) {
    const cfg = DB.gvCfg.nguong;
    const nk = DB.nhatKy.filter(r => inRange(r.ngay, from, to));
    const rows = DB.gvcn.map((g, i) => {
      const lopNK = nk.filter(r => r.lop === g.lop);
      const c = {};
      Object.keys(GV_MAP).forEach(k => {
        const names = GV_MAP[k].map(ix => DB.dmLoi[ix] && DB.dmLoi[ix].tenLoi).filter(Boolean);
        c[k] = lopNK.filter(r => names.includes(r.loi)).length;
      });
      c.TC12 = c.HTL + c.MTDN + c.ATGT + c.VPNQ;
      const tc = {};
      for (let t = 1; t <= 20; t++) tc[t] = g.tcTay && g.tcTay[t] !== undefined ? g.tcTay[t] : 5;
      tc[12] = bacDiem(c.TC12, cfg.TC12);
      tc[13] = bacDiem(c.VS, cfg.TC13);
      tc[14] = bacDiem(c.DHM, cfg.TC14);
      tc[15] = bacDiem(c.NH, cfg.TC15);
      tc[16] = bacDiem(c.DP, cfg.TC16);
      tc[17] = bacDiem(c.DT, cfg.TC17);
      let sum = 0; for (let t = 1; t <= 20; t++) sum += tc[t];
      const tong = sum + (g.thuong || 0);
      return { stt: i + 1, hoTen: g.hoTen, lop: g.lop, c, tc, thuong: g.thuong || 0, tong, xepLoai: xepLoaiGV(tong),
        moTa: `${c.DHM} ĐHM, ${c.NH} NH, ${c.DP} ĐP, ${c.VS} VS, ${c.HTL} HTL, ${c.MTDN} MTĐN, ${c.ATGT} ATGT, ${c.DT} ĐT, ${c.VPNQ} VPNQ` };
    });
    const khoi = {};
    rows.forEach(r => { const k = 'Khối ' + r.lop.slice(0, 2); (khoi[k] = khoi[k] || []).push(r.tong); });
    const tbKhoi = Object.keys(khoi).sort().map(k => ({ khoi: k, soGV: khoi[k].length, tb: avg(khoi[k]) }));
    return { rows, tbKhoi };
  }

  return { isLopEntry, norm, hsKey, parseISO, toISO, addDays, round2, avg, inRange, fmtVN, rankOf, getWeeks, MONTHS, monthRange, dsKeyMap, nkKey, dupNoDob,
    diemTuanMatrix, bangThiDua, tongHopThiDua, bangTuanThang, tongHopTheoLop, tongHopTheoHS, xepHangHS, xepHangLop, thiDuaGVCN, GV_MAP, xepLoaiGV };
})();
if (typeof module !== 'undefined') module.exports = Core;
