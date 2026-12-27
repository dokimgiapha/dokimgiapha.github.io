/* Trang gia phả — đọc dữ liệu từ file Excel (Google Drive) hoặc Google Sheets và vẽ cây phả hệ. */
(function () {
  'use strict';

  const CFG = Object.assign({
    tenDongHo: 'Gia Phả Dòng Họ', moTa: '', excelUrl: '', googleApiKey: '', tenTrangTinh: '',
    sheetUrl: '', sheetName: '', moRongDenDoi: 0,
  }, window.GIAPHA_CONFIG || {});
  const KHOA_CACHE = 'giapha-cache-v2';

  const $ = (s) => document.querySelector(s);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  /* ======================= CSV ======================= */
  function docCSV(text) {
    const rows = []; let row = [], f = '', q = false;
    text = text.replace(/^﻿/, '');
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) {
        if (c === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; }
        else f += c;
      } else if (c === '"') q = true;
      else if (c === ',') { row.push(f); f = ''; }
      else if (c === '\n') { row.push(f); rows.push(row); row = []; f = ''; }
      else if (c !== '\r') f += c;
    }
    if (f !== '' || row.length) { row.push(f); rows.push(row); }
    return rows.filter((r) => r.some((v) => v.trim() !== ''));
  }

  /* ======================= Chuẩn hoá ======================= */
  const boDau = (s) => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/đ/g, 'd').replace(/Đ/g, 'D');
  const khoa = (s) => boDau(s).toLowerCase().replace(/[^a-z0-9]/g, '');
  const timKhong = (s) => boDau(s).toLowerCase().replace(/\s+/g, ' ').trim();

  // Tên cột trong bảng tính (không phân biệt hoa thường, dấu, khoảng trắng)
  const COT = {
    id: ['id', 'ma', 'maso', 'manguoi'],
    hoTen: ['hoten', 'hovaten', 'ten', 'name', 'hotendaydu'],
    tenKhac: ['tenkhac', 'tenhieu', 'tentu', 'bidanh', 'tenthuong', 'huy', 'tenhuy'],
    gioiTinh: ['gioitinh', 'gioi', 'phai', 'sex', 'gender'],
    doi: ['doi', 'doithu', 'thehe'],
    chi: ['chi', 'chiphai', 'nhanh', 'chinhanh'],
    cha: ['idcha', 'macha', 'cha', 'bo'],
    me: ['idme', 'mame', 'me'],
    voChong: ['idvochong', 'vochong', 'idvo', 'idchong', 'vo', 'chong', 'honphoi', 'idhonphoi'],
    thuTu: ['thutu', 'thutucon', 'conthu', 'thu'],
    namSinh: ['namsinh', 'ngaysinh', 'sinh'],
    namMat: ['nammat', 'ngaymat', 'mat', 'ngaytu', 'namtu'],
    ngayGio: ['ngaygio', 'gio', 'ngaygioamlich', 'giongay'],
    noiSinh: ['noisinh', 'quequan', 'que'],
    noiAnTang: ['noiantang', 'antang', 'mophan', 'mo', 'phanmo'],
    ngheNghiep: ['nghenghiep', 'nghenghiepchucvu', 'chucvu', 'hocvi', 'congviec'],
    ghiChu: ['ghichu', 'tieusu', 'note', 'notes'],
    anh: ['anh', 'hinh', 'hinhanh', 'photo', 'linkanh', 'anhdaidien'],
    conCua: ['concua', 'conong', 'conongba'],          // file nhập liệu theo chi: "G301 · Vạc"
    conBa: ['concuaba', 'conba'],
    conNuoi: ['connuoi', 'nuoi', 'quanhevoichame', 'quanhe', 'loaicon', 'condeconnuoi'],
  };

  function timCot(header) {
    const k = header.map(khoa), cot = {}, daDung = new Set();
    for (const [ten, ds] of Object.entries(COT)) {             // khớp chính xác
      const i = k.findIndex((h, j) => !daDung.has(j) && ds.includes(h));
      if (i >= 0) { cot[ten] = i; daDung.add(i); }
    }
    for (const [ten, ds] of Object.entries(COT)) {             // khớp phần đầu
      if (cot[ten] != null) continue;
      const i = k.findIndex((h, j) => !daDung.has(j) && ds.some((a) => a.length >= 4 && h.startsWith(a)));
      if (i >= 0) { cot[ten] = i; daDung.add(i); }
    }
    return cot;
  }

  // Cột "Con nuôi": ghi Có / x / Con nuôi … là con nuôi; để trống, Không, Con đẻ là con đẻ
  function laConNuoi(v) {
    const k = khoa(v);
    if (!k || /^(khong|ko|no|false|0|conde|de|ruot|conruot)$/.test(k)) return false;
    return /nuoi|thuatu|^(co|x|v|yes|true|1)$/.test(k);
  }

  function gioi(v) {
    const k = khoa(v);
    if (['nu', 'f', 'female', 'gai', 'ba', 'thi'].includes(k)) return 'nu';
    if (['nam', 'm', 'male', 'trai', 'ong'].includes(k)) return 'nam';
    return '';
  }
  const tachId = (v) => String(v || '').split(/[,;|/]+/).map((s) => s.trim()).filter(Boolean);
  const soNam = (v) => { const m = String(v || '').match(/\d{3,4}/g); return m ? +m[m.length - 1] : null; };

  /* ======================= Mô hình dữ liệu ======================= */
  let DL = null;   // { nguoi: Map, goc: [], chaCay: Map, canhBao: [] }

  // File nhập liệu theo chi: mỗi chi một trang tính, chọn "Con của" / "Vợ/chồng của" thay cho ID.
  // Đổi về bảng một trang (ID Cha, ID Mẹ, ID Vợ/Chồng) để dùng chung phần xử lý bên dưới.
  const laTrangChi = (rows) => { const c = timCot(rows[0] || []); return c.id != null && c.hoTen != null && c.conCua != null; };
  const COT_CHUNG = ['id', 'hoTen', 'tenKhac', 'gioiTinh', 'doi', 'chi', 'cha', 'me', 'voChong', 'conNuoi', 'thuTu', 'namSinh',
    'namMat', 'ngayGio', 'noiSinh', 'noiAnTang', 'ngheNghiep', 'ghiChu', 'anh'];
  const TEN_COT_CHUNG = ['ID', 'Họ tên', 'Tên khác', 'Giới tính', 'Đời', 'Chi', 'ID Cha', 'ID Mẹ', 'ID Vợ/Chồng', 'Con nuôi', 'Thứ tự con',
    'Năm sinh', 'Năm mất', 'Ngày giỗ', 'Nơi sinh', 'Nơi an táng', 'Nghề nghiệp', 'Ghi chú', 'Ảnh'];
  function gopTrang(cacTrang) {
    const canhBao = [], ds = [], theoMa = new Map();
    for (const { ten, rows } of cacTrang) {
      const cot = timCot(rows[0]);
      const laChi = /^chi\b/.test(boDau(ten).toLowerCase());
      rows.slice(1).forEach((r, i) => {
        const lay = (k) => (cot[k] == null ? '' : String(r[cot[k]] || '').trim());
        if (!lay('hoTen')) return;                       // dòng trống in sẵn mã, hoặc dòng tiêu đề của đời
        const p = { noi: `trang ${ten}, dòng ${i + 2}`, conCua: lay('conCua'), vcCua: lay('voChong'), conBa: lay('conBa'), vo: [] };
        for (const k of COT_CHUNG) p[k] = lay(k);
        p.cha = p.me = p.voChong = '';
        if (laChi) p.chi = p.chi || ten;
        if (!p.id) { canhBao.push(`"${p.hoTen}" (${p.noi}) chưa có Mã nên bị bỏ qua.`); return; }
        if (theoMa.has(p.id)) { canhBao.push(`Mã ${p.id} bị trùng: "${theoMa.get(p.id).hoTen}" và "${p.hoTen}" (${p.noi}); chỉ giữ người đầu.`); return; }
        theoMa.set(p.id, p); ds.push(p);
      });
    }
    // "G301 · Vạc" → người có mã G301; gõ tay mã hoặc đúng tên (không trùng ai) cũng được
    const tim = (p, v, nhan) => {
      const q = theoMa.get(v.split('·')[0].trim());
      if (q) return q;
      const cung = ds.filter((x) => timKhong(x.hoTen) === timKhong(v));
      if (cung.length === 1) return cung[0];
      canhBao.push(`${p.hoTen} (${p.noi}): ${cung.length ? `có ${cung.length} người tên` : 'không tìm thấy'} "${v}" ở cột ${nhan}.`);
      return null;
    };
    for (const p of ds) {
      if (!p.vcCua) continue;
      const vc = p.vcCua.split(/[;,]/).map((s) => s.trim()).filter(Boolean).map((v) => tim(p, v, 'Vợ/chồng của')).filter((q) => q && q !== p);
      p.voChong = vc.map((q) => q.id).join(';');
      vc.forEach((q) => q.vo.push(p));
      if (!p.gioiTinh && vc[0]) p.gioiTinh = gioi(vc[0].gioiTinh) === 'nu' ? 'Nam' : 'Nữ';
    }
    for (const p of ds) {
      if (!p.conCua) {
        if (!p.vcCua && +p.doi > 1) canhBao.push(`${p.hoTen} (${p.noi}): chưa chọn cha hoặc vợ/chồng.`);
        continue;
      }
      if (p.vcCua) canhBao.push(`${p.hoTen} (${p.noi}): đã chọn cả "Con của" và "Vợ/chồng của"; chỉ nên chọn một.`);
      const ch = tim(p, p.conCua, 'Con của');
      if (!ch || ch === p) continue;
      if (+p.doi && +ch.doi && +p.doi !== +ch.doi + 1) canhBao.push(`${p.hoTen} (${p.noi}): đời ${p.doi} nhưng cha/mẹ ${ch.hoTen} ở đời ${ch.doi}.`);
      const [toi, kia] = gioi(ch.gioiTinh) === 'nu' ? ['me', 'cha'] : ['cha', 'me'];
      p[toi] = ch.id;
      const q = p.conBa ? tim(p, p.conBa, 'Con của bà') : (ch.vo.length === 1 ? ch.vo[0] : null);
      if (q) p[kia] = q.id;
    }
    return { rows: [TEN_COT_CHUNG, ...ds.map((p) => COT_CHUNG.map((k) => p[k]))], canhBao };
  }

  // duLieu: mảng dòng (file một trang) hoặc { trang: [{ ten, rows }], thieu: [] } (file nhập liệu theo chi)
  function xayDung(duLieu) {
    let rows = duLieu, luuY = [];
    if (duLieu.trang) {
      const g = gopTrang(duLieu.trang);
      rows = g.rows;
      luuY = [...(duLieu.thieu || []).map((t) => `Không tìm thấy trang tính "${t}" (đã đổi tên hoặc xoá?).`), ...g.canhBao];
      if (rows.length < 2) throw new Error('File chưa có người nào được nhập tên.');
    }
    if (!rows.length) throw new Error('Bảng tính trống.');
    const cot = timCot(rows[0]);
    if (cot.id == null || cot.hoTen == null) {
      throw new Error('Không tìm thấy cột "ID" và/hoặc cột "Họ tên" ở dòng đầu tiên của bảng tính.');
    }
    const lay = (r, ten) => (cot[ten] == null ? '' : String(r[cot[ten]] || '').trim());
    const nguoi = new Map(), canhBao = luuY;

    rows.slice(1).forEach((r, stt) => {
      const id = lay(r, 'id');
      if (!id) { if (lay(r, 'hoTen')) canhBao.push(`Dòng ${stt + 2}: "${lay(r, 'hoTen')}" chưa có ID nên bị bỏ qua.`); return; }
      if (nguoi.has(id)) { canhBao.push(`ID "${id}" bị trùng (dòng ${stt + 2}), chỉ giữ dòng đầu tiên.`); return; }
      nguoi.set(id, {
        id, stt,
        hoTen: lay(r, 'hoTen') || '(chưa rõ tên)',
        tenKhac: lay(r, 'tenKhac'),
        gioi: gioi(lay(r, 'gioiTinh')),
        doiNhap: parseInt(lay(r, 'doi'), 10) || null,
        chiNhap: tenChi(lay(r, 'chi')),
        cha: lay(r, 'cha'), me: lay(r, 'me'),
        voChong: new Set(tachId(lay(r, 'voChong'))),
        thuTu: parseFloat(lay(r, 'thuTu')) || 999,
        namSinh: lay(r, 'namSinh'), namMat: lay(r, 'namMat'),
        ngayGio: lay(r, 'ngayGio'), noiSinh: lay(r, 'noiSinh'), noiAnTang: lay(r, 'noiAnTang'),
        ngheNghiep: lay(r, 'ngheNghiep'), ghiChu: lay(r, 'ghiChu'), anh: linkAnh(lay(r, 'anh')) || anhTheoMa(id),
        conNuoi: laConNuoi(lay(r, 'conNuoi')),
        con: [],
      });
    });

    // Kiểm tra liên kết, bổ sung quan hệ hai chiều
    for (const p of nguoi.values()) {
      for (const vai of ['cha', 'me']) {
        if (p[vai] && !nguoi.has(p[vai])) {
          canhBao.push(`${p.hoTen} (ID ${p.id}): không tìm thấy ${vai === 'cha' ? 'cha' : 'mẹ'} có ID "${p[vai]}".`);
          p[vai] = '';
        }
      }
      for (const v of [...p.voChong]) {
        if (!nguoi.has(v) || v === p.id) {
          canhBao.push(`${p.hoTen} (ID ${p.id}): không tìm thấy vợ/chồng có ID "${v}".`);
          p.voChong.delete(v);
        }
      }
    }
    for (const p of nguoi.values()) {
      for (const v of p.voChong) nguoi.get(v).voChong.add(p.id);
      if (p.cha) { nguoi.get(p.cha).con.push(p.id); if (!nguoi.get(p.cha).gioi) nguoi.get(p.cha).gioi = 'nam'; }
      if (p.me) { nguoi.get(p.me).con.push(p.id); if (!nguoi.get(p.me).gioi) nguoi.get(p.me).gioi = 'nu'; }
      if (p.cha && p.me) { nguoi.get(p.cha).voChong.add(p.me); nguoi.get(p.me).voChong.add(p.cha); }
    }
    const sapCon = (a, b) => {
      const x = nguoi.get(a), y = nguoi.get(b);
      return (x.thuTu - y.thuTu) || ((soNam(x.namSinh) || 9999) - (soNam(y.namSinh) || 9999)) || (x.stt - y.stt);
    };
    for (const p of nguoi.values()) p.con.sort(sapCon);

    // Tính đời
    const dangTinh = new Set();
    function tinhDoi(p) {
      if (p.doi) return p.doi;
      if (p.doiNhap) return (p.doi = p.doiNhap);
      if (dangTinh.has(p.id)) return 1;
      dangTinh.add(p.id);
      let d = null;
      for (const vai of ['cha', 'me']) if (p[vai]) { d = tinhDoi(nguoi.get(p[vai])) + 1; break; }
      if (d == null) {
        for (const v of p.voChong) {
          const vc = nguoi.get(v);
          if (vc.cha || vc.me || vc.doiNhap) { d = tinhDoi(vc); break; }
        }
      }
      dangTinh.delete(p.id);
      return (p.doi = d || 1);
    }
    nguoi.forEach(tinhDoi);

    // Ai là "nút" trên cây (người trong họ), ai chỉ là vợ/chồng (dâu, rể)
    const coChaMe = (p) => !!(p.cha || p.me);
    for (const p of nguoi.values()) {
      if (coChaMe(p)) { p.laNut = true; continue; }
      const vcs = [...p.voChong].map((v) => nguoi.get(v));
      if (vcs.some(coChaMe)) { p.laNut = false; continue; }
      // Cặp vợ chồng đều không có cha mẹ (thủy tổ): chọn người chồng làm gốc
      const vcGoc = vcs.find((v) => v.laNut);
      if (vcGoc) { p.laNut = false; continue; }
      if (vcs.length && p.gioi === 'nu' && vcs.some((v) => v.gioi !== 'nu')) { p.laNut = false; continue; }
      p.laNut = true;
    }

    // Cha/mẹ trên cây: ưu tiên cha nếu cha là người trong họ, nếu không thì mẹ
    const chaCay = new Map(), conCay = new Map();
    for (const p of nguoi.values()) {
      if (!p.laNut) continue;
      let ch = null;
      if (p.cha && nguoi.get(p.cha).laNut) ch = p.cha;
      else if (p.me && nguoi.get(p.me).laNut) ch = p.me;
      if (ch) {
        chaCay.set(p.id, ch);
        if (!conCay.has(ch)) conCay.set(ch, []);
        conCay.get(ch).push(p.id);
      }
    }
    for (const ds of conCay.values()) ds.sort(sapCon);
    // Con trai là cành (nối dõi, có nhánh tiếp), con gái là lá (điểm cuối của nhánh).
    // Bà tổ (gốc, không có cha mẹ trên cây) vẫn là cành.
    for (const p of nguoi.values()) p.laLa = p.laNut && p.gioi === 'nu' && chaCay.has(p.id);
    const goc = [...nguoi.values()].filter((p) => p.laNut && !chaCay.has(p.id))
      .sort((a, b) => (a.doi - b.doi) || (a.stt - b.stt)).map((p) => p.id);

    // Chi: lấy theo cột Chi, nếu trống thì theo cha/mẹ trên cây, dâu rể theo vợ/chồng
    const dangChi = new Set();
    function layChi(p) {
      if (p.chi != null) return p.chi;
      if (dangChi.has(p.id)) return '';
      dangChi.add(p.id);
      let c = p.chiNhap;
      if (!c && p.laNut && chaCay.has(p.id)) c = layChi(nguoi.get(chaCay.get(p.id)));
      if (!c && !p.laNut) {
        const v = [...p.voChong].map((x) => nguoi.get(x)).find((x) => x.laNut);
        if (v) c = layChi(v);
      }
      dangChi.delete(p.id);
      return (p.chi = c || '');
    }
    nguoi.forEach(layChi);

    // Trưởng họ, trưởng chi từng đời: con trai đẻ lớn nhất theo dòng trưởng; cụ nào không có con trai được ghi thì
    // sang người em kế. Ghi "Trưởng họ" / "Trưởng chi" ở đầu cột Ghi chú của ai thì đời đó lấy người ấy, các đời sau tính tiếp.
    const ghiTruong = (p, loai) => p.laNut && new RegExp(`^trưởng ${loai}(?!\\p{L})`, 'iu').test(p.ghiChu.normalize('NFC').trim());
    const conTrai = (p) => {
      const ds = (conCay.get(p.id) || []).map((c) => nguoi.get(c)).filter((c) => c.gioi === 'nam');
      const de = ds.filter((c) => !c.conNuoi);
      return de.length ? de : ds;
    };
    function tinhDongTruong(dau, duocChiDinh) {
      const chiDinh = new Map();
      for (const p of nguoi.values()) if (duocChiDinh(p) && !chiDinh.has(p.doi)) chiDinh.set(p.doi, p);
      const dong = new Set();
      for (let q = dau && (chiDinh.get(dau.doi) || dau); q && !dong.has(q);) {
        dong.add(q);
        // Không có con trai thì ngược lên, lấy cháu trai gần nhất ở đời kế (con của em, rồi con của em họ…)
        let ds = conTrai(q);
        const doiSau = (x) => (x.doi >= q.doi ? conTrai(x) : conTrai(x).flatMap(doiSau));
        for (let c = chaCay.get(q.id); !ds.length && c && chaCay.has(c); c = chaCay.get(c)) ds = doiSau(nguoi.get(c));
        q = chiDinh.get(q.doi + 1) || ds.find((c) => conTrai(c).length) || ds[0];
      }
      return [...dong].filter((p) => p.gioi === 'nam');
    }
    // Đánh dấu p.truong ("ho doi", "chi nay"…) và trả về người đang giữ vai: người kế ngay sau cụ cuối cùng đã mất
    // (có ngày giỗ hoặc năm mất). Các đời trên cụ ấy coi như đã mất. Chưa cụ nào có ngày giỗ thì chưa xác định.
    function danhDau(dong, loai) {
      const cuoi = dong.map(daMat).lastIndexOf(true);
      const nay = cuoi >= 0 ? dong[cuoi + 1] || null : null;
      dong.forEach((p, i) => {
        if (!p.truong) p.truong = `${loai} ${!nay || i <= cuoi ? 'doi' : i === cuoi + 1 ? 'nay' : 'sau'}`;
      });
      return nay;
    }
    const truongNay = danhDau(tinhDongTruong(goc.length ? nguoi.get(goc[0]) : null, (p) => ghiTruong(p, 'họ')), 'ho');
    // Mỗi chi: bắt đầu từ người con trai đẻ đứng đầu chi. Người đã là trưởng họ thì chỉ mang nhãn Trưởng họ.
    const dauChi = new Map();
    for (const p of nguoi.values()) {
      if (!p.laNut || p.gioi !== 'nam' || !p.chi) continue;
      const ch = chaCay.get(p.id);
      if (ch && nguoi.get(ch).chi === p.chi) continue;
      const cu = dauChi.get(p.chi);
      if (!cu || p.doi < cu.doi || (p.doi === cu.doi && ((p.conNuoi - cu.conNuoi) || sapCon(p.id, cu.id)) < 0)) dauChi.set(p.chi, p);
    }
    const truongChiNay = new Map();
    for (const [c, p] of dauChi) {
      const nay = danhDau(tinhDongTruong(p, (x) => x.chi === c && (ghiTruong(x, 'chi') || ghiTruong(x, 'họ'))), 'chi');
      if (nay && nay !== truongNay) truongChiNay.set(c, nay);
    }

    return { nguoi, goc, chaCay, conCay, canhBao, truongNay, truongChiNay };
  }

  // "1" → "Chi 1"; giữ nguyên các cách ghi khác ("Chi Trưởng", "Chi 2"…)
  const tenChi = (v) => (/^\d+$/.test(v) ? 'Chi ' + v : v);
  // Thứ tự chi: theo thiên can (Giáp, Ất, Bính, Đinh, Mậu, Kỷ, Canh, Tân, Nhâm, Quý),
  // rồi Trưởng/Thứ, rồi theo số (Chi 1, Chi 2…), cuối cùng theo ABC
  const THIEN_CAN = ['giap', 'at', 'binh', 'dinh', 'mau', 'ky', 'canh', 'tan', 'nham', 'quy'];
  function hangChi(c) {
    const w = boDau(c).toLowerCase().replace(/^chi\s+/, '').trim();
    const i = THIEN_CAN.indexOf(w.split(/\s+/)[0]);
    if (i >= 0) return i;
    if (/^truong/.test(w)) return 20;
    if (/^thu\b/.test(w)) return 21;
    if (/^\d+/.test(w)) return 30 + parseInt(w, 10);
    return 1e6;
  }
  const sapChi = (a, b) => (hangChi(a) - hangChi(b)) || a.localeCompare(b, 'vi', { numeric: true });
  // Mẹ hoặc cha để mô tả "con ông/bà …"
  function moTaCon(p) {
    const ch = p.cha ? nguoi_(p.cha) : null, me = p.me ? nguoi_(p.me) : null;
    const c = p.conNuoi ? 'con nuôi' : 'con';
    if (ch) return `${c} ông ${ch.hoTen}`;
    if (me) return `${c} bà ${me.hoTen}`;
    return '';
  }
  const nguoi_ = (id) => DL.nguoi.get(id);

  // Link Google Drive → link ảnh hiển thị được
  // Ảnh trong thư mục Drive (config.js → anhThuMuc), đặt tên theo mã số; danh sách nằm ở anh.json
  let ANH_THEO_MA = {};
  function anhTheoMa(id) {
    const f = ANH_THEO_MA[id] || ANH_THEO_MA[String(id).trim().toUpperCase()] || ANH_THEO_MA[String(id).trim().toLowerCase()];
    if (!f) return '';
    return /[./]/.test(f) ? f : `https://lh3.googleusercontent.com/d/${f}=w400`;  // "anh/20.jpg" hoặc ID file Drive
  }
  async function napAnh() {
    if (!(CFG.anhThuMuc || '').trim()) return;
    try {
      const r = await fetch('anh.json?t=' + Math.floor(Date.now() / 60000), { cache: 'no-cache' });
      if (r.ok) ANH_THEO_MA = await r.json();
    } catch (_) { /* không có ảnh thì thôi */ }
  }

  // Ảnh: link chia sẻ Google Drive, link ảnh bất kỳ, hoặc tên file trong thư mục anh/ của trang
  function linkAnh(u) {
    u = (u || '').trim();
    if (!u) return '';
    const m = u.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=\w+&)?id=|thumbnail\?id=)([\w-]+)/);
    if (m) return `https://lh3.googleusercontent.com/d/${m[1]}=w400`;
    if (!/[\/:]/.test(u) && /\.(jpe?g|png|webp|gif)$/i.test(u)) return 'anh/' + encodeURIComponent(u);
    return u;
  }

  /* ======================= Hiển thị dùng chung ======================= */
  const tenGoi = (p) => p.hoTen;
  const chuDau = (p) => {
    const t = p.hoTen.trim().split(/\s+/); return (t[t.length - 1] || '?')[0].toUpperCase();
  };
  function namSong(p) {
    const s = p.namSinh, m = p.namMat;
    if (s && m) return `${s} – ${m}`;
    if (s) return `Sinh ${s}`;
    if (m) return `Mất ${m}`;
    return '';
  }
  const daMat = (p) => !!(p.namMat || p.ngayGio);
  // Hình người phân biệt giới tính: nam mặc áo quần, nữ mặc váy (vẽ bằng SVG để mọi máy hiển thị giống nhau)
  const KH_NAM = '<svg class="hinh" viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="4.4" r="2.7"/>'
    + '<path d="M8.7 8.4h6.6c1.1 0 1.9.8 1.9 1.9v5.6h-2.1v6.6h-2.2v-5.8h-1.8v5.8H8.9v-6.6H6.8v-5.6c0-1.1.8-1.9 1.9-1.9z"/></svg>';
  const KH_NU = '<svg class="hinh" viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="4.4" r="2.7"/>'
    + '<path d="M10.1 8.4h3.8c.9 0 1.6.6 1.8 1.4l2.5 7.4h-3.3v5.3h-2v-5.3h-1.8v5.3h-2v-5.3H5.8l2.5-7.4c.2-.8.9-1.4 1.8-1.4z"/></svg>';
  const KH_VC = '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="8.5" cy="12" r="5"/><circle cx="15.5" cy="12" r="5"/></svg>';
  const tenGioi = (p) => (p.gioi === 'nam' ? 'Nam' : p.gioi === 'nu' ? 'Nữ' : '');
  const kyHieu = (p) => (p.gioi ? `<span class="gt ${p.gioi}" title="${tenGioi(p)}">${p.gioi === 'nam' ? KH_NAM : KH_NU}</span>` : '');
  // Ảnh đại diện: có ảnh thì hiện ảnh kèm hình người nhỏ ở góc; không có ảnh thì hiện hình người nam/nữ
  function anhHtml(p) {
    if (p.anh) return `<div class="anh" style="background-image:url('${esc(p.anh)}')">${kyHieu(p)}</div>`;
    if (p.gioi) return `<div class="anh hinh-nguoi" title="${tenGioi(p)}">${p.gioi === 'nam' ? KH_NAM : KH_NU}</div>`;
    return `<div class="anh">${esc(chuDau(p))}</div>`;
  }

  // Vợ/chồng của một người, theo thứ tự trong bảng tính
  const dsVoChong = (p) => [...p.voChong].map((v) => DL.nguoi.get(v)).sort((a, b) => a.stt - b.stt);
  const THU_VO = ['Vợ cả', 'Vợ hai', 'Vợ ba', 'Vợ tư', 'Vợ năm'];
  // Vai của vc đối với chuNha: "Chồng", "Vợ", hoặc "Vợ cả/Vợ hai…" khi có nhiều vợ
  function vaiVoChong(vc, chuNha) {
    if (vc.gioi === 'nam') return 'Chồng';
    if (vc.gioi !== 'nu') return 'Vợ/Chồng';
    const ds = dsVoChong(chuNha).filter((x) => x.gioi === 'nu');
    if (ds.length < 2) return 'Vợ';
    const i = ds.indexOf(vc);
    return THU_VO[i] || `Vợ thứ ${i + 1}`;
  }
  // Tên vợ/chồng để ghi sau nhãn "Vợ:". Ghi tạm "Vợ", "Vợ 1", "Vợ cụ Thân", "Vợ Thắng" (chồng tên Thắng)
  // là chưa biết tên → trả về ''; "Vợ Lan" → "Lan"
  function tenRieng(v, chuNha) {
    const m = v.hoTen.normalize('NFC').trim().match(/^(?:vợ|chồng)(?!\p{L})\s*(.*)$/iu);
    if (!m) return v.hoTen;
    const con = m[1], chu = timKhong(chuNha.hoTen);
    if (/^(cụ|ông|bà|cả|hai|ba|tư|năm|thứ)(?!\p{L})/iu.test(con) || !/^\p{L}/u.test(con)) return '';
    return chu === timKhong(con) || chu.endsWith(' ' + timKhong(con)) ? '' : con;
  }
  const CHUA_RO = 'chưa rõ tên';
  const tenVcHtml = (v, chuNha) => { const t = tenRieng(v, chuNha); return t ? esc(t) : `<i class="chua-ro">${CHUA_RO}</i>`; };
  // "Con bà Hoa" khi người cha/mẹ có nhiều vợ/chồng
  function nhanConTheoMe(cId, chaMeId) {
    const chaMe = DL.nguoi.get(chaMeId);
    if (chaMe.voChong.size < 2) return '';
    const c = DL.nguoi.get(cId);
    const kia = c.cha === chaMeId ? c.me : c.cha;
    if (!kia) return '';
    const k = DL.nguoi.get(kia);
    const t = tenRieng(k, chaMe);
    return t ? `Con ${k.gioi === 'nam' ? 'ông' : 'bà'} ${t.split(/\s+/).pop()}` : `Con ${vaiVoChong(k, chaMe).toLowerCase()}`;
  }

  const NHAN_TRUONG = { 'ho doi': 'Trưởng họ', 'ho nay': 'Trưởng họ hiện nay', 'ho sau': 'Dòng trưởng',
    'chi doi': 'Trưởng chi', 'chi nay': 'Trưởng chi hiện nay', 'chi sau': 'Dòng trưởng chi' };
  const tagTruong = (p) => (p.truong ? `<span class="tag-truong ${p.truong}">${NHAN_TRUONG[p.truong]}</span>` : '');
  const CHU_THICH = `<div class="chu-thich" aria-label="Chú thích">
    <span class="ct-nguoi nam">${KH_NAM}Nam</span><span class="ct-nguoi nu">${KH_NU}Nữ</span>
    <span><i class="vach-canh"></i>Con trai — cành</span>
    <span class="ct-la"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4.5 19.5C4.5 11 10 5 20 4c-.6 10-6.5 15.5-15.5 15.5z"/><path d="M4.5 19.5L13 11"/></svg>Con gái — lá</span>
    <span><i class="vach-nuoi"></i>Con nuôi</span>
    <span>${tagTruong({ truong: 'ho doi' })}${tagTruong({ truong: 'chi doi' })}Theo từng đời</span>
    <span>${KH_VC}Vợ đứng cạnh chồng</span><span><i class="cham mat"></i>Đã mất</span>
  </div>`;

  /* ======================= Cây phả hệ ======================= */
  const dongLai = new Set();   // ID các nút đang thu gọn
  let lanDauVe = true;

  function theHtml(p, phu, nhan, chuNha) {
    return `<div class="the ${p.gioi} ${phu ? 'phu' : ''} ${p.conNuoi && !phu ? 'the-nuoi' : ''} ${p.truong && !phu ? 'la-truong ' + p.truong : ''} ${p.laNut ? '' : 'ngoai'} ${daMat(p) ? 'da-mat' : ''}" data-id="${esc(p.id)}" title="${esc(p.hoTen)}">
      ${anhHtml(p)}
      <div class="ten">${chuNha ? tenVcHtml(p, chuNha) : esc(tenGoi(p))}</div>
      <div class="nam-song">${esc(namSong(p))}</div>
      ${p.truong && !phu ? `<div class="nhan nhan-truong ${p.truong}">${NHAN_TRUONG[p.truong]}</div>` : ''}
      ${p.conNuoi && !phu ? '<div class="nhan nhan-nuoi">Con nuôi</div>' : ''}
      ${nhan ? `<div class="nhan">${esc(nhan)}</div>` : ''}
    </div>`;
  }

  /* ---------- Lọc theo chi ---------- */
  let chiLoc = '';
  const hienChi = (id) => { const p = DL.nguoi.get(id); return !chiLoc || !p.chi || p.chi === chiLoc; };
  const conLoc = (id) => (DL.nguoi.get(id).laLa ? [] : (DL.conCay.get(id) || []).filter(hienChi));
  // Người nằm dưới một chiếc lá (con của con gái) không vẽ trên cây: trả về chiếc lá đó
  function duoiLa(id) {
    const seen = new Set();
    for (let c = DL.chaCay.get(id); c && !seen.has(c); c = DL.chaCay.get(c)) {
      seen.add(c); if (DL.nguoi.get(c).laLa) return c;
    }
    return null;
  }
  function anBoiLoc(id) {            // bản thân hoặc tổ tiên bị lọc bỏ
    const seen = new Set();
    for (let c = id; c && !seen.has(c); c = DL.chaCay.get(c)) { seen.add(c); if (!hienChi(c)) return true; }
    return false;
  }

  /* ---------- Chế độ xem: danh sách thụt lề (hợp điện thoại) hoặc sơ đồ ---------- */
  const laDienThoai = () => innerWidth < 700;
  let cheDo = localStorage.getItem('giapha-che-do') || (laDienThoai() ? 'danh-sach' : 'so-do');
  let daCanSoDo = false;

  function nutHtml(id, daVe, nhan = '') {
    if (daVe.has(id)) return '';
    daVe.add(id);
    const p = DL.nguoi.get(id);
    if (p.laLa) return laHtml(p, nhan);
    const vcs = dsVoChong(p);
    const con = conLoc(id);
    const dong = dongLai.has(id);
    let h = `<li class="${con.length ? 'co-nut-mo' : ''} ${p.conNuoi ? 'nuoi' : ''}">
      <div class="cap ${vcs.length ? 'co-vo-chong' : ''}">
        <span class="doi-nhan ${p.conNuoi ? 'doi-nuoi' : ''}">Đời ${p.doi}${p.chi ? ' · ' + esc(p.chi) : ''}</span>
        ${theHtml(p, false, nhan)}
        ${vcs.map((v) => `<span class="noi-vc" title="Vợ chồng">${KH_VC}</span>${theHtml(v, true, vaiVoChong(v, p), p)}`).join('')}
      </div>`;
    if (con.length) {
      h += `<button class="nut-mo ${dong ? 'dang-dong' : ''}" data-mo="${esc(id)}" title="${dong ? 'Mở' : 'Thu gọn'} các con">${dong ? `+${demHauDue(id)}` : '−'}</button>`;
      if (!dong) {
        h += '<ul>' + con.map((c) => nutHtml(c, daVe, nhanConTheoMe(c, id))).join('') + '</ul>';
      }
    }
    return h + '</li>';
  }

  const KH_LA = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4.5 19.5C4.5 11 10 5 20 4c-.6 10-6.5 15.5-15.5 15.5z"/><path d="M4.5 19.5L13 11"/></svg>';
  const tenChong = (p) => dsVoChong(p).map((v) => tenRieng(v, p) || CHUA_RO).join(', ');
  // Con gái: chiếc lá treo trên cành của cha, không có cành con; chồng ghi bằng chữ
  function laHtml(p, nhan) {
    const ch = tenChong(p);
    return `<li class="la ${p.conNuoi ? 'nuoi' : ''}">
      <div class="the la-the ${p.gioi} ${p.conNuoi ? 'the-nuoi' : ''} ${daMat(p) ? 'da-mat' : ''}" data-id="${esc(p.id)}" title="${esc(p.hoTen)}">
        <span class="doi-nhan">Đời ${p.doi}${p.chi ? ' · ' + esc(p.chi) : ''}</span>
        <span class="la-icon">${KH_LA}</span>
        ${anhHtml(p)}
        <div class="ten">${esc(p.hoTen)}</div>
        <div class="nam-song">${esc(namSong(p))}</div>
        ${ch ? `<div class="la-chong">Chồng: ${esc(ch)}</div>` : ''}
        ${p.conNuoi ? '<div class="nhan nhan-nuoi">Con nuôi</div>' : ''}
        ${nhan ? `<div class="nhan">${esc(nhan)}</div>` : ''}
      </div>
    </li>`;
  }

  function demHauDue(id, seen = new Set()) {
    let n = 0;
    for (const c of conLoc(id)) {
      if (seen.has(c)) continue; seen.add(c);
      n += 1 + demHauDue(c, seen);
    }
    return n;
  }

  // Người bị "mồ côi" do vòng lặp dữ liệu, vẽ thêm ở cuối
  const conLaiChuaVe = (daVe) => [...DL.nguoi.values()]
    .filter((p) => p.laNut && !daVe.has(p.id) && !hayBiDong(p.id) && !anBoiLoc(p.id) && !duoiLa(p.id)).map((p) => p.id);

  function veCay() {
    const ds = cheDo === 'danh-sach';
    $('#view-cay').classList.toggle('danh-sach', ds);
    khung.hidden = ds;
    cayDong.hidden = !ds;
    document.querySelectorAll('.che-do button').forEach((b) => b.classList.toggle('dang-chon', b.dataset.cheDo === cheDo));
    ds ? veDanhSachCay() : veSoDo();
    if (document.querySelector('.view.dang-hien')) gonDauTrang();
  }

  function veSoDo() {
    const daVe = new Set();
    let h = '<ul class="cay">' + DL.goc.filter(hienChi).map((g) => nutHtml(g, daVe)).join('') + '</ul>';
    const conLai = conLaiChuaVe(daVe);
    if (conLai.length) h += '<ul class="cay" style="margin-top:40px">' + conLai.map((id) => nutHtml(id, daVe)).join('') + '</ul>';
    sanKhau.innerHTML = h;
    if (!daCanSoDo) requestAnimationFrame(() => { daCanSoDo = vuaManHinh(); });
  }

  /* ---------- Cây dạng danh sách thụt lề ---------- */
  const cayDong = $('#cayDong');
  $('#view-cay').insertAdjacentHTML('beforeend', CHU_THICH);   // chú thích nổi cho kiểu Sơ đồ
  const MUI_TEN = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 5l7 7-7 7"/></svg>';
  function hangHtml(id, daVe, chaMe) {
    if (daVe.has(id)) return '';
    daVe.add(id);
    const p = DL.nguoi.get(id);
    const con = conLoc(id), dong = dongLai.has(id);
    const vcs = dsVoChong(p);
    const phu = [`Đời ${p.doi}`, p.chi, namSong(p), chaMe ? nhanConTheoMe(id, chaMe) : '']
      .filter(Boolean).join(' · ');
    if (p.laLa) {
      const ch = tenChong(p);
      return `<div class="nhanh-dong ${p.conNuoi ? 'nuoi' : ''}">
        <div class="hang la-hang ${p.gioi} ${daMat(p) ? 'da-mat' : ''}" data-id="${esc(id)}">
          <span class="mo-dong la-icon">${KH_LA}</span>
          ${anhHtml(p)}
          <div class="hang-chu"><b>${esc(p.hoTen)}${p.conNuoi ? '<span class="tag-nuoi">con nuôi</span>' : ''}</b><small>${esc([phu, ch ? 'Chồng: ' + ch : ''].filter(Boolean).join(' · '))}</small></div>
        </div>
      </div>`;
    }
    const vcHtml = vcs.map((v) => `<div class="vc-dong ${v.gioi} ${v.laNut ? '' : 'ngoai'} ${daMat(v) ? 'da-mat' : ''}" data-id="${esc(v.id)}">
        <span class="noi" title="Vợ chồng">${KH_VC}</span>
        ${anhHtml(v)}
        <div class="hang-chu"><b><em>${esc(vaiVoChong(v, p))}</em> ${tenVcHtml(v, p)}</b>${namSong(v) ? `<small>${esc(namSong(v))}</small>` : ''}</div>
      </div>`).join('');
    return `<div class="nhanh-dong ${p.conNuoi ? 'nuoi' : ''}">
      <div class="cap-dong ${vcs.length ? 'co-vc' : ''}">
      <div class="hang ${p.gioi} ${p.truong ? 'la-truong ' + p.truong : ''} ${daMat(p) ? 'da-mat' : ''}" data-id="${esc(id)}">
        ${con.length
          ? `<button class="mo-dong ${dong ? '' : 'mo'}" data-mo="${esc(id)}" aria-label="${dong ? 'Mở' : 'Thu gọn'} các con">${MUI_TEN}</button>`
          : '<span class="mo-dong trong"></span>'}
        ${anhHtml(p)}
        <div class="hang-chu"><b>${esc(p.hoTen)}${tagTruong(p)}${p.conNuoi ? '<span class="tag-nuoi">con nuôi</span>' : ''}</b><small>${esc(phu).replace(/^Đời \d+/, '<span class="so-doi">$&</span>')}</small></div>
        ${con.length && dong ? `<span class="dem">+${demHauDue(id)}</span>` : ''}
      </div>
      ${vcHtml}
      </div>
      ${con.length && !dong ? `<div class="con-dong">${con.map((c) => hangHtml(c, daVe, id)).join('')}</div>` : ''}
    </div>`;
  }
  // "Mở đến đời: 2 3 4 …" (chỉ hiện trên điện thoại)
  let moDenDoi = 0;
  function moDenHtml() {
    const max = Math.max(...[...DL.nguoi.values()].map((p) => p.doi));
    if (max < 3) return '';
    return `<div class="mo-den" role="group" aria-label="Mở đến đời"><span>Mở đến đời</span>${
      Array.from({ length: max - 1 }, (_, i) => i + 2).map((n) => `<button type="button" data-mo-den="${n}" class="${n === moDenDoi ? 'dang-chon' : ''}">${n}</button>`).join('')}</div>`;
  }
  function moDen(n) {
    moDenDoi = n; dongLai.clear();
    for (const p of DL.nguoi.values()) if (p.doi >= n && DL.conCay.has(p.id)) dongLai.add(p.id);
    veCay();
  }
  function veDanhSachCay() {
    const daVe = new Set();
    let h = CHU_THICH + moDenHtml() + DL.goc.filter(hienChi).map((g) => hangHtml(g, daVe)).join('');
    h += conLaiChuaVe(daVe).map((id) => hangHtml(id, daVe)).join('');
    cayDong.innerHTML = h;
  }
  cayDong.addEventListener('click', (e) => {
    const den = e.target.closest('[data-mo-den]');
    if (den) {
      const cuon = cayDong.querySelector('.mo-den').scrollLeft;
      moDen(+den.dataset.moDen);
      cayDong.querySelector('.mo-den').scrollLeft = cuon;
      return;
    }
    const nut = e.target.closest('[data-mo]');
    if (nut) {
      const id = nut.dataset.mo;
      dongLai.has(id) ? dongLai.delete(id) : dongLai.add(id);
      moDenDoi = 0;
      const truoc = nut.getBoundingClientRect().top;
      veCay();
      const sau = cayDong.querySelector(`[data-mo="${CSS.escape(id)}"]`);
      if (sau) cayDong.scrollTop += sau.getBoundingClientRect().top - truoc;   // giữ nguyên chỗ đang xem
      return;
    }
    const hang = e.target.closest('.hang, .vc-dong');
    if (hang) moChiTiet(hang.dataset.id);
  });
  // Cuộn xuống thì ẩn nút Danh sách/Sơ đồ cho đỡ che, cuộn lên thì hiện lại
  let cuonTruoc = 0;
  cayDong.addEventListener('scroll', () => {
    const y = cayDong.scrollTop;
    $('.che-do').classList.toggle('an', y > 60 && y > cuonTruoc);
    cuonTruoc = y;
  }, { passive: true });
  document.querySelectorAll('.che-do button').forEach((b) => {
    b.onclick = () => {
      cheDo = b.dataset.cheDo;
      try { localStorage.setItem('giapha-che-do', cheDo); } catch (_) { /* bỏ qua */ }
      veCay();
      $('.che-do').classList.remove('an'); cuonTruoc = cayDong.scrollTop;
      if (cheDo === 'so-do' && laDienThoai()) requestAnimationFrame(canGoc);
    };
  });
  // Có tổ tiên đang bị thu gọn?
  function hayBiDong(id) {
    const seen = new Set();
    for (let c = DL.chaCay.get(id); c && !seen.has(c); c = DL.chaCay.get(c)) {
      seen.add(c); if (dongLai.has(c)) return true;
    }
    return false;
  }

  /* ---------- Kéo / thu phóng ---------- */
  const khung = $('#khungCay'), sanKhau = $('#sanKhau');
  let tx = 0, ty = 0, sc = 1;
  const apDung = () => { sanKhau.style.transform = `translate(${tx}px,${ty}px) scale(${sc})`; };
  const kep = (v, a, b) => Math.max(a, Math.min(b, v));

  function zoomTai(ns, mx, my) {
    ns = kep(ns, 0.12, 2.5);
    tx = mx - (mx - tx) * (ns / sc); ty = my - (my - ty) * (ns / sc); sc = ns; apDung();
  }
  // Điện thoại: đặt người đứng đầu (cụ tổ, hoặc đầu chi đang lọc) ở giữa phía trên, cỡ chữ đọc được
  function canGoc() {
    const p = chiLoc && [...DL.nguoi.values()].find((x) => x.laNut && x.chi === chiLoc);
    const el = (p && sanKhau.querySelector(`.the[data-id="${CSS.escape(p.id)}"]`)) || sanKhau.querySelector('.the');
    if (!el) return;
    sc = 0.9; apDung();
    const r = el.getBoundingClientRect(), k = khung.getBoundingClientRect();
    tx += k.left + k.width / 2 - (r.left + r.width / 2);
    ty += k.top + 80 - r.top;
    apDung(); daCanSoDo = true;
  }
  function vuaManHinh() {
    const w = sanKhau.offsetWidth, h = sanKhau.offsetHeight;
    const vw = khung.clientWidth, vh = khung.clientHeight;
    if (!w || !vw) return false;
    sc = kep(Math.min(vw / w, vh / h, 1), 0.12, 1);
    if (sc < 0.45 && w > vw && laDienThoai()) { canGoc(); return true; }
    if (sc < 0.45 && w > vw) {            // cây quá rộng: ưu tiên dễ đọc, đặt phần gốc ở giữa
      sc = kep(Math.max(sc, 0.45), 0.12, 1);
    }
    tx = (vw - w * sc) / 2; ty = Math.max(cheDoCao(), h * sc < vh ? (vh - h * sc) / 2 : 10);
    apDung();
    return true;
  }
  // chừa chỗ cho nút Danh sách/Sơ đồ (và chú thích trên điện thoại)
  const cheDoCao = () => (laDienThoai() ? 100 : ($('.che-do').offsetHeight || 0) + 14);

  const conTro = new Map(); let keo = null, daKeo = false, khoangKep = 0;
  khung.addEventListener('pointerdown', (e) => {
    conTro.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (conTro.size === 1) { keo = { x: e.clientX, y: e.clientY, tx, ty }; daKeo = false; }
    if (conTro.size === 2) {
      const [a, b] = [...conTro.values()];
      khoangKep = Math.hypot(a.x - b.x, a.y - b.y);
    }
  });
  window.addEventListener('pointermove', (e) => {
    if (!conTro.has(e.pointerId)) return;
    conTro.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (conTro.size === 2) {
      const [a, b] = [...conTro.values()];
      const d = Math.hypot(a.x - b.x, a.y - b.y), r = khung.getBoundingClientRect();
      if (khoangKep) zoomTai(sc * d / khoangKep, (a.x + b.x) / 2 - r.left, (a.y + b.y) / 2 - r.top);
      khoangKep = d; daKeo = true; keo = null; return;
    }
    if (!keo) return;
    const dx = e.clientX - keo.x, dy = e.clientY - keo.y;
    if (!daKeo && Math.hypot(dx, dy) > 5) { daKeo = true; khung.classList.add('dang-keo'); }
    if (daKeo) { tx = keo.tx + dx; ty = keo.ty + dy; apDung(); }
  });
  const thaTro = (e) => {
    conTro.delete(e.pointerId);
    if (conTro.size < 2) khoangKep = 0;
    if (!conTro.size) { keo = null; khung.classList.remove('dang-keo'); }
  };
  window.addEventListener('pointerup', thaTro);
  window.addEventListener('pointercancel', thaTro);
  khung.addEventListener('wheel', (e) => {
    e.preventDefault();
    const r = khung.getBoundingClientRect();
    zoomTai(sc * Math.exp(-e.deltaY * 0.0015), e.clientX - r.left, e.clientY - r.top);
  }, { passive: false });

  khung.addEventListener('click', (e) => {
    if (daKeo) { daKeo = false; return; }
    const nut = e.target.closest('[data-mo]');
    if (nut) {
      const id = nut.dataset.mo;
      dongLai.has(id) ? dongLai.delete(id) : dongLai.add(id);
      giuViTri(nut, veCay);
      return;
    }
    const the = e.target.closest('.the');
    if (the) moChiTiet(the.dataset.id);
  });
  // Vẽ lại nhưng giữ nguyên vị trí của phần tử vừa bấm trên màn hình
  function giuViTri(el, fn) {
    const id = el.dataset.mo, truoc = el.getBoundingClientRect();
    fn();
    const sau = sanKhau.querySelector(`[data-mo="${CSS.escape(id)}"]`);
    if (!sau) return;
    const r = sau.getBoundingClientRect();
    tx += truoc.left - r.left; ty += truoc.top - r.top; apDung();
  }

  const zoomGiua = (f) => zoomTai(sc * f, khung.clientWidth / 2, khung.clientHeight / 2);
  $('#zoomVao').onclick = () => zoomGiua(1.25);
  $('#zoomRa').onclick = () => zoomGiua(0.8);
  $('#zoomVua').onclick = vuaManHinh;
  $('#moHet').onclick = () => { dongLai.clear(); veCay(); vuaManHinh(); };
  $('#thuHet').onclick = () => {
    dongLai.clear();
    for (const g of DL.goc) for (const c of DL.conCay.get(g) || []) if (DL.conCay.has(c)) dongLai.add(c);
    veCay(); vuaManHinh();
  };

  function denNguoi(id) {
    const p = DL.nguoi.get(id); if (!p) return;
    chuyenView('cay');
    // Người là dâu/rể: tìm đến người vợ/chồng trong họ
    let nut = id;
    if (!p.laNut) { const v = [...p.voChong].find((x) => DL.nguoi.get(x).laNut); if (v) nut = v; }
    const la = duoiLa(nut);
    if (la) nut = la;                 // con của con gái: chỉ đến chiếc lá (người mẹ)
    let doiVe = false;
    if (anBoiLoc(nut)) { datLocChi(''); doiVe = true; }   // người này đang bị bộ lọc chi ẩn đi
    const seen = new Set();
    for (let c = DL.chaCay.get(nut); c && !seen.has(c); c = DL.chaCay.get(c)) {
      seen.add(c); if (dongLai.delete(c)) doiVe = true;
    }
    if (doiVe) veCay();
    if (cheDo === 'danh-sach') {
      const hang = cayDong.querySelector(`.vc-dong[data-id="${CSS.escape(id)}"]`) || cayDong.querySelector(`.hang[data-id="${CSS.escape(nut)}"]`);
      if (!hang) return;
      hang.scrollIntoView({ block: 'center' });
      cayDong.querySelectorAll('.noi-bat').forEach((x) => x.classList.remove('noi-bat'));
      hang.classList.add('noi-bat');
      setTimeout(() => hang.classList.remove('noi-bat'), 3400);
      return;
    }
    const el = sanKhau.querySelector(`.the[data-id="${CSS.escape(id)}"]`) || sanKhau.querySelector(`.the[data-id="${CSS.escape(nut)}"]`);
    if (!el) return;
    sc = Math.max(sc, 0.85);
    apDung();
    const r = el.getBoundingClientRect(), k = khung.getBoundingClientRect();
    const choBangChiTiet = innerWidth >= 700 ? chiTiet.offsetWidth : 0;   // bảng chi tiết che bên phải
    tx += (k.left + (k.width - choBangChiTiet) / 2) - (r.left + r.width / 2);
    ty += (k.top + k.height / 3) - (r.top + r.height / 2);
    apDung();
    sanKhau.querySelectorAll('.noi-bat').forEach((x) => x.classList.remove('noi-bat'));
    el.classList.add('noi-bat');
    setTimeout(() => el.classList.remove('noi-bat'), 3400);
  }

  /* ======================= Chi tiết ======================= */
  const chiTiet = $('#chiTiet');
  function chip(id, vai, chuNha) {
    const p = DL.nguoi.get(id);
    return `<button class="chip ${p.gioi} ${/nuôi/.test(vai || '') ? 'nuoi' : ''}" data-xem="${esc(id)}">${p.gioi ? `<span class="gt-chu ${p.gioi}">${p.gioi === 'nam' ? KH_NAM : KH_NU}</span>` : ''}${vai ? `<em>${esc(vai)}</em> ` : ''}${chuNha && chuNha !== p ? tenVcHtml(p, chuNha) : esc(p.hoTen)}${p.namSinh ? ` <small>(${esc(p.namSinh)})</small>` : ''}</button>`;
  }
  /* ---------- Các đời trước: chuỗi tổ tiên theo dòng trên cây ---------- */
  function xungHo(k, gioi) {           // k = số đời tính ngược lên
    const nu = gioi === 'nu';
    if (k === 1) return nu ? 'Mẹ' : 'Cha';
    if (k === 2) return nu ? 'Bà' : 'Ông';
    if (k === 3) return nu ? 'Cụ bà' : 'Cụ ông';
    if (k === 4) return nu ? 'Kỵ bà' : 'Kỵ ông';
    return `Tổ ${k} đời trên`;
  }
  function toTienHtml(p) {
    // Dâu/rể không có tổ tiên trong họ: hiển thị các đời trước bên chồng (hoặc vợ)
    let moc = p, ben = '';
    if (!p.laNut && !DL.chaCay.has(p.id)) {
      const v = dsVoChong(p).find((x) => x.laNut);
      if (!v) return '';
      moc = v; ben = v.gioi === 'nam' ? 'chồng' : 'vợ';
    }
    const chuoi = [];
    const seen = new Set([moc.id]);
    for (let con = moc.id, ch = DL.chaCay.get(con); ch && !seen.has(ch); con = ch, ch = DL.chaCay.get(ch)) {
      seen.add(ch);
      chuoi.push({ id: ch, conId: con });
    }
    if (!chuoi.length && !ben) return '';
    const muc = (x, nhan, banThan) => {
      const a = DL.nguoi.get(x.id);
      let kem = '';
      if (x.conId) {                    // người kia (vợ/chồng) sinh ra đời kế tiếp
        const c = DL.nguoi.get(x.conId), kia = c.cha === x.id ? c.me : c.cha;
        if (kia) { const k = DL.nguoi.get(kia); kem = `${vaiVoChong(k, a)}: ${tenRieng(k, a) || CHUA_RO}`; }
      }
      return `<li class="${a.gioi} ${banThan ? 'ban-than' : ''} ${a.conNuoi ? 'nuoi-dong' : ''}">
        <button class="tt-muc" data-xem="${esc(a.id)}">
          ${anhHtml(a)}
          <span class="tt-chu"><small>Đời ${a.doi} · ${esc(nhan)}${a.conNuoi ? ' · con nuôi' : ''}</small><b>${esc(a.hoTen)}${tagTruong(a)}</b>
          ${namSong(a) || kem ? `<small>${esc([namSong(a), kem].filter(Boolean).join(' · '))}</small>` : ''}</span>
        </button></li>`;
    };
    const tenVai = (k, gioi) => {
      const v = xungHo(k, gioi);
      if (!ben) return v;
      return k === 1 ? `${v} ${ben}` : `${v} (bên ${ben})`;
    };
    const tren = chuoi.map((x, i) => {
      const a = DL.nguoi.get(x.id), laGoc = !DL.chaCay.has(x.id);
      const goc = a.gioi === 'nu' ? 'Tổ mẫu' : 'Thủy tổ';
      return muc(x, laGoc && i + 1 > 4 ? goc : tenVai(i + 1, a.gioi) + (laGoc ? ' · ' + goc : ''));
    }).reverse();
    if (ben) tren.push(muc({ id: moc.id }, ben === 'chồng' ? 'Chồng' : 'Vợ'));
    const tieuDe = ben ? `Các đời trước bên ${ben} (${chuoi.length + 1} đời)` : `Các đời trước (${chuoi.length} đời)`;
    return `<h3>${tieuDe}</h3>
      <ol class="to-tien">${tren.join('')}${muc({ id: p.id }, ben ? (p.gioi === 'nu' ? 'Bản thân · con dâu' : 'Bản thân · con rể') : 'Bản thân', true)}</ol>`;
  }

  function moChiTiet(id) {
    const p = DL.nguoi.get(id); if (!p) return;
    const dong = (nhan, gt) => (gt ? `<dt>${nhan}</dt><dd>${esc(gt)}</dd>` : '');
    const quanHe = (nhan, ds, vai, chuNha) => (ds.length ? `<h3>${nhan}</h3><div class="chip-ds">${ds.map((x) => chip(x, vai ? vai(x) : '', chuNha)).join('')}</div>` : '');
    const vcs = dsVoChong(p);
    const vaiCon = (x) => { const c = DL.nguoi.get(x);
      return (c.gioi === 'nam' ? 'Con trai' : c.gioi === 'nu' ? 'Con gái' : 'Con') + (c.conNuoi ? ' nuôi' : ''); };
    // Con: nếu có nhiều vợ/chồng thì chia nhóm theo mẹ (hoặc cha)
    let conHtml = '';
    if (vcs.length > 1 && p.con.length) {
      const nhom = new Map();
      for (const c of p.con) {
        const cc = DL.nguoi.get(c), kia = cc.cha === id ? cc.me : cc.cha;
        if (!nhom.has(kia || '')) nhom.set(kia || '', []);
        nhom.get(kia || '').push(c);
      }
      for (const [kia, ds] of nhom) {
        const k = kia && DL.nguoi.get(kia);
        conHtml += quanHe(k ? `Con với ${tenRieng(k, p) ? `${k.gioi === 'nam' ? 'ông' : 'bà'} ${esc(tenRieng(k, p))}` : vaiVoChong(k, p).toLowerCase()} (${ds.length})` : `Con (${ds.length})`, ds,
          vaiCon);
      }
    } else {
      conHtml = quanHe(`Con (${p.con.length})`, p.con,
        vaiCon);
    }
    const anhEm = [];
    for (const ch of [p.cha, p.me]) {
      if (!ch) continue;
      for (const c of DL.nguoi.get(ch).con) if (c !== id && !anhEm.includes(c)) anhEm.push(c);
    }
    const nguon = p.laNut ? '' : ' · Dâu/rể';
    $('#noiDungChiTiet').innerHTML = `
      <div class="ct-dau ${p.gioi}">
        ${anhHtml(p)}
        <h2>${esc(p.hoTen)}</h2>
        <div class="phu">${tenGioi(p) ? tenGioi(p) + ' · ' : ''}Đời thứ ${p.doi}${p.chi ? ' · ' + esc(p.chi) : ''}${nguon}${p.truong ? ' · ' + tagTruong(p) : ''}${p.conNuoi ? ' · <span class="tag-nuoi">Con nuôi</span>' : ''}${p.tenKhac ? ' · ' + esc(p.tenKhac) : ''}</div>
      </div>
      <div class="ct-than">
        <dl>
          ${dong('Giới tính', p.gioi === 'nam' ? 'Nam' : p.gioi === 'nu' ? 'Nữ' : '')}
          ${dong('Năm sinh', p.namSinh)}
          ${dong('Năm mất', p.namMat)}
          ${dong('Ngày giỗ', p.ngayGio ? p.ngayGio + ' (âm lịch)' : '')}
          ${dong('Nơi sinh', p.noiSinh)}
          ${dong('Nơi an táng', p.noiAnTang)}
          ${dong('Nghề nghiệp', p.ngheNghiep)}
          ${dong('Thuộc chi', p.chi)}
          ${p.conNuoi ? dong('Quan hệ', moTaCon(p) ? moTaCon(p).replace(/^c/, 'C') : 'Con nuôi') : ''}
        </dl>
        ${p.ghiChu ? `<h3>Ghi chú</h3><div class="ghi-chu">${esc(p.ghiChu)}</div>` : ''}
        ${toTienHtml(p)}
        ${quanHe(p.conNuoi ? 'Cha mẹ nuôi' : 'Cha mẹ', [p.cha, p.me].filter(Boolean), (x) => (x === p.cha ? 'Cha' : 'Mẹ') + (p.conNuoi ? ' nuôi' : ''), p.cha && DL.nguoi.get(p.cha))}
        ${quanHe(p.gioi === 'nu' ? 'Chồng' : p.gioi === 'nam' ? (vcs.length > 1 ? 'Các bà vợ' : 'Vợ') : 'Vợ / Chồng', vcs.map((v) => v.id), (x) => vaiVoChong(DL.nguoi.get(x), p), p)}
        ${conHtml}
        ${quanHe('Anh chị em', anhEm)}
        <div class="ct-hanh-dong"><button class="nut" data-den="${esc(id)}">Xem trên cây phả hệ</button></div>
      </div>`;
    const url = '#p=' + encodeURIComponent(id);
    // Thêm một bước vào lịch sử để nút Back (điện thoại) đóng bảng thay vì rời trang
    if (chiTiet.classList.contains('mo')) history.replaceState({ chiTiet: 1 }, '', url);
    else history.pushState({ chiTiet: 1 }, '', url);
    chiTiet.classList.add('mo');
    chiTiet.setAttribute('aria-hidden', 'false');
    chiTiet.scrollTop = 0;
  }
  function anChiTiet() {
    chiTiet.classList.remove('mo');
    chiTiet.setAttribute('aria-hidden', 'true');
  }
  function dongChiTiet() {
    if (!chiTiet.classList.contains('mo')) return;
    if (history.state && history.state.chiTiet) { history.back(); return; }   // popstate sẽ đóng
    anChiTiet();
    history.replaceState(null, '', location.pathname + location.search);
  }
  window.addEventListener('popstate', () => {
    if (chiTiet.classList.contains('mo') && !(history.state && history.state.chiTiet)) {
      anChiTiet();
      if (/#p=/.test(location.hash)) history.replaceState(null, '', location.pathname + location.search);
    }
  });
  $('#dongChiTiet').onclick = dongChiTiet;
  chiTiet.addEventListener('click', (e) => {
    const x = e.target.closest('[data-xem]'); if (x) return moChiTiet(x.dataset.xem);
    const d = e.target.closest('[data-den]');
    if (d) { if (laDienThoai()) dongChiTiet(); denNguoi(d.dataset.den); }
  });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') { dongChiTiet(); anKetQua(); } });

  /* ======================= Xem theo đời / ngày giỗ ======================= */
  const hoaDau = (t) => t.charAt(0).toUpperCase() + t.slice(1);
  // Dâu, rể: "Vợ ông Thân", "Chồng bà Hoa"
  function moTaDauRe(p) {
    const v = p.laNut ? null : dsVoChong(p)[0];
    return v ? (p.gioi === 'nam' ? `Chồng bà ${v.hoTen}` : `Vợ ông ${v.hoTen}`) : '';
  }
  // Một thẻ cho cả gia đình: người trong họ ở trên, vợ/chồng ở dưới
  function dongNguoiHtml(p, vc) {
    const phu = [p.chi, namSong(p), hoaDau(moTaCon(p)) || moTaDauRe(p)].filter(Boolean).join(' · ');
    return `<div class="dong-nguoi ${p.gioi} ${p.truong ? 'la-truong ' + p.truong : ''}">
      <div class="dn-chinh" data-xem="${esc(p.id)}">${anhHtml(p)}<div><b>${esc(p.hoTen)}${tagTruong(p)}</b><small>${esc(phu)}</small></div></div>
      ${vc.map((v) => `<div class="dn-vc ${v.gioi}" data-xem="${esc(v.id)}">${anhHtml(v)}<div><small>${vaiVoChong(v, p)}:</small> ${
        tenRieng(v, p) ? `<b>${esc(tenRieng(v, p))}</b>` : tenVcHtml(v, p)}${namSong(v) ? ` <small>· ${esc(namSong(v))}</small>` : ''}</div></div>`).join('')}
    </div>`;
  }
  function veTheoDoi() {
    const nhom = new Map();
    for (const p of DL.nguoi.values()) {
      if (chiLoc && p.chi !== chiLoc) continue;
      if (!nhom.has(p.doi)) nhom.set(p.doi, []);
      nhom.get(p.doi).push(p);
    }
    const ds = [...nhom.keys()].sort((a, b) => a - b);
    $('#view-doi').innerHTML = `<div class="nhay-doi" role="group" aria-label="Tới đời"><span>Đời</span>${ds.map((d) => `<button type="button" data-toi-doi="${d}">${d}</button>`).join('')}</div>` + '<div class="danh-sach">' + ds.map((d) => {
      const ng = nhom.get(d).sort((a, b) => (b.laNut - a.laNut) || (a.stt - b.stt));
      const daGhep = new Set();
      return `<h2 data-doi="${d}">Đời thứ ${d} <small>· ${ng.length} người</small></h2><div class="luoi">` +
        ng.map((p) => {
          if (daGhep.has(p)) return '';                 // đã nằm trong thẻ của chồng/vợ
          const vc = p.laNut ? dsVoChong(p).filter((v) => v.laNut || (ng.includes(v) && !daGhep.has(v))) : [];
          vc.forEach((v) => { if (!v.laNut) daGhep.add(v); });
          return dongNguoiHtml(p, vc);
        }).join('') + '</div>';
    }).join('') + '</div>';
    danhDauDoi();
  }
  // Tô nút của đời đang xem
  function danhDauDoi() {
    const v = $('#view-doi'), thanh = v.querySelector('.nhay-doi');
    if (!thanh || !thanh.offsetHeight) return;
    const moc = v.getBoundingClientRect().top + thanh.offsetHeight + 12;
    // h2 dính ở đầu nên đo theo khối thẻ ngay sau nó
    const h = [...v.querySelectorAll('h2[data-doi]')];
    const nay = h.filter((x) => x.nextElementSibling.getBoundingClientRect().top - x.offsetHeight <= moc + 12).pop() || h[0];
    for (const b of thanh.querySelectorAll('button')) {
      const chon = !!nay && b.dataset.toiDoi === nay.dataset.doi;
      if (chon && !b.classList.contains('dang-chon')) thanh.scrollLeft = b.offsetLeft - thanh.clientWidth / 2;
      b.classList.toggle('dang-chon', chon);
    }
  }
  $('#view-doi').addEventListener('scroll', danhDauDoi, { passive: true });
  $('#view-doi').addEventListener('click', (e) => {
    const b = e.target.closest('[data-toi-doi]'); if (!b) return;
    const v = $('#view-doi'), h = v.querySelector(`h2[data-doi="${b.dataset.toiDoi}"]`);
    v.scrollTop += h.nextElementSibling.getBoundingClientRect().top - v.getBoundingClientRect().top - h.offsetHeight - v.querySelector('.nhay-doi').offsetHeight - 8;
    danhDauDoi();
  });
  function veNgayGio() {
    const ds = [...DL.nguoi.values()].filter((p) => p.ngayGio && (!chiLoc || p.chi === chiLoc)).map((p) => {
      const m = p.ngayGio.match(/(\d{1,2})\D+(\d{1,2})/);
      return { p, ngay: m ? +m[1] : 99, thang: m ? +m[2] : 99 };
    }).sort((a, b) => (a.thang - b.thang) || (a.ngay - b.ngay));
    if (!ds.length) {
      $('#view-gio').innerHTML = chiLoc ? `<div class="danh-sach"><p>${esc(chiLoc)} chưa có ai được ghi ngày giỗ.</p></div>` : '<div class="danh-sach"><p>Chưa có ai được ghi ngày giỗ. Hãy điền cột <b>Ngày giỗ</b> (ví dụ <code>12/3</code>) trong bảng tính.</p></div>';
      return;
    }
    let thang = null, rows = '';
    for (const { p, thang: t } of ds) {
      if (t !== thang) { thang = t; rows += `<tr class="thang"><td colspan="5">${t === 99 ? 'Chưa rõ tháng' : 'Tháng ' + t + ' âm lịch'}</td></tr>`; }
      rows += `<tr data-xem="${esc(p.id)}"><td class="ngay">${esc(p.ngayGio)}</td><td><b>${esc(p.hoTen)}</b>
        <div class="chi-dd">${esc([`Đời ${p.doi}`, p.chi, namSong(p), p.noiAnTang].filter(Boolean).join(' · '))}</div></td>
        <td>Đời ${p.doi}${p.chi ? ' · ' + esc(p.chi) : ''}</td><td>${esc(namSong(p))}</td><td>${esc(p.noiAnTang)}</td></tr>`;
    }
    $('#view-gio').innerHTML = `<div class="danh-sach"><h2>Lịch ngày giỗ <small>· ${ds.length} cụ</small></h2>
      <table class="bang-gio"><thead><tr><th>Ngày (ÂL)</th><th>Họ tên</th><th>Đời</th><th>Năm</th><th>Nơi an táng</th></tr></thead>
      <tbody>${rows}</tbody></table></div>`;
  }
  for (const v of ['#view-doi', '#view-gio']) {
    $(v).addEventListener('click', (e) => { const x = e.target.closest('[data-xem]'); if (x) moChiTiet(x.dataset.xem); });
  }

  // Điện thoại: cuộn xuống thì đầu trang chỉ còn tên họ; xem sơ đồ thì luôn thu gọn
  function gonDauTrang() {
    const v = document.querySelector('.view.dang-hien'), soDo = v.id === 'view-cay' && cheDo === 'so-do';
    const o = v.id === 'view-cay' ? cayDong : v, dangGon = document.body.classList.contains('gon');
    const dai = o.scrollHeight - o.clientHeight > 300;
    document.body.classList.toggle('gon', soDo || (dai && o.scrollTop > (dangGon ? 4 : 90)));
  }
  for (const o of [cayDong, $('#view-doi'), $('#view-gio')]) o.addEventListener('scroll', gonDauTrang, { passive: true });
  // Chú thích: điện thoại lúc đầu ẩn; máy tính lúc đầu hiện và nhớ lựa chọn
  function datChuThich(mo) {
    $('#view-cay').classList.toggle('hien-chu-thich', mo);
    $('#nutChuThich').setAttribute('aria-expanded', mo);
    $('#nutChuThich').textContent = mo ? 'Ẩn chú thích' : 'Chú thích';
  }
  let hienChuThich = !laDienThoai();
  try { if (hienChuThich) hienChuThich = localStorage.getItem('giapha-chu-thich') !== 'an'; } catch (_) { /* bỏ qua */ }
  datChuThich(hienChuThich);
  $('#nutChuThich').onclick = () => {
    const mo = !$('#view-cay').classList.contains('hien-chu-thich');
    datChuThich(mo);
    if (!laDienThoai()) try { localStorage.setItem('giapha-chu-thich', mo ? 'hien' : 'an'); } catch (_) { /* bỏ qua */ }
    if (mo && cheDo === 'danh-sach') cayDong.scrollTop = 0;
  };
  // Điện thoại: chạm vào sơ đồ hoặc chính bảng chú thích thì bảng tự đóng
  khung.addEventListener('pointerdown', () => { if (laDienThoai()) datChuThich(false); });
  $('#view-cay').addEventListener('click', (e) => { if (laDienThoai() && e.target.closest('.chu-thich')) datChuThich(false); });
  function chuyenView(ten) {
    document.querySelectorAll('.tab-nut').forEach((b) => b.classList.toggle('dang-chon', b.dataset.view === ten));
    document.querySelectorAll('.view').forEach((v) => v.classList.toggle('dang-hien', v.id === 'view-' + ten));
    gonDauTrang(); danhDauDoi();
    if (ten === 'cay' && cheDo === 'so-do' && !daCanSoDo) requestAnimationFrame(() => { daCanSoDo = vuaManHinh(); });
  }

  /* ---------- Ô chọn chi ---------- */
  const locChi = $('#locChi');
  // Điện thoại: chọn chi bằng dãy nút thay cho ô thả xuống
  const chipChi = $('#chipChi');
  function veChipChi() {
    const ds = [...locChi.options].map((o) => o.value);
    chipChi.hidden = ds.length < 2;
    chipChi.innerHTML = ds.map((c) => `<button type="button" data-chi="${esc(c)}" class="${c === chiLoc ? 'dang-chon' : ''}">${c ? esc(c.replace(/^Chi\s+(?=\D)/, '')) : 'Tất cả'}</button>`).join('');
  }
  chipChi.addEventListener('click', (e) => { const x = e.target.closest('[data-chi]'); if (x) { locChi.value = x.dataset.chi; locChi.dispatchEvent(new Event('change')); } });
  function datLocChi(v) {
    chiLoc = v;
    locChi.value = v;
    veChipChi();
    if (DL) { veCay(); veTheoDoi(); veNgayGio(); }
  }
  locChi.addEventListener('change', () => {
    datLocChi(locChi.value);
    if (cheDo === 'so-do') requestAnimationFrame(vuaManHinh);
    else cayDong.scrollTop = 0;
  });
  document.querySelectorAll('.tab-nut').forEach((b) => { b.onclick = () => chuyenView(b.dataset.view); });

  /* ======================= Tìm kiếm ======================= */
  const oTim = $('#oTim'), ketQua = $('#ketQuaTim');
  let dsKetQua = [], chon = 0;
  function anKetQua() { ketQua.hidden = true; }
  function timKiem() {
    const q = timKhong(oTim.value);
    if (!q || !DL) { anKetQua(); return; }
    dsKetQua = [...DL.nguoi.values()].filter((p) => timKhong(p.hoTen + ' ' + p.tenKhac).includes(q))
      .sort((a, b) => a.doi - b.doi).slice(0, 15);
    chon = 0;
    ketQua.innerHTML = dsKetQua.length ? dsKetQua.map((p, i) => {
      return `<li data-i="${i}" class="${i === 0 ? 'chon' : ''}">${esc(p.hoTen)}
        <small>Đời ${p.doi}${p.chi ? ' · ' + esc(p.chi) : ''}${p.namSinh ? ' · sinh ' + esc(p.namSinh) : ''}${moTaCon(p) || moTaDauRe(p) ? ' · ' + esc(moTaCon(p) || moTaDauRe(p)) : ''}</small></li>`;
    }).join('') : '<li><small>Không tìm thấy</small></li>';
    ketQua.hidden = false;
  }
  function chonKetQua(i) {
    const p = dsKetQua[i]; if (!p) return;
    anKetQua(); oTim.blur(); denNguoi(p.id); moChiTiet(p.id);
  }
  oTim.addEventListener('input', timKiem);
  oTim.addEventListener('focus', timKiem);
  oTim.addEventListener('keydown', (e) => {
    if (ketQua.hidden) return;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      chon = kep(chon + (e.key === 'ArrowDown' ? 1 : -1), 0, dsKetQua.length - 1);
      ketQua.querySelectorAll('li').forEach((li, i) => li.classList.toggle('chon', i === chon));
    } else if (e.key === 'Enter') { e.preventDefault(); chonKetQua(chon); }
  });
  ketQua.addEventListener('mousedown', (e) => {
    const li = e.target.closest('li[data-i]'); if (li) { e.preventDefault(); chonKetQua(+li.dataset.i); }
  });
  oTim.addEventListener('blur', () => setTimeout(anKetQua, 150));

  /* ======================= Tải dữ liệu ======================= */
  // Link Google Sheets → link CSV
  function urlDuLieu() {
    const u = (CFG.sheetUrl || '').trim();
    if (!u) return null;
    if (/output=csv|format=csv|tqx=out:csv/.test(u)) return u;
    const gid = (u.match(/[#&?]gid=(\d+)/) || [])[1];
    let m = u.match(/\/spreadsheets\/d\/e\/([\w-]+)/);
    if (m) return `https://docs.google.com/spreadsheets/d/e/${m[1]}/pub?output=csv${gid ? '&single=true&gid=' + gid : ''}`;
    m = u.match(/\/spreadsheets\/d\/([\w-]+)/) || (/^[\w-]{25,}$/.test(u) ? [u, u] : null);
    if (m) {
      let q = `https://docs.google.com/spreadsheets/d/${m[1]}/gviz/tq?tqx=out:csv&headers=1`;
      if (CFG.sheetName) q += '&sheet=' + encodeURIComponent(CFG.sheetName);
      else if (gid) q += '&gid=' + gid;
      return q;
    }
    return u;
  }

  // Lấy ID file từ link Google Drive (file/d/…, open?id=…, spreadsheets/d/…)
  function idDrive(u) {
    const m = u.match(/\/(?:file|spreadsheets)\/d\/([\w-]{20,})/) || u.match(/[?&]id=([\w-]{20,})/);
    if (m) return m[1];
    return /^[\w-]{25,}$/.test(u) ? u : null;
  }

  // Chọn nguồn dữ liệu theo config.js: Excel trên Drive > Excel theo link > Google Sheets > dữ liệu mẫu
  function nguonDuLieu() {
    const ex = (CFG.excelUrl || '').trim();
    if (ex) {
      const id = /^https?:|^[\w-]{25,}$/.test(ex) ? idDrive(ex) : null;
      if (id) {
        if (!CFG.googleApiKey) {
          return { loi: 'Để đọc file Excel trên Google Drive cần điền googleApiKey trong config.js (xem HUONG_DAN.md).' };
        }
        return { ten: 'file Excel trên Google Drive', khoa: 'drive:' + id, tai: () => taiExcelDrive(id) };
      }
      return { ten: 'file Excel', khoa: ex, tai: () => taiExcelUrl(ex) };
    }
    const url = urlDuLieu();
    if (!url) return null;
    return {
      ten: 'Google Sheets', khoa: url,
      tai: async () => {
        const doc = async (u) => {
          const res = await fetch(u, { cache: 'no-store' });
          if (!res.ok) throw new Error(`Google Sheets trả về lỗi ${res.status}.`);
          const csv = await res.text();
          if (/^\s*</.test(csv)) throw new Error('Bảng tính chưa được chia sẻ công khai (Google trả về trang đăng nhập).');
          return docCSV(csv);
        };
        const cacTen = CFG.cacTrangTinh || [];
        const goc = url.match(/^(https:\/\/docs\.google\.com\/spreadsheets\/d\/[\w-]+\/gviz\/tq\?tqx=out:csv&headers=1)/);
        if (goc && cacTen.length && !CFG.sheetName) {
          // Google trả về trang đầu tiên khi không có trang mang tên đó, nên phải kiểm tra tiêu đề cột
          const kq = await Promise.all(cacTen.map(async (ten) => ({ ten, rows: await doc(`${goc[1]}&sheet=${encodeURIComponent(ten)}`) })));
          const trang = kq.filter((t) => laTrangChi(t.rows));
          if (trang.length) return { trang, thieu: kq.filter((t) => !trang.includes(t)).map((t) => t.ten) };
        }
        return doc(url);
      },
    };
  }

  /* ---------- Đọc file Excel ---------- */
  const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  let hua = null;
  function napSheetJS() {      // thư viện đọc Excel, chỉ tải khi cần
    if (window.XLSX) return Promise.resolve();
    return hua || (hua = new Promise((ok, loi) => {
      const s = document.createElement('script');
      s.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.mini.min.js';
      s.onload = ok;
      s.onerror = () => { hua = null; loi(new Error('Không tải được thư viện đọc Excel (kiểm tra kết nối mạng).')); };
      document.head.appendChild(s);
    }));
  }

  async function docExcel(buf) {
    await napSheetJS();
    const wb = XLSX.read(buf, { type: 'array' });
    const bang = (ten) => XLSX.utils.sheet_to_json(wb.Sheets[ten], { header: 1, raw: false, defval: '', blankrows: false })
      .map((r) => r.map((v) => String(v)));
    let ten = (CFG.tenTrangTinh || '').trim();
    if (ten) {
      if (!wb.Sheets[ten]) throw new Error(`File Excel không có trang tính "${ten}". Các trang tính hiện có: ${wb.SheetNames.join(', ')}.`);
    } else {
      const trang = wb.SheetNames.map((t) => ({ ten: t, rows: bang(t) })).filter((t) => laTrangChi(t.rows));
      if (trang.length) return { trang, thieu: [] };
      // Tự tìm trang tính có cột ID và Họ tên
      ten = wb.SheetNames.find((t) => {
        const r = bang(t)[0] || []; const c = timCot(r); return c.id != null && c.hoTen != null;
      }) || wb.SheetNames[0];
    }
    return bang(ten);
  }

  function loiDrive(status, info) {
    const e = (info && info.error) || {};
    const tat = [e.message, e.status, ...(e.errors || []).map((x) => x.reason), ...(e.details || []).map((x) => x.reason)].join(' ');
    if (/keyInvalid|API_KEY_INVALID|API key not valid/i.test(tat)) return new Error('googleApiKey trong config.js không hợp lệ.');
    if (/accessNotConfigured|SERVICE_DISABLED|has not been used|is disabled/i.test(tat)) return new Error('API key chưa được bật "Google Drive API" trong Google Cloud.');
    if (/referer|REFERRER_BLOCKED/i.test(tat)) return new Error('API key đang giới hạn trang web, chưa cho phép địa chỉ trang này.');
    if (status === 404 || /notFound/i.test(tat)) return new Error('Không tìm thấy file Excel, hoặc file chưa chia sẻ "Bất kỳ ai có đường liên kết đều xem được".');
    return new Error(`Google Drive trả về lỗi ${status}${e.message ? ': ' + e.message.replace(/\.+$/, '') : ''}.`);
  }

  async function taiExcelDrive(id) {
    const key = encodeURIComponent(CFG.googleApiKey);
    const goc = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(id)}`;
    let res = await fetch(`${goc}?alt=media&supportsAllDrives=true&key=${key}`, { cache: 'no-store' });
    if (!res.ok) {
      const info = await res.json().catch(() => ({}));
      const lyDo = (((info.error || {}).errors || [])[0] || {}).reason;
      if (lyDo !== 'fileNotDownloadable') throw loiDrive(res.status, info);
      // Đây là Google Trang tính (không phải .xlsx): nhờ Drive xuất ra Excel
      res = await fetch(`${goc}/export?mimeType=${encodeURIComponent(XLSX_MIME)}&key=${key}`, { cache: 'no-store' });
      if (!res.ok) throw loiDrive(res.status, await res.json().catch(() => ({})));
    }
    return docExcel(await res.arrayBuffer());
  }

  async function taiExcelUrl(url) {
    const res = await fetch(url, { cache: 'no-store' });
    if (!res.ok) throw new Error(`Không tải được file Excel (lỗi ${res.status}).`);
    return docExcel(await res.arrayBuffer());
  }

  function trangThai(txt, loi) {
    const el = $('#trangThai');
    el.textContent = txt;
    el.parentElement.classList.toggle('loi', !!loi);
  }

  function hienThi(rows) {
    DL = xayDung(rows);
    // Lần đầu: thu gọn từ đời cấu hình (điện thoại mặc định mở 3 đời cho dễ xem)
    const moDenDau = CFG.moRongDenDoi > 0 ? CFG.moRongDenDoi : (laDienThoai() ? 3 : 0);
    if (lanDauVe && moDenDau > 0) {
      for (const p of DL.nguoi.values()) if (p.doi >= moDenDau && DL.conCay.has(p.id)) dongLai.add(p.id);
      moDenDoi = moDenDau;
    }
    lanDauVe = false;
    const ds = [...DL.nguoi.values()];
    // Danh sách chi cho ô lọc
    const cacChi = [...new Set(ds.map((p) => p.chi).filter(Boolean))].sort(sapChi);
    locChi.hidden = !cacChi.length;
    locChi.innerHTML = '<option value="">Tất cả chi</option>' + cacChi.map((c) => `<option>${esc(c)}</option>`).join('');
    if (!cacChi.includes(chiLoc)) chiLoc = '';
    locChi.value = chiLoc;
    veChipChi();
    const soDoi = Math.max(...ds.map((p) => p.doi));
    const trongHo = ds.filter((p) => p.laNut).length;
    const soChi = new Set(ds.map((p) => p.chi).filter(Boolean)).size;
    $('#thongKe').innerHTML = [
      [ds.length, 'thành viên'], [soDoi, 'đời'], ...(soChi ? [[soChi, 'chi']] : []), [trongHo, 'người trong họ'], [ds.filter((p) => !daMat(p)).length, 'đang sống'],
    ].map(([n, t]) => `<div class="o"><b>${n}</b><span>${t}</span></div>`).join('');
    const nay = [...(DL.truongNay ? [['Trưởng họ hiện nay', DL.truongNay]] : []),
      ...[...DL.truongChiNay].sort((a, b) => sapChi(a[0], b[0])).map(([c, p]) => [`Trưởng ${c.replace(/^Chi/, 'chi')}`, p])];
    const oTruong = $('#truongNay');
    oTruong.hidden = !nay.length;
    oTruong.innerHTML = nay.map(([t, p]) => `<button type="button" data-xem="${esc(p.id)}">${esc(t)}: <b>${esc(p.hoTen)}</b> · đời ${p.doi}</button>`).join('');
    oTruong.onclick = (e) => { const x = e.target.closest('[data-xem]'); if (x) moChiTiet(x.dataset.xem); };
    veCay(); veTheoDoi(); veNgayGio();
    const cb = $('#canhBao');
    cb.hidden = !DL.canhBao.length;
    if (DL.canhBao.length) {
      cb.querySelector('summary').textContent = `⚠ ${DL.canhBao.length} lưu ý về dữ liệu`;
      cb.querySelector('ul').innerHTML = DL.canhBao.map((x) => `<li>${esc(x)}</li>`).join('');
    }
    if (chiTiet.classList.contains('mo')) {
      const id = decodeURIComponent((location.hash.match(/p=([^&]+)/) || [])[1] || '');
      DL.nguoi.has(id) ? moChiTiet(id) : dongChiTiet();
    }
  }

  function loiHtml(msg) {
    $('#sanKhau').innerHTML = cayDong.innerHTML = `<div class="thong-bao-loi"><h2>Không tải được dữ liệu</h2>
      <p>${esc(msg)}</p>
      <p>Hãy kiểm tra:</p><ul>
        <li>Link trong <code>config.js</code> đúng là link của file.</li>
        <li>File đã <b>Chia sẻ → Bất kỳ ai có đường liên kết → Người xem</b>.</li>
        <li>Với file Excel trên Google Drive: đã điền <code>googleApiKey</code> và bật Google Drive API.</li>
        <li>Dòng đầu tiên có các cột <b>ID</b> và <b>Họ tên</b>.</li>
      </ul></div>`;
    sanKhau.style.transform = 'none';
  }

  async function taiDuLieu(lamMoi) {
    await napAnh();
    const nguon = nguonDuLieu();
    if (!nguon) {
      hienThi(docCSV(window.MAU_CSV || ''));
      trangThai('Đang hiển thị DỮ LIỆU MẪU — điền link file Excel hoặc Google Sheets vào config.js để dùng dữ liệu của dòng họ.');
      return;
    }
    if (nguon.loi) { trangThai(nguon.loi, true); loiHtml(nguon.loi); return; }
    let cache = null;
    try { cache = JSON.parse(localStorage.getItem(KHOA_CACHE) || 'null'); } catch (_) { /* bỏ qua */ }
    if (cache && cache.khoa !== nguon.khoa) cache = null;
    if (cache && !DL && !lamMoi) {
      try { hienThi(cache.rows); } catch (_) { cache = null; }
    }
    trangThai(`Đang tải dữ liệu từ ${nguon.ten}…`);
    try {
      const rows = await nguon.tai();
      hienThi(rows);
      try { localStorage.setItem(KHOA_CACHE, JSON.stringify({ khoa: nguon.khoa, rows, luc: Date.now() })); } catch (_) { /* đầy bộ nhớ */ }
      trangThai(`Dữ liệu từ ${nguon.ten} · cập nhật lúc ${new Date().toLocaleTimeString('vi-VN')}`);
    } catch (err) {
      const msg = err instanceof TypeError ? `Không kết nối được tới ${nguon.ten} (mất mạng hoặc file chưa chia sẻ công khai).` : err.message;
      if (DL && cache) {
        trangThai(`${msg} Đang hiển thị bản lưu lúc ${new Date(cache.luc).toLocaleString('vi-VN')}.`, true);
      } else if (DL) {
        trangThai(msg, true);
      } else {
        trangThai(msg, true); loiHtml(msg);
      }
    }
  }

  /* ======================= Khởi động ======================= */
  document.title = CFG.tenDongHo;
  $('#tenDongHo').textContent = CFG.tenDongHo;
  $('#moTa').textContent = CFG.moTa || '';
  $('#nutTaiLai').onclick = () => taiDuLieu(true);

  taiDuLieu(false).then(() => {
    const id = decodeURIComponent((location.hash.match(/p=([^&]+)/) || [])[1] || '');
    if (DL && DL.nguoi.has(id)) { requestAnimationFrame(() => { denNguoi(id); moChiTiet(id); }); }
  });
})();
