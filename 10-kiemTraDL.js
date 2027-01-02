
// ===== Bảng kiểm tra dữ liệu (v2026.12.29) =====
// Liệt kê các chỗ thiếu/sai trong dữ liệu cư trú thuộc phạm vi được xem (khu vực phụ trách nếu là CSKV).
// Bấm vào dòng để mở hộ. Số CCCD/CMND hiển thị theo chế độ che số của phần mềm.
(function () {
    const T = x => String(x == null ? '' : x).trim();
    const E = s => (typeof escHtml === 'function' ? escHtml(s) : String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])));
    const CHE = s => (typeof cheSo === 'function' ? cheSo(s) : E(s));
    const GIAM = /đã chết|đã xóa|chuyển đi|bán nhà/i;
    const conO = tv => !GIAM.test(T(tv.trangThaiBienDong));
    const BD = s => (typeof boDauTiengViet === 'function' ? boDauTiengViet(s) : s).toLowerCase().replace(/\s+/g, ' ').trim();
    function ngay(s) {
        s = T(s); let m;
        if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s))) return new Date(+m[1], +m[2] - 1, +m[3]);
        if ((m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/.exec(s))) return new Date(+m[3], +m[2] - 1, +m[1]);
        if ((m = /^(\d{4})$/.exec(s))) return new Date(+m[1], 0, 1);
        return null;
    }
    const tuoi = s => { const d = ngay(s); if (!d) return null; const h = new Date(); let t = h.getFullYear() - d.getFullYear(); if (h < new Date(h.getFullYear(), d.getMonth(), d.getDate())) t--; return t; };
    const laChu = tv => /^chủ\s*hộ\b/i.test(T(tv.quanHe)) || /^ch[uủ]\s*h[oộ]$/i.test(T(tv.quanHe));
    const NHOM = [
        ['gopHo', '🔗 Hộ trùng chắc chắn (cùng HSCT + họ tên + số định danh chủ hộ + diện) — gộp được'],
        ['gopXemXet', '🔍 Nghi trùng (chung HSCT hoặc chung định danh chủ hộ, trường khác lệch) — cần so sánh, không gộp tự động'],
        ['chuHo', '👤 Hộ thiếu chủ hộ / nhiều chủ hộ'],
        ['ngayTT', '📅 Thường trú chưa có ngày ĐKTT'],
        ['giayTo', '🪪 Đủ 14 tuổi chưa có CCCD/ĐDCN và CMND'],
        ['tuyen', '🛣️ Địa chỉ chưa nhận ra tuyến/đường'],
        ['trungSo', '🟣 Trùng số CCCD/ĐDCN'],
        ['trungNguoi', '🟠 Trùng họ tên + ngày sinh (khác hộ)'],
        ['trungHo', '🏠 Hộ có thể nhập trùng (cùng địa chỉ + chủ hộ)'],
        ['khuVucChuaRo', '📍 Địa chỉ không nhận ra khu vực (đang lưu theo khu vực mặc định)'],
        ['dtChuaLK', '🔗 Đối tượng KV3 chưa liên kết được với hộ/nhân khẩu']
    ];
    let KQ = null, chon = 'tatCa';
    function quet() {
        const ds = typeof layDuLieuXuatBaoCaoDayDu === 'function' ? layDuLieuXuatBaoCaoDayDu() : (typeof danhSachHoGiaDinh !== 'undefined' ? danhSachHoGiaDinh : []);
        const L = []; const them = (nhom, ho, tv, mo) => L.push({ nhom, ho, tv, mo });
        const theoSo = {}, theoNguoi = {}, theoHo = {};
        ds.forEach(ho => {
            const tv = (ho.thanhVien || []).filter(conO);
            if (tv.length) {
                const chu = tv.filter(laChu);
                if (!chu.length) them('chuHo', ho, null, 'Không có thành viên nào ghi quan hệ “Chủ hộ”' + (T(ho.chuHo) ? ' (tên chủ hộ ở hồ sơ: ' + T(ho.chuHo) + ')' : ''));
                else if (chu.length > 1) them('chuHo', ho, null, chu.length + ' người cùng ghi “Chủ hộ”: ' + chu.map(t => T(t.hoTen)).join(', '));
            }
            tv.forEach(t => {
                if (T(ho.dienNghiepVu || 'Thường trú') === 'Thường trú' && !T(t.ngayDangKyTT) && !T(t.tuNgayTT)) them('ngayTT', ho, t, 'Chưa có ngày đăng ký thường trú (cần để chọn mẫu CT01/HK02 khi số hóa)');
                const tu = tuoi(t.ngaySinh);
                if (tu != null && tu >= 14 && !T(t.cccd) && !T(t.cmnd)) them('giayTo', ho, t, tu + ' tuổi — chưa có số CCCD/ĐDCN, chưa có CMND');
                const so = T(t.cccd).replace(/\s/g, '');
                if (so) (theoSo[so] = theoSo[so] || []).push({ ho, t });
                if (T(t.hoTen) && T(t.ngaySinh)) { const k = BD(t.hoTen) + '|' + T(t.ngaySinh); (theoNguoi[k] = theoNguoi[k] || []).push({ ho, t }); }
            });
            const tuyen = typeof window.kvTuyenCua === 'function' ? window.kvTuyenCua(ho) : '';
            if (!T(ho.diaChi)) them('tuyen', ho, null, 'Hộ chưa có địa chỉ');
            else if (!tuyen || /chưa xác định/i.test(tuyen)) them('tuyen', ho, null, 'Không nhận ra tuyến/đường từ địa chỉ: ' + T(ho.diaChi));
            if (T(ho.diaChi) && T(ho.chuHo)) { const k = BD(ho.diaChi) + '|' + BD(ho.chuHo); (theoHo[k] = theoHo[k] || []).push(ho); }
        });
        Object.entries(theoSo).forEach(([so, a]) => { if (a.length > 1) a.forEach(x => them('trungSo', x.ho, x.t, 'Số này còn ở ' + (a.length - 1) + ' người khác: ' + a.filter(y => y !== x).map(y => T(y.t.hoTen) + ' (' + T(y.ho.chuHo) + ')').join('; '))); });
        Object.values(theoNguoi).forEach(a => { const hs = new Set(a.map(x => x.ho.id)); if (hs.size > 1) a.forEach(x => them('trungNguoi', x.ho, x.t, 'Cùng họ tên + ngày sinh ở ' + (hs.size - 1) + ' hộ khác: ' + a.filter(y => y.ho.id !== x.ho.id).map(y => T(y.ho.chuHo) || '(hộ)').join('; '))); });
        // (v2026.12.39) hộ có địa chỉ không nhận ra khu vực — dễ bị xếp nhầm khu vực, CSKV khu vực đúng không thấy → nhập lại sinh trùng
        ds.forEach(ho => { try { if (T(ho.diaChi) && typeof layNhanKhuVucTuDiaChi === 'function' && !layNhanKhuVucTuDiaChi(ho.diaChi, ho.phuong)) them('khuVucChuaRo', ho, null, 'Địa chỉ “' + T(ho.diaChi) + '” không có tên khu vực/ấp — đang lưu ở: ' + (T(ho.khuVuc) || '(chưa có)') + (T(ho.o) ? ', ' + T(ho.o) : '') + '. Sửa địa chỉ cho đủ tên khu vực.'); } catch (e) { } });
        // đối tượng KV3 chưa liên kết được hộ (theo số định danh, họ tên + năm sinh)
        try { (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).forEach(d => { if (d.cd && d.cd.ketThuc) return; if (typeof dtTimHoCuaDoiTuong === 'function' && dtTimHoCuaDoiTuong(d) < 0) L.push({ nhom: 'dtChuaLK', ho: null, tv: null, dt: d, mo: 'Không tìm thấy hộ có người trùng số định danh hoặc họ tên + năm sinh — bổ sung số định danh/ngày sinh, hoặc gắn hộ từ chi tiết hộ' }); }); } catch (e) { }
        Object.values(theoHo).forEach(a => { if (a.length > 1) a.forEach(ho => them('trungHo', ho, null, a.length + ' hộ cùng địa chỉ và cùng tên chủ hộ — có thể nhập trùng, kiểm tra rồi xóa bớt')); });
        try { if (typeof gopTimNhom === 'function') gopTimNhom(ds).forEach(g => L.push({ nhom: g.chac ? 'gopHo' : 'gopXemXet', ho: g.ds[0], tv: null, gop: g.ds.map(h => h.id), chac: g.chac, mo: g.ds.length + ' hộ ' + g.lyDo + ': ' + g.ds.map(h => '“' + T(h.diaChi) + '”').join(' ↔ ') })); } catch (e) { }
        const thu = k => NHOM.findIndex(n => n[0] === k); L.sort((a, b) => thu(a.nhom) - thu(b.nhom));   // gom theo nhóm (không lặp tiêu đề nhóm)
        KQ = { ds, L, luc: new Date() };
    }
    function hang(x, i) {
        const t = x.tv;
        if (x.dt) return `<tr class="border-b border-gray-800 hover:bg-gray-800/60 cursor-pointer" onclick="ktdlMoDT('${E(x.dt.id)}')" title="Bấm để mở hồ sơ đối tượng">
<td class="p-1 text-gray-500">${i + 1}</td><td class="p-1"><span class="text-gray-500">(chưa có hộ)</span><div class="text-[10px] text-gray-500">${E(T(x.dt.noiOHienTai || x.dt.noiThuongTru))}</div></td>
<td class="p-1">${E(T(x.dt.hoTen))}<div class="text-[10px] text-gray-500">${E(T(x.dt.sinhNgay))} · ${E(T(x.dt.dienDoiTuong))}</div></td><td class="p-1 text-amber-200">${E(x.mo)}</td></tr>`;
        return `<tr class="border-b border-gray-800 hover:bg-gray-800/60 cursor-pointer" onclick="ktdlMoHo('${E(x.ho.id)}')" title="Bấm để mở hộ">
<td class="p-1 text-gray-500">${i + 1}</td><td class="p-1">${E(T(x.ho.chuHo) || '(chưa có tên chủ hộ)')}<div class="text-[10px] text-gray-500">${E(T(x.ho.diaChi))}</div></td>
<td class="p-1">${t ? E(T(t.hoTen)) + '<div class="text-[10px] text-gray-500">' + E(T(t.ngaySinh)) + (T(t.cccd) ? ' · ' + CHE(t.cccd) : '') + '</div>' : '<span class="text-gray-500">(cả hộ)</span>'}</td>
<td class="p-1 text-amber-200">${E(x.mo)}${x.gop ? ` <button type="button" onclick="event.stopPropagation();gopMo(${E(JSON.stringify(x.gop))})" class="ml-1 ${x.chac ? 'bg-amber-700 hover:bg-amber-600' : 'bg-sky-800 hover:bg-sky-700'} text-white px-2 py-0.5 rounded">${x.chac ? '🔗 Gộp' : '🔍 So sánh'}</button>` : ''}</td></tr>`;
    }
    function ve() {
        const el = document.getElementById('ktdlND'); if (!el || !KQ) return;
        const dem = {}; KQ.L.forEach(x => dem[x.nhom] = (dem[x.nhom] || 0) + 1);
        const nut = (k, ten, n) => `<button type="button" onclick="ktdlChon('${k}')" class="px-2 py-1 rounded text-xs ${chon === k ? 'bg-amber-700 text-white' : 'bg-gray-800 text-gray-200 hover:bg-gray-700'}">${ten} <b>${n}</b></button>`;
        const loc = chon === 'tatCa' ? KQ.L : KQ.L.filter(x => x.nhom === chon), toiDa = 500;
        let h = `<p class="text-gray-400 text-xs mb-2">Đã quét ${KQ.ds.length} hộ trong phạm vi được xem lúc ${KQ.luc.toLocaleTimeString('vi-VN')}. ${KQ.L.length ? 'Bấm vào một dòng để mở hộ và sửa.' : ''}</p>
<div class="flex flex-wrap gap-1 mb-2">${nut('tatCa', 'Tất cả', KQ.L.length)}${NHOM.map(([k, ten]) => nut(k, ten, dem[k] || 0)).join('')}</div>`;
        if (!loc.length) h += '<p class="text-emerald-400 p-3">✅ Không có mục nào cần kiểm tra trong nhóm này.</p>';
        else {
            let nhomTr = '';
            h += '<table class="w-full text-xs"><thead><tr class="text-gray-400 text-left border-b border-gray-700"><th class="p-1">#</th><th class="p-1">Hộ</th><th class="p-1">Người</th><th class="p-1">Cần kiểm tra</th></tr></thead><tbody>';
            loc.slice(0, toiDa).forEach((x, i) => {
                if (chon === 'tatCa' && x.nhom !== nhomTr) { nhomTr = x.nhom; h += `<tr><td colspan="4" class="pt-2 pb-1 font-bold text-amber-300">${E((NHOM.find(n => n[0] === x.nhom) || [])[1])} (${dem[x.nhom]})</td></tr>`; }
                h += hang(x, i);
            });
            h += '</tbody></table>';
            if (loc.length > toiDa) h += `<p class="text-gray-500 text-xs mt-1">Đang hiện ${toiDa}/${loc.length} dòng — tải Excel để xem đủ.</p>`;
        }
        el.innerHTML = h;
    }
    function modal() {
        let d = document.getElementById('ktdlModal'); if (d) return d;
        d = document.createElement('div'); d.id = 'ktdlModal'; d.className = 'fixed inset-0 bg-black/85 hidden flex items-center justify-center p-2 z-[60]';
        d.innerHTML = `<div class="glass-card w-full max-w-4xl rounded-xl shadow-2xl p-4 text-sm max-h-[92vh] flex flex-col">
<div class="flex justify-between items-center border-b border-gray-700 pb-2 mb-2"><h3 class="font-bold text-amber-400">🧹 Bảng kiểm tra dữ liệu cư trú</h3><button onclick="ktdlDong()" class="text-gray-300 hover:text-white font-bold text-xl">&times;</button></div>
<div class="flex flex-wrap gap-2 mb-2"><button onclick="ktdlMo()" class="btn-chinh px-3 py-1.5 rounded font-bold">🔄 Quét lại</button><button onclick="ktdlExcel()" class="bg-emerald-700 hover:bg-emerald-600 px-3 py-1.5 rounded">📗 Tải Excel</button><button onclick="gopTatCa()" class="bg-amber-700 hover:bg-amber-600 px-3 py-1.5 rounded" title="Chỉ gộp nhóm cùng HSCT + họ tên + số định danh chủ hộ + diện">🔗 Gộp tất cả hộ trùng chắc chắn</button><button onclick="gopHoanTac()" class="bg-gray-700 hover:bg-gray-600 px-3 py-1.5 rounded">↩️ Hoàn tác lần gộp gần nhất</button>
<span class="text-xs text-gray-500 self-center">Quét trên dữ liệu đã tải về máy — không tốn thêm lượt đọc máy chủ.</span></div>
<div id="ktdlND" class="overflow-y-auto flex-1"></div></div>`;
        document.body.appendChild(d); return d;
    }
    window.ktdlMo = function () { const d = modal(); d.classList.remove('hidden'); document.getElementById('ktdlND').innerHTML = '<p class="text-gray-500 p-3">⏳ Đang quét…</p>'; setTimeout(() => { try { quet(); ve(); } catch (e) { document.getElementById('ktdlND').innerHTML = '<p class="text-rose-400 p-3">Không quét được: ' + E(e.message || e) + '</p>'; } }, 30); };
    window.ktdlDong = () => { const d = document.getElementById('ktdlModal'); if (d) d.classList.add('hidden'); };
    window.ktdlChon = k => { chon = k; ve(); };
    window.ktdlMoDT = function (id) { ktdlDong(); if (typeof moFormDoiTuong === 'function') moFormDoiTuong(id); };
    window.ktdlMoHo = function (id) {
        const idx = (typeof danhSachHoGiaDinh !== 'undefined' ? danhSachHoGiaDinh : []).findIndex(h => h.id === id);
        if (idx === -1) return alert('Không tìm thấy hộ này (có thể đã bị xóa hoặc ngoài phạm vi).');
        ktdlDong();
        if (typeof xemChiTiet === 'function') xemChiTiet(idx);
    };
    window.ktdlExcel = async function () {
        if (!KQ) quet();
        if (typeof ExcelJS === 'undefined') return alert('Chưa nạp được thư viện Excel.');
        const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('Kiem tra du lieu');
        const che = typeof xuatCheSoBat === 'function' && xuatCheSoBat(), cs = s => { s = T(s); return che && typeof cheSoRaw === 'function' ? cheSoRaw(s) : s; };
        ws.addRow(['STT', 'Nhóm', 'Chủ hộ', 'Địa chỉ', 'Họ tên', 'Ngày sinh', 'Số CCCD/ĐDCN', 'Cần kiểm tra']).font = { bold: true };
        KQ.L.forEach((x, i) => ws.addRow([i + 1, (NHOM.find(n => n[0] === x.nhom) || [, ''])[1].replace(/^\S+\s/, ''), x.ho ? T(x.ho.chuHo) : '', x.ho ? T(x.ho.diaChi) : T(x.dt && (x.dt.noiOHienTai || x.dt.noiThuongTru)), x.tv ? T(x.tv.hoTen) : x.dt ? T(x.dt.hoTen) : '', x.tv ? T(x.tv.ngaySinh) : x.dt ? T(x.dt.sinhNgay) : '', x.tv ? cs(x.tv.cccd) : x.dt ? cs(x.dt.soDinhDanh) : '', x.mo]));
        [6, 30, 24, 40, 24, 12, 16, 60].forEach((w, i) => ws.getColumn(i + 1).width = w);
        const nx = wb.addWorksheet('NguonXuat');
        nx.addRow(['Xuất bởi', (typeof currentUser !== 'undefined' && currentUser && currentUser.email) || '']); nx.addRow(['Thời điểm', new Date().toLocaleString('vi-VN')]);
        const blob = new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'Kiem_tra_du_lieu_cu_tru_' + new Date().toISOString().slice(0, 10) + '.xlsx'; document.body.appendChild(a); a.click(); a.remove();
        try { ghiNhatKy('Xuất bảng kiểm tra dữ liệu (Excel)', KQ.L.length + ' mục' + (che ? ' (che số)' : '')); } catch (e) { }
    };
    window.__ktdl = { quet: () => { quet(); return KQ; } };
})();
