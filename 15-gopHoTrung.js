
// ===== Gộp hộ trùng (v2026.12.43) =====
// Hộ trùng thường do cùng 1 hộ được nhập 2 lần với địa chỉ viết khác nhau (VD “B3” và “CCB3”, “Chung cư B3”) khi lần nhập
// trước chưa thấy hộ cũ (khác Ô/khu vực, máy chủ hết hạn mức → chỉ thấy dữ liệu trên máy). Nhận diện theo SỐ HSCT hoặc SỐ ĐỊNH
// DANH CỦA CHỦ HỘ. Gộp = giữ 1 hộ, nhập thêm nhân khẩu & mọi thông tin còn thiếu từ hộ kia (lịch sử kiểm tra, ảnh, tọa độ,
// ghi chú…), chuyển các hồ sơ đang gắn với hộ kia (đối tượng KV3, tạm vắng, hồ sơ xóa ĐKTT, sổ giao nhận, thủ tục) sang hộ giữ lại,
// rồi mới xóa hộ kia.
(function () {
    const T = x => String(x == null ? '' : x).trim();
    const E = s => (typeof escHtml === 'function' ? escHtml(s) : String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])));
    const BD = s => (typeof boDauTiengViet === 'function' ? boDauTiengViet(s) : String(s)).toLowerCase().replace(/[^a-z0-9]+/g, '');
    const so = s => T(s).replace(/\D/g, '');
    const hs = s => (typeof dcHsct === 'function' ? dcHsct(s) : T(s).replace(/\s+/g, '').toUpperCase());
    const hsTam = s => (typeof dcHsctTam === 'function' ? dcHsctTam(s) : !s);
    const chuCua = h => (h.thanhVien || []).find(t => /^chủ\s*hộ/i.test(T(t.quanHe))) || {};
    const LIEN_KET = ['doi_tuong_quan_ly', 'khai_bao_tam_vang', 'ho_so_xoa_dktt', 'so_giao_nhan_ho_so', 'thu_tuc_cu_tru'];
    // điểm “giá trị” của 1 hộ để chọn hộ giữ lại: nhiều lịch sử, có tọa độ/ảnh, nhiều nhân khẩu
    const diem = h => (h.lichSuKiemTra || []).length * 3 + (h.gpsXacNhan ? 5 : h.gps ? 2 : 0) + (h.anhNha ? 3 : 0) + (h.thanhVien || []).length + (T(h.ghiChu) ? 1 : 0) + (T(h.tuyen) ? 1 : 0);

    // ---- tìm các nhóm hộ trùng ----
    // CHẮC CHẮN TRÙNG (được gộp, kể cả gộp hàng loạt): cùng SỐ HSCT + cùng HỌ TÊN CHỦ HỘ + cùng SỐ ĐỊNH DANH CHỦ HỘ + cùng diện.
    // KHÔNG dùng địa chỉ để kết luận trùng (“B3” có thể là đường B3, khác “Chung cư B3”).
    // NGHI TRÙNG (chỉ so sánh, gộp từng nhóm sau khi CSKV xác nhận): chung HSCT hoặc chung số định danh chủ hộ nhưng các trường kia khác/thiếu.
    const khoaChac = h => { const x = hs(h.hsct), c = so(chuCua(h).cccd), t = BD(T(h.chuHo) || chuCua(h).hoTen); return x && !hsTam(x) && c.length === 12 && t ? [x, t, c, T(h.dienNghiepVu || 'Thường trú')].join('|') : ''; };
    window.gopSoSanh = function (ds) {
        const c0 = chuCua(ds[0]), k = (f) => ds.every(h => f(h) && f(h) === f(ds[0]));
        return { hsct: k(h => hs(h.hsct) && !hsTam(hs(h.hsct)) ? hs(h.hsct) : ''), ten: k(h => BD(T(h.chuHo) || chuCua(h).hoTen)), cccd: k(h => so(chuCua(h).cccd).length === 12 ? so(chuCua(h).cccd) : ''), dien: k(h => T(h.dienNghiepVu || 'Thường trú')) };
    };
    window.gopTimNhom = function (ds) {
        ds = ds || (typeof danhSachHoGiaDinh !== 'undefined' ? danhSachHoGiaDinh : []);
        const chac = {}, daChac = new Set();
        ds.forEach(h => { const k = khoaChac(h); if (k) (chac[k] = chac[k] || []).push(h); });
        const kq = [];
        Object.values(chac).forEach(a => { if (a.length > 1) { a.forEach(h => daChac.add(h.id)); kq.push({ ds: a.slice().sort((x, y) => diem(y) - diem(x)), chac: true, lyDo: 'cùng HSCT, họ tên và số định danh chủ hộ' }); } });
        // nghi trùng
        const theoHs = {}, theoCD = {};
        ds.forEach(h => {
            const x = hs(h.hsct); if (x && !hsTam(x)) (theoHs[x] = theoHs[x] || []).push(h);
            const c = so(chuCua(h).cccd); if (c.length === 12) (theoCD[c + '|' + T(h.dienNghiepVu || 'Thường trú')] = theoCD[c + '|' + T(h.dienNghiepVu || 'Thường trú')] || []).push(h);
        });
        const daXet = new Set();
        [[theoHs, 'chung số HSCT'], [theoCD, 'chung số định danh chủ hộ']].forEach(([bang, ly]) => Object.values(bang).forEach(a => {
            if (a.length < 2) return; const ids = a.map(h => h.id).sort().join(',');
            if (daXet.has(ids)) return; daXet.add(ids);
            if (a.every(h => daChac.has(h.id)) && new Set(a.map(khoaChac)).size === 1) return;   // đã nằm trọn trong 1 nhóm chắc chắn
            const ss = gopSoSanh(a), khac = [!ss.hsct && 'HSCT', !ss.ten && 'họ tên chủ hộ', !ss.cccd && 'số định danh chủ hộ', !ss.dien && 'diện'].filter(Boolean);
            kq.push({ ds: a.slice().sort((x, y) => diem(y) - diem(x)), chac: false, lyDo: ly + ' — khác/thiếu: ' + khac.join(', ') });
        }));
        return kq;
    };

    // ---- gộp dữ liệu 2 hộ (thuần dữ liệu, không ghi máy chủ) ----
    function cungNguoi(a, b) {
        const ca = so(a.cccd), cb = so(b.cccd); if (ca && cb) return ca === cb;
        const ma = so(a.cmnd), mb = so(b.cmnd); if (ma && mb && ma === mb) return true;
        const nam = s => (String(s || '').match(/(\d{4})/) || [])[1] || '';
        return BD(a.hoTen) && BD(a.hoTen) === BD(b.hoTen) && (!nam(a.ngaySinh) || !nam(b.ngaySinh) || nam(a.ngaySinh) === nam(b.ngaySinh));
    }
    window.gopDuLieu = function (giu, bo, diaChi) {
        const r = JSON.parse(JSON.stringify(giu)), tv = r.thanhVien = (r.thanhVien || []).slice(); let them = 0, bs = 0;
        (bo.thanhVien || []).forEach(m => {
            const x = tv.find(t => cungNguoi(t, m));
            if (x) { Object.keys(m).forEach(k => { if ((x[k] === undefined || x[k] === null || T(x[k]) === '') && T(m[k]) !== '') { x[k] = m[k]; bs++; } }); }
            else { tv.push(JSON.parse(JSON.stringify(m))); them++; }
        });
        Object.keys(bo).forEach(k => { if (['id', 'thanhVien', 'lichSuKiemTra', 'ghiChu', 'diaChi', 'capNhatLuc', 'ngayTao'].includes(k)) return; if ((r[k] === undefined || r[k] === null || T(r[k]) === '') && bo[k] != null && T(bo[k]) !== '') r[k] = bo[k]; });
        if (!r.gpsXacNhan && bo.gpsXacNhan && bo.gps) { r.gps = bo.gps; r.gpsXacNhan = true; }
        const ls = (r.lichSuKiemTra || []).concat(bo.lichSuKiemTra || []), da = new Set();
        r.lichSuKiemTra = ls.filter(k => { const key = T(k.ngay).slice(0, 16) + '|' + T(k.kq); if (da.has(key)) return false; da.add(key); return true; }).sort((a, b) => String(a.ngay).localeCompare(String(b.ngay))).slice(-60);
        if (String(bo.ngayKiemTraGanNhat || '') > String(r.ngayKiemTraGanNhat || '')) { r.ngayKiemTraGanNhat = bo.ngayKiemTraGanNhat; r.loaiKiemTraGanNhat = bo.loaiKiemTraGanNhat; }
        const gc = [T(r.ghiChu), T(bo.ghiChu)].filter((x, i, a) => x && a.indexOf(x) === i); if (gc.length) r.ghiChu = gc.join(' | ');
        if (T(diaChi)) r.diaChi = T(diaChi);
        const ch = tv.filter(t => /^chủ\s*hộ/i.test(T(t.quanHe)));
        if (ch.length > 1) ch.slice(1).forEach(t => { if (!T(r.ghiChu).includes('CẦN KIỂM TRA CHỦ HỘ')) r.ghiChu = '⚠️ CẦN KIỂM TRA CHỦ HỘ (sau khi gộp hộ)' + (r.ghiChu ? ' | ' + r.ghiChu : ''); });
        return { ho: r, them, bs };
    };

    // ---- ghi máy chủ: lưu hộ giữ lại, chuyển liên kết, xóa hộ kia ----
    const HT_KHOA = 'gopHoanTac_v1';
    let htLan = null;   // bản hoàn tác của lần gộp đang làm: hộ giữ (trước khi gộp), hộ bị xóa, hồ sơ liên kết đã chuyển
    function htGhiMay() { try { localStorage.setItem(HT_KHOA, JSON.stringify(htLan)); return true; } catch (e) { return false; } }
    async function gopGhi(giu, bo, diaChi) {
        const { ho, them, bs } = gopDuLieu(giu, bo, diaChi);
        if (htLan) { if (!htLan.giu.some(x => x.id === giu.id)) htLan.giu.push(JSON.parse(JSON.stringify(giu))); htLan.bo.push(JSON.parse(JSON.stringify(bo))); }
        await luuHoLenFirestore(ho);
        let chuyen = 0, loi = [];
        // đối tượng KV3 trong bộ nhớ (không tốn lượt đọc)
        try { const dt = (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).filter(d => d.hoId === bo.id); for (const d of dt) { await dbFirestore.collection('doi_tuong_quan_ly').doc(d.id).set({ hoId: giu.id }, { merge: true }); d.hoId = giu.id; chuyen++; if (htLan) htLan.lk.push(['doi_tuong_quan_ly', d.id, bo.id]); } } catch (e) { loi.push('KV3: ' + (e.code || e.message)); }
        for (const c of LIEN_KET.slice(1)) {
            try { const sn = await dbFirestore.collection(c).where('phuong', '==', khuVucHienTai).where('hoId', '==', bo.id).get(); for (const d of sn.docs) { await d.ref.set({ hoId: giu.id }, { merge: true }); chuyen++; if (htLan) htLan.lk.push([c, d.id, bo.id]); } }
            catch (e) { if (!/permission|index/i.test(String(e.code || e.message))) loi.push(c + ': ' + (e.code || e.message)); }
        }
        if (htLan) htGhiMay();   // lưu bản hoàn tác TRƯỚC khi xóa
        await dbFirestore.collection('households').doc(bo.id).delete();
        try { ghiNhatKy('Gộp hộ trùng', 'Giữ ' + T(giu.chuHo) + ' — ' + T(ho.diaChi) + ' | bỏ ' + T(bo.diaChi) + ' | thêm ' + them + ' nhân khẩu, bổ sung ' + bs + ' trường, chuyển ' + chuyen + ' hồ sơ liên kết', giu.id); } catch (e) { }
        return { them, bs, chuyen, loi };
    }
    function ngat() { let n = false; try { if (typeof huyLangNgheHoGiaDinh === 'function' && huyLangNgheHoGiaDinh) { huyLangNgheHoGiaDinh(); huyLangNgheHoGiaDinh = null; n = true; } } catch (e) { } return () => { if (n) try { dangKyLangNgheHoGiaDinh(); } catch (e) { } }; }

    function taiBanHT(dsHo) {
        try {
            const goi = dsHo ? { loai: 'SAO_LUU_QUAN_LY_DIA_BAN', phienBan: 2, ngayXuat: new Date().toISOString(), phamVi: khuVucHienTai + ' - truoc khi gop ho trung', ghiChu: 'Các hộ trước khi gộp — khôi phục bằng Hệ thống ▸ Khôi phục sao lưu nếu cần', soLuongHo: dsHo.length, duLieu: dsHo } : { loai: 'SAO_LUU_QUAN_LY_DIA_BAN', phienBan: 2, ngayXuat: new Date().toISOString(), phamVi: khuVucHienTai + ' - ho da xoa khi gop', ghiChu: 'Các hộ đã xóa khi gộp (máy không đủ chỗ lưu bản hoàn tác)', soLuongHo: htLan.bo.length, duLieu: htLan.bo };
            return window.bmTaiJsonMaHoa(goi, (dsHo ? 'SaoLuu_truoc_gop_ho_' : 'HoanTac_gop_ho_') + new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-') + '.json');   // (v2026.12.46) bắt buộc mật khẩu
        } catch (e) { }
    }
    window.gopHoanTac = async function () {
        let ht = null; try { ht = JSON.parse(localStorage.getItem(HT_KHOA) || 'null'); } catch (e) { }
        if (!ht || !ht.bo || !ht.bo.length) return alert('Không có lần gộp nào để hoàn tác trên máy này.');
        if (!confirm('Hoàn tác lần gộp lúc ' + new Date(ht.luc).toLocaleString('vi-VN') + ': khôi phục ' + ht.bo.length + ' hộ đã xóa, trả ' + ht.giu.length + ' hộ giữ lại về như trước khi gộp, trả ' + ht.lk.length + ' hồ sơ liên kết về hộ cũ?')) return;
        const noiLai = ngat(); let loi = 0;
        try {
            for (const h of ht.bo.concat(ht.giu)) { try { const { id, ...du } = h; await dbFirestore.collection('households').doc(id).set(du); } catch (e) { loi++; } }
            for (const [c, id, hoCu] of ht.lk) { try { await dbFirestore.collection(c).doc(id).set({ hoId: hoCu }, { merge: true }); const d = c === 'doi_tuong_quan_ly' && typeof danhSachDoiTuong !== 'undefined' && danhSachDoiTuong.find(x => x.id === id); if (d) d.hoId = hoCu; } catch (e) { loi++; } }
        } finally { noiLai(); }
        try { localStorage.removeItem(HT_KHOA); ghiNhatKy('Hoàn tác gộp hộ trùng', ht.bo.length + ' hộ khôi phục' + (loi ? ', ' + loi + ' lỗi' : '')); } catch (e) { }
        alert((loi ? '⚠️ Hoàn tác xong, ' + loi + ' mục lỗi.' : '✅ Đã hoàn tác lần gộp.'));
    };
    // ---- hộp gộp 1 nhóm ----
    const ttHo = h => `<b>${E(T(h.chuHo))}</b> · HSCT ${E(typeof cheSoRaw === 'function' ? cheSoRaw(h.hsct || '') : h.hsct || '')} · ${E(T(h.dienNghiepVu))}<br><span class="text-gray-400">${(h.thanhVien || []).length} nhân khẩu · ${(h.lichSuKiemTra || []).length} lần kiểm tra · ${h.gpsXacNhan ? 'có tọa độ' : h.gps ? 'tọa độ chưa xác nhận' : 'chưa có tọa độ'}${h.anhNha ? ' · có ảnh' : ''} · ${E(T(h.khuVuc))}${T(h.o) ? ', ' + E(h.o) : ''}</span>`;
    window.gopMo = function (ids) {
        const all = typeof danhSachHoGiaDinh !== 'undefined' ? danhSachHoGiaDinh : [];
        const ds = ids.map(id => all.find(h => h.id === id)).filter(Boolean).sort((a, b) => diem(b) - diem(a));
        if (ds.length < 2) return alert('Không tìm thấy đủ hộ để gộp (có thể đã gộp hoặc bị xóa).');
        let d = document.getElementById('gopModal'); if (d) d.remove();
        d = document.createElement('div'); d.id = 'gopModal'; d.className = 'fixed inset-0 bg-black/85 flex items-center justify-center p-3 z-[85]';
        const dcs = [...new Set(ds.map(h => T(h.diaChi)).filter(Boolean))], ss = gopSoSanh(ds), chac = ss.hsct && ss.ten && ss.cccd && ss.dien;
        const dau = ok => ok ? '<span class="text-emerald-400">✓ giống</span>' : '<span class="text-rose-400 font-bold">✗ KHÁC/THIẾU</span>';
        const bang = `<table class="w-full text-[11px] mb-2 border border-gray-700"><tr class="text-gray-400"><td class="p-1"></td>${ds.map((h, i) => `<td class="p-1">Hộ ${i + 1}</td>`).join('')}<td class="p-1">So sánh</td></tr>
<tr><td class="p-1 text-gray-400">Số HSCT</td>${ds.map(h => `<td class="p-1">${E(typeof cheSoRaw === 'function' ? cheSoRaw(h.hsct || '') : h.hsct || '') || '—'}</td>`).join('')}<td class="p-1">${dau(ss.hsct)}</td></tr>
<tr><td class="p-1 text-gray-400">Họ tên chủ hộ</td>${ds.map(h => `<td class="p-1">${E(T(h.chuHo) || chuCua(h).hoTen || '—')}</td>`).join('')}<td class="p-1">${dau(ss.ten)}</td></tr>
<tr><td class="p-1 text-gray-400">Số ĐDCN chủ hộ</td>${ds.map(h => `<td class="p-1">${E(typeof cheSoRaw === 'function' ? cheSoRaw(chuCua(h).cccd || '') : chuCua(h).cccd || '') || '—'}</td>`).join('')}<td class="p-1">${dau(ss.cccd)}</td></tr>
<tr><td class="p-1 text-gray-400">Diện</td>${ds.map(h => `<td class="p-1">${E(T(h.dienNghiepVu || 'Thường trú'))}</td>`).join('')}<td class="p-1">${dau(ss.dien)}</td></tr>
<tr><td class="p-1 text-gray-400">Địa chỉ</td>${ds.map(h => `<td class="p-1">${E(T(h.diaChi))}</td>`).join('')}<td class="p-1 text-gray-500">không dùng để kết luận</td></tr></table>`;
        d.innerHTML = `<div class="glass-card w-full max-w-2xl rounded-xl shadow-2xl p-4 text-sm max-h-[92vh] overflow-y-auto">
<div class="flex justify-between items-center border-b border-gray-700 pb-2 mb-2"><h3 class="font-bold text-amber-400">🔗 Gộp ${ds.length} hộ trùng</h3><button onclick="document.getElementById('gopModal').remove()" class="text-gray-300 hover:text-white font-bold text-xl">&times;</button></div>
${bang}
${chac ? '<p class="text-emerald-300 text-xs mb-2">✅ Cùng HSCT, họ tên và số định danh chủ hộ, cùng diện — đủ căn cứ là 1 hộ nhập 2 lần.</p>' : '<div class="bg-rose-900/40 border border-rose-700 rounded p-2 text-xs text-rose-100 mb-2">⚠️ CHƯA đủ căn cứ là cùng 1 hộ (trường đánh dấu ✗). Đối chiếu hồ sơ hộ khẩu / CSDL quốc gia về dân cư hoặc thực tế trước khi gộp.<label class="flex gap-2 items-center mt-1"><input type="checkbox" id="gopXacNhan"> Tôi đã kiểm tra, đây là cùng 1 hộ</label></div>'}
<p class="text-xs text-gray-400 mb-2">Chọn hộ GIỮ LẠI (mặc định: hộ có nhiều lịch sử, tọa độ, ảnh nhất). Nhân khẩu và thông tin còn thiếu của hộ kia được nhập vào; hồ sơ liên kết được chuyển sang; sau đó hộ kia bị xóa.</p>
${ds.map((h, i) => `<label class="flex gap-2 items-start border border-gray-700 rounded p-2 mb-1 cursor-pointer"><input type="radio" name="gopGiu" value="${E(h.id)}"${i === 0 ? ' checked' : ''} class="mt-1"><span class="text-xs">${ttHo(h)}<br>📍 ${E(T(h.diaChi))}<br><span class="text-gray-500">${(h.thanhVien || []).map(t => E(T(t.hoTen)) + (T(t.quanHe) ? ' (' + E(t.quanHe) + ')' : '')).join(', ')}</span></span></label>`).join('')}
<div class="mt-2"><label class="text-gray-300 text-xs block">Địa chỉ chuẩn cho hộ sau khi gộp</label>
${dcs.map((x, i) => `<label class="flex gap-2 items-center text-xs"><input type="radio" name="gopDC" value="${E(x)}"${i === 0 ? ' checked' : ''}> ${E(x)}</label>`).join('')}
<label class="flex gap-2 items-center text-xs mt-1"><input type="radio" name="gopDC" value="__tu"> Ghi lại: <input id="gopDCTu" class="flex-1 bg-gray-900 border border-gray-700 rounded px-2 py-1 text-white" placeholder="VD: Căn hộ ..., Chung cư B3, Khu vực 7"></label></div>
<p id="gopKQ" class="text-emerald-300 whitespace-pre-line mt-2"></p>
<div class="flex justify-end gap-2 border-t border-gray-700 pt-2 mt-2"><button onclick="document.getElementById('gopModal').remove()" class="bg-gray-700 px-4 py-2 rounded">Đóng</button><button id="gopNut" class="btn-chinh px-4 py-2 rounded font-bold">🔗 Gộp</button></div></div>`;
        document.body.appendChild(d);
        d.querySelector('#gopDCTu').addEventListener('focus', () => { d.querySelector('input[name=gopDC][value="__tu"]').checked = true; });
        d.querySelector('#gopNut').onclick = async () => {
            const idGiu = d.querySelector('input[name=gopGiu]:checked').value, giu = ds.find(h => h.id === idGiu), bo = ds.filter(h => h !== giu);
            let dc = d.querySelector('input[name=gopDC]:checked').value; if (dc === '__tu') dc = T(d.querySelector('#gopDCTu').value); if (!dc) return alert('Chọn hoặc ghi địa chỉ chuẩn.');
            if (!chac && !(d.querySelector('#gopXacNhan') || {}).checked) return alert('Chưa đủ căn cứ là cùng 1 hộ. Kiểm tra hồ sơ rồi đánh dấu “Tôi đã kiểm tra…” trước khi gộp.');
            if (!confirm('Giữ hộ “' + T(giu.chuHo) + '” (' + dc + ') và gộp ' + bo.length + ' hộ trùng vào? Hộ trùng sẽ bị xóa sau khi gộp (có thể “↩️ Hoàn tác lần gộp gần nhất”).')) return;
            const btn = d.querySelector('#gopNut'); btn.disabled = true; btn.textContent = '⏳ Đang gộp…';
            htLan = { luc: Date.now(), giu: [], bo: [], lk: [] };
            const noiLai = ngat(); const kq = [];
            try { let h = giu; for (const b of bo) { const r = await gopGhi(h, b, dc); h = gopDuLieu(h, b, dc).ho; kq.push('✅ Gộp ' + T(b.diaChi) + ': thêm ' + r.them + ' nhân khẩu, bổ sung ' + r.bs + ' trường, chuyển ' + r.chuyen + ' hồ sơ liên kết' + (r.loi.length ? ' (⚠️ ' + r.loi.join('; ') + ')' : '')); } }
            catch (e) { kq.push('❌ Lỗi: ' + (e.code || e.message) + ' — phần đã gộp vẫn giữ.'); }
            finally { noiLai(); if (!htGhiMay()) taiBanHT(); htLan = null; }
            d.querySelector('#gopKQ').textContent = kq.join('\n') + '\nMuốn trả lại như cũ: “↩️ Hoàn tác lần gộp gần nhất” trong Bảng kiểm tra dữ liệu.'; btn.textContent = 'Xong'; try { if (typeof ktdlMo === 'function' && document.getElementById('ktdlModal') && !document.getElementById('ktdlModal').classList.contains('hidden')) setTimeout(ktdlMo, 1500); } catch (e) { }
        };
    };

    // ---- gộp hàng loạt tất cả nhóm trùng (giữ hộ có giá trị nhất, địa chỉ của hộ giữ lại) ----
    window.gopTatCa = async function () {
        const tatCa = gopTimNhom(typeof layDuLieuXuatBaoCaoDayDu === 'function' ? layDuLieuXuatBaoCaoDayDu() : null), nhom = tatCa.filter(g => g.chac), nghi = tatCa.length - nhom.length;
        if (!nhom.length) return alert('Không có nhóm nào đủ căn cứ để gộp tự động (cùng HSCT + họ tên + số định danh chủ hộ + diện).' + (nghi ? '\n' + nghi + ' nhóm nghi trùng cần so sánh và gộp từng nhóm.' : ''));
        const soBo = nhom.reduce((a, g) => a + g.ds.length - 1, 0);
        if (!confirm('Gộp ' + nhom.length + ' nhóm hộ trùng (xóa ' + soBo + ' bản trùng sau khi nhập dữ liệu sang hộ giữ lại)?\n\nMỗi nhóm giữ hộ có nhiều lịch sử kiểm tra, tọa độ, ảnh nhất và dùng địa chỉ của hộ đó.\nChỉ gộp nhóm cùng HSCT + họ tên + số định danh chủ hộ + diện' + (nghi ? '; ' + nghi + ' nhóm nghi trùng KHÔNG gộp tự động' : '') + '.\nPhần mềm tải về 1 file sao lưu các hộ liên quan và giữ bản hoàn tác.')) return;
        if (!(await taiBanHT(nhom.flatMap(g => g.ds)))) return alert('Chưa tải bản sao lưu (có mật khẩu) nên chưa gộp.');
        htLan = { luc: Date.now(), giu: [], bo: [], lk: [] };
        const noiLai = ngat(); let ok = 0, loi = 0, them = 0, chuyen = 0;
        try {
            for (const g of nhom) {
                let h = g.ds[0];
                for (const b of g.ds.slice(1)) { try { const r = await gopGhi(h, b, h.diaChi); h = gopDuLieu(h, b, h.diaChi).ho; ok++; them += r.them; chuyen += r.chuyen; } catch (e) { loi++; if (/resource-exhausted/i.test(String(e.code))) { alert('Máy chủ đã hết hạn mức ghi trong ngày — dừng lại. Đã gộp ' + ok + ' hộ; làm tiếp sau 15:00.'); return; } } }
            }
        } finally { noiLai(); if (!htGhiMay()) taiBanHT(); htLan = null; }
        try { ghiNhatKy('Gộp hộ trùng hàng loạt', ok + ' hộ trùng đã gộp, ' + loi + ' lỗi'); } catch (e) { }
        alert('✅ Đã gộp ' + ok + ' hộ trùng' + (loi ? ', ' + loi + ' lỗi' : '') + '. Thêm ' + them + ' nhân khẩu chưa có, chuyển ' + chuyen + ' hồ sơ liên kết.');
        if (typeof ktdlMo === 'function') setTimeout(ktdlMo, 1500);
    };
})();
