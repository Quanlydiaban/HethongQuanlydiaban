
// ===== Nhập lại dữ liệu an toàn & chuyển giao địa bàn khi đổi CSKV (v2026.12.39) =====
// 1) “Kiểm tra trước khi nhập”: hiện ngay trước khi phần mềm xử lý file Excel — phạm vi đang thấy (phần mềm chỉ so trùng
//    với các hộ này), hộ địa chỉ không rõ khu vực, hộ chưa gán Ô, trùng sẵn có, đối tượng KV3 chưa liên kết; sao lưu trước.
// 2) “Chuyển giao địa bàn” (Admin/Chỉ huy/Cán bộ dữ liệu): chuyển hộ + đối tượng KV3 + sổ CSKV của Ô cũ sang Ô mới, để CSKV
//    nhận địa bàn thấy đủ dữ liệu cũ — KHÔNG phải xóa đi nhập lại.
(function () {
    const T = x => String(x == null ? '' : x).trim();
    const E = s => (typeof escHtml === 'function' ? escHtml(s) : String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])));
    const GIAM = /đã chết|đã xóa|chuyển đi|bán nhà/i;
    const kvCua = h => { try { return layNhanKhuVucTuDiaChi(h.diaChi, h.phuong) || ''; } catch (e) { return ''; } };
    const dsHo = () => { try { return typeof layDuLieuXuatBaoCaoDayDu === 'function' ? layDuLieuXuatBaoCaoDayDu() : danhSachHoGiaDinh; } catch (e) { return []; } };
    const dsDT = () => { try { return typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []; } catch (e) { return []; } };
    const laQL = () => currentUser && ['admin', 'chi_huy', 'can_bo_du_lieu'].includes(currentUser.role);
    const nut = 'px-3 py-1.5 rounded';

    // ---------- 1. KIỂM TRA TRƯỚC KHI NHẬP ----------
    function soLieu() {
        const H = dsHo(), D = dsDT();
        const nk = H.reduce((a, h) => a + (h.thanhVien || []).filter(t => !GIAM.test(T(t.trangThaiBienDong))).length, 0);
        const khongKV = H.filter(h => T(h.diaChi) && !kvCua(h));
        const coDungO = H.some(h => T(h.o)) || (typeof cskvCoO === 'function' && cskvCoO());
        const chuaO = coDungO ? H.filter(h => !T(h.o)) : [];
        let trung = { trungSo: 0, trungNguoi: 0, trungHo: 0 };
        try { if (window.__ktdl) window.__ktdl.quet().L.forEach(x => { if (x.nhom in trung) trung[x.nhom]++; }); } catch (e) { }
        const dtCon = D.filter(d => !(d.cd && d.cd.ketThuc)), dtLK = dtCon.filter(d => { try { return dtTimHoCuaDoiTuong(d) >= 0; } catch (e) { return false; } });
        return { H, nk, khongKV, chuaO, coDungO, trung, dtCon, dtLK, dtChua: dtCon.filter(d => !dtLK.includes(d)) };
    }
    function phamViText() {
        const u = currentUser || {};
        if (u.role !== 'can_bo') return 'Vai trò ' + E(u.role || '') + ' — thấy toàn bộ ' + E(khuVucHienTai);
        return E(khuVucHienTai) + ' · ' + E((u.khuVucPhuTrach || []).join(', ') || 'cả phường') + ((u.oPhuTrach || []).length ? ' · ' + E(u.oPhuTrach.join(', ')) : '');
    }
    let daSaoLuu = false;
    window.nlSaoLuu = async function () {
        const H = dsHo(), D = dsDT();
        if (!H.length && !D.length) return alert('Không có dữ liệu trong phạm vi để sao lưu.');
        const goi = { loai: 'SAO_LUU_QUAN_LY_DIA_BAN', phienBan: 2, ngayXuat: new Date().toISOString(), phamVi: khuVucHienTai + ((currentUser.khuVucPhuTrach || []).length ? ' - ' + currentUser.khuVucPhuTrach.join(',') : '') + ((currentUser.oPhuTrach || []).length ? ' - ' + currentUser.oPhuTrach.join(',') : ''),
            ghiChu: 'Sao lưu trước khi nhập lại dữ liệu (hộ + đối tượng KV3). Chứa thông tin cá nhân — cất giữ như tài liệu mật.', soLuongHo: H.length, duLieu: H, soDoiTuong: D.length, doiTuong: D };
        if (!(await window.bmTaiJsonMaHoa(goi, 'SaoLuu_truoc_nhap_lai_' + String(goi.phamVi).replace(/[^\wÀ-ỹ,.-]+/g, '_') + '_' + new Date().toISOString().slice(0, 10) + '.json'))) return;   // (v2026.12.46) bắt buộc mật khẩu
        try { localStorage.setItem('lanSaoLuuCuoi', String(Date.now())); } catch (e) { }
        try { ghiNhatKy('Sao lưu trước khi nhập lại', goi.phamVi + ' - ' + H.length + ' hộ, ' + D.length + ' đối tượng'); } catch (e) { }
        daSaoLuu = true; const b = document.getElementById('nlNutSL'); if (b) { b.textContent = '✅ Đã tải bản sao lưu'; b.classList.add('opacity-70'); }
    };
    const dsNgan = (a, f) => a.length ? '<details class="ml-4 text-[11px] text-gray-400"><summary class="cursor-pointer text-sky-300">xem ' + Math.min(a.length, 30) + '/' + a.length + '</summary>' + a.slice(0, 30).map(x => '<div>• ' + f(x) + '</div>').join('') + '</details>' : '';
    window.nlTruocKhiNhap = function (tenFile) {
        return new Promise(res => {
            const s = soLieu(), u = currentUser || {}, csk = u.role === 'can_bo';
            let d = document.getElementById('nlModal'); if (d) d.remove();
            d = document.createElement('div'); d.id = 'nlModal'; d.className = 'fixed inset-0 bg-black/85 flex items-center justify-center p-2 z-[75]';
            const dong = (ok, txt, ds) => `<div class="py-1 border-b border-gray-800">${ok ? '✅' : '⚠️'} ${txt}${ds || ''}</div>`;
            d.innerHTML = `<div class="glass-card w-full max-w-2xl rounded-xl shadow-2xl p-4 text-sm max-h-[92vh] overflow-y-auto">
<h3 class="font-bold text-amber-400 border-b border-gray-700 pb-2 mb-2">🛡️ Kiểm tra trước khi nhập ${E(tenFile || 'file Excel')}</h3>
<p class="text-gray-300 text-xs mb-2">Phạm vi đang thấy: <b>${phamViText()}</b> — <b>${s.H.length}</b> hộ, <b>${s.nk}</b> nhân khẩu, <b>${s.dtCon.length}</b> đối tượng KV3. <b>Phần mềm chỉ so trùng với các hộ trong phạm vi này.</b></p>
${csk ? `<div class="bg-amber-900/40 border border-amber-700 rounded p-2 text-xs text-amber-100 mb-2">Nếu địa bàn vừa đổi CSKV: hộ và đối tượng do CSKV trước nhập mang <b>khu vực/Ô cũ</b>. Nếu tài khoản này chưa được giao đúng khu vực/Ô đó thì sẽ <b>không thấy</b> chúng, và nhập lại sẽ <b>tạo hộ trùng</b>. Hãy nhờ Admin dùng “🔁 Chuyển giao địa bàn” (hoặc giao thêm Ô cũ) <b>trước</b> khi nhập. ${s.H.length === 0 ? '<br><b>Hiện chưa thấy hộ nào — rất có thể chưa được giao đúng phạm vi.</b>' : ''}</div>` : ''}
${dong(!s.khongKV.length, `<b>${s.khongKV.length}</b> hộ có địa chỉ không nhận ra khu vực (đang lưu theo khu vực mặc định — CSKV khu vực đúng không thấy)`, dsNgan(s.khongKV, h => E(T(h.chuHo)) + ' — ' + E(T(h.diaChi)) + ' <i>[' + E(T(h.khuVuc) || 'chưa có') + ']</i>'))}
${s.coDungO ? dong(!s.chuaO.length, `<b>${s.chuaO.length}</b> hộ chưa gán Ô`, dsNgan(s.chuaO, h => E(T(h.chuHo)) + ' — ' + E(T(h.diaChi)))) : ''}
${dong(!(s.trung.trungSo + s.trung.trungNguoi + s.trung.trungHo), `Trùng đang có: <b>${s.trung.trungSo}</b> người trùng số định danh, <b>${s.trung.trungNguoi}</b> người trùng họ tên + ngày sinh ở hộ khác, <b>${s.trung.trungHo}</b> hộ nghi nhập trùng`)}
${dong(!s.dtChua.length, `Đối tượng KV3: <b>${s.dtLK.length}</b>/${s.dtCon.length} đang liên kết được hộ; <b>${s.dtChua.length}</b> chưa liên kết`, dsNgan(s.dtChua, x => E(T(x.hoTen)) + ' — ' + E(T(x.sinhNgay)) + ' · ' + E(T(x.dienDoiTuong))))}
<div class="text-xs text-gray-300 mt-2 space-y-1 bg-gray-900/60 rounded p-2">
<p><b>Khi nhập lại, phần mềm:</b></p>
<p>• Khớp hộ theo số HSCT, rồi theo số định danh, rồi họ tên + ngày sinh của nhân khẩu → hộ đã có thì <b>cập nhật</b>, không tạo mới.</p>
<p>• Giữ nguyên lịch sử kiểm tra cư trú, ảnh nhà, tọa độ, ghi chú, ngày ĐKTT, số CMND… đã nhập trong phần mềm; người cũ không có trong file vẫn <b>giữ lại</b> (mặc định).</p>
<p>• Người đang ở hộ khác, khác thông tin, nghi trùng: hiện bảng đối chiếu để anh/chị chọn trước khi ghi.</p>
<p>• <b>Không xóa</b> đối tượng KV3. Đối tượng tự liên kết lại với hộ theo số định danh hoặc họ tên + năm sinh.</p>
<p>• Nhập nhầm: dùng “↩️ Hoàn tác lần nhập gần nhất”.</p>
<p class="text-rose-300"><b>Không dùng “Xóa dữ liệu” rồi nhập lại</b> — sẽ mất lịch sử kiểm tra, ảnh, tọa độ, ghi chú và liên kết đã có.</p></div>
<div class="flex flex-wrap justify-between gap-2 mt-3">
<span class="flex gap-2"><button id="nlNutSL" class="bg-emerald-700 hover:bg-emerald-600 ${nut}">💾 Sao lưu trước (hộ + KV3)</button><button id="nlNutKT" class="bg-gray-700 hover:bg-gray-600 ${nut}">🧹 Xem Bảng kiểm tra dữ liệu</button></span>
<span class="flex gap-2"><button id="nlHuy" class="bg-gray-700 hover:bg-gray-600 ${nut}">Hủy</button><button id="nlTiep" class="btn-chinh ${nut} font-bold">Tiếp tục nhập ➜</button></span></div></div>`;
            document.body.appendChild(d);
            const xong = v => { d.remove(); res(v); };
            d.querySelector('#nlNutSL').onclick = () => window.nlSaoLuu();
            d.querySelector('#nlNutKT').onclick = () => { xong(false); if (typeof ktdlMo === 'function') ktdlMo(); };
            d.querySelector('#nlHuy').onclick = () => xong(false);
            d.querySelector('#nlTiep').onclick = () => {
                if (!daSaoLuu && s.H.length && !confirm('Chưa tải bản sao lưu. Vẫn tiếp tục nhập?')) return;
                try { ghiNhatKy('Kiểm tra trước khi nhập lại', (tenFile || '') + ' | ' + s.H.length + ' hộ trong phạm vi; địa chỉ không rõ KV: ' + s.khongKV.length + '; KV3 chưa liên kết: ' + s.dtChua.length + (daSaoLuu ? '; đã sao lưu' : '; chưa sao lưu')); } catch (e) { }
                xong(true);
            };
        });
    };

    // ---------- 2. CHUYỂN GIAO ĐỊA BÀN (đổi CSKV trong tổ) ----------
    const soId = (ph, kv, o) => String([ph, kv, o || 'ca_khu_vuc'].join('__')).replace(/[\/\\#?\[\]\s]+/g, '_').slice(0, 600);
    const CHUA = '__chua', MOI = '__tatca';
    function cgLoc() {
        const g = id => document.getElementById(id), kv = g('cgKV').value, tu = g('cgTu').value, kw = (typeof boDauTiengViet === 'function' ? boDauTiengViet : x => x)(T(g('cgKW').value)).toLowerCase();
        const khopO = x => tu === MOI || (tu === CHUA ? !T(x.o) : T(x.o) === tu);
        const ho = danhSachHoGiaDinh.filter(h => (T(h.khuVuc) || kvCua(h)) === kv && khopO(h) && (!kw || (typeof boDauTiengViet === 'function' ? boDauTiengViet(h.diaChi || '') : String(h.diaChi || '')).toLowerCase().includes(kw)));
        const idHo = new Set(ho.map(h => h.id));
        const dt = dsDT().filter(d => {
            let lk = -1; try { lk = dtTimHoCuaDoiTuong(d); } catch (e) { }
            if (lk >= 0 && danhSachHoGiaDinh[lk]) return idHo.has(danhSachHoGiaDinh[lk].id);
            return !kw && T(d.khuVuc) === kv && khopO(d);   // chưa liên kết hộ: theo khu vực + Ô của chính hồ sơ đối tượng
        });
        return { kv, tu, ho, dt };
    }
    window.cgDoiKV = function () {
        const g = id => document.getElementById(id), kv = g('cgKV').value;
        const os = [...new Set(danhSachHoGiaDinh.filter(h => (T(h.khuVuc) || kvCua(h)) === kv).map(h => T(h.o)).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
        g('cgTu').innerHTML = `<option value="${MOI}">(mọi Ô trong khu vực)</option><option value="${CHUA}">(hộ chưa gán Ô)</option>` + os.map(o => `<option>${E(o)}</option>`).join('');
        cgXem();
    };
    window.moChuyenGiaoDiaBan = function () {
        if (!laQL()) return alert('Chỉ Admin/Chỉ huy/Cán bộ dữ liệu mới chuyển giao địa bàn.');
        let d = document.getElementById('cgModal');
        if (!d) {
            d = document.createElement('div'); d.id = 'cgModal'; d.className = 'fixed inset-0 bg-black/85 hidden flex items-center justify-center p-3 z-[80]';
            const IN = 'w-full bg-gray-900 border border-gray-700 rounded px-2 py-1.5 text-white';
            d.innerHTML = `<div class="glass-card w-full max-w-lg rounded-xl shadow-2xl p-4 space-y-2 text-sm max-h-[92vh] overflow-y-auto">
<div class="flex justify-between items-center border-b border-gray-700 pb-2"><h3 class="font-bold text-amber-400">🔁 Chuyển giao địa bàn (đổi CSKV)</h3><button onclick="document.getElementById('cgModal').classList.add('hidden')" class="text-gray-300 hover:text-white font-bold text-xl">&times;</button></div>
<p class="text-gray-400 text-[12px]">Dùng khi đổi CSKV trong tổ: chuyển dữ liệu do CSKV trước nhập (hộ, đối tượng KV3, sổ KV4/KV5/nhân khẩu đặc biệt/bản sửa) sang Ô của CSKV nhận. Không xóa gì, không phải nhập lại. Sau đó vào Phân quyền giao Ô mới cho CSKV nhận.</p>
<label class="block text-gray-300">Khu vực</label><select id="cgKV" onchange="cgDoiKV()" class="${IN}"></select>
<label class="block text-gray-300">Từ Ô</label><select id="cgTu" onchange="cgXem()" class="${IN}"></select>
<label class="block text-gray-300">Từ khóa trong địa chỉ (tùy chọn — chỉ chuyển một phần, VD tên đường)</label><input id="cgKW" oninput="cgXem()" class="${IN}">
<label class="block text-gray-300">Sang Ô (để trống = cả khu vực, không chia Ô)</label><input id="cgSang" placeholder="VD: Ô 2 — viết đúng như trong Phân quyền" class="${IN}">
<label class="flex gap-2 items-center text-gray-300"><input type="checkbox" id="cgDT" checked> Chuyển cả đối tượng KV3 của các hộ này (và đối tượng chưa liên kết cùng khu vực/Ô)</label>
<label class="flex gap-2 items-center text-gray-300"><input type="checkbox" id="cgChepSo" checked> Chép sổ CSKV của Ô cũ (KV4, KV5, nhân khẩu đặc biệt, bản sửa…) sang Ô mới — bản của Ô mới được giữ nếu trùng mục</label>
<p id="cgSoLieu" class="text-emerald-300 font-semibold"></p><p id="cgMau" class="text-gray-400 text-[12px]"></p><p id="cgKQ" class="text-emerald-300 whitespace-pre-line"></p>
<div class="flex justify-end gap-2 border-t border-gray-700 pt-2"><button onclick="document.getElementById('cgModal').classList.add('hidden')" class="bg-gray-700 px-4 py-2 rounded">Đóng</button><button onclick="cgThucHien()" class="btn-chinh px-4 py-2 rounded font-bold">🔁 Chuyển giao</button></div></div>`;
            document.body.appendChild(d);
        }
        const kvs = [...new Set(danhSachHoGiaDinh.map(h => T(h.khuVuc) || kvCua(h)).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
        document.getElementById('cgKV').innerHTML = kvs.map(k => `<option>${E(k)}</option>`).join('');
        document.getElementById('cgKW').value = ''; document.getElementById('cgSang').value = ''; document.getElementById('cgKQ').textContent = '';
        d.classList.remove('hidden'); cgDoiKV();
    };
    window.cgXem = function () {
        const g = id => document.getElementById(id), r = cgLoc();
        g('cgSoLieu').innerHTML = `<b>${r.ho.length}</b> hộ, <b>${r.dt.length}</b> đối tượng KV3 khớp.`;
        g('cgMau').innerHTML = r.ho.slice(0, 5).map(h => E(T(h.diaChi)) + (T(h.o) ? ' <span class="text-amber-300">[' + E(h.o) + ']</span>' : '')).join('<br>');
    };
    window.cgThucHien = async function () {
        const g = id => document.getElementById(id), r = cgLoc(), sang = T(g('cgSang').value), coDT = g('cgDT').checked, coSo = g('cgChepSo').checked;
        if (!r.ho.length && !r.dt.length) return alert('Không có hộ/đối tượng nào khớp.');
        if (r.tu !== MOI && r.tu !== CHUA && r.tu === sang) return alert('Ô cũ và Ô mới giống nhau.');
        if (!confirm(`Chuyển ${r.ho.length} hộ${coDT ? ' và ' + r.dt.length + ' đối tượng KV3' : ''} của ${r.kv} sang ${sang || 'cả khu vực (không chia Ô)'}?` + (coSo && r.tu !== MOI ? '\nChép sổ CSKV của ' + (r.tu === CHUA ? 'cả khu vực' : r.tu) + ' sang ' + (sang || 'cả khu vực') + '.' : ''))) return;
        const gtO = sang ? sang : firebase.firestore.FieldValue.delete(); let kq = [];
        try {
            for (let i = 0; i < r.ho.length; i += 400) { const lo = dbFirestore.batch(); r.ho.slice(i, i + 400).forEach(h => { lo.update(dbFirestore.collection('households').doc(h.id), { o: gtO }); if (sang) h.o = sang; else delete h.o; }); await lo.commit(); }
            kq.push('✅ ' + r.ho.length + ' hộ');
            if (coDT && r.dt.length) { for (let i = 0; i < r.dt.length; i += 400) { const lo = dbFirestore.batch(); r.dt.slice(i, i + 400).forEach(x => { lo.set(dbFirestore.collection('doi_tuong_quan_ly').doc(x.id), { o: gtO, khuVuc: T(x.khuVuc) || r.kv }, { merge: true }); }); await lo.commit(); } kq.push('✅ ' + r.dt.length + ' đối tượng KV3'); }
        } catch (e) { kq.push('❌ Lỗi khi chuyển: ' + (e.message || e.code) + ' — phần đã chuyển vẫn giữ, có thể bấm lại.'); }
        if (coSo && r.tu !== MOI) {
            try {
                const tuId = soId(khuVucHienTai, r.kv, r.tu === CHUA ? '' : r.tu), denId = soId(khuVucHienTai, r.kv, sang);
                if (tuId !== denId) {
                    const [a, b] = await Promise.all([dbFirestore.collection('so_cskv').doc(tuId).get(), dbFirestore.collection('so_cskv').doc(denId).get()]);
                    if (a.exists && a.data().duLieu) {
                        const cu = a.data().duLieu || {}, moi = (b.exists && b.data().duLieu) || {}, gop = Object.assign({}, cu, moi);
                        await dbFirestore.collection('so_cskv').doc(denId).set({ phuong: khuVucHienTai, khuVuc: r.kv, o: sang || null, duLieu: gop, capNhatBoi: currentUser.email.toLowerCase(), capNhatLuc: firebase.firestore.FieldValue.serverTimestamp() }, { merge: true });
                        kq.push('✅ Sổ CSKV: chép ' + Object.keys(cu).filter(k => !(k in moi)).length + ' mục (giữ nguyên sổ của Ô cũ)');
                    } else kq.push('ℹ️ Ô cũ chưa có sổ CSKV trên máy chủ');
                }
            } catch (e) { kq.push('⚠️ Chưa chép được sổ CSKV: ' + (e.message || e.code)); }
        }
        try { ghiNhatKy('Chuyển giao địa bàn', r.kv + ' ' + (r.tu === MOI ? 'mọi Ô' : r.tu === CHUA ? 'chưa gán Ô' : r.tu) + ' → ' + (sang || 'cả khu vực') + ': ' + kq.join('; ')); } catch (e) { }
        g('cgKQ').textContent = kq.join('\n') + '\n\nBước tiếp: vào Phân quyền, giao ' + r.kv + (sang ? ' — ' + sang : '') + ' cho CSKV nhận địa bàn.';
        cgDoiKV();
    };
})();
