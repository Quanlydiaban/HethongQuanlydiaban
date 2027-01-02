// ===== Giám sát bảo mật, khóa khẩn cấp, vòng đời dữ liệu (v2026.12.46) =====
// • Đếm số file xuất trong 60 phút của mỗi phiên: vượt ngưỡng → ghi "CẢNH BÁO" vào nhật ký (Admin xem được), báo cho chính người dùng.
// • Admin/Chỉ huy: bảng "Giám sát bảo mật" tổng hợp 7 ngày theo tài khoản (xuất file, sao lưu, xóa, cảnh báo).
// • Khóa khẩn cấp: Admin đặt permissions/{email}.khoaKhanCap = true → máy chủ (Rules v2.6) từ chối MỌI đọc/ghi của tài khoản đó ngay lập tức;
//   phần mềm của người bị khóa tự đăng xuất ngay (bộ lắng nghe hồ sơ quyền).
// • Dọn bản sao hộ đã xóa (backup_truoc_xoa) quá hạn lưu — Luật An ninh dữ liệu: dữ liệu hết mục đích phải xóa hẳn.
(function () {
    'use strict';
    const E = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const NGUONG_XUAT = 30, CUA_SO = 60 * 60000;
    const coMay = () => typeof CHE_DO_FIREBASE !== 'undefined' && CHE_DO_FIREBASE && typeof dbFirestore !== 'undefined' && dbFirestore;
    const toi = () => (typeof currentUser !== 'undefined' && currentUser) ? currentUser : null;
    const laQuanLy = () => { const u = toi(); return !!u && ['admin', 'chi_huy_tp', 'chi_huy'].includes(u.role); };

    // ---------- 1. đếm file xuất, cảnh báo khi bất thường ----------
    function boc() {
        const goc = window.ghiNhatKy;
        if (typeof goc !== 'function' || goc._gs) return false;
        const moi = function (hanhDong, chiTiet, hoId) {
            const r = goc.apply(this, arguments);
            try {
                if (/^Xuất file|^Sao lưu/.test(String(hanhDong))) {
                    const K = 'gsXuat', now = Date.now();
                    let a = []; try { a = JSON.parse(sessionStorage.getItem(K) || '[]'); } catch (e) { }
                    a = a.filter(t => now - t < CUA_SO); a.push(now); sessionStorage.setItem(K, JSON.stringify(a));
                    const daBao = +(sessionStorage.getItem('gsDaBao') || 0);
                    if (a.length >= NGUONG_XUAT && now - daBao > CUA_SO) {
                        sessionStorage.setItem('gsDaBao', String(now));
                        goc.call(this, 'CẢNH BÁO: xuất nhiều file', a.length + ' file trong 60 phút (ngưỡng ' + NGUONG_XUAT + ')');
                        alert('⚠️ Tài khoản này đã xuất ' + a.length + ' file trong 60 phút. Việc này đã được ghi vào nhật ký để Admin rà soát.\n\nNếu không phải anh/chị thao tác, hãy đổi mật khẩu Google và báo Admin ngay.');
                    }
                }
            } catch (e) { }
            return r;
        };
        moi._gs = true; window.ghiNhatKy = moi;
        try { ghiNhatKy = moi; } catch (e) { }   // các đoạn mã gọi tên trần ghiNhatKy(...)
        return true;
    }
    if (!boc()) window.addEventListener('load', boc);

    // ---------- 2. khóa khẩn cấp ----------
    window.rbacKhoaKhanCap = async function (email, khoa) {
        if (!coMay() || !toi() || toi().role !== 'admin') return alert('Chỉ Admin được khóa/mở khóa tài khoản.');
        email = String(email || '').toLowerCase();
        let lyDo = '';
        if (khoa) {
            lyDo = prompt('KHÓA KHẨN CẤP ' + email + '\n\nMáy chủ sẽ từ chối mọi truy cập dữ liệu của tài khoản này NGAY (cần Rules v2.6). Tài khoản không bị xóa, mở khóa lại được.\n\nLý do khóa (ghi vào nhật ký):', 'Nghi lộ tài khoản / mất thiết bị');
            if (lyDo === null) return;
        } else if (!confirm('Mở khóa tài khoản ' + email + '?')) return;
        try {
            await dbFirestore.collection('permissions').doc(email).set(khoa
                ? { khoaKhanCap: true, khoaLuc: new Date().toISOString(), khoaBoi: toi().email, lyDoKhoa: String(lyDo).slice(0, 300) }
                : { khoaKhanCap: false, moKhoaLuc: new Date().toISOString() }, { merge: true });
            try { const r = danhSachPhanQuyen.find(x => String(x.email).toLowerCase() === email); if (r) { r.khoaKhanCap = !!khoa; if (typeof luuDanhSachPhanQuyenVaoMay === 'function') luuDanhSachPhanQuyenVaoMay(); } } catch (e) { }
            ghiNhatKy(khoa ? 'KHÓA KHẨN CẤP tài khoản' : 'Mở khóa tài khoản', email + (lyDo ? ' — ' + lyDo : ''));
            alert(khoa ? '🔒 Đã khóa ' + email + '.\nKiểm tra Rules đã có bản v2.6 (hàm coBanGhiQuyen kiểm tra khoaKhanCap) — chưa có thì máy chủ CHƯA chặn.' : '🔓 Đã mở khóa ' + email + '.');
            try { if (typeof renderDanhSachCSKV === 'function') renderDanhSachCSKV(); } catch (e) { }
        } catch (e) { alert('Không khóa được: ' + e.message); }
    };
    // người bị khóa tự đăng xuất: do bộ lắng nghe hồ sơ quyền của chính mình (dangKyLangNgheQuyenCuaToi) xử lý — không tốn thêm lượt đọc

    // nút khóa trong danh sách phân quyền: chèn sau khi danh sách vẽ xong
    const moc = new MutationObserver(() => {
        const u = toi(); if (!u || u.role !== 'admin') return;
        document.querySelectorAll('.rb-row .rb-nut').forEach(n => {
            if (n.querySelector('[data-khoa]')) return;
            const row = n.closest('.rb-row'), em = (row.querySelector('.mail') || {}).textContent || '';
            if (!em || (typeof rbacLaAdminEmail === 'function' && rbacLaAdminEmail(em)) || row.classList.contains('cho')) return;
            let r = null; try { r = danhSachPhanQuyen.find(x => String(x.email).toLowerCase() === em.toLowerCase()); } catch (e) { }
            const dk = !!(r && r.khoaKhanCap);
            const b = document.createElement('button'); b.type = 'button'; b.className = 'rb-btn ' + (dk ? 'btn-chinh' : 'rb-xam'); b.dataset.khoa = '1';
            b.textContent = dk ? '🔓 Mở khóa' : '🔒 Khóa khẩn cấp'; b.title = dk ? 'Tài khoản đang bị khóa khẩn cấp' : 'Chặn ngay mọi truy cập dữ liệu (nghi lộ tài khoản, mất máy)';
            b.onclick = () => window.rbacKhoaKhanCap(em, !dk); n.insertBefore(b, n.firstChild);
            if (dk) { const c = document.createElement('span'); c.className = 'rb-chip'; c.style.cssText = 'background:#7f1d1d;color:#fecaca'; c.textContent = '🔒 ĐANG KHÓA KHẨN CẤP'; const dong = row.querySelector('.rb-chip'); if (dong) dong.parentNode.insertBefore(c, dong); }
        });
    });
    window.addEventListener('load', () => { try { moc.observe(document.body, { childList: true, subtree: true }); } catch (e) { } });

    // ---------- 3. bảng giám sát bảo mật ----------
    const NHOM = [['doc', /^Lượt đọc máy chủ/], ['xuat', /^Xuất file/], ['saoluu', /^Sao lưu/], ['xoa', /Xóa|xóa|Gộp hộ/], ['canhbao', /^CẢNH BÁO|KHÓA KHẨN CẤP/], ['dangnhap', /Đăng nhập/i]];
    window.gsMoGiamSat = async function () {
        if (!coMay() || !laQuanLy()) return alert('Chỉ Admin, Chỉ huy được xem giám sát bảo mật.');
        const d = document.createElement('div');
        d.style.cssText = 'position:fixed;inset:0;z-index:99990;background:rgba(0,0,0,.65);display:flex;align-items:center;justify-content:center';
        d.innerHTML = `<div style="background:#111827;color:#e5e7eb;border:1px solid #374151;border-radius:10px;width:min(980px,96vw);max-height:90vh;overflow:auto;padding:14px;font-size:12px">
            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px"><b style="font-size:15px">🛡️ Giám sát bảo mật — 7 ngày gần nhất</b><button data-dong style="padding:4px 10px;background:#374151;border-radius:6px">Đóng</button></div>
            <div data-nd>Đang tải nhật ký (tối đa 3.000 dòng — tốn tương ứng lượt đọc)...</div></div>`;
        document.body.appendChild(d); d.querySelector('[data-dong]').onclick = () => d.remove();
        const nd = d.querySelector('[data-nd]');
        try {
            const tu = firebase.firestore.Timestamp.fromMillis(Date.now() - 7 * 864e5);
            let q = dbFirestore.collection('activity_log');
            if (toi().role === 'chi_huy') q = q.where('phuong', '==', khuVucHienTai);
            const snap = await q.where('thoiGian', '>=', tu).orderBy('thoiGian', 'desc').limit(3000).get();
            const theo = {}, canhBao = [];
            snap.forEach(doc => {
                const x = doc.data(), em = String(x.email || '?').toLowerCase(), hd = String(x.hanhDong || '');
                const o = theo[em] || (theo[em] = { doc: 0, xuat: 0, saoluu: 0, xoa: 0, canhbao: 0, dangnhap: 0, tong: 0, cuoi: null, gio: {} });
                o.tong++; NHOM.forEach(([k, re]) => { if (re.test(hd)) o[k]++; });
                const t = x.thoiGian && x.thoiGian.toDate ? x.thoiGian.toDate() : null;
                if (t && (!o.cuoi || t > o.cuoi)) o.cuoi = t;
                if (t) { const h = t.getHours(); if (h >= 22 || h < 5) o.dem = (o.dem || 0) + 1; }
                if (/^CẢNH BÁO|KHÓA KHẨN CẤP/.test(hd)) canhBao.push({ em, hd, ct: x.chiTiet, t });
            });
            const ds = Object.entries(theo).sort((a, b) => (b[1].canhbao - a[1].canhbao) || (b[1].xuat - a[1].xuat));
            const co = (v, nguong) => v >= nguong ? `<b style="color:#f87171">${v}</b>` : v;
            const L = window.LUOT_DOC || { phien: 0 }; let homNay = 0; try { homNay = +(localStorage.getItem('luotDoc_' + new Date().toISOString().slice(0, 10)) || 0); } catch (e) { }
            nd.innerHTML = `<div style="margin-bottom:6px">📊 Lượt đọc máy chủ trên máy này: phiên này ≈ <b>${L.phien}</b>, hôm nay ≈ <b>${homNay}</b> (hạn mức gói miễn phí 50.000/ngày cho CẢ hệ thống). Cột "Lượt đọc" = số lần tài khoản vượt mỗi mốc 5.000.</div><div style="color:#9ca3af;margin-bottom:6px">${snap.size} dòng nhật ký${snap.size >= 3000 ? ' (đã đạt giới hạn 3.000 — số liệu có thể chưa đủ)' : ''}. Chữ đỏ = cần rà soát: xuất ≥ 50 file/7 ngày, xóa ≥ 50, có cảnh báo, thao tác 22h–5h ≥ 10.</div>
            <table style="width:100%;border-collapse:collapse"><thead><tr style="background:#1f2937">${['Tài khoản', 'Lượt đọc (×5.000)', 'Xuất file', 'Sao lưu', 'Xóa/Gộp', 'Cảnh báo', 'Thao tác 22h–5h', 'Tổng', 'Lần cuối'].map(h => `<th style="text-align:left;padding:4px;border-bottom:1px solid #374151">${h}</th>`).join('')}</tr></thead><tbody>
            ${ds.map(([em, o]) => `<tr style="border-bottom:1px solid #1f2937"><td style="padding:4px">${E(em)}</td><td>${co(o.doc, 4)}</td><td>${co(o.xuat, 50)}</td><td>${o.saoluu}</td><td>${co(o.xoa, 50)}</td><td>${co(o.canhbao, 1)}</td><td>${co(o.dem || 0, 10)}</td><td>${o.tong}</td><td>${o.cuoi ? o.cuoi.toLocaleString('vi-VN') : ''}</td></tr>`).join('') || '<tr><td colspan="9" style="padding:6px">Không có dữ liệu.</td></tr>'}
            </tbody></table>
            ${canhBao.length ? `<div style="margin-top:10px"><b>⚠️ Các cảnh báo</b>${canhBao.slice(0, 100).map(c => `<div style="padding:2px 0">• ${c.t ? c.t.toLocaleString('vi-VN') : ''} — ${E(c.em)}: ${E(c.hd)} ${E(c.ct || '')}</div>`).join('')}</div>` : ''}
            ${toi().role === 'admin' ? `<div style="margin-top:12px;padding-top:10px;border-top:1px solid #374151"><b>🗂 Vòng đời dữ liệu</b>
                <div style="color:#9ca3af;margin:4px 0">Bản sao hộ đã xóa (backup_truoc_xoa) chứa nguyên CCCD. Luật An ninh dữ liệu yêu cầu dữ liệu hết mục đích phải xóa hẳn. Nhật ký hoạt động được GIỮ (làm chứng cứ), không xóa.</div>
                <label>Xóa bản sao hộ đã xóa cũ hơn <select data-thang style="background:#1f2937;border:1px solid #4b5563;border-radius:4px"><option value="12">12 tháng</option><option value="24" selected>24 tháng</option><option value="36">36 tháng</option></select></label>
                <button data-don style="margin-left:6px;padding:4px 10px;background:#7f1d1d;border-radius:6px">Dọn bản sao quá hạn</button> <span data-kq></span></div>` : ''}`;
            const nut = nd.querySelector('[data-don]');
            if (nut) nut.onclick = () => window.gsDonBanSaoCu(+nd.querySelector('[data-thang]').value, nd.querySelector('[data-kq]'));
        } catch (e) {
            nd.innerHTML = '<div style="color:#f87171">Không tải được: ' + E(e.message) + (/index/i.test(e.message) ? '<br>Máy chủ cần tạo chỉ mục — bấm đường dẫn trong thông báo lỗi ở F12 (Console) để Firebase tự tạo, chờ vài phút rồi mở lại.' : '') + '</div>';
        }
    };

    // ---------- 4. dọn bản sao hộ đã xóa quá hạn ----------
    window.gsDonBanSaoCu = async function (thang, kq) {
        if (!coMay() || toi().role !== 'admin') return;
        const moc = Date.now() - thang * 30.44 * 864e5;
        if (!confirm('Xóa VĨNH VIỄN các bản sao hộ đã xóa cũ hơn ' + thang + ' tháng (trước ' + new Date(moc).toLocaleDateString('vi-VN') + ')?\n\nKhông khôi phục được. Cần Rules v2.6 cho phép Admin xóa backup_truoc_xoa.')) return;
        kq.textContent = 'Đang đọc...';
        try {
            const snap = await dbFirestore.collection('backup_truoc_xoa').get();
            const cu = snap.docs.filter(d => {
                const x = d.data(), t = x.thoiGianXoa;
                const ms = t && t.toMillis ? t.toMillis() : (t ? Date.parse(t) : NaN);
                return !isNaN(ms) && ms < moc;
            });
            let n = 0;
            for (let i = 0; i < cu.length; i += 400) { const b = dbFirestore.batch(); cu.slice(i, i + 400).forEach(d => b.delete(d.ref)); await b.commit(); n += Math.min(400, cu.length - i); kq.textContent = 'Đã xóa ' + n + '/' + cu.length; }
            ghiNhatKy('Dọn bản sao hộ đã xóa quá hạn', n + ' bản sao cũ hơn ' + thang + ' tháng (tổng ' + snap.size + ')');
            kq.textContent = '✅ Đã xóa ' + n + ' bản sao (còn ' + (snap.size - n) + ').';
        } catch (e) { kq.textContent = '✖ ' + e.message; }
    };

    // hiện nút Giám sát cho Admin/Chỉ huy
    setInterval(() => { const b = document.getElementById('btnGiamSatBM'); if (b) b.classList.toggle('hidden', !laQuanLy()); }, 3000);
})();
