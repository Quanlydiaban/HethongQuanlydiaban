// ===== Bảo mật máy trạm (v2026.12.46) =====
// • Mọi file sao lưu .json đều BẮT BUỘC đặt mật khẩu (AES-256-GCM, PBKDF2 200.000 vòng) — file thất lạc cũng không đọc được.
// • Đăng xuất trên MÁY DÙNG CHUNG: xóa sạch bộ nhớ đệm chứa dữ liệu công dân (localStorage, Cache Storage của bản cũ).
// • Tự đăng xuất khi không thao tác: máy dùng chung 15 phút, máy riêng 60 phút; đăng xuất TRƯỚC rồi mới báo (không để hộp thoại giữ màn hình).
(function () {
    'use strict';
    const E = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

    // ---------- hộp nhập mật khẩu (không dùng prompt: prompt hiện chữ thường) ----------
    // che: 'tao' = đặt mật khẩu mới (2 ô), 'mo' = nhập mật khẩu để mở
    window.bmHoiMatKhau = function (che, tieuDe, ghiChu) {
        return new Promise(res => {
            const d = document.createElement('div');
            d.style.cssText = 'position:fixed;inset:0;z-index:100000;background:rgba(0,0,0,.6);display:flex;align-items:center;justify-content:center';
            d.innerHTML = `<form style="background:#1f2937;color:#e5e7eb;border:1px solid #4b5563;border-radius:10px;padding:16px;width:min(420px,92vw);font-size:13px" autocomplete="off">
                <div style="font-weight:700;font-size:14px;margin-bottom:6px">🔑 ${E(tieuDe || (che === 'tao' ? 'Đặt mật khẩu cho file' : 'Nhập mật khẩu'))}</div>
                <div style="color:#9ca3af;margin-bottom:10px">${ghiChu || (che === 'tao' ? 'File chứa thông tin công dân nên bắt buộc có mật khẩu (từ 8 ký tự). <b>Mất mật khẩu là không mở được file</b> — ghi lại và cất giữ như tài liệu mật.' : '')}</div>
                <input type="password" name="a" placeholder="Mật khẩu" style="width:100%;padding:6px 8px;margin-bottom:6px;background:#111827;border:1px solid #4b5563;border-radius:6px;color:#fff">
                ${che === 'tao' ? '<input type="password" name="b" placeholder="Nhập lại mật khẩu" style="width:100%;padding:6px 8px;margin-bottom:6px;background:#111827;border:1px solid #4b5563;border-radius:6px;color:#fff">' : ''}
                <div data-loi style="color:#f87171;min-height:16px;margin-bottom:6px"></div>
                <div style="display:flex;gap:8px;justify-content:flex-end"><button type="button" data-huy style="padding:6px 12px;border-radius:6px;background:#374151">Hủy</button><button type="submit" style="padding:6px 12px;border-radius:6px;background:#2563eb;color:#fff;font-weight:600">Đồng ý</button></div></form>`;
            document.body.appendChild(d);
            const f = d.querySelector('form'), loi = d.querySelector('[data-loi]');
            const xong = v => { d.remove(); res(v); };
            d.querySelector('[data-huy]').onclick = () => xong(null);
            d.addEventListener('keydown', e => { if (e.key === 'Escape') xong(null); });
            f.onsubmit = e => {
                e.preventDefault();
                const a = f.querySelector('[name=a]').value, b = f.querySelector('[name=b]') ? f.querySelector('[name=b]').value : a;
                if (che === 'tao') {
                    if (a.length < 8) { loi.textContent = 'Mật khẩu cần từ 8 ký tự trở lên.'; return; }
                    if (a !== b) { loi.textContent = 'Hai lần nhập chưa giống nhau.'; return; }
                } else if (!a) { loi.textContent = 'Chưa nhập mật khẩu.'; return; }
                xong(a);
            };
            setTimeout(() => f.querySelector('[name=a]').focus(), 30);
        });
    };

    // ---------- tải file .json đã mã hóa ----------
    window.bmTaiJsonMaHoa = async function (goi, tenFile) {
        if (typeof sbCoCrypto === 'function' && !sbCoCrypto()) { alert('Trình duyệt này không mã hóa được (cần mở bằng địa chỉ https, Chrome/Edge bản mới). Không tải file sao lưu dạng đọc được.'); return false; }
        const mk = await window.bmHoiMatKhau('tao', 'Đặt mật khẩu cho file sao lưu');
        if (!mk) return false;
        const goiMa = await sbMaHoaAES(JSON.stringify(goi), mk);
        const ten = String(tenFile || 'SaoLuu.json').replace(/\.json$/i, '') + '_MAHOA.json';
        const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(goiMa)], { type: 'application/json' }));
        a.download = ten; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 3000);
        return true;
    };
    // mở file đã mã hóa (trả về đối tượng gốc; file chưa mã hóa thì trả nguyên)
    window.bmMoJson = async function (goi) {
        if (!goi || goi.loai !== 'QuanLyDiaBan-SaoLuu-MaHoa') return goi;
        for (let lan = 0; lan < 3; lan++) {
            const mk = await window.bmHoiMatKhau('mo', 'Mật khẩu của file sao lưu', lan ? '<span style="color:#f87171">Sai mật khẩu, thử lại.</span>' : 'File sao lưu này đã được mã hóa.');
            if (!mk) return null;
            try { return JSON.parse(await sbGiaiMaAES(goi, mk)); } catch (e) { }
        }
        alert('Sai mật khẩu 3 lần hoặc file đã hỏng.'); return null;
    };

    // ---------- dọn dữ liệu trên máy dùng chung khi đăng xuất ----------
    // Chỉ xóa BỘ ĐỆM (bản sao của dữ liệu đã có trên máy chủ). Bản nháp chưa lên máy chủ (thủ tục cư trú, KV4) giữ lại nếu còn.
    const XOA_KHOA = ['danhSachHoGiaDinhCacheGIS_V5', 'khaiBaoTamVangCacheV1', 'soGiaoNhanHoSoCacheV1', 'hoSoXoaDKTTCacheV1', 'backupTruocXoaLocalV1',
        'gopHoanTac_v1', 'danhSachPhanQuyenGIS_V5', 'bmGiamSat_v1'];
    window.bmDonMayDungChung = async function () {
        let n = 0;
        try {
            for (let i = localStorage.length - 1; i >= 0; i--) {
                const k = localStorage.key(i);
                if (XOA_KHOA.includes(k)) { localStorage.removeItem(k); n++; }
            }
        } catch (e) { }
        // Cache Storage của service worker bản cũ (đã lưu cả phản hồi máy chủ) → xóa hết; bản mới chỉ lưu file giao diện
        try { if (window.caches) for (const k of await caches.keys()) if (!k.startsWith('qldb-giaodien-')) { await caches.delete(k); n++; } } catch (e) { }
        return n;
    };

    // ---------- tự đăng xuất khi không thao tác ----------
    window.bmPhutToiDa = () => (typeof window.laMayRieng === 'function' && window.laMayRieng()) ? 60 : 15;
    window.bmTuDangXuat = function (lyDo) {
        try { localStorage.setItem('bmLyDoDangXuat', lyDo || 'Đã tự đăng xuất để bảo vệ dữ liệu.'); } catch (e) { }
        try { document.body.style.visibility = 'hidden'; } catch (e) { }   // che dữ liệu ngay, không chờ ai bấm OK
        try { dangXuat(); } catch (e) { location.reload(); }
    };
    // báo lý do ở màn hình đăng nhập (sau khi đã đăng xuất)
    window.addEventListener('load', () => {
        let m = null; try { m = localStorage.getItem('bmLyDoDangXuat'); localStorage.removeItem('bmLyDoDangXuat'); } catch (e) { }
        if (!m) return;
        const b = document.createElement('div');
        b.style.cssText = 'position:fixed;top:12px;left:50%;transform:translateX(-50%);z-index:100000;background:#92400e;color:#fff;padding:8px 14px;border-radius:8px;font-size:13px;box-shadow:0 4px 12px rgba(0,0,0,.4);cursor:pointer';
        b.textContent = '⏱️ ' + m + ' (bấm để ẩn)'; b.onclick = () => b.remove(); document.body.appendChild(b); setTimeout(() => b.remove(), 20000);
    });
})();
