
// ===== Dùng bàn phím trên toàn phần mềm (v2026.12.28) =====
// • Enter ở ô Gmail/Mật khẩu → đăng nhập; Enter ở ô mã 6 số → Xác thực.
// • Trong hộp thoại nhỏ (≤ 3 ô nhập): Enter = bấm nút chính (Lưu/Xác nhận/Tìm…).
//   Trong biểu mẫu dài: Enter = sang ô kế tiếp (nhập nhanh không cần chuột); Ctrl+Enter = bấm nút chính.
// • Esc = đóng hộp thoại trên cùng (không đóng màn hình đăng nhập).  • Ctrl+S = Lưu (bản sửa KV/CT hoặc nút 💾 của hộp thoại).
// • Phím / (khi không gõ trong ô) = tới ô tìm kiếm hộ.
// Nút chính chỉ được bấm khi xác định được DUY NHẤT một nút Lưu/Xác nhận…; không bao giờ tự bấm nút Xóa/Gỡ/Hủy.
(function () {
    const CHINH = /^[\s💾✅🔍➕📝✔️🔐]*(lưu|tạo|xác thực|xác nhận|tìm|áp dụng|cập nhật|đổi mật khẩu|đăng nhập|tiếp tục|gửi|thêm|đồng ý|hoàn tất|ok)\b/i;
    const CAM = /xóa|xoá|gỡ|hủy|huỷ|thu hồi|đặt lại|đăng xuất|khôi phục|ghi đè|bỏ/i;
    const hien = el => { if (!el || !el.isConnected) return false; const cs = getComputedStyle(el); if (cs.display === 'none' || cs.visibility === 'hidden') return false; const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
    const laHop = el => el && el.nodeType === 1 && (/(^|\s)fixed(\s|$)/.test(el.className || '') && /(^|\s)inset-0(\s|$)/.test(el.className || '') || /Modal$/.test(el.id || '') || el.id === 'lichVN');
    function hopTrenCung(boQua) {
        const ds = [...document.querySelectorAll('.fixed.inset-0, [id$="Modal"]')].filter(m => !m.classList.contains('hidden') && hien(m) && !(boQua && boQua.test(m.id || '')));
        if (!ds.length) return null;
        const z = m => { const v = parseInt(getComputedStyle(m).zIndex, 10); return isNaN(v) ? 0 : v; };
        return ds.reduce((a, b) => (z(b) >= z(a) ? b : a));
    }
    const hopChua = el => { let x = el; while (x && x !== document.body) { if (laHop(x)) return x; x = x.parentElement; } return null; };
    const nutHien = h => [...h.querySelectorAll('button, input[type="button"], input[type="submit"]')].filter(b => !b.disabled && hien(b));
    function nutChinh(h) {
        const ds = nutHien(h).filter(b => { const t = (b.textContent || b.value || '').trim(); return CHINH.test(t) && !CAM.test(t); });
        const luu = ds.filter(b => /lưu|xác thực|xác nhận|đăng nhập|tiếp tục|tìm/i.test(b.textContent || b.value || ''));
        if (luu.length === 1) return luu[0];
        return ds.length === 1 ? ds[0] : null;
    }
    function nutDong(h) { return nutHien(h).find(b => /^(×|✕|✖|x|đóng|đóng lại)$/i.test((b.textContent || '').trim()) || /dong|classList\.add\('hidden'\)/.test(b.getAttribute('onclick') || '') && /×|✕|đóng/i.test(b.textContent || '')) || null; }
    const oNhap = h => [...h.querySelectorAll('input, select, textarea')].filter(i => !i.disabled && !i.readOnly && i.type !== 'hidden' && i.type !== 'file' && i.tabIndex !== -1 && hien(i));
    const dangGo = t => t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA' || t.tagName === 'SELECT' || t.isContentEditable);
    const bam = b => { if (b) { b.focus({ preventScroll: true }); b.click(); return true; } return false; };
    document.addEventListener('keydown', e => {
        if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return;
        const t = e.target;
        if (e.key === 'Enter' && !e.shiftKey && !e.altKey) {
            if (t && t.id === 'gmailInput') { e.preventDefault(); const mk = document.getElementById('matKhauInput'); if (mk && hien(mk) && !mk.value) mk.focus(); else bam(document.getElementById('btnDangNhapChinh')); return; }
            if (t && t.id === 'otpCodeInput') { e.preventDefault(); bam(document.getElementById('btnXacThucOtp')); return; }
            if (!t || t.tagName === 'TEXTAREA' && !e.ctrlKey || t.isContentEditable || t.tagName === 'BUTTON' || t.tagName === 'A') return;
            if (t.tagName === 'INPUT' && /^(checkbox|radio|file|submit|button|reset|color|range)$/.test(t.type)) return;
            if (t.getAttribute && (t.getAttribute('onkeydown') || t.getAttribute('onkeyup') || t.getAttribute('onkeypress'))) return;   // ô đã tự xử lý Enter
            if (t.closest && t.closest('form')) return;
            if (t.getAttribute && t.getAttribute('list') && !e.ctrlKey) return;   // ô gợi ý (datalist): Enter để chọn gợi ý
            const h = hopChua(t); if (!h) return;
            const ds = oNhap(h).filter(i => i.tagName !== 'SELECT' && !/^(checkbox|radio)$/.test(i.type));
            if (e.ctrlKey || ds.length <= 3) { const b = nutChinh(h); if (b) { e.preventDefault(); bam(b); } return; }
            const tatCa = oNhap(h), i = tatCa.indexOf(t);   // biểu mẫu dài: Enter = sang ô kế tiếp
            if (i >= 0 && i < tatCa.length - 1) { e.preventDefault(); const n = tatCa[i + 1]; n.focus(); try { if (n.select && n.type !== 'number') n.select(); } catch (x) { } }
            return;
        }
        if (e.key === 'Escape') {
            if (document.getElementById('lichVN') && document.getElementById('lichVN').style.display === 'block') return;
            const h = hopTrenCung(/^(loginScreen|otpScreen|gateChuaCapQuyenModal)$/); if (!h) return;
            if (h.id === 'kvModal' && typeof window.kvDong === 'function') { e.preventDefault(); window.kvDong(); return; }
            const b = nutDong(h); if (b) { e.preventDefault(); bam(b); }
            return;
        }
        if ((e.ctrlKey || e.metaKey) && (e.key === 's' || e.key === 'S')) {
            const kv = document.getElementById('kvModal');
            if (kv && !kv.classList.contains('hidden') && typeof window.kvLuuSua === 'function' && !document.getElementById('kvNutLuuSua').classList.contains('hidden')) { e.preventDefault(); window.kvLuuSua(); return; }
            const h = hopTrenCung(/^(loginScreen|otpScreen)$/); if (!h) return;
            const b = nutHien(h).find(x => /💾|^\s*lưu/i.test(x.textContent || '') && !CAM.test(x.textContent || ''));
            if (b) { e.preventDefault(); bam(b); }
            return;
        }
        if (e.key === '/' && !dangGo(t) && !e.ctrlKey && !e.altKey && !hopTrenCung()) {
            const s = document.getElementById('searchInput'); if (s && hien(s)) { e.preventDefault(); s.focus(); s.select(); }
        }
    });
    // Mở hộp thoại → đặt sẵn con trỏ vào ô nhập đầu tiên (đỡ phải bấm chuột)
    new MutationObserver(ds => ds.forEach(d => {
        const m = d.target; if (d.attributeName !== 'class' || !laHop(m) || m.classList.contains('hidden') || /^(lichVN)$/.test(m.id)) return;
        if (d.oldValue && d.oldValue.split(/\s+/).indexOf('hidden') < 0) return;
        if (window.matchMedia && matchMedia('(pointer:coarse)').matches) return;   // điện thoại: không tự bật bàn phím ảo
        setTimeout(() => { if (m.contains(document.activeElement)) return; const o = oNhap(m).find(i => i.tagName !== 'SELECT' && !/^(checkbox|radio)$/.test(i.type) && !i.value); if (o) try { o.focus({ preventScroll: true }); } catch (x) { } }, 80);
    })).observe(document.documentElement, { subtree: true, attributes: true, attributeFilter: ['class'], attributeOldValue: true });
})();
