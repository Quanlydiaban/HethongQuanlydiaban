
// ===== Ô ngày kiểu Việt Nam dd/mm/yyyy cho MỌI ô ngày (v2026.12.14, sửa v2026.12.28) =====
// Ô <input type="date"> của trình duyệt hiển thị theo ngôn ngữ máy (máy cài tiếng Anh → mm/dd/yyyy, dễ nhập nhầm ngày/tháng).
// Đoạn này đổi mọi ô ngày (kể cả ô tạo sau) thành ô gõ dd/mm/yyyy. Mã phần mềm vẫn đọc/ghi .value dạng yyyy-mm-dd như cũ.
// v2026.12.28: • bấm vào ô là bôi đen sẵn → gõ đè ngay, không phải xóa tay;
//              • sửa giữa chừng (xóa/chèn 1 số) không bị nhảy con trỏ, không tự chèn lại dấu "/" khi đang xóa;
//              • lịch riêng của phần mềm (không dùng lịch trình duyệt — Cốc Cốc/Chrome đôi khi không mở được):
//                bấm biểu tượng 📅 hoặc Alt+↓ / F4; chọn nhanh tháng, năm (ngày sinh 1950…); phím mũi tên, Enter, Esc.
(function () {
    const D = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
    const hai = n => String(n).padStart(2, '0');
    const hopLe = (y, m, d) => { const t = new Date(y, m - 1, d); return y >= 1900 && y <= 2100 && t.getFullYear() === y && t.getMonth() === m - 1 && t.getDate() === d; };
    function sangISO(s) {
        s = String(s || '').trim(); if (!s) return '';
        let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s); if (m) return hopLe(+m[1], +m[2], +m[3]) ? m[1] + '-' + hai(m[2]) + '-' + hai(m[3]) : '';
        m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/.exec(s) || /^(\d{2})(\d{2})(\d{4})$/.exec(s);
        return m && hopLe(+m[3], +m[2], +m[1]) ? m[3] + '-' + hai(m[2]) + '-' + hai(m[1]) : '';
    }
    function sangVN(v) { const iso = sangISO(v); if (!iso) return String(v || ''); const [y, m, d] = iso.split('-'); return d + '/' + m + '/' + y; }
    // Gõ số liên tục → tự chèn "/" — CHỈ khi đang gõ thêm ở cuối ô. Xóa hoặc sửa giữa chừng: để nguyên, không đụng con trỏ.
    function dinhDang(el, ev) {
        if (!ev || !/^insert/.test(ev.inputType || 'insertText')) return;
        const cu = D.get.call(el); if (!/^[\d\/]*$/.test(cu)) return;
        if (el.selectionStart !== cu.length) return;
        if (ev.data === '/' || (cu.indexOf('/') >= 0 && !/^\d{2}\/(\d{0,2}|\d{2}\/\d{0,4})$/.test(cu))) return;   // người dùng tự gõ dấu / (VD 1/12/2026): để nguyên
        const so = cu.replace(/\D/g, '').slice(0, 8); let x = so;
        if (so.length > 4) x = so.slice(0, 2) + '/' + so.slice(2, 4) + '/' + so.slice(4); else if (so.length > 2) x = so.slice(0, 2) + '/' + so.slice(2);
        if (cu.endsWith('/') && (so.length === 2 || so.length === 4)) x += '/';
        if ((so.length === 2 || so.length === 4) && !cu.endsWith('/') && ev.data && /\d/.test(ev.data)) x += '/';
        if (x !== cu) { D.set.call(el, x); try { el.setSelectionRange(x.length, x.length); } catch (e) { } }
    }
    function danhDau(el) { const raw = D.get.call(el).trim(), sai = raw !== '' && !sangISO(raw); el.style.borderColor = sai ? '#ef4444' : ''; el.title = sai ? 'Ngày chưa đúng — gõ theo dạng ngày/tháng/năm, VD 01/12/2026' : (el.dataset.ngayTitle || ''); }
    // ---------- Lịch của phần mềm ----------
    const THANG = ['Tháng 1', 'Tháng 2', 'Tháng 3', 'Tháng 4', 'Tháng 5', 'Tháng 6', 'Tháng 7', 'Tháng 8', 'Tháng 9', 'Tháng 10', 'Tháng 11', 'Tháng 12'];
    let lich = null, oLich = null, chon = null, xem = null;
    function dongLich(traFocus) { if (lich) lich.style.display = 'none'; const o = oLich; oLich = null; if (traFocus && o) try { o.focus({ preventScroll: true }); } catch (e) { } }
    function datNgay(d) {
        const el = oLich; if (!el) return;
        el.value = d ? d.getFullYear() + '-' + hai(d.getMonth() + 1) + '-' + hai(d.getDate()) : '';
        danhDau(el); el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true }));
        dongLich(true);
    }
    function veLich() {
        const y = xem.getFullYear(), m = xem.getMonth(), homNay = new Date(); homNay.setHours(0, 0, 0, 0);
        const dau = new Date(y, m, 1), lech = (dau.getDay() + 6) % 7, soNgay = new Date(y, m + 1, 0).getDate();
        let o = '';
        for (let i = 0; i < lech; i++) o += '<span></span>';
        for (let d = 1; d <= soNgay; d++) {
            const t = new Date(y, m, d), la = chon && t.getTime() === chon.getTime(), hn = t.getTime() === homNay.getTime(), cn = t.getDay() === 0;
            o += `<button type="button" data-d="${d}" class="${la ? 'chon ' : ''}${hn ? 'hn ' : ''}${cn ? 'cn' : ''}" tabindex="-1">${d}</button>`;
        }
        let nam = ''; for (let n = 2100; n >= 1900; n--) nam += `<option value="${n}"${n === y ? ' selected' : ''}>${n}</option>`;
        lich.innerHTML = `<div class="lh-dau"><button type="button" data-k="-1" title="Tháng trước (PageUp)">‹</button><select data-s="m">${THANG.map((t, i) => `<option value="${i}"${i === m ? ' selected' : ''}>${t}</option>`).join('')}</select><select data-s="y">${nam}</select><button type="button" data-k="1" title="Tháng sau (PageDown)">›</button></div>`
            + '<div class="lh-tu"><span>T2</span><span>T3</span><span>T4</span><span>T5</span><span>T6</span><span>T7</span><span class="cn">CN</span></div>'
            + `<div class="lh-ngay">${o}</div><div class="lh-cuoi"><button type="button" data-a="hn">Hôm nay</button><button type="button" data-a="xoa">Xóa</button><button type="button" data-a="dong">Đóng (Esc)</button></div>`;
    }
    function taoLich() {
        lich = document.createElement('div'); lich.id = 'lichVN'; lich.setAttribute('role', 'dialog'); lich.setAttribute('aria-label', 'Chọn ngày');
        lich.addEventListener('mousedown', e => { if (e.target.tagName !== 'SELECT' && e.target.tagName !== 'OPTION') e.preventDefault(); });
        lich.addEventListener('click', e => {
            const b = e.target.closest('button'); if (!b) return;
            if (b.dataset.d) return datNgay(new Date(xem.getFullYear(), xem.getMonth(), +b.dataset.d));
            if (b.dataset.k) { xem = new Date(xem.getFullYear(), xem.getMonth() + +b.dataset.k, 1); return veLich(); }
            if (b.dataset.a === 'hn') { const t = new Date(); t.setHours(0, 0, 0, 0); return datNgay(t); }
            if (b.dataset.a === 'xoa') return datNgay(null);
            if (b.dataset.a === 'dong') return dongLich(true);
        });
        lich.addEventListener('change', e => { const s = e.target.dataset.s; if (!s) return; xem = s === 'm' ? new Date(xem.getFullYear(), +e.target.value, 1) : new Date(+e.target.value, xem.getMonth(), 1); veLich(); });
        document.body.appendChild(lich);
        document.addEventListener('mousedown', e => { if (oLich && !lich.contains(e.target) && e.target !== oLich) dongLich(false); }, true);
        window.addEventListener('resize', () => dongLich(false));
    }
    function moLich(el) {
        if (!lich) taoLich();
        if (oLich === el && lich.style.display === 'block') return dongLich(true);
        oLich = el; const iso = sangISO(D.get.call(el));
        chon = iso ? new Date(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10)) : null;
        xem = chon ? new Date(chon.getFullYear(), chon.getMonth(), 1) : new Date(new Date().getFullYear(), new Date().getMonth(), 1);
        veLich(); lich.style.display = 'block';
        const r = el.getBoundingClientRect(), w = lich.offsetWidth, h = lich.offsetHeight;
        let top = r.bottom + 4; if (top + h > window.innerHeight - 4 && r.top - h - 4 > 0) top = r.top - h - 4;
        lich.style.top = Math.max(4, top) + 'px'; lich.style.left = Math.max(4, Math.min(r.left, window.innerWidth - w - 4)) + 'px';
    }
    function phimLich(el, ev) {   // điều khiển lịch bằng bàn phím khi lịch đang mở
        if (oLich !== el || !lich || lich.style.display !== 'block') return false;
        const doi = n => { const g = chon || new Date(xem.getFullYear(), xem.getMonth(), 1); chon = new Date(g.getFullYear(), g.getMonth(), g.getDate() + n); xem = new Date(chon.getFullYear(), chon.getMonth(), 1); veLich(); };
        switch (ev.key) {
            case 'Escape': dongLich(true); break;
            case 'Enter': if (chon) datNgay(chon); else dongLich(true); break;
            case 'ArrowLeft': doi(-1); break; case 'ArrowRight': doi(1); break; case 'ArrowUp': doi(-7); break; case 'ArrowDown': doi(7); break;
            case 'PageUp': xem = new Date(xem.getFullYear(), xem.getMonth() - 1, 1); veLich(); break;
            case 'PageDown': xem = new Date(xem.getFullYear(), xem.getMonth() + 1, 1); veLich(); break;
            case 'Tab': dongLich(false); return false;
            default: return false;
        }
        ev.preventDefault(); ev.stopPropagation(); return true;
    }
    function doi(el) {
        if (el.__ngayVN || el.type !== 'date') return; el.__ngayVN = true;
        const iso = D.get.call(el);
        el.dataset.ngayTitle = el.title || '';
        el.type = 'text'; el.inputMode = 'numeric'; el.autocomplete = 'off'; el.maxLength = 10;
        el.placeholder = 'dd/mm/yyyy';
        el.classList.add('o-ngay-vn');
        Object.defineProperty(el, 'value', { configurable: true, get() { return sangISO(D.get.call(this)); }, set(v) { D.set.call(this, sangVN(v)); danhDau(this); } });
        D.set.call(el, sangVN(iso));
        el.addEventListener('input', ev => { dinhDang(el, ev); danhDau(el); }, true);
        el.addEventListener('blur', () => { const iso2 = sangISO(D.get.call(el)); if (iso2) D.set.call(el, sangVN(iso2)); danhDau(el); });
        // bấm vào ô (không phải biểu tượng lịch) → bôi đen toàn bộ để gõ đè ngay
        let vuaBam = false;
        el.addEventListener('mousedown', ev => {
            const r = el.getBoundingClientRect();
            if (ev.clientX > r.right - 30 && !el.disabled && !el.readOnly) { ev.preventDefault(); el.focus({ preventScroll: true }); moLich(el); return; }
            vuaBam = document.activeElement !== el;
        });
        el.addEventListener('mouseup', ev => { if (vuaBam) { vuaBam = false; if (D.get.call(el)) { ev.preventDefault(); el.select(); } } });
        el.addEventListener('focus', () => { if (D.get.call(el)) setTimeout(() => { if (document.activeElement === el && el.selectionStart === el.selectionEnd && !vuaBam) el.select(); }, 0); });
        el.addEventListener('keydown', ev => {
            if (phimLich(el, ev)) return;
            if ((ev.altKey && ev.key === 'ArrowDown') || ev.key === 'F4') { ev.preventDefault(); moLich(el); }
        });
    }
    const quet = goc => { if (!goc || !goc.querySelectorAll) return; if (goc.matches && goc.matches('input[type="date"]')) doi(goc); goc.querySelectorAll('input[type="date"]').forEach(doi); };
    const st = document.createElement('style');
    st.textContent = 'input.o-ngay-vn{padding-right:28px!important;background-image:url("data:image/svg+xml,%3Csvg xmlns=%27http://www.w3.org/2000/svg%27 width=%2716%27 height=%2716%27 viewBox=%270 0 24 24%27 fill=%27none%27 stroke=%27%2360a5fa%27 stroke-width=%272%27%3E%3Crect x=%273%27 y=%275%27 width=%2718%27 height=%2716%27 rx=%272%27/%3E%3Cpath d=%27M16 3v4M8 3v4M3 10h18%27/%3E%3C/svg%3E");background-repeat:no-repeat;background-position:right 7px center;background-size:16px;cursor:text}'
        + '#lichVN{position:fixed;z-index:2147483000;display:none;width:252px;background:#1f2937;color:#f3f4f6;border:1px solid #4b5563;border-radius:10px;box-shadow:0 10px 30px rgba(0,0,0,.5);padding:8px;font:13px/1.2 system-ui,Arial,sans-serif;user-select:none}'
        + '#lichVN .lh-dau{display:flex;gap:4px;align-items:center;margin-bottom:6px}#lichVN .lh-dau select{flex:1;background:#111827;color:#fff;border:1px solid #4b5563;border-radius:6px;padding:3px 2px;font-size:12px}'
        + '#lichVN button{background:none;border:0;color:inherit;cursor:pointer;border-radius:6px;font:inherit}#lichVN .lh-dau button{width:26px;height:26px;font-size:18px;background:#374151}#lichVN .lh-dau button:hover{background:#4b5563}'
        + '#lichVN .lh-tu,#lichVN .lh-ngay{display:grid;grid-template-columns:repeat(7,1fr);gap:2px;text-align:center}#lichVN .lh-tu span{font-size:11px;color:#9ca3af;padding:2px 0}'
        + '#lichVN .lh-ngay button{height:28px}#lichVN .lh-ngay button:hover{background:#374151}#lichVN .cn{color:#f87171}#lichVN .hn{outline:1px solid #60a5fa}#lichVN .chon{background:#2563eb!important;color:#fff!important;font-weight:700}'
        + '#lichVN .lh-cuoi{display:flex;justify-content:space-between;margin-top:6px;border-top:1px solid #374151;padding-top:6px}#lichVN .lh-cuoi button{font-size:12px;color:#93c5fd;padding:3px 6px}#lichVN .lh-cuoi button:hover{background:#374151}';
    document.head.appendChild(st);
    new MutationObserver(ds => ds.forEach(d => { d.addedNodes.forEach(quet); if (d.type === 'attributes' && d.target.type === 'date') doi(d.target); })).observe(document.documentElement, { childList: true, subtree: true, attributes: true, attributeFilter: ['type'] });
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', () => quet(document)); else quet(document);
    window.ngayVN = { sangISO, sangVN, moLich };
})();
