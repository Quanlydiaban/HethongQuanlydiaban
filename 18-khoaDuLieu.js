// ===== KHÓA DỮ LIỆU: tạo khóa, mở khóa, ghi nhớ trên máy riêng, chuyển đổi dữ liệu cũ (v2026.12.46) =====
// Đi cùng app/00-maHoa.js. Cấu hình lưu ở cau_hinh_ma_hoa/chung (Rules v2.6: cán bộ có quyền đọc, chỉ Admin ghi):
//   { bat, phienBan, salt, vong, iv, khoaBoc, vanTay, taoLuc, taoBoi, doiLuc }
//   khoaBoc = AES-GCM( K , khóa sinh từ MẬT KHẨU KHÓA bằng PBKDF2-SHA256 `vong` vòng ); vanTay = 16 ký tự đầu SHA-256(K) để đối chiếu mã khôi phục.
(function () {
    'use strict';
    const MH = window.MH; if (!MH) return;
    const E = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const VONG = 600000, DOC = () => dbFirestore.collection('cau_hinh_ma_hoa').doc('chung');
    const coMay = () => typeof CHE_DO_FIREBASE !== 'undefined' && CHE_DO_FIREBASE && typeof dbFirestore !== 'undefined' && dbFirestore;
    const toi = () => (typeof currentUser !== 'undefined' && currentUser) ? currentUser : null;
    const hex = u => Array.from(u, b => b.toString(16).padStart(2, '0')).join('');
    const unhex = s => { s = String(s).replace(/[^0-9a-f]/gi, ''); if (s.length !== 64) return null; const u = new Uint8Array(32); for (let i = 0; i < 32; i++) u[i] = parseInt(s.substr(i * 2, 2), 16); return u; };
    async function vanTay(K) { return hex(new Uint8Array(await crypto.subtle.digest('SHA-256', K))).slice(0, 16); }
    async function kek(matKhau, salt, vong) {
        const goc = await crypto.subtle.importKey('raw', new TextEncoder().encode(matKhau), 'PBKDF2', false, ['deriveKey']);
        return crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: vong, hash: 'SHA-256' }, goc, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
    }
    async function bocKhoa(K, matKhau) {
        const salt = MH.ngauNhien(16), iv = MH.ngauNhien(12), k = await kek(matKhau, salt, VONG);
        const c = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, k, K));
        return { salt: MH.b64(salt), vong: VONG, iv: MH.b64(iv), khoaBoc: MH.b64(c) };
    }
    async function moBoc(ch, matKhau) {
        const k = await kek(matKhau, MH.unb64(ch.salt), ch.vong || VONG);
        return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: MH.unb64(ch.iv) }, k, MH.unb64(ch.khoaBoc)));
    }
    MH._bocKhoa = bocKhoa; MH._moBoc = moBoc; MH._vanTay = vanTay;

    // ---------- ghi nhớ khóa trên MÁY RIÊNG (IndexedDB, bọc bằng khóa thiết bị không xuất được) ----------
    const idb = () => new Promise((ok, loi) => { const r = indexedDB.open('qldb-khoa', 1); r.onupgradeneeded = () => r.result.createObjectStore('k'); r.onsuccess = () => ok(r.result); r.onerror = () => loi(r.error); });
    const idbLay = async k => { const db = await idb(); return new Promise(ok => { const t = db.transaction('k').objectStore('k').get(k); t.onsuccess = () => ok(t.result); t.onerror = () => ok(null); }); };
    const idbGhi = async (k, v) => { const db = await idb(); return new Promise(ok => { const t = db.transaction('k', 'readwrite'); t.objectStore('k').put(v, k); t.oncomplete = () => ok(true); t.onerror = () => ok(false); }); };
    const idbXoa = async () => { try { const db = await idb(); await new Promise(ok => { const t = db.transaction('k', 'readwrite'); t.objectStore('k').clear(); t.oncomplete = ok; t.onerror = ok; }); } catch (e) { } };
    async function nhoTrenMay(K, vt) {
        let tb = await idbLay('thietBi');
        if (!tb) { tb = await crypto.subtle.generateKey({ name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']); await idbGhi('thietBi', tb); }
        const iv = MH.ngauNhien(12), c = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, tb, K));
        await idbGhi('khoa', { iv, c, vt });
    }
    async function layTuMay(vt) {
        try {
            const tb = await idbLay('thietBi'), x = await idbLay('khoa');
            if (!tb || !x || x.vt !== vt) return null;
            return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: x.iv }, tb, x.c));
        } catch (e) { return null; }
    }
    MH.quenTrenMay = idbXoa;

    // ---------- tải cấu hình ----------
    async function taiCauHinh() {
        let ch = null;
        try { const d = await DOC().get({ source: 'server' }); ch = d.exists ? d.data() : { bat: false }; }
        catch (e) {
            if (e && e.code === 'permission-denied') ch = { bat: false, chuaCoRules: true };
            else { try { ch = JSON.parse(localStorage.getItem('mhCauHinh') || 'null'); } catch (e2) { } }
        }
        ch = ch || { bat: false };
        MH.cauHinh = ch; MH.bat = !!ch.bat; MH.daTai = true;
        try { localStorage.setItem('mhCauHinh', JSON.stringify({ bat: ch.bat, salt: ch.salt, vong: ch.vong, iv: ch.iv, khoaBoc: ch.khoaBoc, vanTay: ch.vanTay })); } catch (e) { }
        return ch;
    }

    // ---------- hộp mở khóa ----------
    function hopMoKhoa(ch) {
        return new Promise(res => {
            const rieng = typeof window.laMayRieng === 'function' && window.laMayRieng();
            const d = document.createElement('div');
            d.style.cssText = 'position:fixed;inset:0;z-index:100001;background:#0b1220;display:flex;align-items:center;justify-content:center';
            d.innerHTML = `<form style="background:#111827;color:#e5e7eb;border:1px solid #374151;border-radius:12px;padding:20px;width:min(440px,92vw);font-size:13px" autocomplete="off">
              <div style="font-size:16px;font-weight:700;margin-bottom:6px">🔐 Mở khóa dữ liệu</div>
              <div style="color:#9ca3af;margin-bottom:12px">Dữ liệu công dân trên máy chủ đã được mã hóa. Nhập <b>mật khẩu khóa dữ liệu</b> do Admin giao (khác mật khẩu đăng nhập).</div>
              <input type="password" name="mk" placeholder="Mật khẩu khóa dữ liệu" style="width:100%;padding:8px;background:#0b1220;border:1px solid #4b5563;border-radius:6px;color:#fff">
              ${rieng ? '<label style="display:block;margin-top:8px;color:#d1d5db"><input type="checkbox" name="nho" checked> Ghi nhớ trên máy riêng này (lần sau không phải nhập)</label>' : '<div style="margin-top:8px;color:#9ca3af">Máy dùng chung: khóa chỉ giữ trong phiên này.</div>'}
              <details style="margin-top:8px;color:#9ca3af"><summary style="cursor:pointer">Dùng mã khôi phục (64 ký tự)</summary><input name="kp" placeholder="Mã khôi phục" style="width:100%;margin-top:6px;padding:6px;background:#0b1220;border:1px solid #4b5563;border-radius:6px;color:#fff;font-family:monospace"></details>
              <div data-loi style="color:#f87171;min-height:18px;margin:8px 0"></div>
              <div style="display:flex;gap:8px;justify-content:space-between"><button type="button" data-ra style="padding:7px 12px;border-radius:6px;background:#374151">Đăng xuất</button>
              <button type="submit" style="padding:7px 16px;border-radius:6px;background:#2563eb;color:#fff;font-weight:700">Mở khóa</button></div></form>`;
            document.body.appendChild(d);
            const f = d.querySelector('form'), loi = d.querySelector('[data-loi]');
            d.querySelector('[data-ra]').onclick = () => { d.remove(); res(null); };
            f.onsubmit = async e => {
                e.preventDefault(); loi.textContent = 'Đang kiểm tra...';
                let K = null;
                try {
                    if (f.querySelector('[name=kp]').value.trim()) { K = unhex(f.querySelector('[name=kp]').value); if (!K || await vanTay(K) !== ch.vanTay) K = null; }
                    else if (f.querySelector('[name=mk]').value) K = await moBoc(ch, f.querySelector('[name=mk]').value);
                } catch (e2) { K = null; }
                if (!K) { loi.textContent = 'Sai mật khẩu khóa hoặc mã khôi phục.'; return; }
                if (f.querySelector('[name=nho]') && f.querySelector('[name=nho]').checked) { try { await nhoTrenMay(K, ch.vanTay); } catch (e3) { } }
                d.remove(); res(K);
            };
            setTimeout(() => f.querySelector('[name=mk]').focus(), 30);
        });
    }

    // bảo đảm đã mở khóa (nếu đã bật mã hóa). Trả false nếu người dùng chọn đăng xuất.
    MH.baoDamMoKhoa = async function () {
        if (!coMay()) return true;
        const ch = await taiCauHinh();
        if (!ch.bat) return true;
        if (MH.khoa) return true;
        let K = await layTuMay(ch.vanTay);
        if (!K) K = await hopMoKhoa(ch);
        if (!K) return false;
        MH.khoa = K;
        return true;
    };

    // chặn mở giao diện dữ liệu cho đến khi mở khóa
    function bocDangNhap() {
        const goc = window.kichHoatSauDangNhapFirebase;
        if (typeof goc !== 'function' || goc._mh) return false;
        const moi = async function (user, quyen) {
            const self = this, args = arguments;
            let ok = true;
            try { ok = await MH.baoDamMoKhoa(); } catch (e) { console.warn('Lỗi mở khóa dữ liệu:', e); }
            if (!ok) { try { dangXuat(); } catch (e) { location.reload(); } return; }
            return goc.apply(self, args);
        };
        moi._mh = true; window.kichHoatSauDangNhapFirebase = moi;
        return true;
    }
    if (!bocDangNhap()) window.addEventListener('load', bocDangNhap);
    // đăng xuất: xóa khóa trong bộ nhớ; máy dùng chung thì xóa cả khóa đã nhớ
    window.addEventListener('pagehide', () => { MH.khoa = null; });

    // ======================================================================================
    //  BẢNG ĐIỀU KHIỂN MÃ HÓA (Admin)
    // ======================================================================================
    window.mhMoBang = async function () {
        if (!coMay() || !toi() || toi().role !== 'admin') return alert('Chỉ Admin quản lý khóa dữ liệu.');
        const ch = await taiCauHinh();
        const d = document.createElement('div');
        d.style.cssText = 'position:fixed;inset:0;z-index:99990;background:rgba(0,0,0,.65);display:flex;align-items:center;justify-content:center';
        const trangThai = ch.chuaCoRules ? '<b style="color:#fbbf24">Máy chủ chưa có Rules v2.6</b> — dán Rules v2.6 và Publish trước khi bật.'
            : ch.bat ? `<b style="color:#34d399">ĐANG BẬT</b> — vân tay khóa <code>${E(ch.vanTay)}</code>, tạo ${E(ch.taoLuc || '')} bởi ${E(ch.taoBoi || '')}${MH.khoa ? ' · máy này đã mở khóa' : ''}`
                : '<b style="color:#9ca3af">CHƯA BẬT</b> — dữ liệu trên máy chủ đang ở dạng đọc được.';
        d.innerHTML = `<div style="background:#111827;color:#e5e7eb;border:1px solid #374151;border-radius:10px;width:min(760px,96vw);max-height:90vh;overflow:auto;padding:16px;font-size:13px">
          <div style="display:flex;justify-content:space-between"><b style="font-size:15px">🔐 Mã hóa dữ liệu công dân</b><button data-dong style="padding:4px 10px;background:#374151;border-radius:6px">Đóng</button></div>
          <div style="margin:8px 0">${trangThai}</div>
          <div style="color:#9ca3af;margin-bottom:10px">Mã hóa: hộ khẩu, nhân khẩu, đối tượng KV3, tạm vắng, hồ sơ xóa ĐKTT, sổ giao nhận, thủ tục cư trú, nhật ký địa bàn, cơ sở, bản sao trước xóa và phần chi tiết của nhật ký hoạt động mới.
           Giữ chữ thường: phường, khu vực, Ô, người tạo, thời gian, trạng thái (máy chủ cần để phân quyền). <b>Chưa mã hóa:</b> dữ liệu sổ KV (so_cskv) và nhật ký hoạt động cũ (máy chủ không cho sửa nhật ký).</div>
          ${!ch.bat && !ch.chuaCoRules ? `<div style="border:1px solid #374151;border-radius:8px;padding:10px;margin-bottom:10px"><b>Bước 1. Tạo khóa và bật</b>
             <ol style="margin:6px 0 6px 18px;color:#d1d5db"><li>Mọi cán bộ đã cập nhật lên bản ${typeof PHIEN_BAN_APP !== 'undefined' ? PHIEN_BAN_APP : 'mới'} (bản cũ sẽ không đọc được dữ liệu đã mã hóa).</li><li>Đặt mật khẩu khóa (từ 12 ký tự), giao trực tiếp cho từng cán bộ — không gửi qua Zalo/mạng xã hội.</li><li>In mã khôi phục, niêm phong cất két. <b>Mất cả mật khẩu khóa lẫn mã khôi phục = mất toàn bộ dữ liệu.</b></li></ol>
             <input type="password" data-m1 placeholder="Mật khẩu khóa (≥ 12 ký tự)" style="width:48%;padding:6px;background:#0b1220;border:1px solid #4b5563;border-radius:6px;color:#fff"> <input type="password" data-m2 placeholder="Nhập lại" style="width:48%;padding:6px;background:#0b1220;border:1px solid #4b5563;border-radius:6px;color:#fff">
             <div style="margin-top:8px"><button data-tao style="padding:6px 12px;background:#2563eb;border-radius:6px;color:#fff;font-weight:600">Tạo khóa, in mã khôi phục và BẬT mã hóa</button></div></div>` : ''}
          ${ch.bat ? `<div style="border:1px solid #374151;border-radius:8px;padding:10px;margin-bottom:10px"><b>Bước 2. Mã hóa dữ liệu đã có</b>
             <div style="color:#9ca3af;margin:4px 0">Đọc từng tài liệu, ghi lại ở dạng mã. Tốn 1 lượt đọc + 1 lượt ghi mỗi tài liệu (gói miễn phí: 20.000 ghi/ngày) — hết hạn mức thì dừng, hôm sau bấm lại để làm tiếp (tài liệu đã mã hóa được bỏ qua).</div>
             <button data-chuyen style="padding:6px 12px;background:#065f46;border-radius:6px;color:#fff;font-weight:600">Kiểm tra và mã hóa dữ liệu đã có</button> <span data-kq></span></div>
           <div style="border:1px solid #374151;border-radius:8px;padding:10px;margin-bottom:10px"><b>Đổi mật khẩu khóa</b> <span style="color:#9ca3af">(dữ liệu không phải mã hóa lại; cán bộ nhập mật khẩu mới ở lần đăng nhập sau)</span><br>
             <input type="password" data-n1 placeholder="Mật khẩu khóa mới (≥ 12 ký tự)" style="width:48%;padding:6px;margin-top:6px;background:#0b1220;border:1px solid #4b5563;border-radius:6px;color:#fff"> <input type="password" data-n2 placeholder="Nhập lại" style="width:48%;padding:6px;background:#0b1220;border:1px solid #4b5563;border-radius:6px;color:#fff">
             <div style="margin-top:6px"><button data-doi style="padding:6px 12px;background:#374151;border-radius:6px">Đổi mật khẩu khóa</button> <button data-in style="padding:6px 12px;background:#374151;border-radius:6px">In lại mã khôi phục</button> <button data-quen style="padding:6px 12px;background:#374151;border-radius:6px">Quên khóa đã nhớ trên máy này</button></div></div>
           <div style="border:1px solid #7f1d1d;border-radius:8px;padding:10px"><b>Tắt mã hóa</b> <span style="color:#9ca3af">— giải mã toàn bộ về dạng đọc được rồi tắt. Chỉ dùng khi lãnh đạo yêu cầu.</span><br><button data-tat style="margin-top:6px;padding:6px 12px;background:#7f1d1d;border-radius:6px">Giải mã toàn bộ và tắt</button> <span data-kq2></span></div>` : ''}
        </div>`;
        document.body.appendChild(d);
        const $ = s => d.querySelector(s);
        $('[data-dong]').onclick = () => d.remove();
        const nut = (s, fn) => { const b = $(s); if (b) b.onclick = fn; };
        nut('[data-tao]', async () => {
            const m1 = $('[data-m1]').value, m2 = $('[data-m2]').value;
            if (m1.length < 12) return alert('Mật khẩu khóa cần từ 12 ký tự (nên gồm chữ hoa, chữ thường, số).');
            if (m1 !== m2) return alert('Hai lần nhập chưa giống nhau.');
            if (!confirm('BẬT MÃ HÓA toàn hệ thống?\n\nTừ lúc này mọi cán bộ phải nhập mật khẩu khóa khi đăng nhập. Đã kiểm tra mọi cán bộ dùng bản mới chưa?')) return;
            const K = MH.ngauNhien(32), vt = await vanTay(K), boc = await bocKhoa(K, m1);
            inMaKhoiPhuc(K, vt);
            if (!confirm('Đã in / lưu được TỜ MÃ KHÔI PHỤC chưa?\n\nBấm OK để bật mã hóa. Bấm Hủy để dừng (chưa bật gì).')) return;
            try {
                await DOC().set(Object.assign({ bat: true, phienBan: 1, vanTay: vt, taoLuc: new Date().toISOString(), taoBoi: toi().email }, boc));
                MH.khoa = K; MH.bat = true;
                ghiNhatKy('BẬT mã hóa dữ liệu', 'Vân tay khóa ' + vt);
                alert('✅ Đã bật mã hóa. Dữ liệu ghi mới từ giờ được mã hóa.\nBước tiếp theo: "Kiểm tra và mã hóa dữ liệu đã có".');
                d.remove(); window.mhMoBang();
            } catch (e) { alert('Không bật được: ' + e.message + (e.code === 'permission-denied' ? '\n→ Máy chủ chưa có Rules v2.6.' : '')); }
        });
        nut('[data-chuyen]', () => chuyenDoi('ma', $('[data-kq]')));
        nut('[data-tat]', async () => {
            if (!confirm('Giải mã TOÀN BỘ dữ liệu về dạng đọc được và TẮT mã hóa?')) return;
            const ok = await chuyenDoi('giai', $('[data-kq2]'));
            if (ok) { await DOC().set({ bat: false, tatLuc: new Date().toISOString(), tatBoi: toi().email }); MH.bat = false; ghiNhatKy('TẮT mã hóa dữ liệu', ''); alert('Đã tắt mã hóa.'); }
        });
        nut('[data-doi]', async () => {
            const n1 = $('[data-n1]').value, n2 = $('[data-n2]').value;
            if (!MH.khoa) return alert('Máy này chưa mở khóa.');
            if (n1.length < 12 || n1 !== n2) return alert('Mật khẩu mới cần ≥ 12 ký tự và nhập lại giống nhau.');
            try { await DOC().set(Object.assign({}, ch, await bocKhoa(MH.khoa, n1), { doiLuc: new Date().toISOString(), doiBoi: toi().email })); ghiNhatKy('Đổi mật khẩu khóa dữ liệu', ''); alert('✅ Đã đổi. Báo cho cán bộ mật khẩu khóa mới.'); }
            catch (e) { alert('Không đổi được: ' + e.message); }
        });
        nut('[data-in]', async () => { if (!MH.khoa) return alert('Máy này chưa mở khóa.'); inMaKhoiPhuc(MH.khoa, await vanTay(MH.khoa)); });
        nut('[data-quen]', async () => { await idbXoa(); alert('Đã xóa khóa nhớ trên máy này.'); });
    };

    function inMaKhoiPhuc(K, vt) {
        const h = hex(K).toUpperCase().match(/.{4}/g).join(' ');
        const w = window.open('', '_blank', 'width=720,height=600');
        if (!w) return alert('Trình duyệt chặn cửa sổ in. Chép tay mã khôi phục sau:\n\n' + h + '\n\nVân tay: ' + vt);
        w.document.write(`<html><head><meta charset="utf-8"><title>MÃ KHÔI PHỤC KHÓA DỮ LIỆU</title></head><body style="font-family:'Times New Roman';padding:30px">
          <p style="text-align:center;font-weight:bold">CÔNG AN PHƯỜNG TÂN AN</p><h2 style="text-align:center">TỜ MÃ KHÔI PHỤC KHÓA DỮ LIỆU<br><small>(TÀI LIỆU MẬT — niêm phong, cất két)</small></h2>
          <p>Phần mềm Quản lý địa bàn CSKV — vân tay khóa: <b>${vt}</b> — lập ngày ${new Date().toLocaleDateString('vi-VN')}.</p>
          <p style="font-family:monospace;font-size:20px;border:2px solid #000;padding:14px;letter-spacing:1px">${h}</p>
          <p>Dùng khi quên mật khẩu khóa: màn hình "Mở khóa dữ liệu" ▸ "Dùng mã khôi phục". Ai có mã này đọc được toàn bộ dữ liệu đã mã hóa.</p>
          <p style="margin-top:40px">Người lập (ký, ghi rõ họ tên) ............................................ &nbsp;&nbsp; Lãnh đạo (ký) ............................................</p>
          <script>setTimeout(()=>print(),300)<\/script></body></html>`);
        w.document.close();
    }

    // ---------- chuyển đổi dữ liệu đã có: 'ma' = mã hóa, 'giai' = giải mã ----------
    const CHUYEN_COL = ['households', 'doi_tuong_quan_ly', 'khai_bao_tam_vang', 'ho_so_xoa_dktt', 'so_giao_nhan_ho_so', 'thu_tuc_cu_tru', 'nhat_ky_dia_ban', 'co_so_dia_ban', 'backup_truoc_xoa'];
    function canChuyen(raw, huong) {
        let can = false;
        const xet = v => {
            if (can) return;
            if (MH.laMa(v)) { if (huong === 'giai') can = true; return; }
            if (v && typeof v === 'object' && !Array.isArray(v) && !(v instanceof firebase.firestore.Timestamp) && !(v instanceof firebase.firestore.FieldValue) && !(v instanceof firebase.firestore.GeoPoint) && !(v instanceof firebase.firestore.DocumentReference) && !(v instanceof Date)) { Object.values(v).forEach(xet); return; }
            if (huong === 'ma' && ((typeof v === 'string' && v !== '') || typeof v === 'number' || (Array.isArray(v) && v.length))) can = true;
        };
        for (const k of Object.keys(raw)) { if (MH.GIU_NGUYEN.has(k)) continue; xet(raw[k]); if (can) break; }
        return can;
    }
    MH._canChuyen = canChuyen;
    async function chuyenDoi(huong, kq) {
        if (!MH.khoa) { alert('Máy này chưa mở khóa.'); return false; }
        const batCu = MH.bat;
        let ngatNghe = false;
        try { if (typeof huyLangNgheHoGiaDinh === 'function' && huyLangNgheHoGiaDinh) { huyLangNgheHoGiaDinh(); huyLangNgheHoGiaDinh = null; ngatNghe = true; } } catch (e) { }
        let tong = 0, lam = 0, loi = 0;
        try {
            if (huong === 'giai') MH.bat = false;       // ghi ra dạng thường
            for (const col of CHUYEN_COL) {
                kq.textContent = 'Đang đọc ' + col + '...';
                let snap;
                try { snap = await dbFirestore.collection(col).get({ source: 'server' }); } catch (e) { loi++; console.warn(col, e.message); continue; }
                const can = snap.docs.filter(s => !s.metadata.hasPendingWrites && canChuyen(MH.duLieuGoc(s) || {}, huong));
                tong += snap.size;
                for (let i = 0; i < can.length; i += 300) {
                    const b = dbFirestore.batch();
                    can.slice(i, i + 300).forEach(s => b.set(s.ref, s.data()));
                    try { await b.commit(); lam += Math.min(300, can.length - i); }
                    catch (e) {
                        loi++;
                        if (e.code === 'resource-exhausted') { kq.textContent = '⏸ Hết hạn mức ghi hôm nay — đã xử lý ' + lam + ' tài liệu. Sau 15:00 hôm nay (giờ VN) bấm lại để làm tiếp.'; ghiNhatKy('Chuyển đổi mã hóa (tạm dừng)', huong + ': ' + lam); return false; }
                        console.warn('Lỗi ghi ' + col, e.message);
                    }
                    kq.textContent = col + ': ' + Math.min(i + 300, can.length) + '/' + can.length + ' · tổng đã xử lý ' + lam;
                }
            }
            kq.textContent = '✅ Xong: ' + lam + ' tài liệu đã ' + (huong === 'ma' ? 'mã hóa' : 'giải mã') + ' / ' + tong + ' tài liệu đã kiểm tra' + (loi ? ' · ' + loi + ' lỗi (xem F12)' : '');
            ghiNhatKy(huong === 'ma' ? 'Mã hóa dữ liệu đã có' : 'Giải mã dữ liệu', lam + '/' + tong + (loi ? ', ' + loi + ' lỗi' : ''));
            return !loi;
        } finally {
            if (huong === 'giai' && loi) MH.bat = batCu;
            if (ngatNghe) { try { dangKyLangNgheHoGiaDinh(); } catch (e) { } }
        }
    }
    MH._chuyenDoi = chuyenDoi;

    // nút cho Admin
    setInterval(() => { const b = document.getElementById('btnMaHoaDL'); if (b) b.classList.toggle('hidden', !(toi() && toi().role === 'admin')); }, 3000);
})();
