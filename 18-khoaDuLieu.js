// ===== KHÓA DỮ LIỆU — MỖI TÀI KHOẢN MỘT MÃ PIN RIÊNG (v2026.12.49) =====
// Đi cùng app/00-maHoa.js.
//  • Cả hệ thống có 1 khóa dữ liệu K (32 byte ngẫu nhiên). Không có "mật khẩu chung".
//  • Mỗi tài khoản tự đặt MÃ PIN riêng. Máy tạo 1 cặp khóa ECDH P-256; khóa bí mật được bọc bằng PIN (PBKDF2-SHA256 600.000 vòng)
//    rồi lưu ở khoa_nguoi/{email} cùng khóa công khai. Không ai (kể cả Admin, Google) biết PIN.
//  • Admin bấm "Cấp khóa": phần mềm bọc K bằng khóa công khai của người đó (ECDH + AES-GCM) → chỉ người đó, bằng PIN của mình, mở được.
//  • Thu hồi: Admin xóa phần "cap" của người đó. Quên PIN: tự đặt PIN mới → Admin cấp lại (dữ liệu không mất).
//  • cau_hinh_ma_hoa/chung: { bat, phienBan:2, vanTay, taoLuc, taoBoi } — không chứa khóa. Mã khôi phục (chính K) in ra cho Admin cất két.
(function () {
    'use strict';
    const MH = window.MH; if (!MH) return;
    const E = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const VONG = 600000, PIN_TOI_THIEU = 6;
    const DOC = () => dbFirestore.collection('cau_hinh_ma_hoa').doc('chung');
    const DOC_NGUOI = em => dbFirestore.collection('khoa_nguoi').doc(String(em).toLowerCase());
    const coMay = () => typeof CHE_DO_FIREBASE !== 'undefined' && CHE_DO_FIREBASE && typeof dbFirestore !== 'undefined' && dbFirestore;
    const toi = () => (typeof currentUser !== 'undefined' && currentUser) ? currentUser : null;
    const emailToi = () => { const u = toi(); let e = u && u.email; if (!e) { try { e = firebase.auth().currentUser.email; } catch (x) { } } return String(e || '').toLowerCase(); };
    const hex = u => Array.from(u, b => b.toString(16).padStart(2, '0')).join('');
    const unhex = s => { s = String(s).replace(/[^0-9a-f]/gi, ''); if (s.length !== 64) return null; const u = new Uint8Array(32); for (let i = 0; i < 32; i++) u[i] = parseInt(s.substr(i * 2, 2), 16); return u; };
    const S = crypto.subtle;
    async function vanTay(K) { return hex(new Uint8Array(await S.digest('SHA-256', K))).slice(0, 16); }
    async function kekPin(pin, salt, vong) {
        const goc = await S.importKey('raw', new TextEncoder().encode(pin), 'PBKDF2', false, ['deriveKey']);
        return S.deriveKey({ name: 'PBKDF2', salt, iterations: vong, hash: 'SHA-256' }, goc, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
    }
    const EC = { name: 'ECDH', namedCurve: 'P-256' };

    // ---- cặp khóa của người dùng, bọc bằng PIN ----
    async function taoCapKhoa(pin) {
        const cap = await S.generateKey(EC, true, ['deriveKey']);
        const pub = await S.exportKey('jwk', cap.publicKey);
        const pk8 = new Uint8Array(await S.exportKey('pkcs8', cap.privateKey));
        const salt = MH.ngauNhien(16), iv = MH.ngauNhien(12), k = await kekPin(pin, salt, VONG);
        const boc = new Uint8Array(await S.encrypt({ name: 'AES-GCM', iv }, k, pk8));
        pk8.fill(0);
        const bi = await S.importKey('pkcs8', await S.exportKey('pkcs8', cap.privateKey), EC, false, ['deriveKey']);
        return { luu: { pub: JSON.stringify({ kty: pub.kty, crv: pub.crv, x: pub.x, y: pub.y }), privBoc: MH.b64(boc), salt: MH.b64(salt), iv: MH.b64(iv), vong: VONG }, bi };
    }
    async function moKhoaBiMat(d, pin) {
        const k = await kekPin(pin, MH.unb64(d.salt), d.vong || VONG);
        const pk8 = await S.decrypt({ name: 'AES-GCM', iv: MH.unb64(d.iv) }, k, MH.unb64(d.privBoc));   // sai PIN → lỗi (GCM)
        return S.importKey('pkcs8', pk8, EC, false, ['deriveKey']);
    }
    async function bocChoNguoi(K, pubJson) {   // Admin làm
        const pub = await S.importKey('jwk', JSON.parse(pubJson), EC, false, []);
        const tam = await S.generateKey(EC, true, ['deriveKey']);
        const aes = await S.deriveKey({ name: 'ECDH', public: pub }, tam.privateKey, { name: 'AES-GCM', length: 256 }, false, ['encrypt']);
        const iv = MH.ngauNhien(12), c = new Uint8Array(await S.encrypt({ name: 'AES-GCM', iv }, aes, K));
        const ep = await S.exportKey('jwk', tam.publicKey);
        return { ephPub: JSON.stringify({ kty: ep.kty, crv: ep.crv, x: ep.x, y: ep.y }), iv: MH.b64(iv), c: MH.b64(c), vanTay: await vanTay(K) };
    }
    async function moCap(cap, bi) {
        const ep = await S.importKey('jwk', JSON.parse(cap.ephPub), EC, false, []);
        const aes = await S.deriveKey({ name: 'ECDH', public: ep }, bi, { name: 'AES-GCM', length: 256 }, false, ['decrypt']);
        return new Uint8Array(await S.decrypt({ name: 'AES-GCM', iv: MH.unb64(cap.iv) }, aes, MH.unb64(cap.c)));
    }
    MH._taoCapKhoa = taoCapKhoa; MH._moKhoaBiMat = moKhoaBiMat; MH._bocChoNguoi = bocChoNguoi; MH._moCap = moCap; MH._vanTay = vanTay;

    // ---------- ghi nhớ khóa trên MÁY RIÊNG, THEO TỪNG TÀI KHOẢN (IndexedDB, bọc bằng khóa thiết bị không xuất được) ----------
    const idb = () => new Promise((ok, loi) => { const r = indexedDB.open('qldb-khoa', 1); r.onupgradeneeded = () => r.result.createObjectStore('k'); r.onsuccess = () => ok(r.result); r.onerror = () => loi(r.error); });
    const idbLay = async k => { const db = await idb(); return new Promise(ok => { const t = db.transaction('k').objectStore('k').get(k); t.onsuccess = () => ok(t.result); t.onerror = () => ok(null); }); };
    const idbGhi = async (k, v) => { const db = await idb(); return new Promise(ok => { const t = db.transaction('k', 'readwrite'); t.objectStore('k').put(v, k); t.oncomplete = () => ok(true); t.onerror = () => ok(false); }); };
    const idbXoaKhoa = async k => { try { const db = await idb(); await new Promise(ok => { const t = db.transaction('k', 'readwrite'); t.objectStore('k').delete(k); t.oncomplete = ok; t.onerror = ok; }); } catch (e) { } };
    async function nhoTrenMay(em, K, vt) {
        let tb = await idbLay('thietBi');
        if (!tb) { tb = await S.generateKey({ name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']); await idbGhi('thietBi', tb); }
        const iv = MH.ngauNhien(12), c = new Uint8Array(await S.encrypt({ name: 'AES-GCM', iv }, tb, K));
        await idbGhi('khoa_' + em, { iv, c, vt });
    }
    async function layTuMay(em, vt) {
        try {
            const tb = await idbLay('thietBi'), x = await idbLay('khoa_' + em);
            if (!tb || !x || x.vt !== vt) return null;
            return new Uint8Array(await S.decrypt({ name: 'AES-GCM', iv: x.iv }, tb, x.c));
        } catch (e) { return null; }
    }
    MH.quenTrenMay = async em => { await idbXoaKhoa('khoa_' + (em || emailToi())); };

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
        try { localStorage.setItem('mhCauHinh', JSON.stringify({ bat: !!ch.bat, vanTay: ch.vanTay || '' })); } catch (e) { }
        return ch;
    }
    async function layHoSoKhoa(em) { try { const d = await DOC_NGUOI(em).get({ source: 'server' }); return d.exists ? d.data() : null; } catch (e) { return e && e.code === 'permission-denied' ? { loiQuyen: true } : null; } }

    // ---------- hộp thoại dùng chung ----------
    function hop(html) {
        const d = document.createElement('div');
        d.style.cssText = 'position:fixed;inset:0;z-index:100001;background:#0b1220;display:flex;align-items:center;justify-content:center';
        d.innerHTML = `<form style="background:#111827;color:#e5e7eb;border:1px solid #374151;border-radius:12px;padding:20px;width:min(460px,92vw);font-size:13px" autocomplete="off">${html}</form>`;
        document.body.appendChild(d);
        return d;
    }
    const oNhap = (ten, ph) => `<input type="password" name="${ten}" inputmode="text" placeholder="${ph}" style="width:100%;padding:8px;margin-top:6px;background:#0b1220;border:1px solid #4b5563;border-radius:6px;color:#fff;letter-spacing:2px">`;
    const nutDuoi = (chinh, phu) => `<div data-loi style="color:#f87171;min-height:18px;margin:8px 0"></div><div style="display:flex;gap:8px;justify-content:space-between"><button type="button" data-ra style="padding:7px 12px;border-radius:6px;background:#374151">${phu || 'Đăng xuất'}</button><button type="submit" style="padding:7px 16px;border-radius:6px;background:#2563eb;color:#fff;font-weight:700">${chinh}</button></div>`;
    const kiemTraPin = (a, b) => { if (String(a).length < PIN_TOI_THIEU) return 'Mã PIN cần từ ' + PIN_TOI_THIEU + ' ký tự (nên 8 ký tự trở lên, có cả chữ và số).'; if (/^(\d)\1+$/.test(a) || /^(0123456|1234567|123456|654321|111111|000000)/.test(a)) return 'Mã PIN quá dễ đoán, hãy chọn mã khác.'; if (a !== b) return 'Hai lần nhập chưa giống nhau.'; return ''; };
    const rieng = () => typeof window.laMayRieng === 'function' && window.laMayRieng();

    // Đặt PIN mới (lần đầu hoặc quên PIN). Trả { bi } hoặc null.
    function hopDatPin(em, laDatLai) {
        return new Promise(res => {
            const d = hop(`<div style="font-size:16px;font-weight:700;margin-bottom:6px">🔑 ${laDatLai ? 'Đặt lại' : 'Đặt'} mã PIN dữ liệu</div>
              <div style="color:#9ca3af;margin-bottom:6px">Tài khoản <b style="color:#e5e7eb">${E(em)}</b>. Mã PIN dùng để mở dữ liệu đã mã hóa trên mọi máy. <b>Khác mật khẩu đăng nhập</b>, không ai biết kể cả Admin.</div>
              ${laDatLai ? '<div style="color:#fbbf24;margin-bottom:6px">Đặt lại PIN sẽ hủy khóa đã cấp cho tài khoản này; cần Admin bấm “Cấp khóa” lại.</div>' : ''}
              ${oNhap('a', 'Mã PIN (từ ' + PIN_TOI_THIEU + ' ký tự)')}${oNhap('b', 'Nhập lại mã PIN')}${nutDuoi(laDatLai ? 'Đặt lại PIN' : 'Lưu mã PIN', 'Hủy')}`);
            const f = d.querySelector('form'), loi = d.querySelector('[data-loi]');
            d.querySelector('[data-ra]').onclick = () => { d.remove(); res(null); };
            f.onsubmit = async e => {
                e.preventDefault();
                const a = f.querySelector('[name=a]').value, b = f.querySelector('[name=b]').value, l = kiemTraPin(a, b);
                if (l) { loi.textContent = l; return; }
                loi.textContent = 'Đang tạo khóa...';
                try {
                    const { luu, bi } = await taoCapKhoa(a);
                    await DOC_NGUOI(em).set(Object.assign({ email: em, datLuc: new Date().toISOString(), cap: null }, luu));
                    try { if (typeof ghiNhatKy === 'function') ghiNhatKy(laDatLai ? 'Đặt lại mã PIN dữ liệu' : 'Đặt mã PIN dữ liệu', em); } catch (x) { }
                    d.remove(); res({ bi });
                } catch (x) { loi.textContent = 'Không lưu được: ' + x.message + (x.code === 'permission-denied' ? ' (máy chủ chưa có Rules v2.7)' : ''); }
            };
            setTimeout(() => f.querySelector('[name=a]').focus(), 30);
        });
    }
    // Nhập PIN để mở. Trả K | 'datlai' | null
    function hopNhapPin(em, hs, ch) {
        return new Promise(res => {
            const d = hop(`<div style="font-size:16px;font-weight:700;margin-bottom:6px">🔐 Mở khóa dữ liệu</div>
              <div style="color:#9ca3af;margin-bottom:4px">Tài khoản <b style="color:#e5e7eb">${E(em)}</b> — nhập <b>mã PIN dữ liệu</b> của tài khoản này.</div>
              ${oNhap('pin', 'Mã PIN')}
              ${rieng() ? '<label style="display:block;margin-top:8px;color:#d1d5db"><input type="checkbox" name="nho" checked> Ghi nhớ cho tài khoản này trên máy riêng này</label>' : '<div style="margin-top:8px;color:#9ca3af">Máy dùng chung: khóa chỉ giữ trong phiên này.</div>'}
              <div style="margin-top:8px;display:flex;gap:12px;flex-wrap:wrap"><a href="#" data-quen style="color:#93c5fd">Quên mã PIN?</a>${toi() && toi().role === 'admin' ? '<details style="color:#9ca3af"><summary style="cursor:pointer">Dùng mã khôi phục (Admin)</summary><input name="kp" placeholder="64 ký tự" style="width:100%;margin-top:6px;padding:6px;background:#0b1220;border:1px solid #4b5563;border-radius:6px;color:#fff;font-family:monospace"></details>' : ''}</div>
              ${nutDuoi('Mở khóa')}`);
            const f = d.querySelector('form'), loi = d.querySelector('[data-loi]');
            let sai = 0;
            d.querySelector('[data-ra]').onclick = () => { d.remove(); res(null); };
            d.querySelector('[data-quen]').onclick = ev => { ev.preventDefault(); d.remove(); res('datlai'); };
            f.onsubmit = async e => {
                e.preventDefault(); loi.textContent = 'Đang kiểm tra...';
                let K = null;
                const kp = f.querySelector('[name=kp]');
                try {
                    if (kp && kp.value.trim()) { K = unhex(kp.value); if (!K || await vanTay(K) !== ch.vanTay) K = null; }
                    else { const bi = await moKhoaBiMat(hs, f.querySelector('[name=pin]').value); K = await moCap(hs.cap, bi); if (await vanTay(K) !== ch.vanTay) K = null; }
                } catch (x) { K = null; }
                if (!K) { sai++; loi.textContent = 'Sai mã PIN.' + (sai >= 3 ? ' Nếu quên, bấm “Quên mã PIN?” để đặt lại và nhờ Admin cấp lại khóa.' : ''); return; }
                const nho = f.querySelector('[name=nho]');
                if (nho && nho.checked) { try { await nhoTrenMay(em, K, ch.vanTay); } catch (x) { } }
                d.remove(); res(K);
            };
            setTimeout(() => f.querySelector('[name=pin]').focus(), 30);
        });
    }
    // Chờ Admin cấp khóa (lắng nghe hồ sơ khóa của chính mình). Trả K | null
    function hopChoCap(em, bi, ch) {
        return new Promise(res => {
            const d = hop(`<div style="font-size:16px;font-weight:700;margin-bottom:6px">⏳ Chờ Admin cấp khóa dữ liệu</div>
              <div style="color:#9ca3af">Tài khoản <b style="color:#e5e7eb">${E(em)}</b> đã đặt mã PIN. Báo Admin vào <b>🔐 Mã Hóa Dữ Liệu</b> bấm <b>“Cấp khóa”</b> cho tài khoản này.</div>
              <div data-tt style="margin-top:10px;color:#fbbf24">Đang chờ... (màn hình tự mở khi Admin cấp xong)</div>
              <div style="margin-top:8px"><a href="#" data-dl style="color:#93c5fd">Đặt lại mã PIN</a></div>
              <div data-loi style="color:#f87171;min-height:18px;margin:8px 0"></div><div style="display:flex;justify-content:flex-start"><button type="button" data-ra style="padding:7px 12px;border-radius:6px;background:#374151">Đăng xuất</button></div>`);
            let huy = null;
            const xong = v => { try { huy && huy(); } catch (e) { } d.remove(); res(v); };
            d.querySelector('[data-ra]').onclick = () => xong(null);
            d.querySelector('[data-dl]').onclick = ev => { ev.preventDefault(); xong('datlai'); };
            huy = DOC_NGUOI(em).onSnapshot(async s => {
                const hs = s.exists ? s.data() : null;
                if (!hs || !hs.cap) return;
                try {
                    if (!bi) { xong({ canPin: true }); return; }   // không còn khóa bí mật trong bộ nhớ → hỏi PIN
                    const K = await moCap(hs.cap, bi);
                    if (await vanTay(K) !== ch.vanTay) throw new Error('vân tay');
                    if (rieng()) { try { await nhoTrenMay(em, K, ch.vanTay); } catch (e) { } }
                    xong(K);
                } catch (e) { d.querySelector('[data-loi]').textContent = 'Khóa được cấp không mở được. Báo Admin cấp lại.'; }
            }, () => { });
        });
    }

    // ---------- bảo đảm đã mở khóa (nếu đã bật mã hóa). Trả false nếu người dùng chọn đăng xuất ----------
    MH.baoDamMoKhoa = async function () {
        if (!coMay()) return true;
        const ch = await taiCauHinh();
        if (!ch.bat) return true;
        if (MH.khoa) return true;
        const em = emailToi();
        let K = await layTuMay(em, ch.vanTay);
        let bi = null;
        for (let vong = 0; !K && vong < 6; vong++) {
            let hs = await layHoSoKhoa(em);
            if (hs && hs.loiQuyen) { alert('Máy chủ chưa mở quyền đọc hồ sơ khóa (cần Rules v2.7). Báo Admin.'); return false; }
            if (!hs || !hs.pub) { const r = await hopDatPin(em, false); if (!r) return false; bi = r.bi; hs = await layHoSoKhoa(em); }
            if (hs && hs.cap) {
                const r = await hopNhapPin(em, hs, ch);
                if (r === null) return false;
                if (r === 'datlai') { const x = await hopDatPin(em, true); if (!x) return false; bi = x.bi; continue; }
                K = r; break;
            }
            const r = await hopChoCap(em, bi, ch);
            if (r === null) return false;
            if (r === 'datlai') { const x = await hopDatPin(em, true); if (!x) return false; bi = x.bi; continue; }
            if (r && r.canPin) { bi = null; continue; }
            K = r;
        }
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
    window.addEventListener('pagehide', () => { MH.khoa = null; });

    // ---------- 🔑 Mã PIN dữ liệu (mọi tài khoản): đặt trước / đổi PIN ----------
    window.mhMaPin = async function () {
        if (!coMay() || !toi()) return alert('Cần đăng nhập.');
        const em = emailToi(), hs = await layHoSoKhoa(em), ch = await taiCauHinh();
        if (hs && hs.loiQuyen) return alert('Máy chủ chưa có Rules v2.7 — báo Admin.');
        if (!hs || !hs.pub) { const r = await hopDatPin(em, false); if (r) alert('✅ Đã lưu mã PIN. ' + (hs && hs.cap ? '' : 'Báo Admin bấm “Cấp khóa” cho tài khoản ' + em + '.')); return; }
        // đổi PIN: giữ nguyên cặp khóa và khóa đã cấp, chỉ bọc lại khóa bí mật bằng PIN mới
        const d = hop(`<div style="font-size:16px;font-weight:700;margin-bottom:6px">🔑 Đổi mã PIN dữ liệu</div>
          <div style="color:#9ca3af">Tài khoản <b style="color:#e5e7eb">${E(em)}</b> · ${hs.cap ? '<span style="color:#34d399">đã được cấp khóa</span>' : '<span style="color:#fbbf24">chờ Admin cấp khóa</span>'}</div>
          ${oNhap('cu', 'Mã PIN hiện tại')}${oNhap('a', 'Mã PIN mới')}${oNhap('b', 'Nhập lại mã PIN mới')}${nutDuoi('Đổi mã PIN', 'Đóng')}`);
        const f = d.querySelector('form'), loi = d.querySelector('[data-loi]');
        d.querySelector('[data-ra]').onclick = () => d.remove();
        f.onsubmit = async e => {
            e.preventDefault();
            const a = f.querySelector('[name=a]').value, l = kiemTraPin(a, f.querySelector('[name=b]').value);
            if (l) { loi.textContent = l; return; }
            loi.textContent = 'Đang đổi...';
            let pk8;
            try {
                const k = await kekPin(f.querySelector('[name=cu]').value, MH.unb64(hs.salt), hs.vong || VONG);
                pk8 = new Uint8Array(await S.decrypt({ name: 'AES-GCM', iv: MH.unb64(hs.iv) }, k, MH.unb64(hs.privBoc)));
            } catch (x) { loi.textContent = 'Mã PIN hiện tại không đúng.'; return; }
            const salt = MH.ngauNhien(16), iv = MH.ngauNhien(12), k2 = await kekPin(a, salt, VONG);
            const boc = new Uint8Array(await S.encrypt({ name: 'AES-GCM', iv }, k2, pk8)); pk8.fill(0);
            try {
                await DOC_NGUOI(em).set({ privBoc: MH.b64(boc), salt: MH.b64(salt), iv: MH.b64(iv), vong: VONG, doiPinLuc: new Date().toISOString() }, { merge: true });
                try { ghiNhatKy('Đổi mã PIN dữ liệu', em); } catch (x) { }
                d.remove(); alert('✅ Đã đổi mã PIN.');
            } catch (x) { loi.textContent = 'Không lưu được: ' + x.message; }
        };
    };

    // ======================================================================================
    //  BẢNG ĐIỀU KHIỂN MÃ HÓA (Admin)
    // ======================================================================================
    async function dsTaiKhoan() {
        let ds = [];
        try { ds = (danhSachPhanQuyen || []).filter(r => r && r.email).map(r => ({ email: String(r.email).toLowerCase(), hoTen: r.hoTen || '', vaiTro: r.vaiTro || r.role || '', khoaKhanCap: !!r.khoaKhanCap })); } catch (e) { }
        const em = emailToi(); if (em && !ds.some(x => x.email === em)) ds.unshift({ email: em, hoTen: (toi() && toi().name) || '', vaiTro: 'admin' });
        const snap = await dbFirestore.collection('khoa_nguoi').get();
        const hs = {}; snap.forEach(d => hs[d.id] = d.data());
        Object.keys(hs).forEach(k => { if (!ds.some(x => x.email === k)) ds.push({ email: k, hoTen: '', vaiTro: '(không còn trong phân quyền)' }); });
        return ds.map(x => Object.assign(x, { hs: hs[x.email] || null }));
    }
    window.mhMoBang = async function () {
        if (!coMay() || !toi() || toi().role !== 'admin') return alert('Chỉ Admin quản lý khóa dữ liệu.');
        const ch = await taiCauHinh();
        const d = document.createElement('div');
        d.style.cssText = 'position:fixed;inset:0;z-index:99990;background:rgba(0,0,0,.65);display:flex;align-items:center;justify-content:center';
        d.innerHTML = `<div style="background:#111827;color:#e5e7eb;border:1px solid #374151;border-radius:10px;width:min(900px,96vw);max-height:92vh;overflow:auto;padding:16px;font-size:13px">
          <div style="display:flex;justify-content:space-between"><b style="font-size:15px">🔐 Mã hóa dữ liệu công dân — mỗi tài khoản một mã PIN</b><button data-dong style="padding:4px 10px;background:#374151;border-radius:6px">Đóng</button></div>
          <div data-nd style="margin-top:8px">Đang tải...</div></div>`;
        document.body.appendChild(d);
        d.querySelector('[data-dong]').onclick = () => d.remove();
        const nd = d.querySelector('[data-nd]');
        const ve = async () => {
            const ch2 = await taiCauHinh();
            if (ch2.chuaCoRules) { nd.innerHTML = '<b style="color:#fbbf24">Máy chủ chưa có Rules v2.7.</b> Đăng Rules rồi mở lại.'; return; }
            let ds = [];
            try { ds = await dsTaiKhoan(); } catch (e) { nd.innerHTML = '<span style="color:#f87171">Không đọc được danh sách khóa: ' + E(e.message) + ' (cần Rules v2.7)</span>'; return; }
            const tt = x => !x.hs || !x.hs.pub ? '<span style="color:#9ca3af">Chưa đặt PIN</span>' : (x.hs.cap ? (ch2.vanTay && x.hs.cap.vanTay !== ch2.vanTay ? '<span style="color:#f87171">Khóa cũ — cấp lại</span>' : '<span style="color:#34d399">Đã cấp khóa</span>') : '<b style="color:#fbbf24">Chờ cấp khóa</b>');
            const cho = ds.filter(x => x.hs && x.hs.pub && (!x.hs.cap || (ch2.vanTay && x.hs.cap.vanTay !== ch2.vanTay)) && !x.khoaKhanCap);
            nd.innerHTML = `
              <div style="margin-bottom:8px">${ch2.bat ? `<b style="color:#34d399">ĐANG BẬT</b> · vân tay khóa <code>${E(ch2.vanTay)}</code> · tạo ${E(ch2.taoLuc || '')}${MH.khoa ? ' · máy này đã mở khóa' : ' · <b style="color:#f87171">máy này CHƯA mở khóa — không cấp được</b>'}` : '<b style="color:#9ca3af">CHƯA BẬT</b> — cán bộ có thể đặt trước mã PIN (menu 🔑 Mã PIN Dữ Liệu) để khi bật chỉ cần bấm “Cấp cho tất cả”.'}</div>
              ${!ch2.bat ? `<div style="border:1px solid #374151;border-radius:8px;padding:10px;margin-bottom:10px"><b>Bật mã hóa</b>
                 <ol style="margin:6px 0 6px 18px;color:#d1d5db"><li>Mọi cán bộ đã dùng bản ${typeof PHIEN_BAN_APP !== 'undefined' ? PHIEN_BAN_APP : 'mới'} (Ctrl+F5).</li><li>Tài khoản Admin này đặt mã PIN riêng (bước tiếp theo sẽ hỏi).</li><li>Phần mềm in <b>tờ mã khôi phục</b> — niêm phong, cất két. Mất mã khôi phục và mọi Admin đều quên PIN = mất dữ liệu.</li></ol>
                 <button data-tao style="padding:6px 12px;background:#2563eb;border-radius:6px;color:#fff;font-weight:600">Tạo khóa dữ liệu và BẬT mã hóa</button></div>` : ''}
              <div style="border:1px solid #374151;border-radius:8px;padding:10px;margin-bottom:10px">
                <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px"><b>Tài khoản và khóa</b>${ch2.bat && MH.khoa && cho.length ? `<button data-capall style="padding:5px 10px;background:#065f46;border-radius:6px;color:#fff;font-weight:600">Cấp cho tất cả đang chờ (${cho.length})</button>` : ''}</div>
                <div style="color:#9ca3af;margin-bottom:6px">Chỉ cấp khóa cho tài khoản đúng là cán bộ Công an phường (đối chiếu họ tên, email). Tài khoản đang khóa khẩn cấp không được cấp.</div>
                <table style="width:100%;border-collapse:collapse"><thead><tr style="background:#1f2937">${['Tài khoản', 'Họ tên', 'Vai trò', 'Trạng thái', ''].map(h => `<th style="text-align:left;padding:4px">${h}</th>`).join('')}</tr></thead><tbody>
                ${ds.map((x, i) => `<tr style="border-bottom:1px solid #1f2937"><td style="padding:4px">${E(x.email)}</td><td>${E(x.hoTen)}</td><td>${E(x.vaiTro)}${x.khoaKhanCap ? ' <span style="color:#f87171">🔒</span>' : ''}</td><td>${tt(x)}</td>
                  <td style="text-align:right">${ch2.bat && MH.khoa && x.hs && x.hs.pub && !x.khoaKhanCap ? `<button data-cap="${i}" style="padding:3px 8px;background:#065f46;border-radius:5px;color:#fff">${x.hs.cap ? 'Cấp lại' : 'Cấp khóa'}</button>` : ''}
                  ${x.hs && x.hs.cap ? ` <button data-thu="${i}" style="padding:3px 8px;background:#7f1d1d;border-radius:5px;color:#fff">Thu hồi</button>` : ''}</td></tr>`).join('')}
                </tbody></table></div>
              ${ch2.bat ? `<div style="border:1px solid #374151;border-radius:8px;padding:10px;margin-bottom:10px"><b>Mã hóa dữ liệu đã có</b>
                 <div style="color:#9ca3af;margin:4px 0">1 lượt đọc + 1 lượt ghi mỗi tài liệu (gói miễn phí 20.000 ghi/ngày); hết hạn mức tự dừng, sau 15:00 bấm lại để làm tiếp.</div>
                 <button data-chuyen style="padding:6px 12px;background:#065f46;border-radius:6px;color:#fff;font-weight:600">Kiểm tra và mã hóa dữ liệu đã có</button> <span data-kq></span></div>
               <div style="border:1px solid #374151;border-radius:8px;padding:10px;margin-bottom:10px"><button data-in style="padding:6px 12px;background:#374151;border-radius:6px">In lại mã khôi phục</button> <button data-quen style="padding:6px 12px;background:#374151;border-radius:6px">Quên khóa đã nhớ của tài khoản này trên máy này</button></div>
               <div style="border:1px solid #7f1d1d;border-radius:8px;padding:10px"><b>Tắt mã hóa</b> <span style="color:#9ca3af">— giải mã toàn bộ về dạng đọc được rồi tắt. Chỉ dùng khi lãnh đạo yêu cầu.</span><br><button data-tat style="margin-top:6px;padding:6px 12px;background:#7f1d1d;border-radius:6px">Giải mã toàn bộ và tắt</button> <span data-kq2></span></div>` : ''}`;
            const $ = s => nd.querySelector(s), nut = (s, fn) => { const b = $(s); if (b) b.onclick = fn; };
            const capMot = async x => {
                const cap = await bocChoNguoi(MH.khoa, x.hs.pub);
                await DOC_NGUOI(x.email).set({ cap: Object.assign(cap, { capLuc: new Date().toISOString(), capBoi: emailToi() }) }, { merge: true });
                ghiNhatKy('Cấp khóa dữ liệu', x.email);
            };
            nd.querySelectorAll('[data-cap]').forEach(b => b.onclick = async () => {
                const x = ds[+b.dataset.cap];
                if (!confirm('Cấp khóa dữ liệu cho ' + x.email + (x.hoTen ? ' (' + x.hoTen + ')' : '') + '?\nNgười này sẽ đọc được dữ liệu đã mã hóa trong phạm vi được phân quyền.')) return;
                try { await capMot(x); ve(); } catch (e) { alert('Không cấp được: ' + e.message); }
            });
            nd.querySelectorAll('[data-thu]').forEach(b => b.onclick = async () => {
                const x = ds[+b.dataset.thu];
                if (!confirm('Thu hồi khóa dữ liệu của ' + x.email + '?\nLần đăng nhập sau người này không mở được dữ liệu. (Máy riêng đã ghi nhớ khóa: gỡ quyền hoặc khóa khẩn cấp tài khoản để chặn hẳn.)')) return;
                try { await DOC_NGUOI(x.email).set({ cap: null, thuHoiLuc: new Date().toISOString(), thuHoiBoi: emailToi() }, { merge: true }); ghiNhatKy('Thu hồi khóa dữ liệu', x.email); ve(); } catch (e) { alert('Không thu hồi được: ' + e.message); }
            });
            nut('[data-capall]', async () => {
                if (!confirm('Cấp khóa cho ' + cho.length + ' tài khoản:\n' + cho.map(x => '• ' + x.email + (x.hoTen ? ' — ' + x.hoTen : '')).join('\n') + '\n\nĐã kiểm tra đúng là cán bộ Công an phường?')) return;
                let n = 0; for (const x of cho) { try { await capMot(x); n++; } catch (e) { console.warn(x.email, e.message); } }
                alert('Đã cấp ' + n + '/' + cho.length + ' tài khoản.'); ve();
            });
            nut('[data-tao]', async () => {
                if (!confirm('BẬT MÃ HÓA toàn hệ thống?\n\nTừ lúc này mỗi cán bộ phải có mã PIN riêng và được Admin cấp khóa mới mở được dữ liệu.')) return;
                const em = emailToi();
                let hs = await layHoSoKhoa(em), bi = null;
                if (!hs || !hs.pub) { alert('Trước tiên đặt mã PIN cho tài khoản Admin ' + em + '.'); const r = await hopDatPin(em, false); if (!r) return; bi = r.bi; hs = await layHoSoKhoa(em); }
                else {
                    const pin = await (window.bmHoiMatKhau ? window.bmHoiMatKhau('mo', 'Mã PIN dữ liệu của ' + em, 'Nhập mã PIN đã đặt cho tài khoản Admin này.') : Promise.resolve(prompt('Mã PIN')));
                    if (!pin) return;
                    try { bi = await moKhoaBiMat(hs, pin); } catch (e) { return alert('Sai mã PIN.'); }
                }
                const K = MH.ngauNhien(32), vt = await vanTay(K);
                inMaKhoiPhuc(K, vt);
                if (!confirm('Đã in / lưu được TỜ MÃ KHÔI PHỤC chưa?\n\nBấm OK để bật mã hóa. Bấm Hủy để dừng (chưa bật gì).')) return;
                try {
                    const cap = await bocChoNguoi(K, hs.pub);
                    await DOC_NGUOI(em).set({ cap: Object.assign(cap, { capLuc: new Date().toISOString(), capBoi: em }) }, { merge: true });
                    const thu = await moCap(cap, bi); if (await vanTay(thu) !== vt) throw new Error('tự kiểm tra khóa không khớp');
                    await DOC().set({ bat: true, phienBan: 2, vanTay: vt, taoLuc: new Date().toISOString(), taoBoi: em });
                    MH.khoa = K; MH.bat = true;
                    if (rieng()) { try { await nhoTrenMay(em, K, vt); } catch (e) { } }
                    ghiNhatKy('BẬT mã hóa dữ liệu', 'Vân tay khóa ' + vt);
                    alert('✅ Đã bật mã hóa. Tiếp theo:\n1) Cấp khóa cho các cán bộ đã đặt PIN.\n2) "Kiểm tra và mã hóa dữ liệu đã có".');
                    ve();
                } catch (e) { alert('Không bật được: ' + e.message + (e.code === 'permission-denied' ? '\n→ Máy chủ chưa có Rules v2.7.' : '')); }
            });
            nut('[data-chuyen]', () => chuyenDoi('ma', $('[data-kq]')));
            nut('[data-tat]', async () => {
                if (!confirm('Giải mã TOÀN BỘ dữ liệu về dạng đọc được và TẮT mã hóa?')) return;
                const ok = await chuyenDoi('giai', $('[data-kq2]'));
                if (ok) { await DOC().set({ bat: false, tatLuc: new Date().toISOString(), tatBoi: emailToi() }); MH.bat = false; ghiNhatKy('TẮT mã hóa dữ liệu', ''); alert('Đã tắt mã hóa.'); ve(); }
            });
            nut('[data-in]', async () => { if (!MH.khoa) return alert('Máy này chưa mở khóa.'); inMaKhoiPhuc(MH.khoa, await vanTay(MH.khoa)); });
            nut('[data-quen]', async () => { await MH.quenTrenMay(); alert('Đã xóa khóa nhớ của tài khoản này trên máy này.'); });
        };
        ve();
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
    setInterval(() => { const b = document.getElementById('btnMaHoaDL'); if (b) b.classList.toggle('hidden', !(toi() && toi().role === 'admin')); const p = document.getElementById('btnMaPinDL'); if (p) p.classList.toggle('hidden', !toi()); }, 3000);
})();
