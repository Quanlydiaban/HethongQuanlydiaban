
// ===== Tiết kiệm lượt đọc máy chủ (v2026.12.29) =====
// Gói miễn phí Firebase chỉ cho 50.000 lượt đọc/ngày; mỗi lần mở cả phường hoặc quét toàn thành phố đọc lại toàn bộ hộ.
// 1) "Máy riêng của tôi" (chọn ở màn hình đăng nhập): khi đăng xuất KHÔNG xóa bộ nhớ đệm → lần sau mở chỉ tải phần thay đổi.
//    Máy dùng chung: KHÔNG chọn (đăng xuất sẽ xóa sạch dữ liệu trên máy như trước).
// 2) Quét toàn thành phố, Sao lưu toàn bộ: hỏi xác nhận (báo đọc nhiều), và quét toàn TP dùng lại kết quả trong 15 phút.
(function () {
    const K = 'mayRiengCSKV_v1';
    window.laMayRieng = () => { try { return localStorage.getItem(K) === '1'; } catch (e) { return false; } };
    function ganOChon() {
        const mk = document.getElementById('lgTb'); if (!mk || document.getElementById('chkMayRieng')) return;
        const lb = document.createElement('label'); lb.className = 'lg-ghi'; lb.style.cssText = 'display:flex;gap:6px;align-items:flex-start;cursor:pointer;margin:2px 0';
        lb.innerHTML = '<input type="checkbox" id="chkMayRieng" style="margin-top:2px"><span>Máy riêng của tôi — giữ bộ nhớ đệm để lần sau mở nhanh, tiết kiệm lượt đọc. <b>Không chọn</b> nếu là máy dùng chung.</span>';
        mk.parentNode.insertBefore(lb, mk);
        const c = lb.querySelector('input'); c.checked = window.laMayRieng();
        c.addEventListener('change', () => { try { if (c.checked) localStorage.setItem(K, '1'); else localStorage.removeItem(K); } catch (e) { } });
    }
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', ganOChon); else ganOChon();
    const boc = (ten, hoi, giu) => {
        const goc = window[ten]; if (typeof goc !== 'function') return;
        let luc = 0;
        window[ten] = async function () {
            if (giu && Date.now() - luc < giu) return goc.apply(this, arguments);
            if (!confirm(hoi)) return;
            luc = Date.now(); return goc.apply(this, arguments);
        };
    };
    function bocTatCa() {
        boc('moTimKiemToanThanhPho', 'Quét toàn thành phố sẽ đọc TOÀN BỘ hộ của mọi phường trên máy chủ (rất nhiều lượt đọc, có thể vượt hạn mức miễn phí trong ngày).\n\nNếu chỉ cần tìm trong phường mình, hãy dùng ô tìm kiếm thường.\n\nVẫn quét toàn thành phố?', 0);
        boc('xemTongToanThanhPho', 'Xem số liệu toàn thành phố sẽ đọc toàn bộ hộ của mọi phường (nhiều lượt đọc). Tiếp tục?', 15 * 60 * 1000);
        boc('xuatSaoLuuJSON', 'Sao lưu sẽ đọc toàn bộ dữ liệu trên máy chủ (nhiều lượt đọc). Nên sao lưu 1 lần/tuần. Tiếp tục sao lưu?', 0);
        boc('anNapToanTP', 'Tải dữ liệu toàn thành phố để phân tích sẽ đọc toàn bộ hộ của mọi phường (nhiều lượt đọc). Kết quả được giữ 15 phút. Tiếp tục?', 0);
    }
    // 3) (v2026.12.40) Ghi/xóa hàng loạt (nhập Excel, xóa dữ liệu, hoàn tác, khôi phục): tạm ngắt kênh đồng bộ hộ trong lúc ghi,
    //    ghi xong nối lại 1 lần (chỉ tải phần thay đổi). Tránh việc mỗi lô 400 bản ghi làm kênh đồng bộ đọc lại toàn bộ phường
    //    — nguyên nhân làm vượt hạn mức đọc trong ngày khi nhập/xóa dữ liệu lớn.
    function ngatKhiGhi(ten) {
        const goc = window[ten]; if (typeof goc !== 'function' || goc.__ngat) return;
        const moi = async function () {
            let daNgat = false;
            try { if (typeof huyLangNgheHoGiaDinh === 'function' && huyLangNgheHoGiaDinh) { huyLangNgheHoGiaDinh(); huyLangNgheHoGiaDinh = null; daNgat = true; } } catch (e) { }
            try { return await goc.apply(this, arguments); }
            finally { if (daNgat) { try { dangKyLangNgheHoGiaDinh(); } catch (e) { } } }
        };
        moi.__ngat = true; window[ten] = moi;
    }
    function bocGhi() { ['luuDanhSachMoiLenFirestore', 'xoaDuLieuPhuongTrenFirestore'].forEach(ngatKhiGhi); }
    if (document.readyState === 'complete') { bocTatCa(); bocGhi(); } else window.addEventListener('load', () => { bocTatCa(); bocGhi(); });
})();

// ===== (v2026.12.46) Đọc "toàn thành phố" tiết kiệm: phường đang mở đã có sẵn trong bộ nhớ (bộ lắng nghe) → chỉ đọc các phường KHÁC =====
// Trước đây mỗi lần bấm Tổng toàn TP / Tìm toàn TP / Phân tích toàn TP / Sao lưu tất cả đọc lại TOÀN BỘ hộ (hàng nghìn lượt đọc).
// Nay chỉ tốn lượt đọc cho hộ của phường khác (hiện hầu như = 0 vì chỉ Công an phường Tân An dùng phần mềm).
window.layHoToanTPSnap = async function () {
    const coMem = typeof currentUser !== 'undefined' && currentUser && ['admin', 'chi_huy_tp', 'can_bo_du_lieu_tp'].includes(currentUser.role)
        && typeof danhSachHoGiaDinh !== 'undefined' && Array.isArray(danhSachHoGiaDinh) && danhSachHoGiaDinh.length > 0 && typeof khuVucHienTai === 'string';
    if (!coMem) return dbFirestore.collection('households').get();
    const khac = await dbFirestore.collection('households').where('phuong', '!=', khuVucHienTai).get();
    const docs = danhSachHoGiaDinh.filter(h => h && h.id && h.phuong === khuVucHienTai).map(h => { const o = Object.assign({}, h); delete o.id; return { id: h.id, data: () => Object.assign({}, o) }; }).concat(khac.docs);
    return { docs, size: docs.length, empty: !docs.length, forEach: f => docs.forEach(f), tuBoNho: docs.length - khac.size };
};

// ===== (v2026.12.46) Đo lượt đọc máy chủ của phiên này (ước tính: mỗi tài liệu máy chủ gửi về = 1 lượt đọc) =====
// Mỗi 5.000 lượt ghi 1 dòng "Lượt đọc máy chủ" vào nhật ký → bảng Giám sát bảo mật thấy tài khoản/máy nào tốn hạn mức.
(function () {
    if (!window.firebase || !firebase.firestore || !firebase.firestore.Query || firebase.firestore.Query.prototype.__demDoc) return;
    const P = firebase.firestore.Query.prototype, R = firebase.firestore.DocumentReference.prototype;
    window.LUOT_DOC = { phien: 0, moc: 5000 };
    const cong = n => {
        if (!n) return; const L = window.LUOT_DOC; L.phien += n;
        try { const k = 'luotDoc_' + new Date().toISOString().slice(0, 10); localStorage.setItem(k, String(+(localStorage.getItem(k) || 0) + n)); } catch (e) { }
        if (L.phien >= L.moc) { L.moc += 5000; try { if (typeof ghiNhatKy === 'function') ghiNhatKy('Lượt đọc máy chủ', 'Phiên này đã đọc khoảng ' + L.phien + ' tài liệu'); } catch (e) { } }
    };
    const demSnap = s => { try { if (!s || !s.metadata || s.metadata.fromCache) return; if (typeof s.docChanges === 'function') cong(s.docChanges().length); else cong(1); } catch (e) { } };
    const bocNghe = goc => function (...a) {
        for (let i = 0; i < a.length; i++) {
            if (typeof a[i] === 'function') { const f = a[i]; a[i] = function (s) { demSnap(s); return f.apply(this, arguments); }; break; }
            if (a[i] && typeof a[i].next === 'function') { const o = a[i], n = o.next; a[i] = Object.assign({}, o, { next: s => { demSnap(s); return n.call(o, s); } }); break; }
        }
        return goc.apply(this, a);
    };
    P.onSnapshot = bocNghe(P.onSnapshot); R.onSnapshot = bocNghe(R.onSnapshot);
    const gQ = P.get, gR = R.get;
    P.get = function (o) { return gQ.call(this, o).then(s => { try { if (!s.metadata.fromCache) cong(Math.max(1, s.size)); } catch (e) { } return s; }); };
    R.get = function (o) { return gR.call(this, o).then(s => { try { if (!s.metadata.fromCache) cong(1); } catch (e) { } return s; }); };
    P.__demDoc = true;
})();
