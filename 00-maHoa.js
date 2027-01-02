// ===== MÃ HÓA DỮ LIỆU NGAY TRÊN TRÌNH DUYỆT (v2026.12.46) =====
// Mục tiêu: dữ liệu công dân lưu trên máy chủ Google chỉ là chuỗi mã; KHÓA GIẢI MÃ do đơn vị giữ (Luật An ninh dữ liệu 39/2026/QH16, Điều 19 khoản 3).
//
// Cách làm — lớp TRONG SUỐT, phần còn lại của phần mềm không phải sửa:
//  • Mọi lệnh ghi Firestore (set/update/add, batch, transaction) vào các collection chứa dữ liệu công dân được MÃ HÓA TỪNG GIÁ TRỊ
//    (chuỗi, số, mảng → "__e1__:<iv+mã base64>", AES-256-GCM) trước khi gửi đi. Bản đồ (map) giữ cấu trúc, mã hóa từng giá trị bên trong
//    → lệnh gộp (merge) và cập nhật theo đường dẫn ("xuLy.k") vẫn đúng.
//  • Mọi lệnh đọc (snapshot.data(), snapshot.get()) tự GIẢI MÃ. Dữ liệu cũ chưa mã hóa vẫn đọc bình thường (đọc lẫn được).
//  • Các trường máy chủ cần để PHÂN QUYỀN và TRUY VẤN giữ nguyên chữ thường: phường, khu vực, Ô, hoId, người tạo/cập nhật, thời gian, trạng thái...
//  • Khóa dữ liệu K (32 byte ngẫu nhiên) được bọc bằng MẬT KHẨU KHÓA của đơn vị (PBKDF2-SHA256 600.000 vòng) rồi mới lưu ở cau_hinh_ma_hoa/chung.
//    Google chỉ giữ bản đã bọc; không có mật khẩu khóa thì không mở được. Admin in "mã khôi phục" (chính K) cất két.
//  • Đã bật mã hóa mà máy chưa mở khóa → KHÔNG cho ghi (tránh ghi chữ thường lẫn vào), không mở giao diện dữ liệu.
(function () {
    'use strict';
    const TIEN_TO = '__e1__:';
    // collection có dữ liệu công dân → mã hóa
    const COL_MA = new Set(['households', 'doi_tuong_quan_ly', 'khai_bao_tam_vang', 'ho_so_xoa_dktt', 'so_giao_nhan_ho_so', 'thu_tuc_cu_tru',
        'backup_truoc_xoa', 'nhat_ky_dia_ban', 'co_so_dia_ban', 'activity_log']);
    // trường để nguyên (Rules phân quyền, truy vấn where/orderBy, giá trị liệt kê Rules kiểm tra)
    const GIU_NGUYEN = new Set(['phuong', 'khuVuc', 'o', 'hoId', 'nguoiTao', 'ngayTao', 'capNhatBoi', 'capNhatLuc', 'nguoiXoa', 'thoiGianXoa',
        'trangThai', 'thoiGian', 'ngayGhi', 'loai', 'email', 'hanhDong', 'daXuat', 'updatedAt', 'createdAt', 'loaiThaoTac']);

    const MH = window.MH = { bat: false, khoa: null, cauHinh: null, loiGiai: 0, daTai: false, TIEN_TO, COL_MA, GIU_NGUYEN };
    const gcm = () => window.nobleGCM && window.nobleGCM.gcm;
    const te = new TextEncoder(), td = new TextDecoder();
    const b64 = u => { let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
    const unb64 = s => { const b = atob(s), u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; };
    const ngauNhien = n => crypto.getRandomValues(new Uint8Array(n));
    MH.b64 = b64; MH.unb64 = unb64; MH.ngauNhien = ngauNhien;

    let FS = null;   // firebase.firestore (namespace) — gán khi thư viện đã nạp
    const laSentinel = v => FS && v instanceof FS.FieldValue;
    const laTS = v => FS && v instanceof FS.Timestamp;
    const laGeo = v => FS && v instanceof FS.GeoPoint;
    const laRef = v => FS && v instanceof FS.DocumentReference;
    const laMap = v => v && typeof v === 'object' && !Array.isArray(v) && !(v instanceof Date) && !laSentinel(v) && !laTS(v) && !laGeo(v) && !laRef(v)
        && !(FS && FS.Blob && v instanceof FS.Blob) && laDoiTuongThuong(v);
    function laDoiTuongThuong(v) { const p = Object.getPrototypeOf(v); return p === null || p === Object.prototype || (p && Object.getPrototypeOf(p) === null && p.constructor && p.constructor.name === 'Object'); }

    // ---- tuần tự hóa giữ kiểu Timestamp/Date/GeoPoint bên trong mảng ----
    const thay = function (k, v) {
        const goc = this[k];
        if (goc instanceof Date) return { '\u0000ts': [Math.floor(goc.getTime() / 1000), (goc.getTime() % 1000) * 1e6] };
        if (laTS(goc)) return { '\u0000ts': [goc.seconds, goc.nanoseconds] };
        if (laGeo(goc)) return { '\u0000gp': [goc.latitude, goc.longitude] };
        if (laRef(goc)) return { '\u0000ref': goc.path };
        return v;
    };
    const hoiSinh = (k, v) => {
        if (v && typeof v === 'object' && !Array.isArray(v)) {
            if (v['\u0000ts'] && FS) return new FS.Timestamp(v['\u0000ts'][0], v['\u0000ts'][1]);
            if (v['\u0000gp'] && FS) return new FS.GeoPoint(v['\u0000gp'][0], v['\u0000gp'][1]);
            if (v['\u0000ref'] && FS) { try { return firebase.firestore().doc(v['\u0000ref']); } catch (e) { return v['\u0000ref']; } }
        }
        return v;
    };

    function maHoaGiaTri(v) {
        const iv = ngauNhien(12);
        const c = gcm()(MH.khoa, iv).encrypt(te.encode(JSON.stringify({ v }, thay)));
        const u = new Uint8Array(12 + c.length); u.set(iv); u.set(c, 12);
        return TIEN_TO + b64(u);
    }
    function giaiMaGiaTri(s) {
        if (!MH.khoa) return s;
        try {
            const u = unb64(s.slice(TIEN_TO.length));
            const p = gcm()(MH.khoa, u.subarray(0, 12)).decrypt(u.subarray(12));
            return JSON.parse(td.decode(p), hoiSinh).v;
        } catch (e) { MH.loiGiai++; if (MH.loiGiai < 5) console.warn('Không giải mã được 1 giá trị (sai khóa hoặc dữ liệu hỏng)'); return s; }
    }
    MH.maHoaGiaTri = v => maHoaGiaTri(v); MH.giaiMaGiaTri = s => giaiMaGiaTri(s);
    const laMa = v => typeof v === 'string' && v.startsWith(TIEN_TO);
    MH.laMa = laMa;

    // mã hóa 1 giá trị (đệ quy vào map)
    function maLa(v) {
        if (v === null || v === undefined || typeof v === 'boolean' || v === '') return v;
        if (laSentinel(v) || laTS(v) || laGeo(v) || laRef(v) || v instanceof Date) return v;
        if (laMa(v)) return v;                           // đã là mã → giữ nguyên, không mã hóa 2 lần
        if (laMap(v)) { const o = {}; for (const k of Object.keys(v)) o[k] = maLa(v[k]); return o; }
        if (typeof v === 'string' || typeof v === 'number' || Array.isArray(v)) return maHoaGiaTri(v);
        return v;
    }
    function giaiLa(v) {
        if (laMa(v)) return giaiMaGiaTri(v);
        if (laMap(v)) { let doi = false; const o = {}; for (const k of Object.keys(v)) { o[k] = giaiLa(v[k]); if (o[k] !== v[k]) doi = true; } return doi ? o : v; }
        return v;
    }
    MH.maLa = maLa; MH.giaiLa = giaiLa;

    const tenCol = ref => { try { return String(ref.path).split('/')[0]; } catch (e) { return ''; } };
    const canMa = ref => COL_MA.has(tenCol(ref));
    function kiemTraGhi(col) {
        if (MH.bat && !MH.khoa) {
            if (col === 'activity_log') return 'bo';     // nhật ký: bỏ phần chi tiết, không chặn thao tác
            const e = new Error('Dữ liệu đang được MÃ HÓA nhưng máy này chưa mở khóa — chưa ghi được. Đăng xuất, đăng nhập lại và nhập mật khẩu khóa dữ liệu.');
            e.code = 'ma-hoa-chua-mo-khoa'; throw e;
        }
        return MH.bat ? 'ma' : 'giu';
    }
    function maDoc(ref, data) {
        if (!data || typeof data !== 'object' || !canMa(ref)) return data;
        const che = kiemTraGhi(tenCol(ref));
        if (che === 'giu') return data;
        const o = {};
        for (const k of Object.keys(data)) {
            if (GIU_NGUYEN.has(k)) o[k] = data[k];
            else if (che === 'bo') o[k] = (k === 'chiTiet' ? '' : data[k]);
            else o[k] = maLa(data[k]);
        }
        return o;
    }
    // update({ 'a.b': v }) hoặc update('a.b', v, 'c', w)
    function maCapNhat(ref, args) {
        if (!canMa(ref)) return args;
        const che = kiemTraGhi(tenCol(ref));
        if (che === 'giu') return args;
        const maK = (k, v) => { const goc = String(k).split('.')[0]; if (GIU_NGUYEN.has(goc)) return v; if (che === 'bo') return goc === 'chiTiet' ? '' : v; return maLa(v); };
        if (args.length === 1 && args[0] && typeof args[0] === 'object') {
            const o = {}; for (const k of Object.keys(args[0])) o[k] = maK(k, args[0][k]); return [o];
        }
        const a = args.slice();
        for (let i = 0; i + 1 < a.length; i += 2) if (typeof a[i] === 'string') a[i + 1] = maK(a[i], a[i + 1]);
        return a;
    }
    function giaiDoc(ref, d) {
        if (!d || !canMa(ref)) return d;
        let co = false;
        for (const k of Object.keys(d)) { const v = d[k]; if (laMa(v) || laMap(v)) { co = true; break; } }
        if (!co) return d;
        const o = {}; for (const k of Object.keys(d)) o[k] = giaiLa(d[k]); return o;
    }

    function vaLop() {
        if (!window.firebase || !firebase.firestore || !firebase.firestore.DocumentReference) return false;
        FS = firebase.firestore;
        if (FS.__maHoa) return true; FS.__maHoa = true;
        const P = (C, ten, boc) => { const goc = C.prototype[ten]; C.prototype[ten] = boc(goc); C.prototype[ten].__goc = goc; };
        for (const C of [FS.DocumentSnapshot, FS.QueryDocumentSnapshot]) {
            P(C, 'data', goc => function (opt) { const d = goc.call(this, opt); return giaiDoc(this.ref, d); });
            if (Object.prototype.hasOwnProperty.call(C.prototype, 'get')) P(C, 'get', goc => function (f, opt) { const v = goc.call(this, f, opt); return canMa(this.ref) ? giaiLa(v) : v; });
        }
        MH.duLieuGoc = snap => FS.QueryDocumentSnapshot.prototype.data.__goc.call(snap);   // dữ liệu thô đúng như trên máy chủ (để kiểm tra/chuyển đổi)
        MH.duLieuGocDoc = snap => FS.DocumentSnapshot.prototype.data.__goc.call(snap);
        P(FS.DocumentReference, 'set', goc => function (d, o) { return goc.call(this, maDoc(this, d), o); });
        P(FS.DocumentReference, 'update', goc => function (...a) { return goc.apply(this, maCapNhat(this, a)); });
        P(FS.CollectionReference, 'add', goc => function (d) { return goc.call(this, maDoc(this.doc('x'), d)); });
        for (const C of [FS.WriteBatch, FS.Transaction]) {
            P(C, 'set', goc => function (ref, d, o) { return goc.call(this, ref, maDoc(ref, d), o); });
            P(C, 'update', goc => function (ref, ...a) { return goc.call(this, ref, ...maCapNhat(ref, a)); });
        }
        return true;
    }
    MH.vaLop = vaLop;
    if (!vaLop()) document.addEventListener('DOMContentLoaded', vaLop);
})();
