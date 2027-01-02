
/* ==========================================================================
   BỘ SỔ, BIỂU MẪU CÔNG TÁC CẢNH SÁT KHU VỰC KV1–KV10
   (Thông tư số 24/2022/TT-BCA ngày 19/5/2022, được sửa đổi, bổ sung bởi Thông tư số 89/2025/TT-BCA ngày 18/9/2025)
   Dựng lại đúng bố cục từng trang của bản mẫu gốc (bìa, cán bộ quản lý, mục lục, trang sổ, báo cáo).
   - Word (.docx): đoạn văn + tab cho đầu trang/chữ ký (không dùng bảng bố cục); bảng chỉ dùng cho bảng dữ liệu của mẫu.
   - Excel (.xlsx): cùng tiêu đề cột nhiều tầng như bản gốc, để lọc/sắp xếp/ghi tiếp.
   - Tự điền từ dữ liệu đã có (hộ, nhân khẩu, đối tượng KV3, nhật ký địa bàn, cơ sở), chỉ trong phạm vi được phân quyền.
   ========================================================================== */
(function () {
    'use strict';
    const KV_TT = { so: '24/2022/TT-BCA', ngay: '19/5/2022', sdSo: '89/2025/TT-BCA', sdNgay: '18/9/2025' };
    window.KV_TT = KV_TT;
    const E = s => escHtml(String(s == null ? '' : s));
    const T = s => String(s == null ? '' : s).trim();
    const NGAT = '<p style="page-break-before:always;margin:0;font-size:2pt">&nbsp;</p>';
    const JC = { l: 'flex-start', c: 'center', r: 'flex-end' }, TA = { l: 'left', c: 'center', r: 'right' };

    // ---------- ngày tháng ----------
    function kvDate(s) {
        s = T(s); if (!s) return null; let m;
        if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s))) return new Date(+m[1], +m[2] - 1, +m[3]);
        if ((m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/.exec(s))) return new Date(+m[3], +m[2] - 1, +m[1]);
        if ((m = /^(\d{4})$/.exec(s))) return new Date(+m[1], 0, 1);
        const d = new Date(s); return isNaN(d.getTime()) ? null : d;
    }
    const p2 = n => (n < 10 ? '0' : '') + n;
    function kvNgay(s) {
        const t = T(s); if (!t) return ''; if (/^\d{4}$/.test(t)) return t;
        const d = kvDate(t); return d ? p2(d.getDate()) + '/' + p2(d.getMonth() + 1) + '/' + d.getFullYear() : t;
    }
    function kvTach(s) { const t = T(s); if (/^\d{4}$/.test(t)) return { d: '', m: '', y: t }; const d = kvDate(t); return d ? { d: p2(d.getDate()), m: p2(d.getMonth() + 1), y: String(d.getFullYear()) } : { d: '', m: '', y: '' }; }
    function kvISO(d) { return d.getFullYear() + '-' + p2(d.getMonth() + 1) + '-' + p2(d.getDate()); }
    function kvHomNay() { return kvISO(new Date()); }
    function kvTuoi(ns, moc) { const d = kvDate(ns); if (!d) return null; const m = moc || new Date(); let t = m.getFullYear() - d.getFullYear(); if (!/^\d{4}$/.test(T(ns)) && (m.getMonth() < d.getMonth() || (m.getMonth() === d.getMonth() && m.getDate() < d.getDate()))) t--; return t; }
    function kvNgayDong(c, iso) {   // "Tân An, ngày 29 tháng 11 năm 2026" — để trống thì giữ dòng chấm như bản gốc
        return iso ? E(c.ch.diaDanh || '') + ', ' + xsNgayChu(iso) : '..........., ngày.......tháng........ năm............';
    }

    // ---------- dòng có điểm dừng tab (Word sửa được trực tiếp), "ld" = dòng chấm tới hết cột ----------
    // Dòng chấm (tab leader) chỉ dùng cho chỗ TRỐNG cần điền: ô "Nhãn: giá trị" đã có giá trị thì bỏ dòng chấm (đúng thể thức khi in, NĐ 30/2020).
    // ld: 'luon' = luôn giữ dòng chấm.
    const kvChu = h => String(h || '').replace(/<[^>]+>/g, '').replace(/&nbsp;|\u00a0/g, ' ').replace(/&[a-z#0-9]+;/gi, 'x').replace(/\s+/g, ' ').trim();
    const kvDaDien = h => { const t = kvChu(h), i = t.lastIndexOf(':'); return i >= 0 && /\S/.test(t.slice(i + 1).replace(/[.…]/g, '')); };
    function kvTab(cols, o) {
        o = o || {}; const dm = [], sp = [];
        cols.forEach(c0 => {
            const c = c0.ld && c0.ld !== 'luon' && kvDaDien(c0.h) ? Object.assign({}, c0, { ld: false }) : c0;
            dm.push((c.ld ? +(c.w - 0.12).toFixed(2) : c.w) + ':' + (c.a || 'l'));
            const hw = c.hw != null ? c.hw : c.w;
            sp.push(`<span class="t"${c.ld ? ` data-nhan="${E(kvChu(c.h))}"` : ''} style="width:${hw}cm;justify-content:${JC[c.a || 'l']};text-align:${TA[c.a || 'l']}${c.ld ? ';border-bottom:1px dotted #000' : ''}"><span>${c.h || '&nbsp;'}</span></span>`);
            if (c.ld) { dm.push('0.12:l:ld'); sp.push('<span class="t" style="width:0cm"><span>&nbsp;</span></span>'); }
        });
        return `<p class="tab${o.kn ? ' kn' : ''}" data-cols="${dm.join('|')}" style="margin:${o.m || '0'};text-indent:0;text-align:left${o.lh ? ';line-height:' + o.lh : ''}${o.fs ? ';font-size:' + o.fs + 'pt' : ''}">` + sp.join('') + '</p>';
    }
    const kvCham = (w, o) => kvTab([{ w, ld: true }], o);   // một dòng chấm trống
    const kvP = (h, o) => { o = o || {}; return `<p style="margin:${o.m || '0'};text-indent:${o.ti || 0};text-align:${o.a || 'left'}${o.fs ? ';font-size:' + o.fs + 'pt' : ''}${o.lh ? ';line-height:' + o.lh : ''}">${h}</p>`; };
    const kvGiua = (h, o) => kvP(h, Object.assign({ a: 'center' }, o || {}));

    // ---------- bảng dữ liệu (tiêu đề nhiều tầng) ----------
    // sp: {cols:[%], hdr:[[{t,cs,rs,cls,thuong}]], so:[...], rows:[[...]], h, fs, fsH, cham, can:[l|c|r]}
    function kvBang(sp) {
        const fsH = sp.fsH || sp.fs || 11, fs = sp.fs || 11;
        const ex = sp.exact ? ';mso-height-rule:exactly' : '';
        let h = `<table class="luoi sat${sp.cham ? ' cham' : ''}" border="1" cellspacing="0" cellpadding="2" width="100%"${sp.motDong ? ' style="table-layout:fixed"' : ''}><colgroup>` + sp.cols.map(w => `<col width="${w}%">`).join('') + '</colgroup><thead>';
        (sp.hdr || []).forEach((r, ri) => {
            h += (sp.hH && sp.hH[ri] ? `<tr style="height:${sp.hH[ri]};mso-height-rule:exactly">` : '<tr>') + r.map(c => {
                const nd = c.cheo ? `<p style="margin:0;text-align:right;font-size:${fsH}pt">${c.cheo[0]}</p><p style="margin:0;text-align:left;font-size:${fsH}pt">${c.cheo[1]}</p>` : (c.thuong ? c.t : '<b>' + c.t + '</b>');
                return `<td${c.cs > 1 ? ` colspan="${c.cs}"` : ''}${c.rs > 1 ? ` rowspan="${c.rs}"` : ''}${c.cheo ? ' class="cheo"' : ''} align="center" valign="middle" style="font-size:${fsH}pt">${nd}</td>`;
            }).join('') + '</tr>';
        });
        if (sp.so) h += (sp.soH ? `<tr style="height:${sp.soH};mso-height-rule:exactly">` : '<tr>') + sp.so.map(x => `<td align="center" valign="middle" style="font-size:${fsH}pt"${Array.isArray(x) && x[1] > 1 ? ` colspan="${x[1]}"` : ''}>${Array.isArray(x) ? x[0] : x}</td>`).join('') + '</tr>';
        h += '</thead><tbody>';
        (sp.rows || []).forEach(r => {
            h += `<tr style="height:${sp.h || '0.7cm'}${ex}">` + r.map((x, i) => {
                const ob = x && typeof x === 'object' && !Array.isArray(x) ? x : null, cs = Array.isArray(x) ? x[1] : 1, v = ob ? ob.h : Array.isArray(x) ? x[0] : x;
                return `<td valign="middle"${sp.motDong ? ' data-1d="1"' : ''}${ob && ob.ct ? ` data-ct="${ob.ct}"` : ''}${ob && ob.kt ? ` data-kt="${ob.kt}"` : ''}${ob && ob.tg ? ` data-tg="${ob.tg}"` : ''}${ob && ob.sua ? ' data-sua="1"' : ''}${cs > 1 ? ` colspan="${cs}"` : ''}${sp.can && sp.can[i] && sp.can[i] !== 'l' ? ` align="${sp.can[i] === 'c' ? 'center' : 'right'}"` : ''} style="font-size:${fs}pt">${v == null || v === '' ? '&nbsp;' : v}</td>`;
            }).join('') + '</tr>';
        });
        return h + '</tbody></table>';
    }
    const kvSo = n => Array.from({ length: n }, (_, i) => '(' + (i + 1) + ')');
    const kvTrong = (n, k) => Array.from({ length: n }, () => Array.from({ length: k }, () => ''));

    // ---------- khung HTML chung (xem trước / in / Word) ----------
    const KV_CSS = `table.luoi{border-collapse:collapse;width:100%} table.luoi td{border:1px solid #000;padding:1pt 2pt;vertical-align:middle} table.luoi td[data-1d]{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
table.cham tbody td{border-top:1px dotted #000;border-bottom:1px dotted #000}
table.o12{border-collapse:collapse} table.o12 td{border:none;padding:0 1pt} table.o12 td.o{border:1px solid #000;text-align:center}
td.cheo{background:linear-gradient(to top right,transparent calc(50% - .7px),#000 50%,transparent calc(50% + .7px))}
div.cot2{column-count:2;column-gap:1cm;column-fill:auto;height:17.3cm;overflow:hidden;break-before:page;page-break-before:always}
p.ngat-cot{break-before:column;margin:0;height:0;font-size:1pt}
.kh-anh{float:left;width:3cm;height:4cm;border:1px solid #000;margin:0 .3cm .1cm 0;display:flex;align-items:center;justify-content:center;box-sizing:border-box;overflow:hidden}
.kh-anh img{width:100%;height:100%;object-fit:cover}`;
    // Ô chỉ dùng phân quyền: bỏ ", Ô2" khỏi địa chỉ trong mọi file xuất (bản ghi cũ còn dính Ô trong địa chỉ)
    const kvBoO = x => typeof x === 'string' && /,\s*[Ôô]\s?\d/.test(x) ? x.replace(/,\s*[Ôô]\s?\d+(?![0-9A-Za-zÀ-ỹ\/])/g, '') : x;
    function kvHtml(ten, body, o) {
        o = o || {}; body = kvBoO(body);
        const ngang = !!(o.ngang || o.a3), kho = o.a3 ? 'A3 landscape' : ngang ? 'A4 landscape' : 'A4 portrait';
        const le = o.le ? o.le.map(x => x + 'cm').join(' ') : ngang ? '2cm 2cm 1.5cm 2cm' : '2cm 2cm 2cm 3cm';
        const meo = o.choIn ? `<div class="khong-in" style="font:12px Arial,sans-serif;background:#fff8d6;border:1px solid #e0c200;padding:6px 10px;margin:0 0 10px 0">Để in đúng mẫu: <b>Khổ ${o.a3 ? 'A3' : 'A4'}</b> · <b>${ngang ? 'Ngang' : 'Dọc'}</b> · <b>BỎ chọn “Đầu trang và chân trang”</b>. (Dòng này không in ra giấy.)</div>` : '';
        return `<html><head><meta charset="utf-8"><title>${E(ten)}</title>${ngang ? '<meta name="cskv-ngang" content="1">' : ''}${o.a3 ? '<meta name="cskv-kho" content="A3">' : ''}${o.le ? '<meta name="cskv-le" content="' + o.le.join(' ') + '">' : ''}${o.khongSo ? '<meta name="cskv-khongso" content="1">' : ''}
<style>
@page { size: ${kho}; margin: ${le}; }
@media print { .khong-in { display: none !important; } }
${ND_CSS_TAB}
${KV_CSS}
body { font-family: "Times New Roman", serif; font-size: ${o.co || 13}pt; }
p { margin: 0; line-height: 115%; }
table, td { font-family: "Times New Roman", serif; }
</style></head><body>${meo}<div class="WordSection1">${body}<!--CSKV_DAU--></div></body></html>`;
    }

    // ---------- bối cảnh: đơn vị, cán bộ, địa bàn ----------
    function kvBoCongAn(s) { return T(s).replace(/^CÔNG AN\s*/i, ''); }
    // (v2026.12.29) Tên CSKV ở dòng 2 tiêu đề KV8: theo khu vực đã được phân quyền cho tài khoản cán bộ; không có thì theo "Địa bàn phụ trách" trong Thông tin cán bộ
    function kvTenCSKV(ch) {
        const so = x => { const t = T(x).replace(/^(Cảnh sát\s+)?khu vực\s*/i, '').replace(/^KV\s*/i, ''); return t; };
        let ds = [];
        try { if (typeof currentUser !== 'undefined' && currentUser && currentUser.role === 'can_bo' && Array.isArray(currentUser.khuVucPhuTrach)) ds = currentUser.khuVucPhuTrach.map(so).filter(Boolean); } catch (e) { }
        if (!ds.length && T(ch.khuVucPT)) ds = [so(ch.khuVucPT)];
        return ds.length ? 'CSKV ' + ds.join(', ') : 'CSKV ' + '..........';
    }
    function kvDiaBanMacDinh(ch) {
        const kv = T(ch.khuVucPT).replace(/^Cảnh sát\s+/i, ''), ph = T(ch.tenPhuong), tp = T(ch.tp);
        let s = (kv ? kv.charAt(0).toUpperCase() + kv.slice(1) + ', ' : '') + ph + (tp && !/^…+$/.test(tp) ? ', thành phố ' + tp : '');
        return s.charAt(0).toUpperCase() + s.slice(1);
    }
    function kvBoiCanh(v) {
        const ch = cdCauHinh();
        return { ch, v, tinh: kvBoCongAn(v.caTinh != null ? v.caTinh : ch.capTren), xa: kvBoCongAn(v.caXa != null ? v.caXa : ch.donVi), ct: v.chuThich !== false };
    }
    const sup = (c, n) => c.ct ? `<sub style="font-size:9pt">(${n})</sub>` : '';
    // Khung chữ "Mẫu KVx ban hành kèm theo …" (textbox): định vị tuyệt đối theo mép trang như bản gốc.
    // Word: khung văn bản (frame) neo theo trang, kéo/chỉnh được; bản xem trước/in: khối nổi cùng vị trí.
    // [x trái, y trên, rộng] cm tính từ mép giấy; cỡ chữ; giãn dòng; cách bao quanh; [lề trên, lề trái, rộng giấy, lề phải]
    const KV_KHUNG = {
        bia: { x: 19.4, y: 1.3, w: 9.2, fs: 13, lh: 14.2, wrap: 'around', le: [2, 2, 29.7, 2] },
        biaDoc: { x: 13.1, y: 1.55, w: 6.2, fs: 8.5, lh: 9.6, wrap: 'around', le: [2, 3, 21, 2] },
        bc: { x: 14.05, y: 1.0, w: 6.2, fs: 8, lh: 9.5, wrap: 'notBeside', le: [2, 3, 21, 2] },
        a3: { x: 34.8, y: 1.0, w: 6.6, fs: 8, lh: 9.5, wrap: 'around', le: [2, 2, 42, 2] },
        kv8: { x: 21.85, y: 1.6, w: 6.2, fs: 7.5, lh: 9.2, wrap: 'around', le: [2, 2, 29.7, 2] }
    };
    function kvKhungMau(ma, kieu) {
        const k = KV_KHUNG[kieu], M = kvDongMau(ma), mt = k.y - k.le[0], ml = k.x - k.le[1], mr = k.le[2] - k.le[3] - (k.x + k.w);
        const st = k.wrap === 'around' ? `float:right;margin:${mt.toFixed(2)}cm ${mr.toFixed(2)}cm 0 0.2cm` : `margin:${mt.toFixed(2)}cm 0 0.15cm ${ml.toFixed(2)}cm`;
        return `<div class="khung-mau" style="width:${k.w}cm;${st};text-align:center">` + M.map(x => `<p data-khung="${k.x};${k.y};${k.w};${k.wrap}" style="margin:0;text-align:center;font-size:${k.fs}pt;line-height:${k.lh}pt">${E(x)}</p>`).join('') + '</div>';
    }
    // 4 dòng "Mẫu KVx ban hành kèm theo …" như bản gốc
    const kvDongMau = ma => ['Mẫu ' + ma + ' ban hành kèm theo', 'Thông tư số ' + KV_TT.so, 'ngày ' + KV_TT.ngay + ' được sửa đổi, bổ sung bởi', 'Thông tư số ' + KV_TT.sdSo + ' ngày ' + KV_TT.sdNgay];

    // ===================== CÁC TRANG DÙNG CHUNG CỦA SỔ =====================
    // Bìa sổ (A4 ngang hoặc dọc). o: {ma, tieuDe:[dòng], sub3, duoi:[[nhãn, giá trị]], diaBan:true/false, nam, duoiPhai}
    function kvBia(c, o) {
        const v = c.v, ng = !o.doc, W = ng ? 25.7 : 16, M = kvDongMau(o.ma);
        const trai = ng ? 9 : 8.6, giua = ng ? 8.7 : 0, phai = W - trai - giua;
        const L = [`CÔNG AN${sup(c, 1)}${c.tinh ? ' ' + E(c.tinh) : '.................................................'}`, `<b>CÔNG AN${sup(c, 2)}</b>${c.xa ? ' <b>' + E(c.xa) + '</b>' : '.................................................'}`, '', ''];
        let h = kvKhungMau(o.ma, ng ? 'bia' : 'biaDoc');
        h += kvP(L[0], { fs: ng ? 14 : 13, lh: ng ? '22pt' : '20pt' }) + kvP(L[1], { fs: ng ? 14 : 13, lh: ng ? '22pt' : '20pt' });
        const tit = o.tieuDe.map((t, i) => `<b style="font-size:${o.coTieuDe || 36}pt">${t}</b>` + (i === o.tieuDe.length - 1 && o.sub3 && c.ct ? '<sub style="font-size:26pt">(3)</sub>' : ''));
        h += kvGiua(tit[0], { m: (o.mTit != null ? o.mTit : ng ? 152 : 184) + 'pt 0 0 0', lh: '110%' });
        tit.slice(1).forEach(t => { h += kvGiua(t, { lh: '110%' }); });
        if (o.nam) h += kvTab([{ w: ng ? 9.5 : 4.6 }, { w: ng ? 6.7 : 6.8, h: 'NĂM: ' + E(o.nam), ld: !T(o.nam) }], { fs: 20, m: '22pt 0 0 0' });
        if (o.diaBan) h += kvTab([{ w: 3.8 }, { w: 18.2, h: 'Địa bàn: ' + E(v.diaBan), ld: true }], { fs: 18, m: (o.mDB != null ? o.mDB : 25) + 'pt 0 0 0' });
        const fn = ['(1) Công an tỉnh/thành phố.', '(2) Công an xã/phường/đặc khu'].concat(o.sub3 ? ['(3) Đối tượng quản lý tại địa bàn phụ trách của Cảnh sát khu vực.'] : []);
        const duoi = o.duoi || [];
        const nDong = Math.max(c.ct ? fn.length : 0, duoi.length);
        const mTren = o.mDuoi != null ? o.mDuoi : ng ? 164 : 300;
        // dòng chữ ký hai bên phải ở KV10 nằm cao hơn chú thích → in trước
        if (o.duoiPhaiTren) {
            o.duoiPhaiTren.forEach((d, i) => { h += kvTab([{ w: 11.1 }, { w: 14.6, h: d[0] + E(d[1]), ld: true }], { fs: 13, m: (i === 0 ? 178 : 4) + 'pt 0 0 0' }); });
            if (c.ct) fn.forEach((t, i) => { h += kvP(`<i>${t}</i>`, { fs: 12, m: (i === 0 ? 14 : 0) + 'pt 0 0 0' }); });
            return h;
        }
        for (let i = 0; i < nDong; i++) {
            const tr = c.ct && fn[i] ? `<i style="font-size:${fn.length > 2 ? 10.5 : 12}pt">${fn[i]}</i>` : '';
            const d = duoi[i];
            h += kvTab([{ w: ng ? 17.5 : 9.5, h: tr }].concat(d ? [{ w: ng ? 8.2 : 6.5, h: `<span style="font-size:13pt">${d[0]}${E(d[1])}</span>`, ld: true }] : []), { fs: 12, m: (i === 0 ? mTren : 2) + 'pt 0 0 0' });
        }
        return h;
    }
    // Trang "CÁN BỘ QUẢN LÝ"
    function kvTrangCanBo(c, o) {
        o = o || {};
        const ky = o.kyNhan || 'Ký nhận/Ký số bàn giao', tt = o.thuTruong || 'Thủ trưởng đơn vị<br><span style="font-weight:normal">(Ký xác nhận/Ký số)</span>';
        const hdr = [[{ t: 'TT', rs: 2 }, { t: o.hoTen || 'Họ và tên cán bộ', rs: 2 }, { t: 'Ngày nhận<br>quản lý địa bàn', rs: 2 }, { t: 'Ngày nhận<br>bàn giao', rs: 2 }, { t: ky, cs: 2 }, { t: tt, rs: 2 }, { t: 'Ghi chú', rs: 2 }],
            [{ t: 'Người giao' }, { t: 'Người nhận' }]];
        const rows = kvTrong(o.soDong || 20, 8);
        kvDsCanBo(c).slice(0, rows.length).forEach((a, i) => { rows[i] = [String(i + 1), E(a[0]), E(kvNgay(a[1])), E(kvNgay(a[2])), E(a[3]), E(a[4]), '', E(a[5])]; });
        return kvGiua('<b style="font-size:16pt">CÁN BỘ QUẢN LÝ</b>', { m: '0 0 4pt 0' }) +
            kvBang({ cols: [3.3, 20, 11.8, 11.8, 10.4, 10.4, 17, 15.3], hdr, so: kvSo(8), rows, h: '0.64cm', exact: true, fs: 11, fsH: 11, can: ['c'] });
    }
    // Danh sách cán bộ quản lý của sổ: mỗi dòng "Họ tên | Ngày nhận quản lý | Ngày nhận bàn giao | Người giao | Người nhận | Ghi chú"
    function kvDsCanBo(c) {
        const ds = String(c.v.dsCanBo || '').split(/\n+/).map(T).filter(Boolean).map(x => { const a = x.split('|').map(T); while (a.length < 6) a.push(''); return a; });
        if (!ds.length && c.v.dsCanBo == null && T(c.ch.canBoTen)) ds.push([T(c.ch.canBoTen), '', '', '', '', '']);
        return ds;
    }
    // Trang "MỤC LỤC" 2 nửa
    function kvMucLuc(c, ds, o) {
        // ds: [[tt, ten, cot3, trang]] ; o: {h2:[tiêu đề cột 2,3 nửa trái], h2p: nửa phải, n: số dòng/trang, cot4: 'Trang'|['Trang','Ghi chú']}
        const n = o.n || 26, trang = Math.max(1, Math.ceil(ds.length / (2 * n)));
        let h = '';
        const td = (x, i) => i === 0 || i === 3 ? x : x;
        for (let p = 0; p < trang; p++) {
            if (p > 0) h += NGAT;
            const rows = [];
            for (let r = 0; r < n; r++) {
                const a = ds[p * 2 * n + r] || ['', '', '', ''], b = ds[p * 2 * n + n + r] || ['', '', '', ''];
                rows.push(a.map(E).concat(b.map(E)));
            }
            const H = o.hdr;
            h += kvGiua('<b style="font-size:16pt">MỤC LỤC</b>', { m: '0 0 4pt 0' }) +
                kvBang({ cols: o.cols, hdr: [H], so: o.so, rows, h: o.h || '0.6cm', exact: true, motDong: true, fs: 10.5, fsH: 11, cham: true, can: ['c', 'l', 'l', 'c', 'c', 'l', 'l', 'c'].map(td) });
        }
        return h;
    }

    // ===================== DỮ LIỆU =====================
    function kvDsHo() { return (typeof layDuLieuXuatBaoCaoDayDu === 'function' ? layDuLieuXuatBaoCaoDayDu() : []).slice(); }
    function kvChuHo(ho) { const tv = ho.thanhVien || []; return tv.find(t => /chủ hộ/i.test(t.quanHe || '')) || tv[0] || { hoTen: ho.chuHo }; }
    function kvLoaiHo(ho) { const l = T(ho.loaiHinhNoiO); return !l || l === 'Hộ gia đình' ? 'Hộ gia đình' : 'Diện cư trú khác'; }
    function kvDienCT(ho) { const d = T(ho.dienNghiepVu) || 'Thường trú'; return d === 'NOHN' ? 'Nơi ở hiện nay' : d; }
    const kvNu = tv => /^n(ữ|u)$/i.test(T(tv.gioiTinh));
    const kvNam = tv => /^nam$/i.test(T(tv.gioiTinh));
    const KV_GIAM = ['Đã chết', 'Đã xóa khẩu', 'Chuyển đi/Bán nhà'];
    const kvConCuTru = tv => !KV_GIAM.includes(T(tv.trangThaiBienDong));
    function kvSoO(ho) { const o = T(ho.o); if (!o) return ''; return /^\d+$/.test(o) ? 'Ô' + o : o; }
    const kvLaSdt = x => /^(0\d{9}|\+?84\d{9})$/.test(String(x).replace(/[\s.]/g, ''));
    const kvManh = s => String(s || '').split(/\s*[\/;,|]\s*|\s+-\s+|\s+–\s+|\s*SĐT:?\s*|\s*ĐT:?\s*/i).map(T).filter(Boolean);
    function kvSdt(s) { const m = kvManh(s).find(kvLaSdt); return m || ''; }
    function kvBoSdt(s) { return kvManh(s).filter(x => !kvLaSdt(x)).join(' / '); }

    // ===================== KV1 — SỔ KIỂM TRA CƯ TRÚ =====================
    const KV1_TRAI = { cols: [11.1, 13.3, 13.3, 9.6, 14.1, 23.7, 14.9], hdr: [[{ t: 'Ngày, tháng,<br>năm kiểm tra', rs: 2 }, { t: 'Hộ gia đình/diện cư trú khác', cs: 5 }, { t: 'Loại hình nơi cư trú', rs: 2 }], [{ t: 'Hộ gia đình/diện<br>cư trú khác' }, { t: 'Họ và tên chủ hộ/<br>người đại diện' }, { t: 'Ngày, tháng,<br>năm sinh' }, { t: 'Số định danh cá<br>nhân/Số căn cước' }, { t: 'Địa chỉ nơi cư trú' }]] };
    const KV1_PHAI = { cols: [8.5, 5.6, 6.7, 6.2, 3.8, 5.1, 14.4, 6, 6.2, 22.2, 8.2, 7.1], hdr: [[{ t: 'Thông tin nhân khẩu có thay đổi về cư trú', cs: 9 }, { t: 'Kết quả kiểm tra', rs: 2 }, { t: 'Chủ hộ/<br>người đại<br>diện xác<br>nhận', rs: 2 }, { t: 'Ghi chú', rs: 2 }], [{ t: 'Họ và tên' }, { t: 'Ngày,<br>tháng,<br>năm<br>sinh' }, { t: 'Số định<br>danh cá<br>nhân/Số<br>giấy tờ<br>tùy thân<br>khác' }, { t: 'Quan<br>hệ với<br>chủ hộ/<br>người<br>đại diện' }, { t: 'Giới<br>tính' }, { t: 'Quốc<br>tịch' }, { t: 'Thực tế sinh sống<br>nhưng không đủ<br>điều kiện đăng kí<br>thường trú, tạm<br>trú; chưa khai báo<br>thông tin về cư trú' }, { t: 'Chưa<br>khai<br>báo<br>tạm<br>vắng' }, { t: 'Chưa<br>thông<br>báo lưu<br>trú' }]] };
    // Các lần kiểm tra của 1 hộ trong khoảng ngày: lấy từ lịch sử (từ v2026.11.30 mỗi lần bấm "Đã kiểm tra" được lưu lại),
    // hộ cũ chưa có lịch sử thì dùng lần kiểm tra gần nhất.
    function kvLanKiemTra(ho, tu, den) {
        let ls = Array.isArray(ho.lichSuKiemTra) ? ho.lichSuKiemTra.slice() : [];
        if (ho.ngayKiemTraGanNhat && !ls.some(x => String(x.ngay).slice(0, 16) === String(ho.ngayKiemTraGanNhat).slice(0, 16))) ls.push({ ngay: ho.ngayKiemTraGanNhat, loai: ho.loaiKiemTraGanNhat });
        return ls.filter(x => { const d = kvDate(x.ngay); if (!d) return false; const n = new Date(d.getFullYear(), d.getMonth(), d.getDate()); return (!tu || n >= tu) && (!den || n <= den); })
            .sort((a, b) => String(a.ngay).localeCompare(String(b.ngay)));
    }
    function kv1Dong(c) {
        const v = c.v, tu = kvDate(v.tuNgay), den = kvDate(v.denNgay), tatCa = v.phamVi === 'tatca';
        const ds = kvDsHo().map(ho => ({ ho, lan: kvLanKiemTra(ho, tu, den) })).filter(x => tatCa || x.lan.length);
        const muc = [];   // mỗi lần kiểm tra = 1 nhóm dòng
        ds.forEach(x => { if (!x.lan.length) muc.push({ ho: x.ho, k: null, cuoi: true }); else x.lan.forEach((k, i) => muc.push({ ho: x.ho, k, cuoi: i === x.lan.length - 1 })); });
        muc.sort((a, b) => String(a.k ? a.k.ngay : '9').localeCompare(String(b.k ? b.k.ngay : '9')) || String(a.ho.diaChi || '').localeCompare(String(b.ho.diaChi || ''), 'vi', { numeric: true }));
        const dong = [];   // mỗi dòng: {L:[7], R:[12]}
        muc.forEach(({ ho, k, cuoi }) => {
            const ch = kvChuHo(ho), ngKT = k ? kvNgay(k.ngay) : '';
            const loaiHinh = kvDienCT(ho) + (T(ho.loaiHinhNoiO) && ho.loaiHinhNoiO !== 'Hộ gia đình' ? '; ' + ho.loaiHinhNoiO : '');
            const L = [ngKT, kvLoaiHo(ho), T(ho.chuHo) || T(ch.hoTen), kvNgay(ch.ngaySinh), T(ch.cccd), T(ho.diaChi), (k && T(k.loaiHinh)) || loaiHinh];
            // (v2026.12.38) lần kiểm tra ghi bằng phiếu mới: nhân khẩu thay đổi + vi phạm của từng người + xác nhận + người cùng kiểm tra
            if (k && Array.isArray(k.nguoi)) {
                const gc = [T(k.loai), T(k.canBoCung) ? 'Cùng kiểm tra: ' + T(k.canBoCung) : ''].filter(Boolean).join('; '), xn = T(k.nguoiXacNhan);
                const rs = k.nguoi.map(p => { const vp = p.vp || {}; return [T(p.hoTen), kvNgay(p.ngaySinh) || T(p.ngaySinh), T(p.so), T(p.quanHe), T(p.gioiTinh), /vi[eệ]t\s*nam/i.test(T(p.quocTich)) || !T(p.quocTich) ? '' : T(p.quocTich), vp.dk ? 'X' : '', vp.tv ? 'X' : '', vp.lt ? 'X' : '', '', '', [T(p.ttNhan), T(p.ghi)].filter(Boolean).join(': ')]; });
                if (!rs.length) rs.push(['', '', '', '', '', '', '', '', '', '', '', '']);
                rs.forEach((r, i) => { if (i === 0) { r[9] = T(k.kq); r[10] = xn; r[11] = [gc, r[11]].filter(Boolean).join('; '); } dong.push({ L: i === 0 ? L : ['', '', '', '', '', '', ''], R: r }); });
                return;
            }
            const nohn = ho.dienNghiepVu === 'NOHN';
            // nhân khẩu có thay đổi chỉ ghi ở lần kiểm tra cuối trong kỳ (tránh lặp)
            const thayDoi = cuoi ? (ho.thanhVien || []).filter(tv => nohn || (T(tv.trangThaiBienDong) && tv.trangThaiBienDong !== 'Đang cư trú')) : [];
            const kq = k ? T(k.kq) : '', ghiChu = k && T(k.loai) ? T(k.loai) : '';
            const vp = (k && k.vp) || {}, X = (co, kk) => (co || vp[kk]) ? 'X' : '';
            const R = tv => [T(tv.hoTen), kvNgay(tv.ngaySinh), T(tv.cccd), T(tv.quanHe), T(tv.gioiTinh), /vi[eệ]t\s*nam/i.test(T(tv.quocTich)) ? '' : T(tv.quocTich), X(nohn, 'dk'), X(false, 'tv'), X(false, 'lt'), '', '',
                T(tv.trangThaiBienDong) && tv.trangThaiBienDong !== 'Đang cư trú' ? [tv.trangThaiBienDong, kvNgay(tv.ngayBienDong), T(tv.ghiChuBienDong)].filter(Boolean).join('; ') : ''];
            if (!thayDoi.length) dong.push({ L, R: ['', '', '', '', '', '', X(false, 'dk'), X(false, 'tv'), X(false, 'lt'), kq, '', ghiChu] });
            thayDoi.forEach((tv, i) => { const r = R(tv); if (i === 0) { r[9] = kq; r[11] = [ghiChu, r[11]].filter(Boolean).join('; '); } dong.push({ L: i === 0 ? L : ['', '', '', '', '', '', ''], R: r }); });
        });
        return dong;
    }
    function kv1Html(c, xem) {
        const v = c.v, bo = kvPhan(v); let h = '', n = Math.max(8, Math.min(16, parseInt(v.soDong, 10) || 16)), coTrang = false;
        const them = s => { if (coTrang) h += NGAT; h += s; coTrang = true; };
        if (bo.bia) them(kvBia(c, { ma: 'KV1', tieuDe: ['SỔ KIỂM TRA CƯ TRÚ'], diaBan: true, duoi: [['QUYỂN SỐ:', v.quyenSo], ['THỜI GIAN LẬP:', v.thoiGianLap]] }));
        if (bo.canbo) them(kvTrangCanBo(c, {}));
        if (bo.noidung) {
            let dong = kv1Dong(c); const tong = dong.length;
            if (xem) dong = dong.slice(0, n);
            const soTrang = Math.max(1, Math.ceil(dong.length / n));
            for (let p = 0; p < soTrang; p++) {
                const ph = dong.slice(p * n, p * n + n); while (ph.length < n) ph.push({ L: ['', '', '', '', '', '', ''], R: ['', '', '', '', '', '', '', '', '', '', '', ''] });
                them(kvBang(Object.assign({}, KV1_TRAI, { so: kvSo(7), rows: ph.map(x => x.L.map(E)), h: '0.8cm', exact: true, hH: ['0.9cm', '2.6cm'], soH: '0.5cm', fs: 9, fsH: 10.5, can: ['c', 'l', 'l', 'c', 'c', 'l', 'l'] })));
                them(kvBang(Object.assign({}, KV1_PHAI, { so: kvSo(19).slice(7), rows: ph.map(x => x.R.map(E)), h: '0.8cm', exact: true, hH: ['0.9cm', '2.6cm'], soH: '0.5cm', fs: 8, fsH: 8.5, can: ['l', 'c', 'c', 'l', 'c', 'c', 'c', 'c', 'c', 'l', 'l', 'l'] })));
            }
            c._tong = tong + ' dòng sổ (các lần kiểm tra trong kỳ)';
        }
        return h;
    }
    function kv1Xlsx(c) {
        const wb = new ExcelJS.Workbook(), dong = kv1Dong(c);
        kvXlsSheet(wb, 'So kiem tra cu tru', { tieuDe: 'SỔ KIỂM TRA CƯ TRÚ', phu: kvXlsPhu(c, 'KV1'), cols: [12, 14, 22, 12, 16, 34, 16, 20, 11, 14, 12, 7, 9, 18, 8, 8, 24, 12, 18],
            hdr: [[{ t: 'Ngày, tháng, năm kiểm tra', rs: 2 }, { t: 'Hộ gia đình/diện cư trú khác', cs: 5 }, { t: 'Loại hình nơi cư trú', rs: 2 }, { t: 'Thông tin nhân khẩu có thay đổi về cư trú', cs: 9 }, { t: 'Kết quả kiểm tra', rs: 2 }, { t: 'Chủ hộ/người đại diện xác nhận', rs: 2 }, { t: 'Ghi chú', rs: 2 }],
                KV1_TRAI.hdr[1].concat(KV1_PHAI.hdr[1])], so: kvSo(19), rows: dong.map(x => x.L.concat(x.R)) });
        kvXlsCanBo(wb, c, {});
        return { wb, ten: 'KV1_So_kiem_tra_cu_tru_' + kvHomNay() + '.xlsx', dem: dong.length };
    }

    // ===================== KV2 — DANH SÁCH HỘ, NHÂN KHẨU =====================
    const KV2_COT = [3.1, 7.8, 6.2, 4.1, 4, 5.2, 8.1, 4, 4.1, 4.1, 5.6, 6.2, 7.1, 4.7, 10.5, 6.2, 5.6, 3.4];
    const KV2_HDR = [[{ t: 'TT', rs: 2 }, { t: 'Họ và tên', rs: 2 }, { t: 'Quan<br>hệ với<br>chủ hộ/<br>người<br>đại diện', rs: 2 }, { t: 'Ngày,<br>tháng,<br>năm sinh', cs: 2 }, { t: 'Quê<br>quán', rs: 2 }, { t: 'Số định<br>danh cá<br>nhân/căn<br>cước/Số<br>giấy tờ tùy<br>thân khác<br>còn giá trị<br>sử dụng', rs: 2 }, { t: 'Dân<br>tộc', rs: 2 }, { t: 'Quốc<br>tịch', rs: 2 }, { t: 'Tôn<br>giáo', rs: 2 }, { t: 'Nghề<br>nghiệp,<br>nơi làm<br>việc', rs: 2 }, { t: 'Ở đâu<br>đến,<br>ngày<br>đến,<br>mục<br>đích', rs: 2 }, { t: 'Chuyển<br>đi đâu,<br>ngày đi,<br>mục đích', rs: 2 }, { t: 'Thái<br>độ<br>chính<br>trị', rs: 2 }, { t: 'Thực tế sinh<br>sống nhưng<br>không đủ điều<br>kiện đăng<br>ký thường<br>trú, tạm trú,<br>chưa khai báo<br>thông tin cư<br>trú', rs: 2 }, { t: 'Quan hệ<br>xã hội<br>cần chú<br>ý <span style="font-weight:normal">(nếu<br>có)</span>', rs: 2 }, { t: 'Số điện<br>thoại', rs: 2 }, { t: 'Ghi<br>chú', rs: 2 }], [{ t: 'Nam' }, { t: 'Nữ' }]];
    // ---- Bộ lọc hộ dùng chung cho KV2, Phiếu đi địa bàn, Tổng hợp theo tuyến: diện cư trú, số nhà, chẵn/lẻ ----
    const KV_LOC_DIEN = [['', '(Tất cả diện)'], ['Thường trú', 'Thường trú'], ['Tạm trú', 'Tạm trú'], ['NOHN', 'Nơi ở hiện nay (thực tế cư trú, chưa ĐK)'], ['Lưu trú', 'Lưu trú'],
        ['TT+LT', 'Tạm trú và lưu trú'], ['khongCT', 'Thường trú — hộ có người KHÔNG cư trú tại nơi ĐK (theo Nơi ở hiện tại)']];
    // Ô "Số nhà": "1-99, 120-200, 305" → lọc theo SỐ (305 gồm cả 305A, 305/2);
    // địa chỉ cụ thể "384C, 383A/4, 10 B11" → đúng hộ đó (số nhà có chữ/gạch chéo, hoặc số kèm tên tuyến/đường) (v2026.12.19)
    function kvLocSoNha(txt) {
        const so = [], dc = [];
        String(txt || '').split(/[,;\n]+/).map(T).filter(Boolean).forEach(x => {
            const m = /^(\d+)?\s*(?:-|–|đến)\s*(\d+)?$/i.exec(x); if (m && (m[1] || m[2])) { so.push([m[1] ? +m[1] : 0, m[2] ? +m[2] : 1e9]); return; }
            if (/^\d+$/.test(x)) { so.push([+x, +x]); return; }
            const d = /^(?:số nhà|số|sn|nhà số)?\s*(\d+[a-z]?(?:\s*\/\s*\d+[a-z]?)*)\s*(.*)$/i.exec(x);
            if (d) dc.push({ goc: x, so: d[1].replace(/\s+/g, '').toLowerCase(), duong: kvBoKhoa(T(d[2]).replace(/^(đường|duong|đ\.|phố|tuyến|hẻm|hem)\s+/i, '')), gap: 0 });
        });
        if (!so.length && !dc.length) return null;
        const khopDC = ho => {
            if (!dc.length) return false; const sn = typeof ctSoNha === 'function' ? ctSoNha(ho.diaChi) : ''; if (!sn) return false;
            let ok = false;
            dc.forEach(q => {
                if (q.so !== sn) return;
                if (q.duong) { const tu = kvBoKhoa(kvTuyenCua(ho)), a = kvBoKhoa(ho.diaChi), re = new RegExp('(?:^|[^a-z0-9])' + q.duong.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![a-z0-9])'); if (tu !== q.duong && !re.test(a)) return; }
                q.gap++; ok = true;
            });
            return ok;
        };
        return { so: so.length ? n => so.some(([a, b]) => n >= a && n <= b) : null, dc: dc.length ? khopDC : null, dsDC: dc };
    }
    const kvSoNhaCua = ho => { const s = typeof ctSoNha === 'function' ? ctSoNha(ho.diaChi) : (/^\s*(?:số nhà|số|sn)?\s*(\d+)/i.exec(T(ho.diaChi)) || [])[1]; const n = parseInt(String(s || '').split('/')[0], 10); return isNaN(n) ? null : n; };
    function kvLocHo(ds, v, c) {
        if (!v) return ds; const dien = v.locDien || '', soN = kvLocSoNha(v.locSoNha), cl = v.locChanLe || '', tt = v.tinhTrang || '', chT = tt ? ((c && c.ch) || cdCauHinh()) : null;
        if (!dien && !soN && !cl && !tt) return ds;
        let khongSo = 0;
        const kq = ds.filter(ho => {
            const d = T(ho.dienNghiepVu) || 'Thường trú';
            if (dien === 'TT+LT') { if (d !== 'Tạm trú' && d !== 'Lưu trú') return false; }
            else if (dien === 'khongCT') { if (d !== 'Thường trú') return false; const tv = (ho.thanhVien || []).filter(kvConCuTru); if (!tv.some(t => ctKhongCuTruTT(t, ho, (c && c.ch) || cdCauHinh()) !== null)) return false; }
            else if (dien && d !== dien) return false;
            if (tt && !kvLocTinhTrang(ho, tt, chT)) return false;
            if (soN || cl) { const n = kvSoNhaCua(ho); if (n == null) { khongSo++; return false; } if (soN && !((soN.so && soN.so(n)) | (soN.dc && soN.dc(ho)))) return false; if (cl === 'chan' && n % 2) return false; if (cl === 'le' && !(n % 2)) return false; }
            return true;
        });
        const khongThay = soN && soN.dsDC ? soN.dsDC.filter(q => !q.gap).map(q => q.goc) : [];
        if (c) c._locGhi = `lọc: ${kq.length}/${ds.length} hộ` + (khongSo ? ` (${khongSo} hộ không đọc được số nhà bị loại)` : '') + (khongThay.length ? ` — KHÔNG tìm thấy: ${khongThay.join(', ')}` : '');
        return kq;
    }
    const kvLocTruong = () => [F.sel('locDien', 'Diện cư trú', KV_LOC_DIEN, () => ''), F.txt('locSoNha', 'Số nhà (để trống = tất cả). VD: 1-99, 120-200 — hoặc đúng địa chỉ: 384C, 383A/4, 10 B11', () => ''), F.sel('locChanLe', 'Bên đường', [['', 'Cả hai bên'], ['chan', 'Chỉ số chẵn'], ['le', 'Chỉ số lẻ']], () => ''), F.sel('tinhTrang', 'Tình trạng hộ', LOC_TT, () => ''), ...kvLocTruongLuu()];
    function kv2DsHoGoc(v, c) {
        const ds = kvLocHo(kvDsHo(), v, c);
        ds.sort((a, b) => (kvSoO(a) || '~').localeCompare(kvSoO(b) || '~', 'vi', { numeric: true }) || String(a.diaChi || '').localeCompare(String(b.diaChi || ''), 'vi', { numeric: true }));
        return ds;
    }
        // ===================== TUYẾN (đường, hẻm, dãy nhà) THEO KHU VỰC / Ô =====================
    // Mỗi khu vực/Ô có danh mục tuyến riêng (lưu máy chủ "so_cskv" theo phạm vi của cán bộ). Hộ được xếp vào tuyến theo thứ tự:
    // (1) tuyến gán tay ở chi tiết hộ (ho.tuyen); (2) khớp từ khóa trong danh mục (VD B6 không lẫn B60, "/4" khớp 12/4);
    // (3) tự đoán từ địa chỉ (phần sau số nhà, trước dấu phẩy: "15 Nam Cao, KV7…" → Nam Cao; "12/4, KV7" → /4).
    const TUYEN_CHUA = '(Chưa xác định tuyến)';
    const kvBoKhoa = s => boDauTiengViet(T(s)).toLowerCase().replace(/đ/g, 'd').replace(/\s+/g, ' ').trim();
    const kvHoaTen = s => { s = T(s).replace(/\s+/g, ' '); if (/^[a-z]{1,2}\d+[a-z]?$/i.test(s)) return s.toUpperCase(); return s.split(' ').map(w => /^\d/.test(w) || /^[A-ZĐ0-9]{2,}$/.test(w) ? w : w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(' '); };
    function kvDuongTuDiaChi(addr) {
        const s = T(addr); if (!s) return '';
        const phan = s.split(/[,;]/).map(T).filter(Boolean);
        for (let i = 0; i < Math.min(2, phan.length); i++) {
            let p = phan[i].replace(/^(số nhà|số|sn|nhà số)\s*/i, '');
            const so = /^(\d+[a-z]?)((?:\/\d+[a-z]?)*)\s*/i.exec(p);
            let duoi = '';
            if (so) { duoi = so[2]; p = p.slice(so[0].length); }
            p = p.replace(/^(đường|duong|đ\.|phố|tuyến|lộ)\s+/i, '').replace(/\s*(khu dân cư|kdc|khu vực|kv\s*\d|ấp|tổ\s*\d|phường|xã|p\.|q\.).*$/i, '').trim();
            if (/^(khu vực|kv|ấp|tổ|phường|xã|thành phố|tp)\b/i.test(p)) p = '';
            if (p && !/^\d+$/.test(p)) return kvHoaTen(p.replace(/^(hẻm|hem|kiệt|ngõ)\s+/i, m => kvHoaTen(m)));
            if (duoi && i === 0) return '/' + duoi.split('/').filter(Boolean).pop();
            if (so && i === 0) continue;
        }
        return '';
    }
    // Danh mục: mỗi dòng "Tên tuyến" hoặc "Tên tuyến: từ khóa 1, từ khóa 2"
    function kvTuyenDocDm(txt) {
        return String(txt || '').split(/\n+/).map(T).filter(Boolean).map(l => { const i = l.indexOf(':'); const ten = T(i > 0 ? l.slice(0, i) : l); const tu = (i > 0 ? l.slice(i + 1) : ten).split(',').map(T).filter(Boolean); return { ten, tu: tu.length ? tu : [ten] }; }).filter(x => x.ten);
    }
    const kvTuyenDmTxt = () => nho('dmTuyen') || '';
    let kvTuyenRe = null, kvTuyenReKhoa = null;
    function kvTuyenBoKhop() {
        const txt = kvTuyenDmTxt(); if (kvTuyenReKhoa === txt && kvTuyenRe) return kvTuyenRe;
        const ds = []; kvTuyenDocDm(txt).forEach((t, thu) => t.tu.forEach(k => {
            const kk = kvBoKhoa(k).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); if (!kk) return;
            ds.push({ ten: t.ten, thu, dai: kk.length, re: new RegExp((kk[0] === '\\/' || kk[0] === '/' ? '(?:^|[^a-z0-9/]|\\d)' : '(?:^|[^a-z0-9])') + kk + '(?![a-z0-9])') });
        }));
        ds.sort((a, b) => b.dai - a.dai); kvTuyenRe = ds; kvTuyenReKhoa = txt; return ds;
    }
    function kvTuyenCua(ho) {
        if (T(ho.tuyen)) return T(ho.tuyen);
        const a = kvBoKhoa(T(ho.diaChi).split(/,\s*(khu vực|kv\s*\d|phường|xã)/i)[0] || ho.diaChi);
        const k = kvTuyenBoKhop().find(x => x.re.test(a)); if (k) return k.ten;
        return kvDuongTuDiaChi(ho.diaChi) || TUYEN_CHUA;
    }
    function kvTuyenThu() { const m = {}; kvTuyenDocDm(kvTuyenDmTxt()).forEach((t, i) => { m[t.ten] = i; }); return m; }
    const kvSoSanhTuyen = (thu => (a, b) => (a === TUYEN_CHUA) - (b === TUYEN_CHUA) || ((thu[a] ?? 999) - (thu[b] ?? 999)) || a.localeCompare(b, 'vi', { numeric: true }));
    // số nhà để sắp xếp: [số chính, chữ, các số sau gạch chéo]
    function kvSoNha(addr) { const m = /^(?:số nhà|số|sn)?\s*(\d+)([a-z]?)((?:\/\d+)*)/i.exec(T(addr)); return m ? { n: +m[1], c: m[2].toLowerCase(), x: m[3], chan: +m[1] % 2 === 0 } : null; }
    function kvSoSanhNha(chanLe) {
        return (a, b) => {
            const x = kvSoNha(a.diaChi), y = kvSoNha(b.diaChi);
            if (!x || !y) return (!x) - (!y) || String(a.diaChi || '').localeCompare(String(b.diaChi || ''), 'vi', { numeric: true });
            if (chanLe && x.chan !== y.chan) return x.chan ? -1 : 1;
            return x.n - y.n || x.c.localeCompare(y.c) || x.x.localeCompare(y.x, 'vi', { numeric: true }) || String(a.chuHo || '').localeCompare(String(b.chuHo || ''), 'vi');
        };
    }
    // Bộ lọc tự chọn: "B6-B10, Nam Cao, /4" (khoảng theo cùng tiền tố chữ)
    function kvTuyenLoc(txt) {
        const tap = new Set(), khoang = [];
        String(txt || '').split(/[,;\n]+/).map(T).filter(Boolean).forEach(x => {
            const m = /^([^\d\-–]*?)\s*(\d+)\s*[-–]\s*\1?\s*(\d+)$/i.exec(x);
            if (m) khoang.push({ tien: kvBoKhoa(m[1]), a: Math.min(+m[2], +m[3]), b: Math.max(+m[2], +m[3]) }); else tap.add(kvBoKhoa(x));
        });
        if (!tap.size && !khoang.length) return null;
        return ten => { const k = kvBoKhoa(ten); if (tap.has(k)) return true; const m = /^(.*?)\s*(\d+)$/.exec(k); return !!m && khoang.some(r => r.tien === T(m[1]) && +m[2] >= r.a && +m[2] <= r.b); };
    }
    // Nhóm hộ theo tuyến (hoặc Ô); trả [{ten, ds:[ho]}] đã sắp xếp
    function kvNhomHo(ds, theo, chanLe) {
        const g = {}, key = ho => theo === 'o' ? (kvSoO(ho) || '(Chưa gắn Ô)') : kvTuyenCua(ho);
        ds.forEach(ho => { const k = key(ho); (g[k] = g[k] || []).push(ho); });
        const thu = kvTuyenThu();
        return Object.keys(g).sort(theo === 'o' ? ((a, b) => a.localeCompare(b, 'vi', { numeric: true })) : kvSoSanhTuyen(thu)).map(ten => ({ ten, ds: g[ten].sort(kvSoSanhNha(chanLe)) }));
    }
    // Lập danh mục gợi ý từ địa chỉ các hộ trong phạm vi (giữ nguyên các dòng đã có)
    window.kvTuyenLapDm = function () {
        const o = document.getElementById('kvf_dmTuyen'); if (!o) return;
        const cu = kvTuyenDocDm(o.value), daCo = new Set(cu.map(x => kvBoKhoa(x.ten))), dem = {};
        kvDsHo().forEach(ho => { const t = T(ho.tuyen) || kvDuongTuDiaChi(ho.diaChi); if (t) dem[t] = (dem[t] || 0) + 1; });
        const moi = Object.keys(dem).filter(t => !daCo.has(kvBoKhoa(t))).sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
        o.value = cu.map(x => x.ten + (x.tu.length === 1 && x.tu[0] === x.ten ? '' : ': ' + x.tu.join(', '))).concat(moi).join('\n');
        alert('Đã thêm ' + moi.length + ' tuyến tìm thấy trong địa chỉ (' + Object.keys(dem).length + ' tuyến). Sắp xếp lại thứ tự dòng theo ý anh/chị (thứ tự này dùng cho KV2, phiếu đi địa bàn), gộp tên viết khác nhau bằng dấu hai chấm, VD:\nNam Cao: Nam Cao, Đường Nam Cao\nrồi bấm “💾 Lưu danh mục tuyến”.');
        if (typeof kvVePreview === 'function') kvVePreview();
    };
    window.kvTuyenLuuDm = async function () {
        const o = document.getElementById('kvf_dmTuyen'); if (!o) return;
        ghiNho('dmTuyen', kvTuyenDocDm(o.value).map(x => x.ten + (x.tu.length === 1 && x.tu[0] === x.ten ? '' : ': ' + x.tu.join(', '))).join('\n'));
        try { await kvSoLuu(); } catch (e) { }
        kvTuyenRe = null; const pv = kvSoPhamVi(); alert('✅ Đã lưu danh mục tuyến cho ' + ([pv.khuVuc, pv.o ? 'Ô ' + pv.o : ''].filter(Boolean).join(' – ') || 'phường') + (kvSoCS.mayChu ? ' (máy chủ — cán bộ cùng địa bàn dùng chung).' : ' (trên máy này).'));
        try { ctTuyenDatalist(); } catch (e) { }
        if (typeof kvVePreview === 'function') kvVePreview();
    };
    // Danh sách tuyến cho ô "Tuyến" trong chi tiết hộ
    function ctTuyenDatalist() {
        let dl = document.getElementById('dmTuyenDs'); if (!dl) { dl = document.createElement('datalist'); dl.id = 'dmTuyenDs'; document.body.appendChild(dl); }
        dl.innerHTML = kvTuyenDocDm(kvTuyenDmTxt()).map(x => `<option value="${E(x.ten)}">`).join('');
    }
    window.kvTuyenCua = ho => { try { return kvTuyenCua(ho); } catch (e) { return ''; } };
    window.kvTuyenGoiY = ho => { try { ctTuyenDatalist(); const x = Object.assign({}, ho, { tuyen: '' }); return kvTuyenCua(x); } catch (e) { return ''; } };
    window.kvTuyenNapDm = async () => { try { await kvSoTai(); ctTuyenDatalist(); } catch (e) { } };

    // ---------- Tổng hợp theo tuyến ----------
    function kvTuyenSoLieu(c) {
        const v = c.v, loc = kvTuyenLoc(v.chonTuyen), hom = new Date(), h0 = new Date(hom.getFullYear(), hom.getMonth(), hom.getDate());
        const nhom = kvNhomHo(kvLocHo(kvDsHo(), v, c), v.tachTheo === 'o' ? 'o' : 'tuyen', !!v.chanLe).filter(g => !loc || loc(g.ten));
        return nhom.map(g => {
            const r = { ten: g.ten, ds: g.ds, ho: g.ds.length, nk: 0, nu: 0, tt: 0, sapHet: 0, quaHan: 0, nohn: 0, dt: 0, chuaKT: 0, ktCuoi: '' };
            g.ds.forEach(ho => {
                const tv = (ho.thanhVien || []).filter(kvConCuTru); r.nk += tv.length; r.nu += tv.filter(kvNu).length;
                const d = T(ho.dienNghiepVu) || 'Thường trú'; if (d === 'Tạm trú' || d === 'Lưu trú') r.tt++; if (d === 'NOHN') r.nohn++;
                if (d === 'Tạm trú') { const het = kvDate(ho.ngayHetHan); if (het) { const con = Math.round((het - h0) / 864e5); if (con < 0) r.quaHan++; else if (con <= 15) r.sapHet++; } }
                r.dt += tv.filter(t => kvLaDoiTuong(t)).length;
                const kt = ho.ngayKiemTraGanNhat; if (!kt || (h0 - new Date(kt)) > 90 * 864e5) r.chuaKT++; if (kt && String(kt) > r.ktCuoi) r.ktCuoi = String(kt);
            });
            return r;
        });
    }
    function kvTuyenHtml(c, xem) {
        const R = kvTuyenSoLieu(c), v = c.v, theo = v.tachTheo === 'o' ? 'Ô' : 'tuyến';
        let h = kvTab([{ w: 9, a: 'c', h: (c.tinh ? 'CÔNG AN ' + E(c.tinh.toUpperCase()) : '') }, { w: 16.7, a: 'r', h: '<i>' + E(c.ch.diaDanh || '') + ', ngày ' + kvNgay(kvHomNay()) + '</i>' }], { fs: 12 }) + kvTab([{ w: 9, a: 'c', h: '<b>' + (c.xa ? 'CÔNG AN ' + E(c.xa.toUpperCase()) : '') + '</b>' }], { fs: 12 }) + kvGiua(`<b style="font-size:14pt">BẢNG TỔNG HỢP HỘ, NHÂN KHẨU THEO ${theo.toUpperCase()}</b>`, { m: '10pt 0 0 0' }) + kvGiua(`<i>Địa bàn: ${E(v.diaBan)} — tính đến ngày ${kvNgay(kvHomNay())}</i>`, { m: '0 0 6pt 0' });
        const tong = k => R.reduce((s, r) => s + r[k], 0);
        const rows = R.map((r, i) => [i + 1, E(r.ten), r.ho, r.nk, r.nu, r.tt, r.nohn, r.sapHet || '', r.quaHan || '', r.dt || '', r.chuaKT || '', r.ktCuoi ? kvNgay(r.ktCuoi) : '']);
        rows.push(['', '<b>Tổng cộng</b>', '<b>' + tong('ho') + '</b>', '<b>' + tong('nk') + '</b>', tong('nu'), tong('tt'), tong('nohn'), tong('sapHet') || '', tong('quaHan') || '', tong('dt') || '', tong('chuaKT') || '', '']);
        h += kvBang({ cols: [4, 17, 6.5, 7, 6.5, 8, 7, 8.5, 8, 8, 9.5, 10], hdr: [[{ t: 'TT' }, { t: theo === 'Ô' ? 'Ô' : 'Tuyến' }, { t: 'Số hộ' }, { t: 'Nhân khẩu' }, { t: 'Nữ' }, { t: 'Hộ tạm trú, lưu trú' }, { t: 'Hộ NOHN' }, { t: 'Tạm trú hết hạn ≤15 ngày' }, { t: 'Tạm trú quá hạn' }, { t: 'Người là đối tượng KV3' }, { t: 'Hộ chưa kiểm tra >90 ngày' }, { t: 'Lần kiểm tra gần nhất' }]],
            so: kvSo(12), rows, h: '0.6cm', fs: 10.5, fsH: 10, can: ['c', 'l', 'c', 'c', 'c', 'c', 'c', 'c', 'c', 'c', 'c', 'c'] });
        h += kvP('<i>Tuyến xác định theo: tuyến gán tay ở chi tiết hộ → từ khóa trong danh mục tuyến → tự đọc từ địa chỉ. Người đã chết, đã xóa khẩu, đã chuyển đi không tính.</i>', { fs: 10, m: '4pt 0 0 0' });
        h += kvTab([{ w: 16 }, { w: 9.7, a: 'c', h: '<b>CÁN BỘ LẬP BẢNG</b>' }], { m: '8pt 0 0 0', kn: true }) + kvP('&nbsp;', { m: '30pt 0 0 0' }) + kvTab([{ w: 16 }, { w: 9.7, a: 'c', h: T(c.ch.canBoTen) ? '<b>' + E(c.ch.canBoTen) + '</b>' : '' }]);
        c._tong = R.length + ' ' + theo + ', ' + tong('ho') + ' hộ, ' + tong('nk') + ' nhân khẩu';
        return h;
    }
    function kvTuyenXlsx(c) {
        const R = kvTuyenSoLieu(c), wb = new ExcelJS.Workbook();
        kvXlsSheet(wb, 'Tong hop theo tuyen', { tieuDe: 'BẢNG TỔNG HỢP HỘ, NHÂN KHẨU THEO TUYẾN', phu: kvXlsPhu(c, 'KV2'), cols: [5, 22, 8, 10, 8, 12, 10, 14, 12, 14, 14, 14],
            hdr: [['TT', 'Tuyến', 'Số hộ', 'Nhân khẩu', 'Nữ', 'Hộ tạm trú, lưu trú', 'Hộ NOHN', 'Tạm trú hết hạn ≤15 ngày', 'Tạm trú quá hạn', 'Đối tượng KV3', 'Hộ chưa KT >90 ngày', 'Lần KT gần nhất'].map(t => ({ t }))], so: kvSo(12),
            rows: R.map((r, i) => [i + 1, r.ten, r.ho, r.nk, r.nu, r.tt, r.nohn, r.sapHet, r.quaHan, r.dt, r.chuaKT, r.ktCuoi ? kvNgay(r.ktCuoi) : '']) });
        return { wb, ten: 'Tong_hop_theo_tuyen_' + kvHomNay() + '.xlsx', dem: R.length + ' tuyến' };
    }
    // ---------- Phiếu đi địa bàn theo tuyến (A4 ngang, in mang theo hoặc mở trên điện thoại) ----------
    function kvPdbHtml(c, xem) {
        const v = c.v, R = kvTuyenSoLieu(c), hom = new Date(), h0 = new Date(hom.getFullYear(), hom.getMonth(), hom.getDate()); let h = '', dau = true;
        R.forEach(g => {
            if (!dau) h += NGAT; dau = false;
            h += kvTab([{ w: 12, h: '<b>' + E(c.xa ? 'CÔNG AN ' + c.xa.toUpperCase() : '') + '</b>' }, { w: 13.7, a: 'r', h: '<i>Ngày đi: ....../....../' + hom.getFullYear() + '</i>' }], { fs: 11 });
            h += kvGiua(`<b style="font-size:14pt">PHIẾU ĐI ĐỊA BÀN — ${E((v.tachTheo === 'o' ? '' : 'TUYẾN ') + g.ten.toUpperCase())}</b>`, { m: '4pt 0 0 0' });
            h += kvGiua(`<i>${E(v.diaBan)} · ${g.ho} hộ, ${g.nk} nhân khẩu${g.sapHet + g.quaHan ? ' · ' + (g.sapHet + g.quaHan) + ' hộ tạm trú sắp/đã hết hạn' : ''}${g.dt ? ' · ' + g.dt + ' đối tượng' : ''}</i>`, { m: '0 0 4pt 0', fs: 11 });
            const rows = (xem ? g.ds.slice(0, 15) : g.ds).map((ho, i) => {
                const tv = (ho.thanhVien || []).filter(kvConCuTru), d = T(ho.dienNghiepVu) || 'Thường trú', het = kvDate(ho.ngayHetHan);
                const canh = []; if (d === 'Tạm trú' && het) { const con = Math.round((het - h0) / 864e5); if (con < 0) canh.push('Tạm trú quá hạn'); else if (con <= 15) canh.push('Hết hạn ' + kvNgay(ho.ngayHetHan)); }
                const dt = tv.filter(t => kvLaDoiTuong(t)); if (dt.length) canh.push('Đối tượng: ' + dt.map(t => T(t.hoTen)).join(', '));
                return [i + 1, E(T(ho.diaChi).split(',')[0]), E(T(ho.chuHo) || T(kvChuHo(ho).hoTen)), E(kvDienCT(ho)), tv.length, ho.ngayKiemTraGanNhat ? kvNgay(ho.ngayKiemTraGanNhat) : '<i>chưa</i>', E(canh.join('; ')), '☐', ''];
            });
            h += kvBang({ cols: [4, 14, 17, 9, 5, 9, 17, 4, 21], hdr: [[{ t: 'TT' }, { t: 'Số nhà' }, { t: 'Chủ hộ' }, { t: 'Diện' }, { t: 'Số NK' }, { t: 'Kiểm tra gần nhất' }, { t: 'Lưu ý' }, { t: 'Đã KT' }, { t: 'Biến động, ghi chú khi kiểm tra' }]], rows, h: '0.62cm', fs: 10, fsH: 10, can: ['c', 'l', 'l', 'c', 'c', 'c', 'l', 'c', 'l'] });
        });
        c._tong = R.length + ' tuyến, ' + R.reduce((s, r) => s + r.ho, 0) + ' hộ';
        return h || kvP('<i>Không có hộ nào khớp bộ lọc tuyến.</i>');
    }
    // ---------- KV2: mỗi tuyến một file Word trong .zip ----------
    window.kvKV2TheoTuyen = async function () {
        const v = kvDocV(); const loc = kvTuyenLoc(v.chonTuyen), nhom = kvNhomHo(kv2DsHoGoc(v), v.tachTheo === 'o' ? 'o' : 'tuyen', v.chanLe).filter(g => !loc || loc(g.ten));
        if (!nhom.length) return alert('Không có tuyến nào khớp bộ lọc.');
        if (!confirm('Tạo ' + nhom.length + ' file KV2 (mỗi ' + (v.tachTheo === 'o' ? 'Ô' : 'tuyến') + ' một file), nén chung một file .zip?')) return;
        const tt = document.getElementById('kvTrangThai'), files = [], che = !!(document.getElementById('kvChe') || {}).checked;
        for (let i = 0; i < nhom.length; i++) {
            if (tt) tt.textContent = 'Đang tạo ' + (i + 1) + '/' + nhom.length + ': ' + nhom[i].ten + '…';
            const vv = Object.assign({}, v, { chonTuyen: '', _chiNhom: nhom[i].ten, tachTheo: v.tachTheo === 'o' ? 'o' : 'tuyen', trangNgan: false, diaBan: T(v.diaBan) + ' — ' + (v.tachTheo === 'o' ? '' : 'Tuyến ') + nhom[i].ten });
            const r = await kvTaoDocx('KV2', vv, che); files.push({ ten: 'KV2_' + String(i + 1).padStart(2, '0') + '_' + kvTenTep(nhom[i].ten || 'chua_ro') + '.docx', du: r.du });
        }
        const blob = kvZip(files), url = URL.createObjectURL(blob), a = document.createElement('a'); a.href = url; a.download = 'KV2_theo_tuyen_' + kvHomNay() + '.zip'; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 4000);
        try { ghiNhatKy('Xuất Word mẫu KV2 theo tuyến', nhom.length + ' file' + (che ? ' (che số)' : '')); } catch (e) { }
        if (tt) tt.textContent = '✅ Đã tải ' + nhom.length + ' file KV2.';
    };

    // KV2: lọc theo tuyến tự chọn (VD "B6-B10, Nam Cao, /4") và/hoặc tách theo tuyến / Ô. Trả danh sách hộ đã xếp; c._nhom = [{ten, tu, den}] vị trí từng nhóm
    function kv2DsHo(c) {
        const v = c.v, theo = v.tachTheo || '', loc = kvTuyenLoc(v.chonTuyen);
        if (!theo && !loc && !v._chiNhom) { c._nhom = null; return kv2DsHoGoc(v, c); }
        let nhom = kvNhomHo(kv2DsHoGoc(v, c), theo === 'o' ? 'o' : 'tuyen', !!v.chanLe);
        if (loc) nhom = nhom.filter(g => loc(g.ten));
        if (v._chiNhom) nhom = nhom.filter(g => g.ten === v._chiNhom);
        const ds = []; c._nhom = theo ? nhom.map(g => { const x = { ten: g.ten, tu: ds.length, n: g.ds.length }; ds.push(...g.ds); return x; }) : null;
        if (!theo) nhom.forEach(g => ds.push(...g.ds));
        return ds;
    }
    function kv2Nguoi(c, ho) {
        const nohn = ho.dienNghiepVu === 'NOHN', tamTru = ['Tạm trú', 'Lưu trú'].includes(ho.dienNghiepVu);
        let tv = (ho.thanhVien || []).slice();
        if (c.v.boGiam) tv = tv.filter(kvConCuTru);
        if (!tv.length) tv = [{ hoTen: ho.chuHo, quanHe: 'Chủ hộ' }];
        const dtHo = c.v.dtQHXH === false ? [] : tv.map(t => kvLaDoiTuong(t)).map((d, i) => d ? { i, d } : null).filter(Boolean);
        return tv.map((t, i) => {
            const qh = dtHo.filter(x => x.i !== i).map(x => 'Trong hộ có ' + T(x.d.hoTen) + (T(tv[x.i].quanHe) ? ' (' + T(tv[x.i].quanHe).toLowerCase() + ')' : '') + ' là đối tượng quản lý').join('; ');
            const tt = T(t.trangThaiBienDong), di = (tt === 'Chuyển đi/Bán nhà' || tt === 'Ở nước ngoài') ? [T(t.ghiChuBienDong) || tt, kvNgay(t.ngayBienDong)].filter(Boolean).join(', ') : '';
            const gc = (tt === 'Đã chết' || tt === 'Đã xóa khẩu') ? [tt, kvNgay(t.ngayBienDong)].filter(Boolean).join(' ') : (i === 0 && T(ho.ghiChu) && c.v.ghiChuHo ? T(ho.ghiChu) : '');
            return [String(i + 1), T(t.hoTen), T(t.quanHe), kvNam(t) ? kvNgay(t.ngaySinh) : '', kvNu(t) ? kvNgay(t.ngaySinh) : '', T(t.queQuan), T(t.cccd), T(t.danToc) || 'Kinh', T(t.quocTich) || 'Việt Nam', T(t.tonGiao) || 'Không',
                T(t.ngheNghiep), tamTru && T(ho.diaChiThuongTruGoc) && i === 0 ? 'Từ ' + T(ho.diaChiThuongTruGoc) : '', di, '', nohn ? 'x' : '', qh, T(t.sdt), gc];
        });
    }
    // nhân khẩu có hồ sơ đối tượng KV3 (khớp số định danh, hoặc họ tên + năm sinh)
    function kvLaDoiTuong(tv) {
        const ds = typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : [], cc = T(tv.cccd), ten = T(tv.hoTen).toLowerCase(), nam = kvTach(tv.ngaySinh).y;
        return ds.find(d => !(d.cd && d.cd.ketThuc) && ((cc && T(d.soDinhDanh) === cc) || (!cc && ten && T(d.hoTen).toLowerCase() === ten && nam && kvTach(d.sinhNgay).y === nam))) || null;
    }
    const kv2DongHo = ho => kvTab([{ w: 9.5, h: '<b>Hộ gia đình/diện cư trú khác:</b>' + E(kvLoaiHo(ho) === 'Hộ gia đình' ? 'Hộ gia đình' : T(ho.loaiHinhNoiO)), ld: true }, { w: 5.6, h: ' <b>Số hồ sơ cư trú</b> ' + E(T(ho.hsct)), ld: true }, { w: 10.6, h: ' <b>Địa chỉ cư trú</b> ' + E(T(ho.diaChi)), ld: true }], { fs: 11, m: '0 0 4pt 0' });
    function kv2Html(c, xem) {
        const v = c.v, bo = kvPhan(v), N = 17, moiTrang = v.moiHoMotTrang !== false; let h = '', coTrang = false;
        const them = s => { if (coTrang) h += NGAT; h += s; coTrang = true; };
        let ds = kv2DsHo(c); const tong = ds.length; let soNguoi = 0;
        // đánh số trang trước để ghi vào mục lục
        const nhom = c._nhom, ngan = nhom && v.trangNgan !== false && moiTrang, dauNhom = {}; if (nhom) nhom.forEach(g => { dauNhom[g.tu] = g; });
        let trang = 1; const trangCuaHo = ds.map((ho, i) => { if (ngan && dauNhom[i]) trang++; const n = kv2Nguoi(c, ho).length; soNguoi += n; const t = trang; trang += moiTrang ? Math.max(1, Math.ceil(n / N)) : 0; return moiTrang ? String(t) : ''; });
        if (bo.bia) them(kvBia(c, { ma: 'KV2', tieuDe: ['DANH SÁCH HỘ, NHÂN KHẨU'], diaBan: true, duoi: [['QUYỂN SỐ:', v.quyenSo], ['THỜI GIAN LẬP:', v.thoiGianLap]] }));
        if (bo.canbo) them(kvTrangCanBo(c, { hoTen: 'Họ và tên cán bộ quản lý' }));
        if (bo.mucluc) {
            const ml = []; let tt = 0;
            ds.forEach((ho, i) => { if (nhom && dauNhom[i]) { tt = 0; ml.push(['', '▸ ' + dauNhom[i].ten.toUpperCase() + ' – ' + dauNhom[i].n + ' hộ', '', ngan ? String(+trangCuaHo[i] - 1) : '']); } tt++; ml.push([String(nhom ? tt : i + 1), T(ho.chuHo) || T(kvChuHo(ho).hoTen), kvLoaiHo(ho) + ' – ' + kvDienCT(ho), trangCuaHo[i]]); });
            them(kvMucLuc(c, xem ? ml.slice(0, 42) : ml, { n: 21, h: '0.65cm', cols: [5.2, 22.2, 15.9, 7, 4.9, 22.1, 16, 6.7], so: ['(1)', '(2)', '(3)', '(4)', '(1)', '(2)', '(3)', '(4)'],
                hdr: [{ t: 'TT' }, { t: 'Họ và tên<br>chủ hộ/người đại diện' }, { t: 'Hộ gia đình/<br>diện cư trú khác' }, { t: 'Trang' }, { t: 'TT' }, { t: 'Họ và tên chủ hộ/<br>người đại diện' }, { t: 'Loại hộ' }, { t: 'Trang' }] }));
        }
        if (bo.noidung) {
            if (xem) ds = ds.slice(0, 3);
            ds.forEach((ho, k) => {
                if (ngan && dauNhom[k]) { const g = dauNhom[k], nk = ds.slice(g.tu, g.tu + g.n).reduce((s, x) => s + kv2Nguoi(c, x).length, 0); them(kvGiua(`<b style="font-size:30pt">${E((v.tachTheo === 'o' ? '' : 'TUYẾN ') + g.ten.toUpperCase())}</b>`, { m: '170pt 0 0 0' }) + kvGiua(`<span style="font-size:16pt">${g.n} hộ, ${nk} nhân khẩu</span>`, { m: '12pt 0 0 0' }) + kvGiua(`<i style="font-size:14pt">${E(v.diaBan)}</i>`, { m: '8pt 0 0 0' })); }
                const ng = kv2Nguoi(c, ho), parts = moiTrang ? Math.max(1, Math.ceil(ng.length / N)) : 1;
                for (let p = 0; p < parts; p++) {
                    const rows = moiTrang ? ng.slice(p * N, p * N + N) : ng; if (moiTrang) while (rows.length < N) rows.push(new Array(18).fill(''));
                    const bang = kv2DongHo(ho) + kvBang({ cols: KV2_COT, hdr: KV2_HDR, so: kvSo(18), rows: rows.map(r => r.map(E)), h: '0.6cm', fs: 8.5, fsH: 9, cham: true, can: ['c', 'l', 'l', 'c', 'c', 'l', 'c', 'c', 'c', 'c', 'l', 'l', 'l', 'l', 'c', 'l', 'c', 'l'] });
                    if (moiTrang || k === 0) them(bang); else h += kvP('&nbsp;', { fs: 6 }) + bang;
                }
            });
        }
        c._tong = tong + ' hộ, ' + soNguoi + ' nhân khẩu' + (c._locGhi ? ' — ' + c._locGhi : '');
        return h;
    }
    function kv2Xlsx(c) {
        const wb = new ExcelJS.Workbook(), ds = kv2DsHo(c), rows = []; let tongNguoi = 0;
        ds.forEach(ho => { rows.push({ gop: 'Hộ gia đình/diện cư trú khác: ' + (kvLoaiHo(ho) === 'Hộ gia đình' ? 'Hộ gia đình' : T(ho.loaiHinhNoiO)) + '     Số hồ sơ cư trú: ' + T(ho.hsct) + '     Địa chỉ cư trú: ' + T(ho.diaChi) + (kvSoO(ho) ? '     (' + kvSoO(ho) + ')' : '') }); kv2Nguoi(c, ho).forEach(r => { rows.push(r); tongNguoi++; }); });
        kvXlsSheet(wb, 'Danh sach ho, nhan khau', { tieuDe: 'DANH SÁCH HỘ, NHÂN KHẨU', phu: kvXlsPhu(c, 'KV2'), cols: [5, 24, 14, 11, 11, 18, 16, 8, 10, 10, 20, 20, 20, 10, 18, 16, 13, 18], hdr: KV2_HDR, so: kvSo(18), rows });
        if (c._nhom) { const dung = new Set(); c._nhom.forEach(g => { let t = kvTenTep(g.ten).slice(0, 26) || 'Chua_ro', k = t, n = 2; while (dung.has(k)) k = t + '_' + n++; dung.add(k); const r2 = []; ds.slice(g.tu, g.tu + g.n).forEach(ho => { r2.push({ gop: 'Hộ gia đình/diện cư trú khác: ' + (kvLoaiHo(ho) === 'Hộ gia đình' ? 'Hộ gia đình' : T(ho.loaiHinhNoiO)) + '     Số hồ sơ cư trú: ' + T(ho.hsct) + '     Địa chỉ cư trú: ' + T(ho.diaChi) }); kv2Nguoi(c, ho).forEach(r => r2.push(r)); }); kvXlsSheet(wb, k, { tieuDe: 'DANH SÁCH HỘ, NHÂN KHẨU — ' + (c.v.tachTheo === 'o' ? '' : 'TUYẾN ') + g.ten.toUpperCase(), phu: kvXlsPhu(c, 'KV2'), cols: [5, 24, 14, 11, 11, 18, 16, 8, 10, 10, 20, 20, 20, 10, 18, 16, 13, 18], hdr: KV2_HDR, so: kvSo(18), rows: r2 }); }); }
        kvXlsSheet(wb, 'Muc luc', { tieuDe: 'MỤC LỤC', phu: kvXlsPhu(c, 'KV2'), cols: [6, 32, 30, 12], hdr: [[{ t: 'TT' }, { t: 'Họ và tên chủ hộ/người đại diện' }, { t: 'Hộ gia đình/diện cư trú khác' }, { t: 'Trang' }]], so: kvSo(4), rows: ds.map((ho, i) => [i + 1, T(ho.chuHo) || T(kvChuHo(ho).hoTen), kvLoaiHo(ho) + ' – ' + kvDienCT(ho), '']) });
        kvXlsCanBo(wb, c, { hoTen: 'Họ và tên cán bộ quản lý' });
        return { wb, ten: 'KV2_Danh_sach_ho_nhan_khau_' + kvHomNay() + '.xlsx', dem: ds.length + ' hộ, ' + tongNguoi + ' nhân khẩu' };
    }


    // ===================== THÂN NHÂN TỪ DỮ LIỆU HỘ (cha, mẹ, vợ/chồng) — dùng cho KV3, KV6, KV7, CT10, Thông báo di chuyển =====================
    // Thứ tự lấy: (1) trường đã nhập của hồ sơ đối tượng; (2) trường cha/mẹ/vợ chồng của nhân khẩu trong hộ (nhập từ file);
    // (3) cột chưa ghép trong "Thông tin khác" của nhân khẩu (VD "Họ và tên cha"); (4) suy từ quan hệ với chủ hộ (con của chủ hộ → chủ hộ và vợ/chồng chủ hộ).
    const kvKhoaCot = k => boDauTiengViet(String(k || '')).toLowerCase().replace(/[^a-z0-9]+/g, '');
    const KV_LOAI_TRU_COT = /(cccd|cmnd|ddcn|dinhdanh|sdt|dienthoai|quoctich|namsinh|ngaysinh|diachi|noio|noithuong|nghe|dantoc|tongiao|ngaycap|noicap|honnhan)/;
    function kvTTThem(tv, reTen, reSo) {
        const o = tv && tv.thongTinThem; const kq = { ten: '', so: '' }; if (!o || typeof o !== 'object') return kq;
        Object.keys(o).forEach(k => { const n = kvKhoaCot(k), v = T(o[k]); if (!v) return; if (!kq.ten && reTen.test(n) && !KV_LOAI_TRU_COT.test(n)) kq.ten = v; if (!kq.so && reSo.test(n)) kq.so = v; });
        return kq;
    }
    const kvQH = x => boDauTiengViet(T(x && x.quanHe)).toLowerCase();
    const kvLaChuHo = x => /chu ho/.test(kvQH(x));
    function kvThanNhan(ho, tv) {
        const r = { cha: T(tv.hoTenCha), soCha: T(tv.cccdCha), me: T(tv.hoTenMe), soMe: T(tv.cccdMe), vc: T(tv.hoTenVoChong), soVc: T(tv.cccdVoChong), suy: [] };
        const a = kvTTThem(tv, /(^|ten|cua)(cha|bo)$/, /(cccd|cmnd|ddcn|dinhdanh)(cua)?(cha|bo)$/), b = kvTTThem(tv, /(^|ten|cua)(me|ma)$/, /(cccd|cmnd|ddcn|dinhdanh)(cua)?me$/), v = kvTTThem(tv, /(^|ten|cua)(vochong|vkck|vohoacchong)$/, /(cccd|cmnd|ddcn|dinhdanh)(cua)?(vochong|vkck)$/);
        if (!r.cha) r.cha = a.ten; if (!r.soCha) r.soCha = a.so; if (!r.me) r.me = b.ten; if (!r.soMe) r.soMe = b.so; if (!r.vc) r.vc = v.ten; if (!r.soVc) r.soVc = v.so;
        const ds = ((ho && ho.thanhVien) || []).filter(x => x !== tv && T(x.hoTen)), q = kvQH(tv), giay = x => [T(x.cccd), T(x.sdt)].filter(Boolean).join(' / ');
        const dat = (k, x, nhan) => { if (!x || r[k]) return; r[k] = T(x.hoTen); (r.suyK = r.suyK || []).push(k); const ks = k === 'cha' ? 'soCha' : k === 'me' ? 'soMe' : 'soVc'; if (!r[ks]) r[ks] = giay(x); r.suy.push(nhan); };
        const chu = ds.find(kvLaChuHo), vcChu = ds.find(x => /^(vo|chong)\b/.test(kvQH(x)));
        if (/^con\b/.test(q) && !/(dau|re|nuoi|rieng)/.test(q) && chu) {   // con (đẻ) của chủ hộ
            if (kvNam(chu)) { dat('cha', chu, 'cha = chủ hộ'); if (vcChu && kvNu(vcChu)) dat('me', vcChu, 'mẹ = vợ chủ hộ'); }
            else if (kvNu(chu)) { dat('me', chu, 'mẹ = chủ hộ'); if (vcChu && kvNam(vcChu)) dat('cha', vcChu, 'cha = chồng chủ hộ'); }
        }
        if (kvLaChuHo(tv) || !q) {
            dat('cha', ds.find(x => /^(cha|bo|ba)\b/.test(kvQH(x)) && !/(chong|vo|duong|nuoi)/.test(kvQH(x))), 'cha trong hộ');
            dat('me', ds.find(x => /^(me|ma)\b/.test(kvQH(x)) && !/(chong|vo|ke|nuoi)/.test(kvQH(x))), 'mẹ trong hộ');
            dat('vc', vcChu, 'vợ/chồng trong hộ');
        }
        if (/^(vo|chong)\b/.test(q) && chu) dat('vc', chu, 'vợ/chồng = chủ hộ');
        return r;
    }
    // Tìm hộ và nhân khẩu ứng với hồ sơ đối tượng (theo hoId/CCCD/họ tên + năm sinh)
    // (v2026.12.37) KV3 mục 19 “Các thay đổi khác” — các thay đổi đã có trong dữ liệu (TT 89/2025: chuyển đi, chuyển đến, chết,
    // chấp hành án, đưa vào/ra diện, thay đổi tên gọi, giới tính, số định danh, nơi thường trú, tạm trú, nơi ở thực tế, tôn giáo, học vấn, nghề nghiệp…)
    function kv3ThayDoi(d) {
        const ds = [], nd = x => { const t = kvDate(x); return t ? kvNgay(x) : ''; };
        (Array.isArray(d.lichSuDien) ? d.lichSuDien : []).forEach(x => { if (T(x.tu) && T(x.den) && T(x.tu) !== T(x.den)) ds.push([x.luc, 'Chuyển diện quản lý: ' + T(x.tu) + ' → ' + T(x.den)]); });
        (Array.isArray(d.lichSuThayDoi) ? d.lichSuThayDoi : []).forEach(x => { if (T(x.nd)) ds.push([x.luc, T(x.nd)]); });
        try { const x = kvHoCuaDT(d); if (x && x.tv && T(x.tv.trangThaiBienDong) && x.tv.trangThaiBienDong !== 'Đang cư trú') ds.push([x.tv.ngayBienDong, T(x.tv.trangThaiBienDong) + (T(x.tv.ghiChuBienDong) ? ' (' + T(x.tv.ghiChuBienDong) + ')' : '')]); } catch (e) { }
        if (d.cd && d.cd.ketThuc) ds.push([d.cd.ngayKetThuc, 'Kết thúc quản lý theo diện ' + T(d.dienDoiTuong)]);
        ds.sort((a, b) => String(a[0] || '').localeCompare(String(b[0] || '')));
        return ds.map(([l, t]) => (nd(l) ? nd(l) + ': ' : '') + t);
    }
    function kvHoCuaDT(d) {
        if (!d) return null; let ho = null;
        try { const i = typeof dtTimHoCuaDoiTuong === 'function' ? dtTimHoCuaDoiTuong(d) : -1; if (typeof i === 'number' && i >= 0 && typeof danhSachHoGiaDinh !== 'undefined') ho = danhSachHoGiaDinh[i]; else if (i && typeof i === 'object') ho = i; } catch (e) { }
        if (!ho) return null;
        const so = x => String(x || '').replace(/\D/g, ''), cc = so(d.soDinhDanh), ten = boDauTiengViet(T(d.hoTen)).toLowerCase(), y = kvTach(d.sinhNgay).y;
        const tv = (ho.thanhVien || []).find(t => cc.length >= 9 && so(t.cccd) === cc) || (ho.thanhVien || []).find(t => boDauTiengViet(T(t.hoTen)).toLowerCase() === ten && (!y || kvTach(t.ngaySinh).y === y)) || null;
        return { ho, tv };
    }
    // Hồ sơ đối tượng đầy đủ: ô còn trống được bổ sung từ dữ liệu hộ, nhân khẩu (không ghi đè ô đã nhập)
    function kvDTDayDu(d) {
        if (!d) return d; const x = kvHoCuaDT(d); if (!x || !x.tv) return d;
        const { ho, tv } = x, tn = kvThanNhan(ho, tv), o = Object.assign({}, d), bs = [];
        const dien = (k, v, nhan) => { if (!T(o[k]) && T(v)) { o[k] = T(v); if (nhan) bs.push(nhan); } };
        dien('hoTenCha', tn.cha, 'cha'); dien('giayToCha', tn.soCha); dien('hoTenMe', tn.me, 'mẹ'); dien('giayToMe', tn.soMe); dien('vợChong', tn.vc, 'vợ/chồng'); dien('giayToVoChong', tn.soVc);
        dien('gioiTinh', tv.gioiTinh); dien('sinhNgay', tv.ngaySinh); dien('soDinhDanh', tv.cccd); dien('danToc', tv.danToc); dien('tonGiao', tv.tonGiao); dien('quocTich', tv.quocTich); dien('queQuan', tv.queQuan);
        dien('noiThuongTru', ho.dienNghiepVu === 'Thường trú' ? ho.diaChi : (tv.noiThuongTru || ho.diaChiThuongTruGoc)); dien('noiOHienTai', tv.noiOHienTai || ho.diaChi);
        dien('soDienThoai', tv.sdt); dien('ngheNghiep', [tv.ngheNghiep, tv.noiLamViec].filter(Boolean).join(', ')); dien('ngayCap', tv.ngayCap); dien('noiCap', tv.noiCap);
        const mk = { cha: ['hoTenCha', 'giayToCha'], me: ['hoTenMe', 'giayToMe'], vc: ['vợChong', 'giayToVoChong'] };
        o._boSung = bs; o._suy = tn.suy; o._suyTruong = [].concat(...(tn.suyK || []).map(k => mk[k] || [])); return o;
    }
    window.kvDTDayDu = kvDTDayDu; window.kvThanNhan = kvThanNhan; window.kvHoCuaDT = kvHoCuaDT;

    // ===================== KV3 — DANH SÁCH ĐỐI TƯỢNG =====================
    // (v2026.12.32) Nhóm quản lý của đối tượng: theo quy định pháp luật / theo yêu cầu nghiệp vụ (theo nhóm của diện trong hồ sơ đối tượng)
    function kv3Nhom(d) {
        let k = ''; try { if (typeof dtNhomCuaBanGhi === 'function') k = dtNhomCuaBanGhi(d) || ''; } catch (e) { }
        if (!k) k = T(d && d.nhom);
        if (/^tạm\s*(giữ|giam)/i.test(T(d && d.dienDoiTuong))) return { k: 'khac', nhan: 'Đối tượng khác', ngan: 'Khác' };   // (v2026.12.35) tạm giữ, tạm giam: đối tượng khác
        return k === 'phap_luat' ? { k, nhan: 'Quản lý theo quy định pháp luật', ngan: 'Pháp luật' } : k === 'nghiep_vu' ? { k, nhan: 'Quản lý theo yêu cầu nghiệp vụ', ngan: 'Nghiệp vụ' } : { k: '', nhan: '', ngan: '' };
    }
    // Tên diện ngắn cho mục lục (dòng sổ cao cố định, chỉ in được 1 dòng): bỏ phần trong ngoặc, phần sau “/”, cắt theo từ ≤ 26 ký tự
    function kv3DienNgan(s) {
        let t = T(s).replace(/\s*\([^)]*\)\s*/g, ' ').split(/\s+\/\s+/)[0].replace(/\s+/g, ' ').trim();
        if (t.length > 26) { t = t.slice(0, 26); t = t.slice(0, Math.max(t.lastIndexOf(' '), 15)).trim() + '…'; }
        return t;
    }
    function kv3Ds(c) {
        let ds = (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).slice();
        if (c.v.locNhom) ds = ds.filter(d => kv3Nhom(d).k === c.v.locNhom);
        if (c.v.locDien) ds = ds.filter(d => d.dienDoiTuong === c.v.locDien);
        if (c.v.chiDangQL) ds = ds.filter(d => !(d.cd && d.cd.ketThuc));
        if (c.v.chiId) ds = ds.filter(d => d.id === c.v.chiId);
        const thuTu = d => ({ phap_luat: 0, nghiep_vu: 1, khac: 2 }[kv3Nhom(d).k] ?? 3);
        ds.sort((a, b) => (c.v.xepNhom !== false ? thuTu(a) - thuTu(b) : 0) || String(a.hoTen || '').localeCompare(String(b.hoTen || ''), 'vi'));
        if (c.v.boSungHo !== false) ds = ds.map(d => kvDTDayDu(d));
        return ds;
    }
    const KV3_W = 12.3, KV3_LH = '16.5pt', KV3_FS = 12, KV3_DONG = 28;
    // ước lượng số dòng một đoạn chiếm trong cột 12,3 cm, chữ 12pt
    const kvSoDong = s => Math.max(1, Math.ceil(String(s || '').replace(/<[^>]*>/g, '').length / 62));
    function kv3Trang(c, d, o) {
        o = o || {}; const W = KV3_W, lo = { lh: KV3_LH, fs: KV3_FS };
        const L = (h, ld, hw) => kvTab([{ w: W, hw, h, ld: ld !== false }], lo);
        const L2 = (a, b, wa) => kvTab([{ w: wa, h: a, ld: true }, { w: W - wa, h: b, ld: true }], lo);
        const nd = (txt, n) => {   // đoạn chữ + các dòng chấm còn lại cho đủ n dòng
            let h = '', dung = 0; String(txt || '').split(/\n+/).map(T).filter(Boolean).forEach(x => { h += kvP(E(x), { lh: KV3_LH, fs: KV3_FS, a: 'justify' }); dung += kvSoDong(x); });
            for (let i = dung; i < n; i++) h += kvCham(W, lo); return { h, dung };
        };
        const ns = kvTach(d.sinhNgay), hw = W - 3.3;
        // --- trang 1, cột trái ---
        let t = '';
        t += o.anh && d.anhBase64 ? `<p class="khung-anh kh-anh" data-w="3cm" data-h="4cm"><img src="${d.anhBase64}" alt="Ảnh"></p>` : `<p class="khung-anh kh-anh" data-w="3cm" data-h="4cm">Ảnh</p>`;
        { const nh = kv3Nhom(d); t += L('<b>DIỆN ĐỐI TƯỢNG</b>&nbsp;' + (nh.nhan ? '<b><i>(' + nh.nhan + ')</i></b>&nbsp;' : '') + E(d.dienDoiTuong) + (T(d.dienChiTiet) ? ' — ' + E(d.dienChiTiet) : ''), true, hw); }
        t += L('1. Họ tên khai sinh: ' + E(T(d.hoTen).toUpperCase()), true, hw);
        t += kvTab([{ w: W - 2.4, hw: hw - 2.4, ld: true }, { w: 2.4, a: 'r', h: T(d.gioiTinh) ? 'Nam/nữ: ' + E(d.gioiTinh) : 'Nam/nữ' }], lo);
        t += L('2. Tên gọi khác <i>(nếu có)</i>: ' + E(d.tenGoiKhac), true, hw);
        t += L('', true, hw);
        t += kvTab([{ w: 7.2, hw: 3.9, h: '3. Sinh ngày ' + E(ns.d), ld: true }, { w: 2.3, hw: 2.2, h: ' tháng ' + E(ns.m), ld: true }, { w: 2.8, hw: 2.9, h: ' năm ' + E(ns.y), ld: true }], lo);
        t += L('4. Quê quán: ' + E(d.queQuan), true, hw);
        t += L('5. Quốc tịch: ' + E(d.quocTich));
        t += L2('6. Dân tộc: ' + E(d.danToc), ' Tôn giáo: ' + E(d.tonGiao), 6.4);
        t += L('7. Số định danh cá nhân/Số giấy tờ tùy thân khác: ' + E(d.soDinhDanh));
        t += L('');
        const nc = kvTach(d.ngayCap);
        t += kvTab([{ w: 3.6, h: 'Ngày cấp: ' + E(nc.d), ld: true }, { w: 1.8, h: '/' + E(nc.m), ld: true }, { w: 3.4, h: '/' + E(nc.y), ld: true }], lo);
        t += L('Nơi cấp: ' + E(d.noiCap));
        let dl = 14;
        [['8. Nơi thường trú: ' + E(d.noiThuongTru), 2], ['9. Nơi ở hiện tại: ' + E(d.noiOHienTai), 1]].forEach(([s, n]) => { t += L(s); const x = kvSoDong(s); dl += Math.max(x, 1); if (n > x) { t += L(''); dl++; } });
        t += kvTab([{ w: 6.4, ld: true }, { w: W - 6.4, h: 'Số ĐT: ' + E(d.soDienThoai), ld: true }], lo); dl++;
        t += L('10. Trình độ học vấn: ' + E(d.trinhDoHocVan)); dl++;
        const s11 = '11. Nghề nghiệp, nơi làm việc: ' + E(d.ngheNghiep); t += L(s11); dl += kvSoDong(s11);
        for (; dl < KV3_DONG + 1; dl++) t += kvCham(W, lo);
        // --- trang 1, cột phải ---
        t += '<p class="ngat-cot">&nbsp;</p>';
        let r = L('<b>SỐ HỒ SƠ</b> <i>(nếu có)</i> ' + E(d.soHoSo)), dr = 1;
        const than = (so, nhan, ten, gt) => {
            const sdt = kvSdt(gt), giay = kvBoSdt(gt);
            r += L(so + '. ' + nhan + E(ten)); r += L('Số định danh cá nhân/Số giấy tờ tùy thân khác: ' + E(giay));
            r += kvTab([{ w: 6.6, ld: true }, { w: W - 6.6, h: 'Số ĐT: ' + E(sdt), ld: true }], lo); dr += 3;
        };
        than(12, 'Họ và tên cha: ', d.hoTenCha, d.giayToCha);
        than(13, 'Họ và tên mẹ: ', d.hoTenMe, d.giayToMe);
        r += L('14. Người giám hộ/người đại diện hợp pháp <i>(nếu có)</i>: ' + E(d.nguoiGiamHo)) + L(''); dr += 2;
        { const sdt = kvSdt(d.giayToGiamHo); r += L('Số định danh cá nhân/Số giấy tờ tùy thân khác: ' + E(kvBoSdt(d.giayToGiamHo))) + kvTab([{ w: 6.6, ld: true }, { w: W - 6.6, h: 'Số ĐT: ' + E(sdt), ld: true }], lo); dr += 2; }
        r += L('15. Họ và tên vợ/chồng <i>(nếu có)</i>: ' + E(d['vợChong'])) + L(''); dr += 2;
        { const sdt = kvSdt(d.giayToVoChong); r += L('Số định danh cá nhân/Số giấy tờ tùy thân khác: ' + E(kvBoSdt(d.giayToVoChong))) + kvTab([{ w: 6.6, ld: true }, { w: W - 6.6, h: 'Số ĐT: ' + E(sdt), ld: true }], lo); dr += 2; }
        r += L('16. Tiền án, tiền sự: <i>(tóm tắt)</i>'); dr++;
        r += nd(d.tienAnTienSu, KV3_DONG + 1 - dr).h;
        let h = `<div class="cot2">${t}${r}</div>`;
        // --- trang 2 ---
        const a17 = nd(d.bieuHienHoatDong, KV3_DONG);
        let t2 = kvP('17. Biểu hiện hoạt động:', lo) + a17.h;
        const tran = a17.dung > KV3_DONG;
        let r2 = tran ? '' : '<p class="ngat-cot">&nbsp;</p>' + kvCham(W, lo) + kvCham(W, lo) + kvCham(W, lo);
        const tay = T(d.thayDoiKhac), tu = c.v.tuThayDoi === false ? [] : kv3ThayDoi(d).filter(x => !tay.includes(x.replace(/^[\d/]+:\s*/, '')));
        const a18 = nd(d.dacDiemMoiQuanHe, 7), a19 = nd([tay].concat(tu).filter(Boolean).join('\n'), KV3_DONG - 3 - 2 - Math.max(7, a18.dung));
        r2 += kvP('18. Đặc điểm, mối quan hệ cần chú ý:', lo) + a18.h + kvP('19. Các thay đổi khác:', lo) + a19.h;
        h += `<div class="cot2">${t2}${r2}</div>`;
        return h;
    }
    function kv3Html(c, xem) {
        const v = c.v, bo = kvPhan(v); let h = '', coTrang = false;
        const them = s => { if (coTrang) h += NGAT; h += s; coTrang = true; };
        let ds = kv3Ds(c); const tong = ds.length;
        if (bo.bia) them(kvBia(c, { ma: 'KV3', tieuDe: ['DANH SÁCH ĐỐI TƯỢNG'], sub3: true, mTit: 105, mDuoi: 200, diaBan: true, duoi: [['QUYỂN SỐ:', v.quyenSo], ['THỜI GIAN LẬP:', v.thoiGianLap]] }));
        if (bo.canbo) them(kvTrangCanBo(c, { hoTen: 'Họ và tên<br>cán bộ quản lý', thuTruong: 'Trưởng Công an<br>cấp xã<br><span style="font-weight:normal">(Ký xác nhận/ký số)</span>' }));
        if (bo.mucluc) {
            // (v2026.12.34) cột Diện đối tượng của mục lục chỉ ghi nhóm: Pháp luật / Nghiệp vụ (diện cụ thể in ở trang của từng đối tượng)
            const ml = ds.map((d, i) => [String(i + 1), T(d.hoTen), kv3Nhom(d).ngan || 'Chưa phân nhóm', String(2 * i + 1)]);
            them(kvMucLuc(c, xem ? ml.slice(0, 50) : ml, { n: 25, h: '0.56cm', cols: [4.9, 22.4, 15.9, 7, 4.8, 22.4, 15.9, 6.7], so: ['(1)', '(2)', '(3)', '(4)', '(1)', '(2)', '(3)', '(4)'],
                hdr: [{ t: 'TT' }, { t: 'Họ và tên đối tượng' }, { t: 'Diện đối tượng' }, { t: 'Trang' }, { t: 'TT' }, { t: 'Họ và tên đối tượng' }, { t: 'Diện đối tượng' }, { t: 'Trang' }] }));
        }
        let daSua = 0;
        if (bo.noidung) { (xem ? ds.slice(0, 2) : ds).forEach(d => {
            let k = kv3Trang(c, d, { anh: !c.choWord });
            const bs = !v.boBanSua && d.id && kv3DtBo[d.id];
            if (bs && bs.html) { k = kv3GhepAnh(bs.html, k); daSua++; }
            h += '<!--kv3:' + E(d.id || '') + '-->' + k + '<!--/kv3-->'; coTrang = true; }); }
        c._kv3DaSua = daSua;
        { const bs = ds.filter(d => d._boSung && d._boSung.length), suy = ds.filter(d => d._suy && d._suy.length); const khong = ds.filter(d => !T(d.hoTenCha) || !T(d.hoTenMe)).length;
          c._tong = (daSua ? daSua + ' đối tượng dùng bản đã sửa đã lưu; ' : '') + tong + ' đối tượng' + (bs.length ? `; ${bs.length} hồ sơ được bổ sung cha/mẹ/vợ chồng từ dữ liệu hộ` + (suy.length ? ` (${suy.length} hồ sơ suy theo quan hệ với chủ hộ — kiểm tra lại)` : '') : '') + (khong ? `; ${khong} hồ sơ chưa có đủ họ tên cha, mẹ` : ''); }
        return h;
    }
    function kv3Xlsx(c) {
        const wb = new ExcelJS.Workbook(), ds = kv3Ds(c);
        kvXlsSheet(wb, 'Muc luc', { tieuDe: 'MỤC LỤC — DANH SÁCH ĐỐI TƯỢNG', phu: kvXlsPhu(c, 'KV3'), cols: [6, 30, 46, 10], hdr: [[{ t: 'TT' }, { t: 'Họ và tên đối tượng' }, { t: 'Diện đối tượng' }, { t: 'Trang' }]], so: kvSo(4), rows: ds.map((d, i) => [i + 1, T(d.hoTen), T(d.dienDoiTuong), 2 * i + 1]) });
        const cot = ['Nhóm quản lý', 'Diện đối tượng', 'Số hồ sơ', '1. Họ tên khai sinh', 'Nam/nữ', '2. Tên gọi khác', '3. Sinh ngày', '4. Quê quán', '5. Quốc tịch', '6. Dân tộc', 'Tôn giáo', '7. Số định danh cá nhân/Số giấy tờ tùy thân khác', 'Ngày cấp', 'Nơi cấp', '8. Nơi thường trú', '9. Nơi ở hiện tại', 'Số ĐT', '10. Trình độ học vấn', '11. Nghề nghiệp, nơi làm việc',
            '12. Họ và tên cha', 'Số ĐDCN/giấy tờ, Số ĐT (cha)', '13. Họ và tên mẹ', 'Số ĐDCN/giấy tờ, Số ĐT (mẹ)', '14. Người giám hộ/người đại diện hợp pháp', 'Số ĐDCN/giấy tờ, Số ĐT (giám hộ)', '15. Họ và tên vợ/chồng', 'Số ĐDCN/giấy tờ, Số ĐT (vợ/chồng)', '16. Tiền án, tiền sự', '17. Biểu hiện hoạt động', '18. Đặc điểm, mối quan hệ cần chú ý', '19. Các thay đổi khác'];
        kvXlsSheet(wb, 'Danh sach doi tuong', { tieuDe: 'DANH SÁCH ĐỐI TƯỢNG', phu: kvXlsPhu(c, 'KV3'), cols: [5].concat(cot.map(x => Math.max(12, Math.min(30, x.length)))), hdr: [[{ t: 'TT' }].concat(cot.map(t => ({ t })))],
            rows: ds.map((d, i) => [i + 1, kv3Nhom(d).nhan, d.dienDoiTuong, d.soHoSo, d.hoTen, d.gioiTinh, d.tenGoiKhac, kvNgay(d.sinhNgay), d.queQuan, d.quocTich, d.danToc, d.tonGiao, d.soDinhDanh, kvNgay(d.ngayCap), d.noiCap, d.noiThuongTru, d.noiOHienTai, d.soDienThoai, d.trinhDoHocVan, d.ngheNghiep,
                d.hoTenCha, d.giayToCha, d.hoTenMe, d.giayToMe, d.nguoiGiamHo, d.giayToGiamHo, d['vợChong'], d.giayToVoChong, d.tienAnTienSu, d.bieuHienHoatDong, d.dacDiemMoiQuanHe, d.thayDoiKhac].map(x => x == null ? '' : x)) });
        kvXlsCanBo(wb, c, { hoTen: 'Họ và tên cán bộ quản lý', thuTruong: 'Trưởng Công an cấp xã (Ký xác nhận/ký số)' });
        return { wb, ten: 'KV3_Danh_sach_doi_tuong_' + kvHomNay() + '.xlsx', dem: ds.length + ' đối tượng' };
    }

    // ===================== KV4 — SỔ KẾ HOẠCH CÔNG TÁC TUẦN (A4 dọc) =====================
    const THU = ['Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy', 'Chủ Nhật'];
    function kv4Tuan(c) {
        const v = c.v; let tu = kvDate(v.tuNgay) || new Date(), den = kvDate(v.denNgay) || tu;
        tu = new Date(tu.getFullYear(), tu.getMonth(), tu.getDate()); const dow = (tu.getDay() + 6) % 7; tu.setDate(tu.getDate() - dow);
        const ds = []; for (let d = new Date(tu); d <= den && ds.length < 60; d.setDate(d.getDate() + 7)) ds.push(new Date(d));
        return ds.length ? ds : [tu];
    }
    // Nội dung kế hoạch nhập trong hộp thoại: "Thứ | Nội dung | Địa điểm | Ghi chú" → nhóm theo thứ (áp dụng cho tuần đầu)
    function kv4KeHoach(c, txt) {
        const m = {}; THU.forEach((_, i) => { m[i] = []; });
        String(txt != null ? txt : (c.v.noiDungTuan || '')).split(/\n+/).map(T).filter(Boolean).forEach(x => {
            const a = x.split('|').map(T), t = boDauTiengViet(a[0] || '').toLowerCase().replace(/\s+/g, ' ');
            const i = /chu nhat|^cn$/.test(t) ? 6 : /bay|\b7\b/.test(t) ? 5 : /hai|\b2\b/.test(t) ? 0 : /\bba\b|\b3\b/.test(t) ? 1 : /\btu\b|\b4\b/.test(t) ? 2 : /nam|\b5\b/.test(t) ? 3 : /sau|\b6\b/.test(t) ? 4 : -1;
            if (i >= 0) m[i].push([a[1] || '', a[2] || '', a[3] || '']); else m[0].push([a.join(' | '), '', '']);
        });
        return m;
    }
    // Kết quả thực hiện tự động của 1 tuần: kiểm tra cư trú + sự vụ nhật ký địa bàn
    function kv4KetQua(c, t0) {
        const cuoi = new Date(t0); cuoi.setDate(cuoi.getDate() + 6);
        const kq = [], ds = kvDsHo(); let n = 0, dk = 0, dx = 0;
        ds.forEach(ho => kvLanKiemTra(ho, t0, cuoi).forEach(k => { n++; if (/đột xuất/i.test(T(k.loai))) dx++; else dk++; }));
        if (n) kq.push([`Kiểm tra cư trú ${n} lượt hộ (định kỳ ${dk}, đột xuất ${dx}).`, '']);
        (c._nk || []).filter(x => kvTrongKy(x.ngayXayRa, t0, cuoi)).forEach(x => kq.push([`${kvNgay(x.ngayXayRa).slice(0, 5)}: ${T(x.tieuDe)}${T(x.diaChi) ? ' (' + T(x.diaChi) + ')' : ''}`, T(x.trangThai)]));
        let bd = 0; ds.forEach(ho => (ho.thanhVien || []).forEach(tv => { if (T(tv.trangThaiBienDong) && tv.trangThaiBienDong !== 'Đang cư trú' && kvTrongKy(tv.ngayBienDong, t0, cuoi)) bd++; }));
        if (bd) kq.push([`Cập nhật ${bd} biến động nhân khẩu (chuyển đi, chết, xóa khẩu…).`, '']);
        return kq;
    }
    // Kế hoạch / kết quả ghi tay của tuần thứ w: tuần đầu lấy theo ô trong hộp thoại, các tuần sau lấy bản đã lưu
    function kv4TuanND(c, t0, w) {
        const luu = kvTuanLay(kvISO(t0)) || {};
        return { keHoach: w === 0 ? (c.v.noiDungTuan || '') : (luu.keHoach || ''), ketQua: w === 0 ? (c.v.ketQuaTuan || '') : (luu.ketQua || '') };
    }
    function kv4KQTay(txt) { return String(txt || '').split(/\n+/).map(T).filter(Boolean).map(x => { const a = x.split('|').map(T); return [a[0] || '', a[1] || '']; }); }
    function kv4Html(c, xem) {
        const v = c.v, bo = kvPhan(v); let h = '', coTrang = false;
        const them = s => { if (coTrang) h += NGAT; h += s; coTrang = true; };
        if (bo.bia) {
            them(kvBia(c, { ma: 'KV4', doc: true, tieuDe: ['SỔ KẾ HOẠCH', 'CÔNG TÁC TUẦN'], coTieuDe: 36, nam: v.nam }));
            // (v2026.12.29) trang lót như bản gốc: tên sổ, năm, Họ và tên / Chức vụ / Địa bàn phụ trách
            const ch = c.ch, d = (nhan, gt, m) => kvTab([{ w: 1.4 }, { w: 13.6, h: nhan + E(gt), ld: true }], { fs: 13, m: m + 'pt 0 0 0' });
            them(kvGiua('<b style="font-size:36pt">SỔ KẾ HOẠCH</b>', { m: '224pt 0 0 0', lh: '110%' }) + kvGiua('<b style="font-size:36pt">CÔNG TÁC TUẦN</b>', { lh: '110%' })
                + kvTab([{ w: 4.6 }, { w: 6.8, h: 'NĂM: ' + E(v.nam), ld: !T(v.nam) }], { fs: 20, m: '22pt 0 0 0' })
                + d('Họ và tên: ', ch.canBoTen, 236) + d('Chức vụ: ', ch.chucVu, 8) + d('Địa bàn phụ trách: ', T(v.diaBan) || kvDiaBanMacDinh(ch), 8) + kvTab([{ w: 1.4 }, { w: 13.6, ld: 'luon' }], { fs: 13, m: '8pt 0 0 0' }));
        }
        if (bo.noidung) {
            let ds = kv4Tuan(c); if (xem) ds = ds.slice(0, 1);
            ds.forEach((t0, w) => {
                const nd0 = kv4TuanND(c, t0, w), kh = kv4KeHoach(c, nd0.keHoach);
                const ng = THU.map((x, i) => { const d = new Date(t0); d.setDate(d.getDate() + i); return d; }), cuoi = ng[6];
                let rows = [];
                ng.forEach((d, i) => {
                    const nd = kh[i];
                    for (let k = 0; k < 4; k++) { const r = nd[k] || ['', '', '']; if (k === 3 && nd.length > 4) r[0] += '; ' + nd.slice(4).map(x => x[0]).join('; '); rows.push(k === 0 ? [[`${THU[i]}<br>Ngày ${v.dienNgay ? p2(d.getDate()) + '/' + p2(d.getMonth() + 1) + '/' + d.getFullYear() : '........................'}`, 1, 4]].concat(r.map(E)) : r.map(E)); }
                });
                const dau = kvP('<b>KẾ HOẠCH CÔNG TÁC</b>', { fs: 13 }) + kvP(`<i>(Từ ngày${v.dienNgay ? ' ' + p2(t0.getDate()) + ' tháng ' + p2(t0.getMonth() + 1) + ' năm ' + t0.getFullYear() : '...........tháng..............năm..................'} đến ngày${v.dienNgay ? ' ' + p2(cuoi.getDate()) + ' tháng ' + p2(cuoi.getMonth() + 1) + ' năm ' + cuoi.getFullYear() : '...........tháng..............năm..................'})</i>`, { fs: 12, m: '0 0 3pt 0' });
                them(dau + kv4BangTrai(rows));
                const kq = kv4KQTay(nd0.ketQua).concat(v.ketQuaTuDong !== false ? kv4KetQua(c, t0) : []);
                const rows2 = []; for (let i = 0; i < 28; i++) rows2.push((kq[i] || ['', '']).map(E));
                if (kq.length > 28) rows2[27][0] += ' …(còn ' + (kq.length - 27) + ' mục)';
                them(kv4BangPhai(rows2));
            });
        }
        c._tong = kv4Tuan(c).length + ' tuần';
        return h;
    }
    const kvO = (x, fs) => `<td style="font-size:${fs || 10.5}pt">${x || '&nbsp;'}</td>`;
    function kv4BangTrai(rows) {   // THỜI GIAN | NỘI DUNG | ĐỊA ĐIỂM | GHI CHÚ + ô phê duyệt
        let h = '<table class="luoi cham sat" border="1" cellspacing="0" cellpadding="2" width="100%"><colgroup><col width="21.2%"><col width="43.5%"><col width="18.4%"><col width="16.9%"></colgroup><thead><tr>' + ['THỜI GIAN', 'NỘI DUNG', 'ĐỊA ĐIỂM', 'GHI CHÚ'].map(x => `<td align="center" valign="middle" style="font-size:12pt"><b>${x}</b></td>`).join('') + '</tr></thead><tbody>';
        rows.forEach(r => { h += '<tr style="height:0.62cm;mso-height-rule:exactly">' + r.map(x => Array.isArray(x) ? `<td rowspan="${x[2]}" valign="middle" style="font-size:12pt">${x[0]}</td>` : kvO(x)).join('') + '</tr>'; });
        h += '<tr style="height:4.4cm;mso-height-rule:exactly"><td colspan="4" align="center" valign="top" style="font-size:12pt"><p style="margin:0;text-align:center">PHÊ DUYỆT CỦA THỦ TRƯỞNG ĐƠN VỊ</p><p style="margin:0;text-align:center">(Ký xác nhận hoặc ký số)</p></td></tr>';
        return h + '</tbody></table>';
    }
    function kv4BangPhai(rows) {
        let h = '<table class="luoi cham sat" border="1" cellspacing="0" cellpadding="2" width="100%"><colgroup><col width="44%"><col width="24.7%"><col width="31.3%"></colgroup><thead><tr><td colspan="2" align="center" valign="middle" style="font-size:12pt"><b>KẾT QUẢ THỰC HIỆN</b></td><td align="center" valign="middle" style="font-size:12pt"><b>GHI CHÚ</b></td></tr></thead><tbody>';
        rows.forEach(r => { h += `<tr style="height:0.62cm;mso-height-rule:exactly"><td colspan="2" style="font-size:10.5pt">${r[0] || '&nbsp;'}</td>${kvO(r[1])}</tr>`; });
        h += '<tr style="height:4.4cm;mso-height-rule:exactly"><td align="center" valign="top" style="font-size:12pt"><p style="margin:0;text-align:center">KIẾN NGHỊ, ĐỀ XUẤT GIẢI PHÁP</p><p style="margin:0;text-align:center">(Cảnh sát khu vực ký tên hoặc ký số)</p></td><td colspan="2" align="center" valign="top" style="font-size:12pt"><p style="margin:0;text-align:center">NHẬN XÉT, ĐÁNH GIÁ</p><p style="margin:0;text-align:center">CỦA THỦ TRƯỞNG ĐƠN VỊ</p><p style="margin:0;text-align:center">(Ký xác nhận hoặc ký số)</p></td></tr>';
        return h + '</tbody></table>';
    }
    function kv4Xlsx(c) {
        const wb = new ExcelJS.Workbook(), ds = kv4Tuan(c), rows = [];
        ds.forEach((t0, w) => {
            const nd0 = kv4TuanND(c, t0, w), kh = kv4KeHoach(c, nd0.keHoach);
            const cuoi = new Date(t0); cuoi.setDate(cuoi.getDate() + 6); rows.push({ gop: 'KẾ HOẠCH CÔNG TÁC (Từ ngày ' + kvNgay(kvISO(t0)) + ' đến ngày ' + kvNgay(kvISO(cuoi)) + ')' });
            const kq = kv4KQTay(nd0.ketQua).concat(c.v.ketQuaTuDong !== false ? kv4KetQua(c, t0) : []);
            THU.forEach((x, i) => { const d = new Date(t0); d.setDate(d.getDate() + i); const nd = kh[i]; const n = Math.max(1, nd.length); for (let k = 0; k < n; k++) { const r = nd[k] || ['', '', '']; rows.push([k ? '' : x + ' ' + kvNgay(kvISO(d)), r[0], r[1], r[2], '', '']); } });
            kq.forEach(k => rows.push(['Kết quả', '', '', '', k[0], k[1]]));
        });
        kvXlsSheet(wb, 'Ke hoach cong tac tuan', { tieuDe: 'SỔ KẾ HOẠCH CÔNG TÁC TUẦN', phu: kvXlsPhu(c, 'KV4'), cols: [20, 50, 22, 16, 50, 16], hdr: [[{ t: 'THỜI GIAN' }, { t: 'NỘI DUNG' }, { t: 'ĐỊA ĐIỂM' }, { t: 'GHI CHÚ' }, { t: 'KẾT QUẢ THỰC HIỆN' }, { t: 'GHI CHÚ' }]], rows, ngang: false });
        return { wb, ten: 'KV4_So_ke_hoach_cong_tac_tuan_' + kvHomNay() + '.xlsx', dem: ds.length + ' tuần' };
    }
    // Gợi ý kế hoạch tuần từ dữ liệu (điền vào ô "Kế hoạch tuần đầu" để cán bộ sửa)
    window.kvGoiYKV4 = function (khongHoi) {
        const el = document.getElementById('kvf_noiDungTuan'); if (!el) return;
        if (!khongHoi && T(el.value) && !confirm('Thay nội dung kế hoạch đang có bằng gợi ý từ dữ liệu?')) return;
        const now = Date.now(), ds = kvDsHo(), quaHan = ds.filter(ho => !ho.ngayKiemTraGanNhat || now - new Date(ho.ngayKiemTraGanNhat).getTime() > 30 * 864e5);
        const theoO = {}; quaHan.forEach(ho => { const o = kvSoO(ho) || 'chưa gắn Ô'; theoO[o] = (theoO[o] || 0) + 1; });
        const oTop = Object.keys(theoO).sort((a, b) => theoO[b] - theoO[a]).slice(0, 3);
        const tt = ds.filter(ho => ho.dienNghiepVu === 'Tạm trú').length;
        const dt = (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).filter(d => !(d.cd && d.cd.ketThuc));
        const dangXL = (kvNKCache || []).filter(x => T(x.trangThai) !== 'Đã xử lý');
        const cs = (typeof danhSachCoSo !== 'undefined' ? danhSachCoSo : []).filter(x => x.yeuCauGiayPhep === 'co' && x.tinhTrang !== 'Đã ngừng hoạt động');
        let du14 = 0; ds.forEach(ho => (ho.thanhVien || []).filter(kvConCuTru).forEach(tv => { const t = kvTuoi(tv.ngaySinh); if (t != null && t >= 14 && !T(tv.cccd)) du14++; }));
        const L = [];
        L.push(`Thứ Hai | Giao ban tuần; kiểm tra cư trú ${quaHan.length} hộ chưa kiểm tra quá 30 ngày${oTop.length ? ' (' + oTop.map(o => o + ': ' + theoO[o]).join(', ') + ')' : ''} | ${oTop[0] || 'Khu vực'} | `);
        if (tt) L.push(`Thứ Ba | Kiểm tra, rà soát ${tt} hộ tạm trú; nhắc gia hạn tạm trú | Khu vực | `);
        if (dt.length) L.push(`Thứ Tư | Gặp gỡ, nắm tình hình, quản lý ${dt.length} đối tượng đang quản lý; điểm danh, kiểm diện theo quy định | Khu vực | `);
        if (dangXL.length) L.push(`Thứ Năm | Xác minh, giải quyết ${dangXL.length} sự vụ đang xử lý trong Nhật ký địa bàn | Khu vực | `);
        if (cs.length) L.push(`Thứ Sáu | Kiểm tra ${cs.length} cơ sở kinh doanh ngành nghề có điều kiện về ANTT | Khu vực | `);
        if (du14) L.push(`Thứ Sáu | Rà soát ${du14} người đủ 14 tuổi trở lên chưa có số định danh/CCCD trong dữ liệu | Khu vực | `);
        L.push('Thứ Bảy | Tuyên truyền, vận động phong trào toàn dân bảo vệ ANTQ; tuần tra địa bàn | Khu vực | ');
        el.value = L.join('\n'); kvVePreview();
    };

    // ===================== KV5 — DANH SÁCH CÁC TỔ CHỨC QUẦN CHÚNG THAM GIA BẢO VỆ ANTT =====================
    const KV5_HDR = [[{ t: 'TT', rs: 2 }, { t: 'DANH SÁCH THÀNH VIÊN', cs: 6 }, { t: 'Phân công<br>nhiệm vụ', rs: 2 }, { t: 'Ghi chú', rs: 2 }], [{ t: 'Họ và tên' }, { t: 'Chức danh' }, { t: 'Ngày, tháng,<br>năm sinh' }, { t: 'Số điện thoại' }, { t: 'Số định danh<br>cá nhân' }, { t: 'Nơi cư trú' }]];
    // Dòng tổ chức: "Tên | Thời gian thành lập | Quyết định số"; dòng thành viên bắt đầu bằng "-":
    // "Họ tên | Chức danh | Ngày sinh | SĐT | Số ĐDCN | Nơi cư trú | Phân công nhiệm vụ | Ghi chú"
    function kv5ToChuc(c) {
        const ds = []; let cur = null;
        String(c.v.dsToChuc || '').split(/\n+/).map(T).filter(Boolean).forEach(x => {
            if (/^[-+•*]/.test(x)) { if (!cur) { cur = { ten: '', tg: '', qd: '', tv: [] }; ds.push(cur); } const a = x.replace(/^[-+•*]\s*/, '').split('|').map(T); while (a.length < 8) a.push(''); cur.tv.push(a); }
            else { const a = x.split('|').map(T); cur = { ten: a[0] || '', tg: a[1] || '', qd: a[2] || '', xl: a[3] || '', tv: [] }; ds.push(cur); }   // (v2026.12.29) trường 4 tùy chọn: xếp loại hoạt động Khá/Trung bình/Yếu → KV8 mục 8
        });
        return ds;
    }
    const KV5_N = 20;
    const kv5SoTrang = (c, x) => Math.max(Math.max(1, parseInt(c.v.soTrangMoiTC, 10) || 1), Math.ceil(x.tv.length / KV5_N));
    function kv5Html(c, xem) {
        const v = c.v, bo = kvPhan(v); let h = '', coTrang = false;
        const them = s => { if (coTrang) h += NGAT; h += s; coTrang = true; };
        let tc = kv5ToChuc(c);
        if (bo.bia) them(kvBia(c, { ma: 'KV5', tieuDe: ['DANH SÁCH CÁC TỔ CHỨC QUẦN CHÚNG', 'THAM GIA BẢO VỆ AN NINH, TRẬT TỰ'], coTieuDe: 28, mTit: 140, mDB: 28, mDuoi: 140, diaBan: true, duoi: [['THỜI GIAN LẬP:', v.thoiGianLap]] }));
        if (bo.canbo) them(kvTrangCanBo(c, { kyNhan: 'Ký nhận bàn giao', thuTruong: 'Thủ trưởng đơn vị<br><span style="font-weight:normal">(Ký xác nhận/ký số)</span>' }));
        let tr = 1; const trang = tc.map(x => { const t = tr; tr += kv5SoTrang(c, x); return String(t); });
        if (bo.mucluc) them(kvMucLuc(c, tc.map((x, i) => [String(i + 1), x.ten, trang[i], x.tv.length ? x.tv.length + ' thành viên' : '']), { n: 24, h: '0.56cm', cols: [4.8, 26.6, 9.3, 9.2, 4.8, 26.6, 9.2, 9.5], so: ['(1)', '(2)', '(3)', '(4)', '(1)', '(2)', '(3)', '(4)'], hdr: [{ t: 'TT' }, { t: 'Tên tổ chức quần chúng' }, { t: 'Trang' }, { t: 'Ghi chú' }, { t: 'TT' }, { t: 'Tên tổ chức quần chúng' }, { t: 'Trang' }, { t: 'Ghi chú' }] }));
        if (bo.noidung) {
            if (!tc.length) tc = [{ ten: '', tg: '', qd: '', tv: [] }];
            if (xem) tc = tc.slice(0, 1);
            tc.forEach(x => {
                const n = kv5SoTrang(c, x);
                for (let p = 0; p < n; p++) {
                    const dau = kvTab([{ w: 7.3, h: 'TÊN ' + E(p ? x.ten + ' (tiếp)' : x.ten), ld: !T(x.ten) }, { w: 7.3, h: ' THỜI GIAN THÀNH LẬP ' + E(p ? '' : x.tg), ld: p || !T(x.tg) }, { w: 5.4, h: ' QUYẾT ĐỊNH SỐ ' + E(p ? '' : x.qd), ld: p || !T(x.qd) }, { w: 5.7, h: ' TỔNG SỐ THÀNH VIÊN: ' + (x.tv.length && !p ? x.tv.length : ''), ld: true }], { fs: 10, m: '0 0 3pt 0' });
                    const rows = kvTrong(KV5_N, 9);
                    x.tv.slice(p * KV5_N, p * KV5_N + KV5_N).forEach((a, i) => { rows[i] = [String(p * KV5_N + i + 1), a[0], a[1], kvNgay(a[2]), a[3], a[4], a[5], a[6], a[7]].map(E); });
                    them(dau + kvBang({ cols: [3.7, 16.7, 11.1, 10.7, 10.4, 12.6, 12.6, 13, 9.2], hdr: KV5_HDR, so: kvSo(9), rows, h: '0.68cm', exact: true, fs: 10, fsH: 11, cham: true, can: ['c', 'l', 'l', 'c', 'c', 'c', 'l', 'l', 'l'] }));
                }
            });
        }
        c._tong = kv5ToChuc(c).length + ' tổ chức, ' + kv5ToChuc(c).reduce((s, x) => s + x.tv.length, 0) + ' thành viên';
        return h;
    }
    function kv5Xlsx(c) {
        const wb = new ExcelJS.Workbook(), tc = kv5ToChuc(c), rows = [];
        (tc.length ? tc : [{ ten: '', tg: '', qd: '', tv: [] }]).forEach(x => {
            rows.push({ gop: 'TÊN: ' + x.ten + '     THỜI GIAN THÀNH LẬP: ' + x.tg + '     QUYẾT ĐỊNH SỐ: ' + x.qd + '     TỔNG SỐ THÀNH VIÊN: ' + (x.tv.length || '') });
            x.tv.forEach((a, i) => rows.push([i + 1, a[0], a[1], kvNgay(a[2]), a[3], a[4], a[5], a[6], a[7]]));
            for (let i = x.tv.length; i < Math.max(10, x.tv.length + 3); i++) rows.push(['', '', '', '', '', '', '', '', '']);
        });
        kvXlsSheet(wb, 'To chuc quan chung', { tieuDe: 'DANH SÁCH CÁC TỔ CHỨC QUẦN CHÚNG THAM GIA BẢO VỆ AN NINH, TRẬT TỰ', phu: kvXlsPhu(c, 'KV5'), cols: [5, 24, 16, 13, 14, 16, 30, 22, 14], hdr: KV5_HDR, so: kvSo(9), rows });
        kvXlsCanBo(wb, c, { kyNhan: 'Ký nhận bàn giao' });
        return { wb, ten: 'KV5_To_chuc_quan_chung_' + kvHomNay() + '.xlsx', dem: tc.length + ' tổ chức' };
    }

    // ===================== KV6 / KV7 — ĐẦU VĂN BẢN BÁO CÁO (A4 dọc) =====================
    function kvDauBC(c, ma, so) {
        const v = c.v, M = kvDongMau(ma);
        const mau = kvKhungMau(ma, 'bc');
        const R = ['<b style="font-size:12pt">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b>', '<b style="font-size:12.5pt"><u>Độc lập - Tự do - Hạnh phúc</u></b>', '', ''];
        const Lx = [`<span style="font-size:12pt">CÔNG AN ${c.tinh ? E(c.tinh) : '......................'}${c.ct ? '<sub> (1)</sub>' : ''}</span>`, `<b style="font-size:12pt">CÔNG AN ${c.xa ? E(c.xa) : '......................'}${c.ct ? '<sub> (2)</sub>' : ''}</b>`, `<span style="font-size:13pt">Số: ${T(v.so) ? E(v.so) : '.....................'}/${ma}</span>`, `<span style="font-size:13pt">Độ mật: ${T(v.doMat) ? E(v.doMat) : '.......................'}</span>`];
        let h = mau;
        for (let i = 0; i < 4; i++) h += kvTab([{ w: 7.4, h: Lx[i] }, { w: 10.0, a: 'c', h: R[i] }], { m: '0 -1.4cm 0 -0.4cm', lh: '17pt' });
        return h;
    }
    const kvKinhGui = (c) => kvTab([{ w: 1.6 }, { w: 14.4, h: 'Kính gửi: ' + E(c.v.kinhGui), ld: true }], { m: '6pt 0 6pt 0' });
    const kvDongVB = (h, o) => kvTab([{ w: 16, h, ld: true }], Object.assign({ m: '0 0 2pt 0' }, o || {}));
    function kvDoanVB(txt, nCham) {
        const a = String(txt || '').split(/\n+/).map(T).filter(Boolean);
        if (!a.length) { let h = ''; for (let i = 0; i < nCham; i++) h += kvCham(16, { m: '0 0 2pt 0' }); return h; }
        return a.map(x => kvP(E(x), { a: 'justify', ti: '1cm', m: '0 0 3pt 0' })).join('');
    }
    function kvChuThichCuoi(c) { return c.ct ? kvP('<i>(1) Công an tỉnh/thành phố</i>', { fs: 10, m: '10pt 0 0 0' }) + kvP('<i>(2) Công an xã/phường/đặc khu</i>', { fs: 10 }) : ''; }
    // Chọn một nhân khẩu bất kỳ trong địa bàn (danh sách gợi ý theo họ tên) → đưa về cùng dạng hồ sơ KV3
    let kvNKMap = {};
    function kvDsNKOpts() {
        kvNKMap = {}; const out = [];
        kvDsHo().forEach(ho => (ho.thanhVien || []).forEach(tv => {
            if (!T(tv.hoTen)) return;
            let k = T(tv.hoTen) + ' — ' + (kvTach(tv.ngaySinh).y || '?') + ' — ' + T(ho.diaChi).slice(0, 60);
            if (kvNKMap[k]) { let i = 2; while (kvNKMap[k + ' (' + i + ')']) i++; k += ' (' + i + ')'; }
            kvNKMap[k] = { ho, tv }; out.push(k);
        }));
        return out.slice(0, 20000);
    }
    function kvNhanKhauChon(c) {
        const x = kvNKMap[T(c.v.nhanKhau)]; if (!x) return null; const { ho, tv } = x;
        return { hoTen: tv.hoTen, gioiTinh: tv.gioiTinh, sinhNgay: tv.ngaySinh, danToc: tv.danToc, tonGiao: tv.tonGiao, quocTich: tv.quocTich, soDinhDanh: tv.cccd, queQuan: tv.queQuan,
            noiThuongTru: ho.dienNghiepVu === 'Thường trú' ? ho.diaChi : (tv.noiThuongTru || ho.diaChiThuongTruGoc || ''), noiOHienTai: tv.noiOHienTai || ho.diaChi, ngheNghiep: [tv.ngheNghiep, tv.noiLamViec].filter(Boolean).join(', '), soDienThoai: tv.sdt,
            ...(tn => ({ hoTenCha: tn.cha, giayToCha: tn.soCha, hoTenMe: tn.me, giayToMe: tn.soMe, 'vợChong': tn.vc, giayToVoChong: tn.soVc }))(kvThanNhan(ho, tv)) };
    }
    function kvDoiTuongChon(c) { const id = c.v.doiTuongId; const d = id ? (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).find(d => d.id === id) || null : null; return d && c.v.boSungHo !== false ? kvDTDayDu(d) : d; }
    function kvBangNguoi(dong) {   // dong: mảng [họ tên; năm sinh; giới tính; số ĐDCN; nơi ở; nghề nghiệp; ghi chú]
        const rows = dong.map(a => { const ns = T(a[1]), gt = T(a[2]).toLowerCase(); return [E(a[0]), /^n(ữ|u)/.test(gt) ? '' : E(ns), /^n(ữ|u)/.test(gt) ? E(ns) : '', E(a[3]), E(a[4]), E(a[5]), E(a[6])]; });
        while (rows.length < 2) rows.push(['', '', '', '', '', '', '']);
        return kvBang({ cols: [19.4, 8.1, 8.1, 19.9, 17.4, 14.9, 12.2], hdr: [[{ t: 'Họ tên', rs: 2 }, { t: 'Sinh năm', cs: 2 }, { t: 'Số ĐDCN/giấy tờ<br>tùy thân khác', rs: 2 }, { t: 'Nơi ở hiện tại', rs: 2 }, { t: 'Nghề nghiệp,<br>nơi làm việc', rs: 2 }, { t: 'Ghi chú', rs: 2 }], [{ t: 'Nam' }, { t: 'Nữ' }]], so: kvSo(7), rows, h: '0.65cm', fs: 11, fsH: 12, can: ['l', 'c', 'c', 'c', 'l', 'l', 'l'] });
    }
    const kvTachDong = s => String(s || '').split(/\n+/).map(T).filter(Boolean).map(x => x.split(';').map(T));

    // ===================== KV6 — BÁO CÁO KẾT QUẢ NẮM TÌNH HÌNH =====================
    function kv6Html(c) {
        const v = c.v; let h = kvDauBC(c, 'KV6');
        h += kvGiua('<b style="font-size:15pt">BÁO CÁO KẾT QUẢ NẮM TÌNH HÌNH</b>', { m: '10pt 0 0 0' });
        h += kvKinhGui(c);
        h += kvDongVB('1. Về việc: ' + E(v.veViec)) + kvDongVB('2. Cán bộ xác minh: ' + E(v.canBoXM)) + kvDongVB('Địa chỉ: ' + E(v.diaChi)) + kvDongVB('3. Lĩnh vực: ' + E(v.linhVuc)) + kvDongVB('Đơn vị: ' + E(v.donVi));
        h += kvP('4. Đối tượng gây ra: <i>(nếu có; khi cần thiết thì làm báo cáo về người kèm theo)</i>', { m: '0 0 2pt 0' });
        const dt = kvDoiTuongChon(c), nk = kvNhanKhauChon(c), dsDT = (dt ? [[dt.hoTen, kvTach(dt.sinhNgay).y, dt.gioiTinh, dt.soDinhDanh, dt.noiOHienTai || dt.noiThuongTru, dt.ngheNghiep, dt.dienDoiTuong]] : []).concat(nk ? [[nk.hoTen, kvTach(nk.sinhNgay).y, nk.gioiTinh, nk.soDinhDanh, nk.noiOHienTai, nk.ngheNghiep, '']] : []).concat(kvTachDong(v.dsDoiTuong));
        h += kvBangNguoi(dsDT);
        h += kvP('5. Thiệt hại <i>(nếu có)</i>:', { m: '0 0 2pt 0' }) + kvP('a, Về người:', { m: '0 0 2pt 0' }) + kvBangNguoi(kvTachDong(v.dsNguoi));
        h += kvP('b, Về tài sản:', { m: '0 0 2pt 0' });
        const ts = kvTachDong(v.dsTaiSan).map(a => [0, 1, 2, 3, 4].map(i => E(a[i] || ''))); while (ts.length < 2) ts.push(['', '', '', '', '']);
        h += kvBang({ cols: [22.1, 15.5, 24.7, 25.4, 12.3], hdr: [[{ t: 'Tên tài sản' }, { t: 'Số lượng và<br>giá trị' }, { t: 'Chủ sở hữu' }, { t: 'Đơn vị/<br>người bảo quản' }, { t: 'Ghi chú' }]], so: kvSo(5), rows: ts, h: '0.65cm', fs: 11, fsH: 12 });
        h += kvP('6. Tóm tắt tình hình (Ghi ngắn gọn: thời gian, nơi xảy ra, người phát hiện đầu tiên, nguyên nhân, diễn biến chính):', { a: 'justify', m: '0 0 2pt 0' }) + kvDoanVB(v.tomTat, 3);
        h += kvP('7. Các biện pháp đã thực hiện <i>(nếu có)</i>:', { m: '4pt 0 2pt 0' }) + kvDoanVB(v.bienPhap, 3);
        h += kvP('8. Đề xuất:', { m: '4pt 0 2pt 0' }) + kvDoanVB(v.deXuat, 3);
        // 9. Tài liệu kèm theo (trái) + người báo cáo (phải)
        const tl = String(v.taiLieu || '').split(/\n+/).map(T).filter(Boolean);
        // (v2026.12.37) TT 89/2025: đối tượng cần xác minh, điều tra tiếp hoặc tạm giữ, tạm giam → kèm KV7
        { const tgg = dt && /^tạm\s*(giữ|giam)/i.test(T(dt.dienDoiTuong)), ten7 = (dt && T(dt.hoTen)) || (nk && T(nk.hoTen)) || T((String(v.dsDoiTuong || '').split(/\n/)[0] || '').split(';')[0]);
          if ((v.kemKV7 || tgg) && ten7) {
              if (!tl.some(x => /KV7|báo cáo về người/i.test(x))) tl.push('Báo cáo về người (KV7) đối với ' + ten7);
              c._nhac = '<br>📎 ' + E(ten7) + (tgg ? ' đang thuộc diện tạm giữ/tạm giam' : ' cần xác minh, điều tra tiếp') + ' — báo cáo phải kèm KV7. <button type="button" onclick="kvLamKV7Kem()" class="underline text-sky-300">Làm KV7 kèm theo</button>';
          } }
        const P = ['<i>' + kvNgayDong(c, v.ngay) + '</i>', '<b>NGƯỜI BÁO CÁO</b>', '<i>(Ký, ghi rõ họ và tên hoặc chữ ký số)</i>', '', '', '', '', T(c.ch.canBoTen) ? '<b>' + E(c.ch.canBoTen) + '</b>' : ''];
        const Ltl = ['9. Tài liệu kèm theo <i>(nếu có)</i>' + (tl[0] ? ': ' + E(tl[0]) : '')].concat(tl.slice(1).map(E));
        for (let i = 0; i < P.length; i++) {
            const left = i < Math.max(4, Ltl.length) ? { w: 9.4, h: Ltl[i] || '', ld: true } : { w: 9.4 };
            h += kvTab([left, { w: 6.6, a: 'c', h: P[i] }], { m: i === 0 ? '6pt 0 0 0' : '0', kn: i < P.length - 1 });
        }
        h += kvP('10. Ý kiến của thủ trưởng đơn vị', { m: '6pt 0 2pt 0' }) + kvCham(16, { m: '0 0 2pt 0' }) + kvCham(16, { m: '0 0 2pt 0' }) + kvCham(16, { m: '0 0 2pt 0' });
        const Q = ['<i>..........., ngày.......tháng........ năm............</i>', '<b>THỦ TRƯỞNG ĐƠN VỊ</b>', '<i>(Ký, ghi rõ họ tên và đóng dấu hoặc chữ ký số)</i>', '', '', '', '', T(c.ch.truongCA) ? '<b>' + E(c.ch.truongCA) + '</b>' : ''];
        Q.forEach((x, i) => { h += kvTab([{ w: 7.4 }, { w: 8.6, a: 'c', h: x }], { m: i === 0 ? '6pt 0 0 0' : '0', kn: i < Q.length - 1 }); });
        return h + kvChuThichCuoi(c);
    }

    // ===================== KV7 — BÁO CÁO VỀ NGƯỜI =====================
    function kv7Html(c) {
        const v = c.v, d = kvNhanKhauChon(c) || kvDoiTuongChon(c) || {}, ch = c.ch; let h = kvDauBC(c, 'KV7');
        h += kvGiua('<b style="font-size:15pt">BÁO CÁO VỀ NGƯỜI</b>', { m: '10pt 0 0 0' }) + kvKinhGui(c);
        const L2 = (a, wa, b) => kvTab([{ w: wa, h: a, ld: true }, { w: 16 - wa, h: b, ld: true }], { m: '0 0 2pt 0' });
        h += L2('Tôi: ' + E(ch.canBoTen), 10.3, '; Cấp bậc ' + E(ch.capBac));
        h += L2('Địa bàn phụ trách: ' + E(ch.khuVucPT || v.diaBan), 10.3, '; Chức vụ ' + E(ch.chucVu));
        h += kvTab([{ w: 11.8, h: 'Đơn vị công tác: ' + E(ch.donViCB), ld: true }, { w: 4.2, a: 'r', h: 'báo cáo về người như sau:' }], { m: '0 0 2pt 0' });
        h += kvTab([{ w: 7.3, h: '1. Họ và tên: ' + E(T(d.hoTen).toUpperCase()), ld: true }, { w: 8.7, a: 'r', h: '<i>(người có hành vi vi phạm pháp luật hoặc có nghi vấn);</i>' }], { m: '0 0 2pt 0' });
        h += kvDongVB('2. Tên gọi khác: ' + E(d.tenGoiKhac));
        const ns = kvTach(d.sinhNgay);
        h += kvTab([{ w: 3.6, h: '3. Sinh ngày:' + E(ns.d), ld: true }, { w: 2.4, h: ' tháng:' + E(ns.m), ld: true }, { w: 2.8, h: ' năm:' + E(ns.y), ld: true }, { w: 7.2, h: ', Nơi sinh: ' + E(v.noiSinh), ld: true }], { m: '0 0 2pt 0' });
        h += kvTab([{ w: 3.7, h: 'Giới tính:' + E(d.gioiTinh), ld: true }, { w: 3.8, h: '; Dân tộc:' + E(d.danToc), ld: true }, { w: 4.0, h: '; Tôn giáo:' + E(d.tonGiao), ld: true }, { w: 4.5, h: '; Quốc tịch:' + E(d.quocTich), ld: true }], { m: '0 0 2pt 0' });
        const nc = kvTach(d.ngayCap);
        h += kvTab([{ w: 12.0, h: '4. Số ĐDCN/Hộ chiếu/Giấy tờ tùy thân khác:' + E(d.soDinhDanh), ld: true }, { w: 4.0, a: 'r', h: 'cấp ngày ' + (nc.y ? nc.d + '/' + nc.m + '/' + nc.y : '...../...../.......') + ';' }], { m: '0 0 2pt 0' });
        h += kvDongVB('Nơi cấp:' + E(d.noiCap)) + kvDongVB('5. Quê quán:' + E(d.queQuan)) + kvDongVB('6. Nơi thường trú:' + E(d.noiThuongTru)) + kvDongVB('7. Nơi ở hiện tại:' + E(d.noiOHienTai)) + kvDongVB('8. Nghề nghiệp và nơi làm việc:' + E(d.ngheNghiep)) + kvCham(16, { m: '0 0 2pt 0' });
        h += kvGiua('<b>I. NỘI DUNG</b>', { m: '4pt 0 2pt 0' }) + kvDoanVB(v.noiDung, 14);
        h += kvGiua('<b>II. Ý KIẾN NHẬN XÉT VÀ ĐỀ XUẤT</b>', { m: '6pt 0 2pt 0' }) + kvDoanVB(v.yKien, 8);
        const P = ['<i>' + kvNgayDong(c, v.ngay) + '</i>', '<b>NGƯỜI BÁO CÁO</b>', '<i>(Ký, ghi rõ họ tên hoặc ký số)</i>', '', '', '', '', T(ch.canBoTen) ? '<b>' + E(ch.canBoTen) + '</b>' : ''];
        P.forEach((x, i) => { h += kvTab([{ w: 7.6 }, { w: 8.4, a: 'c', h: x }], { m: i === 0 ? '6pt 0 0 0' : '0', kn: i < P.length - 1 }); });
        h += kvGiua('<b>III. Ý KIẾN CỦA THỦ TRƯỞNG ĐƠN VỊ</b>', { m: '18pt 0 2pt 0' });
        for (let i = 0; i < 8; i++) h += kvCham(16, { m: '0 0 2pt 0' });
        const Q = ['<i>......................, ngày.......tháng........ năm............</i>', '<i>(Ký, ghi rõ họ tên và đóng dấu hoặc ký số)</i>', '', '', '', '', T(ch.truongCA) ? '<b>' + E(ch.truongCA) + '</b>' : ''];
        Q.forEach((x, i) => { h += kvTab([{ w: 6.4 }, { w: 9.6, a: 'c', h: x }], { m: i === 0 ? '4pt 0 0 0' : '0', kn: i < Q.length - 1 }); });
        return h + kvChuThichCuoi(c);
    }

    // ===================== KV9 — BÁO CÁO THỐNG KÊ TÌNH HÌNH ĐỊA BÀN, LỰC LƯỢNG CSKV (A3 ngang) =====================
    const KV9_B = [
        { cols: [6.3, 7.4, 7.3, 7.3, 11.1, 8.3, 6.4, 12.8, 20.2, 12.9], hdr: [[{ t: 'Địa bàn cấp xã', cs: 4 }, { t: 'Xã, phường<br>biên giới', rs: 2 }, { t: 'Địa bàn tổ dân phố, thôn', cs: 5 }], [{ t: 'Tổng số' }, { t: 'Xã', thuong: 1 }, { t: 'Phường', thuong: 1 }, { t: 'Đặc khu', thuong: 1 }, { t: 'Tổng số' }, { t: 'Tổ dân phố', thuong: 1 }, { t: 'Thôn', thuong: 1 }, { t: 'Thôn, Tổ dân phố ở xã, phường biên giới', thuong: 1 }, { t: 'Thôn, Tổ dân phố ở đảo', thuong: 1 }]], so: kvSo(10), n: 1 },
        { cols: [6.3, 5.3, 5.3, 5.3, 8.9, 8.8, 8.6, 3.8, 5.3, 5.3, 5.3, 5.3, 5.3, 5.3, 5.3, 5.3, 5.3], hdr: [[{ cheo: ['Nội<br>dung', 'Phân<br>loại'], rs: 3 }, { t: 'Biên chế', cs: 3 }, { t: 'Chỉ huy<br>kiêm phụ trách<br>địa bàn', rs: 3 }, { t: 'Đảng viên', rs: 3 }, { t: 'Người dân tộc<br>thiểu số', rs: 3 }, { t: 'Nữ', rs: 3 }, { t: 'Phụ trách địa bàn theo tổ dân phố/thôn', cs: 9 }], [{ t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'CSKV', rs: 2, thuong: 1 }, { t: 'Thực hiện<br>công tác<br>CSKV', rs: 2, thuong: 1 }, { t: 'Theo tổ dân phố/thôn', cs: 4, thuong: 1 }, { t: 'Theo hộ', cs: 5, thuong: 1 }], ['&lt;1', '1 - 3', '&gt; 3 - 5', '&gt; 5', '&lt; 150', '&gt; 150 -<br>300', '&gt; 300 -<br>600', '&gt; 600 -<br>800', '&gt; 800'].map(t => ({ t, thuong: 1 }))], so: kvSo(17), nhan: ['CAX', 'CAP', 'CA Đặc khu'], n: 3 },
        { cols: [8.33, 8.33, 8.33, 8.33, 8.34, 8.33, 8.33, 8.33, 8.34, 8.33, 8.33, 8.35], hdr: [[{ t: 'Phân loại Cảnh sát khu vực', cs: 5 }, { t: 'Thời gian phụ trách địa bàn (năm)', cs: 4 }, { t: 'Độ tuổi', cs: 3 }], ['Loại 1', 'Loại 2', 'Loại 3', 'Loại 4', 'Chưa phân loại', '&lt; 1', '1 - 3', '3 - 5', '&gt; 5', '&lt; 30', '30 - 50', '&gt; 50'].map(t => ({ t, thuong: 1 }))], so: kvSo(29).slice(17), n: 3 },
        { cols: [9.1, 9.1, 9.1, 9.1, 9.1, 9.05, 9.1, 9.1, 9.1, 9.1, 9.05], hdr: [[{ t: 'Trình độ đào tạo', cs: 5 }, { t: 'Ngành đào tạo', cs: 3 }, { t: 'Cấp bậc', cs: 3 }], [{ t: 'Trên Đại học', rs: 2, thuong: 1 }, { t: 'Đại học', rs: 2, thuong: 1 }, { t: 'Cao đẳng', rs: 2, thuong: 1 }, { t: 'Trung cấp', rs: 2, thuong: 1 }, { t: 'Chưa đào tạo', rs: 2, thuong: 1 }, { t: 'QLHC về TTXH', rs: 2, thuong: 1 }, { t: 'Khác', cs: 2, thuong: 1 }, { t: 'Hạ sĩ quan', rs: 2, thuong: 1 }, { t: 'Cấp úy', rs: 2, thuong: 1 }, { t: 'Cấp tá', rs: 2, thuong: 1 }], [{ t: 'Đã tập huấn NV<br>QLHC về TTXH', thuong: 1 }, { t: 'Chưa tập huấn', thuong: 1 }]], so: kvSo(40).slice(29), n: 3 },
        { cols: [7.1, 7.1, 7.1, 7.2, 7.1, 7.1, 7.1, 7.1, 7.1, 7.1, 7.4, 7.1, 7.1, 7.2], hdr: [[{ t: 'Khen thưởng', cs: 5 }, { t: 'Kỷ luật', cs: 5 }, { t: 'Truy tố', rs: 2 }, { t: 'Gặp nguy hiểm khi thi hành nhiệm vụ', cs: 3 }], ['Nhà nước,<br>Chính phủ', 'Bộ Công an', 'UBND cấp<br>tỉnh', 'Giám đốc<br>Công an<br>cấp tỉnh', 'UBND cấp xã', 'Khiển trách', 'Cảnh cáo', 'Hạ bậc lương', 'Giáng cấp', 'Tước danh<br>hiệu CAND', 'Bị chống đối', 'Bị thương', 'Hy sinh'].map(t => ({ t, thuong: 1 }))], so: kvSo(54).slice(40), n: 3 }
    ];
    function kv9Html(c) {
        const v = c.v, M = kvDongMau('KV9'); let h = '';
        const D = [[`CÔNG AN${c.xa ? ' ' + E(c.xa) : '.................................................'}`, '<b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b>', M[0]], [`(1)${T(v.soCV) ? E(v.soCV) : '.................................................'}`, '<b><u>Độc lập - Tự do - Hạnh phúc</u></b>', M[1]], ['', '', M[2]], ['', '', M[3]]];
        h += kvKhungMau('KV9', 'a3');
        D.slice(0, 2).forEach((r, i) => { h += kvTab([{ w: 9.4, h: r[0] }, { w: 4.2 }, { w: 15.4, a: 'c', h: r[1] }], { fs: 12, lh: '17pt' }); });
        const tu = kvTach(v.tuNgay), den = kvTach(v.denNgay);
        h += kvGiua('<b style="font-size:16pt">BÁO CÁO THỐNG KÊ TÌNH HÌNH ĐỊA BÀN, LỰC LƯỢNG CẢNH SÁT KHU VỰC</b>', { m: '14pt 0 0 0' });
        h += kvGiua(`<i style="font-size:14pt">(Từ ngày${tu.y ? ' ' + tu.d + '/' + tu.m + '/' + tu.y : '............../......./............'} đến ngày${den.y ? ' ' + den.d + '/' + den.m + '/' + den.y : '............/.........../..........'})</i>`, { m: '0 0 10pt 0' });
        const bang = (b, fsH) => kvBang({ cols: b.cols, hdr: b.hdr, so: b.so, rows: Array.from({ length: b.n }, (_, i) => (b.nhan ? [b.nhan[i]] : []).concat(new Array(b.cols.length - (b.nhan ? 1 : 0)).fill(''))), h: b.n === 1 ? '1.0cm' : '0.9cm', fs: 12, fsH: fsH || 12, can: new Array(b.cols.length).fill('c') });
        h += kvP('<b>1. Địa bàn</b>', { fs: 12, m: '0 0 2pt 0.5cm' }) + bang(KV9_B[0]);
        h += kvP('<b>2. Lực lượng Cảnh sát khu vực</b>', { fs: 12, m: '6pt 0 2pt 0.5cm' }) + bang(KV9_B[1]) + kvP('&nbsp;', { fs: 6 }) + bang(KV9_B[2]) + kvP('&nbsp;', { fs: 6 }) + bang(KV9_B[3]);
        h += NGAT + bang(KV9_B[4]);
        h += kvP('<b>3. Kiến nghị, đề xuất</b>', { fs: 12, m: '4pt 0 2pt 0.5cm' });
        const kn = String(v.kienNghi || '').split(/\n+/).map(T).filter(Boolean);
        h += kn.length ? kn.map(x => kvP(E(x), { a: 'justify', ti: '1cm', fs: 12 })).join('') : [0, 1, 2].map(() => kvCham(38, { m: '0 0 3pt 0' })).join('');
        const R = [['', '<i>' + (v.ngay ? kvNgayDong(c, v.ngay) : '..............................., ngày.............. tháng.......... năm..........') + '</i>'], ['<b>CÁN BỘ LẬP BIỂU</b>', '<b>THỦ TRƯỞNG ĐƠN VỊ</b>'], ['<i>(Ký, ghi rõ họ tên, chức danh hoặc chữ ký số)</i>', '<i>(Ký, ghi rõ họ tên và đóng dấu hoặc chữ ký số)</i>'], ['', ''], ['', ''], ['', ''], ['', ''], [T(c.ch.canBoTen) ? '<b>' + E(c.ch.canBoTen) + '</b>' : '', T(c.ch.truongCA) ? '<b>' + E(c.ch.truongCA) + '</b>' : '']];
        R.forEach((r, i) => { h += kvTab([{ w: 14, a: 'c', h: r[0] }, { w: 10 }, { w: 14, a: 'c', h: r[1] }], { fs: 12, m: i === 0 ? '6pt 0 0 0' : '0', kn: i < R.length - 1 }); });
        h += kvP('<b><i>Ghi chú:</i></b> <i>Đối với các số liệu thống kê từ cột 41 đến 54 phải thống kê rõ họ, tên, cấp bậc, đơn vị công tác và lý do được khen thưởng, bị xử lý kỷ luật, truy tố, gặp nguy hiểm khi thi hành nhiệm vụ của CSKV, chỉ huy kiêm phụ trách địa bàn.</i>', { a: 'justify', ti: '0.5cm', fs: 12, m: '18pt 0 3pt 0' });
        const gc = String(v.ghiChu || '').split(/\n+/).map(T).filter(Boolean);
        h += gc.length ? gc.map(x => kvP(E(x), { a: 'justify', ti: '1cm', fs: 12 })).join('') : Array.from({ length: 9 }, () => kvCham(38, { m: '0 0 3pt 0' })).join('');
        if (c.ct) h += kvP('<i>(1): Số công văn của Công an cấp xã, tỉnh</i>', { fs: 10, m: '10pt 0 0 0' });
        return h;
    }
    function kv9Xlsx(c) {
        const wb = new ExcelJS.Workbook(), ten = ['1. Dia ban', '2a. Luc luong CSKV', '2b. Phan loai, thoi gian, tuoi', '2c. Trinh do, cap bac', '2d. Khen thuong, ky luat'];
        const td = ['1. Địa bàn', '2. Lực lượng Cảnh sát khu vực', '2. Lực lượng CSKV (tiếp): phân loại, thời gian phụ trách, độ tuổi', '2. Lực lượng CSKV (tiếp): trình độ, ngành đào tạo, cấp bậc', '2. Lực lượng CSKV (tiếp): khen thưởng, kỷ luật, truy tố, gặp nguy hiểm'];
        KV9_B.forEach((b, i) => {
            const hdr = b.hdr.map(r => r.map(x => x.cheo ? { t: 'Nội dung / Phân loại', rs: x.rs } : x));
            kvXlsSheet(wb, ten[i], { tieuDe: 'BÁO CÁO THỐNG KÊ TÌNH HÌNH ĐỊA BÀN, LỰC LƯỢNG CẢNH SÁT KHU VỰC', phu: [td[i], kvXlsPhu(c, 'KV9')[0], '(Từ ngày ' + (kvNgay(c.v.tuNgay) || '……') + ' đến ngày ' + (kvNgay(c.v.denNgay) || '……') + ')'], cols: b.cols.map(w => Math.max(9, Math.round(w * 1.6))), hdr, so: b.so, rows: Array.from({ length: b.n }, (_, k) => (b.nhan ? [b.nhan[k]] : []).concat(new Array(b.cols.length - (b.nhan ? 1 : 0)).fill(''))), a3: true });
        });
        return { wb, ten: 'KV9_Bao_cao_thong_ke_' + kvHomNay() + '.xlsx', dem: '5 bảng' };
    }

    // ===================== KV10 — SỔ NHẬT KÝ QUẢN LÝ ĐỊA BÀN =====================
    const KV10_COT = [3.9, 10.9, 9.2, 19.2, 6.3, 8.9, 6.6, 8.2, 7.3, 6.3, 6.3, 6.9];
    const KV10_HDR = [[{ t: 'TT', rs: 2 }, { t: 'Thời gian', rs: 2 }, { t: 'Nguồn<br>thông tin', rs: 2 }, { t: 'Thông tin, tài liệu, tình<br>hình, vụ, việc, hiện tượng<br>liên quan đến ANTT', rs: 2 }, { t: 'Tính chất thông tin, tài liệu,<br>tình hình, vụ, việc, hiện tượng', cs: 3 }, { t: 'Xử lý', cs: 4 }, { t: 'Ghi<br>chú', rs: 2 }], [{ t: 'Chính<br>trị' }, { t: 'TTATXH' }, { t: 'Khác' }, { t: 'Xác minh<br>thông tin' }, { t: 'Viết báo<br>cáo' }, { t: 'Kết<br>quả' }, { t: 'Lưu tin' }]];
    // Nhật ký địa bàn: tải 1 lần khi mở hộp thoại (trong phạm vi được phân quyền), lọc theo kỳ khi dựng mẫu
    let kvNKCache = null;
    // (v2026.12.29) tiết kiệm lượt đọc: tải lại nhật ký tối đa 1 lần / 2 phút (lamMoi === 2: bắt buộc tải lại ngay)
    let kvNKLuc = 0;
    async function kvTaiNK(lamMoi) {
        if (kvNKCache && (!lamMoi || (lamMoi !== 2 && Date.now() - kvNKLuc < 120000))) return kvNKCache;
        kvNKLuc = Date.now();
        let ds = [];
        try {
            if (typeof CHE_DO_FIREBASE !== 'undefined' && CHE_DO_FIREBASE && typeof dbFirestore !== 'undefined' && dbFirestore) {
                const snap = await apDungPhamViCSKV(dbFirestore.collection('nhat_ky_dia_ban').where('phuong', '==', khuVucHienTai)).get();
                ds = snap.docs.map(d => Object.assign({ id: d.id }, d.data()));
            } else if (typeof danhSachNhatKyDiaBan !== 'undefined') ds = danhSachNhatKyDiaBan.slice();
        } catch (e) { ds = (typeof danhSachNhatKyDiaBan !== 'undefined') ? danhSachNhatKyDiaBan.slice() : []; kvNKLoi = 'Không tải được nhật ký địa bàn (' + (e.message || e.code) + ').'; }
        kvNKCache = ds; return ds;
    }
    let kvNKLoi = '';
    function kvTrongKy(ngay, tu, den) { const d = kvDate(ngay); if (!d) return false; const n = new Date(d.getFullYear(), d.getMonth(), d.getDate()); return (!tu || n >= tu) && (!den || n <= den); }
    async function kvTaiTheoKy(c) {
        const tu = kvDate(c.v.tuNgay), den = kvDate(c.v.denNgay), all = await kvTaiNK();
        if (kvNKLoi) c._loi = kvNKLoi;
        return all.filter(x => kvTrongKy(x.ngayXayRa, tu, den)).sort((a, b) => String(a.ngayXayRa || '').localeCompare(String(b.ngayXayRa || '')));
    }
    const kvLaCT = x => /chính trị|an ninh quốc gia/i.test(T(x.loaiVu));
    const kvLaTT = x => !kvLaCT(x) && /an ninh trật tự|vi phạm hành chính|tệ nạn|hình sự|trộm|cướp|đánh nhau/i.test(T(x.loaiVu) + ' ' + T(x.tieuDe));
    function kv10Dong(ds) {
        return ds.map((x, i) => {
            const tc = kvLaCT(x) ? 0 : kvLaTT(x) ? 1 : 2, xl = x.xuLy || {};
            const nd = [T(x.tieuDe), T(x.moTa), T(x.diaChi) ? 'Địa điểm: ' + T(x.diaChi) : ''].filter(Boolean).join('. ');
            return [String(i + 1), kvNgay(x.ngayXayRa), T(x.nguonTin), nd, tc === 0 ? 'x' : '', tc === 1 ? 'x' : '', tc === 2 ? 'x' : '', xl.xacMinh ? 'x' : '', xl.baoCao ? 'x' : '', T(x.trangThai), xl.luuTin ? 'x' : '', [T(x.phanLoai) && x.phanLoai !== 'Vụ việc xảy ra' ? x.phanLoai : '', tc === 2 ? T(x.loaiVu) : ''].filter(Boolean).join('; ')];
        });
    }
    function kv10Html(c, xem) {
        const v = c.v, bo = kvPhan(v); let h = '', coTrang = false;
        const them = s => { if (coTrang) h += NGAT; h += s; coTrang = true; };
        if (bo.bia) them(kvBia(c, { ma: 'KV10', tieuDe: ['SỔ NHẬT KÝ QUẢN LÝ ĐỊA BÀN'], coTieuDe: 28, duoiPhaiTren: [['HỌ VÀ TÊN CÁN BỘ QUẢN LÝ: ', c.ch.canBoTen], ['ĐỊA BÀN: ', v.diaBan]] }));
        if (bo.canbo) them(kvTrangCanBo(c, { hoTen: 'Họ và tên cán bộ quản lý' }));
        if (bo.noidung) {
            let dong = kv10Dong(c._nk || []); const n = 12; if (xem) dong = dong.slice(0, n);
            const soTrang = Math.max(1, Math.ceil(dong.length / n));
            for (let p = 0; p < soTrang; p++) {
                const ph = dong.slice(p * n, p * n + n).map(r => r.map(E));
                const cao = ph.length ? '1.15cm' : '13.4cm'; if (!ph.length) ph.push(new Array(12).fill(''));
                them(kvGiua('<b style="font-size:16pt">THÔNG TIN, TÀI LIỆU, VỤ, VIỆC, HIỆN TƯỢNG</b>') + kvGiua('<b style="font-size:16pt">LIÊN QUAN ĐẾN AN NINH, TRẬT TỰ TRÊN ĐỊA BÀN</b>', { m: '0 0 3pt 0' }) +
                    kvBang({ cols: KV10_COT, hdr: KV10_HDR, so: kvSo(12), rows: ph, h: cao, fs: 10, fsH: 10.5, can: ['c', 'c', 'l', 'l', 'c', 'c', 'c', 'c', 'c', 'l', 'c', 'l'] }));
            }
        }
        c._tong = (c._nk || []).length + ' sự vụ';
        return h;
    }
    function kv10Xlsx(c) {
        const wb = new ExcelJS.Workbook(), dong = kv10Dong(c._nk || []);
        kvXlsSheet(wb, 'So nhat ky QL dia ban', { tieuDe: 'THÔNG TIN, TÀI LIỆU, VỤ, VIỆC, HIỆN TƯỢNG LIÊN QUAN ĐẾN AN NINH, TRẬT TỰ TRÊN ĐỊA BÀN', phu: kvXlsPhu(c, 'KV10'), cols: [5, 12, 14, 50, 8, 9, 8, 11, 10, 14, 9, 14], hdr: KV10_HDR, so: kvSo(12), rows: dong });
        kvXlsCanBo(wb, c, { hoTen: 'Họ và tên cán bộ quản lý' });
        return { wb, ten: 'KV10_So_nhat_ky_quan_ly_dia_ban_' + kvHomNay() + '.xlsx', dem: dong.length + ' sự vụ' };
    }

    // ===================== KV8 — BÁO CÁO TÌNH HÌNH, KẾT QUẢ CÔNG TÁC CỦA CSKV (A4 ngang) =====================
    // Cấu trúc 9 bảng lấy nguyên từ file mẫu KV8 của đơn vị (gộp ô, độ rộng cột).
    const KV8_SPEC = [{"w": [9.2, 6.18, 6.16, 8.4, 6.12, 8.38, 6.14, 6.14, 8.4, 7.12, 7.12, 6.12, 6.12, 8.4], "b": [{"hdr": [[["Nội dung\n\n\n\nPhân loại", 1, 2], ["TIN NẮM ĐƯỢC", 3, 1], ["TIN CÓ GIÁ TRỊ", 2, 1], ["VỤ VIỆC XẢY RA", 3, 1], ["KHIẾU KIỆN", 2, 1], ["VỤ VIỆC ĐÃ \nGIẢI QUYẾT", 3, 1]], [["Tổng số", 1, 1], ["Chính trị", 1, 1], ["TTATXH", 1, 1], ["Chính trị", 1, 1], ["TTATXH", 1, 1], ["Tổng số", 1, 1], ["Chính trị", 1, 1], ["TTATXH", 1, 1], ["Số vụ", 1, 1], ["Số người", 1, 1], ["Tổng số", 1, 1], ["Chính trị", 1, 1], ["TTATXH", 1, 1]]], "num": [["(1)", 1, 1], ["(2)", 1, 1], ["(3)", 1, 1], ["(4)", 1, 1], ["(5)", 1, 1], ["(6)", 1, 1], ["(7)", 1, 1], ["(8)", 1, 1], ["(9)", 1, 1], ["(10)", 1, 1], ["(11)", 1, 1], ["(12)", 1, 1], ["(13)", 1, 1], ["(14)", 1, 1]], "tpl": [1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1], "label": true}]}, {"w": [6.26, 2.95, 3.31, 2.85, 3.41, 2.73, 3.53, 2.6, 3.66, 2.47, 3.79, 2.35, 3.92, 2.22, 4.04, 3.47, 2.79, 4.35, 1.91, 6.26, 0.64, 5.62, 0.36, 5.9, 3.3, 2.96, 4.55, 1.71, 5.8, 0.3], "b": [{"hdr": [[["Nội dung\n\n\n\nPhân loại", 2, 3], ["KỲ TRƯỚC CHUYỂN SANG", 4, 1], ["KỲ NÀY", 4, 1], ["PHÂN LOẠI", 19, 1]], [["Số vụ", 2, 2], ["Số người", 2, 2], ["Số vụ", 2, 2], ["Số người", 2, 2], ["Sinh hoạt", 2, 2], ["Đất đai", 2, 2], ["Kinh tế", 7, 1], ["Tình ái", 2, 2], ["Tranh chấp quyền nuôi dưỡng, chăm sóc", 2, 2], ["Chế độ chính sách", 2, 2], ["Dân tộc, tôn giáo", 2, 2]], [["Tín dụng đen", 2, 1], ["Phường, hụi,...", 2, 1], ["Mâu thuẫn kinh tế khác", 3, 1]]], "num": [["(1)", 2, 1], ["(2)", 2, 1], ["(3)", 2, 1], ["(4)", 2, 1], ["(5)", 2, 1], ["(6)", 2, 1], ["(7)", 2, 1], ["(8)", 2, 1], ["(9)", 2, 1], ["(10)", 3, 1], ["(11)", 2, 1], ["(12)", 2, 1], ["(13)", 2, 1], ["(14)", 2, 1]], "tpl": [2, 2, 2, 2, 2, 2, 2, 2, 2, 3, 2, 2, 2, 2], "label": true}, {"hdr": [[["PHÂN LOẠI", 11, 1], ["MÂU THUẪN KÉO DÀI", 4, 1], ["BIỆN PHÁP GIẢI QUYẾT", 7, 1], ["KẾT QUẢ GIẢI QUYẾT", 8, 1]], [["Băng, nhóm", 1, 2], ["Khác", 10, 1], ["Số vụ", 2, 2], ["Số người", 2, 2], ["Xử lý hình sự", 2, 2], ["Xử lý\nhành chính", 2, 2], ["Hòa giải", 1, 2], ["Biện pháp khác", 2, 2], ["Đã giải quyết", 4, 1], ["Đang giải quyết", 2, 2], ["Chưa giải quyết", 2, 2]], [["Giáo dục", 2, 1], ["Y tế", 2, 1], ["Giao thông", 2, 1], ["Môi trường", 2, 1], ["Khác", 2, 1], ["Ổn định", 2, 1], ["Chưa ổn định", 2, 1]]], "num": [["(15)", 1, 1], ["(16)", 2, 1], ["(17)", 2, 1], ["(18)", 2, 1], ["(19)", 2, 1], ["(20)", 2, 1], ["(21)", 2, 1], ["(22)", 2, 1], ["(23)", 2, 1], ["(24)", 2, 1], ["(25)", 1, 1], ["(26)", 2, 1], ["(27)", 2, 1], ["(28)", 2, 1], ["(29)", 2, 1], ["(30)", 2, 1]], "tpl": [1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 1, 2, 2, 2, 2, 2], "label": false}]}, {"w": [6.56, 2.44, 2.58, 3.96, 2.51, 4.21, 4.13, 4.55, 2.64, 1.95, 8.46, 5.55, 0.96, 4.68, 0.93, 4.2, 1.53, 3.59, 4.64, 0.88, 6.52, 0.9, 8.99, 2.81, 2.75, 7.07], "b": [{"hdr": [[["Nội dung\n\n\n\n\n\n\n\nPhân loại", 2, 3], ["HỘ GIA ĐÌNH/ DIỆN CƯ TRÚ KHÁC", 12, 1], ["NHÂN KHẨU", 12, 1]], [["Tổng số", 2, 2], ["Thường trú", 4, 1], ["Tạm trú", 2, 2], ["Thực tế sinh sống nhưng không đủ điều kiện đăng kí thường trú, tạm trú, chưa khai báo thông tin về cư trú", 2, 2], ["Người nước ngoài", 2, 2], ["Tổng số", 2, 2], ["Nữ", 2, 2], ["Đủ 14 tuổi trở lên", 2, 2], ["Thường trú", 6, 1]], [["Tổng số", 2, 1], ["Không sinh sống tại nơi ĐK thường trú", 2, 1], ["Tổng số", 1, 1], ["Không cư trú tại nơi ĐK thường trú", 2, 1], ["Nữ", 2, 1], ["Đủ 14 tuổi trở lên", 1, 1]]], "num": [["(1)", 2, 1], ["(2)", 2, 1], ["(3)", 2, 1], ["(4)", 2, 1], ["(5)", 2, 1], ["(6)", 2, 1], ["(7)", 2, 1], ["(8)", 2, 1], ["(9)", 2, 1], ["(10)", 2, 1], ["(11)", 1, 1], ["(12)", 2, 1], ["(13)", 2, 1], ["(14)", 1, 1]], "tpl": [2, 2, 2, 2, 2, 2, 2, 2, 2, 2, 1, 2, 2, 1], "label": true}, {"hdr": [[["NHÂN KHẨU", 17, 1], ["KIỂM TRA CƯ TRÚ", 9, 1]], [["Tạm trú", 5, 1], ["Thực tế sinh sống nhưng không đủ điều kiện đăng kí thường trú, tạm trú; chưa khai báo thông tin về cư trú", 6, 1], ["Người nước ngoài", 2, 2], ["Lưu trú", 2, 2], ["Tạm vắng", 2, 2], ["Số lượt", 2, 2], ["NK", 3, 2], ["Xử lý vi phạm", 4, 1]], [["Tổng số", 1, 1], ["Nữ", 2, 1], ["Đủ 14 tuổi trở lên", 2, 1], ["Tổng số", 2, 1], ["Nữ", 2, 1], ["Đủ 14 tuổi trở lên", 2, 1], ["Số vi phạm", 2, 1], ["Đã xử lý", 2, 1]]], "num": [["(15)", 1, 1], ["(16)", 2, 1], ["(17)", 2, 1], ["(18)", 2, 1], ["(19)", 2, 1], ["(20)", 2, 1], ["(21)", 2, 1], ["(22)", 2, 1], ["(23)", 2, 1], ["(24)", 2, 1], ["(25)", 3, 1], ["(26)", 2, 1], ["(27)", 2, 1]], "tpl": [1, 2, 2, 2, 2, 2, 2, 2, 2, 2, 3, 2, 2], "label": false}]}, {"w": [4.64, 2.4, 2.48, 2.08, 1.54, 5.86, 0.72, 1.06, 5.56, 2.16, 2.58, 4.0, 1.12, 1.76, 2.84, 5.74, 0.64, 0.28, 8.26, 1.24, 1.02, 4.74, 1.9, 1.84, 6.36, 0.38, 2.76, 5.44, 1.9, 2.16, 2.22, 0.84, 11.48], "b": [{"hdr": [[["Nội dung\n\n\n\n\n\n\nPhân \nloại", 2, 4], ["ĐỐI TƯỢNG ĐANG QUẢN LÝ", 31, 1]], [["ĐỐI TƯỢNG QUẢN LÝ THEO QUY ĐỊNH CỦA PHÁP LUẬT", 31, 1]], [["Tổng số đối tượng", 2, 2], ["BIỆN PHÁP ÁP DỤNG", 29, 1]], [["Tổng số đối tượng theo biện pháp áp dụng", 3, 1], ["Cấm đi khỏi nơi cư trú", 2, 1], ["Tạm hoãn xuất cảnh", 2, 1], ["Bảo lĩnh", 1, 1], ["Đặt tiền để bảo đảm", 3, 1], ["Người bị kết án phạt tù đang tại ngoại", 2, 1], ["Người được hoãn chấp hành án phạt tù", 2, 1], ["Tạm đình chỉ chấp hành án phạt tù", 3, 1], ["Người bị kết án phạt tù được hưởng án treo trong thời gian thử thách", 3, 1], ["Người đang chấp hành án phạt cải tạo không giam giữ, cấm cư trú", 4, 1], ["Quản chế", 2, 1], ["Cấm đảm nhiệm chức vụ, cấm hành nghề hoặc làm công việc nhất định", 2, 1]]], "num": [["(1)", 2, 1], ["(2)", 2, 1], ["(3)", 3, 1], ["(4)", 2, 1], ["(5)", 2, 1], ["(6)", 1, 1], ["(7)", 3, 1], ["(8)", 2, 1], ["(9)", 2, 1], ["(10)", 3, 1], ["(11)", 3, 1], ["(12)", 4, 1], ["(13)", 2, 1], ["(14)", 2, 1]], "tpl": [2, 2, 3, 2, 2, 1, 3, 2, 2, 3, 3, 4, 2, 2], "label": true}, {"hdr": [[["ĐỐI TƯỢNG ĐANG QUẢN LÝ", 33, 1]], [["ĐỐI TƯỢNG QUẢN LÝ THEO QUY ĐỊNH CỦA PHÁP LUẬT", 33, 1]], [["BIỆN PHÁP ÁP DỤNG", 33, 1]], [["Tước một số quyền công dân", 1, 1], ["Người được tha tù trước thời hạn có điều kiện trong thời gian thử thách", 4, 1], ["Người bị áp dụng biện pháp giáo dục tại xã, phường, đặc khu", 3, 1], ["Người bị quản lý trong thời gian làm thủ tục xem xét, quyết định áp dụng đưa vào trường giáo dưỡng, đưa vào cơ sở giáo dục bắt buộc, đưa vào cơ sở cai nghiện bắt buộc", 5, 1], ["Người được hoãn chấp hành quyết định đưa vào trường giáo dưỡng, cơ sở giáo dục bắt buộc, cơ sở cai nghiện bắt buộc", 3, 1], ["Người được tạm đình chỉ chấp hành phần thời gian còn lại tại trường giáo dưỡng, cơ sở giáo dục bắt buộc, cơ sở cai nghiện bắt buộc", 5, 1], ["Người sử dụng trái phép chất ma tuý", 2, 1], ["Người thuộc diện quản lý sau cai nghiện ma tuý tại nơi cư trú", 3, 1], ["Người cai nghiện ma túy tự nguyện tại gia đình, cộng đồng", 2, 1], ["Người chấp hành biện pháp xử lý chuyển hướng tại cộng đồng", 4, 1], ["Người chưa thành niên được áp dụng biện pháp thay thế xử lý vi phạm hành chính quản lý tại gia đình, giáo dục dựa vào cộng đồng", 1, 1]]], "num": [["(15)", 1, 1], ["(16)", 4, 1], ["(17)", 3, 1], ["(18)", 5, 1], ["(19)", 3, 1], ["(20)", 5, 1], ["(21)", 2, 1], ["(22)", 3, 1], ["(23)", 2, 1], ["(24)", 4, 1], ["(25)", 1, 1]], "tpl": [1, 4, 3, 5, 3, 5, 2, 3, 2, 4, 1], "label": false}, {"hdr": [[["ĐỐI TƯỢNG ĐANG QUẢN LÝ", 33, 1]], [["ĐỐI TƯỢNG QUẢN LÝ THEO YÊU CẦU NGHIỆP VỤ", 33, 1]], [["Tổng số đối tượng", 3, 2], ["Tổng số đối tượng theo diện quản lý", 3, 2], ["Chấp hành xong án phạt tù", 4, 2], ["Người được đặc xá", 4, 2], ["Đối tượng tệ nạn xã hội", 10, 1], ["Người chấp hành xong quyết định đưa vào trường giáo dưỡng trở về địa phương", 3, 2], ["Người chấp hành xong quyết định đưa vào Cơ sở giáo dục bắt buộc trở về địa phương", 3, 2], ["Đối tượng khác theo quy định", 3, 2]], [["Ma túy", 4, 1], ["Mại dâm", 2, 1], ["Cờ bạc", 4, 1]]], "num": [["(26)", 3, 1], ["(27)", 3, 1], ["(28)", 4, 1], ["(29)", 4, 1], ["(30)", 4, 1], ["(31)", 2, 1], ["(32)", 4, 1], ["(33)", 3, 1], ["(34)", 3, 1], ["(35)", 3, 1]], "tpl": [3, 3, 4, 4, 4, 2, 4, 3, 3, 3], "label": false}]}, {"w": [6.87, 1.06, 6.84, 2.54, 4.5, 4.04, 2.96, 2.78, 4.38, 0.52, 5.76, 0.84, 5.0, 2.22, 4.52, 2.76, 2.08, 4.82, 0.24, 5.88, 2.5, 2.34, 4.84, 1.3, 3.76, 4.98, 1.0, 3.66, 5.0], "b": [{"hdr": [[["ĐỐI TƯỢNG PHỐI HỢP QUẢN LÝ KHI CÓ YÊU CẦU", 27, 1], ["Số đối tượng đang truy nã của địa phương", 2, 3]], [["Tổng số", 2, 2], ["Sưu tra hình sự", 3, 1], ["Sưu tra kinh tế", 4, 1], ["Sưu tra ma túy", 5, 1], ["Sưu tra môi trường", 5, 1], ["Có tiền án về chính trị", 2, 2], ["Có tiền sự về chính trị", 3, 2], ["Bất mãn, cơ hội về chính trị", 3, 2]], [["Loại A", 1, 1], ["Loại B", 2, 1], ["Loại A", 2, 1], ["Loại B", 2, 1], ["Loại A", 3, 1], ["Loại B", 2, 1], ["Loại A", 2, 1], ["Loại B", 3, 1]]], "num": [["(36)", 2, 1], ["(37)", 1, 1], ["(38)", 2, 1], ["(39)", 2, 1], ["(40)", 2, 1], ["(41)", 3, 1], ["(42)", 2, 1], ["(43)", 2, 1], ["(44)", 3, 1], ["(45)", 2, 1], ["(46)", 3, 1], ["(47)", 3, 1], ["(48)", 2, 1]], "tpl": [2, 1, 2, 2, 2, 3, 2, 2, 3, 2, 3, 3, 2], "label": false}, {"hdr": [[["KẾT QUẢ QUẢN LÝ, GIÁO DỤC ĐỐI TƯỢNG", 20, 1], ["VẬN ĐỘNG ĐỐI TƯỢNG ĐẦU THÚ", 5, 1], ["BẮT ĐỐI TƯỢNG", 4, 1]], [["Gọi hỏi, giáo dục, răn đe", 1, 2], ["Kiểm điểm \nngười thi hành án hình sự tại cộng đồng", 3, 2], ["Kiểm kê, kiểm danh, kiểm diện người thi hành án hình sự tại cộng đồng", 2, 2], ["Vào trường giáo dưỡng", 4, 1], ["Vào cơ sở giáo dục bắt buộc", 3, 1], ["Vào cơ sở cai nghiện bắt buộc", 4, 1], ["Giáo dục tại xã, phường, đặc khu", 3, 1], ["Truy nã", 2, 2], ["Trốn thi hành án", 1, 2], ["Phạm pháp khác", 2, 2], ["Truy nã", 1, 2], ["Trốn thi hành án", 2, 2], ["Phạm pháp", 1, 2]], [["P. Hợp lập HS", 2, 1], ["Đã duyệt", 2, 1], ["P. Hợp lập HS", 1, 1], ["Đã duyệt", 2, 1], ["P. Hợp lập HS", 2, 1], ["Đã duyệt", 2, 1], ["Lập hồ sơ", 1, 1], ["Đã duyệt", 2, 1]]], "num": [["(49)", 1, 1], ["(50)", 3, 1], ["(51)", 2, 1], ["(52)", 2, 1], ["(53)", 2, 1], ["(54)", 1, 1], ["(55)", 2, 1], ["(56)", 2, 1], ["(57)", 2, 1], ["(58)", 1, 1], ["(59)", 2, 1], ["(60)", 2, 1], ["(61)", 1, 1], ["(62)", 2, 1], ["(63)", 1, 1], ["(64)", 2, 1], ["(65)", 1, 1]], "tpl": [1, 3, 2, 2, 2, 1, 2, 2, 2, 1, 2, 2, 1, 2, 1, 2, 1], "label": false}]}, {"w": [5.11, 4.32, 4.79, 3.94, 3.94, 4.34, 4.23, 4.92, 4.32, 4.09, 3.72, 4.77, 4.09, 4.38, 4.32, 7.61, 4.34, 4.31, 4.92, 4.36, 5.44, 3.72], "b": [{"hdr": [[["Nội dung\n\n\n\n\n\n\n\n\nPhân loại", 1, 3], ["THU THẬP THÔNG TIN TÀI LIỆU ĐỊA BÀN BỔ SUNG HỒ SƠ ĐTCB", 2, 1], ["PHỐI HỢP SƯU TRA", 2, 1], ["CƠ SỞ BÍ MẬT", 11, 1], ["HỘP THƯ BÍ MẬT", 4, 1], ["VAI ẢO", 2, 1]], [["Tổng số địa bàn quản lý", 1, 2], ["Số địa bàn đã thu thập thông tin tài liệu", 1, 2], ["Loại A", 1, 2], ["Loại B", 1, 2], ["Tổng số kỳ trước", 1, 2], ["Xây dựng mới", 1, 2], ["Thanh loại", 1, 2], ["Tổng số hiện nay", 1, 2], ["Phân loại", 5, 1], ["Tổng số tin", 1, 2], ["Số tin giá trị phục vụ phòng chống tội phạm", 1, 2], ["Tổng số kỳ trước", 1, 2], ["Xây dựng mới", 1, 2], ["Thanh loại", 1, 2], ["Tổng số hiện nay", 1, 2], ["Nghiệp vụ", 1, 2], ["Cơ sở bí mật", 1, 2]], [["Xuất sắc", 1, 1], ["Khá", 1, 1], ["Trung bình", 1, 1], ["Kém", 1, 1], ["Chưa phân loại", 1, 1]]], "num": [["(1)", 1, 1], ["(2)", 1, 1], ["(3)", 1, 1], ["(4)", 1, 1], ["(5)", 1, 1], ["(6)", 1, 1], ["(7)", 1, 1], ["(8)", 1, 1], ["(9)", 1, 1], ["(10)", 1, 1], ["(11)", 1, 1], ["(12)", 1, 1], ["(13)", 1, 1], ["(14)", 1, 1], ["(15)", 1, 1], ["(16)", 1, 1], ["(17)", 1, 1], ["(18)", 1, 1], ["(19)", 1, 1], ["(20)", 1, 1], ["(21)", 1, 1], ["(22)", 1, 1]], "tpl": [1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1], "label": true}]}, {"w": [9.35, 5.8, 2.28, 4.5, 7.82, 4.48, 3.8, 7.54, 5.18, 2.48, 7.6, 6.44, 1.5, 8.3, 7.0, 1.28, 7.54, 7.12], "b": [{"hdr": [[["Nội dung\n\n\n\nPhân loại", 1, 2], ["CƠ SỞ KINH DOANH NGÀNH, NGHỀ ĐẦU TƯ KINH DOANH CÓ ĐIỀU KIỆN VỀ ANTT", 9, 1], ["SỐ NGƯỜI LÀM TRONG CƠ SỞ", 8, 1]], [["Tổng số", 1, 1], ["KDDV\nlưu trú", 2, 1], ["Karaoke", 1, 1], ["Massage", 2, 1], ["Cầm đồ", 1, 1], ["Khác", 2, 1], ["Tổng số", 1, 1], ["KDDV\nlưu trú", 2, 1], ["Karaoke", 1, 1], ["Massage", 2, 1], ["Cầm đồ", 1, 1], ["Khác", 1, 1]]], "num": [["(1)", 1, 1], ["(2)", 1, 1], ["(3)", 2, 1], ["(4)", 1, 1], ["(5)", 2, 1], ["(6)", 1, 1], ["(7)", 2, 1], ["(8)", 1, 1], ["(9)", 2, 1], ["(10)", 1, 1], ["(11)", 2, 1], ["(12)", 1, 1], ["(13)", 1, 1]], "tpl": [1, 1, 2, 1, 2, 1, 2, 1, 2, 1, 2, 1, 1], "label": true}, {"hdr": [[["PHỐI HỢP KIỂM TRA", 18, 1]], [["Số lượt", 3, 2], ["Số vụ vi phạm", 3, 2], ["Đã xử lý vi phạm", 9, 1], ["Chưa xử lý", 3, 2]], [["Hình sự", 3, 1], ["Hành chính", 3, 1], ["Xử lý khác", 3, 1]]], "num": [["(14)", 3, 1], ["(15)", 3, 1], ["(16)", 3, 1], ["(17)", 3, 1], ["(18)", 3, 1], ["(19)", 3, 1]], "tpl": [3, 3, 3, 3, 3, 3], "label": false}]}, {"w": [8.94, 1.36, 5.16, 2.42, 4.28, 4.66, 1.48, 7.46, 0.48, 7.64, 0.82, 8.74, 0.2, 8.94, 4.12, 4.82, 5.68, 3.26, 9.06, 4.2, 6.28], "b": [{"hdr": [[["Nội dung\n\n\n\n\n\nPhân loại", 2, 4], ["CÁC CƠ QUAN, TỔ CHỨC ĐƯỢC TRANG BỊ, SỬ DỤNG", 19, 1]], [["Tổng số", 1, 3], ["Chủng loại", 6, 1], ["Phối hợp kiểm tra", 12, 1]], [["Vũ khí", 2, 2], ["VLN", 2, 2], ["CCHT", 2, 2], ["Số lượt", 1, 2], ["Số vụ \nvi phạm", 2, 2], ["Đã xử lý", 7, 1], ["Chưa xử lý", 2, 2]], [["Hình sự", 3, 1], ["Hành chính", 2, 1], ["Xử lý khác", 2, 1]]], "num": [["(1)", 2, 1], ["(2)", 1, 1], ["(3)", 2, 1], ["(4)", 2, 1], ["(5)", 2, 1], ["(6)", 1, 1], ["(7)", 2, 1], ["(8)", 3, 1], ["(9)", 2, 1], ["(10)", 2, 1], ["(11)", 2, 1]], "tpl": [2, 1, 2, 2, 2, 1, 2, 3, 2, 2, 2], "label": true}, {"hdr": [[["KẾT QUẢ VẬN ĐỘNG THU HỒI VŨ KHÍ, VẬT LIỆU NỔ, CÔNG CỤ HỖ TRỢ VÀ PHÁO", 21, 1]], [["Súng các loại (khẩu)", 1, 1], ["Đạn các loại \n(viên)", 3, 1], ["Lựu đạn, bom, mìn, đầu đạn (quả)", 2, 1], ["Thuốc nổ (kg)", 2, 1], ["Kíp nổ (chiếc)", 3, 1], ["Dây cháy chậm \n(m)", 2, 1], ["Tiền chất thuốc nổ (kg)", 1, 1], ["CCHT (chiếc)", 2, 1], ["Vũ khí thô sơ\n(chiếc)", 2, 1], ["Linh kiện để lắp ráp vũ khí, CCHT\n(chiếc)", 2, 1], ["Pháo", 1, 1]]], "num": [["(12)", 1, 1], ["(13)", 3, 1], ["(14)", 2, 1], ["(15)", 2, 1], ["(16)", 3, 1], ["(17)", 2, 1], ["(18)", 1, 1], ["(19)", 2, 1], ["(20)", 2, 1], ["(21)", 2, 1], ["(22)", 1, 1]], "tpl": [1, 3, 2, 2, 3, 2, 1, 2, 2, 2, 1], "label": false}]}, {"w": [3.69, 20.96, 10.54, 9.24, 11.1, 11.14, 11.08, 11.16, 11.1], "b": [{"hdr": [[["TT", 1, 2], ["Tên các tổ chức quần chúng tham gia bảo vệ ANTT", 1, 2], ["Tổng số", 1, 2], ["Tổng số thành viên", 1, 2], ["Phân loại hoạt động", 3, 1], ["Số người bị thương", 1, 2], ["Số người\nhy sinh", 1, 2]], [["Khá", 1, 1], ["Trung bình", 1, 1], ["Yếu", 1, 1]]], "num": [["(1)", 1, 1], ["(2)", 1, 1], ["(3)", 1, 1], ["(4)", 1, 1], ["(5)", 1, 1], ["(6)", 1, 1], ["(7)", 1, 1], ["(8)", 1, 1], ["(9)", 1, 1]], "tpl": [1, 1, 1, 1, 1, 1, 1, 1, 1], "label": false, "fixed": [["1", "Tổ bảo vệ an ninh, trật tự", "", "", "", "", "", "", ""], ["2", "Các tổ chức khác", "", "", "", "", "", "", ""], ["….", "", "", "", "", "", "", "", ""]]}]}];
    const KV8_MUC = ['1. Công tác nắm tình hình, giải quyết vụ, việc liên quan đến an ninh trật tự', '2. Công tác tham gia giải quyết mâu thuẫn trong nội bộ nhân dân', '3. Công tác quản lý cư trú', '4. Công tác quản lý, giáo dục đối tượng', null, '5. Công tác nghiệp vụ cơ bản', '6. Công tác quản lý ngành, nghề đầu tư kinh doanh có điều kiện về an ninh, trật tự', '7. Công tác quản lý vũ khí, vật liệu nổ, công cụ hỗ trợ và pháo', '8. Công tác xây dựng phong trào toàn dân bảo vệ ANTQ'];
    // Ánh xạ diện đối tượng KV3 → cột của bảng 4 (mục III.4) — các cột ghép ghi rõ trong hướng dẫn
    const KV8_DIEN = [[/^Cấm đi khỏi nơi cư trú/, 4], [/^Tạm hoãn xuất cảnh/, 5], [/^Bảo lĩnh/, 6], [/^Đặt tiền bảo đảm/, 7], [/^Kết án phạt tù đang tại ngoại/, 8], [/^Hoãn\/tạm đình chỉ chấp hành án phạt tù/, 9], [/^Án treo/, 11], [/^Cải tạo không giam giữ/, 12], [/^Cấm đảm nhiệm chức vụ/, 14], [/^Tha tù trước thời hạn/, 16], [/^Giáo dục tại xã/, 17], [/^Đang làm thủ tục đưa vào/, 18], [/^Sử dụng trái phép chất ma túy/, 21], [/^Cai nghiện ma túy tự nguyện/, 23], [/^Chấp hành biện pháp xử lý chuyển hướng/, 24], [/^Chưa thành niên/, 25],
        [/^Chấp hành xong án phạt tù/, 28], [/^Chấp hành xong biện pháp giáo dưỡng/, 33], [/^Đối tượng tệ nạn xã hội/, 0], [/^Khác/, 35]];
    // Diện chi tiết (ô "Diện chi tiết" trong hồ sơ KV3) tách các diện đang gộp sang đúng cột của bảng III.4
    function kv8CotDT(d) {
        const dien = T(d.dienDoiTuong), ct = T(d.dienChiTiet);
        if (/^Hoãn\/tạm đình chỉ/.test(dien)) return /tạm đình chỉ/i.test(ct) ? 10 : 9;
        if (/^Cải tạo không giam giữ/.test(dien)) return /quản chế/i.test(ct) ? 13 : /cấm cư trú/i.test(ct) ? 0 : 12;
        if (/^Cấm đảm nhiệm chức vụ/.test(dien)) return /tước/i.test(ct) ? 15 : 14;
        if (/^Đang làm thủ tục đưa vào/.test(dien)) return /tạm đình chỉ/i.test(ct) ? 20 : /hoãn/i.test(ct) ? 19 : 18;
        if (/^Sử dụng trái phép chất ma túy/.test(dien)) return /sau cai/i.test(ct) ? 22 : 21;
        if (/^Chấp hành xong án phạt tù/.test(dien)) return /đặc xá/i.test(ct) ? 29 : 28;
        if (/^Chấp hành xong biện pháp giáo dưỡng/.test(dien)) return /giáo dục bắt buộc/i.test(ct) ? 34 : 33;
        if (/^Đối tượng tệ nạn xã hội/.test(dien)) return /mại dâm/i.test(ct) ? 31 : /cờ bạc/i.test(ct) ? 32 : /ma tú?y|ma túy/i.test(ct) ? 30 : 0;
        const mm = KV8_DIEN.find(x => x[0].test(dien)); return mm ? mm[1] : 0;
    }
    // Phân loại mâu thuẫn (mục III.2) — tên hiển thị trong Nhật ký địa bàn → số cột
    const KV8_MT_LOAI = [['Sinh hoạt', 6], ['Đất đai', 7], ['Kinh tế - Tín dụng đen', 8], ['Kinh tế - Phường, hụi', 9], ['Kinh tế - Mâu thuẫn kinh tế khác', 10], ['Tình ái', 11], ['Tranh chấp quyền nuôi dưỡng, chăm sóc', 12], ['Chế độ chính sách', 13], ['Dân tộc, tôn giáo', 14], ['Băng, nhóm', 15], ['Khác - Giáo dục', 16], ['Khác - Y tế', 17], ['Khác - Giao thông', 18], ['Khác - Môi trường', 19], ['Khác', 20]];
    const KV8_MT_BP = [['Xử lý hình sự', 23], ['Xử lý hành chính', 24], ['Hòa giải', 25], ['Biện pháp khác', 26]];
    window.KV8_MT_LOAI = KV8_MT_LOAI.map(x => x[0]); window.KV8_MT_BP = KV8_MT_BP.map(x => x[0]);
    function kv8DsO(c) {
        const ds = kyDsHo(c), m = {};
        ds.forEach(ho => { const o = kvSoO(ho) || 'Chưa gắn Ô'; (m[o] = m[o] || []).push(ho); });
        const ks = Object.keys(m).sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
        return { ks, m, ds };
    }
    function kv8SoLieu(c) {   // trả về {bang: {3: {Ô: {cột: số}}, 4: {...}, 7: {...}}}
        const { ks, m } = kv8DsO(c), moc = kvDate(c.v.denNgay) || new Date(), tu = kvDate(c.v.tuNgay), den = kvDate(c.v.denNgay);
        const R1 = {}, R2 = {}, R3 = {}, R4 = {}, R7 = {};
        const cong = (R, o, k, n) => { R[o] = R[o] || {}; R[o][k] = (R[o][k] || 0) + (n == null ? 1 : n); };
        ks.forEach(o => (m[o] || []).forEach(ho => {
            const dien = ho.dienNghiepVu || 'Thường trú', tv = (ho.thanhVien || []).filter(kvConCuTru), nn = tv.some(t => T(t.quocTich) && !/vi[eệ]t nam/i.test(t.quocTich));
            const toanNN = tv.length && tv.every(t => T(t.quocTich) && !/vi[eệ]t nam/i.test(t.quocTich));   // hộ toàn người nước ngoài → chỉ cột 7
            if (toanNN) { cong(R3, o, 2); cong(R3, o, 7); }
            else if (tv.length) { cong(R3, o, 2); if (dien === 'Thường trú') { cong(R3, o, 3); if (tv.every(t => ctKhongCuTruTT(t, ho, c.ch) !== null)) cong(R3, o, 4); } if (dien === 'Tạm trú') cong(R3, o, 5); if (dien === 'NOHN') cong(R3, o, 6); }
            tv.forEach(t => {
                const nu = kvNu(t), tuoi = kvTuoi(t.ngaySinh, moc), du14 = tuoi != null && tuoi >= 14, ngoai = T(t.quocTich) && !/vi[eệ]t nam/i.test(t.quocTich);
                cong(R3, o, 8); if (nu) cong(R3, o, 9); if (du14) cong(R3, o, 10);
                if (ngoai) { cong(R3, o, 21); if (dien === 'Lưu trú') cong(R3, o, 22); return; }   // người nước ngoài: chỉ cột 21 (TT 89/2025: cột 8 = 11+15+18+21)
                if (dien === 'Thường trú') { cong(R3, o, 11); if (ctKhongCuTruTT(t, ho, c.ch) !== null) cong(R3, o, 12); if (nu) cong(R3, o, 13); if (du14) cong(R3, o, 14); }
                if (dien === 'Tạm trú') { cong(R3, o, 15); if (nu) cong(R3, o, 16); if (du14) cong(R3, o, 17); }
                if (dien === 'NOHN') { cong(R3, o, 18); if (nu) cong(R3, o, 19); if (du14) cong(R3, o, 20); }
                if (dien === 'Lưu trú') cong(R3, o, 22);
            });
            kvLanKiemTra(ho, tu, den).forEach(k => { cong(R3, o, 24); cong(R3, o, 25, tv.length);
                const n = Array.isArray(k.nguoi) ? k.nguoi.filter(p => p.vp && Object.keys(p.vp).length).length : k.vp ? Object.values(k.vp).reduce((a, x) => a + (parseInt(x, 10) || 0), 0) : 0;
                if (n) { cong(R3, o, 26, n); if (!/^Đang xem xét/.test(T(k.xuLy))) cong(R3, o, 27, n); } });
        }));
        // (v2026.12.29) cột (23) Tạm vắng: số khai báo tạm vắng còn hiệu lực trong kỳ (Sổ tạm vắng) — chỉ có số tổng
        (c._tv || []).filter(k => { const a = kvDate(k.tuNgay), b = kvDate(k.denNgay); return a && (!den || a <= den) && (!b || !tu || b >= tu); }).forEach(() => cong(R3, 'Tổng số', 23));
        // Sự vụ: tính theo Ô đã gắn (Ô của hộ liên quan hoặc Ô chọn khi ghi); sự vụ chưa gắn Ô chỉ cộng vào dòng Tổng số
        const oSV = x => { const o = kvSoO(x) || 'Chưa gắn Ô'; return ks.includes(o) ? o : 'Tổng số'; };
        const laMT = x => /^Mâu thuẫn/.test(T(x.phanLoai));
        const xongMT = x => T(x.trangThai) === 'Đã xử lý';
        (c._nk || []).forEach(x => {
            const pl = T(x.phanLoai) || 'Vụ việc xảy ra', ct = kvLaCT(x), xong = T(x.trangThai) === 'Đã xử lý', sn = parseInt(x.soNguoi, 10) || 0, G = oSV(x);
            if (pl === 'Tin nắm được') { cong(R1, G, 2); cong(R1, G, ct ? 3 : 4); if (x.xuLy && x.xuLy.baoCao) cong(R1, G, ct ? 5 : 6); }
            else if (pl === 'Khiếu kiện') { cong(R1, G, 10); if (sn) cong(R1, G, 11, sn); }
            else if (laMT(x)) { cong(R2, G, 4); if (sn) cong(R2, G, 5, sn); }
            else { cong(R1, G, 7); cong(R1, G, ct ? 8 : 9); if (xong) { cong(R1, G, 12); cong(R1, G, ct ? 13 : 14); } }
        });
        // III.2: mâu thuẫn kỳ trước chuyển sang (xảy ra trước kỳ, chưa giải quyết xong trước ngày đầu kỳ) + kỳ này
        const truocKy = (kvNKCache || []).filter(x => laMT(x) && tu && kvDate(x.ngayXayRa) && kvDate(x.ngayXayRa) < tu && (!xongMT(x) || (kvDate(x.ngayXuLy) && kvDate(x.ngayXuLy) >= tu)));
        truocKy.forEach(x => { const G = oSV(x), sn = parseInt(x.soNguoi, 10) || 0; cong(R2, G, 2); if (sn) cong(R2, G, 3, sn); });
        truocKy.concat((c._nk || []).filter(laMT)).forEach(x => {
            const G = oSV(x), sn = parseInt(x.soNguoi, 10) || 0;
            const l = KV8_MT_LOAI.find(a => a[0] === T(x.loaiMT)); if (l) cong(R2, G, l[1]);
            if (x.keoDai) { cong(R2, G, 21); if (sn) cong(R2, G, 22, sn); }
            const b = KV8_MT_BP.find(a => a[0] === T(x.bienPhapMT)); if (b) cong(R2, G, b[1]);
            if (xongMT(x)) cong(R2, G, T(x.ketQuaMT) === 'Chưa ổn định' ? 28 : 27); else cong(R2, G, T(x.trangThai) === 'Chưa giải quyết' ? 30 : 29);
        });
        // đối tượng theo Ô của hộ liên kết
        const dsDT = (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).filter(d => !(d.cd && d.cd.ketThuc));
        dsDT.forEach(d => {
            let ho = null; try { const x = kvHoCuaDT(d); ho = x && x.ho; } catch (e) { }
            const oh = (ho && kvSoO(ho)) || 'Chưa gắn Ô', o = ks.includes(oh) ? oh : 'Tổng số', cot = kv8CotDT(d);
            const nv = typeof dtNhomCuaBanGhi === 'function' && dtNhomCuaBanGhi(d) === 'nghiep_vu';
            if (nv) { cong(R4, o, 26); cong(R4, o, 27); } else { cong(R4, o, 2); if (cot) cong(R4, o, 3); }
            if (cot) cong(R4, o, cot);
        });
        // cơ sở kinh doanh có điều kiện (chỉ có số tổng — cơ sở chưa gắn Ô)
        (typeof danhSachCoSo !== 'undefined' ? danhSachCoSo : []).filter(cs => cs.yeuCauGiayPhep === 'co' && cs.tinhTrang !== 'Đã ngừng hoạt động').forEach(cs => {
            const l = (T(cs.loai) + ' ' + T(cs.nhom)).toLowerCase(), k = /lưu trú|khách sạn|nhà nghỉ|homestay/.test(l) ? 3 : /karaoke/.test(l) ? 4 : /massage|xoa bóp/.test(l) ? 5 : /cầm đồ/.test(l) ? 6 : 7, nl = parseInt(cs.soLaoDong, 10) || 0;
            cong(R7, 'Tổng số', 2); cong(R7, 'Tổng số', k); cong(R7, 'Tổng số', 8, nl); cong(R7, 'Tổng số', k + 6, nl);
        });
        return { ks, R1, R2, R3, R4, R7 };
    }
    function kv8Bang(c, ti, sl) {
        const sp = KV8_SPEC[ti], n = sp.w.length, fs = n > 25 ? 7.5 : n > 15 ? 8.5 : 10;
        const nhom = ti === 0 ? sl.R1 : ti === 1 ? sl.R2 : ti === 2 ? sl.R3 : ti === 3 || ti === 4 ? sl.R4 : ti === 6 ? sl.R7 : null;
        // (v2026.12.27) Dòng theo đúng mẫu gốc: CAX / CAP / CA ĐẶC KHU / Tổng số — số liệu của Công an phường ghi ở dòng CAP (= Tổng số).
        // Chọn "Theo Ô" trong ô Dòng bảng để xem chia theo từng Ô như trước.
        const theoO = c.v.dongKV8 === 'O', ks = theoO ? sl.ks.concat(['Tổng số']) : ['CAX', 'CAP', 'CA ĐẶC KHU', 'Tổng số'];
        let h = `<table class="luoi" border="1" cellspacing="0" cellpadding="1" width="100%"><colgroup>${sp.w.map(w => `<col width="${w}%">`).join('')}</colgroup>`;
        const cell = (x, tag) => {
            const cheo = /Nội dung/.test(x[0]) && /Phân\s*loại/.test(x[0]);
            const nd = cheo ? `<p style="margin:0;text-align:right;font-size:${fs}pt"><b>Nội dung</b></p><p style="margin:0;text-align:left;font-size:${fs}pt"><b>Phân loại</b></p>` : `<b>${E(x[0]).replace(/\n/g, '<br>')}</b>`;
            return `<td${x[1] > 1 ? ` colspan="${x[1]}"` : ''}${x[2] > 1 ? ` rowspan="${x[2]}"` : ''}${cheo ? ' class="cheo"' : ''} align="center" valign="middle" style="font-size:${fs}pt;page-break-after:avoid">${nd}</td>`;
        };
        sp.b.forEach((b, bi) => {
            // không lặp tiêu đề bảng khi sang trang (bản gốc không lặp; trước đây phần (15)–(30) bị in kèm tiêu đề (1)–(14))
            h += (bi === 0 ? '<tbody>' : '') + b.hdr.map(r => '<tr>' + r.map(x => cell(x)).join('') + '</tr>').join('');
            h += '<tr>' + b.num.map(x => `<td${x[1] > 1 ? ` colspan="${x[1]}"` : ''} align="center" valign="middle" style="font-size:${fs}pt;page-break-after:avoid">${E(x[0])}</td>`).join('') + '</tr>';   // tiêu đề + dòng số cột không tách khỏi dòng số liệu đầu
            if (b.fixed && ti === 8 && c.v.tuDien !== false) {   // (v2026.12.29) mục 8 lấy từ KV5 (danh sách tổ chức quần chúng đã nhập)
                const tc = kv5ToChuc({ v: { dsToChuc: nho('dsToChuc') || '' } }), laTo = x => /tổ\s*(bảo vệ|BV)\s*(an ninh|ANTT)/i.test(x.ten);
                const dem = (ds, k) => { const n = ds.filter(x => new RegExp('^' + k, 'i').test(T(x.xl))).length; return n ? String(n) : ''; };
                const hang = (ds, ten, so) => [so, ten, ds.length ? String(ds.length) : '', ds.length ? String(ds.reduce((a, x) => a + x.tv.length, 0)) : '', dem(ds, 'kh'), dem(ds, 'tr|tb'), dem(ds, 'y'), '', ''];
                if (tc.length) b = Object.assign({}, b, { fixed: [hang(tc.filter(laTo), 'Tổ bảo vệ an ninh, trật tự', '1'), hang(tc.filter(x => !laTo(x)), 'Các tổ chức khác', '2'), b.fixed[2]] });
            }
            if (b.fixed) { b.fixed.forEach(r => { h += '<tr style="height:0.6cm">' + r.map((x, i) => `<td${b.tpl[i] > 1 ? ` colspan="${b.tpl[i]}"` : ''}${i === 0 || (ti === 8 && i > 1) ? ' align="center"' : ''} valign="middle" style="font-size:${fs + 1}pt">${E(x) || '&nbsp;'}</td>`).join('') + '</tr>'; }); return; }
            const soCot = b.num.map(x => parseInt(String(x[0]).replace(/\D/g, ''), 10));
            ks.forEach(o0 => {
                const trong = !theoO && (o0 === 'CAX' || o0 === 'CA ĐẶC KHU'), o = !theoO && o0 === 'CAP' ? 'Tổng số' : o0;
                h += '<tr style="height:0.55cm">' + b.tpl.map((cs, i) => {
                    let val = '';
                    if (i === 0 && b.label) val = E(o0);
                    else if (trong) val = '';
                    else if (nhom && c._bsk8) {
                        const k = soCot[i], n8 = ti === 0 ? 1 : ti === 1 ? 2 : ti === 2 ? 3 : ti === 6 ? 7 : 4, oo = o === 'Tổng số' ? 'T' : o, ck = 'K' + n8 + '|' + oo + '|' + k;
                        const x = oo === 'T' ? (c._bsk8.T[n8] || {})[k] : ((c._bsk8.o[n8] || {})[o] || {})[k], hien = c.v.tuDien !== false || c._bsk8.sua.has(ck);
                        return `<td${cs > 1 ? ` colspan="${cs}"` : ''} data-ck="${E(ck)}"${c._bsk8.sua.has(ck) ? ' data-sua="1"' : ''} align="center" valign="middle" style="font-size:${fs + 0.5}pt">${hien && x != null ? Number(x).toLocaleString('vi-VN') : '&nbsp;'}</td>`;
                    }
                    else if (nhom && c.v.tuDien !== false) {
                        const k = soCot[i];
                        if (o === 'Tổng số') { let s = 0, co = false; Object.keys(nhom).forEach(oo => { if (oo !== 'Tổng số' && nhom[oo][k] != null) { s += nhom[oo][k]; co = true; } }); if (nhom['Tổng số'] && nhom['Tổng số'][k] != null) { s += nhom['Tổng số'][k]; co = true; } if (co) val = s.toLocaleString('vi-VN'); }
                        else if (nhom[o] && nhom[o][k] != null) val = nhom[o][k].toLocaleString('vi-VN');
                    }
                    return `<td${cs > 1 ? ` colspan="${cs}"` : ''} align="center" valign="middle" style="font-size:${fs + 0.5}pt">${val || '&nbsp;'}</td>`;
                }).join('') + '</tr>';
            });
        });
        return h + '</tbody></table>';
    }
    function kv8Html(c) {
        const v = c.v, M = kvDongMau('KV8'), sl = kv8SoLieu(c); let h = ''; try { c._bsk8 = bskKV8(c, sl); } catch (e) { c._bsk8 = null; c._loi = 'Bảng số liệu kỳ: ' + e.message; }
        try {   // kiểm tra số không hợp lý ở III.3 (thường do ô đã sửa tay): hộ có mà nhân khẩu = 0; tổng NK khác tổng các diện
            const t3 = (c._bsk8 && c._bsk8.T[3]) || {}, ng = [], so = k => +t3[k] || 0;
            [[3, 11, 'thường trú'], [5, 15, 'tạm trú'], [6, 18, 'NOHN']].forEach(([h, n, ten]) => { if (so(h) > 0 && so(n) === 0) ng.push(`có ${so(h)} hộ ${ten} nhưng cột (${n}) nhân khẩu = 0`); });
            if (so(12) > so(11)) ng.push('cột (12) lớn hơn cột (11)'); if (so(4) > so(3)) ng.push('cột (4) lớn hơn cột (3)');
            const tong = so(11) + so(15) + so(18) + so(22); if (so(8) && tong && so(8) !== tong) ng.push(`cột (8) = ${so(8).toLocaleString('vi-VN')} khác (11)+(15)+(18)+(22) = ${tong.toLocaleString('vi-VN')}`);
            if (ng.length) c._loi = (c._loi ? c._loi + '; ' : '') + 'Bảng III.3 cần xem lại: ' + ng.join('; ') + ' (ô tô vàng là ô đã sửa tay — để trống rồi Enter để trả về số tự tính)';
        } catch (e) { }
        const kv = kvTenCSKV(c.ch);   // dòng 1: Công an cấp xã (cơ quan chủ quản, chữ đứng); dòng 2: CSKV theo khu vực được phân quyền (đơn vị báo cáo, chữ đậm) — NĐ 30/2020
        const D = [[`CÔNG AN${c.xa ? ' ' + E(c.xa.toUpperCase()) : ' ..........................'}`, '<b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b>', M[0]], [`<b>${E(kv)}</b>`, '<b><u>Độc lập - Tự do - Hạnh phúc</u></b>', M[1]], [`(1)${T(v.soCV) ? E(v.soCV) : '......................'}`, '', M[2]], ['', '', M[3]]];
        h += kvKhungMau('KV8', 'kv8');
        D.slice(0, 3).forEach(r => { h += kvTab([{ w: 7.6, a: 'c', h: r[0] }, { w: 10.4, a: 'c', h: r[1] }], { fs: 13, lh: '16pt' }); });
        const tu = kvNgay(v.tuNgay), den = kvNgay(v.denNgay);
        h += kvGiua('<b style="font-size:14pt">BÁO CÁO TÌNH HÌNH, KẾT QUẢ</b>', { m: '8pt 0 0 0' }) + kvGiua('<b style="font-size:14pt">CÔNG TÁC CỦA CẢNH SÁT KHU VỰC</b>') + kvGiua(`<i>(Từ ngày ${tu || '......../......../..........'} đến ngày ${den || '......../......../..........'})</i>`, { m: '0 0 6pt 0' });
        const doan = (txt, n) => { const a = String(txt || '').split(/\n+/).map(T).filter(Boolean); return a.length ? a.map(x => kvP(E(x), { a: 'justify', ti: '1.27cm', m: '0 0 4pt 0' })).join('') : Array.from({ length: n }, () => kvCham(25.7, { m: '0 0 3pt 0' })).join(''); };
        const tm = s => kvP('<b>' + s + '</b>', { ti: '1.27cm', m: '4pt 0 3pt 0' });
        h += kvGiua('<b>I. TÌNH HÌNH AN NINH, TRẬT TỰ TRÊN ĐỊA BÀN</b>', { m: '6pt 0 4pt 0' });
        h += (T(v.dacDiem) || T(v.kinhTe) || T(v.phongChong) ? doan([v.dacDiem, v.kinhTe, v.phongChong].map(T).filter(Boolean).join('\n'), 6) : doan('', 6));
        h += kvGiua('<b>II. TÓM TẮT CÔNG VIỆC CẢNH SÁT KHU VỰC ĐÃ THỰC HIỆN</b>', { m: '6pt 0 4pt 0' }) + doan(v.tomTatCV, 9);
        h += '<p style="page-break-before:always;margin:0;font-size:2pt">&nbsp;</p>' + kvGiua('<b>III. KẾT QUẢ CÔNG TÁC</b>', { m: '0 0 4pt 0' });   // như bản gốc: mục III sang trang mới
        KV8_SPEC.forEach((sp, i) => { if (KV8_MUC[i]) h += tm(KV8_MUC[i]); else h += kvP('&nbsp;', { fs: 5 }); h += kv8Bang(c, i, sl); });
        h += kvGiua('<b>IV. Ý KIẾN ĐỀ XUẤT</b>', { m: '8pt 0 4pt 0' }) + doan(v.deXuat, 11);
        const R = [['', '<i>' + (v.ngay ? kvNgayDong(c, v.ngay) : '............, ngày ..... tháng ..... năm ......') + '</i>'], ['<b>CÁN BỘ LẬP BIỂU</b>', '<b>THỦ TRƯỞNG ĐƠN VỊ' + (c.ct ? ' <sup>(2)</sup>' : '') + '</b>'], ['<i>(Ký, ghi rõ họ tên, chức danh hoặc chữ ký số)</i>', '<i>(Ký, ghi rõ họ tên và đóng dấu hoặc chữ ký số)</i>'], ['', ''], ['', ''], ['', ''], ['', ''], [T(c.ch.canBoTen) ? '<b>' + E(c.ch.canBoTen) + '</b>' : '', T(c.ch.truongCA) ? '<b>' + E(c.ch.truongCA) + '</b>' : '']];
        R.forEach((r, i) => { h += kvTab([{ w: 11, a: 'c', h: r[0] }, { w: 3.7 }, { w: 11, a: 'c', h: r[1] }], { m: i === 0 ? '8pt 0 0 0' : '0', kn: i < R.length - 1 }); });
        if (c.ct) h += kvP('<i>(1) Số Công văn của Công an cấp xã, tỉnh</i>', { fs: 10, m: '10pt 0 0 0' }) + kvP('<i>(2) Thủ trưởng đơn vị ký, ghi rõ họ tên nếu báo cáo của Công an cấp xã trở lên</i>', { fs: 10, m: '0' });
        c._tong = sl.ks.length + ' Ô; ' + (c._nk || []).length + ' sự vụ trong kỳ; tự điền mục III.1–III.4, III.6';
        return h;
    }

    // Soạn tự động mục I.1 (dân cư, dân tộc, tôn giáo) và II (công việc đã làm) cho KV8 — cán bộ sửa lại trước khi xuất
    window.kvSoanKV8 = async function () {
        const a = document.getElementById('kvf_dacDiem'), b = document.getElementById('kvf_tomTatCV'); if (!a || !b) return;
        if ((T(a.value) || T(b.value)) && !confirm('Thay nội dung mục I.1 và II đang có bằng bản soạn tự động từ dữ liệu?')) return;
        const r = await kvSoanKV8Text(kvDocV(kvMau)); a.value = r.dacDiem; b.value = r.tomTatCV; kvVePreview();
    };
    async function kvSoanKV8Text(v) {
        const tu = kvDate(v.tuNgay), den = kvDate(v.denNgay), ds = kvDsHo(), ch = cdCauHinh();
        const dem = {}, dt = {}, tg = {}, oDem = {}; let nk = 0, nn = 0;
        ds.forEach(ho => {
            const d = kvDienCT(ho); dem[d] = dem[d] || { h: 0, k: 0 }; dem[d].h++;
            const o = kvSoO(ho) || 'chưa gắn Ô'; oDem[o] = (oDem[o] || 0) + 1;
            (ho.thanhVien || []).filter(kvConCuTru).forEach(t => { nk++; dem[d].k++; const x = T(t.danToc) || 'Kinh', y = T(t.tonGiao) || 'Không'; dt[x] = (dt[x] || 0) + 1; tg[y] = (tg[y] || 0) + 1; if (T(t.quocTich) && !/vi[eệ]t nam/i.test(t.quocTich)) nn++; });
        });
        const sx = o => Object.keys(o).sort((p, q) => o[q] - o[p]);
        const so = n => Number(n).toLocaleString('vi-VN');
        const dienTxt = ['Thường trú', 'Tạm trú', 'Lưu trú', 'Nơi ở hiện nay'].filter(k => dem[k]).map(k => (k === 'Nơi ở hiện nay' ? 'thực tế sinh sống chưa đủ điều kiện đăng ký' : k.toLowerCase()) + ' ' + so(dem[k].h) + ' hộ/' + so(dem[k].k) + ' khẩu').join('; ');
        const dtTxt = sx(dt).map(k => k + ' ' + so(dt[k])).join(', ');
        const tgCo = sx(tg).filter(k => !/^không/i.test(k)), tgTxt = tgCo.length ? tgCo.map(k => k + ' ' + so(tg[k])).join(', ') + '; không theo tôn giáo ' + so(Object.keys(tg).filter(k => /^không/i.test(k)).reduce((s, k) => s + tg[k], 0)) : 'đa số không theo tôn giáo';
        const oK = sx(oDem).filter(k => k !== 'chưa gắn Ô');
        const dacDiem = `Địa bàn ${T(v.diaBan) || kvDiaBanMacDinh(ch)} có ${so(ds.length)} hộ, ${so(nk)} nhân khẩu (${dienTxt})${oK.length ? ', chia thành ' + oK.length + ' Ô (' + oK.sort((p, q) => p.localeCompare(q, 'vi', { numeric: true })).map(k => k + ': ' + so(oDem[k]) + ' hộ').join(', ') + ')' : ''}.\nDân tộc: ${dtTxt || 'Kinh'}. Tôn giáo: ${tgTxt}.${nn ? ' Có ' + so(nn) + ' người nước ngoài cư trú.' : ''}`;
        let n = 0, dk = 0, dx = 0; ds.forEach(ho => kvLanKiemTra(ho, tu, den).forEach(k => { n++; if (/đột xuất/i.test(T(k.loai))) dx++; else dk++; }));
        const nkKy = (await kvTaiNK()).filter(x => kvTrongKy(x.ngayXayRa, tu, den)), xong = nkKy.filter(x => T(x.trangThai) === 'Đã xử lý').length;
        const dts = (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).filter(d => !(d.cd && d.cd.ketThuc)), nv = dts.filter(d => typeof dtNhomCuaBanGhi === 'function' && dtNhomCuaBanGhi(d) === 'nghiep_vu').length;
        const bd = {}; ds.forEach(ho => (ho.thanhVien || []).forEach(t => { const tt = T(t.trangThaiBienDong); if (tt && tt !== 'Đang cư trú' && kvTrongKy(t.ngayBienDong, tu, den)) bd[tt] = (bd[tt] || 0) + 1; }));
        const L = [];
        L.push(`- Kiểm tra cư trú ${so(n)} lượt hộ (định kỳ ${so(dk)}, đột xuất ${so(dx)}).`);
        L.push(`- Ghi nhận ${so(nkKy.length)} sự vụ, tin tức liên quan đến an ninh, trật tự trên địa bàn; đã xử lý ${so(xong)}, đang xử lý ${so(nkKy.length - xong)}.`);
        L.push(`- Đang quản lý ${so(dts.length)} đối tượng (theo quy định pháp luật ${so(dts.length - nv)}, theo yêu cầu nghiệp vụ ${so(nv)}).`);
        if (Object.keys(bd).length) L.push('- Cập nhật biến động nhân khẩu: ' + Object.keys(bd).map(k => k.toLowerCase() + ' ' + so(bd[k])).join('; ') + '.');
        return { dacDiem, tomTatCV: L.join('\n') };
    }

    // ===================== EXCEL: dựng sheet có tiêu đề cột nhiều tầng =====================
    const FONT = { name: 'Times New Roman', size: 11 };
    const KHUNG = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    const xlsChu = s => String(s == null ? '' : s).replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]*>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').replace(/&nbsp;/g, ' ');
    function kvXlsPhu(c, ma) {
        return ['Công an ' + (c.xa || '') + (c.v.diaBan ? ' — Địa bàn: ' + c.v.diaBan : ''), 'Mẫu ' + ma + ' ban hành kèm theo Thông tư số ' + KV_TT.so + ' ngày ' + KV_TT.ngay + ', được sửa đổi, bổ sung bởi Thông tư số ' + KV_TT.sdSo + ' ngày ' + KV_TT.sdNgay];
    }
    function kvXlsSheet(wb, ten, o) {
        const ws = wb.addWorksheet(String(ten).slice(0, 31), { pageSetup: { paperSize: o.a3 ? 8 : 9, orientation: o.ngang === false ? 'portrait' : 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 } } });
        const nc = o.cols.length; let r = 1;
        ws.mergeCells(r, 1, r, nc); Object.assign(ws.getCell(r, 1), { value: o.tieuDe, font: Object.assign({}, FONT, { size: 14, bold: true }), alignment: { horizontal: 'center', vertical: 'middle', wrapText: true } }); ws.getRow(r).height = 22; r++;
        (o.phu || []).forEach(t => { ws.mergeCells(r, 1, r, nc); Object.assign(ws.getCell(r, 1), { value: t, font: Object.assign({}, FONT, { size: 10, italic: true }), alignment: { horizontal: 'center', wrapText: true } }); r++; });
        r++;
        const r0 = r, chiem = {};
        o.hdr.forEach((row, ri) => {
            let col = 1;
            row.forEach(x => {
                while (chiem[(r0 + ri) + ':' + col]) col++;
                const cs = x.cs || 1, rs = x.rs || 1;
                for (let a = 0; a < rs; a++) for (let b = 0; b < cs; b++) { chiem[(r0 + ri + a) + ':' + (col + b)] = 1; const ce = ws.getCell(r0 + ri + a, col + b); ce.border = KHUNG; }
                if (cs > 1 || rs > 1) ws.mergeCells(r0 + ri, col, r0 + ri + rs - 1, col + cs - 1);
                Object.assign(ws.getCell(r0 + ri, col), { value: xlsChu(x.t), font: Object.assign({}, FONT, { bold: !x.thuong }), alignment: { horizontal: 'center', vertical: 'middle', wrapText: true } });
                col += cs;
            });
        });
        r = r0 + o.hdr.length;
        if (o.so) { o.so.forEach((t, i) => { Object.assign(ws.getCell(r, i + 1), { value: t, font: FONT, alignment: { horizontal: 'center' }, border: KHUNG }); }); r++; }
        const dongTieuDe = r - 1;
        (o.rows || []).forEach(row => {
            if (Array.isArray(row)) row = row.map(kvBoO); else if (row && row.gop) row.gop = kvBoO(row.gop);
            if (row && row.gop) {
                ws.mergeCells(r, 1, r, nc); Object.assign(ws.getCell(r, 1), { value: row.gop, font: Object.assign({}, FONT, { bold: true }), fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3E8CB' } }, alignment: { vertical: 'middle', wrapText: true }, border: KHUNG });
                for (let k = 2; k <= nc; k++) ws.getCell(r, k).border = KHUNG; r++; return;
            }
            for (let k = 0; k < nc; k++) { const v = row[k]; Object.assign(ws.getCell(r, k + 1), { value: v == null ? '' : (typeof v === 'number' ? v : xlsChu(v)), font: FONT, alignment: { vertical: 'middle', wrapText: true }, border: KHUNG }); }
            r++;
        });
        o.cols.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
        ws.views = [{ state: 'frozen', ySplit: dongTieuDe, xSplit: 0 }];
        ws.pageSetup.printTitlesRow = r0 + ':' + dongTieuDe;
        return ws;
    }
    function kvXlsCanBo(wb, c, o) {
        const rows = kvTrong(20, 8); kvDsCanBo(c).slice(0, 20).forEach((a, i) => { rows[i] = [i + 1, a[0], kvNgay(a[1]), kvNgay(a[2]), a[3], a[4], '', a[5]]; });
        kvXlsSheet(wb, 'Can bo quan ly', { tieuDe: 'CÁN BỘ QUẢN LÝ', phu: [], cols: [5, 28, 16, 16, 16, 16, 24, 20], hdr: [[{ t: 'TT', rs: 2 }, { t: o.hoTen || 'Họ và tên cán bộ', rs: 2 }, { t: 'Ngày nhận quản lý địa bàn', rs: 2 }, { t: 'Ngày nhận bàn giao', rs: 2 }, { t: o.kyNhan || 'Ký nhận/Ký số bàn giao', cs: 2 }, { t: o.thuTruong || 'Thủ trưởng đơn vị (Ký xác nhận/Ký số)', rs: 2 }, { t: 'Ghi chú', rs: 2 }], [{ t: 'Người giao' }, { t: 'Người nhận' }]], so: kvSo(8), rows });
    }

    // ===================== CT13 — THỐNG KÊ TÌNH HÌNH, KẾT QUẢ ĐĂNG KÝ, QUẢN LÝ CƯ TRÚ (TT 116/2026/TT-BCA) =====================
    // Dựng đúng 3 trang A4 ngang của mẫu gốc (trang 41–43 Thông tư): I; II (3 bảng cột 1–53); III (cột 1–20); IV (3 bảng cột 1–60);
    // V (cột 1–15); VI (cột 1–17); chữ ký. Giữ nguyên số cột như bản gốc (bản gốc IV bỏ số 6, 7; VI bỏ số 6–8).
    // Tự điền "Kỳ này" từ dữ liệu trong phạm vi được giao; "Kỳ trước" lấy từ lần lập CT13 trước (lưu máy chủ), "Tăng/giảm" = hiệu số.
    const CT_W = px => { const s = px.reduce((a, b) => a + b, 0); return px.map(x => +(x / s * 100).toFixed(2)); };
    const CT13 = {
        A: { cols: CT_W([88, 44, 43, 44, 43, 44, 42, 38, 48, 44, 42, 45, 53, 43, 43, 45, 44, 43, 43, 44, 42]), so: Array.from({ length: 21 }, (_, i) => String(i + 1)),
            hdr: [[{ t: 'Báo cáo', rs: 5, thuong: 1 }, { t: 'ĐĂNG KÝ THƯỜNG TRÚ', cs: 20, thuong: 1 }],
                [{ t: 'Tổng số', cs: 2, rs: 3, thuong: 1 }, { t: 'NK nữ', rs: 4, thuong: 1 }, { t: 'NK Từ 14 tuổi trở lên', rs: 4, thuong: 1 }, { t: 'KHÔNG CƯ TRÚ TẠI NƠI ĐÃ ĐĂNG KÝ THƯỜNG TRÚ', cs: 16, thuong: 1 }],
                [{ t: 'Tổng số', cs: 2, rs: 2, thuong: 1 }, { t: 'NK nữ', rs: 3, thuong: 1 }, { t: 'NK từ 14 tuổi trở lên', rs: 3, thuong: 1 }, { t: 'Đi ngoài tỉnh', cs: 4, thuong: 1 }, { t: 'Đi ngoài xã trong tỉnh', cs: 4, thuong: 1 }, { t: 'Trong xã', cs: 4, thuong: 1 }],
                [{ t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'NK Nữ', rs: 2, thuong: 1 }, { t: 'NK từ 14 tuổi trở lên', rs: 2, thuong: 1 }, { t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'NK Nữ', rs: 2, thuong: 1 }, { t: 'NK từ 14 tuổi trở lên', rs: 2, thuong: 1 }, { t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'NK Nữ', rs: 2, thuong: 1 }, { t: 'NK từ 14 tuổi trở lên', rs: 2, thuong: 1 }],
                ['Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK'].map(t => ({ t, thuong: 1 }))] },
        B: { cols: CT_W([51, 53, 62, 79, 55, 61, 43, 80, 65, 70, 44, 76, 55, 55, 52, 64]), so: Array.from({ length: 16 }, (_, i) => String(22 + i)),
            hdr: [[{ t: 'HỘ, NHÂN KHẨU ĐĂNG KÝ TẠM TRÚ', cs: 14, thuong: 1 }, { t: 'Khai báo thông tin về cư trú', cs: 2, rs: 2, thuong: 1 }],
                [{ t: 'Tổng số', cs: 2, rs: 2, thuong: 1 }, { t: 'NK nữ', rs: 3, thuong: 1 }, { t: 'NK từ 14 tuổi trở lên', rs: 3, thuong: 1 }, { t: 'Ngoài tỉnh đến', cs: 4, thuong: 1 }, { t: 'Ngoài xã trong tỉnh đến', cs: 4, thuong: 1 }, { t: 'Trong xã', cs: 2, rs: 2, thuong: 1 }],
                [{ t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'NK Nữ', rs: 2, thuong: 1 }, { t: 'NK từ 14 tuổi trở lên', rs: 2, thuong: 1 }, { t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'NK Nữ', rs: 2, thuong: 1 }, { t: 'NK từ 14 tuổi trở lên', rs: 2, thuong: 1 }, { t: 'Hộ', rs: 2, thuong: 1 }, { t: 'Nhân khẩu', rs: 2, thuong: 1 }],
                ['Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK'].map(t => ({ t, thuong: 1 }))], gach: [8, 9, 10, 11] },
        C: { cols: CT_W([62, 82, 57, 84, 61, 52, 54, 59, 61, 50, 52, 53, 51, 66, 62, 59]), so: Array.from({ length: 16 }, (_, i) => String(38 + i)),
            hdr: [[{ t: 'THỰC TẾ CƯ TRÚ NHƯNG CHƯA<br>ĐĂNG KÝ THƯỜNG TRÚ, ĐĂNG KÝ TẠM TRÚ', cs: 4, thuong: 1 }, { t: 'NHÂN KHẨU LƯU TRÚ', cs: 5, thuong: 1 }, { t: 'NHÂN KHẨU<br>TẠM VẮNG', cs: 2, thuong: 1 }, { t: 'ĐỐI TƯỢNG QUẢN LÝ', cs: 5, thuong: 1 }],
                [{ t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'NK Nữ', rs: 2, thuong: 1 }, { t: 'NK từ 14 tuổi trở lên', rs: 2, thuong: 1 }, { t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'Trong đó', cs: 4, thuong: 1 }, { t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'Nữ', rs: 2, thuong: 1 }, { t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'Trong đó', cs: 4, thuong: 1 }],
                ['Hộ', 'NK', 'Hộ gia đình', 'Cơ sở chữa bệnh', 'Cơ sở lưu trú du lịch', 'Cơ sở lưu trú khác', 'Theo pháp luật', 'Theo nghiệp vụ', 'Đối tượng có tiền án, tiền sự', 'Đối tượng truy nã'].map(t => ({ t, thuong: 1 }))] },
        III: { cols: CT_W(new Array(20).fill(48)), so: Array.from({ length: 20 }, (_, i) => String(i + 1)),
            hdr: [['Người Việt Nam định cư ở nước ngoài về Việt Nam cư trú', 'Hộ, nhân khẩu trong cơ sở tín ngưỡng, cơ sở tôn giáo', 'Hộ, nhân khẩu trong cơ sở trợ giúp xã hội', 'Hộ, nhân khẩu sống trên tàu, thuyền, phương tiện khác có khả năng di chuyển', 'Hộ, nhân khẩu ở khu vực biên giới'].map(t => ({ t, cs: 4, thuong: 1 })),
                [].concat(...Array.from({ length: 5 }, () => [{ t: 'Thường trú', cs: 2, thuong: 1 }, { t: 'Tạm trú', cs: 2, thuong: 1 }])),
                [].concat(...Array.from({ length: 10 }, () => [{ t: 'Hộ', thuong: 1 }, { t: 'NK', thuong: 1 }]))] },
        IV1: { cols: CT_W([40, 38, 39, 39, 40, 57, 57, 56, 57, 55, 38, 40, 40, 40, 43, 62, 52, 52, 60, 55]), so: ['1', '2', '3', '4', '5', '8', '9', '10', '11', '12', '13', '14', '15', '16', '17', '18', '19', '20', '21', '22'],
            hdr: [[{ t: 'ĐĂNG KÝ THƯỜNG TRÚ', cs: 10, thuong: 1 }, { t: 'TÁCH HỘ', cs: 2, thuong: 1 }, { t: 'XÓA ĐĂNG KÝ THƯỜNG TRÚ', cs: 8, thuong: 1 }],
                [{ t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'NK mới sinh', rs: 2, thuong: 1 }, { t: 'Ngoài tỉnh đến', cs: 2, thuong: 1 }, { t: 'Ngoài xã trong tỉnh đến', cs: 2, thuong: 1 }, { t: 'Trong xã', cs: 2, thuong: 1 }, { t: 'Định cư ở nước ngoài về (NK)', rs: 2, thuong: 1 }, { t: 'Hộ', rs: 2, thuong: 1 }, { t: 'NK', rs: 2, thuong: 1 }, { t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'Trong đó', cs: 6, thuong: 1 }],
                ['Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Chết, mất tích', 'Vắng mặt từ 12 tháng trở lên', 'Hủy bỏ đăng ký', 'Ra nước ngoài định cư', 'Thôi, hủy, tước quốc tịch', 'Không còn chỗ ở hợp pháp'].map(t => ({ t, thuong: 1 }))] },
        IV2: { cols: CT_W([31, 32, 33, 31, 32, 30, 32, 45, 31, 33, 42, 44, 41, 60, 42, 50, 66, 66, 46, 44, 45, 45, 44]), so: Array.from({ length: 23 }, (_, i) => String(23 + i)),
            hdr: [[{ t: 'ĐĂNG KÝ TẠM TRÚ', cs: 8, thuong: 1 }, { t: 'XÓA ĐĂNG KÝ TẠM TRÚ', cs: 8, thuong: 1 }, { t: 'GIA HẠN TẠM TRÚ', cs: 2, thuong: 1 }, { t: 'TIẾP NHẬN THÔNG BÁO LƯU TRÚ', cs: 5, thuong: 1 }],
                [{ t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'Ngoài tỉnh đến', cs: 2, thuong: 1 }, { t: 'Ngoài xã trong tỉnh', cs: 2, thuong: 1 }, { t: 'Trong xã', cs: 2, thuong: 1 }, { t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'Trong đó', cs: 6, thuong: 1 }, { t: 'Hộ', rs: 2, thuong: 1 }, { t: 'NK', rs: 2, thuong: 1 }, { t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'Hộ gia đình', rs: 2, thuong: 1 }, { t: 'Cơ sở chữa bệnh', rs: 2, thuong: 1 }, { t: 'Cơ sở lưu trú du lịch', rs: 2, thuong: 1 }, { t: 'Cơ sở lưu trú khác', rs: 2, thuong: 1 }],
                ['Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Hộ', 'NK', 'Chết, mất tích', 'Vắng mặt từ 6 tháng trở lên', 'Hủy bỏ đăng ký', 'Đã được đăng ký thường trú tại chính nơi tạm trú', 'Thôi, hủy, tước quốc tịch', 'Không còn chỗ ở hợp pháp'].map(t => ({ t, thuong: 1 }))], gach: [4, 5] },
        IV3: { cols: CT_W([47, 43, 31, 37, 43, 48, 100, 42, 75, 82, 63, 90, 90, 87, 87]), so: Array.from({ length: 15 }, (_, i) => String(46 + i)),
            hdr: [[{ t: 'KHAI BÁO CƯ TRÚ', cs: 2, thuong: 1 }, { t: 'ĐIỀU CHỈNH THÔNG TIN VỀ CƯ TRÚ', cs: 5, thuong: 1 }, { t: 'XÁC NHẬN THÔNG TIN VỀ CƯ TRÚ', cs: 3, thuong: 1 }, { t: 'KHAI BÁO TẠM VẮNG', cs: 5, thuong: 1 }],
                [{ t: 'Hộ', rs: 2, thuong: 1 }, { t: 'NK', rs: 2, thuong: 1 }, { t: 'Tổng số', cs: 2, thuong: 1 }, { t: 'Trong đó', cs: 3, thuong: 1 }, { t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'Trong đó', cs: 2, thuong: 1 }, { t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'Trong đó', cs: 4, thuong: 1 }],
                ['Hộ', 'NK', 'Thay đổi chủ hộ', 'Thay đổi thông tin về hộ tịch', 'Thay đổi về địa chỉ nơi cư trú do có sự điều chỉnh về địa giới đơn vị hành chính', 'Cấp cho NK thường trú trên địa bàn quản lý', 'Cấp cho NK thường trú khác địa bàn quản lý', 'Điểm a khoản 1 Điều 31 Luật Cư trú', 'Điểm b khoản 1 Điều 31 Luật Cư trú', 'Điểm c khoản 1 Điều 31 Luật Cư trú', 'Điểm d khoản 1 Điều 31 Luật Cư trú'].map(t => ({ t, thuong: 1 }))] },
        V: { cols: CT_W(new Array(15).fill(64)), so: Array.from({ length: 15 }, (_, i) => String(i + 1)),
            hdr: [[{ t: 'KIỂM TRA CƯ TRÚ', cs: 5, thuong: 1 }, { t: 'XỬ LÝ VI PHẠM', cs: 6, thuong: 1 }, { t: 'GIẢI QUYẾT KHIẾU NẠI, TỐ CÁO<br>(trường hợp)', cs: 4, thuong: 1 }],
                [{ t: 'Tổng số', rs: 3, thuong: 1 }, { t: 'Trong đó', cs: 4, thuong: 1 }, { t: 'Tổng số', rs: 3, thuong: 1 }, { t: 'Trong đó', cs: 5, thuong: 1 }, { t: 'Khiếu nại', cs: 2, thuong: 1 }, { t: 'Tố cáo', cs: 2, thuong: 1 }],
                [{ t: 'Hộ gia đình', rs: 2, thuong: 1 }, { t: 'Cơ sở chữa bệnh', rs: 2, thuong: 1 }, { t: 'Cơ sở lưu trú du lịch', rs: 2, thuong: 1 }, { t: 'Địa điểm lưu trú khác', rs: 2, thuong: 1 }, { t: 'Cảnh cáo', rs: 2, thuong: 1 }, { t: 'Phạt tiền', cs: 2, thuong: 1 }, { t: 'Huỷ bỏ đăng ký', cs: 2, thuong: 1 }, { t: 'Nhận', rs: 2, thuong: 1 }, { t: 'Giải quyết', rs: 2, thuong: 1 }, { t: 'Nhận', rs: 2, thuong: 1 }, { t: 'Giải quyết', rs: 2, thuong: 1 }],
                ['Trường hợp', 'Số tiền', 'Thường trú', 'Tạm trú'].map(t => ({ t, thuong: 1 }))] },
        VI: { cols: CT_W([110, 54, 88, 126, 100, 55, 55, 55, 55, 55, 55, 54, 55, 48]), so: ['1', '2', '3', '4', '5', '9', '10', '11', '12', '13', '14', '15', '16', '17'],
            hdr: [[{ t: 'KẾT QUẢ CÔNG TÁC TÀNG THƯ HỒ SƠ CƯ TRÚ', cs: 8, thuong: 1 }, { t: 'PHƯƠNG TIỆN, NƠI LƯU TRỮ', cs: 6, thuong: 1 }],
                [{ t: 'Tổng số hồ sơ cư trú đã lập', rs: 3, thuong: 1 }, { t: 'Hồ sơ đăng ký cư trú đã được cập nhật thông tin', cs: 4, thuong: 1 }, { t: 'Tra cứu, khai thác hồ sơ tài liệu', cs: 3, thuong: 1 }, { t: 'Tủ, giá hồ sơ', cs: 2, rs: 2, thuong: 1 }, { t: 'Máy vi tính', cs: 2, rs: 2, thuong: 1 }, { t: 'Diện tích nơi lưu trữ', cs: 2, rs: 2, thuong: 1 }],
                [{ t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'Trong đó', cs: 3, thuong: 1 }, { t: 'Tổng số', rs: 2, thuong: 1 }, { t: 'Trong đó', cs: 2, thuong: 1 }],
                ['do cơ quan đăng ký cư trú có thẩm quyền chuyển đến', 'do lực lượng Cảnh sát khu vực, Công an xã và các lực lượng nghiệp vụ khác chuyển đến', 'do cơ quan, tổ chức, cá nhân liên quan cung cấp', 'ĐKQL cư trú', 'Yêu cầu nghiệp vụ', 'Hiện có', 'Đề xuất bổ sung', 'Hiện có', 'Đề xuất bổ sung', 'Diện tích (m2)', 'Đề xuất mở rộng (m2)'].map(t => ({ t, thuong: 1 }))] }
    };
    // Phân loại địa chỉ so với địa bàn: 'xa' (trong xã/phường), 'tinh' (ngoài xã trong tỉnh), 'ngoai' (ngoài tỉnh), '' (không rõ)
    function ctNoi(addr, ch) {
        const n = boDauTiengViet(T(addr)).toLowerCase(); if (!n) return '';
        const px = boDauTiengViet(T(ch.tenPhuong || (typeof khuVucHienTai !== 'undefined' ? khuVucHienTai : ''))).toLowerCase().replace(/^(phuong|xa|dac khu)\s+/, '').trim();
        const tinh = boDauTiengViet(T(ch.tp)).toLowerCase().replace(/^(thanh pho|tinh|tp\.?)\s+/, '').trim();
        const coXa = px && n.includes(px), coTinh = tinh && n.includes(tinh);
        // Nhận tên tỉnh (34 tỉnh mới + tên tỉnh cũ trước 01/7/2025): khác tỉnh của đơn vị → ngoài tỉnh
        const tKhac = typeof ctTinhCua === 'function' ? ctTinhCua(addr) : '', tCB = typeof ctTinhMoi === 'function' ? ctTinhMoi(ch.tp || '') : tinh;
        if (tKhac && tCB && tKhac !== tCB) return 'ngoai';
        if (coXa) return 'xa';
        if (coTinh || (tKhac && tKhac === tCB)) return 'tinh';
        if (/(tinh|thanh pho|tp\.|quan|huyen|thi xa|xa |phuong)/.test(n) || n.split(',').length >= 3) return 'ngoai';
        if (/(khu vuc|kv\s*\d|\bo\s*\d|hem|to\s*\d|khom|ap\s)/.test(n)) return 'xa';
        return '';
    }
    // Nhân khẩu thường trú KHÔNG cư trú tại nơi đăng ký thường trú (KV8 cột 4, 12; CT13 cột 6–21).
    // Trả về null = đang cư trú tại nơi ĐKTT; 'ngoai' | 'tinh' | 'xa' | '' (không rõ nơi đến) = không cư trú.
    // Nguyên tắc: chỉ tính khi có căn cứ rõ — đang ở nước ngoài, đã ghi "chuyển đi/ở nơi khác", hoặc Nơi ở hiện tại
    // khác số nhà/tuyến đường của hộ. Nơi ở hiện tại ghi cùng số nhà, cùng đường (kể cả viết khác: "P. Tân An", tên phường cũ,
    // "KV7"…) là ĐANG CƯ TRÚ.
    const ctSoNha = a => { const x = /^\s*(?:số nhà|số|sn|nhà số)?\s*(\d+[a-zA-Z]?(?:\s*\/\s*\d+[a-zA-Z]?)*)/i.exec(T(a).split(/[,;]/)[0] || ''); return x ? x[1].replace(/\s+/g, '').toLowerCase() : ''; };
    const ctChuanDC = a => boDauTiengViet(T(a)).toLowerCase().replace(/\b(so nha|so|sn|duong|d\.|hem|kiet|khu vuc|kv|phuong|p\.|xa|quan|q\.|huyen|thanh pho|tp\.?|tinh|viet nam|khom|to)\b/g, ' ').replace(/[^a-z0-9/]+/g, ' ').replace(/\s+/g, ' ').trim();
    function ctKhongCuTruTT(t, ho, ch) {
        const tt = T(t.trangThaiBienDong);
        if (tt === 'Ở nước ngoài') return '';
        const noi = T(t.noiOHienTai), coCT = T(t.noiOXa) || T(t.noiOTinh);
        if (!noi && !coCT) return null;
        const dc = T(ho.diaChi);
        if (noi && dc) {
            const a = ctChuanDC(noi), b = ctChuanDC(dc);
            if (a === b || (a.length >= 6 && (b.startsWith(a) || a.startsWith(b)))) return null;
            const s1 = ctSoNha(noi), s2 = ctSoNha(dc), d1 = typeof kvDuongTuDiaChi === 'function' ? boDauTiengViet(kvDuongTuDiaChi(noi)).toLowerCase() : '', d2 = typeof kvDuongTuDiaChi === 'function' ? boDauTiengViet(kvDuongTuDiaChi(dc)).toLowerCase() : '';
            if (s1 && s1 === s2 && (!d1 || !d2 || d1 === d2)) return null;   // cùng số nhà, cùng đường → đang ở tại nơi đăng ký
        }
        const l = ctNoiTV(t, 'noiO', ch, noi);
        if (l === 'ngoai' || l === 'tinh') return l;
        // trong phường (hoặc không xác định được): chỉ tính khi có số nhà/đường khác rõ ràng
        if (noi && dc) { const s1 = ctSoNha(noi), s2 = ctSoNha(dc); if (s1 && s2 && s1 !== s2) return 'xa'; const d1 = typeof kvDuongTuDiaChi === 'function' ? kvDuongTuDiaChi(noi) : '', d2 = typeof kvDuongTuDiaChi === 'function' ? kvDuongTuDiaChi(dc) : ''; if (d1 && d2 && boDauTiengViet(d1).toLowerCase() !== boDauTiengViet(d2).toLowerCase()) return 'xa'; }
        if (!dc && l === 'xa') return 'xa';
        return null;
    }
    const ctLoaiNoi = ho => { const l = boDauTiengViet(T(ho.loaiHinhNoiO)).toLowerCase(); return /chua benh|benh vien/.test(l) ? 'cb' : /luu tru du lich|khach san|nha nghi|homestay/.test(l) ? 'dl' : (!l || /ho gia dinh|cho thue|ky tuc|nguoi lao dong/.test(l)) ? 'hgd' : 'khac'; };
    let ctTVCache = null;
    let ctTVLuc = 0;
    async function ctTaiTamVang() {
        if (ctTVCache && Date.now() - ctTVLuc < 120000) return ctTVCache;   // (v2026.12.29) dùng lại trong 2 phút
        ctTVLuc = Date.now();
        let ds = [];
        try {
            if (typeof CHE_DO_FIREBASE !== 'undefined' && CHE_DO_FIREBASE && typeof dbFirestore !== 'undefined' && dbFirestore) {
                const snap = await apDungPhamViCSKV(dbFirestore.collection('khai_bao_tam_vang').where('phuong', '==', khuVucHienTai)).get();
                ds = snap.docs.map(d => Object.assign({ id: d.id }, d.data()));
            } else ds = JSON.parse(localStorage.getItem('khaiBaoTamVangCacheV1') || '[]');
        } catch (e) { ds = window._dsKhaiBaoTamVangHienTai || []; }
        ctTVCache = ds; return ds;
    }
    // Số liệu "Kỳ này" theo số cột của mẫu: { A:{2..21}, B:{22..37}, C:{38..53}, III:{1..20}, IV:{1..60}, V:{1..15}, I:{ho,nk,nu,du14} }
    // Số hiệu lực = số tự tính + số đã sửa tay của kỳ (Bảng số liệu kỳ, dùng chung với KV8)
    function ct13SoLieu(c) { return bskCT(c, ct13SoLieuGoc(c)); }
    function ct13SoLieuGoc(c) {
        const ch = c.ch, tu = kvDate(c.v.tuNgay), den = kvDate(c.v.denNgay), moc = den || new Date(), ds = kyDsHo(c), tvAll = c._tv || [];
        const R = { A: {}, B: {}, C: {}, III: {}, IV: {}, V: {}, I: { ho: 0, nk: 0, nu: 0, du14: 0 } };
        const cong = (o, k, n) => { o[k] = (o[k] || 0) + (n == null ? 1 : n); };
        const du14 = t => { const a = kvTuoi(t.ngaySinh, moc); return a != null && a >= 14; };
        const nguoi = (o, ks, t) => { cong(o, ks[0]); if (kvNu(t)) cong(o, ks[1]); if (du14(t)) cong(o, ks[2]); };
        const trongKy = d => kvTrongKy(d, tu, den);
        ds.forEach(ho => {
            const dien = T(ho.dienNghiepVu) || 'Thường trú', tv = (ho.thanhVien || []).filter(kvConCuTru), ln = ctLoaiNoi(ho);
            if (tv.length) { R.I.ho++; tv.forEach(t => { R.I.nk++; if (kvNu(t)) R.I.nu++; if (du14(t)) R.I.du14++; }); }
            if (dien === 'Thường trú' && tv.length) {
                cong(R.A, 2); tv.forEach(t => nguoi(R.A, [3, 4, 5], t));
                const kc = new Map(); tv.forEach(t => kc.set(t, ctKhongCuTruTT(t, ho, ch)));
                const xa = tv.filter(t => kc.get(t) !== null);
                const loai = t => kc.get(t) || '';
                xa.forEach(t => { nguoi(R.A, [7, 8, 9], t); const l = loai(t), b = l === 'ngoai' ? 10 : l === 'tinh' ? 14 : l === 'xa' ? 18 : 0; if (b) nguoi(R.A, [b + 1, b + 2, b + 3], t); });
                if (xa.length && xa.length === tv.length) { cong(R.A, 6); const ls = new Set(xa.map(loai)); if (ls.size === 1) { const l = [...ls][0], b = l === 'ngoai' ? 10 : l === 'tinh' ? 14 : l === 'xa' ? 18 : 0; if (b) cong(R.A, b); } }
            }
            if (dien === 'Tạm trú' && tv.length) {
                cong(R.B, 22); tv.forEach(t => nguoi(R.B, [23, 24, 25], t));
                const goc = t => ctNoiTV(t, 'thuongTru', ch, T(t.noiThuongTru) || T(ho.diaChiThuongTruGoc));
                const lChu = goc(tv[0]);
                tv.forEach(t => { const l = goc(t); if (l === 'ngoai') nguoi(R.B, [27, 28, 29], t); else if (l === 'xa') cong(R.B, 35); });
                if (lChu === 'ngoai') cong(R.B, 26); else if (lChu === 'xa') cong(R.B, 34);
            }
            if (dien === 'NOHN' && tv.length) { cong(R.C, 38); tv.forEach(t => nguoi(R.C, [39, 40, 41], t)); }
            if (dien === 'Lưu trú') tv.forEach(t => { cong(R.C, 42); cong(R.C, ln === 'hgd' ? 43 : ln === 'cb' ? 44 : ln === 'dl' ? 45 : 46); });
            // III. các loại hộ
            const l3 = /tin nguong|ton giao/.test(boDauTiengViet(T(ho.loaiHinhNoiO)).toLowerCase()) ? 5 : /tro giup xa hoi/.test(boDauTiengViet(T(ho.loaiHinhNoiO)).toLowerCase()) ? 9 : /phuong tien|tau|thuyen/.test(boDauTiengViet(T(ho.loaiHinhNoiO)).toLowerCase()) ? 13 : 0;
            if (l3 && tv.length && (dien === 'Thường trú' || dien === 'Tạm trú')) { const b = l3 + (dien === 'Tạm trú' ? 2 : 0); cong(R.III, b); cong(R.III, b + 1, tv.length); }
            // IV. kết quả trong kỳ (phần có dữ liệu)
            if (dien === 'Thường trú') {
                (ho.thanhVien || []).forEach(t => { if (trongKy(t.ngaySinh) && kvConCuTru(t)) cong(R.IV, 3); });
                const xoa = (ho.thanhVien || []).filter(t => KV_GIAM.includes(T(t.trangThaiBienDong)) && trongKy(t.ngayBienDong));
                xoa.forEach(t => { cong(R.IV, 16); if (T(t.trangThaiBienDong) === 'Đã chết') cong(R.IV, 17); });
                if (xoa.length && xoa.length === (ho.thanhVien || []).length) cong(R.IV, 15);
            }
            if (dien === 'Tạm trú') {
                const xoa = (ho.thanhVien || []).filter(t => KV_GIAM.includes(T(t.trangThaiBienDong)) && trongKy(t.ngayBienDong));
                xoa.forEach(t => { cong(R.IV, 32); if (T(t.trangThaiBienDong) === 'Đã chết') cong(R.IV, 33); });
                if (xoa.length && xoa.length === (ho.thanhVien || []).length) cong(R.IV, 31);
                (ho.thanhVien || []).forEach(t => { if (trongKy(t.tuNgayTT)) { cong(R.IV, 24); const l = ctNoiTV(t, 'thuongTru', ch, T(t.noiThuongTru) || T(ho.diaChiThuongTruGoc)); if (l === 'ngoai') cong(R.IV, 26); else if (l === 'xa') cong(R.IV, 30); } });
                if ((ho.thanhVien || []).some(t => trongKy(t.tuNgayTT))) { cong(R.IV, 23); const t0 = (ho.thanhVien || [])[0] || {}, l = ctNoiTV(t0, 'thuongTru', ch, T(t0.noiThuongTru) || T(ho.diaChiThuongTruGoc)); if (l === 'ngoai') cong(R.IV, 25); else if (l === 'xa') cong(R.IV, 29); }
            }
            if ((dien === 'Tạm trú' || dien === 'Lưu trú') && (ho.lichSuGiaHan || []).some(g => trongKy(g.ngayThucHien))) { cong(R.IV, 39); cong(R.IV, 40, tv.length); }
            // V. kiểm tra cư trú trong kỳ
            kvLanKiemTra(ho, tu, den).forEach(() => { cong(R.V, 1); cong(R.V, ln === 'hgd' ? 2 : ln === 'cb' ? 3 : ln === 'dl' ? 4 : 5); });
        });
        // tạm vắng trong kỳ
        const tvKy = tvAll.filter(k => { const a = kvDate(k.tuNgay), b = kvDate(k.denNgay); return a && (!den || a <= den) && (!b || !tu || b >= tu); });
        const nuTheoCccd = {}; ds.forEach(ho => (ho.thanhVien || []).forEach(t => { if (T(t.cccd)) nuTheoCccd[T(t.cccd)] = kvNu(t); }));
        tvKy.forEach(k => { cong(R.C, 47); if (nuTheoCccd[T(k.cccd)]) cong(R.C, 48); });
        tvAll.filter(k => trongKy(k.tuNgay)).forEach(k => { cong(R.IV, 56); const m = /đi[eể]m\s*([abcd])/i.exec(T(k.dien)) || /^([abcd])\b/i.exec(T(k.dien)); if (m) cong(R.IV, 57 + 'abcd'.indexOf(m[1].toLowerCase())); });
        // đối tượng đang quản lý
        (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).filter(d => !(d.cd && d.cd.ketThuc)).forEach(d => {
            cong(R.C, 49); const nv = typeof dtNhomCuaBanGhi === 'function' && dtNhomCuaBanGhi(d) === 'nghiep_vu'; cong(R.C, nv ? 51 : 50);
            if (T(d.tienAnTienSu) && !/^(không|chưa|khong)/i.test(T(d.tienAnTienSu))) cong(R.C, 52);
        });
        if (typeof ttCongCT13 === 'function') ttCongCT13(R, c._tt || [], tu, den);
        return R;
    }
    // Lưu "Kỳ này" để làm "Kỳ trước" cho lần sau (máy chủ so_cskv nếu đã mở quyền, không thì trên máy)
    function ct13KyTruoc(tuNgay) {
        let ds = []; try { ds = JSON.parse(nho('ct13Ky') || '[]') || []; } catch (e) { }
        const tu = T(tuNgay); return ds.filter(x => x && x.den && (!tu || x.den < tu)).sort((a, b) => a.den.localeCompare(b.den)).pop() || null;
    }
    // Gộp số "Kỳ này" đọc từ bản đã sửa vào số tính từ dữ liệu (ô đã sửa ưu tiên)
    function ct13GopSua(R, S) {
        if (!S) return R; R = R ? JSON.parse(JSON.stringify(R)) : { A: {}, B: {}, C: {}, III: {}, IV: {}, V: {}, VI: {}, I: { ho: 0, nk: 0, nu: 0, du14: 0 } };
        Object.keys(S).forEach(b => { R[b] = R[b] || {}; Object.keys(S[b]).forEach(k => { R[b][k] = S[b][k]; }); }); return R;
    }
    function ct13LuuKy(v, R) {
        if (!T(v.denNgay) || !R) return;
        let ds = []; try { ds = JSON.parse(nho('ct13Ky') || '[]') || []; } catch (e) { }
        ds = ds.filter(x => x && x.den !== v.denNgay); ds.push({ den: v.denNgay, tu: v.tuNgay, A: R.A, B: R.B, C: R.C, III: R.III });
        ds.sort((a, b) => a.den.localeCompare(b.den)); ghiNho('ct13Ky', JSON.stringify(ds.slice(-24)));
    }
    function ct13Dong(R, truoc, bang, cot, nhan, gach, danh) {   // 3 dòng: Kỳ trước / Tăng (+), giảm (-) / Kỳ này; danh: đánh dấu ô Kỳ này (đọc lại bản đã sửa)
        const so = (o, k) => (o && o[k] != null ? o[k] : (o ? 0 : null));
        const fm = n => n == null ? '' : Number(n).toLocaleString('vi-VN');
        const r1 = [], r2 = [], r3 = [];
        cot.forEach((k, i) => {
            if (gach && gach.includes(i)) { r1.push('-'); r2.push('-'); r3.push('-'); return; }
            const a = truoc ? so(truoc[bang], k) : null, b = R ? so(R[bang], k) : null;
            const tg = a == null || b == null ? '' : (b - a > 0 ? '+' : '') + fm(b - a), kk = bang + ':' + k;
            if (danh) { r1.push({ h: fm(a), kt: kk, sua: !!(truoc && truoc._sua && truoc._sua.has(kk)) }); r2.push({ h: tg, tg: kk }); r3.push({ h: fm(b), ct: kk, sua: !!(R && R._sua && R._sua.has(kk)) }); }
            else { r1.push(fm(a)); r3.push(fm(b)); r2.push(tg); }
        });
        return nhan ? [[nhan[0]].concat(r1), [nhan[1]].concat(r2), [nhan[2]].concat(r3)] : [r1, r2, r3];
    }
    const CT_NHAN = ['Kỳ trước', '<span style="font-size:7pt">Tăng (+);<br>giảm (-)</span>', 'Kỳ này'];
    function ct13Bang(k, rows, o) {
        const s = CT13[k]; o = o || {};
        return kvBang({ cols: s.cols, hdr: s.hdr, so: s.so, rows, h: o.h || '0.42cm', fs: o.fs || 8.5, fsH: o.fsH || 8, can: s.cols.map((_, i) => (o.trai0 && i === 0) ? 'l' : 'c') });
    }
    function ct13Html(c) {
        const v = c.v, tuDien = v.tuDien !== false, R0 = tuDien ? ct13SoLieu(c) : bskCT(c, null), R = R0 && R0._co ? R0 : null, truoc = bskKyTruoc(c, (tuDien && v.kyTruoc !== false) ? ct13KyTruocTinh(c) : null);
        c._ct13 = R; const ngay = d => { const x = kvTach(d); return x.d ? `${x.d}/${x.m}/${x.y}` : '........./........./.................'; };
        const sec = t => kvP('<b>' + t + '</b>', { fs: 10, m: '2pt 0 2pt 0' });
        let h = '';
        // khung "Mẫu CT13…" (textbox neo theo trang, góc phải trên)
        h += `<div class="khung-mau" style="width:4.4cm;float:right;margin:0.15cm -0.5cm 0 0.2cm;text-align:center">` + ['Mẫu CT13 ban hành', 'theo TT số 116/2026/TT-BCA', 'ngày 29/6/2026'].map(x => `<p data-khung="24.3;1.65;4.4;around" style="margin:0;text-align:center;font-size:8pt;line-height:10pt">${x}</p>`).join('') + '</div>';
        h += kvTab([{ w: 6.6, h: 'CÔNG AN ' + (T(c.tinh) ? E(c.tinh) : '..........................') }, { w: 15.6, a: 'c', h: '<b style="font-size:13pt">THỐNG KÊ TÌNH HÌNH, KẾT QUẢ ĐĂNG KÝ, QUẢN LÝ CƯ TRÚ</b>' }], { fs: 11, m: '0.15cm 0 0 0' });
        h += kvTab([{ w: 6.6, h: T(c.xa) ? 'CÔNG AN ' + E(c.xa) : '..........................................' }, { w: 15.6, a: 'c', h: `<i>(Từ ngày ${ngay(v.tuNgay)} đến ngày ${ngay(v.denNgay)})</i>` }], { fs: 11, m: '0 0 6pt 0' });
        const so = (n, k) => R ? `<b data-ct="I:${k}"${R._sua.has('I:' + k) ? ' data-sua="1"' : ''}>` + Number(n).toLocaleString('vi-VN') + '</b>' : `<b data-ct="I:${k}">...............</b>`;
        h += kvP(`<b>I. HỘ, NHÂN KHẨU HIỆN ĐANG CƯ TRÚ:</b> Tổng số: ${so(R && R.I.ho, 'ho')} hộ; ${so(R && R.I.nk, 'nk')} nhân khẩu; Trong đó: ${so(R && R.I.nu, 'nu')} NK nữ; ${so(R && R.I.du14, 'du14')} NK từ 14 tuổi trở lên;`, { fs: 10, m: '0 0 1pt 0' });
        h += sec('II. THỐNG KÊ THEO HÌNH THỨC CƯ TRÚ');
        const cotA = Array.from({ length: 20 }, (_, i) => i + 2), cotB = Array.from({ length: 16 }, (_, i) => i + 22), cotC = Array.from({ length: 16 }, (_, i) => i + 38);
        h += ct13Bang('A', ct13Dong(R, truoc, 'A', cotA, CT_NHAN, null, true), { trai0: true });
        h += kvP('&nbsp;', { fs: 4 }) + ct13Bang('B', ct13Dong(R, truoc, 'B', cotB, null, CT13.B.gach, true));
        h += kvP('&nbsp;', { fs: 4 }) + ct13Bang('C', ct13Dong(R, truoc, 'C', cotC, null, null, true));
        // trang 2
        h += NGAT + sec('III. CÁC LOẠI HỘ, NHÂN KHẨU') + ct13Bang('III', ct13Dong(R, truoc, 'III', Array.from({ length: 20 }, (_, i) => i + 1), null, null, true), { fsH: 7.5 });
        const mot = (cot, gach) => [cot.map((k, i) => gach && gach.includes(i) ? '-' : { h: R && R.IV[k] != null ? Number(R.IV[k]).toLocaleString('vi-VN') : '', ct: 'IV:' + k, sua: !!(R && R._sua.has('IV:' + k)) })];
        h += sec('IV. KẾT QUẢ ĐĂNG KÝ, QUẢN LÝ CƯ TRÚ') + ct13Bang('IV1', mot([1, 2, 3, 4, 5, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22]), { h: '0.45cm', fsH: 7, fs: 8 });
        h += kvP('&nbsp;', { fs: 4 }) + ct13Bang('IV2', mot(Array.from({ length: 23 }, (_, i) => i + 23), CT13.IV2.gach), { h: '0.45cm', fsH: 7, fs: 8 });
        h += kvP('&nbsp;', { fs: 4 }) + ct13Bang('IV3', mot(Array.from({ length: 15 }, (_, i) => i + 46)), { h: '0.45cm', fsH: 7, fs: 8 });
        // trang 3
        h += NGAT + sec('V. KIỂM TRA, XỬ LÝ VI PHẠM VÀ GIẢI QUYẾT KHIẾU NẠI, TỐ CÁO') + ct13Bang('V', [Array.from({ length: 15 }, (_, i) => ({ h: R && R.V[i + 1] != null ? Number(R.V[i + 1]).toLocaleString('vi-VN') : '', ct: 'V:' + (i + 1), sua: !!(R && R._sua.has('V:' + (i + 1))) }))], { h: '0.5cm' });
        h += kvP('&nbsp;', { fs: 6 }) + sec('VI. CÔNG TÁC TÀNG THƯ HỒ SƠ ĐĂNG KÝ CƯ TRÚ') + ct13Bang('VI', [Array.from({ length: 14 }, (_, i) => ({ h: R && R.VI[i + 1] != null ? Number(R.VI[i + 1]).toLocaleString('vi-VN') : '', ct: 'VI:' + (i + 1), sua: !!(R && R._sua.has('VI:' + (i + 1))) }))], { h: '0.5cm' });
        const nd = v.ngay ? kvNgayDong(c, v.ngay) : '..........., ngày.......tháng........ năm............';
        const K = [['<i>' + nd + '</i>', '<i>' + nd + '</i>'], ['<b>CÁN BỘ THỐNG KÊ</b>', '<b>THỦ TRƯỞNG CƠ QUAN</b>'], ['<i>(Ký, ghi rõ họ tên)</i>', '<i>(Ký, ghi rõ họ tên và đóng dấu)</i>'], ['<i>(Chữ ký số của cán bộ thống kê)</i>', '<i>(Chữ ký số của Thủ trưởng cơ quan)</i>'], ['', ''], ['', ''], ['', ''], [T(c.ch.canBoTen) ? '<b>' + E(c.ch.canBoTen) + '</b>' : '', T(c.ch.truongCA) ? '<b>' + E(c.ch.truongCA) + '</b>' : '']];
        K.forEach((r, i) => { h += kvTab([{ w: 2 }, { w: 9, a: 'c', h: r[0] }, { w: 4.2 }, { w: 9, a: 'c', h: r[1] }], { fs: 11, m: i === 0 ? '10pt 0 0 0' : '0', kn: i < K.length - 1 }); });
        c._tong = R ? `${R.I.ho} hộ, ${R.I.nk} nhân khẩu đang cư trú` + (truoc ? '; kỳ trước: ' + (c._nguonKT || 'lần lập đến ngày ' + kvNgay(truoc.den)) : '') : 'không tự điền';
        return h;
    }
    function ct13Xlsx(c) {
        const wb = new ExcelJS.Workbook(), v = c.v, R0 = v.tuDien !== false ? ct13SoLieu(c) : bskCT(c, null), R = (R0 && R0._co) || c._Rsua ? ct13GopSua(R0 && R0._co ? R0 : null, c._Rsua) : null, truoc = bskKyTruoc(c, (R && v.kyTruoc !== false && v.tuDien !== false) ? ct13KyTruocTinh(c) : null);
        const xh = hdr => hdr.map(r => r.map(x => typeof x === 'string' ? { t: x } : x));
        const phu = ['Công an ' + (c.xa || ''), '(Từ ngày ' + (kvNgay(v.tuNgay) || '……') + ' đến ngày ' + (kvNgay(v.denNgay) || '……') + ')', 'Mẫu CT13 ban hành theo TT số 116/2026/TT-BCA ngày 29/6/2026'];
        const S = (ten, k, rows, td) => kvXlsSheet(wb, ten, { tieuDe: 'THỐNG KÊ TÌNH HÌNH, KẾT QUẢ ĐĂNG KÝ, QUẢN LÝ CƯ TRÚ', phu: [td].concat(phu), cols: CT13[k].cols.map(w => Math.max(7, Math.round(w * 1.4))), hdr: xh(CT13[k].hdr), so: CT13[k].so, rows: rows.map(r => r.map(x => String(x).replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim())) });
        S('II.1 Dang ky thuong tru', 'A', ct13Dong(R, truoc, 'A', Array.from({ length: 20 }, (_, i) => i + 2), ['Kỳ trước', 'Tăng (+); giảm (-)', 'Kỳ này']), (R ? `I. Hộ, nhân khẩu hiện đang cư trú: ${R.I.ho} hộ; ${R.I.nk} nhân khẩu; ${R.I.nu} NK nữ; ${R.I.du14} NK từ 14 tuổi trở lên. ` : '') + 'II. Thống kê theo hình thức cư trú');
        S('II.2 Tam tru', 'B', ct13Dong(R, truoc, 'B', Array.from({ length: 16 }, (_, i) => i + 22), null, CT13.B.gach), 'II. (tiếp) Hộ, nhân khẩu đăng ký tạm trú — 3 dòng: kỳ trước / tăng (+), giảm (-) / kỳ này');
        S('II.3 NOHN-LT-TV-DT', 'C', ct13Dong(R, truoc, 'C', Array.from({ length: 16 }, (_, i) => i + 38), null), 'II. (tiếp) Thực tế cư trú chưa đăng ký; lưu trú; tạm vắng; đối tượng quản lý');
        S('III Cac loai ho', 'III', ct13Dong(R, truoc, 'III', Array.from({ length: 20 }, (_, i) => i + 1), null), 'III. Các loại hộ, nhân khẩu');
        const mot = (cot, gach) => [cot.map((k, i) => gach && gach.includes(i) ? '-' : (R && R.IV[k] != null ? R.IV[k] : ''))];
        S('IV.1 Thuong tru', 'IV1', mot([1, 2, 3, 4, 5, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22]), 'IV. Kết quả đăng ký, quản lý cư trú');
        S('IV.2 Tam tru-Luu tru', 'IV2', mot(Array.from({ length: 23 }, (_, i) => i + 23), CT13.IV2.gach), 'IV. (tiếp)');
        S('IV.3 Khai bao-Tam vang', 'IV3', mot(Array.from({ length: 15 }, (_, i) => i + 46)), 'IV. (tiếp)');
        S('V Kiem tra-Xu ly', 'V', [Array.from({ length: 15 }, (_, i) => R && R.V[i + 1] != null ? R.V[i + 1] : '')], 'V. Kiểm tra, xử lý vi phạm và giải quyết khiếu nại, tố cáo');
        S('VI Tang thu', 'VI', [Array.from({ length: 14 }, (_, i) => R && R.VI && R.VI[i + 1] != null ? R.VI[i + 1] : '')], 'VI. Công tác tàng thư hồ sơ đăng ký cư trú');
        return { wb, ten: 'CT13_Thong_ke_tinh_hinh_ket_qua_dang_ky_quan_ly_cu_tru_' + kvHomNay() + '.xlsx', dem: R ? R.I.ho + ' hộ' : '' };
    }
    async function ct13Tai(c) { c._tv = await ctTaiTamVang(); try { c._tt = await ttTaiDs(true); } catch (e) { c._tt = []; } return c._nk; }


    // ===================== CÁC MẪU CT01–CT14 (TT 116/2026/TT-BCA) & THÔNG BÁO ĐỐI TƯỢNG DI CHUYỂN =====================
    // Dựng đúng bố cục từng mẫu của Thông tư số 116/2026/TT-BCA ngày 29/6/2026 (trang 20–40 của văn bản):
    // đầu trang, quốc hiệu, dòng chấm, ô số định danh 12 ô, bảng thành viên, khối ký, chú thích.
    // Word: đầu trang/chữ ký bằng đoạn văn + tab (không dùng bảng bố cục); ô số định danh là bảng 12 ô như bản gốc.
    const CT_TT = { so: '116/2026/TT-BCA', ngay: 'ngày 29 tháng 6 năm 2026' };
    // ---------- danh mục 34 tỉnh, thành phố (từ 01/7/2025) và tên tỉnh cũ → tỉnh mới ----------
    const DM_TINH = ['Thành phố Hà Nội', 'Thành phố Huế', 'Tỉnh Lai Châu', 'Tỉnh Điện Biên', 'Tỉnh Sơn La', 'Tỉnh Lạng Sơn', 'Tỉnh Quảng Ninh', 'Tỉnh Thanh Hóa', 'Tỉnh Nghệ An', 'Tỉnh Hà Tĩnh', 'Tỉnh Cao Bằng',
        'Tỉnh Tuyên Quang', 'Tỉnh Lào Cai', 'Tỉnh Thái Nguyên', 'Tỉnh Phú Thọ', 'Tỉnh Bắc Ninh', 'Tỉnh Hưng Yên', 'Thành phố Hải Phòng', 'Tỉnh Ninh Bình', 'Tỉnh Quảng Trị', 'Thành phố Đà Nẵng', 'Tỉnh Quảng Ngãi',
        'Tỉnh Gia Lai', 'Tỉnh Khánh Hòa', 'Tỉnh Lâm Đồng', 'Tỉnh Đắk Lắk', 'Thành phố Hồ Chí Minh', 'Tỉnh Đồng Nai', 'Tỉnh Tây Ninh', 'Thành phố Cần Thơ', 'Tỉnh Vĩnh Long', 'Tỉnh Đồng Tháp', 'Tỉnh Cà Mau', 'Tỉnh An Giang'];
    const DM_TINH_CU = { 'ha giang': 'tuyen quang', 'yen bai': 'lao cai', 'bac kan': 'thai nguyen', 'bac can': 'thai nguyen', 'vinh phuc': 'phu tho', 'hoa binh': 'phu tho', 'bac giang': 'bac ninh', 'thai binh': 'hung yen',
        'hai duong': 'hai phong', 'ha nam': 'ninh binh', 'nam dinh': 'ninh binh', 'quang binh': 'quang tri', 'quang nam': 'da nang', 'kon tum': 'quang ngai', 'binh dinh': 'gia lai', 'ninh thuan': 'khanh hoa',
        'dak nong': 'lam dong', 'dac nong': 'lam dong', 'binh thuan': 'lam dong', 'phu yen': 'dak lak', 'dac lac': 'dak lak', 'ba ria': 'ho chi minh', 'vung tau': 'ho chi minh', 'binh duong': 'ho chi minh', 'sai gon': 'ho chi minh', 'tp hcm': 'ho chi minh', 'tphcm': 'ho chi minh', 'hcm': 'ho chi minh',
        'binh phuoc': 'dong nai', 'long an': 'tay ninh', 'soc trang': 'can tho', 'hau giang': 'can tho', 'ben tre': 'vinh long', 'tra vinh': 'vinh long', 'tien giang': 'dong thap', 'bac lieu': 'ca mau', 'kien giang': 'an giang', 'thua thien hue': 'hue' };
    const ctBo = s => boDauTiengViet(T(s)).toLowerCase().replace(/đ/g, 'd').replace(/[.,;:()\-–]+/g, ' ').replace(/\s+/g, ' ').trim();
    const ctLoiTinh = s => ctBo(s).replace(/^(thanh pho|tinh|tp)\s+/, '').trim();
    const DM_TINH_KHOA = DM_TINH.map(ctLoiTinh);
    // Tỉnh (mới) của một địa chỉ: tìm tên tỉnh mới/cũ xuất hiện SAU CÙNG trong chuỗi → tên tỉnh mới (dạng khóa không dấu), '' nếu không thấy
    function ctTinhCua(addr) {
        const n = ' ' + ctBo(addr) + ' '; if (!n.trim()) return '';
        let tot = '', vt = -1;
        const thu = (k, moi) => { const i = n.lastIndexOf(' ' + k + ' '); if (i > vt || (i === vt && i >= 0 && k.length > tot.length)) { if (i >= 0) { vt = i; tot = moi; } } };
        DM_TINH_KHOA.forEach(k => thu(k, k)); Object.keys(DM_TINH_CU).forEach(k => thu(k, DM_TINH_CU[k]));
        return tot;
    }
    const ctTinhMoi = s => { const k = ctLoiTinh(s); return DM_TINH_CU[k] || k; };
    const ctTenXa = s => ctBo(s).replace(/^(phuong|xa|dac khu|thi tran)\s+/, '').trim();
    // Phân loại theo trường có cấu trúc (xã/tỉnh tách riêng khi nhập hoặc khi sửa tay) — chính xác hơn đoán từ chuỗi địa chỉ
    function ctNoiTV(tv, loai, ch, addr) {
        const xa = T(tv && tv[loai + 'Xa']), tinh = T(tv && tv[loai + 'Tinh']);
        if (xa || tinh) {
            const tinhCB = ctTinhMoi(ch.tp || ''), tinhTV = tinh ? ctTinhMoi(tinh) : (ctTinhCua(addr) || '');
            if (tinhTV && tinhCB && tinhTV !== tinhCB) return 'ngoai';
            const px = ctTenXa(ch.tenPhuong || (typeof khuVucHienTai !== 'undefined' ? khuVucHienTai : ''));
            if (xa) return ctTenXa(xa) === px ? 'xa' : 'tinh';
            return tinhTV ? 'tinh' : '';
        }
        return ctNoi(addr, ch);
    }
    function ctDanhMucDatalist() {
        if (typeof document === 'undefined' || document.getElementById('dmTinhDs')) return;
        const d = document.createElement('div'); d.style.display = 'none';
        const xa = (typeof DANH_SACH_103_XA_PHUONG !== 'undefined' ? DANH_SACH_103_XA_PHUONG : []).map(x => x.ten);
        d.innerHTML = '<datalist id="dmTinhDs">' + DM_TINH.map(x => `<option value="${E(x)}">`).join('') + '</datalist><datalist id="dmXaDs">' + xa.map(x => `<option value="${E(x)}">`).join('') + '</datalist>';
        (document.body || document.documentElement).appendChild(d);
    }
    window.ctTinhCua = ctTinhCua; window.ctDanhMucDatalist = ctDanhMucDatalist; window.DM_TINH = DM_TINH;
    try { if (typeof document !== 'undefined') { if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', ctDanhMucDatalist); else ctDanhMucDatalist(); } } catch (e) { }

    // ---------- khối dựng chung ----------
    const ctS = (c, n) => c.ct ? `<sup>(${n})</sup>` : '';
    function ctChe() { if (window.__ctChe != null) return !!window.__ctChe; const ck = typeof document !== 'undefined' && document.getElementById('kvChe'); return !!(ck && ck.checked); }
    const ctSo = s => { s = T(s); return s && ctChe() && typeof cheSoRaw === 'function' ? cheSoRaw(s) : s; };
    const ctGach = (trai, rong, m) => `<p style="margin:${m || '1pt'} ${(16 - trai - rong).toFixed(2)}cm 0 ${trai.toFixed(2)}cm;font-size:2pt;line-height:2pt;text-indent:0;border:none;border-bottom:solid windowtext .75pt;padding:0 0 1pt 0;mso-border-bottom-alt:solid windowtext .75pt">&nbsp;</p>`;
    function ctMauDong(ma) {
        return kvP(`Mẫu ${ma} ban hành kèm theo Thông tư số ${CT_TT.so}`, { a: 'center', fs: 12, m: '0 0 0 1.6cm' }) + kvP(`${CT_TT.ngay} của Bộ trưởng Bộ Công an`, { a: 'center', fs: 12, m: '0 0 2pt 1.6cm' });
    }
    function ctQuocHieu(o) {   // quốc hiệu giữa trang (CT01, CT02)
        o = o || {};
        return kvGiua('<b style="font-size:13pt">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b>', { m: o.m || '2pt 0 0 0' }) + kvGiua('<b style="font-size:13pt"><u>Độc lập – Tự do – Hạnh phúc</u></b>', { m: '0 0 8pt 0' });
    }
    // Đầu mẫu có cơ quan: (1) cơ quan cấp trên, (2) cơ quan đăng ký cư trú | Quốc hiệu
    function ctDau(c, o) {
        o = o || {};
        const t1 = (c.tinh ? 'CÔNG AN ' + E(c.tinh.toUpperCase()) : '.....................................') + ctS(c, 1);
        const t2 = (c.xa ? '<b>CÔNG AN ' + E(c.xa.toUpperCase()) + '</b>' : '.....................................') + ctS(c, 2);
        let h = kvTab([{ w: 6.6, a: 'c', h: `<span style="font-size:10.5pt">${t1}</span>` }, { w: 9.4, a: 'c', h: '<b style="font-size:12pt">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b>' }], { m: '4pt 0 0 0' });
        h += kvTab([{ w: 6.6, a: 'c', h: `<span style="font-size:10.5pt">${t2}</span>` }, { w: 9.4, a: 'c', h: '<b style="font-size:12.5pt"><u>Độc lập – Tự do – Hạnh phúc</u></b>' }]);
        h += ctGach(2.05, 2.5, '1pt');
        if (o.so) {
            const so = T(c.v.so) ? E(c.v.so) : '';
            if (o.ngay) h += kvTab([{ w: 6.2, a: 'c', h: `Số: ${so || '&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;'}/${o.so}` }, { w: 9.8, a: 'c', h: c.v.ngay ? kvNgayDong(c, c.v.ngay) : '.........., ngày....tháng....năm.......' }], { m: '8pt 0 4pt 0' });
            else h += kvP(`Số: ${so || '&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;'}/${o.so}`, { m: '8pt 0 4pt 0.9cm' });
        }
        return h;
    }
    const ctTieuDe = (t, m) => kvGiua(`<b style="font-size:14pt">${t}</b>`, { m: m || '10pt 0 6pt 0' });
    const ctD = (h, o) => kvTab([{ w: 16, h, ld: true }], Object.assign({ m: '0 0 3pt 0' }, o || {}));
    const ctD2 = (a, wa, b, o) => kvTab([{ w: wa, h: a, ld: true }, { w: 16 - wa, h: b, ld: true }], Object.assign({ m: '0 0 3pt 0' }, o || {}));
    const ctCham = n => { let h = ''; for (let i = 0; i < n; i++) h += kvCham(16, { m: '0 0 3pt 0' }); return h; };
    // Nội dung nhiều dòng: có chữ → đoạn văn; không có → n dòng chấm. Dòng đầu có nhãn.
    function ctDoan(nhan, txt, nCham) {
        const a = String(txt || '').split(/\n+/).map(T).filter(Boolean);
        if (!a.length) return ctD(nhan) + ctCham(Math.max(0, nCham - 1));
        return kvP(nhan + ' ' + E(a[0]), { a: 'justify', m: '0 0 3pt 0' }) + a.slice(1).map(x => kvP(E(x), { a: 'justify', m: '0 0 3pt 0' })).join('');
    }
    const ctNgay3 = s => { const x = kvTach(s); return x.y ? `${x.d || '.......'}/${x.m || '.......'}/${x.y}` : '................/................/.........................'; };
    // Ô số định danh: nhãn + 12 ô vuông (bảng chỉ cho phần ô số, như bản gốc)
    function ctO12(nhan, so, wl, o) {
        o = o || {}; const s = ctSo(so).replace(/\s+/g, ''), wO = 0.62, n = 12, du = Math.max(0, 16 - wl - n * wO);
        const cols = [wl].concat(new Array(n).fill(wO)).concat(du > 0.05 ? [du] : []).map(x => +(x / 16 * 100).toFixed(2));
        let o12 = '';
        if (s.length > n) o12 = `<td class="o" colspan="${n}" align="center" valign="middle" style="font-size:12pt">${E(s)}</td>`;
        else for (let i = 0; i < n; i++) o12 += `<td class="o" align="center" valign="middle" style="font-size:12pt">${s[i] ? E(s[i]) : '&nbsp;'}</td>`;
        return `<table class="o12 sat" cellspacing="0" cellpadding="0" width="100%" style="margin:${o.m || '2pt 0 4pt 0'}"><colgroup>${cols.map(w => `<col width="${w}%">`).join('')}</colgroup><tbody><tr style="height:0.62cm;mso-height-rule:exactly"><td valign="middle" style="font-size:13pt">${nhan}</td>${o12}${du > 0.05 ? '<td>&nbsp;</td>' : ''}</tr></tbody></table>`;
    }
    // Bảng thành viên (TT | Họ, chữ đệm và tên | Ngày, tháng, năm sinh | Giới tính | Số định danh cá nhân | Mối quan hệ với chủ hộ)
    function ctBangTV(ds, toiThieu) {
        const rows = (ds || []).map((t, i) => [i + 1, E(T(t.hoTen)), E(kvNgay(t.ngaySinh)), E(T(t.gioiTinh)), E(ctSo(t.cccd)), E(T(t.quanHe))]);
        while (rows.length < (toiThieu || 5)) rows.push(['', '', '', '', '', '']);
        return kvBang({ cols: [5.5, 29.5, 16.5, 8.5, 23, 17], hdr: [[{ t: 'TT' }, { t: 'Họ, chữ đệm<br>và tên' }, { t: 'Ngày, tháng,<br>năm sinh' }, { t: 'Giới<br>tính' }, { t: 'Số định danh<br>cá nhân' }, { t: 'Mối quan hệ<br>với chủ hộ' }]], rows, h: '0.6cm', fs: 11, fsH: 11, can: ['c', 'l', 'c', 'c', 'c', 'l'] });
    }
    function ctChuThich(c, ds, fs) { fs = fs || 12; return c.ct ? kvP('<b>Chú thích:</b>', { m: '10pt 0 1pt 0', fs }) + ds.map((x, i) => kvP(`(${i + 1}) ${x}`, { a: 'justify', fs, m: '0 0 1pt 0' })).join('') : ''; }
    function ctKy(c, cols, dong, o) {   // khối ký nhiều cột: cols = [{w,a}], dong = [[ô cột 1, ô cột 2…], …]
        o = o || {}; let h = '';
        dong.forEach((r, i) => { h += kvTab(cols.map((x, j) => ({ w: x.w, a: x.a || 'c', h: r[j] || '' })), { m: i === 0 ? (o.m || '8pt 0 0 0') : '0', kn: i < dong.length - 1, fs: o.fs }); });
        return h;
    }
    const ctTrong = n => Array.from({ length: n }, () => []);

    // ---------- dữ liệu người ----------
    const ctChuHo = ho => ho ? ((ho.thanhVien || []).find(t => /chủ hộ/i.test(T(t.quanHe))) || (ho.thanhVien || [])[0] || null) : null;
    function ctNguoi(c) {
        const x = kvNKMap[T(c.v.nhanKhau)];
        if (x) { const d = kvNhanKhauChon(c) || {}; d.noiTamTru = T(x.ho.dienNghiepVu) === 'Tạm trú' ? T(x.ho.diaChi) : ''; d.noiDKKS = T(x.tv.noiDKKS); d.email = T(x.tv.email); d.ngayCap = T(x.tv.ngayCap); d.quanHe = T(x.tv.quanHe); return { ho: x.ho, tv: x.tv, d }; }
        const dt = kvDoiTuongChon(c);
        if (dt) {
            const ho = dt.hoId ? kvDsHo().find(h => h.id === dt.hoId) || null : null;
            const tv = ho ? (ho.thanhVien || []).find(t => T(t.cccd) && T(t.cccd) === T(dt.soDinhDanh)) || null : null;
            const d = Object.assign({}, dt, { soDienThoai: dt.soDienThoai, noiTamTru: ho && T(ho.dienNghiepVu) === 'Tạm trú' ? T(ho.diaChi) : '', quanHe: tv ? T(tv.quanHe) : '' });
            return { ho, tv, d };
        }
        return { ho: null, tv: null, d: {} };
    }
    const ctTenXaCQ = c => { if (!c.xa) return ''; const w = c.xa.toLowerCase().split(/\s+/); const dau = /^(phường|xã|đặc|khu|thị|trấn)$/; return w.map((x, i) => dau.test(x) && i < 2 ? x : x.charAt(0).toUpperCase() + x.slice(1)).join(' '); };
    const ctTenCQ = c => c.xa ? 'Công an ' + ctTenXaCQ(c) : '';

    // ===================== CT01 — TỜ KHAI THAY ĐỔI THÔNG TIN CƯ TRÚ =====================
    function ct01Html(c) {
        const v = c.v, { ho, tv, d } = ctNguoi(c), chu = ctChuHo(ho);
        let h = ctMauDong('CT01') + ctQuocHieu();
        h += ctTieuDe('TỜ KHAI THAY ĐỔI THÔNG TIN CƯ TRÚ', '6pt 0 8pt 0');
        h += kvTab([{ w: 1.3 }, { w: 14.7, h: `Kính gửi${ctS(c, 1)}: ` + E(v.kinhGui), ld: true }], { m: '0 0 4pt 0' });
        h += ctD('1. Họ, chữ đệm và tên khai sinh: ' + E(T(d.hoTen).toUpperCase()));
        h += kvTab([{ w: 11.2, h: '2. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay) }, { w: 4.8, h: '3. Giới tính: ' + E(d.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += ctO12('4. Số định danh cá nhân:', d.soDinhDanh, 6.0);
        h += ctD2('5. Số điện thoại liên hệ: ' + E(d.soDienThoai), 9.0, '6. Email: ' + E(d.email));
        h += ctD2(`7. Họ, chữ đệm và tên chủ hộ${ctS(c, 2)}: ` + E(v.chuHoMoi || (chu ? chu.hoTen : '')), 9.0, '8. Mối quan hệ với chủ hộ: ' + E(v.chuHoMoi ? v.quanHeMoi : (tv ? tv.quanHe : (d.quanHe || ''))));
        h += ctO12('9. Số định danh cá nhân của chủ hộ:', v.chuHoMoi ? v.cccdChuHoMoi : (chu ? chu.cccd : ''), 8.4);
        h += ctDoan(`10. Nội dung đề nghị${ctS(c, 3)}:`, v.noiDung, 2);
        h += kvP('11. Những thành viên trong hộ gia đình cùng thay đổi:', { m: '4pt 0 3pt 0' });
        let ds = [];
        if (v.ghiTV && ho) ds = (ho.thanhVien || []).filter(t => t !== tv && kvConCuTru(t));
        String(v.tvKhac || '').split(/\n+/).map(T).filter(Boolean).forEach(x => { const a = x.split(';').map(T); ds.push({ hoTen: a[0], ngaySinh: a[1], gioiTinh: a[2], cccd: a[3], quanHe: a[4] }); });
        h += ctBangTV(ds, 9);
        const C4 = [{ w: 3.6 }, { w: 4.3 }, { w: 4.5 }, { w: 3.6 }];
        h += ctKy(c, C4, [
            ['<i>.....,ngày.......tháng....năm.......</i>', '<i>.....,ngày.....tháng....năm...</i>', '<i>.....,ngày......tháng...năm...</i>', '<i>.....,ngày....tháng...năm...</i>'],
            [`<b>Ý KIẾN CỦA CHỦ HỘ${ctS(c, 4)}</b>`, '<b>Ý KIẾN CỦA CHỦ SỞ HỮU</b>', '<b>Ý KIẾN CỦA CHA HOẶC MẸ</b>', `<b>NGƯỜI KÊ KHAI${ctS(c, 7)}</b>`],
            ['', `<b>CHỖ Ở HỢP PHÁP${ctS(c, 5)}</b>`, `<b>HOẶC NGƯỜI GIÁM HỘ${ctS(c, 6)}</b>`, '']
        ].concat(ctTrong(4)), { fs: 8.5 });
        const L8 = c.ct ? '(8) ' : '';
        h += kvTab([{ w: 3.8 }, { w: 4.0, h: L8 + 'Họ và tên: ', ld: true }, { w: 0.4 }, { w: 4.2, h: L8 + 'Họ và tên: ', ld: true }], { fs: 8.5, m: '6pt 0 0 0', kn: true });
        h += kvTab([{ w: 3.8 }, { w: 4.0, h: L8 + 'Số định danh cá nhân: ', ld: true }, { w: 0.4 }, { w: 4.2, h: L8 + 'Số định danh cá nhân: ', ld: true }], { fs: 8.5 });
        if (c.ct) h += NGAT + ctChuThich(c, ['Cơ quan đăng ký cư trú.', 'Trường hợp đăng ký thường trú, đăng ký tạm trú, tách hộ ghi thông tin chủ hộ gia đình mới.',
            'Ghi rõ ràng, cụ thể nội dung đề nghị. Ví dụ: ghi chi tiết thông tin nơi đề nghị đăng ký thường trú hoặc nơi đề nghị đăng ký tạm trú hoặc nội dung đề nghị xác nhận thông tin về cư trú..... Trường hợp đăng ký thường trú, đăng ký tạm trú, gia hạn tạm trú, tách hộ mà địa giới hành chính đã có sự thay đổi theo quyết định của cơ quan có thẩm quyền thì ghi thông tin theo địa giới hành chính mới, đồng thời ghi chú địa giới hành chính theo giấy tờ, tài liệu chứng minh chỗ ở hợp pháp.',
            'Áp dụng đối với các trường hợp quy định tại khoản 2 (<i>Trừ trường hợp người dưới 6 tuổi đăng ký về với cha, mẹ, người giám hộ</i>), khoản 3, khoản 5, khoản 6 Điều 20; khoản 1 Điều 25; điểm a khoản 1 Điều 26 Luật Cư trú và các trường hợp khác theo quy định pháp luật. Việc lấy ý kiến của chủ hộ được thực hiện theo các phương thức sau:<br>a) Chủ hộ ghi rõ nội dung đồng ý và ký, ghi rõ họ tên vào Tờ khai.<br>b) Chủ hộ xác nhận nội dung đồng ý thông qua ứng dụng định danh quốc gia hoặc các dịch vụ công trực tuyến khác.<br>c) Chủ hộ có văn bản riêng ghi rõ nội dung đồng ý (văn bản này không phải công chứng, chứng thực).',
            'Áp dụng đối với các trường hợp quy định tại khoản 2 (<i>Trừ trường hợp người dưới 6 tuổi đăng ký về với cha, mẹ, người giám hộ</i>), khoản 3, khoản 4, khoản 5, khoản 6 Điều 20; khoản 1 Điều 25 Luật Cư trú; điểm a khoản 1 Điều 26 Luật Cư trú (trường hợp người đứng đầu cơ sở trợ giúp xã hội quyết định chủ hộ) và các trường hợp khác theo quy định pháp luật. Việc lấy ý kiến của chủ sở hữu chỗ ở hợp pháp được thực hiện theo các phương thức sau:<br>a) Chủ sở hữu chỗ ở hợp pháp ghi rõ nội dung đồng ý và ký, ghi rõ họ tên vào Tờ khai.<br>b) Chủ sở hữu chỗ ở hợp pháp xác nhận nội dung đồng ý thông qua ứng dụng định danh quốc gia (VNeID) hoặc các dịch vụ công trực tuyến khác.<br>c) Chủ sở hữu chỗ ở hợp pháp có văn bản riêng ghi rõ nội dung đồng ý (văn bản này không phải công chứng, chứng thực).<br><b><i>Ghi chú:</i></b> Trường hợp chủ sở hữu hợp chỗ ở hợp pháp gồm nhiều cá nhân, tổ chức thì phải có ý kiến đồng ý của tất cả các đồng sở hữu, tổ chức trừ trường hợp đã có thỏa thuận về việc cử đại diện có ý kiến đồng ý hoặc trường hợp có quy định khác; Trường hợp chủ sở hữu chỗ ở hợp pháp xác nhận nội dung đồng ý thông qua ứng dụng định danh quốc gia thì công dân phải kê khai thông tin về họ, chữ đệm, tên và số ĐDCN của chủ sở hữu chỗ ở hợp pháp. Trường hợp đăng ký thường trú theo quy định tại điểm a Khoản 2 Điều 20 Luật Cư trú mà chỗ ở hợp pháp có nhiều hơn một chủ sở hữu thì chỉ cần ý kiến đồng ý của ít nhất một chủ sở hữu.',
            'Áp dụng đối với trường hợp người chưa thành niên, người hạn chế hành vi dân sự, người không đủ năng lực hành vi dân sự có thay đổi thông tin về cư trú. Việc lấy ý kiến của cha, mẹ hoặc người giám hộ được thực hiện theo các phương thức sau:<br>a) Cha, mẹ hoặc người giám hộ ghi rõ nội dung đồng ý và ký, ghi rõ họ tên vào Tờ khai.<br>b) Cha, mẹ hoặc người giám hộ xác nhận nội dung đồng ý thông qua ứng dụng định danh quốc gia (VNeID) hoặc các dịch vụ công trực tuyến khác.<br>c) Cha, mẹ hoặc người giám hộ có văn bản riêng ghi rõ nội dung đồng ý (văn bản này không phải công chứng, chứng thực).',
            'Trường hợp nộp trực tiếp người kê khai ký, ghi rõ họ, chữ đệm và tên vào Tờ khai; Trường hợp nộp qua cổng dịch vụ công hoặc ứng dụng định danh quốc gia thì người kê khai không phải ký vào mục này. Trường hợp người kê khai đồng thời là chủ hộ hoặc chủ sở hữu chỗ ở hợp pháp hoặc cha, mẹ, người giám hộ của người thay đổi thì người kê khai không phải ký vào các mục (4), (5), (6), (7).',
            'Chỉ kê khai thông tin khi công dân đề nghị xác nhận nội dung đồng ý thông qua ứng dụng định danh quốc gia (VNeID).'], 11);
        return h;
    }

    // ===================== CT03 — PHIẾU KHAI BÁO TẠM VẮNG =====================
    function ct03Html(c) {
        const v = c.v, { d } = ctNguoi(c);
        let h = ctMauDong('CT03') + ctDau(c);
        h += ctTieuDe('PHIẾU KHAI BÁO TẠM VẮNG', '10pt 0 6pt 0');
        h += ctD('1. Họ, chữ đệm và tên: ' + E(T(d.hoTen || v.hoTen).toUpperCase()));
        h += kvTab([{ w: 9.3, h: '2. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay || v.ngaySinh) }, { w: 6.7, h: '3. Giới tính: ' + E(d.gioiTinh || v.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += ctO12('4. Số định danh cá nhân:', d.soDinhDanh || v.cccdTay, 6.3);
        const hai = (nhan, s) => T(s) ? kvP(nhan + ' ' + E(s), { a: 'justify', m: '0 0 3pt 0' }) : ctD(nhan) + ctCham(1);
        h += hai('5. Nơi thường trú:', v.noiThuongTru || d.noiThuongTru) + hai('6. Nơi tạm trú:', v.noiTamTru != null && v.noiTamTru !== '' ? v.noiTamTru : d.noiTamTru) + hai('7. Nơi ở hiện tại:', v.noiOHienTai || d.noiOHienTai);
        h += kvTab([{ w: 9.2, h: '8. Tạm vắng từ ngày, tháng, năm: ' + ctNgay3(v.tuNgay).replace(/\.{10,}/g, '.......') }, { w: 6.8, h: ' đến ngày ' + ctNgay3(v.denNgay).replace(/\.{10,}/g, '........'), ld: true }], { m: '0 0 3pt 0' });
        h += hai('9. Lý do tạm vắng:', v.lyDo);
        h += hai(`10. Địa chỉ nơi đến${ctS(c, 3)}:`, v.noiDen);
        h += ctKy(c, [{ w: 7.4 }, { w: 8.6 }], [['', '<i>.............ngày ........tháng.......năm........ ........</i>'], ['', '<b>NGƯỜI KÊ KHAI</b>'], ['', '<i style="font-size:11pt">(Ký, ghi rõ họ tên)</i>']].concat(ctTrong(3)), { m: '2pt 0 0 0' });
        h += ctKy(c, [{ w: 7.4 }, { w: 8.6 }], [['', '<b>XÁC NHẬN CỦA CƠ QUAN ĐĂNG KÝ CƯ TRÚ</b>'], ['<i>................ngày ........tháng.......năm........</i>', '<i>.................ngày ........tháng.......năm.........</i>'],
            ['<b>NGƯỜI TIẾP NHẬN KHAI BÁO</b>', '<b>THỦ TRƯỞNG CƠ QUAN</b>'], ['<i style="font-size:11pt">(Ký, ghi rõ họ tên)</i>', '<i style="font-size:11pt">(Ký, ghi rõ họ tên và đóng dấu)</i>'], ['', '<i style="font-size:11pt">(Chữ ký số của Thủ trưởng cơ quan)</i>']].concat(ctTrong(3)).concat([[T(v.nguoiTiepNhan) ? '<b>' + E(v.nguoiTiepNhan) + '</b>' : '', '']]), { m: '6pt 0 0 0' });
        h += ctChuThich(c, ['Cơ quan cấp trên của cơ quan đăng ký cư trú', 'Cơ quan đăng ký cư trú', 'Ghi rõ số nhà, đường phố, tổ dân phố, thôn, xóm, làng, ấp, bản, buôn, phum, sóc; xã/phường/đặc khu; tỉnh/thành phố trừ trường hợp cập nhật thông tin tạm vắng cho công dân đang thực hiện nghĩa vụ trong Công an nhân dân, Quân đội nhân dân ghi tới địa bàn cấp xã.']);
        return h;
    }

    // ===================== CT04 — PHIẾU TIẾP NHẬN HỒ SƠ VÀ HẸN TRẢ KẾT QUẢ =====================
    const ctGio = s => { const m = /T?(\d{1,2}):(\d{2})/.exec(T(s)); return m ? { g: m[1].padStart(2, '0'), p: m[2] } : { g: '', p: '' }; };
    function ct04Html(c) {
        const v = c.v, { d } = ctNguoi(c);
        let h = ctMauDong('CT04') + ctDau(c, { so: 'PTN' });
        h += ctTieuDe('PHIẾU TIẾP NHẬN HỒ SƠ VÀ HẸN TRẢ KẾT QUẢ', '4pt 0 2pt 0');
        h += kvGiua('Mã hồ sơ: ' + (T(v.maHoSo) ? E(v.maHoSo) : '.....................'), { m: '0 0 4pt 0' });
        h += ctD(`Công an${ctS(c, 2)}: ` + E(ctTenXaCQ(c)));
        h += ctD('đã tiếp nhận hồ sơ của Ông/Bà: ' + E(T(d.hoTen).toUpperCase()));
        h += ctO12('Số định danh cá nhân/CMND:', d.soDinhDanh, 7.0);
        const hai = (nhan, s) => T(s) ? kvP(nhan + ' ' + E(s), { a: 'justify', m: '0 0 3pt 0' }) : ctD(nhan) + ctCham(1);
        h += hai('Nơi thường trú:', d.noiThuongTru) + hai('Nơi tạm trú:', d.noiTamTru) + hai('Nơi ở hiện tại:', d.noiOHienTai);
        h += ctD2('Số điện thoại: ' + E(d.soDienThoai), 10.0, ' Email: ' + E(d.email));
        h += hai('Nội dung yêu cầu giải quyết:', v.noiDung);
        h += kvP('Thành phần hồ sơ nộp gồm:', { m: '2pt 0 3pt 0' });
        const tp = String(v.thanhPhan || '').split(/\n+/).map(T).filter(Boolean).map((x, i) => { const a = x.split(';').map(T); return [i + 1, E(a[0]), E(a[1] || ''), E(a[2] || '')]; });
        while (tp.length < 6) tp.push(['', '', '', '']);
        h += kvBang({ cols: [5.5, 54.5, 21, 19], hdr: [[{ t: 'TT' }, { t: 'Tên giấy tờ' }, { t: 'Hình thức<br><span style="font-weight:normal">(bản chính, bản sao<br>hoặc bản chụp)</span>' }, { t: 'Ghi chú' }]], rows: tp, h: '0.58cm', fs: 11, fsH: 11, can: ['c', 'l', 'c', 'l'] });
        const n = ctGio(v.gioNhan), t = ctGio(v.gioTra);
        h += kvP(`Thời gian nhận hồ sơ: ${n.g ? n.g + ' ' : '..........'}giờ${n.p ? ' ' + n.p + ' ' : '...........'}phút, ngày${v.ngayNhan ? ' ' + kvNgay(v.ngayNhan) : '................/.............../............................'}`, { m: '4pt 0 3pt 0' });
        h += kvP(`Thời gian trả kết quả giải quyết hồ sơ: ${t.g ? t.g + ' ' : '...........'}giờ${t.p ? ' ' + t.p + ' ' : '...........'}phút, ngày${v.ngayTra ? ' ' + kvNgay(v.ngayTra) : '......../........./...........'}`, { m: '0 0 3pt 0' });
        const o = k => (String(v.hinhThuc || '').split(',').map(T).includes(k) ? '☒' : '☐');
        h += kvTab([{ w: 7.5, h: 'Hình thức nhận kết quả: Bản giấy ' + o('giay') }, { w: 4.2, h: 'Bản điện tử ' + o('dientu') }, { w: 4.3, h: 'Tin nhắn SMS ' + o('sms') }], { m: '0 0 2pt 0' });
        h += kvP('(Công dân nhận kết quả bản điện tử qua email, thông báo trên ứng dụng VNeID và cổng dịch vụ công; thông báo qua tin nhắn SMS tới số điện thoại đã khai báo)', { fs: 9.5, a: 'justify', m: '0 0 4pt 0' });
        h += T(v.noiNhanGiay) ? kvP('Đăng ký nhận kết quả Bản giấy tại: ' + E(v.noiNhanGiay), { m: '0 0 3pt 0' }) : ctD('Đăng ký nhận kết quả Bản giấy tại: ') + ctCham(1);
        h += ctKy(c, [{ w: 7.4 }, { w: 8.6 }], [['', '<i>' + (v.ngayNhan ? kvNgayDong(c, v.ngayNhan) : '..........., ngày...........tháng..........năm..........') + '</i>'], ['', `<b>CÁN BỘ TIẾP NHẬN${ctS(c, 3)}</b>`]].concat(ctTrong(4)).concat([['', T(c.ch.canBoTen) && v.kyTen ? '<b>' + E(c.ch.canBoTen) + '</b>' : '']]), { m: '4pt 0 0 0' });
        h += ctChuThich(c, ['Cơ quan cấp trên của cơ quan đăng ký cư trú.', 'Cơ quan đăng ký cư trú.', 'Cán bộ tiếp nhận có thể ký ghi rõ họ tên hoặc ký số hoặc xác nhận bằng hình thức xác thực khác.']);
        return h;
    }

    // ===================== CT06 — PHIẾU THÔNG BÁO VỀ VIỆC GIẢI QUYẾT HỒ SƠ CƯ TRÚ =====================
    function ct06Html(c) {
        const v = c.v, { d } = ctNguoi(c);
        let h = ctMauDong('CT06') + ctDau(c);
        h += ctTieuDe('PHIẾU THÔNG BÁO VỀ VIỆC GIẢI QUYẾT HỒ SƠ CƯ TRÚ', '12pt 0 8pt 0');
        h += ctD(`Công an${ctS(c, 2)}: ` + E(ctTenXaCQ(c)));
        h += ctD('đã tiếp nhận hồ sơ của Ông/Bà: ' + E(T(d.hoTen).toUpperCase()));
        h += ctO12('Số định danh cá nhân/CMND:', d.soDinhDanh, 7.5);
        h += ctD('Mã hồ sơ: ' + E(v.maHoSo));
        h += kvP(`Căn cứ quy định của Luật Cư trú và các văn bản quy định chi tiết, hướng dẫn thi hành có liên quan, Công an${ctS(c, 2)} ${E(ctTenXaCQ(c)) || '...................................'} thông báo không tiếp nhận, giải quyết hồ sơ này với lý do cụ thể như sau${ctS(c, 3)}:`, { a: 'justify', m: '2pt 0 3pt 0' });
        const ly = String(v.lyDo || '').split(/\n+/).map(T).filter(Boolean);
        h += ly.length ? ly.map(x => kvP(E(x), { a: 'justify', ti: '1cm', m: '0 0 3pt 0' })).join('') : ctCham(3);
        h += kvP('Trân trọng thông báo đến Ông/Bà được biết./.', { ti: '0', m: '4pt 0 0 0' });
        h += ctKy(c, [{ w: 3.5 }, { w: 9.0 }, { w: 3.5 }], [['', '<i>' + (v.ngay ? kvNgayDong(c, v.ngay) : '.............ngày............tháng...........năm.........') + '</i>'], ['', `<b>ĐẠI DIỆN CƠ QUAN ĐĂNG KÝ CƯ TRÚ${ctS(c, 4)}</b>`]].concat(ctTrong(5)), { m: '4pt 0 0 0' });
        h += ctChuThich(c, ['Cơ quan cấp trên của cơ quan đăng ký cư trú', 'Cơ quan đăng ký cư trú', 'Ghi rõ ràng, cụ thể lý do không tiếp nhận, giải quyết hồ sơ của công dân và viện dẫn cụ thể quy định của văn bản quy phạm pháp luật được áp dụng; ví dụ: Không bảo đảm điều kiện về diện tích nhà ở tối thiểu để đăng ký thường trú theo quy định tại điểm b khoản 3 Điều 20 Luật Cư trú; Giấy tờ, tài liệu chứng minh chỗ ở hợp pháp không đúng quy định tại điểm ....',
            'Trường hợp cán bộ tiếp nhận trả lại thì cán bộ tiếp nhận ký, ghi rõ họ tên hoặc ký số. Trường hợp hồ sơ đã được tiếp nhận, xử lý nhưng bị trả lại do không đủ điều kiện thì cán bộ xử lý ký tắt, Thủ trưởng cơ quan đăng ký cư trú ký ghi rõ họ tên hoặc ký số hoặc xác nhận bằng hình thức xác thực khác.']);
        return h;
    }

    // ===================== CT07 — XÁC NHẬN THÔNG TIN VỀ CƯ TRÚ =====================
    function ct07NoiDungTuDong(c) {
        const { ho, tv } = ctNguoi(c); if (!ho || !tv) return '';
        const dien = T(ho.dienNghiepVu) || 'Thường trú', a = [];
        if (dien === 'Thường trú') a.push('Đăng ký thường trú tại: ' + T(ho.diaChi) + (T(tv.ngayDangKyTT || ho.ngayDangKy) ? ' từ ngày ' + kvNgay(tv.ngayDangKyTT || ho.ngayDangKy) : '') + '.');
        else if (dien === 'Tạm trú') a.push('Đăng ký tạm trú tại: ' + T(ho.diaChi) + (T(tv.tuNgayTT) ? ' từ ngày ' + kvNgay(tv.tuNgayTT) : '') + (T(tv.denNgayTT || ho.ngayHetHan) ? ' đến ngày ' + kvNgay(tv.denNgayTT || ho.ngayHetHan) : '') + '.');
        if (T(tv.trangThaiBienDong) && tv.trangThaiBienDong !== 'Đang cư trú') a.push('Tình trạng: ' + T(tv.trangThaiBienDong) + (T(tv.ngayBienDong) ? ' (ngày ' + kvNgay(tv.ngayBienDong) + ')' : '') + '.');
        return a.join('\n');
    }
    function ct07Html(c) {
        const v = c.v, { ho, tv, d } = ctNguoi(c), chu = ctChuHo(ho);
        let h = ctMauDong('CT07') + ctDau(c, { so: 'XN', ngay: true });
        h += ctTieuDe('XÁC NHẬN THÔNG TIN VỀ CƯ TRÚ', '6pt 0 4pt 0');
        h += ctD('<b>Theo đề nghị của Ông/Bà:</b> ' + E(T(v.nguoiDeNghi || d.hoTen).toUpperCase()));
        h += ctO12('Số định danh cá nhân:', v.nguoiDeNghi ? v.cccdDeNghi : d.soDinhDanh, 6.3);
        h += kvGiua(`<b>CÔNG AN${ctS(c, 2)}&nbsp;${E((c.xa || '.............').toUpperCase())} XÁC NHẬN:</b>`, { m: '6pt 0 4pt 0' });
        h += ctD('<b>I. Họ, chữ đệm và tên của Ông/Bà:</b> ' + E(T(d.hoTen).toUpperCase()));
        h += kvTab([{ w: 8.3, h: '1. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay).replace(/\.{10,}/g, '......') }, { w: 7.7, h: '2. Giới tính: ' + E(d.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += ctO12('3. Số định danh cá nhân:', d.soDinhDanh, 6.3);
        h += ctD2('4. Dân tộc: ' + E(d.danToc), 9.0, ' 5. Tôn giáo: ' + E(d.tonGiao));
        h += ctD('6. Quê quán: ' + E(d.queQuan)) + ctD('7. Nơi đăng ký khai sinh: ' + E(d.noiDKKS));
        const hai = (nhan, s) => T(s) ? kvP(nhan + ' ' + E(s), { a: 'justify', m: '0 0 3pt 0' }) : ctD(nhan) + ctCham(1);
        h += hai('8. Nơi thường trú:', d.noiThuongTru) + hai('9. Nơi tạm trú:', d.noiTamTru) + hai('10. Nơi ở hiện tại:', d.noiOHienTai);
        h += ctD2('11. Họ, chữ đệm và tên chủ hộ: ' + E(chu ? chu.hoTen : ''), 9.6, ' 12. Quan hệ với chủ hộ: ' + E(tv ? tv.quanHe : d.quanHe));
        h += ctO12('13. Số định danh cá nhân chủ hộ:', chu ? chu.cccd : '', 8.0);
        h += kvP('<b>II. Thông tin các thành viên khác trong hộ gia đình:</b>', { m: '2pt 0 3pt 0' });
        h += ctBangTV(ho && v.ghiTV !== false ? (ho.thanhVien || []).filter(t => t !== tv && kvConCuTru(t)) : [], 5);
        h += kvP('<b>III. Nội dung xác nhận khác</b> (các nơi cư trú trước đây, thời gian sinh sống tại từng nơi cư trú, hình thức đăng ký cư trú và các thông tin về cư trú khác có trong Cơ sở dữ liệu về cư trú, Cơ sở dữ liệu quốc gia về dân cư...):', { a: 'justify', m: '6pt 0 3pt 0' });
        const nd = String(v.noiDungKhac != null && v.noiDungKhac !== '' ? v.noiDungKhac : (v.tuDienIII !== false ? ct07NoiDungTuDong(c) : '')).split(/\n+/).map(T).filter(Boolean);
        h += nd.map(x => kvP(E(x), { a: 'justify', ti: '1cm', m: '0 0 3pt 0' })).join('') + ctCham(Math.max(2, 10 - nd.length));
        const hh = kvTach(v.hanGiaTri);
        h += kvP(`Giấy này có giá trị sử dụng đến hết ngày${hh.y ? ' ' + hh.d + ' tháng ' + hh.m + ' năm ' + hh.y : '............tháng........năm..............'}`, { m: '4pt 0 0 1.2cm' });
        h += ctKy(c, [{ w: 6 }, { w: 10 }], [['', `<b>THỦ TRƯỞNG CƠ QUAN ĐĂNG KÝ CƯ TRÚ${ctS(c, 3)}</b>`]].concat(ctTrong(5)).concat([['', T(v.thuTruong) ? '<b>' + E(v.thuTruong) + '</b>' : '']]), { m: '2pt 0 0 0' });
        h += ctChuThich(c, ['Cơ quan cấp trên của cơ quan đăng ký cư trú.', 'Cơ quan đăng ký cư trú trong cả nước không phụ thuộc vào nơi cư trú của công dân.', 'Thủ trưởng cơ quan đăng ký cư trú ký ghi rõ họ tên hoặc ký số hoặc xác nhận bằng hình thức xác thực khác.']);
        return h;
    }

    // ===================== CT08 — THÔNG BÁO (kết quả giải quyết, hủy bỏ thủ tục về cư trú) =====================
    function ct08Html(c) {
        const v = c.v, { d } = ctNguoi(c);
        let h = ctMauDong('CT08') + ctDau(c, { so: 'TB', ngay: true });
        h += ctTieuDe('THÔNG BÁO', '8pt 0 0 0');
        h += kvTab([{ w: 2.6 }, { w: 10.4, h: '<b>Về việc</b> ' + E(v.veViec) + ctS(c, 3), ld: true }], { m: '0 0 8pt 0' });
        h += ctD('Kính gửi Ông/Bà: ' + E(T(d.hoTen).toUpperCase()), { m: '0 0 6pt 0' });
        h += kvTab([{ w: 11.6, h: `Công an${ctS(c, 2)} ` + E(ctTenXaCQ(c)), ld: true }, { w: 4.4, a: 'r', h: 'thông báo đến Ông/Bà:' }], { m: '0 0 6pt 0' });
        h += ctD('1. Họ, chữ đệm và tên: ' + E(T(d.hoTen).toUpperCase()));
        h += kvTab([{ w: 9.5, h: '2. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay).replace(/\.{10,}/g, '..........') }, { w: 6.5, h: '3. Giới tính: ' + E(d.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += ctO12('4. Số định danh cá nhân/CMND:', d.soDinhDanh, 7.0);
        h += ctDoan('5. Nội dung thông báo:', v.noiDung, 6);
        h += kvTab([{ w: 7.5, h: `Công an${ctS(c, 2)} ` + E(ctTenXaCQ(c)), ld: true }, { w: 8.5, h: 'thông báo cho Ông/Bà biết./.' }], { m: '6pt 0 0 0' });
        h += ctKy(c, [{ w: 7.4 }, { w: 8.6 }], [['', '<b>THỦ TRƯỞNG CƠ QUAN</b>']].concat(ctTrong(5)).concat([['', T(v.thuTruong) ? '<b>' + E(v.thuTruong) + '</b>' : '']]), { m: '4pt 0 0 0' });
        h += ctChuThich(c, ['Cơ quan cấp trên của cơ quan đăng ký cư trú.', 'Cơ quan đăng ký cư trú.', 'Kết quả giải quyết thủ tục về cư trú, hủy bỏ thủ tục về cư trú. Trường hợp hủy bỏ thủ tục về cư trú thì phải gửi kèm Quyết định về việc hủy bỏ thủ tục về cư trú.']);
        return h;
    }

    // ===================== CT09 — QUYẾT ĐỊNH HỦY BỎ THỦ TỤC VỀ CƯ TRÚ =====================
    function ct09Html(c) {
        const v = c.v, { d } = ctNguoi(c), tt = T(v.thuTuc);
        let h = ctMauDong('CT09') + ctDau(c, { so: 'QĐ-' + (T(v.kyHieu) || '....'), ngay: true });
        h += ctTieuDe('QUYẾT ĐỊNH', '6pt 0 0 0');
        h += kvGiua(`<b>Hủy bỏ${ctS(c, 3)} ${E(tt) || '.......................................'}</b>`, { m: '0 0 0 0' }) + ctGach(5.5, 5, '1pt');
        h += kvGiua(`<b>${T(v.thamQuyen) ? E(T(v.thamQuyen).toUpperCase()) : '..........................................' + ctS(c, 4) + '..........................................'}</b>`, { m: '12pt 0 8pt 0' });
        h += ctDoan(`Căn cứ${ctS(c, 5)}`, v.canCu, 2);
        h += ctD(`Theo đề nghị của${ctS(c, 6)}: ` + E(v.deNghi));
        h += kvGiua('<b>QUYẾT ĐỊNH:</b>', { m: '8pt 0 6pt 0' });
        h += kvTab([{ w: 1.0 }, { w: 15.0, h: `<b>Điều 1</b>. Hủy bỏ${ctS(c, 3)} ${E(tt)} của Công an ${E(ctTenXaCQ(c))}`, ld: true }], { m: '0 0 3pt 0' });
        h += ctD('đối với trường hợp ' + E([T(d.hoTen).toUpperCase(), d.sinhNgay ? 'sinh ngày ' + kvNgay(d.sinhNgay) : '', T(d.soDinhDanh) ? 'số ĐDCN ' + ctSo(d.soDinhDanh) : ''].filter(Boolean).join(', ')));
        h += ctDoan('Lý do hủy bỏ:', v.lyDo, 3);
        h += kvP('<b>Điều 2</b>. Quyết định này có hiệu lực thi hành kể từ ngày ký.', { ti: '1cm', m: '4pt 0 3pt 0' });
        h += kvP(`<b>Điều 3</b>. ${E(ctTenCQ(c)) || 'Công an ...........................'} và Ông/Bà có tên tại Điều 1 chịu trách nhiệm thi hành Quyết định này./.`, { a: 'justify', ti: '1cm', m: '0 0 6pt 0' });
        h += ctKy(c, [{ w: 7.4, a: 'l' }, { w: 8.6 }], [['<b><i style="font-size:12pt">Nơi nhận:</i></b>', `<b>THỦ TRƯỞNG CƠ QUAN${ctS(c, 7)}</b>`], ['<span style="font-size:11pt">- Như Điều 3;</span>', ''], ['<span style="font-size:11pt">- Lưu: ' + (T(v.luu) ? E(v.luu) : '.....................') + '.</span>', '']].concat(ctTrong(3)).concat([['', T(v.thuTruong) ? '<b>' + E(v.thuTruong) + '</b>' : '']]), { m: '2pt 0 0 0' });
        if (c.ct) h += NGAT + ctChuThich(c, ['Cơ quan cấp trên của cơ quan ra quyết định.', 'Cơ quan có thẩm quyền ra quyết định.', 'Ghi rõ tên thủ tục về cư trú.', 'Thủ trưởng cơ quan ra quyết định.', 'Viện dẫn đầy đủ văn bản quy phạm pháp luật được áp dụng.', 'Cơ quan đề xuất hoặc chức danh, họ tên đối với cá nhân đề xuất.', 'Thủ trưởng cơ quan ra quyết định ký ghi rõ họ tên hoặc ký số hoặc xác nhận bằng hình thức xác thực khác.']);
        return h;
    }

    // ===================== CT10 / CT11 — PHIẾU XÁC MINH / TRẢ LỜI XÁC MINH THÔNG TIN VỀ CƯ TRÚ =====================
    function ctAnh() { return `<p class="khung-anh kh-anh" data-w="2.6cm" data-h="3.6cm" style="width:2.6cm;height:3.6cm;font-size:9pt;text-align:center;margin-right:0.25cm">Ảnh 4x6 cm<br><br>(áp dụng đối với trường hợp đã được cấp thẻ Căn cước công dân)</p>`; }
    function ct10Html(c) {
        const v = c.v, { ho, tv, d } = ctNguoi(c), chu = ctChuHo(ho);
        let h = ctMauDong('CT10') + ctDau(c);
        h += ctTieuDe('PHIẾU XÁC MINH THÔNG TIN VỀ CƯ TRÚ', '12pt 0 6pt 0');
        h += kvTab([{ w: 0.3 }, { w: 15.7, h: `Kính gửi${ctS(c, 3)}: ` + E(v.kinhGui), ld: true }], { m: '0 0 3pt 0' });
        h += kvP('Đề nghị xác minh trường hợp:', { m: '0 0 3pt 1.3cm' });
        h += ctAnh();
        h += ctD('1. Họ, chữ đệm và tên: ' + E(T(d.hoTen).toUpperCase()));
        h += ctD('2. Họ, chữ đệm và tên gọi khác (nếu có): ' + E(d.tenGoiKhac));
        h += kvTab([{ w: 7.6, h: '3. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay).replace(/\.{10,}/g, '..........') }, { w: 5.4, h: '4. Giới tính: ' + E(d.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += kvP('5. Số định danh cá nhân/CMND: ' + (T(d.soDinhDanh) ? E(ctSo(d.soDinhDanh)) : '.................................................'), { m: '0 0 3pt 0' });
        h += kvTab([{ w: 6.5, h: '6. Dân tộc: ' + E(d.danToc), ld: true }, { w: 6.5, h: '7. Tôn giáo: ' + E(d.tonGiao), ld: true }], { m: '0 0 3pt 0' });
        h += ctD('8. Nơi đăng ký khai sinh: ' + E(d.noiDKKS)) + ctD('9. Quê quán: ' + E(d.queQuan)) + ctD('10. Nơi thường trú: ' + E(d.noiThuongTru)) + ctD('11. Nơi tạm trú: ' + E(d.noiTamTru)) + ctD('12. Nơi ở hiện tại: ' + E(d.noiOHienTai));
        h += ctD2('13. Họ, chữ đệm và tên cha: ' + E(d.hoTenCha), 10.0, ' Số ĐDCN/CMND: ' + E(ctSo(d.giayToCha)));
        h += ctD2('14. Họ, chữ đệm và tên mẹ: ' + E(d.hoTenMe), 10.0, ' Số ĐDCN/CMND: ' + E(ctSo(d.giayToMe)));
        h += ctD2('15. Họ, chữ đệm và tên chủ hộ: ' + E(chu ? chu.hoTen : ''), 9.0, ' Số ĐDCN/CMND: ' + E(ctSo(chu ? chu.cccd : '')));
        h += kvP('<b>16.</b> Những thành viên trong hộ gia đình kèm theo (nếu có):', { m: '2pt 0 3pt 0' });
        h += ctBangTV(ho && v.ghiTV ? (ho.thanhVien || []).filter(t => t !== tv && kvConCuTru(t)) : [], 3);
        h += kvGiua(`<b>NỘI DUNG ĐỀ NGHỊ XÁC MINH${ctS(c, 4)}</b>`, { m: '6pt 0 3pt 0' });
        const nd = String(v.noiDung || '').split(/\n+/).map(T).filter(Boolean);
        h += nd.length ? nd.map(x => kvP(E(x), { a: 'justify', ti: '1cm', m: '0 0 3pt 0' })).join('') : ctCham(2);
        const hx = kvTach(v.hanTraLoi);
        h += kvP(`Kết quả xác minh xin gửi về${ctS(c, 2)} ${E(ctTenCQ(c)) || '.....................'} trước ngày${hx.y ? ' ' + hx.d + ' tháng ' + hx.m + ' năm ' + hx.y : '.......tháng.............năm.........'}`, { m: '4pt 0 0 0' });
        h += ctKy(c, [{ w: 7.4 }, { w: 8.6 }], [['<i>.........., ngày.....tháng.......năm.........</i>', '<i>................., ngày............tháng.......năm...............</i>'], ['<b>CÁN BỘ LẬP PHIẾU</b>', `<b>THỦ TRƯỞNG CƠ QUAN${ctS(c, 5)}</b>`]].concat(ctTrong(4)).concat([[T(c.ch.canBoTen) ? '<b>' + E(c.ch.canBoTen) + '</b>' : '', T(v.thuTruong) ? '<b>' + E(v.thuTruong) + '</b>' : '']]), { m: '4pt 0 0 0' });
        if (c.ct) h += NGAT + ctChuThich(c, ['Cơ quan cấp trên của cơ quan đăng ký cư trú.', 'Cơ quan gửi yêu cầu xác minh.', 'Cơ quan nhận yêu cầu xác minh.', 'Ghi tóm tắt, đầy đủ, cụ thể nội dung cần xác minh.', 'Thủ trưởng cơ quan gửi xác minh ký ghi rõ họ tên hoặc ký số hoặc xác nhận bằng hình thức xác thực khác.']);
        return h;
    }
    function ct11Html(c) {
        const v = c.v, { ho, tv, d } = ctNguoi(c);
        let h = ctMauDong('CT11') + ctDau(c);
        h += ctTieuDe('PHIẾU TRẢ LỜI XÁC MINH THÔNG TIN VỀ CƯ TRÚ', '12pt 0 6pt 0');
        h += ctD(`Kính gửi${ctS(c, 3)}: ` + E(v.kinhGui));
        const nx = kvTach(v.ngayPhieu);
        h += kvP(`Trả lời Phiếu xác minh thông tin cư trú của Công an${ctS(c, 3)} ${T(v.cqYeuCau) ? E(v.cqYeuCau) : '....................................'} ngày ${nx.y ? nx.d + '/' + nx.m + '/' + nx.y : '...../...../.......'} đối với trường hợp:`, { a: 'justify', m: '0 0 3pt 0' });
        h += ctD('1. Ông/bà có họ, chữ đệm và tên: ' + E(T(d.hoTen).toUpperCase()));
        h += kvTab([{ w: 9.2, h: '2. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay).replace(/\.{10,}/g, '........') }, { w: 6.8, h: '3. Giới tính: ' + E(d.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += ctO12('4. Số định danh cá nhân/CMND:', d.soDinhDanh, 7.0);
        h += kvP('5. Những thành viên trong hộ gia đình kèm theo (nếu có):', { m: '2pt 0 3pt 0' });
        h += ctBangTV(ho && v.ghiTV ? (ho.thanhVien || []).filter(t => t !== tv && kvConCuTru(t)) : [], 4);
        h += kvP('<b>I. Kết quả xác minh:</b>', { m: '6pt 0 3pt 0' });
        const kq = String(v.ketQua || '').split(/\n+/).map(T).filter(Boolean);
        h += kq.length ? kq.map(x => kvP(E(x), { a: 'justify', ti: '1cm', m: '0 0 3pt 0' })).join('') : ctCham(4);
        h += kvP('<b>II. Kiến nghị (nếu có):</b>', { m: '6pt 0 3pt 0' });
        const kn = String(v.kienNghi || '').split(/\n+/).map(T).filter(Boolean);
        h += kn.length ? kn.map(x => kvP(E(x), { a: 'justify', ti: '1cm', m: '0 0 3pt 0' })).join('') : ctCham(4);
        h += ctKy(c, [{ w: 7.4 }, { w: 8.6 }], [['<i>…………, ngày…..tháng…….năm………</i>', '<i>..............., ngày............tháng.......năm............</i>'], ['<b>CÁN BỘ LẬP PHIẾU</b>', `<b>THỦ TRƯỞNG CƠ QUAN${ctS(c, 4)}</b>`]].concat(ctTrong(4)).concat([[T(c.ch.canBoTen) ? '<b>' + E(c.ch.canBoTen) + '</b>' : '', T(v.thuTruong) ? '<b>' + E(v.thuTruong) + '</b>' : '']]), { m: '6pt 0 0 0' });
        if (c.ct) h += NGAT + ctChuThich(c, ['Cơ quan cấp trên của Cơ quan trả lời xác minh.', 'Cơ quan trả lời xác minh.', 'Cơ quan yêu cầu xác minh.', 'Thủ trưởng cơ quan trả lời xác minh ký ghi rõ họ tên hoặc ký số hoặc xác nhận bằng hình thức xác thực khác.']);
        return h;
    }

    // ===================== CT12 — PHIẾU ĐỀ XUẤT PHÊ DUYỆT HỒ SƠ =====================
    function ct12Html(c) {
        const v = c.v, { d } = ctNguoi(c), ch = c.ch;
        let h = ctMauDong('CT12') + ctDau(c);
        h += ctTieuDe('PHIẾU ĐỀ XUẤT PHÊ DUYỆT HỒ SƠ', '10pt 0 4pt 0');
        h += kvTab([{ w: 1.2 }, { w: 14.8, h: 'Kính gửi: ' + E(v.kinhGui), ld: true }], { m: '0 0 3pt 0' });
        h += ctD('Cán bộ đề xuất: ' + E(ch.canBoTen));
        h += ctD2('Cấp bậc: ' + E(ch.capBac), 7.6, 'Chức vụ: ' + E(ch.chucVu));
        h += kvP('<b>Đề xuất phê duyệt hồ sơ:</b>', { m: '2pt 0 3pt 1.2cm' });
        h += ctD2('1. Họ, chữ đệm và tên: ' + E(T(d.hoTen).toUpperCase()), 11.0, 'Mã hồ sơ: ' + E(v.maHoSo));
        h += kvTab([{ w: 9.5, h: '2. Ngày, tháng, năm sinh ' + ctNgay3(d.sinhNgay).replace(/\.{10,}/g, '..........') }, { w: 6.5, h: '3. Giới tính: ' + E(d.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += ctO12('4. Số định danh cá nhân/CMND:', d.soDinhDanh, 6.3);
        h += ctTieuDe('NỘI DUNG ĐỀ XUẤT', '6pt 0 4pt 0');
        const n = ctGio(v.gioNhan);
        h += kvP(`1. Thời gian nhận hồ sơ: ${n.g ? n.g + ' ' : '..........'}giờ${n.p ? ' ' + n.p + ' ' : '...........'}phút, ngày${v.ngayNhan ? ' ' + kvNgay(v.ngayNhan) : '................/.............../.................................'}`, { m: '0 0 3pt 0' });
        h += kvP('2. Thành phần hồ sơ gồm:', { m: '0 0 3pt 0' });
        const tp = String(v.thanhPhan || '').split(/\n+/).map(T).filter(Boolean).map((x, i) => { const a = x.split(';').map(T); return [i + 1, E(a[0]), E(a[2] || '')]; });
        while (tp.length < 4) tp.push(['', '', '']);
        h += kvBang({ cols: [7, 70, 23], hdr: [[{ t: 'TT' }, { t: 'Tên giấy tờ' }, { t: 'Ghi chú' }]], rows: tp, h: '0.58cm', fs: 11, fsH: 12, can: ['c', 'l', 'l'] });
        const dx = String(v.deXuat || '').split(/\n+/).map(T).filter(Boolean);
        h += dx.length ? kvP('Căn cứ hồ sơ và quy định của pháp luật, đề xuất: ' + E(dx[0]), { a: 'justify', ti: '1.2cm', m: '4pt 0 3pt 0' }) + dx.slice(1).map(x => kvP(E(x), { a: 'justify', m: '0 0 3pt 0' })).join('') : kvTab([{ w: 1.2 }, { w: 14.8, h: 'Căn cứ hồ sơ và quy định của pháp luật, đề xuất:', ld: true }], { m: '4pt 0 3pt 0' }) + ctCham(2);
        h += ctKy(c, [{ w: 8 }, { w: 8 }], [['<i>………,ngày…tháng….năm…….</i>', '<i>………,ngày…tháng….năm…….</i>'], ['<b>Ý KIẾN CỦA THỦ TRƯỞNG CƠ QUAN</b>', `<b>CÁN BỘ ĐỀ XUẤT${ctS(c, 3)}</b>`]], { m: '6pt 0 0 0' });
        h += kvTab([{ w: 8, ld: true }], { m: '6pt 0 3pt 0', kn: true }) + kvTab([{ w: 8, ld: true }], { m: '0 0 3pt 0', kn: true }) + kvTab([{ w: 8, ld: true, h: '' }, { w: 8, a: 'c', h: T(ch.canBoTen) ? '<b>' + E(ch.canBoTen) + '</b>' : '' }], { m: '0 0 3pt 0' });
        h += ctKy(c, [{ w: 8 }, { w: 8 }], [['<i>………,ngày…tháng….năm…….</i>', ''], [`<b>THỦ TRƯỞNG CƠ QUAN${ctS(c, 4)}</b>`, '']].concat(ctTrong(4)).concat([[T(v.thuTruong) ? '<b>' + E(v.thuTruong) + '</b>' : '', '']]), { m: '6pt 0 0 0' });
        if (c.ct) h += NGAT + ctChuThich(c, ['Cơ quan cấp trên của cơ quan đăng ký cư trú', 'Cơ quan đăng ký cư trú', 'Cán bộ đề xuất ký ghi rõ họ tên hoặc ký số hoặc xác nhận bằng hình thức xác thực khác.', 'Thủ trưởng cơ quan ký ghi rõ họ tên hoặc ký số hoặc xác nhận bằng hình thức xác thực khác.']);
        return h;
    }

    // ===================== CT14 — PHIẾU THÔNG BÁO LƯU TRÚ =====================
    function ct14Html(c) {
        const v = c.v, { d } = ctNguoi(c);
        let h = ctMauDong('CT14') + ctDau(c);
        h += ctTieuDe('PHIẾU THÔNG BÁO LƯU TRÚ', '10pt 0 4pt 0');
        h += kvP('<b>I. THÔNG TIN NGƯỜI THÔNG BÁO:</b>', { m: '0 0 3pt 0' });
        h += ctD('1. Họ, chữ đệm và tên: ' + E(T(d.hoTen).toUpperCase()));
        h += kvTab([{ w: 9.3, h: '2. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay).replace(/\.{10,}/g, '..........') }, { w: 6.7, h: '3. Giới tính: ' + E(d.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += kvP('4. Số định danh cá nhân:', { m: '0 0 0 0' }) + ctO12('', d.soDinhDanh, 6.3);
        const dd = String(v.daiDien || '').split(/\n+/).map(T).filter(Boolean);
        h += dd.length ? kvP(`5. Đại diện${ctS(c, 3)} <i>(nếu có)</i>: ` + E(dd.join('; ')), { a: 'justify', m: '0 0 3pt 0' }) : ctD(`5. Đại diện${ctS(c, 3)} <i>(nếu có)</i>: `) + ctCham(1);
        h += kvP('<b>II. NỘI DUNG THÔNG BÁO LƯU TRÚ</b>', { m: '6pt 0 3pt 0' });
        const rows = String(v.dsLuuTru || '').split(/\n+/).map(T).filter(Boolean).map((x, i) => { const a = x.split(';').map(T); return [i + 1, E(a[0]), E(kvNgay(a[1])), E(a[2] || ''), E(ctSo(a[3] || '')), E(a[4] || v.diaChiLT || ''), E(a[5] || ''), E(a[6] || '')]; });
        while (rows.length < 4) rows.push(['', '', '', '', '', '', '', '']);
        h += kvBang({ cols: [4.5, 19.5, 8.5, 6.5, 16, 19.5, 12.5, 13], hdr: [[{ t: 'TT' }, { t: 'Họ, chữ đệm<br>và tên' }, { t: 'Ngày,<br>tháng,<br>năm<br>sinh' }, { t: 'Giới<br>tính' }, { t: 'Số định danh<br>cá nhân/Số hộ<br>chiếu' }, { t: `Địa chỉ lưu trú${ctS(c, 4)}` }, { t: 'Thời gian<br>lưu trú' }, { t: 'Lý do lưu trú' }]], rows, h: '0.6cm', fs: 10.5, fsH: 10, can: ['c', 'l', 'c', 'c', 'c', 'l', 'c', 'l'] });
        h += ctKy(c, [{ w: 8 }, { w: 8 }], [['<i>................ngày ........tháng........năm........</i>', '<i>.............ngày ........tháng........năm.........</i>'], ['<b>NGƯỜI TIẾP NHẬN THÔNG BÁO</b>', '<b>NGƯỜI THÔNG BÁO</b>'], ['<i style="font-size:11pt">(Ký, ghi rõ họ tên)</i>', '<i style="font-size:11pt">(Ký, ghi rõ họ tên)</i>']].concat(ctTrong(4)), { m: '6pt 0 0 0' });
        h += ctChuThich(c, ['Cơ quan cấp trên của cơ quan đăng ký cư trú', 'Cơ quan đăng ký cư trú', 'Tên cơ sở khám bệnh, chữa bệnh, cơ sở lưu trú du lịch, cơ sở lưu trú khu công nghiệp, cơ sở khác sử dụng để lưu trú, tên phương tiện lưu trú', 'Ghi rõ số căn hộ/số phòng, số nhà, đường phố, tổ dân phố, thôn, xóm, làng, ấp, bản, buôn, phum, sóc; xã/phường/đặc khu; tỉnh/thành phố.']);
        return h;
    }

    // ===================== THÔNG BÁO PHỐI HỢP TRAO ĐỔI THÔNG TIN ĐỐI TƯỢNG DI CHUYỂN (công văn NĐ 30/2020) =====================
    const TBDC_CC = {
        'ma túy': 'Thực hiện Hướng dẫn số 26/HD-BCA-C04 ngày 29/4/2025 của Bộ Công an về công tác rà soát, phát hiện, quản lý người sử dụng trái phép chất ma túy, người bị quản lý sau cai, đối tượng mua bán, tàng trữ trái phép chất ma túy và điểm tổ chức, chứa chấp sử dụng trái phép chất ma túy; Nghị định số 163/2026/NĐ-CP ngày 15/5/2026 của Chính phủ quy định chi tiết và hướng dẫn thi hành một số điều của Luật Phòng, chống ma túy; Hướng dẫn số 1157/HD-C06 ngày 30/6/2026 của C06 về thực hiện công tác quản lý cư trú theo chức năng của Cảnh sát khu vực.',
        '': 'Thực hiện Hướng dẫn số 1157/HD-C06 ngày 30/6/2026 của C06 về thực hiện công tác quản lý cư trú theo chức năng của Cảnh sát khu vực và quy định về công tác quản lý đối tượng trên địa bàn cơ sở.'
    };
    const tbdcLaMaTuy = d => /ma t[uú]y|nghi[eệ]n|cai nghi[eệ]n|s[uử] d[uụ]ng tr[aá]i ph[eé]p/i.test(T(d.dienDoiTuong) + ' ' + T(d.dienChiTiet));
    // "thành phố Cần Thơ" (đúng chính tả trong câu) từ "THÀNH PHỐ CẦN THƠ" / "Thành phố Cần Thơ"
    const tbdcTenTinh = c => { if (!c.tinh) return ''; const w = c.tinh.toLowerCase().split(/\s+/); return w.map((x, i) => /^(thành|phố|tỉnh)$/.test(x) && i < 2 ? x : x.charAt(0).toUpperCase() + x.slice(1)).join(' '); };
    // Thông báo (tên loại văn bản + trích yếu) theo Nghị định 30/2020/NĐ-CP — bố cục theo Thông báo số 50/TB-CAX của Công an xã Đại Ngãi
    function tbdcHtml(c) {
        const v = c.v, ch = c.ch, dt = kvDoiTuongChon(c), nk = kvNhanKhauChon(c), d = dt || nk || {};
        const caX = c.xa ? 'CÔNG AN ' + c.xa.toUpperCase() : 'CÔNG AN .........................', caT = c.tinh ? 'CÔNG AN ' + c.tinh.toUpperCase() : 'CÔNG AN .........................';
        const tenCA = ctTenCQ(c) || 'Công an ..........', tinh = tbdcTenTinh(c), tenDu = tenCA + (tinh ? ', ' + tinh : '');
        const CH = '..............................', FS = 13;
        let h = '';
        // Phần đầu: cơ quan ban hành | Quốc hiệu, tiêu ngữ; số, ký hiệu | địa danh, ngày tháng
        h += kvTab([{ w: 7.0, a: 'c', h: `<span style="font-size:12pt">${E(caT)}</span>` }, { w: 9.4, a: 'c', h: '<b style="font-size:12pt">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b>' }], { m: '0 -0.4cm 0 -0.4cm' });
        h += kvTab([{ w: 7.0, a: 'c', h: `<b style="font-size:12pt"><u>${E(caX)}</u></b>` }, { w: 9.4, a: 'c', h: '<b style="font-size:13pt"><u>Độc lập - Tự do - Hạnh phúc</u></b>' }], { m: '0 -0.4cm 0 -0.4cm' });
        h += kvTab([{ w: 7.0, a: 'c', h: `<span style="font-size:13pt">Số: ${T(v.so) ? E(v.so) : '&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;'}/${E(v.kyHieu || 'TB-CAP')}</span>` }, { w: 9.4, a: 'c', h: '<i style="font-size:13pt">' + (v.ngay ? kvNgayDong(c, v.ngay) : E(ch.diaDanh || '') + ', ngày&nbsp;&nbsp;&nbsp;&nbsp;tháng&nbsp;&nbsp;&nbsp;&nbsp;năm ' + new Date().getFullYear()) + '</i>' }], { m: '6pt -0.4cm 0 -0.4cm' });
        // Tên loại văn bản và trích yếu nội dung (chữ in hoa / in thường, đứng, đậm, căn giữa; đường kẻ ngang dưới trích yếu)
        h += kvGiua('<b>THÔNG BÁO</b>', { m: '12pt 0 0 0', fs: 14 });
        h += kvGiua('<b>' + E(T(v.trichYeu) || 'Về việc phối hợp trao đổi thông tin đối tượng di chuyển') + '</b>', { m: '0', fs: 14 });
        h += kvGiua('<u>' + '&nbsp;'.repeat(36) + '</u>', { m: '0 0 6pt 0', fs: 8 });
        const kg = String(v.kinhGui || '').split(/\n+/).map(T).filter(Boolean);
        if (kg.length) h += kvP('Kính gửi: ' + E(kg[0]), { a: 'center', m: '0 0 ' + (kg.length > 1 ? '0' : '10pt') + ' 0', fs: FS }) + kg.slice(1).map((x, i, a) => kvP(E(x), { m: '0 0 ' + (i === a.length - 1 ? '10pt' : '0') + ' 4.2cm', fs: FS })).join('');
        const doan = x => kvP(x, { a: 'justify', ti: '1.27cm', m: '0 0 3pt 0', fs: FS });
        const dong = x => kvP(x, { a: 'justify', ti: '1.27cm', m: '0 0 0 0', fs: FS });
        String(v.canCu || '').split(/\n+/).map(T).filter(Boolean).forEach(x => { h += doan(E(x)); });
        h += doan(`- Hiện nay, ${E(tenDu)} đang quản lý ${E(T(v.loaiQL) || 'đối tượng')} có thông tin sau:`);
        const ns = d.sinhNgay || d.ngaySinh, nc = d.ngayCap, g = x => T(x) ? E(T(x)) : CH;
        const cham = s => /[.!?]$/.test(s) ? s : s + '.';
        h += dong(`Họ và tên: ${T(d.hoTen) ? E(T(d.hoTen)) : CH}; Sinh ngày: ${ns ? E(kvNgay(ns)) : '....../....../........'}; Giới tính: ${T(d.gioiTinh) ? E(T(d.gioiTinh)) : '..........'}.`);
        h += dong(`Quốc tịch: ${T(d.quocTich) ? E(T(d.quocTich)) : '..........'}; Dân tộc: ${T(d.danToc) ? E(T(d.danToc)) : '..........'}; Tôn giáo: ${T(d.tonGiao) ? E(T(d.tonGiao)) : '..........'}.`);
        h += dong(`Số CCCD: ${T(d.soDinhDanh) ? E(ctSo(d.soDinhDanh)) : CH}, cấp ngày: ${nc ? E(kvNgay(nc)) : '....../....../........'}, nơi cấp: ${g(d.noiCap)}.`);
        h += dong('Quê quán: ' + cham(g(d.queQuan)));
        h += dong('Nơi đăng ký HKTT: ' + cham(g(d.noiThuongTru)));
        if (v.ghiNoiO !== false && T(v.noiOHienNay)) h += dong('Nơi ở hiện nay: ' + cham(E(T(v.noiOHienNay))));
        if (v.ghiChaMe) { h += dong('Họ tên cha: ' + cham(g(d.hoTenCha))); h += dong('Họ tên mẹ: ' + cham(g(d.hoTenMe))); }
        const tuQL = T(v.tuNgayQL) || T(d.tuNgayQL);
        h += kvP('Thời gian bắt đầu quản lý: ' + (tuQL ? 'ngày ' + E(kvNgay(tuQL)) : '....../....../........'), { a: 'justify', ti: '1.27cm', m: '0 0 3pt 0', fs: FS });
        const ten = T(d.hoTen) || '..............................';
        const lh = [T(ch.canBoTen) ? 'qua đồng chí ' + T(ch.canBoTen) : '', T(v.chucDanhLH), T(ch.sdtCB) ? 'SĐT: ' + T(ch.sdtCB) : ''].filter(Boolean).join(', ');
        h += doan(E(T(v.tinhHinh) || `- Quá trình quản lý và thu thập tài liệu xác định, hiện nay ${ten} không có mặt tại địa phương và không rõ đi đâu, làm gì và cư trú ở địa điểm nào từ ngày ${T(v.tuNgayVang) ? kvNgay(v.tuNgayVang) : '....../....../........'} cho đến nay.`)
            + ` Để đảm bảo công tác quản lý đối tượng kịp thời và đúng quy định, ${E(tenDu)} thông báo đến ${E(kg[0] ? kg[0].replace(/\.$/, '') : 'Công an các xã, phường, đặc khu, đồn KCN trên toàn quốc')} biết, phối hợp và kịp thời trao đổi thông tin khi có vấn đề liên quan đến đối tượng trên. Nếu có thông tin về đối tượng, vui lòng liên hệ ${E(tenCA)}${lh ? ' (' + E(lh) + ')' : ''} để phối hợp quản lý theo quy định.`);
        h += doan(E(T(v.deNghi) || `Kính đề nghị ${kg[0] ? kg[0].replace(/\.$/, '') : 'Công an các xã, phường, đặc khu, đồn KCN trên toàn quốc'} quan tâm, phối hợp./.`));
        // Nơi nhận (trái) | quyền hạn, chức vụ người ký, chữ ký, cấp bậc + họ tên (phải)
        const nn = String(v.noiNhan || '').split(/\n+/).map(T).filter(Boolean), K = String(v.chucDanhKy || '').split(/\n+/).map(T).filter(Boolean);
        const L = ['<b><i style="font-size:12pt">Nơi nhận:</i></b>'].concat(nn.map(x => `<span style="font-size:11pt">${E(x)}</span>`));
        const R = K.map(x => `<b style="font-size:14pt">${E(x)}</b>`); while (R.length < 1) R.push('');
        const n = Math.max(L.length, R.length + 5);
        for (let i = 0; i < n + 1; i++) {
            const r = i < R.length ? R[i] : (i === n ? (T(v.nguoiKy) ? `<b style="font-size:14pt">${E(v.nguoiKy)}</b>` : '') : '');
            h += kvTab([{ w: 7.2, h: L[i] || '' }, { w: 8.8, a: 'c', h: r }], { m: i === 0 ? '6pt 0 0 0' : '0', kn: i < n, lh: '13pt' });
        }
        return h;
    }

    // ===================== ĐĂNG KÝ CÁC MẪU VÀO HỘP THOẠI =====================
    function ctMauDangKy(DS) {
        const NK_F = F.dl('nhanKhau', 'Công dân — chọn nhân khẩu trong địa bàn (gõ họ tên để tìm)', kvDsNKOpts, 'Gõ họ tên…');
        const DT_F = F.sel('doiTuongId', 'hoặc chọn từ hồ sơ đối tượng KV3', DT_OPTS, () => '');
        const CT_CA = [F.txt('caTinh', '(1) Cơ quan cấp trên — CÔNG AN …', ch => kvBoCongAn(ch.capTren)), F.txt('caXa', '(2) Cơ quan đăng ký cư trú — CÔNG AN …', ch => kvBoCongAn(ch.donVi))];
        const CT_CT = F.chk('chuThich', 'Giữ số chú thích (1), (2)… và phần “Chú thích” như bản gốc', () => true);
        const ky = (id, ten, html, truong, ghi, them) => DS.push(Object.assign({ id, ten, ngang: false, html, co: 13, le: [2, 2, 2, 3], khongSo: true, truong, ghi, sauXuat: ctSauXuat }, them || {}));
        ky('CT01', 'Tờ khai thay đổi thông tin cư trú', ct01Html, [F.txt('kinhGui', '(1) Kính gửi — cơ quan đăng ký cư trú', ch => 'Công an ' + T(ch.tenPhuong), true), NK_F, F.txt('thuTuc', 'Thủ tục', () => ''),
            F.area('noiDung', '10. Nội dung đề nghị (ghi rõ, cụ thể — VD: Đăng ký thường trú vào hộ ông … tại …)', () => ''), F.txt('chuHoMoi', '7. Chủ hộ (để trống = chủ hộ hiện tại; ghi khi đăng ký mới, tách hộ)', () => ''), F.txt('quanHeMoi', '8. Quan hệ với chủ hộ mới', () => ''), F.txt('cccdChuHoMoi', '9. Số ĐDCN chủ hộ mới', () => ''),
            F.chk('ghiTV', '11. Ghi các thành viên khác trong hộ cùng thay đổi (tất cả người đang cư trú của hộ)', () => false), F.area('tvKhac', '11. hoặc ghi tay — mỗi dòng: Họ tên; ngày sinh; giới tính; số ĐDCN; quan hệ với chủ hộ', () => ''), CT_CT],
            'Mẫu CT01 — Thông tư 116/2026/TT-BCA (trang 20–21). Chọn công dân để tự điền mục 1–9; 4 khối ký như bản gốc; trang 2 là phần chú thích (bỏ chọn ô cuối nếu không in).');
        ky('CT03', 'Phiếu khai báo tạm vắng', ct03Html, CT_CA.concat([NK_F, DT_F, F.date('tuNgay', '8. Tạm vắng từ ngày', kvHomNay), F.date('denNgay', 'đến ngày', () => ''), F.txt('lyDo', '9. Lý do tạm vắng', () => '', true), F.txt('noiDen', '10. Địa chỉ nơi đến (số nhà, đường, tổ/ấp; xã/phường; tỉnh/thành phố)', () => '', true),
            F.txt('noiTamTru', '6. Nơi tạm trú (để trống = theo dữ liệu)', () => ''), F.txt('nguoiTiepNhan', 'Người tiếp nhận khai báo (họ tên)', () => ''),
            F.txt('hoTen', 'Họ tên (chỉ khi người khai không có trong dữ liệu)', () => ''), F.txt('cccdTay', 'Số ĐDCN (chỉ khi không có trong dữ liệu)', () => ''), CT_CT]),
            'Mẫu CT03 — Thông tư 116/2026/TT-BCA (trang 25). Mở từ danh sách “Khai báo tạm vắng” thì tự điền đủ từ ngày, đến ngày, lý do, nơi đến.');
        ky('CT04', 'Phiếu tiếp nhận hồ sơ và hẹn trả kết quả', ct04Html, CT_CA.concat([F.txt('so', 'Số phiếu (…/PTN)', () => ''), F.txt('maHoSo', 'Mã hồ sơ', () => ''), NK_F, F.area('noiDung', 'Nội dung yêu cầu giải quyết', () => ''),
            F.area('thanhPhan', 'Thành phần hồ sơ — mỗi dòng: Tên giấy tờ; hình thức (bản chính/bản sao/bản chụp); ghi chú', () => 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính; '),
            F.date('ngayNhan', 'Ngày nhận hồ sơ', kvHomNay), F.txt('gioNhan', 'Giờ nhận (hh:mm)', () => { const d = new Date(); return p2(d.getHours()) + ':' + p2(d.getMinutes()); }), F.date('ngayTra', 'Ngày trả kết quả', () => ''), F.txt('gioTra', 'Giờ trả (hh:mm)', () => ''),
            F.sel('hinhThuc', 'Hình thức nhận kết quả', [['', '(chưa chọn)'], ['giay', 'Bản giấy'], ['dientu', 'Bản điện tử'], ['sms', 'Tin nhắn SMS'], ['giay,dientu', 'Bản giấy + Bản điện tử'], ['dientu,sms', 'Bản điện tử + SMS']], () => ''), F.txt('noiNhanGiay', 'Đăng ký nhận kết quả bản giấy tại', () => '', true), F.chk('kyTen', 'In họ tên cán bộ tiếp nhận (từ Thông tin cán bộ)', () => true), CT_CT]),
            'Mẫu CT04 — Thông tư 116/2026/TT-BCA (trang 26–27). Mở từ “Sổ thủ tục cư trú” thì tự điền mã hồ sơ, thành phần, hạn trả kết quả.');
        ky('CT06', 'Phiếu thông báo về việc giải quyết hồ sơ cư trú', ct06Html, CT_CA.concat([NK_F, F.txt('maHoSo', 'Mã hồ sơ', () => ''), F.area('lyDo', '(3) Lý do không tiếp nhận, giải quyết (viện dẫn cụ thể quy định)', () => ''), F.date('ngay', 'Ngày thông báo', kvHomNay), CT_CT]),
            'Mẫu CT06 — Thông tư 116/2026/TT-BCA (trang 28).');
        ky('CT07', 'Xác nhận thông tin về cư trú', ct07Html, CT_CA.concat([F.txt('so', 'Số (…/XN)', () => ''), F.date('ngay', 'Ngày xác nhận', kvHomNay), NK_F, DT_F, F.txt('nguoiDeNghi', 'Người đề nghị (để trống = chính công dân được xác nhận)', () => ''), F.txt('cccdDeNghi', 'Số ĐDCN người đề nghị', () => ''),
            F.chk('ghiTV', 'II. Ghi các thành viên khác trong hộ', () => true), F.chk('tuDienIII', 'III. Tự soạn nội dung xác nhận khác từ dữ liệu (hình thức, nơi, thời gian đăng ký cư trú)', () => true), F.area('noiDungKhac', 'III. Nội dung xác nhận khác (ghi ở đây sẽ thay phần tự soạn)', () => ''),
            F.date('hanGiaTri', 'Giấy có giá trị sử dụng đến hết ngày', () => ''), F.txt('thuTruong', 'Họ tên Thủ trưởng cơ quan đăng ký cư trú (in dưới chữ ký)', ch => T(ch.truongCA)), CT_CT]),
            'Mẫu CT07 — Thông tư 116/2026/TT-BCA (trang 29–30). Tự điền mục I (1–13), II (thành viên khác trong hộ) và gợi ý mục III từ dữ liệu cư trú; kiểm tra lại với Cơ sở dữ liệu về cư trú trước khi ký.');
        ky('CT08', 'Thông báo (kết quả giải quyết, hủy bỏ thủ tục về cư trú)', ct08Html, CT_CA.concat([F.txt('so', 'Số (…/TB)', () => ''), F.date('ngay', 'Ngày', kvHomNay), NK_F, F.txt('veViec', '(3) Về việc', () => '', true), F.area('noiDung', '5. Nội dung thông báo', () => ''), F.txt('thuTruong', 'Họ tên Thủ trưởng cơ quan', ch => T(ch.truongCA)), CT_CT]),
            'Mẫu CT08 — Thông tư 116/2026/TT-BCA (trang 31). Trường hợp hủy bỏ thủ tục phải gửi kèm Quyết định CT09.');
        ky('CT09', 'Quyết định hủy bỏ thủ tục về cư trú', ct09Html, CT_CA.concat([F.txt('so', 'Số', () => ''), F.txt('kyHieu', 'Ký hiệu (QĐ-…)', ch => T(ch.maCa) || ''), F.date('ngay', 'Ngày', kvHomNay), NK_F, F.txt('thuTuc', '(3) Tên thủ tục về cư trú bị hủy bỏ (VD: đăng ký thường trú)', () => '', true), F.txt('thamQuyen', '(4) Thủ trưởng cơ quan ra quyết định (VD: TRƯỞNG CÔNG AN PHƯỜNG …)', ch => 'Trưởng Công an ' + T(ch.tenPhuong), true),
            F.area('canCu', '(5) Căn cứ (mỗi dòng một văn bản)', () => 'Luật Cư trú ngày 13 tháng 11 năm 2020;\nThông tư số 116/2026/TT-BCA ngày 29 tháng 6 năm 2026 của Bộ trưởng Bộ Công an;'), F.txt('deNghi', '(6) Theo đề nghị của', () => '', true), F.area('lyDo', 'Lý do hủy bỏ', () => ''), F.txt('luu', 'Lưu', () => 'HS'), F.txt('thuTruong', 'Họ tên Thủ trưởng', ch => T(ch.truongCA)), CT_CT]),
            'Mẫu CT09 — Thông tư 116/2026/TT-BCA (trang 32–33).');
        ky('CT10', 'Phiếu xác minh thông tin về cư trú', ct10Html, CT_CA.concat([F.txt('kinhGui', '(3) Kính gửi — cơ quan nhận yêu cầu xác minh', () => '', true), NK_F, DT_F, F.chk('ghiTV', '16. Ghi thành viên trong hộ kèm theo', () => false), F.area('noiDung', '(4) Nội dung đề nghị xác minh', () => ''), F.date('hanTraLoi', 'Kết quả xin gửi về trước ngày', () => ''), F.txt('thuTruong', 'Họ tên Thủ trưởng cơ quan', ch => T(ch.truongCA)), CT_CT]),
            'Mẫu CT10 — Thông tư 116/2026/TT-BCA (trang 34–35). Ô ảnh 4x6 như bản gốc (dán ảnh khi in).', { co: 12 });
        ky('CT11', 'Phiếu trả lời xác minh thông tin về cư trú', ct11Html, CT_CA.concat([F.txt('kinhGui', '(3) Kính gửi — cơ quan yêu cầu xác minh', () => '', true), F.txt('cqYeuCau', 'Tên Công an yêu cầu xác minh', () => '', true), F.date('ngayPhieu', 'Ngày của Phiếu xác minh', () => ''), NK_F, DT_F, F.chk('ghiTV', '5. Ghi thành viên trong hộ kèm theo', () => false),
            F.area('ketQua', 'I. Kết quả xác minh', () => ''), F.area('kienNghi', 'II. Kiến nghị (nếu có)', () => ''), F.txt('thuTruong', 'Họ tên Thủ trưởng cơ quan', ch => T(ch.truongCA)), CT_CT]),
            'Mẫu CT11 — Thông tư 116/2026/TT-BCA (trang 36–37).');
        ky('CT12', 'Phiếu đề xuất phê duyệt hồ sơ', ct12Html, CT_CA.concat([F.txt('kinhGui', 'Kính gửi', ch => 'Trưởng Công an ' + T(ch.tenPhuong), true), NK_F, F.txt('maHoSo', 'Mã hồ sơ', () => ''), F.date('ngayNhan', 'Ngày nhận hồ sơ', kvHomNay), F.txt('gioNhan', 'Giờ nhận (hh:mm)', () => ''),
            F.area('thanhPhan', 'Thành phần hồ sơ — mỗi dòng: Tên giấy tờ; hình thức; ghi chú', () => ''), F.area('deXuat', 'Căn cứ hồ sơ và quy định của pháp luật, đề xuất', () => ''), F.txt('thuTruong', 'Họ tên Thủ trưởng cơ quan', ch => T(ch.truongCA)), CT_CT]),
            'Mẫu CT12 — Thông tư 116/2026/TT-BCA (trang 38–39). Cán bộ đề xuất lấy từ “Thông tin đơn vị & cán bộ”.');
        ky('CT14', 'Phiếu thông báo lưu trú', ct14Html, CT_CA.concat([NK_F, F.area('daiDien', '(3) Đại diện (tên cơ sở khám chữa bệnh, cơ sở lưu trú, phương tiện…)', () => ''), F.txt('diaChiLT', '(4) Địa chỉ lưu trú mặc định', () => '', true),
            F.area('dsLuuTru', 'II. Người lưu trú — mỗi dòng: Họ tên; ngày sinh; giới tính; số ĐDCN/hộ chiếu; địa chỉ lưu trú; thời gian lưu trú; lý do', () => '', 'Nguyễn Văn A; 01/01/1990; Nam; 092090000000; ; 29/11–01/12/2026; Thăm người thân', 4), CT_CT]),
            'Mẫu CT14 — Thông tư 116/2026/TT-BCA (trang 40). Người lưu trú quá 30 ngày phải đăng ký tạm trú (khoản 1 Điều 27 Luật Cư trú) — xem “Rà soát cư trú theo Luật”.');
        ky('TBDC', 'Thông báo phối hợp — đối tượng đi khỏi địa phương', tbdcHtml, CT_CA.concat([F.txt('so', 'Số', () => ''), F.txt('kyHieu', 'Ký hiệu (TB-…)', ch => 'TB-' + (T(ch.maCa) || 'CAP')), F.date('ngay', 'Ngày ký (để trống = để chấm)', () => ''),
            F.sel('doiTuongId', 'Đối tượng — chọn từ hồ sơ KV3', DT_OPTS, () => ''), F.dl('nhanKhau', 'hoặc chọn nhân khẩu trong địa bàn', kvDsNKOpts, 'Gõ họ tên…'),
            F.txt('trichYeu', 'Trích yếu', () => 'Về việc phối hợp trao đổi thông tin đối tượng di chuyển', true),
            F.area('kinhGui', 'Kính gửi (mỗi dòng một nơi)', () => 'Công an các xã, phường, đặc khu, đồn KCN trên toàn quốc.', '', 2), F.area('canCu', 'Đoạn căn cứ (tự đổi theo diện đối tượng — sửa được)', () => TBDC_CC['ma túy'], '', 4),
            F.txt('loaiQL', 'Đang quản lý … (VD: người sử dụng trái phép chất ma túy)', () => 'người sử dụng trái phép chất ma túy', true), F.date('tuNgayQL', 'Thời gian bắt đầu quản lý (để trống = theo hồ sơ KV3)', () => ''),
            F.date('tuNgayVang', 'Không có mặt tại địa phương từ ngày', () => ''), F.txt('noiOHienNay', 'Nơi ở hiện nay (để trống = không ghi dòng này)', () => '', true), F.chk('ghiChaMe', 'Ghi thêm họ tên cha, mẹ', () => false),
            F.area('tinhHinh', 'Câu tình hình (để trống = câu chuẩn “Quá trình quản lý và thu thập tài liệu xác định…”)', () => ''),
            F.txt('chucDanhLH', 'Chức danh người liên hệ', ch => 'Cán bộ tổ CSKV ' + (ctTenCQ({ xa: kvBoCongAn(ch.donVi) }) || ''), true), F.area('deNghi', 'Câu kết (để trống = “Kính đề nghị … quan tâm, phối hợp./.”)', () => ''),
            F.area('noiNhan', 'Nơi nhận (mỗi dòng)', () => '- Như trên;\n- Đ/c Trưởng Công an (thay báo cáo);\n- Lưu: VT, Hồ sơ quản lý.', '', 3), F.area('chucDanhKy', 'Quyền hạn, chức vụ người ký (mỗi dòng; VD: TRƯỞNG CÔNG AN, hoặc KT. TRƯỞNG CÔNG AN / PHÓ TRƯỞNG CÔNG AN)', () => 'TRƯỞNG CÔNG AN', '', 2), F.txt('nguoiKy', 'Cấp bậc, họ tên người ký (VD: Thượng tá Nguyễn Văn A)', () => '')]),
            'Thông báo theo Nghị định 30/2020/NĐ-CP (tên loại văn bản “THÔNG BÁO” + trích yếu; Kính gửi; nơi nhận; quyền hạn, chức vụ, cấp bậc, họ tên người ký), nội dung theo mẫu Thông báo phối hợp trao đổi thông tin đối tượng di chuyển. Tự điền họ tên, ngày sinh, giới tính, quốc tịch, dân tộc, tôn giáo, CCCD (ngày cấp, nơi cấp), quê quán, nơi ĐKTT, thời gian bắt đầu quản lý từ hồ sơ KV3 (ô trống lấy từ dữ liệu hộ); người liên hệ, số điện thoại lấy từ “Thông tin cán bộ” của người lập.',
            { co: 14, le: [2, 1.5, 2, 3], sauVe: () => { const s = document.getElementById('kvf_doiTuongId'); if (s) { s.addEventListener('change', window.tbdcDoiDien); window.tbdcDoiDien(); } } });
        shDangKy(DS, NK_F, CT_CT);
        nkdbDangKy(DS, NK_F, CT_CT);
        DS.push({ id: 'SoTT', ten: '📑 Sổ thủ tục cư trú (theo dõi hồ sơ, nhắc hạn)', laNut: 'ttMoSo()' }, { id: 'RaSoat', ten: '⚖️ Rà soát cư trú theo Luật', laNut: 'rsMo()' });
    }
    // Sau khi tải Word / In: ghi vào sổ giao nhận hồ sơ (để tra cứu lại) như các mẫu CT trước đây
    async function ctSauXuat(v, kieu, mau) {
        try {
            const { ho, d } = ctNguoi({ v, ch: cdCauHinh() });
            if (typeof ghiSoGiaoNhanHoSo === 'function' && /^CT/.test(mau.id)) await ghiSoGiaoNhanHoSo(mau.id + ' — ' + mau.ten, T(d.hoTen) || '', ho ? ho.id : '');
            if (v.ttId && window.ttGhiXuat) await window.ttGhiXuat(v.ttId, mau.id);
        } catch (e) { }
    }
    // Mở một mẫu CT, chọn sẵn công dân theo hộ/CCCD
    window.ctMo = async function (id, o) {
        o = Object.assign({}, o || {});
        if (!o.nhanKhau && (o.hoId || o.cccd)) {
            kvDsNKOpts();
            const k = Object.keys(kvNKMap).find(k => { const x = kvNKMap[k]; if (o.hoId && x.ho.id !== o.hoId) return false; if (o.cccd) return T(x.tv.cccd) === T(o.cccd); if (o.tvIdx != null) return (x.ho.thanhVien || []).indexOf(x.tv) === +o.tvIdx; if (o.hoTen) return T(x.tv.hoTen).toLowerCase() === T(o.hoTen).toLowerCase(); return /chủ hộ/i.test(T(x.tv.quanHe)); })
                || (o.hoId ? Object.keys(kvNKMap).find(k => kvNKMap[k].ho.id === o.hoId) : null);
            if (k) o.nhanKhau = k;
        }
        return window.kvMo(id, o);
    };
    // Thông báo di chuyển: căn cứ đổi theo diện đối tượng được chọn
    window.tbdcDoiDien = function () {
        const s = document.getElementById('kvf_doiTuongId'), cc = document.getElementById('kvf_canCu'), lq = document.getElementById('kvf_loaiQL'); if (!s || !cc) return;
        const d = (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).find(x => x.id === s.value); if (!d) return;
        const mt = tbdcLaMaTuy(d), cu = T(cc.value);
        if (!cu || cu === TBDC_CC['ma túy'] || cu === TBDC_CC['']) cc.value = mt ? TBDC_CC['ma túy'] : TBDC_CC[''];
        if (lq && (!T(lq.value) || /^(đối tượng|người sử dụng trái phép chất ma túy)$/.test(T(lq.value)) || /^đối tượng /.test(T(lq.value)))) lq.value = mt ? 'người sử dụng trái phép chất ma túy' : 'đối tượng ' + (T(d.dienChiTiet) || T(d.dienDoiTuong) || '').toLowerCase();
    };

    // ===================== SỔ THỦ TỤC CƯ TRÚ (theo dõi từng hồ sơ: tiếp nhận → giải quyết → trả kết quả) =====================
    // Mỗi thủ tục là một bản ghi (collection "thu_tuc_cu_tru", phân quyền theo phường/khu vực/Ô như hộ khẩu; máy chủ chưa mở quyền
    // thì tạm lưu trên máy). Từ bản ghi in CT04 → CT12 → CT08/CT06/CT09, nhắc hạn giải quyết, và tự cộng vào CT13 mục IV, V.
    const TT_LOAI = [
        { k: 'dktt', ten: 'Đăng ký thường trú', han: 7, cc: 'Điều 22 Luật Cư trú', ct: 'IV' },
        { k: 'tach', ten: 'Tách hộ', han: 5, cc: 'Điều 25 Luật Cư trú' },
        { k: 'xtt', ten: 'Xóa đăng ký thường trú', han: 1, cc: 'Điều 24 Luật Cư trú' },
        { k: 'dktamtru', ten: 'Đăng ký tạm trú', han: 3, cc: 'Điều 28 Luật Cư trú' },
        { k: 'giahan', ten: 'Gia hạn tạm trú', han: 3, cc: 'Điều 28 Luật Cư trú' },
        { k: 'xtamtru', ten: 'Xóa đăng ký tạm trú', han: 1, cc: 'Điều 29 Luật Cư trú' },
        { k: 'dieuchinh', ten: 'Điều chỉnh thông tin trong CSDL về cư trú', han: 3, cc: 'Điều 26 Luật Cư trú' },
        { k: 'xacnhan', ten: 'Xác nhận thông tin về cư trú', han: 0.5, cc: 'TT 116/2026/TT-BCA (½ ngày làm việc nếu thông tin có trong CSDL; 03 ngày nếu phải xác minh)' },
        { k: 'khaibao', ten: 'Khai báo thông tin về cư trú', han: 3, cc: 'Điều 19 Luật Cư trú' },
        { k: 'tamvang', ten: 'Khai báo tạm vắng', han: 1, cc: 'Điều 31 Luật Cư trú' },
        { k: 'luutru', ten: 'Tiếp nhận thông báo lưu trú', han: 0, cc: 'Điều 30 Luật Cư trú' },
        { k: 'xuly', ten: 'Xử lý vi phạm về cư trú', han: 0, cc: 'Nghị định xử phạt vi phạm hành chính hiện hành' }
    ];
    const TT_TP = {   // thành phần hồ sơ gợi ý (sửa được)
        dktt: 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính\nGiấy tờ, tài liệu chứng minh chỗ ở hợp pháp; Bản sao',
        tach: 'Tờ khai thay đổi thông tin cư trú (CT01) có ý kiến đồng ý của chủ hộ, chủ sở hữu chỗ ở hợp pháp; Bản chính',
        xtt: 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính\nGiấy tờ, tài liệu chứng minh thuộc trường hợp xóa đăng ký thường trú; Bản sao',
        dktamtru: 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính\nGiấy tờ, tài liệu chứng minh chỗ ở hợp pháp; Bản sao',
        giahan: 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính',
        xtamtru: 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính\nGiấy tờ, tài liệu chứng minh thuộc trường hợp xóa đăng ký tạm trú; Bản sao',
        dieuchinh: 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính\nGiấy tờ, tài liệu chứng minh việc điều chỉnh thông tin; Bản sao',
        xacnhan: 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính', khaibao: 'Tờ khai thay đổi thông tin cư trú (CT01); Bản chính', tamvang: 'Phiếu khai báo tạm vắng (CT03); Bản chính', luutru: '', xuly: ''
    };
    const TT_NGUON = [['', '(không rõ)'], ['ngoai', 'Ngoài tỉnh đến'], ['tinh', 'Ngoài xã trong tỉnh đến'], ['xa', 'Trong xã'], ['moisinh', 'Mới sinh'], ['nuocngoai', 'Định cư ở nước ngoài về']];
    const TT_XOA_TT = [['', '(chưa chọn)'], ['chet', 'Chết, mất tích'], ['vang', 'Vắng mặt từ 12 tháng trở lên'], ['huybo', 'Hủy bỏ đăng ký'], ['nuocngoai', 'Ra nước ngoài định cư'], ['quoctich', 'Thôi, hủy, tước quốc tịch'], ['khongcho', 'Không còn chỗ ở hợp pháp'], ['khac', 'Trường hợp khác']];
    const TT_XOA_TAM = [['', '(chưa chọn)'], ['chet', 'Chết, mất tích'], ['vang', 'Vắng mặt từ 6 tháng trở lên'], ['huybo', 'Hủy bỏ đăng ký'], ['dktt', 'Đã được đăng ký thường trú tại chính nơi tạm trú'], ['quoctich', 'Thôi, hủy, tước quốc tịch'], ['khongcho', 'Không còn chỗ ở hợp pháp'], ['khac', 'Trường hợp khác']];
    const TT_DC = [['', '(chưa chọn)'], ['chuho', 'Thay đổi chủ hộ'], ['hotich', 'Thay đổi thông tin về hộ tịch'], ['diagioi', 'Thay đổi địa chỉ do điều chỉnh địa giới hành chính'], ['khac', 'Khác']];
    const TT_COSO = [['hgd', 'Hộ gia đình'], ['cb', 'Cơ sở chữa bệnh'], ['dl', 'Cơ sở lưu trú du lịch'], ['khac', 'Cơ sở lưu trú khác']];
    const TT_XL = [['', '(chưa chọn)'], ['canhcao', 'Cảnh cáo'], ['phattien', 'Phạt tiền'], ['huybo_tt', 'Hủy bỏ đăng ký thường trú'], ['huybo_tamtru', 'Hủy bỏ đăng ký tạm trú']];
    const TT_TRANG_THAI = ['Đang giải quyết', 'Đã giải quyết', 'Không giải quyết', 'Đã hủy bỏ'];
    const ttLoai = k => TT_LOAI.find(x => x.k === k) || { k, ten: k, han: 0, cc: '' };
    const TT_LOCAL = 'thuTucCuTruV1';
    const ttCS = { ds: [], tai: false, mayChu: false, loi: '' };
    // ---- ngày làm việc (bỏ Thứ Bảy, Chủ Nhật) ----
    function ttCongNgayLV(iso, n, gio) {
        const d = kvDate(iso) || new Date(); let x = new Date(d.getFullYear(), d.getMonth(), d.getDate());
        if (!n) return kvISO(x);
        if (n < 1) { const g = ctGio(gio).g; if (g && +g >= 12) n = 1; else { while (x.getDay() === 0 || x.getDay() === 6) x.setDate(x.getDate() + 1); return kvISO(x); } }
        let con = Math.round(n); while (con > 0) { x.setDate(x.getDate() + 1); if (x.getDay() !== 0 && x.getDay() !== 6) con--; }
        return kvISO(x);
    }
    const ttHomNay = () => kvISO(new Date());
    function ttTinhTrang(r) {
        if (r.trangThai && r.trangThai !== 'Đang giải quyết') return { t: r.trangThai, mau: r.trangThai === 'Đã giải quyết' ? '#16a34a' : '#64748b' };
        if (!r.hanTra) return { t: 'Đang giải quyết', mau: '#0ea5e9' };
        const h = ttHomNay(); return r.hanTra < h ? { t: 'QUÁ HẠN (' + kvNgay(r.hanTra) + ')', mau: '#dc2626', qua: true } : r.hanTra === h ? { t: 'Đến hạn hôm nay', mau: '#f59e0b', den: true } : { t: 'Hạn ' + kvNgay(r.hanTra), mau: '#0ea5e9' };
    }
    const ttCoMayChu = () => typeof CHE_DO_FIREBASE !== 'undefined' && CHE_DO_FIREBASE && typeof dbFirestore !== 'undefined' && dbFirestore;
    const ttDocMay = () => { try { return (JSON.parse(localStorage.getItem(TT_LOCAL) || '[]') || []).filter(x => !x.phuong || typeof khuVucHienTai === 'undefined' || x.phuong === khuVucHienTai); } catch (e) { return []; } };
    async function ttTaiDs(lamMoi) {
        if (ttCS.tai && (!lamMoi || (lamMoi !== 2 && Date.now() - (ttCS.luc || 0) < 120000))) return ttCS.ds;   // (v2026.12.29) dùng lại trong 2 phút; 2 = bắt buộc tải lại
        ttCS.luc = Date.now();
        ttCS.loi = ''; let ds = [];
        if (ttCoMayChu()) {
            try {
                const snap = await apDungPhamViCSKV(dbFirestore.collection('thu_tuc_cu_tru').where('phuong', '==', khuVucHienTai)).get(); ds = snap.docs.map(d => Object.assign({ id: d.id }, d.data())); ttCS.mayChu = true;
                ds = ds.concat(await ttChuyenLenMayChu());
            }
            catch (e) { ttCS.mayChu = false; ttCS.chan = true; ttCS.loi = (e && e.code === 'permission-denied') ? '🔒 Máy chủ chưa mở quyền "thu_tuc_cu_tru" — Admin cần đăng phần Rules v2.5. Để bảo mật, phần mềm KHÔNG lưu hồ sơ công dân xuống máy khi đang dùng máy chủ, nên tạm thời chưa ghi được sổ.' : '🔒 Chưa kết nối được máy chủ — chưa ghi được sổ (không lưu dữ liệu công dân xuống máy).'; ds = []; }
        } else { ttCS.mayChu = false; ttCS.chan = false; ds = ttDocMay(); }
        ttCS.ds = ds.sort((a, b) => String(b.ngayNhan || '').localeCompare(String(a.ngayNhan || ''))); ttCS.tai = true; return ttCS.ds;
    }
    // Bản ghi đã tạo trên máy (khi chưa có quyền máy chủ ở bản trước) → đưa lên máy chủ rồi xóa khỏi máy
    async function ttChuyenLenMayChu() {
        let all = []; try { all = JSON.parse(localStorage.getItem(TT_LOCAL) || '[]') || []; } catch (e) { }
        if (!all.length) return [];
        const len = [], con = [];
        for (const r of all) {
            if (r.phuong && typeof khuVucHienTai !== 'undefined' && r.phuong !== khuVucHienTai) { con.push(r); continue; }
            try { const { id, ...du } = r; du.capNhatBoi = ((currentUser && currentUser.email) || '').toLowerCase(); du.nguoiTao = du.capNhatBoi; du.capNhatLuc = new Date().toISOString(); Object.keys(du).forEach(k => { if (du[k] === undefined) delete du[k]; }); const ref = await dbFirestore.collection('thu_tuc_cu_tru').add(du); len.push(Object.assign({ id: ref.id }, du)); } catch (e) { con.push(r); }
        }
        try { if (con.length) localStorage.setItem(TT_LOCAL, JSON.stringify(con)); else localStorage.removeItem(TT_LOCAL); } catch (e) { }
        return len;
    }
    async function ttLuu(r) {
        if (ttCS.chan) throw new Error('Máy chủ chưa mở quyền ghi Sổ thủ tục cư trú (Admin đăng Rules v2.5). Không lưu xuống máy để bảo mật dữ liệu công dân.');
        const ho = r.hoId ? (typeof danhSachHoGiaDinh !== 'undefined' ? danhSachHoGiaDinh : []).find(h => h.id === r.hoId) : null;
        r.phuong = typeof khuVucHienTai !== 'undefined' ? khuVucHienTai : ''; if (typeof dongDauKhuVucO === 'function') dongDauKhuVucO(r, ho);
        r.capNhatBoi = ((typeof currentUser !== 'undefined' && currentUser && currentUser.email) || '').toLowerCase(); r.capNhatLuc = new Date().toISOString();
        if (!r.nguoiTao) { r.nguoiTao = r.capNhatBoi; r.ngayTao = r.capNhatLuc; }
        const { id, ...du } = r; Object.keys(du).forEach(k => { if (du[k] === undefined) delete du[k]; });
        if (ttCS.mayChu && ttCoMayChu()) {
            if (id && !/^local-/.test(id)) await dbFirestore.collection('thu_tuc_cu_tru').doc(id).set(du);
            else { const ref = await dbFirestore.collection('thu_tuc_cu_tru').add(du); r.id = ref.id; }
        } else {
            let all = []; try { all = JSON.parse(localStorage.getItem(TT_LOCAL) || '[]') || []; } catch (e) { }
            if (!id) r.id = 'local-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6);
            all = all.filter(x => x.id !== r.id); all.push(r); localStorage.setItem(TT_LOCAL, JSON.stringify(all.slice(-3000)));
        }
        const i = ttCS.ds.findIndex(x => x.id === r.id); if (i >= 0) ttCS.ds[i] = r; else ttCS.ds.unshift(r);
        try { if (typeof ghiNhatKy === 'function') ghiNhatKy('Sổ thủ tục cư trú: ' + ttLoai(r.loai).ten + ' — ' + (r.trangThai || ''), (r.hoTen || '') + (r.maHoSo ? ' (' + r.maHoSo + ')' : '')); } catch (e) { }
        try { if (typeof window.kvCapNhatViec === 'function') window.kvCapNhatViec(); } catch (e) { }
        return r;
    }
    async function ttXoa(id) {
        if (ttCS.mayChu && ttCoMayChu() && !/^local-/.test(id)) await dbFirestore.collection('thu_tuc_cu_tru').doc(id).delete();
        else { let all = []; try { all = JSON.parse(localStorage.getItem(TT_LOCAL) || '[]') || []; } catch (e) { } localStorage.setItem(TT_LOCAL, JSON.stringify(all.filter(x => x.id !== id))); }
        ttCS.ds = ttCS.ds.filter(x => x.id !== id);
    }
    window.ttGhiXuat = async function (id, ma) { const r = ttCS.ds.find(x => x.id === id); if (!r) return; r.daXuat = Object.assign({}, r.daXuat || {}, { [ma]: new Date().toISOString() }); try { await ttLuu(r); } catch (e) { } };
    // Đếm hồ sơ đến hạn / quá hạn (cho băng "Việc cần làm hôm nay")
    window.ttDemHan = function () { let den = 0, qua = 0; (ttCS.ds || []).forEach(r => { const s = ttTinhTrang(r); if (s.qua) qua++; else if (s.den) den++; }); return { den, qua }; };
    window.ttTaiNen = function () { if (!ttCS.tai) ttTaiDs(true).then(() => { try { if (typeof window.kvCapNhatViec === 'function') window.kvCapNhatViec(); } catch (e) { } }).catch(() => { }); };

    // ---- cộng vào CT13 (IV, V) theo hồ sơ "Đã giải quyết" trong kỳ (lấy giá trị lớn hơn giữa sổ thủ tục và số liệu suy ra từ hộ) ----
    function ttCongCT13(R, ds, tu, den) {
        const IV = {}, V = {}, c = (o, k, n) => { o[k] = (o[k] || 0) + (n == null ? 1 : n); };
        (ds || []).filter(r => r.trangThai === 'Đã giải quyết' && kvTrongKy(r.ngayXong || r.ngayNhan, tu, den)).forEach(r => {
            const nk = Math.max(1, parseInt(r.soNK, 10) || 1), ho = r.hoMoi ? 1 : 0, ng = r.nguon || '';
            switch (r.loai) {
                case 'dktt': c(IV, 1, ho); c(IV, 2, nk); if (ng === 'moisinh') c(IV, 3, nk); if (ng === 'ngoai') { c(IV, 4, ho); c(IV, 5, nk); } if (ng === 'tinh') { c(IV, 8, ho); c(IV, 9, nk); } if (ng === 'xa') { c(IV, 10, ho); c(IV, 11, nk); } if (ng === 'nuocngoai') c(IV, 12, nk); break;
                case 'tach': c(IV, 13); c(IV, 14, nk); break;
                case 'xtt': c(IV, 15, ho); c(IV, 16, nk); { const m = { chet: 17, vang: 18, huybo: 19, nuocngoai: 20, quoctich: 21, khongcho: 22 }[r.lyDoXoa]; if (m) c(IV, m, nk); } break;
                case 'dktamtru': c(IV, 23, ho); c(IV, 24, nk); if (ng === 'ngoai') { c(IV, 25, ho); c(IV, 26, nk); } if (ng === 'xa') { c(IV, 29, ho); c(IV, 30, nk); } break;
                case 'xtamtru': c(IV, 31, ho); c(IV, 32, nk); { const m = { chet: 33, vang: 34, huybo: 35, dktt: 36, quoctich: 37, khongcho: 38 }[r.lyDoXoa]; if (m) c(IV, m, nk); } break;
                case 'giahan': c(IV, 39); c(IV, 40, nk); break;
                case 'luutru': c(IV, 41, nk); c(IV, { hgd: 42, cb: 43, dl: 44, khac: 45 }[r.loaiCoSo || 'hgd'], nk); break;
                case 'khaibao': c(IV, 46, ho); c(IV, 47, nk); break;
                case 'dieuchinh': c(IV, 48, ho); c(IV, 49, nk); { const m = { chuho: 50, hotich: 51, diagioi: 52 }[r.loaiDC]; if (m) c(IV, m); } break;
                case 'xacnhan': c(IV, 53); c(IV, r.phamViXN === 'khac' ? 55 : 54); break;
                case 'xuly': c(V, 6); if (r.hinhThucXL === 'canhcao') c(V, 7); if (r.hinhThucXL === 'phattien') { c(V, 8); c(V, 9, parseInt(String(r.soTien || '0').replace(/\D/g, ''), 10) || 0); } if (r.hinhThucXL === 'huybo_tt') c(V, 10); if (r.hinhThucXL === 'huybo_tamtru') c(V, 11); break;
            }
        });
        Object.keys(IV).forEach(k => { R.IV[k] = Math.max(R.IV[k] || 0, IV[k]); });
        Object.keys(V).forEach(k => { R.V[k] = Math.max(R.V[k] || 0, V[k]); });
        return R;
    }

    // ---- hộp thoại Sổ thủ tục ----
    const ttE = id => document.getElementById(id);
    function ttTaoModal() {
        if (ttE('ttModal')) return;
        const d = document.createElement('div'); d.id = 'ttModal'; d.className = 'fixed inset-0 bg-black/85 hidden flex items-center justify-center p-2 z-[73]';
        const C = 'bg-gray-900 border border-gray-700 rounded px-2 py-1 text-white text-xs';
        d.innerHTML = `<div class="glass-card w-full max-w-7xl rounded-xl shadow-2xl p-3 text-sm flex flex-col" style="max-height:96vh">
  <div class="flex justify-between items-center border-b border-gray-700 pb-2 mb-2"><h3 class="font-bold">📑 Sổ thủ tục cư trú <span id="ttDem" class="text-xs font-normal text-gray-400"></span></h3><button onclick="ttDong()" class="text-gray-300 hover:text-white font-bold text-xl">&times;</button></div>
  <p id="ttLoi" class="text-[11px] text-amber-300 mb-1"></p>
  <details id="ttKhungMoi" class="mb-2 border border-gray-700 rounded p-2"><summary class="cursor-pointer font-bold text-emerald-300">➕ Tiếp nhận / ghi một thủ tục</summary>
   <input type="hidden" id="tt_id">
   <div class="grid gap-1.5 mt-2" style="grid-template-columns:repeat(auto-fill,minmax(210px,1fr))">
    <label class="text-xs">Thủ tục<select id="tt_loai" class="${C} w-full" onchange="ttDoiLoai()">${TT_LOAI.map(x => `<option value="${x.k}">${E(x.ten)}</option>`).join('')}</select></label>
    <label class="text-xs" style="grid-column:span 2">Công dân (gõ tên để tìm trong địa bàn)<input id="tt_nk" list="tt_nkDs" class="${C} w-full" autocomplete="off" onchange="ttChonNK()"><datalist id="tt_nkDs"></datalist></label>
    <label class="text-xs">Họ tên (nếu ngoài địa bàn)<input id="tt_hoTen" class="${C} w-full"></label>
    <label class="text-xs">Số ĐDCN<input id="tt_cccd" class="${C} w-full" autocomplete="off"></label>
    <label class="text-xs">Mã hồ sơ<input id="tt_maHoSo" class="${C} w-full"></label>
    <label class="text-xs">Ngày nhận<input type="date" id="tt_ngayNhan" class="${C} w-full" onchange="ttTinhHan()"></label>
    <label class="text-xs">Giờ nhận<input id="tt_gioNhan" class="${C} w-full" placeholder="hh:mm" onchange="ttTinhHan()"></label>
    <label class="text-xs">Hạn trả kết quả <span id="tt_ccHan" class="text-gray-500"></span><input type="date" id="tt_hanTra" class="${C} w-full"></label>
    <label class="text-xs">Số nhân khẩu<input type="number" min="1" id="tt_soNK" class="${C} w-full" value="1"></label>
    <label class="text-xs tt-f tt-dktt tt-dktamtru tt-xtt tt-xtamtru tt-khaibao tt-dieuchinh"><input type="checkbox" id="tt_hoMoi"> Cả hộ (tính 1 hộ)</label>
    <label class="text-xs tt-f tt-dktt tt-dktamtru">Nơi đến<select id="tt_nguon" class="${C} w-full">${TT_NGUON.map(([k, t]) => `<option value="${k}">${t}</option>`).join('')}</select></label>
    <label class="text-xs tt-f tt-xtt">Trường hợp xóa<select id="tt_lyDoXoaTT" class="${C} w-full">${TT_XOA_TT.map(([k, t]) => `<option value="${k}">${t}</option>`).join('')}</select></label>
    <label class="text-xs tt-f tt-xtamtru">Trường hợp xóa<select id="tt_lyDoXoaTam" class="${C} w-full">${TT_XOA_TAM.map(([k, t]) => `<option value="${k}">${t}</option>`).join('')}</select></label>
    <label class="text-xs tt-f tt-dieuchinh">Loại điều chỉnh<select id="tt_loaiDC" class="${C} w-full">${TT_DC.map(([k, t]) => `<option value="${k}">${t}</option>`).join('')}</select></label>
    <label class="text-xs tt-f tt-xacnhan">Phạm vi<select id="tt_phamViXN" class="${C} w-full"><option value="tren">NK thường trú trên địa bàn</option><option value="khac">NK thường trú khác địa bàn</option></select></label>
    <label class="text-xs tt-f tt-xacnhan"><input type="checkbox" id="tt_xacMinh" onchange="ttTinhHan()"> Phải xác minh (03 ngày)</label>
    <label class="text-xs tt-f tt-luutru">Nơi lưu trú<select id="tt_loaiCoSo" class="${C} w-full">${TT_COSO.map(([k, t]) => `<option value="${k}">${t}</option>`).join('')}</select></label>
    <label class="text-xs tt-f tt-xuly">Hình thức xử lý<select id="tt_hinhThucXL" class="${C} w-full">${TT_XL.map(([k, t]) => `<option value="${k}">${t}</option>`).join('')}</select></label>
    <label class="text-xs tt-f tt-xuly">Số tiền phạt (đồng)<input id="tt_soTien" class="${C} w-full"></label>
    <label class="text-xs" style="grid-column:1/-1">Nội dung đề nghị / nội dung vụ việc<textarea id="tt_noiDung" rows="2" class="${C} w-full"></textarea></label>
    <label class="text-xs" style="grid-column:1/-1">Thành phần hồ sơ (mỗi dòng: Tên giấy tờ; hình thức; ghi chú)<textarea id="tt_thanhPhan" rows="2" class="${C} w-full"></textarea></label>
   </div>
   <div class="flex gap-2 mt-2"><button onclick="ttLuuForm()" class="btn-chinh px-3 py-1.5 rounded font-bold text-xs">💾 Lưu vào sổ</button><button onclick="ttLuuForm(true)" class="btn-phu px-3 py-1.5 rounded font-bold text-xs">💾 Lưu & in Phiếu tiếp nhận CT04</button><button onclick="ttXoaForm()" class="bg-gray-700 px-3 py-1.5 rounded text-xs">Làm mới</button></div>
  </details>
  <div class="flex flex-wrap gap-2 items-center mb-1 text-xs">
    <select id="ttLocLoai" class="${C}" onchange="ttVe()"><option value="">Tất cả thủ tục</option>${TT_LOAI.map(x => `<option value="${x.k}">${E(x.ten)}</option>`).join('')}</select>
    <select id="ttLocTT" class="${C}" onchange="ttVe()"><option value="">Mọi trạng thái</option><option value="dang">Đang giải quyết</option><option value="han">Đến hạn / quá hạn</option>${TT_TRANG_THAI.slice(1).map(x => `<option>${x}</option>`).join('')}</select>
    <input type="month" id="ttLocThang" class="${C}" onchange="ttVe()" title="Lọc theo tháng nhận">
    <input id="ttTim" class="${C}" placeholder="Tìm tên, mã hồ sơ…" oninput="ttVe()">
    <button onclick="ttXuatExcel()" class="btn-phu px-2 py-1 rounded font-bold ml-auto">📊 Xuất Excel</button>
    <button onclick="kvMo('CT13')" class="bg-indigo-800 hover:bg-indigo-700 px-2 py-1 rounded font-bold">📊 CT13 (tự cộng mục IV, V)</button>
  </div>
  <div id="ttDs" class="overflow-auto flex-1" style="min-height:200px"></div></div>`;
        document.body.appendChild(d);
    }
    window.ttDong = () => { const m = ttE('ttModal'); if (m) m.classList.add('hidden'); };
    window.ttDoiLoai = function () {
        const k = ttE('tt_loai').value; document.querySelectorAll('#ttModal .tt-f').forEach(e => e.style.display = e.classList.contains('tt-' + k) ? '' : 'none');
        const tp = ttE('tt_thanhPhan'); if (tp && (!T(tp.value) || Object.values(TT_TP).includes(T(tp.value)))) tp.value = TT_TP[k] || '';
        ttTinhHan();
    };
    window.ttTinhHan = function () { const L = ttLoai(ttE('tt_loai').value); let n = L.han; if (L.k === 'xacnhan' && ttE('tt_xacMinh').checked) n = 3; ttE('tt_ccHan').textContent = n ? '(' + (n < 1 ? '½' : n) + ' ngày làm việc — ' + L.cc + ')' : ''; ttE('tt_hanTra').value = n ? ttCongNgayLV(ttE('tt_ngayNhan').value || ttHomNay(), n, ttE('tt_gioNhan').value) : ''; };
    let ttNKMap = {};
    window.ttChonNK = function () { const x = kvNKMap[T(ttE('tt_nk').value)]; if (!x) return; ttE('tt_hoTen').value = T(x.tv.hoTen); ttE('tt_cccd').value = T(x.tv.cccd); };
    window.ttXoaForm = function () {
        ['tt_id', 'tt_nk', 'tt_hoTen', 'tt_cccd', 'tt_maHoSo', 'tt_noiDung', 'tt_soTien'].forEach(k => { ttE(k).value = ''; }); ttE('tt_soNK').value = '1'; ttE('tt_hoMoi').checked = false; ttE('tt_xacMinh').checked = false;
        ttE('tt_ngayNhan').value = ttHomNay(); const d = new Date(); ttE('tt_gioNhan').value = p2(d.getHours()) + ':' + p2(d.getMinutes()); ttE('tt_thanhPhan').value = ''; ttDoiLoai();
    };
    window.ttLuuForm = async function (inCT04) {
        const id = ttE('tt_id').value, cu = id ? (ttCS.ds.find(x => x.id === id) || {}) : {}, x = kvNKMap[T(ttE('tt_nk').value)];
        const loai = ttE('tt_loai').value, hoTen = T(ttE('tt_hoTen').value) || (x ? T(x.tv.hoTen) : '');
        if (!hoTen) return alert('Nhập hoặc chọn công dân.');
        const r = Object.assign({}, cu, {
            loai, hoTen, cccd: T(ttE('tt_cccd').value) || (x ? T(x.tv.cccd) : ''), hoId: x ? x.ho.id : (cu.hoId || ''), diaChi: x ? T(x.ho.diaChi) : (cu.diaChi || ''), ngaySinh: x ? T(x.tv.ngaySinh) : (cu.ngaySinh || ''), gioiTinh: x ? T(x.tv.gioiTinh) : (cu.gioiTinh || ''),
            maHoSo: T(ttE('tt_maHoSo').value), ngayNhan: ttE('tt_ngayNhan').value, gioNhan: T(ttE('tt_gioNhan').value), hanTra: ttE('tt_hanTra').value, soNK: parseInt(ttE('tt_soNK').value, 10) || 1, hoMoi: ttE('tt_hoMoi').checked,
            nguon: ttE('tt_nguon').value, lyDoXoa: loai === 'xtt' ? ttE('tt_lyDoXoaTT').value : loai === 'xtamtru' ? ttE('tt_lyDoXoaTam').value : '', loaiDC: ttE('tt_loaiDC').value, phamViXN: ttE('tt_phamViXN').value, xacMinh: ttE('tt_xacMinh').checked,
            loaiCoSo: ttE('tt_loaiCoSo').value, hinhThucXL: ttE('tt_hinhThucXL').value, soTien: T(ttE('tt_soTien').value), noiDung: T(ttE('tt_noiDung').value), thanhPhan: String(ttE('tt_thanhPhan').value || '').trim(),
            trangThai: cu.trangThai || ((loai === 'luutru' || loai === 'xuly') ? 'Đã giải quyết' : 'Đang giải quyết'), ngayXong: cu.ngayXong || ((loai === 'luutru' || loai === 'xuly') ? ttE('tt_ngayNhan').value : '')
        });
        if (!r.id) delete r.id;
        try { await ttLuu(r); } catch (e) { return alert('❌ Không lưu được: ' + (e.message || e.code)); }
        ttXoaForm(); ttVe();
        if (inCT04) ttIn(r.id, 'CT04');
    };
    window.ttSua = function (id) {
        const r = ttCS.ds.find(x => x.id === id); if (!r) return; ttE('ttKhungMoi').open = true;
        ttE('tt_id').value = r.id; ttE('tt_loai').value = r.loai; ttE('tt_nk').value = ''; ttE('tt_hoTen').value = r.hoTen || ''; ttE('tt_cccd').value = r.cccd || ''; ttE('tt_maHoSo').value = r.maHoSo || '';
        ttE('tt_ngayNhan').value = r.ngayNhan || ''; ttE('tt_gioNhan').value = r.gioNhan || ''; ttE('tt_soNK').value = r.soNK || 1; ttE('tt_hoMoi').checked = !!r.hoMoi; ttE('tt_nguon').value = r.nguon || '';
        ttE('tt_lyDoXoaTT').value = r.loai === 'xtt' ? (r.lyDoXoa || '') : ''; ttE('tt_lyDoXoaTam').value = r.loai === 'xtamtru' ? (r.lyDoXoa || '') : ''; ttE('tt_loaiDC').value = r.loaiDC || ''; ttE('tt_phamViXN').value = r.phamViXN || 'tren'; ttE('tt_xacMinh').checked = !!r.xacMinh;
        ttE('tt_loaiCoSo').value = r.loaiCoSo || 'hgd'; ttE('tt_hinhThucXL').value = r.hinhThucXL || ''; ttE('tt_soTien').value = r.soTien || ''; ttE('tt_noiDung').value = r.noiDung || ''; ttE('tt_thanhPhan').value = r.thanhPhan || '';
        ttDoiLoai(); ttE('tt_hanTra').value = r.hanTra || ''; ttE('ttKhungMoi').scrollIntoView({ behavior: 'smooth' });
    };
    window.ttDoiTT = async function (id, tt) {
        const r = ttCS.ds.find(x => x.id === id); if (!r) return;
        if (tt === 'Không giải quyết') { const ly = prompt('Lý do không tiếp nhận, giải quyết (ghi vào Phiếu CT06):', r.lyDoTuChoi || ''); if (ly === null) return; r.lyDoTuChoi = ly; }
        if (tt === 'Đã giải quyết') { const kq = prompt('Kết quả giải quyết (ghi vào Thông báo CT08, để trống nếu không cần):', r.ketQua || ''); if (kq === null) return; r.ketQua = kq; }
        r.trangThai = tt; r.ngayXong = tt === 'Đang giải quyết' ? '' : ttHomNay();
        try { await ttLuu(r); } catch (e) { return alert('❌ ' + (e.message || e.code)); } ttVe();
        if (tt === 'Đã giải quyết' && ['giahan', 'tach', 'xtt', 'xtamtru', 'dktt', 'dktamtru', 'dieuchinh'].includes(r.loai) && confirm('Cập nhật dữ liệu hộ/nhân khẩu cho thủ tục này ngay bây giờ?')) ttCapNhatDL(id);
    };
    window.ttXoaBG = async function (id) { if (!confirm('Xóa bản ghi này khỏi Sổ thủ tục?')) return; try { await ttXoa(id); } catch (e) { return alert('❌ ' + (e.message || e.code)); } ttVe(); };
    function ttMoHo(hoId) { const idx = (typeof danhSachHoGiaDinh !== 'undefined' ? danhSachHoGiaDinh : []).findIndex(h => h.id === hoId); if (idx < 0) { alert('Không tìm thấy hộ trong dữ liệu đang xem.'); return false; } ttDong(); xemChiTiet(idx); return true; }
    window.ttMoHo = ttMoHo;
    // Mở đúng công cụ cập nhật dữ liệu thật của phần mềm cho từng thủ tục
    window.ttCapNhatDL = function (id) {
        const r = ttCS.ds.find(x => x.id === id); if (!r) return;
        if (r.loai === 'xtt') { ttDong(); if (typeof moSoXoaDK === 'function') return moSoXoaDK(); }
        if (!r.hoId) return alert('Bản ghi chưa gắn với hộ trong địa bàn — mở hồ sơ hộ để cập nhật bằng tay.');
        if (!ttMoHo(r.hoId)) return;
        setTimeout(() => {
            if (r.loai === 'giahan' && typeof moModalGiaHanTamTru === 'function') moModalGiaHanTamTru();
            else if (r.loai === 'tach' && typeof moModalTachHo === 'function') moModalTachHo();
            else alert('Đã mở hồ sơ hộ — cập nhật nhân khẩu/trạng thái cho thủ tục “' + ttLoai(r.loai).ten + '” rồi bấm Lưu.');
        }, 300);
    };
    // In mẫu CT từ bản ghi
    window.ttIn = function (id, ma) {
        const r = ttCS.ds.find(x => x.id === id); if (!r) return; const L = ttLoai(r.loai);
        const o = { ttId: r.id, hoId: r.hoId, cccd: r.cccd, hoTen: r.hoTen, maHoSo: r.maHoSo, ngayNhan: r.ngayNhan, gioNhan: r.gioNhan, ngayTra: r.hanTra, thanhPhan: r.thanhPhan, noiDung: r.noiDung || L.ten + (r.diaChi ? ' tại ' + r.diaChi : ''), thuTuc: L.ten };
        if (ma === 'CT08') { o.veViec = 'Kết quả giải quyết thủ tục ' + L.ten.toLowerCase(); o.noiDung = r.ketQua || ('Hồ sơ ' + L.ten.toLowerCase() + (r.maHoSo ? ' (mã hồ sơ ' + r.maHoSo + ')' : '') + ' đã được giải quyết ngày ' + kvNgay(r.ngayXong || ttHomNay()) + '.'); }
        if (ma === 'CT06') o.lyDo = r.lyDoTuChoi || '';
        if (ma === 'CT09') { o.thuTuc = L.ten.toLowerCase(); o.lyDo = r.lyDoTuChoi || ''; }
        if (ma === 'CT12') o.deXuat = 'Phê duyệt ' + L.ten.toLowerCase() + ' đối với trường hợp trên.';
        if (ma === 'CT03') o.lyDo = r.noiDung || '';
        ttDong(); window.ctMo(ma, o);
    };
    const ttMaCT = r => ({ dktt: ['CT01', 'CT04', 'CT12', 'CT08', 'CT06'], tach: ['CT01', 'CT04', 'CT12', 'CT08', 'CT06'], xtt: ['CT01', 'CT04', 'CT12', 'CT08', 'CT06'], dktamtru: ['CT01', 'CT04', 'CT12', 'CT08', 'CT06'], giahan: ['CT01', 'CT04', 'CT12', 'CT08', 'CT06'], xtamtru: ['CT01', 'CT04', 'CT12', 'CT08', 'CT06'],
        dieuchinh: ['CT01', 'CT04', 'CT12', 'CT08', 'CT06'], xacnhan: ['CT01', 'CT04', 'CT07', 'CT06'], khaibao: ['CT01', 'CT04', 'CT08', 'CT06'], tamvang: ['CT03'], luutru: ['CT14'], xuly: ['CT08', 'CT09'] })[r.loai] || [];
    function ttLoc() {
        const l = ttE('ttLocLoai').value, s = ttE('ttLocTT').value, m = ttE('ttLocThang').value, q = ctBo(ttE('ttTim').value);
        return ttCS.ds.filter(r => (!l || r.loai === l) && (!m || String(r.ngayNhan || '').slice(0, 7) === m) && (!q || ctBo([r.hoTen, r.maHoSo, r.diaChi].join(' ')).includes(q))
            && (!s || (s === 'dang' ? (!r.trangThai || r.trangThai === 'Đang giải quyết') : s === 'han' ? (ttTinhTrang(r).qua || ttTinhTrang(r).den) : r.trangThai === s)));
    }
    window.ttVe = function () {
        const ds = ttLoc(), dem = window.ttDemHan();
        ttE('ttDem').textContent = `— ${ttCS.ds.length} bản ghi${dem.qua ? ' · ⚠️ ' + dem.qua + ' quá hạn' : ''}${dem.den ? ' · ' + dem.den + ' đến hạn hôm nay' : ''}${ttCS.mayChu ? '' : ' · lưu trên máy này'}`;
        ttE('ttLoi').textContent = ttCS.loi || '';
        if (!ds.length) { ttE('ttDs').innerHTML = '<p class="text-gray-500 p-3 text-xs">Chưa có bản ghi. Bấm “➕ Tiếp nhận / ghi một thủ tục”.</p>'; return; }
        ttE('ttDs').innerHTML = `<table class="w-full text-xs"><thead class="sticky top-0 bg-gray-800"><tr class="text-left"><th class="p-1">Ngày nhận</th><th class="p-1">Thủ tục</th><th class="p-1">Công dân</th><th class="p-1">Mã HS</th><th class="p-1">Tình trạng</th><th class="p-1">Mẫu</th><th class="p-1">Thao tác</th></tr></thead><tbody>` + ds.map(r => {
            const s = ttTinhTrang(r), L = ttLoai(r.loai), xu = r.daXuat || {};
            return `<tr class="border-t border-gray-700 align-top"><td class="p-1 whitespace-nowrap">${E(kvNgay(r.ngayNhan))}${r.gioNhan ? '<br><span class="text-gray-500">' + E(r.gioNhan) + '</span>' : ''}</td>
<td class="p-1">${E(L.ten)}${r.soNK > 1 ? ' <span class="text-gray-400">(' + r.soNK + ' NK)</span>' : ''}${r.noiDung ? '<br><span class="text-gray-400">' + E(String(r.noiDung).slice(0, 90)) + '</span>' : ''}</td>
<td class="p-1">${E(r.hoTen)}${r.cccd ? '<br><span class="text-gray-500">' + E(typeof cheSoRaw === 'function' ? cheSoRaw(r.cccd) : r.cccd) + '</span>' : ''}${r.diaChi ? '<br><span class="text-gray-500">' + E(String(r.diaChi).slice(0, 60)) + '</span>' : ''}</td>
<td class="p-1">${E(r.maHoSo || '')}</td><td class="p-1"><span style="color:${s.mau};font-weight:bold">${E(s.t)}</span>${r.ngayXong ? '<br><span class="text-gray-500">xong ' + E(kvNgay(r.ngayXong)) + '</span>' : ''}</td>
<td class="p-1">${ttMaCT(r).map(m => `<button onclick="ttIn(${rsId(r.id)},'${m}')" class="px-1.5 py-0.5 rounded mr-0.5 mb-0.5 ${xu[m] ? 'bg-emerald-900' : 'bg-indigo-900'} hover:bg-indigo-700" title="${xu[m] ? 'Đã xuất ' + kvNgay(xu[m]) : 'In mẫu ' + m}">${m}</button>`).join('')}</td>
<td class="p-1 whitespace-nowrap">${(!r.trangThai || r.trangThai === 'Đang giải quyết') ? `<button onclick="ttDoiTT(${rsId(r.id)},'Đã giải quyết')" class="text-emerald-400 mr-1" title="Đã giải quyết">✓</button><button onclick="ttDoiTT(${rsId(r.id)},'Không giải quyết')" class="text-rose-400 mr-1" title="Không tiếp nhận, giải quyết (in CT06)">✗</button>` : `<button onclick="ttDoiTT(${rsId(r.id)},'Đang giải quyết')" class="text-gray-400 mr-1" title="Mở lại">↺</button>`}
<button onclick="ttCapNhatDL(${rsId(r.id)})" class="text-sky-300 mr-1" title="Cập nhật dữ liệu hộ/nhân khẩu">🛠</button>${r.hoId ? `<button onclick="ttMoHo(${rsId(r.hoId)})" class="text-sky-300 mr-1" title="Mở hồ sơ hộ">🏠</button>` : ''}<button onclick="ttSua(${rsId(r.id)})" class="text-amber-300 mr-1" title="Sửa">✏️</button><button onclick="ttXoaBG(${rsId(r.id)})" class="text-gray-500" title="Xóa">🗑</button></td></tr>`;
        }).join('') + '</tbody></table>';
    };
    window.ttMoSo = async function (o) {
        o = o || {}; ttTaoModal(); ttE('ttModal').classList.remove('hidden');
        ttE('tt_nkDs').innerHTML = kvDsNKOpts().map(x => `<option value="${E(x)}">`).join('');
        ttE('ttDs').innerHTML = '<p class="text-gray-500 p-3 text-xs">Đang tải…</p>';
        await ttTaiDs(2); if (!ttE('tt_id').value) ttXoaForm(); if (o.loc) ttE('ttLocTT').value = o.loc; ttVe();
        if (o.moi) { ttE('ttKhungMoi').open = true; if (o.loai) { ttE('tt_loai').value = o.loai; ttDoiLoai(); } if (o.nhanKhau) { ttE('tt_nk').value = o.nhanKhau; ttChonNK(); } if (o.hoTen && !o.nhanKhau) ttE('tt_hoTen').value = o.hoTen; if (o.noiDung) ttE('tt_noiDung').value = o.noiDung; }
    };
    window.ttXuatExcel = async function () {
        const ds = ttLoc(); if (!ds.length) return alert('Không có bản ghi để xuất.');
        const wb = new ExcelJS.Workbook(), che = typeof xuatCheSoBat === 'function' && xuatCheSoBat();
        kvXlsSheet(wb, 'So thu tuc cu tru', { tieuDe: 'SỔ THEO DÕI THỦ TỤC CƯ TRÚ', phu: [cdCauHinh().donVi + ' — xuất ngày ' + kvNgay(ttHomNay())], cols: [5, 12, 26, 24, 16, 30, 14, 12, 12, 16, 30],
            hdr: [['TT', 'Ngày nhận', 'Thủ tục', 'Họ tên', 'Số ĐDCN', 'Địa chỉ', 'Mã hồ sơ', 'Hạn trả', 'Ngày xong', 'Trạng thái', 'Nội dung / kết quả'].map(t => ({ t }))],
            rows: ds.map((r, i) => [i + 1, kvNgay(r.ngayNhan), ttLoai(r.loai).ten, r.hoTen, che && typeof cheSoRaw === 'function' ? cheSoRaw(r.cccd) : (r.cccd || ''), r.diaChi || '', r.maHoSo || '', kvNgay(r.hanTra), kvNgay(r.ngayXong), r.trangThai || 'Đang giải quyết', [r.noiDung, r.ketQua, r.lyDoTuChoi].filter(Boolean).join(' — ')]) });
        await taiXuongWorkbookExcelJS(wb, 'So_thu_tuc_cu_tru_' + ttHomNay() + '.xlsx'); ghiNhatKy('Xuất Excel Sổ thủ tục cư trú', ds.length + ' bản ghi');
    };

    // ===================== RÀ SOÁT CƯ TRÚ THEO LUẬT (tạm trú, thường trú vắng mặt, tạm vắng, lưu trú) =====================
    const rsTruNgay = (a, b) => Math.round((b - a) / 86400000);
    const RS_DIEN_A = /(án treo|cải tạo không giam giữ|quản chế|tha tù trước thời hạn|tạm đình chỉ chấp hành án|hoãn chấp hành án|tại ngoại|bị can|bị cáo|tước một số quyền|cấm cư trú|chấp hành án)/i;
    const RS_DIEN_B = /(giáo dục tại xã|giáo dục tại phường|biện pháp xử lý hành chính|hoãn chấp hành|tạm đình chỉ chấp hành|đang xem xét.*(áp dụng|biện pháp))/i;
    async function rsTinh() {
        const ds = kvDsHo(), hom = new Date(), h0 = new Date(hom.getFullYear(), hom.getMonth(), hom.getDate());
        const tvKB = await ctTaiTamVang().catch(() => []), dtAll = typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : [];
        const R = { sapHet: [], quaHan: [], qua2Nam: [], vang12: [], khaiTV: [], luuTru30: [], luuTruDT: [], nuocNgoai: [] };
        const tvDangVang = cc => tvKB.some(k => T(k.cccd) && T(k.cccd) === T(cc) && (!kvDate(k.denNgay) || kvDate(k.denNgay) >= h0) && kvDate(k.tuNgay) && kvDate(k.tuNgay) <= h0);
        const hoCoDT = {}; dtAll.forEach(d => { if (d.hoId && !(d.cd && d.cd.ketThuc)) hoCoDT[d.hoId] = (hoCoDT[d.hoId] || []).concat([d]); });
        const diaChiDT = {}; ds.forEach(ho => { if (hoCoDT[ho.id]) diaChiDT[ctBo(ho.diaChi)] = hoCoDT[ho.id]; });
        ds.forEach(ho => {
            const dien = T(ho.dienNghiepVu) || 'Thường trú', tv = (ho.thanhVien || []).filter(kvConCuTru);
            if (dien === 'Tạm trú') tv.forEach(t => {
                const het = kvDate(t.denNgayTT || ho.ngayHetHan), bd = kvDate(t.tuNgayTT); if (!het) return;
                const con = rsTruNgay(h0, het), x = { ho, tv: t, het, con, bd };
                if (con < 0) R.quaHan.push(x); else if (con <= 15) R.sapHet.push(x);
                if (bd && rsTruNgay(bd, het) > 731) R.qua2Nam.push(x);
            });
            if (dien === 'Thường trú') (ho.thanhVien || []).forEach(t => {
                const bdg = kvDate(t.ngayBienDong);
                if (T(t.trangThaiBienDong) === 'Chuyển đi/Bán nhà' && bdg && rsTruNgay(bdg, h0) >= 365) R.vang12.push({ ho, tv: t, tu: bdg, ly: 'Đã chuyển đi từ ' + kvNgay(t.ngayBienDong) + ', chưa xóa đăng ký thường trú' });
                else if (kvConCuTru(t) && T(t.noiOHienTai) && ctBo(t.noiOHienTai) !== ctBo(ho.diaChi) && T(t.trangThaiBienDong) !== 'Ở nước ngoài' && !tvDangVang(t.cccd)) {
                    const k = tvKB.filter(k => T(k.cccd) === T(t.cccd)).map(k => kvDate(k.denNgay)).filter(Boolean).sort((a, b) => b - a)[0];
                    if (k && rsTruNgay(k, h0) >= 365) R.vang12.push({ ho, tv: t, tu: k, ly: 'Hết tạm vắng từ ' + kvNgay(kvISO(k)) + ', vẫn ở nơi khác: ' + T(t.noiOHienTai) });
                    else if (!k) R.vang12.push({ ho, tv: t, tu: null, ly: 'Đang ở nơi khác (' + T(t.noiOHienTai) + '), không có khai báo tạm vắng — xác minh thời điểm đi' });
                }
            });
            if (dien === 'Lưu trú') {
                const bd = tv.map(t => kvDate(t.tuNgayTT)).filter(Boolean).sort((a, b) => a - b)[0] || kvDate(ho.ngayTao);
                if (bd && rsTruNgay(bd, h0) > 30) R.luuTru30.push({ ho, tu: bd, n: tv.length });
                const dtt = hoCoDT[ho.id] || diaChiDT[ctBo(ho.diaChi)]; if (dtt) R.luuTruDT.push({ ho, dt: dtt, n: tv.length });
            }
            tv.forEach(t => { const qt = ctBo(t.quocTich); if (qt && !/viet nam|vietnam|vn/.test(qt)) R.nuocNgoai.push({ ho, tv: t }); });
        });
        dtAll.filter(d => !(d.cd && d.cd.ketThuc)).forEach(d => {
            const s = T(d.dienDoiTuong) + ' ' + T(d.dienChiTiet), diem = RS_DIEN_A.test(s) ? 'a' : RS_DIEN_B.test(s) ? 'b' : '';
            if (diem) R.khaiTV.push({ d, diem, dangVang: tvDangVang(d.soDinhDanh) });
        });
        return R;
    }
    function rsTaoModal() {
        if (ttE('rsModal')) return;
        const d = document.createElement('div'); d.id = 'rsModal'; d.className = 'fixed inset-0 bg-black/85 hidden flex items-center justify-center p-2 z-[73]';
        d.innerHTML = `<div class="glass-card w-full max-w-6xl rounded-xl shadow-2xl p-3 text-sm flex flex-col" style="max-height:96vh"><div class="flex justify-between items-center border-b border-gray-700 pb-2 mb-2"><h3 class="font-bold">⚖️ Rà soát cư trú theo Luật Cư trú</h3><button onclick="document.getElementById('rsModal').classList.add('hidden')" class="text-gray-300 hover:text-white font-bold text-xl">&times;</button></div>
<p class="text-[11px] text-gray-400 mb-2">Danh sách GỢI Ý để kiểm tra, xác minh — phần mềm không tự xóa, không tự kết luận vi phạm. Căn cứ: Luật Cư trú năm 2020 (Điều 24, 27, 28, 29, 31) và Thông tư 116/2026/TT-BCA.</p>
<div id="rsNoiDung" class="overflow-auto flex-1"></div></div>`;
        document.body.appendChild(d);
    }
    // Mã định danh đưa vào onclick: chỉ cho chữ, số, gạch — mọi giá trị khác (họ tên, số giấy tờ) giữ trong bộ nhớ, truyền bằng số thứ tự
    const rsId = id => "'" + String(id == null ? '' : id).replace(/[^A-Za-z0-9_\-]/g, '') + "'";
    let rsKho = []; const rsGiu = x => { rsKho.push(x); return rsKho.length - 1; };
    const rsNut = (t, f, c) => `<button onclick="${f}" class="${c || 'bg-indigo-900 hover:bg-indigo-700'} px-1.5 py-0.5 rounded mr-1 mb-0.5">${t}</button>`;
    const rsCC = s => typeof cheSoRaw === 'function' ? cheSoRaw(s) : s;
    window.rsMo = async function () {
        rsTaoModal(); ttE('rsModal').classList.remove('hidden'); const el = ttE('rsNoiDung'); el.innerHTML = '<p class="text-gray-500 p-3">Đang rà soát…</p>';
        let R; rsKho = []; try { ctTVCache = null; R = await rsTinh(); } catch (e) { el.innerHTML = '<p class="text-rose-400 p-3">Lỗi rà soát: ' + E(e.message) + '</p>'; return; }
        const nhom = (id, tieu, cc, ds, dong, mo) => `<details class="mb-2 border border-gray-700 rounded"${mo && ds.length ? ' open' : ''}><summary class="cursor-pointer p-2 font-bold"><span class="${ds.length ? 'text-amber-300' : 'text-gray-400'}">${tieu}: ${ds.length}</span> <span class="text-[11px] font-normal text-gray-400">— ${cc}</span></summary>${ds.length ? `<table class="w-full text-xs"><tbody>${ds.map(dong).join('')}</tbody></table>` : '<p class="text-xs text-gray-500 px-2 pb-2">Không có.</p>'}</details>`;
        const tr = (a, b, c, d) => `<tr class="border-t border-gray-700 align-top"><td class="p-1">${a}</td><td class="p-1">${b}</td><td class="p-1">${c}</td><td class="p-1 whitespace-nowrap">${d}</td></tr>`;
        const ng = x => E(T(x.tv.hoTen)) + (x.tv.cccd ? '<br><span class="text-gray-500">' + E(rsCC(x.tv.cccd)) + '</span>' : ''), dc = ho => E(String(ho.diaChi || '').slice(0, 70));
        let h = '';
        h += nhom('sapHet', '⏰ Tạm trú hết hạn trong 15 ngày tới', 'phải làm thủ tục gia hạn trong 15 ngày trước khi hết hạn (khoản 3 Điều 28)', R.sapHet.sort((a, b) => a.con - b.con),
            x => tr(ng(x), dc(x.ho), 'Hết hạn ' + kvNgay(kvISO(x.het)) + ' (còn ' + x.con + ' ngày)', rsNut('🏠', `ttMoHo(${rsId(x.ho.id)})`) + rsNut('➕ Gia hạn', `rsTT('giahan',${rsGiu(x)})`)), true);
        h += nhom('quaHan', '🚫 Tạm trú đã hết hạn, chưa gia hạn', 'xác minh: còn ở thì hướng dẫn gia hạn/đăng ký lại; không còn ở → xem xét xóa đăng ký tạm trú (khoản 1 Điều 29: điểm c vắng 06 tháng, điểm e chấm dứt thuê/mượn/ở nhờ…)', R.quaHan.sort((a, b) => a.con - b.con),
            x => tr(ng(x), dc(x.ho), 'Hết hạn ' + kvNgay(kvISO(x.het)) + ' (quá ' + (-x.con) + ' ngày)', rsNut('🏠', `ttMoHo(${rsId(x.ho.id)})`) + rsNut('➕ Xóa tạm trú', `rsTT('xtamtru',${rsGiu(x)})`, 'bg-rose-900 hover:bg-rose-700')), true);
        h += nhom('qua2Nam', '📏 Thời hạn tạm trú ghi quá 02 năm', 'thời hạn tạm trú tối đa 02 năm (khoản 2 Điều 27) — kiểm tra lại dữ liệu', R.qua2Nam,
            x => tr(ng(x), dc(x.ho), kvNgay(kvISO(x.bd)) + ' → ' + kvNgay(kvISO(x.het)), rsNut('🏠', `ttMoHo(${rsId(x.ho.id)})`)));
        h += nhom('vang12', '🧳 Thường trú vắng mặt — cần xác minh', 'vắng mặt liên tục từ 12 tháng trở lên mà không đăng ký tạm trú nơi khác/không khai báo tạm vắng → xóa đăng ký thường trú (điểm d khoản 1 Điều 24)', R.vang12,
            x => tr(ng(x), dc(x.ho), E(x.ly), rsNut('🏠', `ttMoHo(${rsId(x.ho.id)})`) + rsNut('🧾 Đề xuất xóa', "document.getElementById('rsModal').classList.add('hidden');moDeXuatXoa()") + rsNut('📒 Sổ xóa ĐKTT', "document.getElementById('rsModal').classList.add('hidden');moSoXoaDK()")), true);
        h += nhom('khaiTV', '📋 Diện phải khai báo tạm vắng khi đi khỏi xã (KV3)', 'điểm a, b khoản 1 Điều 31 (người đang chấp hành án, tại ngoại, án treo, quản chế, cải tạo không giam giữ, giáo dục tại xã…). Điểm c (NVQS) — đối chiếu văn bản hiện hành về phạm vi đơn vị hành chính', R.khaiTV,
            x => tr(E(T(x.d.hoTen)) + (x.d.soDinhDanh ? '<br><span class="text-gray-500">' + E(rsCC(x.d.soDinhDanh)) + '</span>' : ''), E(T(x.d.dienDoiTuong)) + (x.d.dienChiTiet ? ' — ' + E(x.d.dienChiTiet) : ''), 'Điểm ' + x.diem + (x.dangVang ? ' · <span class="text-emerald-400">đang có khai báo tạm vắng</span>' : ''),
                rsNut('📄 CT03', `document.getElementById('rsModal').classList.add('hidden');ctMo('CT03',{doiTuongId:${rsId(x.d.id)}})`) + rsNut('📨 TB di chuyển', `document.getElementById('rsModal').classList.add('hidden');kvMo('TBDC',{doiTuongId:${rsId(x.d.id)}})`, 'bg-amber-900 hover:bg-amber-700')));
        h += nhom('luuTru30', '🛏️ Lưu trú quá 30 ngày', 'đến sinh sống từ 30 ngày trở lên phải đăng ký tạm trú (khoản 1 Điều 27)', R.luuTru30,
            x => tr(E(T(x.ho.chuHo)), dc(x.ho), 'Từ ' + kvNgay(kvISO(x.tu)) + ' · ' + x.n + ' người', rsNut('🏠', `ttMoHo(${rsId(x.ho.id)})`) + rsNut('➕ ĐK tạm trú', `rsTT('dktamtru',${rsGiu({ ho: x.ho, tv: null })})`)));
        h += nhom('luuTruDT', '⚠️ Lưu trú tại nơi có đối tượng KV3', 'nắm tình hình, kiểm tra cư trú', R.luuTruDT,
            x => tr(E(T(x.ho.chuHo)), dc(x.ho), x.dt.map(d => E(T(d.hoTen)) + ' (' + E(T(d.dienDoiTuong)) + ')').join('; '), rsNut('🏠', `ttMoHo(${rsId(x.ho.id)})`)));
        h += nhom('nuocNgoai', '🌐 Người có quốc tịch nước ngoài', 'kiểm tra khai báo tạm trú theo pháp luật về nhập cảnh, xuất cảnh, quá cảnh, cư trú của người nước ngoài', R.nuocNgoai,
            x => tr(ng(x), dc(x.ho), E(T(x.tv.quocTich)), rsNut('🏠', `ttMoHo(${rsId(x.ho.id)})`)));
        h += `<p class="text-[11px] text-gray-400 mt-1">Ghi nhận kết quả kiểm tra, xử lý vi phạm (cảnh cáo, phạt tiền, hủy bỏ đăng ký) trong ${rsNut('📑 Sổ thủ tục cư trú', "document.getElementById('rsModal').classList.add('hidden');ttMoSo({moi:true,loai:'xuly'})", 'bg-cyan-900 hover:bg-cyan-700')} — số liệu tự vào CT13 mục V cột 6–11.</p>`;
        el.innerHTML = h;
    };
    window.rsTT = function (loai, i) {
        const x = rsKho[+i]; if (!x) return; ttE('rsModal').classList.add('hidden'); kvDsNKOpts();
        const tv = x.tv || ctChuHo(x.ho), k = Object.keys(kvNKMap).find(k => kvNKMap[k].ho === x.ho && kvNKMap[k].tv === tv) || '';
        ttMoSo({ moi: true, loai, nhanKhau: k, hoTen: tv ? T(tv.hoTen) : T(x.ho.chuHo) });
    };

    // ===================== KỲ BÁO CÁO THÁNG (KV8 + CT13) =====================
    // Chọn "Tháng 11/2026" là tự ra Từ ngày – Đến ngày theo cách chốt số liệu của đơn vị (lưu theo địa bàn);
    // số liệu "Kỳ này" tính ĐÚNG TẠI NGÀY CUỐI KỲ (lập trễ sang tháng sau vẫn đúng), "Kỳ trước" lấy số đã chốt
    // ở lần lập trước, không có thì tính lại từ dữ liệu tại ngày trước kỳ — không phải sửa tay từng tháng.
    const KY_CHOT = [['cuoi', 'Từ ngày 01 đến cuối tháng'], ['15', 'Từ ngày 15 tháng trước đến ngày 14'], ['20', 'Từ ngày 20 tháng trước đến ngày 19'], ['25', 'Từ ngày 25 tháng trước đến ngày 24']];
    const kyChot = () => { const x = nho('kyChot'); return KY_CHOT.some(k => k[0] === x) ? x : 'cuoi'; };
    const kyHom0 = () => { const h = new Date(); return new Date(h.getFullYear(), h.getMonth(), h.getDate()); };
    function kyThang(y, m, chot) {
        chot = chot || kyChot();
        if (chot === 'cuoi') return { tu: kvISO(new Date(y, m, 1)), den: kvISO(new Date(y, m + 1, 0)) };
        const d = +chot; return { tu: kvISO(new Date(y, m - 1, d)), den: kvISO(new Date(y, m, d - 1)) };
    }
    // Kỳ mặc định: kỳ gần nhất có ngày cuối không quá 5 ngày sau hôm nay (30/11 → tháng 11; 03/12 → vẫn tháng 11)
    function kyMacDinh(chot) {
        const h = kyHom0(), han = new Date(h.getFullYear(), h.getMonth(), h.getDate() + 5); let y = h.getFullYear(), m = h.getMonth() + 1;
        for (let i = 0; i < 4; i++) { const k = kyThang(y, m, chot); if (kvDate(k.den) <= han) return Object.assign({ y, m, khoa: y + '-' + p2(m + 1) }, k); m--; if (m < 0) { m = 11; y--; } }
        return Object.assign({ y, m, khoa: y + '-' + p2(m + 1) }, kyThang(y, m, chot));
    }
    function kyTuKhoa(khoa, chot) { const x = /^(\d{4})-(\d{2})$/.exec(T(khoa)); if (!x) return null; return Object.assign({ y: +x[1], m: +x[2] - 1, khoa }, kyThang(+x[1], +x[2] - 1, chot)); }
    function kyOpts() {
        const k = kyMacDinh(), ds = [];
        for (let i = -1; i < 13; i++) { let y = k.y, m = k.m - i; while (m < 0) { m += 12; y--; } while (m > 11) { m -= 12; y++; } const x = kyThang(y, m); ds.push([y + '-' + p2(m + 1), 'Tháng ' + p2(m + 1) + '/' + y + '  (' + kvNgay(x.tu) + ' – ' + kvNgay(x.den) + ')' + (i === 0 ? ' — kỳ hiện tại' : '')]); }
        return [['', 'Tự chọn ngày'], ...ds];
    }
    const kyFields = () => [
        F.sel('kyBC', 'Kỳ báo cáo (chọn tháng → tự điền Từ ngày, Đến ngày)', kyOpts, () => kyMacDinh().khoa),
        F.sel('kyChot', 'Cách chốt số liệu tháng của đơn vị (nhớ theo địa bàn)', KY_CHOT, () => kyChot())];
    // Dữ liệu hộ "tại ngày moc": người đăng ký (tạm trú từ ngày/ngày ĐKTT) sau mốc chưa tính; người biến động (chết, chuyển đi,
    // xóa…) sau mốc vẫn tính là đang cư trú. Thiếu ngày thì giữ như hiện tại (không đoán).
    function ctDsHoTai(moc) {
        const m = kvDate(kvISO(moc)); if (!m) return kvDsHo();
        return kvDsHo().map(ho => {
            const tv = (ho.thanhVien || []).map(t => {
                const bd = kvDate(t.ngayDangKyTT || t.tuNgayTT || ''); if (bd && bd > m) return null;
                const bdg = kvDate(t.ngayBienDong);
                if (T(t.trangThaiBienDong) && t.trangThaiBienDong !== 'Đang cư trú' && bdg && bdg > m) return Object.assign({}, t, { trangThaiBienDong: 'Đang cư trú' });
                return t;
            }).filter(Boolean);
            return Object.assign({}, ho, { thanhVien: tv });
        });
    }
    function kyDsHo(c) { const den = kvDate(c && c.v && c.v.denNgay); return c && c._dsHo ? c._dsHo : (den && den < kyHom0() ? ctDsHoTai(den) : kvDsHo()); }
    // Kỳ trước của CT13: số đã chốt (lưu khi tải Word/Excel/In) có ngày cuối trong 7 ngày trước kỳ này; không có → tính lại tại ngày trước kỳ
    function ct13KyTruocTinh(c) {
        const v = c.v, tu = kvDate(v.tuNgay); if (!tu) return ct13KyTruoc(v.tuNgay);
        const truoc = new Date(tu.getFullYear(), tu.getMonth(), tu.getDate() - 1), luu = ct13KyTruoc(v.tuNgay);
        if (luu && kvDate(luu.den) && (truoc - kvDate(luu.den)) <= 7 * 864e5) { c._nguonKT = 'đã chốt ngày ' + kvNgay(luu.den); return luu; }
        const c2 = Object.assign({}, c, { v: Object.assign({}, v, { tuNgay: kvISO(new Date(truoc.getFullYear(), truoc.getMonth(), 1)), denNgay: kvISO(truoc) }), _dsHo: ctDsHoTai(truoc), _tt: [] });
        const R = ct13SoLieu(c2); c._nguonKT = 'tính lại từ dữ liệu tại ngày ' + kvNgay(kvISO(truoc));
        return { den: kvISO(truoc), A: R.A, B: R.B, C: R.C, III: R.III, tinhLai: true };
    }
    // Đổi kỳ trong hộp thoại KV8/CT13
    function kySauVe() {
        const s = document.getElementById('kvf_kyBC'), ch = document.getElementById('kvf_kyChot'), tu = document.getElementById('kvf_tuNgay'), den = document.getElementById('kvf_denNgay'); if (!s || !tu || !den) return;
        const ap = () => { const k = kyTuKhoa(s.value, ch ? ch.value : kyChot()); if (!k) return; tu.value = k.tu; den.value = k.den; if (typeof kvVePreview === 'function') kvVePreview(); };
        s.addEventListener('change', ap);
        if (ch) ch.addEventListener('change', () => { ghiNho('kyChot', ch.value); try { kvSoLuu(); } catch (e) { } ap(); });
        const doiTay = () => { const k = kyTuKhoa(s.value, ch ? ch.value : kyChot()); if (k && (tu.value !== k.tu || den.value !== k.den)) s.value = ''; };
        tu.addEventListener('change', doiTay); den.addEventListener('change', doiTay);
        const k = kyTuKhoa(s.value); if (k && tu.value === k.tu && den.value === k.den) return;
        // mở từ bộ báo cáo / có ngày truyền sẵn: chọn đúng tháng nếu khớp, không thì "Tự chọn"
        const khop = kyOpts().map(o => o[0]).find(x => { const y = kyTuKhoa(x); return y && y.tu === tu.value && y.den === den.value; });
        s.value = khop || '';
    }
    // Nhắc việc: từ 3 ngày trước cuối kỳ đến 10 ngày sau, nếu chưa tải CT13/bộ KV8+CT13 của kỳ đó
    window.kvViecBCThang = function () {
        if (!kvSoCS.tai) { kvSoTai().then(() => { try { if (typeof window.kvCapNhatViec === 'function') window.kvCapNhatViec(); } catch (e) { } }).catch(() => { }); return null; }
        const h = kyHom0(); let k = kyMacDinh(); const den = kvDate(k.den);
        if (h < new Date(den.getFullYear(), den.getMonth(), den.getDate() - 3) || h > new Date(den.getFullYear(), den.getMonth(), den.getDate() + 10)) return null;
        let ds = []; try { ds = JSON.parse(nho('ct13Ky') || '[]') || []; } catch (e) { }
        if (ds.some(x => x && x.den === k.den)) return null;
        return { ten: 'Lập báo cáo tháng ' + p2(k.m + 1) + '/' + k.y + ' (KV8 + CT13, ' + kvNgay(k.tu) + ' – ' + kvNgay(k.den) + ')', khoa: k.khoa };
    };
    window.kvMoBCThang = khoa => window.kvMo('CT13', {});

    // ===================== BẢNG SỐ LIỆU KỲ (KV8 + CT13 dùng chung) =====================
    // Bấm vào ô số trên bản xem trước để sửa → lưu MÁY CHỦ theo kỳ (Từ ngày – Đến ngày) và phạm vi khu vực/Ô;
    // ô "Tổng số" tự tính lại theo phần chênh lệch của các ô thành phần (giữ phần không phân loại được);
    // KV8 III.3 (và lượt kiểm tra) với CT13 là cùng một số: sửa bên nào, bên kia đổi theo. Đổi tháng rồi quay lại vẫn còn.
    const BSK_LIEN = { 4: 'A:6', 2: 'I:ho', 8: 'I:nk', 9: 'I:nu', 10: 'I:du14', 3: 'A:2', 11: 'A:3', 12: 'A:7', 13: 'A:4', 14: 'A:5', 5: 'B:22', 15: 'B:23', 16: 'B:24', 17: 'B:25', 6: 'C:38', 18: 'C:39', 19: 'C:40', 20: 'C:41', 22: 'C:42', 24: 'V:1' };
    const BSK_K8CON = { 1: { 2: [3, 4], 7: [8, 9], 12: [13, 14] }, 3: { 2: [3, 5, 6, 7], 8: [11, 15, 18, 21], 9: [13, 16, 19], 10: [14, 17, 20] }, 7: { 2: [3, 4, 5, 6, 7], 8: [9, 10, 11, 12, 13] } };
    const BSK_CON = (() => {
        const m = {}, d = (b, a, z) => Array.from({ length: z - a + 1 }, (_, i) => b + ':' + (a + i)), g = (p, ks) => { m[p] = ks; };
        g('A:6', ['A:10', 'A:14', 'A:18']); g('A:7', ['A:11', 'A:15', 'A:19']); g('A:8', ['A:12', 'A:16', 'A:20']); g('A:9', ['A:13', 'A:17', 'A:21']);
        g('B:22', ['B:26', 'B:34']); g('B:23', ['B:27', 'B:35']); g('B:24', ['B:28']); g('B:25', ['B:29']);
        g('C:42', d('C', 43, 46)); g('C:49', ['C:50', 'C:51']);
        g('I:ho', ['A:2', 'B:22', 'C:38']); g('I:nk', ['A:3', 'B:23', 'C:39', 'C:42']); g('I:nu', ['A:4', 'B:24', 'C:40']); g('I:du14', ['A:5', 'B:25', 'C:41']);
        g('IV:1', ['IV:4', 'IV:8', 'IV:10']); g('IV:2', ['IV:3', 'IV:5', 'IV:9', 'IV:11', 'IV:12']); g('IV:16', d('IV', 17, 22));
        g('IV:23', ['IV:25', 'IV:27', 'IV:29']); g('IV:24', ['IV:26', 'IV:28', 'IV:30']); g('IV:32', d('IV', 33, 38)); g('IV:41', d('IV', 42, 45));
        g('IV:53', ['IV:54', 'IV:55']); g('IV:56', d('IV', 57, 60)); g('V:1', d('V', 2, 5)); g('V:6', ['V:7', 'V:8', 'V:10', 'V:11']);
        return m;
    })();
    const bskKy = v => T(v && v.tuNgay) + '|' + T(v && v.denNgay);
    function bskDoc(v) { try { const x = JSON.parse(nho('bsk:' + bskKy(v)) || 'null'); if (x && typeof x === 'object') return Object.assign({ so: {}, txt: {} }, x); } catch (e) { } return { so: {}, txt: {} }; }
    let bskHen = null;
    function bskGhi(v, d) {
        d.luc = new Date().toISOString(); d.boi = ((typeof currentUser !== 'undefined' && currentUser && currentUser.email) || '').toLowerCase();
        ghiNho('bsk:' + bskKy(v), JSON.stringify(d));
        clearTimeout(bskHen); bskHen = setTimeout(async () => { const ok = await kvSoLuu().catch(() => false); bskBao(ok !== false && kvSoCS.mayChu ? '💾 Đã lưu lên máy chủ lúc ' + new Date().toLocaleTimeString('vi-VN') : (kvSoCS.mayChu ? '⚠️ Chưa lưu được lên máy chủ: ' + (kvSoCS.loi || '') : '💾 Đã lưu trên máy này')); }, 900);
    }
    function bskBao(s) { const el = document.getElementById('kvBskTT'); if (el) el.textContent = s; }
    const bskSo = s => { s = String(s == null ? '' : s).trim(); if (s === '') return null; const x = Number(s.replace(/[.\s ]/g, '').replace(',', '.')); return isNaN(x) ? NaN : x; };
    // bộ tính: giá trị hiệu lực = số sửa tay; nếu không có = số tự tính + chênh lệch của các ô thành phần (+ chênh lệch từ nơi khác)
    function bskEng(base, O, CON, extra) {
        const memo = {};
        const eff = k => {
            if (k in memo) return memo[k]; memo[k] = base[k] != null ? base[k] : null;
            let x;
            if (O[k] != null && O[k] !== '') x = +O[k];
            else {
                let d = (extra && extra[k]) || 0, co = base[k] != null || d !== 0;
                (CON[k] || []).forEach(ch => { const e = eff(ch), b = base[ch] || 0; if (e != null && e !== b) { d += e - b; co = true; } });
                x = co ? (base[k] || 0) + d : null;
            }
            return (memo[k] = x);
        };
        return eff;
    }
    // KV8: giá trị hiệu lực từng Ô; dir3 = chênh lệch do sửa trực tiếp ở các ô Ô của bảng III.3 (để chuyển sang CT13)
    function bskK8O(sl, O) {
        const kq = { o: {}, base: {}, dir3: {} };
        [1, 2, 3, 4, 7].forEach(n => {
            const nhom = sl['R' + n] || {}, CON = BSK_K8CON[n] || {}; kq.o[n] = {};
            sl.ks.forEach(o => {
                const base = Object.assign({}, nhom[o] || {}), Or = {};
                Object.keys(O).forEach(k => { const p = k.split('|'); if (p[0] === 'K' + n && p[1] === o) Or[p[2]] = O[k]; });
                const eff = bskEng(base, Or, CON, null), r = {};
                new Set([...Object.keys(base), ...Object.keys(Or), ...Object.keys(CON)]).forEach(k => { const v = eff(k); if (v != null) r[k] = v; });
                kq.o[n][o] = r;
                if (n === 3) Object.keys(Or).forEach(k => { let auto = base[k] || 0; (CON[k] || []).forEach(ch => { auto += (r[ch] || 0) - (base[ch] || 0); }); const d = (r[k] || 0) - auto; if (d) kq.dir3[k] = (kq.dir3[k] || 0) + d; });
            });
        });
        return kq;
    }
    // CT13 "Kỳ này" hiệu lực (R cùng cấu trúc ct13SoLieu) + tập ô đã sửa tay
    function bskCT(c, R) {
        const O = bskDoc(c.v).so || {}, base = {}, ctO = {}, extra = {};
        if (R) { ['A', 'B', 'C', 'III', 'IV', 'V', 'VI'].forEach(b => Object.keys(R[b] || {}).forEach(k => { base[b + ':' + k] = R[b][k]; })); Object.keys(R.I || {}).forEach(k => { base['I:' + k] = R.I[k]; }); }
        Object.keys(O).forEach(k => { if (/^(A|B|C|III|IV|V|VI|I):/.test(k)) ctO[k] = O[k]; });
        if (Object.keys(O).some(k => /^K3\|/.test(k) && !/^K3\|T\|/.test(k))) { try { const e8 = bskK8O(kv8SoLieu(c), O); Object.keys(e8.dir3).forEach(k => { if (BSK_LIEN[k]) extra[BSK_LIEN[k]] = (extra[BSK_LIEN[k]] || 0) + e8.dir3[k]; }); } catch (e) { } }
        const eff = bskEng(base, ctO, BSK_CON, extra), R2 = { A: {}, B: {}, C: {}, III: {}, IV: {}, V: {}, VI: {}, I: {} };
        new Set([...Object.keys(base), ...Object.keys(ctO), ...Object.keys(BSK_CON), ...Object.keys(extra)]).forEach(k => { const v = eff(k); if (v != null) { const i = k.indexOf(':'); R2[k.slice(0, i)][k.slice(i + 1)] = v; } });
        R2.I = Object.assign({ ho: 0, nk: 0, nu: 0, du14: 0 }, R2.I);
        R2._sua = new Set(Object.keys(ctO)); R2._co = R != null || Object.keys(ctO).length > 0;
        return R2;
    }
    function bskKyTruoc(c, truoc) {   // "Kỳ trước" có thể sửa tay (ô kt:…)
        const O = bskDoc(c.v).so || {}, ks = Object.keys(O).filter(k => /^kt:/.test(k)); if (!ks.length) return truoc;
        const t = JSON.parse(JSON.stringify(truoc || { A: {}, B: {}, C: {}, III: {} })); t._sua = new Set();
        ks.forEach(k => { const x = k.slice(3), i = x.indexOf(':'), b = x.slice(0, i); t[b] = t[b] || {}; if (O[k] === '' || O[k] == null) return; t[b][x.slice(i + 1)] = +O[k]; t._sua.add(x); });
        return t;
    }
    // KV8: giá trị hiệu lực của mọi ô (từng Ô và dòng Tổng số); cột III.3 nối với CT13 lấy đúng số CT13
    function bskKV8(c, sl) {
        const O = bskDoc(c.v).so || {}, e8 = bskK8O(sl, O), T8 = {}, sua = new Set(Object.keys(O).filter(k => /^K\d\|/.test(k)));
        let R2 = null; try { R2 = ct13SoLieu(c); } catch (e) { }
        [1, 2, 3, 4, 7].forEach(n => {
            const nhom = sl['R' + n] || {}, CON = BSK_K8CON[n] || {}, autoT = {}, baseT = {};
            const cot = new Set(); Object.keys(nhom).forEach(o => Object.keys(nhom[o] || {}).forEach(k => cot.add(k))); sl.ks.forEach(o => Object.keys(e8.o[n][o] || {}).forEach(k => cot.add(k)));
            Object.keys(O).forEach(k => { const p = k.split('|'); if (p[0] === 'K' + n) cot.add(p[2]); }); Object.keys(CON).forEach(k => cot.add(k));
            cot.forEach(k => {
                let b = null; Object.keys(nhom).forEach(o => { if (nhom[o] && nhom[o][k] != null) b = (b || 0) + nhom[o][k]; }); baseT[k] = b;
                let a = b, co = b != null; sl.ks.forEach(o => { const e = (e8.o[n][o] || {})[k], bo = ((nhom[o] || {})[k]) || 0; if (e != null && e !== bo) { a = (a || 0) + e - bo; co = true; } }); autoT[k] = co ? a : null;
            });
            const OT = {}; Object.keys(O).forEach(k => { const p = k.split('|'); if (p[0] === 'K' + n && p[1] === 'T') OT[p[2]] = O[k]; });
            const eff = bskEng(autoT, OT, CON, null), r = {};
            cot.forEach(k => { let v = eff(k); if (n === 3 && BSK_LIEN[k] && R2) { const [b, x] = BSK_LIEN[k].split(':'); const cv = b === 'I' ? R2.I[x] : (R2[b] || {})[x]; if (cv != null) v = cv; if (R2._sua.has(BSK_LIEN[k])) sua.add('K3|T|' + k); } if (v != null) r[k] = v; });
            T8[n] = r;
        });
        return { o: e8.o, T: T8, sua };
    }
    // ---------- sửa ô số ngay trên bản xem trước ----------
    function bskKhoa(td) {
        if (td.hasAttribute('data-kt')) return 'kt:' + td.getAttribute('data-kt');
        if (td.hasAttribute('data-ct')) return td.getAttribute('data-ct');
        const k = td.getAttribute('data-ck') || '', p = k.split('|');
        if (p[0] === 'K3' && p[1] === 'T' && BSK_LIEN[p[2]]) return BSK_LIEN[p[2]];
        return k;
    }
    function bskGanSua(f, coSoan) {
        if (!kvMau || !['KV8', 'CT13'].includes(kvMau.id)) return;
        const doc = f.contentDocument; if (!doc || doc.__bsk) return; doc.__bsk = 1;
        const st = doc.createElement('style'); st.id = 'bskCss'; st.textContent = '[data-ct],[data-ck],[data-kt]{cursor:pointer}[data-ct]:hover,[data-ck]:hover,[data-kt]:hover{outline:2px solid #0ea5e9;outline-offset:-2px}[data-sua]{background:#fff1b8!important}@media print{[data-sua]{background:none!important}}';
        (doc.head || doc.documentElement).appendChild(st);
        if (coSoan) doc.querySelectorAll('[data-ct],[data-ck],[data-kt],[data-tg]').forEach(x => x.setAttribute('contenteditable', 'false'));
        doc.addEventListener('click', ev => { const td = ev.target && ev.target.closest && ev.target.closest('[data-ct],[data-ck],[data-kt]'); if (!td || td.querySelector('input')) return; ev.preventDefault(); ev.stopPropagation(); bskMoO(td, f); }, true);
    }
    function bskMoO(td, f) {
        const doc = td.ownerDocument, khoa = bskKhoa(td), cu = td.innerHTML, so = td.textContent.trim();
        const ip = doc.createElement('input'); ip.type = 'text'; ip.inputMode = 'numeric'; ip.value = so.replace(/\./g, '');
        ip.title = 'Enter: lưu · Esc: hủy · để trống: trả về số tự tính'; ip.style.cssText = 'width:100%;min-width:2.2em;box-sizing:border-box;font:inherit;text-align:center;border:1px solid #0ea5e9;padding:0;margin:0;background:#fff';
        td.innerHTML = ''; td.appendChild(ip); ip.focus(); ip.select();
        let xong = false;
        const ket = async luu => {
            if (xong) return; xong = true; const gt = ip.value; td.innerHTML = cu;
            if (!luu || gt.replace(/\./g, '').trim() === so.replace(/\./g, '').trim()) return;
            const x = bskSo(gt); if (x !== null && isNaN(x)) { alert('Chỉ nhập số (VD 1234 hoặc 1.234). Để trống để trả về số tự tính.'); return; }
            await bskDat(khoa, x, f);
        };
        ip.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === 'Tab') { e.preventDefault(); ket(true); } else if (e.key === 'Escape') { e.preventDefault(); ket(false); } });
        ip.addEventListener('blur', () => ket(true));
    }
    async function bskDat(khoa, x, f) {
        const v = kvDocV(kvMau), d = bskDoc(v); d.so = d.so || {};
        if (x === null) delete d.so[khoa]; else d.so[khoa] = x;
        bskGhi(v, d);
        await bskDongBoBan(v);
        if (kvSua) await bskCapNhatTaiCho(f.contentDocument, kvMau.id, v); else kvVePreview();
    }
    window.kvBskBoSua = function () {
        if (!kvMau) return; const v = kvDocV(kvMau), d = bskDoc(v), n = Object.keys(d.so || {}).length;
        if (!n) return alert('Kỳ này chưa có ô số nào sửa tay.');
        if (!confirm('Bỏ ' + n + ' ô số đã sửa tay của kỳ ' + kvNgay(v.tuNgay) + ' – ' + kvNgay(v.denNgay) + ' (cả KV8 và CT13), trả về số tự tính từ dữ liệu?')) return;
        d.so = {}; bskGhi(v, d); bskDongBoBan(v).then(() => { if (!kvSua) kvVePreview(); });
    };
    // Bảng giá trị hiển thị theo khóa ô của một mẫu (để cập nhật tại chỗ trong bản sửa trực tiếp / bản đã lưu)
    async function bskGiaTri(id, v) {
        const mau = KV_MAU.find(m => m.id === id), c = kvBoiCanh(v); if (mau.tai) c._nk = await mau.tai(c);
        const fm = n => n == null ? '' : Number(n).toLocaleString('vi-VN'), m = {};
        if (id === 'CT13') {
            const R0 = v.tuDien !== false ? ct13SoLieu(c) : bskCT(c, null), R = R0._co ? R0 : null, t = bskKyTruoc(c, v.kyTruoc !== false && v.tuDien !== false ? ct13KyTruocTinh(c) : null);
            ['IV', 'V', 'VI'].forEach(b => Object.keys((R && R[b]) || {}).forEach(k => { m[b + ':' + k] = fm(R[b][k]); }));
            ['ho', 'nk', 'nu', 'du14'].forEach(k => { m['I:' + k] = R ? fm(R.I[k]) : '...............'; });
            const D = { A: [2, 21], B: [22, 37], C: [38, 53], III: [1, 20] };
            Object.keys(D).forEach(b => { for (let k = D[b][0]; k <= D[b][1]; k++) { const a = t && t[b] && t[b][k] != null ? t[b][k] : (t ? 0 : null), bb = R ? (R[b][k] != null ? R[b][k] : 0) : null; m[b + ':' + k] = fm(bb); m['kt:' + b + ':' + k] = fm(a); m['tg:' + b + ':' + k] = a == null || bb == null ? '' : (bb - a > 0 ? '+' : '') + fm(bb - a); } });
            m._sua = new Set([...(R0._sua || []), ...[...((t && t._sua) || [])].map(x => 'kt:' + x)]);
        } else if (id === 'KV8') {
            const e = bskKV8(c, kv8SoLieu(c));
            Object.keys(e.o).forEach(n => Object.keys(e.o[n]).forEach(o => Object.keys(e.o[n][o]).forEach(k => { m['K' + n + '|' + o + '|' + k] = fm(e.o[n][o][k]); })));
            Object.keys(e.T).forEach(n => Object.keys(e.T[n]).forEach(k => { m['K' + n + '|T|' + k] = fm(e.T[n][k]); }));
            m._sua = e.sua;
        }
        return m;
    }
    function bskApDung(doc, m) {
        doc.querySelectorAll('[data-ct],[data-ck],[data-kt],[data-tg]').forEach(td => {
            const k = td.hasAttribute('data-tg') ? 'tg:' + td.getAttribute('data-tg') : td.hasAttribute('data-kt') ? 'kt:' + td.getAttribute('data-kt') : td.getAttribute('data-ct') || td.getAttribute('data-ck');
            if (td.querySelector('input')) return;
            const v = m[k] != null ? m[k] : '';
            const moi = v === '' ? '\u00a0' : v; if (td.textContent.trim() !== String(moi).trim()) td.textContent = moi;
            if (m._sua && m._sua.has(k)) td.setAttribute('data-sua', '1'); else td.removeAttribute('data-sua');
        });
    }
    async function bskCapNhatTaiCho(doc, id, v) { try { bskApDung(doc, await bskGiaTri(id, v)); kvSuaGhi(id, v, kvHtmlDaSua()); } catch (e) { } }
    // Bản đã sửa trực tiếp (KV8, CT13) của cùng kỳ: cập nhật số tại chỗ, giữ nguyên chữ đã sửa
    async function bskDongBoBan(v) {
        for (const id of ['KV8', 'CT13']) {
            if (kvSua && kvMau && kvMau.id === id) continue;
            const vv = Object.assign(kvVMacDinh(KV_MAU.find(m => m.id === id), {}), { tuNgay: v.tuNgay, denNgay: v.denNgay });
            const bs = kvSuaLay(id, vv); if (!bs) continue;
            try { const d = new DOMParser().parseFromString(bs.html, 'text/html'); bskApDung(d, await bskGiaTri(id, vv)); d.querySelectorAll('[data-sua]').forEach(x => x.removeAttribute('data-sua')); kvSuaGhi(id, vv, '<!DOCTYPE html>' + d.documentElement.outerHTML); } catch (e) { }
        }
    }
    // Nội dung chữ của KV8 (mục I, II, IV, số công văn, ngày) và ngày ký CT13: lưu theo từng kỳ
    const BSK_TXT = { KV8: ['soCV', 'ngay', 'dacDiem', 'kinhTe', 'phongChong', 'tomTatCV', 'deXuat'], CT13: ['ngay'] };
    function bskNapTxt(id, v, chiKhiCo) {
        const d = bskDoc(v), t = d.txt || {}; let n = 0;
        const co = Object.keys(t).length > 0;
        (BSK_TXT[id] || []).forEach(k => { const el = document.getElementById('kvf_' + k); if (!el) return; if (t[k] != null) { if (el.value !== t[k]) { el.value = t[k]; n++; } } else if (!co && k === 'soCV' && el.value) { el.value = ''; n++; } });
        return n;
    }
    let bskHenTxt = null;
    function bskGhiTxt() {
        if (!kvMau || !BSK_TXT[kvMau.id]) return; clearTimeout(bskHenTxt);
        const v = kvDocV(kvMau), ds = BSK_TXT[kvMau.id];
        bskHenTxt = setTimeout(() => { const d = bskDoc(v); d.txt = Object.assign({}, d.txt || {}); ds.forEach(k => { if (v[k] != null) d.txt[k] = v[k]; }); bskGhi(v, d); }, 1200);
    }
    function bskSauVe() {
        if (!kvMau || !BSK_TXT[kvMau.id]) return;
        (BSK_TXT[kvMau.id] || []).forEach(k => { const el = document.getElementById('kvf_' + k); if (el) el.addEventListener('input', bskGhiTxt); });
        const nap = () => { if (bskNapTxt(kvMau.id, kvDocV(kvMau))) kvVePreview(); };
        ['kvf_kyBC', 'kvf_tuNgay', 'kvf_denNgay', 'kvf_kyChot'].forEach(id => { const el = document.getElementById(id); if (el) el.addEventListener('change', () => setTimeout(nap, 30)); });
        bskNapTxt(kvMau.id, kvDocV(kvMau));
    }
    // Dòng trạng thái: số ô đã sửa tay của kỳ
    function bskTrangThai() {
        if (!kvMau || !['KV8', 'CT13'].includes(kvMau.id)) return '';
        const v = kvDocV(kvMau), d = bskDoc(v), n = Object.keys(d.so || {}).length;
        return ' · <span class="text-cyan-300">Bấm vào ô số để sửa (tự cộng tổng, KV8 ↔ CT13 dùng chung)</span>' + (n ? ` · <b class="text-amber-300">${n} ô đã sửa tay</b> (tô vàng, không in màu)${d.luc ? ' — lưu lúc ' + new Date(d.luc).toLocaleString('vi-VN') : ''} <button type="button" onclick="kvBskBoSua()" class="underline text-rose-300">Bỏ số sửa tay</button>` : '') + ' <span id="kvBskTT" class="text-emerald-300"></span>';
    }

    // ===================== BỘ LỌC HỘ DÙNG CHUNG (v2026.12.16) =====================
    // Một bộ lọc (tuyến, số nhà, bên đường, diện cư trú, tình trạng) dùng được ở: màn hình Danh sách hộ (kèm bản đồ nhỏ),
    // KV2, Phiếu đi địa bàn, Tổng hợp theo tuyến. Bộ lọc hay dùng được LƯU THEO TÊN trên máy chủ (theo khu vực/Ô),
    // cán bộ cùng địa bàn dùng chung.
    const LOC_TT = [['', '(Mọi tình trạng)'], ['chuaKT30', 'Chưa kiểm tra quá 30 ngày'], ['chuaKT90', 'Chưa kiểm tra quá 90 ngày'], ['ttSapHet', 'Tạm trú hết hạn trong 15 ngày tới'],
        ['ttQuaHan', 'Tạm trú đã quá hạn'], ['khongCT', 'Có người không cư trú tại nơi ĐK thường trú'], ['coDT', 'Có người là đối tượng KV3'], ['thieuCCCD', 'Có người từ 14 tuổi thiếu số định danh'], ['thieuNgayTT', 'Thường trú — có người chưa rõ ngày ĐK thường trú']];
    function kvLocTinhTrang(ho, tt, ch) {
        if (!tt) return true;
        const h0 = new Date(); h0.setHours(0, 0, 0, 0); const d = T(ho.dienNghiepVu) || 'Thường trú', tv = (ho.thanhVien || []).filter(kvConCuTru);
        if (tt === 'chuaKT30' || tt === 'chuaKT90') { const kt = ho.ngayKiemTraGanNhat; return !kt || (h0 - new Date(kt)) > (tt === 'chuaKT30' ? 30 : 90) * 864e5; }
        if (tt === 'ttSapHet' || tt === 'ttQuaHan') { if (d !== 'Tạm trú') return false; const het = kvDate(ho.ngayHetHan); if (!het) return false; const con = Math.round((het - h0) / 864e5); return tt === 'ttQuaHan' ? con < 0 : con >= 0 && con <= 15; }
        if (tt === 'khongCT') return d === 'Thường trú' && tv.some(t => ctKhongCuTruTT(t, ho, ch) !== null);
        if (tt === 'coDT') return tv.some(t => kvLaDoiTuong(t));
        if (tt === 'thieuNgayTT') return d === 'Thường trú' && tv.some(t => !(typeof shNgayDK === 'function' ? shNgayDK(t, ho) : T(t.ngayDangKyTT)));
        if (tt === 'thieuCCCD') return tv.some(t => { const a = kvTuoi(t.ngaySinh); return a != null && a >= 14 && !T(t.cccd); });
        return true;
    }
    const LOC_KHOA = ['chonTuyen', 'locSoNha', 'locChanLe', 'locDien', 'tinhTrang'];
    function kvLocDs() { try { const o = JSON.parse(nho('boLocHo') || '{}'); return o && typeof o === 'object' ? o : {}; } catch (e) { return {}; } }
    function kvLocGhiDs(o) { ghiNho('boLocHo', JSON.stringify(o)); try { const p = kvSoLuu(); if (p && p.catch) p.catch(() => { }); } catch (e) { } }
    const kvLocMoTa = x => [x.chonTuyen && 'tuyến ' + x.chonTuyen, x.locSoNha && 'số ' + x.locSoNha, x.locChanLe && (x.locChanLe === 'chan' ? 'số chẵn' : 'số lẻ'),
        x.locDien && (KV_LOC_DIEN.find(a => a[0] === x.locDien) || [, x.locDien])[1], x.tinhTrang && (LOC_TT.find(a => a[0] === x.tinhTrang) || [, ''])[1]].filter(Boolean).join(', ');
    // --- trong hộp thoại KV2 / Phiếu đi địa bàn ---
    window.kvLocLuuTuForm = function () {
        if (!kvMau) return; const v = kvDocV(kvMau), x = {}; LOC_KHOA.forEach(k => { if (T(v[k])) x[k] = T(v[k]); });
        if (!Object.keys(x).length) return alert('Chưa chọn điều kiện lọc nào để lưu.');
        const ten = T(prompt('Đặt tên cho bộ lọc này (VD: "Nam Cao bên lẻ", "Tạm trú B6-B10"):\n' + kvLocMoTa(x), T(v.boLocDaLuu) || '')); if (!ten) return;
        const ds = kvLocDs(); ds[ten.slice(0, 60)] = x; kvLocGhiDs(ds); kvMo(kvMau.id, Object.assign({}, v, { boLocDaLuu: ten.slice(0, 60) }));
    };
    window.kvLocXoaTuForm = function () {
        if (!kvMau) return; const v = kvDocV(kvMau), ten = T(v.boLocDaLuu); if (!ten) return alert('Chọn bộ lọc đã lưu cần xóa ở ô "Bộ lọc đã lưu".');
        if (!confirm('Xóa bộ lọc đã lưu "' + ten + '"?')) return; const ds = kvLocDs(); delete ds[ten]; kvLocGhiDs(ds); kvMo(kvMau.id, Object.assign({}, v, { boLocDaLuu: '' }));
    };
    const kvLocTruongLuu = () => [F.sel('boLocDaLuu', 'Bộ lọc đã lưu (chọn để áp dụng)', () => [['', '— Không dùng —'], ...Object.keys(kvLocDs()).sort((a, b) => a.localeCompare(b, 'vi')).map(k => [k, k + ' — ' + kvLocMoTa(kvLocDs()[k])])], () => ''),
        F.nut('💾 Lưu bộ lọc đang chọn', 'kvLocLuuTuForm()', 'Lưu tuyến, số nhà, bên đường, diện, tình trạng đang chọn thành một bộ lọc có tên; dùng lại ở KV2, Phiếu đi địa bàn và màn hình Danh sách hộ.'),
        F.nut('🗑 Xóa bộ lọc đã lưu', 'kvLocXoaTuForm()', '')];
    function kvLocSauVe() {
        const el = document.getElementById('kvf_boLocDaLuu'); if (!el) return;
        el.addEventListener('change', () => { const x = kvLocDs()[el.value]; if (!x) return; LOC_KHOA.forEach(k => { const f = document.getElementById('kvf_' + k); if (f) f.value = x[k] || ''; }); setTimeout(() => kvVePreview(), 20); });
    }
    // --- màn hình Danh sách hộ (thanh lọc thêm dưới ô tìm kiếm; bản đồ nhỏ đi theo) ---
    window.kvLocMH = {
        ve() {
            if (document.getElementById('locMH')) return; const moc = document.getElementById('nhanBoLocDangApDung'); if (!moc) return;
            const C = 'bg-gray-900 border border-gray-700 rounded-lg px-2 py-1 text-xs text-white';
            moc.insertAdjacentHTML('beforebegin', `<div id="locMH" class="mb-2 flex flex-wrap items-center gap-1.5 text-[11px]">
                <span class="text-gray-400">🛣️ Lọc thêm:</span>
                <input id="locMH_tuyen" list="locMH_dl" placeholder="Tuyến (VD B6-B10, Nam Cao)" class="${C} w-44" title="Một hoặc nhiều tuyến, cách nhau dấu phẩy; B6-B10 là B6 đến B10">
                <datalist id="locMH_dl"></datalist>
                <input id="locMH_so" placeholder="Số nhà / địa chỉ" class="${C} w-32" title="VD: 1-99 hoặc 1-50, 120-200 — hoặc đúng địa chỉ: 384C, 383A/4, 10 B11">
                <select id="locMH_cl" class="${C}"><option value="">Cả hai bên</option><option value="chan">Số chẵn</option><option value="le">Số lẻ</option></select>
                <select id="locMH_tt" class="${C}">${LOC_TT.map(a => `<option value="${a[0]}">${E(a[1])}</option>`).join('')}</select>
                <select id="locMH_luu" class="${C} max-w-[11rem]" title="Bộ lọc đã lưu (dùng chung với KV2, Phiếu đi địa bàn)"></select>
                <button type="button" id="locMH_btnLuu" class="bg-gray-700 hover:bg-gray-600 rounded px-2 py-1" title="Lưu bộ lọc đang chọn">💾</button>
                <button type="button" id="locMH_btnXoa" class="bg-gray-700 hover:bg-gray-600 rounded px-2 py-1" title="Xóa bộ lọc đã lưu đang chọn">🗑</button>
                <span id="locMH_dem" class="text-amber-300"></span></div>`);
            const go = () => { try { thucHienLocVaTimKiem(); } catch (e) { } };
            ['locMH_tuyen', 'locMH_so'].forEach(id => document.getElementById(id).addEventListener('input', () => { clearTimeout(this._h); this._h = setTimeout(go, 250); }));
            ['locMH_cl', 'locMH_tt'].forEach(id => document.getElementById(id).addEventListener('change', go));
            document.getElementById('locMH_luu').addEventListener('change', e => this.apDung(e.target.value));
            document.getElementById('locMH_btnLuu').addEventListener('click', () => this.luu());
            document.getElementById('locMH_btnXoa').addEventListener('click', () => this.xoaLuu());
            document.getElementById('locMH_tuyen').addEventListener('focus', () => this.napDm());
            this.napDs(); kvSoTai().then(() => { this.napDs(); this.napDm(); }).catch(() => { });
        },
        napDm() { const dl = document.getElementById('locMH_dl'); if (dl) dl.innerHTML = kvTuyenDocDm(kvTuyenDmTxt()).map(t => `<option value="${E(t.ten)}">`).join(''); },
        napDs() { const s = document.getElementById('locMH_luu'); if (!s) return; const cu = s.value, ds = kvLocDs(); s.innerHTML = '<option value="">⭐ Bộ lọc đã lưu</option>' + Object.keys(ds).sort((a, b) => a.localeCompare(b, 'vi')).map(k => `<option value="${E(k)}"${k === cu ? ' selected' : ''}>${E(k)}</option>`).join(''); },
        doc() {
            const g = id => T((document.getElementById(id) || {}).value), dienNV = g('filterDienNV');
            return { chonTuyen: g('locMH_tuyen'), locSoNha: g('locMH_so'), locChanLe: g('locMH_cl'), tinhTrang: g('locMH_tt'), locDien: ['Thường trú', 'Tạm trú', 'Lưu trú', 'NOHN'].includes(dienNV) ? dienNV : '' };
        },
        loc(ds) {
            if (!document.getElementById('locMH')) this.ve();
            const x = this.doc(), el = document.getElementById('locMH_dem');
            if (!x.chonTuyen && !x.locSoNha && !x.locChanLe && !x.tinhTrang) { if (el) el.textContent = ''; return ds; }
            const tl = kvTuyenLoc(x.chonTuyen), ch = cdCauHinh();
            let kq = kvLocHo(ds, { locSoNha: x.locSoNha, locChanLe: x.locChanLe });
            kq = kq.filter(ho => (!tl || tl(kvTuyenCua(ho))) && kvLocTinhTrang(ho, x.tinhTrang, ch));
            if (x.chonTuyen || x.locSoNha || x.locChanLe) kq.sort(kvSoSanhNha(x.locChanLe === '' && false));
            if (el) el.textContent = `${kq.length}/${ds.length} hộ`;
            return kq;
        },
        nhan() { const x = this.doc(); x.locDien = ''; const m = kvLocMoTa(x); return m ? 'Lọc thêm: ' + m : ''; },
        xoa() { ['locMH_tuyen', 'locMH_so', 'locMH_cl', 'locMH_tt', 'locMH_luu'].forEach(id => { const e = document.getElementById(id); if (e) e.value = ''; }); },
        apDung(ten) {
            const x = kvLocDs()[ten]; if (!x) return;
            const dat = (id, v) => { const e = document.getElementById(id); if (e) e.value = v || ''; };
            dat('locMH_tuyen', x.chonTuyen); dat('locMH_so', x.locSoNha); dat('locMH_cl', x.locChanLe);
            dat('locMH_tt', x.tinhTrang || (x.locDien === 'khongCT' ? 'khongCT' : ''));
            if (['Thường trú', 'Tạm trú', 'Lưu trú', 'NOHN'].includes(x.locDien)) { dat('filterDienNV', x.locDien); dat('quickFilterDienNV', x.locDien); }
            try { thucHienLocVaTimKiem(); } catch (e) { }
        },
        luu() {
            const x = this.doc(), y = {}; LOC_KHOA.forEach(k => { if (x[k]) y[k] = x[k]; });
            if (!Object.keys(y).length) return alert('Chưa chọn điều kiện lọc nào để lưu.');
            const ten = T(prompt('Đặt tên cho bộ lọc này:\n' + kvLocMoTa(y), (document.getElementById('locMH_luu') || {}).value || '')); if (!ten) return;
            const ds = kvLocDs(); ds[ten.slice(0, 60)] = y; kvLocGhiDs(ds); this.napDs(); document.getElementById('locMH_luu').value = ten.slice(0, 60);
        },
        xoaLuu() { const s = document.getElementById('locMH_luu'), ten = s && s.value; if (!ten) return alert('Chọn bộ lọc đã lưu cần xóa.'); if (!confirm('Xóa bộ lọc "' + ten + '"?')) return; const ds = kvLocDs(); delete ds[ten]; kvLocGhiDs(ds); this.napDs(); }
    };
    // ===================== CẬP NHẬT HÀNG LOẠT HỒ SƠ KV3 TỪ DỮ LIỆU HỘ (v2026.12.16) =====================
    // Ô còn trống của hồ sơ đối tượng (cha, mẹ, vợ/chồng, ngày sinh, CCCD, nơi ở…) lấy từ nhân khẩu tương ứng; thêm dòng
    // "Cán bộ quản lý" cho hồ sơ chưa có. Xem danh sách, bỏ chọn hồ sơ không muốn, rồi lưu một lần. Không ghi đè ô đã nhập.
    const DTBS_TRUONG = [['hoTenCha', 'Cha'], ['giayToCha', 'Giấy tờ cha'], ['hoTenMe', 'Mẹ'], ['giayToMe', 'Giấy tờ mẹ'], ['vợChong', 'Vợ/chồng'], ['giayToVoChong', 'Giấy tờ vợ/chồng'],
        ['gioiTinh', 'Giới tính'], ['sinhNgay', 'Ngày sinh'], ['soDinhDanh', 'Số định danh'], ['ngayCap', 'Ngày cấp'], ['noiCap', 'Nơi cấp'], ['danToc', 'Dân tộc'], ['tonGiao', 'Tôn giáo'],
        ['quocTich', 'Quốc tịch'], ['queQuan', 'Quê quán'], ['noiThuongTru', 'Nơi thường trú'], ['noiOHienTai', 'Nơi ở hiện tại'], ['soDienThoai', 'Số điện thoại'], ['ngheNghiep', 'Nghề nghiệp']];
    const DTBS_SO = ['giayToCha', 'giayToMe', 'giayToVoChong', 'soDinhDanh'];
    const dtbsChe = s => { s = T(s); return s.replace(/\d{10,}/g, x => '*'.repeat(Math.max(0, x.length - 2)) + x.slice(-2)); };
    let dtbsDs = [];
    function dtbsTinh(boSuy, themCB) {
        const ch = cdCauHinh(), ten = T(ch.canBoTen), hom = kvHomNay();
        const iso = v => { const x = window.ngayVN ? window.ngayVN.sangISO(v) : ''; return x || T(v); };
        return (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).map(d => {
            const x = kvDTDayDu(d), suy = new Set(boSuy ? (x._suyTruong || []) : []), them = {};
            DTBS_TRUONG.forEach(([k]) => { if (!T(d[k]) && T(x[k]) && !suy.has(k)) them[k] = (k === 'sinhNgay' || k === 'ngayCap') ? iso(x[k]) : T(x[k]); });
            let cb = null; if (themCB && ten && !(d.canBoQuanLy || []).length) cb = [{ hoTen: ten, ngayNhan: iso(d.tuNgayQL) || hom, ngayBanGiao: '', nguoiGiao: '', nguoiNhan: ten, truongCA: T(ch.truongCA), ghiChu: 'Bổ sung từ phần mềm' }];
            const coSuy = [...(x._suyTruong || [])].some(k => them[k]);
            return { d, them, cb, coSuy, chon: true };
        }).filter(r => Object.keys(r.them).length || r.cb);
    }
    window.kvDTBoSungHangLoat = function () {
        if (typeof currentUser !== 'undefined' && currentUser && currentUser.role === 'can_bo_du_lieu_tp') return alert('Tài khoản chỉ được xem, không sửa hồ sơ đối tượng.');
        let m = document.getElementById('dtbsModal'); if (m) m.remove();
        document.body.insertAdjacentHTML('beforeend', `<div id="dtbsModal" class="fixed inset-0 z-[80] bg-black/70 flex items-center justify-center p-2"><div class="bg-gray-950 border border-rose-800 rounded-xl w-full max-w-5xl max-h-[92vh] flex flex-col text-xs text-gray-200">
            <div class="flex justify-between items-center px-3 py-2 border-b border-gray-800"><b class="text-rose-300">🔄 Bổ sung hàng loạt hồ sơ KV3 từ dữ liệu hộ</b><button onclick="document.getElementById('dtbsModal').remove()" class="text-lg">&times;</button></div>
            <div class="px-3 py-2 space-y-1 border-b border-gray-800"><p class="text-gray-400">Chỉ điền vào ô <b>đang trống</b> của hồ sơ, không ghi đè ô đã nhập. Lấy từ nhân khẩu cùng CCCD/họ tên + năm sinh trong hộ. Số giấy tờ trên màn hình được che.</p>
              <label class="mr-3"><input type="checkbox" id="dtbs_suy"> Bỏ các ô <span class="text-amber-300">suy theo quan hệ với chủ hộ</span> (chỉ lấy dữ liệu cha, mẹ đã nhập)</label>
              <label><input type="checkbox" id="dtbs_cb" checked> Thêm dòng <b>Cán bộ quản lý</b> (tên theo tài khoản đang đăng nhập) cho hồ sơ chưa có</label></div>
            <div id="dtbsDs" class="overflow-y-auto flex-1 px-3 py-2"></div>
            <div class="flex justify-between items-center gap-2 px-3 py-2 border-t border-gray-800"><span id="dtbsDem" class="text-gray-400"></span>
              <span class="flex gap-2"><button onclick="document.getElementById('dtbsModal').remove()" class="bg-gray-700 hover:bg-gray-600 rounded px-3 py-1.5">Đóng</button><button id="dtbsLuu" onclick="kvDTBSLuu()" class="bg-rose-700 hover:bg-rose-600 rounded px-3 py-1.5 font-bold">💾 Lưu các hồ sơ đã chọn</button></span></div></div></div>`);
        const ve = () => {
            dtbsDs = dtbsTinh(document.getElementById('dtbs_suy').checked, document.getElementById('dtbs_cb').checked);
            const el = document.getElementById('dtbsDs');
            if (!dtbsDs.length) { el.innerHTML = '<p class="p-4 text-emerald-300">✅ Không có hồ sơ nào cần bổ sung (hoặc không tìm thấy nhân khẩu tương ứng trong dữ liệu hộ).</p>'; document.getElementById('dtbsDem').textContent = ''; return; }
            el.innerHTML = `<label class="block mb-1"><input type="checkbox" id="dtbs_tatCa" checked> Chọn tất cả</label><table class="w-full border-collapse"><thead><tr class="text-gray-400 text-left"><th class="w-6"></th><th class="py-1 pr-2">Đối tượng</th><th class="py-1">Sẽ bổ sung</th></tr></thead><tbody>` +
                dtbsDs.map((r, i) => `<tr class="border-t border-gray-800 align-top"><td class="py-1"><input type="checkbox" class="dtbs_c" data-i="${i}" checked></td><td class="py-1 pr-2 whitespace-nowrap"><b>${E(r.d.hoTen)}</b><br><span class="text-gray-500">${E(r.d.dienDoiTuong || '')}</span>${r.coSuy ? '<br><span class="text-amber-300">có ô suy theo quan hệ — kiểm tra</span>' : ''}</td><td class="py-1">` +
                    Object.keys(r.them).map(k => `<span class="inline-block mr-2 mb-0.5"><span class="text-gray-400">${E((DTBS_TRUONG.find(a => a[0] === k) || [, k])[1])}:</span> ${E(DTBS_SO.includes(k) ? dtbsChe(r.them[k]) : (k === 'sinhNgay' || k === 'ngayCap') ? kvNgay(r.them[k]) : r.them[k])}</span>`).join('') +
                    (r.cb ? `<span class="inline-block text-sky-300">+ Cán bộ quản lý: ${E(r.cb[0].hoTen)} (nhận ${E(kvNgay(r.cb[0].ngayNhan))})</span>` : '') + '</td></tr>').join('') + '</tbody></table>';
            const dem = () => { const n = [...document.querySelectorAll('.dtbs_c')].filter(c => c.checked).length; document.getElementById('dtbsDem').textContent = `${n}/${dtbsDs.length} hồ sơ được chọn`; };
            document.getElementById('dtbs_tatCa').addEventListener('change', e => { document.querySelectorAll('.dtbs_c').forEach(c => { c.checked = e.target.checked; }); dem(); });
            document.querySelectorAll('.dtbs_c').forEach(c => c.addEventListener('change', dem)); dem();
        };
        document.getElementById('dtbs_suy').addEventListener('change', ve); document.getElementById('dtbs_cb').addEventListener('change', ve); ve();
    };
    window.kvDTBSLuu = async function () {
        const chon = [...document.querySelectorAll('.dtbs_c')].filter(c => c.checked).map(c => dtbsDs[+c.dataset.i]).filter(Boolean);
        if (!chon.length) return alert('Chưa chọn hồ sơ nào.');
        if (!confirm(`Ghi bổ sung vào ${chon.length} hồ sơ đối tượng? (chỉ điền ô đang trống)`)) return;
        if (typeof dbFirestore === 'undefined' || !CHE_DO_FIREBASE) return alert('Cần kết nối máy chủ để lưu.');
        const b0 = document.getElementById('dtbsLuu'); b0.disabled = true; b0.textContent = 'Đang lưu…';
        const ts = firebase.firestore.FieldValue.serverTimestamp(), email = (currentUser.email || '').toLowerCase(); let ok = 0, loi = 0, thongBao = '';
        for (let i = 0; i < chon.length; i += 300) {
            const phan = chon.slice(i, i + 300), b = dbFirestore.batch();
            phan.forEach(r => { const u = Object.assign({}, r.them, { capNhatLuc: ts, capNhatBoi: email }); if (r.cb) u.canBoQuanLy = r.cb; b.set(dbFirestore.collection('doi_tuong_quan_ly').doc(r.d.id), u, { merge: true }); });
            try { await b.commit(); ok += phan.length; } catch (e) {
                // một hồ sơ ngoài phạm vi làm hỏng cả lô → ghi lẻ từng hồ sơ
                for (const r of phan) { try { const u = Object.assign({}, r.them, { capNhatLuc: ts, capNhatBoi: email }); if (r.cb) u.canBoQuanLy = r.cb; await dbFirestore.collection('doi_tuong_quan_ly').doc(r.d.id).set(u, { merge: true }); ok++; } catch (e2) { loi++; thongBao = e2.message || e2.code; } }
            }
        }
        try { ghiNhatKy('Bổ sung hồ sơ KV3 từ dữ liệu hộ', ok + ' hồ sơ'); } catch (e) { }
        alert(`✅ Đã bổ sung ${ok} hồ sơ.` + (loi ? `\n⚠️ ${loi} hồ sơ không lưu được (${thongBao}) — thường do hồ sơ ngoài khu vực được giao.` : ''));
        const m = document.getElementById('dtbsModal'); if (m) m.remove();
    };

    // ===================== BIẾN ĐỘNG KHI NHẬP LẠI FILE (v2026.12.17) =====================
    // Sau bước "Đối chiếu trước khi nhập", so file mới với dữ liệu đang có để tự nhận ra:
    //  (1) người MỚI có trong file (chưa có trong phần mềm); (2) người tạm trú được GIA HẠN (hạn mới muộn hơn);
    //  (3) HỘ có trong phần mềm (cùng diện, cùng khu vực/Ô với file) nhưng KHÔNG còn trong file.
    // Cán bộ chọn ghi gì: hồ sơ vào Sổ thủ tục cư trú (đã giải quyết → CT13 mục IV tự cộng), biến động "Đã xóa khẩu" cho hộ không còn.
    const bdChuan = s => boDauTiengViet(T(s)).toLowerCase().replace(/\s+/g, ' ');
    const bdSo = s => String(s || '').replace(/\D/g, '');
    const bdNam = s => ((String(s || '').match(/(\d{4})/) || [])[1]) || '';
    const bdKhoaNguoi = t => { const c = bdSo(t.cccd); return c.length >= 9 ? 'c' + c : 'n' + bdChuan(t.hoTen) + '|' + bdNam(t.ngaySinh); };
    const bdConCT = t => !T(t.trangThaiBienDong) || T(t.trangThaiBienDong) === 'Đang cư trú';
    function bdLap(dsMoi, khDc) {
        const cu = (typeof danhSachHoGiaDinh !== 'undefined' ? danhSachHoGiaDinh : []);
        const ixCu = new Map(); cu.forEach(ho => (ho.thanhVien || []).forEach(t => { const k = bdKhoaNguoi(t); if (!ixCu.has(k)) ixCu.set(k, { ho, t }); }));
        const R = { moi: [], giaHan: [], vang: [], tong: 0 };
        const dien = new Set(), kv = new Set(), daKhopHo = new Set();
        dsMoi.forEach(H => {
            dien.add(T(H.dienNghiepVu) || 'Thường trú'); kv.add((typeof layNhanKhuVucTuDiaChi === 'function' ? layNhanKhuVucTuDiaChi(H.diaChi, H.phuong) : '') || 'Khu Vực 1');
            const dich = khDc && khDc.dich ? khDc.dich.get(H) : null; if (dich) daKhopHo.add(dich);
            (H.thanhVien || []).forEach(t => {
                R.tong++; const x = ixCu.get(bdKhoaNguoi(t));
                if (x) { daKhopHo.add(x.ho);
                    const d = T(H.dienNghiepVu); const hanMoi = T(t.denNgayTT) || (d === 'Tạm trú' ? T(H.ngayHetHan) : ''), hanCu = T(x.t.denNgayTT) || T(x.ho.ngayHetHan);
                    if ((d === 'Tạm trú') && hanMoi && hanCu && hanMoi > hanCu) R.giaHan.push({ H, t, hanCu, hanMoi, chon: true });
                } else R.moi.push({ H, t, dien: T(H.dienNghiepVu) || 'Thường trú', chon: false });
            });
        });
        const pv = typeof choGhiDuoc === 'function' ? choGhiDuoc : (() => true);
        cu.forEach(ho => {
            if (daKhopHo.has(ho)) return; const d = T(ho.dienNghiepVu) || 'Thường trú', k = (typeof layNhanKhuVucTuDiaChi === 'function' ? layNhanKhuVucTuDiaChi(ho.diaChi, ho.phuong) : '') || 'Khu Vực 1';
            if (!dien.has(d) || !kv.has(k)) return; let ok = true; try { ok = pv(ho); } catch (e) { } if (!ok) return;
            const tv = (ho.thanhVien || []).filter(bdConCT); if (!tv.length) return;
            R.vang.push({ ho, tv, chon: false });
        });
        R.dien = [...dien]; R.kv = [...kv];
        return R;
    }
    window.bdDoiChieu = function (dsMoi, khDc, tenFile) {
        let R; try { R = bdLap(dsMoi, khDc); } catch (e) { console.warn(e); return Promise.resolve(null); }
        if (!R.moi.length && !R.giaHan.length && !R.vang.length) return Promise.resolve(null);
        const lanDau = R.moi.length > 0.8 * R.tong && R.tong > 20;   // file nhập lần đầu: gần như toàn bộ là "mới" → không ghi thủ tục
        return new Promise(res => {
            let ov = document.getElementById('bdModal'); if (ov) ov.remove();
            ov = document.createElement('div'); ov.id = 'bdModal'; ov.style.cssText = 'position:fixed;inset:0;z-index:2147482000;background:rgba(0,0,0,.72);display:flex;align-items:center;justify-content:center;padding:10px'; document.body.appendChild(ov);
            const che = s => { s = bdSo(s); return s ? '*'.repeat(Math.max(0, s.length - 3)) + s.slice(-3) : ''; };
            const nhom = (id, tieuDe, mau, ds, dong, ghi) => !ds.length ? '' : `<details class="mb-2" ${ds.length <= 8 ? 'open' : ''}><summary class="cursor-pointer font-semibold ${mau}">${tieuDe} (${ds.length})</summary><p class="text-[11px] text-gray-400 my-1">${ghi}</p>
                <label class="text-[11px]"><input type="checkbox" data-tatca="${id}" ${ds.every(r => r.chon) ? 'checked' : ''}> Chọn tất cả</label>
                <div class="overflow-x-auto max-h-56 overflow-y-auto"><table class="w-full text-[11px]">${ds.map((r, i) => `<tr class="border-t border-gray-800"><td class="p-1 w-5"><input type="checkbox" data-nhom="${id}" data-i="${i}" ${r.chon ? 'checked' : ''}></td>${dong(r)}</tr>`).join('')}</table></div></details>`;
            ov.innerHTML = `<div style="background:#111827;color:#e5e7eb;border:1px solid #374151;border-radius:12px;max-width:860px;width:100%;max-height:92vh;display:flex;flex-direction:column">
              <div style="padding:12px 16px;border-bottom:1px solid #374151"><b class="text-base">📊 Biến động so với dữ liệu đang có</b><p class="text-[12px] text-gray-300 mt-1">File “${E(tenFile || '')}”: ${R.tong} người, diện ${E(R.dien.join(', '))}, ${E(R.kv.join(', '))}. Chọn những gì muốn ghi — dữ liệu hộ vẫn được nhập như bình thường dù không chọn gì.</p>
              ${lanDau ? '<p class="text-[12px] text-amber-300 mt-1">⚠️ Gần như mọi người trong file đều “mới” — có thể đây là lần nhập đầu tiên, nên KHÔNG ghi họ vào Sổ thủ tục.</p>' : ''}</div>
              <div style="padding:10px 16px;overflow:auto;flex:1">
              ${nhom('giaHan', '🔁 Tạm trú được gia hạn', 'text-emerald-300', R.giaHan, r => `<td class="p-1">${E(r.t.hoTen)}</td><td class="p-1 text-gray-400">${E(che(r.t.cccd))}</td><td class="p-1">${E(kvNgay(r.hanCu))} → <b>${E(kvNgay(r.hanMoi))}</b></td>`, 'Ghi mỗi người một hồ sơ “Gia hạn tạm trú — Đã giải quyết” ngày hôm nay vào Sổ thủ tục cư trú → CT13 mục IV cột 39–40 tự cộng.')}
              ${nhom('moi', '🆕 Người mới (chưa có trong phần mềm)', 'text-sky-300', R.moi, r => `<td class="p-1">${E(r.t.hoTen)}</td><td class="p-1 text-gray-400">${E(che(r.t.cccd))}</td><td class="p-1">${E(r.dien)}</td><td class="p-1 text-gray-400">${E(r.H.chuHo || '')}</td>`, 'Mặc định KHÔNG chọn. Chọn nếu đây là người mới ĐĂNG KÝ trong kỳ: ghi hồ sơ “Đăng ký thường trú/tạm trú — Đã giải quyết” ngày hôm nay (CT13 mục IV cột 1–2 hoặc 23–24). Người tạm trú có “Tạm trú từ ngày” thì CT13 đã tự đếm, không cần chọn.')}
              ${nhom('vang', '🚪 Hộ KHÔNG còn trong file', 'text-rose-300', R.vang, r => `<td class="p-1">${E(r.ho.chuHo || '')}</td><td class="p-1 text-gray-400">${E(r.ho.diaChi || '')}</td><td class="p-1">${r.tv.length} người</td>`, 'Chỉ dùng khi file là danh sách ĐẦY ĐỦ của khu vực/diện này. Chọn hộ để ghi biến động “Đã xóa khẩu” ngày hôm nay cho mọi người còn cư trú trong hộ (giữ nguyên hồ sơ, không xóa) và ghi hồ sơ xóa đăng ký vào Sổ thủ tục → CT13 mục IV tự cộng.')}
              </div>
              <div style="padding:10px 16px;border-top:1px solid #374151;display:flex;gap:8px;flex-wrap:wrap;align-items:center"><span id="bdDem" class="text-[12px] text-gray-300"></span><span style="flex:1"></span>
              <button id="bdBoQua" style="background:#4b5563;border-radius:8px;padding:6px 14px">Không ghi gì thêm, chỉ nhập</button><button id="bdTiep" style="background:#2563eb;border-radius:8px;padding:6px 14px;font-weight:600">Nhập và ghi các mục đã chọn</button></div></div>`;
            const dem = () => { const n = k => R[k].filter(r => r.chon).length; ov.querySelector('#bdDem').textContent = `Sẽ ghi: ${n('giaHan')} gia hạn, ${n('moi')} đăng ký mới, ${n('vang')} hộ xóa khẩu`; };
            ov.querySelectorAll('input[data-nhom]').forEach(c => c.addEventListener('change', () => { R[c.dataset.nhom][+c.dataset.i].chon = c.checked; dem(); }));
            ov.querySelectorAll('input[data-tatca]').forEach(c => c.addEventListener('change', () => { const k = c.dataset.tatca; R[k].forEach(r => { r.chon = c.checked; }); ov.querySelectorAll(`input[data-nhom="${k}"]`).forEach(x => { x.checked = c.checked; }); dem(); }));
            ov.querySelector('#bdBoQua').onclick = () => { ov.remove(); res(null); };
            ov.querySelector('#bdTiep').onclick = () => { ov.remove(); res({ giaHan: R.giaHan.filter(r => r.chon), moi: R.moi.filter(r => r.chon), vang: R.vang.filter(r => r.chon), tenFile }); };
            dem();
        });
    };
    // Ghi sau khi dữ liệu hộ đã nhập xong
    window.bdApDung = async function (bd) {
        if (!bd) return ''; const hom = kvHomNay(), ghiChu = 'Tự ghi khi nhập file ' + (bd.tenFile || '') + ' ngày ' + kvNgay(hom);
        let tt = 0, xk = 0, loi = 0, loiTT = '';
        const ghiTT = async r => { try { await ttLuu(Object.assign({ trangThai: 'Đã giải quyết', ngayNhan: hom, ngayXong: hom, nguon: '', ketQua: ghiChu }, r)); tt++; } catch (e) { loi++; loiTT = e.message || String(e); } };
        try { if (!ttCS.tai) await ttTaiDs(true); } catch (e) { }
        for (const r of bd.giaHan) await ghiTT({ loai: 'giahan', hoTen: T(r.t.hoTen), cccd: T(r.t.cccd), ngaySinh: T(r.t.ngaySinh), diaChi: T(r.H.diaChi), hoId: (r.H.id || ''), soNK: '1', noiDung: 'Hạn cũ ' + kvNgay(r.hanCu) + ' → hạn mới ' + kvNgay(r.hanMoi) });
        const daGhiHo = new Set();
        for (const r of bd.moi) { const tt0 = r.dien === 'Thường trú' ? 'dktt' : r.dien === 'Tạm trú' ? 'dktamtru' : r.dien === 'Lưu trú' ? 'luutru' : 'khaibao'; const k = r.H.chuHo + '|' + r.H.diaChi; const hoMoi = !daGhiHo.has(k); daGhiHo.add(k);
            await ghiTT({ loai: tt0, hoTen: T(r.t.hoTen), cccd: T(r.t.cccd), ngaySinh: T(r.t.ngaySinh), diaChi: T(r.H.diaChi), soNK: '1', hoMoi: hoMoi && T(r.t.quanHe).toLowerCase().includes('chủ hộ') }); }
        for (const r of bd.vang) {
            const ho = r.ho, d = T(ho.dienNghiepVu) || 'Thường trú';
            try {
                (ho.thanhVien || []).forEach(t => { if (bdConCT(t)) { t.trangThaiBienDong = 'Đã xóa khẩu'; t.ngayBienDong = hom; t.ghiChuBienDong = ghiChu; } });
                if (typeof luuHoLenFirestore === 'function' && typeof CHE_DO_FIREBASE !== 'undefined' && CHE_DO_FIREBASE) await luuHoLenFirestore(ho); xk++;
                await ghiTT({ loai: d === 'Thường trú' ? 'xtt' : 'xtamtru', hoTen: T(ho.chuHo), diaChi: T(ho.diaChi), hoId: ho.id || '', soNK: String(r.tv.length), hoMoi: true, lyDoXoa: '', noiDung: 'Hộ không còn trong file nhập ' + (bd.tenFile || '') });
            } catch (e) { loi++; loiTT = e.message || String(e); }
        }
        try { if (typeof ghiNhatKy === 'function') ghiNhatKy('Ghi biến động khi nhập file', `${bd.giaHan.length} gia hạn, ${bd.moi.length} đăng ký mới, ${xk} hộ xóa khẩu — ${bd.tenFile || ''}`); } catch (e) { }
        return (tt || xk ? `\n📊 Đã ghi ${tt} hồ sơ vào Sổ thủ tục cư trú` + (xk ? `, ${xk} hộ ghi biến động “Đã xóa khẩu”` : '') + ' — CT13 kỳ này tự cộng.' : '') + (loi ? `\n⚠️ ${loi} mục chưa ghi được: ${loiTT}` : '');
    };

    // ===================== TỔNG HỢP TÌNH HÌNH ĐỊA BÀN THEO KHU VỰC / Ô (v2026.12.17) =====================
    // Một bảng cho tổ trưởng, chỉ huy: mỗi khu vực (hoặc Ô) một dòng — hộ, nhân khẩu, thường trú, tạm trú (sắp/đã hết hạn), NOHN,
    // lưu trú, đối tượng, kiểm tra cư trú, sự vụ và thủ tục trong kỳ. Lấy số đúng NGÀY CUỐI KỲ như KV8/CT13; chỉ trong phạm vi
    // tài khoản được xem (CSKV thấy khu vực/Ô của mình; chỉ huy, cán bộ dữ liệu thấy toàn phường).
    function thNhom(v) {
        const theo = v.theoTH || 'kv';
        const kvCua = (x, ho) => T(x && x.khuVuc) || (ho && T(ho.khuVuc)) || (ho && typeof layNhanKhuVucTuDiaChi === 'function' ? layNhanKhuVucTuDiaChi(ho.diaChi, ho.phuong) : '') || '(Chưa rõ khu vực)';
        const oCua = (x, ho) => kvSoO(x || {}) || (ho ? kvSoO(ho) : '') || '';
        return (x, ho) => theo === 'o' ? (oCua(x, ho) || '(Chưa gắn Ô)') : theo === 'kvo' ? kvCua(x, ho) + (oCua(x, ho) ? ' — ' + oCua(x, ho) : '') : kvCua(x, ho);
    }
    function thSoLieu(c) {
        const v = c.v, tu = kvDate(v.tuNgay), den = kvDate(v.denNgay), g = thNhom(v), M = {}, h0 = den || new Date(); h0.setHours(0, 0, 0, 0);
        const r = k => (M[k] = M[k] || { ten: k, ho: 0, nk: 0, nu: 0, d14: 0, hoTT: 0, nkTT: 0, khongCT: 0, hoTam: 0, nkTam: 0, sapHet: 0, quaHan: 0, hoNOHN: 0, nkNOHN: 0, nkLT: 0, dt: 0, kt: 0, chuaKT: 0, suVu: 0, ttXong: 0, ttQua: 0 });
        const ch = c.ch;
        kyDsHo(c).forEach(ho => {
            const tv = (ho.thanhVien || []).filter(kvConCuTru); if (!tv.length) return; const x = r(g(null, ho)), d = T(ho.dienNghiepVu) || 'Thường trú';
            x.ho++; x.nk += tv.length; x.nu += tv.filter(kvNu).length; x.d14 += tv.filter(t => { const a = kvTuoi(t.ngaySinh, den); return a != null && a >= 14; }).length;
            if (d === 'Thường trú') { x.hoTT++; x.nkTT += tv.length; x.khongCT += tv.filter(t => ctKhongCuTruTT(t, ho, ch) !== null).length; }
            else if (d === 'Tạm trú') { x.hoTam++; x.nkTam += tv.length; const het = kvDate(ho.ngayHetHan); if (het) { const con = Math.round((het - h0) / 864e5); if (con < 0) x.quaHan++; else if (con <= 15) x.sapHet++; } }
            else if (d === 'NOHN') { x.hoNOHN++; x.nkNOHN += tv.length; } else if (d === 'Lưu trú') x.nkLT += tv.length;
            if (kvLanKiemTra(ho, tu, den).length) x.kt++;
            const kt = ho.ngayKiemTraGanNhat; if (!kt || (h0 - new Date(kt)) > 90 * 864e5) x.chuaKT++;
        });
        (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).forEach(d => { if (/kết thúc|chấm dứt|đã xong/i.test(T(d.trangThai))) return; const hc = kvHoCuaDT(d); r(g(d, hc && hc.ho)).dt++; });
        (c._nk || []).forEach(n => { r(g(n, null)).suVu++; });
        (c._tt || []).forEach(t => { const ho = t.hoId ? kvDsHo().find(h => h.id === t.hoId) : null; if (t.trangThai === 'Đã giải quyết' && kvTrongKy(t.ngayXong || t.ngayNhan, tu, den)) r(g(t, ho)).ttXong++; else if ((!t.trangThai || t.trangThai === 'Đang giải quyết') && t.hanTra && t.hanTra < kvHomNay()) r(g(t, ho)).ttQua++; });
        return Object.values(M).sort((a, b) => a.ten.localeCompare(b.ten, 'vi', { numeric: true }));
    }
    const TH_COT = ['ho', 'nk', 'nu', 'd14', 'hoTT', 'nkTT', 'khongCT', 'hoTam', 'nkTam', 'sapHet', 'quaHan', 'hoNOHN', 'nkNOHN', 'nkLT', 'dt', 'kt', 'chuaKT', 'suVu', 'ttXong', 'ttQua'];
    const thTong = R => { const t = { ten: 'Tổng cộng' }; TH_COT.forEach(k => { t[k] = R.reduce((s, x) => s + x[k], 0); }); return t; };
    const TH_HDR = (nhan) => [[{ t: 'TT', rs: 2 }, { t: nhan, rs: 2 }, { t: 'Đang cư trú', cs: 4 }, { t: 'Thường trú', cs: 3 }, { t: 'Tạm trú', cs: 4 }, { t: 'Nơi ở hiện nay', cs: 2 }, { t: 'Lưu trú (NK)', rs: 2 }, { t: 'Đối tượng KV3 đang QL', rs: 2 }, { t: 'Kiểm tra cư trú', cs: 2 }, { t: 'Trong kỳ', cs: 3 }],
        [{ t: 'Hộ' }, { t: 'NK' }, { t: 'Nữ' }, { t: 'Từ 14 tuổi' }, { t: 'Hộ' }, { t: 'NK' }, { t: 'NK không ở nơi ĐK' }, { t: 'Hộ' }, { t: 'NK' }, { t: 'Hết hạn ≤15 ngày' }, { t: 'Quá hạn' }, { t: 'Hộ' }, { t: 'NK' }, { t: 'Hộ đã KT trong kỳ' }, { t: 'Hộ chưa KT >90 ngày' }, { t: 'Sự vụ' }, { t: 'Thủ tục đã GQ' }, { t: 'Thủ tục quá hạn' }]];
    function thHtml(c) {
        const R = thSoLieu(c), v = c.v, nhan = v.theoTH === 'o' ? 'Ô' : 'Khu vực', t = thTong(R), fm = n => n ? Number(n).toLocaleString('vi-VN') : '0';
        let h = kvTab([{ w: 9, a: 'c', h: (c.tinh ? 'CÔNG AN ' + E(c.tinh.toUpperCase()) : '') }, { w: 16.7, a: 'r', h: '<i>' + E(c.ch.diaDanh || '') + ', ngày ' + kvNgay(v.ngay || kvHomNay()) + '</i>' }], { fs: 12 })
            + kvTab([{ w: 9, a: 'c', h: '<b>' + (c.xa ? 'CÔNG AN ' + E(c.xa.toUpperCase()) : '') + '</b>' }], { fs: 12 })
            + kvGiua('<b style="font-size:14pt">BẢNG TỔNG HỢP TÌNH HÌNH ĐỊA BÀN THEO ' + (nhan === 'Ô' ? 'Ô' : 'KHU VỰC') + '</b>', { m: '8pt 0 0 0' })
            + kvGiua(`<i>Từ ngày ${kvNgay(v.tuNgay)} đến ngày ${kvNgay(v.denNgay)} — số hộ, nhân khẩu tính tại ngày ${kvNgay(v.denNgay)}</i>`, { m: '0 0 6pt 0', fs: 11 });
        const rows = R.map((x, i) => [i + 1, E(x.ten), ...TH_COT.map(k => fm(x[k]))]);
        rows.push(['', '<b>Tổng cộng</b>', ...TH_COT.map(k => '<b>' + fm(t[k]) + '</b>')]);
        h += kvBang({ cols: [0.8, 3.2, ...TH_COT.map(() => 1.135)], hdr: TH_HDR(nhan), so: kvSo(22), rows, h: '0.6cm', fs: 9.5, fsH: 8.5, can: ['c', 'l', ...TH_COT.map(() => 'c')] });
        h += kvP('<i>Ghi chú: “NK không ở nơi ĐK” = nhân khẩu thường trú có Nơi ở hiện tại ở nơi khác; “Hết hạn ≤15 ngày”, “Quá hạn”, “Thủ tục” tính theo hộ/hồ sơ; Sự vụ theo Nhật ký địa bàn; Thủ tục theo Sổ thủ tục cư trú. Chỉ gồm phạm vi tài khoản được xem.</i>', { fs: 9.5, m: '4pt 0 0 0' });
        h += kvTab([{ w: 16 }, { w: 9.7, a: 'c', h: '<b>NGƯỜI LẬP BẢNG</b>' }], { m: '8pt 0 0 0', kn: true }) + kvP('&nbsp;', { m: '30pt 0 0 0' }) + kvTab([{ w: 16 }, { w: 9.7, a: 'c', h: T(c.ch.canBoTen) ? '<b>' + E(c.ch.canBoTen) + '</b>' : '' }]);
        c._tong = R.length + ' ' + nhan.toLowerCase() + ', ' + t.ho + ' hộ, ' + t.nk + ' nhân khẩu; ' + t.suVu + ' sự vụ, ' + t.ttXong + ' thủ tục trong kỳ';
        return h;
    }
    function thXlsx(c) {
        const R = thSoLieu(c), v = c.v, nhan = v.theoTH === 'o' ? 'Ô' : 'Khu vực', t = thTong(R), wb = new ExcelJS.Workbook();
        kvXlsSheet(wb, 'Tong hop dia ban', { tieuDe: 'BẢNG TỔNG HỢP TÌNH HÌNH ĐỊA BÀN THEO ' + nhan.toUpperCase(), phu: [`Từ ngày ${kvNgay(v.tuNgay)} đến ngày ${kvNgay(v.denNgay)}`].concat(kvXlsPhu(c, 'TH') || []),
            cols: [5, 20, ...TH_COT.map(() => 9)], hdr: TH_HDR(nhan), so: kvSo(22),
            rows: R.map((x, i) => [i + 1, x.ten, ...TH_COT.map(k => x[k])]).concat([['', 'Tổng cộng', ...TH_COT.map(k => t[k])]]) });
        return { wb, ten: 'Tong_hop_dia_ban_' + T(v.denNgay) + '.xlsx', dem: R.length + ' ' + nhan.toLowerCase() };
    }

    // ===================== SỔ TAY TRA CỨU NHANH (v2026.12.17) =====================
    // Gõ "gia hạn", "tạm vắng", "xóa thường trú"… → điều kiện, thời hạn, hồ sơ, căn cứ (Luật Cư trú 2020, VBHN 2025) và nút mở mẫu,
    // ghi hồ sơ vào Sổ thủ tục. Nội dung là TÓM TẮT để tra nhanh — khi giải quyết hồ sơ đối chiếu văn bản gốc và văn bản hướng dẫn hiện hành.
    const ST_MUC = [
        { id: 'dktt', ten: 'Đăng ký thường trú', tu: 'dang ky thuong tru dktt nhap khau chuyen den', tt: 'dktt', ct: ['CT01', 'CT04', 'CT12', 'CT08', 'CT06'],
          nd: ['Điều kiện (Điều 20): có chỗ ở hợp pháp thuộc sở hữu của mình; hoặc chỗ ở không thuộc sở hữu nhưng được chủ hộ, chủ sở hữu đồng ý trong các trường hợp vợ về ở với chồng, chồng về với vợ, con về với cha mẹ, cha mẹ về với con, người cao tuổi, người khuyết tật, người chưa thành niên về ở với người thân (k2); chỗ ở thuê, mượn, ở nhờ: được chủ sở hữu đồng ý và đủ diện tích tối thiểu do HĐND cấp tỉnh quy định, không thấp hơn 08 m² sàn/người (k3); cơ sở tín ngưỡng, tôn giáo (k4); cơ sở trợ giúp xã hội (k5); phương tiện (k6).',
              'Người chưa thành niên: phải có ý kiến đồng ý của cha, mẹ hoặc người giám hộ (Điều 20 k7).',
              'Không được đăng ký thường trú mới tại chỗ ở thuộc Điều 23 (lấn chiếm, khu vực cấm, đã có quyết định thu hồi đất, đang tranh chấp, bị tịch thu, có quyết định phá dỡ…) — trừ trường hợp vợ/chồng/con/cha mẹ về ở với nhau.',
              'Hồ sơ (Điều 21): tờ khai thay đổi thông tin cư trú (CT01) có ý kiến đồng ý của chủ hộ, chủ sở hữu (khi cần); giấy tờ chứng minh chỗ ở hợp pháp; giấy tờ chứng minh quan hệ nhân thân (nếu CSDL chưa có); hợp đồng thuê/mượn/ở nhờ đã công chứng, chứng thực và giấy tờ chứng minh đủ diện tích (trường hợp k3).',
              'Thời hạn (Điều 22 k3): 07 ngày làm việc kể từ ngày nhận đủ hồ sơ hợp lệ; từ chối phải trả lời bằng văn bản, nêu rõ lý do.',
              'Người đã đăng ký thường trú chuyển đến chỗ ở hợp pháp khác, đủ điều kiện thì phải đăng ký thường trú tại nơi ở mới trong 12 tháng (Điều 22 k4).'] },
        { id: 'tach', ten: 'Tách hộ', tu: 'tach ho', tt: 'tach', ct: ['CT01', 'CT04', 'CT12', 'CT08'],
          nd: ['Điều kiện (Điều 25 k1): người tách hộ có năng lực hành vi dân sự đầy đủ (nhiều người cùng tách thì ít nhất một người); được chủ hộ, chủ sở hữu chỗ ở đồng ý — trừ vợ, chồng đã ly hôn vẫn được cùng sử dụng chỗ ở; nơi thường trú không thuộc Điều 23.',
              'Hồ sơ (k2): tờ khai CT01 ghi rõ ý kiến đồng ý của chủ hộ, chủ sở hữu; tách hộ sau ly hôn thì kèm giấy tờ chứng minh ly hôn và việc tiếp tục được sử dụng chỗ ở.',
              'Thời hạn (k3): 05 ngày làm việc.'] },
        { id: 'xtt', ten: 'Xóa đăng ký thường trú', tu: 'xoa dang ky thuong tru xoa khau xtt vang mat 12 thang chet', tt: 'xtt', ct: ['CT04', 'CT12', 'CT08'], nut: [['📒 Sổ hồ sơ xóa ĐKTT', "typeof moSoXoaDK==='function'&&moSoXoaDK()"]],
          nd: ['Các trường hợp bị xóa (Điều 24 k1): a) chết, có quyết định của Tòa án tuyên bố mất tích hoặc đã chết; b) ra nước ngoài để định cư; c) có quyết định hủy bỏ đăng ký thường trú (Điều 35); d) vắng mặt liên tục tại nơi thường trú từ 12 tháng trở lên mà không đăng ký tạm trú ở chỗ ở khác hoặc không khai báo tạm vắng (trừ xuất cảnh không để định cư, đang chấp hành án phạt tù, biện pháp đưa vào cơ sở giáo dục bắt buộc, cai nghiện bắt buộc, trường giáo dưỡng); đ) thôi, bị tước quốc tịch, hủy quyết định cho nhập quốc tịch; e) đã chấm dứt thuê, mượn, ở nhờ mà sau 12 tháng chưa đăng ký thường trú ở chỗ ở mới; g) chỗ ở đã chuyển quyền sở hữu mà sau 12 tháng chưa đăng ký ở chỗ ở mới (trừ chủ mới đồng ý); h) không được chủ cho thuê/chủ sở hữu mới đồng ý cho giữ đăng ký; i) chỗ ở bị phá dỡ, tịch thu hoặc phương tiện đã bị xóa đăng ký.',
              'Cơ quan đã đăng ký thường trú có thẩm quyền xóa, ghi rõ lý do, thời điểm xóa trong CSDL về cư trú (k2).',
              'Chủ hộ có nghĩa vụ thông báo khi trong hộ có thành viên thuộc trường hợp bị xóa (Điều 10 k5).',
              'Phần mềm: “⚖️ Rà soát cư trú theo Luật” lọc sẵn người vắng mặt 12 tháng; KV2 lọc “có người không cư trú tại nơi ĐK thường trú”.'] },
        { id: 'dieuchinh', ten: 'Điều chỉnh thông tin cư trú (chủ hộ, hộ tịch, địa chỉ)', tu: 'dieu chinh thay doi chu ho ho tich dia gioi doi ten duong', tt: 'dieuchinh', ct: ['CT01', 'CT04', 'CT08'],
          nd: ['Trường hợp (Điều 26 k1): a) thay đổi chủ hộ; b) thay đổi thông tin hộ tịch so với CSDL về cư trú; c) thay đổi địa chỉ do điều chỉnh địa giới, đổi tên đơn vị hành chính, tên đường, cách đánh số nhà.',
              'Hồ sơ (a, b): tờ khai CT01 và giấy tờ chứng minh việc điều chỉnh. Trường hợp b: nộp trong 30 ngày kể từ ngày có quyết định thay đổi hộ tịch.',
              'Thời hạn: 03 ngày làm việc (a, b). Trường hợp c: cơ quan đăng ký cư trú tự điều chỉnh, cập nhật.'] },
        { id: 'dktamtru', ten: 'Đăng ký tạm trú', tu: 'dang ky tam tru phong tro thue nha 30 ngay', tt: 'dktamtru', ct: ['CT01', 'CT04', 'CT12', 'CT08'],
          nd: ['Ai phải đăng ký (Điều 27 k1): công dân đến sinh sống tại chỗ ở hợp pháp ngoài phạm vi đơn vị hành chính cấp xã nơi đã đăng ký thường trú để lao động, học tập hoặc mục đích khác từ 30 ngày trở lên.',
              'Thời hạn tạm trú tối đa 02 năm, được gia hạn nhiều lần (k2). Không được đăng ký tạm trú mới tại chỗ ở thuộc Điều 23 (k3).',
              'Hồ sơ (Điều 28 k1): tờ khai CT01 (người chưa thành niên phải có ý kiến đồng ý của cha, mẹ hoặc người giám hộ); giấy tờ chứng minh chỗ ở hợp pháp.',
              'Thời hạn (k2): 03 ngày làm việc.',
              'Ở dưới 30 ngày là lưu trú — xem mục Thông báo lưu trú.'] },
        { id: 'giahan', ten: 'Gia hạn tạm trú', tu: 'gia han tam tru het han tam tru', tt: 'giahan', ct: ['CT01', 'CT04', 'CT08'], nut: [['⚖️ Danh sách sắp hết hạn', 'rsMo()']],
          nd: ['Thời điểm (Điều 28 k3): trong thời hạn 15 ngày trước ngày kết thúc thời hạn tạm trú đã đăng ký, công dân phải làm thủ tục gia hạn.',
              'Hồ sơ, thủ tục như đăng ký tạm trú (CT01, giấy tờ chỗ ở hợp pháp); thời hạn giải quyết 03 ngày làm việc.',
              'Phần mềm: thanh “🛣️ Lọc thêm” ở Danh sách hộ → “Tạm trú hết hạn trong 15 ngày tới” để nhắc từng hộ; nhập lại file tạm trú thì phần mềm tự phát hiện người đã gia hạn.'] },
        { id: 'xtamtru', ten: 'Xóa đăng ký tạm trú', tu: 'xoa dang ky tam tru xoa tam tru vang mat 6 thang', tt: 'xtamtru', ct: ['CT04', 'CT08'],
          nd: ['Các trường hợp (Điều 29 k1): a) chết, mất tích; b) có quyết định hủy bỏ đăng ký tạm trú; c) vắng mặt liên tục tại nơi tạm trú từ 06 tháng trở lên mà không đăng ký tạm trú ở chỗ ở khác; d) thôi, bị tước quốc tịch; đ) đã được đăng ký thường trú tại chính nơi tạm trú; e) đã chấm dứt thuê, mượn, ở nhờ mà không đăng ký tạm trú ở chỗ ở khác; g) chỗ ở đã chuyển quyền sở hữu (trừ chủ mới đồng ý cho tiếp tục sinh sống); h) chỗ ở bị phá dỡ, tịch thu hoặc phương tiện đã bị xóa đăng ký.',
              'Cơ quan đã đăng ký tạm trú có thẩm quyền xóa, ghi rõ lý do, thời điểm xóa (k2).'] },
        { id: 'luutru', ten: 'Thông báo lưu trú', tu: 'luu tru thong bao luu tru khach o nho duoi 30 ngay', tt: 'luutru', ct: [],
          nd: ['Lưu trú là ở lại một địa điểm không phải nơi thường trú, tạm trú dưới 30 ngày (Điều 2 k6).',
              'Ai thông báo (Điều 30 k1): thành viên hộ gia đình, người đại diện cơ sở chữa bệnh, cơ sở lưu trú du lịch, cơ sở khác có chức năng lưu trú; chủ nhà vắng mặt thì người đến lưu trú tự thông báo.',
              'Thời điểm (k4): trước 23 giờ của ngày bắt đầu lưu trú; đến sau 23 giờ thì trước 08 giờ sáng hôm sau. Ông, bà, cha, mẹ, vợ, chồng, con, cháu, anh, chị, em ruột đến lưu trú nhiều lần chỉ cần thông báo một lần.',
              'Nội dung (k3): họ tên, số định danh cá nhân (hoặc CMND, hộ chiếu), lý do, thời gian, địa chỉ lưu trú. Hình thức: trực tiếp, điện thoại, phương tiện điện tử… (k2); ghi vào sổ tiếp nhận lưu trú (k5).',
              'Lưu trú quá 30 ngày → hướng dẫn đăng ký tạm trú (Rà soát cư trú theo Luật có danh sách).'] },
        { id: 'tamvang', ten: 'Khai báo tạm vắng', tu: 'tam vang khai bao tam vang di khoi dia phuong an treo quan che', tt: 'tamvang', ct: ['CT03'], nut: [['📨 Thông báo đối tượng di chuyển', "ctMo('TBDC')"]],
          nd: ['Phải khai báo TRƯỚC khi đi, khi đi khỏi phạm vi cấp xã nơi đang cư trú từ 01 ngày trở lên (Điều 31 k1 a, b): bị can, bị cáo đang tại ngoại; người bị kết án phạt tù chưa có quyết định thi hành án hoặc đang tại ngoại, được hoãn, tạm đình chỉ; người được hưởng án treo đang trong thời gian thử thách; người chấp hành án phạt quản chế, cải tạo không giam giữ; người được tha tù trước thời hạn có điều kiện đang thử thách; người chấp hành biện pháp xử lý chuyển hướng tại cộng đồng; người chấp hành biện pháp giáo dục tại xã, phường; người phải đưa vào cơ sở giáo dục bắt buộc, cai nghiện bắt buộc, trường giáo dưỡng nhưng đang được hoãn, tạm đình chỉ; người bị quản lý trong thời gian làm thủ tục áp dụng các biện pháp đó.',
              'Hồ sơ (k2): đề nghị khai báo tạm vắng (CT03) và văn bản đồng ý của cơ quan có thẩm quyền giám sát, quản lý, giáo dục người đó. Thời hạn: 01 ngày làm việc, phức tạp không quá 02 ngày làm việc.',
              'Điểm c: đi khỏi đơn vị hành chính cấp huyện từ 03 tháng liên tục trở lên đối với người trong độ tuổi thực hiện nghĩa vụ quân sự hoặc đang phải thực hiện nghĩa vụ khác với Nhà nước — đối chiếu văn bản hiện hành về phạm vi đơn vị hành chính sau sắp xếp.',
              'Điểm d: đi khỏi cấp xã nơi thường trú từ 12 tháng liên tục trở lên (trừ đã đăng ký tạm trú ở nơi mới hoặc đã xuất cảnh). Điểm c, d được khai báo trực tiếp hoặc qua điện thoại, phương tiện điện tử (k3); người chưa thành niên thì cha, mẹ, người giám hộ khai báo.',
              'Nội dung (k4): họ tên, số định danh, lý do, thời gian tạm vắng, địa chỉ nơi đến.'] },
        { id: 'khaibao', ten: 'Khai báo thông tin cư trú (người không có nơi thường trú, tạm trú)', tu: 'khai bao thong tin cu tru noi o hien tai nohn chua dang ky', tt: 'khaibao', ct: ['CT01', 'CT04'],
          nd: ['Người không có nơi thường trú, tạm trú do không đủ điều kiện đăng ký: nơi cư trú là nơi ở hiện tại; phải khai báo thông tin về cư trú tại nơi ở hiện tại (Điều 19 k1).',
              'Thời hạn kiểm tra, xác minh: chưa có thông tin trong CSDL — 30 ngày (phức tạp không quá 60 ngày) (k3); đã có thông tin — 05 ngày làm việc (k4). Sau đó cập nhật nơi ở hiện tại và thông báo cho người khai báo (k5).',
              'Khi đủ điều kiện thì phải làm thủ tục đăng ký thường trú, tạm trú (k6).',
              'Phần mềm: hộ diện “NOHN” (Nơi ở hiện nay); KV2 lọc diện “Nơi ở hiện nay”.'] },
        { id: 'xacnhan', ten: 'Xác nhận thông tin về cư trú', tu: 'xac nhan cu tru ct07 giay xac nhan', tt: 'xacnhan', ct: ['CT07'],
          nd: ['Công dân được cơ quan đăng ký cư trú trong cả nước, không phụ thuộc nơi cư trú, xác nhận thông tin về cư trú khi có yêu cầu (Điều 8 k3).',
              'Thời hạn theo TT 116/2026/TT-BCA: ½ ngày làm việc nếu thông tin có trong CSDL; 03 ngày làm việc nếu phải xác minh (kiểm tra lại với văn bản hiện hành).'] },
        { id: 'chuho', ten: 'Chủ hộ — quyền, nghĩa vụ', tu: 'chu ho thanh vien ho gia dinh', tt: 'dieuchinh', ct: ['CT01'],
          nd: ['Những người cùng ở một chỗ ở hợp pháp, có quan hệ ông bà, cha mẹ, vợ chồng, con, anh chị em ruột, cháu ruột có thể đăng ký theo hộ gia đình; người khác đủ điều kiện cũng được đăng ký vào cùng hộ (Điều 10 k1, k2).',
              'Chủ hộ do thành viên thống nhất đề cử (người có năng lực hành vi dân sự đầy đủ); không đề cử được thì Tòa án quyết định; hộ một người thì người đó là chủ hộ (k4).',
              'Chủ hộ phải thông báo với cơ quan đăng ký cư trú khi trong hộ có thành viên thuộc trường hợp bị xóa đăng ký thường trú, tạm trú (k5).'] },
        { id: 'hanche', ten: 'Người bị hạn chế quyền tự do cư trú', tu: 'han che quyen tu do cu tru cam di khoi noi cu tru doi tuong', tt: '', ct: ['CT03'], nut: [['🗂️ Quản lý đối tượng KV3', "typeof moModalDoiTuong==='function'&&moModalDoiTuong()"]],
          nd: ['Điều 4 k2: người bị áp dụng biện pháp cấm đi khỏi nơi cư trú, tạm giữ, tạm giam; người bị kết án phạt tù chưa thi hành hoặc đang tại ngoại, được hoãn, tạm đình chỉ; án treo đang thử thách; đang chấp hành án phạt tù, cấm cư trú, quản chế, cải tạo không giam giữ; tha tù trước hạn có điều kiện đang thử thách; người chấp hành biện pháp giáo dục tại xã, đưa vào cơ sở giáo dục bắt buộc, cai nghiện bắt buộc, trường giáo dưỡng (kể cả đang được hoãn, tạm đình chỉ, đang làm thủ tục); người bị cách ly phòng dịch; địa bàn có tình trạng khẩn cấp…',
              'Nội dung, thời gian hạn chế thực hiện theo bản án, quyết định có hiệu lực hoặc theo luật liên quan (k3).'] },
        { id: 'camcu', ten: 'Hành vi bị nghiêm cấm về cư trú (lưu ý cán bộ)', tu: 'nghiem cam hanh vi cam can bo', tt: 'xuly', ct: [],
          nd: ['Điều 7 (một số khoản liên quan trực tiếp đến cán bộ): không tiếp nhận, trì hoãn tiếp nhận hồ sơ hoặc nhũng nhiễu; không thực hiện hoặc thực hiện không đúng thời hạn khi hồ sơ đủ điều kiện; xóa đăng ký trái quy định (k4); tự đặt thời hạn, thủ tục, giấy tờ, biểu mẫu trái quy định, làm sai lệch thông tin, sổ sách, hồ sơ (k6); giải quyết đăng ký khi biết rõ người đăng ký không sinh sống tại chỗ ở đó (k11); truy nhập, khai thác, thay đổi, phát tán, cung cấp trái phép thông tin trong CSDL về cư trú (k13).',
              'Phía công dân: làm giả, sử dụng giấy tờ giả; khai man điều kiện; mua bán, cho thuê, cho mượn giấy tờ về cư trú (k9); đồng ý cho người khác đăng ký vào chỗ ở của mình để vụ lợi hoặc khi thực tế không sinh sống (k12).'] }
    ];
    window.stMo = function (tim) {
        let m = document.getElementById('stModal'); if (m) m.remove();
        document.body.insertAdjacentHTML('beforeend', `<div id="stModal" class="fixed inset-0 z-[80] bg-black/70 flex items-center justify-center p-2"><div class="bg-gray-950 border border-sky-800 rounded-xl w-full max-w-4xl max-h-[92vh] flex flex-col text-[13px] text-gray-200">
            <div class="flex justify-between items-center px-3 py-2 border-b border-gray-800"><b class="text-sky-300">📖 Sổ tay tra cứu nhanh — đăng ký, quản lý cư trú</b><button onclick="document.getElementById('stModal').remove()" class="text-lg">&times;</button></div>
            <div class="px-3 py-2 border-b border-gray-800"><input id="stTim" placeholder="Gõ để tìm: gia hạn, tạm vắng, xóa thường trú, lưu trú, tách hộ, chủ hộ…" class="w-full bg-gray-900 border border-gray-700 rounded px-2 py-1.5 text-white">
              <p class="text-[11px] text-gray-500 mt-1">Tóm tắt theo Luật Cư trú số 68/2020/QH14 (văn bản hợp nhất 2025) để tra nhanh. Khi giải quyết hồ sơ, đối chiếu văn bản gốc và văn bản hướng dẫn hiện hành.</p></div>
            <div id="stDs" class="overflow-y-auto flex-1 px-3 py-2 space-y-2"></div></div></div>`);
        const ve = () => {
            const q = boDauTiengViet(T(document.getElementById('stTim').value)).toLowerCase().split(/\s+/).filter(Boolean);
            const bd = x => boDauTiengViet(x).toLowerCase(), cau = q.join(' ');
            const diem = x => { const tde = bd(x.ten + ' ' + x.tu); if (cau && tde.includes(cau)) return 3; if (q.every(w => tde.includes(w))) return 2; return q.every(w => bd(x.ten + ' ' + x.tu + ' ' + x.nd.join(' ')).includes(w)) ? 1 : 0; };
            const ds = !q.length ? ST_MUC : ST_MUC.map(x => [x, diem(x)]).filter(a => a[1]).sort((a, b) => b[1] - a[1]).map(a => a[0]);
            document.getElementById('stDs').innerHTML = ds.length ? ds.map(x => {
                const L = x.tt ? ttLoai(x.tt) : null;
                const nut = [...(x.tt ? [[`📑 Ghi hồ sơ “${L.ten}” vào Sổ thủ tục`, `document.getElementById('stModal').remove();ttMoSo({moi:true,loai:'${x.tt}'})`]] : []), ...x.ct.map(c => ['📝 Mở mẫu ' + c, `document.getElementById('stModal').remove();ctMo('${c}')`]), ...(x.nut || []).map(n => [n[0], `document.getElementById('stModal').remove();${n[1]}`])];
                return `<details class="bg-gray-900/60 border border-gray-800 rounded" ${ds.length <= 2 ? 'open' : ''}><summary class="cursor-pointer px-2 py-1.5 font-semibold text-sky-200">${E(x.ten)}${L && L.han ? `<span class="ml-2 text-[11px] text-amber-300 font-normal">hạn giải quyết: ${L.han < 1 ? '½' : L.han} ngày làm việc</span>` : ''}</summary>
                    <ul class="list-disc pl-6 pr-2 py-1 space-y-1">${x.nd.map(t => `<li>${E(t)}</li>`).join('')}</ul>
                    <div class="flex flex-wrap gap-1.5 px-2 pb-2">${nut.map(n => `<button onclick="${E(n[1])}" class="bg-gray-700 hover:bg-gray-600 rounded px-2 py-1 text-[12px]">${E(n[0])}</button>`).join('')}</div></details>`;
            }).join('') : '<p class="text-gray-400 p-3">Không tìm thấy mục phù hợp. Thử từ khóa khác (VD: “tạm trú”, “vắng mặt”).</p>';
        };
        const el = document.getElementById('stTim'); el.value = tim || ''; el.addEventListener('input', ve); ve(); setTimeout(() => el.focus(), 50);
    };

    // ===================== MẪU KHẮC PHỤC SỐ HÓA HỒ SƠ CƯ TRÚ BỊ RỖNG (v2026.12.18) =====================
    // Chỉ dùng để lập lại tài liệu cho hồ sơ cư trú (tàng thư) bị rỗng khi số hóa. Chọn mẫu theo THỜI ĐIỂM ĐĂNG KÝ THƯỜNG TRÚ:
    //   trước 01/7/2021 (Luật Cư trú 2006, sổ hộ khẩu) → HK02 – Phiếu báo thay đổi hộ khẩu, nhân khẩu (TT 36/2014/TT-BCA);
    //   từ 01/7/2021 (Luật Cư trú 2020)               → CT01 – Tờ khai thay đổi thông tin cư trú (TT 56/2021/TT-BCA).
    // Ngày ký để trống mặc định (không tự ghi lùi ngày); người cùng thay đổi = người trong hộ có cùng ngày đăng ký thường trú.
    const SH_MOC1 = '2021-07-01';
    // ngày ĐK thường trú: trường ngayDangKyTT; nếu chưa có → tìm trong "Thông tin khác" (cột chưa ghép khi nhập file cũ)
    function shNgayDK(tv, ho) {
        if (!tv) return ''; if (T(tv.ngayDangKyTT)) return T(tv.ngayDangKyTT);
        const o = tv.thongTinThem; if (!o || typeof o !== 'object' || T(ho && ho.dienNghiepVu || 'Thường trú') !== 'Thường trú') return '';
        const k = Object.keys(o).find(k => /ngày.*(đăng ký|đk|chuyển đến|nhập khẩu)|(đăng ký|đk).*thường trú/i.test(k) && !/tạm|hết hạn|cấp/i.test(k));
        if (!k) return ''; const iso = typeof nxNgayISO === 'function' ? nxNgayISO(o[k]) : (window.ngayVN ? window.ngayVN.sangISO(String(o[k])) : '');
        return /^\d{4}-\d{2}-\d{2}$/.test(iso || '') ? iso : '';
    }
    function shMauChoNgay(ngay, moc2) {
        if (!ngay) return { ma: '', ten: 'Chưa rõ ngày ĐK thường trú — cần bổ sung trước' };
        if (moc2 && ngay >= moc2) return { ma: 'CT01', ten: 'CT01 (TT 116/2026)' };
        return ngay < SH_MOC1 ? { ma: 'HK02', ten: 'HK02 (TT 36/2014)' } : { ma: 'CT01C', ten: 'CT01 (TT 56/2021)' };
    }
    const SH_HT = [['', '(chưa rõ)'], ['Đăng ký khai sinh', 'Đăng ký khai sinh (đăng ký thường trú cho trẻ em)'], ['Chuyển đến', 'Chuyển đến từ nơi khác'], ['Tách hộ', 'Tách hộ'], ['Nhập hộ', 'Nhập hộ (về ở với người thân)'], ['Đăng ký lại', 'Đăng ký lại / cấp lại'], ['Khác', 'Khác']];
    window.SH_HT = SH_HT;
    function shNoiDung(ho, tv) {
        const ht = T(tv.hinhThucDKTT), tr = T(tv.noiTTTruoc), ngay = shNgayDK(tv, ho);
        let s = 'Đăng ký thường trú tại ' + T(ho && ho.diaChi || '');
        if (ht === 'Chuyển đến' || tr) s += tr ? ' (chuyển đến từ ' + tr + ')' : ' (chuyển đến)';
        else if (ht === 'Đăng ký khai sinh') s = 'Đăng ký thường trú cho trẻ em (đăng ký khai sinh) tại ' + T(ho && ho.diaChi || '');
        else if (ht === 'Tách hộ') s = 'Tách hộ, đăng ký thường trú tại ' + T(ho && ho.diaChi || '');
        else if (ht === 'Nhập hộ') s += ' (nhập vào hộ ' + T((ctChuHo(ho) || {}).hoTen || '') + ')';
        return s + (ngay ? ', ngày ' + kvNgay(ngay) : '') + '.';
    }
    // người trong hộ cùng thay đổi: cùng ngày đăng ký thường trú (trừ chính người đó)
    function shCungThayDoi(ho, tv, v) {
        let ds = [];
        if (v.cungNgay !== false && ho) {   // có ngày ĐKTT → người cùng ngày; chưa rõ ngày (hoặc lập theo hộ) → toàn bộ người đang cư trú của hộ
            const n = shNgayDK(tv, ho);
            ds = (ho.thanhVien || []).filter(t => t !== tv && kvConCuTru(t) && (v.cungTatCa || !n || shNgayDK(t, ho) === n));
        }
        String(v.tvKhac || '').split(/\n+/).map(T).filter(Boolean).forEach(x => { const a = x.split(';').map(T); ds.push({ hoTen: a[0], ngaySinh: a[1], gioiTinh: a[2], cccd: a[3], quanHe: a[4], _qhNguoi: a[5] || '' }); });
        return ds;
    }
    // HK02 (thời kỳ sổ hộ khẩu) ghi số CMND: mặc định CHỈ số CMND cũ; chưa có → để chấm ghi tay (hoặc chọn ghi số CCCD/định danh)
    const shCMND = (t, v) => T(t && t.cmnd) || (v && v.soHK02 === 'cccd' ? T(t && (t.cccd || t.soDinhDanh)) : '');
    const shQHNguoi = (tvChinh, t) => t._qhNguoi || (/chủ hộ/i.test(T(tvChinh && tvChinh.quanHe)) ? T(t.quanHe) : '');
    const shMauGoc = (ma, tt, ngay) => kvP(`<i>Mẫu ${ma} ban hành theo TT số ${tt} ngày ${ngay}</i>`, { a: 'right', fs: 10, m: '0 0 4pt 0' }) + ctQuocHieu({ m: '0' });
    const shNgayKy = (c, n) => { const v = c.v; return v.ngayKy ? '<i>' + kvNgayDong(c, v.ngayKy) + '</i>' : '<i>……, ngày….tháng….năm…</i>'; };

    // ---------- CT01 — TỜ KHAI THAY ĐỔI THÔNG TIN CƯ TRÚ (TT 56/2021/TT-BCA) ----------
    function ct01cHtml(c) {
        const v = c.v, { ho, tv, d } = ctNguoi(c), chu = ctChuHo(ho), S = n => c.ct ? `<sup>(${n})</sup>` : '';
        let h = shMauGoc('CT01', '56/2021/TT-BCA', '15/5/2021');
        h += ctTieuDe('TỜ KHAI THAY ĐỔI THÔNG TIN CƯ TRÚ', '4pt 0 6pt 0');
        h += kvTab([{ w: 1.3 }, { w: 14.7, h: `Kính gửi${S(1)}: ` + E(v.kinhGui), ld: true }], { m: '0 0 4pt 0' });
        h += ctD('1. Họ, chữ đệm và tên: ' + E(T(d.hoTen).toUpperCase()));
        h += kvTab([{ w: 10.4, h: '2. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay) }, { w: 5.6, h: '3. Giới tính: ' + E(d.gioiTinh), ld: true }], { m: '0 0 3pt 0' });
        h += ctO12('4. Số định danh cá nhân/CMND:', d.soDinhDanh || (tv && tv.cmnd), 6.4);
        h += ctD2('5. Số điện thoại liên hệ: ' + E(d.soDienThoai), 9.6, '6. Email: ' + E(d.email));
        h += ctD('7. Nơi thường trú: ' + E(v.noiTTGhi || d.noiThuongTru || (ho && T(ho.dienNghiepVu) === 'Thường trú' ? ho.diaChi : '')));
        h += ctD('8. Nơi tạm trú: ' + E(d.noiTamTru));
        h += ctD('9. Nơi ở hiện tại: ' + E(T(tv && tv.noiOHienTai) || (ho ? ho.diaChi : '')));
        h += ctD('10. Nghề nghiệp, nơi làm việc: ' + E([tv && tv.ngheNghiep, tv && tv.noiLamViec].filter(T).join(', ') || d.ngheNghiep));
        h += ctD2('11. Họ, chữ đệm và tên chủ hộ: ' + E(chu ? chu.hoTen : ''), 9.4, '12. Quan hệ với chủ hộ: ' + E(tv ? tv.quanHe : ''));
        h += ctO12('<span style="font-size:11.5pt">13. Số định danh cá nhân/CMND của chủ hộ:</span>', chu ? (chu.cccd || chu.cmnd) : '', 8.5);
        h += ctDoan(`14. Nội dung đề nghị${S(2)}:`, T(v.noiDung) || (ho && tv ? shNoiDung(ho, tv) : ''), 2);
        h += kvP('15. Những thành viên trong hộ gia đình cùng thay đổi:', { m: '4pt 0 3pt 0' });
        const ds = shCungThayDoi(ho, tv, v), rows = ds.map((t, i) => [i + 1, E(T(t.hoTen)), E(kvNgay(t.ngaySinh)), E(T(t.gioiTinh)), E(ctSo(t.cccd || t.cmnd)), E([t.ngheNghiep, t.noiLamViec].filter(T).join(', ')), E(T(t.quanHe)), E(shQHNguoi(tv, t))]);
        while (rows.length < 6) rows.push(['', '', '', '', '', '', '', '']);
        h += kvBang({ cols: [4.6, 17.5, 9.6, 6.3, 16.6, 25.6, 10.7, 9.1], hdr: [[{ t: 'TT' }, { t: 'Họ, chữ đệm và tên' }, { t: 'Ngày, tháng, năm sinh' }, { t: 'Giới tính' }, { t: 'Số định danh cá nhân/CMND' }, { t: 'Nghề nghiệp, nơi làm việc' }, { t: 'Quan hệ với chủ hộ' }, { t: 'Quan hệ với người có thay đổi' }]], rows, h: '0.55cm', fs: 10, fsH: 9.5, can: ['c', 'l', 'c', 'c', 'c', 'l', 'c', 'c'] });
        const nk = shNgayKy(c);
        const nk4 = c.v.ngayKy ? nk : '<i>…, ngày…tháng…năm…</i>';
        h += ctKy(c, [{ w: 3.7 }, { w: 4.4 }, { w: 4.3 }, { w: 3.6 }], [[nk4, nk4, nk4, nk4],
            [`<b>Ý KIẾN CỦA CHỦ HỘ${S(3)}</b>`, '<b>Ý KIẾN CỦA CHỦ SỞ HỮU</b>', '<b>Ý KIẾN CỦA CHA, MẸ</b>', '<b>NGƯỜI KÊ KHAI</b>'],
            ['<i>(Ghi rõ nội dung và ký,</i>', '<b>HOẶC NGƯỜI ĐẠI DIỆN</b>', `<b>HOẶC NGƯỜI GIÁM HỘ${S(4)}</b>`, '<i>(Ký, ghi rõ họ tên)</i>'],
            ['<i>ghi rõ họ tên)</i>', `<b>CHỖ Ở HỢP PHÁP${S(3)}</b>`, '<i>(Ký, ghi rõ họ tên)</i>', ''],
            ['', '<i>(Ký, ghi rõ họ tên)</i>', '', '']].concat(ctTrong(4)), { fs: 8.5 });
        if (c.ct) h += ctChuThich(c, ['Cơ quan đăng ký cư trú.', 'Ghi rõ ràng, cụ thể nội dung đề nghị. Ví dụ: đăng ký thường trú; đăng ký tạm trú; tách hộ; xác nhận thông tin về cư trú…',
            'Áp dụng đối với các trường hợp quy định tại khoản 2, khoản 3, khoản 4, khoản 5, khoản 6 Điều 20; khoản 1 Điều 25 Luật Cư trú; điểm a khoản 1 Điều 26 Luật Cư trú.',
            'Áp dụng đối với trường hợp người chưa thành niên, người hạn chế hành vi dân sự, người không đủ năng lực hành vi dân sự có thay đổi thông tin về cư trú.'], 10);
        c._tong = shGhiChu(ho, tv, v);
        return h;
    }
    // ---------- HK02 — PHIẾU BÁO THAY ĐỔI HỘ KHẨU, NHÂN KHẨU (TT 36/2014/TT-BCA) ----------
    function hk02Html(c) {
        const v = c.v, { ho, tv, d } = ctNguoi(c), chu = ctChuHo(ho), S = n => c.ct ? `<sup>(${n})</sup>` : '';
        let h = shMauGoc('HK02', '36/2014/TT-BCA', '09/9/2014');
        h += ctTieuDe('PHIẾU BÁO THAY ĐỔI HỘ KHẨU, NHÂN KHẨU', '4pt 0 2pt 0');
        h += kvGiua('Kính gửi: ' + (T(v.kinhGui) ? E(v.kinhGui) : '…………………………………….'), { m: '0 0 6pt 0' });
        // I. người viết phiếu báo: để trống khi chính người có thay đổi viết (Ghi chú cuối mẫu)
        const nv = v.nguoiViet !== 'tuViet' && chu ? chu : null;   // mặc định: chủ hộ là người viết phiếu báo (kể cả khi chủ hộ là người có thay đổi)
        h += kvP('<b>I. Thông tin về người viết phiếu báo</b>', { m: '0 0 2pt 0' });
        h += ctD2(`1. Họ và tên${S(1)}: ` + E(nv ? T(nv.hoTen).toUpperCase() : ''), 10.6, '2. Giới tính: ' + E(nv ? nv.gioiTinh : ''));
        h += ctD2('3. CMND số: ' + E(nv ? ctSo(shCMND(nv, v)) : ''), 7.6, '4. Hộ chiếu số: ');
        // (v2026.12.45) mục I.5 và II.11 “Nơi thường trú” mặc định để trống — tránh trùng lặp khi đăng ký thường trú; chọn “Ghi nơi thường trú” nếu cần
        h += ctD('5. Nơi thường trú: ' + E(v.ghiNoiTT && nv && ho ? ho.diaChi : ''));
        h += ctD('6. Địa chỉ chỗ ở hiện nay: ' + E(nv && ho ? (T(nv.noiOHienTai) || ho.diaChi) : '') + (nv && T(nv.sdt) ? ' — Số điện thoại liên hệ: ' + E(nv.sdt) : '')) + (nv && T(nv.sdt) ? '' : ctD2('', 8.4, 'Số điện thoại liên hệ: '));
        h += kvP('<b>II. Thông tin về người có thay đổi hộ khẩu, nhân khẩu</b>', { m: '2pt 0 2pt 0' });
        h += ctD2(`1. Họ và tên${S(1)}: ` + E(T(d.hoTen).toUpperCase()), 10.6, '2. Giới tính: ' + E(d.gioiTinh));
        h += kvTab([{ w: 7.2, h: '3. Ngày, tháng, năm sinh: ' + ctNgay3(d.sinhNgay) }, { w: 3.4, h: '4. Dân tộc: ' + E(d.danToc), ld: true }, { w: 5.4, h: '5. Quốc tịch: ' + E(d.quocTich), ld: true }], { m: '0 0 3pt 0' });
        h += ctD2('6. CMND số: ' + E(ctSo(shCMND(tv, v) || (v.soHK02 === 'cccd' ? d.soDinhDanh : ''))), 7.6, '7. Hộ chiếu số: ' + E(T(tv && tv.hoChieu)));
        h += ctD('8. Nơi sinh: ' + E(T(tv && (tv.noiSinh || tv.noiDKKS)) || d.noiDKKS));
        h += ctD('9. Nguyên quán: ' + E(d.queQuan));
        h += ctD('10. Nghề nghiệp, nơi làm việc: ' + E([tv && tv.ngheNghiep, tv && tv.noiLamViec].filter(T).join(', ') || d.ngheNghiep));
        h += ctD('11. Nơi thường trú: ' + E(T(v.noiTTGhi) || (v.ghiNoiTT ? (ho && T(ho.dienNghiepVu) === 'Thường trú' ? ho.diaChi : d.noiThuongTru) : '')));
        h += ctD('12. Địa chỉ chỗ ở hiện nay: ' + E(T(tv && tv.noiOHienTai) || (ho ? ho.diaChi : '')) + (T(d.soDienThoai) ? ' — Số điện thoại liên hệ: ' + E(d.soDienThoai) : '')) + (T(d.soDienThoai) ? '' : ctD2('', 8.4, 'Số điện thoại liên hệ: '));
        h += ctD2('13. Họ và tên chủ hộ: ' + E(chu ? chu.hoTen : ''), 9.6, '14. Quan hệ với chủ hộ: ' + E(tv ? tv.quanHe : ''));
        h += ctDoan(`15. Nội dung thay đổi hộ khẩu, nhân khẩu${S(2)}:`, T(v.noiDung) || (ho && tv ? shNoiDung(ho, tv) : ''), 2);
        h += kvP('16. Những người cùng thay đổi:', { m: '3pt 0 3pt 0' });
        const ds = shCungThayDoi(ho, tv, v), rows = ds.map((t, i) => [i + 1, E(T(t.hoTen)), E(kvNgay(t.ngaySinh)), E(T(t.gioiTinh)), E(T(t.noiSinh || t.noiDKKS)), E(T(t.ngheNghiep)), E(T(t.danToc)), E(T(t.quocTich)), E(ctSo(shCMND(t, v))), E(shQHNguoi(tv, t))]);
        while (rows.length < 7) rows.push(['', '', '', '', '', '', '', '', '', '']);
        h += kvBang({ cols: [5.7, 19.6, 9.6, 7.2, 7.2, 10.4, 7, 8.5, 9.7, 10.5], hdr: [[{ t: 'TT' }, { t: 'Họ và tên' }, { t: 'Ngày, tháng, năm sinh' }, { t: 'Giới tính' }, { t: 'Nơi sinh' }, { t: 'Nghề nghiệp' }, { t: 'Dân tộc' }, { t: 'Quốc tịch' }, { t: 'CMND số (hoặc Hộ chiếu số)' }, { t: 'Quan hệ với người có thay đổi' }]], rows, h: '0.5cm', fs: 10, fsH: 9.5, can: ['c', 'l', 'c', 'c', 'l', 'l', 'c', 'c', 'c', 'c'] });
        const nk = shNgayKy(c);
        h += ctKy(c, [{ w: 8.2 }, { w: 7.8 }], [[nk, nk], [`<b>Ý KIẾN CỦA CHỦ HỘ${S(3)}</b>`, '<b>NGƯỜI VIẾT PHIẾU BÁO</b>'], ['<i>(Ghi rõ nội dung và ký, ghi rõ họ tên)</i>', '<i>(Ký, ghi rõ họ tên)</i>']].concat(ctTrong(4)), { fs: 12 });
        const xn = String(v.xacNhan || '').split(/\n+/).map(T).filter(Boolean);
        h += kvTab([{ w: 16, h: `<b>XÁC NHẬN CỦA CÔNG AN${S(4)}:</b> ` + E(xn[0] || ''), ld: true }], { m: '6pt 0 2pt 0' });
        xn.slice(1).forEach(x => { h += kvP(E(x), { a: 'justify', m: '0 0 2pt 0' }); });
        if (!xn.length) h += ctCham(5);
        h += ctKy(c, [{ w: 8 }, { w: 8 }], [['', nk], ['', '<b>TRƯỞNG CÔNG AN</b>' + (T(v.tenCA) ? ' ' + E(v.tenCA) : ':……….')], ['', '<i>(Ký, ghi rõ họ tên và đóng dấu)</i>']].concat(ctTrong(4)), { fs: 12, m: '4pt 0 0 0' });
        if (c.ct) {
            h += kvP('____________', { m: '6pt 0 0 0', fs: 10 });
            ['(1) Viết chữ in hoa đủ dấu', '(2) Ghi tóm tắt nội dung thay đổi hộ khẩu, nhân khẩu. Ví dụ: đăng ký thường trú, tạm trú; thay đổi nơi đăng ký thường trú, tạm trú; tách sổ hộ khẩu; điều chỉnh những thay đổi trong sổ hộ khẩu ...',
                '(3) Ghi rõ ý kiến của chủ hộ là đồng ý cho đăng ký thường trú, đăng ký tạm trú hoặc đồng ý cho tách sổ hộ khẩu; chủ hộ ký và ghi rõ họ tên, ngày, tháng, năm.',
                '(4) Áp dụng đối với trường hợp: Xác nhận việc công dân trước đây đã đăng ký thường trú và trường hợp cấp lại sổ hộ khẩu do bị mất.',
                '<b><i>Ghi chú:</i></b>&nbsp;Trường hợp người viết phiếu báo cũng là người có thay đổi hộ khẩu, nhân khẩu thì công dân chỉ cần kê khai những nội dung quy định tại mục II'].forEach(x => { h += kvP(x, { a: 'justify', fs: 10, m: '0 0 1pt 0' }); });
        }
        c._tong = shGhiChu(ho, tv, v) + (tv && !T(tv.cmnd) ? ' — ⚠️ chưa có số CMND cũ (Chi tiết hộ → ℹ️, hoặc quét QR CCCD gắn chip)' : '');
        return h;
    }
    function shGhiChu(ho, tv, v) {
        if (!tv) return 'Chọn nhân khẩu cần lập lại hồ sơ';
        const n = shNgayDK(tv, ho), m = shMauChoNgay(n, v.mocTT116);
        return (n ? 'Đăng ký thường trú ngày ' + kvNgay(n) + ' → mẫu phù hợp: ' + m.ten : '⚠️ Chưa rõ ngày đăng ký thường trú — bổ sung ở Chi tiết hộ (ℹ️) trước khi lập lại hồ sơ') + '; ' + shCungThayDoi(ho, tv, v).length + ' người cùng thay đổi';
    }
    // ---------- Danh sách khắc phục số hóa: mỗi nhân khẩu thường trú → ngày ĐKTT, hình thức, mẫu phù hợp ----------
    function shDs(c) {
        const v = c.v, kq = [];
        kvLocHo(kvDsHo(), v, c).filter(ho => (T(ho.dienNghiepVu) || 'Thường trú') === 'Thường trú').forEach(ho => (ho.thanhVien || []).filter(kvConCuTru).forEach(tv => {
            const n = shNgayDK(tv, ho), m = shMauChoNgay(n, v.mocTT116);
            if (v.chiThieu && n) return; if (v.chiMau && m.ma !== v.chiMau) return; if (v.chiThieuCM && T(tv.cmnd)) return;
            kq.push({ ho, tv, n, m, cung: n ? (ho.thanhVien || []).filter(t => t !== tv && shNgayDK(t, ho) === n).length : 0 });
        }));
        kq.sort((a, b) => kvSoSanhNha(false)(a.ho, b.ho) || (a.n || '9').localeCompare(b.n || '9'));
        return kq;
    }
    function shDsHtml(c) {
        const v = c.v, ds = shDs(c), thieu = ds.filter(x => !x.n).length;
        let h = kvGiua('<b style="font-size:14pt">DANH SÁCH NHÂN KHẨU THƯỜNG TRÚ — KHẮC PHỤC SỐ HÓA HỒ SƠ CƯ TRÚ</b>', { m: '0 0 2pt 0' })
            + kvGiua(`<i>${E(ctTenCQ(c) || '')} — lập ngày ${kvNgay(kvHomNay())}; mẫu theo thời điểm đăng ký thường trú: trước 01/7/2021 → HK02 (TT 36/2014/TT-BCA); từ 01/7/2021 → CT01 (TT 56/2021/TT-BCA)</i>`, { m: '0 0 6pt 0', fs: 11 });
        const rows = ds.map((x, i) => [i + 1, E(T(x.tv.hoTen)), E(kvNgay(x.tv.ngaySinh)), E(ctSo(x.tv.cccd)), T(x.tv.cmnd) ? E(ctSo(x.tv.cmnd)) : '<i>chưa có</i>', E(T(x.ho.diaChi)), E(T(x.tv.quanHe)), x.n ? E(kvNgay(x.n)) : '<b>?</b>', E(T(x.tv.hinhThucDKTT)), x.m.ma ? '<b>' + E(x.m.ten) + '</b>' : '<i>Bổ sung ngày ĐKTT</i>', x.cung ? x.cung + ' người cùng ngày' : '']);
        h += kvBang({ cols: [3.5, 14, 7.5, 9.5, 9, 16, 6.5, 7.5, 8.5, 9.5, 9], hdr: [[{ t: 'TT' }, { t: 'Họ và tên' }, { t: 'Ngày sinh' }, { t: 'Số định danh' }, { t: 'Số CMND cũ' }, { t: 'Địa chỉ thường trú' }, { t: 'Quan hệ với chủ hộ' }, { t: 'Ngày ĐK thường trú' }, { t: 'Hình thức' }, { t: 'Mẫu lập lại' }, { t: 'Ghi chú' }]], rows: rows.length ? rows : [['', 'Không có nhân khẩu phù hợp', '', '', '', '', '', '', '', '', '']], h: '0.55cm', fs: 9.5, fsH: 9, can: ['c', 'l', 'c', 'c', 'c', 'l', 'c', 'c', 'l', 'c', 'l'] });
        c._tong = ds.length + ' nhân khẩu thường trú; ' + thieu + ' người chưa rõ ngày ĐK thường trú; ' + ds.filter(x => x.m.ma === 'HK02').length + ' dùng HK02, ' + ds.filter(x => x.m.ma === 'CT01C').length + ' dùng CT01 (TT 56/2021); ' + ds.filter(x => !T(x.tv.cmnd)).length + ' người chưa có số CMND cũ';
        return h;
    }
    function shDsXlsx(c) {
        const ds = shDs(c), wb = new ExcelJS.Workbook();
        kvXlsSheet(wb, 'Khac phuc so hoa', { tieuDe: 'DANH SÁCH NHÂN KHẨU THƯỜNG TRÚ — KHẮC PHỤC SỐ HÓA HỒ SƠ CƯ TRÚ', phu: ['Trước 01/7/2021 → HK02 (TT 36/2014); từ 01/7/2021 → CT01 (TT 56/2021). Cột “Ngày ĐK thường trú” để trống: cần bổ sung.'].concat(kvXlsPhu(c, 'SOHOA') || []),
            cols: [5, 26, 12, 16, 14, 34, 12, 14, 16, 18, 16], hdr: [[{ t: 'TT' }, { t: 'Họ và tên' }, { t: 'Ngày sinh' }, { t: 'Số định danh' }, { t: 'Số CMND cũ' }, { t: 'Địa chỉ thường trú' }, { t: 'Quan hệ với chủ hộ' }, { t: 'Ngày ĐK thường trú' }, { t: 'Hình thức' }, { t: 'Mẫu lập lại' }, { t: 'Ghi chú' }]],
            rows: ds.map((x, i) => [i + 1, T(x.tv.hoTen), kvNgay(x.tv.ngaySinh), ctSo(x.tv.cccd), T(x.tv.cmnd) ? ctSo(x.tv.cmnd) : '', T(x.ho.diaChi), T(x.tv.quanHe), x.n ? kvNgay(x.n) : '', T(x.tv.hinhThucDKTT), x.m.ma ? x.m.ten : 'Bổ sung ngày ĐKTT', x.cung ? x.cung + ' người cùng ngày' : '']) });
        return { wb, ten: 'Khac_phuc_so_hoa_' + kvHomNay() + '.xlsx', dem: ds.length + ' nhân khẩu' };
    }
    // ---------- LẬP HÀNG LOẠT: một file Word gồm nhiều tờ khai/phiếu báo (mỗi hộ hoặc mỗi người một tờ) ----------
    function shHLDs(c) {
        const v = c.v, locT = kvTuyenLoc(v.chonTuyen);
        let ds = kvLocHo(kvDsHo(), v, c).filter(ho => (ho.thanhVien || []).some(kvConCuTru));
        if (locT) ds = ds.filter(ho => locT(kvTuyenCua(ho)));
        ds = [].concat(...kvNhomHo(ds, 'tuyen', false).map(g => g.ds));
        const kq = []; kvDsNKOpts();
        ds.forEach(ho => {
            const song = (ho.thanhVien || []).filter(kvConCuTru), chu = ctChuHo(ho);
            const ng = v.theo === 'nguoi' ? song : [song.includes(chu) ? chu : song[0]];
            ng.forEach(tv => {
                const k = Object.keys(kvNKMap).find(k => kvNKMap[k].tv === tv); if (!k) return;
                const n = shNgayDK(tv, ho), goi = shMauChoNgay(n, '').ma;
                const ma = v.loaiMau === 'HK02' || v.loaiMau === 'CT01C' ? v.loaiMau : (goi || (v.loaiMau === 'tuDongCT' ? 'CT01C' : 'HK02'));
                kq.push({ ho, tv, k, ma, n });
            });
        });
        return kq;
    }
    function shHLHtml(c) {
        const v = c.v, ds = shHLDs(c), toiDa = Math.max(1, parseInt(v.toiDa, 10) || 100), lay = ds.slice(0, toiDa);
        let h = '';
        lay.forEach((x, i) => {
            const c2 = Object.assign({}, c, { v: Object.assign({}, v, { nhanKhau: x.k, noiDung: '', tvKhac: '', cungNgay: v.theo === 'nguoi' ? false : true, cungTatCa: v.theo !== 'nguoi' }) });
            if (i) h += NGAT;
            h += x.ma === 'HK02' ? hk02Html(c2) : ct01cHtml(c2);
        });
        if (!lay.length) h = kvP('Không có hộ nào phù hợp bộ lọc.', { a: 'center', m: '40pt 0 0 0' });
        const dem = m => lay.filter(x => x.ma === m).length;
        c._tong = `${lay.length} tờ (${dem('HK02')} HK02, ${dem('CT01C')} CT01 TT 56/2021)` + (ds.length > lay.length ? ` — còn ${ds.length - lay.length} tờ: tăng "Tối đa" hoặc lọc theo tuyến/số nhà để lập tiếp` : '') + (c._locGhi ? ' — ' + c._locGhi : '');
        return h;
    }
    function shDangKy(DS, NK_F, CT_CT) {
        DS.push({ id: 'SHHL', ten: '[Khắc phục số hóa] LẬP HÀNG LOẠT tờ khai CT01 / phiếu báo HK02 theo bộ lọc', ngang: false, html: shHLHtml, co: 13, le: [1.5, 2, 1.5, 3], khongSo: true,
            truong: [F.txt('kinhGui', 'Kính gửi', ch => 'Công an ' + T(ch.tenPhuong), true),
                F.sel('loaiMau', 'Mẫu', [['HK02', 'HK02 — Phiếu báo thay đổi hộ khẩu, nhân khẩu (TT 36/2014)'], ['CT01C', 'CT01 — Tờ khai thay đổi thông tin cư trú (TT 56/2021)'], ['tuDong', 'Theo ngày ĐK thường trú; chưa rõ ngày → HK02'], ['tuDongCT', 'Theo ngày ĐK thường trú; chưa rõ ngày → CT01']], () => 'HK02'),
                F.sel('theo', 'Lập', [['ho', 'Mỗi hộ 1 tờ — chủ hộ kê khai, các thành viên đang cư trú ghi ở bảng “cùng thay đổi”'], ['nguoi', 'Mỗi người 1 tờ']], () => 'ho'),
                F.txt('chonTuyen', 'Chỉ lấy các tuyến (để trống = tất cả). VD: B6-B10, Nam Cao', () => ''), ...kvLocTruong(),
                F.txt('toiDa', 'Tối đa số tờ trong 1 file', () => '100'),
                F.sel('soHK02', 'HK02 — ô “CMND số”', [['', 'Chỉ số CMND cũ — chưa có thì để chấm ghi tay'], ['cccd', 'Số CMND cũ; chưa có thì ghi số CCCD/định danh']], () => ''),
                F.chk('ghiNoiTT', 'HK02 — ghi “Nơi thường trú” mục I.5, II.11 (mặc định để trống)', () => false),
                F.sel('nguoiViet', 'HK02 — mục I người viết phiếu báo', [['chuHo', 'Chủ hộ (mặc định)'], ['tuViet', 'Để trống (người có thay đổi tự viết)']], () => 'chuHo'),
                F.date('ngayKy', 'Ngày ghi trên các ô ký (để trống = để chấm, ghi tay)', () => ''), CT_CT], sauVe: kvLocSauVe,
            ghi: 'Lập nhanh hồ sơ khắc phục số hóa cho nhiều hộ trong MỘT file Word, mỗi tờ một trang mới, xếp theo tuyến và số nhà. Dữ liệu chưa có ngày ĐK thường trú thì chọn mẫu ở ô “Mẫu” (bổ sung ngày sau, chọn “Theo ngày ĐK thường trú” để phần mềm tự chia HK02/CT01). Lọc theo tuyến, số nhà hoặc đúng địa chỉ (VD 384C, 383A/4, 10 B11) để lập từng đợt.' });

        const F_CHUNG = () => [NK_F, F.txt('kinhGui', 'Kính gửi', ch => 'Công an ' + T(ch.tenPhuong), true),
            F.area('noiDung', 'Nội dung (để trống = tự soạn theo ngày, hình thức đăng ký thường trú)', () => ''), F.txt('noiTTGhi', 'Nơi thường trú ghi trên mẫu (để trống = địa chỉ hộ)', () => '', true),
            F.chk('cungNgay', 'Ghi người cùng thay đổi: người trong hộ cùng ngày ĐK thường trú (chưa rõ ngày → toàn bộ người đang cư trú của hộ)', () => true),
            F.area('tvKhac', 'Thêm người cùng thay đổi — mỗi dòng: Họ tên; ngày sinh; giới tính; số CMND/ĐDCN; quan hệ với chủ hộ; quan hệ với người có thay đổi', () => ''),
            F.date('ngayKy', 'Ngày ghi trên các ô ký (để trống = để chấm, ghi tay)', () => '')];
        DS.push({ id: 'CT01C', ten: '[Khắc phục số hóa] CT01 — Tờ khai thay đổi thông tin cư trú (TT 56/2021)', ngang: false, html: ct01cHtml, co: 13, le: [1, 2, 0.75, 3], khongSo: true, sauXuat: ctSauXuat,
            truong: [...F_CHUNG(), CT_CT], ghi: 'CHỈ dùng để lập lại tài liệu cho hồ sơ cư trú bị rỗng khi số hóa — người đăng ký thường trú TỪ 01/7/2021 (Luật Cư trú 2020). Mẫu theo TT 56/2021/TT-BCA. Dòng trạng thái cho biết ngày đăng ký thường trú và mẫu phù hợp.' });
        DS.push({ id: 'HK02', ten: '[Khắc phục số hóa] HK02 — Phiếu báo thay đổi hộ khẩu, nhân khẩu (TT 36/2014)', ngang: false, html: hk02Html, co: 13, le: [2, 2, 2, 3], khongSo: true, sauXuat: ctSauXuat,
            truong: [...F_CHUNG(), F.sel('nguoiViet', 'I. Người viết phiếu báo', [['chuHo', 'Chủ hộ (mặc định)'], ['tuViet', 'Chính người có thay đổi (để trống mục I)']], () => 'chuHo'),
                F.sel('soHK02', 'Ô “CMND số”', [['', 'Chỉ số CMND cũ — chưa có thì để chấm ghi tay'], ['cccd', 'Số CMND cũ; chưa có thì ghi số CCCD/định danh']], () => ''),
                F.chk('ghiNoiTT', 'Ghi “Nơi thường trú” ở mục I.5 và II.11 (mặc định để trống để tránh trùng lặp khi đăng ký thường trú)', () => false),
                F.area('xacNhan', 'Xác nhận của Công an (4) — để trống = dòng chấm', () => ''), F.txt('tenCA', 'Tên ghi sau “TRƯỞNG CÔNG AN” (để trống = dấu chấm)', () => ''), CT_CT],
            ghi: 'CHỈ dùng để lập lại tài liệu cho hồ sơ cư trú bị rỗng khi số hóa — người đăng ký thường trú TRƯỚC 01/7/2021 (thời kỳ sổ hộ khẩu). Mẫu theo TT 36/2014/TT-BCA.' });
        DS.push({ id: 'SOHOA', ten: '[Khắc phục số hóa] Danh sách nhân khẩu thường trú — ngày ĐKTT, mẫu lập lại', ngang: true, html: shDsHtml, xlsx: shDsXlsx, co: 11, khongSo: true,
            truong: [...kvLocTruong(), F.chk('chiThieu', 'Chỉ người CHƯA RÕ ngày đăng ký thường trú', () => false), F.chk('chiThieuCM', 'Chỉ người CHƯA CÓ số CMND cũ', () => false), F.sel('chiMau', 'Chỉ mẫu', [['', '(Tất cả)'], ['HK02', 'HK02 (trước 01/7/2021)'], ['CT01C', 'CT01 TT 56/2021 (từ 01/7/2021)']], () => ''),
                F.date('mocTT116', 'Từ ngày này dùng CT01 theo TT 116/2026 (để trống = không áp dụng)', () => '')], sauVe: kvLocSauVe,
            ghi: 'Liệt kê nhân khẩu thường trú với ngày đăng ký thường trú, hình thức và mẫu cần lập lại. Người chưa rõ ngày → bổ sung ở Chi tiết hộ → ℹ️ (Ngày ĐK thường trú, Hình thức, Nơi thường trú trước) hoặc nhập file có cột ngày đăng ký thường trú.' });
    }

    // ===================== NHÂN KHẨU ĐẶC BIỆT (v2026.12.23) =====================
    // Quy trình 06 bước rà soát, xác minh, thu thập và cập nhật thông tin các nhóm nhân khẩu đặc biệt (Kế hoạch C06)
    // + Phiếu thu thập thông tin nhân khẩu đặc biệt (QĐ 7627/QĐ-BCA-C06 ngày 23/11/2026).
    // Hồ sơ theo dõi lưu trên MÁY CHỦ (so_cskv, theo phường/khu vực/Ô như các sổ khác) — không để lại trên máy.
    const NKDB_LOAI = [['1', '13.1. Người không có quốc tịch Việt Nam nhưng đã được giải quyết ĐKCT, cấp CMND/CCCD'],
        ['2', '13.2. Con lai giữa công dân Việt Nam với người nước ngoài nhưng chưa xác định được quốc tịch Việt Nam'],
        ['3', '13.3. Không xác định được quốc tịch'], ['4', '13.4. Nhân khẩu không có giấy tờ tùy thân']];
    const NKDB_BUOC = [
        ['b1', 'Tiếp nhận danh sách, phân công rà soát', 'Nhận danh sách từ PC06 (C06 chuyển); kiểm tra, báo PC06 trường hợp trùng, chuyển địa bàn hoặc không thuộc địa bàn quản lý.'],
        ['b2', 'Rà soát, xác minh, lập hồ sơ', 'Tra cứu CSDLQG về dân cư, CSDL căn cước, hồ sơ hiện có; phối hợp UBND, cơ quan hộ tịch gặp người dân, cha mẹ, người đại diện. Làm rõ nhân thân, khai sinh, cha mẹ, giấy tờ đã cấp, căn cứ quốc tịch, nơi ở và quá trình cư trú. Lập biên bản xác minh; ghi rõ giấy tờ còn thiếu, cơ quan cần phối hợp. Không tự kết luận về hộ tịch, quốc tịch.'],
        ['b3', 'Thu thập thông tin theo Phiếu', 'Hướng dẫn người dân/người kê khai hộ lập Phiếu thu thập thông tin NKĐB; đối chiếu với hồ sơ đã xác minh; thông tin chưa có căn cứ để trống. Phiếu được ký, kiểm tra, phê duyệt, lưu cùng hồ sơ.'],
        ['b4', 'Cập nhật vào CSDLQG về dân cư', 'Cập nhật vào chức năng quản lý nhân khẩu đặc biệt; kiểm tra lại sau khi lưu. Chức năng chưa đáp ứng: hoàn thiện hồ sơ, lập danh sách chờ cập nhật, báo PC06; không nhập vào chức năng khác không phù hợp.'],
        ['b5', 'Thu nhận sinh trắc học, chuyển hồ sơ về Trung ương', 'CHỈ thực hiện khi đã có quyết định và hướng dẫn của cấp có thẩm quyền (cấu trúc số định danh, quy trình). Hồ sơ sinh trắc chuyển về Trung tâm DLQG về dân cư/C06 đối chiếu, tránh trùng.'],
        ['b6', 'Phối hợp giải quyết từng trường hợp', 'Phối hợp cơ quan hộ tịch, quốc tịch phân loại, đề xuất giải quyết. Đủ điều kiện: làm ngay thủ tục hộ tịch, cư trú, cấp căn cước/Giấy chứng nhận căn cước (không chờ Bước 5 nếu pháp luật không yêu cầu). Chưa đủ: ghi rõ lý do, nội dung cần bổ sung, cơ quan tiếp tục giải quyết; báo PC06 khó khăn vượt thẩm quyền.']];
    const NKDB_TRUONG = ['hoTen', 'tenKhac', 'soDDCN', 'cmnd9', 'ngaySinh', 'gioiTinh', 'noiSinh', 'noiDKKS', 'queQuan', 'danToc', 'tonGiao', 'nhomMau', 'loai', 'thanNhan', 'noiTT', 'noiTamTru', 'noiO', 'honNhan', 'sdt', 'nguon', 'giayToThieu', 'coQuanPhoiHop', 'ketQua', 'vuongMac', 'hoId'];
    function nkdbDs() { try { const x = JSON.parse(nho('nkdb') || '[]'); return Array.isArray(x) ? x : []; } catch (e) { return []; } }
    async function nkdbGhi(ds) { ghiNho('nkdb', JSON.stringify(ds)); try { await kvSoLuu(); } catch (e) { } }
    const nkdbBuocHT = r => { let n = 0; NKDB_BUOC.forEach(([k], i) => { if (r.buoc && r.buoc[k] && r.buoc[k].xong) n = i + 1; }); return n; };
    const nkdbTenLoai = l => (NKDB_LOAI.find(x => x[0] === String(l)) || [, ''])[1].replace(/^13\.\d\.\s*/, '');
    // ---------- Phiếu thu thập thông tin nhân khẩu đặc biệt ----------
    function nkdbO(nhan, so, n, wl) {
        const s = ctSo(so).replace(/\s+/g, ''), wO = 0.62, du = Math.max(0, 16 - wl - n * wO);
        const cols = [wl].concat(new Array(n).fill(wO)).concat(du > 0.05 ? [du] : []).map(x => +(x / 16 * 100).toFixed(2));
        let o = '';
        if (s.length > n) o = `<td class="o" colspan="${n}" align="center" valign="middle" style="font-size:12pt">${E(s)}</td>`;
        else for (let i = 0; i < n; i++) o += `<td class="o" align="center" valign="middle" style="font-size:12pt">${s[i] ? E(s[i]) : '&nbsp;'}</td>`;
        return `<table class="o12 sat" cellspacing="0" cellpadding="0" width="100%" style="margin:2pt 0 4pt 0"><colgroup>${cols.map(w => `<col width="${w}%">`).join('')}</colgroup><tbody><tr style="height:0.62cm;mso-height-rule:exactly"><td valign="middle" style="font-size:13pt">${nhan}</td>${o}${du > 0.05 ? '<td>&nbsp;</td>' : ''}</tr></tbody></table>`;
    }
    const nkdbHop = b => b ? '☒' : '☐';
    const nkdbTenXa = c => T(c.xa).toLowerCase().replace(/(^|\s)(\S)/g, (m, a, b) => a + b.toUpperCase()).replace(/^(Phường|Xã|Đặc Khu)\b/, x => x.toLowerCase());
    function nkdbNguon(c) {   // hồ sơ NKĐB đã chọn, hoặc nhân khẩu có trong dữ liệu
        const v = c.v; let r = v.nkdbId ? nkdbDs().find(x => x.id === v.nkdbId) : null;
        if (!r && T(v.nhanKhau)) {
            const { ho, tv, d } = ctNguoi(c);
            if (tv) r = { hoTen: d.hoTen, soDDCN: T(tv.cccd), cmnd9: /^\d{9}$/.test(T(tv.cmnd)) ? tv.cmnd : '', ngaySinh: tv.ngaySinh, gioiTinh: tv.gioiTinh, noiSinh: T(tv.noiSinh), noiDKKS: T(tv.noiDKKS), queQuan: d.queQuan, danToc: d.danToc, tonGiao: T(tv.tonGiao), noiTT: ho && T(ho.dienNghiepVu) === 'Thường trú' ? ho.diaChi : '', noiTamTru: ho && /Tạm trú/.test(T(ho.dienNghiepVu)) ? ho.diaChi : '', noiO: T(tv.noiOHienTai) || (ho ? ho.diaChi : ''), sdt: T(tv.sdt) };
        }
        return r || {};
    }
    function nkdbHtml(c) {
        const v = c.v, r = nkdbNguon(c), S = n => `<sup>(${n})</sup>`, gt = T(r.gioiTinh), loai = String(r.loai || ''), hn = T(r.honNhan);
        const ns = T(r.ngaySinh), nsH = /^\d{4}-\d{2}-\d{2}$/.test(ns) ? kvNgay(ns) : (/^\d{4}$/.test(ns) ? '……/……/' + ns : '……/……/……………');
        let h = kvTab([{ w: 6.6, h: 'Tỉnh/thành phố: ' + E(T(v.tinhTP) || tbdcTenTinh(c)) }, { w: 9.4, a: 'c', h: '<b style="font-size:12pt">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b>' }], { m: '0', fs: 12, kn: true })
            + kvTab([{ w: 6.6, h: 'Xã/phường/đặc khu: ' + E(T(v.xaPhuong) || nkdbTenXa(c)) }, { w: 9.4, a: 'c', h: '<b style="font-size:13pt"><u>Độc lập - Tự do - Hạnh phúc</u></b>' }], { m: '0 0 10pt 0', fs: 12 });
        h += kvGiua('<b style="font-size:14pt">PHIẾU THU THẬP THÔNG TIN NHÂN KHẨU ĐẶC BIỆT</b>', { m: '0' });
        h += kvGiua('<i>(Ban hành kèm theo Quyết định số 7627/QĐ-BCA-C06<br>ngày 23/11/2026 của Bộ trưởng Bộ Công an)</i>', { m: '0 0 8pt 0', fs: 12 });
        h += ctD(`1. Họ, chữ đệm và tên ${S(1)}: ` + E(T(r.hoTen).toUpperCase()));
        h += ctD('2. Tên gọi khác: ' + E(r.tenKhac));
        h += nkdbO(`3. Số ĐDCN ${S(2)}:`, r.soDDCN, 12, 3.6);
        h += nkdbO(`4. Số CMND 09 số ${S(2)}:`, r.cmnd9, 9, 4.2);
        h += kvTab([{ w: 9.6, h: '5. Ngày, tháng, năm sinh: ' + nsH }, { w: 6.4, h: `6. Giới tính: &nbsp; ${nkdbHop(gt === 'Nam')} Nam &nbsp;&nbsp; ${nkdbHop(gt === 'Nữ')} Nữ` }], { m: '0 0 3pt 0' });
        h += ctD(`7. Nơi sinh ${S(3)}: ` + E(r.noiSinh));
        h += ctD(`8. Nơi đăng ký khai sinh ${S(3)}: ` + E(r.noiDKKS));
        h += ctD(`9. Quê quán ${S(3)}: ` + E(r.queQuan));
        h += kvTab([{ w: 4.6, h: '10. Dân tộc: ' + E(r.danToc), ld: true }, { w: 6.2, h: '11. Tôn giáo: ' + E(r.tonGiao), ld: true }, { w: 5.2, h: '12. Nhóm máu: ' + E(r.nhomMau), ld: true }], { m: '0 0 3pt 0' });
        h += kvP('13. Loại nhân khẩu:', { m: '0 0 2pt 0' });
        NKDB_LOAI.forEach(([k, t]) => { h += kvP(E(t) + ' ' + nkdbHop(loai === k), { m: '0 0 2pt 0', fs: 12 }); });
        h += kvP('14. Họ, chữ đệm và tên, số định danh cá nhân, số chứng minh nhân dân 09 số, quốc tịch của cha, mẹ, vợ, chồng, con', { m: '2pt 0 3pt 0', fs: 12 });
        const tn = String(r.thanNhan || '').split(/\n+/).map(T).filter(Boolean).map(x => x.split(';').map(T));
        const rows = tn.map((a, i) => [i + 1, E(a[0] || ''), E(a[1] || ''), E(a[2] || ''), E(a[3] || ''), E(ctSo(a[4] || '')), E(ctSo(a[5] || ''))]);
        while (rows.length < 7) rows.push(['', '', '', '', '', '', '']);
        h += kvBang({ cols: [5, 18.2, 14, 15, 13, 17.4, 21.6], hdr: [[{ t: 'TT' }, { t: 'Họ, chữ đệm và tên khai sinh' }, { t: 'Ngày, tháng, năm sinh' }, { t: 'Mối quan hệ với chủ thể thông tin' }, { t: 'Quốc tịch' }, { t: 'Số CMND 09 số' }, { t: 'Số định danh cá nhân' }]], rows, h: '0.55cm', fs: 11, fsH: 10.5, can: ['c', 'l', 'c', 'c', 'c', 'c', 'c'] });
        const dc = (n, nhan, x) => ctD(`${n}. ${nhan} ${S(4)}: ` + E(x)) + (T(x) ? '' : ctCham(1));
        h += kvP('', { m: '4pt 0 0 0' });
        h += dc(15, 'Nơi thường trú', loai === '1' || !loai ? r.noiTT : '');
        h += dc(16, 'Nơi tạm trú', loai === '1' || !loai ? r.noiTamTru : '');
        h += dc(17, 'Nơi ở hiện tại', r.noiO);
        h += kvP(`18. Tình trạng hôn nhân: &nbsp; ${nkdbHop(hn === 'Chưa kết hôn')} Chưa kết hôn &nbsp; ${nkdbHop(hn === 'Đang có vợ/chồng')} Đang có vợ/chồng &nbsp; ${nkdbHop(hn === 'Đã ly hôn hoặc có vợ/chồng nhưng đã chết')} Đã ly hôn hoặc có vợ/chồng nhưng đã chết.`, { a: 'justify', m: '2pt 0 3pt 0' });
        h += kvTab([{ w: 9, h: '19. Số thuê bao di động: ' + E(r.sdt), ld: true }, { w: 7 }], { m: '0 0 3pt 0' });
        h += ctKy(c, [{ w: 5.6 }, { w: 5 }, { w: 5.4 }], [['<b>PHÊ DUYỆT</b>', '<b>CÁN BỘ THU THẬP</b>', '<b>NGƯỜI KÊ KHAI/</b>'],
            ['<b>CỦA THỦ TRƯỞNG CƠ QUAN</b>', '<i>(Ký, ghi rõ họ tên)</i>', '<b>NGƯỜI KÊ KHAI HỘ</b>'],
            ['<i>(Ký, ghi rõ họ tên và đóng dấu)</i>', '', '<i>(Ký, ghi rõ họ tên)</i>']].concat(ctTrong(4)).concat([[E(T(v.nguoiDuyet)), E(T(v.canBoThuThap)), E(T(v.nguoiKeKhai))]]), { fs: 12, m: '10pt 0 0 0' });
        if (c.ct) {
            h += kvP('<b><u>Ghi chú</u></b>:', { m: '14pt 0 2pt 0', fs: 10 });
            ['<sup>(1)</sup> Viết in hoa đủ dấu.', '<sup>(2)</sup> kê khai đối với các trường hợp thuộc loại 13.1; Đối với các trường hợp thuộc loại 13.2, 13.3, 13.4 hệ thống sẽ được tạo lập khi cấp số định danh cá nhân tạm thời;',
                '<sup>(3)</sup> Ghi theo thông tin người kê khai cung cấp;', '<sup>(4)</sup> Ghi rõ theo thứ tự số nhà, đường phố, xóm, làng…; thôn, ấp, bản, buôn, phum, sóc…; xã/phường/đặc khu; tỉnh/thành phố trực thuộc Trung ương. Mục 15, 16 chỉ kê khai đối với nhóm 1; các nhóm còn lại kê khai mục 17.',
                '<b><i>Đối với các thông tin không có hoặc không thu thập được thì để trống.</i></b>'].forEach(x => { h += kvP(x, { a: 'justify', fs: 10, m: '0 0 2pt 0' }); });
        }
        c._tong = T(r.hoTen) ? 'Phiếu của ' + T(r.hoTen) + (loai ? ' — loại 13.' + loai : ' — ⚠️ chưa chọn loại nhân khẩu') : 'Phiếu trắng (chưa chọn hồ sơ) — ghi tay';
        return h;
    }
    // ---------- Danh sách theo dõi + tổng hợp kết quả (mục III quy trình) ----------
    function nkdbLoc(c) { const v = c.v; return nkdbDs().filter(r => (!v.loaiLoc || String(r.loai) === v.loaiLoc) && (!v.conVuong || T(r.vuongMac))); }
    function nkdbDem(ds) {
        const xong = k => ds.filter(r => r.buoc && r.buoc[k] && r.buoc[k].xong).length;
        return [['Tổng số trường hợp được giao/phát sinh', ds.length], ['Đã rà soát (Bước 1)', xong('b1')], ['Đã xác minh, lập hồ sơ (Bước 2)', xong('b2')], ['Đã thu thập thông tin theo Phiếu (Bước 3)', xong('b3')],
            ['Đã cập nhật vào CSDLQG về dân cư (Bước 4)', xong('b4')], ['Đã thu nhận sinh trắc học (Bước 5)', xong('b5')], ['Đã giải quyết (Bước 6)', xong('b6')], ['Còn vướng mắc', ds.filter(r => T(r.vuongMac) && !(r.buoc && r.buoc.b6 && r.buoc.b6.xong)).length]];
    }
    function nkdbBcHtml(c) {
        const v = c.v, ds = nkdbLoc(c), dem = nkdbDem(ds);
        let h = kvGiua('<b style="font-size:14pt">KẾT QUẢ RÀ SOÁT, XÁC MINH, THU THẬP VÀ CẬP NHẬT THÔNG TIN<br>CÁC NHÓM NHÂN KHẨU ĐẶC BIỆT</b>', { m: '0 0 2pt 0' })
            + kvGiua(`<i>${E(T(c.xa) ? 'Công an ' + nkdbTenXa(c) : '')} — số liệu đến ngày ${kvNgay(v.denNgay || kvHomNay())}</i>`, { m: '0 0 8pt 0', fs: 12 });
        h += kvBang({ cols: [6, 64, 15, 15], hdr: [[{ t: 'TT' }, { t: 'Nội dung' }, { t: 'Số trường hợp' }, { t: 'Theo loại (13.1/13.2/13.3/13.4)' }]],
            rows: dem.map((x, i) => [i + 1, E(x[0]), '<b>' + x[1] + '</b>', '']).map((row, i) => { const k = ['', 'b1', 'b2', 'b3', 'b4', 'b5', 'b6', ''][i]; row[3] = ['1', '2', '3', '4'].map(l => ds.filter(r => String(r.loai) === l && (i === 0 ? true : i === 7 ? (T(r.vuongMac) && !(r.buoc && r.buoc.b6 && r.buoc.b6.xong)) : (r.buoc && r.buoc[k] && r.buoc[k].xong))).length).join(' / '); return row; }),
            h: '0.6cm', fs: 12, fsH: 11, can: ['c', 'l', 'c', 'c'] });
        h += kvP('<b>Danh sách chi tiết</b>', { m: '8pt 0 3pt 0' });
        const rows = ds.map((r, i) => [i + 1, E(T(r.hoTen)), E(/^\d{4}-/.test(T(r.ngaySinh)) ? kvNgay(r.ngaySinh) : T(r.ngaySinh)), '13.' + E(String(r.loai || '?')), E(T(r.noiO) || T(r.noiTT)),
            ...NKDB_BUOC.map(([k]) => r.buoc && r.buoc[k] && r.buoc[k].xong ? (r.buoc[k].ngay ? kvNgay(r.buoc[k].ngay) : '✓') : ''), E(T(r.vuongMac) || T(r.ketQua))]);
        h += kvBang({ cols: [3.5, 13, 7.5, 4.5, 15, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5, 12], hdr: [[{ t: 'TT' }, { t: 'Họ và tên' }, { t: 'Ngày sinh' }, { t: 'Loại' }, { t: 'Nơi ở hiện tại' }, { t: 'B1 Rà soát' }, { t: 'B2 Xác minh' }, { t: 'B3 Thu thập' }, { t: 'B4 Cập nhật' }, { t: 'B5 Sinh trắc' }, { t: 'B6 Giải quyết' }, { t: 'Kết quả / vướng mắc' }]],
            rows: rows.length ? rows : [['', 'Chưa có hồ sơ', '', '', '', '', '', '', '', '', '', '']], h: '0.55cm', fs: 10, fsH: 9.5, can: ['c', 'l', 'c', 'c', 'l', 'c', 'c', 'c', 'c', 'c', 'c', 'l'] });
        h += ctKy(c, [{ w: 12 }, { w: 12 }], [['', `<i>${kvNgayDong(c, kvHomNay())}</i>`], ['', '<b>NGƯỜI LẬP</b>']].concat(ctTrong(3)).concat([['', E(T(v.nguoiLap))]]), { fs: 12, m: '10pt 0 0 0' });
        c._tong = dem.map(x => x[0].replace(/\s*\(.*\)/, '') + ': ' + x[1]).join('; ');
        return h;
    }
    function nkdbXlsx(c) {
        const ds = nkdbLoc(c), wb = new ExcelJS.Workbook();
        kvXlsSheet(wb, 'Tong hop', { tieuDe: 'KẾT QUẢ RÀ SOÁT, XÁC MINH, THU THẬP, CẬP NHẬT NHÂN KHẨU ĐẶC BIỆT', phu: ['Số liệu đến ngày ' + kvNgay(c.v.denNgay || kvHomNay())], cols: [6, 56, 16], hdr: [[{ t: 'TT' }, { t: 'Nội dung' }, { t: 'Số trường hợp' }]], rows: nkdbDem(ds).map((x, i) => [i + 1, x[0], x[1]]) });
        kvXlsSheet(wb, 'Danh sach', { tieuDe: 'DANH SÁCH THEO DÕI NHÂN KHẨU ĐẶC BIỆT', cols: [5, 24, 12, 8, 30, 12, 12, 12, 12, 12, 12, 30], hdr: [[{ t: 'TT' }, { t: 'Họ và tên' }, { t: 'Ngày sinh' }, { t: 'Loại' }, { t: 'Nơi ở hiện tại' }, { t: 'B1' }, { t: 'B2' }, { t: 'B3' }, { t: 'B4' }, { t: 'B5' }, { t: 'B6' }, { t: 'Kết quả / vướng mắc' }]],
            rows: ds.map((r, i) => [i + 1, T(r.hoTen), /^\d{4}-/.test(T(r.ngaySinh)) ? kvNgay(r.ngaySinh) : T(r.ngaySinh), '13.' + (r.loai || '?'), T(r.noiO) || T(r.noiTT), ...NKDB_BUOC.map(([k]) => r.buoc && r.buoc[k] && r.buoc[k].xong ? (r.buoc[k].ngay ? kvNgay(r.buoc[k].ngay) : 'x') : ''), T(r.vuongMac) || T(r.ketQua)]) });
        return { wb, ten: 'Nhan_khau_dac_biet_' + kvHomNay() + '.xlsx', dem: ds.length + ' trường hợp' };
    }
    function nkdbDangKy(DS, NK_F, CT_CT) {
        const chonHS = F.sel('nkdbId', 'Hồ sơ nhân khẩu đặc biệt (Sổ theo dõi NKĐB)', () => [['', '(không chọn — lấy theo nhân khẩu bên dưới, hoặc in phiếu trắng)']].concat(nkdbDs().map(r => [r.id, T(r.hoTen) + (r.loai ? ' — 13.' + r.loai : '')])), () => '');
        DS.push({ id: 'NKDB', ten: 'Phiếu thu thập thông tin nhân khẩu đặc biệt (QĐ 7627/QĐ-BCA-C06)', ngang: false, html: nkdbHtml, co: 13, le: [1.8, 1, 1.5, 2], khongSo: true, sauXuat: ctSauXuat,
            truong: [chonHS, Object.assign({}, NK_F, { nhan: 'Hoặc nhân khẩu có trong dữ liệu (để trống nếu đã chọn hồ sơ)' }), F.txt('tinhTP', 'Tỉnh/thành phố', c => ''), F.txt('xaPhuong', 'Xã/phường/đặc khu', () => ''),
                F.txt('canBoThuThap', 'Họ tên cán bộ thu thập (để trống = ghi tay)', ch => T(ch.canBoTen)), F.txt('nguoiKeKhai', 'Họ tên người kê khai (để trống = ghi tay)', () => ''), F.txt('nguoiDuyet', 'Họ tên thủ trưởng phê duyệt (để trống = ghi tay)', () => ''),
                F.nut('📋 Mở Sổ theo dõi nhân khẩu đặc biệt (quy trình 06 bước)', 'kvDong();nkdbMo()', 'thêm/sửa hồ sơ, đánh dấu từng bước'), CT_CT],
            ghi: 'Mẫu ban hành kèm QĐ 7627/QĐ-BCA-C06 ngày 23/11/2026. Dùng ở Bước 3 của quy trình. Chọn hồ sơ trong Sổ theo dõi NKĐB để tự điền; thông tin chưa có căn cứ để trống (ghi tay sau). Mục 15, 16 chỉ in cho loại 13.1.' });
        DS.push({ id: 'NKDBBC', ten: 'Kết quả rà soát, xác minh, thu thập, cập nhật nhân khẩu đặc biệt (báo PC06 trước ngày 25 hằng tháng)', ngang: true, html: nkdbBcHtml, xlsx: nkdbXlsx, co: 12, khongSo: true,
            truong: [F.date('denNgay', 'Số liệu đến ngày', () => kvHomNay()), F.sel('loaiLoc', 'Loại', [['', '(Tất cả)']].concat(NKDB_LOAI.map(([k, t]) => [k, t.slice(0, 70)])), () => ''), F.chk('conVuong', 'Chỉ trường hợp còn vướng mắc', () => false),
                F.txt('nguoiLap', 'Người lập', ch => T(ch.canBoTen)), F.nut('📋 Mở Sổ theo dõi nhân khẩu đặc biệt', 'kvDong();nkdbMo()', '')],
            ghi: 'Tổng hợp theo mục III của Quy trình 06 bước: số đã rà soát, xác minh, thu thập, cập nhật hệ thống, thu nhận sinh trắc, giải quyết, còn vướng mắc; kèm danh sách chi tiết với ngày hoàn thành từng bước.' });
    }
    // ---------- Sổ theo dõi (giao diện) ----------
    let nkdbSua = null;
    function nkdbModal() {
        let m = document.getElementById('nkdbModal'); if (m) return m;
        m = document.createElement('div'); m.id = 'nkdbModal'; m.className = 'fixed inset-0 bg-black/70 z-[70] flex items-start justify-center p-2 overflow-y-auto hidden';
        m.innerHTML = `<div class="bg-gray-800 border border-gray-600 rounded-lg w-full max-w-5xl my-4 text-gray-200 text-sm"><div class="flex items-center justify-between p-3 border-b border-gray-700"><h3 class="font-bold text-amber-300">🧾 Sổ theo dõi nhân khẩu đặc biệt — quy trình 06 bước</h3><button class="text-gray-400 hover:text-white text-xl px-2" onclick="document.getElementById('nkdbModal').classList.add('hidden')">✕</button></div><div id="nkdbNoiDung" class="p-3 space-y-3"></div></div>`;
        document.body.appendChild(m); return m;
    }
    function nkdbVe() {
        const el = document.getElementById('nkdbNoiDung'), ds = nkdbDs(), dem = nkdbDem(ds);
        const qt = NKDB_BUOC.map(([k, t, g], i) => `<li><b>Bước ${i + 1}. ${E(t)}:</b> <span class="text-gray-400">${E(g)}</span></li>`).join('');
        let h = `<details class="bg-gray-900/60 border border-gray-700 rounded p-2"><summary class="cursor-pointer font-semibold text-sky-300">📖 Quy trình 06 bước (bấm để xem)</summary><ol class="mt-2 space-y-1 text-xs">${qt}</ol><p class="mt-2 text-xs text-amber-300">Mỗi người một hồ sơ, không thống kê trùng. Thông tin chưa đủ căn cứ ghi rõ để tiếp tục xác minh; không tự xác định quốc tịch hoặc đề xuất tạo lập số định danh khi chưa đủ điều kiện. Báo PC06 trước ngày 25 hằng tháng.</p></details>`;
        h += `<div class="flex flex-wrap gap-2 text-xs">${dem.map(x => `<span class="bg-gray-900 border border-gray-700 rounded px-2 py-1">${E(x[0].replace(/\s*\(.*\)/, ''))}: <b class="text-white">${x[1]}</b></span>`).join('')}</div>`;
        h += `<div class="flex flex-wrap gap-2"><button class="bg-emerald-700 hover:bg-emerald-600 rounded px-3 py-1.5 font-semibold" onclick="nkdbMoForm('')">➕ Thêm trường hợp</button><button class="bg-sky-800 hover:bg-sky-700 rounded px-3 py-1.5" onclick="document.getElementById('nkdbModal').classList.add('hidden');kvMo('NKDBBC')">📊 Báo cáo kết quả (Word/Excel)</button><button class="bg-sky-800 hover:bg-sky-700 rounded px-3 py-1.5" onclick="document.getElementById('nkdbModal').classList.add('hidden');kvMo('NKDB')">📝 Phiếu thu thập (trắng)</button>${kvSoCS.mayChu ? '<span class="text-xs text-emerald-400 self-center">☁️ lưu máy chủ</span>' : '<span class="text-xs text-amber-400 self-center">⚠️ chưa kết nối máy chủ — tạm lưu trên máy</span>'}</div>`;
        h += `<div class="overflow-x-auto"><table class="w-full text-xs border border-gray-700"><thead class="bg-gray-900 text-gray-300"><tr><th class="p-1">TT</th><th class="p-1 text-left">Họ và tên</th><th class="p-1">Loại</th><th class="p-1 text-left">Nơi ở hiện tại</th>${NKDB_BUOC.map((b, i) => `<th class="p-1" title="${E(b[1])}">B${i + 1}</th>`).join('')}<th class="p-1 text-left">Vướng mắc</th><th class="p-1"></th></tr></thead><tbody>`;
        ds.forEach((r, i) => {
            h += `<tr class="border-t border-gray-700"><td class="p-1 text-center">${i + 1}</td><td class="p-1 text-white">${E(T(r.hoTen))}</td><td class="p-1 text-center">${r.loai ? '13.' + E(r.loai) : '<span class="text-rose-300">?</span>'}</td><td class="p-1">${E(T(r.noiO) || T(r.noiTT))}</td>${NKDB_BUOC.map(([k]) => `<td class="p-1 text-center">${r.buoc && r.buoc[k] && r.buoc[k].xong ? '<span class="text-emerald-400" title="' + E(kvNgay(r.buoc[k].ngay || '')) + '">✓</span>' : '<span class="text-gray-600">·</span>'}</td>`).join('')}<td class="p-1 text-amber-300">${E(T(r.vuongMac))}</td>
                <td class="p-1 whitespace-nowrap"><button class="bg-gray-700 hover:bg-gray-600 rounded px-2 py-0.5" onclick="nkdbMoForm('${E(r.id)}')">✏️ Sửa</button> <button class="bg-amber-700 hover:bg-amber-600 rounded px-2 py-0.5" onclick="document.getElementById('nkdbModal').classList.add('hidden');kvMo('NKDB',{nkdbId:'${E(r.id)}'})">📝 Phiếu</button> <button class="bg-rose-800 hover:bg-rose-700 rounded px-2 py-0.5" onclick="nkdbXoa('${E(r.id)}')">🗑</button></td></tr>`;
        });
        if (!ds.length) h += `<tr><td colspan="${6 + NKDB_BUOC.length}" class="p-3 text-center text-gray-500">Chưa có hồ sơ. Bấm “➕ Thêm trường hợp” để nhập từ danh sách PC06 giao.</td></tr>`;
        h += '</tbody></table></div><div id="nkdbForm"></div>';
        el.innerHTML = h;
    }
    window.nkdbMo = async function () {
        try { await kvSoTai(true); } catch (e) { }
        nkdbModal().classList.remove('hidden'); nkdbVe();
    };
    window.nkdbMoForm = function (id) {
        const r = id ? (nkdbDs().find(x => x.id === id) || {}) : { buoc: {}, nguon: 'Danh sách C06/PC06 giao' }; nkdbSua = id || '';
        const o = (k, nhan, ph, cls) => `<label class="block ${cls || ''}"><span class="text-gray-400 text-xs">${nhan}</span><input id="nkf_${k}" value="${E(T(r[k]))}" placeholder="${E(ph || '')}" class="w-full bg-gray-900 border border-gray-700 rounded px-2 py-1 text-white"></label>`;
        const s = (k, nhan, ds, cls) => `<label class="block ${cls || ''}"><span class="text-gray-400 text-xs">${nhan}</span><select id="nkf_${k}" class="w-full bg-gray-900 border border-gray-700 rounded px-2 py-1 text-white">${ds.map(x => { const [a, b] = Array.isArray(x) ? x : [x, x]; return `<option value="${E(a)}"${String(r[k] || '') === a ? ' selected' : ''}>${E(b)}</option>`; }).join('')}</select></label>`;
        const a = (k, nhan, ph, cls) => `<label class="block ${cls || ''}"><span class="text-gray-400 text-xs">${nhan}</span><textarea id="nkf_${k}" rows="2" placeholder="${E(ph || '')}" class="w-full bg-gray-900 border border-gray-700 rounded px-2 py-1 text-white">${E(T(r[k]))}</textarea></label>`;
        const b = r.buoc || {};
        let h = `<div class="border border-amber-700 rounded p-3 bg-gray-900/40 space-y-2"><h4 class="font-bold text-amber-300">${id ? '✏️ Sửa' : '➕ Thêm'} hồ sơ nhân khẩu đặc biệt</h4>
            <div class="grid grid-cols-1 md:grid-cols-3 gap-2">${o('hoTen', '1. Họ, chữ đệm và tên *')}${o('tenKhac', '2. Tên gọi khác')}${s('loai', '13. Loại nhân khẩu *', [['', '(chọn loại)']].concat(NKDB_LOAI.map(([k, t]) => [k, t])))}
            ${o('soDDCN', '3. Số ĐDCN (chỉ loại 13.1)')}${o('cmnd9', '4. Số CMND 09 số (chỉ loại 13.1)')}${o('ngaySinh', '5. Ngày sinh', 'dd/mm/yyyy hoặc năm')}
            ${s('gioiTinh', '6. Giới tính', ['', 'Nam', 'Nữ'])}${o('noiSinh', '7. Nơi sinh')}${o('noiDKKS', '8. Nơi đăng ký khai sinh')}${o('queQuan', '9. Quê quán')}${o('danToc', '10. Dân tộc')}${o('tonGiao', '11. Tôn giáo')}${o('nhomMau', '12. Nhóm máu')}
            ${s('honNhan', '18. Tình trạng hôn nhân', ['', 'Chưa kết hôn', 'Đang có vợ/chồng', 'Đã ly hôn hoặc có vợ/chồng nhưng đã chết'])}${o('sdt', '19. Số thuê bao di động')}
            ${o('noiTT', '15. Nơi thường trú (loại 13.1)', '', 'md:col-span-3')}${o('noiTamTru', '16. Nơi tạm trú (loại 13.1)', '', 'md:col-span-3')}${o('noiO', '17. Nơi ở hiện tại', '', 'md:col-span-3')}
            ${a('thanNhan', '14. Cha, mẹ, vợ, chồng, con — mỗi người 1 dòng: Họ tên; ngày sinh; quan hệ; quốc tịch; số CMND 9 số; số định danh', 'Nguyễn Văn A; 1960; Cha; Việt Nam; ; 0920600...', 'md:col-span-3')}
            ${o('nguon', 'Nguồn', 'Danh sách C06/PC06 giao hoặc Phát sinh mới')}${o('giayToThieu', 'Giấy tờ còn thiếu (Bước 2)')}${o('coQuanPhoiHop', 'Cơ quan cần tiếp tục phối hợp')}</div>
            <div class="space-y-1">${NKDB_BUOC.map(([k, t], i) => `<div class="grid grid-cols-12 gap-2 items-center bg-gray-800/60 rounded p-1"><label class="col-span-5 text-xs"><input type="checkbox" id="nkb_${k}"${b[k] && b[k].xong ? ' checked' : ''}> <b>Bước ${i + 1}.</b> ${E(t)}</label><input type="date" id="nkbn_${k}" value="${E((b[k] && b[k].ngay) || '')}" class="col-span-2 bg-gray-900 border border-gray-700 rounded px-1 text-white text-xs"><input id="nkbg_${k}" value="${E((b[k] && b[k].gc) || '')}" placeholder="ghi chú bước ${i + 1}" class="col-span-5 bg-gray-900 border border-gray-700 rounded px-1 text-white text-xs"></div>`).join('')}</div>
            <div class="grid grid-cols-1 md:grid-cols-2 gap-2">${a('ketQua', 'Kết quả giải quyết (Bước 6)')}${a('vuongMac', 'Vướng mắc / lý do chưa đủ điều kiện, nội dung cần bổ sung')}</div>
            <p class="text-xs text-amber-300">Bước 5 chỉ đánh dấu khi đã thực hiện theo quyết định, hướng dẫn của cấp có thẩm quyền.</p>
            <div class="flex gap-2"><button class="bg-emerald-700 hover:bg-emerald-600 rounded px-3 py-1.5 font-semibold" onclick="nkdbLuu()">💾 Lưu</button><button class="bg-gray-700 hover:bg-gray-600 rounded px-3 py-1.5" onclick="document.getElementById('nkdbForm').innerHTML=''">Hủy</button></div></div>`;
        const f = document.getElementById('nkdbForm'); f.innerHTML = h; if (f.scrollIntoView) f.scrollIntoView({ behavior: 'smooth' });
        ['ngaySinh'].forEach(k => { const e = document.getElementById('nkf_' + k); if (e && /^\d{4}-\d{2}-\d{2}$/.test(e.value)) e.value = kvNgay(e.value); });
        NKDB_BUOC.forEach(([k]) => { const c = document.getElementById('nkb_' + k), n = document.getElementById('nkbn_' + k); c.addEventListener('change', () => { if (c.checked && !n.value) n.value = kvHomNay(); }); });
    };
    window.nkdbLuu = async function () {
        const g = k => T((document.getElementById('nkf_' + k) || {}).value);
        const r = { id: nkdbSua || ('nk' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6)) };
        NKDB_TRUONG.forEach(k => { const e = document.getElementById('nkf_' + k); if (e) r[k] = g(k); });
        if (!r.hoTen) return alert('Nhập họ và tên.');
        const ns = r.ngaySinh.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (ns) r.ngaySinh = ns[3] + '-' + ns[2].padStart(2, '0') + '-' + ns[1].padStart(2, '0');
        r.soDDCN = r.soDDCN.replace(/\D/g, ''); r.cmnd9 = r.cmnd9.replace(/\D/g, '');
        if (r.cmnd9 && r.cmnd9.length !== 9) return alert('Số CMND 09 số phải đủ 9 chữ số.');
        r.buoc = {}; NKDB_BUOC.forEach(([k]) => { const x = document.getElementById('nkb_' + k).checked, n = document.getElementById('nkbn_' + k).value, gc = T(document.getElementById('nkbg_' + k).value); if (x || n || gc) r.buoc[k] = { xong: x, ngay: n, gc }; });
        const ds = nkdbDs(), cu = ds.findIndex(x => x.id === r.id);
        const trung = ds.find(x => x.id !== r.id && ((r.soDDCN && x.soDDCN === r.soDDCN) || (boDauTiengViet(T(x.hoTen)).toLowerCase() === boDauTiengViet(r.hoTen).toLowerCase() && T(x.ngaySinh) === r.ngaySinh)));
        if (trung && !confirm('Có thể TRÙNG với hồ sơ đã có: ' + trung.hoTen + '. Quy trình yêu cầu mỗi người một hồ sơ, không thống kê trùng. Vẫn lưu?')) return;
        r.capNhat = new Date().toISOString(); r.boi = (typeof currentUser !== 'undefined' && currentUser && currentUser.email) || '';
        if (cu >= 0) ds[cu] = r; else ds.push(r);
        await nkdbGhi(ds);
        try { ghiNhatKy((cu >= 0 ? 'Sửa' : 'Thêm') + ' hồ sơ nhân khẩu đặc biệt', r.hoTen, ''); } catch (e) { }
        nkdbVe();
    };
    window.nkdbXoa = async function (id) {
        const ds = nkdbDs(), r = ds.find(x => x.id === id); if (!r) return;
        if (!confirm('Xóa hồ sơ nhân khẩu đặc biệt của ' + r.hoTen + '? Không khôi phục được.')) return;
        await nkdbGhi(ds.filter(x => x.id !== id));
        try { ghiNhatKy('Xóa hồ sơ nhân khẩu đặc biệt', r.hoTen, ''); } catch (e) { }
        nkdbVe();
    };

    // ===================== DANH MỤC MẪU & HỘP THOẠI =====================
    const F = {
        txt: (k, nhan, mac, rong) => ({ k, nhan, loai: 'text', mac, rong }), date: (k, nhan, mac) => ({ k, nhan, loai: 'date', mac }),
        area: (k, nhan, mac, ph, dong) => ({ k, nhan, loai: 'area', mac, ph, dong }), chk: (k, nhan, mac) => ({ k, nhan, loai: 'chk', mac }), sel: (k, nhan, opts, mac) => ({ k, nhan, loai: 'sel', opts, mac }),
        dl: (k, nhan, opts, ph) => ({ k, nhan, loai: 'dl', opts, ph, mac: () => '' }), nut: (nhan, goi, gc) => ({ k: '_nut' + nhan.length + goi.length, nhan, loai: 'nut', goi, gc })
    };
    const namNay = () => String(new Date().getFullYear());
    const dauNam = () => namNay() + '-01-01';
    const nhoKey = k => 'kvNho_' + k + '_' + (((typeof currentUser !== 'undefined' && currentUser && currentUser.email) || '').toLowerCase());
    // ---- Dữ liệu sổ (danh sách cán bộ bàn giao, tổ chức KV5 có số ĐDCN, kế hoạch tuần KV4…) lưu trên MÁY CHỦ
    // (collection "so_cskv", phân quyền theo phường/khu vực/Ô như hộ khẩu), dùng chung cho cán bộ cùng địa bàn và
    // cán bộ nhận bàn giao; không để lại trên máy. Máy chủ chưa mở quyền thì tạm lưu trên máy như cũ.
    const kvSoCS = { tai: false, mayChu: false, loi: '', pvId: '', duLieu: {}, kv4Tuan: {}, ban: {}, banTuan: {} };
    function kvSoPhamVi() {
        const u = (typeof currentUser !== 'undefined' && currentUser) || {}, ph = typeof khuVucHienTai !== 'undefined' ? khuVucHienTai : '', em = String(u.email || '').toLowerCase();
        if (u.role === 'can_bo' && Array.isArray(u.khuVucPhuTrach) && u.khuVucPhuTrach.length) {
            const kv = u.khuVucPhuTrach[0], o = (Array.isArray(u.oPhuTrach) && u.oPhuTrach.length) ? u.oPhuTrach[0] : null;
            return { id: [ph, kv, o || 'ca_khu_vuc'].join('__'), phuong: ph, khuVuc: kv, o };
        }
        return { id: [ph, 'QL', em].join('__'), phuong: ph, khuVuc: null, o: null };
    }
    const kvSoDocId = s => String(s).replace(/[\/\\#?\[\]\s]+/g, '_').slice(0, 600);
    const kvCoMayChu = () => typeof CHE_DO_FIREBASE !== 'undefined' && CHE_DO_FIREBASE && typeof dbFirestore !== 'undefined' && dbFirestore && typeof currentUser !== 'undefined' && currentUser && currentUser.email;
    const KV4_LOCAL = () => 'kvKV4Tuan_' + (((typeof currentUser !== 'undefined' && currentUser && currentUser.email) || '').toLowerCase());
    function kvKhoaMay() { const em = '_' + (((typeof currentUser !== 'undefined' && currentUser && currentUser.email) || '').toLowerCase()), ds = []; try { for (let i = 0; i < localStorage.length; i++) { const k = localStorage.key(i); if (k && k.indexOf('kvNho_') === 0 && k.slice(-em.length) === em) ds.push([k, k.slice(6, k.length - em.length)]); } } catch (e) { } return ds; }
    async function kvSoTai(lamMoi) {
        const pv = kvSoPhamVi();
        if (kvSoCS.tai && !lamMoi && kvSoCS.pvId === pv.id) return kvSoCS;
        kvSoCS.tai = true; kvSoCS.pvId = pv.id; kvSoCS.loi = ''; kvSoCS.ban = {}; kvSoCS.banTuan = {};
        if (!kvCoMayChu()) { kvSoCS.mayChu = false; return kvSoCS; }
        try {
            const snap = await dbFirestore.collection('so_cskv').doc(kvSoDocId(pv.id)).get();
            const d = snap.exists ? (snap.data() || {}) : {};
            kvSoCS.duLieu = Object.assign({}, d.duLieu || {}); kvSoCS.kv4Tuan = Object.assign({}, d.kv4Tuan || {}); kvSoCS.mayChu = true;
            // Chuyển dữ liệu sổ cũ đang nằm trên máy lên máy chủ (một lần), rồi xóa khỏi máy
            const cu = kvKhoaMay(); let chuyen = 0;
            cu.forEach(([kk, k]) => { if (kvSoCS.duLieu[k] == null || kvSoCS.duLieu[k] === '') { const val = localStorage.getItem(kk); if (val) { kvSoCS.duLieu[k] = val; kvSoCS.ban[k] = 1; chuyen++; } } });
            let t4 = {}; try { t4 = JSON.parse(localStorage.getItem(KV4_LOCAL()) || '{}') || {}; } catch (e) { }
            Object.keys(t4).forEach(w => { if (!kvSoCS.kv4Tuan[w]) { kvSoCS.kv4Tuan[w] = t4[w]; kvSoCS.banTuan[w] = 1; chuyen++; } });
            if (chuyen) await kvSoLuu();
            if (!kvSoCS.loi) { cu.forEach(([kk]) => { try { localStorage.removeItem(kk); } catch (e) { } }); try { localStorage.removeItem(KV4_LOCAL()); } catch (e) { } }
        } catch (e) {
            kvSoCS.mayChu = false;
            kvSoCS.loi = (e && e.code === 'permission-denied') ? 'Máy chủ chưa mở quyền lưu dữ liệu sổ (Admin cần đăng phần Rules bổ sung "so_cskv") — dữ liệu sổ tạm lưu trên máy này.' : 'Chưa tải được dữ liệu sổ từ máy chủ (' + ((e && (e.message || e.code)) || 'lỗi') + ') — tạm dùng dữ liệu trên máy này.';
        }
        return kvSoCS;
    }
    async function kvSoLuu() {
        if (!kvSoCS.mayChu) return false;
        const k1 = Object.keys(kvSoCS.ban), k2 = Object.keys(kvSoCS.banTuan); if (!k1.length && !k2.length) return true;
        const pv = kvSoPhamVi(), du = {}, tu = {}; k1.forEach(k => { du[k] = kvSoCS.duLieu[k] == null ? '' : String(kvSoCS.duLieu[k]); }); k2.forEach(w => { tu[w] = kvSoCS.kv4Tuan[w]; });
        const doc = { phuong: pv.phuong, khuVuc: pv.khuVuc, o: pv.o, capNhatBoi: currentUser.email.toLowerCase(), capNhatLuc: firebase.firestore.FieldValue.serverTimestamp() };
        if (k1.length) doc.duLieu = du; if (k2.length) doc.kv4Tuan = tu;
        try { await dbFirestore.collection('so_cskv').doc(kvSoDocId(pv.id)).set(doc, { merge: true }); kvSoCS.ban = {}; kvSoCS.banTuan = {}; return true; }
        catch (e) { kvSoCS.loi = 'Không lưu được dữ liệu sổ lên máy chủ (' + ((e && (e.message || e.code)) || 'lỗi') + ').'; return false; }
    }
    const nho = k => { if (kvSoCS.mayChu) { const x = kvSoCS.duLieu[k]; return x == null ? null : String(x); } try { return localStorage.getItem(nhoKey(k)); } catch (e) { return null; } };
    const ghiNho = (k, v) => {
        v = v == null ? '' : String(v);
        if (kvSoCS.mayChu) { if (kvSoCS.duLieu[k] !== v) { kvSoCS.duLieu[k] = v; kvSoCS.ban[k] = 1; } return; }
        try { localStorage.setItem(nhoKey(k), v); } catch (e) { }
    };
    // ---- Kế hoạch / kết quả từng tuần (KV4): khóa = ngày Thứ Hai của tuần (yyyy-mm-dd)
    function kvThuHai(d) { d = d ? new Date(d) : new Date(); d = new Date(d.getFullYear(), d.getMonth(), d.getDate()); d.setDate(d.getDate() - (d.getDay() + 6) % 7); return d; }
    const kvKhoaTuan = d => kvISO(kvThuHai(d));
    function kvTuanDocMay() { try { return JSON.parse(localStorage.getItem(KV4_LOCAL()) || '{}') || {}; } catch (e) { return {}; } }
    function kvTuanLay(w) { return (kvSoCS.mayChu ? kvSoCS.kv4Tuan[w] : kvTuanDocMay()[w]) || null; }
    function kvTuanGhi(w, obj) {
        const cu = kvTuanLay(w) || {}, moi = Object.assign({}, cu, obj);
        if (kvSoCS.mayChu) { kvSoCS.kv4Tuan[w] = moi; kvSoCS.banTuan[w] = 1; return; }
        const t = kvTuanDocMay(); t[w] = moi; const ks = Object.keys(t).sort(); ks.slice(0, Math.max(0, ks.length - 30)).forEach(k => delete t[k]);
        try { localStorage.setItem(KV4_LOCAL(), JSON.stringify(t)); } catch (e) { }
    }
    // Các ô được nhớ lại cho lần lập sau (trên máy đang dùng, theo tài khoản)
    const KV_NHO = { dsCanBo: m => 'dsCanBo_' + m, dsToChuc: () => 'dsToChuc', dacDiem: () => 'dacDiem', kinhTe: () => 'kinhTe', phongChong: () => 'phongChong', noiDungTuan: () => 'noiDungTuan', quyenSo: m => 'quyenSo_' + m, thoiGianLap: m => 'thoiGianLap_' + m };
    const CA = [F.txt('caTinh', 'CÔNG AN (1) — tỉnh/thành phố', ch => kvBoCongAn(ch.capTren)), F.txt('caXa', 'CÔNG AN (2) — xã/phường/đặc khu', ch => kvBoCongAn(ch.donVi))];
    const SO = m => [F.txt('diaBan', 'Địa bàn', ch => kvDiaBanMacDinh(ch), true), F.txt('quyenSo', 'Quyển số', () => nho('quyenSo_' + m) || ''), F.txt('thoiGianLap', 'Thời gian lập', () => nho('thoiGianLap_' + m) || '')];
    const CANBO = m => F.area('dsCanBo', 'Trang "Cán bộ quản lý" — mỗi dòng: Họ tên | Ngày nhận quản lý | Ngày nhận bàn giao | Người giao | Người nhận | Ghi chú', ch => { const x = nho('dsCanBo_' + m); return x != null ? x : (T(ch.canBoTen) ? T(ch.canBoTen) + ' |  |  |  |  | ' : ''); }, 'VD: Nguyễn Văn A | 01/02/2025 | 01/02/2025 | Trần Văn B | Nguyễn Văn A | ', 2);
    const PHAN = (m, mucLuc, tenND) => [F.chk('p_bia', 'In bìa sổ', () => true), F.chk('p_canbo', 'In trang "Cán bộ quản lý"', () => true)].concat(mucLuc ? [F.chk('p_mucluc', 'In "Mục lục"', () => true)] : []).concat([F.chk('p_noidung', tenND || 'In các trang sổ (có dữ liệu)', () => true), CANBO(m)]);
    const CT = F.chk('chuThich', 'Giữ số chú thích (1), (2)… và dòng chú thích như bản gốc', () => true);
    function kvPhan(v) { return { bia: v.p_bia !== false, canbo: v.p_canbo !== false, mucluc: v.p_mucluc !== false, noidung: v.p_noidung !== false }; }
    const DIEN_KV3 = () => ['(Tất cả diện)'].concat(Array.from(new Set((typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).map(d => T(d.dienDoiTuong)).filter(Boolean))).sort());
    const DT_OPTS = () => [['', '(Không chọn)']].concat((typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).slice().sort((a, b) => String(a.hoTen || '').localeCompare(String(b.hoTen || ''), 'vi')).map(d => [d.id, T(d.hoTen) + ' — ' + T(d.dienDoiTuong)]));
    const SV_OPTS = () => [['', '(Không chọn — nhập tay)']].concat((kvNKCache || []).slice().sort((a, b) => String(b.ngayXayRa || '').localeCompare(String(a.ngayXayRa || ''))).slice(0, 300).map(n => [n.id, (kvNgay(n.ngayXayRa) || '…') + ' — ' + T(n.tieuDe) + (n.loaiVu ? ' (' + n.loaiVu + ')' : '')]));
    const KV_MAU = [
        { id: 'KV1', ten: 'Sổ kiểm tra cư trú', ngang: true, html: kv1Html, xlsx: kv1Xlsx, co: 12,
            truong: CA.concat(SO('KV1'), [F.date('tuNgay', 'Kiểm tra từ ngày', dauNam), F.date('denNgay', 'đến ngày', kvHomNay), F.sel('phamVi', 'Hộ đưa vào sổ', [['kt', 'Các lần kiểm tra trong khoảng thời gian trên'], ['tatca', 'Thêm các hộ chưa kiểm tra (để kiểm tra, ghi tay)']], () => 'kt'), F.txt('soDong', 'Số dòng mỗi trang (tối đa 16)', () => '16'), CT], PHAN('KV1')),
            ghi: 'Mỗi lần bấm “Đã kiểm tra” trong chi tiết hộ là một dòng sổ (ngày, loại kiểm tra, kết quả). Trang trái cột (1)–(7), trang phải cột (8)–(19), dòng hai trang khớp nhau. Nhân khẩu có thay đổi ghi tiếp các dòng bên phải.' },
        { id: 'KV2', ten: 'Danh sách hộ, nhân khẩu', ngang: true, html: kv2Html, xlsx: kv2Xlsx, co: 12, sauVe: kvLocSauVe,
            truong: CA.concat(SO('KV2'), [...kvLocTruong(), F.sel('tachTheo', 'Tách sổ theo', [['', 'Không tách (theo Ô, địa chỉ)'], ['tuyen', 'Tuyến (đường, hẻm) — mỗi tuyến một phần'], ['o', 'Ô — mỗi Ô một phần']], () => ''),
                F.txt('chonTuyen', 'Chỉ lấy các tuyến (để trống = tất cả). VD: B6-B10, Nam Cao, /4', () => ''), F.chk('chanLe', 'Trong mỗi tuyến xếp số nhà chẵn trước, lẻ sau', () => false), F.chk('trangNgan', 'Trang ngăn đầu mỗi tuyến/Ô (khi tách)', () => true),
                F.nut('📦 Mỗi tuyến một file Word (.zip)', 'kvKV2TheoTuyen()', 'Theo bộ lọc tuyến ở trên; mỗi file đủ bìa, mục lục, trang hộ; dòng Địa bàn ghi kèm tên tuyến.'),
                F.chk('moiHoMotTrang', 'Mỗi hộ một trang (như sổ giấy)', () => true), F.chk('boGiam', 'Bỏ người đã chết, đã xóa khẩu, đã chuyển đi', () => false), F.chk('ghiChuHo', 'Ghi chú của hộ vào cột Ghi chú (dòng chủ hộ)', () => false), F.chk('dtQHXH', 'Cột (16): ghi người trong hộ thuộc diện đối tượng KV3', () => true), CT], PHAN('KV2', true)),
            ghi: '“Mục lục” tự đánh số trang theo thứ tự hộ (mỗi hộ bắt đầu một trang mới). Cột (12) lấy nơi thường trú gốc của hộ tạm trú; cột (13) từ biến động chuyển đi; cột (15) hộ “Nơi ở hiện nay”.' },
        { id: 'TH', ten: 'Tổng hợp tình hình địa bàn theo khu vực/Ô (cho tổ trưởng, chỉ huy)', ngang: true, html: thHtml, xlsx: thXlsx, co: 10, khongSo: true,
            tai: async c => { const nk = await kvTaiTheoKy(c); try { c._tt = await ttTaiDs(true); } catch (e) { c._tt = []; } return nk; },
            truong: CA.concat([...kyFields(), F.date('tuNgay', 'Từ ngày', () => kyMacDinh().tu), F.date('denNgay', 'Đến ngày', () => kyMacDinh().den), F.sel('theoTH', 'Mỗi dòng là', [['kv', 'Một khu vực'], ['o', 'Một Ô'], ['kvo', 'Khu vực — Ô']], () => 'kv'), F.date('ngay', 'Ngày lập', kvHomNay)]), sauVe: kySauVe,
            ghi: 'Mỗi khu vực/Ô một dòng: hộ, nhân khẩu, thường trú, tạm trú (sắp/đã hết hạn), NOHN, lưu trú, đối tượng, kiểm tra cư trú, sự vụ và thủ tục trong kỳ. Chỉ huy, cán bộ dữ liệu thấy toàn phường; CSKV thấy khu vực/Ô của mình.' },
        { id: 'TUYEN', ten: 'Tổng hợp theo tuyến (danh mục tuyến của Ô)', ngang: true, html: kvTuyenHtml, xlsx: kvTuyenXlsx, co: 12, khongSo: true,
            truong: CA.concat([F.txt('diaBan', 'Địa bàn', ch => kvDiaBanMacDinh(ch), true),
                F.area('dmTuyen', 'Danh mục tuyến của khu vực/Ô — mỗi dòng một tuyến, theo thứ tự đi địa bàn; gộp cách viết khác bằng “Tên: từ khóa, từ khóa”', () => kvTuyenDmTxt(), 'B1\nB2\nNam Cao: Nam Cao, Đường Nam Cao\n/4', 6),
                F.nut('⚡ Lập danh mục từ địa chỉ các hộ', 'kvTuyenLapDm()', 'Tự đọc tên đường/hẻm sau số nhà; giữ các dòng đã có.'), F.nut('💾 Lưu danh mục tuyến', 'kvTuyenLuuDm()', 'Lưu theo khu vực/Ô của anh/chị (máy chủ), cán bộ cùng địa bàn dùng chung; dùng cho KV2, phiếu đi địa bàn, ô “Tuyến” ở chi tiết hộ.'),
                F.sel('tachTheo', 'Tổng hợp theo', [['tuyen', 'Tuyến'], ['o', 'Ô']], () => 'tuyen'), F.txt('chonTuyen', 'Chỉ lấy các tuyến (để trống = tất cả). VD: B6-B10, Nam Cao', () => '')]),
            ghi: 'Mỗi tuyến: số hộ, nhân khẩu, tạm trú sắp/đã hết hạn, đối tượng KV3, hộ lâu chưa kiểm tra. Hộ gán tuyến tay ở Chi tiết hộ (ô “Tuyến”) được ưu tiên.' },
        { id: 'PDB', ten: 'Phiếu đi địa bàn theo tuyến', ngang: true, html: kvPdbHtml, co: 11, khongSo: true, sauVe: kvLocSauVe,
            truong: CA.concat([F.txt('diaBan', 'Địa bàn', ch => kvDiaBanMacDinh(ch), true), F.sel('tachTheo', 'Chia phiếu theo', [['tuyen', 'Tuyến'], ['o', 'Ô']], () => 'tuyen'), F.txt('chonTuyen', 'Tuyến cần đi (để trống = tất cả). VD: B6-B10', () => ''), ...kvLocTruong(), F.chk('chanLe', 'Xếp số chẵn trước, lẻ sau', () => false)]),
            ghi: 'Mỗi tuyến một trang: hộ theo thứ tự số nhà, lưu ý tạm trú hết hạn và đối tượng, ô đánh dấu đã kiểm tra và cột ghi biến động — in mang theo khi đi địa bàn.' },
        { id: 'KV3', ten: 'Danh sách đối tượng', ngang: true, html: kv3Html, xlsx: kv3Xlsx, co: 12,
            truong: CA.concat(SO('KV3'), [F.sel('locNhom', 'Nhóm quản lý', [['', '(Cả hai nhóm)'], ['phap_luat', 'Quản lý theo quy định pháp luật'], ['nghiep_vu', 'Quản lý theo yêu cầu nghiệp vụ'], ['khac', 'Đối tượng khác (tạm giữ, tạm giam)']], () => ''), F.sel('locDien', 'Diện đối tượng', DIEN_KV3, () => '(Tất cả diện)'), F.chk('xepNhom', 'Xếp theo nhóm: pháp luật, nghiệp vụ, rồi đối tượng khác (trong nhóm theo tên)', () => true), F.chk('chiDangQL', 'Bỏ hồ sơ đã kết thúc quản lý', () => true), F.chk('boSungHo', 'Ô còn trống (cha, mẹ, vợ/chồng, ngày sinh, CCCD, nơi ở…) tự lấy từ dữ liệu hộ, nhân khẩu đang quản lý', () => true), F.chk('tuThayDoi', 'Mục 19 “Các thay đổi khác” tự ghi các thay đổi đã có trong dữ liệu (chuyển diện, đổi nơi ở, số định danh, chuyển đi, chết…)', () => true), F.chk('boBanSua', 'Bỏ qua bản đã sửa đã lưu — dựng lại toàn bộ từ hồ sơ đối tượng', () => false), CT], PHAN('KV3', true)),
            tai: async () => { await kv3Nap(); return null; },
            ghi: 'Mỗi đối tượng 2 trang, chia 2 cột như sổ giấy (mục 1–16 trang đầu, mục 17–19 trang sau). Bản in có ảnh; bản Word để khung “Ảnh” để dán ảnh.' },
        { id: 'KV4', ten: 'Sổ kế hoạch công tác tuần', ngang: false, html: kv4Html, xlsx: kv4Xlsx, co: 12, tai: kvTaiTheoKy,
            truong: CA.concat([F.txt('nam', 'Năm', namNay), F.date('tuNgay', 'Từ tuần có ngày', kvHomNay), F.date('denNgay', 'đến tuần có ngày', kvHomNay), F.chk('dienNgay', 'Điền sẵn ngày của từng thứ trong tuần', () => true),
                F.area('noiDungTuan', 'Kế hoạch tuần đầu — mỗi dòng: Thứ | Nội dung | Địa điểm | Ghi chú', () => { const x = kvTuanLay(kvKhoaTuan()); return (x && x.keHoach) || ''; }, 'VD: Thứ Hai | Kiểm tra cư trú các hộ tạm trú Ô1 | Ô1 | ', 5),
                F.nut('⚡ Gợi ý kế hoạch tuần từ dữ liệu', 'kvGoiYKV4()', 'Hộ chưa kiểm tra quá 30 ngày, đối tượng đang quản lý, sự vụ đang xử lý, cơ sở kinh doanh có điều kiện…'),
                F.area('ketQuaTuan', 'Kết quả thực hiện tuần đầu — ghi thêm (mỗi dòng: Nội dung | Ghi chú); phần mềm tự ghi thêm kết quả từ dữ liệu', () => { const x = kvTuanLay(kvKhoaTuan()); return (x && x.ketQua) || ''; }, 'VD: Đã kiểm tra 12 hộ tạm trú Ô1, nhắc 3 hộ gia hạn | ', 3),
                F.nut('💾 Lưu kế hoạch, kết quả tuần', 'kvLuuKV4()', 'Lưu lên máy chủ theo tuần (Thứ Hai của tuần đầu đã chọn); các tuần sau trong sổ dùng bản đã lưu. Nhắc việc đầu tuần/cuối tuần dựa vào đây.'),
                F.chk('ketQuaTuDong', 'Tự ghi “Kết quả thực hiện” từ dữ liệu của tuần (kiểm tra cư trú, nhật ký địa bàn)', () => true), CT, F.chk('p_bia', 'In bìa sổ', () => true), F.chk('p_noidung', 'In các trang kế hoạch tuần', () => true)]),
            ghi: 'Mỗi tuần 2 trang (A4 dọc): trang trái Kế hoạch công tác + Phê duyệt; trang phải Kết quả thực hiện + Kiến nghị, Nhận xét.' },
        { id: 'KV5', ten: 'Danh sách các tổ chức quần chúng tham gia bảo vệ ANTT', ngang: true, html: kv5Html, xlsx: kv5Xlsx, co: 12,
            truong: CA.concat([SO('KV5')[0], SO('KV5')[2], F.area('dsToChuc', 'Tổ chức và thành viên — dòng tổ chức: Tên | Thời gian thành lập | Quyết định số | Xếp loại hoạt động (Khá/Trung bình/Yếu — tùy chọn, tự vào KV8 mục 8); dòng thành viên bắt đầu bằng “-”: Họ tên | Chức danh | Ngày sinh | SĐT | Số ĐDCN | Nơi cư trú | Phân công nhiệm vụ | Ghi chú', () => nho('dsToChuc') || '', 'Tổ bảo vệ ANTT Ô1 | 01/7/2024 | 15/QĐ-UBND\n- Nguyễn Văn A | Tổ trưởng | 1965 | 0909… | 0920… | Ô1 | Phụ trách chung |', 7), F.txt('soTrangMoiTC', 'Số trang danh sách tối thiểu cho mỗi tổ chức', () => '1'), CT], PHAN('KV5', true)),
            ghi: 'Danh sách tổ chức, thành viên được nhớ lại cho lần sau (trên máy này). Mỗi trang 20 dòng thành viên.' },
        { id: 'KV6', ten: 'Báo cáo kết quả nắm tình hình', ngang: false, html: kv6Html, co: 13,
            truong: CA.concat([F.txt('so', 'Số', () => ''), F.txt('doMat', 'Độ mật', () => ''), F.txt('kinhGui', 'Kính gửi', ch => 'Trưởng Công an ' + T(ch.tenPhuong), true),
                F.sel('suVuId', 'Lấy từ sự vụ trong Nhật ký địa bàn (tự điền mục 1, Địa chỉ, 3, 6)', SV_OPTS, () => ''),
                F.txt('veViec', '1. Về việc', () => '', true), F.txt('canBoXM', '2. Cán bộ xác minh', ch => [T(ch.capBac), T(ch.canBoTen)].filter(Boolean).join(' ')), F.txt('diaChi', 'Địa chỉ', () => ''), F.txt('linhVuc', '3. Lĩnh vực', () => ''), F.txt('donVi', 'Đơn vị', ch => T(ch.donViCB)),
                F.sel('doiTuongId', '4. Đối tượng gây ra — chọn từ hồ sơ KV3', DT_OPTS, () => ''), F.dl('nhanKhau', '4. hoặc chọn nhân khẩu trong địa bàn (gõ tên để tìm)', kvDsNKOpts, 'Gõ họ tên…'), F.area('dsDoiTuong', '4. Người khác (mỗi dòng: Họ tên; năm sinh; Nam/Nữ; số ĐDCN; nơi ở; nghề nghiệp; ghi chú)', () => ''),
                F.chk('kemKV7', '4. Đối tượng cần xác minh, điều tra tiếp hoặc áp dụng tạm giữ, tạm giam → báo cáo phải kèm KV7', () => false), F.nut('📎 Làm báo cáo về người (KV7) kèm theo', 'kvLamKV7Kem()', 'Mở KV7 điền sẵn người ở mục 4 và nội dung vụ việc'), F.area('dsNguoi', '5a. Thiệt hại về người (cùng cách ghi)', () => ''), F.area('dsTaiSan', '5b. Thiệt hại tài sản (mỗi dòng: Tên tài sản; số lượng, giá trị; chủ sở hữu; đơn vị/người bảo quản; ghi chú)', () => ''),
                F.area('tomTat', '6. Tóm tắt tình hình', () => ''), F.area('bienPhap', '7. Các biện pháp đã thực hiện', () => ''), F.area('deXuat', '8. Đề xuất', () => ''), F.area('taiLieu', '9. Tài liệu kèm theo (mỗi dòng một tài liệu)', () => ''), F.date('ngay', 'Ngày báo cáo', kvHomNay), CT]) },
        { id: 'KV7', ten: 'Báo cáo về người', ngang: false, html: kv7Html, co: 13,
            truong: CA.concat([F.txt('so', 'Số', () => ''), F.txt('doMat', 'Độ mật', () => ''), F.txt('kinhGui', 'Kính gửi', ch => 'Trưởng Công an ' + T(ch.tenPhuong), true), F.sel('doiTuongId', 'Người được báo cáo — chọn từ hồ sơ KV3', DT_OPTS, () => ''), F.dl('nhanKhau', 'hoặc chọn nhân khẩu trong địa bàn (gõ tên để tìm)', kvDsNKOpts, 'Gõ họ tên…'), F.txt('noiSinh', 'Nơi sinh', () => '', true), F.txt('diaBan', 'Địa bàn phụ trách (nếu chưa khai ở Thông tin cán bộ)', ch => kvDiaBanMacDinh(ch), true),
                F.area('noiDung', 'I. Nội dung', () => ''), F.area('yKien', 'II. Ý kiến nhận xét và đề xuất', () => ''), F.date('ngay', 'Ngày báo cáo', kvHomNay), CT]) },
        { id: 'KV8', ten: 'Báo cáo tình hình, kết quả công tác của CSKV', ngang: true, html: kv8Html, co: 13, tai: async c => { const nk = await kvTaiTheoKy(c); try { c._tv = await ctTaiTamVang(); } catch (e) { c._tv = []; } try { c._tt = await ttTaiDs(true); } catch (e) { c._tt = []; } return nk; },
            truong: [F.txt('caXa', 'Đơn vị (CÔNG AN …)', ch => kvBoCongAn(ch.donVi)), F.txt('soCV', '(1) Số công văn', () => ''), ...kyFields(), F.date('tuNgay', 'Từ ngày', () => kyMacDinh().tu), F.date('denNgay', 'Đến ngày', () => kyMacDinh().den),
                F.chk('tuDien', 'Tự điền số liệu: III.1 nắm tình hình, III.2 mâu thuẫn (từ Nhật ký địa bàn), III.3 cư trú, III.4 đối tượng (theo Ô), III.6 cơ sở', () => true),
                F.nut('⚡ Soạn tự động mục I.1 và II từ dữ liệu', 'kvSoanKV8()', 'Dân cư, dân tộc, tôn giáo theo Ô; công việc đã làm trong kỳ (kiểm tra cư trú, sự vụ, đối tượng, biến động).'),
                F.sel('dongKV8', 'Dòng các bảng mục III', [['', 'Như mẫu gốc: CAX / CAP / CA ĐẶC KHU / Tổng số (số liệu ghi ở dòng CAP)'], ['O', 'Chia theo từng Ô (xem nội bộ)']], () => ''), F.area('dacDiem', 'I. Tình hình ANTT — đoạn 1 (dân cư, dân tộc, tôn giáo)', () => nho('dacDiem') || ''), F.area('kinhTe', 'I. Tình hình ANTT — đoạn 2 (kinh tế, văn hóa, xã hội)', () => nho('kinhTe') || ''), F.area('phongChong', 'I. Tình hình ANTT — đoạn 3 (phòng, chống tội phạm, giữ gìn TTATXH)', () => nho('phongChong') || ''),
                F.area('tomTatCV', 'II. Tóm tắt công việc CSKV đã thực hiện', () => ''), F.area('deXuat', 'IV. Ý kiến đề xuất', () => ''), F.date('ngay', 'Ngày báo cáo', kvHomNay), CT,
                F.nut('📦 Tải KV8 kèm CT13 cùng kỳ', 'kvBoKy({ kv8: true, tuHop: true })', 'Một file .zip: KV8 (Word, đúng nội dung đang soạn) + CT13 Thống kê tình hình, kết quả đăng ký, quản lý cư trú (Word + Excel) cùng khoảng ngày.')], sauVe: d => { kySauVe(d); bskSauVe(); },
            ghi: 'Bố cục 9 bảng lấy nguyên từ file KV8 anh/chị gửi. Số liệu tự điền chỉ trong phạm vi được phân quyền; ô nào phần mềm chưa có dữ liệu thì để trống — sửa/ghi thêm bằng nút “✏️ Sửa trực tiếp”.' },
        { id: 'KV9', ten: 'Báo cáo thống kê tình hình địa bàn, lực lượng CSKV', ngang: true, a3: true, html: kv9Html, xlsx: kv9Xlsx, co: 12,
            truong: [F.txt('caXa', 'CÔNG AN … (đơn vị báo cáo)', ch => kvBoCongAn(ch.donVi)), F.txt('soCV', '(1) Số công văn', () => ''), F.date('tuNgay', 'Từ ngày', dauNam), F.date('denNgay', 'Đến ngày', kvHomNay), F.area('kienNghi', '3. Kiến nghị, đề xuất', () => ''), F.area('ghiChu', 'Ghi chú (họ tên, cấp bậc, đơn vị, lý do… cho cột 41–54)', () => ''), F.date('ngay', 'Ngày báo cáo', () => ''), CT],
            ghi: 'Khổ A3 ngang như bản gốc. Số liệu lực lượng do đơn vị tổng hợp: gõ số ngay trên bản xem trước bằng nút “✏️ Sửa trực tiếp”, hoặc dùng bản Excel (mỗi bảng một sheet).' },
        { id: 'KV10', ten: 'Sổ nhật ký quản lý địa bàn', ngang: true, html: kv10Html, xlsx: kv10Xlsx, co: 12, tai: kvTaiTheoKy,
            truong: CA.concat([SO('KV10')[0], F.date('tuNgay', 'Sự vụ từ ngày', dauNam), F.date('denNgay', 'đến ngày', kvHomNay), CT], PHAN('KV10', false, 'In các trang nhật ký (có dữ liệu)'), [
                F.nut('📦 Tải KV10 kèm các báo cáo KV6 trong kỳ', 'kvBoKy({ kv10: true, tuHop: true })', 'Một file .zip: Sổ nhật ký KV10 + mỗi sự vụ đã đánh dấu “Viết báo cáo” một Báo cáo kết quả nắm tình hình KV6.')]),
            ghi: 'Lấy từ “Nhật ký địa bàn”: thời gian, nguồn thông tin, nội dung, tính chất (theo loại vụ), xử lý (xác minh, viết báo cáo, lưu tin — đánh dấu ngay trong Nhật ký địa bàn), kết quả.' }
    ];
    KV_MAU.push({ id: 'CT13', ten: 'Thống kê tình hình, kết quả đăng ký, quản lý cư trú', ngang: true, le: [1.2, 1.2, 1.0, 1.3], khongSo: true, html: ct13Html, xlsx: ct13Xlsx, co: 11, tai: ct13Tai,
        truong: CA.concat(kyFields(), [F.date('tuNgay', 'Từ ngày', () => kyMacDinh().tu), F.date('denNgay', 'Đến ngày', () => kyMacDinh().den),
            F.chk('tuDien', 'Tự điền số liệu “Kỳ này” từ dữ liệu (hộ, nhân khẩu, tạm vắng, đối tượng, kiểm tra cư trú, gia hạn, biến động)', () => true),
            F.chk('kyTruoc', 'Dòng “Kỳ trước”: số đã chốt ở lần lập trước; chưa có thì tự tính lại tại ngày trước kỳ. “Tăng (+); giảm (-)” tự tính', () => true),
            F.date('ngay', 'Ngày lập', kvHomNay),
            F.nut('📦 Tải CT13 kèm KV8 cùng kỳ', 'kvBoKy({ kv8: true, tuHop: true })', 'Một file .zip: CT13 (Word + Excel) và Báo cáo KV8 cùng khoảng ngày.')]), sauVe: d => { kySauVe(d); bskSauVe(); },
        ghi: 'Mẫu CT13 ban hành theo Thông tư số 116/2026/TT-BCA ngày 29/6/2026 — dựng đúng 3 trang A4 ngang của bản gốc. Ô phần mềm chưa có dữ liệu (đăng ký mới, tách hộ, xử lý vi phạm, tàng thư…) để trống: điền bằng “✏️ Sửa trực tiếp” hoặc bản Excel.' });
    ctMauDangKy(KV_MAU);
    window.KV_MAU = KV_MAU;

    let kvMau = null, kvVe = null, kvSua = false;
    function kvDocV(mau) {
        const v = {};
        mau.truong.forEach(t => { if (t.loai === 'nut') return; const e = document.getElementById('kvf_' + t.k); if (!e) return; v[t.k] = t.loai === 'chk' ? e.checked : (e.value || '').trim(); });
        if (v.locDien === '(Tất cả diện)') v.locDien = '';
        if (kvMau && kvMau._chiId) v.chiId = kvMau._chiId;
        if (kvMau && kvMau._ttId) v.ttId = kvMau._ttId;
        return v;
    }
    function kvVeTruong(mau, dat) {
        const ch = cdCauHinh(); dat = dat || {};
        return mau.truong.map(t => {
            const id = 'kvf_' + t.k; let val = dat[t.k] != null ? dat[t.k] : (t.mac ? t.mac(ch) : '');
            if (val == null) val = '';
            let inp;
            if (t.loai === 'nut') return `<div class="cd-f cd-r"><button type="button" class="btn-phu px-3 py-1.5 rounded text-xs font-bold" onclick="${t.goi}">${E(t.nhan)}</button>${t.gc ? `<span class="cd-gc ml-2">${E(t.gc)}</span>` : ''}</div>`;
            if (t.loai === 'area') inp = `<textarea id="${id}" rows="${t.dong || 3}" class="cd-o" placeholder="${E(t.ph || '')}">${E(val)}</textarea>`;
            else if (t.loai === 'chk') return `<div class="cd-f cd-r"><label class="cd-chk"><input type="checkbox" id="${id}"${val ? ' checked' : ''}> ${E(t.nhan)}</label></div>`;
            else if (t.loai === 'sel') { const op = typeof t.opts === 'function' ? t.opts() : t.opts; inp = `<select id="${id}" class="cd-o">${op.map(o => { const [k, n] = Array.isArray(o) ? o : [o, o]; return `<option value="${E(k)}"${k === val ? ' selected' : ''}>${E(n)}</option>`; }).join('')}</select>`; }
            else if (t.loai === 'dl') { const op = t.opts(); inp = `<input type="text" id="${id}" list="${id}_dl" class="cd-o" placeholder="${E(t.ph || '')}" value="${E(val)}" autocomplete="off"><datalist id="${id}_dl">${op.map(x => `<option value="${E(x)}">`).join('')}</datalist>`; }
            else inp = `<input type="${t.loai === 'date' ? 'date' : 'text'}" id="${id}" class="cd-o" value="${E(val)}">`;
            return `<div class="cd-f${t.rong || t.loai === 'area' || t.loai === 'sel' || t.loai === 'dl' ? ' cd-r' : ''}"><label for="${id}">${E(t.nhan)}</label>${inp}</div>`;
        }).join('');
    }
    function kvTaoModal() {
        if (document.getElementById('kvModal')) return;
        const d = document.createElement('div');
        d.id = 'kvModal'; d.className = 'fixed inset-0 bg-black/85 hidden flex items-center justify-center p-2 z-[74]';
        d.innerHTML = `<div class="glass-card w-full max-w-7xl rounded-xl shadow-2xl p-3 text-sm flex flex-col" style="max-height:96vh">
  <div class="flex justify-between items-center border-b border-gray-700 pb-2 mb-2">
    <h3 class="font-bold">📚 Sổ &amp; biểu mẫu công tác Cảnh sát khu vực <span class="text-gray-400 font-normal text-xs">(TT ${KV_TT.so}, sửa đổi bởi TT ${KV_TT.sdSo})</span></h3>
    <button onclick="kvDong()" class="text-gray-300 hover:text-white font-bold text-xl">&times;</button>
  </div>
  <div class="cd-chia">
    <div class="cd-trai">
      <div id="kvDs" class="grid gap-1 mb-2" style="grid-template-columns:repeat(auto-fill,minmax(150px,1fr))"></div>
      <div id="kvTen" class="font-bold text-amber-300 mb-1"></div>
      <p id="kvGhi" class="cd-gc mb-2"></p>
      <div class="mb-2"><button type="button" class="dt-link text-xs text-sky-300 underline" onclick="cdMoCauHinh()">⚙️ Thông tin đơn vị &amp; cán bộ (họ tên, cấp bậc, chức vụ, Trưởng Công an…)</button></div>
      <div id="kvTruong" class="cd-luoi-f"></div>
    </div>
    <div class="cd-phai"><div class="flex flex-wrap items-center gap-2 mb-1"><span id="kvTrangThai" class="text-xs text-gray-400 mr-auto"></span>
      <button type="button" id="kvNutSua" onclick="kvBatSua()" class="bg-sky-800 hover:bg-sky-700 px-3 py-1 rounded text-xs font-bold" title="Gõ, sửa trực tiếp trên văn bản (kể cả các ô số liệu); Tải Word/In sẽ dùng đúng bản đã sửa">✏️ Sửa trực tiếp</button>
      <button type="button" id="kvNutLuuSua" onclick="kvLuuSua()" class="hidden bg-emerald-700 hover:bg-emerald-600 px-3 py-1 rounded text-xs font-bold" title="Lưu bản đang sửa lên máy chủ (theo mẫu + kỳ + người/hồ sơ đang chọn); mở lại bất cứ lúc nào">💾 Lưu bản sửa</button>
      <button type="button" id="kvNutBoSua" onclick="kvTatSua()" class="hidden bg-gray-700 hover:bg-gray-600 px-3 py-1 rounded text-xs" title="Bỏ các chỗ đã sửa, dựng lại từ dữ liệu">↺ Dựng lại từ dữ liệu</button>
      <button type="button" onclick="kvDsBanSua()" class="bg-gray-700 hover:bg-gray-600 px-3 py-1 rounded text-xs" title="Các bản đã sửa đã lưu: mở lại, xóa">📂 Bản đã lưu</button></div>
      <iframe id="kvXem" title="Xem trước" class="cd-xem"></iframe></div>
  </div>
  <div class="flex flex-wrap justify-end gap-2 border-t border-gray-700 pt-2 mt-2">
    <label class="flex items-center gap-1 text-xs text-amber-300 mr-auto" title="Che 10 ký tự đầu của số CCCD/HSCT trong file xuất ra"><input type="checkbox" id="kvChe" onchange="kvVePreview()"> Che 10 ký tự đầu CCCD/HSCT</label>
    <button onclick="kvBoThang()" class="bg-emerald-700 hover:bg-emerald-600 px-3 py-2 rounded font-bold" title="KV8 + CT13 + KV9 + KV10 (kèm KV6) của tháng này — tải một lần thành file .zip">📅 Bộ báo cáo tháng</button>
    <button onclick="kvBoKy()" class="bg-amber-700 hover:bg-amber-600 px-4 py-2 rounded font-bold" title="KV8 kèm CT13; KV10 kèm các báo cáo KV6 — tải một lần thành file .zip">📦 Bộ báo cáo theo kỳ</button>
    <button onclick="kvDong()" class="bg-gray-700 hover:bg-gray-600 px-4 py-2 rounded">Đóng</button>
    <button onclick="kvXuat('in')" class="btn-phu px-4 py-2 rounded font-bold">🖨️ In / PDF</button>
    <button id="kvNutXlsx" onclick="kvXuat('xlsx')" class="btn-phu px-4 py-2 rounded font-bold">📊 Tải Excel (.xlsx)</button>
    <button onclick="kvXuat('word')" class="btn-chinh px-4 py-2 rounded font-bold">📥 Tải Word (.docx)</button>
  </div></div>`;
        document.body.appendChild(d);
    }
    const kvBoQuaSua = () => !kvSua || confirm('Bản xem trước đang có chỗ sửa trực tiếp. Bỏ các chỗ đã sửa?');
    window.kvDong = function () { if (!kvBoQuaSua()) return; kvDatSua(false); const m = document.getElementById('kvModal'); if (m) m.classList.add('hidden'); };
    window.kvMo = async function (id, dat) {
        try { if (typeof cdTaiHoSoCanBo === 'function') await cdTaiHoSoCanBo(); } catch (e) { }
        kvTaoModal(); kvNKLoi = '';
        try { await kvTaiNK(true); } catch (e) { }
        try { await kvSoTai(true); } catch (e) { }
        document.getElementById('kvDs').innerHTML = KV_MAU.map(m => m.laNut ? `<button type="button" class="cd-nut" style="padding:5px 8px;font-size:12px;border-color:#0e7490" onclick="kvDong();${m.laNut}">${E(m.ten)}</button>` : `<button type="button" class="cd-nut" style="padding:5px 8px;font-size:12px" onclick="kvChon('${m.id}')" id="kvn_${m.id}"><span class="cd-ma">${m.id}</span> ${E(m.ten)}</button>`).join('');
        const ck = document.getElementById('kvChe'); if (ck) ck.checked = xuatCheSoBat();
        document.getElementById('kvModal').classList.remove('hidden');
        kvDatSua(false);
        kvChon(id || 'KV1', dat, true);
    };
    function kvSuVuSangV(n) {
        const o = { suVuId: n.id, veViec: T(n.tieuDe), diaChi: T(n.diaChi), linhVuc: T(n.loaiVu),
            tomTat: [n.ngayXayRa ? 'Ngày ' + kvNgay(n.ngayXayRa) + (T(n.diaChi) ? ', tại ' + T(n.diaChi) : '') + '.' : '', T(n.nguonTin) ? 'Nguồn tin: ' + T(n.nguonTin) + '.' : '', T(n.moTa)].filter(Boolean).join(' ') };
        const bp = [T(n.bienPhapMT) ? 'Biện pháp: ' + T(n.bienPhapMT) + '.' : '', T(n.trangThai) ? 'Tình trạng xử lý: ' + T(n.trangThai) + (T(n.ketQuaMT) && T(n.trangThai) === 'Đã xử lý' ? ' (' + T(n.ketQuaMT).toLowerCase() + ')' : '') + '.' : ''].filter(Boolean).join(' ');
        if (bp) o.bienPhap = bp;
        return o;
    }
    function kvApSuVu(id) {
        const n = (kvNKCache || []).find(x => x.id === id); if (!n) return;
        const o = kvSuVuSangV(n);
        ['veViec', 'diaChi', 'linhVuc', 'tomTat', 'bienPhap'].forEach(k => { const e = document.getElementById('kvf_' + k); if (e && o[k] != null) e.value = o[k]; });
    }
    // (v2026.12.37) Từ KV6 mở KV7 kèm theo: điền sẵn người ở mục 4, số, kính gửi và nội dung vụ việc
    window.kvLamKV7Kem = function () {
        if (!kvMau || kvMau.id !== 'KV6') return; const v = kvDocV(kvMau);
        const nd = ['Báo cáo kèm theo Báo cáo kết quả nắm tình hình' + (T(v.veViec) ? ' về việc ' + T(v.veViec) : '') + (T(v.ngay) ? ' ngày ' + kvNgay(v.ngay) : '') + '.', T(v.tomTat)].filter(Boolean).join('\n');
        const dat = { kinhGui: v.kinhGui, doMat: v.doMat, noiDung: nd, yKien: T(v.deXuat) };
        if (v.doiTuongId) dat.doiTuongId = v.doiTuongId; else if (v.nhanKhau) dat.nhanKhau = v.nhanKhau;
        if (!dat.doiTuongId && !dat.nhanKhau && T(v.dsDoiTuong)) alert('Người ở mục 4 được gõ tay — chọn lại người đó ở ô “Người được báo cáo” của KV7.');
        kvChon('KV7', dat);
    };
    window.kvChon = function (id, dat, boQua) {
        if (!boQua && !kvBoQuaSua()) return;
        kvDatSua(false);
        const mau = KV_MAU.find(m => m.id === id && !m.laNut); if (!mau) return;
        kvMau = Object.assign({}, mau, { _chiId: dat && dat.chiId, _ttId: dat && dat.ttId });
        KV_MAU.forEach(m => { const b = document.getElementById('kvn_' + m.id); if (b) b.style.borderColor = m.id === id ? '#f59e0b' : ''; });
        document.getElementById('kvTen').textContent = mau.id + ' — ' + mau.ten + (mau.a3 ? ' (A3 ngang)' : mau.ngang ? ' (A4 ngang)' : ' (A4 dọc)');
        document.getElementById('kvGhi').textContent = mau.ghi || '';
        const tr = document.getElementById('kvTruong'); tr.innerHTML = kvVeTruong(mau, dat);
        tr.oninput = kvVePreview; tr.onchange = kvVePreview;
        const sv = document.getElementById('kvf_suVuId'); if (sv) { sv.addEventListener('change', () => kvApSuVu(sv.value)); if (dat && dat.suVuId) kvApSuVu(dat.suVuId); }
        if (id === 'KV4') { const tn = document.getElementById('kvf_tuNgay'); if (tn) tn.addEventListener('change', () => { const x = kvTuanLay(kvKhoaTuan(kvDate(tn.value) || new Date())) || {}; ['keHoach', 'ketQua'].forEach((k, i) => { const e = document.getElementById(i ? 'kvf_ketQuaTuan' : 'kvf_noiDungTuan'); if (e) e.value = x[k] || ''; }); kvVePreview(); }); if (dat && dat.goiY && !T((document.getElementById('kvf_noiDungTuan') || {}).value)) setTimeout(() => { try { window.kvGoiYKV4(true); } catch (e) { } }, 50); }
        document.getElementById('kvNutXlsx').classList.toggle('hidden', !mau.xlsx);
        if (mau.sauVe) try { mau.sauVe(dat || {}); } catch (e) { }
        kvVePreview();
    };
    async function kvDung(choWord, xem, choIn) {
        const mau = kvMau, v = kvDocV(mau), c = kvBoiCanh(v); c.choWord = choWord;
        if (mau.tai) c._nk = await mau.tai(c);
        let body = mau.html(c, xem);
        let html = kvHtml(mau.id + ' ' + mau.ten, body, { ngang: mau.ngang, a3: mau.a3, co: mau.co, le: mau.le, khongSo: mau.khongSo, choIn });
        const ck = document.getElementById('kvChe');
        if (ck && ck.checked) html = cheVanBanHtml(html, []).html;
        return { html, c, v };
    }
    window.kvVePreview = function () {
        if (kvSua) { const st = document.getElementById('kvTrangThai'); if (st) st.textContent = '✏️ Đang sửa trực tiếp — ô bên trái tạm không áp dụng. Bấm “↺ Dựng lại từ dữ liệu” để áp dụng.'; return; }
        clearTimeout(kvVe);
        kvVe = setTimeout(async () => {
            if (!kvMau) return; const f = document.getElementById('kvXem'), st = document.getElementById('kvTrangThai');
            try { const r = await kvDung(false, true, false); f.onload = () => { try { bskGanSua(f, false); } catch (e) { } f.onload = null; }; f.srcdoc = r.html; const bsx = kvSuaLay(kvMau.id, kvDocV(kvMau)); if (bsx) { st.innerHTML = '📝 Kỳ này có <b>bản đã sửa trực tiếp</b> (lúc ' + new Date(bsx.luc).toLocaleTimeString('vi-VN') + ') — Tải Word / Bộ báo cáo sẽ dùng bản đó. <button type="button" onclick="kvMoBanSua()" class="underline text-sky-300">Mở để xem, sửa tiếp</button> · <button type="button" onclick="kvTatSua()" class="underline text-rose-300">Bỏ bản đã sửa</button>'; return; } st.textContent = 'Xem trước' + (r.c._tong ? ' — dữ liệu: ' + r.c._tong : '') + (['KV1', 'KV2', 'KV3', 'KV10'].includes(kvMau.id) ? ' (vài trang đầu; file tải về có đủ)' : '') + (r.c._loi ? ' ⚠️ ' + r.c._loi : '') + (kvSoCS.loi ? ' ⚠️ ' + kvSoCS.loi : ''); const bx = bskTrangThai(); if (bx) st.innerHTML = E(st.textContent) + bx; if (r.c._nhac) st.innerHTML += r.c._nhac; }
            catch (e) { f.srcdoc = '<p style="font:14px sans-serif;color:#b00">Lỗi dựng xem trước: ' + E(e.message) + '</p>'; }
        }, 250);
    };
    // ---- Sửa trực tiếp trên bản xem trước (dựng đủ trang, bật chế độ soạn thảo trong khung xem trước) ----
    function kvDatSua(bat) {
        kvSua = !!bat;
        const a = document.getElementById('kvNutSua'), b = document.getElementById('kvNutBoSua'), l = document.getElementById('kvNutLuuSua');
        if (a) a.classList.toggle('hidden', kvSua); if (b) b.classList.toggle('hidden', !kvSua); if (l) l.classList.toggle('hidden', !kvSua);
    }
    window.kvBatSua = async function () {
        if (!kvMau) return; const f = document.getElementById('kvXem'), st = document.getElementById('kvTrangThai');
        st.textContent = 'Đang dựng đủ trang để sửa…';
        try {
            const r = await kvDung(false, false, false);
            if (r.html.length > 6e6 && !confirm('Văn bản rất dài (' + Math.round(r.html.length / 1e6) + ' MB), sửa trực tiếp có thể chậm. Vẫn tiếp tục?')) { kvVePreview(); return; }
            f.onload = () => { try { const d = f.contentDocument; d.designMode = 'on'; d.body.style.outline = '2px dashed #38bdf8'; d.body.spellcheck = false; kvSuaTheoDoi(f); bskGanSua(f, true); } catch (e) { } f.onload = null; };
            f.srcdoc = r.html; kvDatSua(true);
            st.textContent = '✏️ Đang sửa trực tiếp: bấm vào văn bản để gõ, xóa, điền số liệu. Tải Word / In / 📦 Bộ báo cáo dùng đúng bản đã sửa' + (kvMau.id === 'CT13' ? '; số “Kỳ này” đã sửa cũng vào bản Excel và được chốt làm “Kỳ trước” của kỳ sau.' : (kvMau.xlsx ? ' (Excel vẫn lấy từ dữ liệu).' : '.'));
        } catch (e) { st.textContent = 'Không bật được chế độ sửa: ' + e.message; }
    };
    window.kvTatSua = async function () {
        if (kvMau && kvMau.id === 'KV3') {
            const ids = Array.from(String(kvHtmlDaSua() || '').matchAll(/<!--kv3:([^>]*?)-->/g)).map(m => m[1]).filter(id => kv3DtBo[id]);
            if (!confirm(ids.length ? 'Bỏ các chỗ đang sửa và XÓA bản đã sửa đã lưu của ' + ids.length + ' đối tượng đang hiện, dựng lại từ hồ sơ?' : 'Bỏ các chỗ đang sửa và dựng lại từ hồ sơ?')) return;
            if (ids.length) await kv3Xoa(ids);
            kvDatSua(false); kvVePreview(); return;
        }
        if (!confirm('Bỏ các chỗ đã sửa và dựng lại từ dữ liệu?')) return; if (kvMau) kvSuaXoa(kvMau.id, kvDocV(kvMau)); kvDatSua(false); kvVePreview(); };
    // ---- Bản đã sửa trực tiếp: nhớ theo mẫu + kỳ (Từ ngày – Đến ngày) trong phiên làm việc, để Bộ báo cáo/Tải lại dùng đúng bản đang sửa ----
    // (v2026.12.26) Mọi mẫu KV, CT… đều lưu được bản sửa: khóa = mẫu + kỳ + người/hồ sơ đang chọn (để bản sửa CT01 của người A không lẫn sang người B)
    const KV_SUA_CHU = ['nhanKhau', 'doiTuongId', 'hoId', 'nkdbId', 'suVuId', 'chonHo'];
    const kvSuaChu = v => { const x = KV_SUA_CHU.map(k => T(v && v[k])).filter(Boolean).join('~'); return x ? '|' + x.slice(0, 120) : ''; };
    const kvSuaCo = id => { const m = KV_MAU.find(x => x.id === id); return !!(m && !m.laNut && id !== 'KV3'); };   // KV3 lưu bản sửa theo từng đối tượng (kv3Luu)
    const kvSuaKhoaMay = (id, v) => 'bsHtml:' + id + '|' + T(v && v.tuNgay) + '|' + T(v && v.denNgay) + kvSuaChu(v);
    const kvSuaKhoa = (id, v) => id + '|' + T(v && v.tuNgay) + '|' + T(v && v.denNgay) + kvSuaChu(v) + '|' + (((typeof currentUser !== 'undefined' && currentUser && currentUser.email) || '') + '').toLowerCase();
    const kvSuaBo = {};
    function kvSuaGhi(id, v, html) { if (!kvSuaCo(id) || !html) return; const k = kvSuaKhoa(id, v); kvSuaBo[k] = { html, luc: Date.now() }; try { sessionStorage.setItem('kvSua:' + k, JSON.stringify(kvSuaBo[k])); } catch (e) { } kvSuaLenMay(id, v, kvSuaBo[k]); }
    let kvSuaHenMay = null;
    function kvSuaLenMay(id, v, x) {   // lưu bản đã sửa lên máy chủ (so_cskv) theo mẫu + kỳ — đóng trình duyệt, in xong, đổi tháng rồi quay lại vẫn còn
        const kk = kvSuaKhoaMay(id, v);
        if (!kvSoCS.mayChu) return;   // không dùng máy chủ: bản đã sửa chỉ giữ trong phiên (không lưu nội dung báo cáo lâu dài trên máy)
        const m = KV_MAU.find(z => z.id === id), meta = { ten: m ? m.ten : id, v: {} };
        ['tuNgay', 'denNgay'].concat(KV_SUA_CHU).forEach(q => { if (T(v && v[q])) meta.v[q] = T(v[q]); });
        const gt = x && x.html && x.html.length < 300000 ? JSON.stringify(Object.assign({}, x, meta)) : '';
        kvSuaLenMay.quaLon = !!(x && x.html && x.html.length >= 300000);
        let ds = []; try { ds = JSON.parse(nho('bsHtmlDs') || '[]'); } catch (e) { } ds = ds.filter(z => z !== kk);
        ghiNho(kk, gt); if (gt) ds.push(kk);
        // giới hạn dung lượng (tài liệu máy chủ tối đa 1 MB): giữ các bản mới nhất, tổng ≤ 600 KB, tối đa 6 bản
        let tong = 0; for (let i = ds.length - 1; i >= 0; i--) { tong += String(nho(ds[i]) || '').length; if (tong > 650000 || ds.length - i > 25) { ds.slice(0, i + 1).forEach(z => ghiNho(z, '')); ds = ds.slice(i + 1); break; } }
        ghiNho('bsHtmlDs', JSON.stringify(ds));
        clearTimeout(kvSuaHenMay); kvSuaHenMay = setTimeout(() => { try { kvSoLuu().catch(() => { }); } catch (e) { } }, 1500);
    }
    function kvSuaLay(id, v) { const k = kvSuaKhoa(id, v); if (kvSuaBo[k]) return kvSuaBo[k]; try { const x = JSON.parse(sessionStorage.getItem('kvSua:' + k) || 'null'); if (x && x.html) { kvSuaBo[k] = x; return x; } } catch (e) { } try { const y = JSON.parse(nho(kvSuaKhoaMay(id, v)) || 'null'); if (y && y.html) { kvSuaBo[k] = y; return y; } } catch (e) { } return null; }
    function kvSuaXoa(id, v) { const k = kvSuaKhoa(id, v); delete kvSuaBo[k]; try { sessionStorage.removeItem('kvSua:' + k); } catch (e) { } if (kvSuaCo(id)) kvSuaLenMay(id, v, null); }
    // CT13: đọc số "Kỳ này" từ bản đã sửa (các ô có data-ct) → dùng làm số chốt kỳ và cho bản Excel
    function ct13DocSua(html) {
        const R = { A: {}, B: {}, C: {}, III: {}, IV: {}, V: {}, VI: {}, I: {} }; if (!html) return null;
        const d = new DOMParser().parseFromString(html, 'text/html'); let n = 0;
        d.querySelectorAll('[data-ct]').forEach(el => { const [b, k] = String(el.getAttribute('data-ct')).split(':'); if (!R[b]) return; const t = String(el.textContent || '').replace(/[\s.\u00a0\u200b]/g, '').replace(',', '.'); if (t === '-') return; const x = t === '' ? 0 : Number(t); if (!isNaN(x)) { R[b][k] = x; n++; } });
        return n ? R : null;
    }
    function kvSuaTheoDoi(f) {   // ghi lại bản đang sửa sau mỗi lần gõ (chậm 0,8 giây)
        try { const d = f.contentDocument; let t = null; const ghi = () => { clearTimeout(t); t = setTimeout(() => { if (kvSua && kvMau) kvSuaGhi(kvMau.id, kvDocV(kvMau), kvHtmlDaSua()); }, 800); }; d.addEventListener('input', ghi); d.addEventListener('keyup', ghi); } catch (e) { }
    }
    // ===== (v2026.12.30) KV3: lưu bản sửa THEO TỪNG ĐỐI TƯỢNG (nén gzip) — đối tượng mới vẫn hiện; ảnh luôn lấy từ hồ sơ =====
    const kv3DtBo = {}; let kv3DaNap = false;
    const kv3Ten = id => 'kv3dt:' + id;
    const kv3BoAnh = h => String(h).replace(/<p[^>]*class="khung-anh[^"]*"[^>]*>[\s\S]*?<\/p>/i, '<p data-kv3anh="1"></p>');
    function kv3GhepAnh(luu, moi) { const a = /<p[^>]*class="khung-anh[^"]*"[^>]*>[\s\S]*?<\/p>/i.exec(moi); return String(luu).replace(/<p data-kv3anh="1"><\/p>/, a ? a[0] : ''); }
    async function kv3Nen(str) {
        if (typeof CompressionStream === 'undefined') return str;
        const b = await new Response(new Blob([str]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer(), u = new Uint8Array(b); let t = '';
        for (let i = 0; i < u.length; i += 0x8000) t += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
        return 'gz:' + btoa(t);
    }
    async function kv3GiaiNen(s) {
        s = String(s || ''); if (!s.startsWith('gz:')) return s;
        const bin = atob(s.slice(3)), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
        return await new Response(new Blob([u]).stream().pipeThrough(new DecompressionStream('gzip'))).text();
    }
    async function kv3Nap(lamMoi) {
        if (kv3DaNap && !lamMoi) return; kv3DaNap = true;
        try { await kvSoTai(); } catch (e) { }
        let ds = []; try { ds = JSON.parse(nho('kv3dtDs') || '[]'); } catch (e) { }
        Object.keys(kv3DtBo).forEach(k => delete kv3DtBo[k]);
        for (const id of ds) { try { const x = JSON.parse(await kv3GiaiNen(nho(kv3Ten(id)))); if (x && x.html) kv3DtBo[id] = x; } catch (e) { } }
    }
    const kv3Chu = h => { try { const d = new DOMParser().parseFromString('<body>' + kv3BoAnh(h) + '</body>', 'text/html'); return d.body.textContent.replace(/[\s\u00a0.…]+/g, ''); } catch (e) { return String(h); } };
    async function kv3Luu(html, v, st) {
        { const ck = document.getElementById('kvChe'); if (ck && ck.checked) { st.textContent = '⚠️ Đang bật “che số”: bản sửa sẽ lưu cả số đã che. Hãy bỏ chọn che số, bấm ✏️ Sửa trực tiếp lại rồi Lưu (che số chỉ dùng khi tải file).'; return; } }
        await kv3Nap();
        const khoi = Array.from(String(html || '').matchAll(/<!--kv3:([^>]*?)-->([\s\S]*?)<!--\/kv3-->/g));
        if (!khoi.length) { st.textContent = '⚠️ Không thấy trang đối tượng nào trong bản đang sửa để lưu.'; return; }
        const c = kvBoiCanh(v), dsDT = {}; kv3Ds(Object.assign({}, c, { v: Object.assign({}, v, { chiId: '' }) })).forEach(d => { dsDT[d.id] = d; });
        let ds = []; try { ds = JSON.parse(nho('kv3dtDs') || '[]'); } catch (e) { }
        let luu = 0, bo = 0;
        for (const [, id, k] of khoi) {
            const d = dsDT[id]; if (!id || !d) continue;
            const goc = kv3Trang(c, d, { anh: true });
            if (kv3Chu(k) === kv3Chu(goc)) {   // không khác hồ sơ → không cần lưu (và xóa bản cũ nếu đã sửa về như gốc)
                if (kv3DtBo[id]) { ghiNho(kv3Ten(id), ''); delete kv3DtBo[id]; ds = ds.filter(z => z !== id); bo++; }
                continue;
            }
            const x = { html: kv3BoAnh(k), luc: Date.now(), ten: T(d.hoTen) };
            kv3DtBo[id] = x; ghiNho(kv3Ten(id), await kv3Nen(JSON.stringify(x))); ds = ds.filter(z => z !== id); ds.push(id); luu++;
        }
        let tong = 0; ds.forEach(id => { tong += String(nho(kv3Ten(id)) || '').length; });
        ghiNho('kv3dtDs', JSON.stringify(ds));
        if (!kvSoCS.mayChu) { st.textContent = '⚠️ Chưa kết nối máy chủ: bản sửa của ' + luu + ' đối tượng chỉ giữ trên máy này.'; return; }
        try { const ok = await kvSoLuu(); if (!ok) throw new Error(kvSoCS.loi || 'lỗi máy chủ');
            st.textContent = '✅ Đã lưu bản sửa của ' + luu + ' đối tượng' + (bo ? ', bỏ ' + bo + ' bản sửa đã trở về như hồ sơ' : '') + ' lúc ' + new Date().toLocaleTimeString('vi-VN') + '. Lần sau mở KV3, tải Word, in đều dùng bản này; đối tượng mới thêm vẫn tự hiện.' + (tong > 300000 ? ' ⚠️ Bản sửa KV3 đã lớn (' + Math.round(tong / 1000) + ' KB) — nên bổ sung thông tin vào hồ sơ đối tượng rồi bỏ bớt bản sửa cũ.' : ''); }
        catch (e) { st.textContent = '❌ Không lưu được lên máy chủ: ' + ((e && e.message) || e); }
    }
    async function kv3Xoa(ids) {
        let ds = []; try { ds = JSON.parse(nho('kv3dtDs') || '[]'); } catch (e) { }
        ids.forEach(id => { ghiNho(kv3Ten(id), ''); delete kv3DtBo[id]; }); ghiNho('kv3dtDs', JSON.stringify(ds.filter(z => !ids.includes(z))));
        try { await kvSoLuu(); } catch (e) { }
    }
    window.kv3XoaBanSua = async function (id) { if (!confirm('Xóa bản sửa KV3 đã lưu của đối tượng này?')) return; await kv3Xoa([id]); kvDsBanSua(); };
    window.kv3MoBanSua = function (id) { kvChon('KV3', { chiId: id }, true); setTimeout(() => kvBatSua(), 700); };
    window.kvLuuSua = async function () {
        if (!kvMau || !kvSua) return; const st = document.getElementById('kvTrangThai'), v = kvDocV(kvMau), h = kvHtmlDaSua();
        if (kvMau.id === 'KV3') return kv3Luu(h, v, st);
        kvSuaGhi(kvMau.id, v, h);
        if (!kvSoCS.mayChu) { st.textContent = '⚠️ Chưa kết nối máy chủ: bản sửa chỉ giữ đến khi đóng trình duyệt. Hãy Tải Word để lưu lại.'; return; }
        if (kvSuaLenMay.quaLon) { st.textContent = '⚠️ Bản này quá dài để lưu lên máy chủ (trên 300 KB) — chỉ giữ trong phiên; hãy Tải Word để lưu.'; return; }
        try { clearTimeout(kvSuaHenMay); const ok = await kvSoLuu(); if (!ok) throw new Error(kvSoCS.loi || 'lỗi máy chủ'); st.textContent = '✅ Đã lưu bản sửa lên máy chủ lúc ' + new Date().toLocaleTimeString('vi-VN') + ' — mở lại ở “📂 Bản đã lưu” hoặc chọn lại đúng mẫu, kỳ, người.'; }
        catch (e) { st.textContent = '❌ Không lưu được lên máy chủ: ' + ((e && e.message) || e); }
    };
    window.kvDsBanSua = async function () {
        try { await kvSoTai(true); } catch (e) { }
        let ds = []; try { ds = JSON.parse(nho('bsHtmlDs') || '[]'); } catch (e) { }
        const ls = ds.map(k => { try { const x = JSON.parse(nho(k) || 'null'); return x && x.html ? { k, x } : null; } catch (e) { return null; } }).filter(Boolean).reverse();
        const f = document.getElementById('kvXem');
        await kv3Nap(true);
        const dong3 = Object.entries(kv3DtBo).sort((a, b) => b[1].luc - a[1].luc).map(([id, x]) => `<tr><td><b>KV3</b> Danh sách đối tượng — trang của đối tượng</td><td></td><td>${E(x.ten || '')}</td><td>${E(new Date(x.luc).toLocaleString('vi-VN'))}</td>
            <td><button onclick="parent.kv3MoBanSua('${E(id)}')">📂 Mở</button> <button onclick="parent.kv3XoaBanSua('${E(id)}')">🗑</button></td></tr>`).join('');
        const dong = dong3 + ls.map(({ k, x }) => { const id = k.slice(7).split('|')[0], vv = x.v || {}, chu = KV_SUA_CHU.map(q => vv[q]).filter(Boolean).join(', ');
            return `<tr><td><b>${E(id)}</b> ${E(String(x.ten || '').slice(0, 70))}</td><td>${vv.tuNgay ? E(kvNgay(vv.tuNgay)) + '–' + E(kvNgay(vv.denNgay || '')) : ''}</td><td>${E(chu.slice(0, 60))}</td><td>${E(new Date(x.luc).toLocaleString('vi-VN'))}</td>
            <td><button onclick="parent.kvMoBanSuaKhoa('${E(k)}')">📂 Mở</button> <button onclick="parent.kvXoaBanSuaKhoa('${E(k)}')">🗑</button></td></tr>`; }).join('');
        f.srcdoc = `<html><head><meta charset="utf-8"><style>body{font:13px Arial,sans-serif;margin:10px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #ccc;padding:4px 6px;text-align:left}button{cursor:pointer}</style></head><body><h3>📂 Bản đã sửa đã lưu trên máy chủ (${ls.length + Object.keys(kv3DtBo).length})</h3>${dong ? '<table><tr><th>Mẫu</th><th>Kỳ</th><th>Người / hồ sơ</th><th>Lưu lúc</th><th></th></tr>' + dong + '</table>' : '<p>Chưa có bản nào. Mở mẫu → ✏️ Sửa trực tiếp → 💾 Lưu bản sửa.</p>'}<p style="color:#666">Giữ tối đa 25 bản mới nhất (tổng khoảng 650 KB); bản cũ hơn tự xóa. Bản quá dài (như KV2 nhiều trang) không lưu được lên máy chủ — hãy tải Word.</p></body></html>`;
        kvDatSua(false); document.getElementById('kvTrangThai').textContent = 'Danh sách bản đã lưu — bấm Mở để sửa tiếp.';
    };
    window.kvMoBanSuaKhoa = async function (k) {
        let x = null; try { x = JSON.parse(nho(k) || 'null'); } catch (e) { } if (!x || !x.html) return;
        const id = k.slice(7).split('|')[0]; kvChon(id, Object.assign({}, x.v || {}), true);
        setTimeout(() => { const kk = kvSuaKhoa(id, kvDocV(kvMau)); kvSuaBo[kk] = { html: x.html, luc: x.luc }; kvMoBanSua(); }, 600);
    };
    window.kvXoaBanSuaKhoa = async function (k) {
        if (!confirm('Xóa bản sửa đã lưu này?')) return;
        ghiNho(k, ''); let ds = []; try { ds = JSON.parse(nho('bsHtmlDs') || '[]'); } catch (e) { } ghiNho('bsHtmlDs', JSON.stringify(ds.filter(z => z !== k)));
        try { await kvSoLuu(); } catch (e) { } kvDsBanSua();
    };
    window.kvMoBanSua = function () {
        if (!kvMau) return; const x = kvSuaLay(kvMau.id, kvDocV(kvMau)); if (!x) return;
        const f = document.getElementById('kvXem'), st = document.getElementById('kvTrangThai');
        f.onload = () => { try { const d = f.contentDocument; d.designMode = 'on'; d.body.style.outline = '2px dashed #38bdf8'; d.body.spellcheck = false; kvSuaTheoDoi(f); bskGanSua(f, true); } catch (e) { } f.onload = null; };
        f.srcdoc = x.html; kvDatSua(true); st.textContent = '✏️ Đã mở lại bản đã sửa (lúc ' + new Date(x.luc).toLocaleTimeString('vi-VN') + '). Tải Word / In / Bộ báo cáo dùng đúng bản này.';
    };
    function kvBoChamDaGo(doc) {
        doc.querySelectorAll('p.tab[data-cols]').forEach(p => {
            const dm = String(p.getAttribute('data-cols') || '').split('|'), sp = Array.from(p.children).filter(x => x.classList && x.classList.contains('t'));
            if (sp.length !== dm.length) return; let doi = false;
            for (let i = sp.length - 2; i >= 0; i--) {
                const x = sp[i]; if (!x.hasAttribute('data-nhan') || !/:ld$/.test(dm[i + 1] || '')) continue;
                const nay = kvChu(x.innerHTML), goc = x.getAttribute('data-nhan');
                if (kvDaDien(x.innerHTML) || (nay !== goc && nay.replace(/[.…:\s]/g, '') !== '' && !/:$/.test(nay))) {
                    const a = dm[i].split(':'); dm[i] = (+a[0] + 0.12).toFixed(2) + ':' + a.slice(1).join(':'); dm.splice(i + 1, 1); sp[i + 1].remove();
                    x.style.borderBottom = 'none'; x.removeAttribute('data-nhan'); x.style.width = (parseFloat(x.style.width) + 0.12).toFixed(2) + 'cm'; doi = true;
                }
            }
            if (doi) p.setAttribute('data-cols', dm.join('|'));
        });
    }
    function kvHtmlDaSua() {
        const f = document.getElementById('kvXem'); const d = f && f.contentDocument; if (!d) return null;
        const goc = d.designMode; try { d.designMode = 'off'; } catch (e) { }
        let html = '<!DOCTYPE html>' + d.documentElement.outerHTML.replace(/outline:\s*2px dashed #38bdf8;?/, '');
        try { d.designMode = goc; } catch (e) { }
        try { const x = new DOMParser().parseFromString(html, 'text/html'); x.querySelectorAll('#bskCss').forEach(e => e.remove()); x.querySelectorAll('[data-sua]').forEach(e => e.removeAttribute('data-sua')); x.querySelectorAll('[contenteditable]').forEach(e => e.removeAttribute('contenteditable')); x.querySelectorAll('td input').forEach(e => { e.parentNode.textContent = e.value; }); kvBoChamDaGo(x); html = '<!DOCTYPE html>' + x.documentElement.outerHTML; } catch (e) { }
        return html;
    }
    window.kvXuat = async function (kieu) {
        const mau = kvMau; if (!mau) return;
        const v = kvDocV(mau);
        Object.keys(KV_NHO).forEach(k => { if (k !== 'noiDungTuan' && v[k] != null) ghiNho(KV_NHO[k](mau.id), v[k]); });
        if (mau.id === 'KV4') kvGhiTuanTuV(v, true);
        try { await kvSoLuu(); } catch (e) { }
        try {
            if (kieu === 'xlsx') {
                if (!mau.xlsx) return; const c = kvBoiCanh(v); if (mau.tai) c._nk = await mau.tai(c);
                if (mau.id === 'CT13') { const bs = kvSua ? kvHtmlDaSua() : (kvSuaLay('CT13', v) || {}).html; c._Rsua = ct13DocSua(bs); }
                const kq = mau.xlsx(c); if (mau.id === 'CT13') { ct13LuuKy(v, ct13GopSua(ct13SoLieu(c), c._Rsua)); await kvSoLuu(); } const ck = document.getElementById('kvChe'); if (ck && ck.checked && !xuatCheSoBat()) cheExcelJS(kq.wb);
                await taiXuongWorkbookExcelJS(kq.wb, kq.ten); ghiNhatKy('Xuất Excel mẫu ' + mau.id, mau.ten + (kq.dem != null ? ' — ' + kq.dem : '')); return;
            }
            let html, tong = '';
            if (kvSua && kieu !== 'in') { try { await kvLuuSua(); } catch (e) { } }   // (v2026.12.30) đang sửa mà bấm Tải Word → tự lưu bản sửa trước
            if (kvSua) { html = kvHtmlDaSua(); if (kieu === 'in') html = html.replace('<body>', '<body><div class="khong-in" style="font:12px Arial,sans-serif;background:#fff8d6;border:1px solid #e0c200;padding:6px 10px;margin:0 0 10px 0">Để in đúng mẫu: chọn đúng khổ giấy, hướng giấy và BỎ chọn “Đầu trang và chân trang”. (Dòng này không in ra giấy.)</div>'); if (mau.id === 'CT13') { const Rs = ct13DocSua(html); if (Rs) { const c0 = kvBoiCanh(v); c0._nk = await mau.tai(c0); ct13LuuKy(v, ct13GopSua(ct13SoLieu(c0), Rs)); await kvSoLuu(); } } kvSuaGhi(mau.id, v, kvHtmlDaSua()); tong = 'bản đã sửa trực tiếp'; }
            else if (mau.id !== 'CT13' && kvSuaLay(mau.id, v)) { html = kvSuaLay(mau.id, v).html; tong = 'dùng bản đã sửa đã lưu'; }   // có bản sửa đã lưu (cùng mẫu, kỳ, người) → in/tải đúng bản đó
            else { const r = await kvDung(kieu === 'word', false, kieu === 'in'); html = r.html; tong = r.c._tong || ''; if (mau.id === 'CT13' && r.c._ct13) { ct13LuuKy(v, r.c._ct13); await kvSoLuu(); } }
            const tenFile = mau.id + '_' + boDauTiengViet(mau.ten).replace(/[^\w]+/g, '_') + '_' + kvHomNay();
            if (kieu === 'in') {
                const w = window.open('', '_blank'); if (!w) return alert('Trình duyệt đang chặn cửa sổ bật lên (pop-up). Hãy cho phép rồi bấm lại.');
                w.document.write(html); w.document.close(); setTimeout(() => { w.focus(); w.print(); }, 600);
            } else { const ck = document.getElementById('kvChe'); window.__cheVbTam = ck ? !!ck.checked : undefined; taiVanBanWord(html, tenFile); window.__cheVbTam = undefined; }
            ghiNhatKy((kieu === 'in' ? 'In mẫu ' : 'Xuất Word mẫu ') + mau.id, mau.ten + (tong ? ' — ' + tong : ''));
            if (mau.sauXuat) try { await mau.sauXuat(v, kieu, mau); } catch (e) { }
        } catch (e) { alert('Không tạo được file: ' + (e.message || e)); }
    };
    // ===================== KV4: lưu kế hoạch/kết quả theo tuần + nhắc việc =====================
    function kvGhiTuanTuV(v, xuat) {
        const t0 = kvThuHai(kvDate(v.tuNgay) || new Date()), w = kvISO(t0), cu = kvTuanLay(w) || {}, now = new Date().toISOString(), o = {};
        if (T(v.noiDungTuan) !== T(cu.keHoach)) o.keHoach = String(v.noiDungTuan || '');
        if (T(v.ketQuaTuan) !== T(cu.ketQua)) o.ketQua = String(v.ketQuaTuan || '');
        if (T(v.noiDungTuan) && !cu.lap) o.lap = now;
        const thuSau = new Date(t0); thuSau.setDate(thuSau.getDate() + 4);
        if (!cu.kq && (T(v.ketQuaTuan) || (xuat && new Date() >= thuSau))) o.kq = now;
        if (Object.keys(o).length) kvTuanGhi(w, o);
        return w;
    }
    window.kvLuuKV4 = async function () {
        if (!kvMau || kvMau.id !== 'KV4') return;
        const w = kvGhiTuanTuV(kvDocV(kvMau), false), ok = await kvSoLuu();
        const st = document.getElementById('kvTrangThai');
        if (st) st.textContent = (ok && kvSoCS.mayChu ? '✅ Đã lưu kế hoạch, kết quả tuần bắt đầu ' + kvNgay(w) + ' lên máy chủ.' : '💾 Đã lưu kế hoạch, kết quả tuần ' + kvNgay(w) + ' trên máy này.' + (kvSoCS.loi ? ' ⚠️ ' + kvSoCS.loi : ''));
        try { if (typeof window.kvCapNhatViec === 'function') window.kvCapNhatViec(); } catch (e) { }
    };
    // Nhắc việc trong băng "Việc cần làm hôm nay" (chỉ tài khoản CSKV): đầu tuần (Thứ Hai–Thứ Tư) chưa lập kế hoạch tuần,
    // cuối tuần (Thứ Sáu–Chủ Nhật) chưa ghi kết quả tuần. Trả về { lap, kq } (true = cần làm).
    let kvDangTaiSo = false;
    window.kvDemViecKV4 = function () {
        if (typeof currentUser === 'undefined' || !currentUser || currentUser.role !== 'can_bo') return { lap: false, kq: false };
        if ((!kvSoCS.tai || kvSoCS.pvId !== kvSoPhamVi().id) && !kvDangTaiSo) { kvDangTaiSo = true; kvSoTai(true).then(() => { kvDangTaiSo = false; try { if (typeof window.kvCapNhatViec === 'function') window.kvCapNhatViec(); } catch (e) { } }).catch(() => { kvDangTaiSo = false; }); return { lap: false, kq: false }; }
        const homNay = new Date(), dow = (homNay.getDay() + 6) % 7, x = kvTuanLay(kvKhoaTuan(homNay)) || {};
        return { lap: dow <= 2 && !x.lap, kq: dow >= 4 && !x.kq };
    };
    window.kvMoKV4Tuan = function (goiY) { const t0 = kvISO(kvThuHai(new Date())); window.kvMo('KV4', { tuNgay: t0, denNgay: t0, goiY: !!goiY }); };

    // ===================== BỘ BÁO CÁO THEO KỲ (một nút, file .zip) =====================
    // KV8 đi cùng Thống kê tình hình, kết quả đăng ký, quản lý cư trú (CT13); KV10 đi cùng các báo cáo KV6 của sự vụ trong kỳ.
    const CRC_T = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
    function kvCrc(u8) { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
    function kvZip(files) {   // [{ ten, du: Uint8Array }] — nén kiểu "store", tên tệp UTF-8
        const enc = new TextEncoder(), parts = [], central = []; let off = 0;
        const u16 = v => [v & 255, (v >>> 8) & 255], u32 = v => [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255];
        const now = new Date(), tg = ((now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1)) & 0xFFFF, ng = (((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate()) & 0xFFFF;
        files.forEach(f => {
            const nm = enc.encode(f.ten), d = f.du, crc = kvCrc(d);
            const lh = new Uint8Array([0x50, 0x4b, 3, 4].concat(u16(20), u16(0x0800), u16(0), u16(tg), u16(ng), u32(crc), u32(d.length), u32(d.length), u16(nm.length), u16(0)));
            parts.push(lh, nm, d);
            central.push(new Uint8Array([0x50, 0x4b, 1, 2].concat(u16(20), u16(20), u16(0x0800), u16(0), u16(tg), u16(ng), u32(crc), u32(d.length), u32(d.length), u16(nm.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(off))), nm);
            off += lh.length + nm.length + d.length;
        });
        let cs = 0; central.forEach(a => { cs += a.length; });
        const end = new Uint8Array([0x50, 0x4b, 5, 6].concat(u16(0), u16(0), u16(files.length), u16(files.length), u32(cs), u32(off), u16(0)));
        return new Blob(parts.concat(central, [end]), { type: 'application/zip' });
    }
    function kvVMacDinh(mau, dat) {
        const ch = cdCauHinh(), v = {}; dat = dat || {};
        mau.truong.forEach(t => { if (t.loai === 'nut') return; let x = dat[t.k] != null ? dat[t.k] : (t.mac ? t.mac(ch) : ''); if (t.loai === 'chk') x = x === true || x === 'true' || x === 1; v[t.k] = x == null ? '' : x; });
        if (v.locDien === '(Tất cả diện)') v.locDien = '';
        return v;
    }
    async function kvTaoDocx(id, v, che) {
        const mau = KV_MAU.find(m => m.id === id), c = kvBoiCanh(v); c.choWord = true;
        if (mau.tai) c._nk = await mau.tai(c);
        const bs = kvSuaLay(id, v);   // có bản đã sửa trực tiếp cùng kỳ → dùng đúng bản đó
        let html = bs ? bs.html : kvHtml(mau.id + ' ' + mau.ten, mau.html(c, false), { ngang: mau.ngang, a3: mau.a3, co: mau.co, le: mau.le, khongSo: mau.khongSo, choIn: false });
        if (bs) { c._daSua = true; if (id === 'CT13') { c._ct13 = ct13GopSua(ct13SoLieu(c), ct13DocSua(bs.html)); } }
        window.__cheVbTam = !!che;
        try { if (typeof window.cskvChuanBiWord === 'function') html = window.cskvChuanBiWord(html); else if (che) html = cheVanBanHtml(html, []).html; }
        finally { window.__cheVbTam = undefined; }
        const blob = window.htmlSangDocx(html);
        return { du: new Uint8Array(await blob.arrayBuffer()), tong: c._tong || '', c };
    }
    const kvTenTep = s => boDauTiengViet(String(s || '')).replace(/[^\w\-]+/g, '_').replace(/_+/g, '_').replace(/^_|_$/g, '').slice(0, 60);
    async function kvBoTao(o) {
        const tu = o.tu, den = o.den, ds = [], ghi = [], che = !!o.che, nkAll = await kvTaiNK(2);
        const ky = kvTenTep(kvNgay(tu) + '-' + kvNgay(den)) || kvHomNay();
        if (o.kv8) {
            const m8 = KV_MAU.find(m => m.id === 'KV8');
            let v8 = o.v8 ? Object.assign({}, o.v8) : kvVMacDinh(m8, { tuNgay: tu, denNgay: den });
            v8.tuNgay = tu; v8.denNgay = den;
            if (!T(v8.dacDiem) || !T(v8.tomTatCV)) { const a = await kvSoanKV8Text(v8); if (!T(v8.dacDiem)) v8.dacDiem = a.dacDiem; if (!T(v8.tomTatCV)) v8.tomTatCV = a.tomTatCV; }
            const r = await kvTaoDocx('KV8', v8, che); ds.push({ ten: '1_KV8_va_CT13/KV8_Bao_cao_tinh_hinh_ket_qua_cong_tac_CSKV_' + ky + '.docx', du: r.du }); ghi.push('KV8' + (r.c._daSua ? ' (bản đã sửa)' : ''));
            const mct = KV_MAU.find(m => m.id === 'CT13');
            const vct = o.vct ? Object.assign({}, o.vct) : kvVMacDinh(mct, {}); vct.tuNgay = tu; vct.denNgay = den;
            const rc = await kvTaoDocx('CT13', vct, che); ds.push({ ten: '1_KV8_va_CT13/CT13_Thong_ke_tinh_hinh_ket_qua_dang_ky_quan_ly_cu_tru_' + ky + '.docx', du: rc.du }); ghi.push('CT13 (Word' + (rc.c._daSua ? ', bản đã sửa' : '') + ')');
            const cx = kvBoiCanh(vct); cx._nk = await mct.tai(cx); cx._Rsua = ct13DocSua((kvSuaLay('CT13', vct) || {}).html); const kx = ct13Xlsx(cx);
            if (che && typeof cheExcelJS === 'function') cheExcelJS(kx.wb);
            const ws = kx.wb.addWorksheet('NguonXuat');
            [['Dấu người xuất (xóa sheet này nếu không cần)'], ['Xuất bởi', T(cdCauHinh().canBoTen) ? T(cdCauHinh().canBoTen) + ' — ' + currentUser.email : currentUser.email], ['Phường', typeof khuVucHienTai !== 'undefined' ? khuVucHienTai : ''], ['Thời điểm', new Date().toLocaleString('vi-VN')], ['Kèm theo', 'Báo cáo KV8 cùng kỳ ' + kvNgay(tu) + ' – ' + kvNgay(den)]].forEach(r => ws.addRow(r));
            ws.getColumn(1).width = 16; ws.getColumn(2).width = 70;
            ds.push({ ten: '1_KV8_va_CT13/CT13_Thong_ke_tinh_hinh_ket_qua_dang_ky_quan_ly_cu_tru_' + ky + '.xlsx', du: new Uint8Array(await kx.wb.xlsx.writeBuffer()) }); ghi.push('CT13 (Excel)');
            if (rc.c && rc.c._ct13 && vct.tuDien !== false) { ct13LuuKy(vct, rc.c._ct13); try { await kvSoLuu(); } catch (e) { } }
        }
        if (o.kv10) {
            const m10 = KV_MAU.find(m => m.id === 'KV10'), v10 = o.v10 ? Object.assign({}, o.v10) : kvVMacDinh(m10, {});
            v10.tuNgay = tu; v10.denNgay = den;
            const r = await kvTaoDocx('KV10', v10, che); ds.push({ ten: '2_KV10_va_KV6/KV10_So_nhat_ky_quan_ly_dia_ban_' + ky + '.docx', du: r.du }); ghi.push('KV10' + (r.c._daSua ? ' (bản đã sửa)' : ''));
            const dTu = kvDate(tu), dDen = kvDate(den);
            const sv = nkAll.filter(x => kvTrongKy(x.ngayXayRa, dTu, dDen) && (o.kv6TatCa || (x.xuLy && x.xuLy.baoCao))).sort((a, b) => String(a.ngayXayRa || '').localeCompare(String(b.ngayXayRa || '')));
            const m6 = KV_MAU.find(m => m.id === 'KV6');
            for (let i = 0; i < sv.length; i++) {
                const v6 = kvVMacDinh(m6, kvSuVuSangV(sv[i]));
                const r6 = await kvTaoDocx('KV6', v6, che);
                ds.push({ ten: '2_KV10_va_KV6/KV6_' + String(i + 1).padStart(2, '0') + '_' + kvTenTep(kvNgay(sv[i].ngayXayRa) + '_' + T(sv[i].tieuDe)) + '.docx', du: r6.du });
            }
            ghi.push(sv.length + ' KV6');
        }
        if (o.kv9) {   // (v2026.12.29) KV9 cùng kỳ — dùng bản đã sửa (số liệu lực lượng gõ trực tiếp) nếu có
            const m9 = KV_MAU.find(m => m.id === 'KV9'), v9 = kvVMacDinh(m9, {}); v9.tuNgay = tu; v9.denNgay = den;
            const r = await kvTaoDocx('KV9', v9, che); ds.push({ ten: '4_KV9/KV9_Bao_cao_thong_ke_tinh_hinh_dia_ban_luc_luong_CSKV_' + ky + '.docx', du: r.du }); ghi.push('KV9' + (r.c._daSua ? ' (bản đã sửa)' : ''));
        }
        if (o.kv1) {
            const m1 = KV_MAU.find(m => m.id === 'KV1'), v1 = kvVMacDinh(m1, {}); v1.tuNgay = tu; v1.denNgay = den;
            const r = await kvTaoDocx('KV1', v1, che); ds.push({ ten: '3_KV1/KV1_So_theo_doi_kiem_tra_cu_tru_' + ky + '.docx', du: r.du }); ghi.push('KV1');
        }
        return { ds, ghi, ky };
    }
    function kvBoModal() {
        let d = document.getElementById('kvBoModal'); if (d) return d;
        d = document.createElement('div'); d.id = 'kvBoModal'; d.className = 'fixed inset-0 bg-black/80 hidden flex items-center justify-center p-2 z-[76]';
        d.innerHTML = `<div class="glass-card w-full max-w-lg rounded-xl shadow-2xl p-4 text-sm space-y-2">
  <div class="flex justify-between items-center border-b border-gray-700 pb-2"><h3 class="font-bold">📦 Bộ báo cáo theo kỳ (một file .zip)</h3><button onclick="document.getElementById('kvBoModal').classList.add('hidden')" class="text-gray-300 hover:text-white font-bold text-xl">&times;</button></div>
  <div class="flex flex-wrap gap-1 text-xs"><button type="button" class="btn-phu px-2 py-1 rounded" onclick="kvBoKyNhanh('tuan')">Tuần này</button><button type="button" class="btn-phu px-2 py-1 rounded" onclick="kvBoKyNhanh('tuanTruoc')">Tuần trước</button><button type="button" class="btn-phu px-2 py-1 rounded" onclick="kvBoKyNhanh('thang')">Tháng này</button><button type="button" class="btn-phu px-2 py-1 rounded" onclick="kvBoKyNhanh('thangTruoc')">Tháng trước</button><button type="button" class="btn-phu px-2 py-1 rounded" onclick="kvBoKyNhanh('quy')">Quý này</button><button type="button" class="btn-phu px-2 py-1 rounded" onclick="kvBoKyNhanh('nam')">Năm nay</button></div>
  <div class="grid grid-cols-2 gap-2"><label class="text-xs text-gray-400">Từ ngày<input type="date" id="kvBoTu" class="cd-o w-full"></label><label class="text-xs text-gray-400">Đến ngày<input type="date" id="kvBoDen" class="cd-o w-full"></label></div>
  <label class="cd-chk block"><input type="checkbox" id="kvBo8" checked> <b>KV8</b> Báo cáo tình hình, kết quả công tác CSKV <b>kèm CT13</b> Thống kê tình hình, kết quả đăng ký, quản lý cư trú (Word + Excel, đúng mẫu TT 116/2026)</label>
  <label class="cd-chk block"><input type="checkbox" id="kvBo10" checked> <b>KV10</b> Sổ nhật ký quản lý địa bàn (Word) <b>kèm</b> Báo cáo KV6 cho từng sự vụ đã đánh dấu “Viết báo cáo”</label>
  <label class="cd-chk block ml-5 text-xs"><input type="checkbox" id="kvBo6All"> Lập KV6 cho mọi sự vụ trong kỳ (không chỉ sự vụ đã đánh dấu)</label>
  <label class="cd-chk block"><input type="checkbox" id="kvBo9" checked> <b>KV9</b> Báo cáo thống kê tình hình địa bàn, lực lượng CSKV (Word, A3)</label>
  <label class="cd-chk block"><input type="checkbox" id="kvBo1"> <b>KV1</b> Sổ theo dõi kiểm tra cư trú trong kỳ (Word)</label>
  <label class="cd-chk block text-amber-300"><input type="checkbox" id="kvBoChe"> Che 10 ký tự đầu CCCD/HSCT trong các file</label>
  <p class="text-xs text-gray-400">Mẫu nào đã “💾 Lưu bản sửa” cùng khoảng ngày thì lấy đúng bản đã sửa.</p>
  <p id="kvBoTT" class="cd-gc"></p>
  <div class="flex justify-end gap-2 border-t border-gray-700 pt-2"><button onclick="document.getElementById('kvBoModal').classList.add('hidden')" class="bg-gray-700 hover:bg-gray-600 px-4 py-2 rounded">Đóng</button><button onclick="kvBoThang()" class="bg-emerald-700 hover:bg-emerald-600 px-3 py-2 rounded font-bold" title="KV8 + CT13 + KV9 + KV10 (kèm KV6) của tháng này — một lần bấm">📅 Bộ báo cáo tháng</button><button id="kvBoNut" onclick="kvBoChay()" class="btn-chinh px-4 py-2 rounded font-bold">📦 Tạo bộ báo cáo</button></div></div>`;
        document.body.appendChild(d); return d;
    }
    window.kvBoKyNhanh = function (k) {
        const h = new Date(); let a, b = new Date(h);
        if (k === 'tuan') a = kvThuHai(h);
        else if (k === 'tuanTruoc') { a = kvThuHai(h); a.setDate(a.getDate() - 7); b = new Date(a); b.setDate(b.getDate() + 6); }
        else if (k === 'thang' || k === 'thangTruoc') { let x = kyMacDinh(); if (k === 'thangTruoc') x = kyThang(x.m === 0 ? x.y - 1 : x.y, x.m === 0 ? 11 : x.m - 1); a = kvDate(x.tu); b = kvDate(x.den); }
        else if (k === 'quy') a = new Date(h.getFullYear(), Math.floor(h.getMonth() / 3) * 3, 1);
        else a = new Date(h.getFullYear(), 0, 1);
        document.getElementById('kvBoTu').value = kvISO(a); document.getElementById('kvBoDen').value = kvISO(b);
    };
    // o.kv8 / o.kv10 + o.tuHop: gọi từ hộp thoại KV8/KV10 → tạo ngay bằng nội dung đang soạn; không có → mở bảng chọn
    window.kvBoKy = async function (o) {
        o = o || {};
        if (o.tuHop && kvMau) {
            const v = kvDocV(kvMau); if (!v.tuNgay || !v.denNgay) return alert('Chọn Từ ngày và Đến ngày trước.');
            const ck = document.getElementById('kvChe');
            if (kvSua) kvSuaGhi(kvMau.id, v, kvHtmlDaSua());
            return kvBoChayVoi({ tu: v.tuNgay, den: v.denNgay, kv8: !!o.kv8, kv10: !!o.kv10, v8: o.kv8 && kvMau.id === 'KV8' ? v : null, vct: kvMau.id === 'CT13' ? v : null, v10: o.kv10 ? v : null, che: ck ? ck.checked : xuatCheSoBat() }, document.getElementById('kvTrangThai'));
        }
        const d = kvBoModal(); d.classList.remove('hidden');
        if (!document.getElementById('kvBoTu').value) kvBoKyNhanh('thang');
        document.getElementById('kvBoChe').checked = xuatCheSoBat(); document.getElementById('kvBoTT').textContent = '';
        try { await kvSoTai(); } catch (e) { }
    };
    // (v2026.12.29) Một lần bấm: KV8 + CT13 + KV9 + KV10 (kèm KV6 đã đánh dấu) của kỳ tháng hiện hành
    window.kvBoThang = function () {
        const d = kvBoModal(); d.classList.remove('hidden'); kvBoKyNhanh('thang');
        ['kvBo8', 'kvBo10', 'kvBo9'].forEach(id => document.getElementById(id).checked = true); document.getElementById('kvBo1').checked = false;
        return kvBoChay();
    };
    window.kvBoChay = function () {
        const g = id => document.getElementById(id), o = { tu: g('kvBoTu').value, den: g('kvBoDen').value, kv8: g('kvBo8').checked, kv10: g('kvBo10').checked, kv9: g('kvBo9').checked, kv6TatCa: g('kvBo6All').checked, kv1: g('kvBo1').checked, che: g('kvBoChe').checked };
        if (!o.tu || !o.den) return alert('Chọn Từ ngày và Đến ngày.');
        if (o.tu > o.den) return alert('Từ ngày phải trước Đến ngày.');
        if (!o.kv8 && !o.kv10 && !o.kv1 && !o.kv9) return alert('Chọn ít nhất một mẫu.');
        return kvBoChayVoi(o, g('kvBoTT'), g('kvBoNut'));
    };
    async function kvBoChayVoi(o, elTT, nut) {
        const tt = s => { if (elTT) elTT.textContent = s; };
        if (nut) nut.disabled = true; tt('⏳ Đang dựng các văn bản…');
        try {
            const r = await kvBoTao(o);
            if (!r.ds.length) { tt('Không có văn bản nào được tạo.'); return; }
            const blob = kvZip(r.ds), url = URL.createObjectURL(blob), a = document.createElement('a');
            a.href = url; a.download = 'Bo_bao_cao_CSKV_' + r.ky + '.zip'; document.body.appendChild(a); a.click(); document.body.removeChild(a); setTimeout(() => URL.revokeObjectURL(url), 3000);
            tt('✅ Đã tạo ' + r.ds.length + ' file: ' + r.ghi.join(', ') + '.');
            try { ghiNhatKy('Xuất bộ báo cáo kỳ (.zip)', kvNgay(o.tu) + ' – ' + kvNgay(o.den) + ': ' + r.ghi.join(', ') + (o.che ? ' (che số)' : '')); } catch (e) { }
        } catch (e) { tt('❌ Không tạo được bộ báo cáo: ' + ((e && e.message) || e)); }
        finally { if (nut) nut.disabled = false; }
    }

    // In hồ sơ 1 đối tượng theo đúng trang KV3 (kèm ảnh) — dùng trong hồ sơ đối tượng
    window.kvInHoSoDoiTuong = function (id) {
        const d = (typeof danhSachDoiTuong !== 'undefined' ? danhSachDoiTuong : []).find(x => x.id === id);
        if (!d) return alert('Vui lòng lưu hồ sơ trước khi in.');
        const c = kvBoiCanh({ chuThich: true });
        const html = kvHtml('KV3 - ' + (d.hoTen || ''), kv3Trang(c, d, { anh: true }).replace('<div class="cot2">', '<div class="cot2" style="break-before:auto;page-break-before:auto">'), { ngang: true, co: 12, choIn: true });
        const w = window.open('', '_blank'); if (!w) return alert('Trình duyệt đang chặn cửa sổ bật lên (pop-up). Hãy cho phép rồi bấm lại.');
        w.document.write(xuatCheSoBat() ? cheVanBanHtml(html, [d.soDinhDanh]).html : html); w.document.close(); setTimeout(() => { w.focus(); w.print(); }, 600);
        try { ghiNhatKy('In hồ sơ đối tượng (mẫu KV3)', d.hoTen || ''); } catch (e) { }
    };
    // Lưu "Thông tin đơn vị & cán bộ" xong thì dựng lại hộp thoại KV đang mở
    if (typeof window.cdLuuCauHinh === 'function') {
        const goc = window.cdLuuCauHinh;
        window.cdLuuCauHinh = function () { const r = goc.apply(this, arguments); const m = document.getElementById('kvModal'); if (m && !m.classList.contains('hidden') && kvMau) kvChon(kvMau.id); return r; };
    }
    // cho kiểm thử
    window.__kv = { ctKhongCuTruTT, bskCT, bskKV8, bskDoc, bskDat, bskGiaTri, bskApDung, ct13SoLieuGoc, kv8Html, kvBoChamDaGo, kvTab, kvSuaGhi, kvSuaLay, ct13DocSua, kvTaoDocx, kvDuongTuDiaChi, kvTuyenCua, kv2DsHo, kvTuyenSoLieu, ctNguoi, ctTinhCua, ctNoiTV, ttCongCT13: typeof ttCongCT13 === 'function' ? ttCongCT13 : null, ct13SoLieu, ct13KyTruoc, kvBoTao, kvZip, kvVMacDinh, kvSoCS, kvSoTai, kv8CotDT, kvTuanLay, kvKhoaTuan, kv1Dong, kv2Nguoi, kv3Trang, kv8SoLieu, kvBoiCanh, kvHtml, kvTaiNK, kvTaiTheoKy, kvDsNKOpts, KV8_SPEC: () => KV8_SPEC };
})();

