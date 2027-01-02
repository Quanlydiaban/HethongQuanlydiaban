
// ===== Thêm hộ / bổ sung nhân khẩu đầy đủ trường như file Excel thường trú, tạm trú (v2026.12.41) =====
// Mỗi nhân khẩu nhập tay có đủ các trường mà phần nhập Excel đọc được: thông tin cơ bản, giấy tờ, dân tộc, tôn giáo, quốc tịch,
// quê quán, nghề nghiệp, nơi làm việc, SĐT; cư trú theo diện (thường trú: ngày ĐKTT, hình thức, nơi TT trước — tạm trú: nơi
// thường trú, từ/đến ngày, lý do); gia đình (cha, mẹ, vợ/chồng, hôn nhân, nơi ĐKKS). Lưu cùng tên trường với dữ liệu nhập Excel
// nên mọi thống kê, biểu mẫu (KV2, CT, HK02/CT01, NKĐB…) dùng được ngay.
(function () {
    const T = x => String(x == null ? '' : x).trim();
    const E = s => (typeof escHtml === 'function' ? escHtml(s) : String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])));
    const CHE = s => (typeof cheSoRaw === 'function' ? cheSoRaw(s) : s);
    const QH = ['Chủ hộ', 'Vợ', 'Chồng', 'Con', 'Con dâu', 'Con rể', 'Cha', 'Mẹ', 'Cha vợ', 'Mẹ vợ', 'Cha chồng', 'Mẹ chồng', 'Ông nội', 'Bà nội', 'Ông ngoại', 'Bà ngoại', 'Cháu', 'Anh', 'Chị', 'Em', 'Thành viên', 'Người ở nhờ', 'Người ở thuê'];
    const HN = ['', 'Chưa kết hôn', 'Đã kết hôn', 'Ly hôn', 'Góa'];
    const LD = ['', 'Lao động', 'Học tập', 'Thuê nhà ở', 'Ở cùng người thân', 'Chữa bệnh', 'Khác'];
    const IN = 'bg-gray-800 border border-gray-700 rounded px-1.5 py-1 text-white text-[11px] w-full';
    const LB = 'text-[10px] text-gray-400 block';
    const tuoi = s => { const m = String(s || '').match(/(\d{4})/); return m ? new Date().getFullYear() - +m[1] : null; };
    const dien = () => (document.getElementById('themHo_dienNV') || {}).value || 'Thường trú';
    const ht = () => (window.SH_HT || [['', '']]);
    function oChon(ds, gt) { return ds.map(o => { const v = Array.isArray(o) ? o[0] : o, t = Array.isArray(o) ? o[1] : o; return `<option value="${E(v)}"${T(gt) === v ? ' selected' : ''}>${E(t || '—')}</option>`; }).join(''); }
    const o = (k, nhan, tv, i, kieu, cls, them) => `<label class="${cls || ''}"><span class="${LB}">${nhan}</span><input${kieu ? ' type="' + kieu + '"' : ''} data-i="${i}" data-k="${k}" value="${E(tv[k] || '')}" class="${IN}"${them || ''}></label>`;
    const s = (k, nhan, ds, tv, i, cls) => `<label class="${cls || ''}"><span class="${LB}">${nhan}</span><select data-i="${i}" data-k="${k}" class="${IN}">${oChon(ds, tv[k])}</select></label>`;
    // các trường cần cho thống kê → đếm mức đủ thông tin
    function canCo(tv, dv) {
        const k = ['hoTen', 'quanHe', 'ngaySinh', 'gioiTinh', 'danToc', 'tonGiao', 'quocTich', 'queQuan', 'ngheNghiep'];
        if ((tuoi(tv.ngaySinh) ?? 99) >= 14) k.push('cccd');
        if (dv === 'Thường trú') k.push('ngayDangKyTT'); else if (dv === 'Tạm trú' || dv === 'Lưu trú') k.push('noiThuongTru', 'denNgayTT');
        return k;
    }
    function mucDu(tv, dv) { const k = canCo(tv, dv), co = k.filter(x => T(tv[x]) || (x === 'cccd' && T(tv.cmnd))); return { co: co.length, tong: k.length, thieu: k.filter(x => !co.includes(x)) }; }
    const TEN = { hoTen: 'họ tên', quanHe: 'quan hệ', ngaySinh: 'ngày sinh', gioiTinh: 'giới tính', danToc: 'dân tộc', tonGiao: 'tôn giáo', quocTich: 'quốc tịch', queQuan: 'quê quán', ngheNghiep: 'nghề nghiệp', cccd: 'số định danh/CMND', ngayDangKyTT: 'ngày ĐKTT', noiThuongTru: 'nơi thường trú', denNgayTT: 'tạm trú đến ngày' };
    function the(tv, i, dv) {
        const m = mucDu(tv, dv), du = m.co === m.tong;
        const cuTru = dv === 'Thường trú'
            ? o('ngayDangKyTT', 'Ngày đăng ký thường trú', tv, i, 'date') + s('hinhThucDKTT', 'Hình thức ĐKTT', ht(), tv, i) + o('noiTTTruoc', 'Nơi thường trú trước khi chuyển đến', tv, i, '', 'col-span-2')
            : (dv === 'Tạm trú' || dv === 'Lưu trú')
                ? o('noiThuongTru', 'Nơi thường trú', tv, i, '', 'col-span-2') + o('thuongTruXa', 'Thường trú — xã/phường', tv, i, '', '', ' list="dmXaDs"') + o('thuongTruTinh', 'Thường trú — tỉnh/TP', tv, i, '', '', ' list="dmTinhDs"')
                  + o('tuNgayTT', (dv === 'Lưu trú' ? 'Lưu trú' : 'Tạm trú') + ' từ ngày', tv, i, 'date') + o('denNgayTT', 'đến ngày', tv, i, 'date') + s('lyDoTT', 'Lý do', LD.concat(T(tv.lyDoTT) && !LD.includes(T(tv.lyDoTT)) ? [T(tv.lyDoTT)] : []), tv, i, 'col-span-2')
                : o('noiThuongTru', 'Nơi thường trú (nếu có)', tv, i, '', 'col-span-2');
        return `<div data-the="${i}" class="bg-gray-900/70 border ${du ? 'border-emerald-800' : 'border-gray-700'} rounded p-2">
<div class="flex items-center justify-between mb-1"><span class="text-emerald-300 font-semibold text-[11px]">Nhân khẩu ${i + 1}${T(tv.hoTen) ? ' — ' + E(tv.hoTen) : ''}</span>
<span class="flex items-center gap-2"><span data-du="1" class="text-[10px] ${du ? 'text-emerald-400' : 'text-amber-300'}" title="${du ? 'Đủ trường thống kê' : 'Còn thiếu: ' + E(m.thieu.map(x => TEN[x] || x).join(', '))}">${du ? '✓ đủ' : 'đủ ' + m.co + '/' + m.tong}</span>
${i > 0 ? `<button type="button" onclick="hdLayTheoChuHo(${i})" class="text-[10px] text-sky-300 underline" title="Lấy dân tộc, tôn giáo, quốc tịch, quê quán, nơi thường trú… theo chủ hộ">↧ theo chủ hộ</button>` : ''}
<button type="button" onclick="themHo_thanhVienTam.splice(${i},1); renderThemHo_DsThanhVien();" class="text-red-400 hover:text-red-300">✕</button></span></div>
<div class="grid grid-cols-4 gap-1">
${o('hoTen', 'Họ và tên <span class="text-rose-500">*</span>', tv, i, '', 'col-span-2')}${o('quanHe', 'Quan hệ với chủ hộ <span class="text-rose-500">*</span>', tv, i, '', '', ' list="hdQH"')}${s('gioiTinh', 'Giới tính', ['Nam', 'Nữ'], tv, i)}
${o('ngaySinh', 'Ngày sinh (dd/mm/yyyy)', tv, i, '', '', ' placeholder="VD 05/03/1990"')}${o('cccd', 'Số định danh cá nhân', tv, i, '', '', ' inputmode="numeric" maxlength="12"')}${o('cmnd', 'Số CMND cũ', tv, i, '', '', ' inputmode="numeric" maxlength="12"')}${o('sdt', 'Số điện thoại', tv, i, '', '', ' inputmode="tel"')}
${o('danToc', 'Dân tộc', tv, i)}${o('tonGiao', 'Tôn giáo', tv, i)}${o('quocTich', 'Quốc tịch', tv, i)}${o('queQuan', 'Quê quán', tv, i)}
${o('ngheNghiep', 'Nghề nghiệp', tv, i)}${o('noiLamViec', 'Nơi làm việc, học tập', tv, i, '', 'col-span-2')}${o('noiOHienTai', 'Nơi ở hiện tại (nếu khác)', tv, i)}
<div class="col-span-4 text-[10px] text-amber-300 mt-1">${dv === 'Thường trú' ? 'Thường trú' : dv === 'NOHN' ? 'Nơi ở hiện nay' : dv}</div>${cuTru}
</div>
<details class="mt-1"><summary class="cursor-pointer text-[10px] text-sky-300">Gia đình &amp; thông tin khác</summary><div class="grid grid-cols-4 gap-1 mt-1">
${s('honNhan', 'Tình trạng hôn nhân', HN, tv, i)}${o('noiDKKS', 'Nơi đăng ký khai sinh', tv, i, '', 'col-span-2')}${o('sdtKhac', 'SĐT khác', tv, i)}
${o('hoTenCha', 'Họ tên cha', tv, i, '', 'col-span-2')}${o('cccdCha', 'Số ĐDCN cha', tv, i, '', 'col-span-2', ' inputmode="numeric" maxlength="12"')}
${o('hoTenMe', 'Họ tên mẹ', tv, i, '', 'col-span-2')}${o('cccdMe', 'Số ĐDCN mẹ', tv, i, '', 'col-span-2', ' inputmode="numeric" maxlength="12"')}
${o('hoTenVoChong', 'Họ tên vợ/chồng', tv, i, '', 'col-span-2')}${o('cccdVoChong', 'Số ĐDCN vợ/chồng', tv, i, '', 'col-span-2', ' inputmode="numeric" maxlength="12"')}
</div></details></div>`;
    }
    const MAC_DINH = () => ({ hoTen: '', quanHe: 'Con', ngaySinh: '', cccd: '', gioiTinh: 'Nam', danToc: 'Kinh', tonGiao: 'Không', quocTich: 'Việt Nam' });
    window.renderThemHo_DsThanhVien = function () {
        const el = document.getElementById('themHo_dsThanhVien'); if (!el) return;
        const dv = dien();
        themHo_thanhVienTam.forEach(tv => { ['danToc', 'tonGiao', 'quocTich'].forEach((k, j) => { if (tv[k] === undefined) tv[k] = ['Kinh', 'Không', 'Việt Nam'][j]; }); });
        el.innerHTML = `<datalist id="hdQH">${QH.map(x => `<option value="${x}">`).join('')}</datalist>` + themHo_thanhVienTam.map((tv, i) => the(tv, i, dv)).join('');
        if (!el.__hd) {
            el.__hd = true;
            el.addEventListener('change', e => {
                const t = e.target, i = +t.dataset.i, k = t.dataset.k; if (!k || !themHo_thanhVienTam[i]) return;
                let v = t.value; if (/^(cccd|cmnd|cccdCha|cccdMe|cccdVoChong)$/.test(k)) v = v.replace(/\D/g, '');
                themHo_thanhVienTam[i][k] = v;
                if (k === 'hoTen' && i === 0 && /chủ hộ/i.test(T(themHo_thanhVienTam[0].quanHe))) { const ch = document.getElementById('themHo_chuHo'); if (ch && !T(ch.value)) ch.value = v; }
                // cập nhật dấu “đủ x/y” tại chỗ (không vẽ lại để không mất con trỏ khi đang nhập)
                const card = el.querySelector('[data-the="' + i + '"]'), b = card && card.querySelector('[data-du]');
                if (b) { const m = mucDu(themHo_thanhVienTam[i], dien()), du = m.co === m.tong; b.textContent = du ? '✓ đủ' : 'đủ ' + m.co + '/' + m.tong; b.title = du ? 'Đủ trường thống kê' : 'Còn thiếu: ' + m.thieu.map(x => TEN[x] || x).join(', '); b.className = 'text-[10px] ' + (du ? 'text-emerald-400' : 'text-amber-300'); card.classList.toggle('border-emerald-800', du); card.classList.toggle('border-gray-700', !du); }
            });
        }
    };
    window.themHo_ThemDongThanhVien = function () { themHo_thanhVienTam.push(MAC_DINH()); renderThemHo_DsThanhVien(); };
    window.hdLayTheoChuHo = function (i) {
        const ch = themHo_thanhVienTam.find(t => /chủ hộ/i.test(T(t.quanHe))) || themHo_thanhVienTam[0], tv = themHo_thanhVienTam[i]; if (!ch || !tv || ch === tv) return;
        ['danToc', 'tonGiao', 'quocTich', 'queQuan', 'noiThuongTru', 'thuongTruXa', 'thuongTruTinh', 'tuNgayTT', 'denNgayTT', 'lyDoTT', 'ngayDangKyTT', 'hinhThucDKTT', 'noiTTTruoc'].forEach(k => { if (T(ch[k]) && !T(tv[k])) tv[k] = ch[k]; });
        renderThemHo_DsThanhVien();
    };
    // ---- trường của hộ ----
    function veTruongHo() {
        const el = document.getElementById('themHo_them'); if (!el) return;
        const dv = dien(), lh = document.getElementById('editLoaiHinhNoiO');
        el.innerHTML = `<div><label class="text-gray-400 block mb-0.5">Loại hình nơi ở</label><select id="themHo_loaiHinh" class="w-full bg-gray-900 border border-gray-700 rounded px-2 py-1.5 text-white">${lh ? lh.innerHTML : '<option>Hộ gia đình</option>'}</select></div>
${dv === 'Tạm trú' || dv === 'Lưu trú' ? `<div><label class="text-gray-400 block mb-0.5">Số sổ tạm trú / số hồ sơ</label><input id="themHo_soSoTT" class="w-full bg-gray-900 border border-gray-700 rounded px-2 py-1.5 text-white"></div>
<div class="col-span-2"><label class="text-gray-400 block mb-0.5">Nơi thường trú của chủ hộ (địa chỉ gốc)</label><input id="themHo_dcGoc" class="w-full bg-gray-900 border border-gray-700 rounded px-2 py-1.5 text-white"></div>` : '<div></div>'}
<div class="col-span-2"><label class="text-gray-400 block mb-0.5">Ghi chú</label><input id="themHo_ghiChu" class="w-full bg-gray-900 border border-gray-700 rounded px-2 py-1.5 text-white"></div>`;
    }
    window.hdThemHoExtra = function () {
        const g = id => document.getElementById(id), v = id => T((g(id) || {}).value), r = {};
        if (v('themHo_loaiHinh')) r.loaiHinhNoiO = v('themHo_loaiHinh');
        if (v('themHo_soSoTT')) r.soSoTamTru = v('themHo_soSoTT');
        if (v('themHo_dcGoc')) r.diaChiThuongTruGoc = v('themHo_dcGoc');
        if (v('themHo_ghiChu')) r.ghiChu = v('themHo_ghiChu');
        return r;
    };
    // chuẩn hóa nhân khẩu trước khi lưu: bỏ ô trống, cắt khoảng trắng
    window.hdChuanTV = function (tv) {
        const r = {}; Object.keys(tv).forEach(k => { const x = typeof tv[k] === 'string' ? tv[k].trim() : tv[k]; if (x !== '' && x != null) r[k] = typeof x === 'string' ? x.slice(0, 300) : x; });
        if (!r.quanHe) r.quanHe = 'Thành viên'; if (!r.gioiTinh) r.gioiTinh = 'Nam'; return r;
    };
    // nhắc (không chặn) các chỗ thiếu ảnh hưởng thống kê
    window.hdKiemTraTruocLuu = function (ds) {
        const dv = dien(), loi = [];
        ds.forEach((tv, i) => {
            const ten = T(tv.hoTen) || 'Nhân khẩu ' + (i + 1);
            if (T(tv.cccd) && !/^\d{12}$/.test(T(tv.cccd))) loi.push(ten + ': số định danh phải đủ 12 số');
            const m = mucDu(tv, dv); if (m.thieu.length) loi.push(ten + ': thiếu ' + m.thieu.map(x => TEN[x] || x).join(', '));
        });
        if (ds.filter(t => /^chủ hộ$/i.test(T(t.quanHe))).length !== 1) loi.unshift('Hộ cần đúng 1 người có quan hệ “Chủ hộ”');
        return !loi.length || confirm('Thông tin chưa đủ để thống kê:\n\n• ' + loi.slice(0, 15).join('\n• ') + (loi.length > 15 ? '\n…' : '') + '\n\nVẫn lưu hộ? (Có thể bổ sung sau trong chi tiết hộ)');
    };
    function boc() {
        const goc = window.moModalThemHoMoi; if (typeof goc === 'function' && !goc.__hd) {
            const moi = function () { goc.apply(this, arguments); const md = MAC_DINH(); themHo_thanhVienTam.forEach(tv => Object.keys(md).forEach(k => { if (tv[k] === undefined) tv[k] = md[k]; })); veTruongHo(); renderThemHo_DsThanhVien(); };
            moi.__hd = true; window.moModalThemHoMoi = moi;
        }
        const sel = document.getElementById('themHo_dienNV');
        if (sel && !sel.__hd) { sel.__hd = true; sel.addEventListener('change', () => { veTruongHo(); renderThemHo_DsThanhVien(); }); }
    }
    if (document.readyState === 'complete') boc(); else window.addEventListener('load', boc);

    // ---- chi tiết hộ đang có: sửa được các trường gia đình, quốc tịch… (trước chỉ xem) ----
    window.hdTruongThem = function (ho, tv, i) {
        const ip = (k, nhan, cls, them) => `<label class="${cls || ''}">${nhan} <input type="text" value="${E(tv[k] || '')}" onchange="capNhatTV(${i}, '${k}', this.value)" class="bg-gray-900 border border-gray-700 rounded px-1 w-full text-white"${them || ''}></label>`;
        const so = (k, nhan) => `<label>${nhan} <input type="text" value="" placeholder="${E(tv[k] ? CHE(tv[k]) : '12 số')}" inputmode="numeric" maxlength="12" onchange="if(this.value.trim())capNhatTV(${i}, '${k}', this.value.replace(/\\D/g,''))" class="bg-gray-900 border border-gray-700 rounded px-1 w-full text-white"></label>`;
        return `${ip('quocTich', 'Quốc tịch')}${ip('sdtKhac', 'SĐT khác')}
<label>Hôn nhân <select onchange="capNhatTV(${i}, 'honNhan', this.value)" class="bg-gray-900 border border-gray-700 rounded px-1 w-full text-white">${oChon(HN.concat(T(tv.honNhan) && !HN.includes(T(tv.honNhan)) ? [T(tv.honNhan)] : []), tv.honNhan)}</select></label>${ip('noiDKKS', 'Nơi ĐK khai sinh')}
${ip('hoTenCha', 'Họ tên cha')}${so('cccdCha', 'Số ĐDCN cha')}${ip('hoTenMe', 'Họ tên mẹ')}${so('cccdMe', 'Số ĐDCN mẹ')}${ip('hoTenVoChong', 'Họ tên vợ/chồng')}${so('cccdVoChong', 'Số ĐDCN vợ/chồng')}
<div class="col-span-2 text-gray-300">${[['Số sổ TT', ho.soSoTamTru], ['Trạng thái', tv.trangThaiTT]].filter(x => x[1]).map(x => `<span class="inline-block mr-2"><span class="text-gray-500">${x[0]}:</span> ${E(String(x[1]))}</span>`).join('')}</div>`;
    };
})();
