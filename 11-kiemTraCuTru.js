
// ===== Phiếu ghi kết quả kiểm tra cư trú tại hộ (v2026.12.38) — ghi đủ các cột Sổ KV1 (TT 24/2022, sửa đổi TT 89/2025) =====
// Cột 1 ngày kiểm tra · cột 7 loại hình nơi cư trú theo thực tế · cột 8–13 nhân khẩu có thay đổi về cư trú (thực tế khác CSDL)
// cột 14–16 tích X theo hành vi vi phạm của TỪNG người · cột 17 kết quả (số người vi phạm, nội dung, hình thức xử lý)
// cột 18 chủ hộ/người đại diện xác nhận (họ tên, ý kiến) · cột 19 ghi chú (hình thức kiểm tra, người cùng kiểm tra)
(function () {
    const LOAI_HINH = ['Nhà riêng', 'Nhà chung cư', 'Nhà trọ', 'Cơ sở kinh doanh dịch vụ lưu trú', 'Nơi cư trú của người đang học tập, làm việc trong lực lượng vũ trang',
        'Nơi cư trú của người sinh sống trên tàu, thuyền hoặc phương tiện có khả năng di chuyển', 'Cơ sở tín ngưỡng', 'Cơ sở tôn giáo', 'Cơ sở trợ giúp xã hội', 'Địa điểm khác'];
    const SO_HUU = ['chủ sở hữu', 'thuê', 'mượn', 'ở nhờ'];
    // tình trạng thực tế của nhân khẩu đang có trong dữ liệu
    const TT_CU = [['', '✔ Đúng thực tế'], ['vang', 'Vắng mặt — chưa khai báo tạm vắng', 'tv'], ['vangKB', 'Vắng mặt — đã khai báo tạm vắng'], ['diKhoi', 'Thực tế không còn sinh sống tại đây'], ['chet', 'Đã chết, chưa xóa đăng ký'], ['khac', 'Thay đổi khác (ghi rõ)']];
    // người thực tế đang ở nhưng chưa có trong dữ liệu
    const TT_MOI = [['dk', 'Đang sinh sống, chưa đăng ký/khai báo cư trú', 'dk'], ['lt', 'Lưu trú, chưa thông báo lưu trú', 'lt'], ['daDK', 'Đã đăng ký, dữ liệu chưa cập nhật'], ['khac', 'Khác (ghi rõ)']];
    const VPN = { dk: 'chưa đăng ký/khai báo cư trú', tv: 'chưa khai báo tạm vắng', lt: 'chưa thông báo lưu trú' };
    const XL = ['Nhắc nhở, hướng dẫn đăng ký/khai báo', 'Lập biên bản vi phạm hành chính', 'Xử phạt vi phạm hành chính', 'Đang xem xét xử lý', 'Hình thức khác'];
    window.KT_LOAI_HINH = LOAI_HINH;
    const E = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
    const T = x => String(x == null ? '' : x).trim();
    const GIAM = /đã chết|đã xóa|chuyển đi|bán nhà/i;
    const homNay = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
    const o = (ds, chon) => ds.map(x => { const v = Array.isArray(x) ? x[0] : x, t = Array.isArray(x) ? x[1] : x; return `<option value="${E(v)}"${v === chon ? ' selected' : ''}>${E(t)}</option>`; }).join('');
    const IN = 'bg-gray-900 border border-gray-700 rounded px-2 py-1';
    let HO = null, MOI = 0;
    function dongMoi() {
        const i = MOI++;
        return `<div class="kt-moi border border-gray-700 rounded p-2 mb-1 grid grid-cols-6 gap-1 text-xs" data-i="${i}">
<input class="${IN} col-span-3" data-f="hoTen" placeholder="Họ và tên"><input class="${IN} col-span-1" data-f="ngaySinh" placeholder="Ngày sinh"><input class="${IN} col-span-2" data-f="so" placeholder="Số ĐDCN/giấy tờ">
<input class="${IN} col-span-2" data-f="quanHe" placeholder="Quan hệ với chủ hộ"><select class="${IN}" data-f="gioiTinh"><option>Nam</option><option>Nữ</option></select><input class="${IN}" data-f="quocTich" value="Việt Nam" placeholder="Quốc tịch">
<select class="${IN} col-span-2" data-f="tt">${o(TT_MOI)}</select><input class="${IN} col-span-5" data-f="ghi" placeholder="Ghi rõ (nơi ở trước, thời gian đến ở, lý do…)"><button type="button" class="text-rose-300 text-lg" onclick="this.closest('.kt-moi').remove();ktSoan()">×</button></div>`;
    }
    function hop() {
        let d = document.getElementById('ktCuTruModal'); if (d) return d;
        d = document.createElement('div'); d.id = 'ktCuTruModal'; d.className = 'fixed inset-0 bg-black/85 hidden flex items-center justify-center p-2 z-[70]';
        d.innerHTML = `<div class="glass-card w-full max-w-3xl rounded-xl shadow-2xl p-4 text-sm max-h-[94vh] overflow-y-auto">
<h3 class="font-bold text-amber-400 border-b border-gray-700 pb-2 mb-2">🏠 Kết quả kiểm tra cư trú — ghi vào Sổ KV1 <span id="ktTenHo" class="text-gray-300 font-normal"></span></h3>
<div class="grid grid-cols-2 gap-2">
 <div><label class="text-gray-400 text-xs">(1) Ngày kiểm tra</label><input type="date" id="ktNgay" class="w-full ${IN}"></div>
 <div><label class="text-gray-400 text-xs">Hình thức kiểm tra</label><select id="ktLoai" class="w-full ${IN}"><option>Định kỳ</option><option>Đột xuất</option></select></div>
 <input id="ktLyDo" class="col-span-2 ${IN} hidden" placeholder="Lý do kiểm tra đột xuất (yêu cầu phòng, chống tội phạm; tin báo của công dân…)">
 <div class="col-span-2"><label class="text-gray-400 text-xs">(7) Loại hình nơi cư trú theo thực tế kiểm tra</label>
  <div class="flex gap-1"><select id="ktLH" class="flex-1 ${IN}">${o(LOAI_HINH)}</select><select id="ktSH" class="${IN}">${o([['', '—']].concat(SO_HUU.map(x => [x, x])))}</select></div>
  <input id="ktLHKhac" class="w-full ${IN} mt-1 hidden" placeholder="Ghi rõ địa điểm khác"></div>
</div>
<div class="mt-3 font-bold text-amber-300 text-xs">(8–16) NHÂN KHẨU CÓ THAY ĐỔI VỀ CƯ TRÚ (thực tế khác với dữ liệu)</div>
<div class="text-gray-500 text-[11px] mb-1">Nhân khẩu đang có trong dữ liệu — chọn tình trạng nếu thực tế khác:</div>
<div id="ktDsCu" class="text-xs"></div>
<div class="text-gray-500 text-[11px] mt-2 mb-1">Người thực tế đang ở nhưng chưa có trong dữ liệu:</div>
<div id="ktDsMoi"></div>
<button type="button" id="ktThemMoi" class="text-sky-300 underline text-xs">+ Thêm người</button>
<div id="ktKhungXL" class="hidden mt-2 grid grid-cols-2 gap-1">
 <div><label class="text-gray-400 text-xs">Hình thức xử lý vi phạm</label><select id="ktXL" class="w-full ${IN}">${o(XL)}</select></div>
 <div><label class="text-gray-400 text-xs">Số biên bản/quyết định, số tiền (nếu có)</label><input id="ktXLGhi" class="w-full ${IN}"></div>
</div>
<div class="grid grid-cols-2 gap-2 mt-2">
 <div><label class="text-gray-400 text-xs">(18) Chủ hộ/người đại diện xác nhận</label><select id="ktXN" class="w-full ${IN}"></select><input id="ktXNKhac" class="w-full ${IN} mt-1 hidden" placeholder="Họ tên người đại diện"></div>
 <div><label class="text-gray-400 text-xs">Ý kiến của chủ hộ/người đại diện (nếu có)</label><input id="ktYKien" class="w-full ${IN}"></div>
 <div class="col-span-2"><label class="text-gray-400 text-xs">(19) Người cùng kiểm tra (công an viên, tổ trưởng…) / ghi chú</label><input id="ktCung" class="w-full ${IN}"></div>
</div>
<label class="block text-gray-400 text-xs mt-2">(17) Kết quả kiểm tra — tự soạn theo các mục trên, có thể sửa</label>
<textarea id="ktKQ" rows="3" class="w-full ${IN}"></textarea>
<div class="flex justify-between items-center gap-2 mt-3"><span class="text-[11px] text-gray-500">Phiếu chỉ ghi nhận kết quả kiểm tra; việc đăng ký, xóa đăng ký vẫn làm theo thủ tục.</span>
<span class="flex gap-2"><button id="ktHuy" class="bg-gray-700 hover:bg-gray-600 px-3 py-1.5 rounded">Hủy</button><button id="ktLuu" class="btn-chinh px-4 py-1.5 rounded font-bold">💾 Lưu vào Sổ KV1</button></span></div></div>`;
        document.body.appendChild(d);
        const g = id => document.getElementById(id);
        d.addEventListener('input', e => { if (e.target.id === 'ktKQ') d._sua = true; else ktSoan(); });
        d.addEventListener('change', e => {
            if (e.target.id === 'ktLoai') g('ktLyDo').classList.toggle('hidden', g('ktLoai').value !== 'Đột xuất');
            if (e.target.id === 'ktLH') { g('ktLHKhac').classList.toggle('hidden', g('ktLH').value !== 'Địa điểm khác'); g('ktSH').classList.toggle('hidden', !/^Nhà (riêng|chung cư)/.test(g('ktLH').value)); }
            if (e.target.id === 'ktXN') g('ktXNKhac').classList.toggle('hidden', g('ktXN').value !== '__khac');
            if (e.target.classList.contains('kt-ttcu')) { const gh = e.target.parentNode.querySelector('.kt-ghicu'); gh.classList.toggle('hidden', !e.target.value); }
            if (e.target.id !== 'ktKQ') ktSoan();
        });
        g('ktThemMoi').onclick = () => { g('ktDsMoi').insertAdjacentHTML('beforeend', dongMoi()); ktSoan(); };
        return d;
    }
    // đọc phiếu → danh sách người có thay đổi
    function docNguoi() {
        const ds = [], cu = (HO && HO.thanhVien) || [];
        document.querySelectorAll('#ktDsCu .kt-cu').forEach(r => {
            const tt = r.querySelector('.kt-ttcu').value; if (!tt) return;
            const t = cu[+r.dataset.i] || {}, m = TT_CU.find(x => x[0] === tt);
            ds.push({ hoTen: T(t.hoTen), ngaySinh: T(t.ngaySinh), so: T(t.cccd || t.cmnd), quanHe: T(t.quanHe), gioiTinh: T(t.gioiTinh), quocTich: T(t.quocTich),
                tt, ttNhan: m[1], vp: m[2] ? { [m[2]]: 1 } : null, ghi: T(r.querySelector('.kt-ghicu').value), cu: 1 });
        });
        document.querySelectorAll('#ktDsMoi .kt-moi').forEach(r => {
            const f = k => T((r.querySelector('[data-f="' + k + '"]') || {}).value); if (!f('hoTen')) return;
            const m = TT_MOI.find(x => x[0] === f('tt')) || TT_MOI[0];
            ds.push({ hoTen: f('hoTen'), ngaySinh: f('ngaySinh'), so: f('so'), quanHe: f('quanHe'), gioiTinh: f('gioiTinh'), quocTich: f('quocTich'), tt: m[0], ttNhan: m[1], vp: m[2] ? { [m[2]]: 1 } : null, ghi: f('ghi') });
        });
        return ds;
    }
    function tenXN() { const g = id => document.getElementById(id); return g('ktXN').value === '__khac' ? T(g('ktXNKhac').value) : T(g('ktXN').value); }
    window.ktSoan = function () {
        const d = document.getElementById('ktCuTruModal'), g = id => document.getElementById(id); if (!d) return;
        const ds = docNguoi(), vpg = ds.filter(x => x.vp);
        g('ktKhungXL').classList.toggle('hidden', !vpg.length);
        if (d._sua) return;
        let kq;
        if (!ds.length) kq = 'Thực tế đúng với thông tin cư trú; không phát hiện vi phạm.';
        else {
            kq = ds.length + ' nhân khẩu có thay đổi về cư trú (' + ds.map(x => x.hoTen + ': ' + x.ttNhan.toLowerCase()).join('; ') + ').';
            if (vpg.length) {
                const dem = {}; vpg.forEach(x => Object.keys(x.vp).forEach(k => dem[k] = (dem[k] || 0) + 1));
                kq += ' Vi phạm: ' + vpg.length + ' người — ' + Object.entries(dem).map(([k, n]) => n + ' người ' + VPN[k]).join(', ') + '. Hình thức xử lý: ' + g('ktXL').value + (T(g('ktXLGhi').value) ? ' (' + T(g('ktXLGhi').value) + ')' : '') + '.';
            } else kq += ' Không phát hiện vi phạm.';
        }
        if (T(g('ktYKien').value)) kq += ' Ý kiến chủ hộ: ' + T(g('ktYKien').value) + '.';
        g('ktKQ').value = kq;
    };
    // trả về { ngay, loai, kq, vp, xuLy, them:{loaiHinh, nguoi, nguoiXacNhan, yKien, canBoCung} } hoặc null nếu hủy
    window.moHopKiemTraCuTru = function (loaiMacDinh, ho) {
        const d = hop(), g = id => document.getElementById(id);
        HO = ho || {}; MOI = 0; d._sua = false;
        const song = (HO.thanhVien || []).map((t, i) => ({ t, i })).filter(x => !GIAM.test(T(x.t.trangThaiBienDong)));
        g('ktTenHo').textContent = ho ? '— ' + (T(ho.chuHo) || T(ho.hsct)) + (T(ho.diaChi) ? ', ' + T(ho.diaChi).replace(/,\s*[Ôô]\s?\d+\b/, '') : '') : '';
        g('ktNgay').value = homNay(); g('ktNgay').max = homNay();
        g('ktLoai').value = loaiMacDinh === 'Đột xuất' ? 'Đột xuất' : 'Định kỳ'; g('ktLyDo').value = ''; g('ktLyDo').classList.toggle('hidden', g('ktLoai').value !== 'Đột xuất');
        const lh = T(HO.loaiHinhNoiOThucTe) || T(HO.loaiHinhNoiO), lhK = LOAI_HINH.find(x => lh && lh.toLowerCase().startsWith(x.toLowerCase())) || (/trọ/i.test(lh) ? 'Nhà trọ' : /chung cư/i.test(lh) ? 'Nhà chung cư' : 'Nhà riêng');
        g('ktLH').value = lhK; g('ktSH').value = (SO_HUU.find(x => lh.includes(x)) || ''); g('ktLHKhac').value = ''; g('ktLHKhac').classList.toggle('hidden', lhK !== 'Địa điểm khác'); g('ktSH').classList.toggle('hidden', !/^Nhà (riêng|chung cư)/.test(lhK));
        g('ktDsCu').innerHTML = song.length ? song.map(({ t, i }) => `<div class="kt-cu flex flex-wrap items-center gap-1 py-0.5 border-b border-gray-800" data-i="${i}"><span class="w-48 truncate" title="${E(t.hoTen)}">${E(t.hoTen)} <span class="text-gray-500">${E(T(t.quanHe))}${T(t.ngaySinh) ? ' · ' + E(String(t.ngaySinh).slice(-4)) : ''}</span></span>
<select class="kt-ttcu ${IN} flex-1">${o(TT_CU)}</select><input class="kt-ghicu ${IN} w-full hidden" placeholder="Ghi rõ (đi đâu, từ ngày nào…)"></div>`).join('') : '<p class="text-gray-500">Hộ chưa có nhân khẩu trong dữ liệu.</p>';
        g('ktDsMoi').innerHTML = '';
        const chu = song.find(x => /chủ hộ/i.test(T(x.t.quanHe)));
        g('ktXN').innerHTML = song.map(x => `<option${x === chu ? ' selected' : ''}>${E(x.t.hoTen)}</option>`).join('') + '<option value="__khac">Người khác…</option>';
        g('ktXNKhac').value = ''; g('ktXNKhac').classList.toggle('hidden', g('ktXN').value !== '__khac');
        g('ktYKien').value = ''; g('ktXL').selectedIndex = 0; g('ktXLGhi').value = '';
        try { g('ktCung').value = localStorage.getItem('ktCungKiemTra') || ''; } catch (e) { g('ktCung').value = ''; }
        ktSoan(); d.classList.remove('hidden');
        return new Promise(res => {
            const xong = kq => { d.classList.add('hidden'); g('ktLuu').onclick = g('ktHuy').onclick = null; res(kq); };
            g('ktHuy').onclick = () => xong(null);
            g('ktLuu').onclick = () => {
                const ngayChon = g('ktNgay').value || homNay();
                if (ngayChon > homNay()) return alert('Ngày kiểm tra không được sau hôm nay.');
                const n = new Date(), p = ngayChon.split('-').map(Number), ngay = new Date(p[0], p[1] - 1, p[2], n.getHours(), n.getMinutes()).toISOString();
                let loai = g('ktLoai').value; if (loai === 'Đột xuất' && T(g('ktLyDo').value)) loai += ' — ' + T(g('ktLyDo').value);
                const nguoi = docNguoi(), vp = {};
                nguoi.forEach(x => x.vp && Object.keys(x.vp).forEach(k => vp[k] = (vp[k] || 0) + 1));
                const coVP = Object.keys(vp).length;
                let loaiHinh = g('ktLH').value === 'Địa điểm khác' && T(g('ktLHKhac').value) ? T(g('ktLHKhac').value) : g('ktLH').value;
                if (g('ktSH').value && /^Nhà (riêng|chung cư)/.test(loaiHinh)) loaiHinh += ' (' + g('ktSH').value + ')';
                const cung = T(g('ktCung').value); try { localStorage.setItem('ktCungKiemTra', cung); } catch (e) { }
                xong({ ngay, loai, kq: T(g('ktKQ').value).slice(0, 400) || 'Không phát hiện vi phạm',
                    vp: coVP ? vp : null, xuLy: coVP ? g('ktXL').value + (T(g('ktXLGhi').value) ? ' (' + T(g('ktXLGhi').value).slice(0, 120) + ')' : '') : '',
                    them: { loaiHinh, nguoi: nguoi.slice(0, 20).map(x => { const y = Object.assign({}, x); if (!y.vp) delete y.vp; if (!y.ghi) delete y.ghi; return y; }), nguoiXacNhan: tenXN(), yKien: T(g('ktYKien').value).slice(0, 200), canBoCung: cung.slice(0, 150) } });
            };
            setTimeout(() => { try { g('ktNgay').focus(); } catch (e) { } }, 50);
        });
    };
})();
