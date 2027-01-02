
// ===== Trạng thái đồng bộ & đối chiếu số liệu với máy chủ (v2026.12.42) =====
// Khi máy chủ chưa phản hồi (mạng yếu, HẾT HẠN MỨC ĐỌC trong ngày), phần mềm chỉ hiện được dữ liệu còn lưu trên máy →
// số hộ, nhân khẩu có thể THẤP HƠN thực tế. Biểu tượng góc dưới cho biết số liệu đang hiện đã khớp máy chủ hay chưa.
(function () {
    const E = s => (typeof escHtml === 'function' ? escHtml(s) : String(s == null ? '' : s));
    const GOC = 'no-print fixed bottom-2 left-2 z-[60] text-[11px] px-2 py-1 rounded-full shadow border';
    let tt = { daDongBo: false, cho: false, luc: null, lanDau: Date.now() };
    function badge() {
        let b = document.getElementById('dbBadge');
        if (!b) {
            b = document.createElement('button'); b.id = 'dbBadge'; b.type = 'button';
            b.onclick = () => window.dbDoiChieuMayChu(); document.body.appendChild(b);
        }
        return b;
    }
    function ve() {
        const b = badge();
        if (tt.daDongBo) { b.textContent = '☁️ Đã đồng bộ máy chủ' + (tt.cho ? ' · đang ghi…' : ''); b.className = GOC + ' bg-emerald-900/90 text-emerald-200 border-emerald-700'; b.title = 'Số liệu đang hiện khớp với máy chủ lúc ' + (tt.luc ? tt.luc.toLocaleTimeString('vi-VN') : '') + '. Bấm để đối chiếu.'; }
        else { const lau = Date.now() - tt.lanDau > 20000; b.textContent = lau ? '⚠️ Chưa đồng bộ — số liệu có thể THIẾU' : '⏳ Đang đồng bộ với máy chủ…'; b.className = GOC + (lau ? ' bg-rose-900/90 text-rose-100 border-rose-600' : ' bg-amber-900/90 text-amber-100 border-amber-700'); b.title = 'Đang hiện dữ liệu lưu trên máy. Nếu kéo dài: mạng yếu hoặc máy chủ đã hết hạn mức đọc trong ngày (đặt lại lúc 15:00). Bấm để xem.'; }
        ['statHoGiaDinh', 'statNhanKhau'].forEach(id => { const el = document.getElementById(id); if (el) el.style.opacity = tt.daDongBo ? '' : '0.55'; });
    }
    setInterval(() => { if (!tt.daDongBo) ve(); }, 10000);
    window.dbTrangThaiDongBo = function (snap) {
        try { tt.daDongBo = !snap.metadata.fromCache; tt.cho = !!snap.metadata.hasPendingWrites; if (tt.daDongBo) tt.luc = new Date(); ve(); } catch (e) { }
    };
    window.dbBatDauNghe = function () { tt = { daDongBo: false, cho: false, luc: null, lanDau: Date.now() }; ve(); };
    // Đối chiếu: số hộ đang hiện ↔ số hộ trên máy chủ (đếm gộp, ~1 lượt đọc / 1.000 hộ) + nhật ký xóa/nhập gần đây
    window.dbDoiChieuMayChu = async function () {
        let d = document.getElementById('dbModal'); if (d) d.remove();
        d = document.createElement('div'); d.id = 'dbModal'; d.className = 'fixed inset-0 bg-black/85 flex items-center justify-center p-3 z-[80]';
        const hoHien = (typeof danhSachHoGiaDinh !== 'undefined' ? danhSachHoGiaDinh : []), nkHien = hoHien.reduce((a, h) => a + ((h.thanhVien || []).length), 0);
        d.innerHTML = `<div class="glass-card w-full max-w-lg rounded-xl shadow-2xl p-4 text-sm max-h-[90vh] overflow-y-auto">
<div class="flex justify-between items-center border-b border-gray-700 pb-2 mb-2"><h3 class="font-bold text-amber-400">🔢 Đối chiếu số liệu với máy chủ</h3><button onclick="document.getElementById('dbModal').remove()" class="text-gray-300 hover:text-white font-bold text-xl">&times;</button></div>
<p>Trạng thái: <b>${tt.daDongBo ? '☁️ đã đồng bộ' : '⚠️ CHƯA đồng bộ — đang hiện dữ liệu lưu trên máy'}</b></p>
<p>Đang hiện: <b>${hoHien.length}</b> hộ, <b>${nkHien}</b> nhân khẩu (tính cả người đã chuyển đi/chết chưa xóa) — ${E(khuVucHienTai)}.</p>
<p id="dbMayChu" class="mt-1 text-gray-300">⏳ Đang đếm trên máy chủ…</p>
<div id="dbNhatKy" class="mt-3 text-xs"></div>
<div class="mt-3 text-[12px] text-gray-400 bg-gray-900/60 rounded p-2 space-y-1">
<p>• Số hộ trên máy chủ ≈ số đang hiện, nhưng hộ/nhân khẩu “giảm”: kiểm tra nhật ký bên dưới (xóa dữ liệu, hoàn tác lần nhập, xóa hộ, chuyển giao địa bàn), hoặc do nhập lại đã <b>gộp hộ trùng</b> (đúng — số hộ giảm vì bớt trùng).</p>
<p>• Máy chủ nhiều hơn số đang hiện: phần mềm chưa tải đủ (mạng/hết hạn mức đọc) — đợi đồng bộ hoặc sau 15:00, đóng các tab, mở lại 1 lần.</p>
<p>• Hạn mức miễn phí mỗi ngày: 50.000 lượt đọc, 20.000 lượt ghi, 20.000 lượt xóa. Nhập file lớn có thể chạm hạn mức ghi → phần còn lại chưa lên máy chủ: nhập lại file đó sau 15:00 (tự khớp, không trùng).</p></div></div>`;
        document.body.appendChild(d);
        const mc = d.querySelector('#dbMayChu');
        try {
            let q = dbFirestore.collection('households').where('phuong', '==', khuVucHienTai);
            if (typeof apDungPhamViCSKV === 'function') q = apDungPhamViCSKV(q);
            let so;
            if (typeof q.count === 'function') so = (await q.count().get()).data().count;
            else {   // thư viện bản compat chưa có đếm gộp → tải danh sách từ máy chủ (tốn số lượt đọc ≈ số hộ)
                mc.innerHTML = `<button id="dbDem" class="bg-amber-700 hover:bg-amber-600 px-3 py-1 rounded">Đếm trên máy chủ (tốn khoảng ${hoHien.length || 'vài nghìn'} lượt đọc)</button>`;
                await new Promise(r => d.querySelector('#dbDem').onclick = r); mc.textContent = '⏳ Đang đếm trên máy chủ…';
                so = (await q.get({ source: 'server' })).size;
            }
            const lech = so - hoHien.length;
            mc.innerHTML = `Trên máy chủ (cùng phạm vi): <b>${so}</b> hộ. ` + (lech === 0 ? '<span class="text-emerald-300">✅ Khớp với số đang hiện.</span>' : lech > 0 ? `<span class="text-rose-300">⚠️ Đang hiện THIẾU ${lech} hộ — phần mềm chưa tải đủ.</span>` : `<span class="text-amber-300">Đang hiện nhiều hơn ${-lech} hộ (có hộ vừa ghi trên máy này chưa lên máy chủ, hoặc vừa bị xóa ở máy khác).</span>`);
        } catch (e) { mc.innerHTML = '<span class="text-rose-300">Không đếm được trên máy chủ: ' + E((e && (e.code || e.message)) || e) + (String(e && e.code).includes('resource-exhausted') ? ' — <b>máy chủ đã HẾT HẠN MỨC trong ngày</b>, đặt lại lúc 15:00.' : '') + '</span>'; }
        const nk = d.querySelector('#dbNhatKy');
        if (!currentUser || !['admin', 'chi_huy'].includes(currentUser.role)) { nk.innerHTML = '<span class="text-gray-500">Nhật ký xóa/nhập: chỉ Admin, Chỉ huy xem được.</span>'; return; }
        try {
            const sn = await dbFirestore.collection('activity_log').orderBy('thoiGian', 'desc').limit(300).get();
            const ds = sn.docs.map(x => x.data()).filter(x => x.phuong === khuVucHienTai && /xóa|hoàn tác|nhập excel|chuyển giao|khôi phục|gộp/i.test(x.hanhDong || ''));
            nk.innerHTML = '<div class="font-semibold text-amber-300 mb-1">Xóa / nhập / hoàn tác gần đây</div>' + (ds.length ? ds.slice(0, 40).map(x => `<div class="border-b border-gray-800 py-0.5"><span class="text-gray-500">${x.thoiGian && x.thoiGian.toDate ? E(x.thoiGian.toDate().toLocaleString('vi-VN')) : ''}</span> · <b>${E(x.email)}</b> · ${E(x.hanhDong)}${x.chiTiet ? ' — ' + E(String(x.chiTiet).slice(0, 160)) : ''}</div>`).join('') : '<span class="text-gray-500">Không có trong 300 dòng nhật ký gần nhất.</span>');
        } catch (e) { nk.innerHTML = '<span class="text-gray-500">Không đọc được nhật ký: ' + E(e.code || e.message) + '</span>'; }
    };
})();
