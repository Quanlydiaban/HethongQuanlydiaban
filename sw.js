// Service worker — Hệ thống Quản lý địa bàn CSKV (v2026.12.46)
// CHỈ lưu đệm FILE GIAO DIỆN cùng nguồn (trang, app/, lib/, biểu tượng) để mở được khi mạng chập chờn.
// KHÔNG BAO GIỜ lưu phản hồi của máy chủ dữ liệu (Firestore, Google) — bản cũ lưu mọi yêu cầu GET, kể cả dữ liệu công dân.
const CACHE = 'qldb-giaodien-2026.12.47';
self.addEventListener('install', e => { self.skipWaiting(); });
self.addEventListener('activate', e => {
    e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
function laFileGiaoDien(url) {
    if (url.origin !== self.location.origin) return false;
    const p = url.pathname;
    return /\/(app|lib)\//.test(p) || /\.(html|png|json|css|js)$/.test(p) || p.endsWith('/');
}
self.addEventListener('fetch', e => {
    const req = e.request;
    if (req.method !== 'GET') return;
    const url = new URL(req.url);
    if (!laFileGiaoDien(url) || url.pathname.endsWith('/sw.js')) return;   // để trình duyệt tự xử lý, không lưu
    e.respondWith(fetch(req).then(res => {
        if (res && res.ok && res.type === 'basic') { const c = res.clone(); caches.open(CACHE).then(ca => ca.put(req, c)); }
        return res;
    }).catch(() => caches.match(req).then(r => r || Response.error())));
});
