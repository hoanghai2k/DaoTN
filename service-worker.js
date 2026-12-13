// Tăng số phiên bản mỗi lần cập nhật file để máy người dùng tải bản mới
const CACHE_NAME = 'daotn-v7';

const ASSETS_TO_CACHE = [
  './',
  './index.html',
  './manifest.json',
  './assets/icon.png',
  './assets/qr-cafe.png',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-512.png',
  './icons/apple-touch-icon.png',
  './libs/jszip.min.js',
  './libs/qrcode.min.js',
  './data/chuyen-word-sang-pdf.bat',
  './data/phieu-cham/phieu-bgd-4md.pdf',
  './data/phieu-cham/phieu-tnmaker-4md.pdf',
  './data/de-mau/danh-sach.json',
  './data/de-mau/01-cau-hoi-chum.docx',
  './data/de-mau/02-tin-hoc.docx',
  './data/de-mau/03-hoa-hoc.docx',
  './data/de-mau/04-toan-hoc.docx',
  './data/de-mau/05-vat-ly.docx',
  './data/de-mau/06-sinh-hoc.docx',
  './data/de-mau/07-dia-ly.docx',
  './data/de-mau/08-lich-su.docx',
  './data/de-mau/09-giao-duc-kinh-te-phap-luat.docx',
  './data/de-mau/10-cong-nghe-nn.docx',
  './data/de-mau/11-tieng-anh.docx'
];

// Cài đặt: lưu từng file vào cache (1 file lỗi không làm hỏng cả đợt)
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) =>
      Promise.all(
        ASSETS_TO_CACHE.map((url) =>
          cache.add(url).catch((err) => console.warn('Không cache được', url, err))
        )
      )
    )
  );
  self.skipWaiting();
});

// Kích hoạt: xóa cache cũ
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((names) =>
      Promise.all(names.filter((n) => n !== CACHE_NAME).map((n) => caches.delete(n)))
    )
  );
  self.clients.claim();
});

// Lấy dữ liệu:
// - Trang HTML: ưu tiên mạng (luôn nhận bản mới), mất mạng thì dùng cache
// - File khác (thư viện, icon, đề mẫu...): ưu tiên cache cho nhanh
self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET' || new URL(req.url).origin !== self.location.origin) return;

  if (req.mode === 'navigate') {
    event.respondWith(
      fetch(req)
        .then((res) => {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((c) => c.put('./index.html', copy));
          return res;
        })
        .catch(() => caches.match('./index.html').then((r) => r || caches.match('./')))
    );
    return;
  }

  event.respondWith(
    caches.match(req, { ignoreSearch: true }).then((cached) => {
      if (cached) return cached;
      return fetch(req).then((res) => {
        if (res && res.ok) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((c) => c.put(req, copy));
        }
        return res;
      });
    })
  );
});
