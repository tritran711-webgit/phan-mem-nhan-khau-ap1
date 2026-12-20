/**
 * Service Worker cho PWA Nhân Khẩu Ấp 1
 * QUY TẮC BẢO MẬT (Lớp 7):
 * - Chỉ lưu đệm (cache) khung giao diện tĩnh (HTML, CSS, JS, Logo) để mở App nhanh.
 * - TUYỆT ĐỐI KHÔNG lưu đệm bất kỳ dữ liệu API / danh sách nhân khẩu / CCCD nào.
 */
const SHELL_CACHE = "nk-ap1-shell-v12";
const STATIC_SHELL_ASSETS = [
  "./",
  "./index.html",
  "./manifest.webmanifest",
  "./vendor/xlsx.full.min.js",
  "./css/theme.css",
  "./js/utils.js",
  "./js/crypto.js",
  "./js/report-engine.js",
  "./js/excel-io.js",
  "./js/phieu-engine.js",
  "./js/meeting-engine.js",
  "./js/form-print.js",
  "./js/cloud-config.js",
  "./js/cloud-sync.js",
  "./js/mock-data.js",
  "./js/app.js",
  "./icons/icon-192.png",
  "./icons/icon-512.png",
  "./icons/apple-touch-icon.png",
  "./icons/favicon-32.png"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(SHELL_CACHE).then((cache) => cache.addAll(STATIC_SHELL_ASSETS))
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== SHELL_CACHE).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;

  const url = new URL(req.url);
  // Không bao giờ cache request dữ liệu API / Supabase / file Excel
  if (
    url.origin !== self.location.origin ||
    url.pathname.includes("/rest/v1/") ||
    url.pathname.includes("/auth/v1/") ||
    url.pathname.endsWith(".xlsx") ||
    url.pathname.endsWith(".nkenc")
  ) {
    return;
  }

  event.respondWith(
    fetch(req)
      .then((res) => {
        if (res && res.status === 200) {
          const clone = res.clone();
          caches.open(SHELL_CACHE).then((cache) => cache.put(req, clone));
        }
        return res;
      })
      .catch(() => caches.match(req))
  );
});
