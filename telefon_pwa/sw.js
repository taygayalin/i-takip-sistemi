// Basit service worker: uygulama kabuğunu çevrimdışı açılabilir yapar.
// Firestore verisi için ayrıca Firestore'un kendi çevrimdışı önbelleği kullanılır.
const SURUM = "komisyon-v1";
const KABUK = ["./", "./index.html", "./firebase-config.js", "./manifest.webmanifest",
               "./icon-192.png", "./icon-512.png", "./apple-touch-icon.png"];

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(SURUM).then((c) => c.addAll(KABUK)).then(() => self.skipWaiting()));
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys().then((anahtarlar) => Promise.all(anahtarlar.filter((k) => k !== SURUM).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  const ayniKaynak = url.origin === self.location.origin;
  const firebaseSdk = url.hostname === "www.gstatic.com" && url.pathname.includes("/firebasejs/");
  if (!ayniKaynak && !firebaseSdk) return;           // Firestore / Auth istekleri doğrudan ağa gider

  if (firebaseSdk) {                                 // SDK dosyaları: önbellek öncelikli
    e.respondWith(caches.match(req).then((hit) => hit || fetch(req).then((res) => {
      const kopya = res.clone(); caches.open(SURUM).then((c) => c.put(req, kopya)); return res;
    })));
    return;
  }
  e.respondWith(                                     // kendi dosyalarımız: ağ öncelikli, olmazsa önbellek
    fetch(req).then((res) => {
      const kopya = res.clone(); caches.open(SURUM).then((c) => c.put(req, kopya)); return res;
    }).catch(() => caches.match(req).then((hit) => hit || caches.match("./index.html")))
  );
});

self.addEventListener("notificationclick", (e) => {
  e.notification.close();
  e.waitUntil(self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((list) => {
    for (const c of list) { if ("focus" in c) return c.focus(); }
    return self.clients.openWindow("./index.html");
  }));
});
