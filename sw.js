// Service worker: ทำให้ติดตั้งแอปได้ และเปิดหน้าแอปได้แม้สัญญาณอ่อน
// ข้อมูลการวัดโหลดจาก Google ทุกครั้ง · จุดที่ยังไม่ได้ส่งเก็บในเครื่อง (IndexedDB) จนกว่าจะส่งสำเร็จ
// เมื่อแก้ไฟล์แอป ให้เปลี่ยนเลขเวอร์ชันด้านล่าง ให้ตรงกับ APP_VER ใน index.html
// และเลข ?v= ของไฟล์ iri/*.js และ rl/report.js ทั้งในรายการนี้ ใน iri/index.html และใน index.html
const VERSION = "roadcheck-v13";
const SHELL = ["./", "index.html", "config.js", "iri/index.html", "iri/calc.js?v=13", "iri/report.js?v=13", "iri/mdb.js?v=13", "rl/report.js?v=13", "manifest.webmanifest",
  "icons/logo.png", "icons/icon-192.png", "icons/icon-512.png", "icons/icon-maskable-512.png", "icons/apple-touch-icon.png"];
const CDN = ["fonts.googleapis.com", "fonts.gstatic.com", "cdnjs.cloudflare.com", "cdn.jsdelivr.net"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(SHELL.map(u => new Request(u, {cache: "reload"})))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k.startsWith("roadcheck-") && k !== VERSION).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;                 // คำขอบันทึก/อ่านค่า (POST) ไปที่ Google โดยตรงเสมอ
  const url = new URL(req.url);
  if (url.origin === location.origin) {
    e.respondWith((async () => {
      const net = fetch(req.url, {cache: "no-cache", credentials: "same-origin"}).then(res => {
        if (res.ok) { const copy = res.clone(); caches.open(VERSION).then(c => c.put(req, copy)); }
        return res;
      });
      const cached = await caches.match(req);
      if (!cached) return net.catch(() => caches.match("index.html"));
      if (req.mode !== "navigate") { e.waitUntil(net.catch(() => {})); return cached; }
      // หน้าแอป: โหลดใหม่จากเว็บก่อน ถ้ารอเกิน 3 วินาทีหรือไม่มีสัญญาณ ใช้ฉบับที่เก็บไว้
      const slow = new Promise(r => setTimeout(() => r(null), 3000));
      return (await Promise.race([net.catch(() => null), slow])) || cached;
    })());
  } else if (CDN.includes(url.hostname)) {
    e.respondWith(caches.match(req).then(r => r || fetch(req).then(res => {
      if (res.ok || res.type === "opaque") { const copy = res.clone(); caches.open(VERSION).then(c => c.put(req, copy)); }
      return res;
    })));
  }
});
