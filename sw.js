// Service worker KPI Gudang: aplikasi bisa dibuka tanpa internet setelah pertama kali dimuat.
// Kalau ganti isi file ini, naikkan nomor versi (v4 -> v5) supaya cache lama dibuang.
const CACHE = 'kpi-gudang-v4';
const CORE = ['./', 'index.html', 'manifest.json', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png'];
const LIB = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';

self.addEventListener('install', e => {
  e.waitUntil((async () => {
    const c = await caches.open(CACHE);
    await c.addAll(CORE.map(u => new Request(u, { cache: 'reload' })));
    await c.add(new Request(LIB, { mode: 'cors' })).catch(() => {});
    self.skipWaiting();
  })());
});

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    for (const k of await caches.keys()) if (k !== CACHE) await caches.delete(k);
    await self.clients.claim();
  })());
});

self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  const ok = url.origin === location.origin || req.url === LIB || /fonts\.(googleapis|gstatic)\.com$/.test(url.hostname);
  if (!ok) return;                     // server Google Apps Script tidak pernah di-cache
  e.respondWith((async () => {
    const c = await caches.open(CACHE);
    // Halaman utama: ambil versi terbaru dulu (update GitHub langsung kepakai), pakai cache kalau offline
    if (req.mode === 'navigate') {
      try { const r = await fetch(req); if (r.ok) c.put('index.html', r.clone()); return r; }
      catch (err) { return (await c.match('index.html')) || (await c.match('./')) || Response.error(); }
    }
    const hit = await c.match(req, { ignoreSearch: true });
    const net = fetch(req).then(r => { if (r && (r.ok || r.type === 'opaque')) c.put(req, r.clone()).catch(() => {}); return r; }).catch(() => null);
    if (hit) { e.waitUntil(net); return hit; }
    return (await net) || Response.error();
  })());
});
