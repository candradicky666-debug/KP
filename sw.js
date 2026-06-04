// ============================================================
// Ngampas Kerupuk — Service Worker
// Cache-first for static/CDN, network-first for Google APIs,
// stale-while-revalidate for app shell, full offline support.
// ============================================================

const CACHE_NAME = 'ngampas-kerupuk-v1';

// Resources to pre-cache on install
const PRECACHE_URLS = [
  './',
  './index.html',
  './manifest.json',
  'https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap',
  'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js'
];

// ── Install: pre-cache app shell & critical assets ──────────
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      return cache.addAll(PRECACHE_URLS);
    })
  );
  // Activate immediately — don't wait for old tabs to close
  self.skipWaiting();
});

// ── Activate: clean up old caches ───────────────────────────
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((cacheNames) => {
      return Promise.all(
        cacheNames
          .filter((name) => name !== CACHE_NAME)
          .map((name) => caches.delete(name))
      );
    })
  );
  // Take control of all open clients immediately
  self.clients.claim();
});

// ── Fetch: routing strategy ─────────────────────────────────
self.addEventListener('fetch', (event) => {
  const url = new URL(event.request.url);

  // 1️⃣ Network-first for Google API calls (auth, Sheets, Drive, etc.)
  if (
    url.hostname === 'accounts.google.com' ||
    url.hostname.endsWith('.googleapis.com') ||
    url.hostname === 'googleapis.com'
  ) {
    event.respondWith(networkFirst(event.request));
    return;
  }

  // 2️⃣ Cache-first for Google Fonts CSS, font files, and CDN assets
  if (
    url.hostname === 'fonts.googleapis.com' ||
    url.hostname === 'fonts.gstatic.com' ||
    url.hostname === 'cdnjs.cloudflare.com'
  ) {
    event.respondWith(cacheFirst(event.request));
    return;
  }

  // 3️⃣ Stale-while-revalidate for the app itself (same-origin)
  event.respondWith(staleWhileRevalidate(event.request));
});

// ── Strategy: Cache-first ───────────────────────────────────
// Best for versioned / immutable assets (fonts, CDN libs).
async function cacheFirst(request) {
  const cached = await caches.match(request);
  if (cached) return cached;

  try {
    const networkResponse = await fetch(request);
    if (networkResponse.ok) {
      const cache = await caches.open(CACHE_NAME);
      cache.put(request, networkResponse.clone());
    }
    return networkResponse;
  } catch {
    return offlineFallback();
  }
}

// ── Strategy: Network-first ─────────────────────────────────
// Best for dynamic / auth-dependent requests (Google APIs).
async function networkFirst(request) {
  try {
    const networkResponse = await fetch(request);
    if (networkResponse.ok) {
      const cache = await caches.open(CACHE_NAME);
      cache.put(request, networkResponse.clone());
    }
    return networkResponse;
  } catch {
    const cached = await caches.match(request);
    return cached || offlineFallback();
  }
}

// ── Strategy: Stale-while-revalidate ────────────────────────
// Serve cached version instantly, update cache in background.
async function staleWhileRevalidate(request) {
  const cache = await caches.open(CACHE_NAME);
  const cached = await cache.match(request);

  const fetchPromise = fetch(request)
    .then((networkResponse) => {
      if (networkResponse.ok) {
        cache.put(request, networkResponse.clone());
      }
      return networkResponse;
    })
    .catch(() => null);

  // Return cached immediately if available, else wait for network
  return cached || (await fetchPromise) || offlineFallback();
}

// ── Offline fallback ────────────────────────────────────────
function offlineFallback() {
  return new Response(
    `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>Offline — Ngampas Kerupuk</title>
  <style>
    *{margin:0;padding:0;box-sizing:border-box}
    body{font-family:'Inter',system-ui,sans-serif;background:#0f172a;color:#e2e8f0;
         display:flex;align-items:center;justify-content:center;min-height:100vh;
         text-align:center;padding:2rem}
    .container{max-width:360px}
    .icon{font-size:4rem;margin-bottom:1rem}
    h1{font-size:1.25rem;font-weight:700;margin-bottom:.5rem;color:#60a5fa}
    p{font-size:.875rem;line-height:1.6;color:#94a3b8}
    button{margin-top:1.5rem;padding:.75rem 1.5rem;border:none;border-radius:.5rem;
           background:#1769e0;color:#fff;font-weight:600;font-size:.875rem;
           cursor:pointer;transition:background .2s}
    button:hover{background:#1e40af}
  </style>
</head>
<body>
  <div class="container">
    <div class="icon">📡</div>
    <h1>Tidak Ada Koneksi Internet</h1>
    <p>Perangkat Anda sedang offline. Beberapa fitur mungkin tidak tersedia. Silakan periksa koneksi internet Anda.</p>
    <button onclick="location.reload()">Coba Lagi</button>
  </div>
</body>
</html>`,
    {
      status: 503,
      statusText: 'Service Unavailable',
      headers: {
        'Content-Type': 'text/html; charset=utf-8',
        'Cache-Control': 'no-store'
      }
    }
  );
}
