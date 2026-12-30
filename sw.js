// ═══════════════════════════════════════════════════════════
//  Service Worker — ניהול תיקים ר.ר שמאות
//  אסטרטגיה: Cache-First לקבצים סטטיים, Network-First לשאר
// ═══════════════════════════════════════════════════════════

const CACHE_NAME = 'rr-v211';

// קבצים שיישמרו בcache בעת ההתקנה
const STATIC_ASSETS = [
  '/rrr/',
  '/rrr/index.html',
  '/rrr/Logo_smol.png',
  '/rrr/Logo_smol_512.png',
  '/rrr/Logo.png',
  '/rrr/manifest.json',
];

// ספריות חיצוניות (React/Babel/פונטים) — נשמרות בcache כדי שהאפליקציה תיטען גם ללא אינטרנט
const CDN_ORIGINS = [
  'cdnjs.cloudflare.com',
  'fonts.googleapis.com',
  'fonts.gstatic.com',
  'unpkg.com',
];

// דומיינים שתמיד יעברו ברשת (Google APIs)
const NETWORK_ONLY_ORIGINS = [
  'googleapis.com',
  'accounts.google.com',
  'script.google.com',
  'drive.google.com',
];

// ─── התקנה: שמור קבצים סטטיים ───────────────────────────
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) =>
      // כל קובץ בנפרד — קובץ חסר לא ישבור את כל ההתקנה
      Promise.all(STATIC_ASSETS.map((u) => cache.add(u).catch(() => {})))
    )
  );
  self.skipWaiting();
});

// ─── הפעלה: מחק caches ישנים ─────────────────────────────
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      )
    )
  );
  self.clients.claim();
});

// ─── בקשות: Network-First לAPI, Cache-First לסטטי ────────
self.addEventListener('fetch', (event) => {
  const url = new URL(event.request.url);

  // ספריות CDN — Cache-First (חיוני לטעינה ללא אינטרנט)
  if (CDN_ORIGINS.some((o) => url.hostname.includes(o))) {
    event.respondWith(
      caches.match(event.request).then((cached) =>
        cached ||
        fetch(event.request).then((response) => {
          // opaque (status 0) נשמר גם הוא — סקריפטים חוצי-דומיין
          if (response && (response.ok || response.type === 'opaque')) {
            const clone = response.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
          }
          return response;
        })
      )
    );
    return;
  }

  // בקשות לGoogle APIs — תמיד ברשת, לא נגע בהן
  const isNetworkOnly = NETWORK_ONLY_ORIGINS.some((origin) =>
    url.hostname.includes(origin)
  );
  if (isNetworkOnly) return;

  // ─── מעטפת האפליקציה (index.html / ניווט) — NETWORK-FIRST ───
  // כשיש רשת: תמיד מושכים את הגרסה העדכנית מהשרת (וכך כל רענון מעדכן מיד).
  // במצב אופליין: fallback לעותק השמור ב-cache.
  const isAppShell =
    url.origin === self.location.origin &&
    (event.request.mode === 'navigate' ||
      url.pathname === '/rrr/' ||
      url.pathname === '/rrr' ||
      url.pathname.endsWith('/index.html'));

  if (isAppShell) {
    event.respondWith(
      fetch(event.request)
        .then((response) => {
          if (response && response.ok) {
            const clone = response.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put('/rrr/index.html', clone));
          }
          return response;
        })
        .catch(() =>
          caches.match('/rrr/index.html').then((c) => c || caches.match(event.request))
        )
    );
    return;
  }

  // שאר הקבצים הסטטיים (לוגואים, manifest) — Cache-First
  const isStatic =
    url.origin === self.location.origin &&
    (url.pathname.endsWith('.png') ||
      url.pathname.endsWith('.css') ||
      url.pathname.endsWith('/manifest.json'));

  if (isStatic) {
    event.respondWith(
      caches.match(event.request).then((cached) => {
        return cached || fetch(event.request).then((response) => {
          if (response.ok) {
            const clone = response.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
          }
          return response;
        });
      })
    );
    return;
  }

  // כל השאר — Network-First עם fallback לcache
  event.respondWith(
    fetch(event.request)
      .then((response) => {
        if (response.ok) {
          const clone = response.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(event.request, clone));
        }
        return response;
      })
      .catch(() => caches.match(event.request))
  );
});
