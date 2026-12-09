/*
 * Factory OS: keeps the app's own files on the device, so it opens fast on a weak connection and opens at all without one.
 * The factory's data never passes through here: it is sent straight to the data service.
 */
const CACHE = "fos-875adda8af27";
const FILES = ["./", "index.html", "manifest.webmanifest", "qr.js", "icon-192.png", "icon-512.png", "icon-maskable.png", "apple-touch-icon.png"];

// The site's own cache may hand out a copy that is up to ten minutes old. An address that changes each time gets today's file.
const past = (url) => { const u = new URL(url, self.location.href); u.searchParams.set("_", Date.now().toString(36)); return u.href; };

self.addEventListener("install", (e) => {
  e.waitUntil(caches.open(CACHE).then((c) => Promise.all(FILES.map((f) => fetch(past(f), { cache: "no-store" }).then((res) => {
    if (!res.ok) throw new Error("not saved: " + f);
    return c.put(f, res);
  })))).then(() => self.skipWaiting()));
});

self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k.startsWith("fos-") && k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});

function fresh(req, ms) {
  return new Promise((resolve, reject) => {
    const t = setTimeout(() => reject(new Error("slow")), ms);
    fetch(req, { cache: "no-store" }).then((res) => { clearTimeout(t); resolve(res); }, (err) => { clearTimeout(t); reject(err); });
  });
}

self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const u = new URL(req.url);
  if (u.origin === self.location.origin) {
    if (u.pathname.endsWith("/version.json")) return;   // which version is current: always asked from the site, never kept here
    if (req.mode === "navigate" || u.pathname.endsWith("/") || u.pathname.endsWith("/index.html")) {
      // The newest app when the network answers in time, the saved copy when it does not.
      e.respondWith(fresh(past(req.url), 4000).then((res) => {
        if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put("index.html", copy)); }
        return res.redirected ? new Response(res.body, { status: res.status, statusText: res.statusText, headers: res.headers }) : res;
      }).catch(() => caches.match("index.html").then((hit) => hit || fetch(req))));
      return;
    }
    e.respondWith(caches.match(req, { ignoreSearch: true }).then((hit) => hit || fetch(req).then((res) => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(req, copy)); }
      return res;
    })));
    return;
  }
  if (u.hostname === "fonts.googleapis.com" || u.hostname === "fonts.gstatic.com") {
    e.respondWith(caches.match(req).then((hit) => hit || fetch(req).then((res) => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(req, copy)); }
      return res;
    })));
  }
});
