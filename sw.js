// 기술이전 추정 웹앱 오프라인 캐시: 페이지는 네트워크 우선(최신판), 실패 시 캐시
const C = "lo-v6";
const CORE = ["./", "./index.html", "./manifest.webmanifest", "./engine/rnpv_data.js", "./engine/rnpv_engine.js", "./data/deals.js", "./data/bench.js", "./lib/multi.js", "./lib/lo_calc.js", "./lib/lit_select.js", "./lib/xlsx_core.js", "./lib/rnpv_xlsx.js", "./lib/lo_xlsx.js", "./lib/wizard.js", "./lib/nl.js", "./icons/icon-192.png", "./icons/icon-512.png", "./icons/maskable-512.png", "./icons/apple-touch-icon.png"];
self.addEventListener("install", (e) => { e.waitUntil(caches.open(C).then((c) => c.addAll(CORE)).then(() => self.skipWaiting())); });
self.addEventListener("activate", (e) => { e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== C).map((k) => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener("fetch", (e) => {
  const r = e.request; if (r.method !== "GET") return;
  const u = new URL(r.url);
  if (u.origin === location.origin) {
    e.respondWith(fetch(r).then((res) => { const cp = res.clone(); caches.open(C).then((c) => c.put(r, cp)); return res; }).catch(() => caches.match(r).then((m) => m || caches.match("./index.html"))));
  } else if (u.hostname.endsWith("fonts.googleapis.com") || u.hostname.endsWith("fonts.gstatic.com")) {
    e.respondWith(caches.match(r).then((m) => m || fetch(r).then((res) => { const cp = res.clone(); caches.open(C).then((c) => c.put(r, cp)); return res; })));
  }
});
