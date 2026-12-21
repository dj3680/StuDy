/* StuDy service worker — offline shell + installability + OneSignal push.
   The OneSignal worker code is merged into this worker (importScripts at
   the top) so ONE service worker serves both offline caching and push. */
try{ importScripts("https://cdn.onesignal.com/sdks/web/v16/OneSignalSDK.sw.js"); }catch(e){}
const CACHE = "study-v2-167";
const CORE = ["./", "./index.html", "./questions.js", "./questions4.js", "./questions5.js", "./questions6.js", "./questions7.js", "./questions8.js", "./questions9.js", "./bank-ca.js", "./bank-g2gk.js", "./specialset.js", "./manifest.webmanifest"];
/* Activate fast (2026-12-14): installation must not wait for the ~10MB
   question-bank precache — that delayed the install prompt on phones.
   Only the manifest blocks activation; the full shell + banks precache
   in the background, and the fetch handler runtime-caches anything the
   installed app loads, so offline use is unchanged. */
self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.add("./manifest.webmanifest")).catch(()=>{}).then(()=>self.skipWaiting()));
  caches.open(CACHE).then(c => Promise.allSettled(CORE.map(u => c.add(u)))).catch(()=>{});
});
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k=>k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim())); });
self.addEventListener("fetch", e => {
  if (e.request.method !== "GET") return;
  e.respondWith(fetch(e.request).then(r => { const cp = r.clone(); caches.open(CACHE).then(c=>c.put(e.request, cp)); return r; })
    .catch(() => caches.match(e.request)));
});
/* Push display is handled by the OneSignal worker code imported above. */
