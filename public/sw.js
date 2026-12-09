/* Service worker de la invitación: funciona con poca señal en la quinta.
   La página siempre se pide primero a internet (así los cambios llegan al toque)
   y, si no hay señal, se muestra la última versión guardada. */
const VERSION = "cyr-v4";
const BASICOS = ["/", "/index.html", "/manifest.webmanifest", "/icono-cr-192.png", "/icono-cr-512.png", "/fechas.ics"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(BASICOS)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  // Respuestas de la planilla: internet primero, guardadas por si no hay señal (perfil, mesa, firmas…)
  if (url.hostname === "script.google.com" || url.hostname === "script.googleusercontent.com") {
    e.respondWith(fetch(req).then(r => { const c = r.clone(); caches.open(VERSION).then(x => x.put(req, c)); return r; }).catch(() => caches.match(req)));
    return;
  }
  if (url.origin !== location.origin && !/fonts\.(googleapis|gstatic)\.com$/.test(url.hostname)) return;
  if (req.mode === "navigate") {
    e.respondWith(fetch(req).then(r => { const c = r.clone(); caches.open(VERSION).then(x => x.put("/", c)); return r; })
      .catch(() => caches.match("/").then(r => r || caches.match("/index.html"))));
    return;
  }
  // Imágenes, tipografías y archivos: lo guardado primero, y se actualiza por detrás
  e.respondWith(caches.match(req).then(guardado => {
    const red = fetch(req).then(r => { if (r.ok || r.type === "opaque") { const c = r.clone(); caches.open(VERSION).then(x => x.put(req, c)); } return r; }).catch(() => guardado);
    return guardado || red;
  }));
});
