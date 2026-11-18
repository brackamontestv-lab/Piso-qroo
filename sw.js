// Permite abrir la app sin señal y recibe los recordatorios.
// Cambia VERSION cada vez que actualices index.html.
const VERSION = "piso-v2";
const ARCHIVOS = ["./", "index.html", "manifest.json", "icon-192.png", "icon-512.png"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(ARCHIVOS)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const url = new URL(e.request.url);
  if (url.origin !== location.origin || e.request.method !== "GET") return;   // no tocar la API ni Firebase
  e.respondWith(
    fetch(e.request).then(r => { const copia = r.clone(); caches.open(VERSION).then(c => c.put(e.request, copia)); return r; })
      .catch(() => caches.match(e.request).then(r => r || caches.match("index.html")))
  );
});

/* ---------- Recordatorios (push de Firebase Cloud Messaging) ---------- */
self.addEventListener("push", e => {
  let d = {};
  try { const j = e.data ? e.data.json() : {}; d = j.data || j.notification || j; } catch (err) { d = { body: e.data ? e.data.text() : "" }; }
  e.waitUntil((async () => {
    // Si la app está abierta en pantalla, ella misma muestra el aviso
    const abiertas = await clients.matchAll({ type: "window", includeUncontrolled: true });
    const visibles = abiertas.filter(c => c.visibilityState === "visible");
    if (visibles.length) { visibles.forEach(c => c.postMessage({ tipo: "recordatorio", title: d.title, body: d.body })); return; }
    await self.registration.showNotification(d.title || "Inventario de Piso", {
      body: d.body || "Falta capturar tu reporte del viernes.",
      icon: "icon-192.png", badge: "icon-192.png", tag: "recordatorio-piso", renotify: true,
      requireInteraction: true, data: { url: self.registration.scope }
    });
  })());
});
self.addEventListener("notificationclick", e => {
  e.notification.close();
  e.waitUntil(clients.matchAll({ type: "window", includeUncontrolled: true }).then(cs => {
    const c = cs.find(x => x.url.startsWith(self.registration.scope));
    return c ? c.focus() : clients.openWindow(self.registration.scope);
  }));
});
