// Riceve le notifiche della tessera fedeltà di Laura e le mostra sul telefono.
// Non salva pagine in memoria: il sito si carica sempre aggiornato.
self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", e => e.waitUntil(self.clients.claim()));

self.addEventListener("push", e => {
  let d = {};
  try { d = e.data ? e.data.json() : {}; } catch { d = { testo: e.data && e.data.text() }; }
  e.waitUntil(self.registration.showNotification(d.titolo || "Le unghie di Laura", {
    body: d.testo || "",
    icon: "tessera/icona-192.png",
    badge: "tessera/icona-192.png",
    data: { link: d.link || "tessera.html" }
  }));
});

self.addEventListener("notificationclick", e => {
  e.notification.close();
  const link = new URL(e.notification.data && e.notification.data.link || "tessera.html", self.location.origin).href;
  e.waitUntil((async () => {
    const tutte = await self.clients.matchAll({ type: "window", includeUncontrolled: true });
    for (const c of tutte) { if ("focus" in c) { await c.navigate(link).catch(() => {}); return c.focus(); } }
    return self.clients.openWindow(link);
  })());
});
