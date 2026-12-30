// Deixa o app abrir sem internet. Sempre tenta a versão nova antes de usar a guardada.
const CACHE = 'ordens-v32';
const APP = ['./', 'index.html', 'pc.html', 'comum.js', 'medicao.js', 'planejadas.js', 'base.css', 'firebase.js', 'manifest.webmanifest', 'icone-192.png', 'icone-512.png'];
const LIBS = ['https://www.gstatic.com/firebasejs/', 'https://cdnjs.cloudflare.com/ajax/libs/'];
self.addEventListener('install', e => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then(c => Promise.allSettled(APP.map(u => c.add(u)))));
});
self.addEventListener('activate', e => e.waitUntil((async () => {
  // Apaga só os caches antigos deste app: o endereço é dividido com outros apps do GitHub Pages.
  for (const k of await caches.keys()) if (k.startsWith('ordens-') && k !== CACHE) await caches.delete(k);
  await self.clients.claim();
})()));
self.addEventListener('fetch', e => {
  const { request: r } = e;
  if (r.method !== 'GET') return;
  const lib = LIBS.some(l => r.url.startsWith(l));
  if (!lib && !r.url.startsWith(self.registration.scope)) return;
  e.respondWith((async () => {
    const c = await caches.open(CACHE);
    const guardado = await c.match(r, { ignoreSearch: !lib });
    if (lib && guardado) return guardado;
    try {
      const resp = await fetch(r, lib ? {} : { cache: 'no-cache' });
      if (resp.ok || (lib && resp.type === 'opaque')) c.put(r, resp.clone());
      return resp;
    } catch (erro) {
      if (guardado) return guardado;
      throw erro;
    }
  })());
});
self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil(self.clients.matchAll({ type: 'window' }).then(l => l.length ? l[0].focus() : self.clients.openWindow('./')));
});
