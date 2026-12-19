// Tool's Check PRO: busca sempre a versão nova na internet; sem internet, usa a cópia salva.
const CACHE = "toolscheck-v4";
const PREFIXO = "toolscheck-";
const CDN = ["cdn.tailwindcss.com", "cdn.jsdelivr.net", "www.gstatic.com"];

self.addEventListener("install", e => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then(c => Promise.all(
    ["./", "manifest.json", "icone-192.png"].map(u =>
      fetch(u, { cache: "no-store" }).then(r => r.ok && c.put(u, r)).catch(() => {}))
  )));
});

self.addEventListener("activate", e => {
  const base = self.registration.scope;
  e.waitUntil((async () => {
    for (const k of await caches.keys()) {
      if (k === CACHE) continue;
      // Apaga só caches deste app (outros apps podem usar o mesmo endereço do GitHub)
      const urls = (await (await caches.open(k)).keys()).map(r => r.url);
      if (k.startsWith(PREFIXO) || urls.some(u => u.startsWith(base))) await caches.delete(k);
    }
    await self.clients.claim();
  })());
});

const salvar = (chave, r) => {
  if (r && (r.ok || r.type === "opaque")) {
    const copia = r.clone();
    return caches.open(CACHE).then(c => c.put(chave, copia)).catch(() => {});
  }
  return Promise.resolve();
};

self.addEventListener("fetch", e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== "GET") return;

  if (url.origin === location.origin) {
    const chave = req.mode === "navigate" ? "./" : req;
    const rede = fetch(req, { cache: "no-store" }).then(r => { e.waitUntil(salvar(chave, r)); return r; });
    e.waitUntil(rede.catch(() => {}));
    e.respondWith((async () => {
      const c = await caches.open(CACHE), copia = await c.match(chave);
      if (!copia) return rede;
      const espera = new Promise(ok => setTimeout(() => ok(copia), 5000));
      return Promise.race([rede.catch(() => copia), espera]);
    })());
    return;
  }

  // Bibliotecas: abre da cópia salva e atualiza em segundo plano
  if (CDN.includes(url.hostname)) {
    const rede = fetch(req).then(r => { e.waitUntil(salvar(req, r)); return r; });
    e.waitUntil(rede.catch(() => {}));
    e.respondWith(caches.open(CACHE).then(c => c.match(req)).then(m => m || rede));
  }
});
