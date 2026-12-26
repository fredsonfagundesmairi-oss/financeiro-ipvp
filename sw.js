/* Tesouraria IPVP 2.0 — service worker.
   Correção FIN14 (24/12/2026): o tablet ficou preso numa versão antiga
   porque a casca era cache-first (inclusive a navegação), a nova versão
   nunca chamava skipWaiting e nada forçava a checagem ao abrir.
   Agora: instala e assume na hora (skipWaiting + clients.claim),
   navegação/HTML/JS/CSS são network-first (cache só como reserva
   offline) e a pré-carga ignora o cache HTTP do navegador. */
const VERSAO='20261226-tesouraria2-39';
const CASCA = ['./', 'index.html', 'styles.css?v=' + VERSAO, 'app.js?v=' + VERSAO,
  'manifest.webmanifest?v=' + VERSAO, 'logo-ipvp-branca.png',
  'icone-192.png?v=' + VERSAO, 'icone-512.png?v=' + VERSAO,
  'icone-180.png?v=' + VERSAO, 'modelo-pnob.xlsx'];

self.addEventListener('install', e => {
  e.waitUntil((async () => {
    const cache = await caches.open(VERSAO);
    // cache:'reload' — nunca pré-carregar arquivo velho do cache HTTP.
    await Promise.all(CASCA.map(async url => {
      try { await cache.add(new Request(url, { cache: 'reload' })); } catch (err) { /* offline na instalação: segue */ }
    }));
    await self.skipWaiting(); // assume já, sem esperar fechar todas as abas
  })());
});

self.addEventListener('activate', e => {
  e.waitUntil((async () => {
    const chaves = await caches.keys();
    await Promise.all(chaves.filter(k => k !== VERSAO).map(k => caches.delete(k)));
    await self.clients.claim(); // passa a controlar as abas já abertas
  })());
});

self.addEventListener('message', e => {
  if (e.data === 'SKIP_WAITING') self.skipWaiting();
  if (e.data === 'LIMPAR_CACHE') {
    e.waitUntil(caches.keys().then(ks => Promise.all(ks.map(k => caches.delete(k)))));
  }
});

self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  // Nunca cachear dados financeiros/backend: só a casca do app, mesma origem.
  if (e.request.method !== 'GET' || u.origin !== location.origin) return;
  const ehCasca = e.request.mode === 'navigate' ||
    /\.(?:html|js|css|webmanifest)$/.test(u.pathname) || u.pathname.endsWith('/');
  if (ehCasca) {
    // Network-first: versão nova aparece ao abrir; cache só sem internet.
    e.respondWith((async () => {
      try {
        const resp = await fetch(e.request, { cache: 'no-cache' });
        if (resp && resp.ok) {
          const cache = await caches.open(VERSAO);
          cache.put(e.request, resp.clone());
        }
        return resp;
      } catch (err) {
        const guardado = await caches.match(e.request, { ignoreSearch: true }) ||
          await caches.match('index.html', { ignoreSearch: true });
        if (guardado) return guardado;
        throw err;
      }
    })());
    return;
  }
  // Imagens/modelo: cache-first (mudam raramente e levam ?v= quando mudam).
  e.respondWith(caches.match(e.request).then(r => r || fetch(e.request).then(resp => {
    if (resp && resp.ok) {
      const copia = resp.clone();
      caches.open(VERSAO).then(c => c.put(e.request, copia));
    }
    return resp;
  })));
});

self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil((async () => {
    const janelas = await clients.matchAll({ type:'window', includeUncontrolled:true });
    if (janelas.length) return janelas[0].focus();
    return clients.openWindow('./');
  })());
});
