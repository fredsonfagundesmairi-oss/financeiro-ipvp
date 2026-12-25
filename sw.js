const VERSAO='20261224-tesouraria2-11';
const CASCA=['./','index.html','styles.css?v='+VERSAO,'app.js?v='+VERSAO,'manifest.webmanifest?v='+VERSAO,'logo-ipvp-branca.png','icone-192.png?v='+VERSAO,'icone-512.png?v='+VERSAO,'icone-180.png?v='+VERSAO,'modelo-pnob.xlsx'];
self.addEventListener('install',e=>e.waitUntil(caches.open(VERSAO).then(c=>c.addAll(CASCA))));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==VERSAO).map(k=>caches.delete(k))))));
self.addEventListener('message',e=>{if(e.data==='SKIP_WAITING')self.skipWaiting();});
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  // Nunca cachear dados financeiros/backend: só a casca do app, mesma origem.
  if(e.request.method!=='GET'||u.origin!==location.origin)return;
  e.respondWith(caches.match(e.request).then(r=>r||fetch(e.request)));
});
