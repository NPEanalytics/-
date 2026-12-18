// Service worker da visualização do Report (pasta report/ do Dashboard NPE)
// Página, report.json e ativos_prioritarios.json: rede primeiro (sempre a versão publicada), com cópia para abrir offline.
const VERSAO = 'report-visualizacao-v14';
const ARQUIVOS = ['./', './index.html', './manifest.webmanifest', '../imagens/npelogob.png', '../imagens/valelogob.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSAO).then(c => Promise.all(ARQUIVOS.map(u => c.add(u).catch(() => {})))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('report-visualizacao-') && k !== VERSAO).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET') return;
  const local = url.origin === location.origin;
  if (local && (req.mode === 'navigate' || url.pathname.endsWith('/report.json') || url.pathname.endsWith('/ativos_prioritarios.json'))) {
    e.respondWith(fetch(req, { cache: 'no-cache' }).then(r => {
      if (r.ok) { const c = r.clone(); caches.open(VERSAO).then(x => x.put(url.origin + url.pathname, c)); } // sem a consulta (?t=...)
      return r;
    }).catch(() => caches.match(req, { ignoreSearch: true }).then(h => h || caches.match('./index.html'))));
    return;
  }
  if (local || ['fonts.googleapis.com', 'fonts.gstatic.com'].includes(url.hostname)) {
    e.respondWith(caches.match(req).then(hit => hit || fetch(req).then(r => {
      if (r && r.ok && r.type !== 'opaque') { const c = r.clone(); caches.open(VERSAO).then(x => x.put(req, c)); }
      return r;
    })));
  }
});
