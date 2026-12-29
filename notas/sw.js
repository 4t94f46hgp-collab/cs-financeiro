// Guarda só os arquivos do aplicativo. Notas, e-mails e respostas do servidor não passam por aqui.
const V = 'cs-notas-v15';
const ARQ = ['./', 'estilo.css', 'agenda.js', 'resumo.js', 'contabil.js', 'oculto.js', 'codigo.js', 'leitor.js', 'github.js', 'outlook.js', 'app.js', '../config.js', '../parse.js', 'fontes/dm-sans.woff2', 'manifest.webmanifest'];
self.addEventListener('install', (e) => e.waitUntil(caches.open(V).then((c) => c.addAll(ARQ.map((x) => new Request(x, { cache: 'no-cache' })))).then(() => self.skipWaiting())));
self.addEventListener('activate', (e) => e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k.startsWith('cs-notas-') && k !== V).map((k) => caches.delete(k)))).then(() => self.clients.claim())));
self.addEventListener('fetch', (e) => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || u.search || u.pathname.startsWith('/api/')) return;
  e.respondWith(fetch(e.request, { cache: 'no-cache' }).then((r) => { if (r.ok) { const c = r.clone(); caches.open(V).then((x) => x.put(e.request, c)); } return r; })
    .catch(() => caches.open(V).then((c) => c.match(e.request)).then((r) => r || Response.error())));
});
