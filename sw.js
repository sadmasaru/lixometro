// Sempre busca a versão nova; a cópia guardada só serve sem internet.
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request).then(r => {
    const c = r.clone();
    caches.open('diario').then(k => k.put(e.request, c));
    return r;
  }).catch(() => caches.match(e.request)));
});
