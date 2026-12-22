// Service worker: existe para cumplir el requisito técnico de "instalar" la app.
// A diferencia de la versión anterior, ahora fuerza a que CADA carga (incluso
// abriendo la app instalada desde el ícono) traiga la versión más nueva del
// servidor, sin quedarse pegado a una copia vieja en caché del navegador.
self.addEventListener('install', (e) => {
  self.skipWaiting();
});
self.addEventListener('activate', (e) => {
  self.clients.claim();
});
self.addEventListener('fetch', (e) => {
  // Solo forzamos recarga en GET del mismo origen (index.html, manifest, etc.):
  // no tocamos POST (Google Sheets / facturas) ni librerías/WASM de CDN para que se cacheen bien.
  if (e.request.method !== 'GET') return;
  try {
    if (new URL(e.request.url).origin !== self.location.origin) return;
  } catch (err) {
    return;
  }
  e.respondWith(
    fetch(e.request, { cache: 'reload' }).catch(() => fetch(e.request))
  );
});
