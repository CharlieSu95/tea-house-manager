import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';

// Include every emitted chunk, including the Excel library, in one atomic install.
export default function offlinePlugin() {
  return {
    name: 'tea-house-offline',
    apply: 'build',
    generateBundle(_options, bundle) {
      const files = [...new Set([...Object.keys(bundle), 'index.html', 'manifest.webmanifest', 'icon.svg', 'apple-touch-icon.png'])];
      const hash = createHash('sha256');
      for (const entry of Object.values(bundle)) hash.update(entry.code ?? entry.source);
      for (const file of ['index.html', 'public/manifest.webmanifest', 'public/icon.svg', 'public/apple-touch-icon.png']) hash.update(readFileSync(file));
      const version = hash.digest('hex').slice(0, 16);
      this.emitFile({ type: 'asset', fileName: 'sw.js', source: `
const CACHE = 'tea-house-shell-${version}';
const FILES = ${JSON.stringify(files.map(f => '/' + f))};
self.addEventListener('install', event => {
  event.waitUntil(caches.open(CACHE).then(cache => cache.addAll(FILES.map(url => new Request(url, {cache: 'reload'})))));
});
// Let existing tabs finish their work. No skipWaiting or forced reload.
self.addEventListener('activate', event => {
  event.waitUntil((async () => {
    for (const name of await caches.keys()) {
      if (name.startsWith('tea-house-shell-') && name !== CACHE) await caches.delete(name);
    }
    await self.clients.claim();
  })());
});
self.addEventListener('fetch', event => {
  const url = new URL(event.request.url);
  if (event.request.method !== 'GET' || url.origin !== self.location.origin) return;
  const key = event.request.mode === 'navigate' ? '/index.html' : url.pathname;
  if (!FILES.includes(key)) return;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    return await cache.match(key) || fetch(event.request);
  })());
});
self.addEventListener('message', event => {
  if (event.data?.type !== 'CHECK_OFFLINE' || !event.ports[0]) return;
  event.waitUntil((async () => {
    try {
      const cache = await caches.open(CACHE);
      let entries = await Promise.all(FILES.map(file => cache.match(file)));
      if (!entries.every(Boolean) && event.data.online) {
        const missing = FILES.filter((_, index) => !entries[index]);
        try { await cache.addAll(missing.map(url => new Request(url, {cache: 'reload'}))); } catch { /* Keep intact cached files. */ }
        entries = await Promise.all(FILES.map(file => cache.match(file)));
      }
      event.ports[0].postMessage({ready: entries.every(Boolean)});
    } catch { event.ports[0].postMessage({ready: false}); }
  })());
});
` });
    },
  };
}
