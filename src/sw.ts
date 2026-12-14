/// <reference lib="webworker" />
import { cleanupOutdatedCaches, precacheAndRoute } from 'workbox-precaching';
import { registerRoute } from 'workbox-routing';
import { CacheFirst } from 'workbox-strategies';

declare const self: ServiceWorkerGlobalScope & { __WB_MANIFEST: Array<{ url: string; revision: string | null }> };

const SHARE_CACHE = 'shared-files';

// "공유"로 들어온 파일을 잠시 보관했다가 앱 화면이 꺼내 가게 한다.
async function handleShare(request: Request): Promise<Response> {
  let count = 0;
  try {
    const form = await request.formData();
    const files = form.getAll('files').filter((f): f is File => f instanceof File);
    const cache = await caches.open(SHARE_CACHE);
    for (const key of await cache.keys()) await cache.delete(key);
    for (const file of files) {
      const url = new URL(`__shared/${count}`, self.registration.scope).href;
      await cache.put(
        url,
        new Response(file, {
          headers: {
            'content-type': file.type || 'application/octet-stream',
            'x-file-name': encodeURIComponent(file.name),
          },
        }),
      );
      count++;
    }
  } catch {
    // 받지 못했으면 그냥 홈 화면으로 보낸다.
  }
  return Response.redirect(new URL(`./?shared=${count}`, self.registration.scope).href, 303);
}

self.addEventListener('fetch', (event) => {
  const url = new URL(event.request.url);
  if (event.request.method === 'POST' && url.pathname.endsWith('/share-target')) {
    event.respondWith(handleShare(event.request));
  }
});

self.addEventListener('install', () => void self.skipWaiting());
self.addEventListener('activate', (event) => event.waitUntil(self.clients.claim()));

cleanupOutdatedCaches();
precacheAndRoute(self.__WB_MANIFEST, { ignoreURLParametersMatching: [/.*/] });

// hwp 엔진(약 29MB)은 처음 쓸 때 한 번만 내려받아 보관한다.
registerRoute(({ url }) => url.pathname.endsWith('.wasm'), new CacheFirst({ cacheName: 'wasm-engines' }));
