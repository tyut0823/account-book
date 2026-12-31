// 안드로이드 공유 메뉴에서 받은 글을 앱으로 넘긴다. 내용은 주소에 남기지 않고 휴대폰 안에만 잠깐 보관한다
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  if (e.request.method !== 'POST' || !new URL(e.request.url).pathname.endsWith('/share')) return;
  e.respondWith((async () => {
    const f = await e.request.formData(), t = [f.get('title'), f.get('text')].filter(Boolean).join('\n');
    await (await caches.open('share')).put('text', new Response(t));
    return Response.redirect('./?share', 303);
  })());
});
