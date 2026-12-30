// يخزّن ملفات التطبيق ليفتح بسرعة وبدون إنترنت، ويجيب أحدث نسخة من الشبكة أول
const CACHE='edaa-v10';
const CORE=['./','index.html','manifest.webmanifest','icons/icon-192.png','icons/icon-512.png','icons/apple-touch-icon.png'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(CORE)));self.skipWaiting()});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==CACHE).map(k=>caches.delete(k)))));self.clients.claim()});
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET')return;
  const u=new URL(e.request.url);
  e.respondWith(fetch(e.request).then(r=>{
    if(r.ok&&(u.origin===location.origin||u.hostname.endsWith('cdnjs.cloudflare.com'))){const cp=r.clone();const key=u.origin===location.origin?u.pathname:e.request;caches.open(CACHE).then(c=>c.put(key,cp))}
    return r}).catch(()=>caches.match(u.origin===location.origin?u.pathname:e.request).then(m=>m||caches.match('index.html'))));
});
