const CACHE='slidebridge-shell-v6';
const shell=['./','./index.html','./powerpoint.js','./slidebridge-remote.js','./remote.html','./remote-link.js'];
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE).then(c=>c.addAll(shell)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k.startsWith('slidebridge-shell-')&&k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url),scope=new URL(self.registration.scope);if(e.request.method!=='GET'||u.origin!==scope.origin||!u.pathname.startsWith(scope.pathname))return;
const path=shell.find(p=>new URL(p,scope).pathname===u.pathname);if(!path)return;
const key=new URL(path,scope).href;
e.respondWith(fetch(e.request).then(async r=>{if(r.ok){const c=await caches.open(CACHE);await c.put(key,r.clone())}return r}).catch(async()=>{const c=await caches.open(CACHE);return await c.match(key)||Response.error()}))});
