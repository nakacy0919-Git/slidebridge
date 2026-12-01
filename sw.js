const CACHE='slidebridge-shell-v16';
const shell=['./','./index.html','./app.js','./powerpoint.js','./bounded-zip.js','./security.js','./slidebridge-remote.js','./remote.html','./remote-client.js','./remote-link.js','./controller.html','./controller.js','./pairing.js','./presenter.html','./connect.html','./connect-v15.js','./pairing-v15.js','./pairing-v16.js','./connect-v16.html','./connect-v16.js','./cloud-relay.js','./relay-config.js'];
self.addEventListener('install',e=>e.waitUntil(caches.open(CACHE).then(c=>c.addAll(shell.map(p=>new Request(new URL(p,self.registration.scope),{cache:'reload'})))).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(k=>k.startsWith('slidebridge-shell-')&&k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url),scope=new URL(self.registration.scope);if(e.request.method!=='GET'||u.origin!==scope.origin||!u.pathname.startsWith(scope.pathname))return;
const path=shell.find(p=>new URL(p,scope).pathname===u.pathname);if(!path)return;
const key=new URL(path,scope).href;
e.respondWith(caches.open(CACHE).then(async c=>{try{const response=await fetch(e.request,{cache:'no-cache'});if(response.ok){await c.put(key,response.clone());return response}return await c.match(key)||response}catch{return await c.match(key)||Response.error()}}))});
