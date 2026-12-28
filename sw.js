// version 5
const C='cupping-v1';
self.oninstall=e=>e.waitUntil(caches.open(C).then(c=>c.addAll(['./','index.html','app.js','ocr-worker.js','manifest.json','icon.svg'].map(u=>new Request(u,{cache:'reload'})))).then(()=>skipWaiting()));
self.onactivate=e=>e.waitUntil(clients.claim());
self.onfetch=e=>{if(e.request.method!=='GET')return;e.respondWith(caches.match(e.request).then(hit=>hit||fetch(e.request).then(res=>{if(res.ok||res.type==='opaque'){const copy=res.clone();e.waitUntil(caches.open(C).then(c=>c.put(e.request,copy)))}return res})))};
