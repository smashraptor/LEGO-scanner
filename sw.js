const C='lego-v2';
self.addEventListener('install',e=>e.waitUntil(caches.open(C).then(c=>c.addAll(['./','index.html','scan.html','manifest.json','https://unpkg.com/html5-qrcode@2.3.8/html5-qrcode.min.js']).catch(()=>{}))));
self.addEventListener('fetch',e=>{const u=e.request.url;if(e.request.method!=='GET'||!(u.startsWith(self.location.origin)||u.includes('unpkg.com/html5-qrcode')))return;
e.respondWith(fetch(e.request).then(r=>{const x=r.clone();caches.open(C).then(c=>c.put(e.request,x));return r}).catch(()=>caches.match(e.request)))});
