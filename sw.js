const C='cadeaux-v3',A=['./','index.html','manifest.json','icon.svg'];
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(C).then(c=>c.addAll(A)))});
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==C).map(x=>caches.delete(x)))).then(()=>clients.claim())));
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET'||new URL(e.request.url).origin!==location.origin)return;
  const hit=()=>caches.match(e.request,{ignoreSearch:true});
  // réseau d'abord (toujours la dernière version), cache si hors ligne ou réseau > 2 s
  const net=fetch(e.request,{cache:'no-cache'}).then(r=>{const c=r.clone();caches.open(C).then(x=>x.put(e.request,c));return r});
  const slow=new Promise(res=>setTimeout(()=>res(hit()),2000));
  e.respondWith(Promise.race([net,slow]).then(r=>r||net).catch(hit));
});
