const C='cartonmark-v1';
const F=['cartonmark.html','cm_manifest.webmanifest','cm_icon192.png','cm_icon512.png'];
self.addEventListener('install',e=>e.waitUntil(caches.open(C).then(c=>c.addAll(F)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x.startsWith('cartonmark-')&&x!==C).map(x=>caches.delete(x)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{
  if(e.request.mode==='navigate') return e.respondWith(
    fetch(e.request,{cache:'no-store'}).then(r=>{ if(r.ok){const copy=r.clone(); caches.open(C).then(c=>c.put('cartonmark.html',copy));} return r; })
      .catch(()=>caches.match('cartonmark.html')));
  e.respondWith(caches.match(e.request,{ignoreSearch:true}).then(r=>r||fetch(e.request)));
});
