const C='precut-4ab8f607';
const F=['./','index.html','manifest.webmanifest','icon192.png','icon512.png'];
self.addEventListener('install',e=>e.waitUntil(caches.open(C).then(c=>c.addAll(F)).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==C&&x!=='precut-inbox').map(x=>caches.delete(x)))).then(()=>self.clients.claim())));
async function receive(req){
  const files=(await req.formData()).getAll('file');
  const box=await caches.open('precut-inbox');
  let n=0;
  for(const f of files) await box.put('inbox-'+Date.now()+'-'+(n++),new Response(f,{headers:{'X-Name':encodeURIComponent(f.name||'')}}));
  return Response.redirect('./index.html?shared=1',303);
}
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method==='POST'&&u.pathname.endsWith('/share')) return e.respondWith(receive(e.request));
  if(e.request.mode==='navigate') return e.respondWith(
    fetch(e.request,{cache:'no-store'}).then(r=>{ if(r.ok&&/\/(index\.html)?$/.test(u.pathname)){const copy=r.clone(); caches.open(C).then(c=>c.put('index.html',copy));} return r; })
      .catch(()=>caches.match('index.html')));
  e.respondWith(caches.match(e.request,{ignoreSearch:true}).then(r=>r||fetch(e.request)));
});
