const V="wzd-v191";
const CORE=["./","index.html","manifest.webmanifest","wzd-icon-192.png","wzd-icon-512.png","wzd-icon-maskable.png","wzd-apple-touch.png"];
const MORE=["icons/icon-192.png","icons/icon-512.png","icons/maskable-512.png","icons/apple-touch-icon.png"].concat(["fonts/cairo-arabic-400.woff2", "fonts/cairo-arabic-700.woff2", "fonts/cairo-arabic-800.woff2", "fonts/cairo-latin-400.woff2", "fonts/cairo-latin-700.woff2", "fonts/cairo-latin-800.woff2", "fonts/tajawal-arabic-400.woff2", "fonts/tajawal-arabic-700.woff2", "fonts/tajawal-arabic-800.woff2", "fonts/tajawal-latin-400.woff2", "fonts/tajawal-latin-700.woff2", "fonts/tajawal-latin-800.woff2"]);
/* a missing file must never block installation: each one is cached on its own, failures ignored */
self.addEventListener("install",e=>{e.waitUntil(caches.open(V).then(c=>Promise.all(CORE.map(u=>c.add(u).catch(()=>0))).then(()=>{ MORE.forEach(u=>c.add(u).catch(()=>0)); })).then(()=>self.skipWaiting()));});
self.addEventListener("activate",e=>{e.waitUntil(caches.keys().then(k=>Promise.all(k.filter(x=>x!==V).map(x=>caches.delete(x)))).then(()=>self.clients.claim()));});
self.addEventListener("notificationclick",e=>{e.notification.close();e.waitUntil(clients.matchAll({type:"window"}).then(l=>l.length?l[0].focus():clients.openWindow("./")))});
self.addEventListener("fetch",e=>{
  const u=new URL(e.request.url);
  if(e.request.method!=="GET"||u.origin!==location.origin) return;
  if(u.pathname.endsWith("schedule.json")||u.pathname.endsWith("version.txt")||u.pathname.endsWith("ver.json")){ e.respondWith(fetch(e.request).catch(()=>new Response("",{status:503}))); return; }
  if(e.request.mode==="navigate"||u.pathname.endsWith(".html")||u.pathname.endsWith("/")){
    e.respondWith(fetch(e.request,{cache:"no-store"}).then(r=>{ if(r.ok){ const c=r.clone(); caches.open(V).then(x=>x.put(e.request,c)); } return r; }).catch(()=>caches.match(e.request,{ignoreSearch:true}).then(h=>h||caches.match("index.html")))); return;
  }
  e.respondWith(caches.match(e.request,{ignoreSearch:true}).then(hit=>{
    const net=fetch(e.request).then(r=>{ if(r.ok){ const c=r.clone(); caches.open(V).then(x=>x.put(e.request,c)); } return r; }).catch(()=>hit);
    return hit||net;
  }));
});
