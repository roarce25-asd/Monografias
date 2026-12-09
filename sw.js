const C='monografias-v3';
const ASSETS=["./", "./index.html", "./manifest.webmanifest", "./icon-192.png", "./icon-512.png", "./lib/exceljs.min.js", "./lib/jszip.min.js", "./plantillas/acceso.xlsx", "./plantillas/animitas.xlsx", "./plantillas/arboles.xlsx", "./plantillas/bancas.xlsx", "./plantillas/basureros.xlsx", "./plantillas/calzada.xlsx", "./plantillas/camara.xlsx", "./plantillas/cerco.xlsx", "./plantillas/cruce.xlsx", "./plantillas/defensa.xlsx", "./plantillas/grifo.xlsx", "./plantillas/jardinera.xlsx", "./plantillas/lomo.xlsx", "./plantillas/mobiliario.xlsx", "./plantillas/muro.xlsx", "./plantillas/oal.xlsx", "./plantillas/oat.xlsx", "./plantillas/paradero.xlsx", "./plantillas/postacion.xlsx", "./plantillas/puente.xlsx", "./plantillas/quiosco.xlsx", "./plantillas/sanea.xlsx", "./plantillas/senales.xlsx", "./plantillas/sumidero.xlsx", "./plantillas/tope.xlsx", "./plantillas/valla.xlsx"];
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(ASSETS)).then(()=>self.skipWaiting()));});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==C).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));});
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET')return;
  e.respondWith(caches.match(e.request,{ignoreSearch:true}).then(hit=>{
    const net=fetch(e.request).then(r=>{if(r.ok){const cp=r.clone();caches.open(C).then(c=>c.put(e.request,cp));}return r;}).catch(()=>hit);
    return hit||net;
  }));
});
