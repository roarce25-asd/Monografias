import pathlib,json
s=pathlib.Path('src/app.html').read_text()
s=s.replace('/*TYPES*/',pathlib.Path('src/types.js').read_text(),1)
s=s.replace('/*EXPORT*/',pathlib.Path('src/export.js').read_text(),1)
pathlib.Path('dist/index.html').write_text(s)
d=pathlib.Path('dist')
assets=['./','./index.html','./manifest.webmanifest','./icon-192.png','./icon-512.png','./lib/exceljs.min.js','./lib/jszip.min.js']+['./plantillas/'+p.name for p in sorted((d/'plantillas').glob('*.xlsx'))]
ver=pathlib.Path('VERSION').read_text().strip() if pathlib.Path('VERSION').exists() else '3'
sw=f"""const C='monografias-v{ver}';
const ASSETS={json.dumps(assets)};
self.addEventListener('install',e=>{{e.waitUntil(caches.open(C).then(c=>c.addAll(ASSETS)).then(()=>self.skipWaiting()));}});
self.addEventListener('activate',e=>{{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==C).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));}});
self.addEventListener('fetch',e=>{{
  if(e.request.method!=='GET')return;
  e.respondWith(caches.match(e.request,{{ignoreSearch:true}}).then(hit=>{{
    const net=fetch(e.request).then(r=>{{if(r.ok){{const cp=r.clone();caches.open(C).then(c=>c.put(e.request,cp));}}return r;}}).catch(()=>hit);
    return hit||net;
  }}));
}});
"""
(d/'sw.js').write_text(sw)
print('index',len(s)//1024,'KB; assets',len(assets))
