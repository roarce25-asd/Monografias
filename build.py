"""Arma la app publicable desde src/: index.html (todo en un archivo) y sw.js (caché sin señal).
Uso:  python3 build.py      (desde la raíz del repositorio; sube VERSION antes de publicar)"""
import pathlib, json
R = pathlib.Path(__file__).resolve().parent
s = (R/'src/app.html').read_text()
s = s.replace('/*TYPES*/', (R/'src/types.js').read_text(), 1)
s = s.replace('/*EXPORT*/', (R/'src/export.js').read_text(), 1)
(R/'index.html').write_text(s)
assets = ['./', './index.html', './manifest.webmanifest', './icon-192.png', './icon-512.png',
          './lib/exceljs.min.js', './lib/jszip.min.js'] + ['./plantillas/' + p.name for p in sorted((R/'plantillas').glob('*.xlsx'))]
ver = (R/'VERSION').read_text().strip()
(R/'sw.js').write_text(f"""const C='monografias-v{ver}';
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
""")
print('index.html', len(s)//1024, 'KB · versión', ver, '·', len(assets), 'archivos en caché')
