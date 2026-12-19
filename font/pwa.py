import json,time
from playwright.sync_api import sync_playwright as S
D='/home/claude/primaria/'
s=open('/home/claude/mapas/index.html').read()
head='''<link rel="manifest" href="manifest.webmanifest"><link rel="icon" href="icons/icon-192.png"><link rel="apple-touch-icon" href="icons/apple-touch-icon.png"><meta name="theme-color" content="#1B1530"><meta name="apple-mobile-web-app-capable" content="yes"><meta name="apple-mobile-web-app-title" content="Primaria"><meta name="robots" content="noindex">'''
assert s.count('</title>')==1 and s.count('</body></html>')==1
s=s.replace('</title>','</title>\n'+head)
s=s.replace('</body></html>',"<script>if('serviceWorker' in navigator)navigator.serviceWorker.register('sw.js').catch(()=>{})</script></body></html>")
open(D+'index.html','w').write(s)
json.dump({"id":"./","name":"Applica'T Primaria","short_name":"Primaria","description":"Mapas de España para estudiar en primaria","lang":"es","start_url":"./","scope":"./","display":"standalone","background_color":"#1B1530","theme_color":"#1B1530","icons":[{"src":"icons/icon-192.png","sizes":"192x192","type":"image/png"},{"src":"icons/icon-512.png","sizes":"512x512","type":"image/png"},{"src":"icons/icon-maskable-512.png","sizes":"512x512","type":"image/png","purpose":"maskable"}]},open(D+'manifest.webmanifest','w'),ensure_ascii=False,indent=1)
open(D+'sw.js','w').write('''// Applica'T Primaria. Con internet, siempre la última versión; sin internet, la copia guardada. Cambia VERSION en cada subida.
const VERSION='primaria-%s';
const SHELL=['./','manifest.webmanifest','icons/icon-192.png','icons/icon-512.png','icons/icon-maskable-512.png','icons/apple-touch-icon.png'];
self.addEventListener('install',e=>e.waitUntil(caches.open(VERSION).then(c=>c.addAll(SHELL.map(u=>new Request(u,{cache:'reload'})))).then(()=>self.skipWaiting())));
self.addEventListener('activate',e=>e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k.startsWith('primaria-')&&k!==VERSION).map(k=>caches.delete(k)))).then(()=>self.clients.claim())));
self.addEventListener('fetch',e=>{
 const r=e.request;if(r.method!=='GET'||new URL(r.url).origin!==location.origin)return;
 if(r.mode==='navigate'){e.respondWith(fetch(r.url,{cache:'no-cache'}).then(x=>{if(x.ok){const c=x.clone();e.waitUntil(caches.open(VERSION).then(k=>k.put('./',c)))}return x}).catch(()=>caches.match('./')));return}
 e.respondWith(caches.match(r).then(x=>x||fetch(r)));
});
'''%time.strftime('%Y%m%d-%H%M'))
open(D+'.nojekyll','w').close()
open(D+'README.md','w').write("""# Applica'T Primaria

App web instalable para estudiar el mapa de España (comunidades autónomas y provincias).

- **Instalar:** en Android, menú de Chrome > «Instalar aplicación». En iPhone o iPad, Safari > Compartir > «Añadir a pantalla de inicio».
- **Datos:** el progreso se guarda en cada dispositivo y, si se conecta con la clave familiar, en una hoja de Google privada. Este repositorio no contiene datos personales ni la clave.
- **Créditos:** contornos de [es-atlas](https://github.com/martgnz/es-atlas) (licencia MIT, © Martín González; datos del Instituto Geográfico Nacional) y Natural Earth. Tipografía Lexend (SIL Open Font License).
""")
G=json.load(open('/home/claude/geo/geo.app.json'))
C=['#FFC93C','#FF8A6B','#6BC5FF','#3DDC97','#F59BD9','#B79CFF']
def svg(sz,r,k):
 ps=''.join(f'<path d="{v["d"]}" fill="{C[G["col"][c]]}"/>' for c,v in G['com'].items() if c not in('05','18','19','04'))
 # encuadre de la península: centro (425,300)
 z=k/560*512
 return f'<svg xmlns="http://www.w3.org/2000/svg" width="{sz}" height="{sz}" viewBox="0 0 512 512"><rect width="512" height="512" rx="{r}" fill="#6A47F0"/><g transform="translate(256 256) scale({z/512*1:.4f}) translate(-418 -305)" stroke="#1B1530" stroke-width="7" stroke-linejoin="round">{ps}</g></svg>'
with S() as p:
 b=p.chromium.launch()
 for n,sz,r,k in(('icon-192',192,112,385),('icon-512',512,112,385),('icon-maskable-512',512,0,315),('apple-touch-icon',180,0,385)):
  g=b.new_page(viewport={'width':sz,'height':sz});g.set_content('<body style="margin:0;background:transparent">'+svg(sz,r,k));g.screenshot(path=D+'icons/'+n+'.png',omit_background=True)
