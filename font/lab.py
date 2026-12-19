import json,re
from playwright.sync_api import sync_playwright as S
src=open('/home/claude/mapas/src.html').read()
com=re.search(r"const COM=\{(.*?)\n?'19':.*?\}\};",src,re.S);c0=src[src.index('const COM={'):src.index('const DIST')]
html='<style>@font-face{font-family:Lexend;src:url(lex.woff2);font-weight:100 900}</style><svg id=s viewBox="0 0 840 650" width=840></svg><script>const G='+open('geo.app.json').read()+';'+c0+'''
window.run=async()=>{await document.fonts.load('500 20px Lexend','á');const cx=document.createElement('canvas').getContext('2d');cx.font='500 100px Lexend';const W=t=>cx.measureText(t).width/100;
const out={};for(const m of['prov','com']){out[m]={};for(const k in G[m]){if((m==='com'?['18','19']:['51','52']).includes(k))continue;const n=m==='com'?(COM[k].e||COM[k].n):PRO[k][0];
 const o=G[m][k];s.innerHTML='<path d="'+o.d+'"/>';const pe=s.firstChild,q=s.createSVGPoint(),inn=(x,y)=>{q.x=x;q.y=y;return pe.isPointInFill(q)};
 const sp=[[n]];if(n.includes(' ')&&n!=='A Coruña'&&n!=='La Rioja'){const w=n.split(' ');for(let i=1;i<w.length;i++)sp.push([w.slice(0,i).join(' '),w.slice(i).join(' ')])}if(n==='C. Valenciana')sp.push(['Comunitat','Valenciana']);if(n==='Castilla-La Mancha')sp.push(['Castilla-','La Mancha']);
 let R=null;for(const L of sp){const wr=Math.max(...L.map(W)),hr=L.length*1.08;let best=null;
  for(let f=30;f>=4&&!best;f-=.5){const w=wr*f/2,h=hr*f/2;for(let y=o.b[1]+h;y<=o.b[3]-h;y+=1.5)for(let x=o.b[0]+w;x<=o.b[2]-w;x+=1.5){let ok=1;for(let i=0;i<=10&&ok;i++){const u=x-w+2*w*i/10;ok=inn(u,y-h*.8)&&inn(u,y+h*.8)}for(let i=1;i<4&&ok;i++){const v=y-h*.8+1.6*h*i/4;ok=inn(x-w,v)&&inn(x+w,v)}if(ok){const d=Math.hypot(x-o.c[0],y-o.c[1]);if(!best||d<best[3])best=[x,y,f,d]}}}
  if(best&&(!R||best[2]>R.f*1.2))R={x:best[0],y:best[1],f:best[2],w:+wr.toFixed(3),L}}
 out[m][k]=R}}return out}</script>'''
open('lab.html','w').write(html)
with S() as p:
 b=p.chromium.launch();g=b.new_page();g.on('pageerror',lambda e:print(e));g.goto('file:///home/claude/geo/lab.html');r=g.evaluate('run()')
json.dump(r,open('lab.json','w'),ensure_ascii=False,separators=(',',':'))
for m in r:print(m,{k:(v['f'],v['L']) if v else None for k,v in r[m].items()})
