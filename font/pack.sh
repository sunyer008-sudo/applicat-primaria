python3 - <<'P'
import base64
s=open('/home/claude/mapas/src.html').read()
s=s.replace('@@FONT@@',base64.b64encode(open('lex.woff2','rb').read()).decode()).replace('@@GEO@@',open('geo.app.json').read()).replace('@@LAB@@',open('lab.json').read())
open('/home/claude/mapas/index.html','w').write(s);print(len(s))
P
