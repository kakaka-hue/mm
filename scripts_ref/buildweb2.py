import json,sys
sys.path.insert(0,'/home/claude/scripts')
import deptdata as dd
from build import RATES
K={'rates':[{'name':n,'m':m,'f':f} for n,m,f,s in RATES],'dept':[[a,b+c] for a,b,c in dd.R5],'deptTotal':dd.R5_TOTAL}
t=open('/home/claude/web2/template.html',encoding='utf-8').read()
open('/home/claude/web2/index.html','w',encoding='utf-8').write(t.replace('/*DATA*/null',json.dumps(K,ensure_ascii=False,separators=(',',':'))))
print('ok')

# standalone single file (data inline, no CDN libs -> print for PDF)
import re
html=open('/home/claude/web2/index.html',encoding='utf-8').read()
D={k:json.load(open('/home/claude/web2/data/'+f,encoding='utf-8')) for k,f in [('towns','towns.json'),('wards','wards.json'),('fac','facilities.json')]}
inl='<script>window.__DATA='+json.dumps(D,ensure_ascii=False,separators=(',',':')).replace('</','<\\/')+';</script>'
html=re.sub(r'<script src="https://cdnjs[^>]+></script>\n','',html)
html=html.replace('<script>\nconst K=',inl+'\n<script>\nconst K=',1)
open('/home/claude/web2/診療圏調査マップ.html','w',encoding='utf-8').write(html); print('standalone',len(html))
