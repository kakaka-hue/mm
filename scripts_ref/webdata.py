import pandas as pd, numpy as np, io, json, re
from shapely.geometry import shape, mapping
U='/mnt/user-data/uploads/'
# ---- city part
O=pd.read_csv('/home/claude/data/町丁別_性年齢5歳階級_福岡市2026.csv',dtype=str)
AG=['0_4','5_9','10_14','15_19','20_24','25_29','30_34','35_39','40_44','45_49','50_54','55_59','60_64','65_69','70_74','75_79','80_84','85_89','90_94','95_99','100_']
def c16(row,p):
    v=[float(row[p+g]) for g in AG]; return v[:15]+[sum(v[15:])]
town={}
for _,r in O.iterrows():
    if isinstance(r['時点'],str) and r['時点']:
        town[r.key]=dict(hh=float(r['世帯数']),m=c16(r,'M'),f=c16(r,'F'),b='A' if r['方法']=='そのまま' else 'B',note=r['方法'])
# ---- suburbs from census
raw=open('/home/claude/census/tblT001082C40.txt','rb').read().decode('cp932'); L=raw.split('\n')
df=pd.read_csv(io.StringIO('\n'.join([L[0]]+L[2:])),dtype=str).set_index('KEY_CODE')
S=pd.read_csv(U+'e92c3943-naika-map___.csv',dtype=str,encoding='utf-8-sig')
for c in ['pop2020','pop2025','hh2020']: S[c]=pd.to_numeric(S[c],errors='coerce')
num=lambda x: 0.0 if (not isinstance(x,str) or x in('-','X','')) else float(x)
MC=['T0010820%02d'%i for i in range(22,37)]+['T001082040']; FC=['T0010820%02d'%i for i in range(42,57)]+['T001082060']
def struct(k):
    r=df.loc[k]; return np.array([num(r[c]) for c in MC]),np.array([num(r[c]) for c in FC])
citystruct={}
nsub=0; nfall=0; rowsS=[]
for _,r in S[~S.ward.str.endswith('区')].iterrows():
    k=r.key; cr=df.loc[k]; src=k; note='国勢調査2020の年齢構成×2025人口'
    if cr.HTKSYORI=='2' and isinstance(cr.HTKSAKI,str):
        cand=[x for x in df.index if x.startswith(k[:5]) and x[5:]==cr.HTKSAKI and df.loc[x,'HYOSYO']==cr.HYOSYO]
        if cand: src=cand[0]; note='秘匿のため合算先の年齢構成×2025人口'
    m,f=struct(src)
    if m.sum()+f.sum()==0:
        cs=k[:5]
        if cs not in citystruct: citystruct[cs]=struct(cs)
        m,f=citystruct[cs]; note='市町の年齢構成×2025人口'; nfall+=1
    p=r.pop2025 if pd.notna(r.pop2025) else 0.0
    sc=p/(m.sum()+f.sum()) if m.sum()+f.sum()>0 else 0
    town[k]=dict(hh=float(r.hh2020) if pd.notna(r.hh2020) else 0.0,m=list(m*sc),f=list(f*sc),b='C',note=note); nsub+=1
print('towns with data',len(town),'suburb',nsub,'fallback',nfall)
tot=sum(sum(t['m'])+sum(t['f']) for t in town.values()); print('total pop',round(tot))
# ---- geometry
G=json.load(open(U+'d0a60341-naika-map___.geojson',encoding='utf-8'))
rnd=lambda ring:[[round(x,5),round(y,5)] for x,y in ring]
out=[]; npts=0
for ft in G['features']:
    p=ft['properties']; k=str(p['key']); g=shape(ft['geometry']).simplify(0.00006,preserve_topology=True)
    polys=[g] if g.geom_type=='Polygon' else list(g.geoms)
    rings=[]
    for pg in polys:
        if pg.is_empty: continue
        rings.append([rnd(list(pg.exterior.coords))]+[rnd(list(h.coords)) for h in pg.interiors])
    npts+=sum(len(r) for pg in rings for r in pg)
    t=town.get(k)
    b=shape(ft['geometry']).bounds
    rec=dict(k=k,w=p['ward'],n=p.get('name') or '',bb=[round(b[0],5),round(b[1],5),round(b[2],5),round(b[3],5)],a=p.get('area_km2'),g=rings)
    if t: rec.update(hh=round(t['hh'],1),m=[round(x,2) for x in t['m']],f=[round(x,2) for x in t['f']],b=t['b'],nt=t['note'])
    out.append(rec)
print('features',len(out),'points',npts)
W=json.load(open(U+'f1ea687c-naika-map_____.geojson',encoding='utf-8')); wards=[]
for ft in W['features']:
    g=shape(ft['geometry']).simplify(0.0002); polys=[g] if g.geom_type=='Polygon' else list(g.geoms)
    wards.append(dict(w=ft['properties']['ward'],g=[rnd(list(pg.exterior.coords)) for pg in polys]))
# ---- clinics / hospitals
C=pd.read_csv(U+'3f41c04a-naika-map____.csv',dtype=str,encoding='utf-8-sig')
print(C.columns.tolist()); print(C.noncomp.notna().sum(), C.source.value_counts().to_dict() if 'source' in C else '')
def jl(x):
    try: return json.loads(x) if isinstance(x,str) and x.startswith('{') else {}
    except Exception: return {}
def clean(v): return '' if v in (None,'-','nan') else str(v)
def specs(lst,lim=8):
    out=[]
    for sp in lst or []:
        n=sp.get('name') if isinstance(sp,dict) else None
        if n and '看護' not in n and '薬剤師' not in n and n not in out: out.append(n)
    return '●'+'●'.join(out[:lim])+('ほか' if len(out)>lim else '') if out else ''
cl=[]
for _,r in C.iterrows():
    try: la,lo=float(r.lat),float(r.lng)
    except: continue
    if not la or not lo: continue
    nv=jl(r.navii); kk=jl(r.kk); nc=0
    if isinstance(r.noncomp,str) and r.noncomp: nc=2 if '医務室' in r.noncomp else 1
    doc=(nv.get('doctors') or {}).get('total'); pv=(nv.get('patients') or {}).get('day_avg'); pv=pv.get('outpatient') if isinstance(pv,dict) else pv
    cl.append(dict(n=r['name'],a=re.sub(r'^福岡県','',r.addr or ''),y=round(la,6),x=round(lo,6),d=r.depts if isinstance(r.depts,str) else '',b=int(float(r.beds)) if isinstance(r.beds,str) and r.beds not in('','nan') else 0,nc=nc,
        fo=clean(kk.get('founder') or nv.get('founder')),di=clean(kk.get('director') or nv.get('director')),dr=doc if doc is not None else '',pv=pv if pv is not None else '',dy=clean(kk.get('designated_raw')),sp=specs(nv.get('specialists'))))
    _is=jl(r.isei); _nm=lambda v: re.sub(r'[\s　]','',v or '')
    if _is.get('years') and _nm(_is.get('query')) and _nm(_is.get('query'))==_nm(cl[-1]['di']): cl[-1]['iy']=sorted(_is['years'])
H=pd.read_csv(U+'10717ae2-naika-map___.csv',dtype=str,encoding='utf-8-sig'); hs=[]
for _,r in H.iterrows():
    try: sp=json.loads(r.specialists) if isinstance(r.specialists,str) else []
    except Exception: sp=[]
    dc=jl(r.doctors).get('total')
    hs.append(dict(n=r['name'],a=re.sub(r'^福岡県','',r.addr),y=round(float(r.lat),6),x=round(float(r.lng),6),d=r.depts if isinstance(r.depts,str) else '',b=int(float(r.beds)),h=1,nc=0,fo='',di='',dr=dc if dc is not None else '',pv=float(r.day_out) if isinstance(r.day_out,str) and r.day_out not in('','nan') else '',dy='',sp=specs(sp,6)))
print('clinics',len(cl),'hospitals',len(hs))
import os; os.makedirs('/home/claude/web2/data',exist_ok=True)
def dump(name,arr):
    with open('/home/claude/web2/data/'+name,'w',encoding='utf-8') as f:
        f.write('[\n'+',\n'.join(json.dumps(a,ensure_ascii=False,separators=(',',':')) for a in arr)+'\n]')
    print(name,os.path.getsize('/home/claude/web2/data/'+name))
dump('towns.json',out); dump('wards.json',wards); dump('facilities.json',cl+hs)
print(C.depts.head(3).tolist())
