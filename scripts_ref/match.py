import json, re, unicodedata, pandas as pd
from collections import defaultdict, Counter
C=json.load(open('/home/claude/data/city2026.json'))
S=pd.read_csv('/mnt/user-data/uploads/e92c3943-naika-map___.csv',dtype=str,encoding='utf-8-sig')
for c in ['pop2020','pop2025','o65_2025','o75_2025','hh2025']: S[c]=pd.to_numeric(S[c],errors='coerce')
KAN='〇一二三四五六七八九'
def kan(n):
    n=int(n)
    if n<10: return KAN[n]
    if n<20: return '十'+(KAN[n%10] if n%10 else '')
    return KAN[n//10]+'十'+(KAN[n%10] if n%10 else '')
def norm(s):
    s=unicodedata.normalize('NFKC',str(s)); s=re.sub(r'\s','',s)
    s=re.sub(r'(\d+)丁目',lambda m:kan(m.group(1))+'丁目',s)
    s=s.replace('桧','檜').replace('洲','州').replace('ヶ','ケ').replace('ｹ','ケ').replace('の','ノ').replace('之','ノ')
    return s
city=[w for w in S.ward.unique() if w.endswith('区')]
Sc=S[S.ward.isin(city)].copy(); Sc['n']=Sc.name.map(lambda x:norm(x) if isinstance(x,str) else '')
print('site city towns',len(Sc),'named',(Sc.n!='').sum(),'suburb towns',len(S)-len(Sc))
idx=defaultdict(list)
for i,r in Sc.iterrows(): idx[(r.ward,r.n)].append(r.key)
def expand(name):
    # "A・B" / "X2・3丁目" / "X1~3丁目"
    name=unicodedata.normalize('NFKC',name)
    parts=[]
    for p in re.split(r'[・･]',name): parts.append(p)
    out=[]; base=None
    # handle 'X2・3丁目' -> parts ['X2','3丁目']
    for j,p in enumerate(parts):
        m=re.fullmatch(r'(.*?)(\d+)(丁目)?',p)
        if m and m.group(1): base=m.group(1)
        if re.fullmatch(r'\d+(丁目)?',p) and base: p=base+p
        if re.fullmatch(r'.*\d',p): p=p+'丁目'
        out.append(p)
    return out
res=[]; un=[]
for t in C:
    k=idx.get((t['ward'],norm(t['name'])))
    if k: res.append((t,[(t['name'],k)]) ); continue
    ex=expand(t['name']); ks=[(e,idx.get((t['ward'],norm(e)))) for e in ex]
    if len(ex)>1 and all(k for _,k in ks): res.append((t,ks))
    else:
        b=re.sub(r'[一二三四五六七八九十]+丁目$','',norm(t['name']))
        kb=idx.get((t['ward'],b))
        if kb and b!=norm(t['name']): res.append((t,[(t['name']+'→'+b,kb)]))
        else: un.append((t,ks))
print('matched',len(res),'of',len(C),' unmatched',len(un))
for t,ks in un[:60]: print('  ',t['ward'],t['name'],t['tot'][0],[ (e,bool(k)) for e,k in ks])
used=set(k for _,ks in res for _,kk in ks for k in kk)
left=Sc[~Sc.key.isin(used)]
print('site city towns not covered',len(left),'pop2025 sum',left.pop2025.sum())
print(left[left.pop2020>0][['key','ward','name','pop2020','pop2025']].sort_values('pop2020',ascending=False).to_string())
json.dump([(t['ward'],t['name'],[(e,k) for e,k in ks]) for t,ks in res],open('/home/claude/data/match.json','w'),ensure_ascii=False)
