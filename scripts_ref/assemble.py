import json, re, pandas as pd, numpy as np
from collections import defaultdict
exec(open('match.py').read().split("print('matched'")[0])   # C,S,Sc,idx,res,un
EXTRA='401350502'  # 大字田尻（2020年の区域）
for t,ks in un: res.append((t,[(t['name']+'→大字田尻(推定)',[EXTRA])]))
AG=['0_4','5_9','10_14','15_19','20_24','25_29','30_34','35_39','40_44','45_49','50_54','55_59','60_64','65_69','70_74','75_79','80_84','85_89','90_94','95_99','100_']
# ward age distribution for secret towns
wd=defaultdict(lambda:[np.zeros(21),np.zeros(21)])
for t in C:
    if not t['sec']: wd[t['ward']][0]+=t['m']; wd[t['ward']][1]+=t['f']
site=Sc.set_index('key')
acc=defaultdict(lambda:dict(hh=0.0,m=np.zeros(21),f=np.zeros(21),src=[],how=set()))
for t,ks in res:
    keys=[k for _,kk in ks for k in kk]
    if t['sec']:
        m=wd[t['ward']][0]/wd[t['ward']][0].sum()*t['tot'][1]; f=wd[t['ward']][1]/wd[t['ward']][1].sum()*t['tot'][2]; how='秘匿のため区の年齢構成で推定'
    else: m=np.array(t['m'],float); f=np.array(t['f'],float); how='そのまま'
    if len(keys)>1:
        w=np.array([site.loc[k,'pop2025'] if pd.notna(site.loc[k,'pop2025']) else np.nan for k in keys],float)
        if np.isnan(w).any() or w.sum()==0: w=np.array([site.loc[k,'pop2020'] for k in keys],float)
        if w.sum()==0: w=np.ones(len(keys))
        w=w/w.sum(); how='合算町を人口比で分割' if how=='そのまま' else how+'・分割'
    else: w=np.array([1.0])
    if '推定' in ks[0][0]: how='新しい町を2020年の区域に割当（推定）'
    elif '→' in ks[0][0] and how=='そのまま': how='丁目を2020年の町に合算'
    for k,wi in zip(keys,w):
        a=acc[k]; a['hh']+=t['hh']*wi; a['m']+=m*wi; a['f']+=f*wi; a['src'].append(t['name']); a['how'].add(how)
rows=[]
for _,r in S.iterrows():
    base=dict(key=r.key,ward=r.ward,name=r['name'] if isinstance(r['name'],str) else '')
    if r.key in acc:
        a=acc[r.key]; how=sorted(a['how']); how=how[0] if len(how)==1 else '／'.join(how)
        if len(a['src'])>1 and how=='そのまま': how='丁目を2020年の町に合算'
        d=dict(base,時点='2026-09-30',方法=how,市の町名='＋'.join(a['src']),世帯数=round(a['hh'],1),人口=round(a['m'].sum()+a['f'].sum(),1),男=round(a['m'].sum(),1),女=round(a['f'].sum(),1))
        for i,g in enumerate(AG): d['M'+g]=round(a['m'][i],2); d['F'+g]=round(a['f'][i],2)
    else:
        d=dict(base,時点='',方法='市内・人口なし' if r.ward.endswith('区') else '近郊（国勢調査データ待ち）',市の町名='')
    d['サイトpop2025']=r.pop2025; d['サイトpop2020']=r.pop2020
    rows.append(d)
O=pd.DataFrame(rows)
cols=['key','ward','name','時点','方法','市の町名','世帯数','人口','男','女']+['M'+g for g in AG]+['F'+g for g in AG]+['サイトpop2025','サイトpop2020']
O=O[cols]
O.to_csv('/home/claude/data/町丁別_性年齢5歳階級_福岡市2026.csv',index=False,encoding='utf-8-sig')
c=O[O.時点!='']
print('rows',len(O),'with data',len(c),'pop',round(c.人口.sum(),1),'(city 1,566,164) hh',round(c.世帯数.sum(),1),'(853,623)')
print(O.方法.value_counts().to_string())
print(c.groupby('ward').人口.sum().round(0).to_string())
x=c.dropna(subset=['サイトpop2025']).copy(); x['diff']=x.人口-x.サイトpop2025; x['pct']=x['diff']/x.サイトpop2025.replace(0,np.nan)*100
print('vs site pop2025: n',len(x),'sum site',x.サイトpop2025.sum(),'median |pct|',x.pct.abs().median().round(2))
print(x[(x.pct.abs()>15)&(x['diff'].abs()>150)][['ward','name','人口','サイトpop2025','方法','市の町名']].to_string())
print(c[c.方法.str.contains('推定|合算|分割')][['ward','name','人口','サイトpop2025','サイトpop2020','方法','市の町名']].to_string())
