import xlrd, re, json, sys, unicodedata
SRC='/mnt/user-data/uploads/f0448fe0-kousyoucyou5sai_202609.xls'
wb=xlrd.open_workbook(SRC)
z=lambda s: re.sub(r'[\s　]','',str(s)) if s is not None else ''
towns=[]
WARD={'東':'東区','博多':'博多区','中央':'中央区','南':'南区','城南':'城南区','早良':'早良区','西':'西区'}
for sh in wb.sheets():
    if sh.name.startswith('ご案内'): continue
    ward=WARD[re.sub(r'\d+$','',sh.name)]
    R=[[sh.cell_value(r,c) for c in range(sh.ncols)] for r in range(sh.nrows)]
    for i,row in enumerate(R):
        cols=[c for c,v in enumerate(row) if z(v)=='総数']
        if not cols: continue
        for c in cols:
            name=z(R[i-1][c+1]) if c+1<len(R[i-1]) else ''
            if not name: continue
            t=dict(ward=ward,name=name,hh=None,tot=None,m=[],f=[],sec=False)
            for k in range(i+1,min(i+28,len(R))):
                lab=unicodedata.normalize('NFKC',z(R[k][1]))
                def v(j):
                    x=R[k][c+j]
                    if isinstance(x,str):
                        xs=x.strip()
                        if xs in('x','X','ｘ','Ｘ'): t['sec']=True; return None
                        if xs in('','－','-','―'): return 0
                        return int(float(xs))
                    return int(x)
                if lab=='世帯数': t['hh']=v(0)
                elif lab=='人口総数': t['tot']=[v(0),v(1),v(2)]
                elif (re.fullmatch(r'\d+~\d+歳?',lab) or re.fullmatch(r'\d+[〜～-]\d+歳?',lab) or lab=='100歳以上') and len(t['m'])<21 and not re.match(r'(0[~〜～-]14|15[~〜～-]64)',lab):
                    v(0); t['m'].append(v(1)); t['f'].append(v(2))
            towns.append(t)
bad=[t['name'] for t in towns if len(t['m'])!=21]
ok=[t for t in towns if not t['sec']]
mis=[t['name'] for t in ok if sum(t['m'])!=t['tot'][1] or sum(t['f'])!=t['tot'][2]]
print('towns',len(towns),'secret',sum(t['sec'] for t in towns),'len!=21',bad[:5],'sum mismatch',mis[:5])
print('pop',sum(t['tot'][0] for t in towns),'hh',sum(t['hh'] for t in towns))
from collections import Counter
print(Counter(t['ward'] for t in towns))
json.dump(towns,open('/home/claude/data/city2026.json','w'),ensure_ascii=False)
