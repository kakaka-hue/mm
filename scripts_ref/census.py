import pandas as pd, numpy as np, io
raw=open('/home/claude/census/tblT001082C40.txt','rb').read().decode('cp932')
L=raw.split('\n'); df=pd.read_csv(io.StringIO('\n'.join([L[0]]+L[2:])),dtype=str)
S=pd.read_csv('/mnt/user-data/uploads/e92c3943-naika-map___.csv',dtype=str,encoding='utf-8-sig')
for c in ['pop2020','pop2025','hh2025','hh2020']: S[c]=pd.to_numeric(S[c],errors='coerce')
sub=S[~S.ward.str.endswith('区')]
d=df.set_index('KEY_CODE')
print('census rows',len(df),'suburb site towns',len(sub),'key found',sub.key.isin(d.index).sum())
miss=sub[~sub.key.isin(d.index)]; print(miss[['key','ward','name','pop2020']].head(10).to_string())
m=sub[sub.key.isin(d.index)]
x=d.loc[m.key]
print('HTKSYORI',x.HTKSYORI.value_counts().to_dict(),'GASSAN notnull',x.GASSAN.notna().sum(),'HTKSAKI notnull',x.HTKSAKI.notna().sum())
tot=pd.to_numeric(x.T001082001,errors='coerce'); print('census total sum',tot.sum(),'site pop2020 sum',m.pop2020.sum(),'site pop2025 sum',m.pop2025.sum(),'pop2025 notnull',m.pop2025.notna().sum(), 'hh2025 notnull',m.hh2025.notna().sum(),'hh2020 sum',m.hh2020.sum())
print(x[x.HTKSYORI!='0'].iloc[:5,:12].to_string())
print((tot.values==m.pop2020.values).mean())
