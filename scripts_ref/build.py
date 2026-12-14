import sys, json
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
sys.path.insert(0,'/home/claude/scripts')
from chk import load
import deptdata as dd
FN='ＭＳ Ｐゴシック'
def F(**k): return Font(name=FN, size=k.pop('size',10), **k)
thin=Side(style='thin'); hair=Side(style='hair')
BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
YEL=PatternFill('solid',fgColor='FFFF00'); GRN=PatternFill('solid',fgColor='E2EFDA'); GRY=PatternFill('solid',fgColor='F2F2F2')
BLUE='0000FF'
AG=['０～４歳','５～９','10～14','15～19','20～24','25～29','30～34','35～39','40～44','45～49','50～54','55～59','60～64','65～69','70～74','75～79','80～84','85～89','90～94','95～99','100歳以上']
CL=['0-4','5-14','15-24','25-34','35-44','45-54','55-64','65-74','75以上']
CLIDX=[(0,0),(1,2),(3,4),(5,6),(7,8),(9,10),(11,12),(13,14),(15,20)]
RATES=[
 ('福岡県 令和5年(2023)',[4905,3510,1672,1349,1561,2154,3170,6030,8417],[5139,2692,1993,2868,2811,3489,4440,6624,8009],'令和5年患者調査 都道府県編 第36表 受療率（人口10万対），入院－外来・施設の種類×性・年齢階級（10歳）×都道府県別／福岡・外来（一般診療所）。75以上は「75歳以上（再掲）」'),
 ('全国 令和5年(2023)',[5205,3258,1311,1214,1495,1893,2843,4895,6716],[4937,2898,1926,2585,2638,2961,3826,5654,7113],'同上／全国・外来（一般診療所）'),
 ('福岡県 平成20年(2008)',[6213,2769,860,925,1262,1775,3436,6389,10793],[5435,2204,1520,2608,2543,2502,4362,8187,11521],'平成20年患者調査 閲覧第129表 受療率（人口10万対），入院－外来（初診－再来）・施設の種類×性・年齢階級×都道府県別／福岡・外来（一般診療所）。元資料(2018年作成)が使用していた率'),
 ('全国 平成20年(2008)',[4816,2044,841,961,1232,1652,2610,4734,6914],[4575,1838,1371,1995,1964,2197,3394,6057,7611],'同上／全国・外来（一般診療所）'),
]
DEPT=[('内科',90.4),('循環器科',4.0),('呼吸器科',0.6),('消化器科（胃腸科）',9.9),('神経内科',0.7),('心療内科',0.5),('小児科',8.6),('精神科',3.8),('神経科',0.4),('外科',16.8),('整形外科',40.0),('脳神経外科',2.6),('心臓血管外科',0.0),('呼吸器外科',0.0),('形成外科',0.5),('美容外科',0.2),('小児外科',0.0),('皮膚科',6.1),('泌尿器科',2.8),('産婦人科',3.6),('産科',1.2),('婦人科',1.0),('耳鼻咽喉科',7.5),('気管食道科',0.0),('眼科',1.3),('肛門科',0.5),('性病科',0.0),('放射線科',0.2),('麻酔科',0.6),('リハビリテーション科',0.4),('アレルギー科',0.3),('リウマチ科',0.5),('歯科',0.1),('小児歯科',0.0),('矯正歯科',0.0),('歯科口腔外科',0.0),('単科',67.6)]
FAC=[
 ('A','医）敬天会 武田病院','西区拾六町4-45-1','医）敬天会','武田正勝','','3.2人','内科 循環器科 外科 リハビリテーション科','30台','療養118床','','平成15年1月10日',''),
 ('B','医）三裕会 拾六町病院','西区拾六町2-23-1','医）三裕会','三宅與四男','89歳','3.5人','内科','15台','療養62床','5.2人','平成17年1月1日',''),
 ('C','福岡リハビリテーション病院','西区野方7-770','医）大乗会','木原 亨','','10人','内科 リウマチ科 整形外科 形成外科 脳神経外科 歯科 リハビリテーション科 神経内科 麻酔科 消化器内科 循環器内科','有料100台','一般168人 療養60床','448人','昭和55年10月20日',''),
 ('D','村上華林堂病院','西区戸切2-14-45','医財）華林会','司城博志','','22.4人','内科 呼吸器科 消化器科 循環器科 外科 整形外科 眼科 リハビリテーション科 放射線科 神経内科','30台','一般160床','217.7人 在宅11.2人','平成7年4月1日',''),
 ('1','戸髙内科呼吸器科クリニック','西区福重3-21-3 西南ビル1F','戸髙憲二','戸髙憲二','','1人','内科 呼吸器科','8台','0','30人','平成15年8月12日',''),
 ('2','ふなこしクリニック','西区福重1丁目3-1','船越泰子','船越泰子','','1人','内科 消化器科 呼吸器科','11台','12','18人','平成4年3月18日','●消化器病専門医（（財）日本消化器病学会）'),
 ('3','医）高森外科・内科','西区橋本1-10-35','医）高森外科・内科','高森義博','','2人','内科 外科 整形外科 歯科 リハビリテーション科 消化器内科 胃腸内科','16台','一般13床 療養6床','','平成19年6月1日','●整形外科専門医（（社）日本整形外科学会）'),
 ('4','医）尚生会 松口胃腸科･外科医院','西区野方1-26-12','医）尚生会 松口胃腸科･外科医院','松口宰邦','','2人','外科 内科・胃腸科 人工透析 リハビリテーション科','25台','一般4床','40人','平成5年4月1日','●麻酔科専門医（（社）日本麻酔科学会）●外科専門医（（社）日本外科学会）●消化器病専門医（（財）日本消化器病学会）●消化器外科専門医（有限責任中間法人日本消化器外科学会）'),
 ('5','ゆう内科クリニック','西区野方1-20-10','兪 孝一','兪 孝一','','1人','内科','5台','0','27人','平成11年12月20日','●肝臓専門医（（社）日本肝臓学会）●消化器病専門医（（財）日本消化器病学会）'),
 ('6','りゅう・たけだクリニック','西区野方6-26-6','武田韻諭','武田韻諭','','1人','内科 アレルギー科','25台','0','80人','平成19年8月1日','●ｱﾚﾙｷﾞ-専門医（（社）日本ｱﾚﾙｷﾞｰ学会）'),
 ('7','医）緒方内科医院','西区橋本2-17-31','医）緒方内科医院','緒方佳晃','80歳','2人','内科 胃腸科','8台','0','60人','平成15年3月17日','●糖尿病専門医（（社）日本糖尿病学会）'),
 ('8','ローズスキンクリニック','西区橋本2-27-2 木の葉モール橋本2F','師井美樹','師井美樹','','1.5人','内科 形成外科 美容外科 皮膚科','1500台','0','','平成23年9月2日','●形成外科専門医（（社）日本形成外科学会）'),
]
def build(path, title, towns, rateset, popnote, deptset):
    wb=Workbook()
    # ---------- data sheet
    d=wb.active; d.title='町別人口'
    hdr=['町名（キー）','時点','世帯数']+['男 '+a for a in AG]+['女 '+a for a in AG]+['備考']
    for c,h in enumerate(hdr,1):
        x=d.cell(1,c,h); x.font=F(bold=True,size=9); x.fill=GRY; x.alignment=Alignment(wrap_text=True,vertical='center')
    rows=[]
    for t in load('/home/claude/work/west2026.txt'): rows.append((t['name'],'令和8年9月末',t))
    for t in load('/home/claude/work/west2017_10.txt'): rows.append(('【H29】'+t['name'],'平成29年9月末',t))
    for r,(key,when,t) in enumerate(rows,2):
        d.cell(r,1,key); d.cell(r,2,when); d.cell(r,3,t['hh'])
        if t['sec']:
            d.cell(r,46,f"年齢別は秘匿（x）。総数のみ公表：男{t['mt']}・女{t['ft']}。集計には入りません")
        else:
            for i in range(21): d.cell(r,4+i,t['m'][i]); d.cell(r,25+i,t['f'][i])
        for c in range(1,47): d.cell(r,c).font=F(size=9)
    NR=len(rows)+1; DEND=NR+40   # 余白40行（町の追加用）
    d.cell(NR+2,1,'↑ここから下に行を追加できます（他区の町など）。A列の町名が「設定」シートの選択肢になります。').font=F(size=9,color='FF0000')
    d.cell(NR+3,1,'出典：福岡市「登録人口（公称町別）住民基本台帳（日本人）男女別・年齢別人口及び世帯数」各年9月末現在。外国人は含まない。').font=F(size=9)
    d.cell(NR+4,1,'https://www.city.fukuoka.lg.jp/soki/tokeichosa/shisei/toukei/jinkou/tourokujinkou/TourokuJinko_machibetu.html').font=F(size=9)
    d.freeze_panes='D2'; d.column_dimensions['A'].width=24; d.column_dimensions['B'].width=14
    for c in range(3,46): d.column_dimensions[L(c)].width=6.5
    d.row_dimensions[1].height=40
    DM=f"町別人口!$D$2:$X${NR}"; DF=f"町別人口!$Y$2:$AS${NR}"; DH=f"町別人口!$C$2:$C${NR}"; DK=f"町別人口!$A$2:$A${NR}"
    # ---------- rates
    rs=wb.create_sheet('受療率')
    rs['A1']='受療率（人口10万対）― 外来・一般診療所、性・年齢階級別'; rs['A1'].font=F(bold=True,size=12)
    rs['A2']='出典：厚生労働省「患者調査」（e-Stat）。1日あたりの推計外来患者数÷人口×10万。青字は入力値（転記）。'; rs['A2'].font=F(size=9)
    rs.cell(4,1,'セット名').font=F(bold=True)
    for i,c in enumerate(CL):
        rs.cell(3,2+i,'男' if i==0 else None); rs.cell(3,11+i,'女' if i==0 else None)
        rs.cell(4,2+i,c).font=F(bold=True); rs.cell(4,11+i,c).font=F(bold=True)
    rs['B3'].font=F(bold=True); rs['K3'].font=F(bold=True); rs.cell(4,20,'出典・注').font=F(bold=True)
    for r,(nm,m,f,src) in enumerate(RATES,5):
        rs.cell(r,1,nm).font=F()
        for i in range(9):
            a=rs.cell(r,2+i,m[i]); a.font=F(color=BLUE); a.number_format='#,##0'
            b=rs.cell(r,11+i,f[i]); b.font=F(color=BLUE); b.number_format='#,##0'
        rs.cell(r,20,src).font=F(size=9)
    for r in range(4,9):
        for c in range(1,20): rs.cell(r,c).border=BOX
    rs.column_dimensions['A'].width=24; rs.column_dimensions['T'].width=120
    RN=f"受療率!$A$5:$A$8"; RM=f"受療率!$B$5:$J$8"; RF=f"受療率!$K$5:$S$8"
    # ---------- settings
    s=wb.create_sheet('設定',0)
    s['A1']='診療圏調査 設定（黄色のセルだけ入力）'; s['A1'].font=F(bold=True,size=14)
    s['A3']='案件名'; s['B3']=title
    s['A4']='人口の時点（注記用）'; s['B4']=popnote
    s['A5']='受療率セット'; s['B5']=rateset
    for a in ('B3','B4','B5'): s[a].fill=YEL; s[a].font=F(color=BLUE)
    for a in ('A3','A4','A5'): s[a].font=F(bold=True)
    dv=DataValidation(type='list',formula1=f"={RN}",allow_blank=False); s.add_data_validation(dv); dv.add('B5')
    for c,h in enumerate(['No','町名（▼から選択）','按分率','データ行（自動）','人口総数（自動）','按分後人口（自動）','備考（自動）'],1):
        x=s.cell(8,c,h); x.font=F(bold=True); x.fill=GRY; x.border=BOX; x.alignment=Alignment(horizontal='center')
    dvt=DataValidation(type='list',formula1=f"=町別人口!$A$2:$A${DEND}",allow_blank=True); s.add_data_validation(dvt)
    for i in range(10):
        r=9+i; s.cell(r,1,i+1)
        nm,p=towns[i] if i<len(towns) else (None,None)
        a=s.cell(r,2,nm); a.fill=YEL; a.font=F(color=BLUE); dvt.add(a)
        b=s.cell(r,3,p); b.fill=YEL; b.font=F(color=BLUE); b.number_format='0%'
        s.cell(r,4,f'=IF(B{r}="","",IFERROR(MATCH(B{r},町別人口!$A$2:$A${DEND},0),"町名なし"))')
        s.cell(r,5,f'=IF(ISNUMBER(D{r}),SUM(INDEX(町別人口!$D$2:$AS${DEND},D{r},0)),"")').number_format='#,##0'
        s.cell(r,6,f'=IF(ISNUMBER(D{r}),E{r}*C{r},"")').number_format='#,##0.0'
        s.cell(r,7,f'=IF(ISNUMBER(D{r}),IF(INDEX(町別人口!$AT$2:$AT${DEND},D{r})="","",INDEX(町別人口!$AT$2:$AT${DEND},D{r})),"")')
        for c in range(1,8): s.cell(r,c).border=BOX; 
        for c in (1,4,5,6,7): s.cell(r,c).font=F()
    s['A19']='計'; s['A19'].font=F(bold=True); s['F19']='=SUM(F9:F18)'; s['F19'].number_format='#,##0.0'; s['F19'].font=F(bold=True)
    notes=['【使い方】',
     '1. 町名を▼から選び、按分率（その町の人口のうち診療圏に入れる割合）を入れる。最大10町。',
     '2. 受療率セットを選ぶ（福岡県／全国、令和5年／平成20年）。',
     '3. 「人口集計」「推定患者数」シートが自動で計算される。そのまま印刷（PDF保存）できる。',
     '4. 競合で割る場合は「推定患者数」シートの既存競合数（黄色）に軒数を入れる。推定患者数＝需要÷（競合数＋1）。',
     '5. 「医療施設リスト」は手入力。医療情報ネット（ナビイ）等で最新化する。',
     '【注意】',
     '・按分率は判断値（自動計算ではない）。地図の円と町の重なりを見て決める。',
     '・「町別人口」には令和8年9月末の西区全町と、元資料検算用の平成29年9月末10町（【H29】付き）が入っている。他区は同シートに行を追加する。',
     '・診療科目別は受療率ではなく、医療施設調査の「診療所の外来患者延数（9月中）」の科別シェアで総数を割り振っている。元資料は平成14年・主たる診療科目別（単科の診療所は「単科」に一括）。最新版は令和5年で、単科の診療所を各科に合算。','・このシェアは「診療所の看板（主たる科）」で分けたもので、患者の病気別ではない。',
     '・人口は日本人のみ（外国人は町別集計が公表されていない）。']
    for i,t in enumerate(notes): 
        s.cell(21+i,1,t).font=F(bold=t.startswith('【'),size=10)
    s.column_dimensions['A'].width=22; s.column_dimensions['B'].width=30; s.column_dimensions['C'].width=9
    s.column_dimensions['D'].width=14; s.column_dimensions['E'].width=16; s.column_dimensions['F'].width=18; s.column_dimensions['G'].width=60
    # ---------- population sheet
    p=wb.create_sheet('人口集計',1)
    HM,HF=27,28  # AA, AB : 按分後（丸め前）男・女
    def block(top, idx0):
        p.cell(top,10,'公称町別階層別人口集計表').font=F(bold=True,size=14)
        p.cell(top+2,1,'=設定!$B$3').font=F(bold=True,size=12)
        lab=['世帯数','人口総数',None]+AG+['（再掲）','０～14歳','15～64歳','65歳以上']
        R0=top+5  # 世帯数 row
        for k in range(5):
            c0=6+3*k; sr=9+idx0+k
            x=p.cell(top+2,c0+1,f'=IF(設定!$B${sr}="","",設定!$C${sr})'); x.number_format='0%'; x.alignment=Alignment(horizontal='center'); x.font=F()
            x=p.cell(top+3,c0,f'=IF(設定!$B${sr}="","",SUBSTITUTE(設定!$B${sr},"【H29】",""))'); x.font=F(bold=True); x.alignment=Alignment(horizontal='center')
            p.merge_cells(start_row=top+3,start_column=c0,end_row=top+3,end_column=c0+2)
            for j,h in enumerate(['総　数','男','女']): 
                y=p.cell(top+4,c0+j,h); y.alignment=Alignment(horizontal='center'); y.font=F()
        for j,h in enumerate(['総　数','男','女']): 
            y=p.cell(top+4,2+j,h); y.alignment=Alignment(horizontal='center'); y.font=F()
        for i,l in enumerate(lab):
            r=R0+i
            if l is None: continue
            p.cell(r,1,l).font=F(); p.cell(r,5,l).font=F()
        ageR=[R0+3+i for i in range(21)]
        for k in range(5):
            c0=6+3*k; sr=9+idx0+k; D=f'設定!$D${sr}'
            p.cell(R0,c0,f'=IF(ISNUMBER({D}),INDEX(町別人口!$C$2:$C${DEND},{D}),"")')
            for i,r in enumerate(ageR):
                p.cell(r,c0+1,f'=IF(ISNUMBER({D}),INDEX(町別人口!$D$2:$X${DEND},{D},{i+1})+0,"")')
                p.cell(r,c0+2,f'=IF(ISNUMBER({D}),INDEX(町別人口!$Y$2:$AS${DEND},{D},{i+1})+0,"")')
                p.cell(r,c0,f'=IF(ISNUMBER({D}),{L(c0+1)}{r}+{L(c0+2)}{r},"")')
            for j in range(3):
                cl=L(c0+j)
                p.cell(R0+1,c0+j,f'=IF(ISNUMBER({D}),SUM({cl}{ageR[0]}:{cl}{ageR[-1]}),"")')
                p.cell(R0+25,c0+j,f'=IF(ISNUMBER({D}),SUM({cl}{ageR[0]}:{cl}{ageR[2]}),"")')
                p.cell(R0+26,c0+j,f'=IF(ISNUMBER({D}),SUM({cl}{ageR[3]}:{cl}{ageR[12]}),"")')
                p.cell(R0+27,c0+j,f'=IF(ISNUMBER({D}),SUM({cl}{ageR[13]}:{cl}{ageR[-1]}),"")')
        return R0, ageR
    R0a,ageA=block(1,0); R0b,ageB=block(37,5)
    # helper (unrounded weighted) next to block 1
    p.cell(R0a-1,HM,'按分後・男（丸め前）').font=F(size=8); p.cell(R0a-1,HF,'按分後・女（丸め前）').font=F(size=8); p.cell(R0a-1,29,'按分後・世帯').font=F(size=8)
    def wsum(rA,rB,off):
        parts=[]
        for k in range(5):
            parts.append(f'設定!$C${9+k}*N({L(6+3*k+off)}{rA})'); parts.append(f'設定!$C${14+k}*N({L(6+3*k+off)}{rB})')
        return '='+'+'.join(parts)
    for i in range(21):
        p.cell(ageA[i],HM,wsum(ageA[i],ageB[i],1)); p.cell(ageA[i],HF,wsum(ageA[i],ageB[i],2))
    p.cell(R0a,29,wsum(R0a,R0b,0))
    AA,AB=L(HM),L(HF)
    for (R0,ageR) in ((R0a,ageA),(R0b,ageB)):
        p.cell(R0,2,f'=ROUND($AC${R0a},0)')
        for i,r in enumerate(ageR):
            ra=ageA[i]
            p.cell(r,3,f'=ROUND(${AA}${ra},0)'); p.cell(r,4,f'=ROUND(${AB}${ra},0)'); p.cell(r,2,f'=ROUND(${AA}${ra}+${AB}${ra},0)')
        for (rr,a,b) in ((R0+1,0,20),(R0+25,0,2),(R0+26,3,12),(R0+27,13,20)):
            sa=f'SUM(${AA}${ageA[a]}:${AA}${ageA[b]})'; sb=f'SUM(${AB}${ageA[a]}:${AB}${ageA[b]})'
            p.cell(rr,3,f'=ROUND({sa},0)'); p.cell(rr,4,f'=ROUND({sb},0)'); p.cell(rr,2,f'=ROUND({sa}+{sb},0)')
        for r in range(R0,R0+28):
            for c in range(1,21):
                x=p.cell(r,c); x.number_format='#,##0'; x.font=F() if c not in (1,5) else F()
                x.border=Border(left=thin if c in (1,2,5,6,9,12,15,18) else hair, right=thin if c in (4,20) else None, top=hair, bottom=hair)
        p.cell(R0+29,14,'="※"&設定!$B$4&" 福岡市住民基本台帳による。"').font=F(size=9)
    for c,wd in zip(range(1,21),[11,8,8,8,11]+[7.5]*15): p.column_dimensions[L(c)].width=wd
    for c in (HM,HF,29): p.column_dimensions[L(c)].width=16
    p.page_setup.orientation='landscape'; p.page_setup.paperSize=8; p.print_area='A1:T71'
    p.sheet_properties.pageSetUpPr.fitToPage=True; p.page_setup.fitToWidth=1; p.page_setup.fitToHeight=0
    from openpyxl.worksheet.pagebreak import Break
    p.row_breaks.append(Break(id=36))
    # ---------- estimate sheet
    e=wb.create_sheet('推定患者数',2)
    e['A1']='=設定!$B$3'; e['A1'].font=F(size=11)
    for c,h in enumerate(['■推定患者数','男','女','外来 診療所 男','外来 診療所 女','総数'],1):
        x=e.cell(3,c,h); x.font=F(bold=(c==1)); x.fill=GRN if c==1 else PatternFill(); x.border=BOX; x.alignment=Alignment(horizontal='center')
    e.cell(3,8,'受療率 男').font=F(size=9); e.cell(3,9,'受療率 女').font=F(size=9); e.cell(2,8,'（人口10万対・自動参照）').font=F(size=9)
    for i,(cl,(a,b)) in enumerate(zip(CL,CLIDX)):
        r=4+i
        x=e.cell(r,1,cl); x.fill=GRN; x.alignment=Alignment(horizontal='center'); x.font=F()
        e.cell(r,2,f'=SUM(人口集計!${AA}${ageA[a]}:${AA}${ageA[b]})').number_format='#,##0'
        e.cell(r,3,f'=SUM(人口集計!${AB}${ageA[a]}:${AB}${ageA[b]})').number_format='#,##0'
        e.cell(r,8,f'=INDEX({RM},MATCH(設定!$B$5,{RN},0),{i+1})').number_format='#,##0'
        e.cell(r,9,f'=INDEX({RF},MATCH(設定!$B$5,{RN},0),{i+1})').number_format='#,##0'
        e.cell(r,4,f'=B{r}*H{r}/100000').number_format='0.0'; e.cell(r,5,f'=C{r}*I{r}/100000').number_format='0.0'
        e.cell(r,6,f'=D{r}+E{r}').number_format='0.0'
        for c in range(1,7): e.cell(r,c).border=BOX; e.cell(r,c).font=F()
        for c in (8,9): e.cell(r,c).font=F(size=9,color='008000')
    for c,col in zip(range(2,7),'BCDEF'):
        x=e.cell(13,c,f'=SUM({col}4:{col}12)'); x.number_format='#,##0' if c<4 else '0.0'; x.border=BOX; x.font=F()
    for c,h in enumerate(['■診療科目別分類','診療所\n入院比率','外来比率','既存競合数','推定患者数'],1):
        x=e.cell(15,c,h); x.font=F(bold=(c==1)); x.border=BOX; x.alignment=Alignment(wrap_text=True,vertical='bottom'); 
        if c==1: x.fill=GRN
    e.row_dimensions[15].height=27
    e.cell(15,7,'構成比（自動）').font=F(size=9,bold=True)
    e.cell(15,8,'外来患者延数\n主たる診療科目').font=F(size=9,bold=True); e.cell(15,9,'外来患者延数\n単科').font=F(size=9,bold=True)
    e.cell(15,8).alignment=Alignment(wrap_text=True); e.cell(15,9).alignment=Alignment(wrap_text=True)
    r0=16
    if deptset=='H14':
        DEPT=[(n,v,None) for n,v in dd.H14]; DTOT=dd.H14_TOTAL
        e.cell(14,7,'出典：平成14年医療施設調査 上巻第98表（9月中の外来患者延数、主たる診療科目別）。元資料と同じ').font=F(size=9)
    else:
        DEPT=dd.R5; DTOT=dd.R5_TOTAL
        e.cell(14,7,'出典：令和5年医療施設調査 全国編第146表（主たる診療科目）＋第147表（単科）。単科の診療所を各科に合算').font=F(size=9)
    for i,(nm,v,v2) in enumerate(DEPT):
        r=r0+i
        e.cell(r,1,nm).font=F(); e.cell(r,2).border=BOX
        h=e.cell(r,8,v); h.font=F(color=BLUE,size=9); h.number_format='#,##0'
        if v2 is not None:
            k=e.cell(r,9,v2); k.font=F(color=BLUE,size=9); k.number_format='#,##0'
        g=e.cell(r,7,f'=(H{r}+N(I{r}))/{DTOT}'); g.font=F(size=9); g.number_format='0.00%'
        e.cell(r,3,f'=$F$13*G{r}').number_format='0.0'
        dcell=e.cell(r,4); dcell.fill=YEL; dcell.font=F(color=BLUE)
        e.cell(r,5,f'=C{r}/(N(D{r})+1)').number_format='0.0'
        for c in range(1,6): e.cell(r,c).border=BOX; 
        e.cell(r,3).font=F(); e.cell(r,5).font=F()
    rt=r0+len(DEPT)
    e.cell(rt,1,'総数').alignment=Alignment(horizontal='center'); e.cell(rt,1).font=F()
    e.cell(rt,3,f'=SUM(C{r0}:C{rt-1})').number_format='0.0'; e.cell(rt,5,f'=SUM(E{r0}:E{rt-1})').number_format='0.0'
    e.cell(rt,7,f'=SUM(G{r0}:G{rt-1})').number_format='0.00%'; e.cell(rt,7).font=F(size=9)
    for c in range(1,6): e.cell(rt,c).border=BOX; e.cell(rt,c).font=F()
    e.cell(rt+3,1,'※診療科目別は医療施設調査の一般診療所外来患者延数（'+('平成14年・主たる診療科目別' if deptset=='H14' else '令和5年・主たる診療科目＋単科')+'）の構成比で按分。').font=F(size=9)
    e.cell(rt+1,1,'="※患者調査（"&設定!$B$5&"・外来・一般診療所）、"&設定!$B$4&" 福岡市住民基本台帳を基に算出。"').font=F(size=9)
    e.cell(rt+2,1,'※既存競合数を入れた科は 推定患者数＝外来需要÷（競合数＋1）。空欄なら需要そのまま。').font=F(size=9)
    for c,wd in zip(range(1,10),[24,12,12,14,14,12,14,14,14]): e.column_dimensions[L(c)].width=wd
    e.page_setup.orientation='portrait'; e.page_setup.paperSize=9; e.print_area=f'A1:F{rt+3}'
    e.sheet_properties.pageSetUpPr.fitToPage=True; e.page_setup.fitToWidth=1; e.page_setup.fitToHeight=1
    # ---------- facilities
    f=wb.create_sheet('医療施設リスト',3)
    f['A1']='内科'; f['M1']='西区野方 周辺'; f['M1'].alignment=Alignment(horizontal='right')
    hd=['番号','施設名','所在地','開設者','管理者','院長の年齢\n2010年','医師数','診療科目','駐車場','病床','患者数\n（外来／日）','開設年月日','備考']
    for c,h in enumerate(hd,1):
        x=f.cell(2,c,h); x.font=F(size=9); x.border=BOX; x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    f.row_dimensions[2].height=36
    for i,row in enumerate(FAC):
        r=3+i; f.row_dimensions[r].height=40
        for c,v in enumerate(row,1):
            x=f.cell(r,c,v); x.font=F(size=9); x.border=BOX; x.alignment=Alignment(vertical='center',wrap_text=True,horizontal='center' if c in (1,6,7,9,10,11,12) else 'left')
        n=f.cell(r,1); n.font=Font(name=FN,size=14,bold=True,color='FFFFFF'); n.fill=PatternFill('solid',fgColor='00A651' if row[0].isalpha() else 'FF0000')
    f.cell(3+len(FAC)+1,1,'※元資料（2013年10月作成）の内容を転記。開廃業・院長交代・診療科は医療情報ネット（ナビイ）、九州厚生局の届出受理医療機関名簿で最新化してください。A〜Dは病院、数字は診療所。').font=F(size=9,color='FF0000')
    for c,wd in zip(range(1,14),[6,26,22,20,11,9,8,38,9,12,11,15,34]): f.column_dimensions[L(c)].width=wd
    f.page_setup.orientation='landscape'; f.page_setup.paperSize=9; f.sheet_properties.pageSetUpPr.fitToPage=True; f.page_setup.fitToWidth=1; f.page_setup.fitToHeight=1
    # ---------- sources & method
    g=wb.create_sheet('出典と計算方法')
    E='https://www.e-stat.go.jp/stat-search/file-download?statInfId=%s&fileKind=1'
    CITY='https://www.city.fukuoka.lg.jp/soki/tokeichosa/shisei/toukei/jinkou/tourokujinkou/'
    h14=(deptset=='H14')
    SRC=[
     ('町別人口（令和8年9月末・西区152町）','町別人口シート','福岡市 登録人口（公称町別）住民基本台帳（日本人）男女別・年齢別人口及び世帯数 令和8年9月末現在',CITY+'documents/kousyoucyou5sai_202609.xls', not h14),
     ('町別人口（平成29年9月末・元資料の10町）','町別人口シート（【H29】付きの行）','同上 平成29年9月末現在',CITY+'documents/kousyoucyou5sai_201709.xlsx', h14),
     ('町別人口の掲載ページ（各年のファイル一覧・注記）','—','福岡市 登録人口（公称町別）',CITY+'TourokuJinko_machibetu.html', True),
     ('受療率 福岡県・全国 令和5年','受療率シート 5〜6行目','厚生労働省 令和5年患者調査 都道府県編 第36表 受療率（人口10万対），入院－外来・施設の種類×性・年齢階級（10歳）×都道府県別',E%'000040234480', not h14),
     ('受療率 福岡県・全国 平成20年','受療率シート 7〜8行目','厚生労働省 平成20年患者調査 閲覧第129表 受療率（人口10万対），入院－外来（初診－再来）・施設の種類×性・年齢階級×都道府県別',E%'000006005952', h14),
     ('患者調査の表一覧（令和5年 都道府県編）','—','e-Stat 患者調査 令和5年 都道府県編','https://www.e-stat.go.jp/stat-search/files?toukei=00450022&tstat=000001224321&tclass1=000001224323&layout=datalist&cycle=7', not h14),
     ('患者調査の表一覧（平成20年 閲覧）','—','e-Stat 患者調査 平成20年 閲覧（報告書非掲載表）','https://www.e-stat.go.jp/stat-search/files?lid=000001060268&layout=datalist', h14),
     ('診療科目別シェア 平成14年（元資料と同じ）','推定患者数シート H列','厚生労働省 平成14年医療施設調査 上巻 第98表 一般診療所の患者数，診療状況・診療科目（主たる診療科目）・病床の有無別（9月中の外来患者延数）',E%'000002490840', h14),
     ('診療科目別シェア 令和5年・主たる診療科目','推定患者数シート H列','厚生労働省 令和5年医療施設調査 全国編 第146表 一般診療所の患者数，診療科目（主たる診療科目）・病床の有無別',E%'000040222726', not h14),
     ('診療科目別シェア 令和5年・単科','推定患者数シート I列','厚生労働省 令和5年医療施設調査 全国編 第147表 一般診療所の患者数，診療科目（単科）・病床の有無別',E%'000040222727', not h14),
     ('医療施設調査の表一覧','—','e-Stat 医療施設調査','https://www.e-stat.go.jp/stat-search/files?page=1&toukei=00450021&tstat=000001030908', True),
     ('医療施設リスト','医療施設リストシート','元資料（2013年10月作成）から転記。更新は医療情報ネット（ナビイ）で','https://www.iryou.teikyouseido.mhlw.go.jp/', True),
    ]
    g['A1']='出典と計算方法'; g['A1'].font=F(bold=True,size=14)
    g['A2']='このファイルの数字がどこから来て、どう計算されているかをまとめたシートです。'; g['A2'].font=F(size=10)
    g['A4']='1. データの出どころ'; g['A4'].font=F(bold=True,size=12)
    for c,hh in enumerate(['データ','入っている場所','統計名・表','URL（クリックで開く）','このファイルで使用'],1):
        x=g.cell(5,c,hh); x.font=F(bold=True); x.fill=GRY; x.border=BOX
    for i,(a1,b1,c1,u,use) in enumerate(SRC):
        r=6+i
        for c,v in enumerate([a1,b1,c1,u,'○' if use else ('（もう一方のファイルで使用）' if '診療科目別' in a1 else '（参考・設定で切替可）')],1):
            x=g.cell(r,c,v); x.font=F(size=9); x.border=BOX; x.alignment=Alignment(wrap_text=True,vertical='top')
        g.cell(r,4).hyperlink=u; g.cell(r,4).font=Font(name=FN,size=9,color='0563C1',underline='single')
    r=6+len(SRC)
    g.cell(r,1,'※e-StatのURLはCSVが直接ダウンロードされます。福岡市のURLはExcelファイルです。いずれも2026年12月に取得・照合。').font=F(size=9)
    r+=2; g.cell(r,1,'2. 計算方法（4段階）').font=F(bold=True,size=12); r+=1
    def sec(title,lines):
        nonlocal r
        x=g.cell(r,1,title); x.font=F(bold=True); x.fill=GRN; r+=1
        for l in lines:
            g.cell(r,1,l).font=F(size=10); r+=1
        r+=1
    sec('① 町別人口を按分する（人口集計シート）',
        ['式：按分後人口 ＝ Σ（町の人口 × その町の按分率）　を性別・5歳階級ごとに計算',
         '・按分率は「設定」シートで町ごとに手入力（その町の人口のうち診療圏に入れる割合。地図を見て決める判断値）',
         '・表に出る数字は四捨五入した整数。次の②には四捨五入前の値を使う（人口集計シートAA・AB列）'])
    g.cell(r-1,1,'例（このファイルの1町目）：').font=F(size=10,bold=True)
    g.cell(r-1,2,'=設定!B9&" 人口"&TEXT(設定!E9,"#,##0")&"人 × 按分率"&TEXT(設定!C9,"0%")&" ＝ "&TEXT(設定!F9,"#,##0.0")&"人"').font=F(size=10,color='008000')
    g.cell(r,2,'="10町の合計 ＝ "&TEXT(設定!F19,"#,##0.0")&"人（人口集計の人口総数 "&TEXT(人口集計!B7,"#,##0")&"人）"').font=F(size=10,color='008000'); r+=2
    sec('② 推定患者数を出す（推定患者数シート 上の表）',
        ['式：1日あたり推定外来患者数 ＝ 按分後人口 × 受療率 ÷ 100,000　を性別・9年齢階級ごとに計算し合計',
         '・受療率＝人口10万人あたり、調査日1日に診療所の外来を受診した人数（患者調査、外来・一般診療所）',
         '・5歳階級の人口を 0-4／5-14／15-24／…／65-74／75以上 の9階級にまとめてから掛ける',
         '・どの受療率を使うかは「設定」シートB5で切替（福岡県／全国、令和5年／平成20年）'])
    g.cell(r-1,1,'例（男 0-4歳）：').font=F(size=10,bold=True)
    g.cell(r-1,2,'="人口"&TEXT(推定患者数!B4,"#,##0.0")&"人 × 受療率"&TEXT(推定患者数!H4,"#,##0")&" ÷ 100,000 ＝ "&TEXT(推定患者数!D4,"0.00")&"人"').font=F(size=10,color='008000')
    g.cell(r,2,'="全階級の合計 ＝ 男"&TEXT(推定患者数!D13,"0.0")&" ＋ 女"&TEXT(推定患者数!E13,"0.0")&" ＝ "&TEXT(推定患者数!F13,"0.0")&"人／日（使用中の受療率："&設定!B5&"）"').font=F(size=10,color='008000'); r+=2
    if h14:
        dl=['式：科別の外来需要 ＝ ②の総数 × （その科の外来患者延数 ÷ 全診療所の外来患者延数 87,827,397）',
            '・受療率ではなく、平成14年医療施設調査の「診療所の外来患者延数（9月中）」の科別シェアで総数を割り振っている',
            '・「主たる診療科目」＝2科以上を掲げる診療所の主な1科。1科だけの診療所は何科でも「単科」行に一括',
            '・したがって内科の行には、内科だけを掲げる診療所の患者は入っていない（元資料どおり）']
    else:
        dl=['式：科別の外来需要 ＝ ②の総数 × （（主たる診療科目の外来患者延数 ＋ 単科の外来患者延数）÷ 全診療所の外来患者延数 93,762,339）',
            '・受療率ではなく、令和5年医療施設調査の「診療所の外来患者延数（9月中）」の科別シェアで総数を割り振っている',
            '・「主たる診療科目」＝2科以上を掲げる診療所の主な1科（H列）。「単科」＝1科だけを掲げる診療所（I列）。両方を足して科別に戻している',
            '・元資料（平成14年データ）は単科を「単科」行に一括していたが、この版では各科に合算したので「単科」行はない']
    sec('③ 診療科目別に割り振る（推定患者数シート 下の表）',dl+['・診療所の看板（主たる科）で分けたシェアであり、患者の病気別ではない'])
    g.cell(r-1,1,'例（内科）：').font=F(size=10,bold=True)
    g.cell(r-1,2,'="総数"&TEXT(推定患者数!F13,"0.0")&"人 × シェア"&TEXT(推定患者数!G16,"0.00%")&" ＝ "&TEXT(推定患者数!C16,"0.0")&"人／日"').font=F(size=10,color='008000'); r+=2
    sec('④ 競合で割る（推定患者数シート 既存競合数・推定患者数の列）',
        ['式：推定患者数 ＝ 科別の外来需要 ÷ （既存競合数 ＋ 1）',
         '・既存競合数は黄色のセルに手入力（診療圏内の同じ科の診療所数）。空欄なら割らずに需要そのまま',
         '・元資料は空欄だったので、元資料の「推定患者数」は圏内全体の需要であり、新規1軒の見込み患者数ではない'])
    g.cell(r,1,'3. 検算の結果と注意点').font=F(bold=True,size=12); r+=1
    for l in ['・元資料（2018年作成）の数字は、平成29年人口 × 福岡県・平成20年受療率 × 平成14年科別シェアで全マス再現できた（総数272.5人、科目別37行）',
              '・同じ町・按分率で最新データ（令和8年人口・令和5年受療率・令和5年科別シェア）にすると総数249.4人',
              '・福岡県の受療率は全国より高い（平成20年の75歳以上で約1.5倍）。全国の率を選ぶと総数は小さくなる',
              '・令和5年の受療率は年齢階級「75歳以上（再掲）」の値を75以上に使用',
              '・人口は日本人のみ。令和6年以降、ごく小さい町は年齢別が秘匿（x）で集計に入らない',
              '・按分率と既存競合数は判断で入れる値。ここが結果を最も左右する']:
        g.cell(r,1,l).font=F(size=10); r+=1
    g.column_dimensions['A'].width=40; g.column_dimensions['B'].width=30; g.column_dimensions['C'].width=62; g.column_dimensions['D'].width=70; g.column_dimensions['E'].width=16
    # URL on data sheets too
    rs['A10']='出典URL'; rs['A10'].font=F(bold=True,size=9)
    for i,(t,u) in enumerate([('令和5年患者調査 都道府県編 第36表',E%'000040234480'),('平成20年患者調査 閲覧第129表',E%'000006005952')]):
        rs.cell(11+i,1,t).font=F(size=9); x=rs.cell(11+i,2,u); x.hyperlink=u; x.font=Font(name=FN,size=9,color='0563C1',underline='single')
    for i,(t,u) in enumerate([('令和8年9月末のファイル',CITY+'documents/kousyoucyou5sai_202609.xls'),('平成29年9月末のファイル',CITY+'documents/kousyoucyou5sai_201709.xlsx')]):
        d.cell(NR+5+i,1,t).font=F(size=9); x=d.cell(NR+5+i,2,u); x.hyperlink=u; x.font=Font(name=FN,size=9,color='0563C1',underline='single')
    for i,(t,u) in enumerate([('平成14年医療施設調査 上巻第98表',E%'000002490840')] if h14 else [('令和5年医療施設調査 第146表（主たる）',E%'000040222726'),('令和5年医療施設調査 第147表（単科）',E%'000040222727')]):
        e.cell(rt+5+i,1,t).font=F(size=9); x=e.cell(rt+5+i,2,u); x.hyperlink=u; x.font=Font(name=FN,size=9,color='0563C1',underline='single')
    wb.move_sheet('受療率',offset=0); wb._sheets=[wb['設定'],wb['人口集計'],wb['推定患者数'],wb['医療施設リスト'],wb['出典と計算方法'],wb['受療率'],wb['町別人口']]
    wb.save(path)
if __name__=="__main__":
    ORIG=[('戸切２丁目',.3),('戸切３丁目',.6),('野方２丁目',.7),('野方３丁目',.7),('野方４丁目',.5),('野方１丁目',.3),('壱岐団地',.2),('大字羽根戸',.7),('大字飯盛',.5),('戸切１丁目・大字橋本',.2)]
    out='/home/claude/out'; import os; os.makedirs(out,exist_ok=True)
    build(out+'/診療圏調査_西区野方_内科_元資料再現.xlsx','西区野方(内科)',[('【H29】'+n,p) for n,p in ORIG],'福岡県 平成20年(2008)','平成29年9月末','H14')
    NEW=[(n if n!='戸切１丁目・大字橋本' else '戸切１丁目',p) for n,p in ORIG]
    build(out+'/診療圏調査_西区野方_内科_最新版.xlsx','西区野方(内科)',NEW,'福岡県 令和5年(2023)','令和8年9月末','R5')
    print('built')
