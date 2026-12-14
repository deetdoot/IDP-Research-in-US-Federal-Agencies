
import pandas as pd, json, math, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
DS=chr(36)
import os, sys
from pathlib import Path
R=Path(__file__).resolve().parents[1]  # repo root
C=str(R/'coding')+'/'; O=str(R/'results')+'/'; T=O+'tables/'
# source/ and filter/ inputs are not in this repo: set IDP_SRC to the federal-idp-coding folder
if 'IDP_SRC' not in os.environ: sys.exit('set IDP_SRC to the federal-idp-coding folder')
S=os.path.join(os.environ['IDP_SRC'],'')
OUT=O+'_build_IDP_analysis_v1.0.xlsx'
inv=pd.read_csv(S+'source/inventory.csv',keep_default_na=False,dtype=str); inv['source_row']=range(1,len(inv)+1)
dd=pd.read_csv(S+'filter/duplicate_decisions.csv')
rec=pd.DataFrame(json.load(open(C+'coding_eae_v1.0_2026-12-13.json'))['records'])
co=pd.read_csv(T+'included_coded.csv'); me=pd.read_csv(T+'included_coded_v2_merged.csv')
ks=json.load(open(S+'source/Filtered Tools - inventory.summary.json'))
kcount=[s for s in ks['steps'] if s['type']=='keywords'][0]['counts']
dropped=sorted(set(dd.source_row_a[dd.decision=='drop_a'])|set(dd.source_row_b[dd.decision=='drop_b']))
cd=co[co.system_name_ato.fillna('').str.contains('CDEROne')]
merged_away=sorted(set(cd.source_row)-{1986})
assert len(me)==74 and dropped==[1240,1989,2007] and len(merged_away)==6

def pmf(k,n,p): return math.comb(n,k)*p**k*(1-p)**(n-k)
def cdf(k,n,p): return sum(pmf(i,n,p) for i in range(0,k+1)) if k>=0 else 0.0
def sf(k,n,p): return 1.0 if k<=0 else 1-cdf(k-1,n,p)
def bis(f,lo=0.0,hi=1.0):
    for _ in range(200):
        mid=(lo+hi)/2
        if f(mid)>0: hi=mid
        else: lo=mid
    return (lo+hi)/2
def cp(k,n,a=0.05):
    lo=0.0 if k==0 else bis(lambda p: sum(pmf(i,n,p) for i in range(k,n+1))-a/2)
    hi=1.0 if k==n else bis(lambda p: a/2-cdf(k,n,p))
    return lo,hi
TIERS=['T1','T2','T3','T4','T5']
LAB={'T1':'Pure Capture','T2':'Semantic Classification','T3':'Evidence Grounding','T4':'Decision Support','T5':'Autonomous Decision'}
ct=me.groupby(['development_stage','tier']).size().unstack(fill_value=0).reindex(columns=TIERS,fill_value=0)
def hyp(counts):
    n=int(sum(counts.values())); k=counts['T1']
    nxt=max(['T2','T3','T4','T5'],key=lambda t:counts[t]); k2=counts[nxt]
    lo,hi=cp(k,n)
    return dict(n=n,k=k,share=k/n,lo=lo,hi=hi,nxt=nxt,k2=k2,n1=k+k2,p1=sf(k,k+k2,0.5),t5=counts['T5'],t5share=counts['T5']/n,p2=cdf(counts['T5'],n,0.05),ub=1-0.05**(1/n))
cD={t:int(ct.loc['Deployed',t]) for t in TIERS}; cP={t:int(ct.loc['Pilot',t]) for t in TIERS}; cPool={t:cD[t]+cP[t] for t in TIERS}
HP=hyp(cPool); HD=hyp(cD)

dep=inv[inv.development_stage=='Deployed']
raw=dep.groupby('agency_name').size()
mg=inv.set_index('source_row').loc[merged_away].groupby('agency_name').size()
dp=inv.set_index('source_row').loc[dropped].groupby('agency_name').size()
idp=me[me.development_stage=='Deployed'].groupby('agency_name').size()
ag=pd.DataFrame({'raw':raw}); ag['merged']=mg.reindex(ag.index).fillna(0).astype(int); ag['dropped']=dp.reindex(ag.index).fillna(0).astype(int)
ag['base']=ag.raw-ag.merged-ag.dropped; ag['idp']=idp.reindex(ag.index).fillna(0).astype(int)
ag=ag.reset_index().sort_values(['idp','base','agency_name'],ascending=[False,False,True]).reset_index(drop=True)
assert ag.base.sum()==1031 and ag.idp.sum()==50 and len(ag)==31
P0=ag.idp.sum()/ag.base.sum()
def limits(n,p0,a):
    r=next(r for r in range(0,n+2) if sf(r,n,p0)<=a)
    up=(r-1)+(sf(r-1,n,p0)-a)/pmf(r-1,n,p0) if 1<=r<=n else float(n)
    ss=[s for s in range(0,n+1) if cdf(s,n,p0)<=a]
    lowv=(max(ss)+(a-cdf(max(ss),n,p0))/pmf(max(ss)+1,n,p0)) if ss else 0.0
    return lowv/n, up/n
fun=[]
for r in ag.itertuples():
    k,n=int(r.idp),int(r.base)
    u=sf(k,n,P0); l=cdf(k,n,P0)
    f95='Above 95% limit' if u<=0.025 else ('Below 95% limit' if l<=0.025 else 'Within')
    f998='Above 99.8% limit' if u<=0.001 else ('Below 99.8% limit' if l<=0.001 else 'Within')
    fun.append(dict(agency=r.agency_name,k=k,n=n,u=u,l=l,f95=f95,f998=f998,l95=limits(n,P0,0.025),l998=limits(n,P0,0.001)))
print('funnel flags:',[(f['agency'],f['k'],f['n'],round(f['u'],4),f['f95'],f['f998']) for f in fun if f['f95']!='Within' or f['f998']!='Within'])

wb=Workbook()
HFILL=PatternFill('solid',fgColor='1F3864'); HFONT=Font(bold=True,color='FFFFFF',name='Calibri',size=11)
TFONT=Font(bold=True,size=14,name='Calibri'); BFONT=Font(bold=True,name='Calibri')
TOT=PatternFill('solid',fgColor='D9E1F2'); CHK=PatternFill('solid',fgColor='F2F2F2')
thin=Side(style='thin',color='BFBFBF'); BORD=Border(left=thin,right=thin,top=thin,bottom=thin)
def header(ws,row,vals,start=1):
    for i,v in enumerate(vals):
        c=ws.cell(row=row,column=start+i,value=v); c.fill=HFILL; c.font=HFONT; c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); c.border=BORD
def widths(ws,ws_w):
    for i,w in enumerate(ws_w,1): ws.column_dimensions[L(i)].width=w
def box(ws,r1,r2,c1,c2):
    for r in range(r1,r2+1):
        for c in range(c1,c2+1): ws.cell(row=r,column=c).border=BORD
def totrow(ws,r,c1,c2):
    for c in range(c1,c2+1):
        x=ws.cell(row=r,column=c); x.fill=TOT; x.font=BFONT

ws=wb.active; ws.title='README'
rub=open(C+'rubric_v1.0.md',encoding='utf-8').read()
tdefs=[(m.group(1),m.group(2),m.group(3)) for m in re.finditer(r'### (T\d) ([^\n]+)\n\*\*Definition:\*\* ([^\n]+)',rub)]
assert len(tdefs)==5
lines=[('title','Intelligent Document Processing in US Federal Agencies: analysis of the OMB 2025 AI Use Case Inventory'),
('', 'Analysis workbook v1.0. Date: 2026-12-14. Rubric: v1.0. Coder: eae.'),
('', ''),
('h','Data sources'),
('', 'inventory.csv: OMB 2025 individually reported AI use cases (3,611 rows); github.com/ombegov/2025-Federal-Agency-AI-Use-Case-Inventory, commit 06c7ebeef5b376524211042bd9673b2a7fefd3e3; sha256 a62721202ca4b110ce3c53ffdb688d05ad27a35971a7afda4f1179b2493e31d0'),
('', 'Filtered Tools - inventory.csv: 133 rows retained by the stage and keyword screen (filter/keywords.json)'),
('', 'filter/duplicate_decisions.csv: duplicate decisions (3 rows dropped); Final Filtered List of AI tools.csv: 130 rows (sha256 cd4e2991ba98d3184f77ebdd212f91a8c049736e3fa8b061ec83527e21d55907)'),
('', 'coding_eae_v1.0_2026-12-13.json: coding export, 130 records (80 include, 45 exclude, 5 unsure); included_coded.csv: the 80 included rows with tiers'),
('', 'included_coded_v2_merged.csv: 74 use cases after merging the 7 CDEROne rows into one (sheet Coded_Use_Cases)'),
('', ''),
('h','Unit of analysis and scope rules'),
('', 'The unit is the use case. Rows with development stage Pre-deployment, Retired or blank are excluded; Deployed and Pilot rows are analysed, Deployed is the primary scope.'),
('', 'The 7 FDA/CDER rows that share the authorized system "CDEROne Analytics: FISMA-high environment" are merged into one Deployed row at T3 (the highest of the 7 row tiers).'),
('', 'DOJ source_row 1240, HHS 1989 and HHS 2007 are dropped as duplicates (filter/duplicate_decisions.csv).'),
('', 'Prevalence denominator = raw Deployed rows minus rows merged away (6) minus rows dropped as duplicates (3): 1,040 - 6 - 3 = 1,031 (HHS 167 - 8 = 159; DOJ 163 - 1 = 162).'),
('', 'Duplicates among non-IDP rows in the base are not identified. 18 deployed IDP rows have no usable system name.'),
('', 'The 5 rows the coder marked unsure are not coded and are not in the analysis.'),
('', ''),
('h','Tier definitions (rubric v1.0; coded from use_case_name, problem_solved, system_outputs and HI_justification)')]
for t,lab,d in tdefs: lines.append(('', t+' '+lab+': '+d))
lines+= [('', ''),('h','Test methods'),
('', 'H1: T1 (Pure Capture) is the most common tier. One-sided exact binomial test of T1 against the next-largest tier, H0: p = 0.5 on the T1 + next-tier count; p = 1 - BINOM.DIST(k-1, n, 0.5, TRUE). 95% CI for the T1 share: Clopper-Pearson, BETA.INV(0.025, k, n-k+1) to BETA.INV(0.975, k+1, n-k).'),
('', 'H2: T5 share is below 5%. Exact binomial p = P(X <= observed T5 count | n, 0.05); one-sided 95% upper bound = 1 - 0.05^(1/n) (valid for a T5 count of 0).'),
('', 'Pooled (Deployed + Pilot) is the primary analysis; Deployed only is reported alongside it.'),
('', 'Funnel: each agency deployed IDP share compared with the overall share p0 = 50/1,031 using the exact binomial. An agency is flagged above (below) a limit when P(X >= k) (P(X <= k)) is at most 0.025 for the 95% limit or 0.001 for the 99.8% limit. Plotted limits are linear interpolations of the exact binomial limits.'),
('', 'T3+ share (Sourcing sheet) = share of rows coded T3, T4 or T5.'),
('', ''),
('h','Sheets'),
('', 'Sample_Flow; Coded_Use_Cases; Tier_Counts (COUNTIFS on Coded_Use_Cases); Prevalence; Agency_Tier; Hypothesis_Tests (live formulas with a Python check column); Funnel; Sourcing.'),
('', 'Cells shaded grey hold values computed independently in Python for comparison with the live formulas.')]
r=1
for kind,t in lines:
    c=ws.cell(row=r,column=1,value=t); c.alignment=Alignment(wrap_text=True,vertical='top')
    if kind=='title': c.font=TFONT
    if kind=='h': c.font=Font(bold=True,size=12,color='1F3864')
    r+=1
ws.column_dimensions['A'].width=150; ws.freeze_panes='A2'

ws=wb.create_sheet('Sample_Flow')
header(ws,1,['Step','Description','Rows removed','Rows remaining','Note'])
flow=[
('1','OMB 2025 inventory, individually reported AI use cases',None,3611,'inventory.csv'),
('2','Excluded: development_stage = Retired',314,None,''),
('3','Excluded: development_stage = Pre-deployment',1479,None,''),
('4','Excluded: development_stage blank',338,None,'Remaining = Deployed 1,040 + Pilot 440'),
('5','Keyword screen: no strong or weak term matched',kcount['not_matched'],None,'use_case_name, problem_solved, system_outputs'),
('6','Keyword screen: weak term only (rule R4a)',kcount['R4a'],None,''),
('7','Keyword screen: weak term with an exclusion trigger (rule R4b)',kcount['R4b'],None,'Retained: R1 %d, R2 %d, R3 %d'%(kcount['R1'],kcount['R2'],kcount['R3'])),
('8','Duplicates dropped (DOJ 1240, HHS 1989, HHS 2007)',3,None,'Final Filtered List of AI tools.csv'),
('9','Coder decision: exclude',int((rec.decision=='exclude').sum()),None,'Screened rows (130) coded in the export'),
('10','Coder decision: unsure (not coded, not analysed)',int((rec.decision=='unsure').sum()),None,'Included rows = 80'),
('11','CDEROne merge: 7 rows into 1',6,None,'Use cases analysed'),
]
for i,(a,b,c,d,e) in enumerate(flow):
    r=i+2
    ws.cell(row=r,column=1,value=a); ws.cell(row=r,column=2,value=b); ws.cell(row=r,column=3,value=c); ws.cell(row=r,column=5,value=e)
    ws.cell(row=r,column=4,value=d if d is not None else '=D%d-C%d'%(r-1,r))
r=len(flow)+3
header(ws,r,['','Check','Value','Expected',''])
chk=[('Screened rows after duplicates (step 8)','=D9',130),('Included rows (step 10)','=D11',80),('Use cases analysed (step 11)','=D12',74),
('Deployed use cases in Coded_Use_Cases','=COUNTIF(Coded_Use_Cases!F2:F75,"Deployed")',50),('Pilot use cases in Coded_Use_Cases','=COUNTIF(Coded_Use_Cases!F2:F75,"Pilot")',24)]
for i,(a,f,e) in enumerate(chk):
    rr=r+1+i; ws.cell(row=rr,column=2,value=a); ws.cell(row=rr,column=3,value=f); ws.cell(row=rr,column=4,value=e).fill=CHK
r2=r+len(chk)+3
header(ws,r2,['','Deployed base','Rows','Expected',''])
db=[('Raw Deployed rows in inventory',int(len(dep))),('Less: CDEROne rows merged away',-6),('Less: rows dropped as duplicates',-3)]
for i,(a,v) in enumerate(db):
    ws.cell(row=r2+1+i,column=2,value=a); ws.cell(row=r2+1+i,column=3,value=v)
ws.cell(row=r2+4,column=2,value='Deployed base (denominator)'); ws.cell(row=r2+4,column=3,value='=SUM(C%d:C%d)'%(r2+1,r2+3)); totrow(ws,r2+4,2,3)
ws.cell(row=r2+4,column=4,value=1031).fill=CHK
box(ws,1,len(flow)+1,1,5); widths(ws,[8,62,16,16,52]); ws.freeze_panes='A2'
for rr in range(2,r2+5):
    for cc in (3,4): ws.cell(row=rr,column=cc).number_format='#,##0'

ws=wb.create_sheet('Coded_Use_Cases')
cols=['source_row','id','agency','agency_name','use_case_name','development_stage','contracting_usage','problem_solved','system_outputs','HI_justification','tier']
header(ws,1,cols)
cu=me.copy(); cu['_s']=cu.development_stage.map({'Deployed':0,'Pilot':1}); cu=cu.sort_values(['_s','agency','source_row'])
for i,row in enumerate(cu[cols].itertuples(index=False),2):
    for j,v in enumerate(row,1):
        if isinstance(v,float) and math.isnan(v): v=None
        if isinstance(v,str): v=v.strip()
        ws.cell(row=i,column=j,value=v).alignment=Alignment(vertical='top',wrap_text=False)
assert ws.max_row==75
widths(ws,[11,12,9,34,44,16,26,60,60,60,7]); ws.freeze_panes='B2'; ws.auto_filter.ref='A1:K75'

ws=wb.create_sheet('Tier_Counts')
header(ws,1,['Tier','Label','Deployed','Pilot','Pooled','Deployed share','Pilot share','Pooled share'])
for i,t in enumerate(TIERS):
    r=i+2
    ws.cell(row=r,column=1,value=t); ws.cell(row=r,column=2,value=LAB[t])
    ws.cell(row=r,column=3,value='=COUNTIFS(Coded_Use_Cases!$F$2:$F$75,"Deployed",Coded_Use_Cases!$K$2:$K$75,$A%d)'%r)
    ws.cell(row=r,column=4,value='=COUNTIFS(Coded_Use_Cases!$F$2:$F$75,"Pilot",Coded_Use_Cases!$K$2:$K$75,$A%d)'%r)
    ws.cell(row=r,column=5,value='=C%d+D%d'%(r,r))
    for k,col in ((6,'C'),(7,'D'),(8,'E')):
        ws.cell(row=r,column=k,value='=%s%d/%s$7'%(col,r,col)).number_format='0.0%'
ws.cell(row=7,column=1,value='Total')
for k,col in ((3,'C'),(4,'D'),(5,'E')): ws.cell(row=7,column=k,value='=SUM(%s2:%s6)'%(col,col))
for k in (6,7,8): ws.cell(row=7,column=k,value='=SUM(%s2:%s6)'%(L(k),L(k))).number_format='0.0%'
totrow(ws,7,1,8); box(ws,1,7,1,8)
ws.cell(row=9,column=1,value='Python check').font=BFONT
header(ws,10,['Tier','','Deployed','Pilot','Pooled'])
for i,t in enumerate(TIERS):
    r=11+i; ws.cell(row=r,column=1,value=t)
    for k,v in ((3,cD[t]),(4,cP[t]),(5,cPool[t])): ws.cell(row=r,column=k,value=int(v)).fill=CHK
ws.cell(row=16,column=1,value='Total')
for k,v in ((3,50),(4,24),(5,74)): ws.cell(row=16,column=k,value=v).fill=CHK
box(ws,10,16,1,5)
ws.cell(row=18,column=1,value='Match')
for k,col in ((3,'C'),(4,'D'),(5,'E')):
    ws.cell(row=18,column=k,value='=IF(AND(%s2=%s11,%s3=%s12,%s4=%s13,%s5=%s14,%s6=%s15,%s7=%s16),"OK","CHECK")'%((col,)*12))
widths(ws,[10,26,12,12,12,16,14,14]); ws.freeze_panes='A2'

ws=wb.create_sheet('Prevalence')
header(ws,1,['Agency','Raw Deployed rows','Merged away','Dropped as duplicates','Deployed base','Deployed IDP use cases','IDP share of base','Python check: base','Python check: IDP'])
for i,r_ in enumerate(ag.itertuples(),2):
    ws.cell(row=i,column=1,value=r_.agency_name); ws.cell(row=i,column=2,value=int(r_.raw)); ws.cell(row=i,column=3,value=int(r_.merged)); ws.cell(row=i,column=4,value=int(r_.dropped))
    ws.cell(row=i,column=5,value='=B%d-C%d-D%d'%(i,i,i))
    ws.cell(row=i,column=6,value='=COUNTIFS(Coded_Use_Cases!$D$2:$D$75,$A%d,Coded_Use_Cases!$F$2:$F$75,"Deployed")'%i)
    ws.cell(row=i,column=7,value='=F%d/E%d'%(i,i)).number_format='0.0%'
    ws.cell(row=i,column=8,value=int(r_.base)).fill=CHK; ws.cell(row=i,column=9,value=int(r_.idp)).fill=CHK
PREV_LAST=len(ag)+1; tr=PREV_LAST+1; PREV_TOT=tr
ws.cell(row=tr,column=1,value='All agencies')
for k in (2,3,4,5,6,8,9): ws.cell(row=tr,column=k,value='=SUM(%s2:%s%d)'%(L(k),L(k),PREV_LAST))
ws.cell(row=tr,column=7,value='=F%d/E%d'%(tr,tr)).number_format='0.0%'
totrow(ws,tr,1,9); box(ws,1,tr,1,9)
for r in range(2,tr+1):
    for k in (2,3,4,5,6,8,9): ws.cell(row=r,column=k).number_format='#,##0'
ws.cell(row=tr+2,column=1,value='Agencies in the base with zero Deployed IDP use cases:'); ws.cell(row=tr+2,column=6,value='=COUNTIF(F2:F%d,0)'%PREV_LAST)
widths(ws,[46,14,13,16,14,18,16,16,16]); ws.freeze_panes='B2'

ws=wb.create_sheet('Agency_Tier')
header(ws,1,['Agency (Deployed IDP use cases)']+TIERS+['Total','Matches Prevalence'])
ag_i=ag[ag.idp>0].reset_index(drop=True)
for i,r_ in enumerate(ag_i.itertuples(),2):
    ws.cell(row=i,column=1,value=r_.agency_name)
    for j,t in enumerate(TIERS):
        ws.cell(row=i,column=2+j,value='=COUNTIFS(Coded_Use_Cases!$D$2:$D$75,$A%d,Coded_Use_Cases!$F$2:$F$75,"Deployed",Coded_Use_Cases!$K$2:$K$75,%s$1)'%(i,L(2+j)))
    ws.cell(row=i,column=7,value='=SUM(B%d:F%d)'%(i,i))
    ws.cell(row=i,column=8,value='=IF(G%d=INDEX(Prevalence!$F$2:$F%s%d,MATCH(A%d,Prevalence!$A$2:$A%s%d,0)),"OK","CHECK")'%(i,DS,PREV_LAST,i,DS,PREV_LAST))
la=len(ag_i)+1; tr=la+1
ws.cell(row=tr,column=1,value='Total')
for k in range(2,8): ws.cell(row=tr,column=k,value='=SUM(%s2:%s%d)'%(L(k),L(k),la))
totrow(ws,tr,1,8); box(ws,1,tr,1,8)
ws.cell(row=tr+2,column=1,value='%d further agencies in the base have no Deployed IDP use cases (see Prevalence).'%(len(ag)-len(ag_i)))
widths(ws,[46,8,8,8,8,8,10,18]); ws.freeze_panes='B2'

ws=wb.create_sheet('Hypothesis_Tests')
header(ws,1,['Quantity','Pooled (Deployed + Pilot), primary','Pooled: Python check','Pooled: match','Deployed only','Deployed: Python check','Deployed: match','Method'])
def FM(tmpl,col,tc):
    return tmpl.replace('{c}',col).replace('{t}',tc)
rows=[
('N use cases','=Tier_Counts!{t}7',HP['n'],HD['n'],'0','Total coded use cases'),
('T1 count (k)','=Tier_Counts!{t}2',HP['k'],HD['k'],'0',''),
('T1 share','={c}3/{c}2',HP['share'],HD['share'],'0.0%',''),
('T1 share 95% CI, lower','=_xlfn.BETA.INV(0.025,{c}3,{c}2-{c}3+1)',HP['lo'],HD['lo'],'0.0%','Clopper-Pearson'),
('T1 share 95% CI, upper','=_xlfn.BETA.INV(0.975,{c}3+1,{c}2-{c}3)',HP['hi'],HD['hi'],'0.0%','Clopper-Pearson'),
('Next-largest tier','=INDEX(Tier_Counts!$A$3:$A$6,MATCH(MAX(Tier_Counts!{t}3:{t}6),Tier_Counts!{t}3:{t}6,0))',HP['nxt'],HD['nxt'],'@','Largest of T2-T5'),
('Next-largest tier count','=MAX(Tier_Counts!{t}3:{t}6)',HP['k2'],HD['k2'],'0',''),
('H1 n (T1 + next tier)','={c}3+{c}8',HP['n1'],HD['n1'],'0',''),
('H1 p-value (one-sided exact binomial, p0 = 0.5)','=1-_xlfn.BINOM.DIST({c}3-1,{c}9,0.5,TRUE)',HP['p1'],HD['p1'],'0.0000','H0: T1 and next tier equally likely'),
('H1 result (alpha = 0.05)','=IF({c}10<0.05,"T1 exceeds next tier","Not significant")','T1 exceeds next tier' if HP['p1']<0.05 else 'Not significant','T1 exceeds next tier' if HD['p1']<0.05 else 'Not significant','@',''),
('T5 count','=Tier_Counts!{t}6',HP['t5'],HD['t5'],'0',''),
('T5 share','={c}12/{c}2',HP['t5share'],HD['t5share'],'0.0%',''),
('H2 p-value (exact binomial, P(X <= T5 count | n, 0.05))','=_xlfn.BINOM.DIST({c}12,{c}2,0.05,TRUE)',HP['p2'],HD['p2'],'0.0000','H0: T5 share >= 5%'),
('T5 share one-sided 95% upper bound','=1-0.05^(1/{c}2)',HP['ub'],HD['ub'],'0.0%','Valid for T5 count = 0'),
('H2 result (alpha = 0.05)','=IF({c}14<0.05,"T5 share below 5%","Not significant")','T5 share below 5%' if HP['p2']<0.05 else 'Not significant','T5 share below 5%' if HD['p2']<0.05 else 'Not significant','@',''),
]
for i,(name,f,vP,vD,fmt,meth) in enumerate(rows):
    r=i+2
    ws.cell(row=r,column=1,value=name)
    ws.cell(row=r,column=2,value=FM(f,'B','E')); ws.cell(row=r,column=5,value=FM(f,'E','C'))
    ws.cell(row=r,column=3,value=vP).fill=CHK; ws.cell(row=r,column=6,value=vD).fill=CHK
    for col in (2,3,5,6): ws.cell(row=r,column=col).number_format=fmt
    if fmt=='@':
        ws.cell(row=r,column=4,value='=IF(B%d=C%d,"OK","CHECK")'%(r,r)); ws.cell(row=r,column=7,value='=IF(E%d=F%d,"OK","CHECK")'%(r,r))
    else:
        ws.cell(row=r,column=4,value='=IF(ABS(B%d-C%d)<0.000001,"OK","CHECK")'%(r,r)); ws.cell(row=r,column=7,value='=IF(ABS(E%d-F%d)<0.000001,"OK","CHECK")'%(r,r))
    ws.cell(row=r,column=8,value=meth)
box(ws,1,len(rows)+1,1,8); widths(ws,[52,26,20,12,22,20,12,36]); ws.freeze_panes='B2'

ws=wb.create_sheet('Funnel')
ws.cell(row=1,column=1,value='Overall deployed IDP share p0').font=BFONT
ws.cell(row=1,column=3,value='=Prevalence!F%d/Prevalence!E%d'%(PREV_TOT,PREV_TOT)).number_format='0.00%'
header(ws,3,['Agency','Deployed IDP (k)','Deployed base (n)','Share','P(X >= k | n, p0)','P(X <= k | n, p0)','95% flag','99.8% flag','95% lower limit (share)','95% upper limit (share)','99.8% lower limit (share)','99.8% upper limit (share)','Python: P(X >= k)','Python: 95% flag','Python: 99.8% flag','Match'])
for i,f in enumerate(fun):
    r=4+i; pr=2+i
    ws.cell(row=r,column=1,value='=Prevalence!A%d'%pr); ws.cell(row=r,column=2,value='=Prevalence!F%d'%pr); ws.cell(row=r,column=3,value='=Prevalence!E%d'%pr)
    ws.cell(row=r,column=4,value='=B%d/C%d'%(r,r)).number_format='0.0%'
    ws.cell(row=r,column=5,value='=IF(B%d=0,1,1-_xlfn.BINOM.DIST(B%d-1,C%d,$C$1,TRUE))'%(r,r,r)).number_format='0.0000'
    ws.cell(row=r,column=6,value='=_xlfn.BINOM.DIST(B%d,C%d,$C$1,TRUE)'%(r,r)).number_format='0.0000'
    ws.cell(row=r,column=7,value='=IF(E%d<=0.025,"Above 95%% limit",IF(F%d<=0.025,"Below 95%% limit","Within"))'%(r,r))
    ws.cell(row=r,column=8,value='=IF(E%d<=0.001,"Above 99.8%% limit",IF(F%d<=0.001,"Below 99.8%% limit","Within"))'%(r,r))
    for k,v in ((9,f['l95'][0]),(10,f['l95'][1]),(11,f['l998'][0]),(12,f['l998'][1])):
        c=ws.cell(row=r,column=k,value=v); c.number_format='0.0%'; c.fill=CHK
    c=ws.cell(row=r,column=13,value=f['u']); c.number_format='0.0000'; c.fill=CHK
    ws.cell(row=r,column=14,value=f['f95']).fill=CHK; ws.cell(row=r,column=15,value=f['f998']).fill=CHK
    ws.cell(row=r,column=16,value='=IF(AND(ABS(E%d-M%d)<0.000001,G%d=N%d,H%d=O%d),"OK","CHECK")'%(r,r,r,r,r,r))
lf=3+len(fun); box(ws,3,lf,1,16)
ws.cell(row=lf+2,column=1,value='Agencies above the 95% limit').font=BFONT; ws.cell(row=lf+2,column=3,value='=COUNTIF(G4:G%d,"Above*")'%lf)
ws.cell(row=lf+3,column=1,value='Agencies outside the 99.8% limits').font=BFONT; ws.cell(row=lf+3,column=3,value='=COUNTIF(H4:H%d,"Above*")+COUNTIF(H4:H%d,"Below*")'%(lf,lf))
ws.cell(row=lf+4,column=1,value='Agencies with zero Deployed IDP use cases').font=BFONT; ws.cell(row=lf+4,column=3,value='=COUNTIF(B4:B%d,0)'%lf)
ws.cell(row=lf+6,column=1,value='Limits (columns I-L) are linear interpolations of the exact binomial limits for each agency base n; flags use the exact tail probabilities.')
widths(ws,[46,12,12,9,14,14,18,18,14,14,14,14,14,18,18,8]); ws.freeze_panes='B4'

ws=wb.create_sheet('Sourcing')
header(ws,1,['Sourcing (contracting_usage)','Value in data']+TIERS+['Total','T3+ count','T3+ share','Python check: T3+ share'])
dpl=me[me.development_stage=='Deployed']
src=[('Vendor Purchased','Vendor Purchased'),('In-house Development','In-house Development'),('Mixed (contracting and in-house)','Contracting and In House')]
for i,(lab,val) in enumerate(src):
    r=i+2; ws.cell(row=r,column=1,value=lab); ws.cell(row=r,column=2,value=val)
    for j,t in enumerate(TIERS):
        ws.cell(row=r,column=3+j,value='=COUNTIFS(Coded_Use_Cases!$F$2:$F$75,"Deployed",Coded_Use_Cases!$G$2:$G$75,$B%d,Coded_Use_Cases!$K$2:$K$75,%s$1)'%(r,L(3+j)))
    ws.cell(row=r,column=8,value='=SUM(C%d:G%d)'%(r,r)); ws.cell(row=r,column=9,value='=E%d+F%d+G%d'%(r,r,r))
    ws.cell(row=r,column=10,value='=I%d/H%d'%(r,r)).number_format='0.0%'
    sub=dpl[dpl.contracting_usage==val]
    c=ws.cell(row=r,column=11,value=float(sub.tier.isin(['T3','T4','T5']).sum()/len(sub))); c.fill=CHK; c.number_format='0.0%'
ws.cell(row=5,column=1,value='Total')
for k in range(3,10): ws.cell(row=5,column=k,value='=SUM(%s2:%s4)'%(L(k),L(k)))
ws.cell(row=5,column=10,value='=I5/H5').number_format='0.0%'
c=ws.cell(row=5,column=11,value=float(dpl.tier.isin(['T3','T4','T5']).sum()/len(dpl))); c.fill=CHK; c.number_format='0.0%'
totrow(ws,5,1,11); box(ws,1,5,1,11)
ws.cell(row=7,column=1,value='Deployed use cases only. T3+ = rows coded T3, T4 or T5. contracting_usage is self-reported; vendor_name is not used.')
ws.cell(row=8,column=1,value='Deployed rows counted above'); ws.cell(row=8,column=8,value='=H5')
ws.cell(row=9,column=1,value='Deployed rows in Coded_Use_Cases'); ws.cell(row=9,column=8,value='=COUNTIF(Coded_Use_Cases!F2:F75,"Deployed")')
widths(ws,[36,26,7,7,7,7,7,8,10,10,22]); ws.freeze_panes='C2'

wb.save(OUT)
json.dump(dict(HP=HP,HD=HD,cD=cD,cP=cP,P0=P0,fun=fun),open(O+'_build_py_values.json','w'),default=float)
print('saved',OUT); print('HP',HP); print('HD',HD)

