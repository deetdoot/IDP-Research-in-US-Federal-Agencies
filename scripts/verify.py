import pandas as pd, json, collections
import os, sys
from pathlib import Path
R=Path(__file__).resolve().parents[1]  # repo root
C=str(R/'coding')+'/'; O=str(R/'results')+'/'; T=O+'tables/'
# source/ and filter/ inputs are not in this repo: set IDP_SRC to the federal-idp-coding folder
if 'IDP_SRC' not in os.environ: sys.exit('set IDP_SRC to the federal-idp-coding folder')
S=os.path.join(os.environ['IDP_SRC'],'')
inv=pd.read_csv(S+'source/inventory.csv',keep_default_na=False,dtype=str); inv['source_row']=range(1,len(inv)+1)
fl=pd.read_csv(S+'source/Final Filtered List of AI tools.csv',keep_default_na=False,dtype=str); fl['source_row']=fl.source_row.astype(int)
fi=pd.read_csv(S+'source/Filtered Tools - inventory.csv',keep_default_na=False,dtype=str); fi['source_row']=fi.source_row.astype(int)
dd=pd.read_csv(S+'filter/duplicate_decisions.csv')
j=json.load(open(C+'coding_eae_v1.0_2026-12-13.json'))
rec=pd.DataFrame(j['records'])
co=pd.read_csv(T+'included_coded.csv'); me=pd.read_csv(T+'included_coded_v2_merged.csv')
# mapping source_row
chk=inv.set_index('source_row').loc[fl.source_row]
print('source_row maps to inventory id:',(chk.id.values==fl.id.values).all(), 'use_case_name:',(chk.use_case_name.values==fl.use_case_name.values).all())
print('inventory stages',inv.development_stage.value_counts().to_dict())
st=inv[~inv.development_stage.isin(['Retired','Pre-deployment',''])]; print('Deployed+Pilot rows',len(st))
print('filtered subset of stage rows',set(fi.source_row)<=set(st.source_row), len(fi))
dropped=set(dd.source_row_a[dd.decision=='drop_a'])|set(dd.source_row_b[dd.decision=='drop_b']); print('dropped',sorted(dropped), inv.set_index('source_row').loc[sorted(dropped)][['agency','id','development_stage']].values.tolist())
print('final = filtered - dropped:', set(fl.source_row)==set(fi.source_row)-dropped, len(fl))
print('json records == final list rows:', set(rec.source_row)==set(fl.source_row), len(rec), rec.decision.value_counts().to_dict())
inc=rec[rec.decision=='include']
print('coded csv == json includes:', set(co.source_row)==set(inc.source_row), len(co), (co.set_index('source_row').tier.sort_index()==inc.set_index('source_row').tier.sort_index()).all())
# CDEROne
cd=co[co.system_name_ato.fillna('').str.contains('CDEROne')]; print('CDEROne rows',cd.source_row.tolist(), cd.tier.tolist(), cd.development_stage.unique())
exp=set(co.source_row)-set(cd.source_row)
print('merged rows != coded minus CDER + 1:', len(me), len(co)-len(cd)+1, set(me.source_row)==exp|{1986}, me[me.source_row==1986][['id','tier','development_stage','contracting_usage']].values.tolist())
# tiers of non-CDER rows equal
a=co.set_index('source_row').tier; b=me.set_index('source_row').tier
print('tier equal on common rows:', (a.loc[[s for s in b.index if s in a.index]]==b.loc[[s for s in b.index if s in a.index]]).all(), 'merged CDER tier =max:', max(cd.tier))
print(me.groupby(['development_stage','tier']).size().unstack(fill_value=0))
# base
dep=inv[inv.development_stage=='Deployed']; print('raw deployed',len(dep))
rem=set(cd.source_row)-{1986}|dropped
print('removed deployed rows:', len(rem), all(inv.set_index('source_row').loc[s].development_stage=='Deployed' for s in rem))
base=len(dep)-len(rem); print('base',base)
bag=dep.groupby('agency_name').size(); rg=inv.set_index('source_row').loc[sorted(rem)].groupby('agency_name').size()
print('HHS',bag['Department of Health and Human Services'],'-',rg.get('Department of Health and Human Services'),'DOJ',bag['Department of Justice'],'-',rg.get('Department of Justice'), 'agencies',len(bag))
print('exclude rules:'); ex=rec[rec.decision!='include']
print(collections.Counter((r.decision,tuple(r.rules)) for r in ex.itertuples()))
print(me.contracting_usage.value_counts(dropna=False).to_dict()); print(me[me.development_stage=='Deployed'].contracting_usage.value_counts(dropna=False).to_dict())
print('merged HI-based T4 rows', me[me.tier=='T4'][['source_row','id']].values.tolist())
print('guard: merged agency_name null?', me.agency_name.isna().sum())
