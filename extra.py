import pyreadstat, numpy as np, pandas as pd, json, sys
from scipy import stats
df,m=pyreadstat.read_sav(sys.argv[1])
R=json.load(open(sys.argv[2]))
t=df.WP19996.where(df.WP19996.isin([1,2,3,4])); tb=(t<=2).astype(float).where(t.notna())
d=pd.DataFrame({'tb':tb,'age':df.AGE_COHORT,'w':df.PROJWT,'wbi':df.WBI,'c':df.WP5}).dropna(subset=['tb','age'])
def wp(g):
    w=g.w.values; p=np.average(g.tb,weights=w); ne=w.sum()**2/(w**2).sum(); return p,ne
(p1,n1),(p2,n2)=wp(d[d.age==1]),wp(d[d.age==5])
se=np.sqrt(p1*(1-p1)/n1+p2*(1-p2)/n2); z=(p1-p2)/se
R['age_weighted']={'p_young':p1,'p_old':p2,'neff_young':n1,'neff_old':n2,'z':z,'p':2*stats.norm.sf(abs(z)),'diff':p1-p2,'ci':[p1-p2-1.96*se,p1-p2+1.96*se]}
# composition: share 65+ in sample & trust by WBI
comp={}
for k,g in d.groupby('wbi'):
    if k==0: continue
    comp[int(k)]={'share65_sample':float((g.age==5).mean()*100),'trust_w':float(np.average(g.tb,weights=g.w)*100),'n':int(len(g)),'pop_share':float(g.w.sum()/d.w.sum()*100)}
R['age_comp']=comp
# within-country young vs old difference: count countries where young>old (weighted)
diffs=[]
for c,g in d.groupby('c'):
    y,o=g[g.age==1],g[g.age==5]
    if len(y)>30 and len(o)>30: diffs.append(np.average(y.tb,weights=y.w)-np.average(o.tb,weights=o.w))
diffs=np.array(diffs)
R['age_within_country']={'n':int(len(diffs)),'n_young_higher':int((diffs>0).sum()),'median_diff':float(np.median(diffs)*100)}
json.dump(R,open(sys.argv[2],'w'),ensure_ascii=False,indent=1)
print(R['age_weighted']);print(comp);print(R['age_within_country'])
