"""WGM 2026 — 懂得越多，就越相信科學嗎？  第16組結案分析
Data: Wellcome_022026_NEW_CHINA_PUBLIC_RELEASE.sav (143,620 respondents, 140 countries)

Coding decisions
- Trust in science (WP19996): 1 A lot / 2 Some / 3 Not much / 4 Not at all -> reversed to 1..4 (4 = a lot).
  Binary "trust" = A lot or Some.
- Self-rated science knowledge (WP19976): 1 A lot .. 4 Nothing at all -> reversed to 1..4 (4 = a lot).
- DK / Refused -> missing; each analysis is complete-case on its own variables.
- Tests use the unweighted sample. Descriptive percentages and the regional
  interval estimates use the population weight PROJWT (CIs with Kish effective n).
"""
import json, sys
import numpy as np, pandas as pd, pyreadstat
from scipy import stats
from statsmodels.miscmodels.ordinal_model import OrderedModel
from statsmodels.stats.proportion import proportions_ztest
import matplotlib; matplotlib.use("Agg")

SAV = sys.argv[1]
OUT = sys.argv[2]
df, meta = pyreadstat.read_sav(SAV)
N_RAW, N_CTRY = len(df), df["WP5"].nunique()

def rev(s):
    s = s.where(s.isin([1, 2, 3, 4]))
    return 5 - s

d = pd.DataFrame({
    "trust": rev(df["WP19996"]),
    "know": rev(df["WP19976"]),
    "educ": df["WP3117"].where(df["WP3117"].isin([1, 2, 3])),
    "agec": df["AGE_COHORT"],
    "region": df["Global_Region"],
    "w": df["PROJWT"],
})
d["trust_bin"] = (d["trust"] >= 3).astype(float).where(d["trust"].notna())
RLAB = meta.variable_value_labels["Global_Region"]
R = {}

def wpct(x, w):
    m = x.notna()
    return float(np.average(x[m], weights=w[m]) * 100)

R["n_raw"], R["n_countries"] = N_RAW, int(N_CTRY)
R["n_trust_valid"] = int(d["trust"].notna().sum())
R["trust_dist_w"] = {int(k): float(v) for k, v in
    (d.dropna(subset=["trust"]).groupby("trust")["w"].sum() /
     d.dropna(subset=["trust"])["w"].sum() * 100).items()}
R["trust_dk_pct"] = float((df["WP19996"].isin([98, 99])).mean() * 100)
R["global_trust_w"] = wpct(d["trust_bin"], d["w"])
R["know_dist_w"] = {int(k): float(v) for k, v in
    (d.dropna(subset=["know"]).groupby("know")["w"].sum() /
     d.dropna(subset=["know"])["w"].sum() * 100).items()}

# 1. Spearman: knowledge x trust
a = d.dropna(subset=["know", "trust"])
rho, p = stats.spearmanr(a["know"], a["trust"])
R["spearman"] = {"rho": float(rho), "p": float(p), "n": int(len(a))}
R["trust_by_know_w"] = {int(k): wpct(g["trust_bin"], g["w"]) for k, g in a.groupby("know")}
# within-country Spearman as robustness (median across countries)
rc = []
for c, g in df.assign(k=d["know"], t=d["trust"]).dropna(subset=["k", "t"]).groupby("WP5"):
    if g["k"].nunique() > 1 and g["t"].nunique() > 1:
        rc.append(stats.spearmanr(g["k"], g["t"])[0])
rc = np.array(rc)
R["spearman_country"] = {"median": float(np.median(rc)), "n_pos": int((rc > 0).sum()), "n": int(len(rc)),
                         "q1": float(np.percentile(rc, 25)), "q3": float(np.percentile(rc, 75))}

# 2. Chi-square independence: education x trust (4 levels)
a = d.dropna(subset=["educ", "trust"])
ct = pd.crosstab(a["educ"], a["trust"])
chi2, p, dof, exp = stats.chi2_contingency(ct)
V = np.sqrt(chi2 / (ct.values.sum() * (min(ct.shape) - 1)))
R["chi_educ"] = {"chi2": float(chi2), "p": float(p), "dof": int(dof), "cramers_v": float(V),
                 "n": int(ct.values.sum()), "min_expected": float(exp.min())}
R["trust_by_educ_w"] = {int(k): wpct(g["trust_bin"], g["w"]) for k, g in a.groupby("educ")}
R["educ_dist_by_trust_w"] = {int(e): {int(t): float(v) for t, v in
    (g.groupby("trust")["w"].sum() / g["w"].sum() * 100).items()} for e, g in a.groupby("educ")}

# 3. Two-proportion z test: 15–24 vs 65+
a = d.dropna(subset=["agec", "trust_bin"])
y, o = a[a["agec"] == 1], a[a["agec"] == 5]
cnt = np.array([y["trust_bin"].sum(), o["trust_bin"].sum()]); nob = np.array([len(y), len(o)])
z, p = proportions_ztest(cnt, nob)
p1, p2 = cnt / nob
se = np.sqrt(p1 * (1 - p1) / nob[0] + p2 * (1 - p2) / nob[1])
R["age_z"] = {"z": float(z), "p": float(p), "p_young": float(p1), "p_old": float(p2),
              "n_young": int(nob[0]), "n_old": int(nob[1]),
              "diff": float(p1 - p2), "ci": [float(p1 - p2 - 1.96 * se), float(p1 - p2 + 1.96 * se)]}
R["trust_by_age_w"] = {int(k): wpct(g["trust_bin"], g["w"]) for k, g in a.groupby("agec")}
R["trust_by_age_unw"] = {int(k): float(g["trust_bin"].mean() * 100) for k, g in a.groupby("agec")}

# 4. Regions: weighted proportion CIs (Kish n_eff) + chi-square homogeneity
a = d.dropna(subset=["region", "trust_bin"])
reg = []
for r, g in a.groupby("region"):
    w = g["w"].values; pr = np.average(g["trust_bin"], weights=w)
    neff = w.sum() ** 2 / (w ** 2).sum()
    h = 1.96 * np.sqrt(pr * (1 - pr) / neff)
    reg.append({"code": int(r), "name": RLAB[r], "p": float(pr * 100), "lo": float((pr - h) * 100),
                "hi": float((pr + h) * 100), "n": int(len(g)), "neff": float(neff)})
reg.sort(key=lambda x: -x["p"])
R["regions"] = reg
ct = pd.crosstab(a["region"], a["trust_bin"])
chi2, p, dof, exp = stats.chi2_contingency(ct)
R["chi_region"] = {"chi2": float(chi2), "p": float(p), "dof": int(dof),
                   "cramers_v": float(np.sqrt(chi2 / ct.values.sum())), "n": int(ct.values.sum())}
# country extremes (weighted)
cc = df.assign(t=d["trust_bin"]).dropna(subset=["t"])
cl = meta.variable_value_labels["WP5"]
cp = cc.groupby("WP5").apply(lambda g: np.average(g["t"], weights=g["PROJWT"]) * 100, include_groups=False).sort_values()
R["country_low"] = [(cl[k], float(v)) for k, v in cp.head(5).items()]
R["country_high"] = [(cl[k], float(v)) for k, v in cp.tail(5)[::-1].items()]
tw = [k for k, v in cl.items() if v == "Taiwan"]
R["taiwan"] = float(cp[tw[0]]) if tw and tw[0] in cp.index else None
R["country_range_n"] = int(len(cp))

# 5. Ordinal logistic regression
a = d.dropna(subset=["trust", "know", "educ", "agec", "region"]).copy()
X = pd.concat([
    pd.get_dummies(a["know"].astype(int), prefix="know").drop(columns="know_1"),
    pd.get_dummies(a["educ"].astype(int), prefix="educ").drop(columns="educ_1"),
    pd.get_dummies(a["agec"].astype(int), prefix="age").drop(columns="age_1"),
    pd.get_dummies(a["region"].astype(int), prefix="reg").drop(columns="reg_15"),  # ref: Northern Europe
], axis=1).astype(float)
m = OrderedModel(a["trust"].astype(int), X, distr="logit").fit(method="bfgs", maxiter=2000, disp=False)
ci = m.conf_int()
coef = {}
for k in X.columns:
    coef[k] = {"or": float(np.exp(m.params[k])), "lo": float(np.exp(ci.loc[k, 0])),
               "hi": float(np.exp(ci.loc[k, 1])), "p": float(m.pvalues[k])}
R["ologit"] = {"n": int(len(a)), "coef": coef, "llf": float(m.llf), "converged": bool(m.mle_retvals["converged"])}
# null model for McFadden pseudo R2
props = a["trust"].value_counts(normalize=True)
ll0 = float((a["trust"].map(props).apply(np.log)).sum())
R["ologit"]["pseudo_r2"] = 1 - m.llf / ll0
# Proportional-odds check: binary logits at each cut point, compare key ORs
import statsmodels.api as sm
po = {}
for cut in [2, 3, 4]:
    yb = (a["trust"] >= cut).astype(int)
    b = sm.Logit(yb, sm.add_constant(X)).fit(disp=False, maxiter=200)
    po[cut] = {k: float(np.exp(b.params[k])) for k in ["know_4", "educ_3", "age_5"]}
R["po_check"] = po
R["region_label"] = {int(k): v for k, v in RLAB.items()}

json.dump(R, open(f"{OUT}/results.json", "w"), ensure_ascii=False, indent=1)
print(json.dumps({k: R[k] for k in ["n_raw", "n_trust_valid", "trust_dk_pct", "global_trust_w", "spearman",
       "spearman_country", "trust_by_know_w", "chi_educ", "trust_by_educ_w", "age_z", "trust_by_age_w",
       "chi_region", "country_low", "country_high", "taiwan"]}, ensure_ascii=False, indent=1))
print("REGIONS"); [print(r) for r in reg]
print("OLOGIT n", R["ologit"]["n"], "pseudoR2", R["ologit"]["pseudo_r2"], "conv", R["ologit"]["converged"])
for k, v in coef.items(): print(k, {kk: round(vv, 4) for kk, vv in v.items()})
print("PO", po)
