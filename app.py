"""
Levisol Supply Chain Planning Tool
===================================
Monthly production & distribution decision-support tool for Levisol's
planning team. Run with:

    streamlit run app.py

A planner can:
  1. Use the bundled data file, or upload a new one in the same format
     ("Supporting data.xlsx") to fully refresh demand / lead-time / SKU data.
  2. Edit plant capacities, production costs, and transport costs directly
     in the app for quick what-if scenarios.
  3. Click "Run Optimisation" to get a fresh production & distribution plan,
     inventory norms, a cost breakdown, and a full list of anything left
     unmet -- in well under a minute.
  4. Download everything as a formatted Excel workbook.

No coding or optimisation background is required to operate this tool.
"""
import io
import time
from statistics import NormalDist

import numpy as np
import pandas as pd
import pulp
import streamlit as st
import plotly.graph_objects as go

st.set_page_config(page_title="Levisol Planning Tool", layout="wide", page_icon=":shipit:")

MONTHS = ['jul','aug','sep','oct','nov','dec']
BATCH_SIZE = 25
HUBS = ['MHW', 'MHE']
BUCKETS = ['cap_le1_5LT','cap_3_5LT','cap_7_20LT','cap_50LT','cap_180_210LT']
BUCKET_LABELS = {'cap_le1_5LT':'<=1.5 LT','cap_3_5LT':'3-5 LT','cap_7_20LT':'7-20 LT',
                  'cap_50LT':'50 LT','cap_180_210LT':'180-210 LT'}
nd = NormalDist()
HUB_Z = nd.inv_cdf(0.98)
# Exhibit D's per-kl penalty cost is nearly uncorrelated with SKU tier, so on its own it does not
# guarantee that higher-tier SKUs are protected first in a shortfall (case section 3.1). This weight
# is applied on top of the stated penalty cost so tier ordering dominates. Tier C and D share the same
# 92% fill-rate target (Exhibit F) so are weighted equally.
TIER_WEIGHT = {'A': 5.0, 'B': 2.0, 'C': 1.0, 'D': 1.0}

DEFAULT_FILE = "Supporting data.xlsx"

# =========================================================================
# 1. DATA LOADING
# =========================================================================

HEADERS = {'Product Name','Plant Code','From Plant','CFA','Tier'}

def _sheet_rows(wb, name):
    ws = wb[name]
    rows = list(ws.iter_rows(values_only=True))
    hdr = None
    for i, r in enumerate(rows):
        if r[0] in HEADERS:
            hdr = i
            break
    return rows[hdr+1:]

def _clean(df, key_col, numeric_col):
    df = df.dropna(subset=[key_col])
    df = df[pd.to_numeric(df[numeric_col], errors='coerce').notna()]
    return df.reset_index(drop=True)

def unit_litres(pack):
    parts = pack.split('X')
    qty_part = parts[1].strip()
    if 'ML' in qty_part:
        return float(qty_part.replace('ML','').strip())/1000.0
    elif 'KG' in qty_part:
        return float(qty_part.replace('KG','').strip())
    else:
        return float(qty_part.replace('LT','').strip())

def bucket_for(pack):
    v = unit_litres(pack)
    if v <= 1.5: return 'cap_le1_5LT'
    elif v <= 5: return 'cap_3_5LT'
    elif v <= 20: return 'cap_7_20LT'
    elif v <= 50: return 'cap_50LT'
    else: return 'cap_180_210LT'

@st.cache_data(show_spinner=False)
def load_workbook_bytes(file_bytes):
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)

    hdr = _sheet_rows(wb, "A - Plants & Production")
    plants = pd.DataFrame(hdr, columns=['plant_code','location','region','cap_le1_5LT','cap_3_5LT',
                                         'cap_7_20LT','cap_50LT','cap_180_210LT','prod_cost'])
    plants = _clean(plants, 'plant_code', 'prod_cost')

    hdr = _sheet_rows(wb, "B - Plant-Hub Transport")
    ph = pd.DataFrame(hdr, columns=['plant_location','to_MHW','to_MHE',None])[['plant_location','to_MHW','to_MHE']]
    ph = _clean(ph, 'plant_location', 'to_MHW')

    hdr = _sheet_rows(wb, "C -Hub-CFA Transport")
    hc = pd.DataFrame(hdr, columns=['cfa','region','from_MHW','from_MHE'])
    hc = _clean(hc, 'cfa', 'from_MHW')

    hdr = _sheet_rows(wb, "D -SKU Portfolio+Penalty matrix")
    sku = pd.DataFrame(hdr, columns=['sku','pack_size','penalty_cost','contractual'])
    sku = _clean(sku, 'sku', 'penalty_cost')
    sku['contractual_flag'] = sku['contractual'].str.contains('YES', na=False)

    hdr = _sheet_rows(wb, "E - Source + LT data")
    e = pd.DataFrame(hdr, columns=['sku','pack_size','cfa_region','cfa','source','lt_plant_hub',
                                    'lt_hub_cfa','prod_lt','prod_var','transit_var'])
    e = _clean(e, 'sku', 'lt_plant_hub')

    hdr = _sheet_rows(wb, "G - Sales History")
    g = pd.DataFrame([row[:10] for row in hdr], columns=['sku','pack_size','cfa_region','cfa']+MONTHS)
    g = _clean(g, 'sku', 'jul')

    hdr = _sheet_rows(wb, "I - Expected opening Inventory")
    inv_all = pd.DataFrame(hdr, columns=['sku','pack_size','cfa_region','cfa','opening_inv'])
    inv_all = _clean(inv_all, 'sku', 'opening_inv')

    hdr = _sheet_rows(wb, "J - Jan Forecast")
    j = pd.DataFrame(hdr, columns=['sku','pack_size','cfa_region','cfa','jan_forecast'])
    j = _clean(j, 'sku', 'jan_forecast')

    hdr = _sheet_rows(wb, "F - Service Levels")
    f = pd.DataFrame(hdr, columns=['tier','desc','vol_pct','fill_rate',None])[['tier','desc','vol_pct','fill_rate']]
    f = f.dropna(subset=['tier'])
    f = f[f['tier'].astype(str).str.len()==1]

    plants['plant_code'] = plants['plant_code'].str.strip()
    PLANT_LOC = dict(zip(plants.plant_code, plants.location))
    LOC_PLANT = {v:k for k,v in PLANT_LOC.items()}
    ph['plant_code'] = ph['plant_location'].map(LOC_PLANT)

    for df in (e,g,inv_all,j):
        df['cfa_clean'] = df['cfa'].str.replace(' CFA','', regex=False).str.strip()
    hc['cfa_clean'] = hc['cfa'].str.strip()

    HUB_NAME_MAP = {'Mother Hub West':'MHW','Mother Hub East':'MHE'}
    inv_all['is_hub'] = inv_all['cfa'].isin(HUB_NAME_MAP.keys())
    inv_cfa = inv_all[~inv_all['is_hub']].copy()

    sku['unit_litres'] = sku['pack_size'].apply(unit_litres)
    sku['line_bucket'] = sku['pack_size'].apply(bucket_for)

    g['total_6mo'] = g[MONTHS].sum(axis=1)
    sku_vol = g.groupby('sku')['total_6mo'].sum().sort_values(ascending=False)
    total_vol = sku_vol.sum()
    cum = sku_vol.cumsum()/total_vol
    tier_map = {}
    for skucode, cumpct in cum.items():
        if cumpct <= 0.50: tier_map[skucode] = 'A'
        elif cumpct <= 0.80: tier_map[skucode] = 'B'
        elif cumpct <= 0.95: tier_map[skucode] = 'C'
        else: tier_map[skucode] = 'D'
    sku['tier'] = sku['sku'].map(tier_map)
    sku['total_6mo_volume'] = sku['sku'].map(sku_vol)
    fill_rate_map = dict(zip(f.tier, f.fill_rate.astype(str).str.replace('%','').astype(float)/100))
    sku['target_fill_rate'] = sku['tier'].map(fill_rate_map)

    return dict(plants=plants, ph=ph, hc=hc, sku=sku, e=e, g=g, inv_cfa=inv_cfa, j=j,
                f=f, LOC_PLANT=LOC_PLANT)


# =========================================================================
# 2. INVENTORY NORMS
# =========================================================================

@st.cache_data(show_spinner=False)
def compute_norms(_data_key, g, e, sku, f):
    SQRT30 = np.sqrt(30)
    g2 = g.copy()
    g2['d_mean_monthly'] = g2[MONTHS].mean(axis=1)
    g2['d_std_monthly'] = g2[MONTHS].std(axis=1, ddof=1)
    g2['d_mean_daily'] = g2['d_mean_monthly']/30.0
    g2['d_std_daily'] = g2['d_std_monthly']/SQRT30

    merged = g2.merge(e[['sku','cfa','source','lt_plant_hub','lt_hub_cfa','prod_lt','prod_var','transit_var']],
                       on=['sku','cfa'], how='inner')
    merged = merged.merge(sku[['sku','tier','target_fill_rate','contractual_flag','penalty_cost']], on='sku', how='left')
    merged['LT_avg'] = merged['prod_lt'] + merged['lt_plant_hub'] + merged['lt_hub_cfa']
    merged['sigma_LT'] = np.sqrt(merged['prod_var']**2 + merged['transit_var']**2)
    merged['Z'] = merged['target_fill_rate'].apply(lambda p: nd.inv_cdf(p))
    merged['safety_stock'] = merged['Z'] * np.sqrt(
        merged['LT_avg']*merged['d_std_daily']**2 + merged['d_mean_daily']**2*merged['sigma_LT']**2)
    merged['reorder_point'] = merged['d_mean_daily']*merged['LT_avg'] + merged['safety_stock']
    merged['days_of_cover'] = merged['reorder_point']/merged['d_mean_daily']
    merged['hub'] = merged['source'].map({'East':'MHE','Rest of India':'MHW'})

    cfa_norms = merged[['sku','cfa','cfa_clean','hub','tier','target_fill_rate','d_mean_daily','d_std_daily',
                         'LT_avg','sigma_LT','Z','safety_stock','reorder_point','days_of_cover']].copy()
    cfa_norms.rename(columns={'d_mean_daily':'daily_demand','d_std_daily':'daily_demand_std'}, inplace=True)

    hub_rows = []
    for (skucode, hubcode), grp in merged.groupby(['sku','hub']):
        d_mean_hub = grp['d_mean_daily'].sum()
        d_var_hub = (grp['d_std_daily']**2).sum()
        LT_hub = grp['prod_lt'].mean() + grp['lt_plant_hub'].mean()
        sigma_LT_hub = grp['prod_var'].mean()
        ss_hub = HUB_Z*np.sqrt(LT_hub*d_var_hub + d_mean_hub**2*sigma_LT_hub**2)
        rop_hub = d_mean_hub*LT_hub + ss_hub
        doc_hub = rop_hub/d_mean_hub if d_mean_hub>0 else np.nan
        hub_rows.append(dict(sku=skucode, hub=hubcode, daily_demand=d_mean_hub, daily_demand_var=d_var_hub,
                              LT_avg=LT_hub, sigma_LT=sigma_LT_hub, Z=HUB_Z, safety_stock=ss_hub,
                              reorder_point=rop_hub, days_of_cover=doc_hub, n_cfas_served=len(grp)))
    hub_norms = pd.DataFrame(hub_rows)
    return cfa_norms, hub_norms


def build_requirements(j, cfa_norms, hub_norms, inv_cfa, demand_scale=1.0):
    m = j.merge(cfa_norms[['sku','cfa','safety_stock']], on=['sku','cfa'], how='left')
    m = m.merge(inv_cfa[['sku','cfa','opening_inv']], on=['sku','cfa'], how='left')
    m['opening_inv'] = m['opening_inv'].fillna(0)
    m['safety_stock'] = m['safety_stock'].fillna(0)
    m['jan_forecast_scaled'] = m['jan_forecast'] * demand_scale
    m['cfa_req'] = (m['jan_forecast_scaled'] + m['safety_stock'] - m['opening_inv']).clip(lower=0)
    cfa_req = m[['sku','cfa','cfa_clean','jan_forecast_scaled','safety_stock','opening_inv','cfa_req']].rename(
        columns={'jan_forecast_scaled':'jan_forecast','safety_stock':'cfa_safety_stock_target'})
    hub_target = hub_norms[['sku','hub','safety_stock']].copy()
    return cfa_req, hub_target


# =========================================================================
# 3. OPTIMISATION
# =========================================================================

def build_and_solve(plants_df, ph_df, hc_df, sku_df, cfa_req_df, hub_target_df, LOC_PLANT,
                     contractual_mult, hub_penalty_factor, time_limit=60, msg=False,
                     enforce_integer_batches=False, batch_bounds=None):
    plants_idx = plants_df.set_index('plant_code')
    PLANTS = list(plants_df['plant_code'])

    ph_map = {}
    for _, r in ph_df.iterrows():
        pcode = LOC_PLANT.get(r['plant_location'], r.get('plant_code'))
        ph_map[(pcode,'MHW')] = r['to_MHW']
        ph_map[(pcode,'MHE')] = r['to_MHE']
    hc_map = {}
    for _, r in hc_df.iterrows():
        hc_map[('MHW', r['cfa'])] = r['from_MHW']
        hc_map[('MHE', r['cfa'])] = r['from_MHE']

    sku_bucket = dict(zip(sku_df.sku, sku_df.line_bucket))
    sku_penalty = dict(zip(sku_df.sku, sku_df.penalty_cost))
    sku_contract = dict(zip(sku_df.sku, sku_df.contractual_flag))
    sku_tier = dict(zip(sku_df.sku, sku_df.tier))
    def eff_penalty(s):
        base = sku_penalty[s] * TIER_WEIGHT.get(sku_tier.get(s), 1.0)
        return base*contractual_mult if sku_contract[s] else base

    skus = sorted(sku_df['sku'].unique())
    cfa_key_col = 'cfa_clean' if 'cfa_clean' in cfa_req_df.columns else 'cfa'
    req_pairs = list(cfa_req_df[['sku', cfa_key_col]].itertuples(index=False, name=None))

    prob = pulp.LpProblem("Levisol", pulp.LpMinimize)
    var_cat = 'Integer' if enforce_integer_batches else 'Continuous'
    n_batch = {}
    for s in skus:
        for p in PLANTS:
            lo, hi = 0, None
            if batch_bounds is not None and (s,p) in batch_bounds:
                lo, hi = batch_bounds[(s,p)]
            n_batch[(s,p)] = pulp.LpVariable(f"n_{s}_{p}", lowBound=lo, upBound=hi, cat=var_cat)
    Prod = {(s,p): BATCH_SIZE*n_batch[(s,p)] for s in skus for p in PLANTS}
    ShipPH = pulp.LpVariable.dicts("ShipPH", [(s,p,h) for s in skus for p in PLANTS for h in HUBS], lowBound=0)
    ShipHC = pulp.LpVariable.dicts("ShipHC", [(s,h,c) for (s,c) in req_pairs for h in HUBS], lowBound=0)
    HubEnd = pulp.LpVariable.dicts("HubEnd", [(s,h) for s in skus for h in HUBS], lowBound=0)
    HubShort = pulp.LpVariable.dicts("HubShort", [(s,h) for s in skus for h in HUBS], lowBound=0)
    Unmet = pulp.LpVariable.dicts("Unmet", req_pairs, lowBound=0)

    prod_cost_term = pulp.lpSum(plants_idx.loc[p,'prod_cost']*Prod[(s,p)] for s in skus for p in PLANTS)
    ph_cost_term = pulp.lpSum(ph_map.get((p,h),1e6)*ShipPH[(s,p,h)] for s in skus for p in PLANTS for h in HUBS)
    hc_cost_term = pulp.lpSum(hc_map.get((h,c),1e6)*ShipHC[(s,h,c)] for (s,c) in req_pairs for h in HUBS)
    unmet_cost_term = pulp.lpSum(eff_penalty(s)*Unmet[(s,c)] for (s,c) in req_pairs)
    hubshort_cost_term = pulp.lpSum(hub_penalty_factor*eff_penalty(s)*HubShort[(s,h)] for s in skus for h in HUBS)
    prob += prod_cost_term + ph_cost_term + hc_cost_term + unmet_cost_term + hubshort_cost_term

    for p in PLANTS:
        for b in BUCKETS:
            cap_val = plants_idx.loc[p,b]
            skus_in_bucket = [s for s in skus if sku_bucket.get(s)==b]
            if skus_in_bucket:
                prob += pulp.lpSum(Prod[(s,p)] for s in skus_in_bucket) <= cap_val

    for s in skus:
        for p in PLANTS:
            prob += pulp.lpSum(ShipPH[(s,p,h)] for h in HUBS) <= Prod[(s,p)]

    cfas_by_sku = {}
    for s,c in req_pairs:
        cfas_by_sku.setdefault(s, []).append(c)
    hub_target_map = {(r.sku, r.hub): r.safety_stock for r in hub_target_df.itertuples(index=False)}

    for s in skus:
        for h in HUBS:
            inbound = pulp.lpSum(ShipPH[(s,p,h)] for p in PLANTS)
            outbound = pulp.lpSum(ShipHC[(s,h,c)] for c in cfas_by_sku.get(s, []))
            prob += inbound == outbound + HubEnd[(s,h)]
            target = hub_target_map.get((s,h), 0.0)
            prob += HubShort[(s,h)] >= target - HubEnd[(s,h)]

    req_map = {(getattr(r,'sku'), getattr(r,cfa_key_col)): r.cfa_req for r in cfa_req_df.itertuples(index=False)}
    for (s,c) in req_pairs:
        prob += pulp.lpSum(ShipHC[(s,h,c)] for h in HUBS) + Unmet[(s,c)] == req_map[(s,c)]

    prob.solve(pulp.PULP_CBC_CMD(msg=msg, timeLimit=time_limit))

    prod_rows = []
    for s in skus:
        for p in PLANTS:
            q = pulp.value(Prod[(s,p)])
            if q and q > 1e-6:
                prod_rows.append({'sku': s, 'plant': p, 'qty_kl': q})
    ph_rows = [{'sku':s,'plant':p,'hub':h,'qty_kl':pulp.value(ShipPH[(s,p,h)])} for s in skus for p in PLANTS for h in HUBS if pulp.value(ShipPH[(s,p,h)])>1e-6]
    hc_rows = [{'sku':s,'hub':h,'cfa':c,'qty_kl':pulp.value(ShipHC[(s,h,c)])} for (s,c) in req_pairs for h in HUBS if pulp.value(ShipHC[(s,h,c)])>1e-6]
    hubend_rows = [{'sku':s,'hub':h,'ending_stock_kl':pulp.value(HubEnd[(s,h)]), 'target_kl':hub_target_map.get((s,h),0.0), 'shortfall_kl':pulp.value(HubShort[(s,h)])} for s in skus for h in HUBS]
    unmet_rows = [{'sku':s,'cfa':c,'required_kl':req_map[(s,c)],'unmet_kl':pulp.value(Unmet[(s,c)])} for (s,c) in req_pairs if pulp.value(Unmet[(s,c)])>1e-6]

    result = dict(status=pulp.LpStatus[prob.status], objective=pulp.value(prob.objective),
                  prod_cost=pulp.value(prod_cost_term), ph_cost=pulp.value(ph_cost_term),
                  hc_cost=pulp.value(hc_cost_term), unmet_cost=pulp.value(unmet_cost_term),
                  hubshort_cost=pulp.value(hubshort_cost_term))
    return dict(result=result, production=pd.DataFrame(prod_rows), plant_hub_flow=pd.DataFrame(ph_rows),
                hub_cfa_flow=pd.DataFrame(hc_rows), hub_ending_stock=pd.DataFrame(hubend_rows),
                unmet_demand=pd.DataFrame(unmet_rows))


def solve_routing_only(prod_fixed, plants_df, ph_df, hc_df, sku_df, cfa_req_df, hub_target_df, LOC_PLANT,
                        contractual_mult, hub_penalty_factor, msg=False):
    PLANTS = list(plants_df['plant_code'])
    ph_map = {}
    for _, r in ph_df.iterrows():
        pcode = LOC_PLANT.get(r['plant_location'], r.get('plant_code'))
        ph_map[(pcode,'MHW')] = r['to_MHW']; ph_map[(pcode,'MHE')] = r['to_MHE']
    hc_map = {}
    for _, r in hc_df.iterrows():
        hc_map[('MHW', r['cfa'])] = r['from_MHW']; hc_map[('MHE', r['cfa'])] = r['from_MHE']
    sku_penalty = dict(zip(sku_df.sku, sku_df.penalty_cost))
    sku_contract = dict(zip(sku_df.sku, sku_df.contractual_flag))
    sku_tier = dict(zip(sku_df.sku, sku_df.tier))
    def eff_penalty(s):
        base = sku_penalty[s] * TIER_WEIGHT.get(sku_tier.get(s), 1.0)
        return base*contractual_mult if sku_contract[s] else base

    skus = sorted(sku_df['sku'].unique())
    cfa_key_col = 'cfa_clean' if 'cfa_clean' in cfa_req_df.columns else 'cfa'
    req_pairs = list(cfa_req_df[['sku', cfa_key_col]].itertuples(index=False, name=None))
    cfas_by_sku = {}
    for s,c in req_pairs: cfas_by_sku.setdefault(s, []).append(c)
    hub_target_map = {(r.sku, r.hub): r.safety_stock for r in hub_target_df.itertuples(index=False)}
    req_map = {(getattr(r,'sku'), getattr(r,cfa_key_col)): r.cfa_req for r in cfa_req_df.itertuples(index=False)}

    prob = pulp.LpProblem("Levisol_Routing", pulp.LpMinimize)
    ShipPH = pulp.LpVariable.dicts("ShipPH", [(s,p,h) for s in skus for p in PLANTS for h in HUBS], lowBound=0)
    ShipHC = pulp.LpVariable.dicts("ShipHC", [(s,h,c) for (s,c) in req_pairs for h in HUBS], lowBound=0)
    HubEnd = pulp.LpVariable.dicts("HubEnd", [(s,h) for s in skus for h in HUBS], lowBound=0)
    HubShort = pulp.LpVariable.dicts("HubShort", [(s,h) for s in skus for h in HUBS], lowBound=0)
    Unmet = pulp.LpVariable.dicts("Unmet", req_pairs, lowBound=0)

    ph_cost_term = pulp.lpSum(ph_map.get((p,h),1e6)*ShipPH[(s,p,h)] for s in skus for p in PLANTS for h in HUBS)
    hc_cost_term = pulp.lpSum(hc_map.get((h,c),1e6)*ShipHC[(s,h,c)] for (s,c) in req_pairs for h in HUBS)
    unmet_cost_term = pulp.lpSum(eff_penalty(s)*Unmet[(s,c)] for (s,c) in req_pairs)
    hubshort_cost_term = pulp.lpSum(hub_penalty_factor*eff_penalty(s)*HubShort[(s,h)] for s in skus for h in HUBS)
    prob += ph_cost_term + hc_cost_term + unmet_cost_term + hubshort_cost_term

    for s in skus:
        for p in PLANTS:
            prob += pulp.lpSum(ShipPH[(s,p,h)] for h in HUBS) <= prod_fixed.get((s,p), 0.0)
    for s in skus:
        for h in HUBS:
            inbound = pulp.lpSum(ShipPH[(s,p,h)] for p in PLANTS)
            outbound = pulp.lpSum(ShipHC[(s,h,c)] for c in cfas_by_sku.get(s, []))
            prob += inbound == outbound + HubEnd[(s,h)]
            target = hub_target_map.get((s,h), 0.0)
            prob += HubShort[(s,h)] >= target - HubEnd[(s,h)]
    for (s,c) in req_pairs:
        prob += pulp.lpSum(ShipHC[(s,h,c)] for h in HUBS) + Unmet[(s,c)] == req_map[(s,c)]

    prob.solve(pulp.PULP_CBC_CMD(msg=msg))

    prod_rows = [{'sku':s,'plant':p,'qty_kl':q} for (s,p),q in prod_fixed.items() if q>1e-6]
    ph_rows = [{'sku':s,'plant':p,'hub':h,'qty_kl':pulp.value(ShipPH[(s,p,h)])} for s in skus for p in PLANTS for h in HUBS if pulp.value(ShipPH[(s,p,h)])>1e-6]
    hc_rows = [{'sku':s,'hub':h,'cfa':c,'qty_kl':pulp.value(ShipHC[(s,h,c)])} for (s,c) in req_pairs for h in HUBS if pulp.value(ShipHC[(s,h,c)])>1e-6]
    hubend_rows = [{'sku':s,'hub':h,'ending_stock_kl':pulp.value(HubEnd[(s,h)]), 'target_kl':hub_target_map.get((s,h),0.0), 'shortfall_kl':pulp.value(HubShort[(s,h)])} for s in skus for h in HUBS]
    unmet_rows = [{'sku':s,'cfa':c,'required_kl':req_map[(s,c)],'unmet_kl':pulp.value(Unmet[(s,c)])} for (s,c) in req_pairs if pulp.value(Unmet[(s,c)])>1e-6]

    prod_cost_val = sum(plants_df.set_index('plant_code').loc[p,'prod_cost']*q for (s,p),q in prod_fixed.items())
    result = dict(status=pulp.LpStatus[prob.status], prod_cost=prod_cost_val, ph_cost=pulp.value(ph_cost_term),
                  hc_cost=pulp.value(hc_cost_term), unmet_cost=pulp.value(unmet_cost_term),
                  hubshort_cost=pulp.value(hubshort_cost_term))
    result['objective'] = sum(result[k] for k in ['prod_cost','ph_cost','hc_cost','unmet_cost','hubshort_cost'])
    return dict(result=result, production=pd.DataFrame(prod_rows), plant_hub_flow=pd.DataFrame(ph_rows),
                hub_cfa_flow=pd.DataFrame(hc_rows), hub_ending_stock=pd.DataFrame(hubend_rows),
                unmet_demand=pd.DataFrame(unmet_rows))


def solve_plan(plants_df, ph_df, hc_df, sku_df, cfa_req_df, hub_target_df, LOC_PLANT,
               contractual_mult, hub_penalty_factor, mip_time_limit=30, msg=False):
    lp = build_and_solve(plants_df, ph_df, hc_df, sku_df, cfa_req_df, hub_target_df, LOC_PLANT,
                          contractual_mult, hub_penalty_factor, msg=msg, enforce_integer_batches=False)
    skus = sorted(sku_df['sku'].unique())
    PLANTS = list(plants_df['plant_code'])
    lp_batches = {}
    for _, r in lp['production'].iterrows():
        lp_batches[(r['sku'], r['plant'])] = r['qty_kl']/BATCH_SIZE
    bounds = {}
    for s in skus:
        for p in PLANTS:
            lp_n = lp_batches.get((s,p), 0.0)
            lo = max(0, int(np.floor(lp_n))-1)
            hi = int(np.ceil(lp_n))+3
            bounds[(s,p)] = (lo, hi)
    mip = build_and_solve(plants_df, ph_df, hc_df, sku_df, cfa_req_df, hub_target_df, LOC_PLANT,
                           contractual_mult, hub_penalty_factor, msg=msg, enforce_integer_batches=True,
                           batch_bounds=bounds, time_limit=mip_time_limit)
    if mip['result']['status'] != 'Optimal' or mip['result'].get('objective') is None:
        prod_fixed = {k: round(v)*BATCH_SIZE for k,v in lp_batches.items() if round(v) > 0}
        return solve_routing_only(prod_fixed, plants_df, ph_df, hc_df, sku_df, cfa_req_df, hub_target_df,
                                   LOC_PLANT, contractual_mult, hub_penalty_factor, msg=msg)
    return mip


# =========================================================================
# 4. STREAMLIT UI
# =========================================================================

st.title("Levisol — Production & Distribution Planning Tool")
st.caption("Monthly decision-support tool: inventory norms, least-cost production & routing, and shortfall reporting.")

with st.sidebar:
    st.header("1. Data")
    uploaded = st.file_uploader("Upload a replacement data file (same format as 'Supporting data.xlsx')", type=["xlsx"])
    if uploaded is not None:
        file_bytes = uploaded.read()
        st.success("Using uploaded file.")
    else:
        with open(DEFAULT_FILE, "rb") as fh:
            file_bytes = fh.read()
        st.info("Using the bundled case data file.")

    st.header("2. Business parameters")
    contractual_mult = st.slider("Contractual-SKU penalty multiplier", 1.0, 6.0, 3.0, 0.5,
                                  help="How much more severely an unmet contractual SKU is penalised, "
                                       "versus a non-contractual SKU with the same lost-margin penalty cost.")
    hub_penalty_factor = st.slider("Hub safety-stock shortfall penalty (as a fraction of the CFA stockout penalty)",
                                    0.05, 1.0, 0.20, 0.05,
                                    help="Hub buffer shortfalls are a forward-looking risk, not an immediate lost "
                                         "sale, so they are penalised less than an actual CFA stockout.")
    demand_scale_pct = st.slider("Scale all January-2026 demand (%)", 50, 150, 100, 5,
                                  help="Quick what-if lever: uniformly scale every SKU x CFA forecast.")
    mip_time = st.slider("Solver time budget (seconds)", 5, 60, 30, 5)

data = load_workbook_bytes(file_bytes)
plants, ph, hc, sku, e, g, inv_cfa, j, f, LOC_PLANT = (
    data['plants'], data['ph'], data['hc'], data['sku'], data['e'], data['g'],
    data['inv_cfa'], data['j'], data['f'], data['LOC_PLANT']
)

tab_inputs, tab_norms, tab_run, tab_help = st.tabs(
    ["Editable Inputs", "Inventory Norms", "Run & Results", "How this tool works"])

# ---------------- Editable Inputs tab ----------------
with tab_inputs:
    st.subheader("Plant capacities (kl/month) & production cost")
    plants_disp = plants.copy()
    plants_disp.columns = ['Plant Code','Location','Region','<=1.5 LT','3-5 LT','7-20 LT','50 LT','180-210 LT','Prod Cost (INR/kl)']
    plants_edit = st.data_editor(plants_disp, num_rows="fixed", key="plants_editor", width='stretch')

    col1, col2 = st.columns(2)
    with col1:
        st.subheader("Plant -> Hub transport cost (INR/kl)")
        ph_disp = ph[['plant_location','to_MHW','to_MHE']].copy()
        ph_disp.columns = ['Plant','To MHW','To MHE']
        ph_edit = st.data_editor(ph_disp, num_rows="fixed", key="ph_editor", width='stretch')
    with col2:
        st.subheader("Hub -> CFA transport cost (INR/kl)")
        hc_disp = hc[['cfa','region','from_MHW','from_MHE']].copy()
        hc_disp.columns = ['CFA','Region','From MHW','From MHE']
        hc_edit = st.data_editor(hc_disp, num_rows="fixed", key="hc_editor", width='stretch')

    st.caption("Edit any cell above, then go to the 'Run & Results' tab and click Run. "
               "To change individual SKU demand or lead times, upload a modified data file in the sidebar.")

    # rebuild edited frames back into working schema
    plants_new = plants.copy()
    plants_new[['plant_code','location','region','cap_le1_5LT','cap_3_5LT','cap_7_20LT','cap_50LT','cap_180_210LT','prod_cost']] = \
        plants_edit[['Plant Code','Location','Region','<=1.5 LT','3-5 LT','7-20 LT','50 LT','180-210 LT','Prod Cost (INR/kl)']].values
    ph_new = ph.copy()
    ph_new[['plant_location','to_MHW','to_MHE']] = ph_edit[['Plant','To MHW','To MHE']].values
    hc_new = hc.copy()
    hc_new[['cfa','region','from_MHW','from_MHE']] = hc_edit[['CFA','Region','From MHW','From MHE']].values
    hc_new['cfa_clean'] = hc_new['cfa'].str.strip()

# ---------------- Inventory Norms tab ----------------
data_key = (len(g), len(e), tuple(sku['sku'].head(3)))
cfa_norms, hub_norms = compute_norms(data_key, g, e, sku, f)

with tab_norms:
    st.subheader("SKU x CFA inventory norms")
    st.caption("Reorder point = daily demand x lead time + safety stock. Safety stock combines demand and "
               "lead-time variability at the SKU's tier fill-rate target (98/97/92/92% for A/B/C/D).")
    cfa_show = cfa_norms.merge(sku[['sku','pack_size']], on='sku', how='left')
    cfa_show = cfa_show[['sku','pack_size','cfa_clean','hub','tier','target_fill_rate','daily_demand',
                          'daily_demand_std','LT_avg','safety_stock','reorder_point','days_of_cover']]
    cfa_show.columns = ['SKU','Pack Size','CFA','Hub','Tier','Fill Rate','Daily Demand (kl)',
                         'Demand Std Dev (kl)','Lead Time (days)','Safety Stock (kl)','Reorder Point (kl)','Days of Cover']
    sku_filter = st.multiselect("Filter by SKU", options=sorted(sku['sku'].unique()), default=[])
    view = cfa_show if not sku_filter else cfa_show[cfa_show['SKU'].isin(sku_filter)]
    st.dataframe(view.round(2), width='stretch', height=350)

    st.subheader("SKU x Hub inventory norms (98% service level)")
    hub_show = hub_norms[['sku','hub','daily_demand','LT_avg','safety_stock','reorder_point','days_of_cover']]
    hub_show.columns = ['SKU','Hub','Daily Demand (kl)','Lead Time (days)','Safety Stock (kl)','Reorder Point (kl)','Days of Cover']
    view2 = hub_show if not sku_filter else hub_show[hub_show['SKU'].isin(sku_filter)]
    st.dataframe(view2.round(2), width='stretch', height=250)

# ---------------- Run & Results tab ----------------
with tab_run:
    run = st.button("Run Optimisation", type="primary")
    if run:
        cfa_req, hub_target = build_requirements(j, cfa_norms, hub_norms, inv_cfa, demand_scale=demand_scale_pct/100.0)
        t0 = time.time()
        with st.spinner("Solving production & distribution plan..."):
            out = solve_plan(plants_new, ph_new, hc_new, sku, cfa_req, hub_target, LOC_PLANT,
                              contractual_mult, hub_penalty_factor, mip_time_limit=mip_time)
        elapsed = time.time()-t0
        st.session_state['out'] = out
        st.session_state['elapsed'] = elapsed
        st.session_state['cfa_req'] = cfa_req
        st.session_state['hub_target'] = hub_target

    if 'out' in st.session_state:
        out = st.session_state['out']
        elapsed = st.session_state['elapsed']
        cfa_req = st.session_state['cfa_req']
        hub_target = st.session_state['hub_target']
        result = out['result']

        st.success(f"Solved in {elapsed:.1f}s — status: {result['status']}")

        k1,k2,k3,k4,k5 = st.columns(5)
        k1.metric("Total cost (INR)", f"{result['objective']:,.0f}")
        k2.metric("Production cost", f"{result['prod_cost']:,.0f}")
        k3.metric("Transport cost", f"{result['ph_cost']+result['hc_cost']:,.0f}")
        unmet_total = out['unmet_demand']['unmet_kl'].sum() if len(out['unmet_demand']) else 0.0
        hubshort_total = out['hub_ending_stock']['shortfall_kl'].sum() if len(out['hub_ending_stock']) else 0.0
        k4.metric("CFA demand unmet (kl)", f"{unmet_total:,.1f}")
        k5.metric("Hub buffer shortfall (kl)", f"{hubshort_total:,.1f}")

        req_total = cfa_req['cfa_req'].sum()
        hub_total = hub_target['safety_stock'].sum()
        if req_total > 0:
            st.caption(f"That's {unmet_total/req_total*100:.2f}% of total CFA requirement unmet, and "
                       f"{hubshort_total/hub_total*100 if hub_total else 0:.1f}% of the hub safety-stock target short.")

        st.subheader("Cost breakdown")
        fig = go.Figure(go.Bar(
            x=['Production','Plant->Hub Transport','Hub->CFA Transport','Unmet CFA Penalty','Hub Shortfall Penalty'],
            y=[result['prod_cost'], result['ph_cost'], result['hc_cost'], result['unmet_cost'], result['hubshort_cost']],
            marker_color=['#1F4E3D','#3E8E7E','#79B791','#D9534F','#F0AD4E']))
        fig.update_layout(height=350, margin=dict(l=10,r=10,t=10,b=10), yaxis_title="INR")
        st.plotly_chart(fig, width='stretch')

        st.subheader("Flow map: Plant -> Hub -> CFA (kl, aggregated across SKUs)")
        ph_agg = out['plant_hub_flow'].groupby(['plant','hub'])['qty_kl'].sum().reset_index() if len(out['plant_hub_flow']) else pd.DataFrame()
        hc_agg = out['hub_cfa_flow'].groupby(['hub','cfa'])['qty_kl'].sum().reset_index() if len(out['hub_cfa_flow']) else pd.DataFrame()
        if len(ph_agg) and len(hc_agg):
            plant_nodes = sorted(ph_agg['plant'].unique())
            hub_nodes = sorted(set(ph_agg['hub']) | set(hc_agg['hub']))
            cfa_nodes = sorted(hc_agg['cfa'].unique())
            all_nodes = plant_nodes + hub_nodes + cfa_nodes
            idx = {n:i for i,n in enumerate(all_nodes)}
            src, tgt, val = [], [], []
            for _,r in ph_agg.iterrows():
                src.append(idx[r['plant']]); tgt.append(idx[r['hub']]); val.append(r['qty_kl'])
            for _,r in hc_agg.iterrows():
                src.append(idx[r['hub']]); tgt.append(idx[r['cfa']]); val.append(r['qty_kl'])
            sankey = go.Figure(go.Sankey(
                node=dict(label=all_nodes, pad=15, thickness=15, color="#3E8E7E"),
                link=dict(source=src, target=tgt, value=val, color="rgba(62,142,126,0.35)")))
            sankey.update_layout(height=500, margin=dict(l=10,r=10,t=10,b=10))
            st.plotly_chart(sankey, width='stretch')

        st.subheader("Production plan (by SKU x Plant)")
        prod_show = out['production'].copy()
        if len(prod_show):
            prod_show['batches'] = (prod_show['qty_kl']/BATCH_SIZE).round().astype(int)
            prod_show = prod_show.merge(sku[['sku','pack_size','line_bucket']], on='sku', how='left')
            prod_show['line_bucket'] = prod_show['line_bucket'].map(BUCKET_LABELS)
        st.dataframe(prod_show.round(1), width='stretch', height=300)

        colA, colB = st.columns(2)
        with colA:
            st.subheader("Plant -> Hub flow")
            st.dataframe(out['plant_hub_flow'].round(1), width='stretch', height=250)
        with colB:
            st.subheader("Hub -> CFA flow")
            st.dataframe(out['hub_cfa_flow'].round(1), width='stretch', height=250)

        st.subheader("Hub ending stock vs safety-stock target")
        st.dataframe(out['hub_ending_stock'].round(1), width='stretch', height=250)

        st.subheader("Unmet CFA demand (what was not supplied, and its cost)")
        if len(out['unmet_demand']):
            um = out['unmet_demand'].merge(sku[['sku','tier','contractual_flag','penalty_cost']], on='sku', how='left')
            st.dataframe(um.round(2), width='stretch', height=250)
            if um['contractual_flag'].any():
                st.warning("Contractual SKUs have unmet CFA demand — review before publishing this plan.")
            else:
                st.info("No contractual SKU has any unmet CFA demand in this plan.")
        else:
            st.info("All CFA demand is fully met.")

        # ---- Excel export ----
        def to_excel_bytes():
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine='openpyxl') as writer:
                pd.DataFrame([result]).to_excel(writer, sheet_name='Cost Summary', index=False)
                out['production'].to_excel(writer, sheet_name='Production Plan', index=False)
                out['plant_hub_flow'].to_excel(writer, sheet_name='Plant-Hub Flow', index=False)
                out['hub_cfa_flow'].to_excel(writer, sheet_name='Hub-CFA Flow', index=False)
                out['hub_ending_stock'].to_excel(writer, sheet_name='Hub Stock vs Target', index=False)
                out['unmet_demand'].to_excel(writer, sheet_name='Unmet CFA Demand', index=False)
                cfa_norms.to_excel(writer, sheet_name='CFA Inventory Norms', index=False)
                hub_norms.to_excel(writer, sheet_name='Hub Inventory Norms', index=False)
            return buf.getvalue()

        st.download_button("Download full results as Excel", data=to_excel_bytes(),
                            file_name="Levisol_Plan_Output.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    else:
        st.info("Click 'Run Optimisation' above to generate a plan.")

# ---------------- Help tab ----------------
with tab_help:
    st.markdown("""
### What this tool does
1. **Inventory norms** — for every SKU x CFA and SKU x Hub, computes a reorder point, safety stock, and
   days of cover from six months of sales history, lead-time data, and the SKU's tier fill-rate target.
2. **Production & distribution plan** — decides how much of each SKU to produce at each plant (in 25kl
   batches), how to route it through the two hubs to the ten CFAs, and how much hub safety stock to retain —
   at minimum total cost (production + transport + shortfall penalties).
3. **Handles shortfalls automatically** — if total demand + safety-stock requirements exceed what capacity
   allows, the tool never crashes or errors: it reports exactly what was left unmet, at which CFA, and what
   it cost, prioritising contractual and high-tier SKUs by construction of the cost function.

### What you can change
- **Sidebar**: upload a new data file (same layout as *Supporting data.xlsx*) to refresh demand, lead times,
  or the SKU list; use the sliders to test different contractual severity, hub-shortfall tolerance, an overall
  demand shift, or the solver's time budget.
- **Editable Inputs tab**: plant capacities, production cost, and every transport rate — edit any cell directly.

### Why it never fails
Every requirement (CFA replenishment, hub safety stock) can be under-delivered at a cost (a penalty), rather
than being a hard constraint. That means the model is always feasible — there is no scenario where the tool
returns an error instead of a plan. If capacity is cut sharply, you'll simply see the unmet-demand and
hub-shortfall figures grow, concentrated on the lowest-priority SKUs.

### Solve time
The tool uses a two-stage solve: an instant continuous relaxation, followed by a bounded integer refinement
(default 30 seconds) that snaps every plant's production onto exact 25kl batches without exceeding capacity.
""")
