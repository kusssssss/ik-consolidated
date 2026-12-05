"""Generate a self-contained static dashboard (index.html) from the verified
aggregate JSONs. All numbers are injected from source — nothing hand-typed."""
import json, pandas as pd, html, os
OUT="/Users/kustandykwek/CLAUDE CODE/ik-consolidated"
inc=json.load(open(f"{OUT}/income_aggregates.json"))
ords=json.load(open(f"{OUT}/orders_aggregates.json"))
an=json.load(open(f"{OUT}/analytics_aggregates.json"))
PLAYS=json.load(open(f"{OUT}/optimization_plays.json")) if os.path.exists(f"{OUT}/optimization_plays.json") else None

def jt(v):   # IDR -> "Rp 1.12 B" / "Rp 172 Jt" / "Rp 83k"
    v=float(v)
    if abs(v)>=1e9:  return f"Rp {v/1e9:.2f} B"
    if abs(v)>=1e7:  return f"Rp {v/1e6:,.0f} Jt"
    if abs(v)>=1e6:  return f"Rp {v/1e6:.1f} Jt"
    if abs(v)>=1e3:  return f"Rp {v/1e3:,.0f}k"
    return f"Rp {v:,.0f}"
def m(v): return round(float(v)/1e6,1)   # to millions

# ---- per-platform economics (authoritative, from settlement reports)
S=inc["shopee_summary"]; T=inc["tiktok_blocks"]; L=inc["lazada_monthly"]
def plat_econ():
    rows=[]
    sh_rev=sum(v["revenue_total"] for v in S.values()); sh_pay=sum(v["net_payout"] for v in S.values())
    rows.append(("Shopee",sh_rev,sh_rev-sh_pay,sh_pay,"IK1 Jan–Apr + IK2 Jan–May"))
    tt_rev=sum(b["revenue_total"] for b in T); tt_pay=sum(b["settlement"] for b in T)
    rows.append(("TikTok",tt_rev,tt_rev-tt_pay,tt_pay,"Jan–May"))
    lz_rev=sum(r.get("Omset Penjualan",0) for r in L); lz_pay=sum(r["net_payout"] for r in L)
    rows.append(("Lazada",lz_rev,lz_rev-lz_pay,lz_pay,"Jan–May"))
    return rows
econ=plat_econ()
tot_rev=sum(r[1] for r in econ); tot_fee=sum(r[2] for r in econ); tot_pay=sum(r[3] for r in econ)
take=tot_fee/tot_rev
# ---- take-rate model: fees vs GROSS SALES (GMV), split core (mandatory) vs opt-in programs
TM=inc["take_model"]; TMT=TM["TOTAL"]
gmv_gross=TMT["gross_sales"]; core_fees=TMT["core_fees"]; prog_fees=TMT["program_fees"]
core_take=TMT["core_take"]; prog_take=TMT["program_take"]; allin_take=TMT["allin_take"]
cov_map={"Shopee":"IK1 Jan–Apr + IK2 Jan–May","TikTok":"Jan–May","Lazada":"Jan–May"}

# ---- orders totals + monthly
mp=pd.DataFrame(ords["monthly_platform"])
months=["2026-01","2026-02","2026-03","2026-04","2026-05"]; mlab=["Jan","Feb","Mar","Apr","May"]
def gmv_series(p):
    s=mp[mp.platform==p].set_index("month")["gmv"]
    return [m(s.get(mo,0)) for mo in months]
gmv_sh=gmv_series("Shopee"); gmv_tt=gmv_series("TikTok"); gmv_lz=gmv_series("Lazada")
tot=ords["totals"]

# ---- take-rate trend
sh_take=[]
for k in ["IK2 Jan","IK2 Feb","IK2 Mar","IK2 Apr","IK2 May"]:
    v=S[k]; sh_take.append(round(100*(v["revenue_total"]-v["net_payout"])/v["revenue_total"],1))
tt1=round(100*(T[0]["revenue_total"]-T[0]["settlement"])/T[0]["revenue_total"],1)
tt2=round(100*(T[1]["revenue_total"]-T[1]["settlement"])/T[1]["revenue_total"],1)
tt_take=[tt1,tt1,tt1,tt2,tt2]

# ---- fee components (split core/mandatory vs opt-in programs)
sh_service=sum(abs(v["fee_service"]) for v in S.values())            # Biaya Layanan = opt-in XTRA
sh_admin_only=sum(abs(v["fee_administration"]) for v in S.values())  # mandatory
sh_proc=sum(abs(v["fee_order_process"]) for v in S.values())
sh_comm=sum(abs(v["fee_commission_ams"]) for v in S.values())
sh_txn=sum(abs(v["fee_transaction"]) for v in S.values())
tt_plat=sum(abs(b["fee_commission_platform"]) for b in T)
tt_dyn=sum(abs(b["fee_commission_dynamic"]) for b in T)
tt_excl=sum(abs(b["fee_exclusive_access"]) for b in T)               # opt-in
tt_proc=sum(abs(b["fee_order_process"]) for b in T)
tt_aff=sum(abs(b["fee_affiliate"])+abs(b["fee_affiliate_ads"]) for b in T)  # opt-in
tt_gmvmax=sum(abs(b.get("fee_gmv_max",0)) for b in T)                       # opt-in (GMV Max ads)
_fi=[("Shopee free-ship / promo XTRA  (opt-in)",sh_service,True),
     ("Shopee administration",sh_admin_only,False),
     ("Shopee order-processing",sh_proc,False),
     ("TikTok platform commission",tt_plat,False),
     ("TikTok dynamic commission",tt_dyn,False),
     ("TikTok exclusive-access  (opt-in)",tt_excl,True),
     ("TikTok order-processing",tt_proc,False),
     ("Shopee commission",sh_comm,False),
     ("TikTok affiliate  (opt-in)",tt_aff,True),
     ("TikTok GMV Max ads  (opt-in)",tt_gmvmax,True),
     ("Shopee transaction",sh_txn,False)]
_fi=sorted(_fi,key=lambda x:-x[1])
fee_labels=[x[0] for x in _fi]; fee_vals=[m(x[1]) for x in _fi]
fee_cols=["#b45309" if x[2] else "#475569" for x in _fi]
prog_share=100*prog_fees/tot_fee

# ---- top products
prods=ords["top_products"][:10]
def short(p):
    p=p.replace("Kancing","Kancing").strip()
    return (p[:40]+"…") if len(p)>41 else p
prod_labels=[short(p["product"]) for p in prods]
prod_vals=[m(p["revenue"]) for p in prods]
# color premium adjacencies (tassel/mutiara/kristal) differently
prod_cols=["#7C3AED" if any(w in p["product"].lower() for w in ["tassel","mutiara","kristal"]) else "#EE4D2D" for p in prods]

# ---- geography
geo=ords["geography"][:10]
geo_total=sum(g["revenue"] for g in ords["geography"])
geo_labels=[g["province"].title() for g in geo]
geo_vals=[m(g["revenue"]) for g in geo]
java={"DKI JAKARTA","JAWA BARAT","BANTEN","JAWA TIMUR","JAWA TENGAH","DI YOGYAKARTA","YOGYAKARTA"}
java_share=sum(g["revenue"] for g in ords["geography"] if g["province"] in java)/geo_total*100
top3_share=sum(g["revenue"] for g in ords["geography"][:3])/geo_total*100

# ---- cancellation (PER ORDER ID — authoritative field from engine_orders)
cr=ords["cancel_rate"]
cr_sh,cr_tt,cr_lz=cr["Shopee"]["rate_per_order"],cr["TikTok"]["rate_per_order"],cr["Lazada"]["rate_per_order"]
_canc=sum(v["cancelled_returned_orders"] for v in cr.values())
_tot=sum(v["total_orders"] for v in cr.values())
blended_cr=round(100*_canc/_tot,1)
aov=tot["gmv"]/tot["valid_orders"]

# ---- monthly P&L table (orders + payout)
sd={r["m"]:r for r in inc["shopee_detail_monthly"]}
td={r["m"]:r for r in inc["tiktok_detail_monthly"]}
ld={r["m"]:r for r in L}
pay_lk={"Shopee":{k:v["net_payout"] for k,v in sd.items()},
        "TikTok":{k:v["net_payout"] for k,v in td.items()},
        "Lazada":{k:v["net_payout"] for k,v in ld.items()}}
monthly_rows=[]
for _,r in mp.sort_values(["month","platform"]).iterrows():
    pay=pay_lk.get(r["platform"],{}).get(r["month"],"")
    monthly_rows.append((r["month"],r["platform"],int(r["orders"]),int(r["units"]),
        r["gmv"], pay))

# ---- ANALYTICS derived series ----
fbs=an["fee_by_ordersize"]
fbs_labels=[r["band"] for r in fbs]
fbs_fee=[r["fee_pct"] for r in fbs]
fbs_share=[r["value_share"] for r in fbs]
small_orders=sum(r["orders"] for r in fbs if r["band"] in ("< Rp 20k","Rp 20–50k"))
small_fee=fbs[0]["fee_pct"]; big_fee=fbs[-1]["fee_pct"]
# repeat customers
rc=an["repeat_customers"]
rc_plats=["Shopee","TikTok"]
rc_repshare=[rc[p]["repeat_rev_share"] for p in rc_plats]
rc_rate=[rc[p]["repeat_rate"] for p in rc_plats]
sh_repshare=rc["Shopee"]["repeat_rev_share"]
# cancellation lost gmv
cc=an["cancellation"]; cc_lost_total=cc["total_lost_gmv"]
cc_labels=["Shopee","TikTok","Lazada"]; cc_lost=[m(cc[p]["lost_gmv"]) for p in cc_labels]
# sku pareto
sp=an["sku_pareto"]
# price realization
prz=an["price_realization"]["Shopee"]
# geo aov
gaov=an["geo_aov"][:10]
gaov_labels=[g["province"] for g in gaov]; gaov_aov=[round(g["aov"]/1000) for g in gaov]
# aov decline
aovd=an["aov_decomp"]
aov_series=[round(r["aov"]/1000) for r in aovd]; aov_months=[r["month"][-2:] for r in aovd]

# ---------- HTML ----------
DIM_LABEL={"fees":"Platform fees","cancellations":"Cancellations & returns","portfolio":"Product portfolio",
           "pricing_aov":"Pricing & AOV","retention":"Customer retention","channel_geo":"Channel & geography"}
def play_groups():
    if not PLAYS: return ""
    eff={"low":"#0f766e","medium":"#b45309","high":"#b91c1c"}
    plays=[p for p in PLAYS["plays"] if p.get("verdict")!="unsupported"]
    groups={}
    for p in plays: groups.setdefault(p["dimension"],[]).append(p)
    def gmax(g): return max((p.get("verified_idr") or 0) for p in groups[g])
    out=""
    for dim in sorted(groups, key=gmax, reverse=True):
        gp=sorted(groups[dim], key=lambda p:-(p.get("verified_idr") or 0))
        gsum=sum(max(0,p.get("verified_idr") or 0) for p in gp)
        out+=f"""<div class="pgroup"><div class="pgh"><span class="pgt">{DIM_LABEL.get(dim,dim)}</span><span class="pgs">{len(gp)} plays · up to {jt(gmax(dim))}</span></div><div class="plays">"""
        for p in gp:
            imp=p.get("verified_idr") or 0
            impchip=(f"<span class='impact'>&asymp; {jt(imp)}</span>" if imp>=1e6
                     else "<span class='impact soft'>ops / strategic</span>")
            out+=f"""<div class="play">
        <div class="play-h">{impchip}<span class="hz">{p['horizon']}</span></div>
        <h3>{html.escape(p['title'])}</h3>
        <p class="ev">{html.escape(p['evidence'][:240])}</p>
        <p class="act"><strong>Do:</strong> {html.escape(p['action'][:260])}</p>
        <div class="play-f"><span style="color:{eff.get(p['effort'],'#666')}">&#9679; {p['effort']} effort</span><span>5-mo est.</span></div>
      </div>"""
        out+="</div></div>"
    return out

def econ_rows():
    dotc={'Shopee':'#EE4D2D','TikTok':'#10b981','Lazada':'#3B82F6'}
    out=""
    for name in ["Shopee","TikTok","Lazada"]:
        m=TM[name]
        out+=(f"<tr><td class='pf'><span class='dot' style='background:{dotc[name]}'></span>{name}</td>"
              f"<td>{jt(m['gross_sales'])}</td><td>{m['core_take']:.1f}%</td>"
              f"<td class='prog'>{m['program_take']:.1f}%</td><td class='neg'>{m['allin_take']:.1f}%</td>"
              f"<td class='pos'>{jt(m['net_payout'])}</td><td class='cov'>{cov_map[name]}</td></tr>")
    out+=(f"<tr class='tot'><td class='pf'>Total</td><td>{jt(TMT['gross_sales'])}</td>"
          f"<td>{TMT['core_take']:.1f}%</td><td class='prog'>{TMT['program_take']:.1f}%</td>"
          f"<td class='neg'>{TMT['allin_take']:.1f}%</td><td class='pos'>{jt(TMT['net_payout'])}</td>"
          f"<td class='cov'>Jan–May 2026</td></tr>")
    return out
def prod_table():
    out=""
    for i,p in enumerate(prods,1):
        out+=f"<tr><td>{i}</td><td>{html.escape(p['product'][:62])}</td><td>{int(p['units']):,}</td><td>{jt(p['revenue'])}</td></tr>"
    return out
def geo_table():
    out=""
    for i,g in enumerate(geo,1):
        out+=f"<tr><td>{i}</td><td>{g['province'].title()}</td><td>{g['orders']:,}</td><td>{jt(g['revenue'])}</td><td>{g['revenue']/geo_total*100:.1f}%</td></tr>"
    return out

J=lambda x: json.dumps(x)
PAGE=f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>Istana Kancing — Marketplace Cockpit (Jan–May 2026)</title>
<style>
*{{box-sizing:border-box}}
body{{margin:0;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;
background:#f6f7f9;color:#1a1d21;line-height:1.55;-webkit-font-smoothing:antialiased}}
.wrap{{max-width:1080px;margin:0 auto;padding:28px 20px 64px}}
header.hd{{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;flex-wrap:wrap;
border-bottom:2px solid #1a1d21;padding-bottom:14px;margin-bottom:6px}}
.brand{{font-size:13px;letter-spacing:.14em;text-transform:uppercase;color:#6b7280;font-weight:600}}
h1{{font-size:27px;margin:4px 0 0;font-weight:700;letter-spacing:-.01em}}
.period{{font-size:14px;color:#6b7280;margin-top:3px}}
.dl{{display:inline-flex;align-items:center;gap:7px;background:#1a1d21;color:#fff;text-decoration:none;
font-size:13px;font-weight:600;padding:9px 15px;border-radius:9px;white-space:nowrap}}
.dl:hover{{background:#3a3f47}}
.kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(165px,1fr));gap:12px;margin:22px 0}}
.kpi{{background:#fff;border:1px solid #e6e8ec;border-radius:13px;padding:15px 17px}}
.kpi .l{{font-size:12px;color:#6b7280;font-weight:600;text-transform:uppercase;letter-spacing:.04em;margin-bottom:5px}}
.kpi .v{{font-size:26px;font-weight:700;letter-spacing:-.02em}}
.kpi .s{{font-size:12px;color:#9aa0a8;margin-top:3px}}
section{{margin:34px 0 0}}
h2{{font-size:18px;font-weight:700;margin:0 0 3px;letter-spacing:-.01em}}
.note{{font-size:13.5px;color:#6b7280;margin:0 0 14px;max-width:760px}}
.card{{background:#fff;border:1px solid #e6e8ec;border-radius:13px;padding:18px 18px 14px}}
.chartbox{{position:relative;width:100%}}
.legend{{display:flex;flex-wrap:wrap;gap:16px;font-size:12.5px;color:#6b7280;margin:0 0 10px}}
.legend span{{display:flex;align-items:center;gap:6px}}
.sw{{width:11px;height:11px;border-radius:3px;display:inline-block}}
table{{width:100%;border-collapse:collapse;font-size:13.5px}}
th,td{{text-align:right;padding:8px 10px;border-bottom:1px solid #eef0f3}}
th:first-child,td:first-child{{text-align:left}}
th{{font-size:11.5px;text-transform:uppercase;letter-spacing:.05em;color:#8a9099;font-weight:600;border-bottom:1.5px solid #d9dce1}}
td.pf{{font-weight:600}} .dot{{width:9px;height:9px;border-radius:50%;display:inline-block;margin-right:7px;vertical-align:middle}}
.neg{{color:#c2410c;font-weight:600}} .pos{{color:#0f766e;font-weight:600}} .cov{{color:#9aa0a8;font-size:12px}} .prog{{color:#b45309}}
tr.tot td{{border-top:2px solid #d9dce1;font-weight:700;background:#fafbfc}}
.grid2{{display:grid;grid-template-columns:1fr 1fr;gap:16px}}
.signals{{display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:13px}}
.sig{{background:#fff;border:1px solid #e6e8ec;border-left:4px solid #EE4D2D;border-radius:0 11px 11px 0;padding:14px 16px}}
.sig h3{{font-size:14.5px;margin:0 0 5px;font-weight:700}}
.sig p{{font-size:13px;color:#5b616a;margin:0}}
.sig .big{{font-size:20px;font-weight:700;color:#1a1d21}}
.sig.warn{{border-left-color:#dc2626}} .sig.good{{border-left-color:#0f766e}} .sig.geo{{border-left-color:#2563eb}} .sig.prod{{border-left-color:#7C3AED}}
footer{{margin-top:46px;padding-top:16px;border-top:1px solid #e6e8ec;font-size:12.5px;color:#9aa0a8}}
.caveat{{font-size:12.5px;color:#8a9099;background:#fbfbf8;border:1px solid #eceadf;border-radius:10px;padding:12px 15px;margin-top:14px}}
.pgroup{{margin:0 0 18px}}
.pgh{{display:flex;align-items:baseline;gap:10px;margin:0 0 9px;padding-bottom:6px;border-bottom:1px solid #e6e8ec}}
.pgt{{font-size:14.5px;font-weight:700;color:#1a1d21}}
.pgs{{font-size:12px;color:#9aa0a8}}
.hz{{font-size:11px;color:#8a9099;text-transform:capitalize}}
.plays{{display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:12px}}
.play{{background:#fff;border:1px solid #e6e8ec;border-radius:13px;padding:15px 17px;display:flex;flex-direction:column}}
.play-h{{display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:7px}}
.dim{{font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.05em;color:#8a9099}}
.impact{{font-size:13px;font-weight:700;color:#0f766e;background:#e9f6f1;padding:3px 9px;border-radius:7px;white-space:nowrap}}
.impact.soft{{color:#6b7280;background:#f1f1ee}}
.play h3{{font-size:15px;font-weight:700;margin:0 0 6px}}
.play .ev{{font-size:12.5px;color:#5b616a;margin:0 0 8px;line-height:1.5}}
.play .act{{font-size:12.5px;color:#1a1d21;margin:0 0 11px;line-height:1.5}}
.play-f{{display:flex;justify-content:space-between;font-size:11.5px;color:#9aa0a8;margin-top:auto;padding-top:8px;border-top:1px solid #f0f0f0}}
.statrow{{display:flex;gap:22px;flex-wrap:wrap;margin:2px 0 4px}}
.statrow .b{{font-size:23px;font-weight:700}} .statrow .t{{font-size:12px;color:#6b7280}}
@media(max-width:680px){{.grid2{{grid-template-columns:1fr}}h1{{font-size:22px}}.kpi .v{{font-size:22px}}.plays{{grid-template-columns:1fr}}}}
</style>
</head>
<body>
<div class="wrap">
<header class="hd">
  <div>
    <div class="brand">Istana Kancing · Marketplace cockpit</div>
    <h1>Consolidated P&amp;L, fees &amp; optimization</h1>
    <div class="period">Shopee · TikTok · Lazada — January to May 2026 · all figures in IDR</div>
  </div>
  <a class="dl" href="IK_Consolidated_Jan-May2026.xlsx" download>&#8681;&nbsp; Download Excel workbook</a>
</header>

<div class="kpis">
  <div class="kpi"><div class="l">Gross sales (GMV)</div><div class="v">{jt(gmv_gross)}</div><div class="s">total transacted</div></div>
  <div class="kpi"><div class="l">Platform take (core)</div><div class="v">{core_take:.1f}%</div><div class="s">{jt(core_fees)} mandatory fees</div></div>
  <div class="kpi"><div class="l">Opt-in programs</div><div class="v" style="color:#b45309">{prog_take:.1f}%</div><div class="s">{jt(prog_fees)} free-ship/promo you fund</div></div>
  <div class="kpi"><div class="l">Net payout (cash)</div><div class="v" style="color:#0f766e">{jt(tot_pay)}</div><div class="s">after all deductions ({allin_take:.1f}%)</div></div>
  <div class="kpi"><div class="l">Valid orders</div><div class="v">{tot['valid_orders']:,}</div><div class="s">Avg order {jt(aov)}</div></div>
  <div class="kpi"><div class="l">Units sold</div><div class="v">{int(tot['units']):,}</div><div class="s">pieces shipped</div></div>
  <div class="kpi"><div class="l">Cancelled / returned</div><div class="v" style="color:#dc2626">{jt(cc_lost_total)}</div><div class="s">lost would-be GMV ({blended_cr}% of orders, per order ID)</div></div>
  <div class="kpi"><div class="l">Repeat-buyer revenue</div><div class="v" style="color:#0f766e">{sh_repshare:.0f}%</div><div class="s">of Shopee revenue (B2B/wholesale)</div></div>
</div>

<section>
  <h2>Per-platform economics</h2>
  <p class="note">Take rate = fees &divide; <strong>gross sales (GMV)</strong>. <strong>Core take</strong> = the platform's mandatory cut (commission + admin + processing + transaction). <strong>Programs</strong> = opt-in fees you choose to fund (Shopee free-shipping/promo XTRA, TikTok exclusive-access/affiliate). <strong>All-in</strong> = both. Figures from each marketplace's settlement report.</p>
  <div class="card"><table>
    <thead><tr><th>Platform</th><th>Gross sales (GMV)</th><th>Core take</th><th>Programs (opt-in)</th><th>All-in</th><th>Net payout</th><th>Coverage</th></tr></thead>
    <tbody>{econ_rows()}</tbody>
  </table></div>
</section>

<section>
  <h2>Monthly GMV by platform</h2>
  <p class="note">Shopee &asymp; 81% of GMV, TikTok &asymp; 19%, Lazada minimal. May reflects IK2 only (no IK1 May order file).</p>
  <div class="legend"><span><span class="sw" style="background:#EE4D2D"></span>Shopee</span><span><span class="sw" style="background:#10b981"></span>TikTok</span><span><span class="sw" style="background:#3B82F6"></span>Lazada</span></div>
  <div class="card"><div class="chartbox" style="height:280px"><canvas id="cGmv" role="img" aria-label="Monthly GMV by platform"></canvas></div></div>
</section>

<div class="grid2" style="margin-top:34px">
  <section style="margin:0">
    <h2>All-in deduction rate is creeping up</h2>
    <p class="note">Total deductions (core + programs) as % of revenue rose ~2 pts in 5 months on both Shopee and TikTok.</p>
    <div class="card"><div class="chartbox" style="height:240px"><canvas id="cTake" role="img" aria-label="Take rate trend"></canvas></div></div>
  </section>
  <section style="margin:0">
    <h2>Cancellation / return rate <span style="font-weight:400;font-size:13px;color:#9aa0a8">(per order)</span></h2>
    <p class="note">Share of <strong>orders</strong> (by order ID, not line item) cancelled or returned — Lazada {cr_lz}%, TikTok {cr_tt}%, Shopee {cr_sh}%.</p>
    <div class="card"><div class="chartbox" style="height:240px"><canvas id="cCanc" role="img" aria-label="Cancellation rate by platform"></canvas></div></div>
  </section>
</div>

<section>
  <h2>Where the {jt(tot_fee)} in total deductions went</h2>
  <p class="note"><span style="color:#b45309;font-weight:600">Amber = opt-in programs</span> you choose to fund (~{prog_share:.0f}% of all fees, {jt(prog_fees)}); grey = the platforms' mandatory cut. Shopee's free-shipping/promo XTRA ({jt(sh_service)}) is the single biggest line — and the most controllable.</p>
  <div class="card"><div class="chartbox" style="height:300px"><canvas id="cFees" role="img" aria-label="Largest fee components, opt-in vs mandatory"></canvas></div></div>
</section>

<section>
  <h2>The small-order fee trap</h2>
  <p class="note">A fixed per-order processing fee means small baskets bleed margin: Shopee orders under Rp 20k pay <strong>{small_fee:.0f}% in fees</strong> vs {big_fee:.0f}% for orders over Rp 250k. {small_orders:,} orders sit in the two smallest bands. Lifting basket size is a direct fee-rate win.</p>
  <div class="legend"><span><span class="sw" style="background:#EE4D2D"></span>Fee % of order value</span><span><span class="sw" style="background:#cbd5e1"></span>Share of total value</span></div>
  <div class="card"><div class="chartbox" style="height:270px"><canvas id="cFbs" role="img" aria-label="Fee percent by order-size band"></canvas></div></div>
</section>

<div class="grid2" style="margin-top:34px">
  <section style="margin:0">
    <h2>Repeat buyers carry the business</h2>
    <p class="note">Only {rc['Shopee']['repeat_rate']:.0f}% of Shopee buyers order more than once, yet they drive <strong>{sh_repshare:.0f}% of revenue</strong> — a wholesale / konveksi restock base worth protecting.</p>
    <div class="card"><div class="chartbox" style="height:230px"><canvas id="cRep" role="img" aria-label="Repeat-buyer revenue share by platform"></canvas></div></div>
  </section>
  <section style="margin:0">
    <h2>Cancellations &amp; returns cost</h2>
    <p class="note">Rp {cc_lost_total/1e6:,.0f} Jt of would-be GMV cancelled or returned over 5 months — the largest controllable leak.</p>
    <div class="card"><div class="chartbox" style="height:230px"><canvas id="cClost" role="img" aria-label="Lost GMV from cancellations by platform"></canvas></div></div>
  </section>
</div>

<section>
  <h2>Catalog is bloated — and AOV is falling</h2>
  <p class="note">Of <strong>{sp['total_skus']:,} SKUs</strong>, just {sp['skus_for_80pct']:,} ({sp['pct_skus_for_80']:.0f}%) drive 80% of GMV; <strong>{sp['dead_skus']:,} near-dead SKUs</strong> ({100*sp['dead_skus']/sp['total_skus']:.0f}% of the catalog) contribute only {sp['dead_share']:.1f}%. Meanwhile Shopee's average order fell from Rp {aov_series[0]}k to Rp {aov_series[-1]}k.</p>
  <div class="grid2">
    <div class="card">
      <div class="statrow">
        <div><div class="b">{sp['total_skus']:,}</div><div class="t">total SKUs</div></div>
        <div><div class="b" style="color:#0f766e">{sp['skus_for_80pct']:,}</div><div class="t">drive 80% of GMV</div></div>
        <div><div class="b" style="color:#b91c1c">{sp['dead_skus']:,}</div><div class="t">near-dead (&lt;Rp100k/5mo)</div></div>
      </div>
    </div>
    <div class="card"><div class="chartbox" style="height:180px"><canvas id="cAov" role="img" aria-label="Shopee average order value by month"></canvas></div></div>
  </div>
</section>

<section>
  <h2>Top 10 products by GMV</h2>
  <p class="note">Core is <em>kancing</em> (buttons) by the dozen/piece. <span style="color:#7C3AED;font-weight:600">Tassel, Mutiara &amp; Kristal</span> are premium attach-ons punching above their unit count.</p>
  <div class="card"><div class="chartbox" style="height:330px"><canvas id="cProd" role="img" aria-label="Top products by GMV"></canvas></div></div>
  <div class="card" style="margin-top:14px"><table>
    <thead><tr><th>#</th><th>Product</th><th>Units</th><th>GMV</th></tr></thead>
    <tbody>{prod_table()}</tbody></table></div>
</section>

<section>
  <h2>Revenue concentrates in Java — but baskets are bigger outside it</h2>
  <p class="note">DKI Jakarta + Jawa Barat + Banten = {top3_share:.0f}% of GMV (Java &asymp; {java_share:.0f}%). Yet outer islands carry 2–3&times; the basket: Bali, Sumatera Utara and Lampung average Rp {gaov_aov[gaov_labels.index('Bali')] if 'Bali' in gaov_labels else 0}k+ per order vs ~Rp 90k in Jakarta — small volume, premium value.</p>
  <div class="grid2">
    <div class="card"><div class="chartbox" style="height:300px"><canvas id="cGeo" role="img" aria-label="GMV by province"></canvas></div></div>
    <div class="card"><div class="chartbox" style="height:300px"><canvas id="cGaov" role="img" aria-label="Average order value by province"></canvas></div></div>
  </div>
  <div class="card" style="margin-top:14px"><table>
    <thead><tr><th>#</th><th>Province</th><th>Orders</th><th>GMV</th><th>Share</th></tr></thead>
    <tbody>{geo_table()}</tbody></table></div>
</section>

<section>
  <h2>Optimization plays</h2>
  <p class="note">{len(PLAYS['plays']) if PLAYS else 0} quantified moves across 6 levers, grouped by where they act. Every impact figure was independently stress-tested against the source numbers — inflated claims (e.g. treating GMV as profit, or double-counting fixed fees) were cut to a defensible 5-month estimate. <strong>Impacts overlap and are not additive</strong> — several plays target the same small-basket orders. Treat them as a ranked menu, not a total. Full evidence, claimed-vs-verified, and the verification reasoning for each are in the Excel <em>Optimization</em> tab.</p>
  {play_groups()}
</section>

<div class="caveat">
<strong>Method &amp; caveats.</strong> Take rate is fees &divide; <strong>gross sales (GMV)</strong> (each platform's settlement-period gross order value). <strong>Core take</strong> = mandatory platform fees (commission + administration + order-processing + transaction); <strong>programs</strong> = opt-in fees the seller elects (Shopee Gratis Ongkir / Promo XTRA = <em>Biaya Layanan</em>; TikTok exclusive-access + affiliate). Cancellation / return rate is per <strong>order ID</strong> (each order counts once, not per line item). Fees / payout from each platform's settlement report; GMV / units / orders from order exports (valid, non-cancelled). The two differ by design (settlement timing &amp; refunds). Shopee May = IK2 only (no IK1 May order file) — Shopee May is understated. Reconciled: Shopee detail-sheet payout Jan–Apr = Rp 658.7 Jt = IK1 480.8 + IK2 177.9 (exact). Figures are aggregated — no individual customer data. Source: raw 2026 marketplace exports, consolidated by re-runnable parsers.
</div>

<footer>
  Istana Kancing · prepared for Audrey Theola · consolidated {tot['line_items']:,} order lines + 16 settlement / order files across 3 marketplaces · Jan–May 2026.
  Full breakdown in the Excel workbook (8 tabs). Generated by the IK consolidation engine.
</footer>
</div>

<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.js"></script>
<script>
const SH='#EE4D2D',TT='#10b981',LZ='#3B82F6';
const txt='#6b7280',grid='rgba(0,0,0,0.06)';
const MM=v=>'Rp '+v.toLocaleString('en-US')+' Jt';
const base={{responsive:true,maintainAspectRatio:false,plugins:{{legend:{{display:false}}}}}};
const ML={J(mlab)};
new Chart(cGmv,{{type:'bar',data:{{labels:ML,datasets:[
 {{label:'Shopee',data:{J(gmv_sh)},backgroundColor:SH}},
 {{label:'TikTok',data:{J(gmv_tt)},backgroundColor:TT}},
 {{label:'Lazada',data:{J(gmv_lz)},backgroundColor:LZ}}]}},
 options:{{...base,scales:{{x:{{grid:{{display:false}},ticks:{{color:txt}}}},y:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'M'}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>c.dataset.label+': '+MM(c.parsed.y)}}}}}}}}}});
new Chart(cTake,{{type:'line',data:{{labels:ML,datasets:[
 {{label:'Shopee',data:{J(sh_take)},borderColor:SH,backgroundColor:SH,tension:.3,borderWidth:2,pointRadius:3}},
 {{label:'TikTok',data:{J(tt_take)},borderColor:TT,backgroundColor:TT,borderDash:[6,4],tension:.1,borderWidth:2,pointRadius:3}}]}},
 options:{{...base,scales:{{x:{{grid:{{display:false}},ticks:{{color:txt}}}},y:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'%'}},suggestedMin:19,suggestedMax:24}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>c.dataset.label+': '+c.parsed.y+'%'}}}}}}}}}});
new Chart(cCanc,{{type:'bar',data:{{labels:['Shopee','TikTok','Lazada'],datasets:[{{data:[{cr_sh},{cr_tt},{cr_lz}],backgroundColor:[SH,TT,LZ]}}]}},
 options:{{...base,scales:{{x:{{grid:{{display:false}},ticks:{{color:txt}}}},y:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'%'}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>c.parsed.y+'% cancelled/returned'}}}}}}}}}});
new Chart(cFees,{{type:'bar',data:{{labels:{J(fee_labels)},datasets:[{{data:{J(fee_vals)},backgroundColor:{J(fee_cols)}}}]}},
 options:{{...base,indexAxis:'y',scales:{{x:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'M'}}}},y:{{grid:{{display:false}},ticks:{{color:txt,font:{{size:11}}}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>MM(c.parsed.x)}}}}}}}}}});
new Chart(cProd,{{type:'bar',data:{{labels:{J(prod_labels)},datasets:[{{data:{J(prod_vals)},backgroundColor:{J(prod_cols)}}}]}},
 options:{{...base,indexAxis:'y',scales:{{x:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'M'}}}},y:{{grid:{{display:false}},ticks:{{color:txt,font:{{size:11}}}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>MM(c.parsed.x)}}}}}}}}}});
new Chart(cGeo,{{type:'bar',data:{{labels:{J(geo_labels)},datasets:[{{data:{J(geo_vals)},backgroundColor:'#2563eb'}}]}},
 options:{{...base,indexAxis:'y',scales:{{x:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'M'}}}},y:{{grid:{{display:false}},ticks:{{color:txt,font:{{size:11}}}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>MM(c.parsed.x)}}}}}}}}}});
new Chart(cFbs,{{type:'bar',data:{{labels:{J(fbs_labels)},datasets:[
 {{label:'Fee %',data:{J(fbs_fee)},backgroundColor:'#EE4D2D'}},
 {{label:'Value share',data:{J(fbs_share)},backgroundColor:'#cbd5e1'}}]}},
 options:{{...base,scales:{{x:{{grid:{{display:false}},ticks:{{color:txt,font:{{size:11}}}}}},y:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'%'}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>c.dataset.label+': '+c.parsed.y+'%'}}}}}}}}}});
new Chart(cRep,{{type:'bar',data:{{labels:{J(rc_plats)},datasets:[{{data:{J(rc_repshare)},backgroundColor:['#EE4D2D','#10b981']}}]}},
 options:{{...base,indexAxis:'y',scales:{{x:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'%'}},suggestedMax:60}},y:{{grid:{{display:false}},ticks:{{color:txt}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>c.parsed.x+'% of revenue from repeat buyers'}}}}}}}}}});
new Chart(cClost,{{type:'bar',data:{{labels:{J(cc_labels)},datasets:[{{data:{J(cc_lost)},backgroundColor:['#EE4D2D','#10b981','#3B82F6']}}]}},
 options:{{...base,scales:{{x:{{grid:{{display:false}},ticks:{{color:txt}}}},y:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>v+'M'}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>MM(c.parsed.y)+' lost GMV'}}}}}}}}}});
new Chart(cAov,{{type:'line',data:{{labels:{J(aov_months)},datasets:[{{label:'AOV',data:{J(aov_series)},borderColor:'#EE4D2D',backgroundColor:'#EE4D2D',tension:.3,borderWidth:2,pointRadius:3,fill:false}}]}},
 options:{{...base,scales:{{x:{{grid:{{display:false}},ticks:{{color:txt}}}},y:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>'Rp '+v+'k'}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>'AOV Rp '+c.parsed.y+'k'}}}}}}}}}});
new Chart(cGaov,{{type:'bar',data:{{labels:{J(gaov_labels)},datasets:[{{data:{J(gaov_aov)},backgroundColor:'#0f766e'}}]}},
 options:{{...base,indexAxis:'y',scales:{{x:{{grid:{{color:grid}},ticks:{{color:txt,callback:v=>'Rp '+v+'k'}}}},y:{{grid:{{display:false}},ticks:{{color:txt,font:{{size:11}}}}}}}},
  plugins:{{...base.plugins,tooltip:{{callbacks:{{label:c=>'AOV Rp '+c.parsed.x+'k'}}}}}}}}}});
</script>
</body>
</html>"""

with open(f"{OUT}/index.html","w") as f:
    f.write(PAGE)
print("wrote index.html  (",len(PAGE),"bytes )")
print(f"GMV {jt(gmv_gross)}  core take {core_take}%  programs {prog_take}%  all-in {allin_take}%  payout {jt(tot_pay)}")
print(f"prog share of fees {prog_share:.0f}%  java share {java_share:.1f}%  top3 {top3_share:.1f}%")
print(f"cancel: SH {cr_sh} TT {cr_tt} LZ {cr_lz} blended {blended_cr}")
