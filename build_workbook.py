"""Build the consolidated IK master workbook from the two aggregate JSONs."""
import json, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os
OUT="/Users/kustandykwek/CLAUDE CODE/ik-consolidated"
inc=json.load(open(f"{OUT}/income_aggregates.json"))
ords=json.load(open(f"{OUT}/orders_aggregates.json"))
an=json.load(open(f"{OUT}/analytics_aggregates.json"))
PLAYS=json.load(open(f"{OUT}/optimization_plays.json")) if os.path.exists(f"{OUT}/optimization_plays.json") else None

NAVY="1F3864"; BLUE="2E5496"; LT="D9E1F2"; AMBER="FFF2CC"; GREY="808080"
hdr_font=Font(bold=True,color="FFFFFF",size=11)
hdr_fill=PatternFill("solid",fgColor=BLUE)
title_font=Font(bold=True,size=15,color=NAVY)
sub_font=Font(italic=True,size=9,color=GREY)
bold=Font(bold=True)
thin=Side(style="thin",color="BFBFBF")
border=Border(left=thin,right=thin,top=thin,bottom=thin)
money='#,##0'; pct='0.0%'

wb=Workbook()

def style_header(ws,row,ncol,fill=hdr_fill):
    for c in range(1,ncol+1):
        cell=ws.cell(row=row,column=c); cell.font=hdr_font; cell.fill=fill
        cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        cell.border=border

def widths(ws,ws_widths):
    for i,w in enumerate(ws_widths,1): ws.column_dimensions[get_column_letter(i)].width=w

def title(ws,t,sub=""):
    ws["A1"]=t; ws["A1"].font=title_font
    if sub: ws["A2"]=sub; ws["A2"].font=sub_font

# ---- helper aggregations from income
def shopee_platform_totals():
    s=inc["shopee_summary"]
    rev=sum(v["revenue_total"] for v in s.values())
    pay=sum(v["net_payout"] for v in s.values())
    return rev, rev-pay, pay
def tiktok_platform_totals():
    rev=sum(b["revenue_total"] for b in inc["tiktok_blocks"])
    pay=sum(b["settlement"] for b in inc["tiktok_blocks"])
    return rev, rev-pay, pay
def lazada_platform_totals():
    rev=sum(r.get("Omset Penjualan",0) for r in inc["lazada_monthly"])
    pay=sum(r["net_payout"] for r in inc["lazada_monthly"])
    return rev, rev-pay, pay

# cancel rate per platform from status_mix
sm=pd.DataFrame(ords["status_mix"])
def cancel_rate(plat):
    sub=sm[sm.platform==plat]; tot=sub["orders"].sum()
    canc=sub[sub.status.isin(["Cancelled","Returned"])]["orders"].sum()
    return canc/tot if tot else 0

# ============================================================ 1. EXEC SUMMARY
ws=wb.active; ws.title="Exec Summary"
title(ws,"Istana Kancing — Consolidated Marketplace P&L (Jan–May 2026)",
      "All currency IDR. Revenue/Fees/Payout from platform settlement reports (authoritative). GMV/units/orders from order exports.")
hr=4
cols=["Platform","Net Revenue","Platform Fees","Net Payout (cash)","Take Rate","GMV (orders)","Valid Orders","Units","Cancel Rate","Coverage"]
for i,c in enumerate(cols,1): ws.cell(row=hr,column=i,value=c)
style_header(ws,hr,len(cols))
mp=pd.DataFrame(ords["monthly_platform"])
def plat_orders(p):
    sub=mp[mp.platform==p]
    return sub["orders"].sum(), sub["units"].sum(), sub["gmv"].sum()
rowsdata=[]
for p,(tot,cov) in [("Shopee",(shopee_platform_totals(),"IK1 Jan–Apr + IK2 Jan–May")),
                    ("TikTok",(tiktok_platform_totals(),"Jan–May")),
                    ("Lazada",(lazada_platform_totals(),"Jan–May"))]:
    rev,fee,pay=tot
    o,u,g=plat_orders(p)
    rowsdata.append([p,rev,fee,pay,(fee/rev if rev else 0),g,o,u,cancel_rate(p),cov])
# totals row
tr=[sum(r[i] for r in rowsdata) for i in range(1,4)]
totrev,totfee,totpay=tr
gmv_t=sum(r[5] for r in rowsdata); ord_t=sum(r[6] for r in rowsdata); u_t=sum(r[7] for r in rowsdata)
r=hr+1
for d in rowsdata:
    for i,v in enumerate(d,1): ws.cell(row=r,column=i,value=v)
    r+=1
# total
ws.cell(row=r,column=1,value="TOTAL")
ws.cell(row=r,column=2,value=totrev); ws.cell(row=r,column=3,value=totfee)
ws.cell(row=r,column=4,value=totpay); ws.cell(row=r,column=5,value=(totfee/totrev if totrev else 0))
ws.cell(row=r,column=6,value=gmv_t); ws.cell(row=r,column=7,value=ord_t); ws.cell(row=r,column=8,value=u_t)
for c in range(1,11):
    cell=ws.cell(row=r,column=c); cell.font=bold; cell.fill=PatternFill("solid",fgColor=LT)
for rr in range(hr+1,r+1):
    for c in [2,3,4,6,7,8]: ws.cell(row=rr,column=c).number_format=money
    ws.cell(row=rr,column=5).number_format=pct; ws.cell(row=rr,column=9).number_format=pct
    for c in range(1,11): ws.cell(row=rr,column=c).border=border
widths(ws,[12,16,15,17,11,16,13,12,11,28])
ws.freeze_panes="A5"

# ============================================================ 2. FEES DETAIL
ws=wb.create_sheet("Fees Breakdown")
title(ws,"Platform Fee Breakdown by Component (IDR)",
      "Shopee per store/month; TikTok per settlement block; Lazada per month. Negative = fee charged to seller.")
hr=4
fc=["Platform","Period","Commission","Admin/Service","Transaction","Order Processing",
    "Shipping (net)","Voucher/Promo/Affiliate","Total Fees","Net Payout"]
for i,c in enumerate(fc,1): ws.cell(row=hr,column=i,value=c)
style_header(ws,hr,len(fc))
r=hr+1
# Shopee rows
for k,v in inc["shopee_summary"].items():
    comm=v["fee_commission_ams"]; adm=v["fee_administration"]+v["fee_service"]
    txn=v["fee_transaction"]; proc=v["fee_order_process"]; ship=v["shipping_net"]
    promo=v["voucher_subsidy"]; tot=v["revenue_total"]-v["net_payout"]
    vals=["Shopee "+k.replace(" (Jan-Apr)","").replace("IK","IK"),k,comm,adm,txn,proc,ship,promo,-tot,v["net_payout"]]
    for i,val in enumerate(vals,1): ws.cell(row=r,column=i,value=val)
    r+=1
# TikTok blocks
for b in inc["tiktok_blocks"]:
    comm=b["fee_commission_platform"]+b["fee_commission_dynamic"]+b["fee_affiliate"]+b["fee_affiliate_ads"]
    adm=b["fee_exclusive_access"]; proc=b["fee_order_process"]; ship=b["shipping_self"]
    tot=b["revenue_total"]-b["settlement"]
    vals=["TikTok",b["period"],comm,adm,0,proc,ship,b["adjustment"],-tot,b["settlement"]]
    for i,val in enumerate(vals,1): ws.cell(row=r,column=i,value=val)
    r+=1
# Lazada monthly
for m in inc["lazada_monthly"]:
    rev=m.get("Omset Penjualan",0); pay=m["net_payout"]
    comm=m.get("Komisi",0); txn=m.get("Biaya Transaksi",0); proc=m.get("Order Processing Fee",0)
    ship=m.get("Biaya Free Shipping Max",0)
    promo=m.get("Biaya Promosi Diskon LazKoin",0)+m.get("Biaya Afiliasi Bersponsor",0)+m.get("Diskon LazKoin",0)
    vals=["Lazada",m["m"],comm,0,txn,proc,ship,promo,-(rev-pay),pay]
    for i,val in enumerate(vals,1): ws.cell(row=r,column=i,value=val)
    r+=1
for rr in range(hr+1,r):
    for c in range(3,11): ws.cell(row=rr,column=c).number_format=money
    for c in range(1,11): ws.cell(row=rr,column=c).border=border
widths(ws,[14,22,14,14,12,15,14,18,14,15]); ws.freeze_panes="A5"

# ============================================================ 3. MONTHLY TREND
ws=wb.create_sheet("Monthly Trend")
title(ws,"Monthly GMV, Orders & Net Payout by Platform",
      "GMV/orders/units by order date (valid orders). Net payout by settlement-release/transaction date.")
hr=4
mc=["Month","Platform","Orders","Units","GMV","AOV","Net Payout (settled)"]
for i,c in enumerate(mc,1): ws.cell(row=hr,column=i,value=c)
style_header(ws,hr,len(mc))
# net payout monthly: shopee detail + tiktok detail + lazada monthly
sd={r["m"]:r for r in inc["shopee_detail_monthly"]}
td={r["m"]:r for r in inc["tiktok_detail_monthly"]}
ld={r["m"]:r for r in inc["lazada_monthly"]}
payout_lookup={"Shopee":{k:v["net_payout"] for k,v in sd.items()},
               "TikTok":{k:v["net_payout"] for k,v in td.items()},
               "Lazada":{k:v["net_payout"] for k,v in ld.items()}}
r=hr+1
for _,row in mp.sort_values(["month","platform"]).iterrows():
    pay=payout_lookup.get(row["platform"],{}).get(row["month"],"")
    vals=[row["month"],row["platform"],int(row["orders"]),int(row["units"]),
          round(row["gmv"]),round(row["aov"]),round(pay) if pay!="" else ""]
    for i,val in enumerate(vals,1): ws.cell(row=r,column=i,value=val)
    r+=1
for rr in range(hr+1,r):
    for c in [3,4,5,6,7]: ws.cell(row=rr,column=c).number_format=money
    for c in range(1,8): ws.cell(row=rr,column=c).border=border
widths(ws,[10,11,9,9,15,11,18]); ws.freeze_panes="A5"

# ============================================================ 4. TOP PRODUCTS
ws=wb.create_sheet("Top Products")
title(ws,"Top 25 Products by GMV (valid orders, all platforms)")
hr=4
for i,c in enumerate(["#","Product","Units","Orders","GMV","GMV/Unit"],1): ws.cell(row=hr,column=i,value=c)
style_header(ws,hr,6)
r=hr+1
for n,p in enumerate(ords["top_products"],1):
    gpu=p["revenue"]/p["units"] if p["units"] else 0
    for i,v in enumerate([n,p["product"],round(p["units"]),p["orders"],round(p["revenue"]),round(gpu)],1):
        ws.cell(row=r,column=i,value=v)
    r+=1
for rr in range(hr+1,r):
    for c in [3,4,5,6]: ws.cell(row=rr,column=c).number_format=money
    for c in range(1,7): ws.cell(row=rr,column=c).border=border
widths(ws,[4,70,10,9,15,11]); ws.freeze_panes="A5"

# ============================================================ 5. TOP SKUS
ws=wb.create_sheet("Top SKUs")
title(ws,"Top 25 Seller SKUs by GMV (valid orders)")
hr=4
for i,c in enumerate(["#","SKU","Units","GMV"],1): ws.cell(row=hr,column=i,value=c)
style_header(ws,hr,4)
r=hr+1
for n,p in enumerate(ords["top_skus"],1):
    for i,v in enumerate([n,p["sku"],round(p["units"]),round(p["revenue"])],1):
        ws.cell(row=r,column=i,value=v)
    r+=1
for rr in range(hr+1,r):
    for c in [3,4]: ws.cell(row=rr,column=c).number_format=money
    for c in range(1,5): ws.cell(row=rr,column=c).border=border
widths(ws,[4,28,10,15]); ws.freeze_panes="A5"

# ============================================================ 6. GEOGRAPHY
ws=wb.create_sheet("Geography")
title(ws,"Revenue by Province (valid orders, all platforms)")
hr=4
for i,c in enumerate(["#","Province","Orders","Units","GMV","% of GMV"],1): ws.cell(row=hr,column=i,value=c)
style_header(ws,hr,6)
geo=ords["geography"]; gtot=sum(g["revenue"] for g in geo)
r=hr+1
for n,g in enumerate(geo,1):
    for i,v in enumerate([n,g["province"],g["orders"],round(g["units"]),round(g["revenue"]),
                          g["revenue"]/gtot if gtot else 0],1):
        ws.cell(row=r,column=i,value=v)
    ws.cell(row=r,column=6).number_format=pct
    r+=1
for rr in range(hr+1,r):
    for c in [3,4,5]: ws.cell(row=rr,column=c).number_format=money
    for c in range(1,7): ws.cell(row=rr,column=c).border=border
widths(ws,[4,24,9,9,15,10]); ws.freeze_panes="A5"

# ============================================================ 7. STATUS
ws=wb.create_sheet("Status & Cancellations")
title(ws,"Order Status Mix by Platform",
      "Cancel/return RATE is per order ID (each order counts once). 'Item lines' = line-item count, shown for reference only.")
hr=4
for i,c in enumerate(["Platform","Status","Orders","Item lines"],1): ws.cell(row=hr,column=i,value=c)
style_header(ws,hr,4)
r=hr+1
for d in ords["status_mix"]:
    for i,v in enumerate([d["platform"],d["status"],d["orders"],d["lines"]],1):
        ws.cell(row=r,column=i,value=v)
    r+=1
for rr in range(hr+1,r):
    for c in [3,4]: ws.cell(row=rr,column=c).number_format=money
    for c in range(1,5): ws.cell(row=rr,column=c).border=border
# per-order cancel/return rate summary
r+=1
ws.cell(row=r,column=1,value="Cancel / return rate (per order ID)").font=Font(bold=True,size=12,color=NAVY); r+=1
for i,c in enumerate(["Platform","Cancelled/returned orders","Total orders","Rate (per order)"],1): ws.cell(row=r,column=i,value=c)
style_header(ws,r,4); r+=1
for p in ["Shopee","TikTok","Lazada"]:
    v=ords["cancel_rate"][p]
    ws.cell(row=r,column=1,value=p); ws.cell(row=r,column=2,value=v["cancelled_returned_orders"]).number_format=money
    ws.cell(row=r,column=3,value=v["total_orders"]).number_format=money
    ws.cell(row=r,column=4,value=v["rate_per_order"]/100).number_format=pct
    for c in range(1,5): ws.cell(row=r,column=c).border=border
    r+=1
widths(ws,[14,24,14,16]); ws.freeze_panes="A5"

# ============================================================ 8. ANALYTICS
ws=wb.create_sheet("Analytics")
title(ws,"Deep analytics — optimization signals","Mined from order + settlement detail. Aggregates only.")
r=4
def section(ws,r,label):
    ws.cell(row=r,column=1,value=label).font=Font(bold=True,size=12,color=NAVY); return r+1
def hrow(ws,r,cols):
    for i,c in enumerate(cols,1): ws.cell(row=r,column=i,value=c)
    style_header(ws,r,len(cols)); return r+1
# price realization
r=section(ws,r,"Price realization (Shopee — anchor / strikethrough pricing)")
pr=an["price_realization"]["Shopee"]
for lab,val,fmt in [("List (strikethrough) value",pr["list_value"],money),("Actual GMV sold",pr["actual_gmv"],money),
    ("Anchor discount (display only)",pr["anchor_discount"],money),("Anchor % of list",pr["anchor_pct"]/100,pct),
    ("Real cash voucher subsidy",pr["cash_voucher"],money),("Cash voucher % of GMV",pr["cash_voucher_pct"]/100,pct)]:
    ws.cell(row=r,column=1,value=lab); c=ws.cell(row=r,column=2,value=val); c.number_format=fmt; r+=1
r+=1
# fee by order size
r=section(ws,r,"Fee burden by order size (Shopee, real transacted value)")
r=hrow(ws,r,["Order-value band","Orders","Avg value","Fee %","Value share"])
for b in an["fee_by_ordersize"]:
    ws.cell(row=r,column=1,value=b["band"]); ws.cell(row=r,column=2,value=b["orders"])
    ws.cell(row=r,column=3,value=b["avg_value"]).number_format=money
    ws.cell(row=r,column=4,value=b["fee_pct"]/100).number_format=pct
    ws.cell(row=r,column=5,value=b["value_share"]/100).number_format=pct; r+=1
r+=1
# repeat customers
r=section(ws,r,"Repeat-customer economics")
r=hrow(ws,r,["Platform","Customers","Repeat rate","Rev from repeat","Top-10 cust share","Orders/cust"])
for p in ["Shopee","TikTok","Lazada"]:
    if p not in an["repeat_customers"]: continue
    v=an["repeat_customers"][p]
    ws.cell(row=r,column=1,value=p); ws.cell(row=r,column=2,value=v["customers"])
    ws.cell(row=r,column=3,value=v["repeat_rate"]/100).number_format=pct
    ws.cell(row=r,column=4,value=v["repeat_rev_share"]/100).number_format=pct
    ws.cell(row=r,column=5,value=v["top10_customer_share"]/100).number_format=pct
    ws.cell(row=r,column=6,value=v["orders_per_customer"]); r+=1
r+=1
# sku pareto + cancellation
r=section(ws,r,"SKU portfolio & cancellation cost")
sp=an["sku_pareto"]
for lab,val,fmt in [("Total distinct SKUs",sp["total_skus"],'#,##0'),("SKUs driving 80% of GMV",sp["skus_for_80pct"],'#,##0'),
    ("Near-dead SKUs (<Rp100k/5mo)",sp["dead_skus"],'#,##0'),("Dead-SKU share of GMV",sp["dead_share"]/100,pct),
    ("Total cancelled/returned GMV",an["cancellation"]["total_lost_gmv"],money)]:
    ws.cell(row=r,column=1,value=lab); ws.cell(row=r,column=2,value=val).number_format=fmt; r+=1
r+=1
# geo aov
r=section(ws,r,"Average order value by province")
r=hrow(ws,r,["Province","Orders","GMV","AOV"])
for g in an["geo_aov"]:
    ws.cell(row=r,column=1,value=g["province"]); ws.cell(row=r,column=2,value=g["orders"])
    ws.cell(row=r,column=3,value=g["gmv"]).number_format=money
    ws.cell(row=r,column=4,value=g["aov"]).number_format=money; r+=1
widths(ws,[34,12,14,14,16,12])

# ============================================================ 9. OPTIMIZATION
ws=wb.create_sheet("Optimization")
title(ws,"Optimization plays — ranked & impact-verified",
      "Each IDR impact independently stress-tested vs source data; unsupported claims dropped. Indicative 5-month estimates.")
hr=4
oc=["#","Dimension","Play","Impact (IDR, 5-mo)","Confidence","Effort","Horizon","Evidence","Action"]
for i,c in enumerate(oc,1): ws.cell(row=hr,column=i,value=c)
style_header(ws,hr,len(oc))
r=hr+1
if PLAYS:
    pl=[p for p in PLAYS["plays"] if p.get("verdict")!="unsupported"]
    pl=sorted(pl,key=lambda p:-(p.get("verified_idr") or 0))
    for n,p in enumerate(pl,1):
        ws.cell(row=r,column=1,value=n); ws.cell(row=r,column=2,value=p["dimension"])
        ws.cell(row=r,column=3,value=p["title"])
        ws.cell(row=r,column=4,value=round(p.get("verified_idr") or 0)).number_format=money
        ws.cell(row=r,column=5,value=p.get("verdict","")); ws.cell(row=r,column=6,value=p.get("effort",""))
        ws.cell(row=r,column=7,value=p.get("horizon","")); ws.cell(row=r,column=8,value=p.get("evidence",""))
        ws.cell(row=r,column=9,value=p.get("action",""))
        for c in range(1,10):
            cell=ws.cell(row=r,column=c); cell.border=border
            cell.alignment=Alignment(vertical="top",wrap_text=(c in (3,8,9)))
        r+=1
else:
    ws.cell(row=r,column=1,value="(optimization_plays.json not yet generated — run the optimization workflow)")
widths(ws,[4,14,30,18,12,9,10,52,52])
ws.freeze_panes="A5"

# ============================================================ 10. NOTES
ws=wb.create_sheet("Notes & Sources")
notes=[
 ("Istana Kancing — Data Consolidation Notes",title_font),
 ("Generated from raw marketplace exports in ~/Downloads/IK Dashboard Data (2026).",sub_font),
 ("",None),
 ("DEFINITIONS",bold),
 ("Net Revenue = platform settlement-report revenue (Shopee 'Total Pendapatan', TikTok 'Total Pendapatan', Lazada sum of 'Omset Penjualan'). Net of refunds & seller discounts.",None),
 ("Platform Fees = Net Revenue − Net Payout. The all-in deduction the marketplace keeps (commission + admin + service + transaction + order-processing + net shipping + promo/affiliate).",None),
 ("Net Payout = cash actually released to the seller ('Total yang Dilepas' / 'Jumlah penyelesaian pembayaran').",None),
 ("Take Rate = Platform Fees / Net Revenue.",None),
 ("GMV = gross merchandise value from order exports (line subtotal after discount), valid (non-cancelled) orders only. Differs from settlement revenue due to timing & refunds.",None),
 ("",None),
 ("SOURCES",bold),
 ("Shopee IK1: JAN-APR combined income report + monthly order exports (Jan-Apr). No May data for IK1.",None),
 ("Shopee IK2: monthly income + order exports (Jan-May).",None),
 ("TikTok: settlement reports in two blocks (Jan-Mar, Apr-May) + combined order export (Jan-May).",None),
 ("Lazada: income reports (Jan-Apr combined + May) + order exports.",None),
 ("",None),
 ("CAVEATS",bold),
 ("• Shopee May GMV/orders = IK2 only (no IK1 May order file) — Shopee May understated vs Jan-Apr.",None),
 ("• Income reports are settlement-date based; a few orders settle in the month after they were placed (minor leakage incl. a Dec-2025 TikTok tail).",None),
 ("• Lazada is negligible in scale (~0.3-0.4M IDR/mo vs Shopee ~190M) — high cancel rate (~49%).",None),
 ("• Take rate reconciled: Shopee detail-sheet payout (Jan-Apr) = 658.7M = IK1 480.8M + IK2 177.9M (exact match).",None),
]
for i,(t,fnt) in enumerate(notes,1):
    c=ws.cell(row=i,column=1,value=t)
    if fnt: c.font=fnt
ws.column_dimensions["A"].width=140

fn=f"{OUT}/IK_Consolidated_Jan-May2026.xlsx"
wb.save(fn)
print("saved",fn)
print(f"Totals: Revenue {totrev:,.0f}  Fees {totfee:,.0f}  Payout {totpay:,.0f}  Take {totfee/totrev*100:.1f}%")
print(f"GMV {gmv_t:,.0f}  Orders {ord_t:,.0f}  Units {u_t:,.0f}")
