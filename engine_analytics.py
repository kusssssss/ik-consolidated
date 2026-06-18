"""Deep analytics layer for IK — mines optimization signals the headline P&L misses:
discount/voucher leakage, repeat-customer economics, SKU Pareto / dead stock,
AOV decomposition, fee burden by order size, cancellation cost & reasons, geo AOV.
Outputs analytics_aggregates.json. Aggregates only — no individual customer data."""
import pandas as pd, glob, json, warnings, numpy as np
warnings.filterwarnings('ignore')
ROOT="/Users/kustandykwek/Downloads/IK Dashboard Data"
OUT ="/Users/kustandykwek/CLAUDE CODE/ik-consolidated"

def num(x):
    if isinstance(x,(int,float)): return 0.0 if pd.isna(x) else float(x)
    s=str(x).strip().replace(',','')
    if s in ('','nan','None','-'): return 0.0
    try: return float(s)
    except: return 0.0
def status_norm(s):
    s=str(s).strip().lower()
    if any(w in s for w in ['batal','cancel','dibatalkan']): return 'Cancelled'
    if any(w in s for w in ['return','pengembalian']): return 'Returned'
    return 'Valid'

rows=[]
# ---------------- SHOPEE
for f in glob.glob(f"{ROOT}/Shopee/IK*/2026/Orders/*.xlsx"):
    store="IK1" if "/IK1/" in f else "IK2"
    d=pd.read_excel(f,sheet_name="orders",header=0,engine='openpyxl').rename(columns={"No Pesanan":"No. Pesanan"})
    d=d[d["No. Pesanan"].notna()]
    g=lambda r,c: num(r.get(c))
    for _,r in d.iterrows():
        anchor=g(r,"Diskon Dari Penjual")+g(r,"Paket Diskon (Diskon dari Penjual)")  # strikethrough, display only
        rows.append(dict(platform="Shopee",store=store,order_id=str(r.get("No. Pesanan")),
            status=status_norm(r.get("Status Pesanan")),buyer=str(r.get("Username (Pembeli)")).strip().lower(),
            product=str(r.get("Nama Produk")).strip(),sku=str(r.get("SKU Induk") if pd.notna(r.get("SKU Induk")) else r.get("Nomor Referensi SKU")),
            qty=g(r,"Jumlah"),line_rev=g(r,"Subtotal Pesanan"),seller_disc=anchor,
            voucher=g(r,"Voucher Ditanggung Penjual"),
            province=str(r.get("Provinsi")).upper().strip(),dt=r.get("Waktu Pesanan Dibuat"),
            cancel_reason=str(r.get("Alasan Pembatalan")).strip()))
# ---------------- TIKTOK
f=f"{ROOT}/TikTok/2026/Orders/JAN-MAY26 TikTokped Order.xlsx"
d=pd.read_excel(f,sheet_name="OrderSKUList",header=0,engine='openpyxl')
d=d[d["Order ID"].notna()]; d=d[pd.to_numeric(d["Quantity"],errors='coerce').notna()]
for _,r in d.iterrows():
    seller_disc=num(r.get("SKU Seller Discount"))+num(r.get("Shipping Fee Seller Discount"))
    rows.append(dict(platform="TikTok",store="TikTok",order_id=str(r.get("Order ID")),
        status=status_norm(r.get("Order Status")),buyer=str(r.get("Buyer Username")).strip().lower(),
        product=str(r.get("Product Name")).strip(),sku=str(r.get("Seller SKU")),
        qty=num(r.get("Quantity")),line_rev=num(r.get("SKU Subtotal After Discount")),seller_disc=seller_disc,
        voucher=0.0,
        province=str(r.get("Province")).upper().strip(),dt=r.get("Created Time"),
        cancel_reason=str(r.get("Cancel Reason")).strip()))
# ---------------- LAZADA
for f in glob.glob(f"{ROOT}/Lazada/2026/Orders/*.xlsx"):
    d=pd.read_excel(f,sheet_name=0,header=0,engine='openpyxl')
    d=d[d["orderNumber"].notna()]
    for _,r in d.iterrows():
        seller_disc=num(r.get("sellerDiscountTotal"))+num(r.get("bundleDiscount"))
        rows.append(dict(platform="Lazada",store="Lazada",order_id=str(r.get("orderNumber")),
            status=status_norm(r.get("status")),buyer=str(r.get("customerName")).strip().lower(),
            product=str(r.get("itemName")).strip(),sku=str(r.get("sellerSku")),
            qty=1.0,line_rev=num(r.get("paidPrice")),seller_disc=seller_disc,
            voucher=0.0,
            province=str(r.get("shippingRegion")).upper().strip(),dt=r.get("createTime"),
            cancel_reason=""))

df=pd.DataFrame(rows)
# dates
def pdt(sub,plat):
    s=sub["dt"].astype(str).str.strip()
    if plat=="TikTok": return pd.to_datetime(s,format='%d/%m/%Y %H:%M:%S',errors='coerce')
    if plat=="Lazada": return pd.to_datetime(s,format='%d %b %Y %H:%M',errors='coerce')
    return pd.to_datetime(s,errors='coerce')
df["d"]=pd.NaT
for p in df.platform.unique(): df.loc[df.platform==p,"d"]=pdt(df[df.platform==p],p)
df["month"]=df["d"].dt.to_period('M').astype(str)
df["dow"]=df["d"].dt.dayofweek
valid=df[df.status=="Valid"].copy()
A={}

# 1) PRICE REALIZATION + REAL CASH VOUCHER --------------------------------
# anchor discount = strikethrough (display only, NOT cash). cash voucher = real subsidy.
pr={}
# Shopee: list = Subtotal + Total Diskon(=Diskon Dari Penjual); voucher = Voucher Ditanggung Penjual
shv=valid[valid.platform=="Shopee"]
sh_actual=shv.line_rev.sum(); sh_anchor=shv.seller_disc.sum()  # seller_disc here = anchor for shopee
sh_voucher=shv.voucher.sum()
pr["Shopee"]=dict(actual_gmv=round(sh_actual),list_value=round(sh_actual+sh_anchor),
    anchor_discount=round(sh_anchor),anchor_pct=round(100*sh_anchor/(sh_actual+sh_anchor),1),
    cash_voucher=round(sh_voucher),cash_voucher_pct=round(100*sh_voucher/sh_actual,1))
# TikTok: before/after discount + seller discount (cash-ish)
ttv=valid[valid.platform=="TikTok"]
tt_actual=ttv.line_rev.sum(); tt_sellerdisc=ttv.seller_disc.sum()
pr["TikTok"]=dict(actual_gmv=round(tt_actual),seller_discount=round(tt_sellerdisc),
    seller_discount_pct=round(100*tt_sellerdisc/tt_actual,1) if tt_actual else 0)
lzv=valid[valid.platform=="Lazada"]
lz_actual=lzv.line_rev.sum(); lz_sd=lzv.seller_disc.sum()
pr["Lazada"]=dict(actual_gmv=round(lz_actual),seller_discount=round(lz_sd),
    seller_discount_pct=round(100*lz_sd/lz_actual,1) if lz_actual else 0)
A["price_realization"]=pr

# 2) REPEAT CUSTOMERS ------------------------------------------------------
# order-level first
ol=valid.groupby(["platform","order_id"]).agg(buyer=("buyer","first"),rev=("line_rev","sum")).reset_index()
rc={}
for p in ["Shopee","TikTok","Lazada"]:
    sub=ol[(ol.platform==p)&(ol.buyer!="")&(ol.buyer!="nan")]
    cust=sub.groupby("buyer").agg(orders=("order_id","nunique"),rev=("rev","sum")).reset_index()
    if len(cust)==0: continue
    n=len(cust); rep=cust[cust.orders>1]
    rep_rev=rep.rev.sum(); tot=cust.rev.sum()
    top10=cust.sort_values("rev",ascending=False).head(10).rev.sum()
    rc[p]=dict(customers=int(n),repeat_customers=int(len(rep)),
        repeat_rate=round(100*len(rep)/n,1),
        repeat_rev_share=round(100*rep_rev/tot,1) if tot else 0,
        orders_per_customer=round(sub.order_id.nunique()/n,2),
        top10_customer_share=round(100*top10/tot,1) if tot else 0)
A["repeat_customers"]=rc

# 3) SKU PARETO / DEAD STOCK ----------------------------------------------
sku=valid.groupby("sku").agg(gmv=("line_rev","sum"),units=("qty","sum")).reset_index().sort_values("gmv",ascending=False)
sku=sku[sku.sku.notna()&(sku.sku!="nan")&(sku.sku!="")]
tg=sku.gmv.sum(); sku["cum"]=sku.gmv.cumsum()/tg
n80=int((sku["cum"]<=0.8).sum())+1
total_skus=len(sku)
dead=sku[sku.gmv<100000]            # < Rp 100k GMV over 5 months
tail_share=round(100*dead.gmv.sum()/tg,1)
A["sku_pareto"]=dict(total_skus=int(total_skus),skus_for_80pct=int(n80),
    pct_skus_for_80=round(100*n80/total_skus,1),
    dead_skus=int(len(dead)),dead_gmv=round(dead.gmv.sum()),dead_share=tail_share)

# 4) AOV DECOMPOSITION (Shopee monthly: orders vs AOV) --------------------
sh=valid[valid.platform=="Shopee"]
mo=sh.groupby("month").agg(orders=("order_id","nunique"),gmv=("line_rev","sum")).reset_index().sort_values("month")
mo["aov"]=mo.gmv/mo.orders
A["aov_decomp"]=[dict(month=r["month"],orders=int(r["orders"]),aov=round(r["aov"]),gmv=round(r["gmv"])) for _,r in mo.iterrows()]

# 5) FEE BURDEN BY ORDER-SIZE BAND (Shopee, from Income detail) -----------
det=[]
for f in glob.glob(f"{ROOT}/Shopee/IK*/2026/Income/*.xlsx"):
    d=pd.read_excel(f,sheet_name="Income",header=5,engine='openpyxl')
    d=d[d["No. Pesanan"].notna()]
    for c in ["Harga Asli Produk","Total Penghasilan","Biaya Administrasi","Biaya Layanan",
              "Biaya Proses Pesanan","Biaya Komisi AMS","Biaya Transaksi"]:
        d[c]=d[c].apply(num) if c in d else 0.0
    det.append(d)
dd=pd.concat(det,ignore_index=True)
dd["fees"]=-(dd["Biaya Administrasi"]+dd["Biaya Layanan"]+dd["Biaya Proses Pesanan"]+dd["Biaya Komisi AMS"]+dd["Biaya Transaksi"])
dd["order_id"]=dd["No. Pesanan"].astype(str)
fees_by_order=dd.groupby("order_id")["fees"].sum().reset_index()
# real transacted value per order = sum of actual Subtotal Pesanan (valid orders frame)
val_order=valid[valid.platform=="Shopee"].groupby("order_id").line_rev.sum().reset_index().rename(columns={"line_rev":"value"})
fz=fees_by_order.merge(val_order,on="order_id",how="inner")
fz=fz[fz.value>0]
bands=[(0,20000,"< Rp 20k"),(20000,50000,"Rp 20–50k"),(50000,100000,"Rp 50–100k"),
       (100000,250000,"Rp 100–250k"),(250000,1e12,"> Rp 250k")]
fb=[]
for lo,hi,lab in bands:
    b=fz[(fz.value>=lo)&(fz.value<hi)]
    if len(b)==0: continue
    fb.append(dict(band=lab,orders=int(len(b)),avg_value=round(b.value.mean()),
        fee_pct=round(100*b.fees.sum()/b.value.sum(),1),value_share=round(100*b.value.sum()/fz.value.sum(),1)))
A["fee_by_ordersize"]=fb

# 6) CANCELLATION COST & REASONS -----------------------------------------
canc=df[df.status.isin(["Cancelled","Returned"])]
cc={}
for p in ["Shopee","TikTok","Lazada"]:
    can=canc[canc.platform==p]; val=df[(df.platform==p)&(df.status=="Valid")]
    lost=can.groupby("order_id").line_rev.sum().sum()
    cc[p]=dict(cancelled_orders=int(can.order_id.nunique()),lost_gmv=round(lost),
        rate=round(100*can.order_id.nunique()/(can.order_id.nunique()+val.order_id.nunique()),1))
# top reasons (Shopee + TikTok)
reasons={}
for p in ["Shopee","TikTok"]:
    rs=canc[(canc.platform==p)&(canc.cancel_reason!="")&(canc.cancel_reason!="nan")]
    vc=rs.drop_duplicates("order_id")["cancel_reason"].value_counts().head(5)
    reasons[p]=[dict(reason=k[:70],orders=int(v)) for k,v in vc.items()]
cc["total_lost_gmv"]=round(canc.groupby(["platform","order_id"]).line_rev.sum().sum())
A["cancellation"]=cc; A["cancel_reasons"]=reasons

# 7) GEO AOV --------------------------------------------------------------
geo=valid.groupby("province").agg(orders=("order_id","nunique"),gmv=("line_rev","sum")).reset_index()
geo["aov"]=geo.gmv/geo.orders
geo=geo[geo.province.notna()&(geo.province!="NAN")&(geo.province!="")].sort_values("gmv",ascending=False).head(12)
A["geo_aov"]=[dict(province=r["province"].title(),orders=int(r["orders"]),gmv=round(r["gmv"]),aov=round(r["aov"])) for _,r in geo.iterrows()]

# 8) DAY-OF-WEEK ----------------------------------------------------------
dn=["Mon","Tue","Wed","Thu","Fri","Sat","Sun"]
dw=valid.dropna(subset=["dow"]).groupby("dow").agg(orders=("order_id","nunique"),gmv=("line_rev","sum")).reset_index()
A["day_of_week"]=[dict(day=dn[int(r["dow"])],orders=int(r["orders"]),gmv=round(r["gmv"])) for _,r in dw.iterrows()]

# 9) CHANNEL GROWTH (MoM, Shopee vs TikTok) -------------------------------
ch=valid.groupby(["platform","month"]).agg(gmv=("line_rev","sum")).reset_index()
A["channel_trend"]={p:[dict(month=r["month"],gmv=round(r["gmv"])) for _,r in ch[ch.platform==p].sort_values("month").iterrows()] for p in ["Shopee","TikTok","Lazada"]}

with open(f"{OUT}/analytics_aggregates.json","w") as fp: json.dump(A,fp,indent=2,default=str)

def rp(x): return f"{x:,.0f}"
print("=== PRICE REALIZATION ===")
s=A["price_realization"]["Shopee"]
print(f"  Shopee: lists {rp(s['list_value'])} -> sells {rp(s['actual_gmv'])} ({s['anchor_pct']}% anchor/strikethrough, DISPLAY only)")
print(f"          real cash voucher subsidy = {rp(s['cash_voucher'])} ({s['cash_voucher_pct']}% of GMV)")
print(f"  TikTok seller discount {rp(A['price_realization']['TikTok']['seller_discount'])} ({A['price_realization']['TikTok']['seller_discount_pct']}%)")
print("\n=== REPEAT CUSTOMERS ===")
for p,v in A["repeat_customers"].items(): print(f"  {p:<7} {v['customers']:>5} cust  repeat {v['repeat_rate']}%  rev-from-repeat {v['repeat_rev_share']}%  top10 {v['top10_customer_share']}%")
print("\n=== SKU PARETO ===", A["sku_pareto"])
print("\n=== AOV DECOMP (Shopee) ===")
for r in A["aov_decomp"]: print(f"  {r['month']}: orders {r['orders']}  AOV {rp(r['aov'])}")
print("\n=== FEE BY ORDER SIZE (Shopee, real transacted value) ===")
for r in A["fee_by_ordersize"]: print(f"  {r['band']:<14} orders {r['orders']:>5}  avg {rp(r['avg_value']):>9}  fee {r['fee_pct']}%  value-share {r['value_share']}%")
print("\n=== CANCELLATION ===")
for p in ["Shopee","TikTok","Lazada"]: v=A["cancellation"][p]; print(f"  {p:<7} rate {v['rate']}%  lost GMV {rp(v['lost_gmv'])}")
print("  TOTAL lost GMV:", rp(A["cancellation"]["total_lost_gmv"]))
print("\n=== GEO AOV (top) ===")
for r in A["geo_aov"][:8]: print(f"  {r['province']:<18} AOV {rp(r['aov']):>9}  orders {r['orders']}")
print("\nwrote analytics_aggregates.json")
