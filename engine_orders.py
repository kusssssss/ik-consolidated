"""
IK orders consolidation -> units, GMV, AOV, status mix, top products/SKUs, geography.
Normalizes Shopee (IK1+IK2), Lazada, TikTok line-item order exports into one frame.
"""
import pandas as pd, glob, json, warnings, re
warnings.filterwarnings('ignore')
ROOT="/Users/kustandykwek/Downloads/IK Dashboard Data"
OUT ="/Users/kustandykwek/CLAUDE CODE/ik-consolidated"

def num(x):
    if isinstance(x,(int,float)): return 0.0 if pd.isna(x) else float(x)
    s=str(x).strip().replace(',','')
    if s in ('','nan','None','-'): return 0.0
    try: return float(s)
    except: return 0.0

def norm_status(s, plat):
    s=str(s).strip().lower()
    if any(w in s for w in ['batal','cancel','dibatalkan']): return 'Cancelled'
    if any(w in s for w in ['return','pengembalian','refund']): return 'Returned'
    if any(w in s for w in ['selesai','complete','delivered','dikonfirmasi','shipped','to ship','in transit','sedang','siap','dikirim','paket']): return 'Valid'
    return 'Valid'

rows=[]

# ---------------- SHOPEE (IK1 + IK2)
shopee_order_files = glob.glob(f"{ROOT}/Shopee/IK*/2026/Orders/*.xlsx")
for f in shopee_order_files:
    store = "IK1" if "/IK1/" in f else "IK2"
    d=pd.read_excel(f, sheet_name="orders", header=0, engine='openpyxl')
    d=d.rename(columns={"No Pesanan":"No. Pesanan"})
    d=d[d["No. Pesanan"].notna()]
    for _,r in d.iterrows():
        rows.append(dict(platform="Shopee", store=store,
            order_id=str(r.get("No. Pesanan")),
            status=norm_status(r.get("Status Pesanan"),"shopee"),
            raw_status=str(r.get("Status Pesanan")),
            product=str(r.get("Nama Produk")),
            sku=str(r.get("SKU Induk") if pd.notna(r.get("SKU Induk")) else r.get("Nomor Referensi SKU")),
            qty=num(r.get("Jumlah")),
            revenue=num(r.get("Subtotal Pesanan")),
            province=str(r.get("Provinsi")), city=str(r.get("Kota/Kabupaten")),
            order_dt=r.get("Waktu Pesanan Dibuat")))

# ---------------- TIKTOK
f=f"{ROOT}/TikTok/2026/Orders/JAN-MAY26 TikTokped Order.xlsx"
d=pd.read_excel(f, sheet_name="OrderSKUList", header=0, engine='openpyxl')
d=d[d["Order ID"].notna()]
d=d[pd.to_numeric(d["Quantity"], errors='coerce').notna()]  # drop description row
for _,r in d.iterrows():
    rows.append(dict(platform="TikTok", store="TikTok",
        order_id=str(r.get("Order ID")),
        status=norm_status(r.get("Order Status"),"tiktok"),
        raw_status=str(r.get("Order Status")),
        product=str(r.get("Product Name")),
        sku=str(r.get("Seller SKU")),
        qty=num(r.get("Quantity")),
        revenue=num(r.get("SKU Subtotal After Discount")),
        province=str(r.get("Province")), city=str(r.get("Regency and City")),
        order_dt=r.get("Created Time")))

# ---------------- LAZADA
for f in glob.glob(f"{ROOT}/Lazada/2026/Orders/*.xlsx"):
    d=pd.read_excel(f, sheet_name=0, header=0, engine='openpyxl')
    d=d[d["orderNumber"].notna()]
    for _,r in d.iterrows():
        rows.append(dict(platform="Lazada", store="Lazada",
            order_id=str(r.get("orderNumber")),
            status=norm_status(r.get("status"),"lazada"),
            raw_status=str(r.get("status")),
            product=str(r.get("itemName")),
            sku=str(r.get("sellerSku")),
            qty=1.0,
            revenue=num(r.get("paidPrice")),
            province=str(r.get("shippingRegion")), city=str(r.get("shippingCity")),
            order_dt=r.get("createTime")))

df=pd.DataFrame(rows)
# per-platform date parsing (formats differ)
def parse_dt(sub, plat):
    s=sub["order_dt"].astype(str).str.strip()
    if plat=="TikTok":  return pd.to_datetime(s, format='%d/%m/%Y %H:%M:%S', errors='coerce')
    if plat=="Lazada":  return pd.to_datetime(s, format='%d %b %Y %H:%M', errors='coerce')
    return pd.to_datetime(s, errors='coerce')  # Shopee ISO-like
df["dt"]=pd.NaT
for plat in df.platform.unique():
    mask=df.platform==plat
    df.loc[mask,"dt"]=parse_dt(df[mask], plat)
df["month"]=df["dt"].dt.to_period('M').astype(str)
df.loc[df["month"]=="NaT","month"]=None
df["product"]=df["product"].str.replace(r'\s+',' ',regex=True).str.strip()
# normalize province casing so Shopee UPPER == TikTok Title
df["province"]=df["province"].astype(str).str.upper().str.strip()
df["province"]=df["province"].replace({"NAN":"(unknown)","":"(unknown)","NONE":"(unknown)"})

print("TOTAL line items:", len(df))
print("\nraw status samples per platform:")
for p in df.platform.unique():
    print(" ",p, df[df.platform==p]["raw_status"].value_counts().head(4).to_dict())

# ---- monthly platform metrics (valid orders only for GMV/units)
valid=df[df.status=="Valid"]
m_plat=valid.groupby(["month","platform"]).agg(
    orders=("order_id","nunique"), units=("qty","sum"), gmv=("revenue","sum")).reset_index()
m_plat["aov"]=m_plat["gmv"]/m_plat["orders"]

# ---- status mix per platform (PER ORDER ID, not per line item)
# collapse each order to ONE status: Valid if any line valid, else Returned, else Cancelled
def order_status(g):
    if (g=="Valid").any(): return "Valid"
    if (g=="Returned").any(): return "Returned"
    return "Cancelled"
ord_status=df.groupby(["platform","order_id"])["status"].apply(order_status).reset_index()
lines_by=df.groupby(["platform","status"]).size().reset_index(name="lines")
orders_by=ord_status.groupby(["platform","status"]).size().reset_index(name="orders")
status_mix=orders_by.merge(lines_by,on=["platform","status"],how="left").fillna({"lines":0})
status_mix["lines"]=status_mix["lines"].astype(int)
# explicit per-order cancellation/return rate per platform
cancel_rate={}
for p in ord_status.platform.unique():
    s=ord_status[ord_status.platform==p]
    tot=len(s); canc=s.status.isin(["Cancelled","Returned"]).sum()
    cancel_rate[p]=dict(total_orders=int(tot),cancelled_returned_orders=int(canc),
                        rate_per_order=round(100*canc/tot,1) if tot else 0)

# ---- cancellation rate per platform/month
cm=df.groupby(["month","platform","status"])["order_id"].nunique().reset_index()
cancel=cm.pivot_table(index=["month","platform"],columns="status",values="order_id",fill_value=0).reset_index()

# ---- top products (valid, by units & revenue) overall
top_prod=valid.groupby("product").agg(units=("qty","sum"),revenue=("revenue","sum"),
    orders=("order_id","nunique")).reset_index().sort_values("revenue",ascending=False)

# ---- top SKUs
top_sku=valid.groupby("sku").agg(units=("qty","sum"),revenue=("revenue","sum")).reset_index().sort_values("revenue",ascending=False)

# ---- geography (valid)
geo=valid.groupby("province").agg(orders=("order_id","nunique"),revenue=("revenue","sum"),
    units=("qty","sum")).reset_index().sort_values("revenue",ascending=False)

out=dict(
    monthly_platform=m_plat.to_dict("records"),
    status_mix=status_mix.to_dict("records"),
    cancel_rate=cancel_rate,
    cancel=cancel.to_dict("records"),
    top_products=top_prod.head(25).to_dict("records"),
    top_skus=top_sku.head(25).to_dict("records"),
    geography=geo.head(20).to_dict("records"),
    totals=dict(line_items=len(df), valid_orders=int(valid["order_id"].nunique()),
                gmv=float(valid["revenue"].sum()), units=float(valid["qty"].sum())),
)
with open(f"{OUT}/orders_aggregates.json","w") as fp:
    json.dump(out, fp, indent=2, default=str)
df.to_parquet(f"{OUT}/orders_all.parquet") if False else None

def rp(x): return f"{x:,.0f}"
print("\n=== CANCEL/RETURN RATE (PER ORDER ID) ===")
for p,v in cancel_rate.items():
    print(f"  {p}: {v['cancelled_returned_orders']}/{v['total_orders']} orders = {v['rate_per_order']}%")
print("\n=== MONTHLY GMV / UNITS / ORDERS (valid) ===")
for p in ["Shopee","TikTok","Lazada"]:
    print(f"\n{p}:")
    sub=m_plat[m_plat.platform==p].sort_values("month")
    for _,r in sub.iterrows():
        print(f"  {r['month']}: orders {int(r['orders']):>5}  units {int(r['units']):>6}  GMV {rp(r['gmv']):>14}  AOV {rp(r['aov'])}")

print("\n=== STATUS MIX (orders) ===")
print(status_mix.to_string(index=False))

print("\n=== TOP 12 PRODUCTS (by GMV, valid) ===")
for _,r in top_prod.head(12).iterrows():
    print(f"  {rp(r['revenue']):>13}  u{int(r['units']):>5}  {r['product'][:60]}")

print("\n=== TOP 12 PROVINCES (by GMV) ===")
for _,r in geo.head(12).iterrows():
    print(f"  {rp(r['revenue']):>13}  ord{int(r['orders']):>5}  {r['province']}")
print("\nwrote orders_aggregates.json")
