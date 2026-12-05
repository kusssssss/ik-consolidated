"""
IK (Istana Kancing) marketplace income/fee consolidation engine.
Extracts authoritative period totals from each platform's settlement report,
plus a reconcilable monthly series from per-order detail sheets.
All currency = IDR.
"""
import pandas as pd, glob, os, re, json, warnings
warnings.filterwarnings('ignore')

ROOT = "/Users/kustandykwek/Downloads/IK Dashboard Data"
OUT  = "/Users/kustandykwek/CLAUDE CODE/ik-consolidated"

def num(x):
    if x is None: return 0.0
    if isinstance(x,(int,float)):
        return 0.0 if pd.isna(x) else float(x)
    s = str(x).strip().replace(',','')
    if s in ('','nan','None','-'): return 0.0
    try: return float(s)
    except: return 0.0

def monthkey(dt):
    if pd.isna(dt): return None
    return f"{dt.year}-{dt.month:02d}"

# ---------------------------------------------------------------- SHOPEE
def parse_shopee_summary(path):
    """Authoritative totals from the 'Summary' (Laporan Penghasilan) sheet."""
    df = pd.read_excel(path, sheet_name="Summary", header=None, engine='openpyxl')
    A = df[0].astype(str); B = df[1].astype(str); C = df[2]; D = df[3]
    def by_A(label):
        m = A.str.strip().str.startswith(label)
        return num(D[m].iloc[0]) if m.any() else 0.0
    def by_B(label):
        m = B.str.strip().str.startswith(label)
        return num(C[m].iloc[0]) if m.any() else 0.0
    # period
    frm = df[df[0].astype(str).str.strip()=="Dari"][1]
    to  = df[df[0].astype(str).str.strip()=="ke"][1]
    return {
        "revenue_total":      by_A("1. Total Pendapatan"),
        "subtotal_orders":    by_A("Subtotal Pesanan"),
        "voucher_subsidy":    by_A("Voucher & Subsidi Shopee"),
        "expense_total":      by_A("2. Total Pengeluaran"),
        "shipping_net":       by_A("Total Biaya Pengiriman"),
        "admin_service_total":by_A("Biaya Admin & Layanan"),
        "fee_commission_ams": by_B("Biaya Komisi AMS"),
        "fee_administration": by_B("Biaya Administrasi"),
        "fee_service":        by_B("Biaya Layanan"),
        "fee_order_process":  by_B("Biaya Proses Pesanan"),
        "fee_transaction":    by_B("Biaya Transaksi"),
        "net_payout":         by_A("3. Total yang Dilepas"),
        "period_from":        str(frm.iloc[0]) if len(frm) else "",
        "period_to":          str(to.iloc[0]) if len(to) else "",
    }

def parse_shopee_detail(path):
    """Per-order rows from the 'Income' sheet (header row idx 5) -> monthly."""
    df = pd.read_excel(path, sheet_name="Income", header=5, engine='openpyxl')
    df = df[df["No. Pesanan"].notna() & (df["No. Pesanan"].astype(str).str.strip()!="")]
    df["m"] = pd.to_datetime(df["Tanggal Dana Dilepaskan"], errors='coerce').apply(monthkey)
    fee_cols = ["Biaya Komisi AMS","Biaya Administrasi","Biaya Layanan",
                "Biaya Proses Pesanan","Biaya Transaksi"]
    for c in fee_cols+["Total Penghasilan","Harga Asli Produk"]:
        if c in df: df[c]=df[c].apply(num)
        else: df[c]=0.0
    g = df.groupby("m").agg(
        orders=("No. Pesanan","nunique"),
        net_payout=("Total Penghasilan","sum"),
        gross_product=("Harga Asli Produk","sum"),
        fee_commission=("Biaya Komisi AMS","sum"),
        fee_admin=("Biaya Administrasi","sum"),
        fee_service=("Biaya Layanan","sum"),
        fee_process=("Biaya Proses Pesanan","sum"),
        fee_transaction=("Biaya Transaksi","sum"),
    ).reset_index()
    return g

# ---------------------------------------------------------------- LAZADA
def parse_lazada(paths):
    frames=[]
    for p in paths:
        d = pd.read_excel(p, sheet_name="Income Overview", engine='openpyxl')
        frames.append(d)
    df = pd.concat(frames, ignore_index=True)
    df.columns=[str(c).strip() for c in df.columns]
    df["fee"]=df["Nama Biaya"].astype(str).str.strip()
    df["amt"]=df["Jumlah (Termasuk Pajak)"].apply(num)
    df["dt"]=pd.to_datetime(df["Tanggal Transaksi"].astype(str).str.strip(),
                            format='%d %b %Y', errors='coerce')
    df["m"]=df["dt"].apply(monthkey)
    # dedupe across overlapping files
    key=["Nomor Laporan","Nomor Pesanan","fee","amt","Tanggal Transaksi"]
    have=[k for k in key if k in df.columns]
    df=df.drop_duplicates(subset=have)
    return df

# ---------------------------------------------------------------- TIKTOK
def parse_tiktok_laporan(path):
    df = pd.read_excel(path, sheet_name="Laporan", header=None, engine='openpyxl')
    # label = rightmost non-null among cols 1..4 ; value col 5
    labels = df.apply(lambda r: next((str(r[i]).strip() for i in [4,3,2,1]
                       if pd.notna(r[i]) and str(r[i]).strip()!=''), None), axis=1)
    val = df[5]
    def get(lbl):
        m = labels==lbl
        return num(val[m].iloc[0]) if m.any() else 0.0
    period = get("Periode")
    pr = df[labels=="Periode"][5]
    return {
        "period": str(pr.iloc[0]) if len(pr) else "",
        "settlement":         get("Jumlah penyelesaian pembayaran"),
        "revenue_total":      get("Total Pendapatan"),
        "subtotal_after_disc":get("Subtotal setelah diskon penjual"),
        "seller_discount":    get("Diskon penjual"),
        "refund_subtotal":    get("Subtotal pengembalian dana setelah diskon penjual"),
        "fee_total":          get("Total Biaya"),
        "fee_commission_platform": get("Biaya komisi platform"),
        "fee_commission_dynamic":  get("Komisi dinamis"),
        "fee_exclusive_access":    get("Biaya akses keuntungan eksklusif"),
        "fee_order_process":       get("Biaya pemrosesan pesanan"),
        "fee_affiliate":           get("Komisi Afiliasi"),
        "fee_affiliate_ads":       get("Komisi Iklan Toko afiliasi"),
        "fee_gmv_max":             get("Biaya iklan GMV Max"),
        "shipping_self":           get("Ongkir"),
        "adjustment":              get("Penyesuaian"),
    }

def parse_tiktok_detail(path):
    df = pd.read_excel(path, sheet_name="Detail pesanan", header=0, engine='openpyxl')
    df = df[df["ID Pesanan/Penyesuaian"].notna()]
    df["m"]=pd.to_datetime(df["Waktu pemesanan"], errors='coerce').apply(monthkey)
    for c in ["Jumlah penyelesaian pembayaran","Total Pendapatan","Total Biaya"]:
        df[c]=df[c].apply(num)
    g=df.groupby("m").agg(
        orders=("ID Pesanan/Penyesuaian","nunique"),
        net_payout=("Jumlah penyelesaian pembayaran","sum"),
        revenue=("Total Pendapatan","sum"),
        fee_total=("Total Biaya","sum"),
    ).reset_index()
    return g

# ================================================================ RUN
results={"shopee_summary":{}, "lazada_monthly":{}, "tiktok_blocks":[],
         "monthly_trend":{}, "shopee_detail_monthly":{}, "tiktok_detail_monthly":{}}

# --- Shopee summaries
shopee_files = {
  "IK1 (Jan-Apr)": f"{ROOT}/Shopee/IK1/2026/Income/JAN-APR26 Shopee IK1 Income.xlsx",
  "IK2 Jan": f"{ROOT}/Shopee/IK2/2026/Income/JAN26 Shopee IK2 Income.xlsx",
  "IK2 Feb": f"{ROOT}/Shopee/IK2/2026/Income/FEB26 Shopee IK2 Income.xlsx",
  "IK2 Mar": f"{ROOT}/Shopee/IK2/2026/Income/MAR26 Shopee IK2 Income.xlsx",
  "IK2 Apr": f"{ROOT}/Shopee/IK2/2026/Income/APR26 Shopee IK2 Income.xlsx",
  "IK2 May": f"{ROOT}/Shopee/IK2/2026/Income/MAY26 Shopee IK2 Income.xlsx",
}
for label,path in shopee_files.items():
    results["shopee_summary"][label]=parse_shopee_summary(path)

# --- Shopee detail monthly (IK1 combined split + IK2 each)
det=[]
for label,path in shopee_files.items():
    g=parse_shopee_detail(path); g["src"]=label
    det.append(g)
shopee_det=pd.concat(det, ignore_index=True)
shopee_month=shopee_det.groupby("m").agg(
    orders=("orders","sum"), net_payout=("net_payout","sum"),
    gross_product=("gross_product","sum"),
    fee_commission=("fee_commission","sum"), fee_admin=("fee_admin","sum"),
    fee_service=("fee_service","sum"), fee_process=("fee_process","sum"),
    fee_transaction=("fee_transaction","sum")).reset_index().sort_values("m")
results["shopee_detail_monthly"]=shopee_month.to_dict("records")

# --- Lazada
laz=parse_lazada([f"{ROOT}/Lazada/2026/Income/JAN-APR26 Lazada Income.xlsx",
                  f"{ROOT}/Lazada/2026/Income/MAY26 Lazada Income.xlsx"])
piv=laz.pivot_table(index="m", columns="fee", values="amt", aggfunc="sum", fill_value=0)
piv["net_payout"]=piv.sum(axis=1)
results["lazada_monthly"]=piv.reset_index().to_dict("records")

# --- TikTok
for p in [f"{ROOT}/TikTok/2026/Income/JAN-MAR26 TikTokped Income.xlsx",
          f"{ROOT}/TikTok/2026/Income/APR-MAY26 TikTokped Income.xlsx"]:
    results["tiktok_blocks"].append(parse_tiktok_laporan(p))
tt=[]
for p in [f"{ROOT}/TikTok/2026/Income/JAN-MAR26 TikTokped Income.xlsx",
          f"{ROOT}/TikTok/2026/Income/APR-MAY26 TikTokped Income.xlsx"]:
    tt.append(parse_tiktok_detail(p))
tt_det=pd.concat(tt, ignore_index=True)
tt_month=tt_det.groupby("m").agg(orders=("orders","sum"),
    net_payout=("net_payout","sum"), revenue=("revenue","sum"),
    fee_total=("fee_total","sum")).reset_index().sort_values("m")
results["tiktok_detail_monthly"]=tt_month.to_dict("records")

# ---- TAKE-RATE MODEL: fees measured vs GROSS SALES (GMV), split core (mandatory) vs opt-in programs
# Shopee program = Biaya Layanan (opt-in XTRA: Gratis Ongkir XTRA + Promo XTRA). Core = the rest.
# TikTok program = exclusive-access + affiliate(+ads) + shipping. Core = platform + dynamic commission + processing.
# Lazada program = Free Shipping Max + LazKoin promo/discount + sponsored affiliate. Core = commission + transaction + processing.
def _pct(a,b): return round(100*a/b,1) if b else 0
S=results["shopee_summary"]; T=results["tiktok_blocks"]; Lz=results["lazada_monthly"]
sh_gmv=sum(v["subtotal_orders"] for v in S.values())
sh_core=sum(abs(v["fee_commission_ams"])+abs(v["fee_administration"])+abs(v["fee_order_process"])+abs(v["fee_transaction"])+abs(v["shipping_net"]) for v in S.values())
sh_prog=sum(abs(v["fee_service"]) for v in S.values()); sh_pay=sum(v["net_payout"] for v in S.values())
tt_gmv=sum(b["subtotal_after_disc"] for b in T)
tt_core=sum(abs(b["fee_commission_platform"])+abs(b["fee_commission_dynamic"])+abs(b["fee_order_process"]) for b in T)
tt_prog=sum(abs(b["fee_exclusive_access"])+abs(b["fee_affiliate"])+abs(b["fee_affiliate_ads"])+abs(b.get("fee_gmv_max",0))+abs(b["shipping_self"]) for b in T)
tt_pay=sum(b["settlement"] for b in T)
lz_gmv=sum(r.get("Omset Penjualan",0) for r in Lz)
lz_core=sum(abs(r.get("Komisi",0))+abs(r.get("Biaya Transaksi",0))+abs(r.get("Order Processing Fee",0)) for r in Lz)
lz_prog=sum(abs(r.get("Biaya Free Shipping Max",0))+abs(r.get("Biaya Promosi Diskon LazKoin",0))+abs(r.get("Biaya Afiliasi Bersponsor",0))+abs(r.get("Diskon LazKoin",0)) for r in Lz)
lz_pay=sum(r["net_payout"] for r in Lz)
tm={}
for nm,gmv,core,prog,pay in [("Shopee",sh_gmv,sh_core,sh_prog,sh_pay),("TikTok",tt_gmv,tt_core,tt_prog,tt_pay),("Lazada",lz_gmv,lz_core,lz_prog,lz_pay)]:
    tm[nm]=dict(gross_sales=round(gmv),core_fees=round(core),program_fees=round(prog),total_fees=round(core+prog),
        net_payout=round(pay),core_take=_pct(core,gmv),program_take=_pct(prog,gmv),allin_take=_pct(core+prog,gmv))
G=sh_gmv+tt_gmv+lz_gmv; C=sh_core+tt_core+lz_core; P=sh_prog+tt_prog+lz_prog
tm["TOTAL"]=dict(gross_sales=round(G),core_fees=round(C),program_fees=round(P),total_fees=round(C+P),
    net_payout=round(sh_pay+tt_pay+lz_pay),core_take=_pct(C,G),program_take=_pct(P,G),allin_take=_pct(C+P,G))
results["take_model"]=tm

with open(f"{OUT}/income_aggregates.json","w") as f:
    json.dump(results, f, indent=2, default=str)

# ---- print human summary
def rp(x): return f"{x:,.0f}"
print("="*70)
print("SHOPEE — authoritative settlement totals (IDR)")
print(f"{'store/period':<16}{'Revenue':>14}{'Net Fees':>14}{'Payout':>14}{'Take%':>7}")
for k,v in results["shopee_summary"].items():
    rev=v["revenue_total"]; pay=v["net_payout"]; fee=rev-pay
    tr=100*fee/rev if rev else 0
    print(f"{k:<16}{rp(rev):>14}{rp(fee):>14}{rp(pay):>14}{tr:>6.1f}%")

print("\nTIKTOK — settlement blocks (IDR)")
for v in results["tiktok_blocks"]:
    rev=v["revenue_total"]; pay=v["settlement"]; fee=rev-pay
    tr=100*fee/rev if rev else 0
    print(f"  {v['period']}: Rev {rp(rev)}  Fees {rp(fee)}  Payout {rp(pay)}  Take {tr:.1f}%")

print("\nLAZADA — monthly (IDR)")
oms = "Omset Penjualan"
for r in results["lazada_monthly"]:
    rev=r.get(oms,0); pay=r["net_payout"]; fee=rev-pay
    tr=100*fee/rev if rev else 0
    print(f"  {r['m']}: Rev {rp(rev)}  Fees {rp(fee)}  Payout {rp(pay)}  Take {tr:.1f}%")

print("\nSHOPEE detail-derived monthly net payout (reconcile):")
for r in results["shopee_detail_monthly"]:
    print(f"  {r['m']}: orders {int(r['orders'])}  payout {rp(r['net_payout'])}")
print("\nTIKTOK detail-derived monthly:")
for r in results["tiktok_detail_monthly"]:
    print(f"  {r['m']}: orders {int(r['orders'])}  payout {rp(r['net_payout'])}  rev {rp(r['revenue'])}")
print("\nwrote", f"{OUT}/income_aggregates.json")
