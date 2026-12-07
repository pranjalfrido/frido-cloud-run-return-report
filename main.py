import sys
sys.stdout.reconfigure(encoding='utf-8')

import os, json, base64, requests, io
from datetime import date, timedelta
from premailer import transform
from google.cloud import bigquery
from google.oauth2 import service_account
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.cell import WriteOnlyCell

# ── Credentials ───────────────────────────────────────────────────────────────
def _load_bq_client():
    creds_b64 = os.environ.get('GCP_CREDENTIALS_B64')
    if creds_b64:
        sa_info = json.loads(base64.b64decode(creds_b64).decode('utf-8'))
    else:
        sa_path = os.path.join(os.path.dirname(__file__), '..', 'sa_key.json')
        with open(sa_path) as f:
            sa_info = json.load(f)
    creds = service_account.Credentials.from_service_account_info(
        sa_info, scopes=['https://www.googleapis.com/auth/cloud-platform']
    )
    return bigquery.Client(credentials=creds, project=sa_info['project_id'])

client = _load_bq_client()

TENANT_ID     = os.environ['OTP_FRIDO_TENANT_ID']
CLIENT_ID     = os.environ['OTP_FRIDO_CLIENT_ID']
CLIENT_SECRET = os.environ['OTP_FRIDO_CLIENT_SECRET']
FROM_EMAIL    = os.environ.get('FROM_EMAIL', 'reports@myfrido.com')
TO_EMAILS     = ['pranjal.t@myfrido.com']

# ── Date window: 15-day lag, 30-day window (matches product report logic) ─────
today      = date.today()
end_date   = today - timedelta(days=15)         # cutoff: 15 days ago
start_date = end_date - timedelta(days=30)      # 30-day window before cutoff
date_label = f"{start_date.strftime('%d %b %Y')} – {end_date.strftime('%d %b %Y')}"

# ── Helpers ───────────────────────────────────────────────────────────────────
def q(sql):
    return list(client.query(sql).result())

def _safe(val, default=0):
    return val if val is not None else default

def pct(val):
    if val is None: return '—'
    return f"{val}%"

def fmt_units(val):
    if val is None: return '—'
    return f'{int(val):,}'

def lakh(val):
    if val is None: return '—'
    if val >= 10000000: return f'₹{val/10000000:.2f} Cr'
    if val >= 100000:   return f'₹{val/100000:.1f}L'
    if val >= 1000:     return f'₹{val/1000:.0f}k'
    return f'₹{int(val):,}'

def fmt_asp(val):
    if val is None: return '—'
    return f'₹{int(val):,}'

TS  = 'style="background:#1F3864;color:#fff;font-weight:bold;padding:4px 7px;border:1px solid #1F3864;text-align:center;white-space:nowrap;"'
TSL = 'style="background:#1F3864;color:#fff;font-weight:bold;padding:4px 7px;border:1px solid #1F3864;text-align:left;white-space:nowrap;"'

def td_name(val):
    return f'<td class="name">{val}</td>'

def td(val, red_if=None, suffix=''):
    if val is None: return '<td>—</td>'
    s = f"{val}{suffix}"
    if red_if and red_if(val):
        return f'<td style="color:#c00000;font-weight:bold;">{s}</td>'
    return f'<td>{s}</td>'

# ── All-channel filter ────────────────────────────────────────────────────────
D2C_FILTER = f"""
    OrderId NOT LIKE '%_EX%'
    AND DATE(OrderDate) >= '{start_date}'
    AND DATE(OrderDate) <= '{end_date}'
"""

# ── Query 1: Overall KPIs ─────────────────────────────────────────────────────
print("Fetching overall KPIs...")
kpi_rows = q(f"""
SELECT
  SUM(SellingPrice_Inc_GST) AS gross_rev,
  SUM(ItemQty) AS gross_units,
  COUNT(DISTINCT OrderId) AS orders,
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) AS cancel_rev,
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) AS rto_rev,
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0)) AS cir_rev,
  SUM(IF(Order_Status = 'Exchange', SellingPrice_Inc_GST, 0)) AS exch_rev,
  SUM(IF(Order_Status = 'Cancelled', ItemQty, 0)) AS cancel_units,
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), ItemQty, 0)) AS rto_units,
  SUM(IF(Order_Status = 'CIR', ItemQty, 0)) AS cir_units,
  SUM(IF(Order_Status = 'Exchange', ItemQty, 0)) AS exch_units,
  SUM(IF((Order_Status IS NULL OR Order_Status NOT IN ('Cancelled','CIR','RTO','Return','Credit Note')), SellingPrice_Inc_GST, 0)) AS net_rev,
  SUM(IF((Order_Status IS NULL OR Order_Status NOT IN ('Cancelled','CIR','RTO','Return','Credit Note')), ItemQty, 0)) AS net_units
FROM `frido-429506.production.fact_all_platform_sales_report`
WHERE {D2C_FILTER}
""")

kpi = kpi_rows[0] if kpi_rows else None
no_data = not kpi or _safe(kpi.gross_rev) == 0

if not no_data:
    gross_rev    = _safe(kpi.gross_rev)
    gross_units  = _safe(kpi.gross_units)
    orders       = _safe(kpi.orders)
    cancel_rev   = _safe(kpi.cancel_rev)
    rto_rev      = _safe(kpi.rto_rev)
    cir_rev      = _safe(kpi.cir_rev)
    exch_rev     = _safe(kpi.exch_rev)
    cancel_units = _safe(kpi.cancel_units)
    rto_units    = _safe(kpi.rto_units)
    cir_units    = _safe(kpi.cir_units)
    exch_units   = _safe(kpi.exch_units)
    net_rev      = _safe(kpi.net_rev)
    net_units    = _safe(kpi.net_units)
    total_leakage     = cancel_rev + rto_rev + cir_rev
    cancel_pct        = round(cancel_rev / gross_rev * 100, 1)
    rto_pct           = round(rto_rev    / gross_rev * 100, 1)
    cir_pct           = round(cir_rev    / gross_rev * 100, 1)
    exch_pct          = round(exch_rev   / gross_rev * 100, 1)
    total_return_pct  = round(total_leakage / gross_rev * 100, 1)
    retained_pct      = round((gross_rev - total_leakage) / gross_rev * 100, 1)
    asp               = round(gross_rev / gross_units, 0) if gross_units else None
    ret_threshold     = round(total_return_pct * 1.5, 1)
else:
    gross_rev = gross_units = orders = cancel_rev = rto_rev = cir_rev = exch_rev = 0
    cancel_units = rto_units = cir_units = exch_units = net_rev = net_units = 0
    total_leakage = cancel_pct = rto_pct = cir_pct = exch_pct = total_return_pct = retained_pct = None
    asp = None
    ret_threshold = 15

# ── Query 2: Monthly trend — last 6 months ────────────────────────────────────
print("Fetching monthly trend...")
monthly_rows = q(f"""
SELECT
  FORMAT_DATE('%b %Y', DATE_TRUNC(DATE(OrderDate), MONTH)) AS month_label,
  DATE_TRUNC(DATE(OrderDate), MONTH) AS month_start,
  SUM(SellingPrice_Inc_GST) AS gross_rev,
  SUM(ItemQty) AS gross_units,
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) AS cancel_rev,
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) AS rto_rev,
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0)) AS cir_rev,
  SUM(IF(Order_Status = 'Exchange', SellingPrice_Inc_GST, 0)) AS exch_rev
FROM `frido-429506.production.fact_all_platform_sales_report`
WHERE OrderId NOT LIKE '%_EX%'
  AND DATE(OrderDate) >= DATE_TRUNC(DATE_SUB(DATE('{end_date}'), INTERVAL 5 MONTH), MONTH)
  AND DATE(OrderDate) <= DATE('{end_date}')
GROUP BY 1, 2
ORDER BY 2
""")

# ── Query 3: Channel-wise returns ─────────────────────────────────────────────
print("Fetching channel-wise returns...")
channel_rows = q(f"""
SELECT
  Channel AS channel,
  STRING_AGG(DISTINCT SubChannel ORDER BY SubChannel) AS sub_channels,
  SUM(SellingPrice_Inc_GST) AS gross_rev,
  SUM(ItemQty) AS gross_units,
  COUNT(DISTINCT OrderId) AS orders,
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) AS cancel_rev,
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) AS rto_rev,
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0)) AS cir_rev,
  SUM(IF(Order_Status = 'Exchange', SellingPrice_Inc_GST, 0)) AS exch_rev
FROM `frido-429506.production.fact_all_platform_sales_report`
WHERE {D2C_FILTER}
  AND Channel != 'International'
GROUP BY 1
ORDER BY gross_rev DESC
""")

# ── Query 4: Category-wise returns ───────────────────────────────────────────
print("Fetching category-wise returns...")
category_rows = q(f"""
SELECT
  CASE
    WHEN COALESCE(Category, 'Others') IN ('Covers', 'Frido', 'Spare Parts') THEN 'Others'
    ELSE COALESCE(Category, 'Others')
  END AS category,
  SUM(SellingPrice_Inc_GST) AS gross_rev,
  SUM(ItemQty) AS gross_units,
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) AS cancel_rev,
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) AS rto_rev,
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0)) AS cir_rev,
  SUM(IF(Order_Status = 'Exchange', SellingPrice_Inc_GST, 0)) AS exch_rev
FROM `frido-429506.production.fact_all_platform_sales_report`
WHERE {D2C_FILTER}
GROUP BY 1
ORDER BY gross_rev DESC
""")

# ── Query 5: Top 20 products by return ₹ ─────────────────────────────────────
print("Fetching top 20 products by return...")
top20_return_rows = q(f"""
SELECT
  COALESCE(SubCategory, masterskucode) AS product,
  COALESCE(Category, 'Others') AS category,
  SUM(SellingPrice_Inc_GST) AS gross_rev,
  SUM(ItemQty) AS gross_units,
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) AS cancel_rev,
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) AS rto_rev,
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0)) AS cir_rev,
  SUM(IF(Order_Status = 'Exchange', SellingPrice_Inc_GST, 0)) AS exch_rev
FROM `frido-429506.production.fact_all_platform_sales_report`
WHERE {D2C_FILTER}
  AND masterskucode IS NOT NULL AND TRIM(masterskucode) != ''
GROUP BY 1, 2
HAVING gross_units >= 3
ORDER BY (
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) +
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) +
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0))
) DESC
LIMIT 20
""")

# ── Query 6: Top leakage products — by ₹ lost (min 20 units) ─────────────────
print("Fetching top leakage products...")
leakage_product_rows = q(f"""
SELECT
  COALESCE(SubCategory, masterskucode) AS product,
  COALESCE(Category, 'Others') AS category,
  SUM(SellingPrice_Inc_GST) AS gross_rev,
  SUM(ItemQty) AS gross_units,
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) AS cancel_rev,
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) AS rto_rev,
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0)) AS cir_rev,
  SUM(IF(Order_Status = 'Exchange', SellingPrice_Inc_GST, 0)) AS exch_rev,
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) +
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) +
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0)) AS total_lost
FROM `frido-429506.production.fact_all_platform_sales_report`
WHERE {D2C_FILTER}
  AND masterskucode IS NOT NULL AND TRIM(masterskucode) != ''
GROUP BY 1, 2
HAVING gross_units >= 20
ORDER BY total_lost DESC
LIMIT 15
""")

# ── Query 7: Category-wise all products ──────────────────────────────────────
print("Fetching all products by category...")
all_products_by_cat = q(f"""
SELECT
  CASE
    WHEN COALESCE(Category, 'Others') IN ('Covers', 'Frido', 'Spare Parts') THEN 'Others'
    ELSE COALESCE(Category, 'Others')
  END AS category,
  COALESCE(SubCategory, masterskucode) AS product,
  SUM(SellingPrice_Inc_GST) AS gross_rev,
  SUM(ItemQty) AS gross_units,
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) AS cancel_rev,
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) AS rto_rev,
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0)) AS cir_rev,
  SUM(IF(Order_Status = 'Exchange', SellingPrice_Inc_GST, 0)) AS exch_rev
FROM `frido-429506.production.fact_all_platform_sales_report`
WHERE {D2C_FILTER}
  AND masterskucode IS NOT NULL AND TRIM(masterskucode) != ''
GROUP BY 1, 2
HAVING gross_units >= 1
ORDER BY 1, (
  SUM(IF(Order_Status = 'Cancelled', SellingPrice_Inc_GST, 0)) +
  SUM(IF(Order_Status IN ('RTO','Return','Credit Note'), SellingPrice_Inc_GST, 0)) +
  SUM(IF(Order_Status = 'CIR', SellingPrice_Inc_GST, 0))
) DESC
""")

# ── Query 8: Raw return orders for Excel ─────────────────────────────────────
print("Fetching raw return data for Excel...")
raw_query = client.query(f"""
SELECT
  OrderId, OrderDate, Dispatch_Date, Delivered_Date, Cancelled_At,
  Channel, SubChannel, payment_type, State, City, Pincode,
  masterskucode, SubCategory, Category, ItemQty,
  SellingPrice_Inc_GST, SellingPrice_Exc_GST,
  Order_Status, OrderTrackingStatus,
  Customer_Return_Reason, Customer_Sub_Reason
FROM `frido-429506.production.fact_all_platform_sales_report`
WHERE {D2C_FILTER}
  AND Order_Status IN ('Cancelled','RTO','Return','CIR','Exchange','Credit Note')
ORDER BY OrderDate DESC, OrderId
""")
print("Raw return query dispatched. Building HTML...")

# ── HTML row builders ─────────────────────────────────────────────────────────
def bld_pct(val, avg):
    if val is None: return '<td>—</td>'
    s = f'{val}%'
    return f'<td style="color:#c00000;font-weight:bold;">{s}</td>' if (avg and val > avg * 1.2) else f'<td>{s}</td>'

def build_monthly_html():
    if not monthly_rows:
        return ''
    rows = ''
    tot_g = tot_u = tot_c = tot_rt = tot_ci = tot_ex = 0
    for r in monthly_rows:
        g  = float(r.gross_rev or 0); u  = int(r.gross_units or 0)
        c  = float(r.cancel_rev or 0); rt = float(r.rto_rev or 0)
        ci = float(r.cir_rev or 0);    ex = float(r.exch_rev or 0)
        leakage   = c + rt + ci
        can_p  = round(c  / g * 100, 1) if g else None
        rto_p  = round(rt / g * 100, 1) if g else None
        cir_p  = round(ci / g * 100, 1) if g else None
        exch_p = round(ex / g * 100, 1) if g else None
        tot_ret_p = round(leakage / g * 100, 1) if g else None
        retained  = g - leakage
        ret_pct   = round(retained / g * 100, 1) if g else None
        rows += f"""<tr>
          {td_name(r.month_label)}
          <td>{lakh(g)}</td><td>{fmt_units(u)}</td>
          <td style="font-weight:bold;">{lakh(leakage)}</td>
          <td>{pct(tot_ret_p)}</td>
          <td>{lakh(retained)}</td><td>{pct(ret_pct)}</td>
        </tr>"""
        tot_g += g; tot_u += u; tot_c += c; tot_rt += rt; tot_ci += ci; tot_ex += ex
    t_leakage  = tot_c + tot_rt + tot_ci
    t_retained = tot_g - t_leakage
    t_leak_p   = round(t_leakage  / tot_g * 100, 1) if tot_g else None
    t_ret_p    = round(t_retained / tot_g * 100, 1) if tot_g else None
    rows += f"""<tr>
      <td {TSL}>Total</td>
      <td {TS}>{lakh(tot_g)}</td><td {TS}>{fmt_units(int(tot_u))}</td>
      <td {TS}>{lakh(t_leakage)}</td>
      <td {TS}>{pct(t_leak_p)}</td>
      <td {TS}>{lakh(t_retained)}</td><td {TS}>{pct(t_ret_p)}</td>
    </tr>"""
    return f"""
  <div class="section">
    <div class="section-title">Monthly Trend — Last 6 Months</div>
    <div class="tbl-wrap"><table class="dtbl">
      <tr>
        <th class="left">Month</th>
        <th>Gross Rev</th><th>Units</th>
        <th>Tot Ret. &#8377;</th><th>Tot Ret. %</th>
        <th>Retained</th><th>Retained %</th>
      </tr>
      {rows}
    </table></div>
  </div>"""

def build_channel_html():
    if not channel_rows:
        return ''
    rows = ''
    tot_g = tot_u = tot_o = tot_c = tot_rt = tot_ci = tot_ex = 0
    data = []
    for r in channel_rows:
        g  = _safe(r.gross_rev); u  = _safe(r.gross_units); o = _safe(r.orders)
        c  = _safe(r.cancel_rev); rt = _safe(r.rto_rev)
        ci = _safe(r.cir_rev);    ex = _safe(r.exch_rev)
        leakage = c + rt + ci
        can_p   = round(c  / g * 100, 1) if g else None
        rto_p   = round(rt / g * 100, 1) if g else None
        cir_p   = round(ci / g * 100, 1) if g else None
        exch_p  = round(ex / g * 100, 1) if g else None
        loss_p  = round(leakage / g * 100, 1) if g else None
        ret_p   = round((g - leakage) / g * 100, 1) if g else None
        data.append((r.channel, g, u, o, leakage, loss_p, g - leakage, ret_p))
        tot_g += g; tot_u += u; tot_o += o; tot_c += c; tot_rt += rt; tot_ci += ci; tot_ex += ex
    t_leakage = tot_c + tot_rt + tot_ci
    for (ch, g, u, o, leakage, loss_p, retained, ret_p) in data:
        rows += f"""<tr>
          {td_name(ch)}
          <td>{lakh(g)}</td><td>{fmt_units(int(u))}</td><td>{fmt_units(int(o))}</td>
          <td style="font-weight:bold;">{lakh(leakage)}</td>
          <td>{pct(loss_p)}</td>
          <td>{lakh(retained)}</td><td>{pct(ret_p)}</td>
        </tr>"""
    t_leak_p = round(t_leakage / tot_g * 100, 1) if tot_g else None
    t_ret_p  = round((tot_g - t_leakage) / tot_g * 100, 1) if tot_g else None
    rows += f"""<tr>
      <td {TSL}>Total</td>
      <td {TS}>{lakh(tot_g)}</td><td {TS}>{fmt_units(int(tot_u))}</td><td {TS}>{fmt_units(int(tot_o))}</td>
      <td {TS}>{lakh(t_leakage)}</td><td {TS}>{pct(t_leak_p)}</td>
      <td {TS}>{lakh(tot_g - t_leakage)}</td><td {TS}>{pct(t_ret_p)}</td>
    </tr>"""
    return f"""
  <div class="section">
    <div class="section-title">Channel-wise Returns Analysis</div>
    <div class="tbl-wrap"><table class="dtbl">
      <tr>
        <th class="left">Channel</th>
        <th>Gross Rev</th><th>Units</th><th>Orders</th>
        <th>Tot Ret. &#8377;</th><th>Tot Ret. %</th>
        <th>Retained</th><th>Retained %</th>
      </tr>
      {rows}
    </table></div>
  </div>"""

def build_category_html():
    if not category_rows:
        return ''
    rows = ''
    tot_g = tot_u = tot_c = tot_rt = tot_ci = tot_ex = 0
    data = []
    for r in category_rows:
        g  = _safe(r.gross_rev); u  = _safe(r.gross_units)
        c  = _safe(r.cancel_rev); rt = _safe(r.rto_rev)
        ci = _safe(r.cir_rev);    ex = _safe(r.exch_rev)
        leakage = c + rt + ci
        asp_v   = round(g / u, 0) if u else None
        can_p   = round(c  / g * 100, 1) if g else None
        rto_p   = round(rt / g * 100, 1) if g else None
        cir_p   = round(ci / g * 100, 1) if g else None
        exch_p  = round(ex / g * 100, 1) if g else None
        loss_p  = round(leakage / g * 100, 1) if g else None
        ret_p   = round((g - leakage) / g * 100, 1) if g else None
        data.append((r.category, g, u, asp_v, can_p, rto_p, cir_p, exch_p, leakage, loss_p, g - leakage, ret_p))
        tot_g += g; tot_u += u; tot_c += c; tot_rt += rt; tot_ci += ci; tot_ex += ex
    t_leakage = tot_c + tot_rt + tot_ci
    avg_ret_p = round((tot_g - t_leakage) / tot_g * 100, 1) if tot_g else 100
    t_can_p   = round(tot_c  / tot_g * 100, 1) if tot_g else None
    t_rto_p   = round(tot_rt / tot_g * 100, 1) if tot_g else None
    t_cir_p   = round(tot_ci / tot_g * 100, 1) if tot_g else None
    t_exch_p  = round(tot_ex / tot_g * 100, 1) if tot_g else None
    for (cat, g, u, asp_v, can_p, rto_p, cir_p, exch_p, leakage, loss_p, retained, ret_p) in data:
        asp_str = '—' if asp_v is None else f'₹{int(asp_v):,}'
        flag = ret_p is not None and ret_p < avg_ret_p
        ret_td = f'<td style="color:#c00000;font-weight:bold;">{ret_p}%</td>' if flag else f'<td>{"—" if ret_p is None else f"{ret_p}%"}</td>'
        rows += f"""<tr>
          {td_name(cat)}
          <td>{lakh(g)}</td><td>{fmt_units(int(u))}</td><td>{asp_str}</td>
          <td style="font-weight:bold;">{lakh(leakage)}</td>
          <td>{pct(loss_p)}</td>
          <td>{lakh(retained)}</td>{ret_td}
        </tr>"""
    t_asp     = round(tot_g / tot_u, 0) if tot_u else None
    t_asp_str = '—' if t_asp is None else f'₹{int(t_asp):,}'
    t_leak_p  = round(t_leakage / tot_g * 100, 1) if tot_g else None
    t_ret_p   = round((tot_g - t_leakage) / tot_g * 100, 1) if tot_g else None
    rows += f"""<tr>
      <td {TSL}>Total</td>
      <td {TS}>{lakh(tot_g)}</td><td {TS}>{fmt_units(int(tot_u))}</td><td {TS}>{t_asp_str}</td>
      <td {TS}>{lakh(t_leakage)}</td><td {TS}>{pct(t_leak_p)}</td>
      <td {TS}>{lakh(tot_g - t_leakage)}</td><td {TS}>{pct(t_ret_p)}</td>
    </tr>"""
    return f"""
  <div class="section">
    <div class="section-title">Category-wise Returns</div>
    <p class="callout">Retained % highlighted in red where below the overall average ({avg_ret_p}%).</p>
    <div class="tbl-wrap"><table class="dtbl">
      <tr>
        <th class="left">Category</th>
        <th>Gross Rev</th><th>Units</th><th class="col-asp">ASP</th>
        <th>Tot Ret. &#8377;</th><th>Tot Ret. %</th>
        <th>Retained</th><th>Retained %</th>
      </tr>
      {rows}
    </table></div>
  </div>"""

def build_top20_return_html():
    if not top20_return_rows:
        return ''
    rows = ''
    tot_g = tot_u = tot_c = tot_rt = tot_ci = tot_ex = 0
    data = []
    for r in top20_return_rows:
        g  = _safe(r.gross_rev); u  = _safe(r.gross_units)
        c  = _safe(r.cancel_rev); rt = _safe(r.rto_rev)
        ci = _safe(r.cir_rev);    ex = _safe(r.exch_rev)
        leakage = c + rt + ci
        can_p   = round(c  / g * 100, 1) if g else None
        rto_p   = round(rt / g * 100, 1) if g else None
        cir_p   = round(ci / g * 100, 1) if g else None
        exch_p  = round(ex / g * 100, 1) if g else None
        loss_p  = round(leakage / g * 100, 1) if g else None
        ret_p   = round((g - leakage) / g * 100, 1) if g else None
        data.append((r.product, r.category, int(u), g, can_p, rto_p, cir_p, exch_p, leakage, loss_p, ret_p))
        tot_g += g; tot_u += u; tot_c += c; tot_rt += rt; tot_ci += ci; tot_ex += ex
    t_leakage = tot_c + tot_rt + tot_ci
    t_can_p   = round(tot_c  / tot_g * 100, 1) if tot_g else None
    t_rto_p   = round(tot_rt / tot_g * 100, 1) if tot_g else None
    t_cir_p   = round(tot_ci / tot_g * 100, 1) if tot_g else None
    t_exch_p  = round(tot_ex / tot_g * 100, 1) if tot_g else None
    for (product, cat, u, g, can_p, rto_p, cir_p, exch_p, leakage, loss_p, ret_p) in data:
        is_high = loss_p is not None and loss_p > ret_threshold
        loss_td = f'<td style="color:#c00000;font-weight:bold;">{loss_p}%</td>' if is_high else f'<td>{"—" if loss_p is None else f"{loss_p}%"}</td>'
        rows += f"""<tr>
          {td_name(product)}
          <td>{cat}</td><td>{fmt_units(u)}</td><td>{lakh(g)}</td>
          <td style="font-weight:bold;">{lakh(leakage)}</td>
          {loss_td}
          <td>{"—" if ret_p is None else f"{ret_p}%"}</td>
        </tr>"""
    t_leak_p = round(t_leakage / tot_g * 100, 1) if tot_g else None
    t_ret_p  = round((tot_g - t_leakage) / tot_g * 100, 1) if tot_g else None
    rows += f"""<tr>
      <td {TSL}>Total</td>
      <td {TS}>—</td><td {TS}>{fmt_units(int(tot_u))}</td><td {TS}>{lakh(tot_g)}</td>
      <td {TS}>{lakh(t_leakage)}</td><td {TS}>{pct(t_leak_p)}</td>
      <td {TS}>{pct(t_ret_p)}</td>
    </tr>"""
    return f"""
  <div class="section">
    <div class="section-title">Top 20 Products — Return-wise</div>
    <p class="callout">Sorted by ₹ lost (Cancel + RTO + CIR). Tot Ret. % in red if &gt; {ret_threshold}% (1.5× overall). Min 3 units.</p>
    <div class="tbl-wrap"><table class="dtbl">
      <tr>
        <th class="left">Product</th><th>Category</th>
        <th>Units</th><th>Gross Rev</th>
        <th>Tot Ret. &#8377;</th><th>Tot Ret. %</th><th>Retained %</th>
      </tr>
      {rows}
    </table></div>
  </div>"""

def build_leakage_product_html():
    if not leakage_product_rows:
        return ''
    rows = ''
    tot_g = tot_u = tot_c = tot_rt = tot_ci = tot_ex = 0
    data = []
    for r in leakage_product_rows:
        g  = _safe(r.gross_rev); u  = _safe(r.gross_units)
        c  = _safe(r.cancel_rev); rt = _safe(r.rto_rev)
        ci = _safe(r.cir_rev);    ex = _safe(r.exch_rev)
        leakage = c + rt + ci
        can_p   = round(c  / g * 100, 1) if g else None
        rto_p   = round(rt / g * 100, 1) if g else None
        cir_p   = round(ci / g * 100, 1) if g else None
        exch_p  = round(ex / g * 100, 1) if g else None
        loss_p  = round(leakage / g * 100, 1) if g else None
        ret_p   = round((g - leakage) / g * 100, 1) if g else None
        data.append((r.product, r.category, int(u), g, can_p, rto_p, cir_p, exch_p, leakage, loss_p, ret_p))
        tot_g += g; tot_u += u; tot_c += c; tot_rt += rt; tot_ci += ci; tot_ex += ex
    t_leakage = tot_c + tot_rt + tot_ci
    t_can_p   = round(tot_c  / tot_g * 100, 1) if tot_g else None
    t_rto_p   = round(tot_rt / tot_g * 100, 1) if tot_g else None
    t_cir_p   = round(tot_ci / tot_g * 100, 1) if tot_g else None
    t_exch_p  = round(tot_ex / tot_g * 100, 1) if tot_g else None
    for (product, cat, u, g, can_p, rto_p, cir_p, exch_p, leakage, loss_p, ret_p) in data:
        rows += f"""<tr>
          {td_name(product)}
          <td>{cat}</td><td>{fmt_units(u)}</td><td>{lakh(g)}</td>
          <td style="font-weight:bold;">{lakh(leakage)}</td>
          <td>{pct(loss_p)}</td>
          <td>{"—" if ret_p is None else f"{ret_p}%"}</td>
        </tr>"""
    t_leak_p = round(t_leakage / tot_g * 100, 1) if tot_g else None
    t_ret_p  = round((tot_g - t_leakage) / tot_g * 100, 1) if tot_g else None
    rows += f"""<tr>
      <td {TSL}>Total</td>
      <td {TS}>—</td><td {TS}>{fmt_units(int(tot_u))}</td><td {TS}>{lakh(tot_g)}</td>
      <td {TS}>{lakh(t_leakage)}</td><td {TS}>{pct(t_leak_p)}</td>
      <td {TS}>{pct(t_ret_p)}</td>
    </tr>"""
    return f"""
  <div class="section">
    <div class="section-title">Top Leakage Products — by &#8377; Lost</div>
    <p class="callout">Products ranked by ₹ lost (Cancel + RTO + CIR). Min 20 units. Identifies highest-cost return contributors.</p>
    <div class="tbl-wrap"><table class="dtbl">
      <tr>
        <th class="left">Product</th><th>Category</th>
        <th>Units</th><th>Gross Rev</th>
        <th>Tot Ret. &#8377;</th><th>Tot Ret. %</th><th>Retained %</th>
      </tr>
      {rows}
    </table></div>
  </div>"""

def build_category_product_sections():
    from collections import defaultdict
    by_cat = defaultdict(list)
    for r in all_products_by_cat:
        by_cat[r.category].append(r)
    def cat_lost(cat):
        return sum(
            _safe(r.cancel_rev) + _safe(r.rto_rev) + _safe(r.cir_rev)
            for r in by_cat[cat]
        )
    sections = ''
    for cat in sorted(by_cat.keys(), key=cat_lost, reverse=True):
        if cat.strip().lower() == 'others':
            continue
        prod_rows = ''
        tot_g = tot_u = tot_c = tot_rt = tot_ci = tot_ex = 0
        data = []
        for r in by_cat[cat]:
            g  = _safe(r.gross_rev); u  = _safe(r.gross_units)
            c  = _safe(r.cancel_rev); rt = _safe(r.rto_rev)
            ci = _safe(r.cir_rev);    ex = _safe(r.exch_rev)
            leakage = c + rt + ci
            can_p   = round(c  / g * 100, 1) if g else None
            rto_p   = round(rt / g * 100, 1) if g else None
            cir_p   = round(ci / g * 100, 1) if g else None
            exch_p  = round(ex / g * 100, 1) if g else None
            loss_p  = round(leakage / g * 100, 1) if g else None
            ret_p   = round((g - leakage) / g * 100, 1) if g else None
            data.append((r.product, int(u), g, can_p, rto_p, cir_p, exch_p, leakage, loss_p, ret_p))
            tot_g += g; tot_u += u; tot_c += c; tot_rt += rt; tot_ci += ci; tot_ex += ex
        t_leakage = tot_c + tot_rt + tot_ci
        t_can_p   = round(tot_c  / tot_g * 100, 1) if tot_g else None
        t_rto_p   = round(tot_rt / tot_g * 100, 1) if tot_g else None
        t_cir_p   = round(tot_ci / tot_g * 100, 1) if tot_g else None
        t_exch_p  = round(tot_ex / tot_g * 100, 1) if tot_g else None
        for (product, u, g, can_p, rto_p, cir_p, exch_p, leakage, loss_p, ret_p) in data:
            is_high = loss_p is not None and loss_p > ret_threshold
            loss_td = f'<td style="color:#c00000;font-weight:bold;">{loss_p}%</td>' if is_high else f'<td>{"—" if loss_p is None else f"{loss_p}%"}</td>'
            prod_rows += f"""<tr>
              {td_name(product)}
              <td>{fmt_units(u)}</td><td>{lakh(g)}</td>
              <td style="font-weight:bold;">{lakh(leakage)}</td>
              {loss_td}
              <td>{"—" if ret_p is None else f"{ret_p}%"}</td>
            </tr>"""
        t_leak_p = round(t_leakage / tot_g * 100, 1) if tot_g else None
        t_ret_p  = round((tot_g - t_leakage) / tot_g * 100, 1) if tot_g else None
        prod_rows += f"""<tr>
          <td {TSL}>Total</td>
          <td {TS}>{fmt_units(int(tot_u))}</td><td {TS}>{lakh(tot_g)}</td>
          <td {TS}>{lakh(t_leakage)}</td><td {TS}>{pct(t_leak_p)}</td>
          <td {TS}>{pct(t_ret_p)}</td>
        </tr>"""
        sections += f"""
  <div class="section">
    <div class="section-title">{cat} — Product Returns</div>
    <div class="tbl-wrap"><table class="dtbl">
      <tr>
        <th class="left">Product</th>
        <th>Units</th><th>Gross Rev</th>
        <th>Tot Ret. &#8377;</th><th>Tot Ret. %</th><th>Retained %</th>
      </tr>
      {prod_rows}
    </table></div>
    <p class="note">Sorted by ₹ lost descending. All products in {cat}.</p>
  </div>"""
    return sections

# ── KPI card formatting ───────────────────────────────────────────────────────
ret_red   = ' style="color:#c00000;font-weight:bold;"' if (total_return_pct or 0) > 15 else ''

# ── Build full HTML ───────────────────────────────────────────────────────────
html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: Calibri, Arial, sans-serif; font-size: 13px; color: #222; background: #f4f6f9; }}
  .wrapper {{ width: 100%; max-width: 680px; margin: 0 auto; background: #fff; }}
  .header {{ background: #1F3864; color: #fff; padding: 10px 20px; }}
  .header h1 {{ font-size: 17px; font-weight: bold; }}
  .header .sub {{ font-size: 11px; color: #aac4e0; margin-top: 5px; }}
  .section {{ padding: 14px 12px; border-bottom: 1px solid #e4e8ef; }}
  .section-title {{ font-size: 11px; font-weight: bold; color: #1F3864; border-left: 3px solid #c00000; padding-left: 8px; margin-bottom: 12px; text-transform: uppercase; letter-spacing: 0.5px; }}
  .kpi-outer {{ width: 100%; border-collapse: separate; border-spacing: 5px; margin-bottom: 6px; table-layout: fixed; }}
  .kpi-cell {{ border: 1px solid #dde3ee; border-radius: 4px; padding: 8px 8px; background: #fafbfd; text-align: left; vertical-align: top; width: 25%; overflow: hidden; }}
  .kpi-cell .kl {{ font-size: 9px; color: #555; font-weight: 700; text-transform: uppercase; letter-spacing: 0.3px; line-height: 1.3; display: block; margin-bottom: 3px; }}
  .kpi-cell .kv {{ font-size: 18px; font-weight: bold; color: #1F3864; display: block; line-height: 1.2; }}
  .kpi-cell .kv.red {{ color: #c00000; font-weight: bold; }}
  .kpi-cell .ksub {{ font-size: 9px; color: #999; display: block; margin-top: 2px; }}
  .tbl-wrap {{ width: 100%; overflow-x: auto; -webkit-overflow-scrolling: touch; display: block; }}
  .dtbl {{ width: 100%; min-width: 600px; border-collapse: collapse; font-size: 10px; white-space: nowrap; }}
  .dtbl th {{ background: #1F3864; color: #fff; padding: 5px 7px; text-align: center; font-size: 9px; font-weight: bold; white-space: nowrap; }}
  .dtbl th.left {{ text-align: left; max-width: 100px; }}
  .dtbl td {{ padding: 4px 5px; border: 1px solid #e0e5ef; text-align: center; color: #222; background: #fff; white-space: nowrap; }}
  .dtbl td.name {{ text-align: left; font-weight: bold; color: #1F3864; min-width: 70px; max-width: 100px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
  .dtbl tr:nth-child(even) td {{ background: #f7f9fc; }}
  .footer {{ background: #1F3864; color: #aac4e0; font-size: 10px; padding: 10px 16px; text-align: center; }}
  .note {{ font-size: 10px; color: #888; margin-top: 6px; font-style: italic; line-height: 1.5; }}
  .callout {{ font-size: 10px; color: #444; margin-bottom: 8px; padding: 6px 10px; background: #fff8e1; border-left: 3px solid #c00000; border-radius: 2px; }}
  @media (max-width: 768px) {{
    .wrapper {{ width: 100%; max-width: 100%; padding: 0; }}
    .section {{ padding: 10px 0px; }}
    .section-title {{ margin-left: 4px; }}
    .note {{ margin-left: 4px; margin-right: 4px; font-size: 9px; }}
    .callout {{ margin-left: 4px; margin-right: 4px; font-size: 9px; }}
    .header {{ padding: 12px 8px; }}
    .footer {{ padding: 10px 8px; }}
    .kpi-outer {{ border-spacing: 3px; }}
    .kpi-cell {{ padding: 6px 4px; }}
    .kpi-cell .kl {{ font-size: 7.5px; }}
    .kpi-cell .kv {{ font-size: 14px; }}
    .dtbl {{ font-size: 6px; table-layout: fixed; width: 100%; }}
    .dtbl th {{ font-size: 6px; padding: 2px 1px; word-break: break-word; line-height: 1.2; }}
    .dtbl td {{ font-size: 6px; padding: 2px 1px; }}
    .dtbl td.name {{ white-space: nowrap; overflow: hidden; text-overflow: ellipsis; width: 100px; }}
    .dtbl th:not(:first-child), .dtbl td:not(:first-child) {{ max-width: 20px; }}
    .col-asp {{ display: none; }}
    .col-cir {{ display: none; }}
    .col-nr {{ display: none; }}
  }}
</style>
</head>
<body>
<div class="wrapper">

  <!-- HEADER -->
  <div class="header">
    <h1>Frido Returns Analysis Report</h1>
    <div class="sub">{date_label} &nbsp;|&nbsp; All Channels</div>
    <div class="sub" style="margin-top:6px;font-size:10px;color:#c8ddf0;">Return rates and revenue figures reflect operational calculations and may differ from finance-reconciled statements.</div>
  </div>

  <!-- SECTION 1: KPI CARDS -->
  <div class="section">
    <div class="section-title">Overall Return KPIs</div>
    <!-- Row 1: Revenue overview -->
    <table class="kpi-outer" role="presentation">
      <tr>
        <td class="kpi-cell">
          <span class="kl">Gross Revenue</span>
          <span class="kv">{lakh(gross_rev)}</span>
          <span class="ksub">{fmt_units(gross_units)} units | {fmt_units(orders)} orders</span>
        </td>
        <td class="kpi-cell">
          <span class="kl">Total ₹ Lost</span>
          <span class="kv" style="color:#c00000;">{lakh(total_leakage)}</span>
          <span class="ksub">Cancel + RTO + CIR</span>
        </td>
        <td class="kpi-cell">
          <span class="kl">Total Return %</span>
          <span class="kv"{ret_red}>{pct(total_return_pct)}</span>
          <span class="ksub">of gross revenue</span>
        </td>
        <td class="kpi-cell">
          <span class="kl">Retained %</span>
          <span class="kv">{pct(retained_pct)}</span>
          <span class="ksub">{lakh(gross_rev - total_leakage if gross_rev else None)} retained</span>
        </td>
      </tr>
    </table>
  </div>

  <!-- SECTION 2: MONTHLY TREND -->
  {build_monthly_html()}

  <!-- SECTION 3: CHANNEL-WISE RETURNS -->
  {build_channel_html()}

  <!-- SECTION 4: CATEGORY-WISE RETURNS -->
  {build_category_html()}

  <!-- SECTION 5: TOP 20 PRODUCTS BY RETURN -->
  {build_top20_return_html()}

  <!-- SECTION 6: TOP LEAKAGE PRODUCTS -->
  {build_leakage_product_html()}

  <!-- SECTION 7: CATEGORY-WISE PRODUCT RETURNS -->
  {build_category_product_sections()}

  <!-- DEFINITIONS -->
  <div class="section" style="background:#f9fafc;">
    <div class="section-title">Definitions &amp; Data Notes</div>
    <p style="font-size:10px;color:#444;line-height:1.8;">
      <b>Gross Rev</b>: Total revenue incl. GST across all order statuses.<br>
      <b>Tot Ret. ₹</b>: Revenue lost = Cancelled + RTO + CIR.<br>
      <b>Tot Ret. %</b>: (Cancel + RTO + CIR) ÷ Gross Rev — in red if &gt; {ret_threshold}% (1.5× overall).<br>
      <b>Retained</b>: Gross Rev − Cancelled − RTO − CIR (exchange not deducted — revenue recovered via replacement).<br>
      <b>Retained %</b>: (Gross Rev − Cancel − RTO − CIR) ÷ Gross Rev.<br>
      <b>Window</b>: {date_label}. All channels included. Exchange replacement orders (_EX) excluded. Credit Notes included.
    </p>
  </div>

  <!-- FOOTER -->
  <div class="footer">
    Frido Returns Analysis Report &nbsp;|&nbsp; {date_label} &nbsp;|&nbsp; All Channels
  </div>

</div>
</body>
</html>"""

# ── Build Excel (return orders only) ─────────────────────────────────────────
print("Building Excel attachment (return orders)...")

def build_excel():
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("Return Orders")
    headers = [
        "Order ID", "Order Date", "Dispatch Date", "Delivered Date", "Cancelled At",
        "Channel", "Sub Channel", "Payment Type", "State", "City", "Pincode",
        "SKU Code", "Product", "Category", "Qty",
        "Selling Price (incl GST)", "Selling Price (excl GST)",
        "Order Status", "Tracking Status",
        "Return Reason", "Return Sub Reason"
    ]
    header_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    header_row = []
    for h in headers:
        cell = WriteOnlyCell(ws, value=h)
        cell.fill = header_fill
        cell.font = header_font
        header_row.append(cell)
    ws.append(header_row)
    row_count = 0
    for r in raw_query.result():
        ws.append([
            r.OrderId or '',
            str(r.OrderDate) if r.OrderDate else '',
            r.Dispatch_Date or '',
            r.Delivered_Date or '',
            str(r.Cancelled_At) if r.Cancelled_At else '',
            r.Channel or '',
            r.SubChannel or '',
            r.payment_type or '',
            r.State or '',
            r.City or '',
            r.Pincode or '',
            r.masterskucode or '',
            r.SubCategory or '',
            r.Category or '',
            int(r.ItemQty) if r.ItemQty else 0,
            round(float(r.SellingPrice_Inc_GST), 2) if r.SellingPrice_Inc_GST else 0,
            round(float(r.SellingPrice_Exc_GST), 2) if r.SellingPrice_Exc_GST else 0,
            r.Order_Status or '',
            r.OrderTrackingStatus or '',
            r.Customer_Return_Reason or '',
            r.Customer_Sub_Reason or '',
        ])
        row_count += 1
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read(), row_count

print("Inlining CSS with premailer...")
inlined = transform(html, remove_classes=False, strip_important=False)

excel_bytes, excel_row_count = build_excel()
excel_filename = f"Frido_Returns_AllChannels_{start_date.strftime('%d%b%Y')}_{end_date.strftime('%d%b%Y')}.xlsx"
excel_b64 = base64.b64encode(excel_bytes).decode('utf-8')
print(f"Excel built: {len(excel_bytes)//1024} KB, {excel_row_count} rows.")

# ── Send email ────────────────────────────────────────────────────────────────
print("Getting Microsoft Graph token...")
resp = requests.post(
    f'https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token',
    data={
        'grant_type':    'client_credentials',
        'client_id':     CLIENT_ID,
        'client_secret': CLIENT_SECRET,
        'scope':         'https://graph.microsoft.com/.default',
    }
)
resp.raise_for_status()
token = resp.json()['access_token']

subject = f'Frido Returns Analysis Report | {date_label}'

payload = {
    'message': {
        'subject': subject,
        'body': {'contentType': 'HTML', 'content': inlined},
        'toRecipients': [{'emailAddress': {'address': 'pranjal.t@myfrido.com'}}],
        'ccRecipients': [],
        'attachments': [{
            '@odata.type': '#microsoft.graph.fileAttachment',
            'name': excel_filename,
            'contentType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            'contentBytes': excel_b64,
        }],
    },
    'saveToSentItems': False,
}

print("Sending email to pranjal.t@myfrido.com...")
resp = requests.post(
    f'https://graph.microsoft.com/v1.0/users/{FROM_EMAIL}/sendMail',
    headers={'Authorization': f'Bearer {token}', 'Content-Type': 'application/json'},
    json=payload,
)
resp.raise_for_status()
print(f'Email sent successfully — status {resp.status_code}')
