import os
import re
from datetime import date
import clickhouse_connect
import pandas as pd
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication

# For Excel highlighting (if you later want to highlight in-brand SOS workbook)
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ---------- CONFIG ----------
DB_CONFIG = {
    "host": "13.203.251.97",
    "user": "Vanshika",
    "password": "Vanshika@3101",
    "database": "mcvities",
}

EMAIL_SENDER = "noreply@trailytics.com"
EMAIL_PASSWORD = "D(318433134375os"
EMAIL_RECEIVERS = [
    "vanshika.s@trailytics.com"
]
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587

TODAY = date.today()
QC_REPORT_FILENAME = f"RB_KW_QC_Report_{TODAY}.xlsx"
DETAILED_FILENAME = f"RB_KW_Details_{TODAY}.xlsx"
BRAND_FILENAME = f"Distinct_brand_crawl_{TODAY}.xlsx"
BRAND_SOS_FILENAME = f"Brand_SOS_3d_{TODAY}.xlsx"

# ---------- UTILS ----------
def clean_sheet_name(name: str) -> str:
    return re.sub(r'[:\\/*?\[\]]', '_', str(name))[:31]

def fetch_query(client, sql):
    try:
        result = client.query(sql)
        df = pd.DataFrame(result.result_rows, columns=result.column_names)
        return df
    except Exception as e:
        print(f"❌ SQL error: {e}\nQuery (truncated):\n{sql[:400]}...")
        return pd.DataFrame()

# ---------- CONNECT DB ----------
try:
    client = clickhouse_connect.get_client(
        host=DB_CONFIG["host"],
        user=DB_CONFIG["user"],
        password=DB_CONFIG["password"],
        database=DB_CONFIG["database"],
    )
    print("✅ ClickHouse DB connected")
except Exception as e:
    print("❌ Failed to connect to ClickHouse DB:", e)
    raise

# ---------- QUERIES (ClickHouse-compatible) ----------
# Key ClickHouse syntax differences applied:
#   - DATE(col)          → toDate(col)
#   - DATE(NOW())        → today()
#   - INTERVAL N DAY     → INTERVAL N DAY  (same, but used with toDate/today())
#   - COALESCE(x, y)     → ifNull(x, y)
#   - Backtick aliases   → double-quote aliases
#   - No HAVING on agg aliases in some dialects → use subquery where needed
queries = {}

# 1) spons flag sum by keyword_type -> only rows where total spons_flag = 0 (overall)
queries["Spons_by_keyword_type"] = """
SELECT
    platform_name AS Platform,
    keyword_type,
    sum(ifNull(spons_flag, 0)) AS total_spons_flag
FROM mcvities.rb_kw_week
WHERE toDate(created_on) = today() - 1
GROUP BY
    platform_name,
    keyword_type
HAVING total_spons_flag = 0
"""

# 2) missing ranks 1..20 per platform+keyword (no web_pid)
queries["Missing_Ranks_1_20_per_keyword"] = """
SELECT
    toDate(created_on) AS date,
    keyword,
    location_name,
    pincode,
    pf_id,
    max(keyword_search_rank) AS max_kwrank,
    min(keyword_search_rank) AS min_kwrank,
    count() AS row_count
FROM mcvities.rb_kw_week
WHERE toDate(created_on) >= toDate('2026-06-08')
GROUP BY
    toDate(created_on),
    keyword,
    location_name,
    pincode,
    pf_id
HAVING max(keyword_search_rank) != count()
ORDER BY
    date DESC,
    keyword,
    location_name,
    pincode
"""

# 3) master vs rb_kw_week pf_id match status (True/False)
queries["Master_vs_rb_kw_week_pf_id_match_status"] = """
SELECT
    a.pf_id,
    a.master_keyword_count,
    ifNull(b.kw_month_count, 0)     AS kw_month_count,
    if(
        a.master_keyword_count = ifNull(b.kw_month_count, 0),
        'True',
        'False'
    )                               AS match_status
FROM (
    SELECT
        pf_id,
        COUNT(*)                    AS master_keyword_count
    FROM mcvities.rb_keyword
    WHERE status = 1
    GROUP BY pf_id
) AS a
LEFT JOIN (
    SELECT
        pf_id,
        COUNT(DISTINCT keyword)     AS kw_month_count
    FROM mcvities.rb_kw_week
    WHERE toDate(created_on) = today() - INTERVAL 1 DAY
    GROUP BY pf_id
) AS b ON a.pf_id = b.pf_id
ORDER BY a.pf_id
"""

# 4) duplicate rank including pincode + location_name
queries["Duplicate_Rank_by_location_pincode"] = """
SELECT
    toDate(created_on)          AS crawl_date,
    platform_name               AS Platform,
    keyword,
    pincode,
    location_name,
    keyword_search_rank,
    COUNT(*)                    AS dup_count
FROM mcvities.rb_kw_week
WHERE toDate(created_on) = today() - INTERVAL 1 DAY
  AND keyword_search_rank IS NOT NULL
GROUP BY
   toDate(created_on),
    platform_name,
    keyword,
    pincode,
    location_name,
    keyword_search_rank
HAVING COUNT(*) > 1
ORDER BY dup_count DESC, platform_name, keyword, pincode, location_name
"""

# 5) distinct brand_crawl list (ATTACH only; DO NOT show in email body or summary)
queries["Distinct_brand_crawl"] = """
SELECT DISTINCT brand_crawl
FROM mcvities.rb_kw_week
WHERE toDate(created_on) = today() - INTERVAL 1 DAY
ORDER BY brand_crawl
"""

# 6) brand-level 3-day SOS (ATTACH only; DO NOT show in email body or summary)
queries["Brand_SOS_3d_by_keyword_city"] = """
WITH filtered AS (
  SELECT
    toDate(created_on)              AS crawl_date,
    platform_name,
    keyword,
    ifNull(brand_crawl, '')         AS brand,
    ifNull(location_name, '')       AS city,
    spons_flag,
    keyword_search_rank
  FROM mcvities.rb_kw_week
  WHERE toDate(created_on) BETWEEN today() - INTERVAL 3 DAY AND today() - INTERVAL 1 DAY
    AND keyword_search_rank IS NOT NULL
    AND keyword_search_rank <= 20
),

denom AS (
  SELECT
    crawl_date,
    platform_name,
    keyword,
    city,
    COUNT(*)                        AS denom_count
  FROM filtered
  GROUP BY crawl_date, platform_name, keyword, city
),

brand_counts AS (
  SELECT
    f.crawl_date,
    f.platform_name,
    f.keyword,
    f.brand,
    f.city,
    SUM(if(ifNull(f.spons_flag, 0) = 0, 1, 0))  AS org_count,
    SUM(if(ifNull(f.spons_flag, 0) = 1, 1, 0))  AS ad_count
  FROM filtered f
  GROUP BY f.crawl_date, f.platform_name, f.keyword, f.brand, f.city
)

SELECT
  bc.platform_name                                     AS platform,
  bc.keyword,
  bc.brand,
  bc.city,

  round(maxIf(
    if(d1.denom_count = 0, NULL, bc.org_count / d1.denom_count),
    bc.crawl_date = today() - INTERVAL 1 DAY
  ), 6)                                                AS org_D1,

  round(maxIf(
    if(d2.denom_count = 0, NULL, bc.org_count / d2.denom_count),
    bc.crawl_date = today() - INTERVAL 2 DAY
  ), 6)                                                AS org_D2,

  round(maxIf(
    if(d3.denom_count = 0, NULL, bc.org_count / d3.denom_count),
    bc.crawl_date = today() - INTERVAL 3 DAY
  ), 6)                                                AS org_D3,

  round(maxIf(
    if(d1.denom_count = 0, NULL, bc.ad_count / d1.denom_count),
    bc.crawl_date = today() - INTERVAL 1 DAY
  ), 6)                                                AS ad_D1,

  round(maxIf(
    if(d2.denom_count = 0, NULL, bc.ad_count / d2.denom_count),
    bc.crawl_date = today() - INTERVAL 2 DAY
  ), 6)                                                AS ad_D2,

  round(maxIf(
    if(d3.denom_count = 0, NULL, bc.ad_count / d3.denom_count),
    bc.crawl_date = today() - INTERVAL 3 DAY
  ), 6)                                                AS ad_D3,

  maxIf(bc.org_count, bc.crawl_date = today() - INTERVAL 1 DAY)  AS org_count_D1,
  maxIf(bc.org_count, bc.crawl_date = today() - INTERVAL 2 DAY)  AS org_count_D2,
  maxIf(bc.org_count, bc.crawl_date = today() - INTERVAL 3 DAY)  AS org_count_D3,

  maxIf(bc.ad_count,  bc.crawl_date = today() - INTERVAL 1 DAY)  AS ad_count_D1,
  maxIf(bc.ad_count,  bc.crawl_date = today() - INTERVAL 2 DAY)  AS ad_count_D2,
  maxIf(bc.ad_count,  bc.crawl_date = today() - INTERVAL 3 DAY)  AS ad_count_D3,

  maxIf(d1.denom_count, bc.crawl_date = today() - INTERVAL 1 DAY) AS denom_D1,
  maxIf(d2.denom_count, bc.crawl_date = today() - INTERVAL 2 DAY) AS denom_D2,
  maxIf(d3.denom_count, bc.crawl_date = today() - INTERVAL 3 DAY) AS denom_D3

FROM brand_counts bc
LEFT JOIN denom d1
  ON d1.crawl_date  = bc.crawl_date
 AND d1.platform_name = bc.platform_name
 AND d1.keyword    = bc.keyword
 AND d1.city       = bc.city
LEFT JOIN denom d2
  ON d2.crawl_date  = today() - INTERVAL 2 DAY
 AND d2.platform_name = bc.platform_name
 AND d2.keyword    = bc.keyword
 AND d2.city       = bc.city
LEFT JOIN denom d3
  ON d3.crawl_date  = today() - INTERVAL 3 DAY
 AND d3.platform_name = bc.platform_name
 AND d3.keyword    = bc.keyword
 AND d3.city       = bc.city

GROUP BY bc.platform_name, bc.keyword, bc.brand, bc.city
ORDER BY bc.platform_name, bc.keyword, bc.brand, bc.city
"""

# ---------- RUN QUERIES ----------
results = {}
for name, sql in queries.items():
    df = fetch_query(client, sql)
    results[name] = df
    print(f"Executed: {name} -> rows: {len(df)}")

# ---------- SAVE MAIN Excel REPORT (all sheets) ----------
with pd.ExcelWriter(QC_REPORT_FILENAME, engine="openpyxl") as writer:
    for name, df in results.items():
        safe = clean_sheet_name(name)
        try:
            df.to_excel(writer, sheet_name=safe, index=False)
        except Exception:
            safe2 = clean_sheet_name(safe[:28])
            pd.DataFrame().to_excel(writer, sheet_name=safe2, index=False)
print(f"✅ RB_KW QC report saved to: {QC_REPORT_FILENAME}")

# ---------- SAVE DETAILED FILE (selected heavier queries) ----------
detailed_keys = [
    "Spons_by_keyword_type",
    "Missing_Ranks_1_20_per_keyword",
    "Master_vs_rb_kw_week_pf_id_match_status",
    "Duplicate_Rank_by_location_pincode",
]
with pd.ExcelWriter(DETAILED_FILENAME, engine="openpyxl") as writer:
    for k in detailed_keys:
        df = results.get(k, pd.DataFrame())
        sheet = clean_sheet_name(k)
        df.to_excel(writer, sheet_name=sheet, index=False)
print(f"✅ Detailed file saved to: {DETAILED_FILENAME}")

# ---------- SAVE distinct brand list to its own file (attach only) ----------
df_brands = results.get("Distinct_brand_crawl", pd.DataFrame())
if not df_brands.empty:
    with pd.ExcelWriter(BRAND_FILENAME, engine="openpyxl") as writer:
        df_brands.to_excel(writer, sheet_name="brands", index=False)
    print(f"✅ Brand file saved: {BRAND_FILENAME}")
else:
    pd.DataFrame([["No brand_crawl values found for yesterday"]]).to_excel(BRAND_FILENAME, index=False, header=False)
    print(f"✅ Brand file (empty) saved: {BRAND_FILENAME}")

# ---------- SAVE Brand-level SOS workbook (attach only) ----------
df_brand_sos = results.get("Brand_SOS_3d_by_keyword_city", pd.DataFrame())
if not df_brand_sos.empty:
    with pd.ExcelWriter(BRAND_SOS_FILENAME, engine="openpyxl") as writer:
        df_brand_sos.to_excel(writer, sheet_name="brand_sos", index=False)
    print(f"✅ Brand-SOS file saved: {BRAND_SOS_FILENAME}")
else:
    pd.DataFrame([["No brand-level SOS rows for last 3 days"]]).to_excel(BRAND_SOS_FILENAME, index=False, header=False)
    print(f"✅ Brand-SOS file (empty) saved: {BRAND_SOS_FILENAME}")

# ---------- BUILD HTML EMAIL BODY ----------
master_df = results.get("Master_vs_rb_kw_week_pf_id_match_status", pd.DataFrame())
master_issue = False
if not master_df.empty and "match_status" in master_df.columns:
    if any(master_df["match_status"].astype(str).str.strip().str.lower() == "false"):
        master_issue = True

summary_rows = []
for name, df in results.items():
    if name in ["Distinct_brand_crawl", "Brand_SOS_3d_by_keyword_city"]:
        continue
    cnt = len(df)
    if name == "Spons_by_keyword_type":
        status = "ISSUE" if cnt > 0 else "OK"
    elif name == "Master_vs_rb_kw_week_pf_id_match_status":
        status = "ISSUE" if master_issue else "OK"
    else:
        status = "ISSUE" if cnt > 0 else "OK"
    summary_rows.append((name, status, cnt))

html = f"""<html>
<head>
  <style>
    body {{ font-family: 'Segoe UI', Arial, sans-serif; background:#f7fafc; color:#222; padding:18px; }}
    .card {{ background:white; border-radius:10px; max-width:980px; margin:auto; padding:18px; box-shadow:0 6px 20px rgba(0,0,0,0.06); }}
    h1 {{ color:#0b5ed7; margin-top:0; }}
    table.main {{ width:100%; border-collapse:collapse; margin-top:12px; }}
    th, td {{ border:1px solid #e9eff9; padding:8px; text-align:left; }}
    th {{ background:#0b5ed7; color:white; }}
    .ok {{ color:#1a9b3a; font-weight:bold; }}
    .issue {{ color:#c0392b; font-weight:bold; }}
    .note {{ font-size:0.9em; color:#555; }}
    .smallpre {{ font-size:0.9em; color:#333; background:#f6f8fb; padding:6px; border-radius:4px; }}
  </style>
</head>
<body>
  <div class="card">
    <h1>🔎 RB_KW Daily QC — {TODAY}</h1>
    <p class="note">Main report: {QC_REPORT_FILENAME} • Details: {DETAILED_FILENAME} • Distinct brand list and Brand-SOS workbook are attached but not shown in the email body.</p>

    <h3>Quick Summary</h3>
    <table class="main">
      <thead><tr><th>Check</th><th>Status</th><th>Rows</th></tr></thead>
      <tbody>
"""
for name, status, cnt in summary_rows:
    css = "ok" if status == "OK" else "issue"
    html += f"<tr><td>{name}</td><td class='{css}'>{status}</td><td>{cnt}</td></tr>\n"

html += """
      </tbody>
    </table>
    <p class="note">Notes: Spons_by_keyword_type shows only platform+keyword_type combos where total spons_flag = 0. Distinct_brand_crawl and Brand_SOS_3d_by_keyword_city are attached as Excel files (not shown here).</p>
    <hr>
"""

preview_checks = [
    "Spons_by_keyword_type",
    "Missing_Ranks_1_20_per_keyword",
    "Master_vs_rb_kw_week_pf_id_match_status",
    "Duplicate_Rank_by_location_pincode",
]
for name in preview_checks:
    df = results.get(name, pd.DataFrame())
    html += f"<h3>{name}</h3>"
    if df is None or df.empty:
        html += "<p class='ok'>✅ No results / empty</p>"
    else:
        html += "<p class='note'>Showing top 10 rows</p>"
        html += df.head(10).to_html(index=False, border=0)
    html += "<br>"

html += """
    <p class="note">Generated by automated RB_KW QC script. Attached files: Distinct brand list and Brand-level SOS (3-day) workbook. These two attachments are intentionally not shown in the email body or summary.</p>
  </div>
</body>
</html>
"""

# ---------- SEND EMAIL WITH ATTACHMENTS ----------
msg = MIMEMultipart()
msg["From"] = EMAIL_SENDER
msg["To"] = ", ".join(EMAIL_RECEIVERS)
msg["Subject"] = f"[QC Alert] RB_KW Data Quality — {TODAY}"
msg.attach(MIMEText(html, "html"))

for fname in [QC_REPORT_FILENAME, DETAILED_FILENAME]:
    if os.path.exists(fname):
        with open(fname, "rb") as f:
            part = MIMEApplication(f.read(), Name=os.path.basename(fname))
            part["Content-Disposition"] = f'attachment; filename="{os.path.basename(fname)}"'
            msg.attach(part)

if os.path.exists(BRAND_FILENAME):
    with open(BRAND_FILENAME, "rb") as f:
        part = MIMEApplication(f.read(), Name=os.path.basename(BRAND_FILENAME))
        part["Content-Disposition"] = f'attachment; filename="{os.path.basename(BRAND_FILENAME)}"'
        msg.attach(part)

if os.path.exists(BRAND_SOS_FILENAME):
    with open(BRAND_SOS_FILENAME, "rb") as f:
        part = MIMEApplication(f.read(), Name=os.path.basename(BRAND_SOS_FILENAME))
        part["Content-Disposition"] = f'attachment; filename="{os.path.basename(BRAND_SOS_FILENAME)}"'
        msg.attach(part)

try:
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(EMAIL_SENDER, EMAIL_PASSWORD)
        server.send_message(msg)
    print("✅ Email sent successfully via Outlook SMTP.")
except Exception as e:
    print("❌ Failed to send email:", e)

# ---------- CLEANUP ----------
try:
    client.close()
except Exception:
    pass

print("Done.")