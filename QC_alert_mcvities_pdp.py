import os
import re
from datetime import date
import clickhouse_connect
import pandas as pd
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication

# ---------- CONFIG ----------
DB_CONFIG = {
    "host": "13.203.251.97",
    "user": "Vanshika",
    "password": "Vanshika@3101",
    "database": "mcvities",
}

# Outlook SMTP account
EMAIL_SENDER = "noreply@trailytics.com"
EMAIL_PASSWORD = "D(318433134375os"
EMAIL_RECEIVERS = [
    "vanshika.s@trailytics.com"
]
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587

TODAY = date.today()
QC_REPORT_FILENAME = f"QC_Report_{TODAY}.xlsx"
DELISTED_FILENAME = f"Delisted_web_pids_{TODAY}.xlsx"

# ---------- UTILS ----------
def clean_sheet_name(name: str) -> str:
    """Sanitize Excel sheet names (remove invalid chars, limit to 31)."""
    return re.sub(r'[:\\/*?\[\]]', '_', str(name))[:31]

def fetch_query(client, sql):
    """Run SQL and return DataFrame (empty df on error)."""
    try:
        result = client.query(sql)
        df = pd.DataFrame(result.result_rows, columns=result.column_names)
        return df
    except Exception as e:
        print(f"❌ SQL error: {e}\nQuery:\n{sql[:200]}...")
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
#   - DATE(col) / DATE(NOW()) → toDate(col) / today()
#   - CURDATE()               → today()
#   - COALESCE(x, y)          → ifNull(x, y)
#   - NULLIF(x, 0)            → nullIf(x, 0)
#   - LOWER(x)                → lower(x)
#   - TRIM(x)                 → trim(x)
#   - CASE WHEN … END         → if(…) or multiIf(…) where simpler
#   - ABS(x)                  → abs(x)
#   - ROUND(x, n)             → round(x, n)
#   - Backtick aliases        → double-quote aliases
#   - rb_pdp_month            → rb_pdp_week
#   - rb_location             → rb_location_darkstore
queries = {}

# Master vs PDP Count
queries["Master vs PDP Count"] = """
SELECT
    a.platform_name,
    b.master_count,
    count() AS pdp_count,
    if(b.master_count = count(), 'True', 'False') AS remark
FROM mcvities.rb_pdp_week a
JOIN
(
    SELECT
        s.pf_id,
        s.count_web_pid * d.count_darkstore AS master_count
    FROM
    (
        SELECT
            pf_id,
            count() AS count_web_pid
        FROM mcvities.rb_sku_platform
        WHERE status = 1
        GROUP BY pf_id
    ) s
    LEFT JOIN
    (
        SELECT
            pf_id,
            count() AS count_darkstore
        FROM mcvities.rb_location_darkstore
        WHERE status = 1
        GROUP BY pf_id
    ) d
    ON s.pf_id = d.pf_id
) b
ON a.pf_id = b.pf_id
WHERE toDate(a.created_on) = today() - 1
GROUP BY
    a.platform_name,
    b.master_count
ORDER BY a.platform_name
"""

# Location wise OSA = 0
queries["Location wise osa 0"] = """
SELECT
    platform_name AS Platform,
    location_name AS Location,
    pincode AS Pincode,
    uniqExact(web_pid) AS Sku_Count,
    avgIf(osa, toDate(created_on) = today() - 1) AS Today_OSA,
    avgIf(osa, toDate(created_on) = today() - 2) AS Today_1_OSA,
    avgIf(osa, toDate(created_on) = today() - 3) AS Today_2_OSA,
    avgIf(osa, toDate(created_on) = today() - 4) AS Today_3_OSA,
    avgIf(osa, toDate(created_on) = today() - 5) AS Today_4_OSA
FROM rb_pdp_week
WHERE toDate(created_on) BETWEEN today() - 5 AND today() - 1
GROUP BY
    platform_name,
    pf_id,
    location_name,
    pincode
HAVING Today_OSA = 0
ORDER BY
    platform_name,
    location_name,
    pincode
"""

# Platform OSA Trend (15d)
queries["Platform OSA Trend (15d)"] = """
SELECT
    toDate(created_on)                                          AS report_date,
    round(avgIf(osa, pf_id = 1) * 100, 2)                     AS Amazon_OSA,
    round(avgIf(osa, pf_id = 2) * 100, 2)                     AS Blinkit_OSA,
    round(avgIf(osa, pf_id = 3) * 100, 2)                     AS Zepto_OSA,
    round(avgIf(osa, pf_id = 5) * 100, 2)                     AS Flipkart_OSA
FROM rb_pdp_week
WHERE toDate(created_on) BETWEEN today() - INTERVAL 15 DAY AND today()
GROUP BY toDate(created_on)
ORDER BY report_date DESC
"""

# Brand OSA Trend (15d)
queries["Brand OSA Trend (15d)"] = """
SELECT
    platform_name,
    brand_name,
    toDate(created_on)                  AS report_date,
    round(avg(osa) * 100, 2)            AS OSA
FROM rb_pdp_week
WHERE toDate(created_on) BETWEEN today() - INTERVAL 15 DAY AND today()
GROUP BY platform_name, brand_name, toDate(created_on)
ORDER BY platform_name, brand_name, report_date DESC
"""

# Location OSA Trend (15d)
queries["Location OSA Trend (15d)"] = """
SELECT
    platform_name,
    location_name,
    toDate(created_on)                  AS report_date,
    round(avg(osa) * 100, 2)            AS OSA
FROM rb_pdp_week
WHERE toDate(created_on) BETWEEN today() - INTERVAL 15 DAY AND today()
GROUP BY platform_name, location_name, toDate(created_on)
ORDER BY platform_name, location_name, report_date DESC
"""

# Blinkit Inventory Missing (instock)
queries["Blinkit Inventory Missing (instock)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    platform_name,
    web_pid,
    location_name,
    pincode,
    inventory,
    osa_remark
FROM rb_pdp_week
WHERE toDate(created_on) >= today() - INTERVAL 1 DAY
  AND pf_id = 2
  AND lower(osa_remark) = 'instock'
  AND (inventory IS NULL OR inventory = 0)
"""

# 1) instock flag (osa_remark) vs osa mismatch comparing last 2 days
queries["Instock vs OSA Mismatch (2d)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    pf_id,
    platform_name,
    web_pid,
    osa_remark,
    osa
FROM rb_pdp_week
WHERE toDate(created_on) IN (today() - INTERVAL 1 DAY, today() - INTERVAL 4 DAY)
  AND (
        (lower(osa_remark) = 'instock' AND osa = 0)
        OR
        (lower(osa_remark) != 'instock' AND osa = 1)
      )
"""

# 2) price_sp available but price_rp missing (last 2 days)
queries["Price_SP available but price_RP missing (2d)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    pf_id,
    platform_name,
    web_pid,
    price_sp,
    price_rp
FROM rb_pdp_week
WHERE toDate(created_on) >= today() - INTERVAL 1 DAY
  AND ifNull(price_sp, 0) > 0
  AND (price_rp IS NULL OR price_rp = 0)
"""

# 3) instock but selling price is 0 (last 2 days)
queries["Instock but price_sp = 0 (2d)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    pf_id,
    platform_name,
    web_pid,
    osa_remark,
    price_sp
FROM rb_pdp_week
WHERE toDate(created_on) >= today() - INTERVAL 1 DAY
  AND lower(osa_remark) = 'instock'
  AND (price_sp IS NULL OR price_sp = 0)
"""

# 4) price_rp available but price_sp missing (last 2 days)
queries["price_rp available but price_sp missing (2d)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    pf_id,
    platform_name,
    web_pid,
    price_rp,
    price_sp
FROM rb_pdp_week
WHERE toDate(created_on) >= today() - INTERVAL 3 DAY
  AND ifNull(price_rp, 0) > 0
  AND (price_sp IS NULL OR price_sp = 0)
"""

# 5) discount mismatch: price_variation vs computed discount (allow 2% tolerance) (2d)
queries["Discount Mismatch (2d)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    pf_id,
    platform_name,
    web_pid,
    price_rp,
    price_sp,
    price_variation,
    round(((price_rp - price_sp) / nullIf(price_rp, 0)) * 100, 2) AS expected_discount
FROM rb_pdp_week
WHERE toDate(created_on) >= today() - INTERVAL 3 DAY
  AND price_rp > 0
  AND abs(price_variation - round(((price_rp - price_sp) / nullIf(price_rp, 0)) * 100, 2)) > 2
"""

# 6) difference in rp and sp but discount is 0
queries["RP!=SP but discount 0 (2d)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    pf_id,
    platform_name,
    web_pid,
    price_rp,
    price_sp,
    price_variation
FROM rb_pdp_week
WHERE toDate(created_on) >= today() - INTERVAL 3 DAY
  AND price_rp IS NOT NULL
  AND price_sp IS NOT NULL
  AND price_rp != price_sp
  AND (price_variation IS NULL OR price_variation = 0)
"""

# 7) image URL should not be null if osa = 1
queries["Missing image_url when instock (2d)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    pf_id,
    platform_name,
    web_pid,
    osa,
    pdp_image_url
FROM rb_pdp_week
WHERE toDate(created_on) >= today() - INTERVAL 3 DAY
  AND osa = 1
  AND (pdp_image_url IS NULL OR trim(pdp_image_url) = '')
"""

# 8) pdp_page_url should not be null if osa = 1
queries["Missing pdp_page_url when instock (2d)"] = """
SELECT
    toDate(created_on)  AS crawl_date,
    pf_id,
    platform_name,
    web_pid,
    osa,
    pdp_page_url
FROM rb_pdp_week
WHERE toDate(created_on) >= today() - INTERVAL 3 DAY
  AND osa = 1
  AND (pdp_page_url IS NULL OR trim(pdp_page_url) = '')
"""

# 9) web_pids continuously OOS for last 7 days (exclude delisted)
queries["Continuously OOS 7 days (exclude delisted)"] = """
SELECT
    pf_id,
    platform_name,
    web_pid,
    COUNT(DISTINCT toDate(created_on)) AS oos_days
FROM rb_pdp_week
WHERE toDate(created_on) BETWEEN today() - INTERVAL 7 DAY AND today() - INTERVAL 1 DAY
  AND osa = 0
  AND lower(ifNull(osa_remark, '')) != 'delisted'
GROUP BY pf_id, platform_name, web_pid
HAVING oos_days = 7
"""

# 10) Missing Title: last 5 days but only if osa_ratio > 0
queries["Missing Title (last 5d, osa>0)"] = """
SELECT
    toDate(created_on)          AS crawl_date,
    pf_id,
    platform_name,
    COUNT(*)                    AS total_missing,
    round(sum(osa) / COUNT(*), 4) AS osa_ratio
FROM rb_pdp_week
WHERE (pdp_title_value = '' OR pdp_title_value IS NULL)
  AND toDate(created_on) BETWEEN today() - INTERVAL 5 DAY AND today() - INTERVAL 1 DAY
GROUP BY toDate(created_on), pf_id, platform_name
HAVING osa_ratio > 0
ORDER BY toDate(created_on) DESC
"""

# 11) OSA drop by >5% brand/platform (yesterday vs day-before-yesterday)
queries["OSA Drop >5% (brand/platform)"] = """
SELECT
    platform_name                                                                                           AS Platform,
    brand_name                                                                                              AS Brand,
    round(avgIf(osa, toDate(created_on) = today() - INTERVAL 1 DAY) * 100, 2)                            AS today_osa_pct,
    round(avgIf(osa, toDate(created_on) = today() - INTERVAL 2 DAY) * 100, 2)                            AS yesterday_osa_pct,
    round(
        (avgIf(osa, toDate(created_on) = today() - INTERVAL 1 DAY)
         - avgIf(osa, toDate(created_on) = today() - INTERVAL 2 DAY)) * 100,
    2)                                                                                                      AS osa_drop_pct
FROM rb_pdp_week
WHERE toDate(created_on) BETWEEN today() - INTERVAL 5 DAY AND today() - INTERVAL 1 DAY
GROUP BY pf_id, brand_name, platform_name
HAVING osa_drop_pct < -5
ORDER BY osa_drop_pct ASC
"""

# ---------- RUN QUERIES & COLLECT RESULTS ----------
results = {}
for name, sql in queries.items():
    df = fetch_query(client, sql)
    results[name] = df
    print(f"Executed: {name} -> rows: {len(df)}")

# ---------- CREATE Delisted workbook: distinct delisted web_pids per platform (last 1 day) ----------
delisted_sql = """
SELECT DISTINCT platform_name, pf_id, web_pid
FROM rb_pdp_week
WHERE toDate(created_on) = today() - INTERVAL 3 DAY
  AND lower(ifNull(osa_remark, '')) = 'delisted'
ORDER BY platform_name, web_pid
"""
df_delisted = fetch_query(client, delisted_sql)

# Build a dict {platform_name: df_of_web_pids}
delisted_sheets = {}
if not df_delisted.empty:
    for platform, group in df_delisted.groupby("platform_name"):
        delisted_sheets[platform] = group[["pf_id", "web_pid"]].drop_duplicates().reset_index(drop=True)
    print(f"Delisted platforms found: {list(delisted_sheets.keys())}")
else:
    print("No delisted web_pids found for last 1 day.")

# ---------- SAVE EXCEL REPORTS ----------
# Main QC report: each query -> sheet
with pd.ExcelWriter(QC_REPORT_FILENAME, engine="openpyxl") as writer:
    for name, df in results.items():
        safe = clean_sheet_name(name)
        try:
            df.to_excel(writer, sheet_name=safe, index=False)
        except Exception:
            safe2 = clean_sheet_name(safe[:28])
            pd.DataFrame().to_excel(writer, sheet_name=safe2, index=False)
print(f"✅ Main QC report saved to: {QC_REPORT_FILENAME}")

# Delisted workbook
if delisted_sheets:
    with pd.ExcelWriter(DELISTED_FILENAME, engine="openpyxl") as writer:
        for platform, dfp in delisted_sheets.items():
            sheet = clean_sheet_name(platform) or "Delisted"
            dfp.to_excel(writer, sheet_name=sheet[:31], index=False)
    print(f"✅ Delisted workbook saved to: {DELISTED_FILENAME}")
else:
    with pd.ExcelWriter(DELISTED_FILENAME, engine="openpyxl") as writer:
        pd.DataFrame([["No delisted web_pids found for last 1 day"]]).to_excel(writer, sheet_name="No_Delisted", index=False)
    print(f"✅ Delisted workbook (empty) saved to: {DELISTED_FILENAME}")

# ---------- BUILD HTML EMAIL BODY ----------
summary_rows = []
for name, df in results.items():
    if name == "Master vs PDP Count":
        if df.empty:
            cnt = 0
            status = "OK"
        else:
            if "remark" in df.columns:
                if all(df["remark"].astype(str).str.strip().str.lower() == "true"):
                    status = "OK"
                    cnt = 0
                else:
                    status = "ISSUE"
                    cnt = int((df["remark"].astype(str).str.strip().str.lower() != "true").sum())
            else:
                status = "UNKNOWN"
                cnt = len(df)
    else:
        cnt = len(df)
        status = "INFO" if "Trend" in name else ("ISSUE" if cnt > 0 else "OK")
    summary_rows.append((name, status, cnt))

html = f"""<html>
<head>
  <style>
    body {{ font-family: 'Segoe UI', Arial, sans-serif; background:#f4f7fb; color:#222; padding:20px; }}
    .card {{ background:white; border-radius:10px; max-width:900px; margin:auto; padding:20px; box-shadow:0 6px 18px rgba(0,0,0,0.08); }}
    h1 {{ color:#0047AB; margin-top:0; }}
    .summary {{ background:#e8f0fe; border-left:6px solid #0047AB; padding:12px; border-radius:6px; }}
    table.main {{ width:100%; border-collapse:collapse; margin-top:14px; }}
    th, td {{ border:1px solid #e1e8f5; padding:8px; text-align:left; }}
    th {{ background:#0047AB; color:white; }}
    tr:nth-child(even) {{ background:#fbfdff; }}
    .ok {{ color:#1a9b3a; font-weight:bold; }}
    .issue {{ color:#c0392b; font-weight:bold; }}
    .note {{ font-size:0.9em; color:#555; }}
    .smallpre {{ font-size:0.9em; color:#333; background:#f6f8fb; padding:6px; border-radius:4px; }}
    .toprow td {{ border:none; padding:4px; }}
    .check-preview {{ margin-top:8px; }}
  </style>
</head>
<body>
  <div class="card">
    <h1>🧾 Daily QC Summary — {TODAY}</h1>
    <div class="summary">
      <div class="note"><b>Total checks:</b> {len(results)} &nbsp;•&nbsp; <b>Main report:</b> {QC_REPORT_FILENAME} &nbsp;•&nbsp; <b>Delisted file:</b> {DELISTED_FILENAME}</div>
    </div>

    <h3 style="margin-bottom:4px;">Quick Summary</h3>
    <table class="main">
      <thead><tr><th>Check</th><th>Status</th><th>Issue rows</th></tr></thead>
      <tbody>
"""
for name, status, cnt in summary_rows:
    css = "ok" if status == "OK" else "issue"
    html += f"<tr><td>{name}</td><td class='{css}'>{status}</td><td>{cnt}</td></tr>\n"

html += """
      </tbody>
    </table>
    <p class="note">Note: "Master vs PDP Count" is considered OK when all platform rows have remark = True. Delisted SKUs are excluded from the 7-day continuous OOS check.</p>
    <hr style="border:none; border-top:1px solid #e6eefc; margin:16px 0;">
"""

for name, df in results.items():
    html += f"<h3>{name}</h3>"
    if df.empty:
        html += "<p class='ok'>✅ No issues found</p>"
    else:
        if name == "Master vs PDP Count":
            if "remark" in df.columns and all(df["remark"].astype(str).str.strip().str.lower() == "true"):
                html += "<p class='ok'>✅ All platform counts matched. No issue.</p>"
            else:
                html += "<p class='issue'>⚠️ Discrepancy found in Master vs PDP Count (platforms with mismatched counts shown below).</p>"
                if "remark" in df.columns:
                    bad = df[df["remark"].astype(str).str.strip().str.lower() != "true"]
                    html += bad.head(10).to_html(index=False, border=0)
                else:
                    html += df.head(10).to_html(index=False, border=0)
        else:
            html += f"<p class='issue'>⚠️ {len(df)} issue rows (showing top 5)</p>"
            html += df.head(5).to_html(index=False, border=0, classes="check-preview")
    html += "<br>"

html += """
    <p class="note">Generated by automated QC script.</p>
  </div>
</body>
</html>
"""

# ---------- SEND EMAIL WITH ATTACHMENTS ----------
msg = MIMEMultipart()
msg["From"] = EMAIL_SENDER
msg["To"] = ", ".join(EMAIL_RECEIVERS)
msg["Subject"] = f"[QC Alert] mcvities Ecom Data Quality — {TODAY}"
msg.attach(MIMEText(html, "html"))

if os.path.exists(QC_REPORT_FILENAME):
    with open(QC_REPORT_FILENAME, "rb") as f:
        part = MIMEApplication(f.read(), Name=os.path.basename(QC_REPORT_FILENAME))
        part["Content-Disposition"] = f'attachment; filename="{os.path.basename(QC_REPORT_FILENAME)}"'
        msg.attach(part)

if os.path.exists(DELISTED_FILENAME):
    with open(DELISTED_FILENAME, "rb") as f:
        part = MIMEApplication(f.read(), Name=os.path.basename(DELISTED_FILENAME))
        part["Content-Disposition"] = f'attachment; filename="{os.path.basename(DELISTED_FILENAME)}"'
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