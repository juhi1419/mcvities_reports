"""
McVitie's Key Metrics Mailer
============================
Pulls SOV + OSA from MySQL (rb_pdp / rb_kw), reads platform offtake files
(Blinkit, Instamart/Swiggy, Zepto, BigBasket), computes Campaign Offtakes
and RoAS, builds the "Snapshot of key metrices" table, and emails the
report in the exact format of the reference mailer.

Everything you're likely to need to change lives in the CONFIG section
below -- file paths, column names, the pf_id -> chain mapping, DB creds,
date windows, and SMTP settings. Nothing else needs touching for a normal
monthly run.

If you leave a platform's mtd_file / lsmd_file as an empty string (""),
that platform's Campaign Offtakes and RoAS will simply come back as 0
in the final table/email instead of crashing the script.

Run:
    pip install pandas openpyxl xlrd pymysql --break-system-packages
    python automate_mcvities_report.py
"""

import os
import smtplib
import ssl
from dataclasses import dataclass, field
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from typing import Dict, List, Optional

import pandas as pd

# ============================================================================
# CONFIG -- edit this section per run / per client
# ============================================================================

# ---- 1. Reporting windows (used only for labels in the email subject/body)
MTD_LABEL = "1st to 7th December, 2026"
LSMD_LABEL = "1st to 7th November, 2026"

# ---- 2. MySQL connection (used to run the SOV/OSA queries directly)
DB_CONFIG = {
    "host": "35.154.40.23",
    "port": 3306,
    "user": "juhi_user",
    "password": "juhi@1573H",
    "database": "Mcvities",
}

BRAND_ID = 1  # McVitie's brand_id in rb_pdp
KEYWORDS = ["Biscuit", "Digestive Biscuit", "Cookies", "Bisc"]  # rb_kw filter
BRAND_CRAWL_NAME = "McVitie's"  # brand_crawl value in rb_kw

# Date windows actually used inside the SQL (edit each period as needed).
OSA_MTD_RANGE = ("2026-12-01", "2026-12-07")
OSA_LSMD_RANGE = ("2026-11-01", "2026-11-07")
SOV_MTD_RANGE = ("2026-12-01", "2026-12-07")
SOV_LSMD_RANGE = ("2026-11-01", "2026-11-07")

# ---- 3. pf_id -> Chain mapping
# The SQL queries return one row per pf_id. Map each pf_id to the chain name
# used in the report table. Fill this in with your real pf_id values
# (e.g. from rb_platform / rb_sku_platform).
PF_ID_TO_CHAIN = {
    2: "Blinkit",
    5: "BigBasket",
    4: "Swiggy",
    3: "Zepto",
}

CHAIN_ORDER = ["Blinkit", "BigBasket", "Swiggy", "Zepto"]

# ---- 4. Offtake file inputs per platform
# Blinkit: workbook with two sheets, columns for direct/indirect sales and
# estimated budget consumed (summed across both sheets).
# Instamart/Swiggy, Zepto, BigBasket: single-sheet files (xlsx OR csv --
# read_table() below auto-detects by extension).
#
# Adjust `file`, `sheet`, and the column names to match your real exports.
#
# NOTE: leaving mtd_file / lsmd_file as "" (empty string) for any platform
# is fine -- compute_blinkit()/compute_simple() will skip the file read and
# return 0 for both offtake and RoAS for that period instead of crashing.

@dataclass
class BlinkitFiles:
    mtd_file: str
    lsmd_file: str
    # Confirmed against your real Blinkit export: sheet names are
    # uppercase with underscores, not "Product Listing" / "Product_Listing".
    sheets: List[str] = field(default_factory=lambda: ["PRODUCT_LISTING", "PRODUCT_RECOMMENDATION"])
    direct_sales_col: str = "Direct Sales"
    indirect_sales_col: str = "Indirect Sales"
    budget_col: str = "Estimated Budget Consumed"


@dataclass
class SimpleOfftakeFiles:
    mtd_file: str
    lsmd_file: str
    sheet: Optional[str] = 0  # first sheet by default (ignored for .csv)
    offtake_col: str = "Revenue"
    spend_col: str = "Spend"
    skiprows: int = 0  # metadata rows before the real header (CSV exports like Instamart's)


OFFTAKE_CONFIG = {
    "Blinkit": BlinkitFiles(
        mtd_file=r"C:\Users\hP\Downloads\Report_2026-12-01_to_2026-12-07.xls",
        lsmd_file=r"C:\Users\hP\Downloads\Report_2026-11-01_to_2026-11-07.xls",
    ),
    "Swiggy": SimpleOfftakeFiles(  # Swiggy Instamart
        mtd_file=r"",
        lsmd_file=r"",
        offtake_col="TOTAL_GMV",
        spend_col="TOTAL_BUDGET_BURNT",
        skiprows=6,  # Instamart's CSV export has 6 filter-summary rows before the real header
    ),
    "Zepto": SimpleOfftakeFiles(
        mtd_file=r"C:\Users\hP\Downloads\zepto(1-7dec).xlsx",
        lsmd_file=r"C:\Users\hP\Downloads\zepto(1-7nov).xlsx",
        offtake_col="Revenue",
        spend_col="Spend",
    ),
    "BigBasket": SimpleOfftakeFiles(
        mtd_file=r"",
        lsmd_file=r"",
        offtake_col="Ad Revenue",
        spend_col="Ad Spend",
    ),
}

# ---- 5. Email settings
SMTP_CONFIG = {
    "host": "smtp.office365.com",
    "port": 587,
    "user": "no-reply@trailytics.com",
    "password": "Noreply@9891",
}
EMAIL_FROM = "no-reply@trailytics.com"
EMAIL_TO = ["mohit.dutta@pladisglobal.com","niyati.jalota@pladisglobal.com",
                   "arun.rajawat@pladisglobal.com", "henish.kanani@pladisglobal.com","subhradip.som@pladisglobal.com",
                   "amit.arora@pladisglobal.com", "garvit.s@trailytics.com", "juhi.g@trailytics.com"]
# EMAIL_TO = ["juhi.g@trailytics.com"]
EMAIL_CC: List[str] = []
SEND_EMAIL = True  # flip to True once recipients are confirmed

# Local, OS-agnostic output path: writes next to this script instead of a
# Linux-only /mnt path (which doesn't exist on your Windows machine).
OUTPUT_HTML_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "mcvities_report_preview.html")

EMAIL_SUBJECT = "McVitie's Key Metrices Report (1st to 7th November,2026 and 1st to 7th December,2026)"

PLATFORM_LIST_FOR_BODY = ["Blinkit", "Zepto", "BigBasket", "Instamart"]

# ============================================================================
# SQL QUERIES (parameterized with the date ranges above)
# ============================================================================

OSA_QUERY = """
SELECT
    pf_id,
    ROUND(
        SUM(CASE WHEN created_on BETWEEN %(osa_mtd_start)s AND %(osa_mtd_end)s
                  AND osa_remark = 'INSTOCK' THEN 1 ELSE 0 END)
        /
        COUNT(CASE WHEN created_on BETWEEN %(osa_mtd_start)s AND %(osa_mtd_end)s
                    AND osa_remark IN ('INSTOCK','OOS','DELISTED') THEN 1 END),
        4
    ) AS osa_mtd,
    ROUND(
        SUM(CASE WHEN created_on BETWEEN %(osa_lsmd_start)s AND %(osa_lsmd_end)s
                  AND osa_remark = 'INSTOCK' THEN 1 ELSE 0 END)
        /
        COUNT(CASE WHEN created_on BETWEEN %(osa_lsmd_start)s AND %(osa_lsmd_end)s
                    AND osa_remark IN ('INSTOCK','OOS','DELISTED') THEN 1 END),
        4
    ) AS osa_lsmd
FROM rb_pdp
WHERE brand_id = %(brand_id)s
GROUP BY pf_id
ORDER BY pf_id;
"""

SOV_QUERY = """
SELECT
    pf_id,
    ROUND(
        SUM(CASE WHEN created_on BETWEEN %(sov_mtd_start)s AND %(sov_mtd_end)s
                  AND keyword_search_rank BETWEEN 1 AND 15
                  AND brand_crawl = %(brand_crawl)s THEN 1 ELSE 0 END)
        /
        COUNT(CASE WHEN created_on BETWEEN %(sov_mtd_start)s AND %(sov_mtd_end)s
                    AND keyword_search_rank BETWEEN 1 AND 15 THEN 1 END),
        4
    ) AS sov_mtd,
    ROUND(
        SUM(CASE WHEN created_on BETWEEN %(sov_lsmd_start)s AND %(sov_lsmd_end)s
                  AND keyword_search_rank BETWEEN 1 AND 15
                  AND brand_crawl = %(brand_crawl)s THEN 1 ELSE 0 END)
        /
        COUNT(CASE WHEN created_on BETWEEN %(sov_lsmd_start)s AND %(sov_lsmd_end)s
                    AND keyword_search_rank BETWEEN 1 AND 15 THEN 1 END),
        4
    ) AS sov_lsmd
FROM rb_kw
WHERE keyword IN %(keywords)s
GROUP BY pf_id
ORDER BY pf_id;
"""


# ============================================================================
# DATA FETCH
# ============================================================================

def fetch_sov_osa() -> pd.DataFrame:
    """Runs the OSA and SOV queries against MySQL and returns one row per chain."""
    import pymysql  # imported here so the rest of the script works w/o pymysql installed

    conn = pymysql.connect(**DB_CONFIG, cursorclass=pymysql.cursors.DictCursor)
    try:
        with conn.cursor() as cur:
            cur.execute(
                OSA_QUERY,
                {
                    "osa_mtd_start": OSA_MTD_RANGE[0], "osa_mtd_end": OSA_MTD_RANGE[1],
                    "osa_lsmd_start": OSA_LSMD_RANGE[0], "osa_lsmd_end": OSA_LSMD_RANGE[1],
                    "brand_id": BRAND_ID,
                },
            )
            osa_rows = cur.fetchall()

            cur.execute(
                SOV_QUERY,
                {
                    "sov_mtd_start": SOV_MTD_RANGE[0], "sov_mtd_end": SOV_MTD_RANGE[1],
                    "sov_lsmd_start": SOV_LSMD_RANGE[0], "sov_lsmd_end": SOV_LSMD_RANGE[1],
                    "brand_crawl": BRAND_CRAWL_NAME,
                    "keywords": tuple(KEYWORDS),
                },
            )
            sov_rows = cur.fetchall()
    finally:
        conn.close()

    osa_df = pd.DataFrame(osa_rows)
    sov_df = pd.DataFrame(sov_rows)
    merged = pd.merge(sov_df, osa_df, on="pf_id", how="outer")
    merged["Chain"] = merged["pf_id"].map(PF_ID_TO_CHAIN)
    return merged


def read_table(path: str, sheet=0, skiprows: int = 0) -> pd.DataFrame:
    """Reads .csv, .xls, or .xlsx transparently based on file extension.
    skiprows skips leading metadata rows before the real header row
    (e.g. Instamart's export has 6 filter-summary rows before the header)."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return pd.read_csv(path, skiprows=skiprows, low_memory=False)
    return pd.read_excel(path, sheet_name=sheet, skiprows=skiprows)


def compute_blinkit(cfg: BlinkitFiles, path: str) -> Dict[str, float]:
    # No file provided for this period -- report zeros instead of crashing.
    if not path:
        return {"offtake": 0.0, "roas": 0.0}

    direct = indirect = budget = 0.0
    for sheet in cfg.sheets:
        df = read_table(path, sheet=sheet)
        direct += df[cfg.direct_sales_col].sum()
        indirect += df[cfg.indirect_sales_col].sum()
        budget += df[cfg.budget_col].sum()
    offtake = direct + indirect
    roas = offtake / budget if budget else 0.0
    return {"offtake": offtake, "roas": roas}


def compute_simple(cfg: SimpleOfftakeFiles, path: str) -> Dict[str, float]:
    # No file provided for this period -- report zeros instead of crashing.
    if not path:
        return {"offtake": 0.0, "roas": 0.0}

    df = read_table(path, sheet=cfg.sheet, skiprows=cfg.skiprows)

    # Convert configured metrics to numeric values. This handles commas and
    # text/blank cells safely, preventing string concatenation in .sum().
    for col in (cfg.offtake_col, cfg.spend_col):
        df[col] = pd.to_numeric(
            df[col].astype(str).str.replace(",", "", regex=False).str.strip(),
            errors="coerce",
        ).fillna(0)

    offtake = df[cfg.offtake_col].sum()
    spend = df[cfg.spend_col].sum()
    roas = offtake / spend if spend else 0.0
    return {"offtake": float(offtake), "roas": float(roas)}

def fetch_offtake_roas() -> pd.DataFrame:
    rows = []
    for chain, cfg in OFFTAKE_CONFIG.items():
        if isinstance(cfg, BlinkitFiles):
            mtd = compute_blinkit(cfg, cfg.mtd_file)
            lsmd = compute_blinkit(cfg, cfg.lsmd_file)
        else:
            mtd = compute_simple(cfg, cfg.mtd_file)
            lsmd = compute_simple(cfg, cfg.lsmd_file)
        rows.append({
            "Chain": chain,
            "Campaign Offtakes MTD": mtd["offtake"],
            "Campaign Offtakes LSMD": lsmd["offtake"],
            "RoAS MTD": round(mtd["roas"], 2),
            "RoAS LSMD": round(lsmd["roas"], 2),
        })
    return pd.DataFrame(rows)


# ============================================================================
# BUILD SNAPSHOT TABLE
# ============================================================================

def build_snapshot() -> pd.DataFrame:
    sov_osa = fetch_sov_osa()
    offtake_roas = fetch_offtake_roas()

    snapshot = pd.merge(sov_osa, offtake_roas, on="Chain", how="right")
    snapshot["Chain"] = pd.Categorical(snapshot["Chain"], categories=CHAIN_ORDER, ordered=True)
    snapshot = snapshot.sort_values("Chain").reset_index(drop=True)

    snapshot = snapshot.rename(columns={
        "sov_mtd": "SOV MTD", "sov_lsmd": "SOV LSMD",
        "osa_mtd": "OSA MTD", "osa_lsmd": "OSA LSMD",
    })

    return snapshot[[
        "Chain", "SOV MTD", "SOV LSMD", "OSA MTD", "OSA LSMD",
        "Campaign Offtakes MTD", "Campaign Offtakes LSMD",
        "RoAS MTD", "RoAS LSMD",
    ]]


# ============================================================================
# HTML RENDERING (matches the reference mailer's look)
# ============================================================================

def fmt_pct(x) -> str:
    return f"{x * 100:.2f}%" if pd.notnull(x) else "-"


def fmt_num(x) -> str:
    return f"{x:,.0f}" if pd.notnull(x) else "-"


def fmt_roas(x) -> str:
    return f"{x:.2f}" if pd.notnull(x) else "-"


def render_table_html(df: pd.DataFrame) -> str:
    header_cols = ["Chain", "SOV MTD", "SOV LSMD", "OSA MTD", "OSA LSMD",
                   "Campaign Offtakes MTD", "Campaign Offtakes LSMD", "RoAS MTD", "RoAS LSMD"]

    thead = "".join(
        f'<th style="border:1px solid #999;background:#D9D9D9;padding:6px 10px;'
        f'font-family:Calibri,Arial,sans-serif;font-size:12px;">{c}</th>'
        for c in header_cols
    )

    rows_html = ""
    for _, r in df.iterrows():
        cells = [
            r["Chain"],
            fmt_pct(r["SOV MTD"]), fmt_pct(r["SOV LSMD"]),
            fmt_pct(r["OSA MTD"]), fmt_pct(r["OSA LSMD"]),
            fmt_num(r["Campaign Offtakes MTD"]), fmt_num(r["Campaign Offtakes LSMD"]),
            fmt_roas(r["RoAS MTD"]), fmt_roas(r["RoAS LSMD"]),
        ]
        tds = "".join(
            f'<td style="border:1px solid #999;padding:6px 10px;'
            f'font-family:Calibri,Arial,sans-serif;font-size:12px;text-align:center;">{c}</td>'
            for c in cells
        )
        rows_html += f"<tr>{tds}</tr>"

    caption = (
        '<tr><td colspan="9" style="background:#FFE699;text-align:center;'
        'font-family:Calibri,Arial,sans-serif;font-weight:bold;padding:6px;">'
        "Snapshot of key metrices</td></tr>"
    )

    return (
        '<table style="border-collapse:collapse;">'
        f"{caption}<tr>{thead}</tr>{rows_html}</table>"
    )


def render_email_body(table_html: str) -> str:
    platforms_bullets = "".join(f"<li>{p}</li>" for p in ["Share of Voice (SOV)",
                                                           "On-Shelf Availability (OSA)",
                                                           "Campaign Offtakes",
                                                           "RoAS"])
    platform_names = ", ".join(PLATFORM_LIST_FOR_BODY[:-1]) + f" and {PLATFORM_LIST_FOR_BODY[-1]}"

    return f"""
    <html>
    <body style="font-family:Calibri,Arial,sans-serif;font-size:13px;color:#000;">
        <p>Hi Team,</p>
        <p>Please find shared the <b>MTD ({MTD_LABEL})</b> and
        <b>LSMD ({LSMD_LABEL})</b> performance metrics for
        <b>{platform_names}</b>, covering the following KPIs:</p>
        <ul>{platforms_bullets}</ul>
        {table_html}
        <p>Kindly review and let us know if you need any further breakdowns or clarifications.</p>
        <p>Best regards</p>
    </body>
    </html>
    """


# ============================================================================
# SEND EMAIL
# ============================================================================

def send_email(html_body: str):
    msg = MIMEMultipart("alternative")
    msg["Subject"] = EMAIL_SUBJECT
    msg["From"] = EMAIL_FROM
    msg["To"] = ", ".join(EMAIL_TO)
    if EMAIL_CC:
        msg["Cc"] = ", ".join(EMAIL_CC)
    msg.attach(MIMEText(html_body, "html"))

    recipients = EMAIL_TO + EMAIL_CC
    context = ssl.create_default_context()
    with smtplib.SMTP(SMTP_CONFIG["host"], SMTP_CONFIG["port"]) as server:
        server.starttls(context=context)
        server.login(SMTP_CONFIG["user"], SMTP_CONFIG["password"])
        server.sendmail(EMAIL_FROM, recipients, msg.as_string())


# ============================================================================
# MAIN
# ============================================================================

def main():
    snapshot = build_snapshot()
    table_html = render_table_html(snapshot)
    body_html = render_email_body(table_html)

    os.makedirs(os.path.dirname(OUTPUT_HTML_PATH), exist_ok=True)
    with open(OUTPUT_HTML_PATH, "w", encoding="utf-8") as f:
        f.write(body_html)
    print(f"Preview written to {OUTPUT_HTML_PATH}")

    if SEND_EMAIL:
        send_email(body_html)
        print(f"Email sent to {EMAIL_TO}")
    else:
        print("SEND_EMAIL is False -- preview only, no email sent.")


if __name__ == "__main__":
    main()

