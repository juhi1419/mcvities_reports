"""
McVitie's vs Nutrichoice Digestive - Average Selling Price benchmarking mailer.

Runs the ASP-by-location query against MySQL and emails an HTML table built
in the exact layout of the reference screenshot:

                McVitie's Digestive 959.1g   |   Nutrichoice Digestive 960g
Location        Blinkit   Swiggy   Zepto     |   Blinkit   Swiggy   Zepto

The table is sent as the email body itself (not an Excel attachment) -
a plain-text fallback is included for clients that can't render HTML.
"""

import argparse
import smtplib
import ssl
from datetime import date, timedelta
from email.message import EmailMessage

import pandas as pd
import pymysql

##############################################
# DB CONFIG
##############################################

DB_CONFIG = dict(
    host="35.154.40.23",
    user="juhi_user",
    password="juhi@1573H",
    database="Mcvities",
)

##############################################
# EMAIL CONFIG
##############################################

EMAIL_SENDER = "noreply@trailytics.com"
EMAIL_PASSWORD = "D(318433134375os"
EMAIL_RECEIVERS = [
    "juhi.g@trailytics.com"
]
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587

EMAIL_SUBJECT = "Average Selling Price Benchmarking | Digestive 959.1g"

MCVITIES_MRP = 199
NUTRICHOICE_MRP = 198

##############################################
# QUERY
##############################################

QUERY_ASP = """
SELECT
  location_name AS Location,

  /* ---------- McVitie's Digestive 959.1g ---------- */
  AVG(CASE
        WHEN web_pid = '94055'
         AND platform_name = 'blinkit'
        THEN price_sp
      END) AS `mcvities_blinkit`,

  AVG(CASE
        WHEN web_pid = 'JD3BU3QLZR'
         AND platform_name = 'instamart'
        THEN price_sp
      END) AS `mcvities_swiggy`,

  AVG(CASE
        WHEN web_pid = 'b004a8a7-269a-4d4a-91bc-046ff039d3e8'
         AND platform_name = 'zepto'
        THEN price_sp
      END) AS `mcvities_zepto`,

  /* ---------- Nutrichoice Digestive 960g ---------- */
  AVG(CASE
        WHEN web_pid = '392931'
         AND platform_name = 'blinkit'
        THEN price_sp
      END) AS `nutrichoice_blinkit`,

  AVG(CASE
        WHEN web_pid = 'QJO9COCRG9'
         AND platform_name = 'instamart'
        THEN price_sp
      END) AS `nutrichoice_swiggy`,

  AVG(CASE
        WHEN web_pid = 'f97d702e-e23e-4d80-a02b-6de19b6e7cdc'
         AND platform_name = 'zepto'
        THEN price_sp
      END) AS `nutrichoice_zepto`

FROM rb_pdp_week
WHERE created_on>='2026-10-19' and created_on<'2026-10-20'
  AND osa = 1
  AND (
    /* ---------- pf_id = 2 ---------- */
    (pf_id = 2 AND pincode IN (
      560008, 560103, 560015, 560100, 560071,   -- Bangalore
      110048, 110016, 110001, 110086, 110027,   -- Delhi
      122002, 122003, 122018, 122010, 122008,   -- Gurgaon
      500033, 500034, 500081, 500089, 501218,   -- Hyderabad
      700161, 700031, 700064, 700094, 700101,   -- Kolkata
      400018, 400076, 400069, 400058, 400049,   -- Mumbai
      411005, 411014, 411057, 411045, 411033    -- Pune
    ))
    /* ---------- pf_id = 3 ---------- */
    OR (pf_id = 3 AND pincode IN (
      560008, 560103, 560015, 560100, 560071,   -- Bangalore
      110048, 110016, 110085, 110086, 110027,   -- Delhi
      122002, 122003, 122018, 122010, 122008,   -- Gurgaon
      500033, 500034, 500081, 500089, 500100,   -- Hyderabad
      700161, 700031, 700064, 700094, 700101,   -- Kolkata
      400018, 400076, 400069, 400058, 400049,   -- Mumbai
      411039, 411014, 411057, 411045, 411033    -- Pune
    ))
    /* ---------- pf_id = 4 ---------- */
    OR (pf_id = 4 AND pincode IN (
      560008, 560103, 560015, 560100, 560071,   -- Bangalore
      110048, 110016, 110001, 110086, 110027,   -- Delhi
      122002, 122003, 122018, 122010, 122008,   -- Gurgaon
      500033, 500034, 500081, 500089, 500008,   -- Hyderabad
      700023, 700013, 700064, 700094, 700101,   -- Kolkata
      400018, 400076, 400069, 400058, 400049,   -- Mumbai
      411005, 411014, 411057, 411045, 411033    -- Pune
    ))
  )
GROUP BY location_name
ORDER BY location_name;
"""

# Ad-hoc single-cell spot-check (not run automatically - handy for QC'ing one
# location/platform value against the aggregated report above). Example:
#   debug_single_cell(web_pid="94055", location_name="Gurugram")
QUERY_SPOT_CHECK = """
SELECT AVG(price_sp)
FROM rb_pdp_week
WHERE DATE(created_on) = CURDATE() - INTERVAL 1 DAY
  AND web_pid = %s
  AND location_name = %s
"""

COLUMN_ORDER = [
    ("mcvities_blinkit", "mcvities_swiggy", "mcvities_zepto"),
    ("nutrichoice_blinkit", "nutrichoice_swiggy", "nutrichoice_zepto"),
]


##############################################
# DATA FETCH
##############################################

def fetch_asp_data():
    conn = pymysql.connect(**DB_CONFIG)
    try:
        df = pd.read_sql(QUERY_ASP, conn)
    finally:
        conn.close()
    return df


def debug_single_cell(web_pid, location_name):
    """Quick manual QC check for one location/web_pid, matching the
    aggregated report's WHERE clause. Not called automatically."""
    conn = pymysql.connect(**DB_CONFIG)
    try:
        with conn.cursor() as cur:
            cur.execute(QUERY_SPOT_CHECK, (web_pid, location_name))
            return cur.fetchone()[0]
    finally:
        conn.close()


##############################################
# HTML TABLE (matches the reference screenshot layout)
##############################################

def _fmt(value):
    if value is None or pd.isna(value):
        return "-"
    return f"{value:.0f}"


def build_html_table(df):
    header_fill = "#BDD7EE"
    border = "1px solid #000000"
    cell_style = f"border:{border}; padding:6px 10px; text-align:center; font-family:Calibri, Arial, sans-serif; font-size:13px;"
    header_style = cell_style + f"background-color:{header_fill}; font-weight:bold;"
    location_style = cell_style + "text-align:left; font-weight:bold; background-color:#FFFFFF;"

    html = [f'<table style="border-collapse:collapse; {cell_style}">']

    # Row 1: group headers
    html.append("<tr>")
    html.append(f'<th rowspan="2" style="{header_style}">Location</th>')
    html.append(f'<th colspan="3" style="{header_style}">McVitie\'s Digestive 959.1g</th>')
    html.append(f'<th colspan="3" style="{header_style}">Nutrichoice Digestive 960g</th>')
    html.append("</tr>")

    # Row 2: platform sub-headers
    html.append("<tr>")
    for _ in COLUMN_ORDER:
        html.append(f'<th style="{header_style}">Blinkit</th>')
        html.append(f'<th style="{header_style}">Swiggy</th>')
        html.append(f'<th style="{header_style}">Zepto</th>')
    html.append("</tr>")

    # Data rows
    for _, r in df.iterrows():
        html.append("<tr>")
        html.append(f'<td style="{location_style}">{r["Location"]}</td>')
        for group in COLUMN_ORDER:
            for col in group:
                html.append(f'<td style="{cell_style}">{_fmt(r[col])}</td>')
        html.append("</tr>")

    html.append("</table>")
    return "\n".join(html)


def build_email_body(df, report_date_str):
    table_html = build_html_table(df)

    intro = (
        "Hi Team,<br><br>"
        f"Please find below the live selling prices for McVitie's Digestive 959.1g (MRP: \u20b9{MCVITIES_MRP}) "
        f"and Nutrichoice Digestive 960g (MRP: \u20b9{NUTRICHOICE_MRP}) across Zepto, Blinkit, and Swiggy Instamart "
        f"for today ({report_date_str}):<br><br>"
    )
    closing = "<br><br>Thanks,"

    html_body = f"""\
<html>
  <body style="font-family:Calibri, Arial, sans-serif; font-size:14px;">
    {intro}
    {table_html}
    {closing}
  </body>
</html>
"""

    # Plain-text fallback for non-HTML mail clients
    plain_lines = [
        "Hi Team,",
        "",
        f"Please find below the live selling prices for McVitie's Digestive 959.1g (MRP: Rs.{MCVITIES_MRP}) "
        f"and Nutrichoice Digestive 960g (MRP: Rs.{NUTRICHOICE_MRP}) across Zepto, Blinkit, and Swiggy Instamart "
        f"for yesterday ({report_date_str}):",
        "",
        "Location | McVitie's Blinkit | McVitie's Swiggy | McVitie's Zepto | Nutrichoice Blinkit | Nutrichoice Swiggy | Nutrichoice Zepto",
    ]
    for _, r in df.iterrows():
        plain_lines.append(
            f'{r["Location"]} | {_fmt(r["mcvities_blinkit"])} | {_fmt(r["mcvities_swiggy"])} | {_fmt(r["mcvities_zepto"])} '
            f'| {_fmt(r["nutrichoice_blinkit"])} | {_fmt(r["nutrichoice_swiggy"])} | {_fmt(r["nutrichoice_zepto"])}'
        )
    plain_lines += ["", "Thanks,"]
    plain_body = "\n".join(plain_lines)

    return html_body, plain_body


##############################################
# EMAIL SEND
##############################################

def send_asp_email(html_body, plain_body):
    msg = EmailMessage()
    msg["Subject"] = EMAIL_SUBJECT
    msg["From"] = EMAIL_SENDER
    msg["To"] = ", ".join(EMAIL_RECEIVERS)
    msg.set_content(plain_body)
    msg.add_alternative(html_body, subtype="html")

    context = ssl.create_default_context()
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls(context=context)
        server.login(EMAIL_SENDER, EMAIL_PASSWORD)
        server.send_message(msg)

    print(f"Email sent to {', '.join(EMAIL_RECEIVERS)}")


##############################################
# MAIN
##############################################

def build_and_send(no_email=False):
    df = fetch_asp_data()
    print(f"Query returned {len(df)} rows")
    if df.empty:
        print("WARNING: query returned 0 rows - nothing to report.")

    # The query pulls "yesterday" (CURDATE() - INTERVAL 1 DAY) - use the same
    # date for the "for today (...)" line in the email.
    report_date = date.today() - timedelta(days=1)
    report_date_str = report_date.strftime("%d-%m-%Y")

    html_body, plain_body = build_email_body(df, report_date_str)

    if no_email:
        print(plain_body)
    else:
        send_asp_email(html_body, plain_body)


def main():
    parser = argparse.ArgumentParser(description="Send the McVitie's vs Nutrichoice ASP benchmarking email.")
    parser.add_argument("--no-email", action="store_true", help="Print the report instead of emailing it")
    args = parser.parse_args()
    build_and_send(no_email=args.no_email)


if __name__ == "__main__":
    main()