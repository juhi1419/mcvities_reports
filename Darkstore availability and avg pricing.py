"""
McVitie's Quick Commerce Dashboard - automated report generator.

Runs the two dashboard queries against MySQL and writes the results into the
existing "Quick Commerce Dashboard_McVitie's" template, in the exact cells the
template already uses. Formulas (the % columns) are left untouched.
"""

import argparse
import sys
import smtplib
import ssl
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
import pymysql
from openpyxl import load_workbook

##############################################
# CONFIG
##############################################

DB_CONFIG = dict(
    host="35.154.40.23",
    user="juhi_user",
    password="juhi@1573H",
    database="Mcvities",
)

TEMPLATE_PATH_DEFAULT = r"C:\Users\hP\Downloads\mcvities KT\mcvities KT\Quick Commerce Dashboard_McVitie's (2) (1).xlsx"
OUTPUT_PATH_DEFAULT = "McVities_Report.xlsx"

##############################################
# EMAIL CONFIG
##############################################

EMAIL_SENDER = "noreply@trailytics.com"
EMAIL_PASSWORD = "D(318433134375os"
EMAIL_RECEIVERS = ["mohit.dutta@pladisglobal.com","niyati.jalota@pladisglobal.com",
                   "arun.rajawat@pladisglobal.com", "henish.kanani@pladisglobal.com","subhradip.som@pladisglobal.com",
                   "amit.arora@pladisglobal.com", "garvit.s@trailytics.com", "akshuti.m@trailytics.com", "juhi.g@trailytics.com"]
# EMAIL_RECEIVERS = ["juhi.g@trailytics.com"]


SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587

EMAIL_SUBJECT = "Availability & Pricing Benchmarking and Dark Store Availability"
EMAIL_BODY = """Hi Team,

Please find attached the Excel file for your reference.

* Sheet 1 contains Availability & Pricing Benchmarking (MTD)
* Sheet 2 contains Dark Store Availability

Kindly review the sheets and let me know if you have any questions or need any additional information.

Thanks & regards,
Team Trailytics"""

##############################################
# QUERIES
##############################################

QUERY_SHEET1 = """
SELECT
    platform_name AS Platform,

    CASE
        WHEN brand_name = "McVitie's" THEN 'pladis'
        ELSE brand_name
    END AS Brand,

    ROUND(
        AVG(CASE
            WHEN brand_category_name = 'Cookies' THEN osa
        END) * 100, 2
    ) AS Cookies_OSA,

    ROUND(
        AVG(CASE
            WHEN brand_category_name = 'Cookies' AND osa = 1
            THEN price_sp
        END), 2
    ) AS Cookies_AvgPrice_INR,

    ROUND(
        AVG(CASE
            WHEN brand_category_name = 'Cookies' AND osa = 1
            THEN price_variation
        END), 2
    ) AS Cookies_AvgDiscount,

    ROUND(
        AVG(CASE
            WHEN brand_category_name = 'Healthy-digestive' THEN osa
        END) * 100, 2
    ) AS Digestive_OSA,

    ROUND(
        AVG(CASE
            WHEN brand_category_name = 'Healthy-digestive' AND osa = 1
            THEN price_sp
        END), 2
    ) AS Digestive_AvgPrice_INR,

    ROUND(
        AVG(CASE
            WHEN brand_category_name = 'Healthy-digestive' AND osa = 1
            THEN price_variation
        END), 2
    ) AS Digestive_AvgDiscount

FROM rb_pdp
WHERE created_on >= "2026-10-01" and created_on<"2026-10-10" 
  AND brand_category_name IN ('Cookies', 'Healthy-digestive')
  AND brand_name IN (
        "McVitie's",
        'pladis',
        'Britannia',
        'Parle',
        'Sunfeast',
        'Cremica',
        'Unibic'
  )

GROUP BY
    platform_name,
    CASE
        WHEN brand_name = "McVitie's" THEN 'pladis'
        ELSE brand_name
    END

ORDER BY
    platform_name,
    FIELD(
        CASE
            WHEN brand_name = "McVitie's" THEN 'pladis'
            ELSE brand_name
        END,
        'pladis',
        'Britannia',
        'Parle',
        'Sunfeast',
        'Cremica',
        'Unibic'
    );
"""

QUERY_SHEET2 = """
SELECT
    CASE
        WHEN pf_id = 2 AND web_pid = '302515' THEN 'Digs 448g'
        WHEN pf_id = 2 AND web_pid = '94055' THEN 'Digs 959.1g'
        WHEN pf_id = 2 AND web_pid = '17312' THEN 'Digs 108g'
        WHEN pf_id = 2 AND web_pid = '549839' THEN 'Coconut 528g'
        WHEN pf_id = 2 AND web_pid = '499909' THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 2 AND web_pid = '499910' THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 2 AND web_pid = '669066' THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 2 AND web_pid = '676188' THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 2 AND web_pid = '712353' THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 2 AND web_pid = '549838' THEN 'Cashew Almond 560g'

        WHEN pf_id = 3 AND web_pid = 'fb6c2b19-2b03-4346-927d-9b70e4c074a3' THEN 'Digs 448g'
        WHEN pf_id = 3 AND web_pid = 'b004a8a7-269a-4d4a-91bc-046ff039d3e8' THEN 'Digs 959.1g'
        WHEN pf_id = 3 AND web_pid = '5b782f7d-3a17-43d3-881f-453cbabc2a9f' THEN 'Digs 108g'
        WHEN pf_id = 3 AND web_pid = '54e4bd42-1d33-4d47-a0dc-3d396888ac9a' THEN 'Coconut 528g'
        WHEN pf_id = 3 AND web_pid = '663e52cc-e7f9-485a-bae9-64bfacf3edc1' THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 3 AND web_pid = 'bc3b754a-7793-44c2-8edf-247b1b44d6e5' THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 3 AND web_pid = '3cb36fb0-18eb-41de-b1f4-3f8863dd271d' THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 3 AND web_pid = 'b317cbc9-7074-4c6c-9091-8fd1a612f4dd' THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 3 AND web_pid = '189edcaf-807e-4401-8ff4-111144a39b59' THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 3 AND web_pid = 'f32068d9-c9b8-4d37-b80d-e6cb36d7b975' THEN 'Cashew Almond 560g'

        WHEN pf_id = 4 AND UPPER(web_pid) = 'TRA4BJEACL' THEN 'Digs 448g'
        WHEN pf_id = 4 AND UPPER(web_pid) = 'JD3BU3QLZR' THEN 'Digs 959.1g'
        WHEN pf_id = 4 AND UPPER(web_pid) = '16EB17CPW9' THEN 'Digs 108g'
        WHEN pf_id = 4 AND UPPER(web_pid) = '8OCRK6TG0G' THEN 'Coconut 528g'
        WHEN pf_id = 4 AND UPPER(web_pid) = 'PDXN0NWNU4' THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 4 AND UPPER(web_pid) = '9729N0ZMJY' THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 4 AND UPPER(web_pid) = 'JW4SC2UIU9' THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 4 AND UPPER(web_pid) = 'SBPQ0WUDMW' THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 4 AND UPPER(web_pid) = 'EAL7CK463W' THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 4 AND UPPER(web_pid) = '9DLMWQFZBS' THEN 'Cashew Almond 560g'

        WHEN pf_id = 5 AND web_pid = '40056216' THEN 'Digs 448g'
        WHEN pf_id = 5 AND web_pid = '40056215' THEN 'Digs 959.1g'
        WHEN pf_id = 5 AND web_pid = '100500640' THEN 'Digs 108g'
        WHEN pf_id = 5 AND web_pid = '40326854' THEN 'Coconut 528g'
        WHEN pf_id = 5 AND web_pid = '40225407' THEN 'Hobnobs Oats 153.8g'
        WHEN pf_id = 5 AND web_pid = '40279439' THEN 'Hobnobs Chocochip 153.8g'
        WHEN pf_id = 5 AND web_pid = '40355529' THEN 'Digestive Vanilla Cream 100g'
        WHEN pf_id = 5 AND web_pid = '40355530' THEN 'Digestive Vanilla Cream 400g'
        WHEN pf_id = 5 AND web_pid = '40359227' THEN 'Hobnobs Hazelnut 75g'
        WHEN pf_id = 5 AND web_pid = '40326853' THEN 'Cashew Almond 560g'
        ELSE 'Unknown'
    END AS product_name,

    pf_id,
    web_pid,

    COUNT(DISTINCT
        CASE
            WHEN pf_id IN (2,3,4,5) THEN location_id
            ELSE pincode
        END
    ) AS total_darkstore_count,

    COUNT(DISTINCT
        CASE
            WHEN osa_remark IN ('oos','instock') THEN location_id
        END
    ) AS listing_count,

    COUNT(DISTINCT
        CASE
            WHEN osa_remark = 'instock' THEN location_id
        END
    ) AS availability_count,

    ROUND(
        COUNT(DISTINCT CASE WHEN osa_remark='instock' THEN location_id END) * 100.0 /
        NULLIF(
            COUNT(DISTINCT CASE WHEN osa_remark IN ('oos','instock') THEN location_id END),
            0
        ),
        2
    ) AS availability_percentage

FROM rb_pdp_week

WHERE DATE(created_on) = CURDATE()-1

AND (
       (pf_id = 2 AND web_pid IN (
            '302515','94055','17312','549839','499909',
            '499910','669066','676188','712353','549838'
       ))
    OR (pf_id = 3 AND web_pid IN (
            'fb6c2b19-2b03-4346-927d-9b70e4c074a3',
            'b004a8a7-269a-4d4a-91bc-046ff039d3e8',
            '5b782f7d-3a17-43d3-881f-453cbabc2a9f',
            '54e4bd42-1d33-4d47-a0dc-3d396888ac9a',
            '663e52cc-e7f9-485a-bae9-64bfacf3edc1',
            'bc3b754a-7793-44c2-8edf-247b1b44d6e5',
            '3cb36fb0-18eb-41de-b1f4-3f8863dd271d',
            'b317cbc9-7074-4c6c-9091-8fd1a612f4dd',
            '189edcaf-807e-4401-8ff4-111144a39b59',
            'f32068d9-c9b8-4d37-b80d-e6cb36d7b975'
       ))
    OR (pf_id = 4 AND UPPER(web_pid) IN (
            'TRA4BJEACL','JD3BU3QLZR','16EB17CPW9',
            '8OCRK6TG0G','PDXN0NWNU4','9729N0ZMJY',
            'JW4SC2UIU9','SBPQ0WUDMW','EAL7CK463W',
            '9DLMWQFZBS'
       ))
    OR (pf_id = 5 AND web_pid IN (
            '40056216','40056215','100500640',
            '40326854','40225407','40279439',
            '40355529','40355530','40359227',
            '40326853'
       ))
)

GROUP BY
    pf_id,
    web_pid

ORDER BY
    pf_id,
    product_name;
"""

##############################################
# TEMPLATE LAYOUT (matches the uploaded workbook exactly)
##############################################

PLATFORM_MAP = {2: "Blinkit", 4: "Swiggy", 3: "Zepto", 5: "Big Basket"}

BRAND_MAP = {
    "pladis": "pladis",
    "Britannia": "Britannia",
    "Parle": "Parle",
    "Sunfeast": "ITC Sunfeast",
    "Cremica": "Cremica",
    "Unibic": "Unibic",
}

BRAND_ORDER = ["pladis", "Britannia", "Parle", "ITC Sunfeast", "Cremica", "Unibic"]

SHEET1_START_ROWS = {"Blinkit": 5, "Swiggy": 11, "Zepto": 17, "Big Basket": 23}

PLATFORM_NAME_ALIASES = {
    "blinkit": "Blinkit",
    "swiggy": "Swiggy",
    "swiggyinstamart": "Swiggy",
    "instamart": "Swiggy",
    "zepto": "Zepto",
    "bigbasket": "Big Basket",
    "big basket": "Big Basket",
}


def normalize_platform(raw_name):
    key = str(raw_name).strip().lower().replace(" ", "")
    if key not in PLATFORM_NAME_ALIASES:
        raise KeyError(
            f"Unrecognized platform_name from DB: {raw_name!r}. "
            f"Add it to PLATFORM_NAME_ALIASES in the script."
        )
    return PLATFORM_NAME_ALIASES[key]

SHEET2_PRODUCT_ROWS = {
    "Cashew Almond 560g": 4,
    "Coconut 528g": 5,
    "Digestive Vanilla Cream 100g": 6,
    "Digestive Vanilla Cream 400g": 7,
    "Digs 108g": 8,
    "Digs 448g": 9,
    "Digs 959.1g": 10,
    "Hobnobs Chocochip 153.8g": 11,
    "Hobnobs Hazelnut 75g": 12,
    "Hobnobs Oats 153.8g": 13,
}
SHEET2_LISTING_ROW_OFFSET = 12

SHEET2_PLATFORM_COLUMNS = {
    2: ("B", "C"),
    4: ("E", "F"),
    3: ("H", "I"),
    5: ("K", "L"),
}


##############################################
# DATA FETCH
##############################################

def fetch_data():
    conn = pymysql.connect(**DB_CONFIG)
    try:
        df1 = pd.read_sql(QUERY_SHEET1, conn)
        df2 = pd.read_sql(QUERY_SHEET2, conn)
    finally:
        conn.close()
    return df1, df2


##############################################
# WORKBOOK WRITE
##############################################

def write_sheet1(ws, df1):
    for _, r in df1.iterrows():
        platform = normalize_platform(r["Platform"])
        brand = BRAND_MAP[r["Brand"]]
        row = SHEET1_START_ROWS[platform] + BRAND_ORDER.index(brand)

        ws[f"C{row}"] = brand

        # OSA columns: the query already returns these as percentage values
        # (e.g. 80.37, not 0.8037) - matching the template's own convention.
        # Write the raw value as-is and format the cell to show a "%" sign,
        # instead of dividing by 100.
        d_cell = ws[f"D{row}"]
        d_cell.value = r["Cookies_OSA"] if pd.notna(r["Cookies_OSA"]) else None
        d_cell.number_format = '0.00"%"'

        ws[f"E{row}"] = r["Cookies_AvgPrice_INR"]
        f_cell = ws[f"F{row}"]
        f_cell.value = r["Cookies_AvgDiscount"] if pd.notna(r["Cookies_AvgDiscount"]) else None
        f_cell.number_format = '0.00"%"'

        g_cell = ws[f"G{row}"]
        g_cell.value = r["Digestive_OSA"] if pd.notna(r["Digestive_OSA"]) else None
        g_cell.number_format = '0.00"%"'

        ws[f"H{row}"] = r["Digestive_AvgPrice_INR"]
        i_cell = ws[f"I{row}"]
        i_cell.value = r["Digestive_AvgDiscount"] if pd.notna(r["Digestive_AvgDiscount"]) else None
        i_cell.number_format = '0.00"%"'


def write_sheet2(ws, df2):
    for _, r in df2.iterrows():
        if r["product_name"] not in SHEET2_PRODUCT_ROWS:
            continue
        availability_row = SHEET2_PRODUCT_ROWS[r["product_name"]]
        listing_row = availability_row + SHEET2_LISTING_ROW_OFFSET

        universe_col, metric_col = SHEET2_PLATFORM_COLUMNS[r["pf_id"]]

        ws[f"{universe_col}{availability_row}"] = r["total_darkstore_count"]
        ws[f"{metric_col}{availability_row}"] = r["availability_count"]

        ws[f"{universe_col}{listing_row}"] = r["total_darkstore_count"]
        ws[f"{metric_col}{listing_row}"] = r["listing_count"]


##############################################
# EMAIL
##############################################

def send_report_email(attachment_path):
    msg = EmailMessage()
    msg["Subject"] = EMAIL_SUBJECT
    msg["From"] = EMAIL_SENDER
    msg["To"] = ", ".join(EMAIL_RECEIVERS)
    msg.set_content(EMAIL_BODY)

    attachment_path = Path(attachment_path)
    with open(attachment_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=attachment_path.name,
        )

    context = ssl.create_default_context()
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls(context=context)
        server.login(EMAIL_SENDER, EMAIL_PASSWORD)
        server.send_message(msg)

    print(f"Email sent to {', '.join(EMAIL_RECEIVERS)} with attachment {attachment_path.name}")


def build_report(template_path, output_path, df1=None, df2=None):
    if df1 is None or df2 is None:
        df1, df2 = fetch_data()

    print(f"Sheet1 query returned {len(df1)} rows")
    print(f"Sheet2 query returned {len(df2)} rows")
    if df1.empty or df2.empty:
        print("WARNING: one of the queries returned 0 rows - the workbook will be saved "
              "with no new values written, i.e. unchanged from the template.")
    else:
        print(df1.head())
        print(df2.head())

    wb = load_workbook(template_path)
    write_sheet1(wb["Sheet 1"], df1)
    write_sheet2(wb["Sheet 2"], df2)
    wb.save(output_path)
    print(f"Report generated: {output_path}")


##############################################
# CLI
##############################################

def main():
    parser = argparse.ArgumentParser(description="Generate the McVitie's quick-commerce dashboard report.")
    parser.add_argument("--template", default=TEMPLATE_PATH_DEFAULT, help="Path to the template workbook")
    parser.add_argument("--output", default=OUTPUT_PATH_DEFAULT, help="Path to write the filled report to")
    parser.add_argument("--no-email", action="store_true", help="Generate the report but skip sending the email")
    args = parser.parse_args()

    build_report(args.template, args.output)

    if not args.no_email:
        send_report_email(args.output)


if __name__ == "__main__":
    main()