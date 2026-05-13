#############################
#
# Daily Vendor Volume Report
#
# Automated SQL -> Excel Reporting
#
# Features:
# - Detects missing reporting dates
# - Pulls daily vendor fuel volumes
# - Rebuilds MTD summary sheet
# - Applies Excel formatting
#
# Created by Josh Seljaas
#
#############################

import os
import logging
from datetime import datetime, timedelta

import pandas as pd
from sqlalchemy import create_engine
from openpyxl import load_workbook
from openpyxl.styles import Font


# ---------------- CONFIG ----------------

MASTER_FILE = os.getenv("MASTER_FILE", "DailyVendorVolume.xlsx")

SQL_SERVER = os.getenv("SQL_SERVER", "SERVER_NAME")
SQL_DATABASE = os.getenv("SQL_DATABASE", "Operations")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s"
)


# ---------------- SQL QUERY ----------------

def query_day(engine, target_date):
    """
    Query SQL Server for a single day's vendor gallons.
    Returns a pivoted dataframe row.
    """

    sql = f"""
    WITH base AS (

        SELECT

            CASE
                WHEN vendor_code IN ('A1','A2') THEN 'VendorA'
                WHEN vendor_code IN ('B1','B2') THEN 'VendorB'
                WHEN vendor_code IN ('C1') THEN 'VendorC'

                WHEN location_name LIKE 'Regional%'
                    OR vendor_code = 'R1'
                THEN 'RegionalVendor'

                WHEN vendor_code IN ('M1','M2')
                THEN 'MobileFuel'

                WHEN stop_code IN
                    ('1001','1002','1003','1004')
                THEN 'BulkFuel'

                ELSE 'Other'
            END AS Vendor,

            SUM(primary_gallons - adjustment_gallons + auxiliary_gallons)
                AS TotalGallons

        FROM operations.dbo.TRANSACTION_TABLE

        WHERE CONVERT(date, transaction_date) = '{target_date}'
            AND cancel_flag = 'N'

        GROUP BY

            CASE
                WHEN vendor_code IN ('A1','A2') THEN 'VendorA'
                WHEN vendor_code IN ('B1','B2') THEN 'VendorB'
                WHEN vendor_code IN ('C1') THEN 'VendorC'

                WHEN location_name LIKE 'Regional%'
                    OR vendor_code = 'R1'
                THEN 'RegionalVendor'

                WHEN vendor_code IN ('M1','M2')
                THEN 'MobileFuel'

                WHEN stop_code IN
                    ('1001','1002','1003','1004')
                THEN 'BulkFuel'

                ELSE 'Other'
            END
    )

    SELECT
        Vendor,
        SUM(TotalGallons) AS TotalGallons
    FROM base
    GROUP BY Vendor
    """

    df = pd.read_sql(sql, engine)

    if df.empty:
        return None

    # Pivot into single-row structure
    pivot = df.pivot_table(
        columns="Vendor",
        values="TotalGallons",
        aggfunc="sum",
        fill_value=0
    )

    pivot.insert(0, "TranDate", pd.to_datetime(target_date))

    vendors_with_pct = [
        "VendorA",
        "VendorB",
        "VendorC",
        "RegionalVendor",
        "Other"
    ]

    pivot["PctBase"] = pivot[vendors_with_pct].sum(axis=1)

    for vendor in vendors_with_pct:
        pivot[f"{vendor}_Pct"] = (
            pivot[vendor] / pivot["PctBase"]
        )

    vendor_cols = [
        c for c in pivot.columns
        if c not in ["TranDate", "PctBase"]
        and not c.endswith("_Pct")
    ]

    pivot["Total"] = pivot[vendor_cols].sum(axis=1)

    pivot.drop(columns=["PctBase"], inplace=True)

    return pivot


# ---------------- MTD SHEET ----------------

def rebuild_mtd_sheet(df_daily):
    """
    Rebuild Month-to-Date summary sheet.
    """

    df_daily["TranDate"] = pd.to_datetime(df_daily["TranDate"])

    today = datetime.now()

    df_mtd = df_daily[
        (df_daily["TranDate"].dt.month == today.month)
        &
        (df_daily["TranDate"].dt.year == today.year)
    ]

    if df_mtd.empty:
        return pd.DataFrame()

    vendors_with_pct = [
        "VendorA",
        "VendorB",
        "VendorC",
        "RegionalVendor",
        "Other"
    ]

    totals = df_mtd.sum(numeric_only=True)

    mtd_df = pd.DataFrame(
        columns=["Vendor", "Gallons", "Pct"]
    )

    for vendor in vendors_with_pct:

        pct_total = totals[vendors_with_pct].sum()

        mtd_df.loc[len(mtd_df)] = [
            vendor,
            totals.get(vendor, 0),
            totals.get(vendor, 0) / pct_total
        ]

    for vendor in totals.index:

        if (
            vendor not in vendors_with_pct
            and not vendor.endswith("_Pct")
            and vendor != "Total"
        ):

            mtd_df.loc[len(mtd_df)] = [
                vendor,
                totals[vendor],
                ""
            ]

    mtd_df.loc[len(mtd_df)] = [
        "Total",
        totals.get("Total", 0),
        ""
    ]

    return mtd_df


# ---------------- EXCEL FORMATTING ----------------

def format_workbook(file_path):

    wb = load_workbook(file_path)

    for sheet in wb.sheetnames:

        ws = wb[sheet]

        ws.freeze_panes = "A2"

        # Bold headers
        for cell in ws[1]:
            cell.font = Font(bold=True)

        # Auto-fit columns
        for col in ws.columns:

            max_len = 0
            col_letter = col[0].column_letter

            for cell in col:

                try:
                    length = len(str(cell.value))

                    if length > max_len:
                        max_len = length

                except:
                    pass

            ws.column_dimensions[col_letter].width = max_len + 2

        # Date formatting
        if sheet == "Daily":

            for cell in ws["A"][1:]:
                cell.number_format = "mm/dd/yyyy"

        # Number formatting
        for row in ws.iter_rows(min_row=2):

            for cell in row:

                if isinstance(cell.value, float):

                    if "Pct" in str(ws.cell(1, cell.column).value):
                        cell.number_format = "0.00%"

                    else:
                        cell.number_format = "#,##0"

    wb.save(file_path)


# ---------------- MAIN ----------------

def main():

    logging.info("Starting report process...")

    try:

        # SQL Connection
        engine = create_engine(
            f"mssql+pyodbc://{SQL_SERVER}/{SQL_DATABASE}"
            "?driver=ODBC+Driver+18+for+SQL+Server"
            "&TrustServerCertificate=yes"
        )

        # Load Excel
        df_daily = pd.read_excel(
            MASTER_FILE,
            sheet_name="Daily"
        )

        # Find missing dates
        last_date = df_daily["TranDate"].max().date()

        yesterday = (
            datetime.now() - timedelta(days=1)
        ).date()

        missing_dates = []

        dt = last_date + timedelta(days=1)

        while dt <= yesterday:
            missing_dates.append(dt)
            dt += timedelta(days=1)

        logging.info(f"Missing dates: {missing_dates}")

        # Query missing dates
        new_rows = []

        for target_date in missing_dates:

            row = query_day(engine, target_date)

            if row is not None:
                new_rows.append(row)

        # Append new data
        if new_rows:

            df_new = pd.concat(
                new_rows,
                ignore_index=True
            )

            df_daily = pd.concat(
                [df_daily, df_new],
                ignore_index=True
            )

            logging.info(
                f"Added {len(df_new)} new reporting rows."
            )

        else:
            logging.info("No missing dates found.")

        # Rebuild MTD
        df_mtd = rebuild_mtd_sheet(df_daily)

        # Write Excel
        with pd.ExcelWriter(
            MASTER_FILE,
            engine="openpyxl",
            mode="w"
        ) as writer:

            df_daily.to_excel(
                writer,
                sheet_name="Daily",
                index=False
            )

            df_mtd.to_excel(
                writer,
                sheet_name="MTD",
                index=False
            )

        logging.info("Excel file written.")

        # Apply formatting
        format_workbook(MASTER_FILE)

        logging.info("Formatting applied.")
        logging.info("Process completed successfully.")

    except Exception as e:

        logging.exception(
            f"Report process failed: {e}"
        )


# ---------------- RUN ----------------

if __name__ == "__main__":
    main()