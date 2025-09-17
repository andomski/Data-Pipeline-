import os
import glob
import pandas as pd
import numpy as np
import sqlite3
from openpyxl import Workbook

def extract_data(data_folder):
    """Read all CSV and Excel files from the folder into one DataFrame."""
    all_files = glob.glob(os.path.join(data_folder, "*.csv")) + glob.glob(os.path.join(data_folder, "*.xlsx"))
    dataframes = []

    for file in all_files:
        if file.endswith(".csv"):
            df = pd.read_csv(file)
        else:
            df = pd.read_excel(file)
        dataframes.append(df)

    combined_df = pd.concat(dataframes, ignore_index=True)
    return combined_df

def transform_data(df):
    """Clean and transform the dataset."""
    df = df.drop_duplicates()

    df = df.dropna(subset=["Region", "Sales"])  
    df["Sales"] = df["Sales"].fillna(0) 

    df.columns = [col.strip().title() for col in df.columns]

    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")

    df["Revenue"] = df["Sales"] * df["Unit Price"]

    summary = df.groupby("Region")["Revenue"].sum().reset_index()

    return df, summary

def load_to_excel(summary, filename="clean_report.xlsx"):
    """Save the summary into an Excel file."""
    summary.to_excel(filename, index=False)
    print(f"✅ Excel report saved as {filename}")


def load_to_sqlite(df, db_name="sales_data.db"):
    """Save the cleaned dataset into SQLite database."""
    conn = sqlite3.connect(db_name)
    df.to_sql("sales", conn, if_exists="replace", index=False)
    conn.close()
    print(f"✅ Data loaded into SQLite DB: {db_name}")

def main():
    data_folder = "data"
    raw_data = extract_data(data_folder)
    print("✅ Extracted data:", raw_data.shape)

    clean_data, summary = transform_data(raw_data)
    print("✅ Transformed data:", clean_data.shape)

    load_to_excel(summary)
    load_to_sqlite(clean_data)


if __name__ == "__main__":
    main()
