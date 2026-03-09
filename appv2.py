import streamlit as st
import pandas as pd
from io import BytesIO

st.title("Petpooja + Purchase Report Merger")

# Upload sections
petpooja_files = st.file_uploader(
    "Upload Petpooja Reports",
    type=["xls", "xlsx"],
    accept_multiple_files=True
)

purchase_file = st.file_uploader(
    "Upload New Purchase Report",
    type=["xlsx"]
)

EXPECTED_COLUMNS = [
    'From','Invoice No.','PO Reference No.','Type',
    'Total (₹)','Payment','Paid Amount (₹)',
    'Invoice Date','Delivery Date','Status','Created By'
]

# -------------------------------------------------
# PETPOOJA READER
# -------------------------------------------------

def read_petpooja(file):

    file.seek(0)
    first_bytes = file.read(200)
    file.seek(0)

    try:

        if b"<html" in first_bytes.lower():

            content = file.read().decode("utf-8", errors="ignore")
            tables = pd.read_html(content)

            full_table = tables[0]

            location_name = (
                full_table.iloc[1, 1]
                if pd.notna(full_table.iloc[1, 1])
                else "Unknown"
            )

            df = full_table.iloc[4:].copy()
            df.columns = full_table.iloc[4]
            df = df.iloc[1:]
            df = df.iloc[:, 0:11]

        else:

            engine = "openpyxl" if file.name.endswith(".xlsx") else "xlrd"

            preview = pd.read_excel(file, header=None, nrows=2, engine=engine)

            location_name = (
                preview.iloc[1, 1]
                if pd.notna(preview.iloc[1, 1])
                else "Unknown"
            )

            file.seek(0)
            df = pd.read_excel(file, skiprows=4, engine=engine)

            df = df.iloc[:, 0:11]

        df = df.dropna(how="all")
        df.reset_index(drop=True, inplace=True)

        df["Location"] = location_name

        return df

    except Exception as e:
        st.error(f"Error processing {file.name}: {e}")
        return None


# -------------------------------------------------
# NEW PURCHASE REPORT READER
# -------------------------------------------------

def read_new_purchase(file):

    df = pd.read_excel(file, skiprows=5)

    df = df.rename(columns={
        "seller": "From",
        "Seller InvoiceNo": "Invoice No.",
        "Invoice No": "PO Reference No.",
        "Created By": "Created By",
        "Location": "Location",
        "Seller Invoice Date": "Invoice Date",
        "GRN Created At": "Delivery Date",
        "total": "Total (₹)"
    })

    # Keep only required columns
    df = df[
        [
            "From",
            "Invoice No.",
            "PO Reference No.",
            "Created By",
            "Location",
            "Invoice Date",
            "Delivery Date",
            "Total (₹)"
        ]
    ]

    # Add missing columns
    df["Type"] = ""
    df["Payment"] = ""
    df["Paid Amount (₹)"] = ""
    df["Status"] = ""

    # Reorder
    df = df[
        [
            "From",
            "Invoice No.",
            "PO Reference No.",
            "Type",
            "Total (₹)",
            "Payment",
            "Paid Amount (₹)",
            "Invoice Date",
            "Delivery Date",
            "Status",
            "Created By",
            "Location"
        ]
    ]

    return df


# -------------------------------------------------
# PROCESS FILES
# -------------------------------------------------

merged = []

if petpooja_files:

    for file in petpooja_files:

        df = read_petpooja(file)

        if df is not None:
            merged.append(df)

if purchase_file:

    df_purchase = read_new_purchase(purchase_file)
    merged.append(df_purchase)

# -------------------------------------------------
# MERGE + UNIQUE ID
# -------------------------------------------------

if merged:

    final_df = pd.concat(merged, ignore_index=True)

    final_df["Unique ID"] = (
        final_df["Invoice No."].fillna("").astype(str)
        + final_df["PO Reference No."].fillna("").astype(str)
    )

    cols = list(final_df.columns)

    cols.insert(
        cols.index("PO Reference No.") + 1,
        cols.pop(cols.index("Unique ID"))
    )

    final_df = final_df[cols]

    st.success("Merge Completed ✅")

    st.dataframe(final_df.head())

    buffer = BytesIO()
    final_df.to_excel(buffer, index=False)
    buffer.seek(0)

    st.download_button(
        "Download Merged Excel",
        buffer,
        "Merged_Output.xlsx"
    )