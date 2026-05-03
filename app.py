import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="National File Generator", layout="wide")

# ------------------ UI ------------------ #
st.markdown("""
    <style>
    .stApp {
        background-color: #0e2a47;
        color: white;
    }
    .stButton>button {
        background-color: #1f77b4;
        color: white;
        border-radius: 8px;
        height: 45px;
        width: 220px;
        font-size: 16px;
    }
    </style>
""", unsafe_allow_html=True)

st.title("📊 National File Generator")
st.write("Upload Central, South, and North files")
st.write("Auther: Muhammad UbaidUllah")

central_file = st.file_uploader("Upload Central File", type=["xlsx"])
south_file = st.file_uploader("Upload South File", type=["xlsx"])
north_file = st.file_uploader("Upload North File", type=["xlsx"])

# ------------------ COLUMN STANDARDIZATION ------------------ #
def standardize_columns(df):
    df.columns = df.columns.str.strip().str.lower()
    rename_map = {
        "store": "store",
        "stores": "store",
        "store name": "store",
        "sku": "sku",
        "skus": "sku",
        "sku code": "sku",
        "sku name": "sku_name",
        "status": "status",
        "region": "region",
        "city": "city",
        "account": "account"
    }
    df = df.rename(columns=rename_map)
    return df

# ------------------ KEY CREATION ------------------ #
def create_key(df):
    possible_cols = ["region", "city", "account", "store", "sku"]
    existing_cols = [col for col in possible_cols if col in df.columns]

    df["__key__"] = df[existing_cols].astype(str).agg("|".join, axis=1)
    return df

# ------------------ PROCESS SHEET ------------------ #
def process_sheet(central_df, south_df, north_df):

    central_df = standardize_columns(central_df)
    south_df = standardize_columns(south_df) if south_df is not None else None
    north_df = standardize_columns(north_df) if north_df is not None else None

    central_df = create_key(central_df)

    if south_df is not None:
        south_df = create_key(south_df)
        south_map = dict(zip(south_df["__key__"], south_df.get("status", "")))
    else:
        south_map = {}

    if north_df is not None:
        north_df = create_key(north_df)
        north_map = dict(zip(north_df["__key__"], north_df.get("status", "")))
    else:
        north_map = {}

    def fill_status(row):
        if pd.notna(row.get("status")) and row.get("status") != "":
            return row["status"]

        key = row["__key__"]

        if key in south_map and pd.notna(south_map[key]) and south_map[key] != "":
            return south_map[key]

        if key in north_map and pd.notna(north_map[key]) and north_map[key] != "":
            return north_map[key]

        return row.get("status")

    if "status" in central_df.columns:
        central_df["status"] = central_df.apply(fill_status, axis=1)

    return central_df.drop(columns=["__key__"])


# ------------------ MAIN PROCESS ------------------ #
if st.button("Generate National File"):

    if not central_file or not south_file or not north_file:
        st.error("Please upload all three files")
    else:
        try:
            output = BytesIO()
            writer = pd.ExcelWriter(output, engine='openpyxl')

            central_excel = pd.ExcelFile(central_file)
            south_excel = pd.ExcelFile(south_file)
            north_excel = pd.ExcelFile(north_file)

            central_sheets = central_excel.sheet_names

            for sheet in central_sheets:
                try:
                    central_df = pd.read_excel(central_file, sheet_name=sheet)

                    south_df = None
                    north_df = None

                    if sheet in south_excel.sheet_names:
                        south_df = pd.read_excel(south_file, sheet_name=sheet)

                    if sheet in north_excel.sheet_names:
                        north_df = pd.read_excel(north_file, sheet_name=sheet)

                    final_df = process_sheet(central_df, south_df, north_df)

                    # Restore original column format (capitalize)
                    final_df.columns = [col.upper() for col in final_df.columns]

                    final_df.to_excel(writer, sheet_name=sheet, index=False)

                except Exception as e:
                    st.warning(f"Sheet '{sheet}' processed with issue: {e}")

            writer.close()
            output.seek(0)

            st.success("✅ National File Generated Successfully!")

            st.download_button(
                label="📥 Download National File",
                data=output,
                file_name="National.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        except Exception as e:
            st.error(f"Error: {e}")