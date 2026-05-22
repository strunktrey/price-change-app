import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime
import io

st.set_page_config(page_title="JDA Price Change Tool", layout="wide")
st.title("📊 Price Change Detector → JDA / Tagify")
st.markdown("**Upload Previous and Current Month files**")

col1, col2 = st.columns(2)
with col1:
    prev_file = st.file_uploader("Previous Month File", type=["xlsx"])
with col2:
    curr_file = st.file_uploader("Current Month File", type=["xlsx"])

if prev_file and curr_file:
    with st.spinner("Processing... Please wait"):
        prev_df = pd.read_excel(prev_file, sheet_name="WOH")
        curr_df = pd.read_excel(curr_file, sheet_name="WOH")

        def clean_price(df):
            df = df.copy()
            df['Price'] = df['Post Off Retail'].fillna(df['Retail'])
            df['Price'] = pd.to_numeric(df['Price'], errors='coerce')
            return df

        prev_df = clean_price(prev_df)
        curr_df = clean_price(curr_df)

        def apply_filters(df):
            df = df[df['Product Status'].astype(str).str.upper().str.contains('ACTIVE', na=False)].copy()
            df = df[df['Sales Pointer'].astype(str).str.contains('11-Beer|15-NAs', case=False, na=False)]
            draft_mask = (
                df['Size Desc'].astype(str).str.contains('BBL|KEG|1/2|1/8|HALF|QUARTER', case=False, na=False) |
                df['Description'].astype(str).str.contains('BBL|KEG|1/2|1/8|HALF|QUARTER', case=False, na=False)
            )
            return df[~draft_mask]

        prev_df = apply_filters(prev_df)
        curr_df = apply_filters(curr_df)

        prev_df = prev_df.set_index('Item').drop_duplicates(keep='last')
        curr_df = curr_df.set_index('Item').drop_duplicates(keep='last')

        common = curr_df.index.intersection(prev_df.index)
        changes = curr_df.loc[common].copy()
        changes['Old_Price'] = prev_df.loc[common, 'Price']
        changes['Price_Change'] = changes['Price'] - changes['Old_Price']
        changes['Pct_Change'] = (changes['Price_Change'] / changes['Old_Price'] * 100).round(2)

        price_changes = changes[abs(changes['Price_Change']) > 0.01].copy()
        new_items = curr_df[~curr_df.index.isin(prev_df.index)].copy()

        new_items['Old_Price'] = np.nan
        new_items['Price_Change'] = np.nan
        new_items['Pct_Change'] = np.nan

        result = pd.concat([price_changes, new_items]).reset_index()

        def clean_upc(x):
            if pd.isna(x): return ""
            return str(x).strip().replace('-','').replace(' ','').zfill(12)[-12:]

        result['Clean_UPC'] = result['UPC Retail'].apply(clean_upc)

        jda = pd.DataFrame()
        jda['UPC'] = result['Clean_UPC']
        jda['Sub'] = result.get('Sub', '')
        jda['Name'] = result['Description'].astype(str) + " " + result['Size Desc'].astype(str)
        jda['Brand'] = result.get('Vinter_Brewer', result.get('Description', ''))
        jda['Package'] = result['Size Desc']
        jda['Price'] = result['Price'].round(2)
        jda['Price_Change'] = result['Price_Change'].apply(lambda x: f"+${x:.2f}" if x > 0 else f"${x:.2f}" if pd.notna(x) else "")

        jda = jda[jda['UPC'] != ""].drop_duplicates(subset=['UPC']).reset_index(drop=True)

        st.success(f"✅ {len(price_changes)} Price Changes + {len(new_items)} New Items")
        st.dataframe(jda, use_container_width=True)

        timestamp = datetime.now().strftime("%Y%m%d")
        output_name = f"JDA_Price_Changes_{timestamp}.xlsx"

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            jda.to_excel(writer, index=False, sheet_name="Singles")
        buffer.seek(0)

        st.download_button("📥 Download JDA File", buffer, output_name, type="primary")
