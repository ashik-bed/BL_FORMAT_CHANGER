import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Outstanding Report Formatter", layout="wide")
st.title("Business Loan Outstanding Formatter")

uploaded_file = st.file_uploader("Upload Outstanding Report (Excel/CSV)  (REMOVE THE 1ST EMPTY ROW FROM REPORT)", type=['xlsx', 'xls', 'csv'])

if uploaded_file:
    try:
        # Read Excel/CSV
        if uploaded_file.name.endswith('.xlsx'):
            df = pd.read_excel(uploaded_file, engine='openpyxl')
        elif uploaded_file.name.endswith('.xls'):
            df = pd.read_excel(uploaded_file, engine='xlrd')
        else:
            df = pd.read_csv(uploaded_file)
    except Exception as e:
        st.error(f"Error reading file: {e}")
        st.stop()

    if df is not None:
        # Correct target columns
        target_columns = [
            'Branch Name','New Account','Customer Name','Customer ID','Mobile Number',
            'Scheme Name','Saction Date','Loan Amount','EMI AMOUNT','Excess Amount','Total due',
            'Paid Installment','Pending Installment','Total Installment','Loan Past Due Days','Product Name',
            'Interest Rate','Principal OS','Interest OS','Principal Due','Interest Due',
            'Principal Not Due','Interest Not Due','Penal Amount','Charges Amount',
            'Total OS','Last Full Payment date','Last Payment date','Maturity Date',
            'NPA Type','NPA Date','EMI Start Date','EMI End Date','Asset Code','FLAG',
            'Future Amount','Next Paydate','Due Amount','Canvassed By','Branch Code','Old Account'
        ]

        # Strip column names
        df.columns = [str(c).strip() for c in df.columns]

        # Add missing columns as blank
        for col in target_columns:
            if col not in df.columns:
                df[col] = ""

        # Reorder columns
        df = df[target_columns]

        # Convert NPA Date to date only
        if 'NPA Date' in df.columns:
            df['NPA Date'] = pd.to_datetime(df['NPA Date'], errors='coerce').dt.date

        # Sort by Customer ID if exists
        if 'Customer ID' in df.columns:
            df = df.sort_values(by='Customer ID').reset_index(drop=True)

        st.success("Report processed successfully!")
        st.dataframe(df)

        # Convert dataframe to Excel for download
        def to_excel(df):
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Sheet1')
            return output.getvalue()

        excel_data = to_excel(df)

        st.download_button(
            label="Download Processed Report",
            data=excel_data,
            file_name="formatted_outstanding.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
