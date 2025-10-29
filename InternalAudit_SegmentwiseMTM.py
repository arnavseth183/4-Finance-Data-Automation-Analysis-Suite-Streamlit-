import streamlit as st
import pandas as pd
from datetime import datetime
import io

st.set_page_config(page_title="📁 Fund Ledger Processor", layout="centered")
st.title("📊 Fund Ledger Processor")

# Convert datetime to Excel serial number
def to_excel_date(dt):
    base = datetime(1899, 12, 30)
    return int((dt - base).days)

# Process and enrich the DataFrame
def process_dataframe(df, settle_col):
    df['_parsed_settle_date'] = pd.to_datetime(df[settle_col], errors='coerce')
    df = df.dropna(subset=['UCC', '_parsed_settle_date']).reset_index(drop=True)
    df['fixedCode'] = df['UCC'].astype(str) + df['_parsed_settle_date'].apply(to_excel_date).astype(str)
    df[settle_col] = df['_parsed_settle_date'].dt.strftime('%d-%m-%Y')  # ✅ dd-mm-yyyy
    df.drop(columns=['_parsed_settle_date'], inplace=True)

    cols = ['fixedCode'] + [col for col in df.columns if col != 'fixedCode']
    df = df[cols]

    df['EOD Blnce'] = [
        df.loc[i, 'Balance (Rs.)'] if (i == len(df)-1 or df.loc[i, 'fixedCode'] != df.loc[i+1, 'fixedCode']) else 'N/A'
        for i in range(len(df))
    ]
    last_values = {}
    for i in reversed(range(len(df))):
        fc = df.loc[i, 'fixedCode']
        val = df.loc[i, 'EOD Blnce']
        if val != 'N/A':
            last_values[fc] = val
        elif fc in last_values:
            df.at[i, 'EOD Blnce'] = last_values[fc]

    df['Date'] = pd.to_datetime(df['Date'], errors='coerce').dt.strftime('%d-%m-%Y')  # ✅ dd-mm-yyyy
    df['Credit (Rs.)'] = pd.to_numeric(df['Credit (Rs.)'].astype(str).str.replace(',', '', regex=False), errors='coerce')
    df['Debit (Rs.)'] = pd.to_numeric(df['Debit (Rs.)'].astype(str).str.replace(',', '', regex=False), errors='coerce')
    df['EOD Blnce Numeric'] = pd.to_numeric(df['EOD Blnce'].astype(str).str.replace(',', '', regex=False), errors='coerce')

    def compute_clear_balance(row):
        try:
            if (str(row['Transaction Type']).strip().upper() == 'RECEIPT' and
                str(row['Date']).strip() != str(row[settle_col]).strip()):
                return row['EOD Blnce Numeric'] - row['Credit (Rs.)']
            else:
                return row['EOD Blnce Numeric']
        except:
            return row['EOD Blnce Numeric']

    def compute_peak_ledger_balance(row):
        try:
            if str(row['Transaction Type']).strip().upper() == 'PAYMENT':
                return row['EOD Blnce Numeric'] + row['Debit (Rs.)']
            else:
                return row['EOD Blnce Numeric']
        except:
            return row['EOD Blnce Numeric']

    df['Clear Balance'] = df.apply(compute_clear_balance, axis=1)
    df['Peak Ledger Balance'] = df.apply(compute_peak_ledger_balance, axis=1)
    df.drop(columns=['EOD Blnce Numeric'], inplace=True)

    return df

# File upload
uploaded_file = st.file_uploader("📂 Upload Fund Ledger CSV", type="csv")

if uploaded_file:
    try:
        df = pd.read_csv(uploaded_file, dtype=str)
        df.columns = df.columns.str.strip()
        df = df.loc[:, ~df.columns.str.contains('^Unnamed')]

        required_cols = ['UCC', 'Client Name', 'Balance (Rs.)', 'Transaction Type',
                         'Clearing Corporation(CC)', 'Credit (Rs.)', 'Debit (Rs.)', 'Segment', 'Date']
        settle_col = next((col for col in df.columns if 'Settlement' in col and 'Date' in col), None)

        if settle_col is None or not all(col in df.columns for col in required_cols):
            st.error("❌ Required columns missing.")
        else:
            cc_list = sorted(df['Clearing Corporation(CC)'].dropna().unique())
            seg_list = sorted(df['Segment'].dropna().unique())

            selected_cc = st.selectbox("🏦 Select Clearing Corporation(CC):", cc_list)
            selected_seg = st.selectbox("📈 Select Segment:", seg_list)
            top_n = st.number_input("🔢 Enter how many top BILL debits to include per UCC", min_value=1, max_value=20, value=5, step=1)

            if st.button("🚀 Process File"):
                # Full processed version for Sheet1
                df_proc = process_dataframe(df.copy(), settle_col)

                # Filtered version for Sheets 2-4
                filtered_df = df[
                    (df['Clearing Corporation(CC)'] == selected_cc) &
                    (df['Segment'] == selected_seg)
                ].copy()

                if filtered_df.empty:
                    st.warning("⚠️ No data found for selected CC and Segment.")
                else:
                    df_proc_filtered = process_dataframe(filtered_df.copy(), settle_col)

                    # Sheet2: DebitPayment
                    temp = df_proc_filtered.copy()
                    temp['EOD Blnce Numeric'] = pd.to_numeric(temp['EOD Blnce'].astype(str).str.replace(',', '', regex=False), errors='coerce')
                    debit_payment = temp[
                        (temp['Transaction Type'].str.upper() == 'PAYMENT') &
                        (temp['EOD Blnce Numeric'] < 0)
                    ].copy()
                    debit_payment.drop(columns=['EOD Blnce Numeric'], inplace=True)

                    # Sheet3: Bill Records & Top 25 Negative Net
                    bill_df = df_proc_filtered[
                        (df_proc_filtered['Clearing Corporation(CC)'].str.upper() == selected_cc.upper()) &
                        (df_proc_filtered['Transaction Type'].str.upper() == 'BILL')
                    ].copy()
                    bill_df['net'] = bill_df['Credit (Rs.)'] - bill_df['Debit (Rs.)']
                    net_summary = bill_df.groupby(['UCC', 'Client Name'], as_index=False)['net'].sum()
                    net_summary = net_summary[net_summary['net'] < 0]
                    net_summary_sorted = net_summary.sort_values(by='net', ascending=True).head(25)
                    total_net = net_summary_sorted['net'].sum()
                    total_row = pd.DataFrame([{'UCC': 'TOTAL', 'net': total_net}])
                    spacer = pd.DataFrame([{}])
                    sheet3_combined = pd.concat([net_summary_sorted, spacer, total_row], ignore_index=True)

                    # Sheet4: Top BILL Debits per UCC
                    negative_net_uccs = net_summary_sorted['UCC'].unique()
                    top_debits_df = df_proc_filtered[
                        (df_proc_filtered['UCC'].isin(negative_net_uccs)) &
                        (df_proc_filtered['Transaction Type'].str.upper() == 'BILL') &
                        (df_proc_filtered['Clearing Corporation(CC)'].str.upper() == selected_cc.upper())
                    ].copy()
                    top_debits_df = top_debits_df[top_debits_df['Debit (Rs.)'] > 0]
                    top_debits_df = (
                        top_debits_df.sort_values(by=['UCC', 'Debit (Rs.)'], ascending=[True, False])
                        .groupby('UCC', group_keys=False)
                        .head(top_n)
                    )
                    top_debits_df = top_debits_df[['UCC', 'Client Name', 'Date', 'Debit (Rs.)']]  # ✅ removed fixedCode

                    # Output Excel file
                    output = io.BytesIO()
                    filename = f"{selected_cc}_{selected_seg}_fund_ledger.xlsx".replace(" ", "_")

                    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                        # Sheet1
                        df_proc.to_excel(writer, index=False, sheet_name='EODLedger')
                        workbook = writer.book
                        ws1 = writer.sheets['EODLedger']
                        format_green = workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100'})
                        for row_idx, val in enumerate(df_proc['EOD Blnce'], start=1):
                            if val != 'N/A':
                                col_idx = df_proc.columns.get_loc("EOD Blnce")
                                ws1.write(row_idx, col_idx, val, format_green)

                        # Other sheets
                        debit_payment.to_excel(writer, index=False, sheet_name='DebitPayment')
                        sheet3_combined.to_excel(writer, index=False, sheet_name='BillSheet')
                        top_debits_df.to_excel(writer, index=False, sheet_name='TopDebitsForNegativeNetClients')

                    output.seek(0)
                    st.download_button(
                        label="📥 Download Final Excel with All 4 Sheets",
                        data=output,
                        file_name=filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

    except Exception as e:
        st.error(f"❌ Error occurred while processing:\n\n{type(e).__name__}: {e}")
else:
    st.info("👆 Please upload a valid fund ledger CSV file.")
