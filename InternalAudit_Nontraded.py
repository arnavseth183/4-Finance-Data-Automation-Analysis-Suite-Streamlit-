import pandas as pd
import streamlit as st
import re
from datetime import datetime
from io import StringIO, BytesIO
import csv
import chardet
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

st.set_page_config(page_title="Trial Balance + UCC + Fund Ledger", layout="centered")
st.title("📊 Trial Balance → UCC → Fund Ledger Tool (Multiple Input Support)")

st.markdown("### 📂 Step 1: How many Trial Balance files do you want to upload?")
n_files = st.number_input("Enter number of Trial Balance files:", min_value=1, max_value=10, value=1, step=1)

trial_files = []
for i in range(n_files):
    st.markdown(f"#### 📑 Trial Balance CSV {i+1} must include these headers:")
    st.markdown("- `A/c Code`\n- `Account Head Name`\n- `Net`")
    uploaded = st.file_uploader(f"Upload Trial Balance CSV {i+1}", type=["csv"], key=f"trial_{i}")
    trial_files.append(uploaded)

st.markdown("### 📂 Step 2: Upload UCC File (.csv)")
st.markdown("#### 📑 UCC CSV must include these headers:")
st.markdown("- `CLIENT CD`\n- `AGR_DT`")
ucc_file = st.file_uploader("Upload UCC CSV", type=["csv"])

ucc_month_texts = []

if all(trial_files) and ucc_file:
    ucc_df = pd.read_csv(ucc_file)
    ucc_df.columns = ucc_df.columns.str.strip().str.upper()

    if not all(col in ucc_df.columns for col in ["CLIENT CD", "AGR_DT"]):
        st.error("❌ Missing columns in UCC file. Required: CLIENT CD, AGR_DT")
    else:
        ucc_df['CLIENT CD'] = ucc_df['CLIENT CD'].astype(str).str.strip()
        ucc_df = ucc_df.drop_duplicates(subset="CLIENT CD")
        ucc_df['AGR_DT'] = pd.to_datetime(ucc_df['AGR_DT'], errors='coerce', dayfirst=True)
        ucc_df = ucc_df[ucc_df['AGR_DT'].notna()]

        ucc_months = ucc_df['AGR_DT'].dt.month.unique()
        ucc_month_texts = [datetime(1900, m, 1).strftime('%B') + f" ({m:02})" for m in sorted(ucc_months)]
        st.info("📅 Predicted AGR_DT Months in UCC File: " + ", ".join(ucc_month_texts))

        st.markdown("### 📂 Step 3: Upload Fund Ledger File (.csv or .txt)")
        st.markdown("#### 📑 Fund Ledger must include these headers:")
        st.markdown("- `UCC`\n- `Transaction Type`\n- `Date`\n- `Credit (Rs.)`\n- `Debit (Rs.)`")
        fund_file = st.file_uploader("Upload Fund Ledger", type=["csv", "txt"])

        if fund_file:
            raw_fund = fund_file.read()
            encoding = chardet.detect(raw_fund)["encoding"]
            decoded = raw_fund.decode(encoding)
            try:
                delim = csv.Sniffer().sniff("\n".join(decoded.splitlines()[:5])).delimiter
            except:
                delim = ","
            fund_df = pd.read_csv(StringIO(decoded), delimiter=delim, dtype=str)
            fund_df.columns = fund_df.columns.str.strip()

            col_map = {col.lower(): col for col in fund_df.columns}
            required_fund_cols = ["ucc", "transaction type", "date", "credit (rs.)", "debit (rs.)"]
            missing_cols = [col for col in required_fund_cols if col not in col_map]
            if missing_cols:
                st.error("❌ Fund Ledger must contain: " + ", ".join([col.title() for col in required_fund_cols]))
            else:
                fund_df.rename(columns={
                    col_map["ucc"]: "UCC",
                    col_map["transaction type"]: "Transaction Type",
                    col_map["date"]: "Date",
                    col_map["credit (rs.)"]: "Credit (Rs.)",
                    col_map["debit (rs.)"]: "Debit (Rs.)"
                }, inplace=True)

                fund_df['UCC'] = fund_df['UCC'].astype(str).str.strip()
                fund_df['Transaction Type'] = fund_df['Transaction Type'].str.upper().str.strip()
                fund_df['Date'] = pd.to_datetime(fund_df['Date'], errors='coerce', dayfirst=True)
                fund_df['Credit (Rs.)'] = pd.to_numeric(fund_df['Credit (Rs.)'], errors='coerce')
                fund_df['Debit (Rs.)'] = pd.to_numeric(fund_df['Debit (Rs.)'], errors='coerce')
                fund_df = fund_df[fund_df['Date'].notna()]

                output = BytesIO()
                wb = Workbook()
                ws_main = wb.active
                ws_main.title = "Placeholder"

                for idx, trial_file in enumerate(trial_files):
                    if trial_file is None:
                        continue
                    try:
                        trial_file.seek(0)
                        lines = trial_file.read().decode("utf-8").splitlines()
                        date_string = None
                        for line in lines[:10]:
                            match = re.search(r'\d{2}-\d{2}-\d{4}', line)
                            if match:
                                date_string = match.group()
                                break

                        if not date_string:
                            st.warning(f"⚠️ Trial File {idx+1}: No date found in first 10 lines.")
                            continue

                        base_date = datetime.strptime(date_string, "%d-%m-%Y")
                        detected_month = base_date.month
                        detected_year = base_date.year
                        month_name = base_date.strftime("%B")
                        next_month = (detected_month % 12) + 1
                        next_year = detected_year + 1 if next_month == 1 else detected_year

                        st.markdown(f"📅 **File {idx+1}: Detected Month** → **{month_name} ({detected_month:02})**")

                        header_index = None
                        for i, line in enumerate(lines):
                            if "A/c Code" in line and "Account Head Name" in line:
                                header_index = i
                                break

                        if header_index is None:
                            st.warning(f"⚠️ Trial File {idx+1}: Required headers not found.")
                            continue

                        trial_df = pd.read_csv(StringIO("\n".join(lines[header_index:])))
                        trial_df.columns = trial_df.columns.str.strip()

                        if not all(col in trial_df.columns for col in ["A/c Code", "Account Head Name", "Net"]):
                            st.warning(f"⚠️ Trial File {idx+1}: Missing essential columns.")
                            continue

                        trial_df['A/c Code'] = trial_df['A/c Code'].astype(str).str.strip()
                        trial_df['Net'] = pd.to_numeric(trial_df['Net'], errors='coerce')

                        merged_df = pd.merge(trial_df, ucc_df, left_on="A/c Code", right_on="CLIENT CD", how="inner")
                        sheet1_df = merged_df[merged_df['Net'] > 0][['A/c Code', 'Account Head Name', 'Net', 'AGR_DT']]
                        valid_uccs = sheet1_df['A/c Code'].astype(str).unique()

                        matched_fund_df = fund_df[
                            (fund_df['UCC'].isin(valid_uccs)) & (fund_df['Transaction Type'] == 'BILL')
                        ]
                        uccs_to_exclude = matched_fund_df['UCC'].unique()
                        sheet2_df = sheet1_df[~sheet1_df['A/c Code'].isin(uccs_to_exclude)].copy()
                        sheet3_df = sheet2_df.copy()

                        receipt_df = fund_df[
                            (fund_df['UCC'].isin(sheet3_df['A/c Code'])) &
                            (fund_df['Transaction Type'] == 'RECEIPT') &
                            (fund_df['Date'].dt.month == detected_month) &
                            (fund_df['Date'].dt.year == detected_year)
                        ]
                        receipt_grouped = receipt_df.groupby('UCC', as_index=False)['Credit (Rs.)'].sum()
                        sheet4_df = pd.merge(sheet3_df, receipt_grouped, left_on='A/c Code', right_on='UCC', how='left')
                        sheet4_df = sheet4_df[['A/c Code', 'Account Head Name', 'Net', 'AGR_DT', 'Credit (Rs.)']]

                        bill_next_df = fund_df[
                            (fund_df['UCC'].isin(sheet4_df['A/c Code'])) &
                            (fund_df['Transaction Type'] == 'BILL') &
                            (fund_df['Date'].dt.month == next_month) &
                            (fund_df['Date'].dt.year == next_year)
                        ][['UCC', 'Date']].drop_duplicates('UCC')

                        payment_next_df = fund_df[
                            (fund_df['UCC'].isin(sheet4_df['A/c Code'])) &
                            (fund_df['Transaction Type'] == 'PAYMENT') &
                            (fund_df['Date'].dt.month == next_month) &
                            (fund_df['Date'].dt.year == next_year)
                        ]
                        payment_grouped = payment_next_df.groupby('UCC', as_index=False).agg({
                            'Date': 'first', 'Debit (Rs.)': 'sum'
                        })

                        sheet5_df = sheet4_df.copy()
                        sheet5_df = pd.merge(sheet5_df, bill_next_df.rename(columns={'Date': 'M+1 Tr Date'}),
                                             left_on='A/c Code', right_on='UCC', how='left')
                        sheet5_df = pd.merge(sheet5_df, payment_grouped.rename(columns={'Date': 'M+1 Pymt Trade', 'Debit (Rs.)': 'M+1 Pymt Amt'}),
                                             left_on='A/c Code', right_on='UCC', how='left')

                        sheet5_df.drop(columns=['UCC_x', 'UCC_y'], inplace=True, errors='ignore')
                        sheet5_df['AGR_DT'] = pd.to_datetime(sheet5_df['AGR_DT'], errors='coerce').dt.strftime('%d-%m-%Y')
                        sheet5_df['M+1 Tr Date'] = pd.to_datetime(sheet5_df['M+1 Tr Date'], errors='coerce').dt.strftime('%d-%m-%Y')
                        sheet5_df['M+1 Pymt Trade'] = pd.to_datetime(sheet5_df['M+1 Pymt Trade'], errors='coerce').dt.strftime('%d-%m-%Y')

                        sheet5_df.columns = ['UCC', 'Name', 'Net Balance', 'Agr_Dt', 'Receipt', 'M+1 Tr Date', 'M+1 Pymt Trade', 'M+1 Pymt Amt']

                        sheet_name = f"{month_name}_Final"
                        ws = wb.create_sheet(title=sheet_name)
                        for row in dataframe_to_rows(sheet5_df, index=False, header=True):
                            ws.append(row)

                    except Exception as e:
                        st.error(f"❌ Error processing Trial File {idx+1}: {e}")

                # Remove placeholder
                if "Placeholder" in wb.sheetnames:
                    del wb["Placeholder"]

                # Hide all non-final sheets (if any accidentally present)
                for ws in wb.worksheets:
                    if not ws.title.lower().endswith("_final"):
                        ws.sheet_state = 'hidden'
                    else:
                        ws.sheet_state = 'visible'

                wb.save(output)
                output.seek(0)

                st.download_button(
                    label="🗅 Download Excel (Multi-Trial Summary)",
                    data=output,
                    file_name="final_output_multi_trial.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
