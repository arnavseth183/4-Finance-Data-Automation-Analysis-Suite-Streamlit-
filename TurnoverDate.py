import streamlit as st
import pandas as pd
import io
import xlsxwriter

# ✅ Page setup
st.set_page_config(page_title="Turnover Report", layout="wide")
st.title("📊 Turnover Report with Top Dates, Unique Clients, and Full Records")

# ✅ Show required columns above uploader (clean, plain format)
st.caption("The uploaded CSV must contain the following columns (case-sensitive):")
st.markdown("🆔 **UCC**")
st.markdown("👤 **Client Name**")
st.markdown("📅 **Date** (Format: dd-mm-yyyy)")
st.markdown("💰 **Total Turnover** (numeric)")

# ✅ File name and uploader
file_name = st.text_input("📁 Enter output Excel filename (without .xlsx)", value="turnover_report")
uploaded_file = st.file_uploader("📂 Upload CSV File", type=["csv"])

if uploaded_file and file_name.strip():
    try:
        df = pd.read_csv(uploaded_file)

        required_columns = ['UCC', 'Client Name', 'Date', 'Total Turnover']
        if not all(col in df.columns for col in required_columns):
            st.error(f"❌ Missing required columns: {required_columns}")
        else:
            # ✅ Clean and process
            df['Date'] = pd.to_datetime(df['Date'], format='%d-%m-%Y', errors='coerce')
            df = df.dropna(subset=['Date'])

            df['Total Turnover'] = pd.to_numeric(df['Total Turnover'], errors='coerce')
            df = df.dropna(subset=['Total Turnover'])

            df['Month'] = df['Date'].dt.to_period('M')
            df['DateOnly'] = df['Date'].dt.date

            # ✅ Aggregate daily turnover
            daily_turnover = df.groupby('DateOnly')['Total Turnover'].sum().reset_index()
            daily_turnover['Month'] = pd.to_datetime(daily_turnover['DateOnly']).dt.to_period('M')

            # ✅ Extract Top 1/2/5 dates per month
            top_dates_dict = {1: [], 2: [], 5: []}
            for month in sorted(daily_turnover['Month'].unique()):
                month_df = daily_turnover[daily_turnover['Month'] == month]
                for rank in [1, 2, 5]:
                    top_dates = month_df.sort_values(by='Total Turnover', ascending=False).head(rank)
                    top_dates_dict[rank].extend(top_dates['DateOnly'].tolist())

            # ✅ Aggregate total turnover per client
            client_turnover = df.groupby(['UCC', 'Client Name'])['Total Turnover'].sum().reset_index()
            client_turnover = client_turnover.sort_values(by='Total Turnover', ascending=False)

            # ✅ Decide number of clients to select
            unique_count = len(client_turnover)
            if unique_count < 100:
                top_n = 25
            elif unique_count < 500:
                top_n = 50
            else:
                top_n = 75

            top_clients = client_turnover.head(top_n)
            top_client_uccs = set(top_clients['UCC'])

            # ✅ Create Excel file
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                workbook = writer.book

                # ✅ Sheet 1: Top N Unique Clients
                top_clients.to_excel(writer, sheet_name="Top N Unique Clients", index=False)

                # ✅ Sheets 2–4: TopN Clients on Top1/2/5 Dates
                for rank in [1, 2, 5]:
                    filtered = df[
                        df['UCC'].isin(top_client_uccs) &
                        df['DateOnly'].isin(top_dates_dict[rank])
                    ]
                    filtered['Date'] = filtered['Date'].dt.strftime('%d-%m-%Y')
                    filtered = filtered[['Date', 'UCC', 'Client Name', 'Total Turnover']]
                    writer_sheet_name = f"TopN Clients on Top{rank} Dates"
                    filtered.to_excel(writer, sheet_name=writer_sheet_name, index=False)

                # ✅ Sheets 5–7: Top 1/2/5 Dates per month
                for rank in [1, 2, 5]:
                    records = []
                    for month in sorted(daily_turnover['Month'].unique()):
                        month_df = daily_turnover[daily_turnover['Month'] == month]
                        top_dates = month_df.sort_values(by='Total Turnover', ascending=False).head(rank)
                        for _, row in top_dates.iterrows():
                            records.append({
                                'Month': str(month),
                                'Date': row['DateOnly'].strftime('%d-%m-%Y'),
                                'Total Turnover': row['Total Turnover']
                            })
                    pd.DataFrame(records).to_excel(writer, sheet_name=f"Top {rank} Dates", index=False)

            # ✅ Download Button
            st.success("✅ Excel file with all required sheets is ready!")
            st.download_button(
                label="📥 Download Excel File",
                data=output.getvalue(),
                file_name=f"{file_name.strip()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:
        st.error(f"❌ Error: {e}")

