import streamlit as st
import pandas as pd
import re
import io
import difflib
from openpyxl import Workbook
from openpyxl.styles import PatternFill

# Page config
st.set_page_config(page_title="UCC vs Backoffice Comparator", layout="centered")
st.title("📊 UCC vs Backoffice Data Comparison Tool")

# ✅ Display required columns
st.subheader("📄 Required Columns for Uploads")
st.info(
    "**UCC File (Exchange)** must contain:\n"
    "- UCC\n- NAME\n- PAN\n- EMAIL\n- MOBILE\n- Address\n- DOB\n- AGR_DT\n- CLT_STATUS\n- Turnover (optional)\n\n"
    "**Backoffice File** must contain:\n"
    "- UCC\n- Name\n- PAN\n- Email\n- Mobile\n- Address\n- DOB\n- AOD\n- Status\n\n"
    "_Note: Backoffice columns are renamed internally for consistency._"
)

# Upload files
ucc_file = st.file_uploader("📥 Upload UCC Exchange File (.csv)", type="csv")
bo_file = st.file_uploader("📥 Upload Backoffice File (.csv)", type="csv")

# Address cleaning
def clean_address(addr):
    return re.sub(r'[^A-Z0-9]', '', str(addr).upper())

# Address similarity
def address_similarity(addr1, addr2):
    return difflib.SequenceMatcher(None, addr1, addr2).ratio()

if ucc_file and bo_file:
    try:
        file1 = pd.read_csv(ucc_file, encoding="utf-8")
        file2 = pd.read_csv(bo_file, encoding="utf-8")

        if "Turnover" not in file1.columns:
            file1["Turnover"] = ""

        # Rename backoffice columns
        file2.rename(columns={
            "Name": "NAME", "PAN": "PAN", "Email": "EMAIL",
            "Mobile": "MOBILE", "Address": "Address", "DOB": "DOB",
            "AOD": "AGR_DT", "Status": "CLT_STATUS"
        }, inplace=True)

        compare_cols = ["NAME", "PAN", "EMAIL", "MOBILE", "Address", "DOB", "AGR_DT", "CLT_STATUS"]

        # Clean address
        file1["Address"] = file1["Address"].apply(clean_address)
        file2["Address"] = file2["Address"].apply(clean_address)

        file1["UCC"] = file1["UCC"].astype(str)
        file2["UCC"] = file2["UCC"].astype(str)

        ucc_set_1 = set(file1["UCC"])
        ucc_set_2 = set(file2["UCC"])
        common_uccs = ucc_set_1 & ucc_set_2
        missing_in_bo = ucc_set_1 - ucc_set_2
        missing_in_ucc = ucc_set_2 - ucc_set_1

        # Filter only common UCCs
        file1 = file1[file1["UCC"].isin(common_uccs)].copy()
        file2 = file2[file2["UCC"].isin(common_uccs)].copy()

        merged = pd.merge(file1, file2, on="UCC", suffixes=("_UCC", "_BO"), how="inner")

        # Track discrepancies
        per_field_errors = {col: [] for col in compare_cols}

        for _, row in merged.iterrows():
            ucc = row["UCC"]
            turnover = row["Turnover"]
            ucc_row = {col: row[f"{col}_UCC"] for col in compare_cols}
            bo_row = {col: row[f"{col}_BO"] for col in compare_cols}

            # Special handling for status
            status_match = (
                (ucc_row["CLT_STATUS"] == "A" and bo_row["CLT_STATUS"] == "Enabled") or
                (ucc_row["CLT_STATUS"] == "I" and bo_row["CLT_STATUS"] == "Disabled") or
                (ucc_row["CLT_STATUS"] == "C")
            )
            if not status_match:
                per_field_errors["CLT_STATUS"].append({
                    "UCC": ucc, "Turnover": turnover,
                    "CLT_STATUS_UCC": ucc_row["CLT_STATUS"],
                    "CLT_STATUS_BO": bo_row["CLT_STATUS"],
                    "CLT_STATUS": ucc_row["CLT_STATUS"]
                })

            for col in compare_cols:
                if col == "CLT_STATUS":
                    continue
                if str(ucc_row[col]).strip() != str(bo_row[col]).strip():
                    record = {
                        "UCC": ucc, "Turnover": turnover,
                        f"{col}_UCC": ucc_row[col],
                        f"{col}_BO": bo_row[col],
                        "CLT_STATUS": ucc_row["CLT_STATUS"]
                    }
                    if col == "Address":
                        similarity = address_similarity(ucc_row[col], bo_row[col])
                        percent_match = round(similarity * 100, 2)
                        if percent_match < 70:
                            record["Address_Match_%"] = percent_match
                            per_field_errors[col].append(record)
                    else:
                        per_field_errors[col].append(record)

        # Create Excel
        output = io.BytesIO()
        wb = Workbook()
        wb.remove(wb.active)

        sheet_index = 1
        field_display_names = {
            "NAME": "Name", "PAN": "PAN", "EMAIL": "Email",
            "MOBILE": "Mobile", "Address": "Address", "DOB": "DOB",
            "AGR_DT": "AgreementDate", "CLT_STATUS": "Status"
        }

        for field, records in per_field_errors.items():
            if not records:
                continue
            if field == "Address":
                headers = ["UCC", "Turnover", "Address_UCC", "Address_BO", "Address_Match_%", "CLT_STATUS"]
            elif field == "CLT_STATUS":
                headers = ["UCC", "Turnover", "CLT_STATUS_UCC", "CLT_STATUS_BO", "CLT_STATUS"]
            else:
                headers = ["UCC", "Turnover", f"{field}_UCC", f"{field}_BO", "CLT_STATUS"]

            sheet_name = f"Sheet{sheet_index}_{field_display_names.get(field, field)}Discrepancies"
            ws = wb.create_sheet(title=sheet_name[:31])
            for j, col in enumerate(headers, start=1):
                ws.cell(row=1, column=j).value = col
            for i, rec in enumerate(records, start=2):
                for j, col in enumerate(headers, start=1):
                    ws.cell(row=i, column=j).value = rec.get(col, "")
            sheet_index += 1

        # Sheet for missing UCCs
        ws_missing = wb.create_sheet("Sheet_MissingUCCs")
        ws_missing.append(["UCC", "Turnover", "Source"])
        for ucc in sorted(missing_in_bo):
            turnover_row = file1[file1["UCC"] == ucc]
            turnover_val = turnover_row.iloc[0]["Turnover"] if not turnover_row.empty else ""
            ws_missing.append([ucc, turnover_val, "Present in UCC only"])
        for ucc in sorted(missing_in_ucc):
            ws_missing.append([ucc, "", "Present in Backoffice only"])

        # ✅ Duplicates
        def write_duplicates(df, field, sheet_name):
            df = df.copy()
            df[field] = df[field].astype(str).str.strip()
            df = df[df[field] != ""]
            df_dup = df[df.duplicated(field, keep=False)].sort_values(field)
            if not df_dup.empty:
                ws = wb.create_sheet(sheet_name)
                ws.append(list(df_dup.columns))
                for _, row in df_dup.iterrows():
                    ws.append(row.tolist())

        write_duplicates(file1, "EMAIL", "Sheet_EmailDuplicates")
        write_duplicates(file1, "PAN", "Sheet_PANDuplicates")
        write_duplicates(file1, "MOBILE", "Sheet_MobileDuplicates")

        # Save
        wb.save(output)
        output.seek(0)

        st.success("✅ Comparison complete. Download your Excel report:")
        st.download_button(
            label="📥 Download Excel Report",
            data=output,
            file_name="UCC_Backoffice_Comparison.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"❌ Error occurred: {e}")

