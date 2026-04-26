import streamlit as st
import pandas as pd
import numpy as np
import re
from io import BytesIO
from datetime import datetime

st.set_page_config(page_title="Excel Consolidator", layout="wide")

st.title("Excel Consolidator")
st.write("Upload multiple Excel files and create one consolidated Excel database.")

uploaded_files = st.file_uploader(
    "Upload Excel files",
    type=["xlsx", "xls"],
    accept_multiple_files=True
)

def clean_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()

def clean_column_name(value):
    value = clean_text(value)
    value = re.sub(r"\s+", " ", value)
    return value if value else "Unnamed"

def extract_period_from_file_name(file_name):
    text = file_name.lower()
    months = {
        "enero": "01", "january": "01", "jan": "01",
        "febrero": "02", "february": "02", "feb": "02",
        "marzo": "03", "march": "03", "mar": "03",
        "abril": "04", "april": "04", "apr": "04",
        "mayo": "05", "may": "05",
        "junio": "06", "june": "06", "jun": "06",
        "julio": "07", "july": "07", "jul": "07",
        "agosto": "08", "august": "08", "aug": "08",
        "septiembre": "09", "september": "09", "sep": "09",
        "octubre": "10", "october": "10", "oct": "10",
        "noviembre": "11", "november": "11", "nov": "11",
        "diciembre": "12", "december": "12", "dec": "12"
    }
    year_match = re.search(r"(20\d{2})", text)
    year = year_match.group(1) if year_match else None
    month = None
    for name, number in months.items():
        if re.search(rf"\b{name}\b", text):
            month = number
            break
    if year and month:
        return f"{year}-{month}-01"
    return None

def find_date_in_sheet(raw):
    for value in raw.to_numpy().flatten():
        if isinstance(value, (datetime, pd.Timestamp)):
            return pd.to_datetime(value).date().isoformat()
    return None

def detect_transaction_header(raw):
    for idx in range(min(40, len(raw))):
        row_values = [clean_text(x).lower() for x in raw.iloc[idx].tolist()]
        row_joined = " | ".join(row_values)
        has_date = "date" in row_values
        has_transaction = "transaction" in row_values
        has_amount = ("out" in row_values) or ("in" in row_values) or ("amount" in row_values)
        if has_date and has_transaction and has_amount:
            return idx
    return None

def parse_transaction_sheet(raw, header_row, source_file, source_sheet):
    header = [clean_column_name(x) for x in raw.iloc[header_row].tolist()]
    data = raw.iloc[header_row + 1:].copy()
    data.columns = header
    data = data.loc[:, ~pd.Series(data.columns).str.startswith("Unnamed").values]
    data = data.dropna(how="all")
    if "Date" in data.columns:
        data = data[data["Date"].notna()]
    for col in ["Out", "In", "Balance"]:
        if col in data.columns:
            data[col] = pd.to_numeric(data[col], errors="coerce")
    data.insert(0, "Source_File", source_file)
    data.insert(1, "Source_Sheet", source_sheet)
    return data

def parse_monthly_summary(raw, source_file, source_sheet):
    period = find_date_in_sheet(raw) or extract_period_from_file_name(source_file)
    exchange_rate = None
    records = []

    for i in range(len(raw)):
        row = raw.iloc[i].tolist()
        row_text = [clean_text(x).lower() for x in row]
        if "exchange rate" in row_text:
            for value in row:
                num = pd.to_numeric(value, errors="coerce")
                if pd.notna(num) and num > 0:
                    exchange_rate = float(num)

    for i in range(len(raw)):
        row = raw.iloc[i].tolist()
        for j in range(len(row) - 2):
            category = clean_text(row[j])
            usd = pd.to_numeric(row[j + 1], errors="coerce")
            cad = pd.to_numeric(row[j + 2], errors="coerce")
            if category and pd.notna(usd) and pd.notna(cad):
                cat_lower = category.lower()
                if cat_lower not in ["usd", "cad"] and not category.startswith("*"):
                    records.append({
                        "Source_File": source_file,
                        "Source_Sheet": source_sheet,
                        "Period": period,
                        "Category": category,
                        "USD": float(usd),
                        "CAD": float(cad),
                        "Exchange_Rate": exchange_rate
                    })

    return pd.DataFrame(records)

def parse_generic_sheet(raw, source_file, source_sheet):
    best_row = None
    best_score = -1
    for idx in range(min(30, len(raw))):
        row = raw.iloc[idx]
        text_count = sum(isinstance(x, str) and clean_text(x) for x in row)
        filled_count = row.notna().sum()
        score = text_count * 2 + filled_count
        if score > best_score:
            best_score = score
            best_row = idx

    header = [clean_column_name(x) for x in raw.iloc[best_row].tolist()]
    data = raw.iloc[best_row + 1:].copy()
    data.columns = header
    data = data.dropna(how="all")
    data = data.loc[:, data.notna().any()]
    data.insert(0, "Source_File", source_file)
    data.insert(1, "Source_Sheet", source_sheet)
    return data

def process_files(files):
    transactions = []
    monthly_summaries = []
    raw_tables = []
    log = []

    for file in files:
        try:
            excel = pd.ExcelFile(file)
            for sheet in excel.sheet_names:
                raw = pd.read_excel(file, sheet_name=sheet, header=None)
                raw = raw.dropna(how="all")
                raw = raw.dropna(axis=1, how="all")

                if raw.empty:
                    log.append({"File": file.name, "Sheet": sheet, "Status": "Skipped - empty sheet"})
                    continue

                header_row = detect_transaction_header(raw)

                if header_row is not None:
                    df = parse_transaction_sheet(raw, header_row, file.name, sheet)
                    transactions.append(df)
                    log.append({"File": file.name, "Sheet": sheet, "Status": "Loaded as transactions", "Rows": len(df)})
                else:
                    summary = parse_monthly_summary(raw, file.name, sheet)
                    if not summary.empty:
                        monthly_summaries.append(summary)
                        log.append({"File": file.name, "Sheet": sheet, "Status": "Loaded as monthly summary", "Rows": len(summary)})
                    else:
                        df = parse_generic_sheet(raw, file.name, sheet)
                        raw_tables.append(df)
                        log.append({"File": file.name, "Sheet": sheet, "Status": "Loaded as generic table", "Rows": len(df)})

        except Exception as e:
            log.append({"File": getattr(file, "name", "Unknown"), "Sheet": "", "Status": f"Error: {e}"})

    final_transactions = pd.concat(transactions, ignore_index=True, sort=False) if transactions else pd.DataFrame()
    final_monthly = pd.concat(monthly_summaries, ignore_index=True, sort=False) if monthly_summaries else pd.DataFrame()
    final_raw = pd.concat(raw_tables, ignore_index=True, sort=False) if raw_tables else pd.DataFrame()
    process_log = pd.DataFrame(log)

    return final_transactions, final_monthly, final_raw, process_log

def create_excel_output(transactions, monthly, raw, log):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        if not transactions.empty:
            transactions.to_excel(writer, sheet_name="Transactions", index=False)
        if not monthly.empty:
            monthly.to_excel(writer, sheet_name="Monthly_Summary", index=False)
        if not raw.empty:
            raw.to_excel(writer, sheet_name="Generic_Raw_Tables", index=False)
        log.to_excel(writer, sheet_name="Import_Log", index=False)

        workbook = writer.book
        money_fmt = workbook.add_format({"num_format": "#,##0.00"})
        date_fmt = workbook.add_format({"num_format": "yyyy-mm-dd"})
        header_fmt = workbook.add_format({"bold": True, "bg_color": "#D9EAF7", "border": 1})

        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes(1, 0)
            worksheet.set_row(0, None, header_fmt)
            worksheet.autofilter(0, 0, 0, 20)
            worksheet.set_column(0, 1, 28)
            worksheet.set_column(2, 20, 18)
            if sheet_name in ["Transactions", "Monthly_Summary"]:
                worksheet.set_column(0, 30, 18, money_fmt)

    output.seek(0)
    return output

if uploaded_files:
    transactions, monthly, raw, log = process_files(uploaded_files)

    st.subheader("Import Log")
    st.dataframe(log, use_container_width=True)

    st.subheader("Preview")
    tab1, tab2, tab3 = st.tabs(["Transactions", "Monthly Summary", "Generic Raw Tables"])

    with tab1:
        st.write(f"Rows: {len(transactions)}")
        st.dataframe(transactions.head(100), use_container_width=True)

    with tab2:
        st.write(f"Rows: {len(monthly)}")
        st.dataframe(monthly.head(100), use_container_width=True)

    with tab3:
        st.write(f"Rows: {len(raw)}")
        st.dataframe(raw.head(100), use_container_width=True)

    excel_file = create_excel_output(transactions, monthly, raw, log)

    st.download_button(
        label="Download consolidated Excel",
        data=excel_file,
        file_name="consolidated_database.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
else:
    st.info("Upload your Excel files to start.")
