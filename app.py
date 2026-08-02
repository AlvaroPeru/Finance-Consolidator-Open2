import streamlit as st
import pandas as pd
import numpy as np
import re
from io import BytesIO
from datetime import datetime
from dateutil.relativedelta import relativedelta

st.set_page_config(page_title="Excel Consolidator", layout="wide")

st.title("Excel Consolidator")
st.write(
    "Sube los reportes mensuales (Canadian Taxes) y genera un libro consolidado "
    "con las hojas Database, Proposed COA, P&L y Annual P&L, todo formulado en Excel."
)

uploaded_files = st.file_uploader(
    "Upload Excel files",
    type=["xlsx", "xls"],
    accept_multiple_files=True
)

# ---------------------------------------------------------------------------
# Chart of Accounts (matches 'Proposed COA' in the reference workbook)
# COA_Code -> (COA_Name, Category_Type, Statement, P&L Section)
# ---------------------------------------------------------------------------
PROPOSED_COA = [
    (4000, "Rental Revenue - Airbnb", "Revenue", "P&L", "Revenue"),
    (4010, "Payment for extra services", "Revenue", "P&L", "Revenue"),
    (5010, "Utilities", "Expense", "P&L", "Direct Costs / COGS"),
    (6000, "Advertising", "Expense", "P&L", "Operating Expenses"),
    (6010, "Maintenance and repairs", "Expense", "P&L", "Operating Expenses"),
    (6030, "Property Taxes", "Expense", "P&L", "Operating Expenses"),
    (6040, "Management and administration fees", "Expense", "P&L", "Operating Expenses"),
    (6050, "Salaries, wages", "Expense", "P&L", "Operating Expenses"),
    (6999, "Uncategorized Expense", "Expense", "P&L", "Operating Expenses"),
]

# Category text (as it appears in the source files) -> COA_Name.
# Only categories whose wording differs from the COA name need an entry here.
# Anything not listed falls back to COA_Name = Category (identity mapping).
CATEGORY_TO_COA_NAME = {
    "Gross Rent": "Rental Revenue - Airbnb",
}

# Known typos/variants seen in the source files, mapped to the correct
# category text before it's looked up against Proposed COA.
CATEGORY_ALIASES = {
    "Payment for extr services": "Payment for extra services",
}

# Rows that are subtotals computed inside the source sheet itself, not raw
# P&L line items pulled from the COA.
CALCULATED_LABELS = {"total expenses", "profit"}

# P&L sheet layout: mirrors the reference workbook row-by-row.
# Each tuple: (row_kind, coa_code or None, label)
#   "revenue_account" / "cogs_account" / "opex_account" -> pulls a COA code
#   "net_revenue" / "cogs_total" / "gross_profit" / "opex_total" / "ebitda" -> subtotal rows
REVENUE_CODES = [4000, 4010]
COGS_CODES = [5010]
OPEX_CODES = [6000, 6010, 6030, 6040, 6050]


def clean_text(value):
    if pd.isna(value):
        return ""
    text = str(value).strip()
    text = re.sub(r"\s+", " ", text)  # collapse internal whitespace runs
    return text


def is_pure_number(text):
    """True if text is nothing but a number (with optional thousands separators),
    e.g. '3142.07' or '3,142.07'. Used to catch the stray 'Exchange Rate' row
    whose 'Category' cell is actually a duplicated USD amount, not a label."""
    if not text:
        return False
    candidate = text.replace(",", "").replace("$", "").strip()
    try:
        float(candidate)
        return True
    except ValueError:
        return False


def strip_footnote_marks(text):
    """Strip trailing footnote markers (e.g. 'Management and administration fees*'
    or '... fees *') so they still match the Proposed COA name."""
    return text.rstrip("* ").strip()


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
    """
    Scans a monthly P&L-style sheet and returns rows shaped exactly like the
    reference workbook's Database sheet:
    Source_File | Period | Category | USD | CAD | Type | COA_Name
    (COA_Code / Category_Type / Statement / P&L Section are added later as
    live Excel formulas, not computed here.)
    """
    period = find_date_in_sheet(raw) or extract_period_from_file_name(source_file)
    records = []

    for i in range(len(raw)):
        row = raw.iloc[i].tolist()

        for j in range(len(row) - 2):
            category = clean_text(row[j])
            usd = pd.to_numeric(row[j + 1], errors="coerce")
            cad = pd.to_numeric(row[j + 2], errors="coerce")
            if not category or pd.isna(usd) or pd.isna(cad):
                continue

            cat_lower = category.lower()
            if cat_lower in ["usd", "cad"] or category.startswith("*"):
                continue
            if "exchange rate" in cat_lower or "fx rate" in cat_lower or "tipo de cambio" in cat_lower:
                continue

            # The source sheets carry a stray "Exchange Rate" row whose own
            # label cell rarely lines up with the numbers (varies file to
            # file), but the artifact itself is unmistakable: its "Category"
            # is a plain number (it's actually a duplicated USD amount from
            # the row above), not a text label. Detect it on the value shape
            # itself instead of hunting for the word "exchange" nearby.
            if is_pure_number(category):
                row_type = "Exchange Rate"
                coa_name = None
            elif cat_lower in CALCULATED_LABELS:
                row_type = "Calculated"
                coa_name = None
            else:
                row_type = "P&L"
                # Footnote markers ("*") and known typos in the source files
                # shouldn't break the COA match.
                lookup_key = strip_footnote_marks(category)
                lookup_key = CATEGORY_ALIASES.get(lookup_key, lookup_key)
                coa_name = CATEGORY_TO_COA_NAME.get(lookup_key, lookup_key)

            records.append({
                "Source_File": source_file,
                "Period": period,
                "Category": category,
                "USD": float(usd),
                "CAD": float(cad),
                "Type": row_type,
                "COA_Name": coa_name,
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
    database_rows = []
    transactions = []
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
                        database_rows.append(summary)
                        log.append({"File": file.name, "Sheet": sheet, "Status": "Loaded into Database", "Rows": len(summary)})
                    else:
                        df = parse_generic_sheet(raw, file.name, sheet)
                        raw_tables.append(df)
                        log.append({"File": file.name, "Sheet": sheet, "Status": "Loaded as generic table", "Rows": len(df)})

        except Exception as e:
            log.append({"File": getattr(file, "name", "Unknown"), "Sheet": "", "Status": f"Error: {e}"})

    database = pd.concat(database_rows, ignore_index=True, sort=False) if database_rows else pd.DataFrame(
        columns=["Source_File", "Period", "Category", "USD", "CAD", "Type", "COA_Name"]
    )
    if not database.empty:
        database["Period"] = pd.to_datetime(database["Period"], errors="coerce")
        database = database.sort_values(["Period", "Source_File"]).reset_index(drop=True)

    final_transactions = pd.concat(transactions, ignore_index=True, sort=False) if transactions else pd.DataFrame()
    final_raw = pd.concat(raw_tables, ignore_index=True, sort=False) if raw_tables else pd.DataFrame()
    process_log = pd.DataFrame(log)

    return database, final_transactions, final_raw, process_log


def month_range(start, end):
    months = []
    cur = start
    while cur <= end:
        months.append(cur)
        cur = cur + relativedelta(months=1)
    return months


def write_proposed_coa(workbook, worksheet, formats):
    headers = ["COA_Code", "COA_Name", "Category_Type", "Statement", "Feeds / P&L Section"]
    for c, h in enumerate(headers):
        worksheet.write(0, c, h, formats["header"])
    for r, (code, name, cat_type, statement, section) in enumerate(PROPOSED_COA, start=1):
        worksheet.write(r, 0, code)
        worksheet.write(r, 1, name)
        worksheet.write(r, 2, cat_type)
        worksheet.write(r, 3, statement)
        worksheet.write(r, 4, section)
    worksheet.set_column(0, 0, 12)
    worksheet.set_column(1, 1, 34)
    worksheet.set_column(2, 4, 18)
    worksheet.freeze_panes(1, 0)


def write_database(workbook, worksheet, database, formats):
    headers = ["Source_File", "Period", "Category", "USD", "CAD", "Type",
               "COA_Name", "COA_Code", "Category_Type", "Statement", "P&L Section"]
    for c, h in enumerate(headers):
        worksheet.write(0, c, h, formats["header"])

    for i, row in database.reset_index(drop=True).iterrows():
        r = i + 1  # 0-indexed row on sheet, header is row 0
        excel_row = r + 1  # 1-indexed for formula references (Excel row number)
        worksheet.write(r, 0, row["Source_File"])
        if pd.notna(row["Period"]):
            worksheet.write_datetime(r, 1, row["Period"].to_pydatetime(), formats["date"])
        else:
            worksheet.write(r, 1, None)
        worksheet.write(r, 2, row["Category"])
        worksheet.write_number(r, 3, row["USD"], formats["money"])
        worksheet.write_number(r, 4, row["CAD"], formats["money"])
        worksheet.write(r, 5, row["Type"])
        worksheet.write(r, 6, row["COA_Name"] if pd.notna(row["COA_Name"]) else None)

        g_ref = f"$G{excel_row}"
        worksheet.write_formula(
            r, 7, f"=IFERROR(INDEX('Proposed COA'!$A:$A,MATCH({g_ref},'Proposed COA'!$B:$B,0)),\"\")"
        )
        worksheet.write_formula(
            r, 8, f"=IFERROR(INDEX('Proposed COA'!$C:$C,MATCH({g_ref},'Proposed COA'!$B:$B,0)),\"\")"
        )
        worksheet.write_formula(
            r, 9, f"=IFERROR(INDEX('Proposed COA'!$D:$D,MATCH({g_ref},'Proposed COA'!$B:$B,0)),\"\")"
        )
        worksheet.write_formula(
            r, 10, f"=IFERROR(INDEX('Proposed COA'!$E:$E,MATCH({g_ref},'Proposed COA'!$B:$B,0)),\"\")"
        )

    worksheet.set_column(0, 0, 32)
    worksheet.set_column(1, 1, 12)
    worksheet.set_column(2, 2, 26)
    worksheet.set_column(3, 4, 14)
    worksheet.set_column(5, 5, 14)
    worksheet.set_column(6, 6, 30)
    worksheet.set_column(7, 10, 16)
    worksheet.freeze_panes(1, 0)
    if len(database):
        worksheet.autofilter(0, 0, len(database), 10)


def coa_name_for(code):
    for c, name, *_ in PROPOSED_COA:
        if c == code:
            return name
    return ""


def write_pl_sheet(worksheet, formats, title, periods, period_kind, currency_label):
    """
    period_kind: "month" or "year"
    periods: list of datetime (first of month) for "month", or list of ints for "year"
    """
    worksheet.write(0, 0, f"{title} ({currency_label})", formats["title"])
    worksheet.write(1, 0, "COA_Code", formats["header"])
    worksheet.write(1, 1, "COA_Name", formats["header"])

    col_letters = []
    for c, period in enumerate(periods, start=2):
        if period_kind == "month":
            header_label = period.strftime("%b-%Y")
        else:
            header_label = str(period)
        worksheet.write(1, c, header_label, formats["header"])

    n_cols = 2 + len(periods)
    from openpyxl.utils import get_column_letter  # only used for letter math, safe dep

    def col_letter(idx):
        return get_column_letter(idx + 1)

    for c in range(2, n_cols):
        col_letters.append(col_letter(c))

    def date_filter_for(period, period_kind):
        if period_kind == "month":
            y, m = period.year, period.month
            ny, nm = (y, m + 1) if m < 12 else (y + 1, 1)
            return (
                f'Database!$B:$B,">="&DATE({y},{m},1),'
                f'Database!$B:$B,"<"&DATE({ny},{nm},1)'
            )
        else:
            y = period
            return (
                f'Database!$B:$B,">="&DATE({y},1,1),'
                f'Database!$B:$B,"<"&DATE({y + 1},1,1)'
            )

    def sumifs_formula(col_letter_, code, period, period_kind):
        b_ref = f"$B{{row}}"
        date_filter = date_filter_for(period, period_kind)
        return (
            f'=SUMIFS(Database!$D:$D,Database!$G:$G,{b_ref},'
            f'Database!$F:$F,"P&L",{date_filter})'
        )

    row = 2  # 0-indexed; row 3 in Excel (1-indexed) matches reference layout

    def write_label_row(row_idx, label):
        worksheet.write(row_idx, 1, label, formats["section"])

    def write_account_row(row_idx, code):
        excel_row = row_idx + 1
        worksheet.write(row_idx, 0, code)
        worksheet.write_formula(
            row_idx, 1,
            f"=IFERROR(VLOOKUP(A{excel_row},'Proposed COA'!$A:$B,2,FALSE),\"\")"
        )
        for c, period in enumerate(periods, start=2):
            cl = col_letter(c)
            f = sumifs_formula(cl, code, period, period_kind).replace("{row}", str(excel_row))
            worksheet.write_formula(row_idx, c, f, formats["money"])
        return row_idx

    def write_subtotal_row(row_idx, label, formula_builder):
        worksheet.write(row_idx, 1, label, formats["subtotal"])
        for c, period in enumerate(periods, start=2):
            cl = col_letter(c)
            worksheet.write_formula(row_idx, c, formula_builder(cl), formats["money_bold"])

    # REVENUE
    write_label_row(row, "REVENUE")
    row += 1
    revenue_rows = []
    for code in REVENUE_CODES:
        revenue_rows.append(row)
        write_account_row(row, code)
        row += 1
    net_rev_row = row
    rev_first, rev_last = revenue_rows[0] + 1, revenue_rows[-1] + 1
    write_subtotal_row(row, "Net Revenue", lambda cl: f"=SUM({cl}{rev_first}:{cl}{rev_last})")
    row += 1

    # DIRECT COSTS / COGS
    cogs_header_row = row
    cogs_rows = []
    row += 1
    for code in COGS_CODES:
        cogs_rows.append(row)
        write_account_row(row, code)
        row += 1
    cogs_first, cogs_last = cogs_rows[0] + 1, cogs_rows[-1] + 1
    worksheet.write(cogs_header_row, 1, "DIRECT COSTS / COGS", formats["section"])
    for c, period in enumerate(periods, start=2):
        cl = col_letter(c)
        worksheet.write_formula(cogs_header_row, c, f"=+SUM({cl}{cogs_first}:{cl}{cogs_last})", formats["money_bold"])

    gross_profit_row = row
    net_rev_excel = net_rev_row + 1
    cogs_header_excel = cogs_header_row + 1
    write_subtotal_row(
        gross_profit_row, "Gross Profit",
        lambda cl: f"={cl}{net_rev_excel}-{cl}{cogs_header_excel}"
    )
    row += 1

    # OPERATING EXPENSES
    opex_header_row = row
    row += 1
    opex_rows = []
    for code in OPEX_CODES:
        opex_rows.append(row)
        write_account_row(row, code)
        row += 1
    opex_first, opex_last = opex_rows[0] + 1, opex_rows[-1] + 1
    worksheet.write(opex_header_row, 1, "OPERATING EXPENSES", formats["section"])
    for c, period in enumerate(periods, start=2):
        cl = col_letter(c)
        worksheet.write_formula(opex_header_row, c, f"=+SUM({cl}{opex_first}:{cl}{opex_last})", formats["money_bold"])

    ebitda_row = row
    gp_excel = gross_profit_row + 1
    write_subtotal_row(
        ebitda_row, "EBITDA",
        lambda cl: f"={cl}{gp_excel}-SUM({cl}{opex_first}:{cl}{opex_last})"
    )
    row += 1

    # --- Cross-check: Profit as reported directly in the source files ---
    # (Database rows with Category = "Profit" and Type = "Calculated"), plus
    # the variance against the formula-driven EBITDA above. Variance should
    # be 0 for every period if the COA mapping is complete and correct.
    row += 1  # blank spacer row
    profit_check_row = row
    worksheet.write(profit_check_row, 1, "Profit (per source file)", formats["check_label"])
    for c, period in enumerate(periods, start=2):
        cl = col_letter(c)
        date_filter = date_filter_for(period, period_kind)
        formula = (
            f'=SUMIFS(Database!$D:$D,Database!$C:$C,"Profit",'
            f'Database!$F:$F,"Calculated",{date_filter})'
        )
        worksheet.write_formula(profit_check_row, c, formula, formats["money_check"])
    row += 1

    variance_row = row
    worksheet.write(variance_row, 1, "Variance (EBITDA - Profit)", formats["check_label"])
    ebitda_excel = ebitda_row + 1
    profit_check_excel = profit_check_row + 1
    for c, period in enumerate(periods, start=2):
        cl = col_letter(c)
        worksheet.write_formula(
            variance_row, c, f"={cl}{ebitda_excel}-{cl}{profit_check_excel}", formats["money_check"]
        )
    last_col_letter = col_letter(n_cols - 1)
    variance_excel_row = variance_row + 1
    worksheet.conditional_format(
        f"C{variance_excel_row}:{last_col_letter}{variance_excel_row}",
        {
            "type": "cell",
            "criteria": "not between",
            "minimum": -0.01,
            "maximum": 0.01,
            "format": formats["variance_flag"],
        },
    )

    worksheet.set_column(0, 0, 12)
    worksheet.set_column(1, 1, 30)
    worksheet.set_column(2, n_cols - 1, 13)
    worksheet.freeze_panes(2, 2)


def create_excel_output(database, transactions, raw, log):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        workbook = writer.book

        formats = {
            "header": workbook.add_format({"bold": True, "bg_color": "#D9EAF7", "border": 1}),
            "title": workbook.add_format({"bold": True, "font_size": 13}),
            "section": workbook.add_format({"bold": True, "bg_color": "#F2F2F2"}),
            "subtotal": workbook.add_format({"bold": True, "top": 1}),
            "money": workbook.add_format({"num_format": "#,##0.00"}),
            "money_bold": workbook.add_format({"num_format": "#,##0.00", "bold": True, "top": 1}),
            "date": workbook.add_format({"num_format": "yyyy-mm-dd"}),
            "check_label": workbook.add_format({"italic": True, "font_color": "#555555"}),
            "money_check": workbook.add_format({"num_format": "#,##0.00", "italic": True, "font_color": "#555555"}),
            "variance_flag": workbook.add_format({"num_format": "#,##0.00", "bold": True, "font_color": "#CC0000", "bg_color": "#FDE9E9"}),
        }

        # --- Proposed COA ---
        coa_ws = workbook.add_worksheet("Proposed COA")
        write_proposed_coa(workbook, coa_ws, formats)

        # --- Database ---
        db_ws = workbook.add_worksheet("Database")
        write_database(workbook, db_ws, database, formats)

        # --- P&L (monthly) + Annual P&L ---
        if not database.empty and database["Period"].notna().any():
            min_p = database["Period"].min()
            max_p = database["Period"].max()
            start = datetime(min_p.year, 1, 1)
            end = datetime(max_p.year, 12, 1)
            months = month_range(start, end)
            years = list(range(min_p.year, max_p.year + 1))

            pl_ws = workbook.add_worksheet("P&L")
            write_pl_sheet(pl_ws, formats, "P&L", months, "month", "USD")

            annual_ws = workbook.add_worksheet("Annual P&L")
            write_pl_sheet(annual_ws, formats, "Annual P&L", years, "year", "USD")

        # --- Diagnostics ---
        if not transactions.empty:
            transactions.to_excel(writer, sheet_name="Transactions", index=False)
            writer.sheets["Transactions"].freeze_panes(1, 0)
        if not raw.empty:
            raw.to_excel(writer, sheet_name="Generic_Raw_Tables", index=False)
            writer.sheets["Generic_Raw_Tables"].freeze_panes(1, 0)

        log.to_excel(writer, sheet_name="Import_Log", index=False)
        writer.sheets["Import_Log"].freeze_panes(1, 0)
        writer.sheets["Import_Log"].set_column(0, 2, 34)

    output.seek(0)
    return output


if uploaded_files:
    database, transactions, raw, log = process_files(uploaded_files)

    st.subheader("Import Log")
    st.dataframe(log, use_container_width=True)

    # Flag categories that won't resolve against Proposed COA
    if not database.empty:
        pl_rows = database[database["Type"] == "P&L"]
        known_names = {name for _, name, *_ in PROPOSED_COA}
        unmapped = sorted(set(pl_rows["COA_Name"].dropna()) - known_names)
        if unmapped:
            st.warning(
                "Estas categorías no coinciden con ningún COA_Name en 'Proposed COA' — "
                "sus fórmulas quedarán en blanco hasta que agregues una fila para ellas: "
                + ", ".join(unmapped)
            )

    st.subheader("Preview")
    tab1, tab2, tab3, tab4 = st.tabs(["Database", "Proposed COA", "Transactions", "Generic Raw Tables"])

    with tab1:
        st.write(f"Rows: {len(database)}")
        st.dataframe(database.head(200), use_container_width=True)

    with tab2:
        st.dataframe(pd.DataFrame(
            PROPOSED_COA,
            columns=["COA_Code", "COA_Name", "Category_Type", "Statement", "Feeds / P&L Section"]
        ), use_container_width=True)

    with tab3:
        st.write(f"Rows: {len(transactions)}")
        st.dataframe(transactions.head(100), use_container_width=True)

    with tab4:
        st.write(f"Rows: {len(raw)}")
        st.dataframe(raw.head(100), use_container_width=True)

    excel_file = create_excel_output(database, transactions, raw, log)

    st.download_button(
        label="Download consolidated Excel",
        data=excel_file,
        file_name="consolidated_database.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
else:
    st.info("Upload your Excel files to start.")
