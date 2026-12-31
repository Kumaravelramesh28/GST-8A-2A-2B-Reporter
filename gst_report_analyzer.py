import base64
from copy import copy
from datetime import date
from io import BytesIO
from zipfile import ZipFile

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="GST Report Analyzer", layout="wide")

# Your Format.xlsx, stored inside this file (see the bottom of the script)
HEADER_ROW = 5
FIRST_DATA_ROW = 6

# Exact column names, as in the format ("tax" in small letters)
GSTIN = "GSTIN of supplier"
TRADE = "Trade/Legal name"
TAXABLE = "Taxable Value (₹)"
IGST = "Integrated tax(₹)"
CGST = "Central tax(₹)"
SGST = "State/UT tax(₹)"
REQUIRED = [GSTIN, TRADE, TAXABLE, IGST, CGST, SGST]

TARGET_RATES = [5, 12, 18, 28, 40]
RATE_TOLERANCE = 0.1  # percentage points, to allow for paise rounding


def key(name):
    """Compare headers ignoring capital letters and spaces."""
    return "".join(str(name).split()).lower()


def get_rate(row):
    if row[TAXABLE] == 0:
        return 0
    raw = (row[IGST] + row[CGST] + row[SGST]) / row[TAXABLE] * 100
    for rate in TARGET_RATES:
        if abs(raw - rate) <= RATE_TOLERANCE:
            return rate
    return round(raw, 2)


def write_sheet(ws, data):
    """Write data into a copy of the format sheet, keeping its design."""
    styles = {}
    for cell in ws[HEADER_ROW]:
        styles[key(cell.value)] = copy(cell._style)
    default_style = styles[key(GSTIN)]
    amount_style = styles[key(TAXABLE)]
    title_style = copy(ws["A1"]._style)
    section_style = copy(ws["A4"]._style)
    title = ws["A1"].value.strip()
    section = ws["A4"].value

    # Clear the format sheet, then rebuild it to fit the number of columns
    for merged in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged))
    ws.delete_rows(1, ws.max_row)

    last_col = len(data.columns)
    last_letter = get_column_letter(last_col)

    for row in range(1, 5):
        for col in range(1, last_col + 1):
            ws.cell(row, col)._style = copy(section_style if row == 4 else title_style)
    ws["A1"] = title
    ws["A4"] = section
    ws.merge_cells(f"A1:{last_letter}3")
    ws.merge_cells(f"A4:{last_letter}4")

    for col, name in enumerate(data.columns, start=1):
        cell = ws.cell(HEADER_ROW, col, name)
        if name in ("Type", "Rate"):
            cell._style = copy(amount_style)
        else:
            cell._style = copy(styles.get(key(name), default_style))
        alignment = copy(cell.alignment)
        alignment.wrap_text = True
        alignment.vertical = "center"
        cell.alignment = alignment
        ws.column_dimensions[get_column_letter(col)].width = 34 if name == TRADE else 18

    ws.row_dimensions[HEADER_ROW].height = 30

    money = {key(n) for n in (TAXABLE, IGST, CGST, SGST, "Invoice Value(₹)", "Cess(₹)")}
    for r, values in enumerate(data.itertuples(index=False), start=FIRST_DATA_ROW):
        for col, (name, value) in enumerate(zip(data.columns, values), start=1):
            if pd.isna(value):
                continue
            cell = ws.cell(r, col, value)
            if key(name) in money:
                cell.number_format = "#,##0.00"
            elif isinstance(value, date):
                cell.number_format = "dd/mm/yyyy"

    ws.freeze_panes = ws.cell(FIRST_DATA_ROW, 1)
    ws.auto_filter.ref = f"A{HEADER_ROW}:{last_letter}{HEADER_ROW + len(data)}"


def build_workbook(report_df):
    wb = load_workbook(BytesIO(TEMPLATE))
    detail = wb.active
    detail.title = "Detailed Report"
    summary_ws = wb.copy_worksheet(detail)
    summary_ws.title = "Summary"

    summary = (
        report_df.groupby([GSTIN, TRADE, "Type", "Rate"], dropna=False)
        [[TAXABLE, IGST, CGST, SGST]]
        .sum()
        .reset_index()
    )

    write_sheet(detail, report_df)
    write_sheet(summary_ws, summary)

    output = BytesIO()
    wb.save(output)
    return output.getvalue()


def main():
    st.title("GST Excel Report Analyzer")

    st.download_button(
        label="Download Sample Format",
        data=TEMPLATE,
        file_name="Format.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    uploaded_file = st.file_uploader("Upload GST Excel File", type=["xlsx", "xls"])
    if not uploaded_file:
        return

    # Headers are on row 5 of the first sheet
    df = pd.read_excel(
        uploaded_file,
        sheet_name=0,
        header=HEADER_ROW - 1,
        dtype={"Invoice number": str}  # keeps leading zeros
    )
    df = df.dropna(how="all")
    df.columns = [str(col).strip() for col in df.columns]

    # Accept "Tax"/"tax" and spacing differences; output uses the format's spelling
    canonical = {key(n): n for n in REQUIRED}
    df = df.rename(columns=lambda c: canonical.get(key(c), c))

    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        st.error(f"Missing columns: {missing}")
        st.write("Detected Columns:")
        st.write(list(df.columns))
        return

    st.success("File Uploaded Successfully")

    # Rows without a GSTIN (totals, notes) are not invoices
    has_gstin = df[GSTIN].fillna("").astype(str).str.strip() != ""
    if (~has_gstin).any():
        st.warning(f"Skipped {(~has_gstin).sum()} row(s) with a blank GSTIN.")
    df = df[has_gstin].copy()

    if df.empty:
        st.error("No invoice rows found below the header row.")
        return

    for col in [TAXABLE, IGST, CGST, SGST]:
        text = df[col].astype(str).str.replace(",", "", regex=False)
        numbers = pd.to_numeric(text, errors="coerce")
        bad = (numbers.isna() & df[col].notna()).sum()
        if bad:
            st.warning(f"{bad} value(s) in '{col}' are not numbers and were counted as 0.")
        df[col] = numbers.fillna(0)

    # IGST charged means Interstate, otherwise Intrastate
    df["Type"] = df[IGST].gt(0).map({True: "Interstate", False: "Intrastate"})
    df["Rate"] = df.apply(get_rate, axis=1)

    # "Type" as column C, "Rate" as column J
    cols = [c for c in df.columns if c not in ("Type", "Rate")]
    cols.insert(2, "Type")
    cols.insert(9, "Rate")
    df = df[cols]

    st.subheader("Processed Data Preview")
    st.dataframe(df.head(20))

    reports = {}
    for report_type in ["Intrastate", "Interstate"]:
        type_df = df[df["Type"] == report_type]
        for rate in TARGET_RATES:
            filtered = type_df[type_df["Rate"] == rate]
            if not filtered.empty:
                reports[f"{report_type} {rate}%"] = filtered
        mixed = type_df[~type_df["Rate"].isin(TARGET_RATES)]
        if not mixed.empty:
            reports[f"{report_type} Mixed"] = mixed

    zip_buffer = BytesIO()
    with ZipFile(zip_buffer, "w") as zip_file:
        for name, report_df in reports.items():
            zip_file.writestr(f"{name}.xlsx", build_workbook(report_df))

    st.success("Reports Generated Successfully")
    st.download_button(
        label="Download All Reports (ZIP)",
        data=zip_buffer.getvalue(),
        file_name="GST_Reports.zip",
        mime="application/zip"
    )


# Format.xlsx (base64). Do not edit by hand.
TEMPLATE = base64.b64decode("""
UEsDBBQABgAIAAAAIQBi7p1oXgEAAJAEAAATAAgCW0NvbnRlbnRfVHlwZXNdLnhtbCCiBAIooAACAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACslMtOwzAQRfdI/EPkLUrcskAINe2CxxIqUT7AxJPG
qmNbnmlp/56J+xBCoRVqN7ESz9x7MvHNaLJubbaCiMa7UgyLgcjAVV4bNy/Fx+wlvxcZknJaWe+gFBtAMRlfX41mmwCYcbfDUjRE
4UFKrBpoFRY+gOOd2sdWEd/GuQyqWqg5yNvB4E5W3hE4yqnTEOPRE9RqaSl7XvPjLUkEiyJ73BZ2XqVQIVhTKWJSuXL6l0u+cyi4
M9VgYwLeMIaQvQ7dzt8Gu743Hk00GrKpivSqWsaQayu/fFx8er8ojov0UPq6NhVoXy1bnkCBIYLS2ABQa4u0Fq0ybs99xD8Vo0zL
8MIg3fsl4RMcxN8bZLqej5BkThgibSzgpceeRE85NyqCfqfIybg4wE/tYxx8bqbRB+QERfj/FPYR6brzwEIQycAhJH2H7eDI6Tt7
7NDlW4Pu8ZbpfzL+BgAA//8DAFBLAwQUAAYACAAAACEAtVUwI/QAAABMAgAACwAIAl9yZWxzLy5yZWxzIKIEAiigAAIAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAKySTU/DMAyG70j8h8j31d2QEEJL
d0FIuyFUfoBJ3A+1jaMkG92/JxwQVBqDA0d/vX78ytvdPI3qyCH24jSsixIUOyO2d62Gl/pxdQcqJnKWRnGs4cQRdtX11faZR0p5
KHa9jyqruKihS8nfI0bT8USxEM8uVxoJE6UchhY9mYFaxk1Z3mL4rgHVQlPtrYawtzeg6pPPm3/XlqbpDT+IOUzs0pkVyHNiZ9mu
fMhsIfX5GlVTaDlpsGKecjoieV9kbMDzRJu/E/18LU6cyFIiNBL4Ms9HxyWg9X9atDTxy515xDcJw6vI8MmCix+o3gEAAP//AwBQ
SwMEFAAGAAgAAAAhAIE+lJfzAAAAugIAABoACAF4bC9fcmVscy93b3JrYm9vay54bWwucmVscyCiBAEooAABAAAAAAAAAAAAAAAA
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
vCoVtS1LulceMNkQEQ/pP2cRB0zRY3yxZBRzdkqCAt+ym817K2BeaKYZ2vGf5BDns+fyvnBfAx6qNEnMfaZo/fLqRTLLFrh/ki5g
8ctr9NUVQUQpjp7vqY8kqWkEbntyCUXMjj71/bN1y9wsd/JQSR94biykOKsGpbPShVZ7frQeLcrU7Zw86kBvuxHzs2M+tdqHO9Pq
dpL9OXj8XRY+G4odt9znruInssk09PYfhXjRwgmhJmWUiUBnZK7y3niP+75jzu/IwX+TGvSRClh5heLnrNowMew5Nk78zF59tRHv
Y+5drorKUqak9fbpo8+lSwZQ4Yb9uew+U6zbicW7QWbSKmXE9NFotW3bNHQK++H/UnQ7rg560lFJLKklNfXWbXasN1qp+5/iR6ag
VpKQHoI+ggGCIYIRgjGCCYIpghmCOYIFgiWCVQps7VPS3DOCNYZsEGwR7BDsERwKwCL7cg/Jtr/wUEdpD7MmfiDoIegjGCAYIhgh
GCOYIJgimCGYI1ggWCJYpaBgGYI1hmwQbBHsEOwRHAqgZNnNX1mmo0qWIegh6CMYIBgiGCEYI5ggmCKYIZgjWCBYIliloGAZgjWG
bBBsEewQ7BEcCqBk2S1YVn/JZjekVjsm5cpvyBbckJkivyER9BEMEAwRjBCMEUwQTBHMEMwRLBAsEawQPCNYI9gg2CLYIdgjOBRA
yTv9dq285Uj8ew91lGOSLPfQBg9TBf3NFTdlRS9V3BcUt2VFv6q4KysGVcV9WTGsKh7KilGqoBd7vtJvZcW4qngsKyapgmbNzzMN
r/1pdSE2nPtZjQS2NRmGHLO4aTbs66KapQWFltWGWlBoVSOBQs81EnBwXSMBCzc1ywUPtzUSMHFXIwEX9zUSsJEGWH2sH4vH+tPG
9GuTTp/poBjw+JJMqdJwxaueJm9o4stpPhjTBU5XGfA1Dcx1/Om2TV9WPed+pu92InbhCxZfvFAaPj8ngysd2TidbJsNfXxFpMfZ
B2riKJQSQfZ0pV8tnGbTZoMu3bMQKnvQRfLfQd1fAAAA//8DAFBLAwQUAAYACAAAACEAAP4ee0MBAABRAgAAEQAIAWRvY1Byb3Bz
L2NvcmUueG1sIKIEASigAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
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
AIACAADoIAAAAAA=
""")

main()
