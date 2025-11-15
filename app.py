import streamlit as st
import pandas as pd
from datetime import datetime
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from io import BytesIO
import traceback


# ---------------------------
# Utility: Safe column rename
# ---------------------------
def safe_rename_column(df, old_name, new_name):
    if old_name not in df.columns:
        return df, None
    target = new_name
    i = 1
    while target in df.columns:
        target = f"{new_name}_{i}"
        i += 1
    df = df.rename(columns={old_name: target})
    return df, target


# ---------------------------
# Main Processing Function
# ---------------------------
def process_file(uploaded_file):
    try:
        df = pd.read_excel(uploaded_file)

        # === Rename Past due to today's date ===
        today_col_name = datetime.today().strftime("%d-%b-%Y")
        if "Past due" in df.columns:
            df, _ = safe_rename_column(df, "Past due", today_col_name)

        # === Filter Type ===
        if "Type" not in df.columns:
            raise ValueError("Input file must contain a 'Type' column.")
        df = df[df["Type"].isin(["Firm", "Forecast"])].copy()

        # === Detect month columns ===
        col_month_map = {}
        for col in df.columns:
            col_str = str(col)
            parsed = pd.to_datetime(col_str, errors="coerce", dayfirst=True)
            if pd.notna(parsed):
                col_month_map[col] = parsed.strftime("%Y-%m")
                continue

            try:
                parsed2 = datetime.strptime(col_str, "%Y-%m")
                col_month_map[col] = parsed2.strftime("%Y-%m")
            except:
                pass

        # Group columns by month
        month_groups = defaultdict(list)
        for col, month in col_month_map.items():
            month_groups[month].append(col)

        # Info columns (non-month)
        info_cols = [c for c in df.columns if c not in col_month_map]
        df_info = df[info_cols].copy()

        # Sum month columns
        df_months = pd.DataFrame(index=df.index)
        for month, cols in sorted(month_groups.items()):
            df_months[month] = df[cols].sum(axis=1, skipna=True)

        # Merge info + month sums
        df_result = pd.concat([df_info.reset_index(drop=True),
                               df_months.reset_index(drop=True)], axis=1)

        # Group by all info columns except Type
        groupby_cols = [c for c in info_cols if c != "Type"]
        if groupby_cols:
            df_result = df_result.groupby(groupby_cols,
                                          dropna=False).sum(numeric_only=True).reset_index()

        # === Export to Excel in memory ===
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df_result.to_excel(writer, index=False, sheet_name="Result")

        # === Insert columns + formulas ===
        wb = load_workbook(output)
        ws = wb["Result"]

        ws.insert_cols(1, 5)
        headers = [
            "Status",
            "Run_out_stock_until",
            "RYG_PO Qty Proposal",
            "Qty_Excess",
            "Focus_Vendor"
        ]
        for i, h in enumerate(headers, start=1):
            ws.cell(row=1, column=i, value=h)

        ws.cell(row=1, column=7, value="Classification")

        # determine last row
        last_row = ws.max_row

        # === Add Excel formulas (openpyxl stores text formulas) ===
        for row in range(2, last_row + 1):
            ws[f"A{row}"] = '=IF($B2>=18,"Excess PO",IF($B2<=9,"Lack PO","Follow"))'
            ws[f"B{row}"] = (
                "=IF(SUM($P2,$Q2,$Y2)-SUM(AM2:BL2)>0,999,"
                "MAX(1,IFERROR(LET(limit, SUM($P2,$Q2,$Y2), values, $AM2:$BL2,"
                "cumSum, SCAN(0, values, LAMBDA(a,x, a + x)),"
                "result, XMATCH(TRUE, cumSum > limit, 0, 1) - 1,"
                "IF(limit >= 0, IF(ISNUMBER(result), result, COLUMNS(values)), 0)),0)))"
            )
            ws[f"C{row}"] = "=CEILING(MAX(SUM($AM2:OFFSET($AL2,,9))-SUM($P2,$Q2,$Y2),0),10)"
            ws[f"D{row}"] = "=MAX(0,SUM($P2,$Q2,$Y2)-SUM($AM2:$BL2))"
            ws[f"E{row}"] = '=IF(OR(TEXT($K2,"0")={"12395","10663","7746","8441","10011"}),"RYG Magnet","")'
            ws[f"G{row}"] = (
                '=IF((COUNTIF($AM2:$BL2,">0")/COLUMNS($AM2:$BL2)*100)>=80,"Fast Moving",'
                'IF((COUNTIF($AM2:$BL2,">0")/COLUMNS($AM2:$BL2)*100)>=30,"Medium Moving","Slow Moving"))'
            )

        # Save again
        final_output = BytesIO()
        wb.save(final_output)
        final_output.seek(0)

        return final_output

    except Exception as e:
        st.error(f"❌ Error: {str(e)}")
        st.code(traceback.format_exc())
        return None


# ---------------------------
# Streamlit UI
# ---------------------------
st.set_page_config(page_title="PO Tracking Processor", page_icon="📊", layout="centered")

st.title("📊 PO Tracking Data Processor (Streamlit)")
st.write("Automatically process forecast + firm data, merge months, add formulas, and export Excel.")

uploaded_file = st.file_uploader("Choose Excel File (.xls/.xlsx)", type=["xls", "xlsx"])

if uploaded_file:
    if st.button("▶ Run Processing"):
        result = process_file(uploaded_file)

        if result:
            today_str = datetime.today().strftime("%Y%m%d")
            filename = f"PO_Tracking_{today_str}.xlsx"

            st.success("✅ Processing completed!")
            st.download_button(
                label="⬇ Download Result Excel",
                data=result,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

st.markdown("---")
st.caption("Powered by **Tins Automation ©** · Streamlit Cloud Ready")
