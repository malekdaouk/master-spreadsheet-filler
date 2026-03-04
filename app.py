import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from io import BytesIO

TEMPLATE_PATH = "MasterSpreadSheet.xlsx"
START_ROW = 21

REQUIRED = ["Q/NQ","Account","Symbol","Market Value","Unrealized"]

st.set_page_config(page_title="Master Spreadsheet Filler", page_icon="📄", layout="centered")
st.title("📄 Master Spreadsheet Filler")
st.write("Upload your input Excel file. The app will fill the template and return a new Excel file to download.")

uploaded = st.file_uploader("Upload input Excel", type=["xlsx", "xls"])

if uploaded is not None:
    try:
        df = pd.read_excel(uploaded)

        missing = [c for c in REQUIRED if c not in df.columns]
        if missing:
            st.error(f"Missing columns: {missing}")
            st.stop()

        wb = load_workbook(TEMPLATE_PATH)
        ws = wb.active

        for i, row in df.iterrows():
            r = START_ROW + i
            ws.cell(r,1).value = row["Q/NQ"]
            ws.cell(r,2).value = row["Account"]
            ws.cell(r,3).value = row["Symbol"]
            ws.cell(r,4).value = row["Market Value"]
            ws.cell(r,5).value = row["Unrealized"]

        out = BytesIO()
        wb.save(out)
        out.seek(0)

        st.success("Done. Download your filled spreadsheet below.")

        st.download_button(
            label="⬇️ Download Filled_MasterSpreadsheet.xlsx",
            data=out,
            file_name="Filled_MasterSpreadsheet.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        with st.expander("Preview input data"):
            st.dataframe(df.head(50))

    except Exception as e:
        st.exception(e)
else:
    st.info("Upload an Excel file to begin.")