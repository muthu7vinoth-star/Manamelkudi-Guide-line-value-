import io
import math
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Guideline Value Updater")
st.title("Guideline Value +20% Updater")
st.write("K column மதிப்பை 20% உயர்த்தி, round செய்து N column-ல் எழுதும்.")

uploaded = st.file_uploader("Excel (.xlsx) file-ஐ upload செய்யவும்", type=["xlsx"])

if uploaded is not None:
    wb = load_workbook(uploaded)
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        value = ws.cell(row=row, column=11).value

        if value is None or value == 0:
            ws.cell(row=row, column=14).value = value
            continue

        try:
            value = float(str(value).replace(",", "").strip())
            increased = round(value * 1.20, 6)

            if value <= 999:
                result = math.ceil(increased / 5) * 5
            else:
                result = math.ceil(increased / 500) * 500

            ws.cell(row=row, column=14).value = result
        except (ValueError, TypeError):
            ws.cell(row=row, column=14).value = value

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    st.success("Successfully Completed!")
    st.download_button(
        label="Updated Excel-ஐ Download செய்ய",
        data=buffer,
        file_name="Updated_Excel.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )