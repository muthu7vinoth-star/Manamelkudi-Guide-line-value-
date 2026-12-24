import io
import math
import os
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Guideline Value Updater")
st.title("Guideline Value +20% Updater")
st.write("It Changes the Sub Committee rate to convert 20%")

uploaded = st.file_uploader("Excel (.xlsx) file here to upload", type=["xlsx"])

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

    base_name = os.path.splitext(uploaded.name)[0]
    output_name = f"{base_name}.xlsx"

    st.success("Successfully Completed!")
    st.download_button(
        label="Updated Excel Click to Download Here",
        data=buffer,
        file_name=output_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )