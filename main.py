import streamlit as st
import pandas as pd
import math
from io import BytesIO

st.title("Manamelkudi Guide Value Calculator")

uploaded = st.file_uploader("Upload Excel", type=["xlsx"])

if uploaded:
    df = pd.read_excel(uploaded)

    def calculate(value):
        if pd.isna(value) or value == 0:
            return value

        value = float(value)
        increased = value * 1.20

        if value <= 999:
            return math.ceil(increased / 5) * 5
        else:
            return math.ceil(increased / 500) * 500

    if st.button("Process Excel"):
        df.iloc[:, 13] = df.iloc[:, 10].apply(calculate)

        output = BytesIO()
        df.to_excel(output, index=False)
        output.seek(0)

        st.download_button(
            "Download Updated Excel",
            output,
            "Updated_Excel.xlsx"
        )
