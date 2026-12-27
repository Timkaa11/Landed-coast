import streamlit as st
import pandas as pd
from landed_cost import calculate, save_workbook

st.title("landed cost calculator")
st.write("Upload a supplier quote file to compare landed cost.")

uploaded = st.file_uploader("Upload quotes", type=["csv", "xlsx"])

if uploaded is not None:
    if uploaded.name.endswith(".csv"):
        quotes = pd.read_csv(uploaded)
    else:
        quotes = pd.read_excel(uploaded)

    st.dataframe(quotes)

    ranked = calculate(quotes)
    st.dataframe(ranked[["rank", "supplier", "incoterm", "total_landed_cost_kzt", "landed_per_unit_kzt"]])

    best = ranked.iloc[0]
    st.success(f"Cheapest: {best['supplier']} at {best['landed_per_unit_kzt']:,.2f} KZT per unit.")

    save_workbook(ranked, "comparison.xlsx")
    with open("comparison.xlsx", "rb") as f:
        st.download_button("Download comparison.xlsx", f, file_name="comparison.xlsx")
