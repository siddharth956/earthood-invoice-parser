
import streamlit as st
import pdfplumber
import pandas as pd
import re
from io import BytesIO

st.set_page_config(page_title="Invoice Parser – Earthood", layout="centered")

# Earthood-themed styling
st.markdown("""
    <style>
        body {
            background-color: #f7f7f7;
        }
        .main {
            background-color: #ffffff;
            border-radius: 10px;
            padding: 20px;
        }
        h1 {
            color: #2c3e50;
        }
        .stButton>button {
            background-color: #1a5b3c;
            color: white;
            border-radius: 5px;
        }
    </style>
""", unsafe_allow_html=True)

st.title("🔍 Earthood PDF Invoice Parser")
st.markdown("Upload gas invoices (PDFs) to extract billing period, consumption (kWh), and meter ID.")

uploaded_files = st.file_uploader("Upload Invoice PDFs", type=["pdf"], accept_multiple_files=True)

data = []

def extract_info(text):
    billing_match = re.search(r"Bill From\s+(\d{2}/\d{2}/\d{4})\s+Bill To\s+(\d{2}/\d{2}/\d{4})", text)
    billing_period = f"{billing_match.group(1)} – {billing_match.group(2)}" if billing_match else ""

    meter_match = re.search(r"MSN\s+([A-Z0-9]+)", text)
    meter_id = meter_match.group(1) if meter_match else ""

    consumption_match = re.search(r"\)\s*=\s*([\d,\.]+)\s*KWH", text.upper())
    consumption = consumption_match.group(1).replace(",", "") if consumption_match else ""
    unit = "kWh" if consumption else ""

    return billing_period, consumption, unit, meter_id

if uploaded_files:
    for file in uploaded_files:
        with pdfplumber.open(file) as pdf:
            text = ''
            for page in pdf.pages:
                text += page.extract_text() + '\n'
            billing_period, consumption, unit, meter_id = extract_info(text)
            data.append({
                "File Name": file.name,
                "Billing Period": billing_period,
                "Consumption": consumption,
                "Unit": unit,
                "Meter ID": meter_id
            })

    df = pd.DataFrame(data)
    st.success("✅ Parsing complete.")
    st.dataframe(df)

    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name="Parsed Data")
    st.download_button("📥 Download Excel", data=output.getvalue(),
                       file_name="parsed_invoice_data.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
