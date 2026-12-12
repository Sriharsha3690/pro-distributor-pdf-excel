
import streamlit as st

st.set_page_config(
    page_title="Pro Distributor - PDF Converter",
    page_icon="📄",
    layout="wide"
)

st.title("📦 Pro Distributor")
st.subheader("PDF to Excel Converter")

st.write("Convert your invoice PDFs into Excel files.")

st.divider()

col1, col2 = st.columns(2)

with col1:
    st.subheader("🧾 Sales Converter")
    st.write("Convert sales invoices into Excel.")
    st.button("Open Sales Converter", use_container_width=True)

with col2:
    st.subheader("📥 Purchase Converter")
    st.write("Convert purchase bills into Excel.")
    st.button("Open Purchase Converter", use_container_width=True)

st.divider()

st.info("Welcome! Your PDF to Excel application is ready for development.")
