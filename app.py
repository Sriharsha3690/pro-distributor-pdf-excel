
import streamlit as st

st.set_page_config(
    page_title="Pro Distributor",
    page_icon="📦",
    layout="wide"
)

if "page" not in st.session_state:
    st.session_state.page = "Home"

def go_home():
    st.session_state.page = "Home"

def go_sales():
    st.session_state.page = "Sales"

def go_purchase():
    st.session_state.page = "Purchase"

if st.session_state.page == "Home":

    st.title("📦 Pro Distributor")
    st.header("PDF to Excel Converter")
    st.write("Convert your invoice PDFs into Excel files.")

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("🧾 Sales Converter")
        st.write("Convert sales invoices into Excel.")
        st.button(
            "Open Sales Converter",
            on_click=go_sales,
            use_container_width=True
        )

    with col2:
        st.subheader("📥 Purchase Converter")
        st.write("Convert purchase bills into Excel.")
        st.button(
            "Open Purchase Converter",
            on_click=go_purchase,
            use_container_width=True
        )

elif st.session_state.page == "Sales":

    st.title("🧾 Sales Converter")
    st.write("Sales PDF conversion page.")
    st.button("← Back to Home", on_click=go_home)

elif st.session_state.page == "Purchase":

    st.title("📥 Purchase Converter")
    st.write("Purchase PDF conversion page.")
    st.button("← Back to Home", on_click=go_home)
