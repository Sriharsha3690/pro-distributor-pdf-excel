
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

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Sales Converter")
        st.button("Open Sales Converter", on_click=go_sales,
                  use_container_width=True)

    with col2:
        st.subheader("Purchase Converter")
        st.button("Open Purchase Converter", on_click=go_purchase,
                  use_container_width=True)

elif st.session_state.page == "Sales":
    st.title("🧾 Sales PDF Converter")
    st.button("← Back to Home", on_click=go_home)

    uploaded_files = st.file_uploader(
        "Upload Sales Invoice PDFs",
        type=["pdf"],
        accept_multiple_files=True,
        max_upload_size=20,
        help="Select up to 50 PDF files. Each PDF can be up to 20 MB."
    )

    if uploaded_files:
        if len(uploaded_files) > 50:
            st.error("Maximum 50 PDFs allowed per batch.")
        else:
            st.success(f"{len(uploaded_files)} PDF files selected.")

            for file in uploaded_files:
                st.write(f"📄 {file.name} — {file.size / 1024 / 1024:.2f} MB")

            st.info("PDF extraction and Excel generation will be added next.")

elif st.session_state.page == "Purchase":
    st.title("📥 Purchase PDF Converter")
    st.button("← Back to Home", on_click=go_home)
    st.info("Purchase Converter will be developed separately.")
