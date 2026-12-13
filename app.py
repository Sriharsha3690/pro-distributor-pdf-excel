import re
from datetime import datetime
from io import BytesIO

import fitz
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Pro Distributor PDF to Excel", page_icon="📄", layout="wide")

COLUMNS = [
    "Invoice No", "Invoice Date", "Customer Code", "Customer Name",
    "Customer Mobile", "Customer GSTIN", "Customer Address", "HSN",
    "Item Name", "Qty", "MRP", "Rate", "Disc Amt", "CD %",
    "Taxable Amount", "CGST %", "CGST Amount", "SGST %",
    "SGST Amount", "CESS Amount", "Net Amount"
]


def words_in_band(words, y, tol=2.5):
    return [w for w in words if abs(((w[1] + w[3]) / 2) - y) <= tol]


def join_words(items):
    return " ".join(w[4] for w in sorted(items, key=lambda z: z[0])).strip()


def first_match(pattern, text, flags=re.I):
    m = re.search(pattern, text, flags)
    return m.group(1).strip() if m else ""


def parse_page(page, filename, page_no):
    words = page.get_text("words")
    full_text = page.get_text("text")
    out = []
    warnings = []

    # Invoice number and date are in a fixed block on the right of this invoice template.
    inv_no = join_words([w for w in words if 422 <= w[0] <= 560 and 42 <= w[1] <= 55])
    inv_date = join_words([w for w in words if 422 <= w[0] <= 560 and 55 <= w[1] <= 67])
    inv_no = re.sub(r"\s+", "", inv_no)
    inv_date = re.sub(r"\s+", "", inv_date)
    if not re.fullmatch(r"\d+", inv_no or ""):
        warnings.append("Invoice number could not be confidently read")
        inv_no = ""
    try:
        datetime.strptime(inv_date, "%d/%m/%Y")
    except Exception:
        warnings.append("Invoice date could not be confidently read")
        inv_date = ""

    # Consignee/customer identity and contact fields.
    name_band = [w for w in words if 140 <= w[1] <= 158 and 18 <= w[0] <= 330]
    name_line = join_words(name_band)
    code = first_match(r"\(([A-Z0-9]{4,})\)", name_line)
    customer_name = re.sub(r"\s*\([A-Z0-9]{4,}\)\s*$", "", name_line).strip()
    mobile = join_words([w for w in words if 190 <= w[1] <= 204 and 85 <= w[0] <= 180])
    mobile = re.sub(r"\D", "", mobile)
    if not re.fullmatch(r"\d{10}", mobile or ""):
        mobile = ""
    gst_candidates = []
    for w in words:
        if 202 <= w[1] <= 218:
            candidate = re.sub(r"\s", "", w[4]).upper()
            if re.fullmatch(r"[0-9]{2}[A-Z0-9]{13}", candidate) and candidate != "36AIKPP6111D1ZG":
                gst_candidates.append(candidate)
    customer_gstin = gst_candidates[0] if gst_candidates else ""

    # Address: use the shipped-to address lines only, excluding the customer name and labels.
    address_lines = []
    for y in (167, 179):
        line = join_words([w for w in words_in_band(words, y, 2.7) if w[0] >= 340])
        line = re.sub(r"\s+", " ", line).strip(" ,")
        if line and not re.search(r"^(State|GSTIN|Phone|PAN|Telangana)\b", line, re.I):
            address_lines.append(line)
    customer_address = ", ".join(address_lines)

    # Item rows: each row is anchored by an 8-digit HSN in the HSN column.
    hsn_words = [w for w in words if 175 <= w[0] <= 228 and 278 <= w[1] <= 625 and re.fullmatch(r"\d{8}", w[4])]
    seen_y = []
    for hw in sorted(hsn_words, key=lambda z: z[1]):
        y = (hw[1] + hw[3]) / 2
        if any(abs(y - old) < 4 for old in seen_y):
            continue
        seen_y.append(y)
        row = words_in_band(words, y, 2.8)
        def col(a, b):
            return join_words([w for w in row if a <= w[0] < b])
        item_words = [w for w in words if 36 <= w[0] < 178 and abs(((w[1] + w[3]) / 2) - y) <= 8]
        item_name = " ".join(w[4] for w in sorted(item_words, key=lambda z: (z[1], z[0])))
        hsn = hw[4]
        qty = col(228, 260)
        mrp = col(260, 295)
        rate = col(295, 330)
        disc = col(330, 360)
        cd = col(360, 388)
        taxable = col(388, 423)
        cgst_pct = col(423, 450)
        cgst_amt = col(450, 480)
        sgst_pct = col(480, 505)
        sgst_amt = col(505, 535)
        net = col(535, 580)

        # Clean row number at the start of product description.
        item_name = re.sub(r"^\d+\s+", "", item_name).strip()
        # Remove accidental table header fragments; never treat them as products.
        if not item_name or re.search(r"Product Description|Sr\.? No", item_name, re.I):
            warnings.append(f"Page {page_no}: product description unclear near row y={y:.1f}")
            continue
        out.append({
            "Invoice No": inv_no, "Invoice Date": inv_date,
            "Customer Code": code, "Customer Name": customer_name,
            "Customer Mobile": mobile, "Customer GSTIN": customer_gstin,
            "Customer Address": customer_address, "HSN": hsn,
            "Item Name": item_name, "Qty": qty, "MRP": mrp,
            "Rate": rate, "Disc Amt": disc, "CD %": cd,
            "Taxable Amount": taxable, "CGST %": cgst_pct,
            "CGST Amount": cgst_amt, "SGST %": sgst_pct,
            "SGST Amount": sgst_amt, "CESS Amount": "",
            "Net Amount": net,
            "_source": f"{filename} / page {page_no}"
        })

    if not out:
        warnings.append(f"Page {page_no}: no product rows detected")
    return out, warnings


def extract_pdfs(uploaded_files):
    records, warnings = [], []
    for uploaded in uploaded_files:
        data = uploaded.getvalue()
        try:
            doc = fitz.open(stream=data, filetype="pdf")
        except Exception as exc:
            warnings.append(f"{uploaded.name}: unable to open PDF ({exc})")
            continue
        for idx, page in enumerate(doc, start=1):
            if not page.get_text("text").strip():
                warnings.append(f"{uploaded.name}, page {idx}: no selectable text found. This scanned page needs OCR; it was not imported.")
                continue
            if not re.search(r"\bMRP\b", page.get_text("text"), re.I):
                warnings.append(f"{uploaded.name}, page {idx}: invoice table does not match the tested MRP-column layout; page skipped to prevent shifted values.")
                continue
            rows, page_warnings = parse_page(page, uploaded.name, idx)
            records.extend(rows)
            warnings.extend(f"{uploaded.name}: {w}" for w in page_warnings)
    return records, warnings


def make_excel(df):
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df[COLUMNS].to_excel(writer, index=False, sheet_name="Sales_Items")
        ws = writer.book["Sales_Items"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for column_cells in ws.columns:
            letter = column_cells[0].column_letter
            max_len = max((len(str(c.value)) if c.value is not None else 0) for c in column_cells)
            ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 32)
    buffer.seek(0)
    return buffer


st.title("Pro Distributor – PDF to Excel Converter")
st.caption("Sales invoice converter · One Excel sheet: Sales_Items")
st.info("Upload text-based sales invoice PDFs. Extracted rows are shown for review before Excel download. Scanned/image-only pages are skipped rather than guessed.")

uploaded_files = st.file_uploader("Upload one or more Sales PDF files", type=["pdf"], accept_multiple_files=True)
if uploaded_files:
    if st.button("Extract Sales Data", type="primary"):
        with st.spinner("Reading invoices and extracting item rows..."):
            records, warnings = extract_pdfs(uploaded_files)
        st.session_state["sales_records"] = records
        st.session_state["sales_warnings"] = warnings
        st.session_state["sales_file_names"] = [f.name for f in uploaded_files]

if "sales_records" in st.session_state:
    records = st.session_state["sales_records"]
    warnings = st.session_state.get("sales_warnings", [])
    st.divider()
    st.subheader("Extraction review")
    if records:
        df = pd.DataFrame(records)
        for col in COLUMNS:
            if col not in df.columns:
                df[col] = ""
        # Show editable import columns only; internal source column is retained separately.
        edited = st.data_editor(
            df[COLUMNS], use_container_width=True, hide_index=True,
            num_rows="dynamic", key="sales_editor"
        )
        st.write(f"Detected **{len(edited)} product rows** from the uploaded PDFs.")
        critical = [c for c in ["Invoice No", "Invoice Date", "Customer Name", "HSN", "Item Name", "Qty", "Rate", "Taxable Amount", "Net Amount"] if c in edited.columns]
        missing_by_col = {c: int(edited[c].fillna("").astype(str).str.strip().eq("").sum()) for c in critical}
        missing = {k: v for k, v in missing_by_col.items() if v}
        if missing:
            st.warning("Some required fields are blank. Review and correct them before importing: " + ", ".join(f"{k}: {v}" for k, v in missing.items()))
        else:
            st.success("Required fields are populated. Please verify the preview against the original PDF before downloading.")
        confirm = st.checkbox("I checked the extracted rows against the original PDF and confirm they are correct.")
        if confirm:
            excel = make_excel(edited)
            st.download_button("Download Sales_Items.xlsx", data=excel,
                               file_name="Pro_Distributor_Sales_Items.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               type="primary")
        else:
            st.caption("Download is enabled only after you confirm the reviewed data.")
    else:
        st.error("No sales item rows were extracted. Check that the PDF contains selectable text and matches the supported invoice layout.")
    if warnings:
        with st.expander(f"Warnings ({len(warnings)})", expanded=True):
            for warning in warnings:
                st.write("• " + warning)

st.divider()
st.caption("This tool creates an Excel file only. It does not post sales, change stock, or update customer outstanding balances.")
