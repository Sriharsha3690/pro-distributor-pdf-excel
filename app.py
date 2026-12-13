import re
from datetime import datetime
from io import BytesIO

import fitz
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Pro Distributor PDF to Excel", page_icon="📄", layout="wide")

COLUMNS = [
    "Invoice No", "Invoice Date", "Customer Code", "Customer Name",
    "Customer Mobile", "Customer GSTIN", "Customer Address",
    "Route / Beat", "Salesman Name", "HSN", "Item Name", "Qty",
    "MRP", "Rate", "Disc Amt", "CD %", "Taxable Amount",
    "CGST %", "CGST Amount", "SGST %", "SGST Amount",
    "CESS Amount", "Net Amount"
]


def center(word):
    return (word[0] + word[2]) / 2


def mid_y(word):
    return (word[1] + word[3]) / 2


def words_on_line(words, y, tol=2.8):
    return [w for w in words if abs(mid_y(w) - y) <= tol]


def text_in_x_band(words, x1, x2):
    # Classify by the CENTER of each word, not its left edge.
    # This prevents values near column borders (e.g. Qty=2, MRP=4025.00)
    # from being merged into the preceding column.
    selected = [w for w in words if x1 <= center(w) < x2]
    return " ".join(w[4] for w in sorted(selected, key=lambda z: z[0])).strip()


def join_words(words):
    return " ".join(w[4] for w in sorted(words, key=lambda z: z[0])).strip()


def first_match(pattern, text, flags=re.I | re.S):
    m = re.search(pattern, text, flags)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""


def clean_number(value):
    value = (value or "").replace(",", "").strip()
    value = re.sub(r"[^0-9.\-]", "", value)
    if not value:
        return ""
    try:
        return float(value)
    except ValueError:
        return ""


def label_value(text, label, next_label=None):
    # Text extraction may put the value on the same or following line.
    if next_label:
        pat = rf"{label}\s*:?\s*(.*?)\s*(?={next_label}\s*:|$)"
    else:
        pat = rf"{label}\s*:?\s*([^\n]+)"
    return first_match(pat, text)


def parse_page(page, filename, page_no):
    words = page.get_text("words")
    full_text = page.get_text("text")
    out, warnings = [], []

    # Invoice number/date are read from labels, avoiding hard-coded page positions.
    inv_no = first_match(r"Invoice No\.?\s*:?\s*(\d{3,})", full_text)
    inv_date = first_match(r"Invoice Date\s*:?\s*(\d{2}[/-]\d{2}[/-]\d{4})", full_text)
    if not inv_no:
        warnings.append(f"Page {page_no}: invoice number not found")
    if inv_date:
        inv_date = inv_date.replace("-", "/")
        try:
            datetime.strptime(inv_date, "%d/%m/%Y")
        except ValueError:
            warnings.append(f"Page {page_no}: invoice date format not recognised")
    else:
        warnings.append(f"Page {page_no}: invoice date not found")

    # Customer block: use the billed-to name and nearby GST/mobile/address.
    customer_name = ""
    customer_code = ""
    for line in full_text.splitlines():
        m = re.search(r"^\s*(.*?)\s+\(([A-Z0-9]{4,})\)\s*$", line.strip())
        if m and not customer_name:
            customer_name, customer_code = m.group(1).strip(), m.group(2).strip()
    if not customer_name:
        # Fallback to first customer-like line after the billed-to heading.
        m = re.search(r"Details of Receiver.*?\n(.*?)\n", full_text, re.I | re.S)
        if m:
            customer_name = re.sub(r"\s+", " ", m.group(1)).strip()

    mobile = ""
    m = re.search(r"Phone No\.?\s*:?\s*(\d{10})", full_text, re.I)
    if m:
        mobile = m.group(1)
    gstin = ""
    gst_matches = re.findall(r"\b\d{2}[A-Z0-9]{13}\b", full_text.upper())
    gst_matches = [g for g in gst_matches if g != "36AIKPP6111D1ZG"]
    if gst_matches:
        gstin = gst_matches[0]

    # Address: retain customer address lines around billed-to/consignee block.
    address = ""
    m = re.search(
        r"Details of Receiver\s*\(Billed to\)(.*?)"
        r"(?:IRN NO\.?|ACK NO\.?|EWB NO\.?)",
        full_text, re.I | re.S
    )
    if m:
        block = m.group(1)
        lines = [re.sub(r"\s+", " ", x).strip(" ,:") for x in block.splitlines() if x.strip()]
        filtered = []
        for line in lines:
            if line == customer_name or re.search(r"^(State Name|GSTIN|Phone No|PAN No|Details of Consignee)", line, re.I):
                continue
            if re.search(r"\b\d{10}\b|\b\d{2}[A-Z0-9]{13}\b", line):
                continue
            if len(line) > 3:
                filtered.append(line)
        address = ", ".join(filtered[:3])

    # Header metadata, with both supported label styles.
    salesman = first_match(r"Salesman\s*:?\s*([^\n]+)", full_text)
    if not salesman:
        salesman = first_match(r"Sales Man Name\s*:?\s*([^\n]+)", full_text)
    beat = first_match(r"Beat Name\s*:?\s*([^\n]+)", full_text)
    if not beat:
        beat = first_match(r"Beat\s*/\s*Market\s*:?\s*([^\n]+)", full_text)
    beat = re.sub(r"^(?:Market\s*:?\s*)", "", beat, flags=re.I).strip()

    # Find item table row anchors by HSN tokens. The item table starts below its header.
    hsn_words = [
        w for w in words
        if 175 <= center(w) < 228 and re.fullmatch(r"\d{8}", w[4])
        and 275 <= mid_y(w) <= 420
    ]
    row_ys = []
    for w in sorted(hsn_words, key=lambda z: mid_y(z)):
        y = mid_y(w)
        if not any(abs(y - old) < 4 for old in row_ys):
            row_ys.append(y)

    # Column boundaries are midpoints between the actual column centers.
    # Values are classified by word center to preserve empty cells.
    bounds = [228, 256, 291, 330, 357, 385, 422, 446, 478, 502, 538, 580]
    for row_index, y in enumerate(row_ys, start=1):
        row = words_on_line(words, y, tol=2.8)

        # Product descriptions can wrap onto a second line. Gather words in the
        # description area until the next HSN row or the table footer.
        next_y = row_ys[row_index] if row_index < len(row_ys) else 420
        desc_words = [
            w for w in words
            if 35 <= center(w) < 178 and y - 3 <= mid_y(w) < next_y - 2
            and mid_y(w) < 420
        ]
        item_name = " ".join(w[4] for w in sorted(desc_words, key=lambda z: (mid_y(z), z[0])))
        item_name = re.sub(r"^\s*\d+\s+", "", item_name).strip()
        hsn = next((w[4] for w in row if 175 <= center(w) < 228 and re.fullmatch(r"\d{8}", w[4])), "")

        # Use x-center classification. Blank columns remain blank, never shift.
        vals = [text_in_x_band(row, bounds[i], bounds[i + 1]) for i in range(len(bounds)-1)]
        qty, mrp, rate, disc, cd, taxable, cgst_pct, cgst_amt, sgst_pct, sgst_amt, net = vals

        if not item_name or not hsn:
            warnings.append(f"Page {page_no}, row {row_index}: product name or HSN unclear; row skipped")
            continue

        out.append({
            "Invoice No": inv_no, "Invoice Date": inv_date,
            "Customer Code": customer_code, "Customer Name": customer_name,
            "Customer Mobile": mobile, "Customer GSTIN": gstin,
            "Customer Address": address, "Route / Beat": beat,
            "Salesman Name": salesman, "HSN": hsn, "Item Name": item_name,
            "Qty": clean_number(qty), "MRP": clean_number(mrp),
            "Rate": clean_number(rate), "Disc Amt": clean_number(disc),
            "CD %": clean_number(cd), "Taxable Amount": clean_number(taxable),
            "CGST %": clean_number(cgst_pct), "CGST Amount": clean_number(cgst_amt),
            "SGST %": clean_number(sgst_pct), "SGST Amount": clean_number(sgst_amt),
            "CESS Amount": 0.0, "Net Amount": clean_number(net),
            "_source": f"{filename} / page {page_no}"
        })

    if not out:
        warnings.append(f"Page {page_no}: no item rows detected")
    return out, warnings


def extract_pdfs(uploaded_files):
    records, warnings = [], []
    for uploaded in uploaded_files:
        try:
            doc = fitz.open(stream=uploaded.getvalue(), filetype="pdf")
        except Exception as exc:
            warnings.append(f"{uploaded.name}: unable to open PDF ({exc})")
            continue
        for page_no, page in enumerate(doc, start=1):
            if not page.get_text("text").strip():
                warnings.append(f"{uploaded.name}, page {page_no}: scanned page; OCR is not enabled, skipped")
                continue
            rows, page_warnings = parse_page(page, uploaded.name, page_no)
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
        ws.row_dimensions[1].height = 34
        for cell in ws[1]:
            cell.font = __import__("openpyxl").styles.Font(bold=True, color="FFFFFF")
            cell.fill = __import__("openpyxl").styles.PatternFill("solid", fgColor="1F4E78")
            cell.alignment = __import__("openpyxl").styles.Alignment(horizontal="center", vertical="center", wrap_text=True)
        widths = [12,14,14,32,16,20,40,20,28,13,40,10,12,12,12,10,16,10,14,10,14,12,14]
        for i, width in enumerate(widths, start=1):
            ws.column_dimensions[__import__("openpyxl").utils.get_column_letter(i)].width = width
        ws.sheet_view.showGridLines = False
    buffer.seek(0)
    return buffer


st.title("Pro Distributor – PDF to Excel Converter")
st.caption("Sales invoice converter · One Excel sheet: Sales_Items")
st.info("Upload text-based sales invoice PDFs. Review extracted rows before downloading. Blank PDF cells are kept blank; values are assigned by their column positions.")

uploaded_files = st.file_uploader("Upload one or more Sales PDF files", type=["pdf"], accept_multiple_files=True)
if uploaded_files and st.button("Extract Sales Data", type="primary"):
    with st.spinner("Reading invoices and extracting item rows..."):
        records, warnings = extract_pdfs(uploaded_files)
    st.session_state["sales_records"] = records
    st.session_state["sales_warnings"] = warnings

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
        edited = st.data_editor(df[COLUMNS], use_container_width=True, hide_index=True, num_rows="dynamic", key="sales_editor")
        st.write(f"Detected **{len(edited)} product rows** from the uploaded PDFs.")
        critical = ["Invoice No", "Invoice Date", "Customer Name", "HSN", "Item Name", "Qty", "MRP", "Rate", "Taxable Amount", "Net Amount"]
        missing = {c: int(edited[c].fillna("").astype(str).str.strip().eq("").sum()) for c in critical}
        missing = {k:v for k,v in missing.items() if v}
        if missing:
            st.warning("Review missing required fields: " + ", ".join(f"{k}: {v}" for k,v in missing.items()))
        else:
            st.success("Required fields are populated. Verify every invoice against its PDF before downloading.")
        confirm = st.checkbox("I checked the extracted rows against the original PDF and confirm they are correct.")
        if confirm:
            st.download_button(
                "Download Sales_Items.xlsx", data=make_excel(edited),
                file_name="Pro_Distributor_Sales_Items.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )
        else:
            st.caption("Download is enabled only after you confirm the reviewed data.")
    else:
        st.error("No item rows were extracted. This PDF may be scanned or use an unsupported layout.")
    if warnings:
        with st.expander(f"Warnings ({len(warnings)})", expanded=True):
            for warning in warnings:
                st.write("• " + warning)

st.divider()
st.caption("This tool creates an Excel file only. It does not post sales, change stock, or update customer outstanding balances.")
