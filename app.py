import re
from datetime import datetime
from io import BytesIO

import fitz
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Distro Pro – PDF to Excel", page_icon="📄", layout="wide")

COLUMNS = [
    "bill date", "BILL NO", "manual bill no", "beat\\route", "salesman",
    "customer code", "customer name", "phone no", "gst no", "item code",
    "item name", "mrp", "cases", "pcs", "free", "rate", "scheme %",
    "scheme amt", "cd%", "CD AMOUNT", "taxable amt", "CGST%",
    "CGSTAMOUNT", "SGST %", "SGST AMOUNT", "TOTAL"
]

# Final export columns follow the user's approved worksheet exactly.
# The parser's intermediate fields are intentionally mapped only where the
# source PDF provides a matching value. Unknown values remain blank.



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



def right_of_label(words, label, y_tol=3.0):
    """Return text to the right of a header label on the same visual line."""
    candidates = [w for w in words if w[4].strip().lower() == label.lower()]
    if not candidates:
        return ""
    lab = candidates[0]
    y = mid_y(lab)
    right = [w for w in words if abs(mid_y(w) - y) <= y_tol and w[0] > lab[2] + 2]
    return join_words(right)


def parse_pil_page(page, filename, page_no):
    """Parser for the PIL-style invoice with Product Description / Qty columns."""
    words = page.get_text("words")
    full_text = page.get_text("text")
    out, warnings = [], []

    # In this layout the value follows the Invoice No/Date labels in the header
    # text block, but PDF reading order can place both labels before both values.
    inv_match = re.search(
        r"Invoice\s*No\.?[\s\S]{0,180}?\b(\d{3,})\b\s+(\d{2}[/-]\d{2}[/-]\d{4})",
        full_text, re.I
    )
    inv_no = inv_match.group(1) if inv_match else ""
    inv_date = inv_match.group(2).replace("-", "/") if inv_match else ""
    if not inv_no:
        warnings.append(f"Page {page_no}: invoice number not found")
    if not inv_date:
        warnings.append(f"Page {page_no}: invoice date not found")

    customer_name, customer_code = "", ""
    m = re.search(r"Details of Consignee.*?\n\s*(.*?)\s*\(([A-Z0-9]{4,})\)", full_text, re.I | re.S)
    if m:
        customer_name, customer_code = re.sub(r"\s+", " ", m.group(1)).strip(), m.group(2).strip()
    if not customer_name:
        m = re.search(r"Details of Receiver.*?\n\s*(.*?)\s*\(([A-Z0-9]{4,})\)", full_text, re.I | re.S)
        if m:
            customer_name, customer_code = re.sub(r"\s+", " ", m.group(1)).strip(), m.group(2).strip()

    gstin = ""
    # Customer GSTIN is the GSTIN nearest the consignee block, not the firm's GSTIN.
    gst_matches = re.findall(r"\b\d{2}[A-Z0-9]{13}\b", full_text.upper())
    gst_matches = [g for g in gst_matches if g != "36AIKPP6111D1ZG"]
    if gst_matches:
        gstin = gst_matches[0]

    phones = re.findall(r"(?<!\d)\d{10}(?!\d)", full_text)
    phones = [x for x in phones if x != "9030240004"]
    mobile = phones[0] if phones else ""

    # Salesman and Beat Name are aligned horizontally with their values.
    salesman = right_of_label(words, "Salesman")
    beat = right_of_label(words, "Beat")
    # Remove a possible trailing label fragment; never treat a 10-digit phone as a route.
    salesman = re.sub(r"\s+", " ", salesman).strip(" :")
    beat = re.sub(r"\s+", " ", beat).strip(" :")
    beat = re.sub(r"^Name\s*:?\s*", "", beat, flags=re.I).strip()
    if re.fullmatch(r"\d{10}", beat):
        beat = ""

    # Product rows are anchored by the 8-digit HSN value in the HSN Code column.
    # The summary table uses a different x-position, so it is excluded.
    hsn_words = [w for w in words if 180 <= center(w) < 225
                 and re.fullmatch(r"\d{8}", w[4]) and 220 <= mid_y(w) <= 700]
    row_ys = []
    for w in sorted(hsn_words, key=lambda z: mid_y(z)):
        y = mid_y(w)
        if not any(abs(y - old) < 4 for old in row_ys):
            row_ys.append(y)

    def band_value(row_words, lo, hi):
        return clean_number(join_words([w for w in row_words if lo <= center(w) < hi]))

    for idx, y in enumerate(row_ys):
        row = [w for w in words if abs(mid_y(w) - y) <= 3.2]
        hsn = next((w[4] for w in row if 180 <= center(w) < 225 and re.fullmatch(r"\d{8}", w[4])), "")
        desc_words = [w for w in words if 35 <= center(w) < 180 and abs(mid_y(w) - y) <= 7.0]
        item_name = join_words(desc_words)
        # Remove leading serial number from the description.
        item_name = re.sub(r"^\d+\s+", "", item_name).strip()
        if not item_name or not hsn:
            warnings.append(f"Page {page_no}, row {idx+1}: product description/HSN unclear")
            continue

        qty = band_value(row, 235, 262)
        mrp = band_value(row, 262, 294)
        rate = band_value(row, 294, 336)
        disc = band_value(row, 336, 362)
        cd_pct = band_value(row, 362, 394)
        taxable = band_value(row, 394, 424)
        cgst_pct = band_value(row, 424, 452)
        cgst_amt = band_value(row, 452, 480)
        sgst_pct = band_value(row, 480, 510)
        sgst_amt = band_value(row, 510, 545)
        net_amt = band_value(row, 545, 590)

        out.append({
            "Invoice No": inv_no, "Invoice Date": inv_date,
            "Customer Code": customer_code, "Customer Name": customer_name,
            "Customer Mobile": mobile, "Customer GSTIN": gstin,
            "Route / Beat": beat, "Salesman Name": salesman,
            "HSN": hsn, "Item Name": item_name,
            "Qty": qty, "MRP": mrp, "Rate": rate,
            "Disc Amt": disc, "CD %": cd_pct,
            "Taxable Amount": taxable, "CGST %": cgst_pct,
            "CGST Amount": cgst_amt, "SGST %": sgst_pct,
            "SGST Amount": sgst_amt, "Net Amount": net_amt,
            "_source": f"{filename} / page {page_no}"
        })

    if not out:
        warnings.append(f"Page {page_no}: no PIL-style item rows detected")
    return out, warnings



def parse_dettol_page(page, filename, page_no):
    """Coordinate-based parser for the Dettol invoice layout."""
    words = page.get_text("words")
    out, warnings = [], []

    def value_right(anchor_text, y_tol=3.0, x_min=None):
        anchors = [w for w in words if w[4].strip().lower() == anchor_text.lower()]
        for anchor in anchors:
            y = mid_y(anchor)
            if x_min is not None and anchor[0] < x_min:
                continue
            right = [w for w in words if abs(mid_y(w)-y) <= y_tol and w[0] > anchor[2] + 2]
            value = join_words(right)
            if value:
                return value
        return ""

    # In this layout values are positioned to the right of their printed labels.
    invoice_no = value_right("Invoice")
    invoice_no = first_match(r"(\d{3,})", invoice_no)
    invoice_date = value_right("Date")
    invoice_date = first_match(r"(\d{2}[/-]\d{2}[/-]\d{4})", invoice_date)
    if invoice_date:
        invoice_date = invoice_date.replace("-", "/")

    # Salesman label is a three-word heading; take the value to its right.
    sales_anchor = next((w for w in words if w[4].lower() == "sales"), None)
    salesman = ""
    if sales_anchor:
        y = mid_y(sales_anchor)
        vals = [w for w in words if abs(mid_y(w)-y) <= 3 and w[0] > 60]
        salesman = join_words(vals).strip(" :")

    # Beat/Market and consignee Name are separate right-hand label/value pairs.
    beat_anchor = next((w for w in words if w[4].lower() == "beat"), None)
    beat = ""
    if beat_anchor:
        y = mid_y(beat_anchor)
        beat = join_words([w for w in words if abs(mid_y(w)-y) <= 3 and w[0] > beat_anchor[2]+2])
        beat = re.sub(r"^Market\s*:?\s*", "", beat, flags=re.I).strip(" :")

    name_anchor = next((w for w in words if w[4].lower() == "name" and w[0] > 230), None)
    customer_name = ""
    if name_anchor:
        y = mid_y(name_anchor)
        customer_name = join_words([w for w in words if abs(mid_y(w)-y) <= 3 and w[0] > name_anchor[2]+2]).strip(" :")

    mobile = value_right("No", x_min=395)
    mobile = first_match(r"(\d{10})", mobile)
    gst_matches = re.findall(r"\b\d{2}[A-Z0-9]{13}\b", page.get_text("text").upper())
    gst_matches = [g for g in gst_matches if g != "36AIKPP6111D1ZG"]
    gstin = gst_matches[0] if gst_matches else ""

    # Product rows: HSN can be 6 or 8 digits in this supplier's invoices.
    hsn_words = [w for w in words if 20 <= center(w) < 55
                 and re.fullmatch(r"\d{6,8}", w[4]) and 110 <= mid_y(w) <= 300]
    row_ys = []
    for w in sorted(hsn_words, key=lambda z: mid_y(z)):
        y = mid_y(w)
        if not any(abs(y-old) < 4 for old in row_ys):
            row_ys.append(y)

    def band(row, lo, hi):
        return clean_number(join_words([w for w in row if lo <= center(w) < hi]))

    for row_idx, y in enumerate(row_ys, start=1):
        row = words_on_line(words, y, tol=3.0)
        hsn = next((w[4] for w in row if 20 <= center(w) < 55 and re.fullmatch(r"\d{6,8}", w[4])), "")
        desc = [w for w in row if 82 <= center(w) < 205]
        item_name = join_words(desc)
        if not hsn or not item_name:
            continue
        mrp = band(row, 215, 248)
        cases = band(row, 248, 278)
        pcs = band(row, 278, 315)
        rate = band(row, 315, 355)
        scheme_other = band(row, 395, 435)
        taxable = band(row, 435, 470)
        cgst_pct = band(row, 470, 490)
        sgst_pct = band(row, 490, 515)
        total = band(row, 555, 590)
        out.append({
            "Invoice No": invoice_no, "Invoice Date": invoice_date,
            "Customer Code": "", "Customer Name": customer_name,
            "Customer Mobile": mobile, "Customer GSTIN": gstin,
            "Route / Beat": beat, "Salesman Name": salesman,
            "HSN": hsn, "Item Name": item_name,
            "MRP": mrp, "Cases": cases, "Qty": pcs,
            "Rate": rate, "Disc Amt": scheme_other,
            "Taxable Amount": taxable, "CGST %": cgst_pct,
            "CGST Amount": "", "SGST %": sgst_pct,
            "SGST Amount": "", "Net Amount": total,
            "_source": f"{filename} / page {page_no}"
        })

    if not invoice_no:
        warnings.append(f"Page {page_no}: invoice number not detected")
    if not invoice_date:
        warnings.append(f"Page {page_no}: invoice date not detected")
    # Continuation pages legitimately contain no product rows.
    if not out and "Page 2 of 2" not in page.get_text("text"):
        warnings.append(f"Page {page_no}: no Dettol invoice item rows detected")
    return out, warnings


def parse_page(page, filename, page_no):
    words = page.get_text("words")
    full_text = page.get_text("text")
    out, warnings = [], []

    # Detect the user's PIL invoice format and use its own table geometry.
    if "Product Description" in full_text and "Details of Consignee" in full_text:
        return parse_pil_page(page, filename, page_no)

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


def extract_pdfs(uploaded_files, invoice_type='Fevicol Invoice'):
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
            if invoice_type == "Dettol Invoice":
                rows, page_warnings = parse_dettol_page(page, uploaded.name, page_no)
            else:
                rows, page_warnings = parse_page(page, uploaded.name, page_no)
            records.extend(rows)
            warnings.extend(f"{uploaded.name}: {w}" for w in page_warnings)
    return records, warnings


def to_final_template(raw_df):
    """Map extracted source fields into the approved worksheet."""
    result = pd.DataFrame(index=raw_df.index, columns=COLUMNS)
    mapping = {
        "bill date": "Invoice Date",
        "manual bill no": "Invoice No",
        "beat\\route": "Route / Beat",
        "salesman": "Salesman Name",
        "customer code": "Customer Code",
        "customer name": "Customer Name",
        "phone no": "Customer Mobile",
        "gst no": "Customer GSTIN",
        "item name": "Item Name",
        "pcs": "Qty",
        "cases": "Cases",
        "mrp": "MRP",
        "rate": "Rate",
        "scheme amt": "Disc Amt",
        "cd%": "CD %",
        "taxable amt": "Taxable Amount",
        "CGST%": "CGST %",
        "CGSTAMOUNT": "CGST Amount",
        "SGST %": "SGST %",
        "SGST AMOUNT": "SGST Amount",
        "TOTAL": "Net Amount",
    }
    # BILL NO is an additional column and must always remain empty.
    result["BILL NO"] = ""
    for target, source in mapping.items():
        if source in raw_df.columns:
            result[target] = raw_df[source]
    # Keep unsupported fields blank. Dettol Case/Piece quantities are mapped separately;
    # Fevicol/PIL Qty continues to map to pcs only.
    for col in ["item code", "free", "scheme %", "CD AMOUNT"]:
        result[col] = ""
    return result.fillna("")


def make_excel(df):
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df[COLUMNS].to_excel(writer, index=False, sheet_name="Sheet1")
        ws = writer.book["Sheet1"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 34
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        widths = [13, 13, 15, 20, 24, 15, 30, 15, 20, 14, 36, 12, 10, 10, 10, 12, 12, 14, 10, 14, 15, 10, 14, 10, 14, 14]
        for i, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.sheet_view.showGridLines = False
    buffer.seek(0)
    return buffer



st.title("Distro Pro – PDF to Excel Converter")
st.caption("Fevicol and Dettol invoice converters · Separate workflows · Same approved Excel worksheet")
st.info("Choose the invoice format first. Each format has its own upload, extraction review and Excel export.")

invoice_type = st.sidebar.radio(
    "Select invoice format",
    ["Fevicol Invoice", "Dettol Invoice"],
    key="selected_invoice_format",
)
st.sidebar.caption("Each format uses its own PDF extraction rules and separate review data.")

# Keep the two workflows isolated. When the user switches formats, discard the
# previous workflow's active extraction so its review/export cannot reappear.
previous_type = st.session_state.get("active_invoice_type")
if previous_type != invoice_type:
    # Remove the active extraction and both upload widgets' stored values so
    # switching away and back cannot resurrect an older PDF or review table.
    for key in (
        "active_sales_records", "active_sales_warnings", "sales_confirmed",
        "sales_editor_fevi", "sales_editor_dettol",
        "pdf_upload_fevi", "pdf_upload_dettol",
        "confirm_fevi", "confirm_dettol",
    ):
        st.session_state.pop(key, None)
    st.session_state["active_invoice_type"] = invoice_type

format_key = "fevi" if invoice_type == "Fevicol Invoice" else "dettol"
uploader_key = f"pdf_upload_{format_key}"
uploaded_files = st.file_uploader(
    f"Upload {invoice_type} PDF file(s)",
    type=["pdf"],
    accept_multiple_files=True,
    key=uploader_key,
)

if uploaded_files and st.button("Extract Sales Data", type="primary", key=f"extract_{format_key}"):
    with st.spinner(f"Reading {invoice_type} and extracting item rows..."):
        records, warnings = extract_pdfs(uploaded_files, invoice_type)
    st.session_state["active_sales_records"] = records
    st.session_state["active_sales_warnings"] = warnings
    st.session_state["sales_confirmed"] = False

if st.session_state.get("active_invoice_type") == invoice_type and "active_sales_records" in st.session_state:
    records = st.session_state["active_sales_records"]
    warnings = st.session_state.get("active_sales_warnings", [])
    st.divider()
    st.subheader(f"{invoice_type} – Extraction review")
    if records:
        raw_df = pd.DataFrame(records)
        df = to_final_template(raw_df)
        edited = st.data_editor(
            df[COLUMNS], use_container_width=True, hide_index=True,
            num_rows="dynamic", key=f"sales_editor_{format_key}"
        )
        st.write(f"Detected **{len(edited)} product rows** from the {invoice_type} PDF(s).")
        st.warning("Some fields remain blank when they are not provided by the PDF: item code, cases, free quantity, scheme %, and cash discount amount. Review these against the original PDF. Do not assume blank means zero.")
        critical = ["bill date", "manual bill no", "customer name", "item name", "mrp", "rate", "taxable amt", "TOTAL"]
        missing = {c: int(edited[c].fillna("").astype(str).str.strip().eq("").sum()) for c in critical}
        missing = {k: v for k, v in missing.items() if v}
        if missing:
            st.warning("Review missing required fields: " + ", ".join(f"{k}: {v}" for k, v in missing.items()))
        else:
            st.success("Required fields are populated. Verify every invoice against its PDF before downloading.")
        confirm = st.checkbox(
            f"I checked the {invoice_type} rows against the original PDF and confirm they are correct.",
            key=f"confirm_{format_key}"
        )
        if confirm:
            st.download_button(
                f"Download {format_key.upper()}_Distro_Pro_Sales_Items.xlsx",
                data=make_excel(edited),
                file_name=f"{format_key.upper()}_Distro_Pro_Sales_Items.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key=f"download_{format_key}"
            )
        else:
            st.caption("Download is enabled only after you confirm the reviewed data.")
    else:
        st.error(f"No {invoice_type} item rows were extracted. This PDF may be scanned or use an unsupported layout.")
    if warnings:
        with st.expander(f"{invoice_type} warnings ({len(warnings)})", expanded=True):
            for warning in warnings:
                st.write("• " + warning)

st.divider()
st.caption("This tool creates an Excel file only. It does not post sales, change stock, or update customer outstanding balances.")
