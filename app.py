import re
from io import BytesIO

import fitz
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment

st.set_page_config(page_title="Pro Distributor | Sales Converter", page_icon="📦", layout="wide")

COLUMNS = [
    "Invoice No", "Invoice Date", "Customer Code", "Customer Name",
    "Customer Mobile", "Customer GSTIN", "Customer Address",
    "HSN", "Item Name", "Qty", "MRP", "Rate", "Disc Amt", "CD %",
    "Taxable Amount", "CGST %", "CGST Amount", "SGST %", "SGST Amount",
    "CESS Amount", "Net Amount"
]

NUM_RE = re.compile(r"(?<![A-Za-z])(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?")

def clean_lines(text):
    return [line.strip() for line in text.splitlines() if line.strip()]

def value_after_label(lines, label):
    for i, line in enumerate(lines):
        if line.rstrip(":").strip().lower() == label.lower():
            for candidate in lines[i + 1:i + 8]:
                candidate = candidate.strip(" :")
                if candidate and candidate not in {
                    ":", "Original For Customer", "Credit"
                }:
                    return candidate
    return ""

def parse_customer_block(text):
    # The consignee block contains the actual billed/shipped customer details.
    if "Details of Consignee" not in text:
        return "", "", "", "", ""
    block = text.split("Details of Consignee", 1)[1].split("IRN NO.", 1)[0]
    lines = clean_lines(block)

    name = ""
    code = ""
    for line in lines:
        m = re.match(r"^(.*?)\s+\(([A-Za-z0-9]+)\s*\)?$", line)
        if m and len(m.group(1).strip()) > 2:
            name, code = m.group(1).strip(), m.group(2).strip()
            break

    gstin = ""
    gst_match = re.search(r"GSTIN\s*NO\.?\s*:?\s*([0-9A-Z]{15})", block, re.I)
    if not gst_match:
        gst_match = re.search(r"GSTIN\s*NO\.?\s*:?\s*\n\s*([0-9A-Z]{15})", block, re.I)
    if gst_match:
        gstin = gst_match.group(1)

    phones = re.findall(r"(?<!\d)\d{10}(?!\d)", block)
    mobile = phones[0] if phones else ""

    # Keep address lines, skipping labels, customer name repeats, GST/mobile/state metadata.
    address_lines = []
    for line in lines:
        if line == ":" or "Details of" in line:
            continue
        if name and name.lower() in line.lower():
            continue
        if re.search(r"GSTIN|Phone No|State Name|PAN No|Salesman|Beat Name|Telangana", line, re.I):
            continue
        if re.fullmatch(r"[0-9A-Z]{15}|\d{10}", line):
            continue
        if re.fullmatch(r"\([A-Za-z0-9]+\)", line):
            continue
        # Ignore the section heading fragment.
        if "shipped to" in line.lower():
            continue
        address_lines.append(line.strip(" ,:"))
    address = ", ".join(x for x in address_lines if x).strip(" ,")
    return code, name, mobile, gstin, address

def parse_product_rows(table_text, invoice, customer):
    # Product description can wrap across lines. HSN starts each product's numeric block.
    matches = list(re.finditer(r"(?<!\d)(\d{8})(?!\d)", table_text))
    rows = []
    for idx, match in enumerate(matches):
        start = 0 if idx == 0 else matches[idx - 1].end()
        desc_chunk = table_text[start:match.start()]
        desc_lines = clean_lines(desc_chunk)
        # Strip table headings and the serial number; retain all wrapped description lines.
        desc_lines = [
            re.sub(r"^\d+\s+", "", line).strip()
            for line in desc_lines
            if not re.search(r"Product Description|Sr\.|No\.", line, re.I)
        ]
        description = " ".join(x for x in desc_lines if x)
        description = re.sub(r"\s+", " ", description).strip()
        if not description:
            continue

        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(table_text)
        numeric_block = table_text[match.end():end]
        nums = [float(x.replace(",", "")) for x in NUM_RE.findall(numeric_block)]

        # Table row fields: Qty, MRP, Rate, Disc, optional CD, Taxable,
        # CGST %, CGST Amt, SGST %, SGST Amt, Net Amt.
        if len(nums) >= 11:
            qty, mrp, rate, disc, cd, taxable, cgst_pct, cgst_amt, sgst_pct, sgst_amt, net = nums[:11]
        elif len(nums) == 10:
            qty, mrp, rate, disc, taxable, cgst_pct, cgst_amt, sgst_pct, sgst_amt, net = nums
            cd = ""
        else:
            continue

        rows.append({
            "Invoice No": invoice["invoice_no"],
            "Invoice Date": invoice["invoice_date"],
            "Customer Code": customer["code"],
            "Customer Name": customer["name"],
            "Customer Mobile": customer["mobile"],
            "Customer GSTIN": customer["gstin"],
            "Customer Address": customer["address"],
            "HSN": match.group(1),
            "Item Name": description,
            "Qty": qty,
            "MRP": mrp,
            "Rate": rate,
            "Disc Amt": disc,
            "CD %": cd,
            "Taxable Amount": taxable,
            "CGST %": cgst_pct,
            "CGST Amount": cgst_amt,
            "SGST %": sgst_pct,
            "SGST Amount": sgst_amt,
            "CESS Amount": 0.0,
            "Net Amount": net,
        })
    return rows

def parse_invoice_page(text, page_number):
    lines = clean_lines(text)
    invoice_no = value_after_label(lines, "Invoice No.")
    invoice_date = value_after_label(lines, "Invoice Date")
    if not re.fullmatch(r"\d+", invoice_no or ""):
        invoice_no = ""
    if not re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", invoice_date or ""):
        invoice_date = ""

    customer = dict(zip(
        ["code", "name", "mobile", "gstin", "address"],
        parse_customer_block(text)
    ))

    if "Product Description" not in text:
        return [], f"Page {page_number}: product table heading was not found."
    table_text = text.split("Product Description", 1)[1]
    if "TOTAL ( IN WORDS )" in table_text:
        table_text = table_text.split("TOTAL ( IN WORDS )", 1)[0]

    invoice = {"invoice_no": invoice_no, "invoice_date": invoice_date}
    rows = parse_product_rows(table_text, invoice, customer)
    if not rows:
        return [], f"Page {page_number}: no product rows could be confidently extracted."
    if not invoice_no or not invoice_date or not customer["name"]:
        return rows, f"Page {page_number}: invoice/customer header needs manual review."
    return rows, ""

def make_excel(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.reindex(columns=COLUMNS).to_excel(writer, sheet_name="Sales_Items", index=False)
        ws = writer.sheets["Sales_Items"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 32
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for col in ws.columns:
            width = min(max(max(len(str(c.value or "")) for c in col) + 2, 12), 34)
            ws.column_dimensions[col[0].column_letter].width = width
    return output.getvalue()

def main():
    st.title("📦 Pro Distributor")
    st.header("🧾 Sales PDF Converter")
    st.caption("Convert sales invoices into one Excel file with the approved Sales_Items sheet.")
    st.info("Upload selectable-text Venkateshwara Enterprises A4 invoice PDFs. Check the preview carefully before using the Excel for import.")

    uploaded = st.file_uploader(
        "Upload one PDF containing multiple invoices, or select multiple PDFs",
        type=["pdf"], accept_multiple_files=True
    )

    if uploaded and st.button("Extract invoices", type="primary"):
        all_rows, warnings = [], []
        total_pages = 0
        opened = []
        for file in uploaded:
            try:
                doc = fitz.open(stream=file.getvalue(), filetype="pdf")
                opened.append((file.name, doc))
                total_pages += len(doc)
            except Exception as exc:
                warnings.append(f"{file.name}: Could not open PDF: {exc}")

        progress = st.progress(0)
        done = 0
        for filename, doc in opened:
            for page_index, page in enumerate(doc):
                page_text = page.get_text("text")
                if not page_text.strip():
                    warnings.append(f"{filename}, page {page_index + 1}: scanned/image PDF; OCR is not enabled yet.")
                else:
                    rows, warning = parse_invoice_page(page_text, page_index + 1)
                    for row in rows:
                        all_rows.append(row)
                    if warning:
                        warnings.append(f"{filename}, page {page_index + 1}: {warning}")
                done += 1
                progress.progress(done / max(total_pages, 1))

        st.session_state["sales_rows"] = all_rows
        st.session_state["sales_warnings"] = warnings

    rows = st.session_state.get("sales_rows", [])
    warnings = st.session_state.get("sales_warnings", [])
    if warnings:
        with st.expander(f"Review warnings ({len(warnings)})", expanded=True):
            for warning in warnings:
                st.warning(warning)

    if rows:
        df = pd.DataFrame(rows).reindex(columns=COLUMNS)
        st.success(f"Extracted {len(df)} product rows. Review the data before downloading.")
        edited = st.data_editor(df, use_container_width=True, num_rows="dynamic", key="sales_preview")
        st.download_button(
            "⬇️ Download Sales_Items Excel",
            data=make_excel(edited),
            file_name="Pro_Distributor_Sales_Items.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
    elif uploaded:
        st.caption("No product rows extracted yet. Check the warnings above.")

if __name__ == "__main__":
    main()
