import re
from io import BytesIO

import fitz
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Pro Distributor | Sales Converter", page_icon="📦", layout="wide")

COLUMNS = [
    "Invoice No", "Invoice Date", "Customer Code", "Customer Name",
    "Customer Mobile", "Customer GSTIN", "Customer Address",
    "HSN", "Item Name", "Qty", "MRP", "Rate", "Disc Amt", "CD %",
    "Taxable Amount", "CGST %", "CGST Amount", "SGST %", "SGST Amount",
    "CESS Amount", "Net Amount"
]

NUMBER = re.compile(r"(?<![A-Za-z])(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?")

def first(pattern, text, default=""):
    match = re.search(pattern, text, re.I | re.M)
    return match.group(1).strip() if match else default

def parse_invoice_page(text, page_number):
    # This first version is tailored to the Venkateshwara Enterprises A4 invoice layout.
    invoice_no = first(r"Invoice No\.?\s*:\s*\n?\s*(\d+)", text)
    invoice_date = first(r"Invoice Date\s*:\s*\n?\s*([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})", text)

    # Consignee line commonly contains CUSTOMER NAME (CUSTOMER CODE).
    consignee = first(
        r"Details of Consignee.*?\n(.*?)\n",
        text
    )
    if not consignee:
        consignee = first(r"\n([^\n]+?)\s+\(([A-Za-z0-9]+\)\s*$", text)

    code_match = re.search(r"^(.*?)\s*\(([A-Za-z0-9]+)\)\s*$", consignee)
    customer_name = code_match.group(1).strip() if code_match else consignee.strip()
    customer_code = code_match.group(2).strip() if code_match else ""

    customer_gstin = first(r"GSTIN NO\.?\s*:\s*\n?\s*([0-9A-Z]{15})", text)
    customer_mobile = first(r"(?m)^(\d{10})$", text)

    # Address is taken from the consignee block; retain the visible lines, without guessing.
    address = ""
    if "Details of Consignee" in text:
        block = text.split("Details of Consignee", 1)[1].split("IRN NO.", 1)[0]
        lines = [x.strip(" :") for x in block.splitlines() if x.strip()]
        address_lines = []
        for line in lines:
            if customer_name and customer_name in line:
                continue
            if "GSTIN" in line or "Phone No" in line or "State Name" in line or "PAN No" in line:
                continue
            if re.fullmatch(r"[0-9A-Z]{15}", line) or re.fullmatch(r"\d{10}", line):
                continue
            if line in (":",):
                continue
            address_lines.append(line)
        address = ", ".join(address_lines[:4]).strip(" ,")

    # Product table starts after its column headings and ends before the invoice total.
    if "Product Description" not in text or "TOTAL ( IN WORDS )" not in text:
        return [], f"Page {page_number}: product table boundaries were not found."
    table_text = text.split("Product Description", 1)[1].split("TOTAL ( IN WORDS )", 1)[0]

    hsn_matches = list(re.finditer(r"(?<!\d)(\d{8})(?!\d)", table_text))
    rows = []
    for idx, hsn_match in enumerate(hsn_matches):
        prefix_start = 0 if idx == 0 else hsn_matches[idx - 1].end()
        description_part = table_text[prefix_start:hsn_match.start()]
        # Use the last non-empty line before HSN as the product description; remove serial number.
        desc_lines = [x.strip() for x in description_part.splitlines() if x.strip()]
        if not desc_lines:
            continue
        description = desc_lines[-1]
        description = re.sub(r"^\d+\s*", "", description).strip()
        if not description:
            continue

        following = table_text[hsn_match.end():]
        if idx + 1 < len(hsn_matches):
            following = following[:hsn_matches[idx + 1].start() - hsn_match.end()]
        nums = NUMBER.findall(following)
        if len(nums) < 11:
            continue
        vals = [float(x.replace(",", "")) for x in nums[:11]]
        qty, mrp, rate, disc, cd, taxable, cgst_pct, cgst_amt, sgst_pct, sgst_amt, net = vals

        rows.append({
            "Invoice No": invoice_no,
            "Invoice Date": invoice_date,
            "Customer Code": customer_code,
            "Customer Name": customer_name,
            "Customer Mobile": customer_mobile,
            "Customer GSTIN": customer_gstin,
            "Customer Address": address,
            "HSN": hsn_match.group(1),
            "Item Name": description,
            "Qty": qty,
            "MRP": mrp,
            "Rate": rate,
            "Disc Amt": disc,
            "CD %": cd if cd != 0 else ("" if re.search(r"\n\s*\n", following[:80]) else cd),
            "Taxable Amount": taxable,
            "CGST %": cgst_pct,
            "CGST Amount": cgst_amt,
            "SGST %": sgst_pct,
            "SGST Amount": sgst_amt,
            "CESS Amount": 0.0,
            "Net Amount": net,
        })

    if not rows:
        return [], f"Page {page_number}: no product rows could be confidently extracted."
    return rows, ""

def main():
    st.title("📦 Pro Distributor")
    st.header("🧾 Sales PDF Converter")
    st.caption("Upload sales invoices and combine extracted product rows into one Sales_Items Excel sheet.")
    st.info("Initial parser is configured for the Venkateshwara Enterprises A4 invoice layout. Review every extracted row before importing.")

    uploaded = st.file_uploader(
        "Upload one PDF containing multiple invoices, or select multiple PDFs",
        type=["pdf"],
        accept_multiple_files=True
    )

    if uploaded:
        total_mb = sum(f.size for f in uploaded) / (1024 * 1024)
        st.write(f"**Files selected:** {len(uploaded)}  |  **Total size:** {total_mb:.1f} MB")

        if st.button("Extract invoices", type="primary"):
            all_rows = []
            warnings = []
            progress = st.progress(0)
            total_pages = 0

            docs = []
            for file in uploaded:
                try:
                    doc = fitz.open(stream=file.getvalue(), filetype="pdf")
                    docs.append((file.name, doc))
                    total_pages += len(doc)
                except Exception as exc:
                    warnings.append(f"{file.name}: could not open PDF ({exc}).")

            processed = 0
            for filename, doc in docs:
                for page_index, page in enumerate(doc):
                    page_text = page.get_text("text")
                    if not page_text.strip():
                        warnings.append(f"{filename}, page {page_index + 1}: no selectable text found. Scanned PDF OCR is not enabled in this first version.")
                    else:
                        rows, warning = parse_invoice_page(page_text, page_index + 1)
                        if rows:
                            for row in rows:
                                row["Source PDF"] = filename
                            all_rows.extend(rows)
                        if warning:
                            warnings.append(f"{filename}: {warning}")
                    processed += 1
                    progress.progress(processed / max(total_pages, 1))

            st.session_state["sales_rows"] = all_rows
            st.session_state["sales_warnings"] = warnings

    rows = st.session_state.get("sales_rows", [])
    warnings = st.session_state.get("sales_warnings", [])

    if warnings:
        with st.expander(f"Warnings ({len(warnings)})", expanded=True):
            for warning in warnings:
                st.warning(warning)

    if rows:
        df = pd.DataFrame(rows)
        # Keep exactly the approved import columns in the exported workbook.
        df = df.reindex(columns=COLUMNS)
        st.success(f"Extracted {len(df)} product rows. Review and edit before downloading.")
        edited = st.data_editor(df, use_container_width=True, num_rows="dynamic", key="sales_editor")
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            edited.to_excel(writer, sheet_name="Sales_Items", index=False)
            ws = writer.sheets["Sales_Items"]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True, color="FFFFFF")
                cell.fill = __import__("openpyxl").styles.PatternFill("solid", fgColor="17365D")
                cell.alignment = __import__("openpyxl").styles.Alignment(wrap_text=True, vertical="center")
            for col in ws.columns:
                letter = col[0].column_letter
                width = min(max(max(len(str(c.value or "")) for c in col) + 2, 12), 32)
                ws.column_dimensions[letter].width = width

        st.download_button(
            "⬇️ Download Sales_Items Excel",
            data=output.getvalue(),
            file_name="Pro_Distributor_Sales_Items.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
    elif uploaded:
        st.caption("Click **Extract invoices** to begin.")

if __name__ == "__main__":
    main()
