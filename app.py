import copy
import io
import re
from datetime import date

import openpyxl
import streamlit as st

st.set_page_config(
    page_title="Trade Doc Generator",
    page_icon="📄",
    layout="wide",
)

ITEM_TAGS = {
    "{{ITEM_NO}}": "no",
    "{{NOS}}": "nos",
    "{{SKU}}": "sku",
    "{{SUPPLIER_CODE}}": "supplier_code",
    "{{DESCRIPTION}}": "description",
    "{{QTY_CTN}}": "qty_ctn",
    "{{CTN}}": "ctn",
    "{{QTY}}": "qty",
    "{{PRICE}}": "price",
    "{{WEIGHT_CTN}}": "weight_ctn",
    "{{TOTAL_WEIGHT}}": "total_weight",
    "{{L}}": "l",
    "{{W}}": "w",
    "{{H}}": "h",
    "{{TOTAL_VOLUME}}": "total_volume",
}

MAX_SCAN_COL = 25
MAX_SCAN_ROW = 100


def detect_doc_type(sheet_name: str) -> str:
    """Kenali jenis dokumen dari nama sheet di template."""
    name = sheet_name.strip().upper()
    if "INV" in name or "INVOICE" in name:
        return "INVOICE"
    if "SC" in name or "SALES CONTRACT" in name:
        return "SC"
    if "PL" in name or "PACKING" in name:
        return "PL"
    if "PO" in name or "PURCHASE" in name:
        return "PO"
    if "QUOT" in name or "RFQ" in name:
        return "QUOTATION"
    return "INVOICE"


def read_simple_doc(uploaded_file, sheet_name: str = "PIPL货运专用", start_row: int = 2):
    """
    Baca daftar item dari file Simple Doc final.
    SESUAIKAN indeks kolom (1=A, 2=B, 3=C, dst.) dengan file Simple Doc final kamu.
    """
    wb = openpyxl.load_workbook(uploaded_file, data_only=True)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    items = []
    idx = 1
    for row in range(start_row, ws.max_row + 1):
        sku = ws.cell(row=row, column=1).value            # A
        description = ws.cell(row=row, column=2).value    # B
        qty = ws.cell(row=row, column=3).value            # C
        price = ws.cell(row=row, column=4).value          # D

        if description is None and sku is None and qty is None:
            continue

        items.append(
            {
                "no": idx,
                "nos": "",
                "sku": sku or "",
                "supplier_code": "",
                "description": description or "",
                "qty_ctn": 0,
                "ctn": 0,
                "qty": qty or 0,
                "price": price or 0,
                "weight_ctn": 0,
                "total_weight": 0,
                "l": 0,
                "w": 0,
                "h": 0,
                "total_volume": 0,
            }
        )
        idx += 1

    return items


def is_yellow_cell(cell) -> bool:
    """Deteksi apakah sel berwarna kuning (FFFFFF00)."""
    fill = cell.fill
    if not fill or not fill.fill_type or not fill.fgColor:
        return False
    if fill.fgColor.type == "rgb" and fill.fgColor.rgb:
        return fill.fgColor.rgb.upper().endswith("FFFF00")
    return False


def fill_header_by_label(ws, label_values: dict):
    """
    Isi header langsung ke sel label, tanda ':', atau sel berwarna kuning
    di baris yang sama (termasuk FREIGHT di kolom H).
    """
    scan_rows = min(ws.max_row, 50)
    for r in range(1, scan_rows + 1):
        for c in range(1, MAX_SCAN_COL + 1):
            cell = ws.cell(row=r, column=c)
            if not isinstance(cell.value, str):
                continue

            raw_text = cell.value
            norm = re.sub(r"\s+", " ", raw_text).strip().upper()
            clean_label = norm.rstrip(":").strip()

            for key_label, value in label_values.items():
                if not value:
                    continue
                target = key_label.upper()

                if clean_label != target and not norm.startswith(target):
                    continue

                # Kasus 1: Sel berisi ":" (mis. "INVOICE NO :", "DATE :")
                if ":" in raw_text:
                    prefix = raw_text.split(":", 1)[0]
                    cell.value = f"{prefix}: {value}"
                    break

                # Kasus 2: Sel di sebelah kanan (c+1 atau c+2) berisi ":"
                right_1 = ws.cell(row=r, column=c + 1)
                right_2 = ws.cell(row=r, column=c + 2)
                if isinstance(right_1.value, str) and right_1.value.strip().startswith(":"):
                    right_1.value = f": {value}"
                    break
                if isinstance(right_2.value, str) and right_2.value.strip().startswith(":"):
                    right_2.value = f": {value}"
                    break

                # Kasus 3: Cari sel kuning di sepanjang baris yang sama (mis. FREIGHT -> H20/H23)
                found_yellow = False
                for col_check in range(c + 1, MAX_SCAN_COL + 1):
                    target_cell = ws.cell(row=r, column=col_check)
                    if is_yellow_cell(target_cell):
                        target_cell.value = value
                        found_yellow = True
                        break

                if not found_yellow and is_yellow_cell(cell):
                    cell.value = f"{raw_text.strip()} {value}"
                break


def copy_cell_style(source_cell, target_cell):
    """Salin font, border, fill, alignment, dan number format ke baris baru."""
    if source_cell.has_style:
        target_cell.font = copy.copy(source_cell.font)
        target_cell.border = copy.copy(source_cell.border)
        target_cell.fill = copy.copy(source_cell.fill)
        target_cell.number_format = source_cell.number_format
        target_cell.alignment = copy.copy(source_cell.alignment)


def shift_formula_row(formula: str, old_row: int, new_row: int) -> str:
    """Geser referensi baris sederhana di rumus (misal: =G14*F14 -> =G15*F15)."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    pattern = re.compile(rf"(\$?[A-Z]+){old_row}\b")
    return pattern.sub(rf"\g<1>{new_row}", formula)


def update_sum_formulas(ws, item_start_row: int, inserted_count: int):
    """Perbarui rentang rumus SUM(...) yang mulai dari baris item_start_row."""
    if inserted_count <= 0:
        return

    sum_pattern = re.compile(
        r"(SUM\()(\$?[A-Z]+\$?(\d+)):(\$?[A-Z]+\$?(\d+))(\))",
        re.IGNORECASE,
    )

    max_r = min(ws.max_row, MAX_SCAN_ROW + inserted_count)
    for r in range(item_start_row + inserted_count, max_r + 1):
        for c in range(1, MAX_SCAN_COL + 1):
            val = ws.cell(row=r, column=c).value
            if not isinstance(val, str) or "SUM(" not in val.upper():
                continue

            def replacer(match):
                prefix, start_ref, start_r, end_ref, end_r, suffix = match.groups()
                if int(start_r) == item_start_row and int(end_r) >= item_start_row:
                    col_part = re.match(r"(\$?[A-Z]+\$?)", end_ref).group(1)
                    new_end_r = int(end_r) + inserted_count
                    return f"{prefix}{start_ref}:{col_part}{new_end_r}{suffix}"
                return match.group(0)

            ws.cell(row=r, column=c).value = sum_pattern.sub(replacer, val)


def fill_sheet(ws, header_tags: dict, label_values: dict, items: list):
    """Isi header (via label/bagian kuning & tag {{...}}) dan baris item."""
    # 1. Isi header berbasis label/bagian kuning
    fill_header_by_label(ws, label_values)

    item_template_row = None
    item_col_map = {}

    scan_rows = min(ws.max_row, MAX_SCAN_ROW)
    for row in ws.iter_rows(min_row=1, max_row=scan_rows, max_col=MAX_SCAN_COL):
        for cell in row:
            if not isinstance(cell.value, str):
                continue

            val = cell.value
            # 2. Tetap dukung tag {{...}} jika ada
            for tag, replacement in header_tags.items():
                if tag in val:
                    val = val.replace(tag, str(replacement))
            cell.value = val

            # 3. Deteksi baris item dari tag {{...}}
            for tag, key in ITEM_TAGS.items():
                if tag in val:
                    item_template_row = cell.row
                    item_col_map[cell.column] = key

    if not item_template_row or not items:
        return

    row_formulas = {}
    for col in range(1, MAX_SCAN_COL + 1):
        val = ws.cell(row=item_template_row, column=col).value
        if isinstance(val, str) and val.startswith("="):
            row_formulas[col] = val

    inserted = len(items) - 1
    if inserted > 0:
        ws.insert_rows(item_template_row + 1, amount=inserted)

    for i, item in enumerate(items):
        target_row = item_template_row + i
        for col in range(1, MAX_SCAN_COL + 1):
            src_cell = ws.cell(row=item_template_row, column=col)
            dst_cell = ws.cell(row=target_row, column=col)

            if i > 0:
                copy_cell_style(src_cell, dst_cell)

            if col in item_col_map:
                dst_cell.value = item[item_col_map[col]]
            elif col in row_formulas:
                dst_cell.value = shift_formula_row(
                    row_formulas[col], item_template_row, target_row
                )

    update_sum_formulas(ws, item_template_row, inserted)


def process_multisheet_template(
    template_file, headers_by_doc: dict, labels_by_doc: dict, items: list
) -> bytes:
    """Buka 1 file template multi-sheet dan isi tiap sheet."""
    wb = openpyxl.load_workbook(template_file)

    for ws in wb.worksheets:
        doc_type = detect_doc_type(ws.title)
        header_tags = headers_by_doc.get(doc_type, {})
        label_values = labels_by_doc.get(doc_type, {})
        fill_sheet(ws, header_tags, label_values, items)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


# --- UI STREAMLIT ---
st.title("Trade Doc Generator")
st.caption(
    "Upload file Simple Doc final dan template multi-sheet (.xlsx). "
    "Isian menu di bawah otomatis masuk ke bagian kuning/label pada template."
)

col_up1, col_up2 = st.columns(2)
with col_up1:
    simple_doc_file = st.file_uploader(
        "1. Upload Simple Doc Final (.xlsx)",
        type=["xlsx"],
    )
with col_up2:
    template_file = st.file_uploader(
        "2. Upload Template Multi-Sheet (.xlsx)",
        type=["xlsx"],
    )

output_filename_input = st.text_input(
    "Nama File Output (tanpa .xlsx)",
    value="",
    placeholder="Contoh: INV_BAOSHUO_DEC2026",
)

st.subheader("3. Edit Informasi Header per Dokumen")
tab_inv, tab_sc, tab_pl, tab_po, tab_quot = st.tabs(
    ["INVOICE", "SC", "PL", "PO", "QUOTATION"]
)

with tab_inv:
    c1, c2 = st.columns(2)
    with c1:
        inv_to = st.text_input("TO", key="inv_to")
        inv_address = st.text_area("ADDRESS", key="inv_address", height=80)
        inv_freight = st.text_input("FREIGHT", key="inv_freight")
    with c2:
        inv_no = st.text_input("INVOICE NO", key="inv_no")
        inv_date = st.date_input("DATE", value=date.today(), key="inv_date")
        inv_container_no = st.text_input("CONTAINER NO", key="inv_container_no")
        inv_pol = st.text_input("PORT OF LOADING", key="inv_pol")

with tab_sc:
    c1, c2 = st.columns(2)
    with c1:
        sc_to = st.text_input("TO", key="sc_to")
        sc_address = st.text_area("ADDRESS", key="sc_address", height=80)
    with c2:
        sc_no = st.text_input("SC NO", key="sc_no")
        sc_date = st.date_input("DATE", value=date.today(), key="sc_date")
        sc_freight = st.text_input("FREIGHT", key="sc_freight")
        sc_pol = st.text_input("PORT OF LOADING", key="sc_pol")

with tab_pl:
    c1, c2 = st.columns(2)
    with c1:
        pl_to = st.text_input("TO", key="pl_to")
        pl_address = st.text_area("ADDRESS", key="pl_address", height=80)
    with c2:
        pl_no = st.text_input("PACKING LIST NO", key="pl_no")
        pl_date = st.date_input("DATE", value=date.today(), key="pl_date")
        pl_container_no = st.text_input("CONTAINER NO", key="pl_container_no")

with tab_po:
    c1, c2 = st.columns(2)
    with c1:
        po_supplier = st.text_input("SUPPLIER", key="po_supplier")
        po_address = st.text_area("ADDRESS", key="po_address", height=80)
    with c2:
        po_no = st.text_input("PO NO", key="po_no")
        po_date = st.date_input("DATE", value=date.today(), key="po_date")
        po_freight = st.text_input("FREIGHT", key="po_freight")

with tab_quot:
    c1, c2 = st.columns(2)
    with c1:
        quot_to = st.text_input("To Company", key="quot_to")
        quot_address = st.text_area("Address", key="quot_address", height=80)
        quot_attention = st.text_input("Attention", key="quot_attention")
    with c2:
        quot_rfq_no = st.text_input("RFQ No", key="quot_rfq_no")
        quot_date = st.date_input("Date", value=date.today(), key="quot_date")
        quot_freight = st.text_input("Freight", key="quot_freight")

if st.button(
    "Generate Dokumen",
    type="primary",
    disabled=not (simple_doc_file and template_file),
):
    clean_name = output_filename_input.strip()
    if not clean_name:
        st.warning("Silakan isi Nama File Output terlebih dahulu.")
        st.stop()

    try:
        items = read_simple_doc(simple_doc_file)
        if not items:
            st.warning("Tidak ada data item yang terbaca dari file Simple Doc final.")
            st.stop()

        headers_by_doc = {
            "INVOICE": {
                "{{TO}}": inv_to,
                "{{ADDRESS}}": inv_address,
                "{{INVOICE_NO}}": inv_no,
                "{{DATE}}": inv_date.strftime("%Y-%m-%d"),
                "{{CONTAINER_NO}}": inv_container_no,
                "{{FREIGHT}}": inv_freight,
                "{{PORT_OF_LOADING}}": inv_pol,
            },
            "SC": {
                "{{TO}}": sc_to,
                "{{ADDRESS}}": sc_address,
                "{{SC_NO}}": sc_no,
                "{{DATE}}": sc_date.strftime("%Y-%m-%d"),
                "{{FREIGHT}}": sc_freight,
                "{{PORT_OF_LOADING}}": sc_pol,
            },
            "PL": {
                "{{TO}}": pl_to,
                "{{ADDRESS}}": pl_address,
                "{{PACKING_LIST_NO}}": pl_no,
                "{{DATE}}": pl_date.strftime("%Y-%m-%d"),
                "{{CONTAINER_NO}}": pl_container_no,
            },
            "PO": {
                "{{SUPPLIER}}": po_supplier,
                "{{ADDRESS}}": po_address,
                "{{PO_NO}}": po_no,
                "{{DATE}}": po_date.strftime("%Y-%m-%d"),
                "{{FREIGHT}}": po_freight,
            },
            "QUOTATION": {
                "{{TO_COMPANY}}": quot_to,
                "{{ADDRESS}}": quot_address,
                "{{ATTENTION}}": quot_attention,
                "{{RFQ_NO}}": quot_rfq_no,
                "{{DATE}}": quot_date.strftime("%Y-%m-%d"),
                "{{FREIGHT}}": quot_freight,
            },
        }

        labels_by_doc = {
            "INVOICE": {
                "TO": inv_to,
                "ADRESS": inv_address,
                "ADDRESS": inv_address,
                "INVOICE NO": inv_no,
                "DATE": inv_date.strftime("%Y-%m-%d"),
                "CONTAINER NO": inv_container_no,
                "FREIGHT": inv_freight,
                "PORT OF LOADING": inv_pol,
            },
            "SC": {
                "TO": sc_to,
                "ADRESS": sc_address,
                "ADDRESS": sc_address,
                "SALES CONTRACT NO": sc_no,
                "SC NO": sc_no,
                "DATE": sc_date.strftime("%Y-%m-%d"),
                "FREIGHT": sc_freight,
                "PORT OF LOADING": sc_pol,
            },
            "PL": {
                "TO": pl_to,
                "ADRESS": pl_address,
                "ADDRESS": pl_address,
                "PACKING LIST NO": pl_no,
                "DATE": pl_date.strftime("%Y-%m-%d"),
                "CONTAINER NO": pl_container_no,
            },
            "PO": {
                "SUPPLIER": po_supplier,
                "ADRESS": po_address,
                "ADDRESS": po_address,
                "PO NO": po_no,
                "DATE": po_date.strftime("%Y-%m-%d"),
                "FREIGHT": po_freight,
            },
            "QUOTATION": {
                "TO COMPANY": quot_to,
                "ADRESS": quot_address,
                "ADDRESS": quot_address,
                "ATTENTION": quot_attention,
                "RFQ NO": quot_rfq_no,
                "DATE": quot_date.strftime("%Y-%m-%d"),
                "FREIGHT": quot_freight,
            },
        }

        template_file.seek(0)
        result_bytes = process_multisheet_template(
            template_file, headers_by_doc, labels_by_doc, items
        )

        output_name = (
            clean_name if clean_name.lower().endswith(".xlsx") else f"{clean_name}.xlsx"
        )
        st.success(f"Selesai! {len(items)} item dan header berhasil diisikan ke template.")
        st.download_button(
            label="Download Hasil (.xlsx)",
            data=result_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Terjadi error saat memproses file: {e}")
