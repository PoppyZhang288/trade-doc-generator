import copy
import io
import re
from datetime import date

import openpyxl
import streamlit as st
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Trade Doc Generator",
    page_icon="📄",
    layout="wide",
)

# --- 1. DAFTAR TAG PLACEHOLDER UNTUK BARIS ITEM ---
# Ketik tag ini di 1 baris contoh pada masing-masing sheet (INV, SC, PL, dll.)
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

# Batas maksimum kolom yang dipindai per sheet (mencegah hang di sheet SC yang punya 16.384 kolom)
MAX_SCAN_COL = 25
MAX_SCAN_ROW = 100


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
        # Contoh mapping kolom (SESUAIKAN dengan file Simple Doc kamu)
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
    """
    Perbarui rentang rumus SUM(...) yang mulai dari baris item_start_row.
    Contoh: =SUM(H14:H18) menjadi =SUM(H14:H23) jika baris bertambah.
    """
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


def fill_sheet(ws, meta: dict, items: list):
    """Isi header tag & baris item pada satu sheet."""
    header_map = {
        "{{DOC_NO}}": meta["doc_no"],
        "{{DOC_DATE}}": meta["doc_date"],
    }

    item_template_row = None
    item_col_map = {}  # {col_idx: item_key}

    scan_rows = min(ws.max_row, MAX_SCAN_ROW)
    for row in ws.iter_rows(min_row=1, max_row=scan_rows, max_col=MAX_SCAN_COL):
        for cell in row:
            if not isinstance(cell.value, str):
                continue

            val = cell.value
            # 1. Ganti tag header
            for tag, replacement in header_map.items():
                if tag in val:
                    val = val.replace(tag, str(replacement))
            cell.value = val

            # 2. Deteksi baris item dari tag
            for tag, key in ITEM_TAGS.items():
                if tag in val:
                    item_template_row = cell.row
                    item_col_map[cell.column] = key

    # Jika sheet tidak punya tag item, cukup selesai setelah ganti header
    if not item_template_row or not items:
        return

    # Simpan rumus bawaan di baris template (misal: =G14*F14) sebelum digandakan
    row_formulas = {}
    for col in range(1, MAX_SCAN_COL + 1):
        val = ws.cell(row=item_template_row, column=col).value
        if isinstance(val, str) and val.startswith("="):
            row_formulas[col] = val

    inserted = len(items) - 1
    if inserted > 0:
        ws.insert_rows(item_template_row + 1, amount=inserted)

    # Isi seluruh baris item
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

    # Perbarui rumus SUM di bawah tabel
    update_sum_formulas(ws, item_template_row, inserted)


def process_multisheet_template(template_file, meta: dict, items: list) -> bytes:
    """Buka 1 file template multi-sheet (INV, SC, PL, dll.) dan isi semuanya sekaligus."""
    wb = openpyxl.load_workbook(template_file)

    for ws in wb.worksheets:
        fill_sheet(ws, meta, items)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


# --- UI STREAMLIT ---
st.title("Trade Doc Generator (Multi-Sheet)")
st.caption(
    "Upload 1 file Simple Doc final dan 1 file template Excel multi-sheet (misalnya berisi `INV`, `SC`, `PL`). "
    "Semua sheet yang memiliki tag `{{...}}` akan terisi otomatis."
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

col1, col2, col3 = st.columns(3)
with col1:
    doc_prefix = st.text_input("Prefix Nama File Output", value="MAHEERA344AB")
with col2:
    doc_no = st.text_input("Nomor Dokumen ({{DOC_NO}})", value="")
with col3:
    doc_date = st.date_input("Tanggal Dokumen ({{DOC_DATE}})", value=date.today())

with st.expander("Lihat daftar tag {{...}} yang bisa dipakai di template"):
    st.markdown(
        """
        - **Header:** `{{DOC_NO}}`, `{{DOC_DATE}}`
        - **Baris Item:** `{{ITEM_NO}}`, `{{NOS}}`, `{{SKU}}`, `{{SUPPLIER_CODE}}`, `{{DESCRIPTION}}`,
          `{{QTY_CTN}}`, `{{CTN}}`, `{{QTY}}`, `{{PRICE}}`, `{{WEIGHT_CTN}}`, `{{TOTAL_WEIGHT}}`,
          `{{L}}`, `{{W}}`, `{{H}}`, `{{TOTAL_VOLUME}}`
        """
    )

if st.button(
    "Generate Dokumen",
    type="primary",
    disabled=not (simple_doc_file and template_file),
):
    try:
        items = read_simple_doc(simple_doc_file)
        if not items:
            st.warning("Tidak ada data item yang terbaca dari file Simple Doc final.")
            st.stop()

        meta = {
            "doc_no": doc_no or doc_prefix,
            "doc_date": doc_date.strftime("%Y-%m-%d"),
        }

        template_file.seek(0)
        result_bytes = process_multisheet_template(template_file, meta, items)

        output_name = f"{doc_prefix}_INV_SC_PL.xlsx"
        st.success(f"Selesai! {len(items)} item berhasil diisikan ke seluruh sheet di template.")
        st.download_button(
            label="Download Hasil (.xlsx)",
            data=result_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Terjadi error saat memproses file: {e}")
