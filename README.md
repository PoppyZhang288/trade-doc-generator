import copy
import io
import zipfile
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
    "{{ITEM_NAME}}": "name",
    "{{QTY}}": "qty",
    "{{PRICE}}": "price",
}


def read_simple_doc(uploaded_file, sheet_name: str = "PIPL货运专用"):
    """Baca daftar item dari file Simple Doc final."""
    wb = openpyxl.load_workbook(uploaded_file, data_only=True)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    items = []
    start_row = 2  # SESUAIKAN dengan baris pertama data di Simple Doc final
    for idx, row in enumerate(range(start_row, ws.max_row + 1), start=1):
        name = ws.cell(row=row, column=2).value   # contoh: kolom B
        qty = ws.cell(row=row, column=3).value    # contoh: kolom C
        price = ws.cell(row=row, column=4).value  # contoh: kolom D

        if name is None and qty is None:
            continue

        items.append(
            {
                "no": idx,
                "name": name,
                "qty": qty or 0,
                "price": price or 0,
            }
        )
    return items


def copy_cell_style(source_cell, target_cell):
    """Salin format (font, border, fill, alignment, number format) ke baris baru."""
    if source_cell.has_style:
        target_cell.font = copy.copy(source_cell.font)
        target_cell.border = copy.copy(source_cell.border)
        target_cell.fill = copy.copy(source_cell.fill)
        target_cell.number_format = source_cell.number_format
        target_cell.alignment = copy.copy(source_cell.alignment)


def fill_template_by_tags(template_file, meta: dict, items: list) -> bytes:
    """Cari tag {{...}} secara otomatis di template tanpa hardcode koordinat."""
    wb = openpyxl.load_workbook(template_file)
    ws = wb.active

    header_map = {
        "{{DOC_NO}}": meta["doc_no"],
        "{{DOC_DATE}}": meta["doc_date"],
    }

    item_template_row = None
    item_col_map = {}  # {col_idx: key_item}

    # 1. Pindai seluruh sheet untuk mengganti tag header & mencari baris item
    for row in ws.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str):
                continue

            val = cell.value
            # Ganti tag header (bisa berdiri sendiri atau di dalam kalimat)
            for tag, replacement in header_map.items():
                if tag in val:
                    val = val.replace(tag, str(replacement))
            cell.value = val

            # Deteksi baris template item
            for tag, key in ITEM_TAGS.items():
                if tag in val:
                    item_template_row = cell.row
                    item_col_map[cell.column] = key

    # 2. Jika baris template item ditemukan, sisipkan & isi semua item
    if item_template_row and items:
        if len(items) > 1:
            ws.insert_rows(item_template_row + 1, amount=len(items) - 1)

        max_col = ws.max_column
        for i, item in enumerate(items):
            target_row = item_template_row + i
            for col in range(1, max_col + 1):
                src_cell = ws.cell(row=item_template_row, column=col)
                dst_cell = ws.cell(row=target_row, column=col)
                if i > 0:
                    copy_cell_style(src_cell, dst_cell)
                if col in item_col_map:
                    dst_cell.value = item[item_col_map[col]]

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


# --- UI STREAMLIT ---
st.title("Trade Doc Generator (Dynamic Template)")
st.caption("Upload Simple Doc final + template Excel masing-masing dokumen (pakai tag `{{...}}`).")

simple_doc_file = st.file_uploader("1. Upload Simple Doc Final (.xlsx)", type=["xlsx"])

col1, col2, col3 = st.columns(3)
with col1:
    doc_prefix = st.text_input("Prefix Nama File", value="MAHEERA344AB")
with col2:
    doc_no = st.text_input("Nomor Dokumen", value="")
with col3:
    doc_date = st.date_input("Tanggal Dokumen", value=date.today())

st.subheader("2. Upload Template yang Mau Dipakai")
doc_types = ["INV", "SC", "PL", "QUOTATION", "PO"]
uploaded_templates = {}

cols = st.columns(len(doc_types))
for idx, doc_type in enumerate(doc_types):
    with cols[idx]:
        uploaded_templates[doc_type] = st.file_uploader(
            f"Template {doc_type}",
            type=["xlsx"],
            key=f"tpl_{doc_type}",
        )

ready_docs = {k: v for k, v in uploaded_templates.items() if v is not None}

if st.button("Generate Dokumen", type="primary", disabled=not (simple_doc_file and ready_docs)):
    try:
        items = read_simple_doc(simple_doc_file)
        meta = {
            "doc_no": doc_no or doc_prefix,
            "doc_date": doc_date.strftime("%Y-%m-%d"),
        }

        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            for doc_type, tpl_file in ready_docs.items():
                tpl_file.seek(0)
                file_bytes = fill_template_by_tags(tpl_file, meta, items)
                zf.writestr(f"{doc_prefix}_{doc_type}.xlsx", file_bytes)

        zip_buffer.seek(0)
        st.success(f"Selesai! {len(ready_docs)} dokumen berhasil dibuat dari {len(items)} item.")
        st.download_button(
            label="Download Hasil (.zip)",
            data=zip_buffer,
            file_name=f"{doc_prefix}_TRADE_DOCS.zip",
            mime="application/zip",
        )
    except Exception as e:
        st.error(f"Terjadi error saat memproses file: {e}")
