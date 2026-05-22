import streamlit as st
import pandas as pd
from openpyxl.styles import PatternFill  # ✅ FIXED: Import dari openpyxl
from io import BytesIO
from datetime import datetime
import warnings
warnings.filterwarnings('ignore')

# =========================================================
# KONFIGURASI HALAMAN
# =========================================================
st.set_page_config(
    page_title="Excel Validator & Formatter",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Excel Validator & Formatter Otomatis")
st.markdown("""
Aplikasi ini memproses file Excel dengan sheet **"Worksheet 1"** untuk:
- ✅ Memastikan kolom identitas bertipe teks & format NPWP Debitur 16 digit
- ✅ Menambahkan kolom **Tipe Nasabah** (Perusahaan/Perorangan)
- ✅ Validasi **Identitas Sesuai** (NPWP/NPK vs NPWP Debitur/No Identitas)
- ✅ Mengurutkan ulang kolom sesuai standar
""")

# =========================================================
# FUNGSI PROSES DATA
# =========================================================
def process_excel(df: pd.DataFrame) -> tuple[pd.DataFrame, str]:
    df_processed = df.copy()
    
    # 1️⃣ Pastikan kolom identitas bertipe teks (string)
    text_columns = ['CIF', 'NIK', 'NPWP', 'No Identitas', 'NPWP Debitur']
    for col in text_columns:
        if col in df_processed.columns:
            df_processed[col] = df_processed[col].astype(str).str.strip()
            df_processed[col] = df_processed[col].replace('nan', pd.NA)
    
    # 2️⃣ Pad NPWP Debitur ke 16 karakter dengan leading zero
    if 'NPWP Debitur' in df_processed.columns:
        def pad_npwp(val):
            if pd.isna(val) or val == '' or val == '<NA>':
                return pd.NA
            clean_val = ''.join(filter(str.isdigit, str(val)))
            return clean_val.zfill(16) if len(clean_val) < 16 else clean_val
        
        df_processed['NPWP Debitur'] = df_processed['NPWP Debitur'].apply(pad_npwp)
    
    # 3️⃣ Buat kolom "Tipe Nasabah"
    def determine_tipe_nasabah(row):
        npwp_val = str(row.get('NPWP', '')).strip()
        nik_val = str(row.get('NIK', '')).strip()
        if npwp_val not in ['', '<NA>', 'nan']:
            return 'Perusahaan'
        elif nik_val not in ['', '<NA>', 'nan']:
            return 'Perorangan'
        return pd.NA
    
    df_processed['Tipe Nasabah'] = df_processed.apply(determine_tipe_nasabah, axis=1)
    
    # 4️⃣ Buat kolom "Identitas Sesuai" (validasi True/False)
    def validate_identitas(row):
        npwp_val = str(row.get('NPWP', '')).strip()
        npwp_deb = str(row.get('NPWP Debitur', '')).strip() if pd.notna(row.get('NPWP Debitur')) else ''
        nik_val = str(row.get('NIK', '')).strip()
        no_id = str(row.get('No Identitas', '')).strip() if pd.notna(row.get('No Identitas')) else ''
        
        if npwp_val not in ['', '<NA>', 'nan']:
            return npwp_val == npwp_deb
        elif nik_val not in ['', '<NA>', 'nan']:
            return nik_val == no_id
        return pd.NA
    
    df_processed['Identitas Sesuai'] = df_processed.apply(validate_identitas, axis=1)
    
    # 5️⃣ Rearrange urutan kolom
    priority_cols = [
        'CIF', 'NIK', 'No Identitas', 'NPWP', 'NPWP Debitur', 
        'Identitas Sesuai', 'Tipe Nasabah', 'Nama', 'Nama Debitur'
    ]
    existing_priority = [col for col in priority_cols if col in df_processed.columns]
    remaining_cols = [col for col in df_processed.columns if col not in existing_priority]
    final_columns = existing_priority + remaining_cols
    df_processed = df_processed[final_columns]
    
    # Statistik
    total = len(df_processed)
    valid = (df_processed['Identitas Sesuai'] == True).sum()
    invalid = (df_processed['Identitas Sesuai'] == False).sum()
    summary = f"✅ Total: {total} baris | ✅ Valid: {valid} | ❌ Tidak Sesuai: {invalid}"
    
    return df_processed, summary


# =========================================================
# FUNGSI EXPORT EXCEL (DIPERBAIKI)
# =========================================================
def export_to_excel(df: pd.DataFrame) -> BytesIO:
    buf = BytesIO()
    
    with pd.ExcelWriter(buf, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Worksheet 1', index=False)
        ws = writer.sheets['Worksheet 1']
        
        # ✅ Conditional Formatting untuk Identitas Sesuai
        if 'Identitas Sesuai' in df.columns:
            col_idx = df.columns.get_loc('Identitas Sesuai') + 1
            green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
            red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
            
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
                cell = row[0]
                if cell.value is True:
                    cell.fill = green_fill
                elif cell.value is False:
                    cell.fill = red_fill
        
        # Auto-fit lebar kolom
        for col in ws.columns:
            max_len = max((len(str(cell.value)) for cell in col if cell.value is not None), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 50)
    
    buf.seek(0)
    return buf


# =========================================================
# UI STREAMLIT
# =========================================================
uploaded_file = st.file_uploader(
    "📁 Unggah file Excel (.xlsx / .xls)",
    type=['xlsx', 'xls'],
    help="File harus memiliki sheet bernama 'Worksheet 1'"
)

if uploaded_file:
    try:
        with st.spinner("🔄 Membaca file Excel..."):
            try:
                df_original = pd.read_excel(uploaded_file, sheet_name='Worksheet 1', dtype=str)
            except ValueError:
                xl = pd.ExcelFile(uploaded_file)
                st.error(f"❌ Sheet 'Worksheet 1' tidak ditemukan!")
                st.warning(f"📋 Sheet yang tersedia: {', '.join(xl.sheet_names)}")
                st.stop()
        
        st.success(f"✅ File berhasil dibaca: `{uploaded_file.name}`")
        
        with st.expander("👁️ Preview Data Asli", expanded=False):
            st.dataframe(df_original.head(10), use_container_width=True)
        
        if st.button("🚀 Proses Data", type="primary", use_container_width=True):
            with st.spinner("⚙️ Memproses data sesuai logic..."):
                df_processed, summary_msg = process_excel(df_original)
            
            st.success(summary_msg)
            
            with st.expander("👁️ Preview Hasil Proses", expanded=True):
                st.dataframe(df_processed.head(10), use_container_width=True)
            
            st.subheader("📊 Ringkasan Validasi")
            col1, col2, col3, col4 = st.columns(4)
            with col1: st.metric("Total Data", f"{len(df_processed):,}")
            with col2: st.metric("✅ Identitas Sesuai", f"{(df_processed['Identitas Sesuai'] == True).sum():,}")
            with col3: st.metric("❌ Tidak Sesuai", f"{(df_processed['Identitas Sesuai'] == False).sum():,}")
            with col4: st.metric("⚪ Tidak Tervalidasi", f"{df_processed['Identitas Sesuai'].isna().sum():,}")
            
            if 'Tipe Nasabah' in df_processed:
                st.write("**Distribusi Tipe Nasabah:**")
                st.bar_chart(df_processed['Tipe Nasabah'].value_counts(dropna=False))
            
            with st.expander("🔍 Filter Data Tidak Sesuai"):
                invalid_data = df_processed[df_processed['Identitas Sesuai'] == False]
                if not invalid_data.empty:
                    st.warning(f"Ditemukan {len(invalid_data)} data dengan identitas tidak sesuai:")
                    st.dataframe(invalid_data, use_container_width=True)
                    
                    buf_inv = BytesIO()
                    invalid_data.to_excel(buf_inv, index=False, engine='openpyxl')
                    buf_inv.seek(0)
                    st.download_button(
                        "⬇️ Unduh Data Tidak Sesuai",
                        data=buf_inv,
                        file_name=f"Data_Tidak_Sesuai_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                else:
                    st.success("🎉 Semua data memiliki identitas yang sesuai!")
            
            st.subheader("📥 Download Hasil")
            excel_buf = export_to_excel(df_processed)
            col_dl1, col_dl2 = st.columns(2)
            with col_dl1:
                st.download_button(
                    "⬇️ Unduh Excel Hasil (Worksheet 1)",
                    data=excel_buf,
                    file_name=f"Processed_{uploaded_file.name.split('.')[0]}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            with col_dl2:
                csv_buf = df_processed.to_csv(index=False, encoding='utf-8-sig').encode('utf-8-sig')
                st.download_button(
                    "⬇️ Unduh CSV",
                    data=csv_buf,
                    file_name=f"Processed_{uploaded_file.name.split('.')[0]}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                    mime="text/csv",
                    use_container_width=True
                )
            
            with st.expander("ℹ️ Info Urutan Kolom Output"):
                st.write("Urutan kolom setelah diproses:")
                st.code(" | ".join(df_processed.columns.tolist()), language="text")
    
    except Exception as e:
        st.error(f"❌ Terjadi kesalahan: {str(e)}")
        st.exception(e)
else:
    st.info("📎 Silakan unggah file Excel untuk memulai proses.")

st.markdown("---")
st.caption(f"© {datetime.now().year} Excel Validator & Formatter | Last updated: {datetime.now().strftime('%d %B %Y %H:%M:%S')}")