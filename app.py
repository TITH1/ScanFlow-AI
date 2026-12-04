import streamlit as st
import pandas as pd
from PIL import Image
import google.genai as genai
from google.genai import types
import json
import io
import re
import time
import pytesseract
from openpyxl.styles import Font
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Konfigurasi Path Tesseract untuk Windows (Default Path)
pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

# =========================================================
# 1. KONFIGURASI HALAMAN
# =========================================================
st.set_page_config(
    page_title="ScanFlow AI — Modern Document OCR", 
    page_icon="⚡", 
    layout="centered"
)

# =========================================================
# 2. ADVANCED MODERN CSS
# =========================================================
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', sans-serif;
    }

    .hero-badge {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        padding: 4px 14px;
        border-radius: 20px;
        background: rgba(99, 102, 241, 0.1);
        border: 1px solid rgba(99, 102, 241, 0.25);
        color: #818cf8;
        font-size: 0.82rem;
        font-weight: 600;
        margin-bottom: 12px;
    }

    .hero-title {
        font-size: 2.8rem;
        font-weight: 800;
        text-align: center;
        background: linear-gradient(135deg, #FFFFFF 0%, #A5B4FC 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        letter-spacing: -0.03em;
        line-height: 1.1;
        margin-bottom: 8px;
    }

    .hero-subtitle {
        font-size: 1.05rem;
        color: #94A3B8;
        text-align: center;
        max-width: 580px;
        margin: 0 auto 1.8rem auto;
        line-height: 1.5;
    }

    .step-badge {
        display: inline-block;
        width: 24px;
        height: 24px;
        line-height: 24px;
        text-align: center;
        border-radius: 50%;
        background: #4F46E5;
        color: white;
        font-size: 0.8rem;
        font-weight: 700;
        margin-right: 8px;
    }

    .card-title {
        font-size: 1.15rem;
        font-weight: 700;
        color: #F8FAFC;
        display: flex;
        align-items: center;
        margin-bottom: 4px;
    }

    div.stButton > button {
        width: 100%;
        border-radius: 12px;
        font-weight: 700;
        font-size: 0.95rem;
        padding: 0.75rem 1.25rem;
        transition: all 0.2s ease-in-out;
        border: none;
    }
    
    div.stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #4F46E5 0%, #6366F1 100%);
        box-shadow: 0px 4px 14px rgba(79, 70, 229, 0.4);
    }

    div.stButton > button[kind="primary"]:hover {
        transform: translateY(-1px);
        box-shadow: 0px 6px 20px rgba(79, 70, 229, 0.6);
    }
</style>
""", unsafe_allow_html=True)

# =========================================================
# 3. API KEY CONFIGURATION
# =========================================================
try:
    api_key = st.secrets["GEMINI_API_KEY"]
    client = genai.Client(api_key=api_key)
except Exception:
    client = None

# =========================================================
# 4. HELPER FUNCTION UNTUK OFFLINE OCR (TESSERACT + REGEX)
# =========================================================
def extract_offline_data(image_list, custom_headers):
    extracted_rows = []
    
    for img_file in image_list:
        img = Image.open(img_file)
        text = pytesseract.image_to_string(img)
        
        row_data = {col: "" for col in custom_headers}
        
        for col in custom_headers:
            col_lower = str(col).lower()
            
            if 'tanggal' in col_lower:
                match = re.search(r'(\d{4}-\d{2}-\d{2}|\d{2}/\d{2}/\d{4}|\d{2}-\d{2}-\d{4})', text)
                if match: row_data[col] = match.group(1)
            elif 'pengirim' in col_lower:
                match = re.search(r'Nama Pengirim\s*[:\n]?\s*([A-Za-z\s]+)', text, re.IGNORECASE)
                if match: row_data[col] = match.group(1).strip()
            elif 'penerima' in col_lower and 'no' not in col_lower:
                match = re.search(r'Nama Penerima\s*[:\n]?\s*([A-Za-z\s]+)', text, re.IGNORECASE)
                if match: row_data[col] = match.group(1).strip()
            elif 'rekening' in col_lower or 'no rek' in col_lower:
                match = re.search(r'Rek Penerima\s*[:\n]?\s*(\d+)', text, re.IGNORECASE)
                if match: row_data[col] = match.group(1)
            elif 'nominal' in col_lower:
                match = re.search(r'Nominal\s*[:\n]?\s*Rp?\s*([\d\.,]+)', text, re.IGNORECASE)
                if match: 
                    clean_val = re.sub(r'[^\d]', '', match.group(1))
                    row_data[col] = int(clean_val) if clean_val else 0
            elif 'saldo' in col_lower:
                match = re.search(r'Saldo\s*[:\n]?\s*Rp?\s*([\d\.,]+)', text, re.IGNORECASE)
                if match:
                    clean_val = re.sub(r'[^\d]', '', match.group(1))
                    row_data[col] = int(clean_val) if clean_val else 0

        extracted_rows.append(row_data)
        
    return pd.DataFrame(extracted_rows)

# =========================================================
# 5. HERO SECTION & NAVIGASI
# =========================================================
st.markdown("""
<div style="text-align: center;">
    <div class="hero-badge">✨ Hybrid Engine (AI & Offline OCR)</div>
    <div class="hero-title">ScanFlow AI.</div>
    <div class="hero-subtitle">Ekstrak & ubah dokumen nota atau PDF hasil scan menjadi file Excel & Word terstruktur secara instan.</div>
</div>
""", unsafe_allow_html=True)

menu_choice = st.segmented_control(
    "Pilih Modul:",
    ["📊 Struk ke Custom Excel", "📄 Scan PDF Dokumen ke Word"],
    default="📊 Struk ke Custom Excel",
    label_visibility="collapsed"
)

st.markdown("<br>", unsafe_allow_html=True)

# =========================================================
# MODUL 1: STRUK / NOTA KE EXCEL
# =========================================================
if menu_choice == "📊 Struk ke Custom Excel":
    
    # TOGGLE SELECTION ENGINE OCR
    with st.container(border=True):
        st.markdown('<div class="card-title">⚙️ Pilih Metode Engine OCR</div>', unsafe_allow_html=True)
        ocr_engine = st.radio(
            "Engine:",
            ["⚡ Gemini 3.6 Flash (AI - Recommended)", "🔌 Offline OCR (Tesseract - Tanpa Kuota API)"],
            horizontal=True,
            label_visibility="collapsed"
        )

    # Step 1 Card
    with st.container(border=True):
        st.markdown('<div class="card-title"><span class="step-badge">1</span> Unggah Template Excel</div>', unsafe_allow_html=True)
        st.caption("Unggah file `.xlsx` berisi header/kolom standar yang kamu inginkan untuk data output.")
        
        template_file = st.file_uploader(
            "Upload Template Excel", 
            type=['xlsx', 'xls'],
            key="excel_template_uploader",
            label_visibility="collapsed"
        )

        custom_headers = []
        if template_file:
            try:
                df_template = pd.read_excel(template_file)
                custom_headers = list(df_template.columns)
                st.success(f"🎯 **{len(custom_headers)} Header Terdeteksi:** {', '.join(map(str, custom_headers))}")
            except Exception as e:
                st.error(f"Gagal membaca file Excel template: {e}")

    # Step 2 Card
    with st.container(border=True):
        st.markdown('<div class="card-title"><span class="step-badge">2</span> Unggah Foto Struk / Nota</div>', unsafe_allow_html=True)
        st.caption("Pilih satu atau beberapa foto struk sekaligus untuk digabungkan menjadi 1 tabel Excel.")
        
        uploaded_files = st.file_uploader(
            "Upload Foto Struk/Nota", 
            type=['jpg', 'jpeg', 'png'], 
            accept_multiple_files=True,
            key="image_uploader",
            label_visibility="collapsed"
        )

        if uploaded_files:
            st.markdown(f"📦 Total file siap diproses: **{len(uploaded_files)} file**")
            
            num_cols = min(max(len(uploaded_files), 1), 4)
            cols = st.columns(num_cols)
            
            for idx, file in enumerate(uploaded_files):
                with cols[idx % num_cols]:
                    img = Image.open(file)
                    st.image(img, caption=file.name, use_container_width=True)

            button_disabled = not bool(custom_headers)
            if button_disabled:
                st.warning("💡 **Langkah belum lengkap:** Silakan upload Template Excel pada Langkah 1 di atas terlebih dahulu.")

            st.write("")
            if st.button("⚡ Mulai Ekstraksi ke Excel", disabled=button_disabled, type="primary"):
                status_text = st.empty()
                
                # JIKA PILIH OFFLINE OCR
                if "Offline OCR" in ocr_engine:
                    status_text.markdown("⏳ **Memproses gambar secara lokal menggunakan Tesseract OCR...**")
                    try:
                        df_combined = extract_offline_data(uploaded_files, custom_headers)
                        status_text.markdown("✅ **Ekstraksi Offline Selesai!**")
                        st.session_state['combined_df'] = df_combined
                        st.session_state['custom_headers'] = custom_headers
                        if 'df_combined_editor' in st.session_state:
                            del st.session_state['df_combined_editor']
                    except Exception as e:
                        st.error(f"Gagal memproses Offline OCR: {e}. Pastikan Tesseract OCR sudah terinstal di komputer.")

                # JIKA PILIH GEMINI AI
                else:
                    if not client:
                        st.error("⚠️ API Key Gemini belum dikonfigurasi di `.streamlit/secrets.toml`!")
                    else:
                        status_text.markdown("⏳ **Memproses semua gambar dengan Gemini AI...**")
                        sample_json_obj = {str(col): f"nilai_{col}" for col in custom_headers}
                        sample_json_str = json.dumps([sample_json_obj], indent=4, ensure_ascii=False)

                        prompt = f"""
                        Kamu adalah sistem OCR tingkat tinggi. Analisis seluruh gambar nota/struk yang diberikan.
                        Ekstrak SELURUH baris data transaksi dari SEMUA gambar ke dalam SATU LIST JSON yang tergabung utuh tanpa markdown/teks tambahan.
                        
                        Format JSON HARUS berupa List of Objects dengan Key yang HARUS PERSIS SAMA dengan daftar header berikut:
                        {custom_headers}

                        Contoh struktur JSON output yang diharapkan:
                        {sample_json_str}
                        
                        Aturan Penting:
                        1. Ambil HANYA baris data yang relevan dari setiap gambar.
                        2. Gabungkan seluruh data dari semua gambar ke dalam satu list tunggal.
                        3. Kolom bernilai Angka HARUS berupa Angka (Integer/Float) murni tanpa titik/koma/simbol Rp.
                        4. Jika ada kolom yang datanya tidak tertera pada gambar, berikan nilai null atau string kosong "".
                        """
                        
                        contents_payload = [Image.open(f) for f in uploaded_files]
                        contents_payload.append(prompt)

                        max_retries = 3
                        for attempt in range(max_retries):
                            try:
                                response = client.models.generate_content(
                                    model='gemini-3.6-flash',
                                    contents=contents_payload
                                )
                                
                                clean_json = response.text.strip()
                                clean_json = re.sub(r'^```json\s*', '', clean_json)
                                clean_json = re.sub(r'^```\s*', '', clean_json)
                                clean_json = re.sub(r'```$', '', clean_json)
                                
                                items_data = json.loads(clean_json)
                                df_combined = pd.DataFrame(items_data)
                                
                                for col in custom_headers:
                                    if col not in df_combined.columns:
                                        df_combined[col] = ""
                                
                                df_combined = df_combined[custom_headers]

                                status_text.markdown("✅ **Semua data gambar berhasil digabungkan oleh AI!**")
                                st.session_state['combined_df'] = df_combined
                                st.session_state['custom_headers'] = custom_headers
                                if 'df_combined_editor' in st.session_state:
                                    del st.session_state['df_combined_editor']
                                break

                            except Exception as e:
                                if ("429" in str(e) or "RESOURCE_EXHAUSTED" in str(e)):
                                    st.error("⚠️ Kuota harian API Gemini habis. Silakan beralih ke opsi 'Offline OCR' di atas.")
                                    break
                                elif "503" in str(e) and attempt < max_retries - 1:
                                    status_text.markdown(f"🔄 Retrying ({attempt + 1}/{max_retries})...")
                                    time.sleep(3)
                                else:
                                    st.error(f"Gagal memproses gambar: {e}")
                                    break

    # Callback update data editor
    def update_single_table_data(state_key, editor_key):
        changes = st.session_state[editor_key]
        df = st.session_state[state_key]

        for row_idx, updated_cols in changes.get("edited_rows", {}).items():
            for col, val in updated_cols.items():
                df.iat[row_idx, df.columns.get_loc(col)] = val

        for new_row in changes.get("added_rows", []):
            new_row_df = pd.DataFrame([new_row])
            df = pd.concat([df, new_row_df], ignore_index=True)

        deleted_indices = changes.get("deleted_rows", [])
        if deleted_indices:
            df = df.drop(index=deleted_indices).reset_index(drop=True)

        st.session_state[state_key] = df

    # Preview & Editor Card
    if 'combined_df' in st.session_state:
        with st.container(border=True):
            st.markdown('<div class="card-title"><span class="step-badge">3</span> Preview & Editor Hasil Tergabung</div>', unsafe_allow_html=True)
            st.info("💡 Data dari semua foto telah digabungkan menjadi 1 tabel di bawah ini. Kamu bisa mengedit atau menambah data secara langsung.")

            state_key = "combined_df"
            editor_key = "df_combined_editor"

            headers = st.session_state.get('custom_headers', [])
            df_display = st.session_state[state_key].astype(str)

            column_config = {}
            for col in headers:
                column_config[col] = st.column_config.TextColumn(str(col))

            st.data_editor(
                df_display,
                num_rows="dynamic",
                column_config=column_config,
                key=editor_key,
                on_change=update_single_table_data,
                args=(state_key, editor_key)
            )

            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                df_data = st.session_state[state_key].copy()
                df_data.to_excel(writer, index=False, header=True, sheet_name="Hasil OCR")

            buffer.seek(0)
            st.write("")

            if template_file:
                base_name = template_file.name.rsplit('.', 1)[0]
                output_excel_name = f"{base_name}_Extracted.xlsx"
            else:
                output_excel_name = "Hasil_Ekstraksi_Struk.xlsx"

            st.download_button(
                label="📥 Download 1 File Excel Tergabung (.xlsx)",
                data=buffer,
                file_name=output_excel_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )

# =========================================================
# MODUL 2: SCAN PDF DOKUMEN KE WORD
# =========================================================
elif menu_choice == "📄 Scan PDF Dokumen ke Word":
    with st.container(border=True):
        st.markdown('<div class="card-title"><span class="step-badge">1</span> Unggah File PDF Dokumen</div>', unsafe_allow_html=True)
        st.caption("Pilih file PDF hasil scan. AI akan mengekstrak konten utama dan menghapus header/footer halaman secara otomatis.")

        pdf_file = st.file_uploader(
            "Upload File PDF Dokumen", 
            type=['pdf'],
            key="pdf_doc_uploader",
            label_visibility="collapsed"
        )

        if pdf_file:
            st.markdown(f"📄 **File Terpilih:** `{pdf_file.name}` ({round(len(pdf_file.getvalue()) / 1024, 2)} KB)")

            st.write("")
            if st.button("⚡ Mulai Ekstraksi ke Word", type="primary"):
                status_text = st.empty()
                status_text.markdown("⏳ **Memproses PDF dengan Gemini 3.6 Flash...**")
                
                try:
                    pdf_bytes = pdf_file.getvalue()
                    
                    doc_prompt = """
                    Kamu adalah pakar OCR dan Editor Dokumen Profesional.
                    Tugasmu adalah merekonstruksi dan mengekstrak SELURUH ISI KONTEN dari dokumen PDF ini ke dalam format Markdown yang sangat rapi.

                    ATURAN PENTING & KETAT:
                    1. ABAIKAN & BUANG seluruh Header dokumen.
                    2. ABAIKAN & BUANG seluruh Footer dokumen.
                    3. AMBIL HANYA ISI KONTEN UTAMA DOKUMEN.
                    4. PERTAHANKAN HIERARKI TEKS dengan Format Heading Markdown (`#`, `##`, `###`).
                    5. JANGAN MEMOTONG atau MEMPERSINGKAT isi dokumen.
                    """

                    response = client.models.generate_content(
                        model='gemini-3.6-flash',
                        contents=[
                            types.Part.from_bytes(
                                data=pdf_bytes,
                                mime_type='application/pdf',
                            ),
                            doc_prompt
                        ]
                    )

                    extracted_text = response.text.strip()
                    status_text.markdown("✅ **Ekstraksi Selesai!** Konten siap dipreview.")

                    st.session_state['doc_extracted_markdown'] = extracted_text
                    st.session_state['doc_filename'] = pdf_file.name

                except Exception as e:
                    if ("429" in str(e) or "RESOURCE_EXHAUSTED" in str(e)):
                        st.error("⚠️ Kuota harian API Gemini gratis kamu telah habis (Resource Exhausted).")
                    else:
                        st.error(f"Gagal memproses file PDF: {e}")

    if 'doc_extracted_markdown' in st.session_state:
        with st.container(border=True):
            st.markdown('<div class="card-title"><span class="step-badge">2</span> Preview & Revisi Teks</div>', unsafe_allow_html=True)
            
            edited_text = st.text_area(
                "Editor Teks Dokumen",
                value=st.session_state['doc_extracted_markdown'],
                height=350,
                label_visibility="collapsed"
            )

            def create_docx_from_text(text):
                doc = Document()
                sections = doc.sections
                for section in sections:
                    section.top_margin = Inches(1)
                    section.bottom_margin = Inches(1)
                    section.left_margin = Inches(1)
                    section.right_margin = Inches(1)

                lines = text.split('\n')
                for line in lines:
                    line_str = line.strip()
                    if not line_str:
                        continue
                    
                    if line_str.startswith('# '):
                        h = doc.add_heading(line_str.replace('# ', ''), level=1)
                        h.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    elif line_str.startswith('## '):
                        doc.add_heading(line_str.replace('## ', ''), level=2)
                    elif line_str.startswith('### '):
                        doc.add_heading(line_str.replace('### ', ''), level=3)
                    elif line_str.startswith('- ') or line_str.startswith('* '):
                        clean_line = re.sub(r'^[\-\*]\s*', '', line_str)
                        clean_line = clean_line.replace('**', '')
                        doc.add_paragraph(clean_line, style='List Bullet')
                    elif re.match(r'^\d+\.\s', line_str):
                        clean_line = re.sub(r'^\d+\.\s*', '', line_str)
                        clean_line = clean_line.replace('**', '')
                        doc.add_paragraph(clean_line, style='List Number')
                    else:
                        clean_line = line_str.replace('**', '')
                        doc.add_paragraph(clean_line)

                doc_io = io.BytesIO()
                doc.save(doc_io)
                doc_io.seek(0)
                return doc_io

            word_file_io = create_docx_from_text(edited_text)
            original_name = st.session_state.get('doc_filename', 'dokumen.pdf')
            output_filename = original_name.rsplit('.', 1)[0] + "_OCR.docx"

            st.write("")
            st.download_button(
                label="📥 Download Hasil Word (.docx)",
                data=word_file_io,
                file_name=output_filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary"
            )