import streamlit as st
import pandas as pd
from PIL import Image, ImageOps
import google.genai as genai
from google.genai import types
import pytesseract
from pypdf import PdfReader
import os
import platform
import json
import io
import re
import time
from docx import Document

# =========================================================
# KONFIGURASI HALAMAN & CUSTOM CSS (SCANFLOW AI DARK UI)
# =========================================================
st.set_page_config(
    page_title="ScanFlow AI — Hybrid Document Converter",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Auto-deteksi lokasi Tesseract (Windows vs Linux Streamlit Cloud)
if platform.system() == "Windows":
    win_tess_paths = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe")
    ]
    for p in win_tess_paths:
        if os.path.exists(p):
            pytesseract.pytesseract.tesseract_cmd = p
            break

st.markdown("""
<style>
    .hero-container {
        text-align: center;
        padding: 1.5rem 1rem 1rem 1rem;
    }
    .hero-badge {
        display: inline-block;
        background: rgba(99, 102, 241, 0.15);
        color: #818cf8;
        border: 1px solid rgba(99, 102, 241, 0.35);
        padding: 0.3rem 0.9rem;
        border-radius: 999px;
        font-size: 0.82rem;
        font-weight: 600;
        margin-bottom: 0.6rem;
    }
    .hero-title {
        font-size: 2.6rem;
        font-weight: 800;
        margin: 0;
        letter-spacing: -0.02em;
    }
    .hero-subtitle {
        color: #9ca3af;
        font-size: 1rem;
        max-width: 650px;
        margin: 0.5rem auto 1.2rem auto;
    }
    .stTabs [data-baseweb="tab-list"] {
        justify-content: center;
        gap: 0.75rem;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 0.5rem 1.2rem;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero-container">
    <div class="hero-badge">✨ Hybrid Engine (Gemini AI & Offline Tesseract OCR)</div>
    <h1 class="hero-title">ScanFlow AI.</h1>
    <p class="hero-subtitle">
        Ekstrak & ubah dokumen nota gambar atau file PDF berkolom menjadi file Excel & Word terstruktur secara instan.
    </p>
</div>
""", unsafe_allow_html=True)

# =========================================================
# PENGATURAN API KEY & PILIHAN ENGINE
# =========================================================
default_api_key = ""
try:
    default_api_key = st.secrets["GEMINI_API_KEY"]
except Exception:
    pass

with st.sidebar:
    st.header("⚙️ Pengaturan Mesin & API")
    custom_key = st.text_input(
        "Gemini API Key (Opsional)",
        type="password",
        help="Kosongkan jika menggunakan API Key bawaan aplikasi."
    )
    api_key = custom_key if custom_key else default_api_key

    if api_key:
        st.success("✅ Gemini API Key aktif")
    else:
        st.warning("⚠️ Gemini API Key belum diatur (Hanya mode Offline Tesseract yang aktif)")

    try:
        tess_ver = pytesseract.get_tesseract_version()
        st.info(f"🖥️ Tesseract OCR aktif (v{tess_ver})")
        tesseract_available = True
    except Exception:
        st.error("❌ Engine Tesseract OS tidak ditemukan")
        tesseract_available = False

# Pilihan Engine Utama di Tengah Atas
col_eng1, col_eng2, col_eng3 = st.columns([1, 2, 1])
with col_eng2:
    engine_choice = st.radio(
        "Pilih Mesin Pemroses Dokumen:",
        options=[
            "✨ Gemini AI (Direkomendasikan — Akurasi Tinggi & Auto-Kolom)",
            "🖥️ Tesseract OCR (Offline — Tanpa Kuota API)"
        ],
        horizontal=True,
        key="engine_selector"
    )

use_gemini = "Gemini AI" in engine_choice

if use_gemini and not api_key:
    st.warning("⚠️ Kamu memilih mode **Gemini AI**, tetapi API Key belum diatur. Masukkan API Key di sidebar kiri (`>`) atau beralih ke mode **Tesseract OCR (Offline)**.")
    st.stop()

client = genai.Client(api_key=api_key) if api_key else None

# =========================================================
# FUNGSI HELPER
# =========================================================
def create_docx_from_text(text_content):
    doc = Document()
    for paragraph in text_content.split('\n'):
        doc.add_paragraph(paragraph)
    doc_io = io.BytesIO()
    doc.save(doc_io)
    doc_io.seek(0)
    return doc_io

def clean_json_response(raw_text):
    clean = raw_text.strip()
    clean = re.sub(r'^```json\s*', '', clean)
    clean = re.sub(r'^```\s*', '', clean)
    clean = re.sub(r'```$', '', clean)
    return clean.strip()

def preprocess_for_tesseract(img):
    gray = ImageOps.grayscale(img)
    return gray

def parse_receipt_tesseract(img, custom_cols=None):
    processed_img = preprocess_for_tesseract(img)
    try:
        raw_text = pytesseract.image_to_string(processed_img, lang="ind+eng")
    except Exception:
        raw_text = pytesseract.image_to_string(processed_img, lang="eng")

    lines = [line.strip() for line in raw_text.split('\n') if line.strip()]

    if custom_cols:
        rows = []
        for line in lines:
            parts = re.split(r'\s{2,}|\t|\|', line)
            row_dict = {}
            for idx, col in enumerate(custom_cols):
                row_dict[col] = parts[idx].strip() if idx < len(parts) else ""
            rows.append(row_dict)
        return pd.DataFrame(rows) if rows else pd.DataFrame([{c: "" for c in custom_cols}])
    else:
        items = []
        for line in lines:
            match = re.search(r'(.+?)\s+(\d+)\s+[Rp\.]*\s*([\d\.,]+)$', line)
            if match:
                name = match.group(1).strip()
                qty = int(match.group(2))
                price_str = re.sub(r'[^\d]', '', match.group(3))
                harga = int(price_str) if price_str else 0
                items.append({
                    "nama item": name,
                    "qty": qty,
                    "harga": harga,
                    "diskon": 0,
                    "total harga": qty * harga
                })
            else:
                num_match = re.search(r'(.+?)\s+[Rp\.]*\s*([\d\.,]{4,})$', line)
                if num_match:
                    name = num_match.group(1).strip()
                    price_str = re.sub(r'[^\d]', '', num_match.group(2))
                    harga = int(price_str) if price_str else 0
                    if harga > 0:
                        items.append({
                            "nama item": name,
                            "qty": 1,
                            "harga": harga,
                            "diskon": 0,
                            "total harga": harga
                        })
        if not items:
            items = [{"nama item": l, "qty": 1, "harga": 0, "diskon": 0, "total harga": 0} for l in lines]
        return pd.DataFrame(items)

def update_nota_table(state_key, editor_key):
    changes = st.session_state[editor_key]
    df = st.session_state[state_key]

    for row_idx, updated_cols in changes.get("edited_rows", {}).items():
        for col, val in updated_cols.items():
            df.iat[row_idx, df.columns.get_loc(col)] = val

    for new_row in changes.get("added_rows", []):
        df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)

    deleted_indices = changes.get("deleted_rows", [])
    if deleted_indices:
        df = df.drop(index=deleted_indices).reset_index(drop=True)

    df['qty'] = pd.to_numeric(df['qty'], errors='coerce').fillna(0).astype(int)
    df['harga'] = pd.to_numeric(df['harga'], errors='coerce').fillna(0).astype(int)
    df['diskon'] = pd.to_numeric(df['diskon'], errors='coerce').fillna(0).astype(int)
    df['total harga'] = (df['qty'] * df['harga']) - df['diskon']

    st.session_state[state_key] = df

# =========================================================
# ANTARMUKA TAB UTAMA
# =========================================================
tab_img_excel, tab_pdf_conv = st.tabs([
    "📊 Struk ke Custom Excel",
    "📑 Convert PDF ke Excel / Word"
])

# ---------------------------------------------------------
# TAB 1: SCAN GAMBAR KE EXCEL SESUAI TEMPLATE YANG DI-UPLOAD
# ---------------------------------------------------------
with tab_img_excel:
    st.subheader("Ekstrak Gambar / Nota ke Format Excel Pilihanmu")

    col_up1, col_up2 = st.columns([1, 2])
    with col_up1:
        template_excel = st.file_uploader(
            "1️⃣ Upload Template Excel Contoh (Opsional)",
            type=['xlsx', 'xls'],
            help="Upload file Excel yang sudah memiliki header/judul kolom. Jika dikosongkan, sistem otomatis memakai mode Nota Belanja (Item, Qty, Harga, Diskon).",
            key="uploader_template_excel"
        )
    with col_up2:
        uploaded_images = st.file_uploader(
            "2️⃣ Upload Foto / Gambar Dokumen atau Struk (Bisa banyak)",
            type=['jpg', 'jpeg', 'png'],
            accept_multiple_files=True,
            key="uploader_images_tab1"
        )

    custom_columns = None
    is_custom_mode = False

    if template_excel is not None:
        try:
            df_template = pd.read_excel(template_excel)
            custom_columns = [str(c).strip() for c in df_template.columns if not str(c).startswith("Unnamed:")]
            if custom_columns:
                is_custom_mode = True
                st.success(f"📋 Template terdeteksi! Kolom target: **{', '.join(custom_columns)}**")
            else:
                st.warning("⚠️ Header kolom di baris pertama Excel kosong. Menggunakan mode default Nota.")
        except Exception as e:
            st.error(f"Gagal membaca file template Excel: {e}")
    else:
        st.info("ℹ️ Tanpa template Excel: Menggunakan mode **Nota Belanja** (`nama item`, `qty`, `harga`, `diskon`, `total harga` otomatis).")

    if uploaded_images:
        st.write(f"📂 Total gambar yang di-upload: **{len(uploaded_images)} file**")
        cols = st.columns(min(len(uploaded_images), 6))
        for idx, file in enumerate(uploaded_images):
            with cols[idx % 6]:
                st.image(Image.open(file), caption=file.name, width=150)

        if st.button("🚀 Ekstrak Gambar ke Excel", key="btn_run_tab1", type="primary"):
            results_tab1 = []
            progress = st.progress(0)
            status = st.empty()

            if use_gemini:
                if is_custom_mode:
                    cols_json_example = json.dumps({col: f"nilai_{col}" for col in custom_columns}, ensure_ascii=False)
                    prompt_tab1 = f"""
                    Kamu adalah sistem ekstraksi data dokumen ke tabel Excel.
                    Analisis gambar ini dan ekstrak seluruh baris datanya ke dalam format JSON Array of Objects.
                    Setiap object WAJIB memiliki key persis seperti daftar kolom berikut: {json.dumps(custom_columns, ensure_ascii=False)}
                    
                    Contoh format output:
                    [
                      {cols_json_example}
                    ]
                    
                    Aturan:
                    - Kembalikan HANYA JSON murni tanpa teks pengantar atau markdown.
                    - Jika ada kolom berisi angka/nominal uang, tuliskan angka murni tanpa titik ribuan atau simbol Rp agar mudah dijumlahkan di Excel.
                    - Jika suatu kolom tidak ditemukan datanya pada gambar, isi dengan string kosong "" atau 0 jika kolom angka.
                    """
                else:
                    prompt_tab1 = """
                    Kamu adalah sistem OCR nota belanja. Analisis gambar nota/struk ini.
                    Ekstrak seluruh daftar item belanjaan ke format JSON Array of Objects murni tanpa markdown.
                    Format key wajib: [{"nama item": "nama produk", "qty": 1, "harga": 5000, "diskon": 0}]
                    Aturan:
                    - Ambil HANYA item barang yang dibeli.
                    - Angka qty, harga, dan diskon HARUS Integer/Float murni tanpa titik/koma/Rp.
                    - Jika tidak ada diskon isi 0. Jika qty tidak tertulis isi 1.
                    """

                for i, file in enumerate(uploaded_images):
                    status.text(f"[Gemini AI] Memproses ({i+1}/{len(uploaded_images)}): {file.name}...")
                    image = Image.open(file)

                    for attempt in range(3):
                        try:
                            response = client.models.generate_content(
                                model='gemini-2.5-flash',
                                contents=[image, prompt_tab1],
                                config=types.GenerateContentConfig(
                                    response_mime_type="application/json"
                                )
                            )
                            items_data = json.loads(clean_json_response(response.text))
                            df_res = pd.DataFrame(items_data)

                            if is_custom_mode:
                                for col in custom_columns:
                                    if col not in df_res.columns:
                                        df_res[col] = ""
                                df_res = df_res[custom_columns]
                            else:
                                if 'diskon' not in df_res.columns:
                                    df_res['diskon'] = 0
                                df_res['qty'] = pd.to_numeric(df_res['qty'], errors='coerce').fillna(1).astype(int)
                                df_res['harga'] = pd.to_numeric(df_res['harga'], errors='coerce').fillna(0).astype(int)
                                df_res['diskon'] = pd.to_numeric(df_res['diskon'], errors='coerce').fillna(0).astype(int)
                                df_res['total harga'] = (df_res['qty'] * df_res['harga']) - df_res['diskon']
                                df_res = df_res[['nama item', 'qty', 'harga', 'diskon', 'total harga']]

                            results_tab1.append({
                                "filename": file.name,
                                "data": df_res,
                                "is_custom": is_custom_mode
                            })
                            break
                        except Exception as e:
                            if "503" in str(e) and attempt < 2:
                                time.sleep(3)
                            else:
                                st.error(f"Gagal memproses {file.name}: {e}")
                                break
                    progress.progress((i + 1) / len(uploaded_images))
            else:
                # Mode Offline Tesseract OCR
                for i, file in enumerate(uploaded_images):
                    status.text(f"[Tesseract Offline] Memproses ({i+1}/{len(uploaded_images)}): {file.name}...")
                    try:
                        image = Image.open(file)
                        df_res = parse_receipt_tesseract(image, custom_columns if is_custom_mode else None)
                        results_tab1.append({
                            "filename": file.name,
                            "data": df_res,
                            "is_custom": is_custom_mode
                        })
                    except Exception as e:
                        st.error(f"Gagal memproses {file.name} dengan Tesseract: {e}")
                    progress.progress((i + 1) / len(uploaded_images))

            status.text("✅ Selesai mengekstrak semua gambar!")
            st.session_state['tab1_results'] = results_tab1
            for k in list(st.session_state.keys()):
                if k.startswith("t1_df_"):
                    del st.session_state[k]

    if 'tab1_results' in st.session_state and st.session_state['tab1_results']:
        st.divider()
        st.subheader("✏️ Preview & Edit Hasil Sebelum Download Excel")

        final_tables_t1 = []
        for idx, item in enumerate(st.session_state['tab1_results']):
            st.markdown(f"### 📌 File: `{item['filename']}`")
            s_key = f"t1_df_{idx}_{item['filename']}"
            e_key = f"t1_ed_{idx}_{item['filename']}"

            if s_key not in st.session_state:
                st.session_state[s_key] = item['data'].copy()

            if item['is_custom']:
                edited_df = st.data_editor(
                    st.session_state[s_key],
                    num_rows="dynamic",
                    use_container_width=True,
                    key=e_key
                )
                st.session_state[s_key] = edited_df
                final_tables_t1.append({"filename": item['filename'], "data": edited_df, "is_custom": True})
            else:
                col_cfg = {
                    "nama item": st.column_config.TextColumn("Nama Item", required=True),
                    "qty": st.column_config.NumberColumn("Qty", min_value=1, step=1, default=1),
                    "harga": st.column_config.NumberColumn("Harga Satuan", min_value=0, step=500, format="Rp %d"),
                    "diskon": st.column_config.NumberColumn("Diskon", min_value=0, step=500, default=0, format="Rp %d"),
                    "total harga": st.column_config.NumberColumn("Total Akhir Item", format="Rp %d", disabled=True)
                }
                st.data_editor(
                    st.session_state[s_key],
                    num_rows="dynamic",
                    column_config=col_cfg,
                    key=e_key,
                    on_change=update_nota_table,
                    args=(s_key, e_key)
                )
                cur_df = st.session_state[s_key]
                sub = (cur_df['qty'] * cur_df['harga']).sum()
                disc = cur_df['diskon'].sum()
                grand = cur_df['total harga'].sum()

                c1, c2, c3 = st.columns(3)
                c1.metric("Subtotal", f"Rp {sub:,.0f}".replace(",", "."))
                c2.metric("Total Diskon", f"Rp {disc:,.0f}".replace(",", "."))
                c3.metric("Grand Total", f"Rp {grand:,.0f}".replace(",", "."))
                final_tables_t1.append({"filename": item['filename'], "data": cur_df, "is_custom": False})
            st.divider()

        buf_t1 = io.BytesIO()
        with pd.ExcelWriter(buf_t1, engine='openpyxl') as writer:
            cur_row = 0
            for item in final_tables_t1:
                pd.DataFrame([[f"Sumber: {item['filename']}"]]).to_excel(
                    writer, index=False, header=False, startrow=cur_row, startcol=0
                )
                cur_row += 1
                df_out = item['data'].copy()

                if not item['is_custom']:
                    start_r = cur_row + 2
                    df_out['total harga'] = [f"=(B{start_r+r}*C{start_r+r})-D{start_r+r}" for r in range(len(df_out))]
                    df_out.to_excel(writer, index=False, header=True, startrow=cur_row, startcol=0)
                    end_r = start_r + len(df_out) - 1
                    sum_df = pd.DataFrame([
                        ["Subtotal", "", "", "", f"=SUMPRODUCT(B{start_r}:B{end_r}, C{start_r}:C{end_r})"],
                        ["Total Diskon", "", "", "", f"=SUM(D{start_r}:D{end_r})"],
                        ["Grand Total", "", "", "", f"=SUM(E{start_r}:E{end_r})"]
                    ])
                    sum_df.to_excel(writer, index=False, header=False, startrow=end_r, startcol=0)
                    cur_row += len(df_out) + 5
                else:
                    df_out.to_excel(writer, index=False, header=True, startrow=cur_row, startcol=0)
                    cur_row += len(df_out) + 3

        buf_t1.seek(0)
        st.download_button(
            label="📥 Download Hasil ke Excel (.xlsx)",
            data=buf_t1,
            file_name="hasil_scan_custom.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            key="dl_tab1_excel"
        )

# ---------------------------------------------------------
# TAB 2: CONVERT PDF KE EXCEL (.XLSX) ATAU WORD (.DOCX)
# ---------------------------------------------------------
with tab_pdf_conv:
    st.subheader("Convert Dokumen PDF ke Excel atau Word")
    st.write("Upload file PDF berisi tabel untuk langsung diubah menjadi Excel sesuai kolom aslinya, atau pilih Word untuk PDF berisi teks/paragraf.")

    col_pdf1, col_pdf2 = st.columns([2, 1])
    with col_pdf1:
        uploaded_pdfs = st.file_uploader(
            "1️⃣ Upload File PDF (Bisa satu atau beberapa file sekaligus)",
            type=['pdf'],
            accept_multiple_files=True,
            key="uploader_pdf_tab2"
        )
    with col_pdf2:
        pdf_output_format = st.radio(
            "2️⃣ Pilih Format Output Tujuan:",
            options=["📊 Excel (.xlsx) — Salin Tabel PDF", "📄 Word (.docx) — Salin Teks PDF"],
            key="radio_pdf_format"
        )

    is_to_excel = "Excel" in pdf_output_format

    if uploaded_pdfs:
        st.write(f"📂 Total PDF yang di-upload: **{len(uploaded_pdfs)} file**")

        if st.button("⚡ Convert PDF Sekarang", key="btn_run_tab2", type="primary"):
            progress_p = st.progress(0)
            status_p = st.empty()

            if is_to_excel:
                all_pdf_tables = []
                if use_gemini:
                    prompt_pdf_excel = """
                    Kamu adalah sistem konversi tabel PDF ke Excel yang sangat presisi.
                    Tugasmu: Baca tabel yang ada di dalam file PDF ini dan salin seluruh baris serta kolomnya persis seperti struktur tabel aslinya.

                    Kembalikan output dalam format JSON Object dengan struktur persis seperti ini:
                    {
                      "headers": ["Nama Kolom 1", "Nama Kolom 2", "Nama Kolom 3"],
                      "rows": [
                        ["isi baris 1 kol 1", "isi baris 1 kol 2", "isi baris 1 kol 3"],
                        ["isi baris 2 kol 1", "isi baris 2 kol 2", "isi baris 2 kol 3"]
                      ]
                    }

                    Aturan Wajib:
                    1. "headers" harus berisi nama-nama judul kolom dari tabel PDF secara berurutan dari kiri ke kanan.
                    2. "rows" harus berisi seluruh baris data secara berurutan dari atas ke bawah. Jumlah elemen di setiap baris harus sama persis dengan jumlah elemen di "headers".
                    3. Jika tabel terpotong ke halaman berikutnya dengan header yang sama, gabungkan baris datanya menjadi satu kesatuan tabel tanpa mengulang baris header di tengah data.
                    4. Untuk kolom yang berisi angka nominal uang atau kuantitas, tulis sebagai angka murni (contoh: 150000 bukan "Rp 150.000") agar bisa langsung dihitung di Excel.
                    5. Abaikan kop surat, nomor halaman, atau catatan kaki di luar tabel utama.
                    """

                    for i, pdf_file in enumerate(uploaded_pdfs):
                        status_p.text(f"[Gemini AI] Menyalin tabel PDF ({i+1}/{len(uploaded_pdfs)}): {pdf_file.name}...")
                        pdf_bytes = pdf_file.getvalue()

                        for attempt in range(3):
                            try:
                                response = client.models.generate_content(
                                    model='gemini-2.5-flash',
                                    contents=[
                                        types.Part.from_bytes(data=pdf_bytes, mime_type='application/pdf'),
                                        prompt_pdf_excel
                                    ],
                                    config=types.GenerateContentConfig(
                                        response_mime_type="application/json"
                                    )
                                )
                                parsed = json.loads(clean_json_response(response.text))
                                headers = parsed.get("headers", [])
                                rows = parsed.get("rows", [])

                                if headers and rows:
                                    fixed_rows = []
                                    for r in rows:
                                        if len(r) < len(headers):
                                            r = r + [""] * (len(headers) - len(r))
                                        elif len(r) > len(headers):
                                            r = r[:len(headers)]
                                        fixed_rows.append(r)
                                    df_pdf = pd.DataFrame(fixed_rows, columns=headers)
                                else:
                                    df_pdf = pd.DataFrame(parsed if isinstance(parsed, list) else [parsed])

                                all_pdf_tables.append({
                                    "filename": pdf_file.name,
                                    "data": df_pdf
                                })
                                break
                            except Exception as e:
                                if "503" in str(e) and attempt < 2:
                                    time.sleep(3)
                                else:
                                    st.error(f"Gagal memproses tabel dari {pdf_file.name}: {e}")
                                    break
                        progress_p.progress((i + 1) / len(uploaded_pdfs))
                else:
                    # Mode Offline PDF-to-Excel (ekstraksi teks kolom PDF digital)
                    for i, pdf_file in enumerate(uploaded_pdfs):
                        status_p.text(f"[Offline Mode] Membaca tabel PDF ({i+1}/{len(uploaded_pdfs)}): {pdf_file.name}...")
                        try:
                            reader = PdfReader(pdf_file)
                            all_lines = []
                            for page in reader.pages:
                                txt = page.extract_text() or ""
                                for line in txt.split('\n'):
                                    if line.strip():
                                        all_lines.append(re.split(r'\s{2,}|\t', line.strip()))
                            max_cols = max((len(r) for r in all_lines), default=1)
                            padded = [r + [""] * (max_cols - len(r)) for r in all_lines]
                            df_pdf = pd.DataFrame(padded[1:], columns=padded[0]) if len(padded) > 1 else pd.DataFrame(padded)
                            all_pdf_tables.append({"filename": pdf_file.name, "data": df_pdf})
                        except Exception as e:
                            st.error(f"Gagal membaca PDF {pdf_file.name} secara offline: {e}")
                        progress_p.progress((i + 1) / len(uploaded_pdfs))

                status_p.text("✅ Selesai menyalin tabel PDF ke Excel!")
                st.session_state['tab2_excel_tables'] = all_pdf_tables
                for k in list(st.session_state.keys()):
                    if k.startswith("t2_df_"):
                        del st.session_state[k]

            else:
                all_pdf_texts = []
                if use_gemini:
                    prompt_pdf_word = """
                    Ekstrak seluruh isi teks dari dokumen PDF ini secara lengkap, akurat, dan rapi dari halaman pertama hingga terakhir.
                    Pertahankan susunan judul, paragraf, poin-poin daftar, dan struktur dokumen aslinya.
                    Jangan tambahkan komentar pembuka atau penutup, langsung berikan isi dokumennya saja.
                    """
                    for i, pdf_file in enumerate(uploaded_pdfs):
                        status_p.text(f"[Gemini AI] Membaca teks PDF ({i+1}/{len(uploaded_pdfs)}): {pdf_file.name}...")
                        pdf_bytes = pdf_file.getvalue()

                        for attempt in range(3):
                            try:
                                response = client.models.generate_content(
                                    model='gemini-2.5-flash',
                                    contents=[
                                        types.Part.from_bytes(data=pdf_bytes, mime_type='application/pdf'),
                                        prompt_pdf_word
                                    ]
                                )
                                header = f"=== FILE: {pdf_file.name} ===\n" if len(uploaded_pdfs) > 1 else ""
                                all_pdf_texts.append(header + response.text.strip())
                                break
                            except Exception as e:
                                if "503" in str(e) and attempt < 2:
                                    time.sleep(3)
                                else:
                                    st.error(f"Gagal memproses {pdf_file.name}: {e}")
                                    break
                        progress_p.progress((i + 1) / len(uploaded_pdfs))
                else:
                    for i, pdf_file in enumerate(uploaded_pdfs):
                        status_p.text(f"[Offline Mode] Membaca teks PDF ({i+1}/{len(uploaded_pdfs)}): {pdf_file.name}...")
                        try:
                            reader = PdfReader(pdf_file)
                            pages_txt = [p.extract_text() or "" for p in reader.pages]
                            header = f"=== FILE: {pdf_file.name} ===\n" if len(uploaded_pdfs) > 1 else ""
                            all_pdf_texts.append(header + "\n".join(pages_txt).strip())
                        except Exception as e:
                            st.error(f"Gagal membaca teks PDF {pdf_file.name}: {e}")
                        progress_p.progress((i + 1) / len(uploaded_pdfs))

                status_p.text("✅ Selesai mengonversi PDF ke teks Word!")
                st.session_state['tab2_word_text'] = "\n\n".join(all_pdf_texts)
                st.session_state['tab2_filename'] = uploaded_pdfs[0].name

    # Tampilkan Output Tab 2 sesuai pilihan Radio Button
    if is_to_excel and st.session_state.get('tab2_excel_tables'):
        st.divider()
        st.subheader("✏️ Preview & Edit Tabel Hasil Convert PDF")
        edited_pdf_tables = []

        for idx, item in enumerate(st.session_state['tab2_excel_tables']):
            st.markdown(f"### 📌 File PDF: `{item['filename']}`")
            s_key = f"t2_df_{idx}_{item['filename']}"
            e_key = f"t2_ed_{idx}_{item['filename']}"

            if s_key not in st.session_state:
                st.session_state[s_key] = item['data'].copy()

            ed_df = st.data_editor(
                st.session_state[s_key],
                num_rows="dynamic",
                use_container_width=True,
                key=e_key
            )
            st.session_state[s_key] = ed_df
            edited_pdf_tables.append({"filename": item['filename'], "data": ed_df})
            st.divider()

        buf_t2 = io.BytesIO()
        with pd.ExcelWriter(buf_t2, engine='openpyxl') as writer:
            for idx, item in enumerate(edited_pdf_tables):
                clean_sheet = re.sub(r'[\\/*?:\[\]]', '', item['filename'].rsplit('.', 1)[0])[:31]
                if not clean_sheet:
                    clean_sheet = f"Sheet_{idx+1}"
                item['data'].to_excel(writer, sheet_name=clean_sheet, index=False)

        buf_t2.seek(0)
        out_excel_name = uploaded_pdfs[0].name.rsplit('.', 1)[0] + "_converted.xlsx" if uploaded_pdfs else "hasil_convert_pdf.xlsx"

        st.download_button(
            label="📥 Download Hasil Tabel ke Excel (.xlsx)",
            data=buf_t2,
            file_name=out_excel_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            key="dl_tab2_excel"
        )

    elif (not is_to_excel) and st.session_state.get('tab2_word_text'):
        st.divider()
        st.subheader("✏️ Preview & Edit Teks Sebelum Download Word (.docx)")
        edited_pdf_text = st.text_area(
            "Periksa atau rapikan teks hasil convert PDF:",
            value=st.session_state['tab2_word_text'],
            height=380,
            key="editor_pdf_word"
        )
        docx_io = create_docx_from_text(edited_pdf_text)
        base_name = st.session_state.get('tab2_filename', 'dokumen.pdf').rsplit('.', 1)[0]

        st.download_button(
            label="📥 Download Hasil Word (.docx)",
            data=docx_io,
            file_name=f"{base_name}_converted.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            key="dl_tab2_word"
        )
