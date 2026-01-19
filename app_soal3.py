import streamlit as st
import google.generativeai as genai
from docx import Document
from docx.shared import Inches
from io import BytesIO
import PIL.Image
import re
import time
import random

# --- 1. KONFIGURASI HALAMAN ---
st.set_page_config(
    page_title="AI Admin Sekolah Expert", 
    page_icon="🎓",
    layout="wide"
)

# --- 2. INISIALISASI SESSION STATE ---
if 'page' not in st.session_state:
    st.session_state.page = 0
if 'data' not in st.session_state:
    st.session_state.data = {}
if 'soal_result' not in st.session_state:
    st.session_state.soal_result = None
if 'kisikisi_result' not in st.session_state:
    st.session_state.kisikisi_result = None
if 'list_topik' not in st.session_state:
    st.session_state.list_topik = [{"nama": "", "jumlah": 5}]

def go_to_page(page_number):
    st.session_state.page = page_number
    st.rerun()

# --- 3. FUNGSI RETRY (EXPONENTIAL BACKOFF) ---
def generate_content_with_retry(model, payload, max_retries=5):
    """Fungsi untuk menangani error 429 (Quota Exceeded) dengan mencoba kembali."""
    for i in range(max_retries):
        try:
            return model.generate_content(payload)
        except Exception as e:
            if "429" in str(e) or "quota" in str(e).lower():
                wait_time = (2 ** i) + random.random()
                if i < max_retries - 1:
                    time.sleep(wait_time)
                    continue
            raise e

# --- 4. FUNGSI CERDAS: KONVERSI TEXT/TABLE KE DOCX ---
def create_formatted_docx(text, title):
    doc = Document()
    doc.add_heading(title, 0)
    lines = text.split('\n')
    table_data = []
    is_table = False

    for line in lines:
        clean = line.strip()
        if not clean: continue
        if '|' in clean:
            if re.match(r'^[|\s\-:]+$', clean):
                is_table = True
                continue
            cells = [c.strip() for c in clean.split('|') if c.strip()]
            if cells:
                table_data.append(cells)
                is_table = True
        else:
            if is_table and table_data:
                create_word_table(doc, table_data)
                table_data = []
                is_table = False
            if clean.startswith('#'):
                doc.add_heading(clean.replace('#', '').strip(), level=2)
            elif clean.startswith(('* ', '- ')):
                doc.add_paragraph(clean[2:], style='List Bullet')
            else:
                doc.add_paragraph(clean.replace('**', ''))
    if table_data:
        create_word_table(doc, table_data)
    return doc

def create_word_table(doc, data):
    if not data: return
    rows = len(data)
    cols = len(data[0])
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'
    for r in range(rows):
        for c in range(cols):
            if c < len(data[r]):
                table.rows[r].cells[c].text = data[r][c]

# --- 5. NAVIGASI SIDEBAR ---
with st.sidebar:
    st.title("🎓 Menu AI")
    if st.button("🏠 Dashboard Utama"):
        st.session_state.soal_result = None
        st.session_state.kisikisi_result = None
        go_to_page(0)
    st.divider()
    st.info("Tips: Anda sekarang bisa menentukan jumlah soal spesifik untuk setiap jenis (PG, Essay, B/S).")

# --- HALAMAN 0: DASHBOARD ---
if st.session_state.page == 0:
    st.title("🚀 Dashboard Guru AI")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("""<div style="background:white;padding:20px;border-radius:15px;box-shadow:0 4px 10px rgba(0,0,0,0.05);border-top:5px solid #28a745;">
            <h3>❓ Pembuat Soal</h3>
            <p>Generate soal Multi-Topik, Spesifikasi Jenis Soal, dan Soal berbasis Gambar.</p>
        </div>""", unsafe_allow_html=True)
        if st.button("Buka Pembuat Soal"): go_to_page(4)
    with col2:
        st.markdown("""<div style="background:white;padding:20px;border-radius:15px;box-shadow:0 4px 10px rgba(0,0,0,0.05);border-top:5px solid #ffc107;">
            <h3>📋 Pembuat Kisi-kisi</h3>
            <p>Buat kisi-kisi otomatis lengkap dengan CP & Elemen.</p>
        </div>""", unsafe_allow_html=True)
        if st.session_state.soal_result:
            if st.button("Buka Pembuat Kisi-kisi"): go_to_page(5)
        else:
            st.button("Buka Pembuat Kisi-kisi (Buat Soal Dulu)", disabled=True)

# --- HALAMAN 4: PEMBUATAN SOAL ---
elif st.session_state.page == 4:
    st.title("❓ Pembuat Bank Soal (Multi-Topik & Jenis)")
    with st.form("form_soal"):
        api_key_soal = st.text_input("API Key Gemini:", type="password")
        kelas_soal = st.text_input("Kelas", placeholder="Contoh: 10 SMA")
        uploaded_image = st.file_uploader("Upload Materi Tambahan (Referensi AI):", type=['png', 'jpg', 'jpeg'])
        
        st.divider()
        st.subheader("📚 Daftar Topik & Materi")
        for i, item in enumerate(st.session_state.list_topik):
            c1, c2 = st.columns([3, 1])
            with c1: st.session_state.list_topik[i]["nama"] = st.text_input(f"Topik {i+1}", value=item["nama"], key=f"topik_{i}")
            with c2: st.session_state.list_topik[i]["jumlah"] = st.number_input(f"Jml Soal", min_value=1, value=item["jumlah"], key=f"jml_{i}")
        
        if st.form_submit_button("➕ Tambah Baris Topik"):
            st.session_state.list_topik.append({"nama": "", "jumlah": 5})
            st.rerun()
            
        st.divider()
        st.write("### ⚙️ Pengaturan Jenis Soal & Jumlah")
        
        # Pengaturan Jenis Soal dengan Jumlah Spesifik
        c_pg1, c_pg2 = st.columns([2, 1])
        with c_pg1: cb_pg = st.checkbox("Pilihan Ganda", value=True)
        with c_pg2: n_pg = st.number_input("Jumlah PG", min_value=0, value=10 if cb_pg else 0)
        
        c_es1, c_es2 = st.columns([2, 1])
        with c_es1: cb_essay = st.checkbox("Essay / Uraian")
        with c_es2: n_essay = st.number_input("Jumlah Essay", min_value=0, value=5 if cb_essay else 0)
        
        c_bs1, c_bs2 = st.columns([2, 1])
        with c_bs1: cb_bs = st.checkbox("Benar / Salah")
        with c_bs2: n_bs = st.number_input("Jumlah B/S", min_value=0, value=5 if cb_bs else 0)

        st.divider()
        st.write("### 🖼️ Fitur Visual & Kesukaran")
        v_col1, v_col2 = st.columns(2)
        with v_col1:
            cb_gambar = st.checkbox("Sertakan Soal Bergambar")
            n_gambar = st.number_input("Jumlah Soal Bergambar (dari total)", min_value=0, value=0)
        with v_col2:
            st.write("**Porsi Kesukaran (%)**")
            n_mudah = st.number_input("Mudah", value=30)
            n_sedang = st.number_input("Sedang", value=50)
            n_sulit = st.number_input("Sulit/HOTS", value=20)

        submitted = st.form_submit_button("Generate Semua Soal 🚀")
        
        if submitted:
            valid_topik = [t for t in st.session_state.list_topik if t["nama"].strip() != ""]
            total_config = n_pg + n_essay + n_bs
            total_topik = sum([t['jumlah'] for t in valid_topik])
            
            if not api_key_soal or not valid_topik:
                st.error("API Key dan minimal satu Topik harus diisi!")
            elif total_config == 0:
                st.error("Tentukan jumlah soal untuk minimal satu jenis soal (PG/Essay/BS)!")
            else:
                try:
                    genai.configure(api_key=api_key_soal)
                    available = [m.name for m in genai.list_models() if 'generateContent' in m.supported_generation_methods]
                    target = next((m for m in available if "gemini-1.5-flash" in m), available[0])
                    model_soal = genai.GenerativeModel(model_name=target)
                    
                    rincian_topik = "\n".join([f"- {t['nama']}: {t['jumlah']} soal" for t in valid_topik])
                    rincian_jenis = []
                    if n_pg > 0: rincian_jenis.append(f"- Pilihan Ganda: {n_pg} soal")
                    if n_essay > 0: rincian_jenis.append(f"- Essay/Uraian: {n_essay} soal")
                    if n_bs > 0: rincian_jenis.append(f"- Benar/Salah: {n_bs} soal")
                    
                    visual_instruction = f"\nSertakan {n_gambar} soal dengan stimulus gambar (tulis deskripsi gambar dalam kurung siku)." if cb_gambar and n_gambar > 0 else ""

                    prompt = (
                        f"Buatlah soal untuk Kelas {kelas_soal} dengan rincian berikut:\n\n"
                        f"DAFTAR TOPIK:\n{rincian_topik}\n\n"
                        f"JENIS & JUMLAH SOAL:\n{chr(10).join(rincian_jenis)}\n\n"
                        f"KOMPOSISI KESUKARAN: {n_mudah}% Mudah, {n_sedang}% Sedang, {n_sulit}% Sulit (HOTS).{visual_instruction}\n\n"
                        "INSTRUKSI:\n"
                        "1. Pastikan jumlah total soal sesuai dengan jumlah jenis soal yang diminta.\n"
                        "2. Kelompokkan soal berdasarkan topik.\n"
                        "3. Berikan kunci jawaban di akhir."
                    )
                    
                    payload = [prompt]
                    if uploaded_image: payload.append(PIL.Image.open(uploaded_image))
                    
                    with st.spinner(f"Menghasilkan total {total_config} soal..."):
                        res = generate_content_with_retry(model_soal, payload)
                        st.session_state.soal_result = res.text
                        st.session_state.data.update({'api_key': api_key_soal, 'kelas': kelas_soal})
                except Exception as e:
                    st.error(f"Terjadi kesalahan: {e}")

    if st.session_state.soal_result:
        st.markdown("---")
        st.markdown("### 📄 Hasil Bank Soal")
        st.markdown(st.session_state.soal_result)
        doc = create_formatted_docx(st.session_state.soal_result, "Bank Soal Multi-Topik")
        buf = BytesIO(); doc.save(buf); buf.seek(0)
        st.download_button("📥 Download Soal (.docx)", data=buf.getvalue(), file_name="Soal_Lengkap.docx", use_container_width=True)
        if st.button("➡️ Lanjut Buat Kisi-kisi", use_container_width=True): go_to_page(5)

# --- HALAMAN 5: PEMBUATAN KISI-KISI ---
elif st.session_state.page == 5:
    st.title("📋 Pembuat Kisi-kisi Otomatis")
    if st.button("Mulai Generate Kisi-kisi Tabel ✨"):
        try:
            genai.configure(api_key=st.session_state.data['api_key'])
            available = [m.name for m in genai.list_models() if 'generateContent' in m.supported_generation_methods]
            target = next((m for m in available if "gemini-1.5-flash" in m), available[0])
            model_kisi = genai.GenerativeModel(model_name=target)
            prompt_kisi = (f"Berdasarkan soal ini:\n\n{st.session_state.soal_result}\n\n"
                           "Buat tabel kisi-kisi markdown: No Soal | Elemen | Capaian Pembelajaran (CP) | Lingkup Materi | Indikator Soal | Level Kognitif | Bentuk Soal.")
            with st.spinner("Menyusun kisi-kisi..."):
                res_kisi = generate_content_with_retry(model_kisi, prompt_kisi)
                st.session_state.kisikisi_result = res_kisi.text
        except Exception as e:
            st.error(f"Error: {e}")
            
    if st.session_state.kisikisi_result:
        st.markdown(st.session_state.kisikisi_result)
        doc_kisi = create_formatted_docx(st.session_state.kisikisi_result, "Kisi-kisi Soal")
        buf_kisi = BytesIO(); doc_kisi.save(buf_kisi); buf_kisi.seek(0)
        st.download_button("📥 Download Kisi-kisi (.docx)", data=buf_kisi.getvalue(), file_name="Kisi_Kisi.docx", use_container_width=True)