import streamlit as st
import google.generativeai as genai
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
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

def reset_all_data():
    """Menghapus semua data untuk membuat soal baru dari awal."""
    st.session_state.data = {}
    st.session_state.soal_result = None
    st.session_state.kisikisi_result = None
    st.session_state.list_topik = [{"nama": "", "jumlah": 5}]
    go_to_page(0)

# --- 3. FUNGSI RETRY (EXPONENTIAL BACKOFF) & AUTO MODEL ---
def get_available_model(api_key):
    """Mencari model yang tersedia secara otomatis untuk menghindari error 404."""
    try:
        genai.configure(api_key=api_key)
        models = [m.name for m in genai.list_models() if 'generateContent' in m.supported_generation_methods]
        
        # Urutan prioritas model
        priorities = ["models/gemini-1.5-flash", "models/gemini-1.5-flash-latest", "models/gemini-pro"]
        for p in priorities:
            if p in models:
                return p
        return models[0] if models else None
    except:
        return "models/gemini-1.5-flash"

def generate_content_with_retry(model, payload, max_retries=5):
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
        
        if "[" in clean and "Gambar" in clean and "]" in clean:
            if is_table and table_data:
                create_word_table(doc, table_data)
                table_data = []
                is_table = False
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run()
            run.add_text(f"\n📢 AREA STIMULUS VISUAL (Salin Prompt ke AI)\n")
            run.bold = True
            run_prompt = p.add_run()
            run_prompt.add_text(f"{clean}\n")
            run_prompt.font.italic = True
            run_prompt.font.size = Pt(9)
            doc.add_paragraph()
            continue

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
    
    if is_table and table_data:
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
        go_to_page(0)
    st.divider()
    st.info("💡 Tip: Pemilihan Mata Pelajaran & Jenjang membantu AI menyesuaikan tingkat kesulitan bahasa.")

# --- HALAMAN 0: DASHBOARD ---
if st.session_state.page == 0:
    st.title("🚀 Dashboard Guru AI")
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("""<div style="background:white;padding:20px;border-radius:15px;box-shadow:0 4px 10px rgba(0,0,0,0.05);border-top:5px solid #28a745;">
            <h3>❓ Pembuat Soal</h3>
            <p>Generate soal per jenjang pendidikan dengan Taksonomi Bloom dan Prompt Gambar AI.</p>
        </div>""", unsafe_allow_html=True)
        if st.button("Buka Pembuat Soal"): go_to_page(4)
    with col2:
        st.markdown("""<div style="background:white;padding:20px;border-radius:15px;box-shadow:0 4px 10px rgba(0,0,0,0.05);border-top:5px solid #ffc107;">
            <h3>📋 Pembuat Kisi-kisi</h3>
            <p>Buat kisi-kisi otomatis lengkap dengan CP & Elemen Kurikulum Merdeka Terbaru.</p>
        </div>""", unsafe_allow_html=True)
        if st.session_state.soal_result:
            if st.button("Buka Pembuat Kisi-kisi"): go_to_page(5)
        else:
            st.button("Buka Pembuat Kisi-kisi (Buat Soal Dulu)", disabled=True)

# --- HALAMAN 4: PEMBUATAN SOAL ---
elif st.session_state.page == 4:
    st.title("❓ Pembuat Bank Soal & Prompt Gambar")
    
    api_key_soal = st.text_input("API Key Gemini:", type="password", value=st.session_state.data.get('api_key', ''))
    
    col_j1, col_j2, col_j3 = st.columns(3)
    with col_j1:
        # Gunakan session state untuk index agar saat kembali data tetap ada
        jenjang_list = ["SD", "SMP", "SMA", "SMK"]
        saved_jenjang = st.session_state.data.get('jenjang', 'SMP')
        default_idx = jenjang_list.index(saved_jenjang) if saved_jenjang in jenjang_list else 2
        jenjang = st.selectbox("Jenjang Pendidikan", jenjang_list, index=default_idx)
    with col_j2:
        kelas_soal = st.text_input("Kelas", placeholder="Contoh: 11", value=st.session_state.data.get('kelas', ''))
    with col_j3:
        mapel = st.text_input("Mata Pelajaran", placeholder="Contoh: Biologi", value=st.session_state.data.get('mapel', ''))
        
    uploaded_image = st.file_uploader("Upload Materi (Opsional):", type=['png', 'jpg', 'jpeg'])

    st.divider()
    st.subheader("📚 Daftar Topik / Materi Utama")
    
    for i, item in enumerate(st.session_state.list_topik):
        c1, c2, c3 = st.columns([3, 1, 0.5])
        with c1: 
            st.session_state.list_topik[i]["nama"] = st.text_input(f"Topik {i+1}", value=item["nama"], key=f"topik_input_{i}")
        with c2: 
            st.session_state.list_topik[i]["jumlah"] = st.number_input(f"Jml Soal", min_value=1, value=item["jumlah"], key=f"jml_input_{i}")
        with c3:
            st.write("") 
            st.write("")
            if st.button("🗑️", key=f"del_{i}"):
                if len(st.session_state.list_topik) > 1:
                    st.session_state.list_topik.pop(i)
                    st.rerun()
                else:
                    st.warning("Minimal harus ada satu topik.")

    if st.button("➕ Tambah Topik Baru"):
        st.session_state.list_topik.append({"nama": "", "jumlah": 5})
        st.rerun()
            
    st.divider()
    with st.form("pengaturan_lanjutan"):
        st.write("### ⚙️ Pengaturan Jenis & Jumlah")
        c1, c2, c3 = st.columns(3)
        with c1:
            cb_pg = st.checkbox("PG", value=True)
            n_pg = st.number_input("Jumlah PG", min_value=0, value=10)
        with c2:
            cb_es = st.checkbox("Essay", value=True)
            n_essay = st.number_input("Jumlah Essay", min_value=0, value=5)
        with c3:
            cb_bs = st.checkbox("B/S")
            n_bs = st.number_input("Jumlah B/S", min_value=0, value=0)

        st.divider()
        st.write("### 📊 Tingkat Kesulitan & Kognitif (%)")
        st.info("AI akan menyesuaikan Taksonomi Bloom (C1-C6) berdasarkan persentase ini.")
        diff_col1, diff_col2, diff_col3 = st.columns(3)
        with diff_col1:
            p_mudah = st.number_input("Mudah / LOTS (C1-C2) (%)", min_value=0, max_value=100, value=30)
        with diff_col2:
            p_sedang = st.number_input("Sedang / MOTS (C3-C4) (%)", min_value=0, max_value=100, value=50)
        with diff_col3:
            p_sulit = st.number_input("Sulit / HOTS (C5-C6) (%)", min_value=0, max_value=100, value=20)
        
        total_p = p_mudah + p_sedang + p_sulit
        if total_p != 100:
            st.warning(f"Total persentase saat ini: {total_p}%. Sebaiknya 100% untuk hasil optimal.")

        st.divider()
        st.write("### 🎨 Pengaturan Gambar (AI Prompting)")
        v_col1, v_col2 = st.columns(2)
        with v_col1:
            cb_gambar = st.checkbox("Sertakan Prompt Gambar Detail", value=True)
            n_gambar = st.number_input("Jumlah Soal Stimulus Gambar", min_value=0, value=2)
        with v_col2:
            st.write("**Gaya Visual Gambar:**")
            gaya_gambar = st.selectbox("Pilih Gaya", ["Diagram Teknis/Ilmiah", "Ilustrasi Kartun Edukasi", "Foto Realistik", "Sketsa Hitam Putih (Hemat Tinta)", "ilustrasi Kartun 3d"])

        submitted = st.form_submit_button("Generate Soal & Prompt 🚀")
        
        if submitted:
            valid_topik = [t for t in st.session_state.list_topik if t["nama"].strip() != ""]
            if not api_key_soal or not valid_topik or not mapel:
                st.error("Lengkapi API Key, Mata Pelajaran, dan minimal satu Topik!")
            else:
                try:
                    selected_model_name = get_available_model(api_key_soal)
                    if not selected_model_name:
                        st.error("Tidak ada model Gemini yang mendukung.")
                    else:
                        model_soal = genai.GenerativeModel(model_name=selected_model_name)
                        rincian_topik = "\n".join([f"- {t['nama']}: {t['jumlah']} soal" for t in valid_topik])
                        
                        prompt_visual = ""
                        if cb_gambar and n_gambar > 0:
                            prompt_visual = (
                                f"\nSertakan {n_gambar} soal yang memerlukan gambar sebagai stimulus. "
                                f"Untuk soal tersebut, buatlah PROMPT GAMBAR yang sangat detail dalam Bahasa Indonesia. "
                                f"Gaya gambar: {gaya_gambar}. "
                                f"Format penulisan: [Gambar: Prompt: <isi deskripsi prompt detail dalam Bahasa Indonesia>]"
                            )

                        prompt = (
                            f"Anda adalah seorang pakar pembuat soal kurikulum nasional. "
                            f"Buatlah naskah soal untuk jenjang {jenjang}, Kelas {kelas_soal}, Mata Pelajaran {mapel}.\n"
                            f"Materi/Topik:\n{rincian_topik}\n\n"
                            f"KOMPOSISI TOTAL: {n_pg} PG, {n_essay} Essay, {n_bs} B/S.\n"
                            f"TARGET DISTRIBUSI KOGNITIF:\n"
                            f"- MUDAH (C1-C2): {p_mudah}%\n"
                            f"- SEDANG (C3-C4): {p_sedang}%\n"
                            f"- SULIT/HOTS (C5-C6): {p_sulit}%\n"
                            f"{prompt_visual}\n\n"
                            f"ATURAN KHUSUS JENJANG {jenjang}:\n"
                            f"- jumlah opsi pilihan jawaban untuk tiap {jenjang} berbeda, jika {jenjang} =  SD atau SMP maka jumlah opsi jawabannya sebanyak 4 (a,b,c,d), sedangkan jika {jenjang} = SMA atau SMK jumlah opsi jawabannya sebanyak 5 (a,b,c,d,e).\n"
                            f"- Gunakan bahasa yang sesuai untuk tingkat usia siswa {jenjang}.\n"
                            f"- Tiap nomor soal WAJIB mencantumkan Level Kognitif Bloom dan Kesulitan di awal soal. "
                            f"Contoh: '1. [C2 - Mudah] Apa yang dimaksud dengan...'\n"
                            "2. Sertakan kunci jawaban di akhir."
                        )
                        
                        with st.spinner(f"Menghasilkan soal {mapel} untuk {jenjang}..."):
                            res = generate_content_with_retry(model_soal, [prompt])
                            st.session_state.soal_result = res.text
                            st.session_state.data.update({'api_key': api_key_soal, 'kelas': kelas_soal, 'mapel': mapel, 'jenjang': jenjang})
                except Exception as e:
                    st.error(f"Error: {e}")

    if st.session_state.soal_result:
        st.markdown("### 📄 Naskah Soal & Prompt AI")
        st.markdown(st.session_state.soal_result)
        doc = create_formatted_docx(st.session_state.soal_result, f"Bank Soal {mapel} {jenjang} Kelas {kelas_soal}")
        buf = BytesIO(); doc.save(buf); buf.seek(0)
        st.download_button("📥 Download Soal (.docx)", data=buf.getvalue(), file_name=f"Soal_{mapel}_{jenjang}.docx", use_container_width=True)
        if st.button("➡️ Lanjut Buat Kisi-kisi", use_container_width=True): go_to_page(5)

# --- HALAMAN 5: PEMBUATAN KISI-KISI ---
elif st.session_state.page == 5:
    st.title("📋 Pembuat Kisi-kisi Otomatis (BSKAP 046/H/KR/2025)")
    st.info("Fitur ini akan memetakan soal Anda ke Elemen dan Capaian Pembelajaran (CP) terbaru berdasarkan BSKAP No. 046/H/KR/2025.")
    
    # Tombol Navigasi Tambahan di Bagian Atas
    nav_col1, nav_col2, nav_col3 = st.columns([1, 1, 2])
    with nav_col1:
        if st.button("⬅️ Kembali (Simpan Data)"):
            go_to_page(4)
    with nav_col2:
        if st.button("✨ Buat Soal Baru (Reset)"):
            reset_all_data()

    st.divider()

    if st.button("Generate Kisi-kisi Terkini ✨", use_container_width=True):
        try:
            selected_model_name = get_available_model(st.session_state.data['api_key'])
            model_kisi = genai.GenerativeModel(model_name=selected_model_name)
            mapel_kisi = st.session_state.data.get('mapel', 'Mata Pelajaran')
            jenjang_kisi = st.session_state.data.get('jenjang', 'Jenjang')
            kelas_kisi = st.session_state.data.get('kelas', 'Kelas')
            
            prompt_kisi = (
                f"Tugas: Susunlah tabel kisi-kisi instrumen penilaian untuk Mata Pelajaran {mapel_kisi}, Jenjang {jenjang_kisi}, Kelas {kelas_kisi}.\n\n"
                f"REFERENSI WAJIB: Gunakan standar struktur Elemen dan Capaian Pembelajaran (CP) terbaru berdasarkan Keputusan Kepala BSKAP No. 046/H/KR/2025.\n\n"
                f"Data Soal:\n{st.session_state.soal_result}\n\n"
                "INSTRUKSI FORMAT TABEL:\n"
                "Buatlah tabel dengan kolom berikut:\n"
                "1. No Soal\n"
                "2. Elemen (Sesuai BSKAP No. 046/H/KR/2025 untuk Mapel & Jenjang ini)\n"
                "3. Capaian Pembelajaran (CP) (Sesuai fase dan regulasi terbaru)\n"
                "4. Lingkup Materi (Topik spesifik)\n"
                "5. Indikator Ketercapaian Tujuan Pembelajaran (IKTP) / Indikator Soal\n"
                "6. Level Kognitif Bloom (C1-C6)\n"
                "7. Bentuk Soal (PG/Essay/BS)\n\n"
                "Pastikan deskripsi CP benar-benar mencerminkan standar kurikulum merdeka versi revisi 2025."
            )
            
            with st.spinner("Menghubungkan topik dengan CP BSKAP 046/2025..."):
                res_kisi = generate_content_with_retry(model_kisi, [prompt_kisi], max_retries=5)
                st.session_state.kisikisi_result = res_kisi.text
        except Exception as e:
            st.error(f"Error: {e}")
            
    if st.session_state.kisikisi_result:
        st.markdown(st.session_state.kisikisi_result)
        doc_kisi = create_formatted_docx(st.session_state.kisikisi_result, f"Kisi-kisi {st.session_state.data.get('mapel')} - BSKAP 046/2025")
        buf_kisi = BytesIO(); doc_kisi.save(buf_kisi); buf_kisi.seek(0)
        st.download_button("📥 Download Kisi-kisi (.docx)", data=buf_kisi.getvalue(), file_name=f"Kisi_Kisi_{st.session_state.data.get('mapel')}_BSKAP2025.docx", use_container_width=True)

