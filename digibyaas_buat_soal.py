import streamlit as st
import json
import io
from docx import Document
from google import genai
from google.genai import types

# =====================================================================
# DOKUMENTASI 1: STRUKTUR DATA UTAMA DIGIBYAAS
# =====================================================================
# Daftar jenjang kelas sekolah (1 sampai 12)
LIST_KELAS = [f"Kelas {i}" for i in range(1, 13)]

# Peta acuan tingkatan Taksonomi Bloom beserta Kata Kerja Operasional (KKO)
BLOOM_KKO = {
    "C1 (Mengingat)": ["Menyebutkan", "Mengidentifikasi"],
    "C2 (Memahami)": ["Menjelaskan", "Membandingkan"],
    "C3 (Menerapkan)": ["Menggunakan", "Memecahkan"],
    "C4 (Menganalisis)": ["Menelaah", "Mengaitkan"],
    "C5 (Evaluasi)": ["Menilai", "Menyimpulkan"],
    "C6 (Menciptakan)": ["Merancang", "Menyusun"]
}

# Seluruh variasi format tipe soal yang didukung oleh sistem Digibyaas
FORMAT_SOAL = [
    "Pilihan Ganda", 
    "Pilihan Ganda Kompleks", 
    "Isian Singkat", 
    "Benar/Salah",
    "Teks Analisis (Stimulus Bacaan)",
    "Menyusun Kalimat",
    "Menyusun Paragraf"
]

# =====================================================================
# DOKUMENTASI 2: ENGINE GENERATOR PROMPT & INTERAKSI AI
# =====================================================================
def panggil_gemini_ai(api_key, konfig):
    """
    Mengirimkan parameter kurikulum ke Google GenAI Client menggunakan model gemini-2.5-flash.
    Prompt dikonfigurasi secara ketat untuk menangani paket campuran, karakter Arab berharakat,
    simbol matematika Unicode, dan variasi format soal baru dalam struktur JSON bersih.
    """
    client = genai.Client(api_key=api_key)
    
    instruksi_prompt = f"""
    Anda adalah pakar pembuat soal sekolah profesional untuk aplikasi Digibyaas.
    Buatkan soal dengan spesifikasi kombinasi matriks kurikulum berikut:
    - Mata Pelajaran: {konfig['mapel']}
    - Daftar Materi Campuran: {konfig['materi']}
    - Tingkat Jenjang: {konfig['kelas']}
    - Total Jumlah Soal Wajib Tepat: {konfig['jumlah']} soal
    - Target Level Taksonomi Bloom: {', '.join(konfig['bloom'])}
    - Tingkat Kesulitan Utama: {konfig['kesulitan']}
    - Variasi Format Soal: {', '.join(konfig['format'])}

    ATURAN MATRIKS CAMPURAN & PENULISAN KHUSUS (WAJIB DIPATUHI):
    1. DISTRIBUSI MATRIKS: Identifikasi materi pada 'Daftar Materi Campuran' (dipisahkan koma/baris baru). Bagi total {konfig['jumlah']} soal secara merata ke setiap materi. Sebarkan tingkat kesulitan, ragam format soal, dan level Taksonomi Bloom secara adil ke seluruh cakupan materi tersebut.
    2. JIKA MAPEL 'Bahasa Arab' ATAU KEAGAMAAN: Wajib tulis teks kutipan/kalimat bahasa Arab menggunakan karakter Arab asli beserta HARAKAT LENGKAP (Syakal) dengan susunan yang benar.
    3. JIKA MAPEL 'Matematika': Gunakan notasi/simbol Unicode matematika yang rapi dan jelas (misal: √ untuk akar, x² untuk pangkat, atau 1/2 untuk pecahan) agar kompatibel saat dibaca di Microsoft Word. Jangan gunakan kode LaTeX mentah.
    4. VARIASI FORMAT:
       - Teks Analisis: Wajib sertakan teks narasi stimulus sebelum pertanyaan diajukan.
       - Menyusun Kalimat/Paragraf: Sediakan kata atau kalimat acak ber-nomor untuk disusun kembali.
    5. JANGAN gunakan karakter markdown bintang (**) untuk menebalkan teks di dalam pertanyaan maupun opsi.
    6. Output harus berupa JSON murni tanpa pengantar/penutup markdown.

    Skema Struktur JSON:
    {{
        "daftar_soal": [
            {{
                "no": 1,
                "pertanyaan": "Teks pertanyaan / stimulus bacaan / soal matematika / teks arab di sini...",
                "opsi": ["A. pilihan", "B. pilihan"] 
            }}
        ],
        "kisi_kisi": [
            {{
                "no": 1,
                "materi": "Nama sub-materi/materi spesifik dari soal ini",
                "level_kognitif": "Contoh: C2 atau C3",
                "kunci": "Jawaban benar / urutan susunan logis"
            }}
        ]
    }}
    Jika tipe format soal tidak memerlukan pilihan ganda (seperti isian atau esai susun kata), kosongkan array "opsi".
    """
    
    response = client.models.generate_content(
        model='gemini-2.5-flash',
        contents=instruksi_prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.3  # Nilai rendah untuk menjaga kepatuhan struktur data
        ),
    )
    
    return json.loads(response.text)

# =====================================================================
# DOKUMENTASI 3: ENGINE EKSPOR DOKUMEN WORD (.DOCX) DENGAN KISI-KISI FORMAL
# =====================================================================
def ekspor_ke_word(data_json, buat_kisi_kisi=False):
    """
    Mengonversi data struktur JSON dari AI menjadi file Microsoft Word (.docx).
    Secara otomatis menggambar paket soal dan lampiran tabel kisi-kisi formal bergaris.
    """
    doc = Document()
    
    # -----------------------------------------------------------------
    # Halaman 1: Dokumen Paket Soal Utama
    # -----------------------------------------------------------------
    doc.add_heading('DIGIBYAAS - PAKET SOAL ASESMEN', level=1)
    
    for soal in data_json.get("daftar_soal", []):
        p = doc.add_paragraph()
        p.add_run(f"{soal['no']}. ").bold = True  # Menebalkan nomor soal secara alami
        p.add_run(soal['pertanyaan'])
        if "opsi" in soal and soal["opsi"]:
            for opsi in soal["opsi"]:
                doc.add_paragraph(f"   {opsi}")
                
    # -----------------------------------------------------------------
    # Halaman 2: Lampiran Tabel Kisi-Kisi Formal (Distribusi Parameter)
    # -----------------------------------------------------------------
    if buat_kisi_kisi and "kisi_kisi" in data_json:
        doc.add_page_break()  # Membuat pemisah halaman baru khusus kisi-kisi
        doc.add_heading('DIGIBYAAS - KISI-KISI INSTRUMEN ASESMEN', level=1)
        
        # Membuat kisi-kisi dalam bentuk tabel 4 kolom utama
        table = doc.add_table(rows=1, cols=4)
        table.style = 'Table Grid'
        
        # Menyusun Text Header Tabel
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'No Soal'
        hdr_cells[1].text = 'Cakupan Materi / Sub-Materi'
        hdr_cells[2].text = 'Level Kognitif (Bloom)'
        hdr_cells[3].text = 'Kunci / Panduan Jawaban'
        
        # Iterasi untuk menebalkan seluruh font pada baris Header Tabel
        for cell in hdr_cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
        
        # Memasukkan data larik JSON ke baris tabel secara berulang (looping)
        for item in data_json["kisi_kisi"]:
            row_cells = table.add_row().cells
            row_cells[0].text = str(item.get('no', ''))
            row_cells[1].text = item.get('materi', '')
            row_cells[2].text = item.get('level_kognitif', '')
            row_cells[3].text = item.get('kunci', '')
            
    # Mengonversi dokumen menjadi byte stream agar siap diunduh via web browser
    file_stream = io.BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)
    return file_stream

# =====================================================================
# DOKUMENTASI 4: ANTARMUKA GRAFIS (UI STREAMLIT)
# =====================================================================
st.set_page_config(page_title="Digibyaas", layout="wide")
st.title("📝 Digibyaas — Pembuat Soal Taksonomi Bloom")
st.caption("Aplikasi Generator Paket Soal Asesmen Matriks Campuran dan Kisi-kisi Otomatis")

# Sidebar untuk penempatan Kunci API secara mandiri dan aman dari luar panel utama
with st.sidebar:
    st.header("🔑 Konfigurasi Akses")
    api_key_input = st.text_input("Masukkan Gemini API Key Anda:", type="password", placeholder="AIzaSy...")
    st.caption("Kunci akses Anda aman di sesi lokal browser Anda.")

# Membagi layout area utama menjadi 2 kolom proporsional
col1, col2 = st.columns([1, 2])

# Kolom Kiri: Panel Kontrol Parameter Akademis
with col1:
    st.header("Parameter Input")
    
    # Input Mapel dibuat teks bebas dinamis agar mendukung rumpun mapel apa pun
    input_mapel = st.text_input(
        "Ketik Nama Mata Pelajaran (Mapel):",
        placeholder="Contoh: Akidah Akhlak, Bahasa Arab, Matematika, Prakarya"
    )
    
    pilihan_kelas = st.selectbox("Pilih Tingkat Kelas:", LIST_KELAS)
    
    # Area Input Materi yang mendukung Paket Campuran banyak materi sekaligus
    input_materi = st.text_area(
        "Topik / Materi Pembelajaran Pembawa:",
        placeholder="Contoh input paket campuran:\nAljabar, Geometri, Statistika\n(Pisahkan dengan tanda koma atau baris baru)"
    )
    
    jumlah_soal = st.number_input("Jumlah Soal yang Diinginkan:", min_value=1, max_value=50, value=30, step=1)
    
    pilihan_bloom = st.multiselect(
        "Target Level Taksonomi Bloom:", 
        options=list(BLOOM_KKO.keys()), 
        default=["C2 (Memahami)", "C3 (Menerapkan)"]
    )
    
    pilihan_kesulitan = st.select_slider("Tingkat Kesulitan Soal:", options=["Mudah", "Sedang", "Sukar"])
    mode_soal = st.radio("Strategi Pembuatan Soal:", ["Mix (SAT/SAS)", "LKPD Harian"])
    tampilkan_kisi = st.checkbox("Sertakan Lampiran Kisi-kisi Otomatis", value=True) if mode_soal == "Mix (SAT/SAS)" else False
    
    # Checkbox multi-select untuk ragam format tipe soal variasi baru
    pilihan_format = st.multiselect("Format Struktur Soal:", FORMAT_SOAL, default=["Pilihan Ganda"])
    
    tombol_generate = st.button("Proses Konten Asesmen", type="primary")

# Kolom Kanan: Panel Kerja Preview Konten & Aksi Unduh File Dokumen
with col2:
    st.header("Workspace & Preview")
    
    if tombol_generate:
        # Validasi kelengkapan parameter sebelum memanggil AI
        if not api_key_input:
            st.error("Silakan masukkan Gemini API Key Anda pada kolom di Sidebar sebelah kiri!")
        elif not input_mapel:
            st.warning("Mohon isi nama Mata Pelajaran terlebih dahulu.")
        elif not input_materi:
            st.warning("Mohon isi kolom Topik / Materi Pembelajaran terlebih dahulu.")
        else:
            with st.spinner("Sedang merancang paket soal matriks campuran berbasis AI..."):
                try:
                    # Mengemas data konfigurasi ke dalam objek dictionary
                    paket_konfig = {
                        "mapel": input_mapel, "kelas": pilihan_kelas, "materi": input_materi, 
                        "jumlah": jumlah_soal, "bloom": pilihan_bloom, "kesulitan": pilihan_kesulitan, 
                        "mode": mode_soal, "format": pilihan_format
                    }
                    
                    # Eksekusi pemanggilan fungsi AI
                    hasil_ai = panggil_gemini_ai(api_key_input, paket_konfig)
                    st.success(f"Berhasil membuat {len(hasil_ai.get('daftar_soal', []))} soal untuk Mapel {input_mapel}!")
                    
                    # Menampilkan pratinjau maksimal 3 butir soal teratas pada layar browser
                    for s in hasil_ai.get("daftar_soal", [])[:3]:
                        st.write(f"**Soal {s['no']}.** {s['pertanyaan']}")
                        for o in s.get("opsi", []):
                            st.write(f"&nbsp;&nbsp;&nbsp;&nbsp;{o}")
                    if len(hasil_ai.get("daftar_soal", [])) > 3:
                        st.info("...seluruh butir soal selebihnya beserta lampiran tabel kisi-kisi telah diintegrasikan ke berkas Word.")
                            
                    # Pembuatan file Word (.docx) terintegrasi
                    file_word = ekspor_ke_word(hasil_ai, buat_kisi_kisi=tampilkan_kisi)
                    st.download_button(
                        label="📥 Unduh Dokumen Digibyaas (.docx)",
                        data=file_word,
                        file_name=f"Digibyaas_{input_mapel}_{pilihan_kelas}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                except Exception as e:
                    st.error(f"Gagal memproses data AI. Detail Error: {str(e)}")