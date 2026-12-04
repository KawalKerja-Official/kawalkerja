import os, re, time, zipfile, tempfile
import chromadb
from google import genai
from google.genai import types
import gradio as gr
from PIL import Image
from pypdf import PdfReader
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# Otomatis ekstrak Database_Hukum_Permanen.zip saat server menyala
folder_db = "Database_Hukum_Permanen"
if not os.path.exists(folder_db) and os.path.exists("Database_Hukum_Permanen.zip"):
    with zipfile.ZipFile("Database_Hukum_Permanen.zip", "r") as z:
        z.extractall(folder_db)

API_KEY = os.environ.get("GEMINI_API_KEY", "")
client = genai.Client(api_key=API_KEY)

class GeminiEmbeddingFunction(chromadb.EmbeddingFunction):
    def __init__(self):
        pass
    def __call__(self, input):
        hasil = client.models.embed_content(
            model="gemini-embedding-001",
            contents=input,
            config=types.EmbedContentConfig(task_type="RETRIEVAL_DOCUMENT")
        )
        return [e.values for e in hasil.embeddings]

chroma_client = chromadb.PersistentClient(path=folder_db)
koleksi_final = chroma_client.get_collection(
    name="db_ketenagakerjaan_final",
    embedding_function=GeminiEmbeddingFunction()
)

catatan_kuota_ip = {}

def cek_kuota_harian(request: gr.Request):
    ip = request.client.host if request and request.client else "pengunjung_umum"
    hari_ini = time.strftime("%Y-%m-%d")
    kunci = f"{ip}_{hari_ini}"
    jumlah = catatan_kuota_ip.get(kunci, 0)
    if jumlah >= 8:
        return False
    catatan_kuota_ip[kunci] = jumlah + 1
    return True

def hilangkan_garis_tabel(tabel):
    tblPr = tabel._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for sisi in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        edge = OxmlElement(f'w:{sisi}')
        edge.set(qn('w:val'), 'nil')
        borders.append(edge)
    tblPr.append(borders)

def isi_sel_tengah(sel, teks, tebal=False):
    p = next(iter(sel.paragraphs))
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(teks)
    r.font.name = "Arial"
    r.font.size = Pt(11)
    r.bold = tebal

def bersihkan_teks_dokumen(teks):
    teks = teks.replace("$", "").replace(r"\times", "x").replace(r"\ ", " ")
    teks = re.sub(r'\\(?:text|mathbf|mathrm)\{([^}]*)\}', r'\1', teks)
    teks = re.sub(r'\s*\((?:satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|dua belas)\)', '', teks, flags=re.IGNORECASE)
    return teks

def tambah_paragraf_final(doc, teks_baris, perataan=WD_ALIGN_PARAGRAPH.JUSTIFY, ukuran_font=11, paksa_tebal=False, menjorok_kiri=0.0, hanging=0.0):
    teks_baris = bersihkan_teks_dokumen(teks_baris)
    p = doc.add_paragraph()
    p.alignment = perataan
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.15
    if menjorok_kiri > 0:
        p.paragraph_format.left_indent = Inches(menjorok_kiri)
    if hanging > 0:
        p.paragraph_format.first_line_indent = Inches(-hanging)
    bagian = re.split(r'(\*\*.*?\*\*)', teks_baris)
    for b in bagian:
        if not b:
            continue
        if b.startswith("**") and b.endswith("**"):
            run = p.add_run(b[2:-2])
            run.bold = True
        else:
            teks_bersih = re.sub(r'<[^>]+>', '', b)
            run = p.add_run(teks_bersih)
            run.bold = paksa_tebal
        run.font.name = "Arial"
        run.font.size = Pt(ukuran_font)
    return p

def buat_file_word_sesi(teks_penuh, peran_aktif, bahasa_aktif):
    teks_penuh = (teks_penuh or "").strip()
    is_en = "English" in (bahasa_aktif or "")
    if not teks_penuh:
        teks_penuh = "Belum ada jawaban atau draf surat yang dibuat."

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    cocok = re.search(r'===MULAI_SURAT===(.*?)===AKHIR_SURAT===', teks_penuh, flags=re.DOTALL)
    if cocok:
        isi_bersih = cocok.group(1).strip()
        baris_list = isi_bersih.split("\n")
        judul_atas = "\n".join(baris_list[:3]).upper()
        indent_aktif = 0.0

        for baris in baris_list:
            b_strip = baris.strip()
            if not b_strip or b_strip in ["---", "***"]:
                continue
            b_kecil = b_strip.lower()
            if len(b_strip) < 60 and any(b_kecil.startswith(awal) for awal in [
                "ditetapkan di", "[kota", "[city", "jakarta,", "pada tanggal", "hormat saya", "hormat kami",
                "sincerely", "yours faithfully", "mengetahui,", "pemberi peringatan,", "penerima peringatan,", "dibuat dan ditandatangani"
            ]):
                break

            b_bersih_bintang = b_strip.replace("*", "").strip()
            b_upper = b_bersih_bintang.upper()

            if b_bersih_bintang.isupper() and len(b_bersih_bintang) < 65 and not b_bersih_bintang.endswith(":"):
                indent_aktif = 0.0
                p = tambah_paragraf_final(doc, b_bersih_bintang, perataan=WD_ALIGN_PARAGRAPH.CENTER, ukuran_font=11, paksa_tebal=True)
                if b_upper.startswith(("PASAL ", "ARTICLE ")):
                    p.paragraph_format.space_before = Pt(8)
                    p.paragraph_format.space_after = Pt(2)
            elif b_upper.startswith(("NOMOR:", "NUMBER:", "REF:")):
                indent_aktif = 0.0
                tambah_paragraf_final(doc, b_strip, perataan=WD_ALIGN_PARAGRAPH.CENTER, ukuran_font=11)
            elif b_strip.endswith(":") and len(b_strip) < 50 and not b_kecil.startswith(("dengan ini", "perihal", "sehubungan", "subject", "dear")):
                indent_aktif = 0.0
                p = tambah_paragraf_final(doc, b_strip, perataan=WD_ALIGN_PARAGRAPH.LEFT, ukuran_font=11, paksa_tebal=True)
                p.paragraph_format.space_before = Pt(6)
            elif re.match(r'^\d+\.\s+', b_strip):
                indent_aktif = 0.25
                b_tab = re.sub(r'^(\d+\.)\s+', r'\1\t', b_strip)
                tambah_paragraf_final(doc, b_tab, perataan=WD_ALIGN_PARAGRAPH.JUSTIFY, ukuran_font=11, menjorok_kiri=0.25, hanging=0.25)
            elif re.match(r'^([a-z]\.|[\*\-])\s+', b_strip):
                b_tab = re.sub(r'^([a-z]\.|[\*\-])\s+', r'\1\t', b_strip)
                tambah_paragraf_final(doc, b_tab, perataan=WD_ALIGN_PARAGRAPH.JUSTIFY, ukuran_font=11, menjorok_kiri=0.55, hanging=0.25)
            else:
                tambah_paragraf_final(doc, b_strip, perataan=WD_ALIGN_PARAGRAPH.JUSTIFY, ukuran_font=11, menjorok_kiri=indent_aktif)

        doc.add_paragraph()
        tabel = doc.add_table(rows=2, cols=2)
        tabel.autofit = True
        hilangkan_garis_tabel(tabel)

        if any(k in judul_atas for k in ["PERJANJIAN", "KESEPAKATAN", "AGREEMENT"]):
            isi_sel_tengah(tabel.cell(0, 0), "FIRST PARTY (COMPANY),\n\n[Stamp Duty IDR 10,000]\n\n" if is_en else "PIHAK PERTAMA (PERUSAHAAN),\n\n[Meterai Rp10.000]\n\n")
            isi_sel_tengah(tabel.cell(0, 1), "SECOND PARTY (EMPLOYEE),\n\n\n\n" if is_en else "PIHAK KEDUA (PEKERJA),\n\n\n\n")
            isi_sel_tengah(tabel.cell(1, 0), "( ________________________ )\n[Name & Title]", tebal=True)
            isi_sel_tengah(tabel.cell(1, 1), "( ________________________ )\n[Employee Full Name]", tebal=True)
        elif "Pekerja" in (peran_aktif or ""):
            isi_sel_tengah(tabel.cell(0, 1), "[City], [Date]\nSincerely,\n\n\n\n" if is_en else "[Kota], [Tanggal Bulan Tahun]\nHormat saya,\n\n\n\n")
            isi_sel_tengah(tabel.cell(1, 1), "( ________________________ )\n[Employee Full Name]" if is_en else "( ________________________ )\n[Nama Lengkap Pekerja]", tebal=True)
        else:
            isi_sel_tengah(tabel.cell(0, 0), "Issued by / HRD,\n\n\n\n" if is_en else "Pemberi Peringatan / HRD,\n\n\n\n")
            isi_sel_tengah(tabel.cell(0, 1), "Acknowledged by / Employee,\n\n\n\n" if is_en else "Penerima / Pekerja,\n\n\n\n")
            isi_sel_tengah(tabel.cell(1, 0), "( ________________________ )\n[HRD Name & Title]", tebal=True)
            isi_sel_tengah(tabel.cell(1, 1), "( ________________________ )\n[Employee Full Name]", tebal=True)
    else:
        for baris in teks_penuh.split("\n"):
            if baris.strip():
                tambah_paragraf_final(doc, baris.strip(), perataan=WD_ALIGN_PARAGRAPH.JUSTIFY, ukuran_font=11)

    file_sementara = tempfile.NamedTemporaryFile(delete=False, suffix=".docx", prefix="Surat_Resmi_KawalKerja_")
    doc.save(file_sementara.name)
    file_sementara.close()
    return file_sementara.name

def hitung_kalkulator_cepat(upah_bulanan, masa_kerja_tahun, jenis_kasus):
    if not upah_bulanan or upah_bulanan <= 0:
        return "Masukkan nominal Upah Bulanan (Gaji Pokok + Tunjangan Tetap) terlebih dahulu."
    if masa_kerja_tahun < 1: pengali_up = 1
    elif masa_kerja_tahun < 2: pengali_up = 2
    elif masa_kerja_tahun < 3: pengali_up = 3
    elif masa_kerja_tahun < 4: pengali_up = 4
    elif masa_kerja_tahun < 5: pengali_up = 5
    elif masa_kerja_tahun < 6: pengali_up = 6
    elif masa_kerja_tahun < 7: pengali_up = 7
    elif masa_kerja_tahun < 8: pengali_up = 8
    else: pengali_up = 9

    if masa_kerja_tahun < 3: pengali_upmk = 0
    elif masa_kerja_tahun < 6: pengali_upmk = 2
    elif masa_kerja_tahun < 9: pengali_upmk = 3
    elif masa_kerja_tahun < 12: pengali_upmk = 4
    elif masa_kerja_tahun < 15: pengali_upmk = 5
    elif masa_kerja_tahun < 18: pengali_upmk = 6
    elif masa_kerja_tahun < 21: pengali_upmk = 7
    elif masa_kerja_tahun < 24: pengali_upmk = 8
    else: pengali_upmk = 10

    if "Kontrak PKWT" in jenis_kasus:
        kompensasi = masa_kerja_tahun * upah_bulanan
        return f"### Estimasi Uang Kompensasi PKWT\n- **Dasar Upah:** Rp {upah_bulanan:,.0f} / bulan\n- **Masa Kerja:** {masa_kerja_tahun} tahun\n- **Total Uang Kompensasi PKWT:** **Rp {kompensasi:,.0f}**"
    elif "Efisiensi Perusahaan Merugi" in jenis_kasus:
        faktor_up = 0.5
    elif "Pensiun" in jenis_kasus:
        faktor_up = 1.75
    else:
        faktor_up = 1.0

    nilai_up = faktor_up * pengali_up * upah_bulanan
    nilai_upmk = pengali_upmk * upah_bulanan
    total = nilai_up + nilai_upmk
    return f"### Estimasi Paket Pesangon ({jenis_kasus})\n- **Dasar Upah:** Rp {upah_bulanan:,.0f} | **Masa Kerja:** {masa_kerja_tahun} tahun\n- **Uang Pesangon ({faktor_up}x dari {pengali_up} bln):** Rp {nilai_up:,.0f}\n- **UPMK ({pengali_upmk} bln):** Rp {nilai_upmk:,.0f}\n- **Total Estimasi (Belum Termasuk Cuti/UPH):** **Rp {total:,.0f}**"

def ekstrak_teks_riwayat(isi):
    if isinstance(isi, str): return isi
    if isinstance(isi, list): return " ".join([str(b.get("text", "")) if isinstance(b, dict) else str(b) for b in isi])
    return str(isi)

def proses_chat_kawalkerja(pesan_dict, riwayat, peran, bahasa, teks_terakhir_state, request: gr.Request):
    if not pesan_dict: return riwayat, {"text": "", "files": []}, teks_terakhir_state
    teks_asli = (pesan_dict.get("text") or "").strip()
    daftar_file = pesan_dict.get("files") or []
    if not teks_asli and not daftar_file: return riwayat, {"text": "", "files": []}, teks_terakhir_state

    riwayat = list(riwayat) if riwayat else []
    riwayat.append({"role": "user", "content": teks_asli if teks_asli else "[Melampirkan Dokumen/Foto]"})

    if len(teks_asli) > 1000:
        riwayat.append({"role": "assistant", "content": "Pesan terlalu panjang (maksimal 1.000 karakter). Mohon ringkas pertanyaan Anda ya!"})
        return riwayat, {"text": "", "files": []}, teks_terakhir_state

    if not cek_kuota_harian(request):
        riwayat.append({"role": "assistant", "content": "Kuota konsultasi AI gratis harian Anda (8 pertanyaan/hari) telah tercapai. Silakan gunakan Tab Kalkulator Cepat secara gratis tanpa batas, atau kembali lagi besok ya!"})
        return riwayat, {"text": "", "files": []}, teks_terakhir_state

    try:
        konteks_obrolan = ""
        for item in riwayat[-6:]:
            if isinstance(item, dict):
                p_role = "Pengguna" if item.get("role") == "user" else "Asisten"
                isi_t = ekstrak_teks_riwayat(item.get("content", ""))
                if isi_t.strip(): konteks_obrolan += f"{p_role}: {isi_t}\n"

        konten_lampiran = []
        teks_pdf_lampiran = ""
        for jalur_file in daftar_file:
            nama_lower = jalur_file.lower()
            if nama_lower.endswith((".png", ".jpg", ".jpeg", ".webp")): konten_lampiran.append(Image.open(jalur_file))
            elif nama_lower.endswith(".pdf"):
                reader = PdfReader(jalur_file)
                teks_pdf = "\n".join([h.extract_text() or "" for h in reader.pages[:5]])
                teks_pdf_lampiran += f"\n[ISI PDF]:\n{teks_pdf[:4000]}\n"

        bahan_kueri = f"{konteks_obrolan[-300:]} {teks_asli} {teks_pdf_lampiran[:400]}".strip() or "perjanjian kerja hak kewajiban"
        hasil = koleksi_final.query(query_texts=[bahan_kueri], n_results=12)
        bahan_bacaan = "\n\n---\n\n".join(sum(hasil["documents"], []))

        if "English" in bahasa:
            instruksi_bahasa = "LANGUAGE RULE: Write the ENTIRE response and formal legal letter in pure, natural Legal English ONLY. STRICTLY FORBIDDEN to mix Indonesian words or parenthetical translations like (enam) inside English sentences."
        elif "Bilingual" in bahasa:
            instruksi_bahasa = "LANGUAGE RULE: Write the response and formal document in BILINGUAL format (Indonesian first, followed by English translation)."
        else:
            instruksi_bahasa = "ATURAN BAHASA: Gunakan Bahasa Indonesia hukum yang formal, jelas, dan mudah dipahami."

        fokus_peran = "PERAN: PEKERJA/BURUH (lindungi hak pekerja; bandingkan Skenario A PKWT vs Skenario B PKWTT jika kontrak >4-5 tahun)." if "Pekerja" in peran else "PERAN: PENGUSAHA/HRD (fokus kepatuhan hukum & mitigasi risiko gugatan)."

        instruksi_konsultan = (
            "Kamu adalah Konsultan Hukum Ketenagakerjaan Indonesia profesional di platform KawalKerja.\n"
            f"{instruksi_bahasa}\n{fokus_peran}\n"
            "HIERARKI HUKUM: UU 27/2026 & Putusan MK 168/2023 > UU 6/2023; PP 49/2025 > PP 36/2021; PP 6/2025 > PP 37/2021.\n"
            "DATA RIWAYAT: Jika di riwayat sebelumnya sudah ada gaji, masa kerja, atau rincian hitungan Rupiah, WAJIB masukkan angka nyata tersebut ke dalam surat!\n"
            "FORMAT SURAT: Apit isi surat bersih di antara ===MULAI_SURAT=== dan ===AKHIR_SURAT=== (berhenti di kalimat penutup; JANGAN tulis tempat/tanggal/tanda tangan dan JANGAN pakai tag HTML).\n\n"
            f"RIWAYAT:\n{konteks_obrolan}\n{teks_pdf_lampiran}\nPASAL RUJUKAN:\n{bahan_bacaan}\n\nPERMINTAAN:\n{teks_asli}"
        )

        jawaban = client.models.generate_content(model="gemini-3.5-flash-lite", contents=[instruksi_konsultan] + konten_lampiran)
        riwayat.append({"role": "assistant", "content": jawaban.text})
        return riwayat, {"text": "", "files": []}, jawaban.text
    except Exception as e:
        riwayat.append({"role": "assistant", "content": f"Kendala teknis sementara: {str(e)}"})
        return riwayat, {"text": "", "files": []}, teks_terakhir_state
    finally:
        for jalur_file in daftar_file:
            if os.path.exists(jalur_file):
                try: os.remove(jalur_file)
                except: pass

BANNER_ATAS = '<div style="background:#f8fafc;border:1px dashed #94a3b8;border-radius:8px;padding:10px;text-align:center;margin-bottom:10px;font-size:13px;color:#475569;"><strong>[SLOT IKLAN UTAMA 728x90]</strong> — Ruang Promosi Layanan Hukum, HRIS / Absensi, & Lowongan Kerja. <a href="https://forms.gle" target="_blank" style="color:#2563eb;font-weight:bold;">Pasang Iklan di Sini</a></div>'
BANNER_BAWAH = '<div style="background:#f8fafc;border:1px dashed #94a3b8;border-radius:8px;padding:12px;text-align:center;margin-top:14px;font-size:13px;color:#475569;"><strong>[SLOT SPONSOR PARTNER]</strong> — Butuh Pendampingan Sidang PHI atau Konsultan HRD? <a href="https://forms.gle" target="_blank" style="color:#2563eb;font-weight:bold;">Ajukan Penawaran Sponsor</a></div>'

with gr.Blocks(title="KawalKerja — Teman Diskusi Aturan Kerja & Draf Surat Resmi") as demo:
    gr.HTML(BANNER_ATAS)
    gr.Markdown("# KawalKerja\n**Teman Diskusi Aturan Kerja, Hitung Pesangon, & Draf Surat Resmi.** *(Gratis 100% — Privasi Terjamin: File unggahan otomatis dihapus setelah dianalisis)*")
    state_teks_terakhir = gr.State("")

    with gr.Tabs():
        with gr.Tab("1. Konsultasi & Pembuat Surat Resmi (.docx)"):
            with gr.Row():
                peran_radio = gr.Radio(["Saya Pekerja / Buruh", "Saya Pengusaha / HRD"], value="Saya Pekerja / Buruh", label="Pilih Peran / Role:")
                bahasa_radio = gr.Radio(["Bahasa Indonesia", "English (Expat / PMA)", "Bilingual (ID & EN)"], value="Bahasa Indonesia", label="Pilih Bahasa / Language:")
            chatbot = gr.Chatbot(height=400, label="Ruang Konsultasi Hukum KawalKerja")
            kotak_pesan = gr.MultimodalTextbox(placeholder="Ketik pertanyaan hukum / Type your question or attach contract image/PDF...", file_types=["image", ".pdf"], show_label=False)
            with gr.Row():
                tombol_unduh = gr.Button("Siapkan Dokumen Word Resmi (.docx)", variant="primary")
                file_output = gr.File(label="Unduh Dokumen Word")
            kotak_pesan.submit(fn=proses_chat_kawalkerja, inputs=[kotak_pesan, chatbot, peran_radio, bahasa_radio, state_teks_terakhir], outputs=[chatbot, kotak_pesan, state_teks_terakhir])
            tombol_unduh.click(fn=buat_file_word_sesi, inputs=[state_teks_terakhir, peran_radio, bahasa_radio], outputs=[file_output])

        with gr.Tab("2. Kalkulator Cepat Pesangon & Kompensasi (Gratis Tanpa Batas)"):
            gr.Markdown("### Hitung Estimasi Pesangon atau Kompensasi PKWT dalam 1 Detik")
            upah_input = gr.Number(label="Total Upah Bulanan (Gaji Pokok + Tunjangan Tetap dalam Rp)", value=6000000)
            masa_kerja_input = gr.Slider(minimum=0.5, maximum=25, step=0.5, value=5, label="Masa Kerja (Tahun)")
            kasus_dropdown = gr.Dropdown(choices=["PHK Biasa / Efisiensi Mencegah Kerugian (1x UP)", "PHK Efisiensi Perusahaan Merugi (0.5x UP)", "PHK Pensiun (1.75x UP)", "Kontrak PKWT Habis / Putus (Uang Kompensasi)"], value="PHK Biasa / Efisiensi Mencegah Kerugian (1x UP)", label="Pilih Jenis Kasus / Alasan")
            tombol_hitung = gr.Button("Hitung Sekarang", variant="primary")
            hasil_kalkulator = gr.Markdown()
            tombol_hitung.click(fn=hitung_kalkulator_cepat, inputs=[upah_input, masa_kerja_input, kasus_dropdown], outputs=[hasil_kalkulator])

        with gr.Tab("3. Kritik, Saran, Iklan & Ketentuan Layanan"):
            gr.Markdown("### Masukan, Lapor Error & Kerja Sama Iklan\n- **Kirim Kritik, Saran, atau Penawaran Iklan Banner:** [Klik di Sini untuk Mengisi Formulir Resmi KawalKerja](https://forms.gle)\n- **Email Administrasi:** `kawalkerja.official@gmail.com`\n---\n### Syarat, Ketentuan & Kebijakan Privasi\n1. **Edukasi & Administrasi Hukum:** KawalKerja adalah alat bantu berbasis AI untuk edukasi aturan ketenagakerjaan Indonesia dan penyusunan draf awal dokumen, bukan pengganti advokat berlisensi maupun mediator Disnaker.\n2. **Tanggung Jawab Pengguna:** Pengguna wajib memeriksa kembali dan melengkapi data identitas di draf surat sebelum digunakan secara resmi.\n3. **Perlindungan Privasi (UU PDP):** File foto/PDF yang diunggah diproses sementara dan **otomatis dihapus permanen** segera setelah analisis selesai.")

    gr.HTML(BANNER_BAWAH)

demo.launch(
    server_name="0.0.0.0", server_port=int(os.environ.get("PORT", 7860))
)

