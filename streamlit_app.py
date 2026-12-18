import os, re, tempfile, time, zipfile
import chromadb
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from google import genai
from google.genai import types
from pengaturan import *
from PIL import Image
from pypdf import PdfReader
import streamlit as st

st.set_page_config(page_title=f"{NAMA_WEB} — {TAGLINE_WEB}", layout="wide")

folder_db = "Database_Hukum_Permanen"
if not os.path.exists(folder_db) and os.path.exists(
    "Database_Hukum_Permanen.zip"
):
  with zipfile.ZipFile("Database_Hukum_Permanen.zip", "r") as z:
    z.extractall(folder_db)

API_KEY = st.secrets.get("GEMINI_API_KEY", os.environ.get("GEMINI_API_KEY", ""))
client = genai.Client(api_key=API_KEY)


class GeminiEmbeddingFunction(chromadb.EmbeddingFunction):

  def __init__(self):
    pass

  def __call__(self, input):
    hasil = client.models.embed_content(
        model="gemini-embedding-001",
        contents=input,
        config=types.EmbedContentConfig(task_type="RETRIEVAL_DOCUMENT"),
    )
    return [e.values for e in hasil.embeddings]


@st.cache_resource
def muat_database():
  chroma_client = chromadb.PersistentClient(path=folder_db)
  return chroma_client.get_collection(
      name="db_ketenagakerjaan_final",
      embedding_function=GeminiEmbeddingFunction(),
  )


@st.cache_resource
def pengaman_server():
  return {"tanggal": "", "total_hari_ini": 0, "waktu_terakhir": 0.0}


koleksi_final = muat_database()
rem_server = pengaman_server()


def hilangkan_garis_tabel(tabel):
  tblPr = tabel._tbl.tblPr
  borders = OxmlElement("w:tblBorders")
  for sisi in ["top", "left", "bottom", "right", "insideH", "insideV"]:
    edge = OxmlElement(f"w:{sisi}")
    edge.set(qn("w:val"), "nil")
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
  teks = re.sub(r"\\(?:text|mathbf|mathrm)\{([^}]*)\}", r"\1", teks)
  teks = re.sub(
      r"\s*\((?:satu|dua|tiga|empat|lima|enam|tujuh|delapan|sembilan|sepuluh|sebelas|dua"
      r" belas)\)",
      "",
      teks,
      flags=re.IGNORECASE,
  )
  return teks


def tambah_paragraf_final(
    doc,
    teks_baris,
    perataan=WD_ALIGN_PARAGRAPH.JUSTIFY,
    ukuran_font=11,
    paksa_tebal=False,
    menjorok_kiri=0.0,
    hanging=0.0,
):
  teks_baris = bersihkan_teks_dokumen(teks_baris)
  p = doc.add_paragraph()
  p.alignment = perataan
  p.paragraph_format.space_after = Pt(5)
  p.paragraph_format.line_spacing = 1.15
  if menjorok_kiri > 0:
    p.paragraph_format.left_indent = Inches(menjorok_kiri)
  if hanging > 0:
    p.paragraph_format.first_line_indent = Inches(-hanging)
  bagian = re.split(r"(\*\*.*?\*\*)", teks_baris)
  for b in bagian:
    if not b:
      continue
    if b.startswith("**") and b.endswith("**"):
      run = p.add_run(b[2:-2])
      run.bold = True
    else:
      run = p.add_run(re.sub(r"<[^>]+>", "", b))
      run.bold = paksa_tebal
    run.font.name = "Arial"
    run.font.size = Pt(ukuran_font)
  return p


def buat_file_word(teks_penuh, peran_aktif, bahasa_aktif):
  teks_penuh = (teks_penuh or "").replace("*", "")
  is_en = "English" in (bahasa_aktif or "")
  doc = Document()
  for section in doc.sections:
    section.top_margin, section.bottom_margin = Inches(0.8), Inches(0.8)
    section.left_margin, section.right_margin = Inches(1.0), Inches(1.0)

  cocok = re.search(
      r"===MULAI_SURAT===(.*?)===AKHIR_SURAT===",
      teks_penuh or "",
      flags=re.DOTALL,
  )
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
      if len(b_strip) < 60 and any(
          b_kecil.startswith(a)
          for a in [
              "ditetapkan di",
              "[kota",
              "[city",
              "jakarta,",
              "pada tanggal",
              "hormat saya",
              "hormat kami",
              "sincerely",
              "yours faithfully",
              "mengetahui,",
              "pemberi peringatan,",
              "penerima peringatan,",
              "dibuat dan ditandatangani",
          ]
      ):
        break
      b_bersih = b_strip.replace("*", "").strip()
      b_upper = b_bersih.upper()
      if (
          b_bersih.isupper()
          and len(b_bersih) < 65
          and not b_bersih.endswith(":")
      ):
        indent_aktif = 0.0
        p = tambah_paragraf_final(
            doc, b_bersih, WD_ALIGN_PARAGRAPH.CENTER, 11, True
        )
        if b_upper.startswith(("PASAL ", "ARTICLE ")):
          p.paragraph_format.space_before, p.paragraph_format.space_after = (
              Pt(8),
              Pt(2),
          )
      elif b_upper.startswith(("NOMOR:", "NUMBER:", "REF:")):
        indent_aktif = 0.0
        tambah_paragraf_final(doc, b_strip, WD_ALIGN_PARAGRAPH.CENTER, 11)
      elif (
          b_strip.endswith(":")
          and len(b_strip) < 50
          and not b_kecil.startswith(
              ("dengan ini", "perihal", "sehubungan", "subject", "dear")
          )
      ):
        indent_aktif = 0.0
        p = tambah_paragraf_final(
            doc, b_strip, WD_ALIGN_PARAGRAPH.LEFT, 11, True
        )
        p.paragraph_format.space_before = Pt(6)
      elif re.match(r"^\d+\.\s+", b_strip):
        indent_aktif = 0.25
        b_tab = re.sub(r"^(\d+\.)\s+", r"\1\t", b_strip)
        tambah_paragraf_final(
            doc,
            b_tab,
            WD_ALIGN_PARAGRAPH.JUSTIFY,
            11,
            menjorok_kiri=0.25,
            hanging=0.25,
        )
      elif re.match(r"^([a-z]\.|[\*\-])\s+", b_strip):
        b_tab = re.sub(r"^([a-z]\.|[\*\-])\s+", r"\1\t", b_strip)
        tambah_paragraf_final(
            doc,
            b_tab,
            WD_ALIGN_PARAGRAPH.JUSTIFY,
            11,
            menjorok_kiri=0.55,
            hanging=0.25,
        )
      else:
        tambah_paragraf_final(
            doc,
            b_strip,
            WD_ALIGN_PARAGRAPH.JUSTIFY,
            11,
            menjorok_kiri=indent_aktif,
        )

    doc.add_paragraph()
    tabel = doc.add_table(rows=2, cols=2)
    tabel.autofit = True
    hilangkan_garis_tabel(tabel)
    if any(k in judul_atas for k in ["PERJANJIAN", "KESEPAKATAN", "AGREEMENT"]):
      isi_sel_tengah(
          tabel.cell(0, 0),
          "FIRST PARTY (COMPANY),\n\n[Stamp Duty IDR 10,000]\n\n"
          if is_en
          else "PIHAK PERTAMA (PERUSAHAAN),\n\n[Meterai Rp10.000]\n\n",
      )
      isi_sel_tengah(
          tabel.cell(0, 1),
          "SECOND PARTY (EMPLOYEE),\n\n\n\n"
          if is_en
          else "PIHAK KEDUA (PEKERJA),\n\n\n\n",
      )
      isi_sel_tengah(
          tabel.cell(1, 0), "( ________________________ )\n[Name & Title]", True
      )
      isi_sel_tengah(
          tabel.cell(1, 1),
          "( ________________________ )\n[Employee Full Name]",
          True,
      )
    elif "Pekerja" in (peran_aktif or ""):
      isi_sel_tengah(
          tabel.cell(0, 1),
          "[City], [Date]\nSincerely,\n\n\n\n"
          if is_en
          else "[Kota], [Tanggal Bulan Tahun]\nHormat saya,\n\n\n\n",
      )
      isi_sel_tengah(
          tabel.cell(1, 1),
          "( ________________________ )\n[Employee Full Name]"
          if is_en
          else "( ________________________ )\n[Nama Lengkap Pekerja]",
          True,
      )
    else:
      isi_sel_tengah(
          tabel.cell(0, 0),
          "Issued by / HRD,\n\n\n\n"
          if is_en
          else "Hormat kami / Pihak Perusahaan,\n\n\n\n",
      )
      isi_sel_tengah(
          tabel.cell(0, 1),
          "Acknowledged by / Employee,\n\n\n\n"
          if is_en
          else "Diterima oleh / Pekerja,\n\n\n\n",
      )
      isi_sel_tengah(
          tabel.cell(1, 0),
          "( ________________________ )\n[HRD Name & Title]"
          if is_en
          else "( ________________________ )\n[Nama & Jabatan Pejabat HRD]",
          True,
      )
      isi_sel_tengah(
          tabel.cell(1, 1),
          "( ________________________ )\n[Employee Full Name]"
          if is_en
          else "( ________________________ )\n[Nama Lengkap Pekerja]",
          True,
      )
  else:
    for baris in (teks_penuh or "Belum ada draf surat.").split("\n"):
      if baris.strip():
        tambah_paragraf_final(
            doc, baris.strip(), WD_ALIGN_PARAGRAPH.JUSTIFY, 11
        )

  tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
  doc.save(tmp.name)
  with open(tmp.name, "rb") as f:
    data_bytes = f.read()
  os.remove(tmp.name)
  return data_bytes


st.markdown(IKLAN_ATAS_HTML, unsafe_allow_html=True)
st.title(NAMA_WEB)

if "riwayat" not in st.session_state:
  st.session_state.riwayat = []
if "teks_terakhir" not in st.session_state:
  st.session_state.teks_terakhir = ""
if "jumlah_tanya" not in st.session_state:
  st.session_state.jumlah_tanya = 0

col1, col2 = st.columns(2)
bahasa = col2.radio(
    "Pilih Bahasa / Language:",
    ["Bahasa Indonesia", "English (Expat / PMA)", "Bilingual (ID & EN)"],
    horizontal=True,
)
is_en = bahasa == "English (Expat / PMA)"
peran = col1.radio(
    "Role:" if is_en else "Pilih Peran:",
    (
        ["Employee / Worker", "Employer / HR"]
        if is_en
        else ["Saya Pekerja / Buruh", "Saya Pengusaha / HRD"]
    ),
    horizontal=True,
)

st.caption(
    "Indonesian Labor Law Assistant, Severance Calculator & Official Letter"
    " Drafter — 100% Free (Uploaded files are deleted immediately after"
    " analysis)"
    if is_en
    else (
        "Teman Diskusi Aturan Kerja, Hitung Pesangon, & Draf Surat Resmi —"
        " Gratis 100% (File unggahan langsung dihapus setelah dianalisis)"
    )
)

tab1, tab2, tab3 = st.tabs(
    [
        "1. Legal Consultation & Drafts (.docx)",
        "2. Pro Severance, Leave & PKWT Calculator",
        "3. Feedback, Ads & Terms",
    ]
    if is_en
    else [
        "1. Konsultasi & Pembuat Surat (.docx)",
        "2. Kalkulator Pro Pesangon, Cuti & PKWT",
        "3. Kritik, Saran, Iklan & Ketentuan",
    ]
)

with tab1:
    lampiran = st.file_uploader(
        "Attach Contract / Pay Slip Photo or PDF (Optional, deleted"
        " immediately after reading):"
        if is_en
        else (
            "Lampirkan Foto Kontrak/Slip Gaji atau PDF (Opsional, langsung"
            " dihapus setelah dibaca):"
        ),
        type=["png", "jpg", "jpeg", "pdf"],
    )
    if lampiran and lampiran.size > MAKS_UKURAN_FILE_MB * 1024 * 1024:
        st.error(
            f"File exceeds {MAKS_UKURAN_FILE_MB}MB limit."
            if is_en
            else f"Ukuran file melebihi {MAKS_UKURAN_FILE_MB}MB."
        )
        lampiran = None

    wadah_chat = st.container()
    with wadah_chat:
        for msg in st.session_state.riwayat:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])

    pertanyaan = st.chat_input(
        "Ask about Indonesian labor regulations or request a formal letter..."
        if is_en
        else "Ketik pertanyaan aturan kerja atau minta buatkan draf surat..."
    )
    if pertanyaan:
        hari_ini = time.strftime("%Y-%m-%d")
        if rem_server["tanggal"] != hari_ini:
            rem_server["tanggal"] = hari_ini
            rem_server["total_hari_ini"] = 0

        sisa_jeda = JEDA_ANTAR_TANYA_DETIK - (
            time.time() - rem_server["waktu_terakhir"]
        )
        if len(pertanyaan) > MAKS_KARAKTER_PESAN:
            st.warning(
                f"Message too long (max {MAKS_KARAKTER_PESAN} characters)."
                if is_en
                else (
                    "Pesan terlalu panjang (maksimal"
                    f" {MAKS_KARAKTER_PESAN} karakter)."
                )
            )
        elif sisa_jeda > 0:
            st.warning(
                f"Please wait {int(sisa_jeda) + 1} seconds before sending"
                " another question."
                if is_en
                else (
                    f"Mohon tunggu {int(sisa_jeda) + 1} detik sebelum mengirim"
                    " pertanyaan berikutnya."
                )
            )
        elif (
            st.session_state.jumlah_tanya >= BATAS_TANYA_HARIAN
            or rem_server["total_hari_ini"] >= BATAS_GLOBAL_HARIAN
        ):
            st.warning(
                "Free AI chat quota is temporarily full or session limit"
                " reached. Please use the unlimited Pro Calculator tab."
                if is_en
                else (
                    "Kuota chat AI gratis saat ini sedang penuh atau batas"
                    " sesi tercapai. Silakan gunakan Tab Kalkulator Pro gratis"
                    " tanpa batas."
                )
            )
        else:
            rem_server["waktu_terakhir"] = time.time()
            rem_server["total_hari_ini"] += 1
            st.session_state.jumlah_tanya += 1
            st.session_state.riwayat.append(
                {"role": "user", "content": pertanyaan}
            )
            with wadah_chat:
                with st.chat_message("user"):
                    st.markdown(pertanyaan)

                with st.chat_message("assistant"):
                    with st.spinner(
                        "Analyzing Indonesian labor regulations..."
                        if is_en
                        else "Menganalisis pasal hukum ketenagakerjaan..."
                    ):
                        konteks = "\n".join([
                            f"{m['role']}: {m['content']}"
                            for m in st.session_state.riwayat[-6:]
                        ])
                        konten_kirim = []
                        teks_pdf = ""
                        if lampiran:
                            if lampiran.name.lower().endswith(".pdf"):
                                reader = PdfReader(lampiran)
                                teks_pdf = "\n".join([
                                    p.extract_text() or ""
                                    for p in reader.pages[:5]
                                ])[:4000]
                            else:
                                konten_kirim.append(Image.open(lampiran))

                        hasil = koleksi_final.query(
                            query_texts=[
                                f"{konteks[-300:]} {pertanyaan}"
                                f" {teks_pdf[:300]}"
                            ],
                            n_results=12,
                        )
                        pasal_rujukan = "\n\n---\n\n".join(
                            sum(hasil["documents"], [])
                        )

                        aturan_bhs = (
                            "Write the ENTIRE response and formal letter in"
                            " pure Legal English ONLY without Indonesian"
                            " words. Do NOT translate 'Di Tempat' as"
                            " 'Present' in the recipient address."
                            if is_en
                            else (
                                "Write in BILINGUAL format: formal Indonesian"
                                " legal language first, followed by formal"
                                " Legal English terminology (do NOT translate"
                                " 'Di Tempat' as 'Present' in the recipient"
                                " address)."
                                if "Bilingual" in bahasa
                                else (
                                    "Gunakan Bahasa Indonesia hukum yang baku,"
                                    " formal, dan bebas salah ketik."
                                )
                            )
                        )
                        aturan_peran = (
                            "PERAN: PEKERJA/BURUH (lindungi hak pekerja; bahas"
                            " perbandingan PKWT vs PKWTT HANYA jika kasus"
                            " pengguna memang terkait kontrak PKWT, jangan"
                            " masukkan ke surat jika pengguna sudah karyawan"
                            " tetap/PKWTT)."
                            if "Pekerja" in peran or "Employee" in peran
                            else (
                                "PERAN: PENGUSAHA/HRD (fokus kepatuhan hukum,"
                                " prosedur SP1-SP3 / skorsing / PHK yang sah,"
                                " & mitigasi risiko gugatan PHI)."
                            )
                        )

                        baris_prompt = [
                            f"Kamu adalah Konsultan Hukum Ketenagakerjaan Indonesia di {NAMA_WEB}.",
                            aturan_bhs,
                            aturan_peran,
                            "BATAS TOPIK KETAT: Jika pertanyaan sama sekali tidak terkait ketenagakerjaan, hubungan industrial, kontrak kerja, upah, pesangon, BPJS ketenagakerjaan/kesehatan pekerja, atau izin TKA, cukup sampaikan penolakan sopan dalam 2 kalimat (sesuai bahasa aktif) dan DILARANG menyebutkan pasal, undang-undang, denda, maupun saran hukum di luar bidang tersebut.",
                            "DASAR HUKUM: UU No. 27 Tahun 2026 tentang Pelindungan Ketenagakerjaan (berlaku 28 Oktober 2026, menindaklanjuti Putusan MK No. 168/PUU-XXI/2023 dan mencabut UU 13/2003 serta klaster ketenagakerjaan UU 6/2023), PP No. 35 Tahun 2021 (masa transisi peraturan pelaksana), serta Permenaker No. 7 Tahun 2026 tentang Alih Daya (gunakan isi pasal rujukan dari database dan JANGAN mengarang batas minimal Uang Pisah jika tidak diatur PP/PKB).",
                            "ATURAN LENGKAP KASUS POPULER & UPDATE 2026:",
                            "- PKWT, IJAZAH & ALIH DAYA (UU No. 27 Tahun 2026 & Permenaker No. 7 Tahun 2026): Kontrak PKWT maksimal 2 tahun dan hanya dapat diperpanjang 2 kali (masing-masing maks. 1 tahun, total maks. 4 tahun); pemberi kerja dilarang menahan ijazah/dokumen pribadi pekerja sebagai jaminan; pekerjaan alih daya (outsourcing) dibatasi pada kegiatan penunjang dan wajib dicatatkan ke Disnaker.",
                            "- BPJS & PAKLARING (UU No. 24 Tahun 2011, Perpres No. 59 Tahun 2024, PP No. 6 Tahun 2025): JHT cair 100% setelah 1 bulan status nonaktif (PHK maupun resign); JKP memberi 60% upah (plafon upah Rp 5 juta) selama 6 bulan khusus korban PHK (bukan resign) dengan masa iur min. 12 bulan dalam 24 bulan terakhir (jika perusahaan menunggak iuran, wajib menalangi lebih dulu); plafon upah JP 2026 = Rp 11.086.300/bulan; BPJS Kesehatan tetap aktif 6 bulan pasca-PHK tanpa iuran; perusahaan wajib menerbitkan Paklaring & menonaktifkan BPJS saat hubungan kerja berakhir.",
                            "- PAJAK JHT & PESANGON (PP No. 68 Tahun 2009): Pencairan JHT sekaligus dikenai PPh 21 Final 0% s.d. Rp 50 juta dan 5% di atas Rp 50 juta. WAJIB gabungkan Uang Pesangon + UPMK + UPH (sisa cuti) menjadi SATU total bruto sebelum menghitung PPh 21 Final berlapis (JANGAN pisahkan UPH ke Pasal 17): 0% (s.d. Rp 50 juta), 5% (>Rp 50 juta s.d. Rp 100 juta), 15% (>Rp 100 juta s.d. Rp 500 juta), dan 25% (>Rp 500 juta); pembayaran melewati tahun kedua kalender dikenai tarif Pasal 17 UU PPh.",
                            "- THR KEAGAMAAN (Permenaker No. 6 Tahun 2016): Masa kerja >= 12 bulan = 1 bulan upah; masa kerja 1 s.d. < 12 bulan = (masa kerja / 12) x 1 bulan upah; wajib dibayar H-7. Pekerja PKWTT yang di-PHK dalam 30 hari sebelum hari raya tetap berhak atas THR (kecuali resign atau PKWT berakhir sebelum hari raya).",
                            "- LEMBUR & UPAH MINIMUM (UU No. 27 Tahun 2026 & PP No. 35 Tahun 2021): Maksimal lembur 4 jam/hari & 18 jam/minggu; upah sejam = 1/173 x upah sebulan; lembur hari kerja = 1,5x (jam ke-1) & 2x (jam berikutnya). Pengusaha wajib menyusun Struktur & Skala Upah dan dilarang membayar di bawah UMP/UMK.",
                            "- CUTI MELAHIRKAN & PERLINDUNGAN (UU No. 4 Tahun 2024 KIA & UU No. 27 Tahun 2026): Cuti melahirkan minimal 3 bulan (dapat hingga 6 bulan jika ada surat dokter dengan kondisi khusus), upah dibayar penuh bulan ke-1 s.d. ke-4 dan 75% pada bulan ke-5 & ke-6; pengusaha dilarang mem-PHK pekerja karena hamil/melahirkan.",
                            "- BSU 2026 (Permenaker No. 18 Tahun 2026): Bantuan Subsidi Upah sebesar Rp 600.000 sekaligus untuk WNI aktif BPJS Ketenagakerjaan kategori Penerima Upah (PU) s.d. Agustus 2026, bukan ASN/TNI/Polri, tidak menerima bansos lain (seperti PKH), dengan batas upah maks. Rp 3,5 juta atau sesuai UMP/UMK daerah bila di atas Rp 3,5 juta. Penetapan dan pencairan bertahap dilakukan otomatis oleh Kemnaker (bukan wewenang/pilihan HRD perusahaan).",
                            "- PERIZINAN TKA SATU PINTU OSS (UU No. 27 Tahun 2026 Bab X & SKB 3 Menteri No. 1 Tahun 2026, berlaku 20 November 2026): Pengurusan izin TKA terintegrasi satu pintu melalui OSS (BKPM) -> pengajuan HPK & pengesahan RPTKA ber-barcode di SIAPkerja (Kemnaker) -> penerbitan Visa Kerja (VITAS) dan Izin Tinggal (ITAS/ITAP) di All Indonesia / e-Visa (Kemenimipas).",
                            "FORMAT ANGKA: JANGAN gunakan simbol $ atau rumus LaTeX seperti \\frac; tulis rumus dengan tanda biasa seperti (5/25) x Rp 6.000.000.",
                            "ATURAN ALUR KONSULTASI:",
                            "1. Jika pengguna HANYA bertanya, curhat, atau meminta hitungan (BELUM meminta dibuatkan surat/perjanjian/somasi/SP), JANGAN membuat surat dan JANGAN memakai tag ===MULAI_SURAT===. Berikan penjelasan hukum dan rincian hitungan yang jelas, lalu di kalimat paling akhir tawarkan: 'Apakah Anda ingin saya buatkan draf surat resminya dalam format Word (.docx)?'",
                            "2. HANYA JIKA pengguna secara eksplisit meminta dibuatkan surat/draf/perjanjian (atau menjawab 'ya/buatkan' atas tawaranmu), tuliskan pengantar singkat lalu apit isi surat bersih di antara ===MULAI_SURAT=== dan ===AKHIR_SURAT=== (berhenti di kalimat penutup; JANGAN tulis tempat/tanggal/tanda tangan).",
                            "DATA RIWAYAT & KUALITAS SURAT: Masukkan angka gaji, masa kerja, dan hitungan Rupiah nyata dari riwayat ke dalam surat. JANGAN mengarang nama PT, email, alamat, tanggal rapat, nomor surat, atau nama karyawan fiktif (seperti PT Sejahtera Abadi atau John Doe); gunakan placeholder kurung siku seperti [Nama Perusahaan], [Alamat Perusahaan], [Nomor Surat], [Tanggal Rapat], dan [Nama Karyawan] jika tidak disebutkan pengguna. JANGAN gunakan tanda bintang Markdown (* atau **) di dalam isi surat, gunakan ejaan baku 'penonaktifan' (bukan 'penonaktifkan'), dan JANGAN cantumkan meterai pada surat pemberitahuan/undangan sepihak.",
                            f"\nRIWAYAT:\n{konteks}\n{teks_pdf}\nPASAL RUJUKAN:\n{pasal_rujukan}\n\nPERMINTAAN:\n{pertanyaan}",
                        ]
                        prompt = "\n".join(baris_prompt)
                        try:
                            try:
                                resp = client.models.generate_content(model="gemini-3.5-flash-lite", contents=[prompt] + konten_kirim)
                            except Exception:
                                time.sleep(2)
                                resp = client.models.generate_content(model="gemini-2.5-flash", contents=[prompt] + konten_kirim)
                            jawaban_teks = resp.text
                            st.markdown(jawaban_teks)
                            st.session_state.riwayat.append({"role": "assistant", "content": jawaban_teks})
                            if "===MULAI_SURAT===" in jawaban_teks:
                                st.session_state.teks_terakhir = jawaban_teks
                        except Exception:
                            st.warning("Server AI sedang sibuk sesaat, silakan kirim ulang beberapa detik lagi.")

    if st.session_state.teks_terakhir:
        st.download_button(
            label="Download Official Word Document (.docx)" if is_en else "Unduh Dokumen Word Resmi (.docx)",
            data=buat_file_word(st.session_state.teks_terakhir, peran, bahasa),
            file_name=f"Official_Letter_{NAMA_WEB}.docx" if is_en else f"Surat_Resmi_{NAMA_WEB}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )

with tab2:
    st.subheader("Comprehensive Severance, Service Pay, Leave & PKWT Calculator" if is_en else "Kalkulator Komprehensif Pesangon, UPMK, Cuti & PKWT")
    st.caption("Unlimited & free — calculate statutory Indonesian labor entitlements and net payout after Final PPh 21 in 1 second." if is_en else "Gratis tanpa batas — hitung estimasi hak normatif dan uang bersih setelah PPh 21 Final dalam 1 detik.")
    k1, k2 = st.columns(2)
    upah = k1.number_input("Total Monthly Wage (Basic Salary + Fixed Allowances in IDR)" if is_en else "Total Upah Bulanan (Gaji Pokok + Tunjangan Tetap dalam Rp)", min_value=0, value=6000000, step=100000)
    sisa_cuti = k2.number_input("Unused Annual Leave (Working Days)" if is_en else "Sisa Cuti Tahunan Belum Diambil (Hari Kerja)", min_value=0, max_value=36, value=0, step=1)
    masa_kerja = st.slider("Years of Service" if is_en else "Masa Kerja (Tahun)", 0.5, 25.0, 5.0, 0.5)
    opsi_kasus = (
        ["Standard Termination / Efficiency to Prevent Loss (1x UP)", "Termination Due to Company Losses (0.5x UP)", "Retirement Termination (1.75x UP)", "Prolonged Illness / Work Accident Disability (2x UP)", "Company Bankruptcy / Force Majeure (0.5x UP)", "Fixed-Term Contract (PKWT) Expiration (Compensation Pay)"]
        if is_en else
        ["PHK Biasa / Efisiensi Mencegah Kerugian (1x UP)", "PHK Efisiensi Perusahaan Merugi (0.5x UP)", "PHK Pensiun (1.75x UP)", "PHK Sakit Berkepanjangan / Cacat Kecelakaan Kerja (2x UP)", "PHK Perusahaan Pailit / Force Majeure (0.5x UP)", "Kontrak PKWT Habis / Putus (Uang Kompensasi)"]
    )
    kasus = st.selectbox("Select Termination Reason / Contract Status:" if is_en else "Pilih Alasan PHK / Status Kontrak:", opsi_kasus)
    if st.button("Calculate Entitlements Now" if is_en else "Hitung Estimasi Hak Sekarang", type="primary"):
        pengali_up = 9 if masa_kerja >= 8 else int(masa_kerja) + 1
        pengali_upmk = next((p for b, p in [(3, 0), (6, 2), (9, 3), (12, 4), (15, 5), (18, 6), (21, 7), (24, 8)] if masa_kerja < b), 10)
        nilai_cuti = (sisa_cuti / 25.0) * upah
        if "PKWT" in kasus:
            nilai_kompensasi = masa_kerja * upah
            total_akhir = nilai_kompensasi + nilai_cuti
            st.success(f"Estimated PKWT payout: **Rp {total_akhir:,.0f}** (compensation Rp {nilai_kompensasi:,.0f} + unused leave Rp {nilai_cuti:,.0f})." if is_en else f"Estimasi hak PKWT diterima: **Rp {total_akhir:,.0f}** (kompensasi Rp {nilai_kompensasi:,.0f} + sisa cuti Rp {nilai_cuti:,.0f}).")
            m1, m2, m3 = st.columns(3)
            m1.metric("PKWT Compensation Pay" if is_en else "Uang Kompensasi PKWT", f"Rp {nilai_kompensasi:,.0f}")
            m2.metric(f"Unused Leave ({sisa_cuti} days)" if is_en else f"Uang Sisa Cuti ({sisa_cuti} hr)", f"Rp {nilai_cuti:,.0f}")
            m3.metric("Total Estimated Payout" if is_en else "Total Estimasi Diterima", f"Rp {total_akhir:,.0f}")
            st.table([
                {"Component" if is_en else "Komponen Hak": "PKWT End-of-Contract Compensation" if is_en else "Uang Kompensasi Berakhirnya PKWT", "Formula" if is_en else "Rumus Dasar": f"{masa_kerja} yrs x Rp {upah:,.0f}" if is_en else f"{masa_kerja} thn x Rp {upah:,.0f}", "Estimated Amount" if is_en else "Estimasi Nominal": f"Rp {nilai_kompensasi:,.0f}"},
                {"Component" if is_en else "Komponen Hak": "Unused Annual Leave Compensation (UPH)" if is_en else "Uang Penggantian Sisa Cuti (UPH)", "Formula" if is_en else "Rumus Dasar": f"({sisa_cuti} / 25) x Rp {upah:,.0f}", "Estimated Amount" if is_en else "Estimasi Nominal": f"Rp {nilai_cuti:,.0f}"},
                {"Component" if is_en else "Komponen Hak": "TOTAL ESTIMATED PKWT PAYOUT" if is_en else "TOTAL ESTIMASI HAK PKWT", "Formula" if is_en else "Rumus Dasar": "Compensation + Unused Leave" if is_en else "Kompensasi + Sisa Cuti", "Estimated Amount" if is_en else "Estimasi Nominal": f"Rp {total_akhir:,.0f}"},
            ])
        else:
            faktor = 0.5 if any(k in kasus for k in ("Merugi", "Pailit", "Losses", "Bankruptcy")) else (1.75 if ("Pensiun" in kasus or "Retirement" in kasus) else (2.0 if ("Sakit" in kasus or "Illness" in kasus) else 1.0))
            nilai_up = faktor * pengali_up * upah
            nilai_upmk = pengali_upmk * upah
            total_bruto = nilai_up + nilai_upmk + nilai_cuti
            pajak_pesangon = max(0, min(total_bruto, 100_000_000) - 50_000_000) * 0.05 + max(0, min(total_bruto, 500_000_000) - 100_000_000) * 0.15 + max(0, total_bruto - 500_000_000) * 0.25
            total_bersih = total_bruto - pajak_pesangon
            st.success(f"Estimated net take-home payout: **Rp {total_bersih:,.0f}** (from Rp {total_bruto:,.0f} gross minus Rp {pajak_pesangon:,.0f} Final PPh 21)." if is_en else f"Estimasi uang bersih masuk rekening: **Rp {total_bersih:,.0f}** (dari total bruto Rp {total_bruto:,.0f} dikurangi PPh 21 Final Rp {pajak_pesangon:,.0f}).")
            m1, m2, m3 = st.columns(3)
            m1.metric("Total Gross Entitlement" if is_en else "Total Hak (Bruto)", f"Rp {total_bruto:,.0f}")
            m2.metric("Final PPh 21 Deduction" if is_en else "Potongan PPh 21 Final", f"Rp {pajak_pesangon:,.0f}")
            m3.metric("Net Payout Received" if is_en else "Uang Bersih Diterima", f"Rp {total_bersih:,.0f}")
            st.table([
                {"Component" if is_en else "Komponen Hak": "Severance Pay (Uang Pesangon / UP)" if is_en else "Uang Pesangon (UP)", "Formula" if is_en else "Rumus Dasar": f"{faktor} x {pengali_up} mos x Rp {upah:,.0f}" if is_en else f"{faktor} x {pengali_up} bln x Rp {upah:,.0f}", "Estimated Amount" if is_en else "Estimasi Nominal": f"Rp {nilai_up:,.0f}"},
                {"Component" if is_en else "Komponen Hak": "Long Service Pay (UPMK)" if is_en else "Uang Penghargaan Masa Kerja (UPMK)", "Formula" if is_en else "Rumus Dasar": f"{pengali_upmk} mos x Rp {upah:,.0f}" if is_en else f"{pengali_upmk} bln x Rp {upah:,.0f}", "Estimated Amount" if is_en else "Estimasi Nominal": f"Rp {nilai_upmk:,.0f}"},
                {"Component" if is_en else "Komponen Hak": "Unused Annual Leave Compensation (UPH)" if is_en else "Uang Penggantian Sisa Cuti (UPH)", "Formula" if is_en else "Rumus Dasar": f"({sisa_cuti} / 25) x Rp {upah:,.0f}", "Estimated Amount" if is_en else "Estimasi Nominal": f"Rp {nilai_cuti:,.0f}"},
                {"Component" if is_en else "Komponen Hak": "Total Gross (Before Tax)" if is_en else "Total Bruto (Sebelum Pajak)", "Formula" if is_en else "Rumus Dasar": "UP + UPMK + Unused Leave" if is_en else "UP + UPMK + Sisa Cuti", "Estimated Amount" if is_en else "Estimasi Nominal": f"Rp {total_bruto:,.0f}"},
                {"Component" if is_en else "Komponen Hak": "Final PPh 21 Tax (GR 68/2009)" if is_en else "Potongan PPh 21 Final (PP 68/2009)", "Formula" if is_en else "Rumus Dasar": "0% / 5% / 15% / 25% (lump-sum)" if is_en else "0% / 5% / 15% / 25% (dibayar sekaligus)", "Estimated Amount" if is_en else "Estimasi Nominal": f"- Rp {pajak_pesangon:,.0f}"},
                {"Component" if is_en else "Komponen Hak": "ESTIMATED NET PAYOUT" if is_en else "ESTIMASI BERSIH MASUK REKENING", "Formula" if is_en else "Rumus Dasar": "Total Gross - Final PPh 21" if is_en else "Total Bruto - PPh 21 Final", "Estimated Amount" if is_en else "Estimasi Nominal": f"Rp {total_bersih:,.0f}"},
            ])
            st.caption("Note: Calculated for lump-sum payouts (or paid within max. 2 calendar years) under GR No. 68/2009. Final salary, THR, and bonuses are taxed separately by HR." if is_en else "Catatan: Dihitung untuk pembayaran sekaligus (atau maks. dalam 2 tahun kalender) sesuai PP No. 68 Tahun 2009. Gaji terakhir, THR, dan bonus dipotong pajak terpisah oleh HRD.")

with tab3:
    link_en = f"[Click Here to Open {NAMA_WEB} Form]({LINK_GOOGLE_FORM})"
    link_id = f"[Klik di Sini untuk Mengisi Formulir {NAMA_WEB}]({LINK_GOOGLE_FORM})"
    if is_en:
        st.markdown(
            "### Feedback, Bug Reports & Advertising Partnerships\n"
            f"- **Feedback, Suggestions & Banner Ad Inquiries:** {link_en}\n"
            f"- **Administration Email:** `{EMAIL_ADMIN}`\n\n---\n\n"
            "### Terms of Service & Privacy Policy\n"
            f"1. **Legal Education & Administrative Assistance:** {NAMA_WEB} is an AI-powered assistant for Indonesian labor law education and initial document drafting, not a substitute for a licensed advocate or Manpower Office (Disnaker) mediator.\n"
            "2. **User Responsibility:** Users must review and complete all personal/company details in generated drafts before official use.\n"
            "3. **Data Privacy Protection (PDP Law):** Uploaded photos and PDFs are processed temporarily in memory and **never stored on our servers**."
        )
    else:
        st.markdown(
            "### Masukan, Lapor Error & Kerja Sama Iklan\n"
            f"- **Formulir Kritik, Saran & Pasang Iklan Banner:** {link_id}\n"
            f"- **Email Administrasi:** `{EMAIL_ADMIN}`\n\n---\n\n"
            "### Syarat, Ketentuan & Kebijakan Privasi\n"
            f"1. **Edukasi & Administrasi Hukum:** {NAMA_WEB} adalah asisten berbasis AI untuk edukasi aturan ketenagakerjaan Indonesia dan penyusunan draf awal surat, bukan pengganti advokat berlisensi maupun mediator Disnaker.\n"
            "2. **Tanggung Jawab Pengguna:** Pengguna wajib memeriksa kembali serta melengkapi data identitas di draf surat sebelum digunakan secara resmi.\n"
            "3. **Perlindungan Privasi (UU PDP):** Seluruh file foto/PDF yang diunggah diproses sementara di memori dan **tidak disimpan di server**."
        )

st.info("⚖️ **Legal Disclaimer:** Information and document drafts on KawalKerja are for educational & administrative assistance based on Indonesian labor regulations, not formal legal advice from a licensed attorney or binding Disnaker/IRC rulings. Always verify all details before official use." if is_en else "⚖️ **Disclaimer Hukum:** Informasi dan draf dokumen di KawalKerja bersifat edukasi & bantuan administrasi berdasarkan regulasi ketenagakerjaan Indonesia, bukan nasihat hukum resmi advokat maupun keputusan mengikat Disnaker/PHI. Selalu periksa kembali data sebelum digunakan.")
st.markdown(IKLAN_BAWAH_HTML, unsafe_allow_html=True)
