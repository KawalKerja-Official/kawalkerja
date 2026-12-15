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
st.caption(
    f"{TAGLINE_WEB} — Gratis 100% (File unggahan langsung dihapus setelah"
    " dianalisis)"
)

if "riwayat" not in st.session_state:
  st.session_state.riwayat = []
if "teks_terakhir" not in st.session_state:
  st.session_state.teks_terakhir = ""
if "jumlah_tanya" not in st.session_state:
  st.session_state.jumlah_tanya = 0

tab1, tab2, tab3 = st.tabs([
    "1. Konsultasi & Pembuat Surat (.docx)",
    "2. Kalkulator Pro Pesangon, Cuti & PKWT",
    "3. Kritik, Saran, Iklan & Ketentuan",
])

with tab1:
  col1, col2 = st.columns(2)
  peran = col1.radio(
      "Pilih Peran / Role:",
      ["Saya Pekerja / Buruh", "Saya Pengusaha / HRD"],
      horizontal=True,
  )
  bahasa = col2.radio(
      "Pilih Bahasa / Language:",
      ["Bahasa Indonesia", "English (Expat / PMA)", "Bilingual (ID & EN)"],
      horizontal=True,
  )
  lampiran = st.file_uploader(
      "Lampirkan Foto Kontrak/Slip Gaji atau PDF (Opsional, langsung dihapus"
      " setelah dibaca):",
      type=["png", "jpg", "jpeg", "pdf"],
  )
    
  wadah_chat = st.container()
  with wadah_chat:
    for msg in st.session_state.riwayat:
      with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

  pertanyaan = st.chat_input(
      "Ketik pertanyaan aturan kerja atau minta buatkan draf surat..."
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
          f"Pesan terlalu panjang (maksimal {MAKS_KARAKTER_PESAN} karakter)."
      )
    elif sisa_jeda > 0:
      st.warning(
          f"Mohon tunggu {int(sisa_jeda) + 1} detik sebelum mengirim pertanyaan"
          " berikutnya."
      )
    elif (
        st.session_state.jumlah_tanya >= BATAS_TANYA_HARIAN
        or rem_server["total_hari_ini"] >= BATAS_GLOBAL_HARIAN
    ):
      st.warning(
          "Kuota chat AI gratis saat ini sedang penuh atau batas sesi tercapai."
          " Silakan gunakan Tab Kalkulator Pro gratis tanpa batas."
      )
    else:
      rem_server["waktu_terakhir"] = time.time()
      rem_server["total_hari_ini"] += 1
      st.session_state.jumlah_tanya += 1
      st.session_state.riwayat.append({"role": "user", "content": pertanyaan})
      with wadah_chat:
        with st.chat_message("user"):
          st.markdown(pertanyaan)

        with st.chat_message("assistant"):
          with st.spinner("Menganalisis pasal hukum ketenagakerjaan..."):
            konteks = "\n".join([
                f"{m['role']}: {m['content']}"
                for m in st.session_state.riwayat[-6:]
            ])
            konten_kirim = []
            teks_pdf = ""
            if lampiran:
              if lampiran.name.lower().endswith(".pdf"):
                reader = PdfReader(lampiran)
                teks_pdf = "\n".join(
                    [p.extract_text() or "" for p in reader.pages[:5]]
                )[:4000]
              else:
                konten_kirim.append(Image.open(lampiran))

            hasil = koleksi_final.query(
                query_texts=[f"{konteks[-300:]} {pertanyaan} {teks_pdf[:300]}"],
                n_results=12,
            )
            pasal_rujukan = "\n\n---\n\n".join(sum(hasil["documents"], []))

            aturan_bhs = (
                "Write the ENTIRE response and formal letter in pure Legal"
                " English ONLY without Indonesian words. Do NOT translate 'Di"
                " Tempat' as 'Present' in the recipient address."
                if "English" in bahasa
                else (
                    "Write in BILINGUAL format (Indonesian followed by"
                    " English)."
                    if "Bilingual" in bahasa
                    else (
                        "Gunakan Bahasa Indonesia hukum yang baku, formal, dan"
                        " bebas salah ketik."
                    )
                )
            )
            aturan_peran = (
                "PERAN: PEKERJA/BURUH (lindungi hak pekerja; bahas"
                " perbandingan PKWT vs PKWTT HANYA jika kasus pengguna memang"
                " terkait kontrak PKWT, jangan masukkan ke surat jika pengguna"
                " sudah karyawan tetap/PKWTT)."
                if "Pekerja" in peran
                else (
                    "PERAN: PENGUSAHA/HRD (fokus kepatuhan hukum, prosedur"
                    " SP1-SP3 / skorsing / PHK yang sah, & mitigasi risiko"
                    " gugatan PHI)."
                )
            )

            prompt = (
                "Kamu adalah Konsultan Hukum Ketenagakerjaan Indonesia di"
                f" {NAMA_WEB}.\n{aturan_bhs}\n{aturan_peran}\nDASAR HUKUM: UU"
                " No. 27 Tahun 2026 tentang Pelindungan Ketenagakerjaan"
                " (berlaku 28 Oktober 2026, menindaklanjuti Putusan MK No."
                " 168/PUU-XXI/2023 dan mencabut UU 13/2003 serta klaster"
                " ketenagakerjaan UU 6/2023), PP No. 35 Tahun 2021 (masa"
                " transisi peraturan pelaksana), serta Permenaker No. 7 Tahun"
                " 2026 tentang Alih Daya (gunakan isi pasal rujukan dari"
                " database dan JANGAN mengarang batas minimal Uang Pisah jika"
                " tidak diatur PP/PKB).\nATURAN LENGKAP KASUS POPULER & UPDATE"
                " 2026:\n- PKWT, IJAZAH & ALIH DAYA (UU No. 27 Tahun 2026 &"
                " Permenaker No. 7 Tahun 2026): Kontrak PKWT maksimal 2 tahun"
                " dan hanya dapat diperpanjang 2 kali (masing-masing maks. 1"
                " tahun, total maks. 4 tahun); pemberi kerja dilarang menahan"
                " ijazah/dokumen pribadi pekerja sebagai jaminan; pekerjaan"
                " alih daya (outsourcing) dibatasi pada kegiatan penunjang"
                " dan wajib dicatatkan ke Disnaker.\n- BPJS & PAKLARING (UU"
                " No. 24 Tahun 2011, Perpres No. 59 Tahun 2024, PP No. 6 Tahun"
                " 2025): JHT cair 100% setelah 1 bulan status nonaktif (PHK"
                " maupun resign); JKP memberi 60% upah (plafon upah Rp 5 juta)"
                " selama 6 bulan khusus korban PHK (bukan resign) dengan masa"
                " iur min. 12 bulan dalam 24 bulan terakhir (jika perusahaan"
                " menunggak iuran, wajib menalangi lebih dulu); plafon upah JP"
                " 2026 = Rp 11.086.300/bulan; BPJS Kesehatan tetap aktif 6"
                " bulan pasca-PHK tanpa iuran; perusahaan wajib menerbitkan"
                " Paklaring & menonaktifkan BPJS saat hubungan kerja"
                " berakhir.\n- PAJAK JHT & PESANGON (PP No. 68 Tahun 2009):"
                " Pencairan JHT sekaligus dikenai PPh 21 Final 0% s.d. Rp 50"
                " juta dan 5% di atas Rp 50 juta. Gabungan Uang Pesangon,"
                " UPMK, dan UPH yang dibayar sekaligus dikenai PPh 21 Final"
                " berlapis: 0% (s.d. Rp 50 juta), 5% (>Rp 50 juta s.d. Rp 100"
                " juta), 15% (>Rp 100 juta s.d. Rp 500 juta), dan 25% (>Rp 500"
                " juta); pembayaran melewati tahun kedua kalender dikenai"
                " tarif Pasal 17 UU PPh.\n- THR KEAGAMAAN (Permenaker No. 6"
                " Tahun 2016): Masa kerja >= 12 bulan = 1 bulan upah; masa"
                " kerja 1 s.d. < 12 bulan = (masa kerja / 12) x 1 bulan upah;"
                " wajib dibayar H-7. Pekerja PKWTT yang di-PHK dalam 30 hari"
                " sebelum hari raya tetap berhak atas THR (kecuali resign"
                " atau PKWT berakhir sebelum hari raya).\n- LEMBUR & UPAH"
                " MINIMUM (UU No. 27 Tahun 2026 & PP No. 35 Tahun 2021):"
                " Maksimal lembur 4 jam/hari & 18 jam/minggu; upah sejam ="
                " 1/173 x upah sebulan; lembur hari kerja = 1,5x (jam ke-1) &"
                " 2x (jam berikutnya). Pengusaha wajib menyusun Struktur &"
                " Skala Upah dan dilarang membayar di bawah UMP/UMK.\n- CUTI"
                " MELAHIRKAN & PERLINDUNGAN (UU No. 4 Tahun 2024 KIA & UU No."
                " 27 Tahun 2026): Cuti melahirkan minimal 3 bulan (dapat"
                " hingga 6 bulan jika ada surat dokter dengan kondisi khusus),"
                " upah dibayar penuh bulan ke-1 s.d. ke-4 dan 75% pada bulan"
                " ke-5 & ke-6; pengusaha dilarang mem-PHK pekerja karena"
                " hamil/melahirkan.\n"
                "- BSU 2026 (Permenaker No. 18 Tahun 2026): Bantuan Subsidi"
                " Upah sebesar Rp 600.000 sekaligus untuk WNI aktif BPJS"
                " Ketenagakerjaan kategori Penerima Upah (PU) s.d. Agustus"
                " 2026, bukan ASN/TNI/Polri, tidak menerima bansos lain"
                " (seperti PKH), dengan batas upah maks. Rp 3,5 juta atau"
                " sesuai UMP/UMK daerah bila di atas Rp 3,5 juta. Penetapan"
                " dan pencairan bertahap dilakukan otomatis oleh Kemnaker"
                " (bukan wewenang/pilihan HRD perusahaan).\n"
                "- PERIZINAN TKA SATU PINTU OSS (UU No. 27 Tahun 2026 Bab X"
                " & SKB 3 Menteri No. 1 Tahun 2026, berlaku 20 November 2026):"
                " Pengurusan izin TKA terintegrasi satu pintu melalui OSS"
                " (BKPM) -> pengajuan HPK & pengesahan RPTKA ber-barcode di"
                " SIAPkerja (Kemnaker) -> penerbitan Visa Kerja (VITAS) dan"
                " Izin Tinggal (ITAS/ITAP) di All Indonesia / e-Visa"
                " (Kemenimipas).\n"
                "FORMAT ANGKA: JANGAN gunakan simbol $ atau"
                " rumus LaTeX seperti \\frac; tulis rumus dengan tanda biasa"
                " seperti (5/25) x Rp 6.000.000.\nATURAN ALUR KONSULTASI:\n1."
                " Jika pengguna HANYA bertanya, curhat, atau meminta hitungan"
                " (BELUM meminta dibuatkan surat/perjanjian/somasi/SP), JANGAN"
                " membuat surat dan JANGAN memakai tag ===MULAI_SURAT===."
                " Berikan penjelasan hukum dan rincian hitungan yang jelas,"
                " lalu di kalimat paling akhir tawarkan: 'Apakah Anda ingin"
                " saya buatkan draf surat resminya dalam format Word"
                " (.docx)?'\n2. HANYA JIKA pengguna secara eksplisit meminta"
                " dibuatkan surat/draf/perjanjian (atau menjawab 'ya/buatkan'"
                " atas tawaranmu), tuliskan pengantar singkat lalu apit isi"
                " surat bersih di antara ===MULAI_SURAT=== dan"
                " ===AKHIR_SURAT=== (berhenti di kalimat penutup; JANGAN"
                " tulis tempat/tanggal/tanda tangan).\nDATA RIWAYAT: Masukkan"
                " angka gaji, masa kerja, dan hitungan Rupiah nyata dari"
                " riwayat ke dalam surat!\n\nRIWAYAT:\n"
                f"{konteks}\n{teks_pdf}\nPASAL"
                f" RUJUKAN:\n{pasal_rujukan}\n\nPERMINTAAN:\n{pertanyaan}"
            )
            resp = client.models.generate_content(
                model="gemini-3.5-flash-lite", contents=[prompt] + konten_kirim
            )
            jawaban_teks = resp.text
            st.markdown(jawaban_teks)
            st.session_state.riwayat.append(
                {"role": "assistant", "content": jawaban_teks}
            )
            if "===MULAI_SURAT===" in jawaban_teks:
              st.session_state.teks_terakhir = jawaban_teks

  if st.session_state.teks_terakhir:
    st.download_button(
        label="Unduh Dokumen Word Resmi (.docx)",
        data=buat_file_word(st.session_state.teks_terakhir, peran, bahasa),
        file_name=f"Surat_Resmi_{NAMA_WEB}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )

with tab2:
  st.subheader("Kalkulator Komprehensif Pesangon, UPMK, Cuti & PKWT")
  st.caption(
      "Gratis tanpa batas — hitung estimasi hak normatif dalam 1 detik untuk"
      " bahan perundingan."
  )

  k1, k2 = st.columns(2)
  upah = k1.number_input(
      "Total Upah Bulanan (Gaji Pokok + Tunjangan Tetap dalam Rp)",
      min_value=0,
      value=6000000,
      step=100000,
  )
  sisa_cuti = k2.number_input(
      "Sisa Cuti Tahunan Belum Diambil (Hari Kerja)",
      min_value=0,
      max_value=36,
      value=0,
      step=1,
  )

  masa_kerja = st.slider("Masa Kerja (Tahun)", 0.5, 25.0, 5.0, 0.5)
  kasus = st.selectbox(
      "Pilih Alasan PHK / Status Kontrak:",
      [
          "PHK Biasa / Efisiensi Mencegah Kerugian (1x UP)",
          "PHK Efisiensi Perusahaan Merugi (0.5x UP)",
          "PHK Pensiun (1.75x UP)",
          "PHK Sakit Berkepanjangan / Cacat Kecelakaan Kerja (2x UP)",
          "PHK Perusahaan Pailit / Force Majeure (0.5x UP)",
          "Kontrak PKWT Habis / Putus (Uang Kompensasi)",
      ],
  )

  if st.button("Hitung Estimasi Hak Sekarang", type="primary"):
    pengali_up = 9 if masa_kerja >= 8 else int(masa_kerja) + 1
    pengali_upmk = (
        0
        if masa_kerja < 3
        else (
            2
            if masa_kerja < 6
            else (
                3
                if masa_kerja < 9
                else (
                    4
                    if masa_kerja < 12
                    else (
                        5
                        if masa_kerja < 15
                        else (
                            6
                            if masa_kerja < 18
                            else (
                                7
                                if masa_kerja < 21
                                else (8 if masa_kerja < 24 else 10)
                            )
                        )
                    )
                )
            )
        )
    )
    nilai_cuti = (sisa_cuti / 25.0) * upah

    if "Kontrak PKWT" in kasus:
      nilai_kompensasi = masa_kerja * upah
      total_akhir = nilai_kompensasi + nilai_cuti
      m1, m2, m3 = st.columns(3)
      m1.metric("Uang Kompensasi PKWT", f"Rp {nilai_kompensasi:,.0f}")
      m2.metric(f"Uang Sisa Cuti ({sisa_cuti} hr)", f"Rp {nilai_cuti:,.0f}")
      m3.metric("Total Estimasi Diterima", f"Rp {total_akhir:,.0f}")
      st.table([
          {
              "Komponen Hak": "Uang Kompensasi Berakhirnya PKWT",
              "Rumus Dasar": f"{masa_kerja} thn × Rp {upah:,.0f}",
              "Estimasi Nominal": f"Rp {nilai_kompensasi:,.0f}",
          },
          {
              "Komponen Hak": "Uang Penggantian Sisa Cuti (UPH)",
              "Rumus Dasar": f"({sisa_cuti} / 25) × Rp {upah:,.0f}",
              "Estimasi Nominal": f"Rp {nilai_cuti:,.0f}",
          },
          {
              "Komponen Hak": "TOTAL ESTIMASI HAK PKWT",
              "Rumus Dasar": "Kompensasi + Sisa Cuti",
              "Estimasi Nominal": f"Rp {total_akhir:,.0f}",
          },
      ])
    else:
      faktor = (
          0.5
          if ("Merugi" in kasus or "Pailit" in kasus)
          else (
              1.75
              if "Pensiun" in kasus
              else (2.0 if "Sakit" in kasus else 1.0)
          )
      )
      nilai_up = faktor * pengali_up * upah
      nilai_upmk = pengali_upmk * upah
      total_akhir = nilai_up + nilai_upmk + nilai_cuti

      m1, m2, m3 = st.columns(3)
      m1.metric(f"Uang Pesangon ({faktor}x)", f"Rp {nilai_up:,.0f}")
      m2.metric(f"UPMK ({pengali_upmk} bln)", f"Rp {nilai_upmk:,.0f}")
      m3.metric("Total Estimasi + Cuti", f"Rp {total_akhir:,.0f}")

      st.table([
          {
              "Komponen Hak": "Uang Pesangon (UP)",
              "Rumus Dasar": f"{faktor} × {pengali_up} bln × Rp {upah:,.0f}",
              "Estimasi Nominal": f"Rp {nilai_up:,.0f}",
          },
          {
              "Komponen Hak": "Uang Penghargaan Masa Kerja (UPMK)",
              "Rumus Dasar": f"{pengali_upmk} bln × Rp {upah:,.0f}",
              "Estimasi Nominal": f"Rp {nilai_upmk:,.0f}",
          },
          {
              "Komponen Hak": "Uang Penggantian Sisa Cuti (UPH)",
              "Rumus Dasar": f"({sisa_cuti} / 25) × Rp {upah:,.0f}",
              "Estimasi Nominal": f"Rp {nilai_cuti:,.0f}",
          },
          {
              "Komponen Hak": "GRAND TOTAL ESTIMASI DITERIMA",
              "Rumus Dasar": "UP + UPMK + Sisa Cuti",
              "Estimasi Nominal": f"Rp {total_akhir:,.0f}",
          },
      ])

with tab3:
  st.markdown(f"""
### Masukan, Lapor Error & Kerja Sama Iklan
- **Formulir Kritik, Saran & Pasang Iklan Banner:** [Klik di Sini untuk Mengisi Formulir {NAMA_WEB}]({LINK_GOOGLE_FORM})
- **Email Administrasi:** `{EMAIL_ADMIN}`
---
### Syarat, Ketentuan & Kebijakan Privasi
1. **Edukasi & Administrasi Hukum:** {NAMA_WEB} adalah asisten berbasis AI untuk edukasi aturan ketenagakerjaan Indonesia dan penyusunan draf awal surat, bukan pengganti advokat berlisensi maupun mediator Disnaker.
2. **Tanggung Jawab Pengguna:** Pengguna wajib memeriksa kembali serta melengkapi data identitas di draf surat sebelum digunakan secara resmi.
3. **Perlindungan Privasi (UU PDP):** Seluruh file foto/PDF yang diunggah diproses sementara di memori dan **tidak disimpan di server**.
""")

st.info(
    "⚖️ **Disclaimer Hukum:** Informasi dan draf dokumen di KawalKerja"
    " bersifat edukasi & bantuan administrasi berdasarkan regulasi"
    " ketenagakerjaan Indonesia, bukan nasihat hukum resmi advokat maupun"
    " keputusan mengikat Disnaker/PHI. Selalu periksa kembali data sebelum"
    " digunakan."
)
st.markdown(IKLAN_BAWAH_HTML, unsafe_allow_html=True)
