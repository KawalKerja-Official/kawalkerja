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

is_en = bahasa == "English (Expat / PMA)"

if is_en:
    st.caption(
        "Indonesian Labor Law Assistant, Severance Calculator & Official"
        " Letter Drafter — 100% Free (Uploaded files are deleted immediately"
        " after analysis)"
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
                            if "Pekerja" in peran
                            else (
                                "PERAN: PENGUSAHA/HRD (fokus kepatuhan hukum,"
                                " prosedur SP1-SP3 / skorsing / PHK yang sah,"
                                " & mitigasi risiko gugatan PHI)."
                            )
                        )

                        prompt = (
                            "Kamu adalah Konsultan Hukum Ketenagakerjaan"
                            f" Indonesia di {NAMA_WEB}.\n{aturan_bhs}\n"
                            f"{aturan_peran}\nDASAR HUKUM: UU No. 27 Tahun"
                            " 2026 tentang Pelindungan Ketenagakerjaan"
                            " (berlaku 28 Oktober 2026, menindaklanjuti"
                            " Putusan MK No. 168/PUU-XXI/2023 dan mencabut UU"
                            " 13/2003 serta klaster ketenagakerjaan UU"
                            " 6/2023), PP No. 35 Tahun 2021 (masa transisi"
                            " peraturan pelaksana), serta Permenaker No. 7"
                            " Tahun 2026 tentang Alih Daya (gunakan isi pasal"
                            " rujukan dari database dan JANGAN mengarang batas"
                            " minimal Uang Pisah jika tidak diatur PP/PKB).\n"
                            "ATURAN LENGKAP KASUS POPULER & UPDATE 2026:\n"
                            "- PKWT, IJAZAH & ALIH DAYA (UU No. 27 Tahun 2026"
                            " & Permenaker No. 7 Tahun 2026): Kontrak PKWT"
                            " maksimal 2 tahun dan hanya dapat diperpanjang 2"
                            " kali (masing-masing maks. 1 tahun, total maks. 4"
                            " tahun); pemberi kerja dilarang menahan"
                            " ijazah/dokumen pribadi pekerja sebagai jaminan;"
                            " pekerjaan alih daya (outsourcing) dibatasi pada"
                            " kegiatan penunjang dan wajib dicatatkan ke"
                            " Disnaker.\n"
                            "- BPJS & PAKLARING (UU No. 24 Tahun 2011,"
                            " Perpres No. 59 Tahun 2024, PP No. 6 Tahun 2025):"
                            " JHT cair 100% setelah 1 bulan status nonaktif"
                            " (PHK maupun resign); JKP memberi 60% upah"
                            " (plafon upah Rp 5 juta) selama 6 bulan khusus"
                            " korban PHK (bukan resign) dengan masa iur min."
                            " 12 bulan dalam 24 bulan terakhir (jika"
                            " perusahaan menunggak iuran, wajib menalangi"
                            " lebih dulu); plafon upah JP 2026 = Rp"
                            " 11.086.300/bulan; BPJS Kesehatan tetap aktif 6"
                            " bulan pasca-PHK tanpa iuran; perusahaan wajib"
                            " menerbitkan Paklaring & menonaktifkan BPJS saat"
                            " hubungan kerja berakhir.\n"
