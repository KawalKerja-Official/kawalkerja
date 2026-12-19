NAMA_WEB = "KawalKerja"
TAGLINE_WEB = (
    "Teman Diskusi Aturan Kerja, Hitung Pesangon, & Draf Surat Resmi"
)
EMAIL_ADMIN = "kawalkerja.offcial@gmail.com"
LINK_GOOGLE_FORM = "https://forms.gle/ExXfLayPJnMh5bXg8"

BATAS_TANYA_HARIAN = 8
BATAS_GLOBAL_HARIAN = 250
JEDA_ANTAR_TANYA_DETIK = 5
MAKS_KARAKTER_PESAN = 1000

STYLE_IKLAN_HTML = """
<style>
@keyframes geserIklan {
  0%, 30% { transform: translateY(0%); }
  33%, 63% { transform: translateY(-33.33%); }
  66%, 96% { transform: translateY(-66.66%); }
  100% { transform: translateY(0%); }
}
.wadah-iklan { height: 88px; overflow: hidden; background: linear-gradient(90deg, #ecfdf5 0%, #fefce8 100%); border: 1.5px solid #10b981; border-radius: 12px; margin: 10px 0; box-shadow: 0 2px 6px rgba(4, 120, 87, 0.08); }
.daftar-iklan { animation: geserIklan 18s infinite ease-in-out; }
.wadah-iklan:hover .daftar-iklan { animation-play-state: paused; }
.item-iklan {
  height: 88px;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 0 14px;
  font-size: clamp(15px, 3.6vw, 19px);
  font-weight: 700;
  color: #0f172a;
  text-align: center;
  line-height: 1.3;
}
.item-iklan strong {
  background: #047857;
  color: #ffffff;
  padding: 5px 12px;
  border-radius: 999px;
  font-size: clamp(12px, 2.8vw, 14px);
  font-weight: 800;
  letter-spacing: 0.4px;
  margin-right: 8px;
  white-space: nowrap;
}
.item-iklan a {
  display: inline-block;
  background: #d97706;
  color: #ffffff !important;
  padding: 6px 15px;
  border-radius: 999px;
  font-size: clamp(13px, 3.2vw, 16px);
  font-weight: 800;
  text-decoration: none;
  margin-left: 8px;
  white-space: nowrap;
  box-shadow: 0 2px 6px rgba(4, 120, 87, 0.2);
}
</style>
"""

IKLAN_ATAS_HTML = f"""{STYLE_IKLAN_HTML}
<div class="wadah-iklan">
  <div class="daftar-iklan">
    <div class="item-iklan"><div><strong>[PARTNER KOPI]</strong> Kadra Coffee — Teman Ngopi Sambil Cek Aturan Kerja — <a href="https://instagram.com/kadra_coffee" target="_blank" style="color:#047857;font-weight:bold;">Intip @kadra_coffee</a></div></div>
    <div class="item-iklan"><div><strong>[SPONSOR UTAMA 2]</strong> Aplikasi HRIS, Payroll & Absensi Online UMKM — <a href="{LINK_GOOGLE_FORM}" target="_blank" style="color:#047857;font-weight:bold;">Pasang Iklan</a></div></div>
    <div class="item-iklan"><div><strong>[SPONSOR UTAMA 3]</strong> Info Lowongan Kerja & Pelatihan Sertifikasi HRD — <a href="{LINK_GOOGLE_FORM}" target="_blank" style="color:#047857;font-weight:bold;">Pasang Iklan</a></div></div>
  </div>
</div>
"""

IKLAN_BAWAH_HTML = f"""
<div class="wadah-iklan">
  <div class="daftar-iklan">
    <div class="item-iklan"><div><strong>[PARTNER HUKUM]</strong> Butuh Kuasa Hukum Mediasi Disnaker / PHI? — <a href="{LINK_GOOGLE_FORM}" target="_blank" style="color:#047857;font-weight:bold;">Ajukan Partner</a></div></div>
    <div class="item-iklan"><div><strong>[PARTNER HR & REKRUTMEN]</strong> Promosikan Jasa Headhunter & Psikotes di Sini — <a href="{LINK_GOOGLE_FORM}" target="_blank" style="color:#047857;font-weight:bold;">Ajukan Partner</a></div></div>
    <div class="item-iklan"><div><strong>[PARTNER UMKM]</strong> Layanan Pembuatan SOP & Peraturan Perusahaan — <a href="{LINK_GOOGLE_FORM}" target="_blank" style="color:#047857;font-weight:bold;">Ajukan Partner</a></div></div>
  </div>
</div>
"""
