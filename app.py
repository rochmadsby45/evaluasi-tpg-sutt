import os
import io
import json
import uuid
import hashlib
from datetime import datetime, timezone, timedelta
import pandas as pd
import streamlit as st
from pydantic import BaseModel, Field
from typing import List, Literal
from google import genai
from google.genai import types
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

# ==========================================
# 1. KONFIGURASI HALAMAN & ZONA WAKTU (WIB)
# ==========================================
st.set_page_config(
    page_title="Report Evaluasi Teknis TPG - SUTT 150 kV",
    page_icon="⚡",
    layout="wide"
)

WIB = timezone(timedelta(hours=7))

def sekarang_wib() -> datetime:
    return datetime.now(WIB)

def format_tanggal_wib(dt: datetime = None) -> str:
    dt = dt or sekarang_wib()
    return dt.strftime("%d-%m-%Y")

def format_jam_wib(dt: datetime = None) -> str:
    dt = dt or sekarang_wib()
    return dt.strftime("%H:%M:%S WIB")

def format_lengkap_wib(dt: datetime = None) -> str:
    dt = dt or sekarang_wib()
    return dt.strftime("%d-%m-%Y %H:%M:%S WIB")

def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()

# ==========================================
# 2. PENYIMPANAN USER & REKAP SESI PENGGUNAAN
# ==========================================
USERS_FILE = "users_db.json"
SESSIONS_FILE = "usage_sessions.json"

def load_json(filepath: str, default_val):
    if os.path.exists(filepath):
        try:
            with open(filepath, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return default_val
    return default_val

def save_json(filepath: str, data):
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)

def buat_sesi_baru(nama: str, username: str, nip: str) -> str:
    sessions = load_json(SESSIONS_FILE, [])
    session_id = str(uuid.uuid4())[:8].upper()
    now = sekarang_wib()
    sessions.append({
        "session_id": session_id,
        "Nama Lengkap": nama,
        "Username": username,
        "NIP": nip,
        "Tanggal": format_tanggal_wib(now),
        "Jam Mulai (Login)": format_jam_wib(now),
        "Jam Selesai": "-",
        "Status Penggunaan": "Sedang Aktif",
        "Dokumen Dievaluasi": "-"
    })
    save_json(SESSIONS_FILE, sessions)
    return session_id

def update_sesi_penggunaan(session_id: str, status_baru: str, dokumen_info: str = None):
    if not session_id:
        return
    sessions = load_json(SESSIONS_FILE, [])
    now = sekarang_wib()
    for s in sessions:
        if s.get("session_id") == session_id:
            s["Jam Selesai"] = format_jam_wib(now)
            s["Status Penggunaan"] = status_baru
            if dokumen_info:
                if s["Dokumen Dievaluasi"] == "-":
                    s["Dokumen Dievaluasi"] = dokumen_info
                elif dokumen_info not in s["Dokumen Dievaluasi"]:
                    s["Dokumen Dievaluasi"] += f"; {dokumen_info}"
            break
    save_json(SESSIONS_FILE, sessions)

# ==========================================
# 3. HALAMAN AUTENTIKASI (LOGIN & SIGN UP)
# ==========================================
def halaman_autentikasi():
    if "logged_in" not in st.session_state:
        st.session_state["logged_in"] = False
        st.session_state["session_id"] = ""
        st.session_state["username"] = ""
        st.session_state["user_nip"] = ""
        st.session_state["user_nama"] = ""
        st.session_state["login_time"] = ""

    if not st.session_state["logged_in"]:
        st.markdown("## ⚡ Portal Evaluasi Teknis TPG (SUTT 150 kV)")
        st.markdown("Silakan **Login** menggunakan Username, NIP, dan Password Anda, atau pilih tab **Sign Up (Daftar Baru)**.")

        col_kiri, col_tengah, col_kanan = st.columns([1, 1.8, 1])
        with col_tengah:
            tab_login, tab_signup = st.tabs(["🔑 Login (Masuk)", "📝 Sign Up (Daftar Akun Baru)"])

            # --- TAB LOGIN ---
            with tab_login:
                with st.form("form_login"):
                    login_user = st.text_input("Username", placeholder="Masukkan username Anda").strip().lower()
                    login_nip = st.text_input("NIP Pegawai", placeholder="Masukkan NIP Anda").strip().upper()
                    login_pass = st.text_input("Password", type="password", placeholder="Masukkan password")
                    btn_login = st.form_submit_button("Masuk ke Dashboard", type="primary", use_container_width=True)

                    if btn_login:
                        users_db = load_json(USERS_FILE, {})
                        if (
                            login_user in users_db
                            and users_db[login_user]["nip"].upper() == login_nip
                            and users_db[login_user]["password"] == hash_password(login_pass)
                        ):
                            nama_user = users_db[login_user]["nama"]
                            sess_id = buat_sesi_baru(nama_user, login_user, login_nip)

                            st.session_state["logged_in"] = True
                            st.session_state["session_id"] = sess_id
                            st.session_state["username"] = login_user
                            st.session_state["user_nip"] = login_nip
                            st.session_state["user_nama"] = nama_user
                            st.session_state["login_time"] = format_lengkap_wib()
                            st.rerun()
                        else:
                            st.error("❌ Kombinasi Username, NIP, atau Password tidak sesuai. Pastikan Anda sudah Sign Up.")

            # --- TAB SIGN UP ---
            with tab_signup:
                with st.form("form_signup"):
                    reg_nama = st.text_input("Nama Lengkap Pegawai", placeholder="Contoh: Rochmad Yunus Bachtiar").strip()
                    c_u1, c_u2 = st.columns(2)
                    with c_u1:
                        reg_user = st.text_input("Buat Username", placeholder="Contoh: rochmad").strip().lower()
                    with c_u2:
                        reg_nip = st.text_input("NIP Pegawai", placeholder="Contoh: 88123456ZY").strip().upper()

                    reg_pass = st.text_input("Buat Password", type="password", placeholder="Minimal 6 karakter")
                    reg_pass2 = st.text_input("Konfirmasi Password", type="password", placeholder="Ulangi password")
                    reg_kode = st.text_input("Kode Undangan Tim (Invite Code)", type="password", placeholder="Masukkan kode akses tim")
                    btn_signup = st.form_submit_button("Daftar Akun Sekarang", type="primary", use_container_width=True)

                    if btn_signup:
                        kode_benar = st.secrets.get("KODE_UNDANGAN_TIM", "PLN2026")
                        users_db = load_json(USERS_FILE, {})

                        if not reg_nama or not reg_user or not reg_nip or not reg_pass:
                            st.warning("⚠️ Nama Lengkap, Username, NIP, dan Password wajib diisi semua.")
                        elif reg_kode != kode_benar:
                            st.error("❌ Kode Undangan Tim salah. Hubungi admin untuk mendapatkan kode akses tim.")
                        elif len(reg_pass) < 6:
                            st.warning("⚠️ Password minimal 6 karakter.")
                        elif reg_pass != reg_pass2:
                            st.error("❌ Konfirmasi password tidak cocok.")
                        elif reg_user in users_db:
                            st.error("❌ Username sudah digunakan. Silakan pilih username lain.")
                        elif any(u["nip"].upper() == reg_nip for u in users_db.values()):
                            st.error("❌ NIP tersebut sudah terdaftar pada akun lain. Silakan langsung Login.")
                        else:
                            users_db[reg_user] = {
                                "nama": reg_nama,
                                "nip": reg_nip,
                                "password": hash_password(reg_pass),
                                "created_at": format_lengkap_wib()
                            }
                            save_json(USERS_FILE, users_db)
                            st.success(f"✅ Akun **{reg_user}** (NIP: `{reg_nip}`) berhasil dibuat! Silakan pindah ke tab **Login**.")
        st.stop()

# Jalankan pengecekan login sebelum memuat fitur utama
halaman_autentikasi()

# ==========================================
# 4. INISIALISASI GEMINI CLIENT
# ==========================================
api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
if not api_key:
    st.error("⚠️ GEMINI_API_KEY belum diatur di Streamlit Secrets!")
    st.stop()

client = genai.Client(api_key=api_key)

# ==========================================
# 5. SKEMA OUTPUT TERSTRUKTUR (PYDANTIC)
# ==========================================
class DaftarPabrikanItem(BaseModel):
    kode_tpg: str = Field(description="Nomor TPG terkait, misal: TPG IV-3-2, TPG IV-4-5")
    kategori_material: str = Field(description="Nama material/peralatan utama atau aksesoris, misal: HTLS Conductor, Suspension Clamps, Joint Box")
    nama_pabrikan: str = Field(description="Nama pabrikan (Manufacturer) yang ditulis penyedia, atau 'TIDAK DICANTUMKAN' jika kosong")
    negara_asal: str = Field(description="Negara asal barang/pabrikan (Country of Origin / Country of Manufacturer) dari TPG/datasheet, atau 'TIDAK DICANTUMKAN'")
    kategori_asal_barang: Literal["LOKAL", "OECD", "NON-OECD", "TIDAK DIKETAHUI"] = Field(
        description=(
            "Klasifikasi asal barang: "
            "- 'LOKAL': Jika barang/pabrikan berasal dari Indonesia. "
            "- 'OECD': Jika barang berasal dari luar Indonesia dan termasuk 38 negara anggota OECD (Amerika Serikat/USA, Australia, Austria, Belanda, Belgia, "
            "Ceko, Chile, Denmark, Estonia, Finlandia, Hungaria, Inggris/UK, Irlandia, Islandia, Israel, Italia, Jepang, Jerman, Kanada, Kolombia, "
            "Korea Selatan, Kosta Rika, Latvia, Lituania, Luksemburg, Meksiko, Norwegia, Polandia, Portugal, Prancis, Selandia Baru, Slovakia, Slovenia, "
            "Spanyol, Swedia, Swiss, Turki, Yunani). "
            "- 'NON-OECD': Jika barang berasal dari luar Indonesia dan bukan anggota OECD (misal: Tiongkok/China, India, Taiwan, Malaysia, Thailand, Vietnam, UEA, Arab Saudi, Brasil, Rusia, dll.). "
            "- 'TIDAK DIKETAHUI': Jika negara asal tidak tercantum di dokumen."
        )
    )
    status_dukungan_pabrikan: str = Field(description="Status Manufacturer's Signature / Surat Dukungan / Brosur terlampir")

class ItemEvaluasiTPG(BaseModel):
    kode_tpg: str = Field(description="Nomor TPG, misal: TPG IV-3-2, TPG IV-4-5, atau 'Umum'")
    nama_peralatan: str = Field(description="Nama peralatan utama TPG, misal: HTLS Conductor, OPGW 75")
    no_item: str = Field(description="Nomor baris item pada tabel TPG, misal: 1, 3, 1.5, 2.11")
    deskripsi_parameter: str = Field(description="Deskripsi spesifikasi teknis (gabungkan parent & sub-item jika bertingkat)")
    satuan: str = Field(description="Unit/satuan parameter, misal: mm, kN, °C, Amp, atau '-'")
    persyaratan_required: str = Field(description="Nilai atau syarat pada kolom REQUIRED")
    penawaran_proposed: str = Field(description="Nilai yang diisi penyedia pada kolom PROPOSED AND GUARANTEE (tulis 'KOSONG' jika tidak diisi)")
    status_evaluasi: Literal["SESUAI", "TIDAK SESUAI", "PERLU KLARIFIKASI", "TIDAK LENGKAP"] = Field(
        description=(
            "SESUAI: Memenuhi nilai/batas teknis (<=, >=, toleransi, standar sesuai, atau item N/A). "
            "TIDAK SESUAI: Di luar batas toleransi atau standar berbeda dengan persyaratan. "
            "PERLU KLARIFIKASI: Syarat 'To be mentioned' sudah diisi tetapi perlu verifikasi datasheet/perhitungan/sertifikat. "
            "TIDAK LENGKAP: Kolom penawaran kosong atau lampiran wajib (calculation/certificate) belum dilampirkan."
        )
    )
    keterangan: str = Field(description="Penjelasan teknis detail mengapa SESUAI / TIDAK SESUAI / PERLU KLARIFIKASI / TIDAK LENGKAP")

class HasilEvaluasiTPG(BaseModel):
    nama_proyek: str = Field(description="Judul proyek pengadaan")
    nama_penyedia: str = Field(description="Nama perusahaan penyedia/peserta tender (Bidder)")
    kelengkapan_tanda_tangan: str = Field(description="Status keberadaan Bidder's Signature & Manufacturer's Signature")
    kesimpulan_umum: str = Field(description="Ringkasan singkat kelayakan teknis penyedia secara keseluruhan")
    daftar_pabrikan: List[DaftarPabrikanItem] = Field(
        description="Daftar lengkap seluruh nama pabrikan (Manufacturer), negara asal, dan kategori LOKAL/OECD/NON-OECD untuk setiap material/komponen pada TPG"
    )
    daftar_item: List[ItemEvaluasiTPG]

# ==========================================
# 6. FUNGSI KONVERSI FILE KE PART GEMINI
# ==========================================
def siapkan_dokumen(uploaded_file, label_dokumen: str):
    file_bytes = uploaded_file.read()
    filename = uploaded_file.name.lower()

    if filename.endswith(".pdf"):
        return [
            f"--- DOKUMEN {label_dokumen} ({uploaded_file.name}) ---",
            types.Part.from_bytes(data=file_bytes, mime_type="application/pdf")
        ]
    elif filename.endswith((".xlsx", ".xls")):
        excel_data = pd.read_excel(io.BytesIO(file_bytes), sheet_name=None)
        teks_excel = [f"--- DOKUMEN {label_dokumen} ({uploaded_file.name}) ---"]
        for sheet_name, df in excel_data.items():
            teks_excel.append(f"\n[Sheet: {sheet_name}]\n" + df.to_csv(index=False))
        return ["\n".join(teks_excel)]
    else:
        return [f"--- DOKUMEN {label_dokumen} ---\n" + file_bytes.decode("utf-8", errors="ignore")]

# ==========================================
# 7. FUNGSI STYLING TABEL DI LAYAR & EXCEL
# ==========================================
def warna_baris_status(row):
    status = row["Status"]
    if status == "SESUAI":
        return ["background-color: #e8f5e9; color: #1b5e20"] * len(row)
    elif status == "TIDAK SESUAI":
        return ["background-color: #ffebee; color: #b71c1c; font-weight: bold"] * len(row)
    elif status == "PERLU KLARIFIKASI":
        return ["background-color: #fff8e1; color: #e65100"] * len(row)
    elif status == "TIDAK LENGKAP":
        return ["background-color: #fce4ec; color: #880e4f"] * len(row)
    return [""] * len(row)

def warna_baris_asal(row):
    kategori = row["Kategori Asal Barang"]
    if kategori == "LOKAL":
        return ["background-color: #e8f5e9; color: #1b5e20; font-weight: bold"] * len(row)
    elif kategori == "OECD":
        return ["background-color: #e3f2fd; color: #0d47a1; font-weight: bold"] * len(row)
    elif kategori == "NON-OECD":
        return ["background-color: #f3e5f5; color: #4a148c"] * len(row)
    elif kategori == "TIDAK DIKETAHUI":
        return ["background-color: #fff8e1; color: #e65100"] * len(row)
    return [""] * len(row)

def warna_baris_sesi(row):
    status = row["Status Penggunaan"]
    if "Selesai" in status:
        return ["background-color: #e8f5e9; color: #1b5e20"] * len(row)
    elif "Aktif" in status:
        return ["background-color: #e3f2fd; color: #0d47a1"] * len(row)
    return [""] * len(row)

def export_ke_excel_terformat(hasil: HasilEvaluasiTPG, evaluator_nama: str, evaluator_user: str, evaluator_nip: str, waktu_eval: str) -> bytes:
    output = io.BytesIO()

    df_detail = pd.DataFrame([item.model_dump() for item in hasil.daftar_item])
    df_detail.columns = [
        "Kode TPG", "Nama Peralatan", "No.", "Deskripsi Parameter",
        "Unit", "Persyaratan (Required)", "Penawaran Penyedia (Proposed)",
        "Status Evaluasi", "Keterangan"
    ]

    if hasil.daftar_pabrikan:
        df_pabrikan = pd.DataFrame([p.model_dump() for p in hasil.daftar_pabrikan])
        df_pabrikan.columns = [
            "Kode TPG", "Material / Komponen", "Nama Pabrikan (Manufacturer)",
            "Negara Asal Barang", "Kategori (LOKAL / OECD / NON-OECD)", "Status Tanda Tangan / Dukungan Pabrikan"
        ]
    else:
        df_pabrikan = pd.DataFrame(columns=[
            "Kode TPG", "Material / Komponen", "Nama Pabrikan (Manufacturer)",
            "Negara Asal Barang", "Kategori (LOKAL / OECD / NON-OECD)", "Status Tanda Tangan / Dukungan Pabrikan"
        ])

    df_ringkasan = (
        df_detail.groupby(["Kode TPG", "Nama Peralatan", "Status Evaluasi"])
        .size()
        .unstack(fill_value=0)
        .reset_index()
    )

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        info_df = pd.DataFrame({
            "Informasi Evaluasi": [
                "Nama Paket Pengadaan",
                "Nama Penyedia (Bidder)",
                "Dievaluasi Oleh (Nama Lengkap)",
                "Username & NIP Evaluator",
                "Waktu Evaluasi",
                "Kelengkapan Tanda Tangan TPG",
                "Total Parameter Dievaluasi",
                "Kesimpulan Umum Evaluasi"
            ],
            "Keterangan": [
                hasil.nama_proyek,
                hasil.nama_penyedia,
                evaluator_nama,
                f"{evaluator_user} / NIP: {evaluator_nip}",
                waktu_eval,
                hasil.kelengkapan_tanda_tangan,
                len(df_detail),
                hasil.kesimpulan_umum
            ]
        })
        info_df.to_excel(writer, sheet_name="Ringkasan Report", index=False, startrow=0)
        df_ringkasan.to_excel(writer, sheet_name="Ringkasan Report", index=False, startrow=11)

        df_pabrikan.to_excel(writer, sheet_name="Daftar Pabrikan & Asal Barang", index=False)
        df_detail.to_excel(writer, sheet_name="Detail Evaluasi TPG", index=False)

        wb = writer.book
        header_fill = PatternFill(start_color="0D47A1", end_color="0D47A1", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        thin_border = Border(
            left=Side(style="thin", color="CCCCCC"),
            right=Side(style="thin", color="CCCCCC"),
            top=Side(style="thin", color="CCCCCC"),
            bottom=Side(style="thin", color="CCCCCC")
        )

        fill_sesuai = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
        fill_tidak_sesuai = PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid")
        fill_klarifikasi = PatternFill(start_color="FFF8E1", end_color="FFF8E1", fill_type="solid")
        fill_tidak_lengkap = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")
        fill_oecd = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid")
        fill_non_oecd = PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid")

        ws_pabrikan = wb["Daftar Pabrikan & Asal Barang"]
        for cell in ws_pabrikan[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in ws_pabrikan.iter_rows(min_row=2, max_row=ws_pabrikan.max_row):
            kategori_val = str(row[4].value).upper()
            row_fill = None
            if kategori_val == "LOKAL":
                row_fill = fill_sesuai
            elif kategori_val == "OECD":
                row_fill = fill_oecd
            elif kategori_val == "NON-OECD":
                row_fill = fill_non_oecd
            elif kategori_val == "TIDAK DIKETAHUI":
                row_fill = fill_klarifikasi

            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                if row_fill:
                    cell.fill = row_fill
        for col_letter, width in {"A": 18, "B": 35, "C": 35, "D": 22, "E": 25, "F": 40}.items():
            ws_pabrikan.column_dimensions[col_letter].width = width

        ws_detail = wb["Detail Evaluasi TPG"]
        for cell in ws_detail[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for row in ws_detail.iter_rows(min_row=2, max_row=ws_detail.max_row):
            status_val = row[7].value
            row_fill = None
            if status_val == "SESUAI":
                row_fill = fill_sesuai
            elif status_val == "TIDAK SESUAI":
                row_fill = fill_tidak_sesuai
            elif status_val == "PERLU KLARIFIKASI":
                row_fill = fill_klarifikasi
            elif status_val == "TIDAK LENGKAP":
                row_fill = fill_tidak_lengkap

            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                if row_fill:
                    cell.fill = row_fill

        lebar_kolom = {"A": 15, "B": 25, "C": 8, "D": 40, "E": 12, "F": 28, "G": 28, "H": 20, "I": 45}
        for col_letter, width in lebar_kolom.items():
            ws_detail.column_dimensions[col_letter].width = width

        ws_ringkas = wb["Ringkasan Report"]
        ws_ringkas.column_dimensions["A"].width = 35
        ws_ringkas.column_dimensions["B"].width = 65
        for cell in ws_ringkas[1]:
            cell.fill = header_fill
            cell.font = header_font

    return output.getvalue()

# ==========================================
# 8. SIDEBAR PROFIL PEGAWAI & DAFTAR USER
# ==========================================
with st.sidebar:
    st.markdown("### 👤 Profil Evaluator Aktif")
    st.success(
        f"**Nama:** {st.session_state['user_nama']}\n\n"
        f"**Username:** `{st.session_state['username']}`\n\n"
        f"**NIP:** `{st.session_state['user_nip']}`\n\n"
        f"**Masuk:** {st.session_state['login_time']}"
    )
    if st.button("✅ Selesai & Logout", type="primary", use_container_width=True):
        update_sesi_penggunaan(st.session_state["session_id"], "Selesai (Logout)")
        st.session_state["logged_in"] = False
        st.session_state.pop("hasil_tpg", None)
        st.rerun()

    st.divider()
    with st.expander("👥 Daftar Pegawai Teregistrasi"):
        users_db = load_json(USERS_FILE, {})
        if users_db:
            df_users = pd.DataFrame([
                {
                    "Nama Lengkap": v["nama"],
                    "Username": k,
                    "NIP": v["nip"],
                    "Tgl Daftar": v.get("created_at", "-")
                }
                for k, v in users_db.items()
            ])
            st.dataframe(df_users, use_container_width=True, hide_index=True)

# ==========================================
# 9. ANTARMUKA UTAMA (EVALUASI + REKAP PENGGUNA)
# ==========================================
st.title("⚡ Report Evaluasi Teknis TPG (Persyaratan vs Penyedia)")

menu_evaluasi, menu_history = st.tabs([
    "📋 Evaluasi Dokumen TPG",
    "🕒 Daftar & History Pengguna App"
])

with menu_history:
    st.subheader("📋 Daftar User yang Telah Menggunakan Aplikasi (Teregistrasi)")
    st.markdown(
        "Tabel berikut mencatat setiap sesi penggunaan aplikasi: **Nama Lengkap, Username, NIP, Tanggal, Jam Mulai, "
        "Jam Selesai**, serta **Dokumen Penyedia** yang telah selesai dievaluasi."
    )

    sessions_data = load_json(SESSIONS_FILE, [])
    if sessions_data:
        df_sessions = pd.DataFrame(sessions_data[::-1])  # Urutkan terbaru di atas
        kolom_tampil = [
            "Tanggal", "Nama Lengkap", "Username", "NIP",
            "Jam Mulai (Login)", "Jam Selesai", "Status Penggunaan", "Dokumen Dievaluasi"
        ]
        df_sessions = df_sessions[[c for c in kolom_tampil if c in df_sessions.columns]]

        s1, s2, s3 = st.columns(3)
        s1.metric("Total Sesi Penggunaan", f"{len(df_sessions)} sesi")
        s2.metric("✅ Selesai Evaluasi / Logout", f"{len(df_sessions[df_sessions['Status Penggunaan'].str.contains('Selesai')])} sesi")
        s3.metric("👥 Pegawai Terdaftar", f"{len(load_json(USERS_FILE, {}))} orang")

        styled_sessions = df_sessions.style.apply(warna_baris_sesi, axis=1)
        st.dataframe(styled_sessions, use_container_width=True, hide_index=True, height=400)

        csv_sessions = df_sessions.to_csv(index=False).encode("utf-8")
        st.download_button(
            label="📥 Download Daftar Rekap Pengguna App (.csv)",
            data=csv_sessions,
            file_name=f"Rekap_Pengguna_App_TPG_{format_tanggal_wib()}.csv",
            mime="text/csv"
        )
    else:
        st.info("Belum ada riwayat penggunaan aplikasi yang tercatat.")

with menu_evaluasi:
    st.markdown(
        "Bandingkan **Dokumen Persyaratan TPG (Baseline)** dengan **Dokumen Penawaran Penyedia** untuk menghasilkan "
        "laporan kepatuhan (**SESUAI / TIDAK SESUAI**), daftar pabrikan & asal barang (**LOKAL / OECD / NON-OECD**), serta keterangan teknis."
    )

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("1️⃣ Dokumen Persyaratan (Baseline TPG)")
        file_baseline = st.file_uploader(
            "Upload TPG Standar / RKS (PDF atau Excel)",
            type=["pdf", "xlsx", "xls"],
            key="baseline"
        )
        filter_tpg = st.text_input(
            "Filter Bab/Nomor TPG tertentu (Opsional)",
            placeholder="Kosongkan untuk semua TPG, atau isi misal: TPG IV-3-2"
        )

    with col2:
        st.subheader("2️⃣ Dokumen Penawaran Penyedia")
        files_vendor = st.file_uploader(
            "Upload TPG Terisi + Datasheet / Perhitungan / Sertifikat (Bisa multi-file)",
            type=["pdf", "xlsx", "xls"],
            accept_multiple_files=True,
            key="vendor"
        )

    st.divider()

    if st.button("🔍 Proses & Buat Report Evaluasi TPG", type="primary", use_container_width=True):
        if not file_baseline or not files_vendor:
            st.warning("⚠️ Harap unggah Dokumen Persyaratan (Baseline TPG) dan minimal 1 Dokumen Penyedia terlebih dahulu.")
            st.stop()

        with st.spinner("Sedang menganalisis dokumen TPG, mendata pabrikan & asal barang (Lokal/OECD/Non-OECD), serta menyusun laporan..."):
            try:
                contents = []
                contents.extend(siapkan_dokumen(file_baseline, "BASELINE PERSYARATAN TPG"))

                for idx, f_vendor in enumerate(files_vendor, start=1):
                    contents.extend(siapkan_dokumen(f_vendor, f"PENAWARAN PENYEDIA #{idx}"))

                instruksi_filter = f"Fokus evaluasi HANYA pada bagian: {filter_tpg}." if filter_tpg.strip() else "Evaluasi seluruh nomor TPG yang terdapat pada dokumen."

                prompt = f"""
                Anda adalah Senior Electrical Transmission & Substation Engineer PLN yang melakukan Evaluasi Teknis Pengadaan (Bid Evaluation).
                Bandingkan seluruh parameter teknis pada DOKUMEN BASELINE PERSYARATAN TPG dengan DOKUMEN PENAWARAN PENYEDIA dalam Bahasa Indonesia yang formal dan jelas.

                Tugas Utama:
                1. {instruksi_filter}
                2. EKSTRAKSI DAFTAR PABRIKAN & ASAL BARANG LOKAL / OECD / NON-OECD (daftar_pabrikan):
                   - Kumpulkan semua item/sub-bagian yang menanyakan 'Manufacturer', 'Manufacturer's name', 'Manufacture of fiber optic core', 'Country of manufacturer', 'Country of origin', atau pabrikan komponen/aksesoris (misal: Conductor, Core, Optical Fiber, Joint Box, ODF, Rack, Subduct, Suspension Clamps, Armour Rod, Tension Clamps, Vibration Dampers, Insulator, Arcing Devices, Tower, dll.).
                   - Catat Kode TPG, Nama Material/Komponen secara spesifik, Nama Pabrikan yang ditawarkan penyedia (jika kosong tulis 'TIDAK DICANTUMKAN'), dan Negara Asal (cek baik di tabel TPG maupun kop/alamat datasheet/brosur pabrikan).
                   - Klasifikasikan kategori_asal_barang dengan aturan ketat berikut:
                     * "LOKAL": Khusus jika negara asal barang/pabrikan adalah Indonesia (produk dalam negeri). Jangan masukkan Indonesia ke dalam NON-OECD.
                     * "OECD": Jika negara asal di luar Indonesia dan termasuk 38 negara anggota OECD (Amerika Serikat/USA, Australia, Austria, Belanda, Belgia, Ceko, Chile, Denmark, Estonia, Finlandia, Hungaria, Inggris/UK, Irlandia, Islandia, Israel, Italia, Jepang, Jerman, Kanada, Kolombia, Korea Selatan, Kosta Rika, Latvia, Lituania, Luksemburg, Meksiko, Norwegia, Polandia, Portugal, Prancis, Selandia Baru, Slovakia, Slovenia, Spanyol, Swedia, Swiss, Turki, Yunani).
                     * "NON-OECD": Jika negara asal di luar Indonesia dan bukan anggota OECD (misal: Tiongkok/China, India, Taiwan, Malaysia, Thailand, Vietnam, UEA, Arab Saudi, Brasil, Rusia, dll.).
                     * "TIDAK DIKETAHUI": Jika negara asal tidak tercantum sama sekali di dokumen.
                3. EVALUASI SETIAP BARIS PARAMETER (daftar_item):
                   - Periksa setiap baris parameter (NO, DESCRIPTION, UNIT, REQUIRED vs PROPOSED AND GUARANTEE).
                   - Tentukan status evaluasi ke dalam 4 kategori tepat berikut:
                     * "SESUAI": Nilai memenuhi syarat eksak atau berada dalam batas toleransi (misal: Required '≤ 22.5' diisi '22.4'; Required '≥ 1200' diisi '1250'; atau item bertanda 'N/A').
                     * "TIDAK SESUAI": Nilai di luar batas toleransi, standar/material berbeda dari yang dipersyaratkan.
                     * "PERLU KLARIFIKASI": Kolom Required berisi 'To be mentioned' atau 'Required' dan penyedia sudah mengisinya, namun membutuhkan klarifikasi atau pencocokan dengan brosur/perhitungan teknis.
                     * "TIDAK LENGKAP": Kolom penawaran penyedia dibiarkan kosong/strip, atau lampiran wajib ('calculation shall be attached', 'reference shall be attached', 'Test certificate Required') tidak ditemukan di dokumen penyedia.
                   - Pada kolom 'keterangan', tuliskan alasan teknis secara ringkas dan jelas.
                """
                contents.append(prompt)

                response = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=contents,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=HasilEvaluasiTPG,
                        temperature=0.1,
                    ),
                )

                hasil = HasilEvaluasiTPG.model_validate_json(response.text)
                waktu_eval = format_lengkap_wib()

                st.session_state["hasil_tpg"] = hasil
                st.session_state["waktu_eval"] = waktu_eval

                # Otomatis tandai sesi sebagai Selesai Evaluasi beserta jam selesai & nama vendor
                update_sesi_penggunaan(
                    st.session_state["session_id"],
                    "Selesai Evaluasi",
                    dokumen_info=hasil.nama_penyedia
                )

            except Exception as e:
                st.error(f"Terjadi kesalahan saat memproses dokumen: {e}")

    # ==========================================
    # 10. TAMPILAN REPORT & DOWNLOAD EXCEL
    # ==========================================
    if "hasil_tpg" in st.session_state:
        hasil: HasilEvaluasiTPG = st.session_state["hasil_tpg"]
        waktu_eval = st.session_state.get("waktu_eval", format_lengkap_wib())
        evaluator_nama = st.session_state["user_nama"]
        evaluator_user = st.session_state["username"]
        evaluator_nip = st.session_state["user_nip"]

        df = pd.DataFrame([item.model_dump() for item in hasil.daftar_item])
        df.columns = [
            "Kode TPG", "Peralatan", "No", "Deskripsi Parameter",
            "Unit", "Persyaratan (Required)", "Penawaran (Proposed)",
            "Status", "Keterangan"
        ]

        st.markdown("---")
        st.subheader("📋 LAPORAN HASIL EVALUASI TEKNIS (TPG)")

        with st.container(border=True):
            c1, c2 = st.columns([2, 1])
            with c1:
                st.markdown(f"**Paket Pengadaan:** {hasil.nama_proyek}")
                st.markdown(f"**Penyedia (Bidder):** {hasil.nama_penyedia}")
                st.markdown(f"**Evaluator:** {evaluator_nama} (`{evaluator_user}` | NIP: `{evaluator_nip}`)")
            with c2:
                st.markdown(f"**Waktu Evaluasi:** {waktu_eval}")
                st.markdown(f"**Tanda Tangan TPG:** {hasil.kelengkapan_tanda_tangan}")
            st.markdown(f"**Kesimpulan Umum:** {hasil.kesimpulan_umum}")

        total = len(df)
        jml_sesuai = len(df[df["Status"] == "SESUAI"])
        jml_tidak_sesuai = len(df[df["Status"] == "TIDAK SESUAI"])
        jml_klarifikasi = len(df[df["Status"] == "PERLU KLARIFIKASI"])
        jml_tidak_lengkap = len(df[df["Status"] == "TIDAK LENGKAP"])

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Total Item", f"{total}")
        m2.metric("✅ SESUAI", f"{jml_sesuai}", f"{(jml_sesuai/total*100):.1f}%" if total else "0%")
        m3.metric("❌ TIDAK SESUAI", f"{jml_tidak_sesuai}")
        m4.metric("🟡 PERLU KLARIFIKASI", f"{jml_klarifikasi}")
        m5.metric("⚪ TIDAK LENGKAP", f"{jml_tidak_lengkap}")

        st.markdown("### 🏭 Daftar Pabrikan & Asal Barang (LOKAL / OECD / NON-OECD)")
        if hasil.daftar_pabrikan:
            df_pabrikan_ui = pd.DataFrame([p.model_dump() for p in hasil.daftar_pabrikan])
            df_pabrikan_ui.columns = [
                "Kode TPG", "Material / Komponen", "Nama Pabrikan (Manufacturer)",
                "Negara Asal Barang", "Kategori Asal Barang", "Status Dukungan / Tanda Tangan Pabrikan"
            ]

            jml_lokal = len(df_pabrikan_ui[df_pabrikan_ui["Kategori Asal Barang"] == "LOKAL"])
            jml_oecd = len(df_pabrikan_ui[df_pabrikan_ui["Kategori Asal Barang"] == "OECD"])
           jml_non_oecd = len(df_pabrikan_ui[df_pabrikan_ui["Kategori Asal Barang"] == "NON-OECD"])
        jml_unknown_origin = len(df_pabrikan_ui[df_pabrikan_ui["Kategori Asal Barang"] == "TIDAK DIKETAHUI"])

        o1, o2, o3, o4 = st.columns(4)
        o1.metric("🇮🇩 Barang LOKAL", f"{jml_lokal} item")
        o2.metric("🌐 Impor OECD", f"{jml_oecd} item")
        o3.metric("🌏 Impor NON-OECD", f"{jml_non_oecd} item")
        o4.metric("❓ Belum Tercantum", f"{jml_unknown_origin} item")

        styled_pabrikan = df_pabrikan_ui.style.apply(warna_baris_asal, axis=1)
        st.dataframe(styled_pabrikan, use_container_width=True, hide_index=True)
    else:
        st.info("Tidak ditemukan data pabrikan pada bagian TPG yang dievaluasi.")

    st.markdown("### 📊 Detail Perbandingan Spesifikasi Teknis")
    tab_semua, tab_deviasi, tab_rekap = st.tabs([
        "📑 Tabel Evaluasi Lengkap",
        f"🚨 Daftar Tidak Sesuai & Klarifikasi ({jml_tidak_sesuai + jml_klarifikasi + jml_tidak_lengkap})",
        "📈 Rekapitulasi per Nomor TPG"
    ])

    with tab_semua:
        filter_status = st.multiselect(
            "Tampilkan Status:",
            options=["SESUAI", "TIDAK SESUAI", "PERLU KLARIFIKASI", "TIDAK LENGKAP"],
            default=["SESUAI", "TIDAK SESUAI", "PERLU KLARIFIKASI", "TIDAK LENGKAP"],
            key="filter_semua"
        )
        df_filtered = df[df["Status"].isin(filter_status)]
        styled_df = df_filtered.style.apply(warna_baris_status, axis=1)
        st.dataframe(styled_df, use_container_width=True, hide_index=True, height=550)

    with tab_deviasi:
        df_deviasi = df[df["Status"] != "SESUAI"]
        if df_deviasi.empty:
            st.success("🎉 Seluruh parameter dinyatakan SESUAI. Tidak ada deviasi atau item yang kurang.")
        else:
            st.warning("Daftar item berikut memerlukan perhatian, berita acara klarifikasi, atau pengguguran teknis:")
            styled_deviasi = df_deviasi.style.apply(warna_baris_status, axis=1)
            st.dataframe(styled_deviasi, use_container_width=True, hide_index=True, height=500)

    with tab_rekap:
        rekap_df = (
            df.groupby(["Kode TPG", "Peralatan", "Status"])
            .size()
            .unstack(fill_value=0)
            .reset_index()
        )
        st.dataframe(rekap_df, use_container_width=True, hide_index=True)

    st.markdown("")
    excel_bytes = export_ke_excel_terformat(hasil, evaluator_nama, evaluator_user, evaluator_nip, waktu_eval)
    st.download_button(
        label="📥 Download Report Evaluasi TPG & Daftar Pabrikan (.xlsx)",
        data=excel_bytes,
        file_name=f"Report_Evaluasi_TPG_{hasil.nama_penyedia.replace(' ', '_')}_{evaluator_nip}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True
    )
