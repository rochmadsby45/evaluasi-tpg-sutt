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
# 1. KONFIGURASI HALAMAN & WAKTU (WIB)
# ==========================================
st.set_page_config(page_title="Report Evaluasi Teknis TPG - SUTT 150 kV", page_icon="⚡", layout="wide")
WIB = timezone(timedelta(hours=7))

def sekarang_wib() -> datetime:
    return datetime.now(WIB)

def tgl_wib(dt: datetime = None) -> str:
    return (dt or sekarang_wib()).strftime("%d-%m-%Y")

def jam_wib(dt: datetime = None) -> str:
    return (dt or sekarang_wib()).strftime("%H:%M:%S WIB")

def waktu_wib(dt: datetime = None) -> str:
    return (dt or sekarang_wib()).strftime("%d-%m-%Y %H:%M:%S WIB")

def hash_pw(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()

# ==========================================
# 2. PENYIMPANAN USER & HISTORY PENGGUNAAN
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

def buat_sesi_baru(nama: str, username: str, nip: str, status_awal: str = "Sedang Aktif") -> str:
    sessions = load_json(SESSIONS_FILE, [])
    session_id = str(uuid.uuid4())[:8].upper()
    now = sekarang_wib()
    sessions.append({
        "session_id": session_id,
        "Tanggal": tgl_wib(now),
        "Nama Lengkap": nama,
        "Username": username,
        "NIP": nip,
        "Jam Mulai (Login)": jam_wib(now),
        "Jam Selesai": jam_wib(now) if "Reset" in status_awal else "-",
        "Status Penggunaan": status_awal,
        "Dokumen Dievaluasi": "-"
    })
    save_json(SESSIONS_FILE, sessions)
    return session_id

def update_sesi(session_id: str, status_baru: str, dokumen_info: str = None):
    if not session_id:
        return
    sessions = load_json(SESSIONS_FILE, [])
    now = sekarang_wib()
    for s in sessions:
        if s.get("session_id") == session_id:
            s["Jam Selesai"] = jam_wib(now)
            s["Status Penggunaan"] = status_baru
            if dokumen_info:
                if s["Dokumen Dievaluasi"] == "-":
                    s["Dokumen Dievaluasi"] = dokumen_info
                elif dokumen_info not in s["Dokumen Dievaluasi"]:
                    s["Dokumen Dievaluasi"] += f"; {dokumen_info}"
            break
    save_json(SESSIONS_FILE, sessions)

# ==========================================
# 3. HALAMAN AUTENTIKASI (LOGIN, SIGN UP, LUPA PASSWORD)
# ==========================================
def cek_autentikasi():
    if "logged_in" not in st.session_state:
        st.session_state.update({
            "logged_in": False, "session_id": "", "username": "",
            "user_nip": "", "user_nama": "", "login_time": ""
        })

    if not st.session_state["logged_in"]:
        st.markdown("## ⚡ Portal Evaluasi Teknis TPG (SUTT 150 kV)")
        st.markdown("Silakan **Login**, daftar akun baru pada **Sign Up**, atau atur ulang sandi di **Lupa Password**.")

        _, col_tengah, _ = st.columns([1, 2, 1])
        with col_tengah:
            tab_login, tab_signup, tab_reset = st.tabs([
                "🔑 Login (Masuk)",
                "📝 Sign Up (Daftar)",
                "🔄 Lupa Password"
            ])

            # --- TAB LOGIN ---
            with tab_login:
                with st.form("form_login"):
                    login_user = st.text_input("Username", placeholder="Masukkan username").strip().lower()
                    login_nip = st.text_input("NIP Pegawai", placeholder="Masukkan NIP").strip().upper()
                    login_pass = st.text_input("Password", type="password", placeholder="Masukkan password")
                    if st.form_submit_button("Masuk ke Dashboard", type="primary", use_container_width=True):
                        users_db = load_json(USERS_FILE, {})
                        if (
                            login_user in users_db
                            and users_db[login_user]["nip"].upper() == login_nip
                            and users_db[login_user]["password"] == hash_pw(login_pass)
                        ):
                            nama_user = users_db[login_user]["nama"]
                            sess_id = buat_sesi_baru(nama_user, login_user, login_nip)
                            st.session_state.update({
                                "logged_in": True, "session_id": sess_id,
                                "username": login_user, "user_nip": login_nip,
                                "user_nama": nama_user, "login_time": waktu_wib()
                            })
                            st.rerun()
                        else:
                            st.error("❌ Kombinasi Username, NIP, atau Password tidak sesuai.")

            # --- TAB SIGN UP ---
            with tab_signup:
                with st.form("form_signup"):
                    reg_nama = st.text_input("Nama Lengkap Pegawai", placeholder="Contoh: Rochmad Yunus Bachtiar").strip()
                    c1, c2 = st.columns(2)
                    reg_user = c1.text_input("Buat Username", placeholder="Contoh: rochmad").strip().lower()
                    reg_nip = c2.text_input("NIP Pegawai", placeholder="Contoh: 88123456ZY").strip().upper()
                    reg_pass = st.text_input("Buat Password", type="password", placeholder="Minimal 6 karakter")
                    reg_pass2 = st.text_input("Konfirmasi Password", type="password", placeholder="Ulangi password")
                    reg_kode = st.text_input("Kode Undangan Tim", type="password", placeholder="Masukkan kode tim (PLN2026)")

                    if st.form_submit_button("Daftar Akun Sekarang", type="primary", use_container_width=True):
                        kode_benar = st.secrets.get("KODE_UNDANGAN_TIM", "PLN2026")
                        users_db = load_json(USERS_FILE, {})
                        if not reg_nama or not reg_user or not reg_nip or not reg_pass:
                            st.warning("⚠️ Semua kolom wajib diisi.")
                        elif reg_kode != kode_benar:
                            st.error("❌ Kode Undangan Tim salah.")
                        elif len(reg_pass) < 6:
                            st.warning("⚠️ Password minimal 6 karakter.")
                        elif reg_pass != reg_pass2:
                            st.error("❌ Konfirmasi password tidak cocok.")
                        elif reg_user in users_db:
                            st.error("❌ Username sudah digunakan.")
                        elif any(u["nip"].upper() == reg_nip for u in users_db.values()):
                            st.error("❌ NIP sudah terdaftar pada akun lain.")
                        else:
                            users_db[reg_user] = {
                                "nama": reg_nama, "nip": reg_nip,
                                "password": hash_pw(reg_pass), "created_at": waktu_wib()
                            }
                            save_json(USERS_FILE, users_db)
                            st.success(f"✅ Akun **{reg_user}** (NIP: `{reg_nip}`) berhasil dibuat! Silakan pindah ke tab **Login**.")

            # --- TAB LUPA PASSWORD ---
            with tab_reset:
                st.caption("Verifikasi Username, NIP terdaftar, dan Kode Undangan Tim untuk membuat password baru.")
                with st.form("form_reset_pw"):
                    rst_user = st.text_input("Username Terdaftar", placeholder="Masukkan username Anda").strip().lower()
                    rst_nip = st.text_input("NIP Pegawai Terdaftar", placeholder="Masukkan NIP Anda").strip().upper()
                    rst_kode = st.text_input("Kode Undangan Tim", type="password", placeholder="Masukkan kode tim (PLN2026)")
                    rst_pass = st.text_input("Password Baru", type="password", placeholder="Minimal 6 karakter")
                    rst_pass2 = st.text_input("Konfirmasi Password Baru", type="password", placeholder="Ulangi password baru")

                    if st.form_submit_button("Simpan Password Baru", type="primary", use_container_width=True):
                        kode_benar = st.secrets.get("KODE_UNDANGAN_TIM", "PLN2026")
                        users_db = load_json(USERS_FILE, {})

                        if not rst_user or not rst_nip or not rst_kode or not rst_pass:
                            st.warning("⚠️ Semua kolom wajib diisi.")
                        elif rst_kode != kode_benar:
                            st.error("❌ Kode Undangan Tim salah.")
                        elif rst_user not in users_db or users_db[rst_user]["nip"].upper() != rst_nip:
                            st.error("❌ Username atau NIP tidak ditemukan / tidak cocok.")
                        elif len(rst_pass) < 6:
                            st.warning("⚠️ Password baru minimal 6 karakter.")
                        elif rst_pass != rst_pass2:
                            st.error("❌ Konfirmasi password baru tidak cocok.")
                        else:
                            users_db[rst_user]["password"] = hash_pw(rst_pass)
                            save_json(USERS_FILE, users_db)
                            buat_sesi_baru(users_db[rst_user]["nama"], rst_user, rst_nip, status_awal="Selesai (Reset Password)")
                            st.success(f"✅ Password untuk **{rst_user}** berhasil diperbarui! Silakan masuk melalui tab **Login**.")
        st.stop()

cek_autentikasi()

# ==========================================
# 4. GEMINI CLIENT & SKEMA DATA
# ==========================================
api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
if not api_key:
    st.error("⚠️ GEMINI_API_KEY belum diatur di Streamlit Secrets!")
    st.stop()

client = genai.Client(api_key=api_key)

class DaftarPabrikanItem(BaseModel):
    kode_tpg: str = Field(description="Nomor TPG terkait, misal: TPG IV-3-2")
    kategori_material: str = Field(description="Nama material/peralatan utama atau aksesoris")
    nama_pabrikan: str = Field(description="Nama pabrikan (Manufacturer), atau 'TIDAK DICANTUMKAN'")
    negara_asal: str = Field(description="Negara asal barang/pabrikan, atau 'TIDAK DICANTUMKAN'")
    kategori_asal_barang: Literal["LOKAL", "OECD", "NON-OECD", "TIDAK DIKETAHUI"] = Field(
        description="LOKAL jika Indonesia; OECD jika impor 38 negara anggota OECD; NON-OECD jika impor non-OECD; TIDAK DIKETAHUI jika kosong"
    )
    status_dukungan_pabrikan: str = Field(description="Status Manufacturer's Signature / Surat Dukungan / Brosur")

class ItemEvaluasiTPG(BaseModel):
    kode_tpg: str
    nama_peralatan: str
    no_item: str
    deskripsi_parameter: str
    satuan: str
    persyaratan_required: str
    penawaran_proposed: str
    status_evaluasi: Literal["SESUAI", "TIDAK SESUAI", "PERLU KLARIFIKASI", "TIDAK LENGKAP"]
    keterangan: str

class HasilEvaluasiTPG(BaseModel):
    nama_proyek: str
    nama_penyedia: str
    kelengkapan_tanda_tangan: str
    kesimpulan_umum: str
    daftar_pabrikan: List[DaftarPabrikanItem]
    daftar_item: List[ItemEvaluasiTPG]

# ==========================================
# 5. HELPER DOKUMEN, STYLING & EXPORT EXCEL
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
        teks = [f"--- DOKUMEN {label_dokumen} ({uploaded_file.name}) ---"]
        for s_name, df in excel_data.items():
            teks.append(f"\n[Sheet: {s_name}]\n" + df.to_csv(index=False))
        return ["\n".join(teks)]
    return [f"--- DOKUMEN {label_dokumen} ---\n" + file_bytes.decode("utf-8", errors="ignore")]

def warna_status(row):
    m = {
        "SESUAI": "background-color: #e8f5e9; color: #1b5e20",
        "TIDAK SESUAI": "background-color: #ffebee; color: #b71c1c; font-weight: bold",
        "PERLU KLARIFIKASI": "background-color: #fff8e1; color: #e65100",
        "TIDAK LENGKAP": "background-color: #fce4ec; color: #880e4f"
    }
    return [m.get(row["Status"], "")] * len(row)

def warna_asal(row):
    m = {
        "LOKAL": "background-color: #e8f5e9; color: #1b5e20; font-weight: bold",
        "OECD": "background-color: #e3f2fd; color: #0d47a1; font-weight: bold",
        "NON-OECD": "background-color: #f3e5f5; color: #4a148c",
        "TIDAK DIKETAHUI": "background-color: #fff8e1; color: #e65100"
    }
    return [m.get(row["Kategori Asal Barang"], "")] * len(row)

def warna_sesi(row):
    st_val = str(row["Status Penggunaan"])
    if "Selesai" in st_val:
        return ["background-color: #e8f5e9; color: #1b5e20"] * len(row)
    if "Aktif" in st_val:
        return ["background-color: #e3f2fd; color: #0d47a1"] * len(row)
    return [""] * len(row)

def export_excel(hasil: HasilEvaluasiTPG, ev_nama: str, ev_user: str, ev_nip: str, waktu_ev: str) -> bytes:
    output = io.BytesIO()
    df_detail = pd.DataFrame([i.model_dump() for i in hasil.daftar_item])
    df_detail.columns = [
        "Kode TPG", "Nama Peralatan", "No.", "Deskripsi Parameter", "Unit",
        "Persyaratan (Required)", "Penawaran Penyedia (Proposed)", "Status Evaluasi", "Keterangan"
    ]

    cols_pab = [
        "Kode TPG", "Material / Komponen", "Nama Pabrikan (Manufacturer)",
        "Negara Asal Barang", "Kategori (LOKAL / OECD / NON-OECD)", "Status Tanda Tangan / Dukungan Pabrikan"
    ]
    if hasil.daftar_pabrikan:
        df_pab = pd.DataFrame([p.model_dump() for p in hasil.daftar_pabrikan])
        df_pab.columns = cols_pab
    else:
        df_pab = pd.DataFrame(columns=cols_pab)

    df_ringkas = df_detail.groupby(["Kode TPG", "Nama Peralatan", "Status Evaluasi"]).size().unstack(fill_value=0).reset_index()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        info_df = pd.DataFrame({
            "Informasi Evaluasi": [
                "Nama Paket Pengadaan", "Nama Penyedia (Bidder)", "Dievaluasi Oleh",
                "Username & NIP Evaluator", "Waktu Evaluasi", "Kelengkapan Tanda Tangan TPG",
                "Total Parameter", "Kesimpulan Umum"
            ],
            "Keterangan": [
                hasil.nama_proyek, hasil.nama_penyedia, ev_nama,
                f"{ev_user} / NIP: {ev_nip}", waktu_ev, hasil.kelengkapan_tanda_tangan,
                len(df_detail), hasil.kesimpulan_umum
            ]
        })
        info_df.to_excel(writer, sheet_name="Ringkasan Report", index=False, startrow=0)
        df_ringkas.to_excel(writer, sheet_name="Ringkasan Report", index=False, startrow=11)
        df_pab.to_excel(writer, sheet_name="Daftar Pabrikan & Asal Barang", index=False)
        df_detail.to_excel(writer, sheet_name="Detail Evaluasi TPG", index=False)

        wb = writer.book
        h_fill = PatternFill(start_color="0D47A1", end_color="0D47A1", fill_type="solid")
        h_font = Font(color="FFFFFF", bold=True)
        border = Border(
            left=Side(style="thin", color="CCCCCC"), right=Side(style="thin", color="CCCCCC"),
            top=Side(style="thin", color="CCCCCC"), bottom=Side(style="thin", color="CCCCCC")
        )
        fills = {
            "SESUAI": PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid"),
            "LOKAL": PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid"),
            "TIDAK SESUAI": PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid"),
            "PERLU KLARIFIKASI": PatternFill(start_color="FFF8E1", end_color="FFF8E1", fill_type="solid"),
            "TIDAK DIKETAHUI": PatternFill(start_color="FFF8E1", end_color="FFF8E1", fill_type="solid"),
            "TIDAK LENGKAP": PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid"),
            "OECD": PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid"),
            "NON-OECD": PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid"),
        }

        for sheet_name, col_idx, widths in [
            ("Daftar Pabrikan & Asal Barang", 4, {"A": 18, "B": 35, "C": 35, "D": 22, "E": 25, "F": 40}),
            ("Detail Evaluasi TPG", 7, {"A": 15, "B": 25, "C": 8, "D": 40, "E": 12, "F": 28, "G": 28, "H": 20, "I": 45})
        ]:
            ws = wb[sheet_name]
            for cell in ws[1]:
                cell.fill, cell.font = h_fill, h_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                rf = fills.get(str(row[col_idx].value).upper())
                for cell in row:
                    cell.border = border
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    if rf:
                        cell.fill = rf
            for col_l, w in widths.items():
                ws.column_dimensions[col_l].width = w

        ws_r = wb["Ringkasan Report"]
        ws_r.column_dimensions["A"].width, ws_r.column_dimensions["B"].width = 35, 65
        for cell in ws_r[1]:
            cell.fill, cell.font = h_fill, h_font

    return output.getvalue()

# ==========================================
# 6. SIDEBAR & ANTARMUKA UTAMA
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
        update_sesi(st.session_state["session_id"], "Selesai (Logout)")
        st.session_state["logged_in"] = False
        st.session_state.pop("hasil_tpg", None)
        st.rerun()

    st.divider()
    with st.expander("👥 Daftar Pegawai Teregistrasi"):
        u_db = load_json(USERS_FILE, {})
        if u_db:
            st.dataframe(pd.DataFrame([
                {"Nama": v["nama"], "User": k, "NIP": v["nip"]} for k, v in u_db.items()
            ]), use_container_width=True, hide_index=True)

st.title("⚡ Report Evaluasi Teknis TPG (Persyaratan vs Penyedia)")
menu_eval, menu_hist = st.tabs(["📋 Evaluasi Dokumen TPG", "🕒 Daftar & History Pengguna App"])

with menu_hist:
    st.subheader("📋 Daftar User yang Telah Menggunakan Aplikasi")
    st.markdown("Mencatat **Nama Lengkap, Username, NIP, Tanggal, Jam Mulai, Jam Selesai**, dan **Dokumen Penyedia** yang dievaluasi.")
    s_data = load_json(SESSIONS_FILE, [])
    if s_data:
        df_s = pd.DataFrame(s_data[::-1])
        cols_s = ["Tanggal", "Nama Lengkap", "Username", "NIP", "Jam Mulai (Login)", "Jam Selesai", "Status Penggunaan", "Dokumen Dievaluasi"]
        df_s = df_s[[c for c in cols_s if c in df_s.columns]]

        c1, c2, c3 = st.columns(3)
        c1.metric("Total Sesi", f"{len(df_s)} sesi")
        c2.metric("✅ Selesai Digunakan", f"{len(df_s[df_s['Status Penggunaan'].str.contains('Selesai')])} sesi")
        c3.metric("👥 Pegawai Terdaftar", f"{len(load_json(USERS_FILE, {}))} orang")

        st.dataframe(df_s.style.apply(warna_sesi, axis=1), use_container_width=True, hide_index=True, height=400)
        st.download_button(
            "📥 Download History Pengguna (.csv)",
            data=df_s.to_csv(index=False).encode("utf-8"),
            file_name=f"History_Pengguna_TPG_{tgl_wib()}.csv",
            mime="text/csv"
        )
    else:
        st.info("Belum ada riwayat penggunaan aplikasi.")

with menu_eval:
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("1️⃣ Dokumen Persyaratan (Baseline TPG)")
        file_baseline = st.file_uploader("Upload TPG Standar / RKS (PDF atau Excel)", type=["pdf", "xlsx", "xls"], key="base")
        filter_tpg = st.text_input("Filter Bab/Nomor TPG tertentu (Opsional)", placeholder="Contoh: TPG IV-3-2")
    with col2:
        st.subheader("2️⃣ Dokumen Penawaran Penyedia")
        files_vendor = st.file_uploader("Upload TPG Terisi + Datasheet / Sertifikat", type=["pdf", "xlsx", "xls"], accept_multiple_files=True, key="vend")

    st.divider()
    if st.button("🔍 Proses & Buat Report Evaluasi TPG", type="primary", use_container_width=True):
        if not file_baseline or not files_vendor:
            st.warning("⚠️ Harap unggah Dokumen Persyaratan dan minimal 1 Dokumen Penyedia.")
            st.stop()

        with st.spinner("Sedang menganalisis dokumen TPG, mendata pabrikan & asal barang, serta menyusun laporan..."):
            try:
                contents = []
                contents.extend(siapkan_dokumen(file_baseline, "BASELINE PERSYARATAN TPG"))
                for idx, fv in enumerate(files_vendor, start=1):
                    contents.extend(siapkan_dokumen(fv, f"PENAWARAN PENYEDIA #{idx}"))

                fokus = f"Fokus evaluasi HANYA pada: {filter_tpg}." if filter_tpg.strip() else "Evaluasi seluruh nomor TPG pada dokumen."
                prompt = f"""
                Anda adalah Senior Electrical Transmission & Substation Engineer PLN yang melakukan Evaluasi Teknis Pengadaan.
                Bandingkan parameter teknis DOKUMEN BASELINE PERSYARATAN TPG dengan DOKUMEN PENAWARAN PENYEDIA dalam Bahasa Indonesia formal.
                1. {fokus}
                2. EKSTRAKSI DAFTAR PABRIKAN & ASAL BARANG (daftar_pabrikan):
                   - Kumpulkan semua item/sub-bagian yang menanyakan Manufacturer / Country of manufacturer / pabrikan material & aksesoris.
                   - Klasifikasikan kategori_asal_barang:
                     * "LOKAL": Jika berasal dari Indonesia.
                     * "OECD": Jika impor dari 38 negara anggota OECD (USA, Jepang, Korea Selatan, Jerman, Prancis, Italia, Inggris, Spanyol, Australia, Kanada, Swiss, Swedia, Turki, Belanda, Belgia, Austria, dll.).
                     * "NON-OECD": Jika impor di luar Indonesia dan bukan anggota OECD (China/Tiongkok, India, Taiwan, Malaysia, Thailand, UEA, dll.).
                     * "TIDAK DIKETAHUI": Jika negara asal tidak tercantum.
                3. EVALUASI SETIAP PARAMETER (daftar_item):
                   - Status: "SESUAI", "TIDAK SESUAI", "PERLU KLARIFIKASI" (untuk 'To be mentioned' yang sudah diisi namun butuh verifikasi datasheet/perhitungan), atau "TIDAK LENGKAP" (kosong atau lampiran wajib tidak ada).
                   - Jelaskan alasan teknis secara ringkas pada kolom keterangan.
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
                w_eval = waktu_wib()
                st.session_state["hasil_tpg"] = hasil
                st.session_state["waktu_eval"] = w_eval
                update_sesi(st.session_state["session_id"], "Selesai Evaluasi", dokumen_info=hasil.nama_penyedia)
            except Exception as e:
                st.error(f"Terjadi kesalahan saat memproses dokumen: {e}")

    if "hasil_tpg" in st.session_state:
        hasil: HasilEvaluasiTPG = st.session_state["hasil_tpg"]
        w_eval = st.session_state.get("waktu_eval", waktu_wib())
        ev_nama, ev_user, ev_nip = st.session_state["user_nama"], st.session_state["username"], st.session_state["user_nip"]

        df = pd.DataFrame([i.model_dump() for i in hasil.daftar_item])
        df.columns = ["Kode TPG", "Peralatan", "No", "Deskripsi Parameter", "Unit", "Persyaratan (Required)", "Penawaran (Proposed)", "Status", "Keterangan"]

        st.markdown("---")
        st.subheader("📋 LAPORAN HASIL EVALUASI TEKNIS (TPG)")
        with st.container(border=True):
            c1, c2 = st.columns([2, 1])
            c1.markdown(f"**Paket Pengadaan:** {hasil.nama_proyek}\n\n**Penyedia:** {hasil.nama_penyedia}\n\n**Evaluator:** {ev_nama} (`{ev_user}` | NIP: `{ev_nip}`)")
            c2.markdown(f"**Waktu Evaluasi:** {w_eval}\n\n**Tanda Tangan TPG:** {hasil.kelengkapan_tanda_tangan}")
            st.markdown(f"**Kesimpulan Umum:** {hasil.kesimpulan_umum}")

        tot = len(df)
        j_sesuai = len(df[df["Status"] == "SESUAI"])
        j_tdk = len(df[df["Status"] == "TIDAK SESUAI"])
        j_klar = len(df[df["Status"] == "PERLU KLARIFIKASI"])
        j_lengkap = len(df[df["Status"] == "TIDAK LENGKAP"])

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Total Item", f"{tot}")
        m2.metric("✅ SESUAI", f"{j_sesuai}", f"{(j_sesuai/tot*100):.1f}%" if tot else "0%")
        m3.metric("❌ TIDAK SESUAI", f"{j_tdk}")
        m4.metric("🟡 PERLU KLARIFIKASI", f"{j_klar}")
        m5.metric("⚪ TIDAK LENGKAP", f"{j_lengkap}")

        st.markdown("### 🏭 Daftar Pabrikan & Asal Barang (LOKAL / OECD / NON-OECD)")
        if hasil.daftar_pabrikan:
            df_pab = pd.DataFrame([p.model_dump() for p in hasil.daftar_pabrikan])
            df_pab.columns = ["Kode TPG", "Material / Komponen", "Nama Pabrikan (Manufacturer)", "Negara Asal Barang", "Kategori Asal Barang", "Status Dukungan / Tanda Tangan"]

            o1, o2, o3, o4 = st.columns(4)
            o1.metric("🇮🇩 Barang LOKAL", f"{len(df_pab[df_pab['Kategori Asal Barang'] == 'LOKAL'])} item")
            o2.metric("🌐 Impor OECD", f"{len(df_pab[df_pab['Kategori Asal Barang'] == 'OECD'])} item")
            o3.metric("🌏 Impor NON-OECD", f"{len(df_pab[df_pab['Kategori Asal Barang'] == 'NON-OECD'])} item")
            o4.metric("❓ Belum Tercantum", f"{len(df_pab[df_pab['Kategori Asal Barang'] == 'TIDAK DIKETAHUI'])} item")
            st.dataframe(df_pab.style.apply(warna_asal, axis=1), use_container_width=True, hide_index=True)

        st.markdown("### 📊 Detail Perbandingan Spesifikasi Teknis")
        t1, t2, t3 = st.tabs(["📑 Tabel Evaluasi Lengkap", f"🚨 Tidak Sesuai & Klarifikasi ({j_tdk + j_klar + j_lengkap})", "📈 Rekap per Nomor TPG"])
        with t1:
            f_st = st.multiselect("Filter Status:", ["SESUAI", "TIDAK SESUAI", "PERLU KLARIFIKASI", "TIDAK LENGKAP"], default=["SESUAI", "TIDAK SESUAI", "PERLU KLARIFIKASI", "TIDAK LENGKAP"])
            st.dataframe(df[df["Status"].isin(f_st)].style.apply(warna_status, axis=1), use_container_width=True, hide_index=True, height=500)
        with t2:
            df_dev = df[df["Status"] != "SESUAI"]
            if df_dev.empty:
                st.success("🎉 Seluruh parameter dinyatakan SESUAI.")
            else:
                st.dataframe(df_dev.style.apply(warna_status, axis=1), use_container_width=True, hide_index=True, height=450)
        with t3:
            st.dataframe(df.groupby(["Kode TPG", "Peralatan", "Status"]).size().unstack(fill_value=0).reset_index(), use_container_width=True, hide_index=True)

        st.download_button(
            "📥 Download Report Evaluasi TPG & Daftar Pabrikan (.xlsx)",
            data=export_excel(hasil, ev_nama, ev_user, ev_nip, w_eval),
            file_name=f"Report_Evaluasi_TPG_{hasil.nama_penyedia.replace(' ', '_')}_{ev_nip}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )
# === SELESAI ===
