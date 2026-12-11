import os
import io
import json
import pandas as pd
import streamlit as st
from pydantic import BaseModel, Field
from typing import List, Literal
from google import genai
from google.genai import types

# ==========================================
# 1. KONFIGURASI HALAMAN & GEMINI CLIENT
# ==========================================
st.set_page_config(
    page_title="Evaluasi Teknis TPG - SUTT 150 kV",
    page_icon="⚡",
    layout="wide"
)

api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
if not api_key:
    st.error("⚠️ GEMINI_API_KEY belum diatur di Streamlit Secrets!")
    st.stop()

client = genai.Client(api_key=api_key)

# ==========================================
# 2. SKEMA OUTPUT TERSTRUKTUR (PYDANTIC)
# ==========================================
class ItemEvaluasiTPG(BaseModel):
    kode_tpg: str = Field(description="Nomor TPG, misal: TPG IV-3-2, TPG IV-4-5, atau 'Umum'")
    nama_peralatan: str = Field(description="Nama peralatan utama TPG, misal: HTLS Conductor, OPGW 75")
    no_item: str = Field(description="Nomor baris item pada tabel TPG, misal: 1, 3, 1.5, 2.11")
    deskripsi_parameter: str = Field(description="Deskripsi spesifikasi teknis (gabungkan parent & sub-item jika bertingkat)")
    satuan: str = Field(description="Unit/satuan parameter, misal: mm, kN, °C, Amp, atau '-'")
    persyaratan_required: str = Field(description="Nilai atau syarat pada kolom REQUIRED")
    penawaran_proposed: str = Field(description="Nilai yang diisi penyedia pada kolom PROPOSED AND GUARANTEE (tulis 'KOSONG' jika tidak diisi)")
    status_evaluasi: Literal["COMPLY", "NON-COMPLY", "NEED CLARIFICATION", "INCOMPLETE"] = Field(
        description=(
            "COMPLY: Memenuhi nilai/batas teknis (<=, >=, toleransi, standar sesuai). "
            "NON-COMPLY: Di luar batas toleransi atau standar berbeda. "
            "NEED CLARIFICATION: Syarat 'To be mentioned' sudah diisi tetapi butuh verifikasi datasheet/perhitungan/sertifikat. "
            "INCOMPLETE: Kolom penawaran kosong atau lampiran wajib (calculation/certificate) belum ada."
        )
    )
    catatan_teknis: str = Field(description="Alasan singkat hasil evaluasi, selisih angka, atau bukti lampiran yang dibutuhkan")

class HasilEvaluasiTPG(BaseModel):
    nama_proyek: str = Field(description="Judul proyek pengadaan")
    nama_penyedia: str = Field(description="Nama penyedia/bidder dan pabrikan (manufacturer) jika tercantum")
    kelengkapan_tanda_tangan: str = Field(description="Status keberadaan Bidder's Signature & Manufacturer's Signature")
    daftar_item: List[ItemEvaluasiTPG]

# ==========================================
# 3. FUNGSI KONVERSI FILE KE PART GEMINI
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
# 4. FUNGSI EXPORT EXCEL BERITA ACARA
# ==========================================
def export_ke_excel(hasil: HasilEvaluasiTPG) -> bytes:
    output = io.BytesIO()
    df_detail = pd.DataFrame([item.model_dump() for item in hasil.daftar_item])
    df_detail.columns = [
        "Kode TPG", "Nama Peralatan", "No.", "Deskripsi Parameter",
        "Unit", "Required (Persyaratan)", "Proposed & Guarantee (Penyedia)",
        "Status Evaluasi", "Catatan Teknis / Klarifikasi"
    ]

    # Buat sheet ringkasan per TPG
    df_ringkasan = df_detail.groupby(["Kode TPG", "Nama Peralatan", "Status Evaluasi"]).size().unstack(fill_value=0).reset_index()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # Sheet 1: Ringkasan
        info_df = pd.DataFrame({
            "Keterangan": ["Nama Proyek", "Nama Penyedia / Pabrikan", "Status Tanda Tangan TPG", "Total Parameter Dievaluasi"],
            "Detail": [hasil.nama_proyek, hasil.nama_penyedia, hasil.kelengkapan_tanda_tangan, len(df_detail)]
        })
        info_df.to_excel(writer, sheet_name="Ringkasan Evaluasi", index=False, startrow=0)
        df_ringkasan.to_excel(writer, sheet_name="Ringkasan Evaluasi", index=False, startrow=7)

        # Sheet 2: Detail Perbandingan
        df_detail.to_excel(writer, sheet_name="Detail Perbandingan TPG", index=False)

    return output.getvalue()

# ==========================================
# 5. ANTARMUKA PENGGUNA (STREAMLIT UI)
# ==========================================
st.title("⚡ Dashboard Evaluasi Teknis TPG (Persyaratan vs Penyedia)")
st.markdown(
    "Unggah dokumen **Baseline TPG (Persyaratan)** dan **Dokumen Penawaran Penyedia** (TPG terisi + Datasheet/Perhitungan) "
    "untuk membandingkan kepatuhan spesifikasi teknis secara otomatis."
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
        placeholder="Kosongkan untuk semua TPG, atau isi misal: TPG IV-3-2, TPG IV-4-5"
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

if st.button("🔍 Mulai Evaluasi Perbandingan TPG", type="primary", use_container_width=True):
    if not file_baseline or not files_vendor:
        st.warning("⚠️ Harap unggah Dokumen Persyaratan (Baseline TPG) dan minimal 1 Dokumen Penyedia terlebih dahulu.")
        st.stop()

    with st.spinner("Sedang membaca tabel teknik, membandingkan toleransi angka, dan memeriksa lampiran..."):
        try:
            contents = []
            contents.extend(siapkan_dokumen(file_baseline, "BASELINE PERSYARATAN TPG"))

            for idx, f_vendor in enumerate(files_vendor, start=1):
                contents.extend(siapkan_dokumen(f_vendor, f"PENAWARAN PENYEDIA #{idx}"))

            instruksi_filter = f"Fokus evaluasi HANYA pada bagian: {filter_tpg}." if filter_tpg.strip() else "Evaluasi seluruh nomor TPG yang terdapat pada dokumen."

            prompt = f"""
            Anda adalah Senior Electrical Transmission & Substation Engineer PLN yang bertugas melakukan Evaluasi Teknis Pengadaan (Bid Evaluation).
            Bandingkan seluruh parameter teknis pada DOKUMEN BASELINE PERSYARATAN TPG dengan DOKUMEN PENAWARAN PENYEDIA.

            Aturan Evaluasi Ketat:
            1. {instruksi_filter}
            2. Periksa setiap baris parameter (NO, DESCRIPTION, UNIT, REQUIRED vs PROPOSED AND GUARANTEE).
            3. Perhatikan simbol batas teknik dengan teliti:
               - Jika REQUIRED '≤ 22.5' dan penyedia mengisi '22.4', status = COMPLY. Jika '22.6', status = NON-COMPLY.
               - Jika REQUIRED '≥ 1200' dan penyedia mengisi '1250', status = COMPLY.
               - Jika REQUIRED '125 ± 0.7', pastikan nilai penyedia berada di rentang 124.3 s.d. 125.7.
               - Jika REQUIRED berisi 'To be mentioned' atau 'Required' dan penyedia sudah mengisi nilainya dengan logis, status = NEED CLARIFICATION (atau COMPLY jika didukung datasheet terlampir). Jika dibiarkan kosong/strip, status = INCOMPLETE.
               - Jika REQUIRED mensyaratkan lampiran ('calculation shall be attached', 'reference shall be attached', 'Test certificate Required'), periksa apakah dokumen pendukung penyedia memuat perhitungan/sertifikat tersebut. Jika tidak ada, tandai INCOMPLETE atau NEED CLARIFICATION dan sebutkan di catatan.
               - Jika item bertanda 'N/A', tandai COMPLY dengan catatan 'Item N/A'.
            4. Untuk tabel multi-kolom (seperti Insulator Tension/Suspension set atau Tower AAs, BBs, CCs, DDs, EEs, DDRS), pisahkan atau sebutkan rincian tiap tipe di deskripsi parameter agar tidak ada data yang terlewat.
            5. Periksa apakah dokumen TPG penyedia sudah mencantumkan tanda tangan/stempel BIDDER'S SIGNATURE dan MANUFACTURER'S SIGNATURE.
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
            st.session_state["hasil_tpg"] = hasil

        except Exception as e:
            st.error(f"Terjadi kesalahan saat memproses dokumen: {e}")

# ==========================================
# 6. TAMPILKAN HASIL EVALUASI & DOWNLOAD
# ==========================================
if "hasil_tpg" in st.session_state:
    hasil: HasilEvaluasiTPG = st.session_state["hasil_tpg"]
    df = pd.DataFrame([item.model_dump() for item in hasil.daftar_item])

    st.success(f"✅ Evaluasi Selesai — **{hasil.nama_proyek}**")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Parameter", len(df))
    m2.metric("✅ COMPLY", len(df[df["status_evaluasi"] == "COMPLY"]))
    m3.metric("❌ NON-COMPLY", len(df[df["status_evaluasi"] == "NON-COMPLY"]))
    m4.metric("⚠️ KLARIFIKASI / INCOMPLETE", len(df[df["status_evaluasi"].isin(["NEED CLARIFICATION", "INCOMPLETE"])]))

    st.info(f"**Penyedia / Pabrikan:** {hasil.nama_penyedia} | **Status Tanda Tangan TPG:** {hasil.kelengkapan_tanda_tangan}")

    # Filter Tampilan Tabel
    pilihan_status = st.multiselect(
        "Filter Status Evaluasi:",
        options=["COMPLY", "NON-COMPLY", "NEED CLARIFICATION", "INCOMPLETE"],
        default=["NON-COMPLY", "NEED CLARIFICATION", "INCOMPLETE", "COMPLY"]
    )

    df_tampil = df[df["status_evaluasi"].isin(pilihan_status)]

    st.dataframe(
        df_tampil,
        use_container_width=True,
        hide_index=True,
        column_config={
            "kode_tpg": "Kode TPG",
            "nama_peralatan": "Peralatan",
            "no_item": "No",
            "deskripsi_parameter": "Deskripsi Parameter",
            "satuan": "Unit",
            "persyaratan_required": "Required (PLN)",
            "penawaran_proposed": "Proposed (Penyedia)",
            "status_evaluasi": "Status",
            "catatan_teknis": "Catatan Teknis"
        }
    )

    excel_bytes = export_ke_excel(hasil)
    st.download_button(
        label="📥 Download Hasil Evaluasi TPG (.xlsx)",
        data=excel_bytes,
        file_name=f"Evaluasi_TPG_{hasil.nama_penyedia.replace(' ', '_')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )
