import streamlit as st
import docx
from docx import Document
import io
from datetime import date
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication

# --- DATA CAGAR ALAM ---
daftar_cagar_alam = [
    "Cagar Alam Donoloyo",
    "Cagar Alam Gunung Butak",
    "Cagar Alam Keling",
    "Cagar Alam Pringombo 1&2",
    "Cagar Alam Sepakung",
    "Cagar Alam Telogo Sumurup",
    "Cagar Alam Telogo Dringo",
    "Cagar Alam Bekutuk",
    "Cagar Alam Keling 1&2",
    "Cagar Alam Kembang",
    "Cagar Alam Karang Bolong",
    "Cagar Alam Wijaya Kusuma",
    "Cagar Alam Nusakambangan Timur",
    "Cagar Alam Nusakambangan Barat",
    "Cagar Alam Pantodomas",
    "Cagar Alam Bantarbolang",
    "Cagar Alam Moga",
    "Cagar Alam Peson Subah 2",
    "Cagar Alam Peson Subah 1",
    "Cagar Alam Kecubung Ulolanang",
    "Cagar Alam Cabak",
    "Cagar Alam Pager Wunung Darupono",
    "Cagar Alam Gebugan",
    "Cagar Alam Tlogoranjeng",
    "Cagar Alam Gunung Celering"
]

# --- KONFIGURASI EMAIL ---
ADMIN_EMAIL = "sulissuci884@gmail.com"
APP_PASSWORD = "cxim dwds nfbs iurm"

# ==============================================================================

def fill_word_template(template_path, data_dict):
    try:
        doc = Document(template_path)
        for p in doc.paragraphs:
            for key, value in data_dict.items():
                if key in p.text:
                    for run in p.runs:
                        if key in run.text:
                            run.text = run.text.replace(key, value)

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for key, value in data_dict.items():
                            if key in p.text:
                                for run in p.runs:
                                    if key in run.text:
                                        run.text = run.text.replace(key, value)
        return doc
    except Exception as e:
        st.error(f"Gagal memproses template: {e}")
        return None


def kirim_email(dokumen_word, nama_file, nama_pemohon):
    try:
        msg = MIMEMultipart()
        msg['From'] = ADMIN_EMAIL
        msg['To'] = ADMIN_EMAIL
        msg['Subject'] = f"Dokumen SIMAKSI Baru - a/n {nama_pemohon}"

        body = f"Dokumen SIMAKSI baru telah dibuat atas nama {nama_pemohon}."
        msg.attach(MIMEText(body, 'plain'))

        lampiran = MIMEApplication(dokumen_word, Name=nama_file)
        lampiran['Content-Disposition'] = f'attachment; filename="{nama_file}"'
        msg.attach(lampiran)

        with smtplib.SMTP('smtp.gmail.com', 587) as server:
            server.starttls()
            server.login(ADMIN_EMAIL, APP_PASSWORD)
            server.sendmail(ADMIN_EMAIL, ADMIN_EMAIL, msg.as_string())
        return True
    except Exception as e:
        st.error(f"Gagal mengirim email: {e}")
        return False

# ==============================================================================

st.title("Aplikasi Pembuat Dokumen SIMAKSI")
st.write("Silakan isi form di bawah ini.")

with st.form("simaksi_form"):
    nama_lengkap = st.text_input("Nama Lengkap:")
    tujuan_kegiatan = st.text_input("Tujuan Kegiatan:")

    # ✅ DROPDOWN SEARCHABLE
    lokasi_konservasi = st.selectbox(
        "Lokasi Kawasan Konservasi:",
        options=daftar_cagar_alam,
        index=None,
        placeholder="Ketik atau pilih lokasi..."
    )

    tanggal_mulai_obj = st.date_input(
        "Tanggal Mulai:",
        value=date.today(),
        min_value=date.today()
    )

    tanggal_selesai_obj = st.date_input(
        "Tanggal Selesai:",
        value=date.today(),
        min_value=date.today()
    )

    jumlah_peserta = st.text_input("Jumlah Peserta:")

    submitted = st.form_submit_button("Buat & Kirim Dokumen")

# ==============================================================================

if submitted:
    tanggal_mulai = tanggal_mulai_obj.strftime("%d/%m/%Y")
    tanggal_selesai = tanggal_selesai_obj.strftime("%d/%m/%Y")

    error = False

    if not all([nama_lengkap, tujuan_kegiatan, jumlah_peserta]):
        st.warning("Harap isi semua kolom.")
        error = True

    if not lokasi_konservasi:
        st.error("Pilih lokasi dari daftar.")
        error = True

    if not nama_lengkap.replace(" ", "").isalpha():
        st.error("Nama tidak boleh mengandung angka.")
        error = True

    if tanggal_mulai_obj > tanggal_selesai_obj:
        st.error("Tanggal mulai tidak boleh lebih besar dari selesai.")
        error = True

    if not jumlah_peserta.isdigit() or int(jumlah_peserta) < 1:
        st.error("Jumlah peserta minimal 1.")
        error = True

    if not error:
        with st.spinner("Memproses..."):
            data_to_fill = {
                '[nama_lengkap]': nama_lengkap,
                '[tujuan_kegiatan]': tujuan_kegiatan,
                '[lokasi_konservasi]': lokasi_konservasi,
                '[tanggal_mulai]': tanggal_mulai,
                '[tanggal_selesai]': tanggal_selesai,
                '[jumlah_peserta]': jumlah_peserta,
            }

            filled_doc = fill_word_template("Draft SIMAKSI_Kosong.docx", data_to_fill)

            if filled_doc:
                bio = io.BytesIO()
                filled_doc.save(bio)

                email_sent = kirim_email(
                    bio.getvalue(),
                    f"SIMAKSI_{nama_lengkap}.docx",
                    nama_lengkap
                )

                if email_sent:
                    st.success("Dokumen berhasil dikirim!")