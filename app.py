from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, abort, send_from_directory, after_this_request, current_app
import sqlite3
from datetime import datetime, date, timedelta
import os
from werkzeug.utils import secure_filename
import calendar
import io
import traceback
from flask import send_file
import json
from pywebpush import webpush, WebPushException
import logging
from logging.handlers import RotatingFileHandler
import tempfile
import uuid
from fpdf import FPDF
import locale 
from openpyxl.utils import get_column_letter
import zipfile
from babel.dates import format_date
from openpyxl import Workbook

try:
    locale.setlocale(locale.LC_TIME, 'id_ID.UTF-8')
except locale.Error:
    locale.setlocale(locale.LC_TIME, 'Indonesian_Indonesia.1252')

# --- 1. Inisialisasi Aplikasi Flask (HANYA SEKALI) ---
app = Flask(__name__)

# --- 2. Konfigurasi Path Absolut (Dasar untuk semua path lain) ---
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# --- 3. Konfigurasi Secret Key & Session Cookie (Lebih aman) ---
SECRET_KEY = os.getenv("SECRET_KEY", "kunci-rahasia-default-untuk-development")
app.secret_key = SECRET_KEY
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = (os.getenv("FLASK_ENV") == "production")

# --- 4. Konfigurasi Path Database dan Folder Upload (Menggunakan path absolut) ---
DATABASE_PATH = os.path.join(BASE_DIR, 'database.db')
app.config['UPLOAD_FOLDER'] = os.path.join(BASE_DIR, 'uploads')

UPLOAD_SUBFOLDERS = {
    'bukti': 'bukti_fleksibel',
    'surat': 'surat_nonfleksibel',
    'ttd': 'tanda_tangan',
    'cuti_dosen': 'file_cuti_dosen' # <-- TAMBAHKAN BARIS INI
}

# --- REVISI: BUAT SUBFOLDER (BASE) JIKA BELUM ADA ---
# Iterasi melalui nama-nama folder, lalu gabungkan dengan UPLOAD_FOLDER
for folder_name in UPLOAD_SUBFOLDERS.values():
    # Gabungkan path dasar dengan nama folder
    full_path = os.path.join(app.config['UPLOAD_FOLDER'], folder_name)
    os.makedirs(full_path, exist_ok=True)
# ------------------------------------------------------

# --- 5. Konfigurasi Logging untuk Mencatat Error di Server ---
log_file = os.path.join(BASE_DIR, 'error.log')
handler = RotatingFileHandler(log_file, maxBytes=10000, backupCount=3)
handler.setLevel(logging.ERROR)
formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s in %(pathname)s:%(lineno)d')
handler.setFormatter(formatter)
app.logger.addHandler(handler)

def setup_upload_folders(app):
    """Memastikan semua subfolder upload dasar ada."""
    base_dir = app.config['UPLOAD_FOLDER']
    if not os.path.exists(base_dir):
        os.makedirs(base_dir)
    
    for key, sub_dir_name in UPLOAD_SUBFOLDERS.items():
        path = os.path.join(base_dir, sub_dir_name)
        if not os.path.exists(path):
            os.makedirs(path)

# --- 6. Fungsi Bantuan Database (HANYA SATU) ---
def get_db_connection():
    """Membuka koneksi baru ke database yang ditentukan oleh DATABASE_PATH."""
    conn = sqlite3.connect(DATABASE_PATH)
    conn.row_factory = sqlite3.Row
    return conn

@app.route('/')
def index():
    return redirect(url_for('login'))

# GANTI seluruh fungsi login() Anda dengan versi final ini
@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    
    # Bagian ini tidak berubah: jika user sudah login, arahkan ke halaman blokir
    if 'user_id' in session:
        return redirect(url_for('login_blocked'))
    
    # Bagian ini tidak berubah: jika ada pengiriman form (user menekan tombol Login)
    if request.method == 'POST':
        nip = request.form['nip']
        password = request.form['password']
        conn = get_db_connection()
        user = conn.execute('SELECT * FROM users WHERE nip = ? AND password = ?', (nip, password)).fetchone()
        conn.close()
        
        if user:
            session.clear()
            session['user_id'] = user['nip']
            session['user_name'] = user['nama_lengkap']
            session['user_role'] = user['role']
            session['user_jurusan'] = user['jurusan']
            
            user_role = user['role']

            # Logika redirect berdasarkan role tidak berubah
            ROLES_STAF_SAJA = ['Dosen', 'P3M', 'UP3M', 'TIK', 'PP']

            if user_role in ROLES_STAF_SAJA:
                return redirect(url_for('dashboard_dosen'))
            elif user_role == 'Sekjur':
                return redirect(url_for('dashboard_sekjur'))
            elif user_role == 'Kajur':
                return redirect(url_for('dashboard_kajur'))
            elif user_role == 'Admin':
                return redirect(url_for('dashboard_admin'))
            elif user_role == 'Adm':
                return redirect(url_for('dashboard_adm_jurusan'))
            else:
                error = 'Role Anda tidak dikenali.'
        else:
            error = 'NIP atau Password salah.'
            
    # --- (INI BAGIAN YANG DIPERBARUI - LOGIKA GET) ---
    conn = get_db_connection()
    
    # 1. Ambil artikel (Logika Anda yang sudah ada)
    artikel_terbaru = conn.execute(
        "SELECT judul, slug, konten, tanggal_publikasi FROM artikel WHERE status = 'Published' ORDER BY tanggal_publikasi DESC LIMIT 3"
    ).fetchall()
    
    # 2. (BARU) Ambil "Live Feed" Absensi untuk HARI INI
    # Ini akan otomatis refresh di hari berikutnya
    today_str = date.today().strftime('%Y-%m-%d')
    live_feed_logs = [] # Default array kosong
    try:
        # Kita format jamnya (waktu) langsung di SQL menggunakan strftime
        live_feed_logs = conn.execute(
            """
            SELECT nama_lengkap, strftime('%H:%M:%S', waktu) AS jam_absen 
            FROM raw_attendance_log
            WHERE date(waktu) = ?
            ORDER BY waktu DESC
            LIMIT 30 
            """,
            (today_str,)
        ).fetchall()
    except sqlite3.OperationalError:
        # Ini terjadi jika tabel raw_attendance_log belum pernah dibuat
        print("Info: Tabel 'raw_attendance_log' belum ada, akan dibuat saat log pertama diterima.")
        pass # Biarkan live_feed_logs tetap kosong
    
    conn.close()

    # 3. (BARU) Kirim data "Live Feed" ke template
    return render_template(
        'login.html', 
        error=error, 
        artikel_terbaru=artikel_terbaru,
        live_feed_logs=live_feed_logs  # <-- DATA BARU UNTUK LIVE FEED
    )
    
# --- Rute jika user back ke halaman login ---
@app.route('/login-blocked')
def login_blocked():
    # pastikan user sudah login
    if 'user_role' not in session:
        return redirect(url_for('login'))

    # mapping role ke dashboard
    role_redirect_map = {
        "Dosen": url_for('dashboard_dosen'),
        "Kajur": url_for('dashboard_kajur'),
        "Sekjur": url_for('dashboard_sekjur'),
        "Wadir1": url_for('dashboard_wadir1'),
        "Wadir2": url_for('dashboard_wadir2'),
        "Wadir3": url_for('dashboard_wadir3'),
        "Direktur": url_for('dashboard_direktur'),
        "Admin": url_for('dashboard_admin'),
        "Adm":url_for('dashboard_adm_jurusan'),
    }

    role = session['user_role']
    dashboard_url = role_redirect_map.get(role, url_for('login'))

    return render_template('login_blocked.html', dashboard_url=dashboard_url)

# Ganti seluruh fungsi dashboard_dosen Anda dengan versi final ini

@app.route('/dashboard_dosen')
def dashboard_dosen():
    ROLES_YANG_BERHAK = [
        'Dosen', 'Sekjur', 'P3M', 'UP3M', 'TIK', 'PP',
        'Wadir1', 'Wadir2', 'Wadir3', 'Kajur', 'Direktur'
    ]

    if 'user_role' not in session or session['user_role'] not in ROLES_YANG_BERHAK:
        return redirect(url_for('login'))

    conn = get_db_connection()
    user_nip = session['user_id']

    selected_month = request.args.get('bulan')

    available_months_raw = conn.execute(
        "SELECT DISTINCT strftime('%Y-%m', tanggal) as month FROM attendance WHERE nip = ? ORDER BY month DESC",
        (user_nip,)
    ).fetchall()
    available_months = [row['month'] for row in available_months_raw]

    if not available_months:
        target_month = datetime.now().strftime('%Y-%m')
    elif selected_month and selected_month in available_months:
        target_month = selected_month
    else:
        target_month = available_months[0]

    is_month_locked = False
    lock_info = conn.execute(
        "SELECT is_locked FROM pengaturan_bulan WHERE bulan_tahun = ?",
        (target_month,)
    ).fetchone()

    if lock_info and lock_info['is_locked'] == 1:
        is_month_locked = True
    
    # --- PERUBAHAN LOGIKA KUOTA (JATAH GABUNGAN 4X) ---
    # Menghitung semua klarifikasi 'Non Fleksibel' yang sudah diajukan (dan tidak ditolak)

    non_fleksibel_data = conn.execute(
        """
        SELECT COUNT(*) as total FROM clarifications 
        WHERE nip_pengaju = ? 
        AND kategori_surat = 'Non Fleksibel'  -- <-- Diubah dari 'jenis_surat'
        AND strftime('%Y-%m', tanggal_klarifikasi) = ?
        AND (status_final IS NULL OR status_final NOT LIKE 'Ditolak%')
        """, 
        (user_nip, target_month)
    ).fetchone()
    # --- AKHIR PERUBAHAN LOGIKA KUOTA ---
    
    kuota_nonfleksibel_terpakai = non_fleksibel_data['total'] if non_fleksibel_data else 0

    pengumuman = conn.execute("SELECT * FROM pengumuman WHERE is_active = 1").fetchone()

    records_raw = conn.execute(
        "SELECT *, rowid as id FROM attendance WHERE nip = ? AND strftime('%Y-%m', tanggal) = ? ORDER BY tanggal DESC", 
        (user_nip, target_month)
    ).fetchall()
        
    user_data = conn.execute("SELECT jatah_cuti_tahunan FROM users WHERE nip = ?", (user_nip,)).fetchone()
    current_year = str(datetime.now().year)
    total_cuti_terpakai_data = conn.execute(
        "SELECT COUNT(*) as total FROM attendance WHERE nip = ? AND status LIKE 'Disetujui%' AND keterangan LIKE '%Cuti Tahunan%' AND strftime('%Y', tanggal) = ?",
        (user_nip, current_year)
    ).fetchone()
    jatah_cuti_tahunan = user_data['jatah_cuti_tahunan'] if user_data and user_data['jatah_cuti_tahunan'] is not None else 0
    total_cuti_terpakai = total_cuti_terpakai_data['total'] if total_cuti_terpakai_data else 0
    sisa_cuti_tahunan = jatah_cuti_tahunan - total_cuti_terpakai
    
    processed_records = []
    time_fmt = '%H:%M:%S.%f'
    for record in records_raw:
        rec = dict(record)
        file_path = None
        clarification_data = conn.execute(
            "SELECT file_bukti, file_surat_path FROM clarifications WHERE nip_pengaju = ? AND tanggal_klarifikasi = ? ORDER BY id DESC LIMIT 1",
            (user_nip, rec['tanggal'])
        ).fetchone()
        if clarification_data:
            file_path = clarification_data['file_surat_path'] or clarification_data['file_bukti']
        rec['file_path'] = file_path
        rec['tanggal_formatted'] = datetime.strptime(rec['tanggal'], '%Y-%m-%d %H:%M:%S').strftime('%d/%m/%Y')
        jam_masuk, jam_pulang = rec.get('jam masuk'), rec.get('jam pulang')
        status, keterangan = rec.get('status'), rec.get('keterangan')
        rec['jam_masuk_formatted'] = datetime.strptime(jam_masuk, time_fmt).strftime('%H:%M') if jam_masuk else " - "
        rec['jam_pulang_formatted'] = datetime.strptime(jam_pulang, time_fmt).strftime('%H:%M') if jam_pulang else " - "
        if status and "Menunggu" in status:
            rec.update({'status_text': 'Menunggu Persetujuan', 'status_color': 'yellow', 'checkbox_enabled': False})
        elif status and "Disetujui" in status:
            rec.update({'status_text': f"Disetujui - {keterangan}", 'status_color': 'green', 'checkbox_enabled': False})
        elif status and "Ditolak" in status:
            rec.update({'status_text': keterangan, 'status_color': 'red', 'checkbox_enabled': True})
        elif jam_masuk and jam_pulang:
            dur = datetime.strptime(jam_pulang, time_fmt) - datetime.strptime(jam_masuk, time_fmt)
            if dur.total_seconds() >= 4 * 3600:
                rec.update({'status_text': 'Kehadiran Terpenuhi', 'status_color': 'green', 'checkbox_enabled': False})
            else:
                rec.update({'status_text': 'Kurang Dari 4 Jam', 'status_color': 'red', 'checkbox_enabled': False})
        else:
            rec.update({'status_text': 'Perlu Klarifikasi', 'status_color': 'red', 'checkbox_enabled': True})
        processed_records.append(rec)

    summary_message, summary_color = "", ""
    if not processed_records:
        summary_message, summary_color = "Belum ada data riwayat absensi untuk ditampilkan.", "grey"
    else:
        if any(rec['status_color'] == 'red' for rec in processed_records):
            summary_message, summary_color = "Anda Memiliki Tanggal yang Perlu di Klarifikasi", "red"
        else:
            summary_message, summary_color = "Selamat! Semua Kehadiran Anda Terpenuhi", "green"
            
    conn.close() 

    return render_template(
        'dashboard_dosen.html',
        records=processed_records,
        records_json=processed_records,
        jatah_cuti=jatah_cuti_tahunan,
        cuti_terpakai=total_cuti_terpakai,
        sisa_cuti=sisa_cuti_tahunan,
        kuota_nonfleksibel_terpakai=kuota_nonfleksibel_terpakai,
        summary_message=summary_message,
        summary_color=summary_color,
        pengumuman=pengumuman,
        available_months=available_months,
        selected_month=target_month,
        is_month_locked=is_month_locked
    )

def generate_laporan_absensi_pdf(user_data, atasan_data, records, target_month, file_path): # <-- PERUBAHAN 1: Tambahkan file_path
    """
    Fungsi untuk membuat PDF laporan kehadiran bulanan seorang dosen.
    Versi ini memperbaiki tata letak header dan merapikan struktur tabel.
    (Versi CPanel: Menyimpan ke file_path)
    """

    class PDF(FPDF):
        def header(self):
            self.set_font('Arial', 'B', 12)
            self.cell(0, 8, 'LAPORAN KEHADIRAN DOSEN', 0, 1, 'C')
            self.cell(0, 8, 'POLITEKNIK PERTANIAN NEGERI PAYAKUMBUH', 0, 1, 'C')
            self.ln(10)

        def footer(self):
            self.set_y(-15)
            self.set_font('Arial', 'I', 8)
            self.cell(0, 10, f'Halaman {self.page_no()}', 0, 0, 'C')

    # Menggunakan kertas Legal (215.9 x 355.6 mm)
    pdf = PDF('P', 'mm', 'Legal')
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_margins(15, 15, 15)

    # --- Tata Letak Informasi Dosen ---
    pdf.set_font('Arial', '', 11)
    
    try:
        # --- PERBAIKAN LOKALISASI NAMA BULAN ---
        # Atur locale ke Bahasa Indonesia
        try:
            locale.setlocale(locale.LC_TIME, 'id_ID.UTF-8')
        except locale.Error:
            locale.setlocale(locale.LC_TIME, 'Indonesian_Indonesia.1252') # Fallback untuk Windows
        
        bulan_tahun = datetime.strptime(target_month, '%Y-%m').strftime('%B %Y')
        
        # Kembalikan locale ke default
        locale.setlocale(locale.LC_TIME, '')
    except ValueError:
        bulan_tahun = target_month

    # Mengatur layout 2 kolom agar NIP sejajar dengan Nama
    page_width = pdf.w - pdf.l_margin - pdf.r_margin
    col_width = page_width / 2

    # Baris 1: Nama Dosen dan NIP
    pdf.cell(30, 7, 'Nama Dosen', 0, 0)
    pdf.cell(5, 7, ':', 0, 0)
    pdf.cell(col_width - 35, 7, user_data['nama_lengkap'] if user_data else '-', 0, 0)
    
    pdf.cell(15, 7, 'NIP', 0, 0)
    pdf.cell(5, 7, ':', 0, 0)
    pdf.cell(col_width - 20, 7, str(user_data['nip']) if user_data else '-', 0, 1)

    # Baris 2: Periode
    pdf.cell(30, 7, 'Periode', 0, 0)
    pdf.cell(5, 7, ':', 0, 0)
    pdf.cell(0, 7, bulan_tahun, 0, 1)
    pdf.ln(10)

    # --- Pengaturan Tabel ---
    pdf.set_font('Arial', 'B', 10)
    
    # Lebar total efektif = 216 (lebar legal) - 15 (kiri) - 15 (kanan) = 186 mm
    w_tgl = 30
    w_jam = 25
    w_status = 186 - (w_tgl + w_jam + w_jam) # Sisa lebar untuk status

    # Header Tabel
    pdf.cell(w_tgl, 10, 'Tanggal', 1, 0, 'C')
    pdf.cell(w_jam, 10, 'Jam Masuk', 1, 0, 'C')
    pdf.cell(w_jam, 10, 'Jam Pulang', 1, 0, 'C')
    pdf.cell(w_status, 10, 'Status', 1, 1, 'C')

    # --- Logika Isi Tabel yang Lebih Rapi ---
    pdf.set_font('Arial', '', 9)
    line_height = 8  # Tinggi dasar satu baris

    if not records:
        pdf.cell(0, 10, 'Tidak ada data kehadiran pada periode ini.', 1, 1, 'C')
    else:
        for rec in records:
            # Simpan posisi Y awal untuk satu baris data
            y_start = pdf.get_y()
            x_start = pdf.get_x()

            # Tulis semua data menggunakan multi_cell
            
            # Kolom Tanggal
            pdf.multi_cell(w_tgl, line_height, rec.get('tanggal_formatted', '-'), border=1, align='C')
            y_after_tgl = pdf.get_y()
            pdf.set_xy(x_start + w_tgl, y_start)

            # Kolom Jam Masuk
            pdf.multi_cell(w_jam, line_height, rec.get('jam_masuk_formatted', '-'), border=1, align='C')
            y_after_masuk = pdf.get_y()
            pdf.set_xy(x_start + w_tgl + w_jam, y_start)
            
            # Kolom Jam Pulang
            pdf.multi_cell(w_jam, line_height, rec.get('jam_pulang_formatted', '-'), border=1, align='C')
            y_after_pulang = pdf.get_y()
            pdf.set_xy(x_start + w_tgl + w_jam + w_jam, y_start)

            # Kolom Status
            pdf.multi_cell(w_status, line_height, rec.get('status_text', '-'), border=1, align='L')
            y_after_status = pdf.get_y()
            
            # Atur kursor Y ke posisi terendah dari semua sel di baris ini
            max_y = max(y_after_tgl, y_after_masuk, y_after_pulang, y_after_status)
            pdf.set_y(max_y)

    pdf.ln(15)

    # --- Area Tanda Tangan ---
    pdf.set_font('Arial', '', 11)
    
    ttd_width = 80
    x_pos_ttd = pdf.w - pdf.r_margin - ttd_width
    
    pdf.set_x(x_pos_ttd)
    
    # --- PERBAIKAN LOKALISASI TANGGAL TTD ---
    try:
        # Atur locale ke Bahasa Indonesia
        try:
            locale.setlocale(locale.LC_TIME, 'id_ID.UTF-8')
        except locale.Error:
            locale.setlocale(locale.LC_TIME, 'Indonesian_Indonesia.1252') # Fallback untuk Windows
        
        tanggal_download = datetime.now().strftime('%d %B %Y')
        
        # Kembalikan locale ke default
        locale.setlocale(locale.LC_TIME, '')
    except Exception:
        tanggal_download = datetime.now().strftime('%d-%m-%Y') # Cadangan jika locale gagal total

    pdf.cell(ttd_width, 6, f"Tanjung Pati, {tanggal_download}", 0, 1, 'L')

    if atasan_data:
        pdf.set_x(x_pos_ttd)
        pdf.cell(ttd_width, 6, atasan_data['jabatan'] or '(Jabatan Atasan)', 0, 1, 'L')
    else:
        pdf.set_x(x_pos_ttd)
        pdf.cell(ttd_width, 6, "(Jabatan Atasan)", 0, 1, 'L')

    pdf.ln(20) # Spasi untuk tanda tangan

    pdf.set_x(x_pos_ttd)
    pdf.set_font('Arial', 'B', 11)
    pdf.cell(ttd_width, 6, atasan_data['nama_lengkap'] if atasan_data else '(Nama Atasan)', 0, 1, 'L')
    
    pdf.set_x(x_pos_ttd)
    pdf.set_font('Arial', '', 11)
    pdf.cell(ttd_width, 6, f"NIP. {atasan_data['nip']}" if atasan_data else '(NIP Atasan)', 0, 1, 'L')

    # --- PERUBAHAN 2: Simpan PDF ke file_path ---
    pdf.output(file_path)
    # Tidak ada 'return' lagi


# --- CONTOH PENGGUNAAN ---
if __name__ == '__main__':
    # Data Dummy untuk pengujian
    dosen_data = {
        'nama_lengkap': 'DR. Ir. Naswir, M.Si.',
        'nip': '197911112005012001'
    }
    
    atasan_data = {
        'nama_lengkap': 'Dr. Sri Aulia Novita, S.T.P., M.P.',
        'nip': '197911112005012002',
        'jabatan': 'Lektor'
    }

    # Data kehadiran dummy (termasuk contoh status yang panjang)
    kehadiran_records = [
        {
            'tanggal_formatted': '29/09/2025',
            'jam_masuk_formatted': '08:05',
            'jam_pulang_formatted': '16:30',
            'status_text': 'Hadir Tepat Waktu'
        },
        {
            'tanggal_formatted': '30/09/2025',
            'jam_masuk_formatted': '-',
            'jam_pulang_formatted': '-',
            'status_text': 'Disetujui - Tugas Lainnya: Coba mata dan download file laporan yang sudah dibuat sebelumnya untuk pengecekan.'
        }
    ]
    
    target_bulan = '2025-09'

    # Menghasilkan PDF
    pdf_buffer = generate_laporan_absensi_pdf(dosen_data, atasan_data, kehadiran_records, target_bulan)

    # Menyimpan file ke disk untuk diperiksa
    with open("Laporan_Kehadiran_Rapi.pdf", "wb") as f:
        f.write(pdf_buffer.read())
    
    print("File 'Laporan_Kehadiran_Rapi.pdf' telah berhasil dibuat.")

@app.route('/download_laporan_dosen')
def download_laporan_dosen():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    user_nip = session['user_id']

    # 1. Ambil data pengguna dan atasannya
    user_data = conn.execute("SELECT * FROM users WHERE nip = ?", (user_nip,)).fetchone()
    atasan_data = None
    if user_data and user_data['id_atasan']:
        atasan_data = conn.execute("SELECT * FROM users WHERE nip = ?", (user_data['id_atasan'],)).fetchone()

    # =================================================================
    # === PERBAIKAN: Ambil bulan dari parameter URL (kiriman HTML) ===
    # =================================================================
    # Kode ini 'menangkap' kiriman ?bulan=... dari link HTML Anda
    target_month = request.args.get('bulan')

    if not target_month:
        # Jika HTML karena alasan aneh tidak mengirim bulan, cegah error
        flash("Gagal mengunduh: Bulan laporan tidak ditentukan.", "error")
        return redirect(url_for('dashboard_dosen'))
    
    # Cek apakah ada data di bulan itu (validasi)
    data_exists = conn.execute(
        "SELECT 1 FROM attendance WHERE nip = ? AND strftime('%Y-%m', tanggal) = ? LIMIT 1",
        (user_nip, target_month)
    ).fetchone()

    if not data_exists:
        flash(f"Tidak ada data absensi untuk bulan {target_month}.", "warning")
        return redirect(url_for('dashboard_dosen'))
    # =================================================================
    # === AKHIR PERBAIKAN ===
    # =================================================================
    
    # 3. Ambil data mentah absensi dan klarifikasi
    records_raw = conn.execute(
        """
        SELECT a.*, a.rowid as id, c.file_surat_path, c.file_bukti
        FROM attendance a
        LEFT JOIN clarifications c ON a.nip = c.nip_pengaju AND date(a.tanggal) = date(c.tanggal_klarifikasi)
        WHERE a.nip = ? AND strftime('%Y-%m', a.tanggal) = ?
        ORDER BY a.tanggal DESC
        """,
        (user_nip, target_month) # <-- Variabel 'target_month' di sini SEKARANG SUDAH BENAR
    ).fetchall()
    
    conn.close()

    # 4. Proses data mentah (VERSI STABIL DENGAN PERBAIKAN FORMAT WAKTU)
    processed_records = []
    time_fmt = '%H:%M:%S.%f'  # Format dengan milidetik
    time_fmt_no_f = '%H:%M:%S' # Format cadangan tanpa milidetik

    for record in records_raw:
        rec = dict(record)
        rec['tanggal_formatted'] = datetime.strptime(rec['tanggal'], '%Y-%m-%d %H:%M:%S').strftime('%d/%m/%Y')
        jam_masuk, jam_pulang = rec.get('jam masuk'), rec.get('jam pulang')
        status, keterangan = rec.get('status'), rec.get('keterangan')
        
        # --- PERBAIKAN: Menangani jam dengan/tanpa milidetik (Lebih Kuat) ---
        try:
            rec['jam_masuk_formatted'] = datetime.strptime(jam_masuk, time_fmt).strftime('%H:%M') if jam_masuk else " - "
        except (ValueError, TypeError):
            try:
                rec['jam_masuk_formatted'] = datetime.strptime(jam_masuk, time_fmt_no_f).strftime('%H:%M') if jam_masuk else " - "
            except (ValueError, TypeError):
                rec['jam_masuk_formatted'] = " - " # Fallback jika format salah

        try:
            rec['jam_pulang_formatted'] = datetime.strptime(jam_pulang, time_fmt).strftime('%H:%M') if jam_pulang else " - "
        except (ValueError, TypeError):
            try:
                 rec['jam_pulang_formatted'] = datetime.strptime(jam_pulang, time_fmt_no_f).strftime('%H:%M') if jam_pulang else " - "
            except (ValueError, TypeError):
                 rec['jam_pulang_formatted'] = " - " # Fallback
        
        # Logika status
        if status and "Menunggu" in status:
            rec['status_text'] = 'Menunggu Persetujuan'
        elif status and "Disetujui" in status:
            rec['status_text'] = f"Disetujui - {keterangan}" if keterangan else status
        elif status and "Ditolak" in status:
            rec['status_text'] = keterangan
        elif jam_masuk and jam_pulang:
            try:
                dur = datetime.strptime(jam_pulang, time_fmt) - datetime.strptime(jam_masuk, time_fmt)
            except (ValueError, TypeError):
                try:
                    dur = datetime.strptime(jam_pulang, time_fmt_no_f) - datetime.strptime(jam_masuk, time_fmt_no_f)
                except (ValueError, TypeError):
                    dur = timedelta(seconds=0) # Fallback jika ada data jam yg error
            rec['status_text'] = 'Kehadiran Terpenuhi' if dur.total_seconds() >= 4 * 3600 else 'Kurang Dari 4 Jam'
        else:
            rec['status_text'] = 'Perlu Klarifikasi'
        processed_records.append(rec)

    # --- PERBAIKAN 2: Menyimpan file sementara di server (Solusi CPanel) ---
    
    # 1. Tentukan nama file dan path sementara
    nama_file = f"Laporan_Absensi_{user_data['nama_lengkap'].replace(' ', '_')}_{target_month}.pdf"
    
    temp_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tmp') 
    os.makedirs(temp_dir, exist_ok=True) 
    file_path = os.path.join(temp_dir, nama_file)

    # 2. Panggil fungsi generator PDF dengan 5 argumen (termasuk file_path)
    generate_laporan_absensi_pdf(user_data, atasan_data, processed_records, target_month, file_path)

    # 3. Kirim file dari direktori yang sudah disimpan
    return send_from_directory(directory=temp_dir, path=nama_file, as_attachment=True)

def generate_surat_nonfleksibel(path_penyimpanan, data_pengaju, data_atasan1, data_atasan2, tanggal_klarifikasi, jenis_klarifikasi, ttd_atasan1_path=None, ttd_atasan2_path=None):
    """
    Fungsi untuk membuat PDF surat keterangan (v4 - Bisa menambahkan gambar TTD).
    Diperbaiki untuk menangani data_atasan2=None pada alur 1-tahap (Wadir/Direktur).
    """
    try:
        # Asumsi: pdf = FPDF(...) sudah dilakukan di sini
        # (Karena saya tidak memiliki impor FPDF, saya asumsikan sudah ada di file Anda)
        pdf = FPDF(orientation='P', unit='mm', format='Legal')
        pdf.add_page()
        pdf.set_auto_page_break(auto=True, margin=20)
        pdf.set_margins(25, 20, 25)

        # --- ================================= ---
        # --- === PERUBAHAN 1: KOP SURAT DINAMIS === ---
        # --- ================================= ---
        if "Keperluan Penting" in jenis_klarifikasi:
            judul_baris_2 = 'BAGI DOSEN YANG KEPERLUAN PENTING DALAM MELAKUKAN'
        else:
            # Default (Lupa Absen)
            judul_baris_2 = 'BAGI DOSEN YANG LUPA DALAM MELAKUKAN'
        # --- ================================= ---
        
        # --- KOP SURAT (Sekarang Dinamis) ---
        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 6, 'SURAT KETERANGAN KEHADIRAN', 0, 1, 'C')
        pdf.cell(0, 6, judul_baris_2, 0, 1, 'C') # <-- Menggunakan variabel
        pdf.cell(0, 6, 'REKAM KEHADIRAN SISTEM ELEKTRONIK', 0, 1, 'C')
        pdf.set_font('Arial', '', 12)
        pdf.cell(0, 6, 'NOMOR : .................................', 0, 1, 'C')
        pdf.ln(8)

        # --- DATA ATASAN 1 ---
        pdf.multi_cell(0, 6, 'Saya yang bertanda tangan di bawah ini:', 0, 'J')
        pdf.ln(2)
        pdf.cell(10); pdf.cell(40, 6, 'Nama', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, data_atasan1['nama_lengkap'], 0, 1)
        pdf.cell(10); pdf.cell(40, 6, 'NIP', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, str(data_atasan1['nip']), 0, 1)
        pdf.cell(10); pdf.cell(40, 6, 'Pangkat/Gol', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, str(data_atasan1['pangkat_golongan']), 0, 1)
        pdf.cell(10); pdf.cell(40, 6, 'Jabatan', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, str(data_atasan1['jabatan']), 0, 1)
        pdf.cell(10); pdf.cell(40, 6, 'Unit Kerja', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, str(data_atasan1['detail jurusan']), 0, 1)
        pdf.ln(4)

        # --- DATA PENGAJU ---
        pdf.multi_cell(0, 6, 'Menyatakan dengan sesungguhnya bahwa pejabat/Dosen di bawah ini:', 0, 'J')
        pdf.ln(2)
        pdf.cell(10); pdf.cell(40, 6, 'Nama', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, data_pengaju['nama_lengkap'], 0, 1)
        pdf.cell(10); pdf.cell(40, 6, 'NIP', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, str(data_pengaju['nip']), 0, 1)
        pdf.cell(10); pdf.cell(40, 6, 'Pangkat/Gol', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, str(data_pengaju['pangkat_golongan']), 0, 1)
        pdf.cell(10); pdf.cell(40, 6, 'Jabatan', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, str(data_pengaju['jabatan']), 0, 1)
        pdf.cell(10); pdf.cell(40, 6, 'Unit Kerja', 0, 0); pdf.cell(5, 6, ':', 0, 0); pdf.cell(0, 6, str(data_pengaju['detail jurusan']), 0, 1)
        pdf.ln(4)
        
        # KODE PERBAIKAN
        tgl_obj = datetime.strptime(tanggal_klarifikasi, '%Y-%m-%d %H:%M:%S')
        hari_dict = {"Monday": "Senin", "Tuesday": "Selasa", "Wednesday": "Rabu", "Thursday": "Kamis", "Friday": "Jumat", "Saturday": "Sabtu", "Sunday": "Minggu"}

        # Atur locale ke English (US) untuk mendapatkan nama hari dalam bahasa Inggris
        import locale
        try:
            locale.setlocale(locale.LC_TIME, 'en_US.UTF-8')
        except locale.Error:
            locale.setlocale(locale.LC_TIME, 'English_United States.1252') # Fallback untuk Windows
        nama_hari_english = tgl_obj.strftime('%A')

        # Kembalikan locale ke default sistem
        locale.setlocale(locale.LC_TIME, '') 
        nama_hari = hari_dict.get(nama_hari_english, '-')

        # --- ======================================== ---
        # --- === PERUBAHAN 2: ISI PERNYATAAN DINAMIS === ---
        # --- ======================================== ---
        tanggal_format = tgl_obj.strftime('%d-%m-%Y')
        
        # 1. Tentukan Waktu Kejadian (Masuk/Pulang)
        # Ini sekarang bekerja karena stringnya berisi "Masuk" atau "Pulang"
        if "Masuk" in jenis_klarifikasi:
            waktu_kejadian = "masuk"
        else:
            waktu_kejadian = "pulang" # Default untuk semua yang mengandung "Pulang"

        # 2. Tentukan Teks Alasan
        if "Keperluan Penting" in jenis_klarifikasi:
            # Pisahkan string "Keperluan Penting...: Detail..."
            parts = jenis_klarifikasi.split(':', 1)
            detail_alasan = ""
            if len(parts) > 1 and parts[1].strip(): # Cek jika ada detail
                detail_alasan = f"({parts[1].strip()})"
            
            alasan_text = f"keperluan penting {detail_alasan}"
        else:
            # Ini adalah default untuk "Lupa Absen"
            alasan_text = "lupa"
        # --- ================================== ---

        pernyataan_text = (f"Pada hari {nama_hari} tanggal {tanggal_format} benar-benar hadir dan "
                           f"masuk kerja sesuai dengan ketentuan jam kerja tetapi tidak melakukan "
                           f"rekam kehadiran sistem elektronik pada waktu {waktu_kejadian} "
                           f"dengan alasan {alasan_text}.")
        # --- ======================================== ---
        
        pdf.multi_cell(0, 6, pernyataan_text, 0, 'J')
        pdf.ln(4)
        paragraf_penutup = ("Surat pernyataan ini saya buat dengan sesungguhnya dengan mengingat sumpah jabatan, dan apabila dikemudian hari, isi pernyataan ini ternyata tidak benar, yang mengakibatkan kerugian Negara, maka saya bersedia menanggung kerugian tersebut dan dikenakan sanksi sesuai Peraturan Pemerintah Nomor 53 Tahun 2010 tentang Disiplin Pegawai Negeri Sipil dan Peraturan Pemerintah Nomor 94 Tahun 2021 tentang Disiplin Pegawai Negeri Sipil serta Permendikbudristek Nomor 13 Tahun 2023 tentang Disiplin Pegawai Pemerintah Dengan Perjanjian Kerja di Kemendibudristek.")
        pdf.multi_cell(0, 6, paragraf_penutup, 0, 'J')
        pdf.ln(4)
        pdf.multi_cell(0, 6, 'Demikian untuk dipergunakan sebagaimana mestinya.', 0, 'J')

        # --- AREA TANDA TANGAN (REVISI PENUH) ---
        pdf.ln(5)
        y_sebelum_ttd = pdf.get_y()
        x_atasan2 = 35 # Kolom Kiri
        x_atasan1 = pdf.w - 85 # Kolom Kanan

        # Menentukan posisi Y awal
        pdf.set_y(y_sebelum_ttd)

        # 1. JUDUL BARIS ATAS (Mengetahui di Kiri, Tanggal di Kanan)
        
        # Kolom Kiri hanya dicetak jika ada Atasan 2 (proses 2 tahap)
        if data_atasan2:
            pdf.set_x(x_atasan2); pdf.cell(60, 6, 'Mengetahui,', 0, 0, 'C')
        else:
            # Jika 1 tahap, biarkan kosong di kiri untuk alignment
            pdf.set_x(x_atasan2); pdf.cell(60, 6, '', 0, 0, 'C')

        pdf.set_x(x_atasan1); pdf.cell(60, 6, f"Tanjung Pati, .......................", 0, 1, 'C')
        y_setelah_baris_pertama = pdf.get_y()
        
        y_pos_setelah_jabatan2 = y_setelah_baris_pertama # Default Y untuk kolom kiri

        # 2. CETAK JABATAN ATASAN 2 (KIRI) - AMAN
        if data_atasan2:
            # Jika ada Atasan 2, cetak jabatan Atasan 2
            pdf.set_x(x_atasan2); pdf.multi_cell(60, 6, str(data_atasan2['jabatan']), 0, 'C')
            y_pos_setelah_jabatan2 = pdf.get_y()
        
        # 3. CETAK JABATAN ATASAN 1 (KANAN) - AMAN
        pdf.set_y(y_setelah_baris_pertama); pdf.set_x(x_atasan1)
        pdf.multi_cell(60, 6, str(data_atasan1['jabatan']), 0, 'C')
        y_pos_setelah_jabatan1 = pdf.get_y()


        # 4. PEMBUBUHAN TANDA TANGAN
        
        # Tanda tangan Atasan 2 (Kiri) - AMAN
        if data_atasan2 and ttd_atasan2_path and os.path.exists(ttd_atasan2_path):
            pdf.image(ttd_atasan2_path, x=x_atasan2 + 10, y=y_pos_setelah_jabatan2 + 5, w=40)
        
        # Tanda tangan Atasan 1 (Kanan) - AMAN
        if ttd_atasan1_path and os.path.exists(ttd_atasan1_path):
            pdf.image(ttd_atasan1_path, x=x_atasan1 + 10, y=y_pos_setelah_jabatan1 + 5, w=40)


        # 5. CETAK NAMA DAN NIP
        posisi_y_nama = max(y_pos_setelah_jabatan1, y_pos_setelah_jabatan2) + 20

        # Kolom KIRI (Atasan 2) - AMAN
        if data_atasan2:
            pdf.set_y(posisi_y_nama); pdf.set_x(x_atasan2)
            pdf.set_font('Arial', 'B', 12)
            pdf.cell(60, 6, str(data_atasan2['nama_lengkap']), 0, 1, 'C')
            pdf.set_x(x_atasan2); pdf.set_font('Arial', '', 12)
            pdf.cell(60, 6, f"NIP. {str(data_atasan2['nip'])}", 0, 1, 'C')
        
        # Kolom KANAN (Atasan 1) - AMAN
        pdf.set_y(posisi_y_nama); pdf.set_x(x_atasan1)
        pdf.set_font('Arial', 'B', 12)
        pdf.cell(60, 6, str(data_atasan1['nama_lengkap']), 0, 1, 'C')
        pdf.set_x(x_atasan1); pdf.set_font('Arial', '', 12)
        pdf.cell(60, 6, f"NIP. {str(data_atasan1['nip'])}", 0, 1, 'C')

        # --- AREA KETERANGAN ---
        pdf.ln(10)
        pdf.set_font('Arial', 'B', 10)
        pdf.cell(0, 5, 'Keterangan:', 0, 1)
        pdf.set_font('Arial', '', 10)
        pdf.multi_cell(0, 5, '- Disampaikan selambat-lambatnya 5 hari kerja sejak tanggal kejadian (pasal 3 ayat (13))\n- Maksimal 4 kali/bulan (Pasal 7 ayat (2))', 0, 'J')

        pdf.output(path_penyimpanan)
        return True
        
    except Exception as e:
        print(f"ERROR saat generate PDF: {e}")
        # Cetak traceback agar Anda bisa melihat baris kode errornya
        traceback.print_exc() 
        return False

@app.route('/submit_klarifikasi', methods=['POST'])
def submit_klarifikasi():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    user_nip = session['user_id']
    BASE_UPLOAD_DIR = app.config['UPLOAD_FOLDER'] # Path Absolut ke folder uploads
    
    user_data = conn.execute("SELECT * FROM users WHERE nip = ?", (user_nip,)).fetchone()
    
    # Cek Atasan, kecuali jika pengaju adalah Direktur
    if user_data['role'] != 'Direktur' and (not user_data or not user_data['id_atasan']):
        flash('Proses Gagal: Atasan Anda tidak terdaftar di sistem.', 'danger')
        conn.close()
        return redirect(request.referrer)
    
    # Ambil ID Atasan Pertama (bisa jadi NIP Direktur itu sendiri)
    id_atasan_pertama = user_data['id_atasan'] or user_nip # Jika tidak ada atasan (Direktur), anggap atasan pertama adalah dirinya sendiri
    id_atasan_kedua = None
    user_role = user_data['role']
    
    # --- 1. MENENTUKAN APPROVER KEDUA BERDASARKAN ROLE (LOGIKA ALUR TAHAP 2) ---
    target_atasan2_role = None
    
    # Kelompok 1: Dosen, Sekjur -> Approver Final Wadir1
    if user_role in ['Dosen', 'Sekjur']:
        target_atasan2_role = 'Wadir1'

    # Kelompok 2: Kajur, UP3M, P3M, PP, TIK -> Approver Final Direktur
    elif user_role in ['Kajur', 'UP3M', 'P3M', 'PP', 'TIK']:
        target_atasan2_role = 'Direktur'
    
    # Pengecualian: Jika pengaju adalah Wadir/Direktur, id_atasan_kedua tetap None
    # dan proses dianggap 1 tahap (Approver 1 sudah Final).
    
    if target_atasan2_role:
        # Mencari NIP Wadir/Direktur yang pertama ditemukan dengan role target
        atasan2_data_raw = conn.execute("SELECT nip FROM users WHERE role = ? LIMIT 1", (target_atasan2_role,)).fetchone()
        if atasan2_data_raw:
            id_atasan_kedua = atasan2_data_raw['nip']
    
    atasan1_data = conn.execute("SELECT * FROM users WHERE nip = ?", (id_atasan_pertama,)).fetchone()
    atasan2_data = None
    if id_atasan_kedua:
        atasan2_data = conn.execute("SELECT * FROM users WHERE nip = ?", (id_atasan_kedua,)).fetchone()

    # --- 2. LOGIKA PENAMAAN FILE BARU DAN PATH ---
    
    record_ids = request.form.getlist('record_ids')
    
    # Ambil tanggal klarifikasi pertama
    tanggal_klarifikasi_raw = conn.execute("SELECT tanggal FROM attendance WHERE rowid = ?", (record_ids[0],)).fetchone()['tanggal']
    tanggal_klarifikasi_str = datetime.strptime(tanggal_klarifikasi_raw, '%Y-%m-%d %H:%M:%S').strftime('%Y%m%d')

    kategori_surat = request.form.get('kategori_surat')
    jenis_surat_form = request.form.get('jenis_surat')
    
    # --- ================================== ---
    # --- === PERUBAHAN LOGIKA JENIS SURAT === ---
    # --- ================================== ---
    if 'Keperluan Penting' in jenis_surat_form:
        # Tangkap detail dari textbox "Keperluan Penting" yang baru
        detail = request.form.get('detail_keperluan_penting', '')
        # Gabungkan: "Keperluan Penting Pulang: Menghadiri Undangan..."
        jenis_surat = f"{jenis_surat_form}: {detail}"
        
    elif jenis_surat_form == 'Tugas Lainnya':
        detail_tugas = request.form.get('detail_tugas_lainnya', '')
        jenis_surat = f"Tugas Lainnya: {detail_tugas}"
        
    else:
        # Ini akan menangani "Lupa Absen Masuk" dan "Lupa Absen Pulang"
        jenis_surat = jenis_surat_form
    # --- ================================== ---
    # --- === AKHIR PERUBAHAN LOGIKA       === ---
    # --- ================================== ---

    # Buat string aman untuk nama file
    jenis_surat_safe = secure_filename(jenis_surat.replace(' ', '-').replace(':', ''))
    nama_safe = secure_filename(session['user_name'].replace('.', '').replace(',', '').replace(' ', '-'))
    
    file_bukti_path = None # Path Relatif (untuk Database)
    file_surat_path = None # Path Relatif (untuk Database)
    
    # Variabel status untuk INSERT ke DB
    status_awal_klarifikasi = 'Diajukan'
    status_final_klarifikasi = None
    approver_sekarang = id_atasan_pertama
    ttd_file_path_db = None
    
    is_auto_approved = user_role == 'Direktur' and kategori_surat == 'Non Fleksibel'

    # --- 3. PROSES KATEGORI FLEKSIBEL (UPLOAD BUKTI) ---
    if kategori_surat == 'Fleksibel':
        # Tentukan NAMA SUBFOLDER dan JALUR FISIK USER
        SUBFOLDER_NAME = UPLOAD_SUBFOLDERS['bukti']
        USER_DIR_FULL_PATH = os.path.join(BASE_UPLOAD_DIR, SUBFOLDER_NAME, user_nip)
        
        # Buat folder NIP jika belum ada
        if not os.path.exists(USER_DIR_FULL_PATH):
            os.makedirs(USER_DIR_FULL_PATH)

        if 'file_bukti' in request.files:
            file = request.files['file_bukti']
            if file and file.filename != '':
                timestamp = datetime.now().strftime('%H%M%S')
                ext = os.path.splitext(file.filename)[1] 
                
                # Buat nama file baru yang informatif
                filename_baru = f"{user_nip}-{nama_safe}-{tanggal_klarifikasi_str}-{jenis_surat_safe}-{timestamp}{ext}"
                
                # Lokasi penyimpanan fisik (FULL PATH)
                file_bukti_path_full = os.path.join(USER_DIR_FULL_PATH, filename_baru) 
                
                # SIMPAN FILE FISIK
                file.save(file_bukti_path_full)
                
                # SIMPAN PATH RELATIF UNTUK DATABASE
                file_bukti_path = os.path.join(SUBFOLDER_NAME, user_nip, filename_baru) 

    # --- 4. PROSES KATEGORI NON FLEKSIBEL (GENERATE SURAT) ---
    elif kategori_surat == 'Non Fleksibel':
        
        # Tentukan NAMA SUBFOLDER dan JALUR FISIK USER
        SUBFOLDER_NAME = UPLOAD_SUBFOLDERS['surat']
        USER_DIR_FULL_PATH = os.path.join(BASE_UPLOAD_DIR, SUBFOLDER_NAME, user_nip)
        
        # Buat folder NIP jika belum ada
        if not os.path.exists(USER_DIR_FULL_PATH):
            os.makedirs(USER_DIR_FULL_PATH)
            
        # Buat nama file baru yang informatif
        timestamp = datetime.now().strftime('%H%M%S')
        nama_file_surat = f"{user_nip}-{nama_safe}-{tanggal_klarifikasi_str}-{jenis_surat_safe}-{timestamp}.pdf"
        file_surat_path_full = os.path.join(USER_DIR_FULL_PATH, nama_file_surat)
        file_surat_path = os.path.join(SUBFOLDER_NAME, user_nip, nama_file_surat) # Path Relatif DB

        # --- LOGIKA OTOMATIS FINAL UNTUK DIREKTUR (Permintaan Khusus) ---
        if is_auto_approved:
            # 1. Tentukan status langsung FINAL
            status_awal_klarifikasi = 'Final' 
            status_final_klarifikasi = 'Final Disetujui (pyb)'
            approver_sekarang = None
            id_atasan_kedua = None 
            
            # 2. Ambil path TTD Direktur
            direktur_data = conn.execute("SELECT * FROM users WHERE nip = ?", (user_nip,)).fetchone()
            if not direktur_data or not direktur_data['path_tanda_tangan']:
                flash('Gagal membuat surat: Tanda tangan Direktur belum diatur Admin.', 'error')
                conn.close()
                return redirect(request.referrer)
                
            ttd_relative_path = os.path.join(UPLOAD_SUBFOLDERS['ttd'], direktur_data['path_tanda_tangan'])
            ttd_absolute_path = os.path.join(BASE_UPLOAD_DIR, ttd_relative_path)
            ttd_file_path_db = ttd_relative_path # Simpan ke DB

            # 3. GENERATE PDF FINAL dengan TTD Direktur (1-tahap)
            generate_surat_nonfleksibel(
                path_penyimpanan=file_surat_path_full,
                data_pengaju=user_data,
                data_atasan1=direktur_data, # Direktur bertindak sebagai Atasan 1 (Approver Final)
                data_atasan2=None, 
                tanggal_klarifikasi=tanggal_klarifikasi_raw,
                jenis_klarifikasi=jenis_surat,
                ttd_atasan1_path=ttd_absolute_path # TTD Direktur dibubuhkan langsung
            )
            flash('Klarifikasi Non Fleksibel telah disetujui final otomatis.', 'success')
            
        # --- LOGIKA STANDAR UNTUK ROLE LAIN (Dosen, Kajur, Wadir, dll.) ---
        else: 
            # LOGIKA VALIDASI SAMA SEPERTI SEBELUMNYA (dipertahankan)
            is_two_step = user_role not in ['Wadir1', 'Wadir2', 'Wadir3', 'Direktur']
            
            if is_two_step:
                if not all([atasan1_data, atasan2_data, user_data['pangkat_golongan'], user_data['jabatan']]):
                    flash('Gagal membuat surat: Data Pangkat/Jabatan atau Atasan tidak lengkap. Hubungi Admin.', 'error')
                    conn.close()
                    return redirect(url_for('dashboard_dosen'))
            else: # Wadir (1-tahap)
                if not all([atasan1_data, user_data['pangkat_golongan'], user_data['jabatan']]):
                    flash('Gagal membuat surat: Data Pangkat/Jabatan atau Atasan tidak lengkap. Hubungi Admin.', 'error')
                    conn.close()
                    return redirect(url_for('dashboard_dosen'))
                # Reset Atasan Kedua untuk memastikan proses 1-tahap
                id_atasan_kedua = None 
                atasan2_data = None 

            # Panggil fungsi PDF tanpa TTD (untuk menunggu persetujuan)
            generate_surat_nonfleksibel(
                path_penyimpanan=file_surat_path_full,
                data_pengaju=user_data,
                data_atasan1=atasan1_data,
                data_atasan2=atasan2_data,
                tanggal_klarifikasi=tanggal_klarifikasi_raw,
                jenis_klarifikasi=jenis_surat
            )
            flash('Klarifikasi berhasil diajukan.', 'success')
            
    # --- 5. INSERT ATAU UPDATE KE DATABASE ---
    submission_id = str(uuid.uuid4()) # ID baru selalu dibuat untuk setiap pengajuan

    for record_id in record_ids:
        attendance_record = conn.execute("SELECT tanggal FROM attendance WHERE rowid = ?", (record_id,)).fetchone()
        if not attendance_record:
            continue

        # Cek apakah ada klarifikasi yang ditolak untuk tanggal ini
        existing_rejected = conn.execute(
            """
            SELECT id FROM clarifications 
            WHERE nip_pengaju = ? AND tanggal_klarifikasi = ? AND status_persetujuan = 'Ditolak'
            """,
            (user_nip, attendance_record['tanggal'])
        ).fetchone()

        if existing_rejected:
            # JIKA ADA, LAKUKAN UPDATE pada record lama, TAPI DENGAN submission_id BARU
            conn.execute(
                """
                UPDATE clarifications SET
                    submission_id = ?, -- Berikan ID baru
                    kategori_surat = ?,
                    jenis_surat = ?,
                    nip_approver_sekarang = ?,
                    status_persetujuan = ?,
                    status_final = ?,
                    nip_approver_kedua = ?,
                    file_bukti = ?,
                    file_surat_path = ?,
                    file_tanda_tangan = NULL, -- Reset TTD
                    catatan_revisi = NULL -- Hapus catatan penolakan lama
                WHERE id = ? 
                """,
                (
                    submission_id, # <- ID BARU
                    kategori_surat, jenis_surat,
                    approver_sekarang, status_awal_klarifikasi, status_final_klarifikasi,
                    id_atasan_kedua,
                    file_bukti_path, file_surat_path,
                    existing_rejected['id'] # <- Targetkan baris spesifik
                )
            )
            
        else:
            # JIKA TIDAK ADA (pengajuan normal), LAKUKAN INSERT
            conn.execute(
                """
                INSERT INTO clarifications (
                    nip_pengaju, nama_lengkap, jurusan, tanggal_klarifikasi, 
                    kategori_surat, jenis_surat, nip_approver_sekarang, status_persetujuan, status_final,
                    nip_approver_kedua, file_bukti, file_surat_path, submission_id, file_tanda_tangan
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    user_nip, session['user_name'], session['user_jurusan'], 
                    attendance_record['tanggal'], kategori_surat, jenis_surat, 
                    approver_sekarang, status_awal_klarifikasi, status_final_klarifikasi,
                    id_atasan_kedua, 
                    file_bukti_path, file_surat_path,
                    submission_id, ttd_file_path_db
                )
            )

        # Update status di tabel attendance (kode ini tetap sama)
        if status_awal_klarifikasi == 'Final':
            conn.execute("UPDATE attendance SET status = 'Disetujui', keterangan = ? WHERE rowid = ?", (jenis_surat, record_id,))
        else:
            # Status "Ditolak" akan ditimpa kembali menjadi "Menunggu Persetujuan"
            conn.execute("UPDATE attendance SET status = 'Menunggu Persetujuan' WHERE rowid = ?", (record_id,))

    conn.commit()
    
    # Notifikasi hanya dikirim jika prosesnya TIDAK otomatis final
    if status_awal_klarifikasi != 'Final':
        try:
            send_push_notification(
                target_nip=id_atasan_pertama,
                title="Pengajuan Klarifikasi Baru",
                body=f"Ada pengajuan baru dari {session['user_name']}. Mohon segera ditinjau.",
                url="/dashboard_kajur"
            )
        except Exception as e:
            print(f"GAGAL MENGIRIM NOTIFIKASI (submit_klarifikasi): {e}")
            
    conn.close()
    
    # Pesan sukses sudah diatur di blok di atas, jadi hapus pesan default di bawah:
    # flash('Klarifikasi berhasil diajukan.', 'success')
    
    return redirect(url_for('dashboard_dosen'))

@app.route('/proses_klarifikasi', methods=['POST'])
def proses_klarifikasi():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    submission_id = request.form.get('submission_id')
    action = request.form.get('action')
    approver_nip = session.get('user_id') # NIP approver yang sedang login (misal: Sekjur)
    user_role = session.get('user_role', 'Atasan')

    conn = get_db_connection()
    BASE_UPLOAD_DIR = app.config['UPLOAD_FOLDER'] 
    
    klarifikasi_group = conn.execute("SELECT * FROM clarifications WHERE submission_id = ?", (submission_id,)).fetchall()

    if not klarifikasi_group:
        flash("Grup klarifikasi tidak ditemukan.", "danger")
        conn.close()
        return redirect(request.referrer)

    klarifikasi_utama = klarifikasi_group[0]
    nip_pengaju = klarifikasi_utama['nip_pengaju']
    id_atasan_kedua = klarifikasi_utama['nip_approver_kedua']
    
    pengaju_data = conn.execute("SELECT * FROM users WHERE nip = ?", (nip_pengaju,)).fetchone()
    atasan2_data = conn.execute("SELECT * FROM users WHERE nip = ?", (id_atasan_kedua,)).fetchone() if id_atasan_kedua else None

    # --- Variabel Atasan 1 akan kita isi secara dinamis nanti ---
    atasan1_data = None

    if action == 'setuju':
        if klarifikasi_utama['kategori_surat'] == 'Non Fleksibel':
            approver_data = conn.execute("SELECT * FROM users WHERE nip = ?", (approver_nip,)).fetchone()
            if not approver_data or not approver_data['path_tanda_tangan']:
                flash(f"Aksi gagal: Tanda tangan untuk {approver_data['nama_lengkap']} belum diatur Admin.", "error")
                conn.close()
                return redirect(request.referrer)
                
            ttd_relative_path = os.path.join(UPLOAD_SUBFOLDERS['ttd'], approver_data['path_tanda_tangan'])
            ttd_absolute_path = os.path.join(BASE_UPLOAD_DIR, ttd_relative_path)
            pdf_absolute_path = os.path.join(BASE_UPLOAD_DIR, klarifikasi_utama['file_surat_path'])
            
            # KONDISI 1: Proses 2-TAHAP (Aksi oleh Sekjur/Kajur)
            if id_atasan_kedua and klarifikasi_utama['status_persetujuan'] == 'Diajukan':
                try:
                    generate_surat_nonfleksibel(
                        path_penyimpanan=pdf_absolute_path, data_pengaju=pengaju_data,
                        data_atasan1=approver_data, # PENTING: Gunakan data approver yg login (Sekjur)
                        data_atasan2=atasan2_data, 
                        tanggal_klarifikasi=klarifikasi_utama['tanggal_klarifikasi'], 
                        jenis_klarifikasi=klarifikasi_utama['jenis_surat'], 
                        ttd_atasan1_path=ttd_absolute_path, ttd_atasan2_path=None)
                    
                    status_final_text = f"Diteruskan ({user_role} Setuju), Menunggu {atasan2_data['role'] if atasan2_data else 'Final'}"
                    
                    # ================== PERUBAHAN 1: SIMPAN NIP APPROVER PERTAMA ==================
                    conn.execute(
                        """UPDATE clarifications SET 
                           status_persetujuan = 'Disetujui_Atasan_1', 
                           status_final = ?, 
                           file_tanda_tangan = ?, 
                           nip_approver_sekarang = ?,
                           nip_approver_satu = ? 
                           WHERE submission_id = ?""",
                        (status_final_text, ttd_relative_path, id_atasan_kedua, approver_nip, submission_id) 
                    )
                    # =============================================================================
                    
                    conn.commit()
                    flash('Surat telah ditandatangani dan diteruskan ke Atasan Final.', 'success')
                    send_push_notification(target_nip=id_atasan_kedua, title="Tugas Persetujuan Klarifikasi", body=f"Ada pengajuan dari {klarifikasi_utama['nama_lengkap']} yang perlu persetujuan final.")
                except Exception as e:
                    app.logger.error(f"Gagal generate TTD A1: {e}")
                    flash(f"Gagal generate TTD Atasan 1. Hubungi Admin.", "danger")

            # KONDISI 2: Proses FINAL
            elif not id_atasan_kedua or klarifikasi_utama['status_persetujuan'] == 'Disetujui_Atasan_1':
                try:
                    ttd_a1_path, ttd_a2_path = None, None
                    
                    # ================== PERUBAHAN 2: AMBIL DATA ATASAN 1 YANG SEBENARNYA ==================
                    if not id_atasan_kedua: # Proses 1-Tahap, Atasan 1 adalah approver saat ini
                        atasan1_data = approver_data
                        ttd_a1_path = ttd_absolute_path
                    else: # Proses 2-Tahap, ambil NIP Atasan 1 dari kolom baru
                        nip_approver_satu_aktual = klarifikasi_utama['nip_approver_satu']
                        atasan1_data = conn.execute("SELECT * FROM users WHERE nip = ?", (nip_approver_satu_aktual,)).fetchone()
                        
                        # Siapkan path TTD
                        atasan1_ttd_relative_path = klarifikasi_utama['file_tanda_tangan']
                        ttd_a1_path = os.path.join(BASE_UPLOAD_DIR, atasan1_ttd_relative_path)
                        ttd_a2_path = ttd_absolute_path
                    # =====================================================================================

                    generate_surat_nonfleksibel(
                        path_penyimpanan=pdf_absolute_path, data_pengaju=pengaju_data,
                        data_atasan1=atasan1_data, # Menggunakan data atasan 1 yang benar
                        data_atasan2=atasan2_data,
                        tanggal_klarifikasi=klarifikasi_utama['tanggal_klarifikasi'], jenis_klarifikasi=klarifikasi_utama['jenis_surat'],
                        ttd_atasan1_path=ttd_a1_path, ttd_atasan2_path=ttd_a2_path)

                    # Update DB (Logika ini tetap sama)
                    if not id_atasan_kedua:
                        conn.execute("UPDATE clarifications SET status_persetujuan = 'Final', status_final = ?, file_tanda_tangan = ?, nip_approver_sekarang = NULL WHERE submission_id = ?", (f"Disetujui oleh {user_role}", ttd_relative_path, submission_id))
                    else:
                        conn.execute("UPDATE clarifications SET status_persetujuan = 'Final', status_final = 'Disetujui Final (pyb)', file_tanda_tangan_kedua = ?, nip_approver_sekarang = NULL WHERE submission_id = ?", (ttd_relative_path, submission_id))
                    
                    for klarifikasi in klarifikasi_group:
                        tgl_klar_obj = datetime.strptime(klarifikasi['tanggal_klarifikasi'], '%Y-%m-%d %H:%M:%S')
                        conn.execute("UPDATE attendance SET status = 'Disetujui', keterangan = ? WHERE nip = ? AND date(tanggal) = date(?) AND status = 'Menunggu Persetujuan'",
                                     (klarifikasi['jenis_surat'], nip_pengaju, tgl_klar_obj.strftime('%Y-%m-%d')))
                    
                    conn.commit()
                    flash('Pengajuan telah disetujui final. Surat berhasil dibuat.', 'success')
                    send_push_notification(target_nip=nip_pengaju, title="Pengajuan Klarifikasi Disetujui", body=f"Pengajuan Anda ({klarifikasi_utama['jenis_surat']}) telah disetujui final.")
                except Exception as e:
                    app.logger.error(f"Gagal generate PDF Final: {e}")
                    flash(f"Gagal membuat surat final. Hubungi Admin.", "danger")
        
        # ... (Logika untuk 'Fleksibel' dan 'tolak' tetap sama, tidak perlu diubah) ...
        else: # Untuk Kategori Fleksibel
            status_final_text = f"Disetujui oleh {user_role}"
            conn.execute("UPDATE clarifications SET status_persetujuan = 'Final', status_final = ?, nip_approver_sekarang = NULL WHERE submission_id = ?", (status_final_text, submission_id))
            for klarifikasi in klarifikasi_group:
                tgl_klar_obj = datetime.strptime(klarifikasi['tanggal_klarifikasi'], '%Y-%m-%d %H:%M:%S')
                conn.execute("UPDATE attendance SET status = 'Disetujui', keterangan = ? WHERE nip = ? AND date(tanggal) = date(?) AND status = 'Menunggu Persetujuan'", (klarifikasi['jenis_surat'], nip_pengaju, tgl_klar_obj.strftime('%Y-%m-%d')))
            conn.commit()
            flash('Pengajuan Fleksibel telah disetujui.', 'success')
            send_push_notification(target_nip=nip_pengaju, title="Pengajuan Klarifikasi Disetujui", body=f"Pengajuan Fleksibel Anda ({klarifikasi_utama['jenis_surat']}) telah disetujui.")
            
    elif action == 'tolak':
        alasan = request.form.get('alasan_penolakan', 'Ditolak oleh Atasan') 
        conn.execute("UPDATE clarifications SET status_persetujuan = 'Ditolak', status_final = 'Ditolak', catatan_revisi = ?, nip_approver_sekarang = NULL WHERE submission_id = ?", (alasan, submission_id))
        for klarifikasi in klarifikasi_group:
            tgl_klar_obj = datetime.strptime(klarifikasi['tanggal_klarifikasi'], '%Y-%m-%d %H:%M:%S')
            keterangan_baru = f"Ditolak {user_role} - {alasan}"
            conn.execute("UPDATE attendance SET status = 'Ditolak', keterangan = ? WHERE nip = ? AND date(tanggal) = date(?)", (keterangan_baru, nip_pengaju, tgl_klar_obj.strftime('%Y-%m-%d')))
        conn.commit()
        send_push_notification(target_nip=nip_pengaju, title="Pengajuan Klarifikasi Ditolak", body=f"Pengajuan Anda ditolak oleh {user_role} dengan alasan: {alasan}")
        flash('Pengajuan telah ditolak.', 'info')

    conn.close()
    return redirect(request.referrer)
            
@app.route('/dashboard_sekjur')
def dashboard_sekjur():
    """
    Menampilkan dasbor untuk Sekretaris Jurusan (Sekjur).
    Dasbor ini mencerminkan data milik Kajur atasannya,
    namun menggunakan struktur data dan query yang baru.
    """
    # Validasi sesi dan peran pengguna
    if 'user_role' not in session or session['user_role'] != 'Sekjur':
        return redirect(url_for('login'))

    conn = get_db_connection()
    sekjur_nip = session['user_id']
    
    # 1. Cari NIP atasan (Kajur), ini logika dari skrip lama Anda
    atasan_data = conn.execute("SELECT id_atasan FROM users WHERE nip = ?", (sekjur_nip,)).fetchone()
    
    # Jika atasan tidak ditemukan, redirect dengan pesan error
    if not atasan_data or not atasan_data['id_atasan']:
        conn.close()
        flash("Atasan (Kajur) untuk Anda tidak terdaftar. Silakan hubungi admin.", "danger")
        return redirect(url_for('login')) # Atau ke halaman lain yang sesuai
        
    kajur_nip = atasan_data['id_atasan']
    
    # 2. Ambil data mentah menggunakan NIP KAJUR, tapi dengan query BARU Anda
    pending_approvals_raw = conn.execute(
        """
        SELECT c.*, u.nama_lengkap 
        FROM clarifications c 
        JOIN users u ON c.nip_pengaju = u.nip 
        WHERE c.nip_approver_sekarang = ? 
        ORDER BY c.tanggal_pengajuan DESC, c.submission_id
        """, 
        (kajur_nip,)  # <- PENTING: Menggunakan NIP Kajur di sini
    ).fetchall()

    # 3. Lakukan proses PENGELOMPOKAN data, sama persis seperti di dashboard_kajur
    grouped_records = {}
    for record in pending_approvals_raw:
        record_dict = dict(record)
        sub_id = record_dict.get('submission_id')
        if not sub_id:
            sub_id = f"individual_{record_dict['id']}"
        if sub_id not in grouped_records:
            grouped_records[sub_id] = {
                'submission_id': sub_id, 'tanggal_pengajuan': record_dict['tanggal_pengajuan'],
                'nama_lengkap': record_dict['nama_lengkap'], 'jenis_surat': record_dict['jenis_surat'],
                'kategori_surat': record_dict['kategori_surat'], 'file_bukti': record_dict['file_bukti'],
                'file_surat_path': record_dict['file_surat_path'],
                'nama_file_surat': os.path.basename(record_dict['file_surat_path']) if record_dict.get('file_surat_path') else None,
                'id_internal_pertama': record_dict['id'], 'tanggal_klarifikasi_list': []
            }
        grouped_records[sub_id]['tanggal_klarifikasi_list'].append(record_dict['tanggal_klarifikasi'])
    final_records = list(grouped_records.values())

    # 4. Ambil daftar dosen bawahan KAJUR
    bawahan_list = conn.execute(
        "SELECT * FROM users WHERE id_atasan = ? ORDER BY nama_lengkap", 
        (kajur_nip,)  # <- PENTING: Menggunakan NIP Kajur juga di sini
    ).fetchall()
    
    conn.close()
    
    # 5. Render template BARU untuk sekjur dengan data yang sudah diproses
    return render_template('dashboard_sekjur.html', records_approval=final_records, dosen_list=bawahan_list)

@app.route('/dashboard_kajur')
def dashboard_kajur():
    """
    Menampilkan dasbor untuk Ketua Jurusan (Kajur).
    Fungsi ini mengambil daftar pengajuan klarifikasi yang menunggu
    persetujuan dari Kajur dan daftar dosen bawahannya.
    """
    # 1. Validasi sesi dan peran pengguna
    if 'user_role' not in session or session['user_role'] not in ['Kajur', 'Sekjur']:
        return redirect(url_for('login'))

    # 2. Inisialisasi koneksi database dan ambil NIP user
    conn = get_db_connection()
    user_nip = session['user_id']
    
    # 3. Ambil semua data mentah yang perlu disetujui oleh Kajur saat ini
    pending_approvals_raw = conn.execute(
        """
        SELECT c.*, u.nama_lengkap 
        FROM clarifications c 
        JOIN users u ON c.nip_pengaju = u.nip 
        WHERE c.nip_approver_sekarang = ? 
        ORDER BY c.tanggal_pengajuan DESC, c.submission_id
        """, 
        (user_nip,)
    ).fetchall()

    # --- DEBUGGING DITAMBAHKAN DI SINI ---
    print(f"Hasil Query: Ditemukan {len(pending_approvals_raw)} pengajuan.")
    if pending_approvals_raw:
        print("Data mentah dari DB:", [dict(row) for row in pending_approvals_raw])
    # --- AKHIR DEBUGGING ---

    # 4. Proses pengelompokan data berdasarkan submission_id
    grouped_records = {}
    for record in pending_approvals_raw:
        record_dict = dict(record)
        sub_id = record_dict.get('submission_id')

        # Jika submission_id tidak ada (untuk data lama), buat ID unik sementara
        if not sub_id:
            sub_id = f"individual_{record_dict['id']}"

        # Jika grup untuk submission_id ini belum ada, buat entri baru
        if sub_id not in grouped_records:
            grouped_records[sub_id] = {
                'submission_id': sub_id,
                'tanggal_pengajuan': record_dict['tanggal_pengajuan'],
                'nama_lengkap': record_dict['nama_lengkap'],
                'jenis_surat': record_dict['jenis_surat'],
                'kategori_surat': record_dict['kategori_surat'],
                'file_bukti': record_dict['file_bukti'],
                'file_surat_path': record_dict['file_surat_path'],
                'nama_file_surat': os.path.basename(record_dict['file_surat_path']) if record_dict.get('file_surat_path') else None,
                'id_internal_pertama': record_dict['id'],
                'tanggal_klarifikasi_list': []
            }
        
        # Tambahkan tanggal klarifikasi ke dalam list grup yang sesuai
        grouped_records[sub_id]['tanggal_klarifikasi_list'].append(record_dict['tanggal_klarifikasi'])

    # Ubah dictionary hasil pengelompokan menjadi list
    final_records = list(grouped_records.values())
    
    # 5. Ambil daftar dosen bawahan
    bawahan_list = conn.execute(
        "SELECT * FROM users WHERE id_atasan = ? ORDER BY nama_lengkap", 
        (user_nip,)
    ).fetchall()
    
    # 6. Tutup koneksi database
    conn.close()
    
    # 7. Kirim data yang sudah diproses ke template
    return render_template('dashboard_kajur.html', records_approval=final_records, dosen_list=bawahan_list)

# GANTI SELURUH FUNGSI INI
@app.route('/dashboard_admin', methods=['GET', 'POST'])
def dashboard_admin():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_db_connection()

    if request.method == 'POST':
        judul = request.form['judul']
        isi = request.form['isi']
        is_active = 1 if 'is_active' in request.form else 0
        admin_name = session.get('user_name', 'Admin')
        
        conn.execute(
            "UPDATE pengumuman SET judul = ?, isi = ?, is_active = ?, diupdate_oleh = ?, tanggal_update = CURRENT_TIMESTAMP WHERE id = 1",
            (judul, isi, is_active, admin_name)
        )
        conn.commit()
        conn.close()
        
        flash('Pengumuman berhasil diperbarui.', 'success')
        return redirect(url_for('dashboard_admin'))

    # --- BLOK 'GET' (YANG DIPERBAIKI) ---
    
    current_year = str(datetime.now().year)
    JATAH_CUTI_PENTING_DEFAULT = 30 # Kuota statis

    # Kueri ini sudah benar
    sql_users_with_cuti = f"""
    SELECT 
        u.nip, u.nama_lengkap, u.role, u.jurusan, u.id_atasan, u.jatah_cuti_tahunan,
        COALESCE(ct.total, 0) AS total_cuti_tahunan_terpakai,
        COALESCE(cap.total, 0) AS total_cuti_penting_terpakai
    FROM users u
    LEFT JOIN (
        SELECT nip, COUNT(*) as total 
        FROM attendance 
        WHERE keterangan LIKE '%Cuti Tahunan%' AND strftime('%Y', tanggal) = ?
        GROUP BY nip
    ) ct ON u.nip = ct.nip
    LEFT JOIN (
        SELECT nip, COUNT(*) as total 
        FROM attendance 
        WHERE keterangan LIKE '%Cuti Alasan Penting%' AND strftime('%Y', tanggal) = ?
        GROUP BY nip
    ) cap ON u.nip = cap.nip
    ORDER BY u.role, u.nama_lengkap
    """
    
    all_users_raw = conn.execute(sql_users_with_cuti, (current_year, current_year)).fetchall()

    processed_users = []
    for user_row in all_users_raw:
        user_dict = dict(user_row)
        
        # --- ▼▼▼ PERBAIKAN ADA DI 2 BARIS INI ▼▼▼ ---
        # Menggunakan .get('key') or 0 agar aman jika datanya None
        
        # 1. Hitung Sisa Cuti Tahunan (untuk pop-up)
        jatah_tahunan = user_dict.get('jatah_cuti_tahunan') or 0
        terpakai_tahunan = user_dict.get('total_cuti_tahunan_terpakai') or 0
        user_dict['sisa_cuti_tahunan'] = jatah_tahunan - terpakai_tahunan
        
        # 2. Hitung Sisa Cuti Alasan Penting (untuk tabel)
        terpakai_penting = user_dict.get('total_cuti_penting_terpakai') or 0
        user_dict['sisa_cuti_penting'] = JATAH_CUTI_PENTING_DEFAULT - terpakai_penting
        
        # --- ▲▲▲ AKHIR PERBAIKAN ▲▲▲ ---
        
        processed_users.append(user_dict)

    all_history = conn.execute("SELECT * FROM clarifications ORDER BY tanggal_pengajuan DESC").fetchall()
    pengumuman = conn.execute("SELECT * FROM pengumuman WHERE id = 1").fetchone()
    
    conn.close()
    
    return render_template(
        'dashboard_admin.html', 
        users=processed_users,
        histories=all_history, 
        pengumuman=pengumuman
    )
    

@app.route('/tambah_pengguna', methods=['GET', 'POST'])
def tambah_pengguna():
    # Memeriksa apakah pengguna adalah Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))
    
    conn = get_db_connection()

    # Logika saat form dikirim (method POST)
    if request.method == 'POST':
        # Mengambil semua data dari formulir, termasuk kolom-kolom baru
        nip = request.form['nip']
        password = request.form['password']
        nama_lengkap = request.form['nama_lengkap']
        jurusan = request.form['jurusan']
        detail_jurusan = request.form['detail_jurusan']
        role = request.form['role']
        id_atasan = request.form.get('id_atasan') # Menggunakan .get() agar aman jika tidak diisi
        jatah_cuti = request.form.get('jatah_cuti', 12) # Memberi nilai default 12 jika tidak diisi

        # Perintah INSERT ke database diperbarui dengan kolom-kolom baru
        conn.execute("""
            INSERT INTO users (nip, password, nama_lengkap, jurusan, "detail jurusan", role, id_atasan, jatah_cuti_tahunan)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (nip, password, nama_lengkap, jurusan, detail_jurusan, role, id_atasan, jatah_cuti))
        
        conn.commit()
        conn.close()
        flash('Pengguna baru berhasil ditambahkan.', 'success')
        return redirect(url_for('dashboard_admin'))

    # Logika saat halaman pertama kali dibuka (method GET)
    # Mengambil daftar pengguna yang bisa menjadi atasan untuk mengisi dropdown
    potential_superiors = conn.execute("SELECT nip, nama_lengkap, role FROM users WHERE role IN ('Kajur', 'Wadir1', 'Wadir2', 'Wadir3', 'Direktur') ORDER BY nama_lengkap").fetchall()
    conn.close()
    
    # Mengirim daftar atasan tersebut ke template HTML
    return render_template('tambah_pengguna.html', superiors=potential_superiors)

@app.route('/dashboard_wadir1', methods=['GET', 'POST'])
def dashboard_wadir1():
    if 'user_role' not in session or session['user_role'] != 'Wadir1':
        return redirect(url_for('login'))

    conn = get_db_connection()
    user_nip = session['user_id']

    # --- BAGIAN 1: Data untuk Daftar Pengajuan Klarifikasi ---
    pending_approvals_raw = conn.execute(
        "SELECT c.*, u.nama_lengkap FROM clarifications c JOIN users u ON c.nip_pengaju = u.nip WHERE c.nip_approver_sekarang = ? ORDER BY c.tanggal_pengajuan DESC, c.submission_id", 
        (user_nip,)
    ).fetchall()
    
    grouped_records = {} # Logika grouping tidak berubah
    for record in pending_approvals_raw:
        record_dict = dict(record)
        sub_id = record_dict.get('submission_id')
        if not sub_id: sub_id = f"individual_{record_dict['id']}"
        if sub_id not in grouped_records:
            grouped_records[sub_id] = {
                'submission_id': sub_id, 'tanggal_pengajuan': record_dict['tanggal_pengajuan'], 'nama_lengkap': record_dict['nama_lengkap'], 'jenis_surat': record_dict['jenis_surat'],
                'kategori_surat': record_dict['kategori_surat'], 'file_bukti': record_dict['file_bukti'], 'file_surat_path': record_dict['file_surat_path'],
                'nama_file_surat': os.path.basename(record_dict['file_surat_path']) if record_dict.get('file_surat_path') else None,
                'id_internal_pertama': record_dict['id'], 'tanggal_klarifikasi_list': []
            }
        grouped_records[sub_id]['tanggal_klarifikasi_list'].append(record_dict['tanggal_klarifikasi'])
    
    final_records = list(grouped_records.values())
    
    # --- ================================== ---
    # --- === PERUBAHAN: PEMISAHAN DATA UNTUK TABS === ---
    # --- ================================== ---
    fleksibel_list = []
    nonfleksibel_list = []
    for record in final_records:
        if record['kategori_surat'] == 'Non Fleksibel':
            nonfleksibel_list.append(record)
        else:
            fleksibel_list.append(record)
    # --- ================================== ---
    # --- === AKHIR PERUBAHAN === ---
    # --- ================================== ---
    
    # --- BAGIAN 2: Data untuk "Rekap Staf Cascading" (Bawahan Langsung) ---
    # (Logika ini tetap utuh)
    bawahan_list = conn.execute(
        "SELECT * FROM users WHERE id_atasan = ? ORDER BY nama_lengkap",
        (user_nip,)
    ).fetchall()

    # --- BAGIAN 3: Data BARU untuk "Monitoring Sisa Cuti" (Semua Staf dengan Filter) ---
    # (Logika ini tetap utuh)
    search_query = ""
    if request.method == 'POST':
        # Cek apakah POST ini dari form 'search_query'
        if 'search_query' in request.form:
            search_query = request.form.get('search_query', '').strip()

    base_query = "SELECT nip, nama_lengkap, jatah_cuti_tahunan FROM users WHERE role NOT IN ('Admin', 'Direktur', 'Wadir1', 'Wadir2', 'Wadir3')"
    params = []
    if search_query:
        base_query += " AND (nama_lengkap LIKE ? OR nip LIKE ?)"
        params.extend([f'%{search_query}%', f'%{search_query}%'])
    base_query += " ORDER BY nama_lengkap"
    
    all_staff_raw = conn.execute(base_query, params).fetchall()

    staff_cuti_list = []
    current_year = str(datetime.now().year)
    for staff in all_staff_raw:
        total_cuti_terpakai_data = conn.execute(
            "SELECT COUNT(*) as total FROM attendance WHERE nip = ? AND status LIKE 'Disetujui%' AND keterangan LIKE '%Cuti Tahunan%' AND strftime('%Y', tanggal) = ?",
            (staff['nip'], current_year)
        ).fetchone()
        
        jatah_cuti = staff['jatah_cuti_tahunan'] or 0
        terpakai = total_cuti_terpakai_data['total'] or 0
        
        staff_cuti_list.append({
            'nip': staff['nip'], 'nama_lengkap': staff['nama_lengkap'],
            'jatah_cuti': jatah_cuti, 'cuti_terpakai': terpakai,
            'sisa_cuti': jatah_cuti - terpakai
        })
    
    conn.close()
    
    # --- PERUBAHAN PADA RETURN RENDER_TEMPLATE ---
    return render_template(
        'dashboard_wadir1.html', 
        # records=final_records, # <- Baris ini diganti
        fleksibel_records=fleksibel_list,   # <- Data baru untuk Tab Fleksibel
        nonfleksibel_records=nonfleksibel_list, # <- Data baru untuk Tab Non Fleksibel
        bawahan_list=bawahan_list,
        staff_cuti_list=staff_cuti_list, 
        search_query=search_query
    )

@app.route('/proses_klarifikasi_semua_wadir1', methods=['POST'])
def proses_klarifikasi_semua_wadir1():
    # 1. Keamanan: Pastikan ini Wadir1
    if 'user_role' not in session or session['user_role'] != 'Wadir1':
        return redirect(url_for('login'))

    approver_nip = session.get('user_id')
    conn = get_db_connection()
    BASE_UPLOAD_DIR = app.config['UPLOAD_FOLDER'] 

    # 2. Dapatkan data TTD Wadir1 (approver saat ini)
    # Cek sekali saja di awal
    approver_data = conn.execute("SELECT * FROM users WHERE nip = ?", (approver_nip,)).fetchone()
    if not approver_data or not approver_data['path_tanda_tangan']:
        flash(f"Aksi gagal: Tanda tangan Anda belum diatur Admin.", "error")
        conn.close()
        return redirect(url_for('dashboard_wadir1'))
    
    # Siapkan path TTD Wadir1
    ttd_relative_path_approver = os.path.join(UPLOAD_SUBFOLDERS['ttd'], approver_data['path_tanda_tangan'])
    ttd_absolute_path_approver = os.path.join(BASE_UPLOAD_DIR, ttd_relative_path_approver)

    # 3. Ambil SEMUA ID Pengajuan Non-Fleksibel yang menunggu Wadir1
    submission_ids_to_approve_raw = conn.execute(
        "SELECT DISTINCT submission_id FROM clarifications WHERE nip_approver_sekarang = ? AND kategori_surat = 'Non Fleksibel' AND status_persetujuan = 'Disetujui_Atasan_1'",
        (approver_nip,)
    ).fetchall()
    
    submission_ids = [row['submission_id'] for row in submission_ids_to_approve_raw]

    if not submission_ids:
        flash("Tidak ada pengajuan untuk diproses.", "info")
        conn.close()
        return redirect(url_for('dashboard_wadir1'))

    success_count = 0
    fail_count = 0

    # 4. Loop dan proses setiap ID Pengajuan
    for sub_id in submission_ids:
        if not sub_id: continue # Lewati jika ada data aneh
        
        try:
            # --- AWAL LOGIKA YANG DISALIN DARI /proses_klarifikasi (Kondisi 2: Final) ---
            
            # Ambil semua data yang terkait dengan submission_id ini
            klarifikasi_group = conn.execute("SELECT * FROM clarifications WHERE submission_id = ?", (sub_id,)).fetchall()
            if not klarifikasi_group:
                fail_count += 1
                continue

            klarifikasi_utama = klarifikasi_group[0]
            nip_pengaju = klarifikasi_utama['nip_pengaju']
            id_atasan_kedua = klarifikasi_utama['nip_approver_kedua'] # Ini NIP Wadir1
            
            pengaju_data = conn.execute("SELECT * FROM users WHERE nip = ?", (nip_pengaju,)).fetchone()
            atasan2_data = approver_data # Data Wadir1 yang sudah kita ambil di awal

            # Ambil data Atasan 1 (Kajur) dari DB
            nip_approver_satu_aktual = klarifikasi_utama['nip_approver_satu']
            atasan1_data = conn.execute("SELECT * FROM users WHERE nip = ?", (nip_approver_satu_aktual,)).fetchone()
            
            # Siapkan path TTD Atasan 1 (Kajur)
            atasan1_ttd_relative_path = klarifikasi_utama['file_tanda_tangan']
            ttd_a1_path = os.path.join(BASE_UPLOAD_DIR, atasan1_ttd_relative_path) if atasan1_ttd_relative_path else None
            # Siapkan path TTD Atasan 2 (Wadir1)
            ttd_a2_path = ttd_absolute_path_approver
            
            pdf_absolute_path = os.path.join(BASE_UPLOAD_DIR, klarifikasi_utama['file_surat_path'])

            # Generate PDF Final (menimpa draf)
            generate_surat_nonfleksibel(
                path_penyimpanan=pdf_absolute_path, 
                data_pengaju=pengaju_data,
                data_atasan1=atasan1_data,
                data_atasan2=atasan2_data,
                tanggal_klarifikasi=klarifikasi_utama['tanggal_klarifikasi'], 
                jenis_klarifikasi=klarifikasi_utama['jenis_surat'],
                ttd_atasan1_path=ttd_a1_path, 
                ttd_atasan2_path=ttd_a2_path
            )

            # Update status di tabel Clarifications
            conn.execute(
                "UPDATE clarifications SET status_persetujuan = 'Final', status_final = 'Disetujui Final (pyb)', file_tanda_tangan_kedua = ?, nip_approver_sekarang = NULL WHERE submission_id = ?", 
                (ttd_relative_path_approver, sub_id)
            )
            
            # Loop untuk update SEMUA tanggal di tabel Attendance
            for klarifikasi in klarifikasi_group:
                tgl_klar_obj = datetime.strptime(klarifikasi['tanggal_klarifikasi'], '%Y-%m-%d %H:%M:%S')
                conn.execute(
                    "UPDATE attendance SET status = 'Disetujui', keterangan = ? WHERE nip = ? AND date(tanggal) = date(?) AND status = 'Menunggu Persetujuan'",
                    (klarifikasi['jenis_surat'], nip_pengaju, tgl_klar_obj.strftime('%Y-%m-%d'))
                )
            
            # Kirim notifikasi ke Dosen
            send_push_notification(
                target_nip=nip_pengaju, 
                title="Pengajuan Klarifikasi Disetujui", 
                body=f"Pengajuan Anda ({klarifikasi_utama['jenis_surat']}) telah disetujui final."
            )
            # --- AKHIR LOGIKA YANG DISALIN ---
            success_count += 1
        
        except Exception as e:
            # Jika 1 gagal, catat dan lanjut ke berikutnya
            app.logger.error(f"Gagal memproses massal submission_id {sub_id}: {e}")
            traceback.print_exc()
            fail_count += 1
            # Kita tidak rollback di sini, kita biarkan yang sukses tetap sukses
    
    # 5. Commit semua perubahan di database sekaligus
    try:
        conn.commit()
    except Exception as e:
        app.logger.error(f"Gagal COMMIT perubahan massal: {e}")
        conn.rollback()
        flash("Terjadi kesalahan besar saat menyimpan perubahan. Tidak ada data yang diubah.", "error")
        conn.close()
        return redirect(url_for('dashboard_wadir1'))

    conn.close()

    flash(f"{success_count} pengajuan berhasil ditandatangani. {fail_count} gagal.", "success" if fail_count == 0 else "warning")
    return redirect(url_for('dashboard_wadir1'))

@app.route('/dashboard_wadir2')
def dashboard_wadir2():
    if 'user_role' not in session or session['user_role'] != 'Wadir2':
        return redirect(url_for('login'))

    conn = get_db_connection()
    pengumuman = conn.execute("SELECT * FROM pengumuman WHERE is_active = 1").fetchone()
    user_nip = session['user_id']

    # 1. Ambil semua data mentah yang perlu disetujui oleh Wadir 2 saat ini
    pending_approvals_raw = conn.execute(
        """
        SELECT c.*, u.nama_lengkap FROM clarifications c 
        JOIN users u ON c.nip_pengaju = u.nip 
        WHERE c.nip_approver_sekarang = ? 
        ORDER BY c.tanggal_pengajuan DESC, c.submission_id
        """, 
        (user_nip,)
    ).fetchall()

    # 2. Siapkan dictionary kosong untuk menampung hasil pengelompokan
    grouped_records = {}
    
    # 3. Loop melalui data mentah dan kelompokkan berdasarkan submission_id
    for record in pending_approvals_raw:
        record_dict = dict(record)
        sub_id = record_dict.get('submission_id')

        # Fallback untuk data lama
        if not sub_id:
            sub_id = f"individual_{record_dict['id']}"

        # Jika submission_id ini belum ada di grup, buat entri baru
        if sub_id not in grouped_records:
            grouped_records[sub_id] = {
                'submission_id': sub_id,
                'tanggal_pengajuan': record_dict['tanggal_pengajuan'],
                'nama_lengkap': record_dict['nama_lengkap'],
                'jenis_surat': record_dict['jenis_surat'],
                'kategori_surat': record_dict['kategori_surat'],
                'file_bukti': record_dict['file_bukti'],
                'file_surat_path': record_dict['file_surat_path'],
                # Nama file untuk link preview/download
                'nama_file_surat': os.path.basename(record_dict['file_surat_path']) if record_dict.get('file_surat_path') else None,
                # Simpan ID internal pertama untuk preview bukti (jika Fleksibel)
                'id_internal_pertama': record_dict['id'], 
                'tanggal_klarifikasi_list': [] # List kosong untuk menampung tanggal
            }
        
        # Tambahkan tanggal klarifikasi ke dalam list grup yang sesuai
        grouped_records[sub_id]['tanggal_klarifikasi_list'].append(record_dict['tanggal_klarifikasi'])

    # 4. Ubah dictionary menjadi list untuk dikirim ke template
    final_records = list(grouped_records.values())

    bawahan_list = conn.execute(
        "SELECT * FROM users WHERE id_atasan = ? ORDER BY nama_lengkap",
        (user_nip,)
    ).fetchall()

    conn.close()
    
    # Mengirim data yang sudah dikelompokkan (final_records)
    return render_template('dashboard_wadir2.html', 
                           records=final_records, 
                           bawahan_list=bawahan_list, 
                           pengumuman=pengumuman)

@app.route('/dashboard_wadir3')
def dashboard_wadir3():
    if 'user_role' not in session or session['user_role'] != 'Wadir3':
        return redirect(url_for('login'))

    conn = get_db_connection()
    pengumuman = conn.execute("SELECT * FROM pengumuman WHERE is_active = 1").fetchone()
    user_nip = session['user_id']

    # 1. Ambil semua data mentah yang perlu disetujui oleh Wadir 3 saat ini
    pending_approvals_raw = conn.execute(
        """
        SELECT c.*, u.nama_lengkap FROM clarifications c 
        JOIN users u ON c.nip_pengaju = u.nip 
        WHERE c.nip_approver_sekarang = ? 
        ORDER BY c.tanggal_pengajuan DESC, c.submission_id
        """, 
        (user_nip,)
    ).fetchall()

    # 2. Siapkan dictionary kosong untuk menampung hasil pengelompokan
    grouped_records = {}
    
    # 3. Loop melalui data mentah dan kelompokkan berdasarkan submission_id
    for record in pending_approvals_raw:
        record_dict = dict(record)
        sub_id = record_dict.get('submission_id')

        # Fallback untuk data lama
        if not sub_id:
            sub_id = f"individual_{record_dict['id']}"

        # Jika submission_id ini belum ada di grup, buat entri baru
        if sub_id not in grouped_records:
            grouped_records[sub_id] = {
                'submission_id': sub_id,
                'tanggal_pengajuan': record_dict['tanggal_pengajuan'],
                'nama_lengkap': record_dict['nama_lengkap'],
                'jenis_surat': record_dict['jenis_surat'],
                'kategori_surat': record_dict['kategori_surat'],
                'file_bukti': record_dict['file_bukti'],
                'file_surat_path': record_dict['file_surat_path'],
                # Nama file untuk link preview/download
                'nama_file_surat': os.path.basename(record_dict['file_surat_path']) if record_dict.get('file_surat_path') else None,
                # Simpan ID internal pertama untuk preview bukti (jika Fleksibel)
                'id_internal_pertama': record_dict['id'], 
                'tanggal_klarifikasi_list': [] # List kosong untuk menampung tanggal
            }
        
        # Tambahkan tanggal klarifikasi ke dalam list grup yang sesuai
        grouped_records[sub_id]['tanggal_klarifikasi_list'].append(record_dict['tanggal_klarifikasi'])

    # 4. Ubah dictionary menjadi list untuk dikirim ke template
    final_records = list(grouped_records.values())

    bawahan_list = conn.execute(
        "SELECT * FROM users WHERE id_atasan = ? ORDER BY nama_lengkap",
        (user_nip,)
    ).fetchall()

    conn.close()
    
    # Mengirim data yang sudah dikelompokkan (final_records)
    return render_template('dashboard_wadir3.html', 
                           records=final_records, 
                           bawahan_list=bawahan_list, 
                           pengumuman=pengumuman)

@app.route('/dashboard_direktur')
def dashboard_direktur():
    if 'user_role' not in session or session['user_role'] != 'Direktur':
        return redirect(url_for('login'))

    conn = get_db_connection()
    pengumuman = conn.execute("SELECT * FROM pengumuman WHERE is_active = 1").fetchone()
    user_nip = session['user_id']

    # 1. Ambil semua data mentah yang perlu disetujui oleh Direktur saat ini
    pending_approvals_raw = conn.execute(
        """
        SELECT c.*, u.nama_lengkap FROM clarifications c 
        JOIN users u ON c.nip_pengaju = u.nip 
        WHERE c.nip_approver_sekarang = ? 
        ORDER BY c.tanggal_pengajuan DESC, c.submission_id
        """, 
        (user_nip,)
    ).fetchall()

    # 2. Siapkan dictionary kosong untuk menampung hasil pengelompokan
    grouped_records = {}
    
    # 3. Loop melalui data mentah dan kelompokkan berdasarkan submission_id
    for record in pending_approvals_raw:
        record_dict = dict(record)
        sub_id = record_dict.get('submission_id')

        # Fallback untuk data lama
        if not sub_id:
            sub_id = f"individual_{record_dict['id']}"

        # Jika submission_id ini belum ada di grup, buat entri baru
        if sub_id not in grouped_records:
            grouped_records[sub_id] = {
                'submission_id': sub_id,
                'tanggal_pengajuan': record_dict['tanggal_pengajuan'],
                'nama_lengkap': record_dict['nama_lengkap'],
                'jenis_surat': record_dict['jenis_surat'],
                'kategori_surat': record_dict['kategori_surat'],
                'file_bukti': record_dict['file_bukti'],
                'file_surat_path': record_dict['file_surat_path'],
                # Nama file untuk link preview/download
                'nama_file_surat': os.path.basename(record_dict['file_surat_path']) if record_dict.get('file_surat_path') else None,
                # Simpan ID internal pertama untuk preview bukti (jika Fleksibel)
                'id_internal_pertama': record_dict['id'], 
                'tanggal_klarifikasi_list': [] # List kosong untuk menampung tanggal
            }
        
        # Tambahkan tanggal klarifikasi ke dalam list grup yang sesuai
        grouped_records[sub_id]['tanggal_klarifikasi_list'].append(record_dict['tanggal_klarifikasi'])

    # 4. Ubah dictionary menjadi list untuk dikirim ke template
    final_records = list(grouped_records.values())

    bawahan_list = conn.execute(
        "SELECT * FROM users WHERE id_atasan = ? ORDER BY nama_lengkap",
        (user_nip,)
    ).fetchall()

    conn.close()
    
    # Mengirim data yang sudah dikelompokkan (final_records)
    return render_template('dashboard_direktur.html', 
                           records=final_records, 
                           bawahan_list=bawahan_list, 
                           pengumuman=pengumuman)

@app.route('/input_cuti', methods=['GET', 'POST'])
def input_cuti():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_db_connection()

    if request.method == 'POST':
        # --- PERUBAHAN DIMULAI DI SINI ---
        
        # 1. Ambil daftar hari libur dari database SEKALI SAJA
        holidays_raw = conn.execute("SELECT tanggal_libur FROM hari_libur").fetchall()
        # Buat 'set' berisi objek 'date' untuk pengecekan yang sangat cepat
        holidays = {datetime.strptime(h['tanggal_libur'], '%Y-%m-%d').date() for h in holidays_raw}
        
        # --- AKHIR BLOK BARU ---

        nip = request.form['nip']
        nama_lengkap = request.form['nama_lengkap']
        tanggal_surat = request.form['tanggal_surat']
        start_date_str = request.form['start_date']
        end_date_str = request.form['end_date']
        jenis_cuti = request.form['jenis_cuti']
        alasan_cuti = request.form.get('alasan_cuti', '')

        user_info = conn.execute("SELECT * FROM users WHERE nip = ?", (nip,)).fetchone()
        if not user_info:
            conn.close()
            flash(f"GAGAL: NIP '{nip}' tidak ditemukan.", "error")
            return redirect(url_for('input_cuti'))

        start_date = datetime.strptime(start_date_str, '%Y-%m-%d').date()
        end_date = datetime.strptime(end_date_str, '%Y-%m-%d').date()
        
        dates_to_update = []
        current_date_check = start_date
        while current_date_check <= end_date:
            # --- KONDISI DIPERBARUI DI SINI ---
            # Cek apakah hari ini adalah hari kerja (Senin-Jumat) DAN bukan hari libur nasional
            if current_date_check.weekday() < 5 and current_date_check not in holidays:
                date_str_check = current_date_check.strftime('%Y-%m-%d')
                
                record = conn.execute("SELECT rowid, status, \"jam masuk\", \"jam pulang\" FROM attendance WHERE nip = ? AND date(tanggal) = ?", (nip, date_str_check)).fetchone()
                
                if not record:
                    full_date_str = date_str_check + " 00:00:00"
                    conn.execute("INSERT INTO attendance (nip, tanggal) VALUES (?, ?)", (nip, full_date_str))
                    record_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
                    record = {'rowid': record_id, 'status': None, 'jam masuk': None, 'jam pulang': None}

                is_jam_masuk_filled = record['jam masuk'] is not None
                is_jam_pulang_filled = record['jam pulang'] is not None
                current_status = record['status'] if record['status'] else ""
                INVALID_STATUSES = ['Disetujui', 'Kehadiran Terpenuhi', 'Menunggu Persetujuan']
                is_status_final = any(invalid_status in current_status for invalid_status in INVALID_STATUSES)

                if is_jam_masuk_filled or is_jam_pulang_filled or is_status_final:
                    conn.close()
                    flash(f"GAGAL: Input cuti untuk tanggal {date_str_check} tidak diizinkan karena sudah ada data kehadiran.", "error")
                    return redirect(url_for('input_cuti'))
                
                dates_to_update.append(record['rowid'])
            # --- AKHIR BLOK IF YANG DIPERBARUI ---
            current_date_check += timedelta(days=1)
        
        # Logika validasi kuota cuti (tidak berubah, tapi sekarang lebih akurat)
        requested_workdays = len(dates_to_update)
        
        # --- BLOK LOGIKA VALIDASI KUOTA ---
        
        if jenis_cuti == 'Cuti Tahunan':
            jatah_cuti_tahunan = user_info['jatah_cuti_tahunan']
            current_year = str(datetime.now().year)
            total_cuti_terpakai_data = conn.execute(
                "SELECT COUNT(*) as total FROM attendance WHERE nip = ? AND status LIKE 'Disetujui%' AND keterangan LIKE '%Cuti Tahunan%' AND strftime('%Y', tanggal) = ?",
                (nip, current_year)
            ).fetchone()
            total_cuti_terpakai = total_cuti_terpakai_data['total'] if total_cuti_terpakai_data else 0
            sisa_cuti = jatah_cuti_tahunan - total_cuti_terpakai
            if requested_workdays > sisa_cuti:
                conn.close()
                flash(f"GAGAL: Jatah cuti tahunan tidak cukup. Sisa {sisa_cuti} hari, diminta {requested_workdays} hari.", "error")
                return redirect(url_for('input_cuti'))

        # --- ▼▼▼ BLOK BARU YANG DITAMBAHKAN ▼▼▼ ---
        elif jenis_cuti == 'Cuti Alasan Penting':
            # 1. Tentukan kuota (sesuai permintaan Anda)
            jatah_cuti_penting = 30
            current_year = str(datetime.now().year)
            
            # 2. Hitung total CAP yang sudah terpakai di tahun ini (termasuk data lama)
            total_cuti_terpakai_data = conn.execute(
                """
                SELECT COUNT(*) as total FROM attendance 
                WHERE nip = ? AND status LIKE 'Disetujui%' 
                AND keterangan LIKE '%Cuti Alasan Penting%' 
                AND strftime('%Y', tanggal) = ?
                """,
                (nip, current_year)
            ).fetchone()
            
            total_cuti_terpakai = total_cuti_terpakai_data['total'] if total_cuti_terpakai_data else 0
            
            # 3. Hitung sisa kuota
            sisa_cuti = jatah_cuti_penting - total_cuti_terpakai
            
            # 4. Validasi
            if requested_workdays > sisa_cuti:
                conn.close()
                flash(f"GAGAL: Jatah Cuti Alasan Penting tidak cukup. Sisa {sisa_cuti} hari, diminta {requested_workdays} hari.", "error")
                return redirect(url_for('input_cuti'))
        # --- ▲▲▲ AKHIR BLOK BARU ▲▲▲ ---

        # --- BLOK LOGIKA PENYIMPANAN FILE (tidak berubah) ---
        nama_file_untuk_db = None
        if 'file_surat_cuti' in request.files:
            file = request.files['file_surat_cuti']
            if file and file.filename != '':
                SUBFOLDER_NAME = UPLOAD_SUBFOLDERS['cuti_dosen']
                USER_DIR_FULL_PATH = os.path.join(app.config['UPLOAD_FOLDER'], SUBFOLDER_NAME, nip)
                os.makedirs(USER_DIR_FULL_PATH, exist_ok=True)

                nama_safe = secure_filename(nama_lengkap.replace('.', '').replace(' ', '_'))
                jenis_cuti_safe = secure_filename(jenis_cuti.replace(' ', '_'))
                
                _, file_extension = os.path.splitext(file.filename)
                
                filename_baru = f"{nip}-{nama_safe}-{jenis_cuti_safe}-{start_date_str}_sd_{end_date_str}{file_extension}"
                
                path_lengkap_server = os.path.join(USER_DIR_FULL_PATH, filename_baru)
                file.save(path_lengkap_server)

                relative_path = os.path.join(SUBFOLDER_NAME, nip, filename_baru)
                nama_file_untuk_db = relative_path.replace('\\', '/')

        conn.execute("""
            INSERT INTO cuti_dosen (nip, nama_lengkap, tanggal_surat, tanggal_mulai, tanggal_selesai, 
                                    jenis_cuti, alasan_cuti, file_surat_cuti, diinput_oleh)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (nip, nama_lengkap, tanggal_surat, start_date_str, end_date_str, jenis_cuti, 
              alasan_cuti, nama_file_untuk_db, session.get('user_name')))
        
        keterangan_lengkap = f"{jenis_cuti} - {alasan_cuti}" if alasan_cuti else jenis_cuti
        for row_id in dates_to_update:
            conn.execute("UPDATE attendance SET status = 'Disetujui (Input Admin)', keterangan = ? WHERE rowid = ?", (keterangan_lengkap, row_id))
        
        if jenis_cuti == 'Cuti Besar':
            conn.execute("UPDATE users SET jatah_cuti_tahunan = 0 WHERE nip = ?", (nip,))

        conn.commit()
        conn.close()
        flash(f"Cuti berhasil diinput untuk {nama_lengkap} sebanyak {requested_workdays} hari kerja.", "success")
        return redirect(url_for('input_cuti'))

    # Bagian GET tidak berubah
    page = request.args.get('page', 1, type=int)
    per_page = request.args.get('per_page', 10, type=int)
    total_history_count = conn.execute("SELECT COUNT(rowid) FROM cuti_dosen").fetchone()[0]
    total_pages = (total_history_count + per_page - 1) // per_page if per_page > 0 else 0
    offset = (page - 1) * per_page
    history_cuti = conn.execute(
        "SELECT *, rowid as id FROM cuti_dosen ORDER BY tanggal_input DESC LIMIT ? OFFSET ?",
        (per_page, offset)
    ).fetchall()
    staff_rows = conn.execute("SELECT nip, nama_lengkap FROM users WHERE role != 'Admin' ORDER BY nama_lengkap").fetchall()
    list_staff = [dict(row) for row in staff_rows]
    
    conn.close()
    
    return render_template(
        'input_cuti.html', 
        list_staff=list_staff, 
        histories=history_cuti,
        current_page=page,
        total_pages=total_pages,
        per_page=per_page,
        total_history_count=total_history_count
    )
    

@app.route('/delete_cuti/<int:cuti_id>', methods=['POST'])
def delete_cuti(cuti_id):
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_db_connection()
    cuti_info = conn.execute("SELECT *, rowid as id FROM cuti_dosen WHERE rowid = ?", (cuti_id,)).fetchone()

    if not cuti_info:
        flash("GAGAL: Data cuti tidak ditemukan.", "error")
        conn.close()
        return redirect(url_for('input_cuti'))

    nip = cuti_info['nip']
    jenis_cuti = cuti_info['jenis_cuti']
    start_date = datetime.strptime(cuti_info['tanggal_mulai'], '%Y-%m-%d').date()
    end_date = datetime.strptime(cuti_info['tanggal_selesai'], '%Y-%m-%d').date()

    if jenis_cuti == 'Cuti Besar':
        NILAI_DEFAULT_CUTI_TAHUNAN = 12 
        conn.execute("UPDATE users SET jatah_cuti_tahunan = ? WHERE nip = ?", (NILAI_DEFAULT_CUTI_TAHUNAN, nip))

    conn.execute(
        "UPDATE attendance SET status = NULL, keterangan = NULL WHERE nip = ? AND date(tanggal) BETWEEN ? AND ?",
        (nip, start_date.strftime('%Y-%m-%d'), end_date.strftime('%Y-%m-%d'))
    )

    conn.execute("DELETE FROM cuti_dosen WHERE rowid = ?", (cuti_id,))

    conn.commit()
    conn.close()

    flash(f"Data cuti untuk {cuti_info['nama_lengkap']} berhasil dihapus.", "success")
    return redirect(url_for('input_cuti'))

@app.route('/get_absensi_summary/<nip>')
def get_absensi_summary(nip):
    # 1. Keamanan (Sudah Benar)
    ROLES_APPROVAL = [
        'Admin', 'Kajur', 'Sekjur', 
        'Wadir1', 'Wadir2', 'Wadir3', 'Direktur',
        'Adm'
    ]
    if 'user_role' not in session or session['user_role'] not in ROLES_APPROVAL:
        return jsonify({"error": "Unauthorized"}), 403

    conn = get_db_connection()
    
    target_user = conn.execute('SELECT * FROM users WHERE nip = ?', (nip,)).fetchone()
    if not target_user:
        conn.close()
        return jsonify({'error': 'User not found'}), 404
    
    # 2. Perhitungan Cuti Tahunan (Sudah Benar)
    jatah_cuti_tahunan = target_user['jatah_cuti_tahunan'] if target_user and target_user['jatah_cuti_tahunan'] is not None else 0
    current_year = str(datetime.now().year)
    total_cuti_terpakai_data = conn.execute(
        "SELECT COUNT(*) as total FROM attendance WHERE nip = ? AND status LIKE 'Disetujui%' AND keterangan LIKE '%Cuti Tahunan%' AND strftime('%Y', tanggal) = ?",
        (nip, current_year)
    ).fetchone()
    total_cuti_terpakai = total_cuti_terpakai_data['total'] if total_cuti_terpakai_data else 0
    sisa_cuti_tahunan = jatah_cuti_tahunan - total_cuti_terpakai
    
    # =================================================================
    # === PERBAIKAN LOGIKA BULAN DIMULAI DI SINI ===
    # =================================================================
    
    # 3. Ambil SEMUA bulan yang tersedia (untuk dropdown)
    available_months_raw = conn.execute(
        "SELECT DISTINCT strftime('%Y-%m', tanggal) as month FROM attendance WHERE nip = ? ORDER BY month DESC",
        (nip,)
    ).fetchall()
    
    # 4. Buat daftar bulan yang sudah diformat untuk JSON
    #    Ini akan membuat list berisi {'value': '2025-11', 'name': 'November 2025'}
    available_months_list = []
    for row in available_months_raw:
        month_val = row['month']
        try:
            date_obj = datetime.strptime(month_val, '%Y-%m')
            month_name = format_date(date_obj, 'MMMM yyyy', locale='id_ID')
        except Exception:
            month_name = month_val
        available_months_list.append({'value': month_val, 'name': month_name})

    # 5. Tentukan bulan target (dari URL, atau default ke bulan terbaru)
    selected_month_from_url = request.args.get('bulan')
    
    target_month = None
    if available_months_list:
        # Cek apakah bulan dari URL ada di daftar
        if selected_month_from_url and any(m['value'] == selected_month_from_url for m in available_months_list):
            target_month = selected_month_from_url
        else:
            # Jika tidak, default ke bulan paling baru
            target_month = available_months_list[0]['value'] 
    
    # 6. Ambil data absensi berdasarkan 'target_month' yang sudah ditentukan
    processed_records = []
    if target_month: # Hanya proses jika ada data absensi
        records_raw = conn.execute(
            "SELECT * FROM attendance WHERE nip = ? AND strftime('%Y-%m', tanggal) = ? ORDER BY tanggal DESC", 
            (nip, target_month)
        ).fetchall()

        # --- (Logika pemrosesan Anda yang sudah benar, tidak diubah) ---
        time_fmt = '%H:%M:%S.%f'
        time_fmt_no_f = '%H:%M:%S'
        
        for record in records_raw:
            rec = dict(record)
            rec['tanggal_formatted'] = datetime.strptime(rec['tanggal'], '%Y-%m-%d %H:%M:%S').strftime('%d/%m/%Y')
            jam_masuk, jam_pulang = rec.get('jam masuk'), rec.get('jam pulang')
            status, keterangan = rec.get('status'), rec.get('keterangan')
            
            try:
                rec['jam_masuk_formatted'] = datetime.strptime(jam_masuk, time_fmt).strftime('%H:%M') if jam_masuk else "-"
            except (ValueError, TypeError):
                try: rec['jam_masuk_formatted'] = datetime.strptime(jam_masuk, time_fmt_no_f).strftime('%H:%M') if jam_masuk else "-"
                except (ValueError, TypeError): rec['jam_masuk_formatted'] = "-"
            try:
                rec['jam_pulang_formatted'] = datetime.strptime(jam_pulang, time_fmt).strftime('%H:%M') if jam_pulang else "-"
            except (ValueError, TypeError):
                try: rec['jam_pulang_formatted'] = datetime.strptime(jam_pulang, time_fmt_no_f).strftime('%H:%M') if jam_pulang else "-"
                except (ValueError, TypeError): rec['jam_pulang_formatted'] = "-"

            if status and "Menunggu" in status:
                rec.update({'status_text': 'Menunggu Persetujuan', 'status_color': 'status-yellow'})
            elif status and "Disetujui" in status:
                rec.update({'status_text': f"Disetujui - {keterangan}", 'status_color': 'status-green'})
            elif status and "Ditolak" in status:
                rec.update({'status_text': keterangan, 'status_color': 'status-red'})
            elif jam_masuk and jam_pulang:
                dur = timedelta(seconds=0)
                try: dur = datetime.strptime(jam_pulang, time_fmt) - datetime.strptime(jam_masuk, time_fmt)
                except (ValueError, TypeError):
                    try: dur = datetime.strptime(jam_pulang, time_fmt_no_f) - datetime.strptime(jam_masuk, time_fmt_no_f)
                    except (ValueError, TypeError): pass
                if dur.total_seconds() >= 4 * 3600: rec.update({'status_text': 'Kehadiran Terpenuhi', 'status_color': 'status-green'})
                else: rec.update({'status_text': 'Kurang Dari 4 Jam', 'status_color': 'status-red'})
            else:
                rec.update({'status_text': 'Perlu Klarifikasi', 'status_color': 'status-red'})
            
            processed_records.append(rec)
    
    conn.close()

    # 7. Kembalikan data LENGKAP
    return jsonify({
        "nama_lengkap": target_user['nama_lengkap'],
        "records": processed_records,
        "jatah_cuti": jatah_cuti_tahunan,
        "cuti_terpakai": total_cuti_terpakai,
        "sisa_cuti": sisa_cuti_tahunan,
        "available_months": available_months_list, # <-- DATA BARU (List of dicts)
        "selected_month": target_month       # <-- DATA BARU
    })

@app.route('/rekap_laporan_view', methods=['GET', 'POST'])
def rekap_laporan_view():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))

    try:
        # --- PERUBAHAN DIMULAI DI SINI ---
        filter_kondisi_pk = "" # Variabel baru
        
        if request.method == 'POST':
            target_month = request.form.get('bulan')
            # Ambil filter kondisi PK dari form
            filter_kondisi_pk = request.form.get('filter_kondisi_pk', '') 
            
            session['target_month_report'] = target_month
            # Simpan filter baru ke session
            session['report_filter_kondisi_pk'] = filter_kondisi_pk
            
        else: # request.method == 'GET'
            target_month = session.get('target_month_report', datetime.now().strftime('%Y-%m'))
            # Ambil filter baru dari session
            filter_kondisi_pk = session.get('report_filter_kondisi_pk', '')

        if not target_month:
            target_month = datetime.now().strftime('%Y-%m')
            session['target_month_report'] = target_month
        # --- AKHIR PERUBAHAN ---

        # Panggilan fungsi helper (yang lama tetap ada)
        report_data_per_jurusan, days_in_month, selected_bulan_formatted = _generate_format1_data(target_month, jurusan=None)
        pns_data, pppk_data, total_work_days, _ = _generate_laporan_makan_data(target_month, jurusan=None)
        
        # --- PANGGIL FUNGSI HELPER BARU ---
        pk_data = _generate_laporan_pk_data(target_month, jurusan=None, filter_kondisi=filter_kondisi_pk)
        # --- AKHIR PANGGILAN BARU ---

        return render_template('rekap_laporan.html',    
                               report_data=report_data_per_jurusan,    
                               days_in_month=days_in_month,    
                               selected_bulan_formatted=selected_bulan_formatted,
                               pns_data=pns_data,
                               pppk_data=pppk_data,
                               total_work_days=total_work_days,
                               target_month=target_month,
                               # --- KIRIM DATA BARU KE TEMPLATE ---
                               pk_data=pk_data,
                               filter_kondisi_pk=filter_kondisi_pk
                               # --- AKHIR DATA BARU ---
                               )

    except Exception as e:
        print(f"Terjadi Internal Server Error di rekap_laporan_view: {e}")
        traceback.print_exc()
        return "Terjadi kesalahan saat memproses laporan.", 500

@app.route('/download_laporan')
def download_laporan():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))

    try:
        target_month = session.get('target_month_report')
        if not target_month:
            flash("Silakan lihat laporan terlebih dahulu sebelum mengunduh.", "error")
            return redirect(url_for('dashboard_admin'))
        
        # === BAGIAN 1: PENGAMBILAN DATA (TIDAK BERUBAH) ===
        # (Logika Anda untuk mengambil data dari database tetap sama)
        
        conn = get_db_connection()
        all_staff = conn.execute("SELECT nip, nama_lengkap, jurusan, \"detail jurusan\" FROM users WHERE role != 'Admin' ORDER BY jurusan, nama_lengkap").fetchall()
        attendance_data = conn.execute("SELECT * FROM attendance WHERE strftime('%Y-%m', tanggal) = ?", (target_month,)).fetchall()
        approved_clarifications = conn.execute(
            "SELECT nip_pengaju, tanggal_klarifikasi, kategori_surat FROM clarifications WHERE strftime('%Y-%m', tanggal_klarifikasi) = ? AND status_final LIKE 'Disetujui%'", 
            (target_month,)
        ).fetchall()
        conn.close()
        
        # === BAGIAN 2: PEMROSESAN DATA (TIDAK BERUBAH) ===
        # (Logika Anda untuk menentukan kode KT, PK, NF, dll. tetap sama)
        
        report_data = {}
        for staff in all_staff:
            jurusan = staff['jurusan']
            detail_jurusan = staff['detail jurusan']
            if jurusan not in report_data:
                report_data[jurusan] = { 'nama_jurusan': detail_jurusan, 'staff_data': {} }
            
            report_data[jurusan]['staff_data'][staff['nip']] = {
                'nama': staff['nama_lengkap'], 'absensi': {},
                'summary_counts': {'KT': 0, 'PK': 0, 'NF': 0, 'FL': 0, 'CT': 0, 'CAP': 0, 'CM': 0, 'CB': 0, 'CS': 0, 'TUBEL': 0, 'GS': 0}
            }
        
        clarif_dict = {(item['nip_pengaju'], item['tanggal_klarifikasi'].split(' ')[0]): item['kategori_surat'] for item in approved_clarifications}

        for record in attendance_data:
            nip = record['nip']
            current_unit_data = next((unit['staff_data'][nip] for unit in report_data.values() if nip in unit['staff_data']), None)
            if not current_unit_data: continue
            try:
                tanggal_obj = datetime.strptime(record['tanggal'], '%Y-%m-%d %H:%M:%S')
                day = tanggal_obj.day
                tanggal_str = tanggal_obj.strftime('%Y-%m-%d')
                status = record['status'] or ''
                jam_masuk = record['jam masuk']
                jam_pulang = record['jam pulang']
                keterangan = record['keterangan'] or ''
                kode = 'PK'

                if "Disetujui" in status:
                    if 'Cuti Tahunan' in keterangan: kode = 'CT'
                    elif 'Cuti Alasan Penting' in keterangan: kode = 'CAP'
                    elif 'Cuti Bersalin' in keterangan: kode = 'CM'
                    elif 'Cuti Besar' in keterangan: kode = 'CB'
                    elif 'Cuti Sakit' in keterangan: kode = 'CS'
                    elif 'Tugas Belajar' in keterangan: kode = 'TUBEL'
                    elif "(Admin)" in status: kode = 'GS'
                    elif (nip, tanggal_str) in clarif_dict:
                        kategori = clarif_dict.get((nip, tanggal_str))
                        if kategori and 'Fleksibel' in kategori: kode = 'FL'
                        else: kode = 'NF'
                    else:
                        kode = 'NF'
                elif jam_masuk and jam_pulang:
                    try:
                        dur = datetime.strptime(jam_pulang, '%H:%M:%S.%f') - datetime.strptime(jam_masuk, '%H:%M:%S.%f')
                    except ValueError:
                        dur = datetime.strptime(jam_pulang, '%H:%M:%S') - datetime.strptime(jam_masuk, '%H:%M:%S')
                    if dur.total_seconds() >= 4 * 3600:
                        kode = 'KT'
                
                # Baris ini salah indentasi di skrip asli Anda, saya perbaiki:
                current_unit_data['absensi'][day] = kode
                if kode in current_unit_data['summary_counts']: # Pastikan kode valid
                    current_unit_data['summary_counts'][kode] += 1
                
            except Exception as e:
                print(f"!! Melewatkan data error untuk NIP {nip} pada tanggal {record['tanggal']}: {e}")
                continue

        report_data_per_jurusan = []
        for jurusan_key, data in report_data.items():
            staff_list = []
            for nip, staff_data in data['staff_data'].items():
                summary_counts = staff_data['summary_counts']
                summary_str = ", ".join([f"{k}:{v}" for k, v in summary_counts.items() if v > 0])
                staff_data['summary'] = summary_str
                staff_list.append(staff_data)
            report_data_per_jurusan.append({ 'nama_jurusan': data['nama_jurusan'], 'staff_data': staff_list })
        
        # === BAGIAN 3: PENULISAN FILE (MENGGANTIKAN PANDAS) ===
        # (Kode boros memori Anda sebelumnya dihapus dan diganti dengan ini)
        
        unique_filename = f"Laporan_Absensi_{target_month}.xlsx"
        
        # Menggunakan folder 'tmp' yang lebih aman untuk cPanel
        temp_dir = os.path.join(current_app.root_path, 'tmp')
        os.makedirs(temp_dir, exist_ok=True)
        file_path = os.path.join(temp_dir, unique_filename)
        
        # 1. Buat Workbook Excel baru
        wb = Workbook()
        wb.remove(wb.active) # Hapus sheet default

        # 2. Loop untuk setiap Jurusan (setiap jurusan jadi 1 sheet)
        for unit_data in report_data_per_jurusan:
            nama_jurusan = unit_data['nama_jurusan']
            staff_list = unit_data['staff_data']
            if not staff_list:
                continue

            # Buat nama sheet yang aman, lalu buat sheet-nya
            sheet_name = ''.join(filter(str.isalnum, nama_jurusan))[:31]
            if not sheet_name: sheet_name = "Data" # Fallback
            ws = wb.create_sheet(title=sheet_name)

            # 3. Tentukan Header (Kolom) secara dinamis
            # Kumpulkan semua hari yang ada datanya
            all_days = set()
            for staff in staff_list:
                all_days.update(staff['absensi'].keys())
            
            sorted_days = sorted(list(all_days))
            
            # Buat header sesuai urutan di file asli Anda
            headers = ['Nama Staf'] + sorted_days + ['Jumlah']
            ws.append(headers) # Tulis header ke Excel

            # 4. Tulis data Staf baris per baris (Streaming)
            for staff in staff_list:
                row_data = []
                row_data.append(staff['nama']) # Kolom 'Nama Staf'
                
                # Loop untuk setiap hari
                for day in sorted_days:
                    # Ambil kode absensi (KT, PK, dll.) untuk hari itu
                    row_data.append(staff['absensi'].get(day, '')) # Isi '' jika kosong
                
                row_data.append(staff['summary']) # Kolom 'Jumlah'
                
                ws.append(row_data) # Tulis baris data ke Excel
            
            # 5. (Opsional) Sesuaikan Lebar Kolom
            for col_idx, col in enumerate(ws.columns, 1):
                max_length = 0
                column_letter = get_column_letter(col_idx)
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = max_length + 2
                ws.column_dimensions[column_letter].width = adjusted_width

        # 6. Simpan file Excel yang sudah jadi
        wb.save(file_path)

        # 7. Kirim file ke user
        return send_from_directory(
            directory=temp_dir, 
            path=unique_filename, 
            as_attachment=True, 
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        print(f"Error saat membuat file Excel: {e}")
        traceback.print_exc()
        flash("Terjadi kesalahan saat membuat file Excel.", "error")
        return redirect(url_for('dashboard_admin'))

@app.route('/riwayat_cuti')
def riwayat_cuti():
    # --- PERBAIKAN: Pengecekan peran yang lebih fleksibel ---
    # Sekarang, semua pengguna yang sudah login bisa mengakses halaman ini.
    if 'user_id' not in session:
        return redirect(url_for('login'))

    nip = session['user_id']
    nama_pengguna = session['user_name'] # Menggunakan nama variabel yang lebih umum
    
    conn = get_db_connection()
    # Query ini sudah benar dan universal, tidak perlu diubah.
    cuti_records = conn.execute(
        "SELECT * FROM cuti_dosen WHERE nip = ? ORDER BY tanggal_mulai DESC", 
        (nip,)
    ).fetchall()
    conn.close()

    # Mengirim nama pengguna ke template
    return render_template('riwayat_cuti.html', riwayat=cuti_records, nama_pengguna=nama_pengguna)


@app.route('/riwayat_cuti_bawahan/<nip>')
def riwayat_cuti_bawahan(nip):
    # Keamanan: Pastikan yang mengakses adalah seorang pimpinan
    ROLES_APPROVAL = ['Admin', 'Kajur', 'Sekjur', 'Wadir1', 'Wadir2', 'Wadir3', 'Direktur']
    if 'user_role' not in session or session['user_role'] not in ROLES_APPROVAL:
        return "Akses Ditolak", 403

    conn = get_db_connection()
    
    # Ambil nama bawahan untuk ditampilkan di judul halaman
    bawahan = conn.execute("SELECT nama_lengkap FROM users WHERE nip = ?", (nip,)).fetchone()
    if not bawahan:
        conn.close()
        return "Pengguna tidak ditemukan", 404
    
    nama_bawahan = bawahan['nama_lengkap']
    
    # Ambil riwayat cuti dari tabel cuti_dosen untuk NIP bawahan tersebut
    cuti_records = conn.execute(
        "SELECT * FROM cuti_dosen WHERE nip = ? ORDER BY tanggal_mulai DESC", 
        (nip,)
    ).fetchall()
    
    conn.close()

    # Render sebuah template HTML BARU yang didedikasikan untuk ini
    return render_template('riwayat_cuti_bawahan.html', riwayat=cuti_records, nama_bawahan=nama_bawahan)

@app.route('/history')
def history():
    # 1. Pengecekan Otentikasi (Tidak ada perubahan)
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    user_nip = session['user_id']
    user_role = session['user_role']
    
    ROLES_APPROVAL = ['Kajur', 'Sekjur', 'Wadir1', 'Wadir2', 'Wadir3', 'Direktur', 'Admin']
    
    # 2. Menentukan NIP Pengaju (Tidak ada perubahan)
    list_nip_pengaju = [user_nip]
    if user_role in ROLES_APPROVAL:
        bawahan_nips = []
        if user_role == 'Sekjur':
            atasan_data = conn.execute("SELECT id_atasan FROM users WHERE nip = ?", (user_nip,)).fetchone()
            if atasan_data and atasan_data['id_atasan']:
                kajur_nip = atasan_data['id_atasan']
                bawahan_nips = conn.execute("SELECT nip FROM users WHERE id_atasan = ?", (kajur_nip,)).fetchall()
                list_nip_pengaju.extend([b['nip'] for b in bawahan_nips])
        elif user_role == 'Admin':
            all_staff = conn.execute("SELECT nip FROM users WHERE role != 'Admin'").fetchall()
            list_nip_pengaju.extend([b['nip'] for b in all_staff])
        else:
            bawahan_nips = conn.execute("SELECT nip FROM users WHERE id_atasan = ?", (user_nip,)).fetchall()
            list_nip_pengaju.extend([b['nip'] for b in bawahan_nips])
            
    # 3. Membersihkan dan Mempersiapkan Query (Tidak ada perubahan)
    list_nips_to_query = list(set(list_nip_pengaju))
    if not list_nips_to_query:
        conn.close()
        return render_template('history.html', records=[])

    placeholders = ', '.join('?' for _ in list_nips_to_query)
    
    query = f"""
        SELECT 
            c.*, 
            u_pengaju.nama_lengkap AS nama_pengaju,
            u_a1.role AS role_approver_1,
            u_a2.role AS role_approver_2
        FROM clarifications c
        JOIN users u_pengaju ON c.nip_pengaju = u_pengaju.nip
        LEFT JOIN users u_a1 ON u_pengaju.id_atasan = u_a1.nip 
        LEFT JOIN users u_a2 ON c.nip_approver_kedua = u_a2.nip 
        WHERE c.nip_pengaju IN ({placeholders})
            OR c.nip_approver_kedua = '{user_nip}'
            OR (u_pengaju.id_atasan = '{user_nip}' AND c.status_persetujuan != 'Final')
        ORDER BY c.tanggal_pengajuan DESC, c.submission_id
    """
    history_records_raw = conn.execute(query, list_nips_to_query).fetchall()
    conn.close()

    # --- PERUBAHAN UTAMA DI SINI ---
    # 4. Melakukan Pengelompokan dan Finalisasi Status Tampilan (Logika Baru)
    grouped_history = {}

    for record in history_records_raw:
        record_dict = dict(record)
        sub_id = record_dict.get('submission_id')
        if not sub_id:
            sub_id = f"individual_{record_dict['id']}"
        
        # Ambil semua data yang relevan dari record
        status_raw = record_dict['status_persetujuan']
        kategori = record_dict['kategori_surat']
        final_status_from_db = record_dict.get('status_final') # Ambil status_final dari DB
        role_a1 = record_dict.get('role_approver_1', "Atasan 1")
        role_a2 = record_dict.get('role_approver_2', "Atasan Final")

        status_persetujuan_display = ""
        
        # LOGIKA BARU: Prioritaskan status_final yang sudah deskriptif dari database
        if final_status_from_db and '(' in final_status_from_db:
            # Jika status_final berisi teks seperti "(Sekjur Setuju)", langsung gunakan!
            status_persetujuan_display = final_status_from_db
        else:
            # Jika tidak, gunakan logika LAMA sebagai fallback untuk data lama/sederhana
            if status_raw == 'Final':
                if final_status_from_db:
                    status_persetujuan_display = final_status_from_db
                elif kategori == 'Non Fleksibel':
                    status_persetujuan_display = "Disetujui Final (pyb)"
                else:
                    status_persetujuan_display = f"Disetujui oleh {role_a1}"
            
            elif status_raw == 'Disetujui_Atasan_1':
                # Ini sekarang hanya fallback jika status_final kosong
                status_persetujuan_display = f"Diteruskan ({role_a1} Setuju), Menunggu {role_a2}" 

            elif status_raw == 'Diajukan':
                status_persetujuan_display = f"Menunggu Persetujuan {role_a1}"
                
            elif status_raw == 'Ditolak':
                catatan = record_dict.get('catatan_revisi') or 'Ditolak'
                status_persetujuan_display = f"Ditolak. Catatan: {catatan}"
            
            else:
                status_persetujuan_display = "Status Tidak Dikenal"

        # Proses pengelompokan (tidak ada perubahan di sini)
        if sub_id not in grouped_history:
            grouped_history[sub_id] = {
                'submission_id': sub_id,
                'nama_lengkap': record_dict['nama_pengaju'],
                'tanggal_pengajuan': record_dict['tanggal_pengajuan'].split(' ')[0],
                'jenis_surat': record_dict['jenis_surat'],
                'status_final': status_persetujuan_display, 
                'kategori_surat': kategori, 
                'catatan_revisi': record_dict['catatan_revisi'] or '-',
                'tanggal_klarifikasi_list': [],
                'file_path': record_dict['file_surat_path'] or record_dict['file_bukti'] 
            }
        
        grouped_history[sub_id]['tanggal_klarifikasi_list'].append(record_dict['tanggal_klarifikasi'].split(' ')[0])

    final_history_records = list(grouped_history.values())
    
    return render_template('history.html', records=final_history_records)
    
@app.route('/preview_bukti/<int:clarification_id>')
def preview_bukti(clarification_id):
    # Keamanan: Pastikan hanya pengguna yang sudah login yang bisa mengakses
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    klarifikasi = conn.execute(
        "SELECT file_bukti FROM clarifications WHERE id = ?", 
        (clarification_id,)
    ).fetchone()
    conn.close()

    if not klarifikasi or not klarifikasi['file_bukti']:
        flash('File bukti tidak ditemukan.', 'error')
        # Kembali ke halaman sebelumnya jika tidak ada file, aman untuk semua peran
        return redirect(request.referrer or url_for('dashboard_admin'))

    # Menggunakan os.path untuk mendapatkan direktori dan nama file
    # Pastikan app.config['UPLOAD_FOLDER'] sudah di-set di awal script Anda
    directory = app.config['UPLOAD_FOLDER']
    filename = os.path.basename(klarifikasi['file_bukti'])

    # Mengirim file untuk ditampilkan (bukan diunduh)
    return send_from_directory(directory, filename)

@app.route('/download_bukti/<int:clarification_id>')
def download_bukti(clarification_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    klarifikasi = conn.execute(
        "SELECT * FROM clarifications WHERE id = ?", 
        (clarification_id,)
    ).fetchone()
    conn.close()

    if not klarifikasi or not klarifikasi['file_bukti']:
        flash('File bukti tidak ditemukan.', 'error')
        return redirect(request.referrer or url_for('dashboard_admin'))

    # Membuat nama file baru yang deskriptif
    file_path_db = klarifikasi['file_bukti']
    directory = app.config['UPLOAD_FOLDER']
    original_filename = os.path.basename(file_path_db)
    
    nama_pengaju = klarifikasi['nama_lengkap'].replace(' ', '_')
    jenis_surat = klarifikasi['jenis_surat'].replace(' ', '_')
    tanggal_klarifikasi = klarifikasi['tanggal_klarifikasi'].split(' ')[0]
    file_extension = os.path.splitext(original_filename)[1]

    new_filename = f"Bukti_{jenis_surat}_{nama_pengaju}_{tanggal_klarifikasi}{file_extension}"

    # Mengirim file dengan perintah untuk mengunduh (as_attachment=True)
    return send_from_directory(
        directory, 
        original_filename, 
        as_attachment=True, 
        download_name=new_filename
    )

@app.route('/uploads/<path:filename>')
def serve_uploaded_file(filename):
    # Keamanan: Pastikan hanya pengguna yang sudah login yang bisa mengakses file
    if 'user_id' not in session:
        return redirect(url_for('login'))
        
    # Mengirim file dari folder UPLOAD_FOLDER untuk ditampilkan di browser
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

# --- (BAGIAN BARU UNTUK MENERIMA DATA DARI LOKAL) ---

# Tentukan Kunci Rahasia. Ini harus SAMA PERSIS dengan di skrip lokal Anda.
# Ganti "KUNCI_RAHASIA_SAYA_YANG_SANGAT_PANJANG" dengan password Anda sendiri
API_SECRET_KEY = os.getenv("API_SECRET_KEY", "KUNCI_RAHASIA_SAYA_YANG_SANGAT_PANJANG")

def get_db_connection_api():
    """Fungsi koneksi DB khusus untuk API, agar tidak bentrok"""
    # Gunakan DATABASE_PATH yang sudah Anda definisikan di atas (baris 40-an)
    conn = sqlite3.connect(DATABASE_PATH) 
    conn.row_factory = sqlite3.Row
    return conn

@app.route('/api/submit_raw_logs', methods=['POST'])
def handle_raw_logs():
    """
    (VERSI 2 - DENGAN LIVE FEED)
    Menerima data mentah dari lokal dan menyimpannya ke 2 tabel:
    1. log_queue (Untuk diproses oleh Cron Job)
    2. raw_attendance_log (Untuk "Live Feed" di halaman login)
    """
    try:
        data = request.get_json()
        
        # 1. Verifikasi Keamanan
        if not data or data.get('secret_key') != API_SECRET_KEY:
            print("Peringatan API: Upaya akses ditolak (kunci salah).")
            abort(403)
            
        logs = data.get('logs', [])
        if not logs:
            return jsonify({"status": "ok", "message": "Tidak ada log baru."}), 200

        conn = get_db_connection_api()
        cursor = conn.cursor()
        
        # --- (BARU) BUAT TABEL UNTUK LIVE FEED ---
        # Tabel ini akan menyimpan log mentah untuk ditampilkan di halaman login
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS raw_attendance_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                pin TEXT,
                waktu DATETIME,
                nama_lengkap TEXT 
            )
        """)
        # Buat tabel antrian (jika belum ada)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS log_queue (
                id INTEGER PRIMARY KEY AUTOINCREMENT, pin TEXT, waktu TEXT, status TEXT DEFAULT 'pending'
            )
        """)
        
        # --- (BARU) Ambil "Kamus" Nama Dosen ---
        # Kita butuh ini agar "Live Feed" bisa menampilkan nama, bukan cuma PIN
        cursor.execute("SELECT id_absen_mesin, nama_lengkap FROM users WHERE id_absen_mesin IS NOT NULL")
        # Buat kamus pemetaan: {'1095': 'drh. Sujatmiko, S.KM.', ...}
        users_map = {row['id_absen_mesin']: row['nama_lengkap'] for row in cursor.fetchall()}

        # Siapkan data untuk 2 tabel
        data_to_queue = []
        data_to_live_feed = []
        
        for log in logs:
            pin = log.get('pin')
            waktu = log.get('waktu')
            
            # 1. Siapkan untuk log_queue (untuk diproses oleh Cron Job)
            data_to_queue.append((pin, waktu))
            
            # 2. Siapkan untuk raw_attendance_log (untuk Live Feed)
            nama = users_map.get(pin, f'PIN {pin}') # Ambil nama dari kamus, atau tampilkan PIN
            data_to_live_feed.append((
                pin,
                waktu,
                nama
            ))

        # Masukkan data ke 2 tabel
        cursor.executemany("INSERT INTO log_queue (pin, waktu) VALUES (?, ?)", data_to_queue)
        cursor.executemany(
            "INSERT INTO raw_attendance_log (pin, waktu, nama_lengkap) VALUES (?, ?, ?)", 
            data_to_live_feed
        )
        
        conn.commit()
        conn.close()
        
        print(f"API Sukses: Menerima {len(logs)} log. Disimpan ke log_queue dan raw_attendance_log.")
        return jsonify({"status": "success", "received": len(logs)}), 200

    except Exception as e:
        print(f"Error fatal di API submit_raw_logs: {e}")
        traceback.print_exc()
        return jsonify({"status": "error", "message": str(e)}), 500

if __name__ == "__main__":
    # Hanya untuk lokal development
    if not os.path.exists(app.config["UPLOAD_FOLDER"]):
        os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)

    debug_mode = str(os.environ.get("FLASK_DEBUG", "0")).lower() in ("1", "true", "yes")
    port = int(os.environ.get("PORT", 5000))

    app.run(host="0.0.0.0", port=port, debug=debug_mode)




# --- 1. KONFIGURASI VAPID KEYS ---
# Letakkan ini di bagian atas app.py, di bawah baris import

# --- VAPID keys (ambil dari environment) ---
VAPID_PRIVATE_KEY = os.getenv("VAPID_PRIVATE_KEY")
VAPID_PUBLIC_KEY  = os.getenv("VAPID_PUBLIC_KEY")
VAPID_MAILTO      = os.getenv("VAPID_MAILTO", "admin@example.com")
VAPID_CLAIMS = {"sub": f"mailto:{VAPID_MAILTO}"}

# --- 2. ENDPOINT UNTUK MENERIMA DATA SUBSCRIPTION DARI BROWSER ---
@app.route('/api/subscribe', methods=['POST'])
def subscribe():
    # Ambil data subscription dari request JSON
    subscription_data = request.get_json()
    if not subscription_data:
        return jsonify({"error": "No subscription data provided"}), 400

    # Identifikasi user yang sedang login dari session
    user_nip = session.get('user_id') 
    if not user_nip:
        return jsonify({"error": "User not authenticated"}), 401

    try:
        # Simpan data subscription ke database
        conn = sqlite3.connect('database.db')
        conn.row_factory = sqlite3.Row
        subscription_json = json.dumps(subscription_data)
        
        cursor = conn.cursor()
        cursor.execute("UPDATE users SET push_subscription_info = ? WHERE nip = ?", 
                       (subscription_json, user_nip))
        conn.commit()
        conn.close()
        
        print(f"[SUCCESS] Subscription berhasil disimpan untuk NIP: {user_nip}")
        return jsonify({"success": True}), 200

    except Exception as e:
        print(f"[ERROR] Gagal menyimpan subscription: {e}")
        return jsonify({"error": str(e)}), 500

# --- 3. FUNGSI UTAMA UNTUK MENGIRIM NOTIFIKASI ---
def send_push_notification(target_nip, title, body, url="/"):
    """
    Mengirim notifikasi push ke NIP tertentu.
    """
    try:
        # Ambil data subscription user dari database berdasarkan NIP target
        conn = sqlite3.connect('database.db')
        conn.row_factory = sqlite3.Row
        cursor = conn.cursor()
        cursor.execute("SELECT push_subscription_info FROM users WHERE nip = ?", (target_nip,))
        result = cursor.fetchone()
        conn.close()

        if result and result['push_subscription_info']:
            # Ubah string JSON dari database kembali menjadi dictionary
            subscription_info = json.loads(result['push_subscription_info'])
            
            # Siapkan data payload notifikasi
            payload = {
                "title": title,
                "body": body,
                "url": url
            }

            # Kirim notifikasi menggunakan webpush
            webpush(
                subscription_info=subscription_info,
                data=json.dumps(payload),
                vapid_private_key=VAPID_PRIVATE_KEY,
                vapid_claims=VAPID_CLAIMS.copy()
            )
            print(f"Push notification sent successfully to NIP: {target_nip}")
            return True
        else:
            print(f"No subscription info found for NIP: {target_nip}")
            return False

    except WebPushException as ex:
        print(f"WebPushException error for NIP {target_nip}: {ex}")
        if ex.response and ex.response.status_code == 410:
            print("Subscription expired or invalid. Consider removing from DB.")
        return False
    except Exception as e:
        print(f"Generic error sending push notification: {e}")
        return False

@app.route('/kelola_pengumuman', methods=['GET', 'POST'])
def kelola_pengumuman():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_db_connection()
    
    if request.method == 'POST':
        judul = request.form['judul']
        isi = request.form['isi']
        # 'is_active' akan ada jika checkbox dicentang
        is_active = 1 if 'is_active' in request.form else 0
        admin_name = session.get('user_name', 'Admin')
        
        # Update pengumuman yang sudah ada (kita asumsikan hanya ada 1)
        conn.execute(
            "UPDATE pengumuman SET judul = ?, isi = ?, is_active = ?, diupdate_oleh = ?, tanggal_update = CURRENT_TIMESTAMP WHERE id = 1",
            (judul, isi, is_active, admin_name)
        )
        conn.commit()
        conn.close()
        
        flash('Pengumuman berhasil diperbarui.', 'success')
        return redirect(url_for('kelola_pengumuman'))

    # Bagian GET: Tampilkan data pengumuman yang ada ke form
    pengumuman = conn.execute("SELECT * FROM pengumuman WHERE id = 1").fetchone()
    conn.close()
    
    return render_template('kelola_pengumuman.html', pengumuman=pengumuman)

# Fungsi bantuan untuk membuat URL yang bersih dari judul artikel
def create_slug(title):
    # Mengganti spasi dengan strip dan membersihkan karakter non-alfanumerik
    slug = title.lower().replace(' ', '-')
    return "".join(c for c in slug if c.isalnum() or c == '-')

# Halaman untuk menampilkan DAFTAR semua artikel (untuk admin)
@app.route('/admin/artikel')
def admin_artikel_list():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))
    conn = get_db_connection()
    artikel_list = conn.execute("SELECT id, judul, status, tanggal_update FROM artikel ORDER BY tanggal_update DESC").fetchall()
    conn.close()
    return render_template('admin_artikel_list.html', artikel_list=artikel_list)

# Halaman untuk MENAMBAH artikel baru
@app.route('/admin/artikel/tambah', methods=['GET', 'POST'])
def admin_artikel_tambah():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))
    
    if request.method == 'POST':
        judul = request.form['judul']
        konten = request.form['konten']
        status = request.form['status']
        slug = create_slug(judul)
        penulis = session.get('user_name', 'Admin')
        
        conn = get_db_connection()
        conn.execute(
            "INSERT INTO artikel (judul, slug, konten, status, penulis) VALUES (?, ?, ?, ?, ?)",
            (judul, slug, konten, status, penulis)
        )
        conn.commit()
        conn.close()
        flash('Artikel baru berhasil disimpan.', 'success')
        return redirect(url_for('admin_artikel_list'))
        
    # Saat halaman diakses (GET), tampilkan form kosong
    return render_template('admin_artikel_form.html', form_title="Tambah Artikel Baru", artikel=None)

# Halaman untuk MENGEDIT artikel yang sudah ada
@app.route('/admin/artikel/edit/<int:artikel_id>', methods=['GET', 'POST'])
def admin_artikel_edit(artikel_id):
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))
        
    conn = get_db_connection()

    if request.method == 'POST':
        judul = request.form['judul']
        konten = request.form['konten']
        status = request.form['status']
        slug = create_slug(judul) # Buat slug baru jika judul berubah
        
        conn.execute(
            "UPDATE artikel SET judul=?, slug=?, konten=?, status=?, tanggal_update=CURRENT_TIMESTAMP WHERE id=?",
            (judul, slug, konten, status, artikel_id)
        )
        conn.commit()
        conn.close()
        flash('Artikel berhasil diperbarui.', 'success')
        return redirect(url_for('admin_artikel_list'))

    # Saat halaman diakses (GET), ambil data artikel dan tampilkan di form
    artikel = conn.execute("SELECT * FROM artikel WHERE id = ?", (artikel_id,)).fetchone()
    conn.close()
    return render_template('admin_artikel_form.html', form_title="Edit Artikel", artikel=artikel)

# Aksi untuk MENGHAPUS artikel
@app.route('/admin/artikel/hapus/<int:artikel_id>', methods=['POST'])
def admin_artikel_hapus(artikel_id):
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))
        
    conn = get_db_connection()
    conn.execute("DELETE FROM artikel WHERE id = ?", (artikel_id,))
    conn.commit()
    conn.close()
    flash('Artikel telah dihapus.', 'success')
    return redirect(url_for('admin_artikel_list'))

@app.route('/artikel')
def artikel_list():
    # Ambil kata kunci pencarian dari URL (contoh: /artikel?q=cuti)
    search_query = request.args.get('q', '')
    
    conn = get_db_connection()
    
    if search_query:
        # Jika ada kata kunci pencarian, jalankan query dengan filter LIKE
        search_term = f"%{search_query}%"
        artikel_list = conn.execute(
            """
            SELECT id, judul, slug, konten, penulis, tanggal_publikasi 
            FROM artikel 
            WHERE status = 'Published' AND (judul LIKE ? OR konten LIKE ?)
            ORDER BY tanggal_publikasi DESC
            """,
            (search_term, search_term)
        ).fetchall()
    else:
        # Jika tidak ada pencarian, tampilkan semua artikel seperti biasa
        artikel_list = conn.execute(
            "SELECT id, judul, slug, konten, penulis, tanggal_publikasi FROM artikel WHERE status = 'Published' ORDER BY tanggal_publikasi DESC"
        ).fetchall()
        
    conn.close()
    
    # Kirim kata kunci pencarian ke template agar bisa ditampilkan
    return render_template('artikel_list.html', artikel_list=artikel_list, search_query=search_query)

@app.route('/artikel/<slug>', methods=['GET', 'POST'])
def artikel_detail(slug):
    conn = get_db_connection()
    
    # Ambil data artikel (logika ini tetap sama)
    artikel = conn.execute("SELECT * FROM artikel WHERE slug = ? AND status = 'Published'", (slug,)).fetchone()
    
    if artikel is None:
        conn.close()
        return "Artikel tidak ditemukan", 404

    # --- LOGIKA BARU UNTUK MENANGANI PENGIRIMAN KOMENTAR (POST) ---
    if request.method == 'POST':
        nip = request.form['nip']
        isi_komentar = request.form['isi_komentar']
        artikel_id = request.form['artikel_id']
        
        # Validasi NIP: Cek apakah NIP ada di tabel users
        user = conn.execute("SELECT nama_lengkap FROM users WHERE nip = ?", (nip,)).fetchone()
        
        if user:
            # Jika NIP valid, simpan komentar
            nama_pengomentar = user['nama_lengkap']
            conn.execute(
                "INSERT INTO komentar (artikel_id, nip_pengomentar, nama_pengomentar, isi_komentar) VALUES (?, ?, ?, ?)",
                (artikel_id, nip, nama_pengomentar, isi_komentar)
            )
            conn.commit()
            flash('Komentar Anda berhasil dikirim.', 'success')
        else:
            # Jika NIP tidak valid, kirim pesan error
            flash('NIP tidak terdaftar. Anda tidak bisa mengirim komentar.', 'error')
        
        # Redirect kembali ke halaman artikel yang sama
        return redirect(url_for('artikel_detail', slug=slug))

    # --- LOGIKA BARU UNTUK MENAMPILKAN KOMENTAR (GET) ---
    komentar_list = conn.execute(
        "SELECT * FROM komentar WHERE artikel_id = ? ORDER BY tanggal_komentar ASC", 
        (artikel['id'],)
    ).fetchall()
    
    conn.close()
    
    # Kirim daftar komentar ke template
    return render_template('artikel_detail.html', artikel=artikel, komentar_list=komentar_list)

@app.template_filter('format_tanggal_indo')
def format_tanggal_indonesia(value):
    """Mengubah string tanggal YYYY-MM-DD HH:MM:SS menjadi 'DD NamaBulan YYYY'."""
    if not value:
        return ""
    try:
        # Coba parsing dengan format lengkap terlebih dahulu
        dt_object = datetime.strptime(value, '%Y-%m-%d %H:%M:%S')
    except ValueError:
        try:
            # Jika gagal, coba parsing dengan format tanggal saja
            dt_object = datetime.strptime(value, '%Y-%m-%d')
        except ValueError:
            return value # Jika format tidak dikenali, kembalikan nilai asli
            
    # Format ke '05 Oktober 2025'
    return dt_object.strftime('%d %B %Y')

@app.route('/files/<path:sub_path>')
def serve_file(sub_path):
    """Melayani file dari subfolder tertentu, memastikan keamanan."""
    
    base_dir = app.config['UPLOAD_FOLDER']
    full_path = os.path.join(base_dir, sub_path)
    
    # Pengecekan Keamanan: Memastikan path file berada di dalam UPLOAD_FOLDER
    # Fungsi os.path.abspath mencegah serangan direktori traversal
    if not os.path.abspath(full_path).startswith(os.path.abspath(base_dir)):
        abort(404) 

    directory = os.path.dirname(full_path)
    filename = os.path.basename(full_path)
    
    # HANYA melayani file dari folder 'uploads' dan subfoldernya
    return send_from_directory(directory, filename)

@app.route('/dashboard_adm_jurusan', methods=['GET', 'POST'])
def dashboard_adm_jurusan():
    # 1. Keamanan: Pastikan role adalah 'Adm'
    if 'user_role' not in session or session['user_role'] != 'Adm':
        return redirect(url_for('login'))

    # 2. Ambil jurusan dari admin yang login
    admin_jurusan = session.get('user_jurusan')
    if not admin_jurusan:
        flash("Data jurusan untuk akun Anda tidak ditemukan. Hubungi Admin.", "error")
        return redirect(url_for('login'))

    conn = get_db_connection()

    # --- PERUBAHAN 1: Mengambil parameter paginasi dan filter bulan ---
    page = request.args.get('page', 1, type=int)
    per_page = 10  # Tampilkan 10 riwayat per halaman

    if request.method == 'POST':
        # Jika form disubmit, ambil semua filter dari form
        search_query = request.form.get('search_query', '').strip()
        search_kategori = request.form.get('search_kategori', '')
        search_bulan = request.form.get('search_bulan', '')
        # Simpan filter ke session agar tidak hilang saat ganti halaman
        session['adm_filters'] = {'query': search_query, 'kategori': search_kategori, 'bulan': search_bulan}
    else:
        # Jika GET (ganti halaman), ambil filter dari session
        filters = session.get('adm_filters', {})
        search_query = filters.get('query', '')
        search_kategori = filters.get('kategori', '')
        search_bulan = filters.get('bulan', datetime.now().strftime('%Y-%m')) # Default bulan ini

    # --- AKHIR PERUBAHAN 1 ---

    # 4. Ambil semua dosen di jurusan (logika ini tidak berubah)
    dosen_in_jurusan = conn.execute(
        "SELECT nip, nama_lengkap, jatah_cuti_tahunan FROM users WHERE jurusan = ? AND role != 'Adm' ORDER BY nama_lengkap",
        (admin_jurusan,)
    ).fetchall()
    list_nip_dosen = [dosen['nip'] for dosen in dosen_in_jurusan]
    
    # ... (Logika untuk 'dosen_cuti_list' tidak perlu diubah, saya singkat)
    all_cuti_history = {}
    if list_nip_dosen:
        placeholders_cuti = ', '.join('?' for _ in list_nip_dosen)
        cuti_raw = conn.execute(f"SELECT * FROM cuti_dosen WHERE nip IN ({placeholders_cuti}) ORDER BY tanggal_mulai DESC", list_nip_dosen).fetchall()
        for cuti in cuti_raw:
            nip = cuti['nip']
            if nip not in all_cuti_history: all_cuti_history[nip] = []
            all_cuti_history[nip].append(dict(cuti))
    dosen_cuti_list = []
    current_year = str(datetime.now().year)
    for dosen in dosen_in_jurusan:
        total_cuti_terpakai_data = conn.execute("SELECT COUNT(*) as total FROM attendance WHERE nip = ? AND status LIKE 'Disetujui%' AND keterangan LIKE '%Cuti Tahunan%' AND strftime('%Y', tanggal) = ?", (dosen['nip'], current_year)).fetchone()
        jatah_cuti = dosen['jatah_cuti_tahunan'] or 0
        terpakai = total_cuti_terpakai_data['total'] or 0
        dosen_cuti_list.append({'nip': dosen['nip'], 'nama_lengkap': dosen['nama_lengkap'], 'jatah_cuti': jatah_cuti, 'cuti_terpakai': terpakai, 'sisa_cuti': jatah_cuti - terpakai, 'riwayat_cuti': all_cuti_history.get(dosen['nip'], [])})
    # ... (Akhir logika 'dosen_cuti_list')

    # --- PERUBAHAN 2: Logika Query Klarifikasi dengan Filter dan Paginasi ---
    approved_records = []
    rejected_records = []
    total_records = 0
    total_pages = 0

    if list_nip_dosen:
        placeholders = ', '.join('?' for _ in list_nip_dosen)
        
        # Query dasar untuk menghitung TOTAL data yang cocok dengan filter
        count_query = f"SELECT COUNT(DISTINCT c.submission_id) FROM clarifications c JOIN users u ON c.nip_pengaju = u.nip WHERE c.nip_pengaju IN ({placeholders}) AND c.status_final IS NOT NULL"
        
        # Query dasar untuk mengambil DATA
        base_query = f"""
            SELECT c.*, u.nama_lengkap 
            FROM clarifications c
            JOIN users u ON c.nip_pengaju = u.nip
            WHERE c.nip_pengaju IN ({placeholders}) AND c.status_final IS NOT NULL
        """
        params = list(list_nip_dosen)
        
        # Tambahkan filter ke kedua query
        if search_query:
            count_query += " AND (c.nip_pengaju LIKE ? OR u.nama_lengkap LIKE ?)"
            base_query += " AND (c.nip_pengaju LIKE ? OR u.nama_lengkap LIKE ?)"
            params.extend([f'%{search_query}%', f'%{search_query}%'])
        if search_kategori:
            count_query += " AND c.kategori_surat = ?"
            base_query += " AND c.kategori_surat = ?"
            params.append(search_kategori)
        if search_bulan:
            # Filter berdasarkan bulan pengajuan
            count_query += " AND strftime('%Y-%m', c.tanggal_klarifikasi) = ?"
            base_query += " AND strftime('%Y-%m', c.tanggal_klarifikasi) = ?"
            params.append(search_bulan)

        # Eksekusi query untuk menghitung total
        total_records = conn.execute(count_query, params).fetchone()[0]
        total_pages = (total_records + per_page - 1) // per_page
        offset = (page - 1) * per_page

        # Tambahkan ORDER BY dan Paginasi (LIMIT/OFFSET) HANYA ke query utama
        base_query += " ORDER BY c.tanggal_pengajuan DESC, c.submission_id LIMIT ? OFFSET ?"
        params.extend([per_page, offset])

        all_history_raw = conn.execute(base_query, params).fetchall()
        
        # Logika grouping dan pemisahan data (tidak berubah)
        grouped_history = {}
        for record in all_history_raw:
            sub_id = record['submission_id']
            if sub_id not in grouped_history:
                grouped_history[sub_id] = {'submission_id': sub_id, 'tanggal_pengajuan': record['tanggal_pengajuan'], 'nip_pengaju': record['nip_pengaju'], 'nama_lengkap': record['nama_lengkap'], 'jenis_surat': record['jenis_surat'], 'status_final': record['status_final'], 'catatan_revisi': record['catatan_revisi'], 'file_path': record['file_surat_path'] or record['file_bukti'], 'tanggal_klarifikasi_list': []}
            tgl_klar_obj = datetime.strptime(record['tanggal_klarifikasi'], '%Y-%m-%d %H:%M:%S')
            grouped_history[sub_id]['tanggal_klarifikasi_list'].append(tgl_klar_obj.strftime('%d/%m/%Y'))
        for group in grouped_history.values():
            if 'Disetujui' in group['status_final']: approved_records.append(group)
            elif 'Ditolak' in group['status_final']: rejected_records.append(group)

    conn.close()

    # --- PERUBAHAN 3: Kirim variabel baru ke template ---
    return render_template(
        'dashboard_adm_jurusan.html',
        dosen_cuti_list=dosen_cuti_list,
        approved_records=approved_records,
        rejected_records=rejected_records,
        search_query=search_query,
        search_kategori=search_kategori,
        search_bulan=search_bulan, # Kirim bulan yang dipilih
        current_page=page,         # Kirim halaman saat ini
        total_pages=total_pages    # Kirim total halaman
    )

@app.route('/download_all_klarifikasi_bukti')
def download_all_klarifikasi_bukti():
    if 'user_role' not in session or session['user_role'] != 'Adm':
        abort(403)

    admin_jurusan = session.get('user_jurusan')
    if not admin_jurusan:
        flash("Data jurusan tidak ditemukan.", "error")
        return redirect(url_for('dashboard_adm_jurusan'))

    # --- Ambil filter dari session ---
    filters = session.get('adm_filters', {})
    search_bulan = filters.get('bulan') # Akan bernilai None jika tidak ada filter bulan

    conn = get_db_connection()
    list_nip_dosen = [row['nip'] for row in conn.execute("SELECT nip FROM users WHERE jurusan = ?", (admin_jurusan,)).fetchall()]
    
    if not list_nip_dosen:
        flash("Tidak ada dosen di jurusan ini untuk diunduh buktinya.", "warning")
        conn.close() 
        return redirect(url_for('dashboard_adm_jurusan'))

    # --- Modifikasi Query dan Parameter ---
    placeholders = ', '.join('?' for _ in list_nip_dosen)
    query = f"""
        SELECT file_surat_path, file_bukti FROM clarifications
        WHERE nip_pengaju IN ({placeholders}) AND status_final LIKE 'Disetujui%'
    """
    params = list(list_nip_dosen) # Mulai dengan parameter NIP

    # Tambahkan filter bulan ke query JIKA ada
    if search_bulan:
        query += " AND strftime('%Y-%m', tanggal_klarifikasi) = ?"
        params.append(search_bulan)

    files_to_zip = conn.execute(query, params).fetchall()
    conn.close()

    if not files_to_zip:
        flash("Tidak ada file bukti klarifikasi yang disetujui untuk filter yang dipilih.", "warning")
        return redirect(url_for('dashboard_adm_jurusan'))

    # --- PERBAIKAN UNTUK CPANEL ---

    # 1. Tentukan nama file ZIP yang dinamis
    if search_bulan:
        zip_filename = f"bukti_klarifikasi_{admin_jurusan}_{search_bulan}.zip"
    else:
        zip_filename = f"bukti_klarifikasi_{admin_jurusan}_Semua_Bulan.zip"
    
    # 2. Tentukan path sementara untuk menyimpan file ZIP
    temp_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tmp') 
    os.makedirs(temp_dir, exist_ok=True) # Buat folder 'tmp' jika belum ada
    file_path = os.path.join(temp_dir, zip_filename)

    # 3. Tulis file ZIP langsung ke 'file_path', BUKAN ke 'memory_file'
    with zipfile.ZipFile(file_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for record in files_to_zip:
            file_path_relative = record['file_surat_path'] or record['file_bukti']
            if file_path_relative:
                # Pastikan path UPLOAD_FOLDER sudah benar di config Anda
                file_path_absolute = os.path.join(app.config['UPLOAD_FOLDER'], file_path_relative)
                if os.path.exists(file_path_absolute):
                    zf.write(file_path_absolute, arcname=file_path_relative)
                else:
                    print(f"Peringatan: File tidak ditemukan di disk: {file_path_absolute}")

    # 4. Kirim file dari direktori/folder 'tmp'
    return send_from_directory(
        directory=temp_dir, 
        path=zip_filename, 
        as_attachment=True, 
        mimetype='application/zip'
    )
    # --- AKHIR PERBAIKAN ---

@app.route('/download_all_cuti_bukti')
def download_all_cuti_bukti():
    if 'user_role' not in session or session['user_role'] != 'Adm':
        abort(403)

    admin_jurusan = session.get('user_jurusan')
    if not admin_jurusan:
        flash("Data jurusan tidak ditemukan.", "error")
        return redirect(url_for('dashboard_adm_jurusan'))

    conn = get_db_connection()
    list_nip_dosen = [row['nip'] for row in conn.execute("SELECT nip FROM users WHERE jurusan = ?", (admin_jurusan,)).fetchall()]

    if not list_nip_dosen:
        flash("Tidak ada dosen di jurusan ini untuk diunduh buktinya.", "warning")
        conn.close() # Ditambahkan untuk menutup koneksi jika tidak ada dosen
        return redirect(url_for('dashboard_adm_jurusan'))

    placeholders = ', '.join('?' for _ in list_nip_dosen)
    query = f"SELECT file_surat_cuti FROM cuti_dosen WHERE nip IN ({placeholders}) AND file_surat_cuti IS NOT NULL"
    files_to_zip = conn.execute(query, list_nip_dosen).fetchall()
    conn.close()

    if not files_to_zip:
        flash("Tidak ada file bukti cuti untuk diunduh.", "warning")
        return redirect(url_for('dashboard_adm_jurusan'))

    # --- PERBAIKAN UNTUK CPANEL ---

    # 1. Tentukan nama file ZIP
    zip_filename = f"bukti_file_cuti_dosen_{admin_jurusan}.zip"
    
    # 2. Tentukan path sementara
    temp_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tmp') 
    os.makedirs(temp_dir, exist_ok=True) # Buat folder 'tmp' jika belum ada
    file_path = os.path.join(temp_dir, zip_filename)

    # 3. Tulis file ZIP langsung ke 'file_path', BUKAN ke 'memory_file'
    with zipfile.ZipFile(file_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        for record in files_to_zip:
            file_path_relative = record['file_surat_cuti']
            if file_path_relative: # Pastikan tidak None
                file_path_absolute = os.path.join(app.config['UPLOAD_FOLDER'], file_path_relative)
                if os.path.exists(file_path_absolute):
                    zf.write(file_path_absolute, arcname=file_path_relative)
                else:
                    print(f"Peringatan: File cuti tidak ditemukan di disk: {file_path_absolute}")
    
    # 4. Kirim file dari direktori/folder 'tmp'
    return send_from_directory(
        directory=temp_dir, 
        path=zip_filename, 
        as_attachment=True, 
        mimetype='application/zip'
    )
    # --- AKHIR PERBAIKAN ---

def _generate_laporan_makan_data(target_month, jurusan=None):
    """Fungsi internal untuk memproses data laporan uang makan dengan logika yang diperbaiki."""
    conn = get_db_connection()
    
    year, month = map(int, target_month.split('-'))
    num_days = calendar.monthrange(year, month)[1]
    
    holidays_raw = conn.execute("SELECT tanggal_libur FROM hari_libur WHERE strftime('%Y-%m', tanggal_libur) = ?", (target_month,)).fetchall()
    holidays = {datetime.strptime(h['tanggal_libur'], '%Y-%m-%d').date() for h in holidays_raw}

    work_days_in_month = []
    for day in range(1, num_days + 1):
        current_date = date(year, month, day)
        if current_date.weekday() < 5 and current_date not in holidays:
            work_days_in_month.append(day)
    
    total_work_days = len(work_days_in_month)
    selected_bulan_formatted = datetime(year, month, 1).strftime("%B %Y")

    query_staff = "SELECT nip, nama_lengkap, status_asn FROM users WHERE role != 'Admin' AND role != 'Adm'"
    params_staff = [] # Siapkan list parameter kosong

    # Jika parameter 'jurusan' diberikan (tidak None)
    if jurusan:
        query_staff += " AND jurusan = ?"  # Tambahkan filter 'AND' ke kueri
        params_staff.append(jurusan)       # Tambahkan nilai 'jurusan' ke list parameter
    
    # Jalankan kueri yang sudah dinamis
    all_staff = conn.execute(query_staff, params_staff).fetchall()
    attendance_data = conn.execute("SELECT * FROM attendance WHERE strftime('%Y-%m', tanggal) = ?", (target_month,)).fetchall()
    clarification_data = conn.execute("SELECT * FROM clarifications WHERE strftime('%Y-%m', tanggal_klarifikasi) = ? AND status_final LIKE '%Disetujui%'", (target_month,)).fetchall()
    conn.close()

    attendance_map = { (rec['nip'], datetime.strptime(rec['tanggal'], '%Y-%m-%d %H:%M:%S').day): rec for rec in attendance_data }
    clarif_map = { (rec['nip_pengaju'], datetime.strptime(rec['tanggal_klarifikasi'], '%Y-%m-%d %H:%M:%S').day): rec for rec in clarification_data }

    final_report_data = []
    for staff in all_staff:
        nip = staff['nip']
        staff_report = {
            "nip": nip, "nama_lengkap": staff['nama_lengkap'], "status_asn": staff['status_asn'],
            "jumlah_kehadiran": 0, "CT": 0, "CAP": 0, "CM": 0, "CB": 0, "CS": 0, "DL": 0, "Alpa": 0, "TUBEL": 0,
            "detail_CT": [], "detail_CAP": [], "detail_CM": [], "detail_CB": [], "detail_CS": [], "detail_DL": [], "detail_Alpa": [], "detail_TUBEL": []
        }
        
        kt_count = 0
        nf_count = 0

        for day in work_days_in_month:
            key = (nip, day)
            att_rec = attendance_map.get(key)
            clarif_rec = clarif_map.get(key)
            
            # --- PERBAIKAN LOGIKA UTAMA DI SINI ---
            # Asumsi default adalah Alpa, lalu timpa jika ada kondisi lain
            is_accounted_for = False
            
            if att_rec:
                status, keterangan = (att_rec['status'] or ''), (att_rec['keterangan'] or '')
                
                # Prioritas 1: Cek Cuti
                if "Disetujui" in status:
                    if 'Cuti Tahunan' in keterangan: staff_report["CT"] += 1; staff_report["detail_CT"].append(str(day)); is_accounted_for = True
                    elif 'Cuti Alasan Penting' in keterangan: staff_report["CAP"] += 1; staff_report["detail_CAP"].append(str(day)); is_accounted_for = True
                    elif 'Cuti Bersalin' in keterangan: staff_report["CM"] += 1; staff_report["detail_CM"].append(str(day)); is_accounted_for = True
                    elif 'Cuti Besar' in keterangan: staff_report["CB"] += 1; staff_report["detail_CB"].append(str(day)); is_accounted_for = True
                    elif 'Cuti Sakit' in keterangan: staff_report["CS"] += 1; staff_report["detail_CS"].append(str(day)); is_accounted_for = True
                    elif 'Tugas Belajar' in keterangan: staff_report["TUBEL"] += 1; staff_report["detail_TUBEL"].append(str(day)); is_accounted_for = True

            # Prioritas 2: Cek Klarifikasi (hanya jika bukan Cuti)
            # +++ KODE BARU YANG LEBIH BAIK +++
            if not is_accounted_for and clarif_rec:
                # Ambil nilai kategori menggunakan bracket, karena clarif_rec adalah objek sqlite3.Row
                kategori_surat_raw = clarif_rec['kategori_surat'] # <-- PERBAIKAN DI SINI
                
                # Hanya proses jika ada nilainya
                if kategori_surat_raw:
                    kategori = kategori_surat_raw.strip()
                    
                    # Ganti '==' menjadi '.startswith()' agar lebih fleksibel
                    if kategori.startswith('Fleksibel'): # <-- PERBAIKAN
                        staff_report["DL"] += 1; staff_report["detail_DL"].append(str(day)); is_accounted_for = True
                    elif kategori.startswith('Non Fleksibel'): # <-- PERBAIKAN
                        nf_count += 1; is_accounted_for = True
            
            # Prioritas 3: Cek Kehadiran Fisik Penuh (hanya jika bukan Cuti atau Klarifikasi)
            if not is_accounted_for and att_rec and att_rec['jam masuk'] and att_rec['jam pulang']:
                kt_count += 1
                is_accounted_for = True

                        # --- BLOK BARU UNTUK MENANGANI PERSETUJUAN ADMIN (KAHAR) ---
            if not is_accounted_for and att_rec and "Disetujui (Admin)" in (att_rec['status'] or ''):
                # Ini menangani kasus 'Gangguan Sistem' yang disetujui Admin
                # dan BUKAN Cuti (karena Cuti sudah ditangani di prioritas 1)
                nf_count += 1 # Kita anggap sebagai kehadiran yang sah (dihitung)
                is_accounted_for = True
            # --- AKHIR BLOK BARU ---
            
            # Jika setelah semua cek, statusnya masih belum terhitung, maka Alpa
            if not is_accounted_for:
                staff_report["Alpa"] += 1; staff_report["detail_Alpa"].append(str(day))
        
        staff_report["jumlah_kehadiran"] = kt_count + nf_count

        keterangan_final = []
        if staff_report["detail_CT"]: keterangan_final.append(f"CT: {','.join(staff_report['detail_CT'])}")
        if staff_report["detail_CAP"]: keterangan_final.append(f"CAP: {','.join(staff_report['detail_CAP'])}")
        if staff_report["detail_CM"]: keterangan_final.append(f"CM: {','.join(staff_report['detail_CM'])}")
        if staff_report["detail_CB"]: keterangan_final.append(f"CB: {','.join(staff_report['detail_CB'])}")
        if staff_report["detail_CS"]: keterangan_final.append(f"CS: {','.join(staff_report['detail_CS'])}")
        if staff_report["detail_DL"]: keterangan_final.append(f"DL: {','.join(staff_report['detail_DL'])}")
        if staff_report["detail_Alpa"]: keterangan_final.append(f"Alpa: {','.join(staff_report['detail_Alpa'])}")
        if staff_report["detail_TUBEL"]: keterangan_final.append(f"TUBEL: {','.join(staff_report['detail_TUBEL'])}")
        staff_report["keterangan_tanggal"] = ', '.join(keterangan_final)

        final_report_data.append(staff_report)

    pns_data = [d for d in final_report_data if d['status_asn'] == 'PNS']
    pppk_data = [d for d in final_report_data if d['status_asn'] == 'PPPK']

    return pns_data, pppk_data, total_work_days, selected_bulan_formatted

@app.route('/download_laporan_makan/<status_asn>')
def download_laporan_makan(status_asn):
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    try:
        target_month = session.get('target_month_report')
        if not target_month:
            flash("Silakan lihat laporan terlebih dahulu sebelum mengunduh.", "warning")
            return redirect(url_for('rekap_laporan_view')) # Redirect ke rekap admin

        # === BAGIAN 1: PENGAMBILAN DATA (TIDAK BERUBAH) ===
        pns_data, pppk_data, _, _ = _generate_laporan_makan_data(target_month)

        if status_asn == 'pns':
            data_to_export = pns_data
            filename = f"Laporan_Uang_Makan_PNS_{target_month}.xlsx"
        elif status_asn == 'pppk':
            data_to_export = pppk_data
            filename = f"Laporan_Uang_Makan_PPPK_{target_month}.xlsx"
        else:
            abort(404)
            
        if not data_to_export:
            flash(f"Tidak ada data {status_asn.upper()} untuk diunduh.", "warning")
            return redirect(url_for('rekap_laporan_view')) # Redirect ke rekap admin

        # === BAGIAN 2: PENULISAN FILE (MENGGANTIKAN PANDAS) ===
        
        # 1. Tentukan path (ini tetap sama)
        temp_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tmp') 
        os.makedirs(temp_dir, exist_ok=True)
        file_path = os.path.join(temp_dir, filename)

        # 2. Buat Workbook dan Worksheet baru
        wb = Workbook()
        ws = wb.active
        ws.title = 'Laporan Uang Makan'

        # 3. Buat Header Manual
        headers = [
            "No", "NIP", "Nama Lengkap", "Jumlah Kehadiran", 
            "CT", "CAP", "CM", "CB", "CS", "DL", "Alpa", 
            "Keterangan Tanggal"
        ]
        ws.append(headers)

        # 4. Loop Data dan Tulis Baris per Baris (Streaming)
        for i, row in enumerate(data_to_export):
            # Buat list data sesuai urutan header
            row_data = [
                i + 1,
                row['nip'],
                row['nama_lengkap'],
                row['jumlah_kehadiran'],
                row['CT'], row['CAP'], row['CM'], row['CB'],
                row['CS'], row['DL'], row['Alpa'],
                row['keterangan_tanggal']
            ]
            ws.append(row_data) # Tambahkan baris ke file

        # 5. Logika Penyesuaian Lebar Kolom (versi openpyxl)
        for col_idx, col in enumerate(ws.columns, 1):
            max_length = 0
            column_letter = get_column_letter(col_idx)
            
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = max_length + 2
            ws.column_dimensions[column_letter].width = adjusted_width

        # 6. Simpan File Workbook ke Path
        wb.save(file_path)

        # === PENGGANTIAN PANDAS SELESAI ===

        # 7. Kirim file (ini tetap sama)
        return send_from_directory(
            directory=temp_dir, 
            path=filename, 
            as_attachment=True, 
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        print(f"Error saat membuat file Excel Laporan Uang Makan: {e}")
        traceback.print_exc()
        flash("Terjadi kesalahan saat membuat file Excel.", "error")
        return redirect(url_for('rekap_laporan_view')) # Redirect ke rekap admin
        
@app.route('/download_laporan_makan_jurusan/<status_asn>')
def download_laporan_makan_jurusan(status_asn):
    if 'user_role' not in session or session['user_role'] != 'Adm':
        abort(403)
    
    admin_jurusan = session.get('user_jurusan')
    if not admin_jurusan:
        abort(403)

    try:
        target_month = session.get('jurusan_report_month', datetime.now().strftime('%Y-%m'))
        
        # === BAGIAN 1: PENGAMBILAN DATA (TIDAK BERUBAH) ===
        pns_data, pppk_data, _, selected_bulan_formatted = _generate_laporan_makan_data(target_month, admin_jurusan)
            
        data_to_export = []
        filename_prefix = ""

        if status_asn == 'pns':
            data_to_export = pns_data
            filename_prefix = "Laporan_Uang_Makan_PNS"
        elif status_asn == 'pppk':
            data_to_export = pppk_data
            filename_prefix = "Laporan_Uang_Makan_PPPK"
        else:
            flash("Status ASN tidak valid.", "error")
            return redirect(url_for('rekap_laporan_jurusan'))

        if not data_to_export:
            flash(f"Tidak ada data {status_asn.upper()} untuk diunduh.", "warning")
            return redirect(url_for('rekap_laporan_jurusan'))

        # === BAGIAN 2: PENULISAN FILE (MENGGANTIKAN PANDAS) ===

        # 1. Tentukan nama file dan path (Logika Anda sudah benar)
        filename = f"{filename_prefix}_{admin_jurusan.replace(' ', '_')}_{target_month}.xlsx"
        temp_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'tmp') 
        os.makedirs(temp_dir, exist_ok=True)
        file_path = os.path.join(temp_dir, filename)

        # 2. Buat Workbook dan Worksheet baru
        wb = Workbook()
        ws = wb.active
        ws.title = f'Laporan {selected_bulan_formatted}' # Gunakan nama sheet dari kode asli Anda

        # 3. Buat Header Manual (sesuai dari kode 'df_data' Anda)
        headers = [
            "No", "NIP", "Nama Lengkap", "Jml. Hadir", 
            "CT", "CAP", "CM", "CB", "CS", "DL", "Alpa", 
            "Keterangan Tanggal"
        ]
        ws.append(headers)

        # 4. Loop Data dan Tulis Baris per Baris (Streaming)
        for i, row in enumerate(data_to_export):
            # Buat list data sesuai urutan header
            row_data = [
                i + 1,
                f"'{row['nip']}", # 'NIP' sebagai teks (sesuai kode asli Anda)
                row['nama_lengkap'],
                row['jumlah_kehadiran'], # 'Jml. Hadir'
                row['CT'], row['CAP'], row['CM'], row['CB'],
                row['CS'], row['DL'], row['Alpa'],
                row['keterangan_tanggal']
            ]
            ws.append(row_data) # Tambahkan baris ke file

        # 5. Logika Penyesuaian Lebar Kolom (versi openpyxl)
        for col_idx, col in enumerate(ws.columns, 1):
            max_length = 0
            column_letter = get_column_letter(col_idx)
            
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = max_length + 2
            ws.column_dimensions[column_letter].width = adjusted_width

        # 6. Simpan File Workbook ke Path
        wb.save(file_path)

        # === PENGGANTIAN PANDAS SELESAI ===
        
        # 7. Kirim file (ini tetap sama)
        return send_from_directory(
            directory=temp_dir, 
            path=filename, 
            as_attachment=True, 
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        print(f"Error saat membuat file Excel Laporan Makan Jurusan: {e}")
        traceback.print_exc()
        flash("Terjadi kesalahan saat membuat file Excel.", "error")
        return redirect(url_for('rekap_laporan_jurusan'))

def _generate_laporan_jurusan_data(target_month, admin_jurusan):
    """Fungsi internal untuk memproses data laporan bulanan khusus untuk satu jurusan."""
    conn = get_db_connection()
    
    year, month = map(int, target_month.split('-'))
    num_days = calendar.monthrange(year, month)[1]
    
    holidays_raw = conn.execute("SELECT tanggal_libur FROM hari_libur WHERE strftime('%Y-%m', tanggal_libur) = ?", (target_month,)).fetchall()
    holidays = {datetime.strptime(h['tanggal_libur'], '%Y-%m-%d').date() for h in holidays_raw}

    work_days_in_month = []
    for day in range(1, num_days + 1):
        current_date = date(year, month, day)
        if current_date.weekday() < 5 and current_date not in holidays:
            work_days_in_month.append(day)
    
    total_work_days = len(work_days_in_month)
    selected_bulan_formatted = datetime(year, month, 1).strftime("%B %Y")

    all_staff = conn.execute(
        "SELECT nip, nama_lengkap, status_asn FROM users WHERE jurusan = ? AND role != 'Admin' AND role != 'Adm'", 
        (admin_jurusan,)
    ).fetchall()
    
    attendance_data = conn.execute("SELECT * FROM attendance WHERE strftime('%Y-%m', tanggal) = ?", (target_month,)).fetchall()
    clarification_data = conn.execute("SELECT * FROM clarifications WHERE strftime('%Y-%m', tanggal_klarifikasi) = ? AND status_final LIKE '%Disetujui%'", (target_month,)).fetchall()
    conn.close()

    attendance_map = { (rec['nip'], datetime.strptime(rec['tanggal'], '%Y-%m-%d %H:%M:%S').day): rec for rec in attendance_data }
    clarif_map = { (rec['nip_pengaju'], datetime.strptime(rec['tanggal_klarifikasi'], '%Y-%m-%d %H:%M:%S').day): rec for rec in clarification_data }

    final_report_data = []
    for staff in all_staff:
        nip = staff['nip']
        staff_report = {
            "nip": nip, "nama_lengkap": staff['nama_lengkap'], "status_asn": staff['status_asn'],
            "jumlah_kehadiran": 0, "CT": 0, "CAP": 0, "CM": 0, "CB": 0, "CS": 0, "DL": 0, "Alpa": 0, "TUBEL": 0,
            "detail_CT": [], "detail_CAP": [], "detail_CM": [], "detail_CB": [], "detail_CS": [], "detail_DL": [], "detail_Alpa": [], "detail_TUBEL": []
        }
        
        kt_count = 0
        nf_count = 0

        for day in work_days_in_month:
            key = (nip, day)
            att_rec = attendance_map.get(key)
            clarif_rec = clarif_map.get(key)
            is_accounted_for = False
            
            if att_rec:
                status, keterangan = (att_rec['status'] or ''), (att_rec['keterangan'] or '')
                if "Disetujui" in status:
                    if 'Cuti Tahunan' in keterangan: staff_report["CT"] += 1; staff_report["detail_CT"].append(str(day)); is_accounted_for = True
                    elif 'Cuti Alasan Penting' in keterangan: staff_report["CAP"] += 1; staff_report["detail_CAP"].append(str(day)); is_accounted_for = True
                    elif 'Cuti Bersalin' in keterangan: staff_report["CM"] += 1; staff_report["detail_CM"].append(str(day)); is_accounted_for = True
                    elif 'Cuti Besar' in keterangan: staff_report["CB"] += 1; staff_report["detail_CB"].append(str(day)); is_accounted_for = True
                    elif 'Cuti Sakit' in keterangan: staff_report["CS"] += 1; staff_report["detail_CS"].append(str(day)); is_accounted_for = True
                    elif 'Tugas Belajar' in keterangan: staff_report["TUBEL"] += 1; staff_report["detail_TUBEL"].append(str(day)); is_accounted_for = True

            if not is_accounted_for and clarif_rec:
                kategori = (clarif_rec['kategori_surat'] or '').strip()
                if kategori.startswith('Fleksibel'):
                    staff_report["DL"] += 1; staff_report["detail_DL"].append(str(day)); is_accounted_for = True
                elif kategori.startswith('Non Fleksibel'):
                    nf_count += 1; is_accounted_for = True
            
            if not is_accounted_for and att_rec and att_rec['jam masuk'] and att_rec['jam pulang']:
                kt_count += 1
                is_accounted_for = True

            if not is_accounted_for:
                staff_report["Alpa"] += 1; staff_report["detail_Alpa"].append(str(day))
        
        staff_report["jumlah_kehadiran"] = kt_count + nf_count

        keterangan_final = []
        if staff_report["detail_CT"]: keterangan_final.append(f"CT: {','.join(staff_report['detail_CT'])}")
        if staff_report["detail_CAP"]: keterangan_final.append(f"CAP: {','.join(staff_report['detail_CAP'])}")
        if staff_report["detail_CM"]: keterangan_final.append(f"CM: {','.join(staff_report['detail_CM'])}")
        if staff_report["detail_CB"]: keterangan_final.append(f"CB: {','.join(staff_report['detail_CB'])}")
        if staff_report["detail_CS"]: keterangan_final.append(f"CS: {','.join(staff_report['detail_CS'])}")
        if staff_report["detail_DL"]: keterangan_final.append(f"DL: {','.join(staff_report['detail_DL'])}")
        if staff_report["detail_Alpa"]: keterangan_final.append(f"Alpa: {','.join(staff_report['detail_Alpa'])}")
        staff_report["keterangan_tanggal"] = ', '.join(keterangan_final)

        final_report_data.append(staff_report)

    return final_report_data, total_work_days, selected_bulan_formatted

@app.route('/rekap_laporan_jurusan', methods=['GET', 'POST'])
def rekap_laporan_jurusan():
    if 'user_role' not in session or session['user_role'] != 'Adm':
        abort(403)
    
    admin_jurusan = session.get('user_jurusan')
    
    # --- TAMBAHKAN BLOK KODE INI ---
    if request.method == 'POST':
        target_month = request.form.get('bulan')
        session['jurusan_report_month'] = target_month
    else:
        target_month = session.get('jurusan_report_month', datetime.now().strftime('%Y-%m'))
    # --- BATAS BLOK KODE ---
    
    # Sekarang variabel 'target_month' sudah ada dan tidak akan error
    report_data_per_jurusan, days_in_month, selected_bulan_formatted = _generate_format1_data(target_month, admin_jurusan)
    
    pns_data, pppk_data, total_work_days, _ = _generate_laporan_makan_data(target_month, admin_jurusan)

    return render_template(
        'rekap_laporan_jurusan.html',
        report_data=report_data_per_jurusan,
        days_in_month=days_in_month,
        selected_bulan_formatted=selected_bulan_formatted,
        pns_data=pns_data,
        pppk_data=pppk_data,
        total_work_days=total_work_days,
        target_month=target_month
    )

@app.route('/download_laporan_jurusan')
def download_laporan_jurusan():
    # 1. Keamanan & Ambil Data Admin Jurusan
    if 'user_role' not in session or session['user_role'] != 'Adm':
        abort(403)
    
    admin_jurusan = session.get('user_jurusan')
    if not admin_jurusan:
        abort(403) # Pastikan admin jurusan punya data jurusan

    try:
        # 2. Ambil Bulan Laporan dari Session
        target_month = session.get('jurusan_report_month', datetime.now().strftime('%Y-%m'))
        
        # 3. Panggil Helper (Logika Anda yang sudah benar, TIDAK DIUBAH)
        report_data_per_jurusan, days_in_month, selected_bulan_formatted = _generate_format1_data(target_month, admin_jurusan)
            
        if not report_data_per_jurusan:
            flash(f"Tidak ada data laporan absensi untuk diunduh.", "warning")
            return redirect(url_for('rekap_laporan_jurusan')) # Redirect ke halaman rekap jurusan

        # === BAGIAN 4: PENULISAN FILE (MENGGANTIKAN PANDAS) ===
        
        unique_filename = f"Laporan_Absensi_Detail_{admin_jurusan.replace(' ', '_')}_{target_month}.xlsx"
        
        # INILAH PERBAIKAN UNTUK 'OSError':
        temp_dir = os.path.join(current_app.root_path, 'tmp')
        os.makedirs(temp_dir, exist_ok=True) # Ini akan membuat folder 'tmp' jika belum ada
        file_path = os.path.join(temp_dir, unique_filename)
        
        # 1. Buat Workbook Excel baru
        wb = Workbook()
        wb.remove(wb.active) # Hapus sheet default

        # 2. Loop untuk setiap Jurusan (sebenarnya hanya 1, tapi loop ini aman)
        for unit_data in report_data_per_jurusan:
            nama_jurusan = unit_data['nama_jurusan']
            staff_list = unit_data['staff_data']
            if not staff_list:
                continue

            sheet_name = ''.join(filter(str.isalnum, nama_jurusan))[:31]
            if not sheet_name: sheet_name = "Data"
            ws = wb.create_sheet(title=sheet_name)

            # 3. Tentukan Header (Kolom) secara dinamis
            all_days = set()
            for staff in staff_list:
                all_days.update(staff['absensi'].keys())
            
            sorted_days = sorted(list(all_days))
            
            headers = ['Nama Staf'] + sorted_days + ['Jumlah']
            ws.append(headers) # Tulis header ke Excel

            # 4. Tulis data Staf baris per baris (Streaming)
            for staff in staff_list:
                row_data = []
                row_data.append(staff['nama']) # Kolom 'Nama Staf'
                
                for day in sorted_days:
                    row_data.append(staff['absensi'].get(day, '')) # Isi '' jika kosong
                
                row_data.append(staff['summary']) # Kolom 'Jumlah'
                
                ws.append(row_data) # Tulis baris data ke Excel
            
            # 5. (Opsional) Sesuaikan Lebar Kolom
            for col_idx, col in enumerate(ws.columns, 1):
                max_length = 0
                column_letter = get_column_letter(col_idx)
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = max_length + 2
                ws.column_dimensions[column_letter].width = adjusted_width

        # 6. Simpan file Excel yang sudah jadi
        wb.save(file_path)

        # 7. Kirim file ke user
        return send_from_directory(
            directory=temp_dir, 
            path=unique_filename, 
            as_attachment=True, 
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        print(f"Error saat membuat file Excel Laporan Detail Jurusan: {e}")
        traceback.print_exc()
        flash("Terjadi kesalahan saat membuat file Excel.", "error")
        return redirect(url_for('rekap_laporan_jurusan')) # Redirect ke halaman rekap jurusan

@app.template_filter('format_bulan_tahun_indo')
def format_bulan_tahun_indo(value):
    """Mengubah format 'YYYY-MM' menjadi 'Nama Bulan YYYY' dalam Bahasa Indonesia."""
    try:
        date_obj = datetime.strptime(value, '%Y-%m')
        return format_date(date_obj, 'MMMM yyyy', locale='id_ID')
    except (ValueError, TypeError):
        return value

@app.route('/atur_status_klarifikasi', methods=['GET', 'POST'])
def atur_status_klarifikasi():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_db_connection()

    if request.method == 'POST':
        # --- PERUBAHAN LOGIKA POST DIMULAI DI SINI ---
        
        # 1. Ambil daftar bulan yang diceklis (status: AKTIF/TERBUKA)
        unlocked_months_from_form = request.form.getlist('unlocked_months')
        admin_name = session.get('user_name')

        # 2. Ambil semua bulan yang ada di sistem
        all_months_raw = conn.execute("SELECT DISTINCT strftime('%Y-%m', tanggal) as month FROM attendance").fetchall()
        
        for row in all_months_raw:
            month = row['month']
            
            # 3. LOGIKA DIBALIK:
            # Jika bulan ada di daftar 'unlocked', status 'is_locked' = 0 (Terbuka)
            # Jika bulan TIDAK ada di daftar, status 'is_locked' = 1 (Terkunci)
            new_status = 0 if month in unlocked_months_from_form else 1
            
            conn.execute(
                "REPLACE INTO pengaturan_bulan (bulan_tahun, is_locked, diubah_oleh) VALUES (?, ?, ?)",
                (month, new_status, admin_name)
            )
            
        conn.commit()
        flash('Status penutupan klarifikasi berhasil diperbarui.', 'success')
        conn.close()
        return redirect(url_for('atur_status_klarifikasi'))
    
    # --- AKHIR PERUBAHAN LOGIKA POST ---

    # Bagian GET (menampilkan halaman) - Logika ini tetap sama
    all_months_raw = conn.execute(
        "SELECT DISTINCT strftime('%Y-%m', tanggal) as month FROM attendance ORDER BY month DESC"
    ).fetchall()
    all_months = [row['month'] for row in all_months_raw]

    settings_raw = conn.execute("SELECT bulan_tahun FROM pengaturan_bulan WHERE is_locked = 1").fetchall()
    # 'locked_settings' tetap berisi daftar bulan yang terkunci (is_locked = 1)
    locked_settings = {row['bulan_tahun'] for row in settings_raw}
    
    conn.close()

    return render_template('atur_status.html',    
                           all_months=all_months,    
                           locked_settings=locked_settings)

@app.route('/kalender_absensi')
def kalender_absensi():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_db_connection()
    user_nip = session['user_id']
    selected_month = request.args.get('bulan', datetime.now().strftime('%Y-%m'))

    # --- PERBAIKAN 1: Kueri SQL disederhanakan ---
    # Kita ambil data mentah, perhitungan dilakukan di Python
    sql_query = """
    SELECT
        tanggal, keterangan, status, "Jam Masuk", "Jam Pulang"
    FROM
        attendance
    WHERE
        nip = ? AND strftime('%Y-%m', tanggal) = ?
    """
    attendance_records = conn.execute(sql_query, (user_nip, selected_month)).fetchall()

    holidays_raw = conn.execute(
        "SELECT tanggal_libur, keterangan FROM hari_libur WHERE strftime('%Y-%m', tanggal_libur) = ?",
        (selected_month,)
    ).fetchall()
    holidays = {row['tanggal_libur']: row['keterangan'] for row in holidays_raw}

    events_for_calendar = []
    
    summary_data = {'hadir': 0, 'alpha': 0, 'cuti_disetujui': 0, 'total_hari_kerja': 0}
    
    alpha_dates_monthly = []
    
    year, month = map(int, selected_month.split('-'))
    num_days = calendar.monthrange(year, month)[1]
    today = datetime.now().date()

    # --- Definisikan format jam (sama seperti di dashboard_dosen) ---
    time_fmt = '%H:%M:%S.%f'
    time_fmt_no_f = '%H:%M:%S'

    for day in range(1, num_days + 1):
        date_obj = datetime(year, month, day)
        
        if date_obj.date() > today:
            continue

        if date_obj.weekday() < 5: # 0-4 adalah Senin-Jumat
            date_str = date_obj.strftime('%Y-%m-%d')
            summary_data['total_hari_kerja'] += 1

            # PRIORITAS 1: Cek Hari Libur (MERAH)
            if date_str in holidays and "Akhir Pekan" not in holidays[date_str]:
                events_for_calendar.append({'title': holidays[date_str], 'start': date_str, 'backgroundColor': '#dc3545', 'borderColor': '#dc3545'})
                summary_data['total_hari_kerja'] -= 1
                continue

            # --- ▼▼▼ PERBAIKAN 2: LOGIKA STATUS BARU (Meniru dashboard_dosen) ▼▼▼ ---
            
            record_found = next((rec for rec in attendance_records if date_str in rec['tanggal']), None)
            
            display_status = "Perlu Klarifikasi" # Default jika tidak ada data
            keterangan_display = "Alpha"

            if record_found:
                status_db = record_found['status']
                keterangan_db = record_found['keterangan']
                jam_masuk = record_found['Jam Masuk']
                jam_pulang = record_found['Jam Pulang']

                if status_db and "Disetujui" in status_db:
                    display_status = status_db
                    keterangan_display = keterangan_db or "Disetujui"
                elif status_db and ("Menunggu" in status_db or "Ditolak" in status_db):
                    display_status = status_db
                    keterangan_display = keterangan_db or status_db
                elif jam_masuk and jam_pulang:
                    # INI ADALAH LOGIKA PENTING DARI DASHBOARD_DOSEN
                    dur = timedelta(seconds=0)
                    try:
                        dur = datetime.strptime(jam_pulang, time_fmt) - datetime.strptime(jam_masuk, time_fmt)
                    except (ValueError, TypeError):
                        try:
                            dur = datetime.strptime(jam_pulang, time_fmt_no_f) - datetime.strptime(jam_masuk, time_fmt_no_f)
                        except (ValueError, TypeError):
                            pass # dur tetap 0, akan dianggap kurang dari 4 jam
                    
                    if dur.total_seconds() >= 4 * 3600:
                        display_status = "Kehadiran Terpenuhi"
                        keterangan_display = "Hadir"
                    else:
                        display_status = "Kurang Dari 4 Jam" # <-- INI HASILNYA
                        keterangan_display = "Kurang Dari 4 Jam"
                else:
                    # Ada record, tapi jam tidak lengkap dan tidak ada status
                    display_status = "Perlu Klarifikasi"
                    keterangan_display = "Alpha"
            
            # --- ▲▲▲ AKHIR LOGIKA STATUS BARU ▲▲▲ ---


            # --- Cek status Alpha (daftar ini sudah benar) ---
            alpha_statuses = ['perlu klarifikasi', 'menunggu persetujuan', 'ditolak', 'alpha', 'kurang dari 4 jam']

            is_alpha = False
            clean_status = display_status.strip().lower() # Gunakan status baru yang kita hitung
            
            if clean_status in alpha_statuses:
                is_alpha = True
            
            
            # PRIORITAS 2: Cek Alpha (ABU-ABU)
            # Sekarang "Kurang Dari 4 Jam" akan masuk ke sini
            if is_alpha:
                summary_data['alpha'] += 1
                alpha_dates_monthly.append(date_obj.strftime('%d %b'))
                # Kita gunakan 'keterangan_display' agar di kalender bisa muncul 'Kurang Dari 4 Jam'
                event_title = "Alpha" if keterangan_display == "Alpha" else keterangan_display
                events_for_calendar.append({'title': event_title, 'start': date_str, 'backgroundColor': '#6c757d', 'borderColor': '#6c757d'})
            
            # PRIORITAS 3: Cek Status Disetujui (KUNING atau HIJAU)
            elif "disetujui" in clean_status:
                keterangan = keterangan_display # Gunakan keterangan dari logika baru
                
                if "Cuti" in keterangan:
                    summary_data['cuti_disetujui'] += 1
                    events_for_calendar.append({'title': keterangan, 'start': date_str, 'backgroundColor': '#ffc107', 'borderColor': '#ffc107'})
                
                elif "Lupa Absen" in keterangan:
                    summary_data['hadir'] += 1
                    events_for_calendar.append({'title': keterangan, 'start': date_str, 'backgroundColor': '#28a745', 'borderColor': '#28a745'})
                
                else: # Kasus disetujui lainnya (Tugas Penelitian, dll)
                    summary_data['hadir'] += 1
                    events_for_calendar.append({'title': keterangan, 'start': date_str, 'backgroundColor': '#198754', 'borderColor': '#198754'})
            
            # PRIORITAS 4: Kehadiran Normal (HIJAU)
            else: # Hanya 'Kehadiran Terpenuhi' yang akan lolos ke sini
                summary_data['hadir'] += 1
                events_for_calendar.append({'title': keterangan_display, 'start': date_str, 'backgroundColor': '#198754', 'borderColor': '#198754'})

    # --- Sisa fungsi (kalkulasi disiplin) tidak berubah ---
    hari_kerja_efektif = summary_data['total_hari_kerja'] - summary_data['cuti_disetujui']
    
    tingkat_disiplin = (summary_data['hadir'] / hari_kerja_efektif) * 100 if hari_kerja_efektif > 0 else 0
    
    summary_data['tingkat_disiplin'] = round(tingkat_disiplin, 2)
    total_alpha_for_analysis = summary_data['alpha']
    analysis_period = f"Bulan {datetime.strptime(selected_month, '%Y-%m').strftime('%B')}"
    punishment_level, punishment_text = "aman", "Tidak ada pelanggaran disiplin tercatat."
    
    if total_alpha_for_analysis >= 7:
        punishment_level = "ringan"
        punishment_text = f"Potensi sanksi: Pernyataan Tidak Puas ({total_alpha_for_analysis} hari alpha)."
    elif total_alpha_for_analysis >= 4:
        punishment_level = "ringan"
        punishment_text = f"Potensi sanksi: Teguran Tertulis ({total_alpha_for_analysis} hari alpha)."
    elif total_alpha_for_analysis == 3:
        punishment_level = "ringan"
        punishment_text = f"Potensi sanksi: Teguran Lisan ({total_alpha_for_analysis} hari alpha)."
    elif total_alpha_for_analysis > 0:
        punishment_level = "aman" 
        punishment_text = f"Total alpha: {total_alpha_for_analysis} hari. Belum masuk sanksi disiplin."
    
    conn.close()
    
    return render_template('kalender_absensi.html', 
                           events=events_for_calendar, 
                           summary=summary_data, 
                           selected_month=selected_month, 
                           alpha_dates=alpha_dates_monthly, 
                           analysis_period=analysis_period, 
                           total_alpha_for_analysis=total_alpha_for_analysis, 
                           punishment_level=punishment_level, 
                           punishment_text=punishment_text)

def _generate_format1_data(target_month, jurusan=None):
    """
    Fungsi helper untuk menghasilkan data Laporan Absensi Detail (Format 1).
    Bisa memfilter berdasarkan jurusan jika parameter 'jurusan' diberikan.
    """
    try:
        year, month = map(int, target_month.split('-'))
        conn = get_db_connection()

        # --- Kueri Staf Dinamis (INI PERUBAHAN UTAMA) ---
        query_staff = "SELECT nip, nama_lengkap, jurusan, \"detail jurusan\" FROM users WHERE role != 'Admin' AND role != 'Adm'"
        params_staff = [] # Gunakan list untuk parameter
        
        if jurusan:
            query_staff += " AND jurusan = ?"
            params_staff.append(jurusan) # Tambahkan filter jurusan jika ada
        
        query_staff += " ORDER BY jurusan, nama_lengkap"
        all_staff_format1 = conn.execute(query_staff, params_staff).fetchall()
        # --- Akhir Kueri Dinamis ---

        # Kueri data absensi dan klarifikasi (tetap sama)
        attendance_data_format1 = conn.execute("SELECT * FROM attendance WHERE strftime('%Y-%m', tanggal) = ?", (target_month,)).fetchall()
        approved_clarifications_format1 = conn.execute("SELECT nip_pengaju, tanggal_klarifikasi, kategori_surat FROM clarifications WHERE strftime('%Y-%m', tanggal_klarifikasi) = ? AND status_final LIKE 'Disetujui%'", (target_month,)).fetchall()
        conn.close() # Tutup koneksi setelah semua kueri selesai

        # --- Sisa Logika Pemrosesan (Dipindahkan dari 'rekap_laporan_view') ---
        num_days = calendar.monthrange(year, month)[1]
        days_in_month = list(range(1, num_days + 1))
        selected_bulan_formatted = datetime(year, month, 1).strftime("%B %Y")

        report_data = {}
        for staff in all_staff_format1:
            jurusan_staff = staff['jurusan'] # Ambil jurusan dari staf
            detail_jurusan = staff['detail jurusan']
            if jurusan_staff not in report_data:
                report_data[jurusan_staff] = { 'nama_jurusan': detail_jurusan, 'staff_data': {} }
            report_data[jurusan_staff]['staff_data'][staff['nip']] = {
                'nama': staff['nama_lengkap'], 'absensi': {},
                'summary_counts': {'KT': 0, 'PK': 0, 'NF': 0, 'FL': 0, 'CT': 0, 'CAP': 0, 'CM': 0, 'CB': 0, 'CS': 0, 'TUBEL': 0, 'GS': 0}
            }
        
        clarif_dict = {(item['nip_pengaju'], item['tanggal_klarifikasi'].split(' ')[0]): item['kategori_surat'] for item in approved_clarifications_format1}

        for record in attendance_data_format1:
            nip = record['nip']
            # Temukan staf di struktur report_data
            current_unit_data = next((unit['staff_data'][nip] for unit in report_data.values() if nip in unit['staff_data']), None)
            if not current_unit_data: continue
            
            try:
                day = datetime.strptime(record['tanggal'], '%Y-%m-%d %H:%M:%S').day
                tanggal_str = datetime.strptime(record['tanggal'], '%Y-%m-%d %H:%M:%S').strftime('%Y-%m-%d')
                status = record['status'] or ''
                jam_masuk = record['jam masuk']
                jam_pulang = record['jam pulang']
                keterangan = record['keterangan'] or ''
                
                kode = 'PK' # Default (Pulang Cepat / Tidak Lengkap)
                if "Disetujui" in status:
                    if 'Cuti Tahunan' in keterangan: kode = 'CT'
                    elif 'Cuti Alasan Penting' in keterangan: kode = 'CAP'
                    elif 'Cuti Bersalin' in keterangan: kode = 'CM'
                    elif 'Cuti Besar' in keterangan: kode = 'CB'
                    elif 'Cuti Sakit' in keterangan: kode = 'CS'
                    elif 'Tugas Belajar' in keterangan: kode = 'TUBEL'
                    elif "(Admin)" in status: kode = 'GS'
                    elif (nip, tanggal_str) in clarif_dict:
                        kategori = clarif_dict.get((nip, tanggal_str))
                        if kategori and 'Non Fleksibel' in kategori: kode = 'NF'
                        elif kategori and 'Fleksibel' in kategori: kode = 'FL'
                        else: kode = 'NF' # Default jika klarifikasi disetujui tapi kategori aneh
                    else:
                        kode = 'NF' # Default untuk status disetujui non-cuti tanpa klarifikasi
                elif jam_masuk and jam_pulang:
                    try:
                        dur = datetime.strptime(jam_pulang, '%H:%M:%S.%f') - datetime.strptime(jam_masuk, '%H:%M:%S.%f')
                    except ValueError:
                        dur = datetime.strptime(jam_pulang, '%H:%M:%S') - datetime.strptime(jam_masuk, '%H:%M:%S')
                    
                    if dur.total_seconds() >= 4 * 3600: # Asumsi 4 jam kerja
                        kode = 'KT' # Kehadiran Tepat
                
                current_unit_data['absensi'][day] = kode
                if kode in current_unit_data['summary_counts']:
                    current_unit_data['summary_counts'][kode] += 1
            except Exception:
                continue # Lanjut ke record berikutnya jika ada error parsing
        
        report_data_per_jurusan = []
        for jurusan_key, data in report_data.items():
            staff_list = []
            for nip, staff_data in data['staff_data'].items():
                summary_counts = staff_data['summary_counts']
                summary_str = ", ".join([f"{k}:{v}" for k, v in summary_counts.items() if v > 0])
                staff_data['summary'] = summary_str
                staff_list.append(staff_data)
            report_data_per_jurusan.append({'nama_jurusan': data['nama_jurusan'], 'staff_data': staff_list})

        # Kembalikan semua data yang dibutuhkan oleh template
        return report_data_per_jurusan, days_in_month, selected_bulan_formatted

    except Exception as e:
        print(f"Error di _generate_format1_data: {e}")
        traceback.print_exc()
        # Kembalikan data kosong agar halaman tidak crash
        return [], [], datetime.now().strftime("%B %Y")
        
@app.route('/admin/manage_attendance', methods=['GET', 'POST'])
def admin_manage_attendance():
    # Keamanan: Hanya Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403) # Atau redirect ke login

    conn = get_db_connection()

    # --- Pengaturan Paginasi ---
    page = request.args.get('page', 1, type=int)
    per_page = 20 # Tampilkan 20 data per halaman, bisa disesuaikan
    offset = (page - 1) * per_page

    # --- Logika Filter ---
    # Gunakan session untuk menyimpan filter agar tidak hilang saat ganti halaman
    if request.method == 'POST':
        # Ambil filter dari form jika metode POST
        search_query = request.form.get('search_query', '').strip()
        search_start_date = request.form.get('search_start_date', '')
        search_end_date = request.form.get('search_end_date', '')
        search_status = request.form.get('search_status', '').strip()
        # Simpan filter ke session
        session['adm_attendance_filters'] = {
            'query': search_query,
            'start_date': search_start_date,
            'end_date': search_end_date,
            'status': search_status
        }
        # Reset ke halaman 1 setiap kali filter baru diterapkan
        page = 1
        offset = 0
    else:
        # Ambil filter dari session jika metode GET (load halaman / ganti halaman)
        filters = session.get('adm_attendance_filters', {})
        search_query = filters.get('query', '')
        search_start_date = filters.get('start_date', '')
        search_end_date = filters.get('end_date', '')
        search_status = filters.get('status', '')

    # --- Bangun Query SQL Dinamis ---
    base_query = "SELECT rowid, * FROM attendance" # Ambil rowid untuk edit/hapus nanti
    count_query = "SELECT COUNT(rowid) FROM attendance"
    conditions = []
    params = []

    if search_query:
        conditions.append("(nip LIKE ? OR nama_lengkap LIKE ?)")
        params.extend([f'%{search_query}%', f'%{search_query}%'])

    if search_start_date and search_end_date:
        conditions.append("date(tanggal) BETWEEN ? AND ?")
        params.extend([search_start_date, search_end_date])
    elif search_start_date:
        conditions.append("date(tanggal) >= ?")
        params.append(search_start_date)
    elif search_end_date:
        conditions.append("date(tanggal) <= ?")
        params.append(search_end_date)

    if search_status:
        conditions.append("status LIKE ?")
        params.append(f'%{search_status}%')

    # Gabungkan kondisi jika ada
    if conditions:
        where_clause = " WHERE " + " AND ".join(conditions)
        base_query += where_clause
        count_query += where_clause

    # --- Eksekusi Query ---
    # Hitung total data untuk paginasi (dengan filter)
    total_records = conn.execute(count_query, params).fetchone()[0]
    total_pages = (total_records + per_page - 1) // per_page

    # Ambil data untuk halaman saat ini (dengan filter dan paginasi)
    base_query += " ORDER BY tanggal DESC LIMIT ? OFFSET ?"
    params.extend([per_page, offset])
    records = conn.execute(base_query, params).fetchall()

    conn.close()

    return render_template(
        'admin_manage_attendance.html',
        records=records,
        current_page=page,
        total_pages=total_pages,
        search_query=search_query,
        search_start_date=search_start_date,
        search_end_date=search_end_date,
        search_status=search_status,
        total_records=total_records # Kirim total records untuk info
    )
# --- Akhir Fitur Baru ---

# --- Rute untuk memproses penambahan data kehadiran ---
@app.route('/admin/add_attendance_action', methods=['POST'])
def admin_add_attendance_action():
    # Keamanan: Hanya Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    # Ambil data dari form
    nip = request.form.get('nip')
    tanggal_str = request.form.get('tanggal') # Format YYYY-MM-DD
    jam_masuk_input = request.form.get('jam_masuk', '').strip()
    jam_pulang_input = request.form.get('jam_pulang', '').strip()
    status = request.form.get('status', '').strip() or None # Jadi NULL jika kosong
    keterangan = request.form.get('keterangan', '').strip() or None # Jadi NULL jika kosong

    # Validasi dasar
    if not nip or not tanggal_str:
        flash("NIP dan Tanggal wajib diisi.", "error")
        # Kembali ke form dengan data pengguna lagi
        conn = get_db_connection()
        users = conn.execute("SELECT nip, nama_lengkap FROM users WHERE role != 'Admin' ORDER BY nama_lengkap").fetchall()
        conn.close()
        return render_template('admin_add_attendance_form.html', users=users), 400 # Kode 400 Bad Request

    conn = get_db_connection()

    # Ambil data lengkap user untuk dimasukkan ke tabel attendance
    user_data = conn.execute("SELECT nama_lengkap, jurusan, \"detail jurusan\" FROM users WHERE nip = ?", (nip,)).fetchone()
    if not user_data:
        flash(f"NIP {nip} tidak ditemukan.", "error")
        conn.close()
        # Kembali ke form dengan data pengguna lagi
        users = conn.execute("SELECT nip, nama_lengkap FROM users WHERE role != 'Admin' ORDER BY nama_lengkap").fetchall()
        return render_template('admin_add_attendance_form.html', users=users), 400

    # Format tanggal lengkap untuk database (tambahkan jam 00:00:00)
    try:
        tanggal_db = datetime.strptime(tanggal_str, '%Y-%m-%d').strftime('%Y-%m-%d 00:00:00')
    except ValueError:
        flash("Format tanggal tidak valid.", "error")
        conn.close()
        users = conn.execute("SELECT nip, nama_lengkap FROM users WHERE role != 'Admin' ORDER BY nama_lengkap").fetchall()
        return render_template('admin_add_attendance_form.html', users=users), 400

    # Format jam untuk database (tambahkan milidetik jika belum ada)
    def format_time_for_db(time_input):
        if not time_input:
            return None
        try:
            # Coba parse dengan detik
            dt_obj = datetime.strptime(time_input, '%H:%M:%S')
        except ValueError:
            try:
                # Coba parse tanpa detik
                dt_obj = datetime.strptime(time_input, '%H:%M')
            except ValueError:
                return None # Format salah
        # Kembalikan dengan milidetik (meskipun 0)
        return dt_obj.strftime('%H:%M:%S.000000')

    jam_masuk_db = format_time_for_db(jam_masuk_input)
    jam_pulang_db = format_time_for_db(jam_pulang_input)

    # Cek apakah data untuk NIP dan tanggal ini sudah ada
    existing_record = conn.execute(
        "SELECT rowid FROM attendance WHERE nip = ? AND date(tanggal) = ?",
        (nip, tanggal_str)
    ).fetchone()

    if existing_record:
        flash(f"Data kehadiran untuk {user_data['nama_lengkap']} pada tanggal {tanggal_str} sudah ada. Gunakan fitur Edit jika ingin mengubah.", "warning")
        conn.close()
        return redirect(url_for('admin_manage_attendance')) # Arahkan kembali ke daftar

    try:
        # Masukkan data baru ke tabel attendance
        conn.execute("""
            INSERT INTO attendance (nip, nama_lengkap, jurusan, "detail jurusan", tanggal, "jam masuk", "jam pulang", status, keterangan)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            nip, user_data['nama_lengkap'], user_data['jurusan'], user_data['detail jurusan'],
            tanggal_db, jam_masuk_db, jam_pulang_db, status, keterangan
        ))
        conn.commit()
        flash(f"Data kehadiran untuk {user_data['nama_lengkap']} pada tanggal {tanggal_str} berhasil ditambahkan.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Terjadi kesalahan saat menyimpan data: {e}", "error")
        print(f"Error INSERT attendance: {e}")
        traceback.print_exc()
    finally:
        conn.close()

    return redirect(url_for('admin_manage_attendance')) # Kembali ke halaman daftar setelah berhasil/gagal

@app.route('/admin/add_attendance', methods=['GET'])
def admin_add_attendance_form(): # <-- Pastikan nama ini cocok dengan url_for()
    # Keamanan: Hanya Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    conn = get_db_connection()
    # Ambil daftar NIP dan Nama untuk dropdown
    users = conn.execute("SELECT nip, nama_lengkap FROM users WHERE role != 'Admin' ORDER BY nama_lengkap").fetchall()
    conn.close()

    # Pastikan nama file template ini benar (admin_add_attendance_form.html)
    return render_template('admin_add_attendance_form.html', users=users)

@app.route('/admin/edit_attendance_action/<int:rowid>', methods=['POST'])
def admin_edit_attendance_action(rowid):
    # Keamanan: Hanya Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    # Ambil data dari form
    tanggal_str = request.form.get('tanggal') # Format YYYY-MM-DD
    jam_masuk_input = request.form.get('jam_masuk', '').strip()
    jam_pulang_input = request.form.get('jam_pulang', '').strip()
    status = request.form.get('status', '').strip() or None # Jadi NULL jika kosong
    keterangan = request.form.get('keterangan', '').strip() or None # Jadi NULL jika kosong

    # Validasi Tanggal
    if not tanggal_str:
        flash("Tanggal wajib diisi.", "error")
        # Idealnya kembali ke form edit dengan data sebelumnya, tapi redirect ke list lebih mudah
        return redirect(url_for('admin_manage_attendance'))

    conn = get_db_connection()

    # Cek apakah record asli masih ada
    original_record = conn.execute("SELECT nip, tanggal FROM attendance WHERE rowid = ?", (rowid,)).fetchone()
    if not original_record:
        flash("Data kehadiran asli tidak ditemukan untuk diedit.", "error")
        conn.close()
        return redirect(url_for('admin_manage_attendance'))

    nip = original_record['nip'] # Ambil NIP dari record asli
    original_tanggal_db = original_record['tanggal'] # Simpan tanggal asli

    # Format tanggal lengkap untuk database (tambahkan jam 00:00:00)
    try:
        tanggal_db_baru = datetime.strptime(tanggal_str, '%Y-%m-%d').strftime('%Y-%m-%d 00:00:00')
    except ValueError:
        flash("Format tanggal baru tidak valid.", "error")
        conn.close()
        return redirect(url_for('admin_edit_attendance_form', rowid=rowid)) # Kembali ke form edit

    # Cek duplikasi JIKA tanggal diubah
    # Hanya cek jika tanggal baru berbeda dari tanggal lama (abaikan jam)
    if not original_tanggal_db.startswith(tanggal_str):
        existing_check = conn.execute(
            "SELECT rowid FROM attendance WHERE nip = ? AND date(tanggal) = ? AND rowid != ?",
            (nip, tanggal_str, rowid) # Cari duplikat di rowid lain
        ).fetchone()
        if existing_check:
            flash(f"Data kehadiran untuk NIP {nip} pada tanggal {tanggal_str} sudah ada. Tidak bisa mengubah ke tanggal ini.", "warning")
            conn.close()
            return redirect(url_for('admin_edit_attendance_form', rowid=rowid)) # Kembali ke form edit

    # Format jam untuk database (fungsi sama seperti di 'add')
    def format_time_for_db(time_input):
        if not time_input: return None
        try: dt_obj = datetime.strptime(time_input, '%H:%M:%S')
        except ValueError:
            try: dt_obj = datetime.strptime(time_input, '%H:%M')
            except ValueError: return None
        return dt_obj.strftime('%H:%M:%S.000000')

    jam_masuk_db = format_time_for_db(jam_masuk_input)
    jam_pulang_db = format_time_for_db(jam_pulang_input)

    try:
        # Lakukan UPDATE ke database
        conn.execute("""
            UPDATE attendance SET
                tanggal = ?,
                "jam masuk" = ?,
                "jam pulang" = ?,
                status = ?,
                keterangan = ?
            WHERE rowid = ?
        """, (
            tanggal_db_baru, jam_masuk_db, jam_pulang_db, status, keterangan,
            rowid
        ))
        conn.commit()
        flash(f"Data kehadiran (RowID: {rowid}) berhasil diperbarui.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Terjadi kesalahan saat memperbarui data: {e}", "error")
        print(f"Error UPDATE attendance: {e}")
        traceback.print_exc()
    finally:
        conn.close()

    return redirect(url_for('admin_manage_attendance')) # Kembali ke halaman daftar



# --- Rute untuk MENAMPILKAN form EDIT data kehadiran ---
@app.route('/admin/edit_attendance/<int:rowid>', methods=['GET']) # Perhatikan methods=['GET'] dan ada <int:rowid>
def admin_edit_attendance_form(rowid): # <--- Nama fungsi HARUS ini
    # Keamanan: Hanya Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    conn = get_db_connection()
    # Ambil data spesifik berdasarkan rowid
    record = conn.execute("SELECT rowid, * FROM attendance WHERE rowid = ?", (rowid,)).fetchone()
    conn.close()

    if not record:
        flash("Data kehadiran tidak ditemukan.", "error")
        return redirect(url_for('admin_manage_attendance'))

    # Konversi tanggal dari DB (YYYY-MM-DD HH:MM:SS) ke YYYY-MM-DD untuk input date
    try:
        record_dict = dict(record) # Ubah sqlite3.Row jadi dictionary
        tanggal_obj = datetime.strptime(record_dict['tanggal'], '%Y-%m-%d %H:%M:%S')
        record_dict['tanggal_form'] = tanggal_obj.strftime('%Y-%m-%d')
    except (ValueError, TypeError):
        record_dict['tanggal_form'] = '' # Kosongkan jika format salah

    # Format jam agar lebih mudah diedit (hapus milidetik)
    def format_time_for_edit(time_db):
        if not time_db: return ""
        try: dt_obj = datetime.strptime(time_db, '%H:%M:%S.%f'); return dt_obj.strftime('%H:%M:%S')
        except ValueError:
            try: dt_obj = datetime.strptime(time_db, '%H:%M:%S'); return dt_obj.strftime('%H:%M:%S')
            except ValueError: return ""

    record_dict['jam_masuk_form'] = format_time_for_edit(record_dict.get('jam masuk'))
    record_dict['jam_pulang_form'] = format_time_for_edit(record_dict.get('jam pulang'))

    # Pastikan nama template ini benar
    return render_template('admin_edit_attendance_form.html', record=record_dict)

# --- Rute untuk memproses HAPUS data kehadiran ---
@app.route('/admin/delete_attendance/<int:rowid>', methods=['POST']) # Pastikan ada <int:rowid> dan methods=['POST']
def admin_delete_attendance_action(rowid): # <--- Pastikan NAMA FUNGSI ini benar
    # Keamanan: Hanya Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    conn = get_db_connection()
    try:
        # Cek dulu apakah data ada sebelum dihapus
        record = conn.execute("SELECT rowid FROM attendance WHERE rowid = ?", (rowid,)).fetchone()
        if record:
            conn.execute("DELETE FROM attendance WHERE rowid = ?", (rowid,))
            conn.commit()
            flash(f"Data kehadiran (RowID: {rowid}) berhasil dihapus.", "success")
        else:
            flash("Data kehadiran tidak ditemukan untuk dihapus.", "warning")
    except Exception as e:
        conn.rollback()
        flash(f"Terjadi kesalahan saat menghapus data: {e}", "error")
        print(f"Error DELETE attendance: {e}")
        traceback.print_exc()
    finally:
        conn.close()

    # Selalu redirect kembali ke halaman daftar
    return redirect(request.referrer or url_for('admin_manage_attendance'))

# --- Rute untuk MENAMPILKAN daftar data klarifikasi (VERSI BARU DENGAN FILTER YANG DISESUAIKAN) ---
@app.route('/admin/manage_clarifications', methods=['GET', 'POST'])
def admin_manage_clarifications():
    # Keamanan: Hanya Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    conn = get_db_connection()

    # --- Pengaturan Paginasi ---
    page = request.args.get('page', 1, type=int)
    per_page = 20 # Tampilkan 20 data per halaman
    offset = (page - 1) * per_page

    # --- Logika Filter (DIPERBARUI) ---
    if request.method == 'POST':
        # Ambil filter dari form
        search_query = request.form.get('search_query', '').strip()
        search_kategori = request.form.get('search_kategori', '') # <-- BARU
        search_status = request.form.get('search_status', '').strip()
        
        # Simpan filter ke session
        session['adm_clarifications_filters'] = {
            'query': search_query,
            'kategori': search_kategori, # <-- BARU
            'status': search_status
            # Filter tanggal dihapus
        }
        page = 1
        offset = 0
    else:
        # Ambil filter dari session
        filters = session.get('adm_clarifications_filters', {})
        search_query = filters.get('query', '')
        search_kategori = filters.get('kategori', '') # <-- BARU
        search_status = filters.get('status', '')

    # --- Bangun Query SQL Dinamis (DIPERBARUI) ---
    base_query = "SELECT * FROM clarifications"
    count_query = "SELECT COUNT(id) FROM clarifications"
    conditions = []
    params = []

    if search_query:
        conditions.append("(nip_pengaju LIKE ? OR nama_lengkap LIKE ?)")
        params.extend([f'%{search_query}%', f'%{search_query}%'])

    # --- Filter Kategori (BARU) ---
    if search_kategori:
        conditions.append("kategori_surat = ?")
        params.append(search_kategori)
        
    # --- Filter Tanggal (DIHAPUS) ---

    if search_status:
        conditions.append("status_final LIKE ?")
        params.append(f'%{search_status}%')

    # Gabungkan kondisi
    if conditions:
        where_clause = " WHERE " + " AND ".join(conditions)
        base_query += where_clause
        count_query += where_clause

    # --- Eksekusi Query ---
    total_records = conn.execute(count_query, params).fetchone()[0]
    total_pages = (total_records + per_page - 1) // per_page

    base_query += " ORDER BY tanggal_klarifikasi DESC LIMIT ? OFFSET ?"
    params.extend([per_page, offset])
    records = conn.execute(base_query, params).fetchall()

    conn.close()

    return render_template(
        'admin_manage_clarifications.html',
        records=records,
        current_page=page,
        total_pages=total_pages,
        search_query=search_query,
        search_kategori=search_kategori, # <-- BARU
        search_status=search_status,
        total_records=total_records
        # Filter tanggal dihapus dari render
    )

# --- Rute untuk memproses HAPUS data klarifikasi ---
@app.route('/admin/delete_clarification/<int:clarification_id>', methods=['POST'])
def admin_delete_clarification_action(clarification_id): # <-- Perhatikan 'clarification_id'
    # Keamanan: Hanya Admin
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    conn = get_db_connection()
    try:
        # Cek dulu apakah data ada sebelum dihapus
        # Gunakan 'id' sesuai dengan skema tabel Anda
        record = conn.execute("SELECT id FROM clarifications WHERE id = ?", (clarification_id,)).fetchone()
        
        if record:
            conn.execute("DELETE FROM clarifications WHERE id = ?", (clarification_id,))
            conn.commit()
            flash(f"Data klarifikasi (ID: {clarification_id}) berhasil dihapus.", "success")
        else:
            flash("Data klarifikasi tidak ditemukan untuk dihapus.", "warning")
            
    except Exception as e:
        conn.rollback()
        flash(f"Terjadi kesalahan saat menghapus data: {e}", "error")
        print(f"Error DELETE clarification: {e}")
        traceback.print_exc()
    finally:
        conn.close()

    # Selalu redirect kembali ke halaman daftar
    return redirect(request.referrer or url_for('admin_manage_clarifications'))
    
def _generate_laporan_pk_data(target_month, jurusan=None, filter_kondisi=None):
    """
    Fungsi helper baru untuk menghasilkan data Laporan Status Bermasalah (PK).
    Mencari semua data yang BUKAN 'Disetujui' atau 'Hadir Penuh'.
    (VERSI PERBAIKAN: Memperbaiki logika parsing tanggal)
    """
    try:
        conn = get_db_connection()
        
        # 1. Ambil data hari libur (sama seperti fungsi laporan makan)
        year, month = map(int, target_month.split('-'))
        num_days = calendar.monthrange(year, month)[1]
        
        holidays_raw = conn.execute("SELECT tanggal_libur FROM hari_libur WHERE strftime('%Y-%m', tanggal_libur) = ?", (target_month,)).fetchall()
        holidays = {datetime.strptime(h['tanggal_libur'], '%Y-%m-%d').date() for h in holidays_raw}

        # 2. Buat daftar hari kerja
        work_days_in_month = []
        for day in range(1, num_days + 1):
            current_date = date(year, month, day)
            # Lewati jika hari ini di masa depan
            if current_date > datetime.now().date():
                continue
            # Hanya ambil Senin-Jumat dan bukan hari libur
            if current_date.weekday() < 5 and current_date not in holidays:
                work_days_in_month.append(current_date)
        
        # 3. Ambil data Staf (bisa difilter per jurusan)
        query_staff = "SELECT nip, nama_lengkap, jurusan, \"detail jurusan\" FROM users WHERE role NOT IN ('Admin', 'Adm')"
        params_staff = []
        if jurusan:
            query_staff += " AND jurusan = ?"
            params_staff.append(jurusan)
        query_staff += " ORDER BY nama_lengkap"
        all_staff = conn.execute(query_staff, params_staff).fetchall()

        # 4. Ambil semua data absensi di bulan target
        attendance_data_raw = conn.execute(
            "SELECT nip, tanggal, \"jam masuk\", \"jam pulang\", status, keterangan FROM attendance WHERE strftime('%Y-%m', tanggal) = ?", 
            (target_month,)
        ).fetchall()
        
        conn.close()

        # 5. ========= PERBAIKAN UTAMA DI SINI =========
        # Ubah data absensi mentah menjadi map (dictionary) agar cepat dicari
        # Kita tidak perlu 'strptime', cukup ambil 10 karakter pertama (YYYY-MM-DD)
        attendance_map = {}
        for rec in attendance_data_raw:
            try:
                # LANGSUNG AMBIL 10 KARAKTER PERTAMA (JAUH LEBIH AMAN)
                tgl_str = rec['tanggal'][:10] 
                attendance_map[(rec['nip'], tgl_str)] = rec
            except (TypeError, IndexError):
                # Menangkap error jika rec['tanggal'] None atau stringnya aneh
                continue
        # ========= AKHIR PERBAIKAN =========

        # 6. Proses Inti: Loop dan temukan data "PK"
        pk_records = []
        
        time_fmt = '%H:%M:%S.%f'
        time_fmt_no_f = '%H:%M:%S'

        for staff in all_staff:
            for tgl_kerja in work_days_in_month: # Loop hanya di hari kerja
                tgl_kerja_str = tgl_kerja.strftime('%Y-%m-%d')
                key = (staff['nip'], tgl_kerja_str)
                
                record = attendance_map.get(key)
                
                is_ok = False # Asumsi awal: bermasalah
                kondisi = ""  # Kategori masalah
                
                if record:
                    status = record['status'] or ''
                    jam_masuk = record['jam masuk']
                    jam_pulang = record['jam pulang']
                    
                    # Cek Kondisi 1: Apakah 'Disetujui'? (Ini = OK)
                    if "Disetujui" in status:
                        is_ok = True
                    
                    # Cek Kondisi 2: Apakah 'Hadir Penuh'? (Ini = OK)
                    elif jam_masuk and jam_pulang:
                        try:
                            dur = datetime.strptime(jam_pulang, time_fmt) - datetime.strptime(jam_masuk, time_fmt)
                        except ValueError:
                            try:
                                dur = datetime.strptime(jam_pulang, time_fmt_no_f) - datetime.strptime(jam_masuk, time_fmt_no_f)
                            except (ValueError, TypeError):
                                dur = timedelta(seconds=0) # Gagal parse, anggap 0
                        
                        if dur.total_seconds() >= 4 * 3600:
                            is_ok = True
                    
                    # --- Jika TIDAK OK, baru kita kategorikan masalahnya ---
                    if not is_ok:
                        if "Menunggu" in status:
                            kondisi = "Menunggu Persetujuan"
                        elif "Ditolak" in status:
                            kondisi = "Ditolak"
                        elif jam_masuk and jam_pulang:
                            # Jika masuk sini, PASTI kurang dari 4 jam
                            kondisi = "Kurang dari 4 Jam"
                        elif jam_masuk or jam_pulang:
                            # Hanya salah satu yang terisi
                            kondisi = "Jam Masuk/Pulang Tidak Lengkap"
                        else:
                            # Ada record, tapi status/jam aneh (misal: 'Perlu Klarifikasi')
                            kondisi = "Perlu Klarifikasi (Data Kosong)"

                else:
                    # --- Jika tidak ada record sama sekali di hari kerja ---
                    is_ok = False
                    kondisi = "Tidak Ada Kehadiran (Alpha)"

                # Jika datanya bermasalah, tambahkan ke daftar
                if not is_ok:
                    pk_records.append({
                        "nip": staff['nip'],
                        "nama": staff['nama_lengkap'],
                        "jurusan": staff['detail jurusan'] or staff['jurusan'],
                        "tanggal_raw": tgl_kerja,
                        "kondisi": kondisi
                    })
        
        # 7. Terapkan Filter (jika ada)
        final_list = []
        if filter_kondisi:
            # Jika user memfilter, saring hasilnya
            final_list = [rec for rec in pk_records if rec['kondisi'] == filter_kondisi]
        else:
            # Jika tidak, tampilkan semua
            final_list = pk_records
            
        # Urutkan berdasarkan tanggal
        final_list.sort(key=lambda x: x['tanggal_raw'])
        
        return final_list

    except Exception as e:
        print(f"Error di _generate_laporan_pk_data: {e}")
        traceback.print_exc()
        return [] # Kembalikan list kosong jika error
        
@app.route('/admin/force_approve_day', methods=['POST'])
def admin_force_approve_day():
    if 'user_role' not in session or session['user_role'] != 'Admin':
        abort(403)

    # 1. Ambil data dari form
    tanggal_kejadian = request.form.get('tanggal_kejadian')
    keterangan_admin = request.form.get('keterangan', 'Gangguan Sistem')
    jenis_gangguan = request.form.get('jenis_gangguan')

    if not tanggal_kejadian or not jenis_gangguan:
        flash("Tanggal kejadian dan Jenis Gangguan wajib diisi.", "error")
        return redirect(url_for('admin_manage_attendance'))

    conn = get_db_connection()
    try:
        # 2. === PERUBAHAN 1: Ambil 'nama_lengkap' ===
        query_select = "SELECT rowid, nama_lengkap, status, \"jam masuk\", \"jam pulang\" FROM attendance WHERE date(tanggal) = ?"
        all_records = conn.execute(query_select, (tanggal_kejadian,)).fetchall()

        if not all_records:
            flash(f"Tidak ada data kehadiran sama sekali pada tanggal {tanggal_kejadian}.", "warning")
            conn.close()
            return redirect(url_for('admin_manage_attendance'))

        time_fmt = '%H:%M:%S.%f'
        time_fmt_no_f = '%H:%M:%S'
        
        # === PERUBAHAN 2: Buat list untuk menampung nama ===
        total_diubah = 0
        total_ditolak = 0
        total_dilewati = 0
        nama_disetujui = []
        nama_ditolak = []
        
        # 3. Loop setiap data di Python
        for record in all_records:
            is_protected = False
            status = record['status'] or ''
            jam_masuk = record['jam masuk']
            jam_pulang = record['jam pulang']
            nama_dosen = record['nama_lengkap'] or '(Nama Kosong)' # Ambil nama

            # --- Logika Perlindungan Data (Rule 1, 2, 3 Anda) ---
            if "Disetujui" in status:
                is_protected = True
            elif "Menunggu" in status:
                is_protected = True
            elif jam_masuk and jam_pulang:
                dur = timedelta(seconds=0)
                try:
                    dur = datetime.strptime(jam_pulang, time_fmt) - datetime.strptime(jam_masuk, time_fmt)
                except (ValueError, TypeError):
                    try:
                        dur = datetime.strptime(jam_pulang, time_fmt_no_f) - datetime.strptime(jam_masuk, time_fmt_no_f)
                    except (ValueError, TypeError):
                        pass 
                
                if dur.total_seconds() >= 4 * 3600:
                    is_protected = True

            # --- Akhir Logika Perlindungan ---

            # 4. Terapkan Logika Gangguan
            if is_protected:
                total_dilewati += 1
                continue 
            
            # === PERUBAHAN 3: Tambahkan nama ke list ===
            if jenis_gangguan == "sebagian":
                if jam_masuk or jam_pulang: # Minimal ada 1 data
                    conn.execute("UPDATE attendance SET status=?, keterangan=? WHERE rowid=?", 
                                 ('Disetujui (Admin)', keterangan_admin, record['rowid']))
                    total_diubah += 1
                    nama_disetujui.append(nama_dosen) # <-- TAMBAHKAN NAMA
                else: # Keduanya kosong
                    conn.execute("UPDATE attendance SET status=?, keterangan=? WHERE rowid=?", 
                                 ('Ditolak (Admin)', 'Gangguan Sistem (Tidak Ada Kehadiran)', record['rowid']))
                    total_ditolak += 1
                    nama_ditolak.append(nama_dosen) # <-- TAMBAHKAN NAMA
            
            elif jenis_gangguan == "total":
                conn.execute("UPDATE attendance SET status=?, keterangan=? WHERE rowid=?", 
                             ('Disetujui (Admin)', keterangan_admin, record['rowid']))
                total_diubah += 1
                nama_disetujui.append(nama_dosen) # <-- TAMBAHKAN NAMA

        # 5. Commit perubahan ke DB
        conn.commit()
        
        # === PERUBAHAN 4: Tampilkan 3 notifikasi terpisah ===
        flash(f"Proses Kahar Selesai: {total_diubah} disetujui, {total_ditolak} ditolak, {total_dilewati} data valid dilewati.", "success")
        
        if nama_disetujui:
            # Tampilkan notifikasi 'info' (biru) untuk daftar yang disetujui
            flash(f"Disetujui ({total_diubah}): " + ", ".join(nama_disetujui), "info")
            
        if nama_ditolak:
            # Tampilkan notifikasi 'warning' (kuning) untuk daftar yang ditolak
            flash(f"Ditolak ({total_ditolak}): " + ", ".join(nama_ditolak), "warning")
        
    except Exception as e:
        conn.rollback()
        flash(f"Terjadi error: {e}", "error")
        app.logger.error(f"Error di force_approve_day: {e}\n{traceback.format_exc()}")
    finally:
        conn.close()
        
    return redirect(url_for('admin_manage_attendance'))
