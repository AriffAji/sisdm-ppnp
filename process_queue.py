# Ini adalah file: process_queue.py
# (VERSI 3 - PERBAIKAN LOGIKA CHUNKING)

import sqlite3
import os
import traceback
from datetime import datetime, time, date, timedelta

# --- (1) KONFIGURASI PATH & ATURAN BISNIS ---
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, 'database.db')

RANGE_MASUK_START = time(7, 0, 0)
RANGE_MASUK_END = time(11, 59, 59)
RANGE_PULANG_START = time(12, 0, 0)
RANGE_PULANG_END = time(18, 0, 0)
SELISIH_MENIT_MAKS = 5

# --- (2) FUNGSI-FUNGSI LOGIKA (TIDAK BERUBAH) ---

def get_db_connection():
    try:
        conn = sqlite3.connect(DB_PATH, detect_types=sqlite3.PARSE_DECLTYPES | sqlite3.PARSE_COLNAMES)
        conn.row_factory = sqlite3.Row
        return conn
    except sqlite3.Error as e:
        print(f"Error: Gagal koneksi ke database di {DB_PATH}: {e}")
        return None

def get_holidays(conn, month_str):
    try:
        cursor = conn.cursor()
        cursor.execute("SELECT tanggal_libur FROM hari_libur WHERE strftime('%Y-%m', tanggal_libur) = ?", (month_str,))
        return {row['tanggal_libur'] for row in cursor.fetchall()}
    except sqlite3.Error as e:
        print(f"Error saat mengambil hari libur: {e}. Mengasumsikan tidak ada hari libur.")
        return set()

def get_active_users(conn):
    try:
        cursor = conn.cursor()
        cursor.execute("SELECT nip, nama_lengkap, jurusan, \"detail jurusan\", id_absen_mesin FROM users WHERE role != 'Admin'")
        return cursor.fetchall()
    except sqlite3.Error as e:
        print(f"Error fatal saat mengambil daftar user: {e}")
        return []

def run_scaffolding(conn, user_list, holiday_set, today):
    print(f"Menjalankan Scaffolding (pembuatan data NULL) sampai tanggal {today.strftime('%Y-%m-%d')}...")
    start_of_month = today.replace(day=1)
    total_days_to_check = (today - start_of_month).days + 1
    inserts_to_make = []

    for day_offset in range(total_days_to_check):
        current_date = start_of_month + timedelta(days=day_offset)
        if current_date.weekday() >= 5 or current_date in holiday_set:
            continue
        for user in user_list:
            inserts_to_make.append((
                user['nip'], user['nama_lengkap'], user['jurusan'],
                user['detail jurusan'], current_date.strftime('%Y-%m-%d 00:00:00')
            ))
    if not inserts_to_make: return 0
    try:
        cursor = conn.cursor()
        try:
            cursor.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_nip_tanggal ON attendance (nip, date(tanggal))")
        except sqlite3.OperationalError: pass
        cursor.executemany("INSERT OR IGNORE INTO attendance (nip, nama_lengkap, jurusan, \"detail jurusan\", tanggal) VALUES (?, ?, ?, ?, ?)", inserts_to_make)
        days_created = cursor.rowcount
        print(f"Scaffolding: {days_created} baris data NULL baru ditambahkan.")
        return days_created
    except sqlite3.Error as e:
        print(f"Error saat menjalankan scaffolding: {e}")
        traceback.print_exc()
        return 0

# --- (3) FUNGSI LOGIKA YANG DIPERBAIKI ---

def process_logs_from_queue(conn, holiday_set, users_map):
    """(VERSI 3) Mengolah SEMUA log dari antrian, baru memproses."""
    cursor = conn.cursor()
    
    # 1. Ambil SEMUA log mentah dari antrian (BUKAN LIMIT 10000)
    try:
        cursor.execute("SELECT id, pin, waktu FROM log_queue WHERE status = 'pending'")
        raw_logs = cursor.fetchall()
    except sqlite3.OperationalError:
        print("Tabel 'log_queue' belum ada.")
        return 0

    if not raw_logs:
        print("Tidak ada log baru di antrian untuk diproses.")
        return 0

    print(f"Menerima {len(raw_logs)} log mentah dari antrian.")
    
    logs_by_user_date = {}
    
    # 2. Kelompokkan SEMUA log di memori (ini aman)
    for log in raw_logs:
        try:
            pin_mesin = str(log['pin']).strip()
            waktu_obj = datetime.strptime(log['waktu'], '%Y-%m-%d %H:%M:%S')
            
            if not (RANGE_MASUK_START <= waktu_obj.time() <= RANGE_PULANG_END):
                continue 
            
            tanggal_key = waktu_obj.date()
            if tanggal_key.weekday() >= 5 or tanggal_key in holiday_set:
                continue 
                
            key = (pin_mesin, tanggal_key)
            if key not in logs_by_user_date:
                logs_by_user_date[key] = []
            logs_by_user_date[key].append(waktu_obj)
        except Exception:
            continue
            
    print(f"Memproses {len(logs_by_user_date)} absensi valid (ID Mesin + Tanggal)...")
    
    update_count = 0
    
    # 3. Proses setiap absensi unik (Sekarang datanya LENGKAP)
    for key, times in logs_by_user_date.items():
        pin_mesin, tanggal = key
        
        if not times: continue
            
        # (Aturan 1.a) Ambil jam paling awal dan paling akhir
        jam_masuk_obj = min(times)
        jam_pulang_obj = max(times)
        
        jam_masuk_db = jam_masuk_obj.strftime('%H:%M:%S.000000')
        jam_pulang_db = jam_pulang_obj.strftime('%H:%M:%S.000000')
        
        selisih_detik = (jam_pulang_obj - jam_masuk_obj).total_seconds()

        # (Aturan 1.b) Terapkan "Aturan 5 Menit"
        if selisih_detik <= (SELISIH_MENIT_MAKS * 60):
            jam_awal_time = jam_masuk_obj.time()
            if RANGE_MASUK_START <= jam_awal_time <= RANGE_MASUK_END:
                jam_pulang_db = None 
            elif RANGE_PULANG_START <= jam_awal_time <= RANGE_PULANG_END:
                jam_masuk_db = None 
        
        try:
            user_data = users_map.get(pin_mesin)
            if not user_data:
                print(f"Peringatan: ID Mesin {pin_mesin} tidak ditemukan di 'users'. Melewatkan.")
                continue

            nip_panjang = user_data['nip']
            
            # (PERBAIKAN BUG 14 OKTOBER)
            cursor.execute("""
                INSERT INTO attendance (
                    nip, nama_lengkap, jurusan, "detail jurusan", tanggal, 
                    "jam masuk", "jam pulang"
                ) 
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(nip, date(tanggal)) DO UPDATE SET
                    "jam masuk" = excluded."jam masuk",
                    "jam pulang" = excluded."jam pulang"
            """, (
                nip_panjang, user_data['nama_lengkap'], user_data['jurusan'], 
                user_data['detail jurusan'], tanggal.strftime('%Y-%m-%d 00:00:00'), 
                jam_masuk_db, jam_pulang_db
            ))
            update_count += 1
            
        except sqlite3.Error as e:
            print(f"Error DB saat proses ID Mesin {pin_mesin}: {e}")

    # 4. Bersihkan SEMUA log yang 'pending' (Aman, karena kita tidak pakai 'too many variables')
    if raw_logs: # Jika tadi ada log yang diproses
        cursor.execute("DELETE FROM log_queue WHERE status = 'pending'")
        print(f"Membersihkan {len(raw_logs)} log dari antrian.")

    return update_count

# --- (4) FUNGSI UTAMA (Main Execution) ---
def main():
    print(f"--- Mulai Pemrosesan Antrian {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ---")
    
    conn = get_db_connection()
    if not conn:
        print("Gagal terhubung ke DB. Proses dibatalkan.")
        return

    try:
        today = date.today()
        # Perbaiki: Scaffolding harus berjalan untuk *setiap* bulan yang datanya ada di antrian
        # Cara mudah: Cek saja bulan ini
        current_month_str = today.strftime('%Y-%m')
        
        holiday_set = get_holidays(conn, current_month_str)
        user_list = get_active_users(conn)
        
        # Buat "kamus" pemetaan sekali saja
        users_map = {user['id_absen_mesin']: user for user in user_list if user['id_absen_mesin']}

        if user_list:
            # Tetap jalankan scaffolding HANYA untuk bulan berjalan
            run_scaffolding(conn, user_list, holiday_set, today)

        # Proses SEMUA log di antrian (tidak lagi 10.000)
        updated = process_logs_from_queue(conn, holiday_set, users_map)
        print(f"Proses UPDATE selesai. {updated} baris diperbarui.")
            
        conn.commit()
        
    except Exception as e:
        print(f"Error tidak terduga di fungsi main: {e}")
        traceback.print_exc()
        conn.rollback() 
    finally:
        if conn:
            conn.close()
            print("Koneksi ke database ditutup.")
            
    print(f"--- Pemrosesan Antrian Selesai {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ---")

if __name__ == "__main__":
    main()