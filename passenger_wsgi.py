import os
import sys

# Menambahkan direktori aplikasi ke path Python
# agar server bisa menemukan file app.py Anda
sys.path.insert(0, os.path.dirname(__file__))

# Impor variabel 'app' dari file 'app.py' Anda
# dan beritahu server untuk menjalankannya.
# 'app as application' adalah standar yang direkomendasikan.
from app import app as application

