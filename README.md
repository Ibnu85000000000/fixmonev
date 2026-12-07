# Website Monitoring Kinerja Mikro Region 11 / Yogyakarta

Dashboard Kinerja Unit, MBM, dan BO dari file Excel monitoring.

## Menjalankan di komputer
    pip install -r requirements.txt
    python app.py
Buka http://localhost:5000

## Memperbarui data
Buka `/upload` lalu unggah file monitoring utama dan/atau file posisi harian (boleh banyak, formatnya harus sama). Atau taruh file posisi harian di `data/harian/`; urutan mengikuti tanggal di dalam file.
Halaman dibangun ulang otomatis. Set variabel lingkungan `UPLOAD_TOKEN` agar unggah memakai kata sandi.

## Deploy
Server apa pun yang mendukung Python: `gunicorn app:app` (ada Procfile untuk Render/Railway/Heroku).
