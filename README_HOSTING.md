# Hosting Dashboard Kinerja Mikro Region 11 / Yogyakarta

Ada dua cara. Pilih salah satu.

> **Penting:** data ini data internal. Jangan dipasang terbuka di internet tanpa kata sandi.
> Gunakan salah satu: login bawaan aplikasi (`BASIC_AUTH_USER` dan `BASIC_AUTH_PASS`), atau fitur akses
> dari penyedia hosting (misalnya Cloudflare Access). Aplikasi juga mengirim header `noindex` dan `robots.txt`
> agar tidak muncul di mesin pencari.

## Cara A: file statis (paling mudah dan murah)

Cocok kalau data diperbarui oleh satu orang. Hasilnya satu file HTML (sekitar 2 MB), tanpa server.

1. `pip install -r requirements.txt`
2. Taruh data terbaru di `data/monitoring.xlsx` dan file posisi harian di `data/harian/`
   (nama file memuat tanggal, mis. `Posisi_07_Desember_2026.xlsx`).
3. `python build_static.py` menghasilkan folder `dist/` (`index.html` dan `robots.txt`).
4. Unggah folder `dist/` ke layanan hosting statis: Cloudflare Pages, Netlify (Drop), GitHub Pages, atau
   folder web di hosting biasa/cPanel.
5. Setiap ada data baru, ulangi langkah 2 sampai 4. Tidak perlu mengunggah file Excel ke hosting.

Kata sandi: Cloudflare Access (gratis sampai 50 pengguna) atau proteksi folder di cPanel.

## Cara B: aplikasi Flask (bisa unggah Excel langsung dari browser)

### Uji di komputer
```
pip install -r requirements.txt
set ALLOW_OPEN_UPLOAD=1          (Windows)   |   export ALLOW_OPEN_UPLOAD=1   (Mac/Linux)
python app.py                    # http://localhost:5000, unggah di /upload
```

### Render.com (ada render.yaml)
1. Unggah folder ini ke repositori GitHub (file `data/monitoring.xlsx` berukuran sekitar 37 MB, masih di bawah batas GitHub 100 MB).
2. Render: New > Blueprint > pilih repositori. Isi `BASIC_AUTH_USER` dan `BASIC_AUTH_PASS`.
3. `UPLOAD_TOKEN` dibuat otomatis; lihat nilainya di tab Environment, itu kata sandi halaman `/upload`.
4. Paket berbayar memakai disk persisten (`/var/data`) sehingga file yang diunggah tidak hilang saat deploy ulang.
   Paket gratis tidak punya disk: hapus bagian `disk` dan `DATA_DIR` dari render.yaml, lalu data harian dimasukkan ke
   folder `data/harian/` dan di-push ke repositori.

### Railway, Fly.io, VPS, atau server lain
- **Docker:** `docker build -t dashboard .` lalu `docker run -p 8000:8000 -e UPLOAD_TOKEN=rahasia -e BASIC_AUTH_USER=admin -e BASIC_AUTH_PASS=rahasia -v dashdata:/data -e DATA_DIR=/data dashboard`
- **Tanpa Docker:** `gunicorn app:app --workers 1 --threads 4 --timeout 300 --bind 0.0.0.0:8000` (Procfile sudah ada).
  Pasang HTTPS lewat Nginx atau Caddy di depannya.
- Pakai **1 worker** (sudah diatur): halaman dibangun sekali (sekitar 10 detik, memori sekitar 150 MB) lalu disimpan di memori.

## Variabel lingkungan

| Nama | Fungsi |
|---|---|
| `DATA_DIR` | Folder data. Isi dengan lokasi disk persisten. Saat pertama jalan, data bawaan disalin ke sana. |
| `UPLOAD_TOKEN` | Kata sandi halaman `/upload`. Tanpa ini unggah dimatikan. |
| `ALLOW_OPEN_UPLOAD=1` | Unggah tanpa kata sandi. Hanya untuk pemakaian lokal. |
| `BASIC_AUTH_USER`, `BASIC_AUTH_PASS` | Mengunci seluruh website dengan login. Sangat disarankan. |
| `PORT` | Port server (diisi otomatis oleh sebagian hosting). |

## Memperbarui data harian
- Cara A: lihat langkah di atas.
- Cara B: buka `https://alamat-anda/upload`, masukkan kata sandi, pilih file posisi harian (boleh banyak) dan/atau file
  monitoring utama. Format divalidasi dulu; kalau tidak cocok, data lama tetap aman.
- Tanggal diambil dari **nama file** (mis. `Posisi_07_Desember_2026.xlsx`); tanggal di dalam file tidak dipakai
  jika nama file memuat tanggal.

## Pemeriksaan
- `/healthz` menjawab `ok` (untuk pemeriksaan kesehatan hosting).
- Halaman utama sekitar 2 MB, dikirim terkompresi (gzip) dan memakai ETag.
