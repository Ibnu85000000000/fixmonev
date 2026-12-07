"""Website Dashboard Monitoring Kinerja Mikro Region 11 Yogyakarta.

Lokal : python app.py  -> http://localhost:5000
Hosting: gunicorn app:app --workers 1 --threads 4 --timeout 300  (lihat README_HOSTING.md)

Variabel lingkungan (semuanya opsional):
  DATA_DIR         folder data (pakai disk persisten di hosting). Default: ./data
  UPLOAD_TOKEN     kata sandi untuk halaman /upload. Tanpa ini unggah DIMATIKAN
  ALLOW_OPEN_UPLOAD=1  izinkan unggah tanpa kata sandi (hanya untuk pemakaian lokal)
  BASIC_AUTH_USER / BASIC_AUTH_PASS  kunci seluruh website dengan nama pengguna dan kata sandi
"""
import os, gzip, glob, hmac, time, shutil, hashlib, tempfile, threading, traceback, html as H
from flask import Flask, Response, request, redirect, abort
from build_dashboard import build_html

BASE = os.path.dirname(os.path.abspath(__file__))
SEED = os.path.join(BASE, "data")  # data bawaan yang ikut di kode
DATA = os.environ.get("DATA_DIR", SEED)
XLSX = os.path.join(DATA, "monitoring.xlsx")
HDIR = os.path.join(DATA, "harian")  # posisi harian (.xlsx); urutan otomatis menurut tanggal
TOKEN = os.environ.get("UPLOAD_TOKEN", "")
OPEN_UPLOAD = os.environ.get("ALLOW_OPEN_UPLOAD") == "1"
AUTH_USER, AUTH_PASS = os.environ.get("BASIC_AUTH_USER", ""), os.environ.get("BASIC_AUTH_PASS", "")

try:
    os.makedirs(HDIR, exist_ok=True)
except OSError as e:  # mis. DATA_DIR menunjuk lokasi yang tidak bisa ditulis
    print("PERINGATAN: tidak bisa membuat", HDIR, e)
if os.path.abspath(DATA) != os.path.abspath(SEED):  # disk persisten baru: salin data bawaan sekali saja
    for src in [os.path.join(SEED, "monitoring.xlsx")] + glob.glob(os.path.join(SEED, "harian", "*.xlsx")):
        dst = os.path.join(DATA, os.path.relpath(src, SEED))
        if os.path.exists(src) and not os.path.exists(dst):
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            shutil.copy(src, dst)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024
_lock = threading.Lock()
_cache = {"sig": None, "raw": b"", "gz": b"", "etag": "", "err": "", "secs": 0, "built": 0}


def harian():
    return sorted(glob.glob(os.path.join(HDIR, "*.xlsx")))


def signature():
    return [(f, os.path.getmtime(f), os.path.getsize(f)) for f in [XLSX] + harian() if os.path.exists(f)]


def store(html):
    raw = html.encode("utf-8")
    _cache.update(sig=signature(), raw=raw, gz=gzip.compress(raw, 6), etag=hashlib.md5(raw).hexdigest())


def page():
    with _lock:
        sig = signature()
        if _cache["sig"] != sig:
            t = time.time()
            try:
                if not os.path.exists(XLSX):
                    raise FileNotFoundError("File monitoring utama (monitoring.xlsx) belum ada di server")
                store(build_html(XLSX, harian()))
                _cache.update(err="", secs=round(time.time() - t, 1), built=time.time())
            except Exception as e:  # jangan 500: tampilkan penyebabnya di halaman
                traceback.print_exc()
                _cache.update(sig=sig, raw=b"", gz=b"", etag="", err=f"{type(e).__name__}: {e}")
        return _cache


def info_rows():
    fs = [XLSX] + harian()
    return "".join(f"<tr><td>{H.escape(os.path.relpath(f, DATA))}</td><td>{'%.1f MB' % (os.path.getsize(f) / 1e6) if os.path.exists(f) else '<b>TIDAK ADA</b>'}</td></tr>" for f in fs)


def status_page(title, extra=""):
    c = _cache
    up = '<a href="/upload">Buka halaman unggah</a>' if upload_allowed() else "Unggah dimatikan: atur variabel <code>UPLOAD_TOKEN</code> di hosting, lalu buka <code>/upload</code>."
    return f"""<!doctype html><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>{title}</title><body style="font:15px/1.5 system-ui;max-width:640px;margin:32px auto;padding:0 16px">
<h2>{title}</h2>{extra}
<p><b>Folder data:</b> <code>{H.escape(DATA)}</code></p>
<table border=1 cellpadding=6 style="border-collapse:collapse"><tr><th>File</th><th>Ukuran</th></tr>{info_rows()}</table>
<p><b>Status terakhir:</b> {H.escape(c['err']) if c['err'] else ('berhasil dibangun dalam %s detik' % c['secs'] if c['raw'] else 'belum dibangun (tunggu sebentar lalu muat ulang)')}</p>
<p>{up}</p><p><a href="/">Muat ulang dashboard</a></p>"""


@app.before_request
def guard():
    if request.path == "/healthz" or not (AUTH_USER and AUTH_PASS):
        return None
    a = request.authorization
    if a and hmac.compare_digest(a.username or "", AUTH_USER) and hmac.compare_digest(a.password or "", AUTH_PASS):
        return None
    return Response("Perlu login.", 401, {"WWW-Authenticate": 'Basic realm="Dashboard Kinerja Mikro"'})


@app.after_request
def secure(resp):
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("Referrer-Policy", "same-origin")
    resp.headers.setdefault("X-Robots-Tag", "noindex, nofollow")  # data internal: jangan diindeks mesin pencari
    return resp


@app.get("/healthz")
def healthz():
    return "ok"


@app.get("/status")
def status():
    page()
    if TOKEN and not (AUTH_USER and AUTH_PASS) and not hmac.compare_digest(request.args.get("token", ""), TOKEN):
        abort(403)  # tanpa login bawaan, info ini hanya untuk pemegang UPLOAD_TOKEN: /status?token=...
    return Response(status_page("Status data"), mimetype="text/html")


@app.get("/robots.txt")
def robots():
    return Response("User-agent: *\nDisallow: /\n", mimetype="text/plain")


@app.get("/")
def index():
    c = page()
    if c["err"]:
        return Response(status_page("Data belum terbaca", "<p>Dashboard belum bisa dibuat. Penyebab di bawah. Biasanya file Excel belum ikut terunggah ke server.</p>"), 503)
    body, headers = c["raw"], {"Cache-Control": "no-cache", "Vary": "Accept-Encoding"}
    if "gzip" in request.headers.get("Accept-Encoding", ""):
        body, headers["Content-Encoding"] = c["gz"], "gzip"
    r = Response(body, mimetype="text/html", headers=headers)
    r.set_etag(c["etag"])
    return r.make_conditional(request)


FORM = """<!doctype html><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>Unggah data</title><body style="font:15px system-ui;max-width:480px;margin:40px auto;padding:0 16px">
<h2>Perbarui data dashboard</h2>%s<form method=post enctype=multipart/form-data>
<p>File monitoring utama (.xlsx), opsional<br><input type=file name=file accept=".xlsx"></p>
<p>File posisi harian (.xlsx), boleh banyak. Tanggal diambil dari nama file, mis. Posisi_07_Desember_2026.xlsx<br><input type=file name=harian accept=".xlsx" multiple></p>%s
<p><button>Unggah dan bangun ulang</button></p></form><p><a href="/">Kembali ke dashboard</a></p>"""


def upload_allowed():
    return bool(TOKEN) or OPEN_UPLOAD


@app.route("/upload", methods=["GET", "POST"])
def upload():
    if not upload_allowed():
        return Response("Unggah dinonaktifkan. Atur variabel UPLOAD_TOKEN (atau ALLOW_OPEN_UPLOAD=1 untuk lokal).", 403)
    tok = '<p><input type=password name=token placeholder="Kata sandi unggah" required></p>' if TOKEN else ""
    if request.method == "GET":
        return FORM % ("", tok)
    if TOKEN and not hmac.compare_digest(request.form.get("token", ""), TOKEN):
        abort(403)
    main = request.files.get("file")
    main = main if main and main.filename.lower().endswith(".xlsx") else None
    day = [f for f in request.files.getlist("harian") if f.filename.lower().endswith(".xlsx")]
    if not main and not day:
        abort(400, "Unggah minimal satu file .xlsx")
    tmp = tempfile.mkdtemp(dir=DATA)
    try:
        new_main = XLSX
        if not main and not os.path.exists(XLSX):
            abort(400, "File monitoring utama belum ada di server: unggah juga file monitoring utama (.xlsx)")
        if main:
            new_main = os.path.join(tmp, "monitoring.xlsx")
            main.save(new_main)
        keep = {os.path.basename(f): f for f in harian()}
        for f in day:
            name = os.path.basename(f.filename)
            keep[name] = os.path.join(tmp, name)
            f.save(keep[name])
        html = build_html(new_main, [keep[k] for k in sorted(keep)])  # validasi format sebelum menimpa data
        with _lock:
            if main:
                os.replace(new_main, XLSX)
            for f in day:
                os.replace(keep[os.path.basename(f.filename)], os.path.join(HDIR, os.path.basename(f.filename)))
            store(html)
    except Exception as e:
        if getattr(e, "code", None):
            raise
        abort(400, f"File tidak sesuai format: {e}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return redirect("/")


if not os.environ.get("NO_WARMUP"):  # bangun halaman di latar belakang agar permintaan pertama cepat
    threading.Thread(target=page, daemon=True).start()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
