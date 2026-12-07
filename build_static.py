#!/usr/bin/env python3
"""Bangun satu file HTML statis untuk hosting statis (Netlify, Cloudflare Pages, GitHub Pages, dsb).
Pemakaian: python build_static.py   ->  dist/index.html
Data diambil dari data/monitoring.xlsx dan semua data/harian/*.xlsx."""
import os, glob
from build_dashboard import build_html

base = os.path.dirname(os.path.abspath(__file__))
html = build_html(os.path.join(base, "data", "monitoring.xlsx"), sorted(glob.glob(os.path.join(base, "data", "harian", "*.xlsx"))))
os.makedirs(os.path.join(base, "dist"), exist_ok=True)
with open(os.path.join(base, "dist", "index.html"), "w", encoding="utf-8") as f:
    f.write(html)
with open(os.path.join(base, "dist", "robots.txt"), "w") as f:
    f.write("User-agent: *\nDisallow: /\n")
print(f"dist/index.html siap ({len(html) // 1024} KB). Unggah folder dist ke layanan hosting statis.")
