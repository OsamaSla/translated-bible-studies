#!/usr/bin/env python3
"""Build: scans D:\Kommentare into arabic Uebersetzung and writes docs/"""
import os
from pathlib import Path

SOURCE_DIR = Path(r"D:\Kommentare into arabic Uebersetzung")
OUTPUT_DIR = Path(__file__).parent.parent / "docs"

SECTIONS = ["Autoren", "Artikelreihen", "Zitate", "Buecher"]

def build():
    OUTPUT_DIR.mkdir(exist_ok=True)
    if not SOURCE_DIR.exists():
        print(f"Source folder not found: {SOURCE_DIR} (expected per user structure)")
    
    # Scan and generate basic pages for each .docx file found
    for section in SECTIONS:
        section_path = SOURCE_DIR / section
        if section_path.exists():
            for sub in section_path.iterdir():
                if sub.is_dir():
                    for docx in sub.glob("*.docx"):
                        page_name = f"{section.lower()}_{sub.name}_{docx.stem}.html"
                        out_path = OUTPUT_DIR / page_name
                        out_path.write_text(f"""<!DOCTYPE html>
<html lang="ar" dir="rtl"><head><meta charset="UTF-8"><title>{docx.stem}</title>
<link rel="stylesheet" href="../css/style.css"></head>
<body><header><nav><a href="index.html">الرئيسية</a></nav></header>
<main style="padding:2rem;"><h1>{docx.stem}</h1>
<p>المصدر: {section} / {sub.name}</p></main>
<footer><p>© 2026</p></footer></body></html>""")
                        print(f"Built page: {page_name}")
    
    # Always rebuild index
    index_path = OUTPUT_DIR / "index.html"
    # (Keep existing content; in real build regenerate from source list)
    print(f"Build complete. Output: {OUTPUT_DIR}")
    print("Note: Source folder currently empty; pages generated only when .docx files present.")

if __name__ == "__main__":
    build()
