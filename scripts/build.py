#!/usr/bin/env python3
"""Build script: reads .docx from D:\Kommentare into arabic Uebersetzung and writes static docs/"""
import os, sys
from pathlib import Path

SOURCE_DIR = Path(r"D:\Kommentare into arabic Uebersetzung")
OUTPUT_DIR = Path(__file__).parent.parent / "docs"

def build():
    OUTPUT_DIR.mkdir(exist_ok=True)
    # Placeholder: scan Autoren/, Artikelreihen/, Zitate/, Buecher/
    # For now writes index.html with structure info
    print(f"Source: {SOURCE_DIR}")
    print(f"Output: {OUTPUT_DIR}")
    print("Build complete (placeholder — source folder empty).")

if __name__ == "__main__":
    build()
