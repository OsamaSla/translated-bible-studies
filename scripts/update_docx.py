#!/usr/bin/env python3
"""
Sync edited text back into the source .docx file.
Usage:
  python scripts/update_docx.py <edited_text_file> <target_docx_path> [paragraph_index]
If paragraph_index is omitted, replaces the first body paragraph (after title/style paragraphs).
Requires: pip install python-docx
"""
import sys
from pathlib import Path

try:
    from docx import Document
except ImportError:
    print("python-docx not installed. Install: pip install python-docx")
    sys.exit(1)


def main():
    if len(sys.argv) < 3:
        print("Usage: python scripts/update_docx.py <edited_text_file> <target_docx_path> [paragraph_index]")
        sys.exit(1)

    edited_file = Path(sys.argv[1])
    docx_path = Path(sys.argv[2])
    para_index = int(sys.argv[3]) if len(sys.argv) > 3 else 1

    if not edited_file.exists():
        print(f"Edited file not found: {edited_file}")
        sys.exit(1)
    if not docx_path.exists():
        print(f"Source .docx not found: {docx_path}")
        sys.exit(1)

    edited_text = edited_file.read_text(encoding="utf-8").strip()
    doc = Document(str(docx_path))
    paragraphs = doc.paragraphs

    if para_index >= len(paragraphs):
        print(f"Paragraph index {para_index} exceeds available paragraphs ({len(paragraphs)}). Appending instead.")
        paragraphs[-1].add_run("\n" + edited_text)
    else:
        # Clear existing runs in target paragraph and replace
        p = paragraphs[para_index]
        p.clear()
        p.add_run(edited_text)

    doc.save(str(docx_path))
    print(f"Updated: {docx_path.name} (paragraph {para_index}) with edited content from {edited_file.name}")


if __name__ == "__main__":
    main()
