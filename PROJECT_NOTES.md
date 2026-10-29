# Translated Bible Studies — Independent Project
Repo: https://github.com/OsamaSla/translated-bible-studies.git
Deploy: Firebase Hosting (primary) + GitHub Pages (`main` branch mirror)
Source: D:\Kommentare into arabic Uebersetzung (independent, .docx files outside repo)
Output: docs/ (built static site)
Build: python scripts/build.py

## Stack
Static HTML/CSS/JS (no React/Expo). Build script parses .docx sources and writes static docs/.

## Source folder structure (user-adopted)
D:\Kommentare into arabic Uebersetzung/
├── Autoren/
│   └── <AuthorName>/
│       └── <article>.docx
├── Artikelreihen/
│   └── <SeriesName>/
│       └── <article>.docx
├── Zitate/
│   └── <date>.docx
└── Buecher/
    └── <book>.docx

## Design reference
bibelstudium.de — dark background, red (#c62828) / orange accents, 3-col article cards, sidebar nav (AUTOREN, ARTIKELREIHEN, KATEGORIEN AT/NT collapsible), footer theme picker (Auto/A/A/A).

## Preserved settings
- Font picker (`العرض`) with Tajawal (`traditional`)
- Root font-size: 127.5%
