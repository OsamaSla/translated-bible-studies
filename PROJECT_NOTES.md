# PROJECT NOTES — Arabic Darby Translation

Last verified: Sun Dec 13 2026, working tree clean after push

## 1. What this is
Standalone Arabic HTML page translating John Nelson Darby's "Hilfe für den Glaubensweg" (52 weekly readings), published as `docs/mauna-ltariq-aliman.html` and linked from the home page. Arabic content is a fresh retranslations; verses use Van Dyck Arabic Bible verbatim.

## 2. Stack & versions
Static HTML/CSS/JS (no React). `scripts/build.py` scans JSON data and inserts into page shell. Van Dyck Arabic Bible used for verse verification. `firebase.json` serves `docs/` with `Cache-Control: no-cache`.

## 3. Repo map
- `docs/` — output directory; contains `mauna-ltariq-aliman.html`, `index.html`, article pages, assets
- `scripts/build.py` — main build script; `SPECIAL_PAGES` list keeps hand-made pages visible
- `scripts/assemble.py` — per-week page assembler (temp, in `C:\Users\osama\AppData\Local\Temp\opencode\`)
- `C:\Users\osama\AppData\Local\Temp\opencode\w00.json`–`w52.json` — per-week Arabic JSON sources
- `PROJECT_NOTES.md` — this file

## 4. Commands that work here
- `python scripts/build.py` — rebuilds site from JSON into `docs/`
- `xcopy css docs\css /E /Y /I` and `xcopy js docs\js /E /Y /I` — asset copy
- `firebase deploy` — deploys `docs/` to Firebase Hosting

## 5. Data model
Each week: `title` (Arabic), `verse_text` (Van Dyck verbatim, formatted `كتاب الرقم: العدد` with Arabic-Indic digits), `verse_ref` (unified reference), `hymn` (3–10 lines, sense-accurate retranslation), `paras` (paragraphs of commentary). All 52 JSON files validated: 0 mismatches against Van Dyq, no ASCII Latin in Arabic values.

## 6. Conventions
- Arabic simple, reverent, biblical style
- Verse refs unified: `سفر الرؤيا ١: ٥-٦`; bad ref `w43` fixed
- Inline quote errors fixed (w46 → `بطرس الأولى ٢: ٢١`)
- German subtitles (`ch-sub`) dropped
- Title casing: sentence case in Arabic

## 7. Verified gotchas
- w43 verse ref fixed from `الرؤيا ١: ٥:٦` → `سفر الرؤيا ١: ٥-٦`
- w46 quote ref fixed from `إشعاعية ٥٣: ٤` → `بطرس الأولى ٢: ٢١`
- w48 title fixed from earlier draft to `الكلّ هو المسيح`
- w52 title fixed and closing paragraph moved
- w32.json para[4] Latin "restright" substring removed, replaced with Arabic
- All week titles ASCII-Latin-free validated

## 8. Known issues / cleanup candidates
- Article pages `article-001.html`–`article-147.html` etc. are leftover from docx pipeline; not needed for this standalone page
- `.firebaserc`, `firebase.json`, `css/style.css` modifications tracked but not yet pushed

## 9. Definition of done
- [x] `docs/mauna-ltariq-aliman.html` exists with 53 sections (intro + w1–w52)
- [x] 52/52 weekly JSON files validated against Van Dyck Arabic Bible (0 mismatches)
- [x] No ASCII Latin letters in Arabic content fields
- [x] Page design preserved (sticky sidebar TOC, dark mode, font/progress controls)
- [x] Linked from `docs/index.html` home page card
- [x] `PROJECT_NOTES.md` updated
- [x] Ready for `firebase deploy`