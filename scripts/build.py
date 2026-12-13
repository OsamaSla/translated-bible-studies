#!/usr/bin/env python3
"""Build the static site from the .docx sources into docs/.

Article pages are rendered straight from the Word XML so that:
  * hyperlinks inside the document (e.g. the German original under the title)
    survive as real links,
  * Word section/page breaks become visible chapter breaks,
  * footnotes/endnotes become numbered notes linked to their reference.
"""
import re
import zipfile
from html import escape
from pathlib import Path

from lxml import etree

SOURCE_DIR = Path(r"D:\Kommentare into arabic Uebersetzung")
OUTPUT_DIR = Path(__file__).parent.parent / "docs"

HERO_IMG = "https://images.unsplash.com/photo-1507842217343-583bb7270b66?w=1200&q=80"
ASSET_V = "14"

# Hand-made pages that live in docs/ but are not built from a .docx.
# They are listed on their author's page so a rebuild never hides them.
# (file name in docs/, link label, author folder they belong to)
SPECIAL_PAGES = [
    ("mauna-ltariq-aliman.html", "معونة لطريق الإيمان — ٥٢ أسبوعًا", "John Nelson Darby"),
]

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

# Shared header: site name + full navigation, identical to the start page
HEADER = """
<header style="background:#fffdf5;border-bottom:1px solid #e0d8c0;">
  <div class="header-bar" style="display:flex;align-items:center;justify-content:space-between;gap:1rem;padding:1.1rem 2rem;position:relative;">
    <div class="site-title-wrap" style="line-height:1.3;">
      <a href="index.html" style="font-size:1.35rem;font-weight:900;color:#5c4028;text-decoration:none;letter-spacing:0.5px;display:block;">دراسات الكتاب المقدس <span style="font-size:0.9rem;color:#8b6f47;">المترجمة</span></a>
    </div>
    <button class="hamburger" id="hamburger" type="button" aria-label="القائمة" aria-expanded="false">☰</button>
    <nav id="main-nav" style="display:flex;gap:1.1rem;align-items:center;flex-wrap:wrap;">
      <button class="nav-close" id="nav-close" type="button" aria-label="إغلاق">✕</button>
      <a href="index.html">مقالات جديدة</a>
      <div class="dropdown">
        <span class="dropdown-toggle" role="button" tabindex="0" aria-expanded="false">العهد القديم ▼</span>
        <div class="dropdown-content"><div class="dropdown-grid"><strong>العهد القديم</strong>
          <a href="#">التكوين</a><a href="#">الخروج</a><a href="#">اللاويين</a><a href="#">العدد</a>
          <a href="#">التثنية</a><a href="#">يشوع</a><a href="#">القضاة</a><a href="#">راعوث</a>
          <a href="#">1 صموئيل</a><a href="#">2 صموئيل</a><a href="#">1 ملوك</a><a href="#">2 ملوك</a>
          <a href="#">1 أخبارالأيام</a><a href="#">2 أخبارالأيام</a><a href="#">عزرا</a><a href="#">نحميا</a>
          <a href="#">أستير</a><a href="#">أيوب</a><a href="#">المزامير</a><a href="#">الأمثال</a>
          <a href="#">الجامعة</a><a href="#">نشيد الأنشاد</a><a href="#">إشعياء</a><a href="#">إرميا</a>
          <a href="#">مراثي إرمياء</a><a href="#">حزقيال</a><a href="#">دانيال</a><a href="#">هوشع</a>
          <a href="#">يوئيل</a><a href="#">عاموس</a><a href="#">عوبديا</a><a href="#">يونان</a>
          <a href="#">ميخا</a><a href="#">ناحوم</a><a href="#">حبقوق</a><a href="#">صفنيا</a>
          <a href="#">حجي</a><a href="#">زكريا</a><a href="#">ملاخي</a>
        </div></div>
      </div>
      <div class="dropdown">
        <span class="dropdown-toggle" role="button" tabindex="0" aria-expanded="false">العهد الجديد ▼</span>
        <div class="dropdown-content"><div class="dropdown-grid"><strong>العهد الجديد</strong>
          <a href="#">متى</a><a href="#">مرقس</a><a href="#">لوقا</a><a href="#">يوحنا</a>
          <a href="#">أعمال الرسل</a><a href="#">رومية</a><a href="#">1 كورنثوس</a><a href="#">2 كورنثوس</a>
          <a href="#">غلاطية</a><a href="#">أفسس</a><a href="#">فيلبي</a><a href="#">كولوسي</a>
          <a href="#">1 تسالونيكي</a><a href="#">2 تسالونيكي</a><a href="#">1 تيموثاوس</a><a href="#">2 تيموثاوس</a>
          <a href="#">تيطس</a><a href="#">فليمون</a><a href="#">عبرانيين</a><a href="#">يعقوب</a>
          <a href="#">1 بطرس</a><a href="#">2 بطرس</a><a href="#">1 يوحنا</a><a href="#">2 يوحنا</a>
          <a href="#">3 يوحنا</a><a href="#">يهوذا</a><a href="#">رؤيا يوحنا</a>
        </div></div>
      </div>
      <div class="dropdown">
        <span class="dropdown-toggle" role="button" tabindex="0" aria-expanded="false">الفئات ▼</span>
        <div class="dropdown-content"><div class="dropdown-grid"><strong>الفئات</strong>
          <a href="#">شرح / دراسة</a><a href="#">نبوة</a><a href="#">اجتماع / كنيسة</a>
          <a href="#">زواج / عائلة</a><a href="#">الله / يسوع المسيح</a><a href="#">الخدمة / التلمذة</a>
          <a href="#">تشجيع وتعزية</a><a href="#">إنجيل</a><a href="#">حياة الإيمان</a>
          <a href="#">مواضيع أخرى</a>
        </div></div>
      </div>
      <a href="authors.html">المؤلفون</a>
      <a href="#">الاشتراك</a>
      <span onclick="toggleSearch()" style="cursor:pointer;font-size:1.2rem;color:#5c4028;" title="بحث">🔍</span>
    </nav>
  </div>
  <div id="search-box" class="search-box" style="display:none;position:fixed;top:3.8rem;left:2.2rem;z-index:300;background:#2a1f1a;border:2px solid #bfa065;border-radius:10px;padding:1rem;width:340px;box-shadow:0 16px 50px rgba(0,0,0,0.65);text-align:center;">
    <input type="text" id="search-input" placeholder="ابحث في الدراسات..." style="width:100%;padding:0.9rem 1.2rem;font-size:1.1rem;font-family:'Tajawal',sans-serif;background:#3d2b1e;border:1px solid #8b6f47;border-radius:8px;color:#fdf5d8;text-align:center;outline:none;">
    <div id="search-results" style="margin-top:0.6rem;font-size:0.9rem;color:#fdf5d8;text-align:center;"></div>
  </div>
</header>
"""

# Identical hero banner on every page (start page looks the same)
HERO = f"""
<div class="hero" style="position:relative;height:460px;background:url('{HERO_IMG}') center/cover no-repeat;">
  <div style="position:absolute;inset:0;background:rgba(60,35,10,0.55);"></div>
  <div style="position:absolute;top:50%;right:50%;transform:translate(60%,-55%);z-index:2;text-align:center;">
    <h1 style="font-family:'Tajawal',sans-serif;color:#f5e6b8;font-size:3.6rem;font-weight:900;text-shadow:0 6px 30px rgba(255,220,140,0.6),0 2px 6px rgba(0,0,0,0.7);letter-spacing:0.08em;margin:0;line-height:1.15;">دراسات الكتاب المترجمة</h1>
  </div>
  <a href="index.html" style="position:absolute;bottom:2rem;right:3rem;z-index:2;display:inline-block;background:#7a5228;color:#fdf5d8;padding:0.8rem 1.6rem;font-weight:900;font-size:1.1rem;border-radius:6px;text-decoration:none;box-shadow:0 4px 14px rgba(0,0,0,0.35);border:2px solid #bfa065;">أهلاً بكم!</a>
</div>
"""

FOOTER = """
<footer style="text-align:center;padding:2rem;background:#fffdf5;border-top:1px solid #e0d8c0;color:#5c4028;">
  <p>© دراسات الكتاب المقدس المترجمة</p>
</footer>
"""

SCRIPT = """
<script>
function toggleSearch(){
  var box = document.getElementById('search-box');
  var input = document.getElementById('search-input');
  if(box.style.display === 'none'){ box.style.display = 'block'; input.focus(); }
  else { box.style.display = 'none'; }
}
function closeDropdowns(){
  document.querySelectorAll('.dropdown.active').forEach(function(d){
    d.classList.remove('active');
    var label = d.querySelector('.dropdown-toggle');
    if(label) label.setAttribute('aria-expanded', 'false');
  });
}
function filterAuthorArticles(q){
  q = q.trim();
  var items = document.querySelectorAll('main section li');
  var shown = 0;
  items.forEach(function(li){
    var match = !q || li.textContent.indexOf(q) !== -1;
    li.style.display = match ? '' : 'none';
    if(match) shown++;
  });
  document.querySelectorAll('main section').forEach(function(sec){
    var any = Array.prototype.some.call(sec.querySelectorAll('li'), function(li){
      return li.style.display !== 'none';
    });
    sec.style.display = any ? '' : 'none';
  });
  var empty = document.getElementById('filter-empty');
  if(empty) empty.style.display = shown ? 'none' : 'block';
}
function closeNav(){
  document.body.classList.remove('nav-open');
  var btn = document.getElementById('hamburger');
  if(btn) btn.setAttribute('aria-expanded', 'false');
}
function toggleNav(){
  document.body.classList.toggle('nav-open');
  var btn = document.getElementById('hamburger');
  if(btn) btn.setAttribute('aria-expanded', document.body.classList.contains('nav-open') ? 'true' : 'false');
}
document.addEventListener('click', function(e){
  var hb = e.target.closest('#hamburger');
  if(hb){ toggleNav(); return; }
  if(e.target.closest('#nav-close')){ closeNav(); return; }
  if(e.target.closest('#main-nav a')){ closeNav(); }
  // close nav on outside click (mobile)
  if(document.body.classList.contains('nav-open') && !e.target.closest('#main-nav') && !e.target.closest('#hamburger')){
    closeNav();
  }
  var label = e.target.closest('.dropdown-toggle');
  if(label){
    var dropdown = label.parentElement;
    var wasOpen = dropdown.classList.contains('active');
    closeDropdowns();
    if(!wasOpen){
      dropdown.classList.add('active');
      label.setAttribute('aria-expanded', 'true');
    }
    return;
  }
  // clicking inside an open panel but not on a link keeps it open
  if(e.target.closest('.dropdown-content') && !e.target.closest('a')) return;
  closeDropdowns();

  var box = document.getElementById('search-box');
  if(box && box.style.display === 'block' && !box.contains(e.target) && !e.target.closest('span[onclick="toggleSearch()"]')){
    box.style.display = 'none';
  }
});
document.addEventListener('keydown', function(e){
  if((e.key === 'Enter' || e.key === ' ') && e.target.classList && e.target.classList.contains('dropdown-toggle')){
    e.preventDefault();
    e.target.click();
    return;
  }
  if(e.key === 'Escape'){
    closeDropdowns();
    closeNav();
    var box = document.getElementById('search-box');
    if(box) box.style.display = 'none';
  }
});

/* ---- Read aloud (article pages only) ---- */
(function(){
  var playBtn = document.getElementById('tts-play');
  if(!playBtn) return;
  var bar = document.getElementById('tts-bar');
  var pauseBtn = document.getElementById('tts-pause');
  var stopBtn = document.getElementById('tts-stop');
  var article = document.querySelector('.article-body');
  if(!article || !('speechSynthesis' in window) || typeof SpeechSynthesisUtterance === 'undefined'){
    if(bar) bar.style.display = 'none';
    return;
  }

  var chunks = [];
  var index = 0;
  var playing = false;
  var paused = false;
  var currentEl = null;
  var voice = null;
  var token = 0;

  function pickVoice(){
    var voices = window.speechSynthesis.getVoices() || [];
    var arabic = voices.filter(function(v){
      return /^ar([-_]|$)/i.test(v.lang) || /arab/i.test(v.name);
    });
    if(!arabic.length) return;
    voice = arabic.filter(function(v){ return /^ar[-_]SA/i.test(v.lang); })[0] || arabic[0];
  }
  pickVoice();
  if('onvoiceschanged' in window.speechSynthesis){
    window.speechSynthesis.onvoiceschanged = pickVoice;
  }

  function splitText(text){
    var clean = (text || '').replace(/\s+/g, ' ').trim();
    if(!clean) return [];
    var parts = clean.match(/[^.!?؟…]+[.!?؟…]*/g) || [clean];
    var out = [];
    var buf = '';
    parts.forEach(function(part){
      part = part.trim();
      if(!part) return;
      if(buf && (buf + ' ' + part).length > 220){
        out.push(buf);
        buf = part;
      } else {
        buf = buf ? buf + ' ' + part : part;
      }
    });
    if(buf) out.push(buf);
    return out;
  }

  function buildChunks(){
    chunks = [];
    article.querySelectorAll('p, h2, h3, table td').forEach(function(el){
      splitText(el.textContent).forEach(function(text){
        chunks.push({ el: el, text: text });
      });
    });
  }

  function setActive(el){
    if(currentEl === el) return;
    if(currentEl) currentEl.classList.remove('tts-active');
    currentEl = el;
    if(!el) return;
    el.classList.add('tts-active');
    var rect = el.getBoundingClientRect();
    if(rect.top < 100 || rect.bottom > window.innerHeight - 40){
      el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
  }

  function updateButtons(){
    playBtn.disabled = playing;
    pauseBtn.disabled = !playing;
    stopBtn.disabled = !playing && !paused;
    playBtn.textContent = playing ? '🔊 يُقرأ الآن' : '🔊 اقرأ المقال';
    // icon-only buttons: keep just the symbol (textContent unchanged for icons)
    pauseBtn.textContent = paused ? '▶' : '⏸';
    // stop button stays ⏹
  }

  function speakCurrent(myToken){
    if(myToken !== token || !playing) return;
    if(index >= chunks.length){ finish(); return; }
    var chunk = chunks[index];
    setActive(chunk.el);
    // Replace Western digits with Arabic-Indic so browsers don't switch to English
    var arabicText = chunk.text.replace(/[0-9]/g, function(w){ return '٠١٢٣٤٥٦٧٨٩'[parseInt(w)]; });
    var utter = new SpeechSynthesisUtterance(arabicText);
    utter.lang = 'ar-SA';
    if(voice) utter.voice = voice;
    utter.rate = 0.95;
    utter.pitch = 1;
    utter.onend = function(){
      if(myToken !== token || !playing) return;
      index++;
      setTimeout(function(){ speakCurrent(myToken); }, 60);
    };
    utter.onerror = function(ev){
      if(myToken !== token || !playing) return;
      if(ev && (ev.error === 'interrupted' || ev.error === 'canceled')) return;
      index++;
      setTimeout(function(){ speakCurrent(myToken); }, 60);
    };
    window.speechSynthesis.speak(utter);
  }

  function start(){
    token++;
    window.speechSynthesis.cancel();
    buildChunks();
    if(!chunks.length) return;
    index = 0;
    paused = false;
    playing = true;
    setActive(null);
    updateButtons();
    speakCurrent(token);
  }

  function togglePause(){
    if(!playing) return;
    if(paused){
      window.speechSynthesis.resume();
      paused = false;
    } else {
      window.speechSynthesis.pause();
      paused = true;
    }
    updateButtons();
  }

  function finish(){
    playing = false;
    paused = false;
    index = 0;
    setActive(null);
    updateButtons();
  }

  function stop(){
    token++;
    playing = false;
    paused = false;
    window.speechSynthesis.cancel();
    finish();
  }

  playBtn.addEventListener('click', start);
  pauseBtn.addEventListener('click', togglePause);
  stopBtn.addEventListener('click', stop);
  window.addEventListener('pagehide', function(){ window.speechSynthesis.cancel(); });
  updateButtons();
})();
</script>
"""


def page(title: str, body: str) -> str:
    return f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta http-equiv="Cache-Control" content="no-cache, no-store, must-revalidate">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Expires" content="0">
<title>{escape(title)}</title>
<link rel="stylesheet" href="css/style.css?v={ASSET_V}">
<link rel="stylesheet" href="css/ruler.css?v={ASSET_V}">
<link href="https://fonts.googleapis.com/css2?family=Tajawal:wght@400;700;900&display=swap" rel="stylesheet">
<script>{{(function(){{try{{var t=localStorage.getItem('theme');if(t!=='dark'&&t!=='light'){{t=window.matchMedia&&window.matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light';}}document.documentElement.setAttribute('data-theme',t);}}catch(e){{}}}})();}}</script>
</head>
<body class="inner-page">
{HEADER}
{HERO}
<main>
{body}
</main>
{FOOTER}
{SCRIPT}
<script src="js/ruler.js?v={ASSET_V}"></script>
</body></html>"""


# --------------------------------------------------------------------------- #
# Word (.docx) rendering
# --------------------------------------------------------------------------- #

HYPERLINK_RE = re.compile(r'HYPERLINK\s+"([^"]+)"', re.IGNORECASE)


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _xml(archive: zipfile.ZipFile, name: str):
    try:
        return etree.fromstring(archive.read(name))
    except KeyError:
        return None


def _rels(archive: zipfile.ZipFile, part: str) -> dict:
    root = _xml(archive, f"word/_rels/{part}.rels")
    out = {}
    if root is not None:
        for rel in root:
            target = rel.get("Target")
            if target and rel.get("TargetMode") == "External":
                out[rel.get("Id")] = target
    return out


class DocxRenderer:
    """Turn one .docx file into article HTML."""

    def __init__(self, path: Path):
        self.path = path
        with zipfile.ZipFile(path) as archive:
            self.body = _xml(archive, "word/document.xml")
            self.rels = _rels(archive, "document.xml")
            foot_root = _xml(archive, "word/footnotes.xml")
            end_root = _xml(archive, "word/endnotes.xml")
            self.foot_rels = _rels(archive, "footnotes.xml")
            self.end_rels = _rels(archive, "endnotes.xml")

        self.notes = {}
        for root, kind, rels in (
            (foot_root, "footnote", self.foot_rels),
            (end_root, "endnote", self.end_rels),
        ):
            if root is None:
                continue
            for el in root:
                if _local(el.tag) != kind:
                    continue
                if el.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
                    continue
                nid = el.get(W + "id")
                if nid is not None:
                    self.notes[(kind, nid)] = (el, rels)

        self.numbered = {}     # (kind, id) -> note number
        self.note_text = {}    # note number -> html
        self.occurrence = {}   # note number -> how many refs seen
        self.has_section_breaks = bool(self.body is not None and self.body.findall(
            f".//{W}p/{W}pPr/{W}sectPr"))
        self.state = {"page_break": False, "use_last_rendered": False}
        self.in_note = False

    # -- inline ------------------------------------------------------------ #

    def _note_ref(self, kind: str, nid: str) -> str:
        key = (kind, nid)
        if key not in self.notes:
            return ""
        if key not in self.numbered:
            number = len(self.numbered) + 1
            self.numbered[key] = number
            el, rels = self.notes[key]
            text = self._note_html(el, rels)
            self.note_text[number] = text
        number = self.numbered[key]
        self.occurrence[number] = self.occurrence.get(number, 0) + 1
        ref_id = f"fnref-{number}-{self.occurrence[number]}"
        return (f'<sup class="fn-ref" id="{ref_id}">'
                f'<a href="#fn-{number}">{number}</a></sup>')

    def _note_html(self, el, rels) -> str:
        parts = []
        self.in_note = True
        try:
            for para in el.iter(W + "p"):
                html = self._container_html(para, rels, None)
                if html.strip():
                    parts.append(html.strip())
        finally:
            self.in_note = False
        return " ".join(parts)

    def _wrap(self, text: str, url, run_format: dict, ctx) -> str:
        if not text:
            return ""
        out = escape(text)
        if run_format.get("sup"):
            out = f"<sup>{out}</sup>"
        if run_format.get("sub"):
            out = f"<sub>{out}</sub>"
        if run_format.get("underline"):
            out = f"<u>{out}</u>"
        if run_format.get("italic"):
            out = f"<em>{out}</em>"
        if run_format.get("bold"):
            out = f"<strong>{out}</strong>"
        if url:
            out = (f'<a href="{escape(url, quote=True)}" target="_blank" '
                   f'rel="noopener noreferrer">{out}</a>')
        return out

    def _run_html(self, run, rels, ctx, url, fields) -> str:
        rpr = run.find(W + "rPr")
        fmt = {}
        if rpr is not None:
            bold_el = rpr.find(W + "b")
            fmt["bold"] = bold_el is not None and bold_el.get(W + "val") not in ("0", "false")
            fmt["italic"] = rpr.find(W + "i") is not None
            fmt["underline"] = (rpr.find(W + "u") is not None
                                and rpr.find(W + "u").get(W + "val") != "none")
            vert = rpr.find(W + "vertAlign")
            if vert is not None:
                val = vert.get(W + "val")
                fmt["sup"] = val == "superscript"
                fmt["sub"] = val == "subscript"
            if self.in_note:
                # Word marks whole footnotes bold in these files; keep notes readable
                fmt["bold"] = False

        out = []
        for child in run:
            tag = _local(child.tag)
            if tag == "fldChar":
                kind = child.get(W + "fldCharType")
                if kind == "begin":
                    fields.append({"instr": "", "url": None, "result": False})
                elif kind == "separate" and fields:
                    match = HYPERLINK_RE.search(fields[-1]["instr"])
                    fields[-1]["url"] = match.group(1) if match else None
                    fields[-1]["result"] = True
                elif kind == "end" and fields:
                    fields.pop()
            elif tag == "instrText":
                if fields:
                    fields[-1]["instr"] += child.text or ""
            elif tag == "t":
                active = url
                if fields and fields[-1]["result"] and fields[-1]["url"]:
                    active = fields[-1]["url"]
                out.append(self._wrap(child.text or "", active, fmt, ctx))
            elif tag == "tab":
                out.append(self._wrap(" ", url, fmt, ctx))
            elif tag == "br":
                if child.get(W + "type") == "page":
                    self.state["page_break"] = True
                else:
                    out.append("<br>")
            elif tag == "lastRenderedPageBreak":
                if self.state["use_last_rendered"]:
                    self.state["page_break"] = True
            elif tag in ("footnoteReference", "endnoteReference"):
                kind = "footnote" if tag.startswith("footnote") else "endnote"
                out.append(self._note_ref(kind, child.get(W + "id")))
            elif tag == "noBreakHyphen":
                out.append("-")
            elif tag == "softHyphen":
                pass
            elif tag == "sym":
                try:
                    out.append(chr(int(child.get(W + "char"), 16)))
                except (TypeError, ValueError):
                    pass
        return "".join(out)

    def _container_html(self, container, rels, ctx, url=None) -> str:
        out = []
        fields = []
        for child in container:
            tag = _local(child.tag)
            if tag == "r":
                out.append(self._run_html(child, rels, ctx, url, fields))
            elif tag == "hyperlink":
                rid = child.get(R + "id")
                href = (rels.get(rid) if rid else None) or url
                out.append(self._container_html(child, rels, ctx, href))
            elif tag == "fldSimple":
                match = HYPERLINK_RE.search(child.get(W + "instr") or "")
                href = match.group(1) if match else url
                out.append(self._container_html(child, rels, ctx, href))
            elif tag == "sdt":
                content = child.find(W + "sdtContent")
                if content is not None:
                    out.append(self._container_html(content, rels, ctx, url))
            elif tag in ("ins", "smartTag"):
                out.append(self._container_html(child, rels, ctx, url))
        return "".join(out)

    # -- blocks ------------------------------------------------------------ #

    def _paragraph(self, para) -> dict:
        self.state["page_break"] = False
        html = self._container_html(para, self.rels, None)

        ppr = para.find(W + "pPr")
        style = None
        centered = False
        numbered = False
        break_before = False
        break_after = False
        if ppr is not None:
            style_el = ppr.find(W + "pStyle")
            style = style_el.get(W + "val") if style_el is not None else None
            jc = ppr.find(W + "jc")
            centered = jc is not None and jc.get(W + "val") == "center"
            numbered = ppr.find(W + "numPr") is not None
            break_before = ppr.find(W + "pageBreakBefore") is not None
            break_after = ppr.find(W + "sectPr") is not None

        if self.state["page_break"]:
            break_after = True

        text = "".join(t.text or "" for t in para.iter(W + "t")).strip()
        return {
            "html": html.strip(),
            "text": text,
            "style": style,
            "centered": centered,
            "numbered": numbered,
            "break_before": break_before,
            "break_after": break_after,
        }

    def _table(self, table) -> dict:
        rows = []
        for tr in table.findall(W + "tr"):
            cells = []
            for tc in tr.findall(W + "tc"):
                inner = "".join(
                    self._container_html(p, self.rels, None) for p in tc.findall(W + "p")
                ).strip()
                cells.append(f"<td>{inner}</td>")
            if cells:
                rows.append("<tr>" + "".join(cells) + "</tr>")
        if not rows:
            return {"html": "", "text": "", "style": None, "centered": False,
                    "numbered": False, "break_before": False, "break_after": False}
        return {
            "html": '<table class="article-table">' + "".join(rows) + "</table>",
            "text": "",
            "style": "__table__",
            "centered": False,
            "numbered": False,
            "break_before": False,
            "break_after": False,
        }

    # -- article ----------------------------------------------------------- #

    def _first_url(self, para) -> str:
        for link in para.iter(W + "hyperlink"):
            rid = link.get(R + "id")
            if rid and rid in self.rels:
                return self.rels[rid]
        for instr in para.iter(W + "instrText"):
            match = HYPERLINK_RE.search(instr.text or "")
            if match:
                return match.group(1)
        return ""

    def render(self) -> dict:
        body = self.body.find(W + "body")
        blocks = []
        for child in body:
            tag = _local(child.tag)
            if tag == "p":
                blocks.append(self._paragraph(child))
            elif tag == "tbl":
                blocks.append(self._table(child))

        blocks = [b for b in blocks if b["html"]]

        title = self.path.stem
        title_url = ""
        skip_first = False
        if blocks and blocks[0]["text"] and len(blocks[0]["text"]) <= 200:
            title = blocks[0]["text"]
            title_url = self._first_url_of_first_paragraph()
            skip_first = True
        if skip_first:
            blocks = blocks[1:]

        html_parts = []
        pending_break = False
        chapter_started = False
        for block in blocks:
            if block["break_before"]:
                pending_break = True
            is_chapter_title = False
            if pending_break:
                if html_parts:
                    html_parts.append('<div class="chapter-break"><span>❖</span></div>')
                pending_break = False
                chapter_started = True
                is_chapter_title = len(block["text"]) <= 120

            if block["style"] == "__table__":
                html_parts.append(block["html"])
            elif block["style"] in ("Heading1", "Heading2") and len(block["text"]) <= 200:
                html_parts.append(f'<h2 class="chapter-title">{block["html"]}</h2>')
            elif is_chapter_title:
                html_parts.append(f'<h2 class="chapter-title">{block["html"]}</h2>')
            else:
                classes = ["article-p"]
                if block["centered"]:
                    classes.append("centered")
                if block["numbered"]:
                    classes.append("list-item")
                html_parts.append(f'<p class="{" ".join(classes)}">{block["html"]}</p>')

            if block["break_after"]:
                pending_break = True

        notes_html = self._notes_section()

        return {
            "title": title,
            "title_url": title_url,
            "body_html": "".join(html_parts),
            "notes_html": notes_html,
            "note_count": len(self.numbered),
            "chapter_count": sum(1 for part in html_parts if part.startswith('<h2 class="chapter-title"')),
        }

    def _first_url_of_first_paragraph(self) -> str:
        body = self.body.find(W + "body")
        for child in body:
            if _local(child.tag) != "p":
                continue
            text = "".join(t.text or "" for t in child.iter(W + "t")).strip()
            if text:
                return self._first_url(child)
        return ""

    def _notes_section(self) -> str:
        if not self.note_text:
            return ""
        items = []
        for number in sorted(self.note_text):
            back_links = "".join(
                f' <a class="fn-back" href="#fnref-{number}-{i}">↩</a>'
                for i in range(1, self.occurrence.get(number, 1) + 1)
            )
            items.append(f'<li id="fn-{number}">{self.note_text[number]}{back_links}</li>')
        return (f'<section class="footnotes"><h3>الحواشي</h3><ol>{"".join(items)}</ol></section>')


def article_body(path: Path) -> dict:
    try:
        return DocxRenderer(path).render()
    except Exception as exc:  # noqa: BLE001 - a broken file must not stop the build
        print(f"  ! could not render {path.name}: {exc}")
        return {"title": path.stem, "title_url": "", "body_html":
                '<p class="article-p centered">تعذّر قراءة محتوى هذا الملف.</p>',
                "notes_html": "", "note_count": 0, "chapter_count": 0}


def walk_docx(folder: Path):
    """Yield (relative folder parts, docx path) for every .docx below folder."""
    for path in sorted(folder.rglob("*.docx"), key=lambda p: p.as_posix()):
        if path.is_file():
            yield path.relative_to(folder).parts[:-1], path


def build():
    OUTPUT_DIR.mkdir(exist_ok=True)
    if not SOURCE_DIR.exists():
        print(f"Source folder not found: {SOURCE_DIR}")
        return

    # Remove pages from previous builds so stale links never survive a deploy
    for pattern in ("article-*.html", "author-*.html", "author_*.html"):
        for old in OUTPUT_DIR.glob(pattern):
            old.unlink()

    authors = sorted(
        (p for p in SOURCE_DIR.iterdir()
         if p.is_dir() and p.name not in ("Hidden", "docs") and any(p.glob("*.docx"))),
        key=lambda p: p.name,
    )

    article_no = 0
    author_no = 0
    author_counts = {}
    author_pages = {}
    total_notes = 0
    total_chapters = 0

    def new_article_page(docx_path: Path, status: str) -> str:
        nonlocal article_no, total_notes, total_chapters
        article_no += 1
        fname = f"article-{article_no:03d}.html"
        data = article_body(docx_path)
        total_notes += data["note_count"]
        total_chapters += data["chapter_count"]

        if data["title_url"]:
            title_html = (f'<a href="{escape(data["title_url"], quote=True)}" '
                          f'target="_blank" rel="noopener noreferrer">{escape(data["title"])}</a>')
        else:
            title_html = escape(data["title"])

        body = f"""
<div class="article-head">
  <span class="article-badge">مقال</span>
  <h1 class="article-title">{title_html}</h1>
  <p class="article-status">{status}</p>
  <div class="tts-bar" id="tts-bar">
    <button type="button" class="tts-btn tts-btn-main" id="tts-play">🔊 اقرأ المقال</button>
    <button type="button" class="tts-btn tts-btn-icon" id="tts-pause" disabled aria-label="إيقاف مؤقت">⏸</button>
    <button type="button" class="tts-btn tts-btn-icon" id="tts-stop" disabled aria-label="إيقاف">⏹</button>
  </div>
</div>
<article class="article-body">
{data["body_html"]}
</article>
{data["notes_html"]}"""
        (OUTPUT_DIR / fname).write_text(page(data["title"], body), encoding="utf-8")
        return fname

    for author in authors:
        author_no += 1
        author_fname = f"author-{author_no:03d}.html"
        author_pages[author.name] = author_fname

        root_docx = sorted(author.glob("*.docx"), key=lambda d: d.name)
        complete_dir = author / "تم"
        complete_docx = (sorted(complete_dir.glob("*.docx"), key=lambda d: d.name)
                         if complete_dir.is_dir() else [])
        series_dirs = sorted(
            (p for p in author.iterdir()
             if p.is_dir() and p.name not in ("Hidden", "docs", "تم")
             and (p / "سينوبسيس").is_dir()),
            key=lambda p: p.name,
        )

        sections = []
        count = 0

        def add_list(title: str, files, status: str):
            nonlocal count
            if not files:
                return
            sections.append(f"<section><h3>{title}</h3><ul>")
            for f in files:
                count += 1
                sections.append(
                    f'<li><a href="{new_article_page(f, status)}">{escape(f.stem)}</a></li>'
                )
            sections.append("</ul></section>")

        add_list("⏳ لم يكتمل", root_docx, "⏳ لم يكتمل")
        add_list("✓ تم الترجمة", complete_docx, "✓ تم الترجمة")

        for sdir in series_dirs:
            groups = {}
            for parts, path in walk_docx(sdir / "سينوبسيس"):
                is_done = any(part.strip().startswith("تم") for part in parts)
                group = tuple(part for part in parts if not part.strip().startswith("تم"))
                groups.setdefault((group, is_done), []).append(path)

            if not groups:
                continue

            sections.append(f'<section><h3>📚 {escape(sdir.name)}</h3>')
            for (group, is_done), files in sorted(groups.items(), key=lambda kv: (kv[0][0], kv[0][1])):
                label = " › ".join(group) if group else "سلسلة"
                mark = "✓" if is_done else "⏳"
                sections.append(f"<h4>{mark} {escape(label)}</h4><ul>")
                for f in files:
                    count += 1
                    status = f"📚 {sdir.name}" + (" ✓" if is_done else " ⏳")
                    sections.append(
                        f'<li><a href="{new_article_page(f, status)}">{escape(f.stem)}</a></li>'
                    )
                sections.append("</ul>")
            sections.append("</section>")

        author_counts[author.name] = count
        special = [
            entry for entry in SPECIAL_PAGES
            if entry[2] == author.name and (OUTPUT_DIR / entry[0]).exists()
        ]
        if special:
            sections.append("<section><h3>📖 دراسات معدّة يدويًا</h3><ul>")
            for fname, label, _author in special:
                sections.append(f'<li><a href="{fname}">{escape(label)}</a></li>')
            sections.append("</ul></section>")
        body = f"""
<h1 style="text-align:center;color:#5c4028;margin-bottom:0.4rem;">{escape(author.name)}</h1>
<p style="text-align:center;color:#8b6f47;font-weight:700;margin-bottom:1.4rem;">{count} مقالة</p>
<div style="max-width:700px;margin:0 auto 1.6rem;">
  <input type="text" placeholder="ابحث في مقالات هذا المؤلف..." oninput="filterAuthorArticles(this.value)"
    style="width:100%;padding:0.8rem 1rem;font-family:'Tajawal',sans-serif;font-size:1rem;border:2px solid #bfa065;border-radius:8px;background:#fffefb;color:#2a1f1a;text-align:center;outline:none;">
</div>
<p id="filter-empty" style="display:none;text-align:center;color:#8b6f47;font-weight:700;">لا توجد نتائج مطابقة</p>
{"".join(sections)}"""
        (OUTPUT_DIR / author_fname).write_text(page(author.name, body), encoding="utf-8")
        print(f"Built author page: {author.name} ({count} articles) -> {author_fname}")

    rows = "".join(
        f'<li style="margin-bottom:0.6rem;"><a href="{author_pages[a.name]}">{escape(a.name)}</a> '
        f'<span style="color:#8b6f47;font-weight:700;">({author_counts.get(a.name, 0)} مقالات)</span></li>\n'
        for a in authors
    )
    authors_body = (f'<h1 style="text-align:center;color:#5c4028;">المؤلفون</h1>'
                    f'<ul style="font-size:1.2rem;line-height:2;max-width:700px;margin:0 auto;">{rows}</ul>')
    (OUTPUT_DIR / "authors.html").write_text(page("المؤلفون", authors_body), encoding="utf-8")
    print(f"Created authors page with {len(authors)} authors, {article_no} articles, "
          f"{total_chapters} chapter breaks, {total_notes} footnotes.")
    print("Build complete.")


if __name__ == "__main__":
    build()
