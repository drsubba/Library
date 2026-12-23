#!/usr/bin/env python3
"""
नवराज सुब्बाको लाइब्रेरी — स्वचालित निर्माण (build)

books/<विधा>/ भित्रका फाइलहरू हेरेर:
  • Word (.docx), ODT (.odt) वा Markdown (.md) बाट EPUB बनाउँछ
  • हरेक EPUB बाट PDF बनाउँछ (आफ्नै PDF राखिएको छ भने त्यही राख्छ)
  • आवरण नभए आवरण बनाउँछ
  • मुख्य पृष्ठ, हरेक पुस्तकको विवरण पृष्ठ, README र sitemap बनाउँछ

पहिले बनाइसकेका फाइल परिवर्तन नभएसम्म फेरि बनाइँदैन (.build/manifest.json)।
पुराना लिङ्क (reader.html?book=<विधा>/<नाम>.epub र books/<विधा>/<नाम>.epub) जस्ताको तस्तै रहन्छन्।
"""
import hashlib
import html
import io
import json
import os
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from datetime import date
from pathlib import Path
from urllib.parse import quote, urlparse

import yaml
from jinja2 import Environment, FileSystemLoader, select_autoescape
from lxml import etree
from markupsafe import Markup, escape
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
BOOKS = ROOT / "books"
PAGES = ROOT / "book"
ASSETS = ROOT / "assets"
FONTS = ASSETS / "fonts"
TEMPLATES = Path(__file__).resolve().parent / "templates"
MANIFEST = ROOT / ".build" / "manifest.json"

BUILD_VERSION = "4"           # यो बदले सबै EPUB/PDF/आवरण फेरि बन्छन्
SLUG_RE = re.compile(r"^[A-Za-z0-9._-]+$")       # reader.html ले स्वीकार्ने नाम
CAT_RE = re.compile(r"^[a-z-]+$")
SRC_EXT = (".docx", ".odt", ".md")
IMG_EXT = (".jpg", ".jpeg", ".png", ".webp")

NE_DIGITS = str.maketrans("0123456789", "०१२३४५६७८९")
EN_DIGITS = str.maketrans("०१२३४५६७८९", "0123456789")

# विवरण फाइलका नेपाली/अङ्ग्रेजी शब्द → भित्री नाम
KEYS = {
    "शीर्षक": "title", "title": "title",
    "उपशीर्षक": "subtitle", "subtitle": "subtitle",
    "अङ्ग्रेजी_शीर्षक": "title_en", "अंग्रेजी_शीर्षक": "title_en", "title_en": "title_en",
    "लेखक": "author", "author": "author",
    "वर्ष": "year", "प्रकाशन_वर्ष": "year", "year": "year",
    "प्रकाशक": "publisher", "publisher": "publisher",
    "संस्करण": "edition", "edition": "edition",
    "isbn": "isbn", "आईएसबीएन": "isbn",
    "doi": "doi", "डीओआई": "doi",
    "भाषा": "language", "language": "language",
    "मुख्य_शब्द": "keywords", "keywords": "keywords",
    "परिचय": "about", "about": "about",
    "क्रम": "order", "order": "order",
    "लाइसेन्स": "license", "license": "license",
    "आवरण": "cover", "cover": "cover",
    "pdf": "pdf",
    "ड्राफ्ट": "draft", "draft": "draft",
    # PDF पृष्ठ नम्बर: अग्रभाग (i, ii…) मा पर्ने शीर्षकहरू, र मूलपाठ (१ बाट) सुरु हुने शीर्षक
    "अग्रभाग": "prelim", "prelim": "prelim",
    "मूलपाठ_सुरु": "main_start", "main_start": "main_start",
}
YES = {"हो", "छ", "हुन्छ", "yes", "true", "1", "on"}
NO = {"होइन", "छैन", "हुँदैन", "no", "false", "0", "off"}
LANG_CODES = {"नेपाली": "ne", "nepali": "ne", "अङ्ग्रेजी": "en", "अंग्रेजी": "en", "english": "en",
              "लिम्बू": "lif", "limbu": "lif", "हिन्दी": "hi", "hindi": "hi"}
LANG_EN = {"ne": "Nepali", "en": "English", "lif": "Limbu", "hi": "Hindi"}

errors, notes = [], []


# ---------------------------------------------------------------- सहायक
def nfc(s):
    return unicodedata.normalize("NFC", s) if isinstance(s, str) else s


def sha(*parts):
    h = hashlib.sha256()
    for p in parts:
        if isinstance(p, Path):
            h.update(p.read_bytes() if p.exists() else b"<missing>")
        else:
            h.update(str(p).encode())
        h.update(b"\0")
    return h.hexdigest()[:20]


def ne(n):
    return str(n).translate(NE_DIGITS)


def human_size(n):
    if n >= 1024 * 1024:
        return f"{n / 1024 / 1024:.1f} MB"
    return f"{max(1, round(n / 1024))} KB"


def as_bool(v, default):
    if v is None:
        return default
    s = nfc(str(v)).strip().lower()
    if s in YES:
        return True
    if s in NO:
        return False
    return default


def clean(v):
    if v is None:
        return ""
    if isinstance(v, (list, tuple)):
        return ", ".join(clean(x) for x in v if clean(x))
    return nfc(str(v)).strip()


def run(cmd, **kw):
    r = subprocess.run([str(c) for c in cmd], capture_output=True, text=True, **kw)
    if r.returncode != 0:
        raise RuntimeError((r.stderr or r.stdout).strip()[-1500:])
    return r


def load_yaml(path):
    data = yaml.safe_load(path.read_text(encoding="utf-8-sig")) or {}
    if not isinstance(data, dict):
        raise ValueError("विवरण फाइल 'नाम: मान' ढाँचामा हुनुपर्छ")
    out = {}
    for k, v in data.items():
        key = KEYS.get(nfc(str(k)).strip().lower())
        if key:
            out[key] = v
        else:
            notes.append(f"{path.relative_to(ROOT)}: '{k}' चिनिएन, बेवास्ता गरियो")
    return out


def find_chrome():
    for name in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "chrome"):
        p = shutil.which(name)
        if p:
            return p
    return None


CHROME = find_chrome()


def screenshot(html_text, w, h, out_jpg):
    """HTML लाई Chrome ले चित्रमा बदल्ने (आवरण / सेयर चित्र)।"""
    if not CHROME:
        return False
    with tempfile.TemporaryDirectory() as td:
        page = Path(td) / "p.html"
        page.write_text(html_text, encoding="utf-8")
        png = Path(td) / "p.png"
        cmd = [CHROME, "--headless=new", "--no-sandbox", "--disable-gpu", "--hide-scrollbars",
               "--allow-file-access-from-files", "--force-device-scale-factor=1",
               f"--window-size={w},{h}", "--virtual-time-budget=4000",
               f"--user-data-dir={td}/prof", f"--screenshot={png}", page.as_uri()]
        try:
            subprocess.run(cmd, capture_output=True, timeout=90)
        except subprocess.TimeoutExpired:
            return False
        if not png.exists():
            return False
        im = Image.open(png).convert("RGB")
        if im.size != (w, h):
            im = im.crop((0, 0, w, h))
        out_jpg.parent.mkdir(parents=True, exist_ok=True)
        im.save(out_jpg, "JPEG", quality=86, optimize=True, progressive=True)
    return True


def title_px(title, big, small, limit):
    n = len(title)
    if n <= limit:
        return big
    return max(small, int(big * (limit / n) ** 0.5))


# ---------------------------------------------------------------- EPUB पढ्ने
OPF = "{http://www.idpf.org/2007/opf}"
DC = "{http://purl.org/dc/elements/1.1/}"
OPS = "{http://www.idpf.org/2007/ops}"
NCX = "{http://www.daisy.org/z3986/2005/ncx/}"
XH = "{http://www.w3.org/1999/xhtml}"


def parse_xml(data):
    try:
        return etree.fromstring(data, etree.XMLParser(recover=True, resolve_entities=False, no_network=True))
    except Exception:
        return etree.fromstring(data, etree.HTMLParser())


def text_of(el):
    return re.sub(r"\s+", " ", "".join(el.itertext())).strip() if el is not None else ""


def epub_info(path):
    info = {"toc": [], "cover": None}
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        cont = parse_xml(z.read("META-INF/container.xml"))
        rf = cont.find(".//{urn:oasis:names:tc:opendocument:xmlns:container}rootfile")
        opf_path = rf.get("full-path")
        opf_dir = posixpath.dirname(opf_path)
        opf = parse_xml(z.read(opf_path))
        md = opf.find(OPF + "metadata")

        def dc(tag):
            return [text_of(e) for e in md.findall(DC + tag) if text_of(e)] if md is not None else []

        info.update(title=(dc("title") or [""])[0], author=", ".join(dc("creator")),
                    description=re.sub(r"<[^>]+>", "", html.unescape((dc("description") or [""])[0])),
                    publisher=(dc("publisher") or [""])[0], date=(dc("date") or [""])[0],
                    language=(dc("language") or [""])[0])
        manifest = {}
        for it in opf.find(OPF + "manifest"):
            if it.get("id"):
                manifest[it.get("id")] = it

        def full(base_dir, href):
            return posixpath.normpath(posixpath.join(base_dir, href.split("#")[0]))

        # आवरण खोज्ने
        cover = None
        for it in manifest.values():
            if "cover-image" in (it.get("properties") or "").split():
                cover = full(opf_dir, it.get("href"))
        if not cover and md is not None:
            for m in md.findall(OPF + "meta"):
                if m.get("name") == "cover" and m.get("content") in manifest:
                    it = manifest[m.get("content")]
                    if (it.get("media-type") or "").startswith("image/"):
                        cover = full(opf_dir, it.get("href"))
        if not cover:
            cands = []
            guide = opf.find(OPF + "guide")
            if guide is not None:
                cands += [r.get("href") for r in guide if r.get("type") == "cover" and r.get("href")]
            cands += [it.get("href") for it in manifest.values()
                      if "cover" in (it.get("href") or "").lower() and "html" in (it.get("media-type") or "")]
            for href in cands:
                p = full(opf_dir, href)
                if p in names:
                    doc = parse_xml(z.read(p))
                    for el in doc.iter():
                        tag = el.tag if isinstance(el.tag, str) else ""
                        if tag.endswith("img") or tag.endswith("image"):
                            src = el.get("src") or el.get("{http://www.w3.org/1999/xlink}href") or el.get("href")
                            if src:
                                cover = full(posixpath.dirname(p), src)
                                break
                if cover:
                    break
        if cover and cover in names:
            info["cover"] = z.read(cover)
            info["cover_name"] = posixpath.basename(cover)

        # विषयसूची
        def rel(nav_dir, href):
            frag = ("#" + href.split("#", 1)[1]) if "#" in href else ""
            p = full(nav_dir, href)
            return (posixpath.relpath(p, opf_dir) if opf_dir else p) + frag

        nav_item = next((it for it in manifest.values() if "nav" in (it.get("properties") or "").split()), None)
        toc = []
        if nav_item is not None and full(opf_dir, nav_item.get("href")) in names:
            npath = full(opf_dir, nav_item.get("href"))
            doc = parse_xml(z.read(npath))
            navs = [n for n in doc.iter() if isinstance(n.tag, str) and n.tag.split("}")[-1] == "nav"]
            nav = next((n for n in navs if n.get(OPS + "type") == "toc"), navs[0] if navs else None)

            def walk(ol, depth):
                for li in ol:
                    if not isinstance(li.tag, str) or li.tag.split("}")[-1] != "li":
                        continue
                    a = next((c for c in li if isinstance(c.tag, str) and c.tag.split("}")[-1] in ("a", "span")), None)
                    label = text_of(a)
                    if a is not None and a.get("href") and label:
                        toc.append({"label": label, "href": rel(posixpath.dirname(npath), a.get("href")), "depth": min(depth, 2)})
                    sub = next((c for c in li if isinstance(c.tag, str) and c.tag.split("}")[-1] == "ol"), None)
                    if sub is not None:
                        walk(sub, depth + 1)

            if nav is not None:
                ol = next((c for c in nav.iter() if isinstance(c.tag, str) and c.tag.split("}")[-1] == "ol"), None)
                if ol is not None:
                    walk(ol, 0)
        if not toc:
            spine = opf.find(OPF + "spine")
            ncx_id = spine.get("toc") if spine is not None else None
            if ncx_id in manifest:
                npath = full(opf_dir, manifest[ncx_id].get("href"))
                if npath in names:
                    doc = parse_xml(z.read(npath))

                    def walkn(el, depth):
                        for np_ in el.findall(NCX + "navPoint"):
                            label = text_of(np_.find(NCX + "navLabel"))
                            c = np_.find(NCX + "content")
                            if label and c is not None and c.get("src"):
                                toc.append({"label": label, "href": rel(posixpath.dirname(npath), c.get("src")), "depth": min(depth, 2)})
                            walkn(np_, depth + 1)

                    nm = doc.find(NCX + "navMap")
                    if nm is not None:
                        walkn(nm, 0)
        # शीर्षक पृष्ठ / आवरण जस्ता हरफ हटाउने
        skip = {"title page", "cover", "आवरण", "शीर्षक पृष्ठ", "विषयसूची", "table of contents", "contents"}
        info["toc"] = [t for t in toc if t["label"].strip().lower() not in skip]
    return info


# ---------------------------------------------------------------- रूपान्तरण
def epub_fonts():
    return [FONTS / f for f in ("NotoSerifDevanagari-Regular.ttf", "NotoSerifDevanagari-Bold.ttf",
                                "NotoSerifLatin-Regular.ttf", "NotoSerifLatin-Bold.ttf", "NotoSerifLatin-Italic.ttf")]


def make_epub(src, out, m, cover_file):
    meta = {"lang": m["lang_tag"], "rights": m["license"]}
    if m["publisher"]:
        meta["publisher"] = m["publisher"]
    if m["about_full"]:
        meta["description"] = m["about_full"]
    if m["keywords"]:
        meta["subject"] = [k.strip() for k in m["keywords"].split(",") if k.strip()]
    if m["isbn"]:
        meta["identifier"] = [{"scheme": "ISBN", "text": m["isbn"]}]
    with tempfile.TemporaryDirectory() as td:
        mf = Path(td) / "meta.yml"
        mf.write_text(yaml.safe_dump(meta, allow_unicode=True), encoding="utf-8")
        cmd = ["pandoc", src, "-o", out, "-t", "epub3", "--metadata-file", mf,
               "-M", f"title={m['title']}", "-M", f"author={m['author']}", "-M", f"lang={m['lang_tag']}",
               "--css", ASSETS / "epub.css", "--toc", "--toc-depth=2", "--split-level=1",
               "--resource-path", f"{src.parent}{os.pathsep}.", "--epub-title-page=true"]
        if m["subtitle"]:
            cmd += ["-M", f"subtitle={m['subtitle']}"]
        if m["year"]:
            cmd += ["-M", f"date={m['year']}"]
        for f in epub_fonts():
            cmd += [f"--epub-embed-font={f}"]
        if cover_file:
            cmd += ["--epub-cover-image", cover_file]
        if src.suffix.lower() == ".md":
            cmd[1:1] = ["-f", "markdown"]
        run(cmd, cwd=src.parent)


# ---------------------------------------------------------------- पहुँचयोग्यता (DAISY Ace)
# epub:type → मिल्दो ARIA role (Ace: epub-type-has-matching-role)
EPUB_ROLES = {
    "toc": "doc-toc", "page-list": "doc-pagelist", "noteref": "doc-noteref", "footnote": "doc-footnote",
    "endnote": "doc-endnote", "footnotes": "doc-endnotes", "endnotes": "doc-endnotes", "rearnotes": "doc-endnotes",
    "chapter": "doc-chapter", "part": "doc-part", "preface": "doc-preface", "prologue": "doc-prologue",
    "epilogue": "doc-epilogue", "introduction": "doc-introduction", "conclusion": "doc-conclusion",
    "foreword": "doc-foreword", "afterword": "doc-afterword", "appendix": "doc-appendix",
    "bibliography": "doc-bibliography", "glossary": "doc-glossary", "index": "doc-index",
    "acknowledgments": "doc-acknowledgments", "dedication": "doc-dedication", "epigraph": "doc-epigraph",
    "colophon": "doc-colophon", "credits": "doc-credits", "abstract": "doc-abstract", "errata": "doc-errata",
    "biblioref": "doc-biblioref", "glossref": "doc-glossref", "backlink": "doc-backlink", "pagebreak": "doc-pagebreak",
}
A11Y_SUMMARY = {
    "ne": "यो पुस्तकमा अध्याय र उपशीर्षकका शीर्षकहरू, विषयसूची र मिलेको पठन-क्रम छन्। पाठ युनिकोडमा छ, "
          "त्यसैले अक्षरको आकार र फन्ट बदल्न सकिन्छ र स्क्रिन रिडरले पढ्न सक्छ।",
    "en": "This book has structured headings, a table of contents and a logical reading order. "
          "The text is Unicode, so it can be resized, restyled and read aloud by screen readers.",
}
A11Y_SUMMARY_IMG = {
    "ne": " चित्रहरूमा पाठ-वर्णन (alt text) छ।",
    "en": " Images have text descriptions (alt text).",
}
COVER_ALT = {"ne": "आवरण: {}", "en": "Cover: {}"}
A11Y_CONFORMS = "EPUB Accessibility 1.1 - WCAG 2.1 Level AA"
A11Y_PREFIX = "a11y: http://www.idpf.org/epub/vocab/package/a11y/#"
# Word ले alt मा चित्रको फाइल-पथ राखिदिन्छ (C:\Users\...\x.jpg) — यो वर्णन होइन
PATH_ALT = re.compile(r"^\s*([A-Za-z]:[\\/]|\\\\|/|file:)|\.(jpe?g|png|gif|bmp|tiff?|svg|webp|emf|wmf|heic)\s*$", re.I)
CAPTION_RE = re.compile(r"^\s*(figure|fig\.?|chart|graph|map|diagram|image|चित्र|तस्बिर|नक्सा|ग्राफ|रेखाचित्र)\s*[-–:.]?\s*[\d०-९]", re.I)
DEVA = re.compile(r"[\u0900-\u097F]")
LATIN = re.compile(r"[A-Za-z]")
GENERIC_IMG_NAME = re.compile(r"^(image|img|picture|pic|graphic|graphics|figure|photo|frame|object|shape|drawing|chart)?[\s_-]*\d*$", re.I)
SEEN_ABOUT = {}
INLINE_LINK_ROLES = {"doc-noteref", "doc-biblioref", "doc-glossref", "doc-backlink"}


def img_slug(t):
    """pandoc ले ODT को चित्र-शीर्षक (svg:title) लाई यस्तै slug बनाएर title मा राख्छ।"""
    return re.sub(r"[^\w]+", "-", (t or "").lower()).strip("-")


def odt_alt_texts(src):
    """ODT का चित्रमा LibreOffice मा लेखिएको Text Alternative (svg:title) र Description (svg:desc)।
    pandoc ले alt मा राख्दैन, त्यसैले यहीँबाट लिएर EPUB मा हाल्ने। फर्काउँछ: {slug: वर्णन}।"""
    out = {}
    try:
        with zipfile.ZipFile(src) as z:
            root = etree.fromstring(z.read("content.xml"), etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))
    except Exception:
        return out
    SVG = "{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}"
    DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
    for fr in root.iter(DRAW + "frame"):
        if fr.find(DRAW + "image") is None:
            continue
        title = text_of(fr.find(SVG + "title"))
        desc = text_of(fr.find(SVG + "desc"))
        if title or desc:
            out[img_slug(title or fr.get(DRAW + "name"))] = desc or title
    return out


def detect_lang(text):
    """देवनागरी र रोमन अक्षर गनेर 'ne' वा 'en' (स्पष्ट नभए None)।"""
    d, l = len(DEVA.findall(text or "")), len(LATIN.findall(text or ""))
    if d + l < 40:
        return None
    if d >= 0.6 * (d + l):
        return "ne"
    if l >= 0.8 * (d + l):
        return "en"
    return None


TOC_TITLES = {"contents", "table of contents", "विषयसूची", "विषय सूची", "विषय-सूची"}
TOC_PAGE_NO = re.compile(r"(\s+|\.{2,}\s*)([0-9]{1,4}|[ivxlcdm]{1,7}|[०-९]{1,4})\s*$", re.I)


def strip_static_toc(root):
    """Word मा हातले बनाएको विषयसूची ("Contents" र त्यसपछि लिङ्क भएका हरफ) मा
    छापिएका पृष्ठ नम्बर EPUB/PDF मा मिल्दैनन् — लिङ्क राखेर नम्बर मात्र हटाउने।"""
    ps = list(root.iter(XH + "p"))
    dirty = False

    def last_text(el):
        for c in reversed(el):
            if c.tail and c.tail.strip():
                return c, "tail"
            r = last_text(c)
            if r:
                return r
        if el.text and el.text.strip():
            return el, "text"
        return None

    for i, p in enumerate(ps):
        if re.sub(r"\s+", " ", "".join(p.itertext())).strip().lower().rstrip(":") not in TOC_TITLES or p.find(".//" + XH + "a") is not None:
            continue
        entries = []
        for q in ps[i + 1:]:
            links = q.findall(".//" + XH + "a")
            t = "".join(q.itertext()).strip()
            if len(links) != 1 or "".join(links[0].itertext()).strip() != t or \
                    re.match(r"[a-z]+:", links[0].get("href") or "", re.I):
                break
            entries.append(links[0])
        numbered = [a for a in entries if TOC_PAGE_NO.search("".join(a.itertext()))]
        if len(entries) < 3 or len(numbered) < 0.8 * len(entries):
            continue
        for a in numbered:
            r = last_text(a)
            if not r:
                continue
            el, which = r
            old = getattr(el, which)
            new = TOC_PAGE_NO.sub("", old.rstrip()) if TOC_PAGE_NO.search(old) else old
            if new != old:
                setattr(el, which, new)
                dirty = True
    return dirty


def fix_epub_a11y(path, lang_tag, alt_map=None):
    """EPUB लाई DAISY Ace जाँचमा पास हुने बनाउने। केही परिवर्तन नचाहिए फाइल छुँदैन।
    फर्काउँछ: alt-text नभएका चित्रको सङ्ख्या (लेखकलाई जानकारी दिन)।"""
    lang = lang_tag or "ne-NP"
    no_alt = 0
    changed = {}
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        data = {i.filename: z.read(i.filename) for i in infos}
    cont = parse_xml(data["META-INF/container.xml"])
    opf_path = cont.find(".//{urn:oasis:names:tc:opendocument:xmlns:container}rootfile").get("full-path")
    opf_dir = posixpath.dirname(opf_path)

    def ser(tree):
        return etree.tostring(tree, xml_declaration=True, encoding="UTF-8", doctype=tree.docinfo.doctype)

    def lname(el):
        return el.tag.split("}")[-1] if isinstance(el.tag, str) else ""

    def drop(el, keep_tail=True):
        """el हटाउने, तर पछाडिको पाठ (tail) नहराउने।"""
        parent = el.getparent()
        if keep_tail and el.tail:
            prev = el.getprevious()
            if prev is not None:
                prev.tail = (prev.tail or "") + el.tail
            else:
                parent.text = (parent.text or "") + el.tail
        parent.remove(el)

    def tidy_br(el):
        """शीर्षक/विषयसूचीभित्रको <br/> हटाउने (Word को Shift+Enter) र छेउका खाली ठाउँ काट्ने।"""
        dirty = False
        for br in [b for b in el.iter() if lname(b) == "br"]:
            br.tail = " " + (br.tail or "")
            drop(br)
            dirty = True
        if el.text and el.text != el.text.lstrip():
            el.text = el.text.lstrip()
            dirty = True
        return dirty

    xparser = etree.XMLParser(resolve_entities=False, no_network=True)
    opf_tree = etree.ElementTree(etree.fromstring(data[opf_path], xparser))
    pkg = opf_tree.getroot()
    md = pkg.find(OPF + "metadata")
    book_title = text_of(md.find(DC + "title"))
    has_media = has_toc = False
    xhtml_files = []
    for it in pkg.find(OPF + "manifest"):
        mt = it.get("media-type") or ""
        href = posixpath.normpath(posixpath.join(opf_dir, it.get("href") or ""))
        if mt.startswith(("audio/", "video/")):
            has_media = True
        if "nav" in (it.get("properties") or "").split():
            has_toc = True
        if mt == "application/xhtml+xml" and href in data:
            xhtml_files.append(href)

    trees = {}
    for f in xhtml_files:
        try:
            trees[f] = etree.ElementTree(etree.fromstring(data[f], xparser))
        except etree.XMLSyntaxError:
            continue

    # ०. भाषा: विवरणमा लेखिएको भाषा र पुस्तकको वास्तविक पाठ मेल खान्छ कि? (स्क्रिन रिडरको उच्चारण)
    body_text = " ".join("".join(t.getroot().itertext()) for f, t in trees.items()
                         if "nav" not in posixpath.basename(f))
    found = detect_lang(body_text)
    dcl = md.find(DC + "language")
    cur = (dcl.text.strip() if dcl is not None and dcl.text and dcl.text.strip() else lang)
    if found and cur.split("-")[0].lower() in ("ne", "en") and cur.split("-")[0].lower() != found:
        notes.append(f"{path.name}: भाषा '{cur}' लेखिएको थियो तर पाठ {LANG_EN[found]} मा छ — "
                     f"'{'ne-NP' if found == 'ne' else 'en'}' बनाइयो। विवरणमा 'भाषा:' लेख्नुहोस्।")
        cur = "ne-NP" if found == "ne" else "en"
    lang = cur
    short = lang.split("-")[0].lower()

    # १. XHTML
    has_images = False
    for f, tree in trees.items():
        dirty = False
        root = tree.getroot()
        XL = "{http://www.w3.org/XML/1998/namespace}lang"
        for attr in ("lang", XL):
            if root.get(attr) and root.get(attr) != lang:
                root.set(attr, lang)
                dirty = True
        is_nav = root.find(f".//{XH}nav") is not None and any(
            "toc" in (n.get(OPS + "type") or "").split() for n in root.iter(XH + "nav"))
        is_cover = "cover" in posixpath.basename(f).lower()
        for el in list(root.iter()):
            if not isinstance(el.tag, str) or el.getparent() is None and el is not root:
                continue
            tag = lname(el)

            # विषयसूचीका लिङ्कभित्र चित्र र लाइन-ब्रेक नराख्ने
            if is_nav and tag == "a":
                for im in [c for c in el.iter() if lname(c) in ("img", "svg")]:
                    drop(im)
                    dirty = True
                dirty |= tidy_br(el)

            if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
                dirty |= tidy_br(el)
                # शीर्षकभित्रको चित्र (जस्तै लेखकको फोटो) शीर्षकभन्दा अगाडि छुट्टै अनुच्छेदमा सार्ने
                imgs = [c for c in el.iter() if lname(c) == "img"]
                if imgs and "".join(el.itertext()).strip():
                    for im in imgs:
                        drop(im)
                        im.tail = None
                        p = etree.Element(XH + "p", {"class": "heading-image"})
                        p.append(im)
                        el.addprevious(p)
                    dirty = True
                if not "".join(el.itertext()).strip() \
                        and not any(lname(c) in ("img", "svg") for c in el.iter()):
                    drop(el)
                    dirty = True
                    continue

            # खाली तालिका-शीर्ष (<th></th>) लाई सामान्य कोठा (<td>) बनाउने (Ace: empty-table-header)
            if tag == "th" and not "".join(el.itertext()).strip() \
                    and not any(lname(c) in ("img", "svg") for c in el.iter()):
                el.tag = XH + "td" if el.tag.startswith(XH) else "td"
                for a in ("scope", "abbr"):
                    el.attrib.pop(a, None)
                dirty = True

            # आवरण (SVG) लाई नाम दिने
            if is_cover and tag == "svg" and not el.get("aria-label"):
                el.set("role", "img")
                el.set("aria-label", COVER_ALT.get(short, COVER_ALT["en"]).format(book_title))
                dirty = True

            if tag == "img":
                has_images = True
                alt = el.get("alt")
                if alt is not None and PATH_ALT.search(alt):
                    alt = None          # फाइल-पथ वर्णन होइन
                    el.attrib.pop("alt")
                    dirty = True
                was = alt
                tslug = img_slug(el.get("title"))
                if alt_map and tslug in alt_map:
                    if alt != alt_map[tslug]:
                        alt = alt_map[tslug]
                        el.set("alt", alt)
                        dirty = True
                    el.attrib.pop("title")       # slug बनेको title देखाउनु पर्दैन
                    dirty = True
                if alt is not None and not alt.strip() and not is_cover:
                    alt = None          # खाली alt: क्याप्सन वा चित्रको नामबाट वर्णन खोज्ने
                if alt is None:
                    # छेउको "Figure 2 ..." जस्तो क्याप्सन भए त्यही वर्णन
                    cap = ""
                    holder = el.getparent()
                    if holder is not None and lname(holder) == "p" and not text_of(holder):
                        for sib in (holder.getprevious(), holder.getnext()):
                            if sib is not None and lname(sib) == "p" and CAPTION_RE.match(text_of(sib)):
                                cap = text_of(sib)
                                break
                    if not cap:
                        nm = re.sub(r"\.[a-z0-9]{2,4}$", "", (el.get("title") or "").strip(), flags=re.I)
                        if nm and not GENERIC_IMG_NAME.match(nm) and not PATH_ALT.search(nm):
                            cap = re.sub(r"[-_]+", " ", nm).strip()
                            cap = cap[:1].upper() + cap[1:]
                    if is_cover:
                        cap = COVER_ALT.get(short, COVER_ALT["en"]).format(book_title)
                    if el.get("alt") != cap or was != cap:
                        el.set("alt", cap)
                        dirty = True
                    if not cap:
                        no_alt += 1    # सजावटी मानियो (स्क्रिन रिडरले छोड्छ)
                elif not alt.strip() and not is_cover:
                    no_alt += 1
            if tag in ("html", "body") or el.get("role"):
                continue
            types = (el.get(OPS + "type") or "").split()
            role = next((EPUB_ROLES[t] for t in types if t in EPUB_ROLES), None)
            if not role or (tag == "nav" and role not in ("doc-toc", "doc-pagelist")) \
                    or (tag == "a" and role not in INLINE_LINK_ROLES):
                continue
            el.set("role", role)
            dirty = True
        # विषयसूची: पाठ नभएका प्रविष्टि हटाउने (Ace: link-name) — भित्रका उप-प्रविष्टि माथि सार्ने
        if not is_nav:
            dirty |= strip_static_toc(root)
        if is_nav:
            for a in list(root.iter(XH + "a")):
                for sp in [c for c in a.iter(XH + "span") if not "".join(c.itertext()).strip() and len(c) == 0]:
                    drop(sp)
                    dirty = True
                dirty |= tidy_br(a)
            for li in reversed(list(root.iter(XH + "li"))):
                a = li.find(XH + "a")
                if a is None or "".join(a.itertext()).strip() or a.find(f".//{XH}img") is not None:
                    continue
                parent = li.getparent()
                pos = parent.index(li)
                sub = li.find(XH + "ol")
                for k, child in enumerate(list(sub) if sub is not None else []):
                    parent.insert(pos + k, child)
                parent.remove(li)
                if not len(parent) and parent.getparent() is not None and lname(parent) == "ol":
                    parent.getparent().remove(parent)
                dirty = True
        # शीर्षकको तह नफड्काउने (Heading 1 पछि सिधै Heading 3 → Heading 2 बनाउने) — Ace: heading-order
        if not is_nav:
            last = 0
            for h in root.iter():
                tg = lname(h)
                if len(tg) == 2 and tg[0] == "h" and tg[1] in "123456":
                    lvl = int(tg[1])
                    if last and lvl > last + 1:
                        lvl = last + 1
                        h.tag = h.tag[:-1] + str(lvl)
                        dirty = True
                    last = lvl
        # पहिलेको संस्करणले landmarks का लिङ्कमा गलत role राखेको भए हटाउने
        for a in root.iter(XH + "a"):
            if a.get("role") and a.get("role") not in INLINE_LINK_ROLES and a.get("role").startswith("doc-"):
                del a.attrib["role"]
                dirty = True
        if dirty:
            changed[f] = ser(tree)

    # २. OPF: भाषा र schema.org पहुँचयोग्यता विवरण
    opf_dirty = False
    XML_LANG = "{http://www.w3.org/XML/1998/namespace}lang"
    if dcl is None:
        dcl = etree.SubElement(md, DC + "language")
        opf_dirty = True
    if (dcl.text or "").strip() != lang:
        dcl.text = lang
        opf_dirty = True
    if pkg.get(XML_LANG) != lang:
        pkg.set(XML_LANG, lang)
        opf_dirty = True
    all_alt = has_images and not no_alt
    features = ["structuralNavigation", "readingOrder", "displayTransformability"]
    if has_toc:
        features.append("tableOfContents")
    if all_alt:
        features.append("alternativeText")
    summary = A11Y_SUMMARY.get(short, A11Y_SUMMARY["en"])
    if all_alt:
        summary += A11Y_SUMMARY_IMG.get(short, A11Y_SUMMARY_IMG["en"])
    want = [("schema:accessMode", "textual")]
    if has_images:
        want.append(("schema:accessMode", "visual"))
    want += [("schema:accessModeSufficient", "textual,visual")] if has_images else []
    if not has_images or all_alt:
        want.append(("schema:accessModeSufficient", "textual"))
    want += [("schema:accessibilityFeature", f) for f in features]
    want += [("schema:accessibilityHazard", "unknown" if has_media else "none")]
    want += [("schema:accessibilitySummary", summary)]
    # सबै स्वचालित जाँच पूरा भए मात्र प्रकाशकको आफ्नै घोषणा (self-certification)
    if not has_media and (not has_images or all_alt):
        certifier = text_of(md.find(DC + "publisher")) or text_of(md.find(DC + "creator"))
        want.append(("dcterms:conformsTo", A11Y_CONFORMS))
        if certifier:
            want.append(("a11y:certifiedBy", certifier))
    managed = {p for p, _ in want} | {"dcterms:conformsTo", "a11y:certifiedBy"}
    old = [m for m in md.findall(OPF + "meta") if m.get("property") in managed]
    old_pairs = sorted((m.get("property"), (m.text or "").strip()) for m in old)
    # अरूले (लेखक/अर्को सफ्टवेयरले) लेखेको सारांश भए जोगाउने
    own = set(A11Y_SUMMARY.values()) | {a + b for a in A11Y_SUMMARY.values() for b in A11Y_SUMMARY_IMG.values()}
    keep_summary = next((m for m in old if m.get("property") == "schema:accessibilitySummary"
                         and (m.text or "").strip() not in own), None)
    if keep_summary is not None:
        want = [(p, keep_summary.text.strip()) if p == "schema:accessibilitySummary" else (p, v) for p, v in want]
    if old_pairs != sorted(want):
        for m in old:
            md.remove(m)
        for prop, val in want:
            el = etree.SubElement(md, OPF + "meta", property=prop)
            el.text = val
            el.tail = "\n    "
        opf_dirty = True
    if any(p.startswith("a11y:") for p, _ in want) and "a11y:" not in (pkg.get("prefix") or ""):
        pkg.set("prefix", ((pkg.get("prefix") or "") + " " + A11Y_PREFIX).strip())
        opf_dirty = True
    if opf_dirty:
        changed[opf_path] = ser(opf_tree)

    # ३क. toc.ncx: खाली प्रविष्टि हटाउने र playOrder मिलाउने
    spine = pkg.find(OPF + "spine")
    ncx_id = spine.get("toc") if spine is not None else None
    for it in pkg.find(OPF + "manifest"):
        if it.get("id") != ncx_id:
            continue
        npath = posixpath.normpath(posixpath.join(opf_dir, it.get("href") or ""))
        if npath not in data:
            break
        ntree = etree.ElementTree(etree.fromstring(data[npath], xparser))
        nd = False
        for np_ in reversed(list(ntree.getroot().iter(NCX + "navPoint"))):
            if text_of(np_.find(NCX + "navLabel")):
                continue
            parent = np_.getparent()
            pos = parent.index(np_)
            for k, child in enumerate(np_.findall(NCX + "navPoint")):
                parent.insert(pos + k, child)
            parent.remove(np_)
            nd = True
        if nd:
            for n, np_ in enumerate(ntree.getroot().iter(NCX + "navPoint"), 1):
                np_.set("playOrder", str(n))
            changed[npath] = ser(ntree)
        break

    # ३. परिवर्तन भए मात्र फेरि zip गर्ने (mimetype सधैँ पहिलो र नथिचिएको)
    changed = {k: v for k, v in changed.items() if v != data.get(k)}
    if changed:
        tmp = path.with_suffix(".tmp.epub")
        with zipfile.ZipFile(tmp, "w") as out:
            order = sorted(infos, key=lambda i: i.filename != "mimetype")
            for i in order:
                comp = zipfile.ZIP_STORED if i.filename == "mimetype" else zipfile.ZIP_DEFLATED
                out.writestr(i.filename, changed.get(i.filename, data[i.filename]), compress_type=comp)
        tmp.replace(path)
    return no_alt


IMG_DPI = 300           # छाप्दा पनि राम्रो देखिने
IMG_MIN_PX = 600        # सानो लोगो पनि धमिलो नहोस्
IMG_MAX_PX = 1600       # ठूलो चित्र/आवरणको लामो भुजा
IMG_BIG = 250_000       # यो भन्दा ठूलो (बाइट) चित्र मात्र हेर्ने


def optimize_epub_images(path):
    """EPUB भित्रका धेरै ठूला चित्र सानो बनाउने: पुस्तकमा देखिने आकारअनुसार पिक्सेल घटाउने,
    पारदर्शिता नभएका रङ्गीन PNG लाई JPEG बनाउने। पहिले नै ठीक भए फाइल छुँदैन।
    फर्काउँछ: (पहिलेको जम्मा बाइट, पछिको जम्मा बाइट)।"""
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        data = {i.filename: z.read(i.filename) for i in infos}
    cont = parse_xml(data["META-INF/container.xml"])
    opf_path = cont.find(".//{urn:oasis:names:tc:opendocument:xmlns:container}rootfile").get("full-path")
    opf_dir = posixpath.dirname(opf_path)
    xparser = etree.XMLParser(resolve_entities=False, no_network=True)
    opf_tree = etree.ElementTree(etree.fromstring(data[opf_path], xparser))
    manifest = opf_tree.getroot().find(OPF + "manifest")
    items = {posixpath.normpath(posixpath.join(opf_dir, it.get("href") or "")): it for it in manifest}
    cover_ids = {m.get("content") for m in opf_tree.getroot().iter(OPF + "meta") if m.get("name") == "cover"}
    texts = [n for n, it in items.items() if (it.get("media-type") or "") in ("application/xhtml+xml", "text/css")]

    # पुस्तकमा चित्र कति ठूलो देखिन्छ (style="width:10.9cm") → चाहिने पिक्सेल
    need = {}
    for t in texts:
        s = data[t].decode("utf-8", "replace")
        for m_ in re.finditer(r"<img\b[^>]*>", s):
            tag = m_.group()
            src = re.search(r'src="([^"]+)"', tag)
            if not src:
                continue
            target = posixpath.normpath(posixpath.join(posixpath.dirname(t), src.group(1)))
            w = re.search(r"width:\s*([\d.]+)\s*(cm|mm|in)", tag)
            if w:
                cm = float(w.group(1)) * {"cm": 1, "mm": 0.1, "in": 2.54}[w.group(2)]
                px = max(IMG_MIN_PX, int(cm / 2.54 * IMG_DPI))
            else:
                px = IMG_MAX_PX
            need[target] = max(need.get(target, 0), min(px, IMG_MAX_PX))

    renames, new_data = {}, {}
    before = after = 0
    for name, it in items.items():
        mt = it.get("media-type") or ""
        if mt not in ("image/png", "image/jpeg") or name not in data:
            continue
        raw = data[name]
        before += len(raw)
        if len(raw) < IMG_BIG:
            after += len(raw)
            continue
        try:
            im = Image.open(io.BytesIO(raw))
            im.load()
        except Exception:
            after += len(raw)
            continue
        is_cover = it.get("id") in cover_ids or "cover-image" in (it.get("properties") or "").split()
        limit = IMG_MAX_PX if is_cover else need.get(name, IMG_MAX_PX)
        w, h = im.size
        scale = limit / max(w, h)
        resized = scale < 0.95
        if resized:
            im = im.resize((max(1, round(w * scale)), max(1, round(h * scale))), Image.LANCZOS)
        opaque = im.mode not in ("RGBA", "LA", "P") or (
            im.mode in ("RGBA", "LA") and im.getchannel("A").getextrema()[0] == 255)
        photo = False
        if mt == "image/png" and opaque:
            sample = im.convert("RGB")
            sample.thumbnail((256, 256))
            photo = len(sample.getcolors(256 * 256) or range(256 * 256)) > 4096
        out = io.BytesIO()
        new_name, new_mt = name, mt
        if mt == "image/png" and photo:
            im.convert("RGB").save(out, "JPEG", quality=85, optimize=True, progressive=True)
            base = re.sub(r"\.png$", "", name, flags=re.I)
            new_name, k = base + ".jpg", 1
            while new_name in data or new_name in new_data:
                new_name, k = f"{base}-{k}.jpg", k + 1
            new_mt = "image/jpeg"
        elif mt == "image/jpeg":
            if not resized and len(raw) / (w * h) < 0.6:      # पहिले नै राम्रोसँग थिचिएको
                after += len(raw)
                continue
            (im if im.mode in ("RGB", "L") else im.convert("RGB")).save(out, "JPEG", quality=85, optimize=True, progressive=True)
        else:
            if not resized:
                after += len(raw)
                continue
            im.save(out, "PNG", optimize=True)
        b = out.getvalue()
        if len(b) >= len(raw) * 0.9:
            after += len(raw)
            continue
        after += len(b)
        new_data[new_name] = b
        if new_name != name:
            renames[name] = new_name
            it.set("href", posixpath.relpath(new_name, opf_dir) if opf_dir else new_name)
            it.set("media-type", new_mt)
            if it.get("id", "").endswith("_png"):
                pass   # id नबदल्ने — अन्यत्र (meta cover) यही id प्रयोग हुन्छ
    if not new_data:
        return before, before

    # नाम बदलिएका चित्रका लिङ्क (XHTML/CSS) मिलाउने
    for t in texts:
        s = data[t].decode("utf-8")
        orig = s
        for old, new in renames.items():
            ob, nb = posixpath.basename(old), posixpath.basename(new)
            s = re.sub(r'(?<=[/"\'(])' + re.escape(ob) + r'(?=["\')#?])', nb, s)
        if s != orig:
            new_data[t] = s.encode("utf-8")
    new_data[opf_path] = etree.tostring(opf_tree, xml_declaration=True, encoding="UTF-8")

    tmp = path.with_suffix(".tmp.epub")
    with zipfile.ZipFile(tmp, "w") as out:
        for i in sorted(infos, key=lambda i: i.filename != "mimetype"):
            if i.filename in renames:
                nn = renames[i.filename]
                out.writestr(nn, new_data[nn], compress_type=zipfile.ZIP_DEFLATED)
                continue
            comp = zipfile.ZIP_STORED if i.filename == "mimetype" else zipfile.ZIP_DEFLATED
            out.writestr(i.filename, new_data.get(i.filename, data[i.filename]), compress_type=comp)
    tmp.replace(path)
    return before, after


def make_pdf(epub, out, m, cover_file, key=""):
    from weasyprint import HTML  # ढिलो लोड — PDF नबनाउँदा चाहिँदैन
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        css = (ASSETS / "pdf.css").read_text(encoding="utf-8")
        if not m["lang_tag"].lower().startswith("ne"):
            css = css.replace("devanagari", "decimal")   # अङ्ग्रेजी पुस्तकमा पृष्ठ नम्बर 1, 2, 3
        (td / "pdf.css").write_text(css, encoding="utf-8")
        shutil.copytree(FONTS, td / "fonts")
        cmd = ["pandoc", epub, "-f", "epub", "-t", "html5", "-s", "--template", TEMPLATES / "pdf.html",
               "--lua-filter", Path(__file__).resolve().parent / "heading-ids.lua",
               "--toc", "--toc-depth=2", "--extract-media", td / "media", "--reference-location=section",
               "-o", td / "book.html",
               "-M", f"title={m['title']}", "-M", f"author={m['author']}", "-M", f"lang={m['lang_tag']}",
               "-M", f"rights={m['license']}", "-M", f"lib-url={m['page_abs']}",
               "-M", "toc-title=" + ("विषयसूची" if m["lang_tag"].lower().startswith("ne") else "Contents")]
        for k, v in (("subtitle", m["subtitle"]), ("publisher", m["publisher"]), ("lib-year", m["year"]),
                     ("lib-edition", m["edition"]), ("lib-isbn", m["isbn"]), ("lib-title-en", m["title_en"])):
            if v:
                cmd += ["-M", f"{k}={v}"]
        if m["keywords"]:
            cmd += ["-M", f"keywords={m['keywords']}"]
        if cover_file:
            shutil.copy(cover_file, td / ("cover" + cover_file.suffix.lower()))
            cmd += ["-M", f"lib-cover=cover{cover_file.suffix.lower()}"]
        run(cmd, cwd=td)
        page = (td / "book.html").read_text(encoding="utf-8")
        page = clean_pdf_html(page, m.get("epub_cover_name"))
        page, parts, titles = pdf_page_parts(page, m.get("prelim"), m.get("main_start"))
        (td / "book.html").write_text(page, encoding="utf-8")
        doc = HTML(filename=str(td / "book.html"), base_url=str(td)).render()
        if parts and parts.get("main"):
            # मूलपाठको हेडर: बिजोर पृष्ठ (१, ३, ५…) मा पुस्तकको नाम, जोर पृष्ठ (२, ४…) मा लेखकको नाम
            k = next((n for n, pg in enumerate(doc.pages) if parts["main"] in pg.anchors), 0)
            first, second = ("right", "left") if k % 2 == 0 else ("left", "right")
            q = lambda t: '"' + str(t).replace("\\", "").replace('"', "'") + '"'
            extra = (f"\n@page main1:{first}, main:{first} {{ @top-center {{ content: {q(m['title'])}; }} }}"
                     f"\n@page main1:{second}, main:{second} {{ @top-center {{ content: {q(m['author'])}; }} }}\n")
            (td / "pdf.css").write_text(css + extra, encoding="utf-8")
            doc = HTML(filename=str(td / "book.html"), base_url=str(td)).render()
        doc.write_pdf(str(out), optimize_images=True, jpeg_quality=82, dpi=220)
        if parts:
            set_pdf_page_labels(out, doc, parts, m["lang_tag"].lower().startswith("ne"), bool(cover_file))
        check_pdf(out, parts, titles, m, key or out.stem, bool(cover_file))


def _latin_font(name):
    """देवनागरी फन्टको नामबाट अङ्ग्रेजी अक्षर भएको जोडी फन्ट (Noto Sans Devanagari → Noto Sans)।"""
    return "Noto Serif" if "serif" in name.lower() else "Noto Sans"


def fix_latin_fonts(path):
    """LibreOffice/Word मा सबै पाठ छानेर देवनागरी फन्ट लगाउँदा अङ्ग्रेजी अक्षरमा पनि त्यही फन्ट बस्छ।
    सर्भरको Noto … Devanagari मा A–Z हुँदैन, त्यसैले PDF मा कोठा (□) देखिन्छन्। यहाँ अङ्ग्रेजी अक्षरको फन्ट
    मात्र Noto Sans / Noto Serif मा फेरिन्छ; देवनागरी फन्ट र मूल फाइल जस्ताको तस्तै रहन्छन्।"""
    ext = path.suffix.lower()
    parts = {".odt": ("content.xml", "styles.xml"),
             ".docx": ("word/document.xml", "word/styles.xml")}.get(ext)
    if not parts:
        return 0
    changed = 0
    tmp = path.with_name("fixed" + ext)
    with zipfile.ZipFile(path) as z, zipfile.ZipFile(tmp, "w") as o:
        for i in z.infolist():
            data = z.read(i.filename)
            is_part = i.filename in parts or (ext == ".docx" and re.match(
                r"word/(header|footer|footnotes|endnotes)\d*\.xml$", i.filename))
            if is_part:
                x = data.decode("utf-8")
                if ext == ".odt":
                    # फन्टको भित्री नाम → असली नाम
                    fam = {}
                    for tag in re.findall(r"<style:font-face\b[^>]*>", x):
                        n = re.search(r'style:name="([^"]*)"', tag)
                        f = re.search(r'svg:font-family="([^"]*)"', tag)
                        if n and f:
                            fam[n.group(1)] = html.unescape(f.group(1)).strip("'\" ")
                    used = set()

                    def sub(m):
                        real = fam.get(m.group(2), m.group(2))
                        if "devanagari" not in real.lower():
                            return m.group(0)
                        used.add(_latin_font(real))
                        return f'{m.group(1)}"LibLatin {_latin_font(real)}"'
                    x, n1 = re.subn(r'(style:font-name(?:-asian)?=)"([^"]*)"', sub, x)
                    # फाइलभित्र राखिएको Noto फन्ट र सर्भरको उही नामको फन्ट जुध्दा पनि कोठा (□) देखिन्छ;
                    # यी फन्ट सर्भरमै छन्, त्यसैले PDF बनाउने प्रतिलिपिबाट भित्री फन्ट झिक्ने
                    y = re.sub(r'(<style:font-face\b[^>]*svg:font-family="(?:&apos;)?Noto S(?:ans|erif)(?: Devanagari)?'
                               r'(?:&apos;)?"[^>]*>)\s*<svg:font-face-src>.*?</svg:font-face-src>', r"\1", x, flags=re.S)
                    if y != x:
                        x, changed = y, changed + 1
                    if used:
                        faces = "".join(f'<style:font-face style:name="LibLatin {u}" svg:font-family="&apos;{u}&apos;"/>'
                                        for u in sorted(used))
                        x = x.replace("</office:font-face-decls>", faces + "</office:font-face-decls>", 1)
                        changed += 1
                else:
                    y = re.sub(r'(w:(?:ascii|hAnsi)=)"([^"]*[Dd]evanagari[^"]*)"',
                               lambda m: f'{m.group(1)}"{_latin_font(m.group(2))}"', x)
                    changed += y != x
                    x = y
                data = x.encode("utf-8")
            o.writestr(i.filename, data,
                       compress_type=zipfile.ZIP_STORED if i.filename == "mimetype" else zipfile.ZIP_DEFLATED)
    tmp.replace(path)
    return changed


def make_pdf_from_source(src, out, cover_file=None):
    """ODT/Word फाइलबाटै A4 PDF (EPUB सँग सम्बन्ध छैन): LibreOffice ले फाइलकै पृष्ठ आकार, किनारा, फन्ट,
    हेडर, पृष्ठ नम्बर र पृष्ठ ब्रेक राख्छ। आवरण चित्र भए पहिलो पृष्ठमा पूरा A4 मा राखिन्छ।"""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) भेटिएन — workflow मा libreoffice-writer राख्नुहोस्")
    opts = ('pdf:writer_pdf_Export:{"ExportBookmarks":{"type":"boolean","value":"true"},'
            '"ExportEmptyPages":{"type":"boolean","value":"false"},'
            '"EmbedStandardFonts":{"type":"boolean","value":"true"}}')
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        tmp_src = td / ("book" + src.suffix.lower())
        shutil.copy(src, tmp_src)
        if fix_latin_fonts(tmp_src):
            print("  फन्ट मिलाइयो (अङ्ग्रेजी अक्षर र भित्री Noto फन्ट)", flush=True)
        # Library कै पूरा फन्ट (assets/fonts/pdf) प्रयोग गर्ने; सर्भरका पुराना उही नामका फन्ट नछुने
        env = dict(os.environ)
        pdf_fonts = FONTS / "pdf"
        if pdf_fonts.is_dir():
            reject = "".join(f"<glob>/usr/share/fonts/*/{n}*</glob>" for n in
                             ("NotoSans-", "NotoSerif-", "NotoSansDevanagari", "NotoSerifDevanagari"))
            (td / "fonts.conf").write_text(
                '<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd"><fontconfig>'
                '<include ignore_missing="yes">/etc/fonts/fonts.conf</include>'
                f"<dir>{pdf_fonts}</dir><cachedir>{td}/fc-cache</cachedir>"
                f"<selectfont><rejectfont>{reject}</rejectfont></selectfont></fontconfig>", encoding="utf-8")
            env["FONTCONFIG_FILE"] = str(td / "fonts.conf")
        run([soffice, f"-env:UserInstallation=file://{td}/lo-profile", "--headless", "--norestore",
             "--convert-to", opts, "--outdir", td, tmp_src], env=env)
        made = td / "book.pdf"
        if not made.exists():
            raise RuntimeError("LibreOffice ले PDF बनाएन")
        if cover_file and Path(cover_file).exists():
            from pypdf import PdfReader, PdfWriter
            img = Image.open(cover_file).convert("RGB")
            a4 = (2480, 3508)                       # A4, 300 dpi
            scale = min(a4[0] / img.width, a4[1] / img.height)
            img = img.resize((round(img.width * scale), round(img.height * scale)), Image.LANCZOS)
            page = Image.new("RGB", a4, "white")
            page.paste(img, ((a4[0] - img.width) // 2, (a4[1] - img.height) // 2))
            page.save(td / "cover.pdf", "PDF", resolution=300, quality=88)
            w = PdfWriter()
            w.append(str(td / "cover.pdf"))
            w.append(str(made))
            with open(out, "wb") as fh:
                w.write(fh)
        else:
            shutil.copy(made, out)


def clean_pdf_html(page, cover_name):
    """EPUB भित्रको आवरण पृष्ठ PDF मा नदोहोरिने, र हरेक EPUB फाइल नयाँ पृष्ठबाट सुरु हुने बनाउने।"""
    i = page.find("<main>")
    if i < 0:
        return page
    head, body = page[:i], page[i:]
    # आवरणका लागि राखिएका SVG / पूरा-पृष्ठ div हटाउने
    body = re.sub(r"<svg\b[^>]*>.*?</svg>", "", body, flags=re.S)
    body = re.sub(r"<div[^>]*height:\s*100vh[^>]*>\s*</div>", "", body, flags=re.S)
    # पहिलो शीर्षकअघि आउने आवरण चित्र हटाउने
    j = body.find("<h1")
    if cover_name and j > 0:
        pre = re.sub(r"<p>\s*<img[^>]*" + re.escape(cover_name) + r"[^>]*>\s*</p>|<img[^>]*" + re.escape(cover_name) + r"[^>]*>",
                     "", body[:j], count=1)
        body = pre + body[j:]
    body = re.sub(r"<nav\b[^>]*\bhidden\b[^>]*>.*?</nav>", "", body, flags=re.S)
    # पुस्तकभित्रकै (Word मा बनाएको) विषयसूची — PDF को आफ्नै विषयसूची पहिले नै छ, दोहोर्याउँदैन
    body = re.sub(r"<p>\s*(?:<strong>)?\s*(?:Contents|Table of Contents|विषयसूची|विषय सूची)\s*(?:</strong>)?\s*</p>\s*"
                  r"(?:</?blockquote>\s*|<p>\s*<a\s+href=\"#[^\"]*\">(?:(?!</p>).)*?</a>\s*</p>\s*){3,}", "", body, flags=re.S | re.I)
    # EPUB का अलग फाइल (शीर्षक पृष्ठ, प्रतिलिपि अधिकार…) नयाँ पृष्ठबाट — तर खाली भाग वा
    # अध्याय-शीर्षक (h1) बाट सुरु हुने भागमा थप पृष्ठ नतोड्ने (खाली पृष्ठ नबनोस्)
    marker = re.compile(r'<p>\s*<span id="([^"]+)"></span>\s*</p>')
    parts = marker.split(body)          # [अघि, id1, भाग1, id2, भाग2, ...]
    out = [parts[0]]
    for k in range(1, len(parts), 2):
        mid, seg = parts[k], parts[k + 1]
        lead = re.sub(r"^(\s|<(section|div)\b[^>]*>)*", "", seg)
        before_h1 = seg.split("<h1", 1)[0]
        visible = re.sub(r"<[^>]+>", "", before_h1).strip() or "<img" in before_h1
        if lead.startswith("<h1") or not visible:
            out.append(f'<span id="{mid}"></span>' + seg)
        else:
            out.append(f'<div class="filebreak" id="{mid}"></div>' + seg)
    return head + "".join(out)


# अग्रभाग (प्राक्कथन, भूमिका…) — PDF मा रोमन अङ्क (i, ii…) मा पृष्ठ नम्बर
PRELIM_TITLES = {"प्राक्कथन", "भूमिका", "आमुख", "पुस्तक परिचय", "पुस्तक-परिचय", "लेखकीय", "मन्तव्य", "शुभकामना",
                 "शुभकामना सन्देश", "आभार", "कृतज्ञता", "कृतज्ञता ज्ञापन", "समर्पण", "प्रकाशकीय", "दुई शब्द",
                 "preface", "foreword", "book introduction", "about this book", "acknowledgements", "acknowledgments",
                 "dedication", "publisher's note", "publisher’s note", "author's note", "author’s note",
                 "पुस्तकको परिचय", "कृतज्ञताज्ञापन", "रचनागर्भ", "प्राक्कथन र रचनागर्भ", "authorial", "authorial note",
                 "writer's note", "writer’s note", "introduction to the book", "the inspiration behind this book",
                 "preface to the open-access edition", "note on this edition", "abstract", "summary", "abbreviations",
                 "introduction to anthology of poems"}
LEVEL1 = re.compile(r'<section\b[^>]*\bclass="level1\b[^"]*"[^>]*>')


def _h1_text(seg):
    h = re.search(r"<h1\b[^>]*>(.*?)</h1>", seg, flags=re.S)
    if not h:
        return "", ""
    hid = re.search(r'\bid="([^"]+)"', h.group(0))
    text = re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", "", h.group(1)))).strip()
    return text, (hid.group(1) if hid else "")


def pdf_page_parts(page, extra_prelim=None, main_start=""):
    """पुस्तकलाई तीन भागमा छुट्याउने: अग्रपृष्ठ (नम्बर नहुने), अग्रभाग (i, ii…) र मूलपाठ (१ बाट)।
    Word को आफ्नै विषयसूची (A4 का पृष्ठ नम्बरसहित) PDF बाट हटाउने — PDF को आफ्नै विषयसूची छ।
    प्राक्कथन/भूमिका जस्ता शीर्षक नभएको पुस्तक जस्ताको तस्तै रहन्छ।"""
    i, j = page.find("<main>"), page.rfind("</main>")
    if i < 0 or j < 0:
        return page, None, []
    body = page[i:j]
    starts = [mm.start() for mm in LEVEL1.finditer(body)]
    if not starts:
        return page, None, []
    secs = []
    for k, st in enumerate(starts):
        end = starts[k + 1] if k + 1 < len(starts) else len(body)
        end = body.rfind("</section>", st, end) + len("</section>") if body.rfind("</section>", st, end) > st else end
        text, hid = _h1_text(body[st:end])
        secs.append({"start": st, "end": end, "title": text, "id": hid})
    norm = lambda t: unicodedata.normalize("NFC", t).lower().rstrip(":").strip()
    pre_set = PRELIM_TITLES | {norm(t) for t in (extra_prelim or [])}
    titles = [x["title"] for x in secs]
    first_pre = next((k for k, x in enumerate(secs) if norm(x["title"]) in pre_set), None)
    if first_pre is None:
        return page, None, titles
    # अग्रभाग अन्तिम चिनिएको अग्रभाग-शीर्षकसम्म (पहिलो १० भागभित्र) — बीचका अन्य भाग पनि अग्रभागमै
    last_pre = max(k for k, x in enumerate(secs[:10]) if norm(x["title"]) in pre_set) if first_pre < 10 else first_pre
    first_main = next((k for k in range(last_pre + 1, len(secs)) if norm(secs[k]["title"]) not in TOC_TITLES), None)
    if main_start:   # विवरण फाइलमा 'मूलपाठ_सुरु:' लेखिएको भए त्यही
        first_main = next((k for k in range(first_pre + 1, len(secs)) if norm(secs[k]["title"]) == norm(main_start)), first_main)
    drop_ids, roman_ids, kinds = set(), set(), []
    for k, x in enumerate(secs):
        if norm(x["title"]) in TOC_TITLES:
            kinds.append("drop")
        elif k < first_pre:
            kinds.append("front")
        elif first_main is None or k < first_main:
            kinds.append("prelim1" if k == first_pre else "prelim")
        else:
            kinds.append("main1" if k == first_main else "main")
        if kinds[-1] in ("drop", "front") and x["id"]:
            drop_ids.add(x["id"])
        if kinds[-1].startswith("prelim") and x["id"]:
            roman_ids.add(x["id"])
    # पहिलो अध्यायअघिका खाली टुक्रा (EPUB का आवरण/शीर्षक-पृष्ठ चिह्न) पनि नम्बरबिनाको पृष्ठमा
    out, pos = ['<div data-pdfpart="front">' + body[len("<main>"):starts[0]] + "</div>"], starts[0]
    for x, kind in zip(secs, kinds):
        out.append(body[pos:x["start"]])
        seg = body[x["start"]:x["end"]]
        if kind != "drop":
            seg = re.sub(r"^<section\b", f'<section data-pdfpart="{kind}"', seg, count=1)
            out.append(seg)
        pos = x["end"]
    out.append(body[pos:])
    head = page[:i]
    # PDF को विषयसूची: अग्रपृष्ठका प्रविष्टि हटाउने, अग्रभागका नम्बर रोमनमा
    for hid in drop_ids:
        head = re.sub(r'<li>\s*<a href="#' + re.escape(hid) + r'"[^>]*>.*?</a>\s*(?:<ul>.*?</ul>\s*)?</li>', "", head, flags=re.S)
    for hid in roman_ids:
        head = head.replace(f'<a href="#{hid}"', f'<a class="roman" href="#{hid}"')
    parts = {"prelim": secs[first_pre]["id"], "main": secs[first_main]["id"] if first_main is not None else None,
             "prelim_title": secs[first_pre]["title"], "main_title": secs[first_main]["title"] if first_main is not None else ""}
    return head + "<main>" + "".join(out) + page[j:], parts, titles


FRONT_HINT = re.compile(r"परिचय|भूमिका|प्राक्कथन|लेखकीय|आमुख|मन्तव्य|कृतज्ञता|आभार|preface|foreword|introduction|"
                        r"note|acknowledg|abstract", re.I)


def check_pdf(out, parts, titles, m, key, has_cover):
    """बनेको PDF आफैँ जाँच्ने: खाली पृष्ठ, र पृष्ठ नम्बर (i बाट अग्रभाग, १ बाट मूलपाठ)।
    गडबड भेटिए Actions को Summary मा '❌ सच्याउनुपर्ने कुरा' मा देखिन्छ।"""
    try:
        from pypdf import PdfReader
        r = PdfReader(str(out))
        labels = r.page_labels
        blank = []
        for n, pg in enumerate(r.pages):
            if n == 0 and has_cover:
                continue
            text = (pg.extract_text() or "").strip()
            res = pg.get("/Resources") or {}
            xo = res.get("/XObject") if hasattr(res, "get") else None
            has_img = bool(xo and len(xo.get_object()))
            if not text and not has_img:
                blank.append(labels[n] if n < len(labels) else str(n + 1))
        if blank:
            errors.append(f"books/{key}.pdf: {len(blank)} वटा खाली पृष्ठ ({', '.join(blank[:8])}) — Word फाइलमा "
                          f"लगातारका Page Break वा खाली अनुच्छेद हटाउनुहोस्")
        if parts:
            want_main = "१" if m["lang_tag"].lower().startswith("ne") else "1"
            have = {lab: n for n, lab in reversed(list(enumerate(labels)))}
            if "i" not in have:
                errors.append(f"books/{key}.pdf: अग्रभाग ('{parts['prelim_title']}') मा i बाट पृष्ठ नम्बर सुरु भएन")
            if parts.get("main") and want_main not in have:
                errors.append(f"books/{key}.pdf: मूलपाठ ('{parts['main_title']}') मा {want_main} बाट पृष्ठ नम्बर सुरु भएन")
            elif parts.get("main"):
                notes.append(f"books/{key}.pdf: पृष्ठ नम्बर — अग्रभाग '{parts['prelim_title']}' बाट i, "
                             f"मूलपाठ '{parts['main_title']}' बाट {want_main}")
        else:
            hint = [t for t in titles[:8] if FRONT_HINT.search(t) and not re.search(r"लेखक\s*परिचय|about the author", t, re.I)]
            if hint:
                notes.append(f"books/{key}.pdf: अग्रभाग चिनिएन, त्यसैले पृष्ठ नम्बर आवरणदेखि लगातार छ। "
                             f"'{hint[0]}' अग्रभाग हो भने विवरण (.yml) फाइलमा लेख्नुहोस्:  अग्रभाग: {', '.join(hint)}")
    except Exception as e:
        notes.append(f"books/{key}.pdf: PDF जाँच गर्न सकिएन ({e})")


def set_pdf_page_labels(out, doc, parts, nepali, has_cover):
    """PDF पढ्ने एपको पृष्ठ-बाकसमा पनि छापिएकै नम्बर देखाउने (/PageLabels)।"""
    try:
        from pypdf import PdfReader, PdfWriter
        where = {}
        for n, pg in enumerate(doc.pages):
            for a in pg.anchors:
                where.setdefault(a, n)
        pre = where.get(parts["prelim"])
        main_ = where.get(parts["main"]) if parts.get("main") else None
        if pre is None:
            return
        w = PdfWriter(clone_from=str(out))
        last = len(w.pages) - 1
        nums = str.maketrans("0123456789", "०१२३४५६७८९")
        for n in range(pre):
            if n == 0 and has_cover:
                w.set_page_label(0, 0, prefix="आवरण" if nepali else "Cover")
            else:
                w.set_page_label(n, n, prefix=("अग्रपृष्ठ " if nepali else "Front ") + (str(n + 1).translate(nums) if nepali else str(n + 1)))
        w.set_page_label(pre, (main_ - 1) if main_ else last, style="/r", start=1)
        if main_ is not None:
            if nepali:
                for n in range(main_, last + 1):
                    w.set_page_label(n, n, prefix=str(n - main_ + 1).translate(nums))
            else:
                w.set_page_label(main_, last, style="/D", start=1)
        w.write(str(out))
    except Exception as e:   # लेबल नलागे पनि PDF ठीकै रहन्छ
        print(f"  पृष्ठ लेबल राख्न सकिएन: {e}", flush=True)


def page_count(pdf):
    try:
        from pypdf import PdfReader
        return len(PdfReader(str(pdf)).pages)
    except Exception:
        return 0


# ---------------------------------------------------------------- मुख्य काम
# वेबबाट अपलोड गर्दा फोल्डर नमिलेर मूल ठाउँमा आइपुगेका फाइलहरू (एक पटकको सफाइ)
MISPLACED = ["book.html", "build.py", "card.html", "cover.html", "cover.jpg", "epub.css", "heading-ids.lua",
             "og-site.jpg", "og.html", "og.jpg", "pdf.css", "pdf.html", "site.js", "style.css", "upload.html.j2",
             "janaswasthyaka-sawalharu.epub", "janaswasthyaka-sawalharu.pdf", "janaswasthyaka-sawalharu.yml"]


def tidy_root():
    for name in MISPLACED:
        f = ROOT / name
        if f.is_file():
            f.unlink()
            notes.append(f"हटाइयो (गलत ठाउँमा थियो): {name}")
    (ROOT / ".nojekyll").touch()


def main():
    tidy_root()
    site_raw = yaml.safe_load((ROOT / "site.yml").read_text(encoding="utf-8")) or {}
    S = {nfc(k): v for k, v in site_raw.items()}
    site = {
        "title": clean(S.get("शीर्षक")) or "लाइब्रेरी",
        "title_en": clean(S.get("अङ्ग्रेजी_शीर्षक")) or clean(S.get("शीर्षक")) or "Library",
        "subtitle": clean(S.get("उपशीर्षक")),
        "author": clean(S.get("लेखक")),
        "author_en": clean(S.get("अङ्ग्रेजी_नाम")) or clean(S.get("लेखक")),
        "url": clean(S.get("ठेगाना")).rstrip("/") + "/",
        "license": clean(S.get("लाइसेन्स")),
        "repo": clean(S.get("github")) or clean(S.get("GitHub")),
        # पाठक/डाउनलोड गणना (GoatCounter को कोड, जस्तै drsubba) — खाली भए गणना बन्द
        "goatcounter": re.sub(r"[^a-z0-9-]", "", clean(S.get("गणना")).lower()),
    }
    if not site["repo"]:   # https://drsubba.github.io/Library/ → drsubba/Library
        u = urlparse(site["url"])
        site["repo"] = u.netloc.split(".")[0] + "/" + (u.path.strip("/").split("/")[0] if u.path.strip("/") else u.netloc)
    cats = []
    for c in S.get("विधाहरू") or []:
        c = {nfc(k): v for k, v in c.items()}
        folder = clean(c.get("फोल्डर"))
        if not CAT_RE.match(folder):
            errors.append(f"site.yml: विधाको फोल्डर '{folder}' मा अङ्ग्रेजी सानो अक्षर र - मात्र हुनुपर्छ")
            continue
        cats.append({"folder": folder, "name": clean(c.get("नाम")) or folder, "en": clean(c.get("en")) or folder,
                     "color": clean(c.get("रङ")) or "#2f4f4f", "books": []})
        (BOOKS / folder).mkdir(parents=True, exist_ok=True)

    manifest = json.loads(MANIFEST.read_text()) if MANIFEST.exists() else {}
    new_manifest = {}
    env = Environment(loader=FileSystemLoader(TEMPLATES), autoescape=select_autoescape(["html"]))
    host = urlparse(site["url"]).netloc
    all_books, seen = [], {}
    known_cats = {c["folder"] for c in cats}
    for d in sorted(p for p in BOOKS.iterdir() if p.is_dir()):
        if d.name not in known_cats and any(f.suffix.lower() in SRC_EXT + (".epub",) and not f.name.upper().startswith("README")
                                            for f in d.iterdir()):
            errors.append(f"books/{d.name}/: यो विधा site.yml मा छैन — पुस्तक देखिँदैनन्")

    for cat in cats:
        folder = BOOKS / cat["folder"]
        files = [f for f in folder.iterdir() if f.is_file() and not f.name.startswith(("_", "."))
                 and not f.name.upper().startswith("README")]
        stems = sorted({nfc(f.stem) for f in files if f.suffix.lower() in SRC_EXT + (".epub",)})
        # विवरण (.yml) वा आवरण मात्र छ, पुस्तक फाइल (.docx/.odt/.epub) छैन भने चुपचाप नछोड्ने
        low = {s.lower() for s in stems}
        for f in files:
            ext = f.suffix.lower()
            if ext in (".yml", ".yaml") + IMG_EXT and nfc(f.stem).lower() not in low:
                notes.append(f"books/{cat['folder']}/{f.name}: यही नामको पुस्तक फाइल "
                             f"({nfc(f.stem).lower()}.docx / .odt / .epub) भेटिएन — पुस्तक बनेन। "
                             f"पुस्तक फाइल यही नाममा अपलोड गर्नुहोस्।")
        for stem in stems:
            rel = f"books/{cat['folder']}/{stem}"
            if not SLUG_RE.match(stem):
                errors.append(f"{rel}: फाइलको नाम अङ्ग्रेजी अक्षर, अङ्क, - वा _ मा मात्र हुनुपर्छ (खाली ठाउँ नहुने)। "
                              f"जस्तै: janaswasthyaka-sawalharu.docx")
                continue
            if stem in seen:
                errors.append(f"{rel}: यही नामको पुस्तक books/{seen[stem]}/ मा पनि छ — नाम फरक राख्नुहोस्")
                continue
            seen[stem] = cat["folder"]
            try:
                b = build_book(cat, folder, stem, files, site, manifest, new_manifest, env, host)
                if b:
                    all_books.append(b)
            except Exception as e:  # एउटा पुस्तक बिग्रिए पनि अरू बनिरहून्
                errors.append(f"{rel}: {e}")
                key = f"{cat['folder']}/{stem}"
                if key in manifest:
                    new_manifest[key] = manifest[key]

    # हटाइएका पुस्तकका पुराना फाइल सफा गर्ने
    for key, rec in manifest.items():
        if key in new_manifest:
            continue
        pdf = BOOKS / f"{key}.pdf"
        if pdf.exists() and rec.get("pdf") == sha(pdf):
            pdf.unlink()
            notes.append(f"हटाइयो: books/{key}.pdf (पुस्तक नभएकाले)")
    live = {b["slug"] for b in all_books}
    if PAGES.exists():
        for d in PAGES.iterdir():
            if d.is_dir() and d.name not in live:
                shutil.rmtree(d)
                notes.append(f"हटाइयो: book/{d.name}/")

    # क्रम मिलाउने: हरेक विधामा पहिले नेपाली, अनि अङ्ग्रेजी (र अन्य भाषा); त्यसपछि "क्रम", वर्ष र शीर्षक
    def sort_key(b):
        m_ = re.search(r"\d{4}", b["year"].translate(EN_DIGITS))
        y = int(m_.group(0)) if m_ else 0
        if y >= 2060:  # वि.सं. लाई ई.सं. मा (२०८३ र 2026 एउटै वर्ष मानिऊन्)
            y -= 57
        title = re.sub(r"^\W+", "", b["title"]).casefold()
        return (lang_rank(b), b["order"] if b["order"] is not None else 10 ** 6, -y, title)

    for cat in cats:
        cat["books"] = sorted([b for b in all_books if b["category"] == cat["folder"] and not b["draft"]], key=sort_key)
        cat["count"] = len(cat["books"])
        cat["groups"] = lang_groups(cat["books"])
    listed = [b for c in cats for b in c["books"]]
    v = BUILD_VERSION + "-" + sha(ASSETS / "style.css", ASSETS / "site.js")[:8]

    # मुख्य पृष्ठ
    (ROOT / "index.html").write_text(env.get_template("index.html").render(
        site=site, categories=cats, total=len(listed), ncat=len(cats), v=v, root=""), encoding="utf-8")

    # विवरण पृष्ठहरू
    for b in all_books:
        related = [x for x in next(c["books"] for c in cats if c["folder"] == b["category"]) if x["slug"] != b["slug"]][:8]
        out = PAGES / b["slug"] / "index.html"
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(env.get_template("book.html").render(site=site, b=b, related=related, v=v, root="../../"),
                       encoding="utf-8")

    # साइटको सेयर चित्र
    og_site = ASSETS / "og-site.jpg"
    first_cover = next((PAGES / b["slug"] / "cover.jpg" for b in listed if b["cover"]), None)
    og_key = sha(BUILD_VERSION, len(listed), site["title"], first_cover or "")
    if manifest.get("_site", {}).get("og") != og_key or not og_site.exists():
        page = env.get_template("og.html").render(
            fonts=FONTS.as_uri(), color="#2f4f4f", cover=first_cover.as_uri() if first_cover else "",
            cat=f"{len(listed)} books · {len(cats)} categories", title=site["title_en"], tsize=58,
            subtitle=site["title"], author="Read free online · EPUB · PDF",
            site=site["title_en"], host=host + urlparse(site["url"]).path.rstrip("/"))
        screenshot(page, 1200, 630, og_site)
    new_manifest["_site"] = {"og": og_key}

    # "Add a book" सहयोगी पृष्ठ
    (ROOT / "upload.html").write_text(env.get_template("upload.html").render(
        site=site, categories=cats, v=v, existing={b["slug"]: b["category"] for b in all_books}), encoding="utf-8")

    write_readme(site, cats)
    write_sitemap(site, listed)

    MANIFEST.parent.mkdir(exist_ok=True)
    MANIFEST.write_text(json.dumps(new_manifest, ensure_ascii=False, indent=1, sort_keys=True), encoding="utf-8")
    report(len(listed), len(all_books) - len(listed))


def build_book(cat, folder, stem, files, site, manifest, new_manifest, env, host):
    key = f"{cat['folder']}/{stem}"
    rec_old = manifest.get(key, {})
    rec = {}
    by_ext = {}
    for f in files:
        if nfc(f.stem) == stem:
            by_ext[f.suffix.lower()] = f
    # आवरणको नाममा ठूलो/सानो अक्षर फरक भए पनि (Saaya-… र saaya-…) चिन्ने — GitHub ले यी दुईलाई फरक नाम मान्छ
    for f in files:
        ext = f.suffix.lower()
        if ext in IMG_EXT and ext not in by_ext and nfc(f.stem).lower() == stem.lower():
            by_ext[ext] = f
            notes.append(f"{f.name}: आवरणको नाम पुस्तकको नाम ({stem}) सँग ठूलो/सानो अक्षरमा मिलेन — "
                         f"यस पटक प्रयोग गरियो, तर नाम '{stem}{ext}' (सबै सानो अक्षर) बनाउनुहोस्।")
    src = next((by_ext[e] for e in SRC_EXT if e in by_ext), None)
    yml = by_ext.get(".yml") or by_ext.get(".yaml")
    epub = folder / f"{stem}.epub"
    pdf = folder / f"{stem}.pdf"
    y = load_yaml(yml) if yml else {}
    if y.get("cover"):
        user_cover = folder / clean(y["cover"])
        if not user_cover.exists():
            raise FileNotFoundError(f"आवरण '{clean(y['cover'])}' भेटिएन")
    else:
        user_cover = next((by_ext[e] for e in IMG_EXT if e in by_ext), None)

    # EPUB भित्रको विवरण (यदि EPUB पहिले नै छ भने) — विवरण फाइलले माथि पर्छ
    einfo = epub_info(epub) if epub.exists() else {}
    # Word/ODT बाट बन्ने पुस्तकमा विवरण फाइल मात्र मान्ने (EPUB मा pandoc ले राखेको मिति आदि नलिने)
    m = merge_meta(cat, stem, y, {} if src else einfo, site, src or (epub if epub.exists() else None))

    page_dir = PAGES / stem
    page_dir.mkdir(parents=True, exist_ok=True)

    # १. आवरण
    gen_cover_file = page_dir / "cover.jpg"
    epub_cover_bytes = einfo.get("cover") if (epub.exists() and not src) else None
    cover_key = sha(BUILD_VERSION, "cover", user_cover or "", epub_cover_bytes and hashlib.sha256(epub_cover_bytes).hexdigest() or "",
                    m["title"], m["subtitle"], m["title_en"], m["author"], cat["name"], cat["color"])
    has_cover = gen_cover_file.exists() and rec_old.get("cover") == cover_key
    if not has_cover:
        img = None
        if user_cover:
            img = Image.open(user_cover)
        elif epub_cover_bytes:
            try:
                img = Image.open(io.BytesIO(epub_cover_bytes))
            except Exception:
                img = None
        if img is not None:
            img = img.convert("RGB")
            if img.width > 700:
                img = img.resize((700, round(img.height * 700 / img.width)), Image.LANCZOS)
            img.save(gen_cover_file, "JPEG", quality=85, optimize=True, progressive=True)
            has_cover = True
        else:
            t = m["title"]
            page = env.get_template("cover.html").render(
                fonts=FONTS.as_uri(), color=cat["color"], cat=cat["name"], title=t, subtitle=m["subtitle"],
                title_en=m["title_en"], author=m["author"], site=site["title"], tsize=title_px(t, 64, 38, 14))
            has_cover = screenshot(page, 600, 900, gen_cover_file)
        if has_cover:
            make_og(env, m, cat, site, host, gen_cover_file, page_dir / "og.jpg")
    elif not (page_dir / "og.jpg").exists():
        make_og(env, m, cat, site, host, gen_cover_file, page_dir / "og.jpg")
    rec["cover"] = cover_key if has_cover else ""
    cover_for_book = user_cover or (gen_cover_file if has_cover else None)

    # २. EPUB (Word/ODT/Markdown बाट)
    if src:
        src_key = sha(BUILD_VERSION, src, yml or "", user_cover or "", ASSETS / "epub.css", m["license"],
                      m["title"], m["author"])
        if not epub.exists() or rec_old.get("epub_from") != src_key:
            print(f"  EPUB बनाउँदै: books/{key}.epub  ←  {src.name}", flush=True)
            make_epub(src, epub, m, cover_for_book if (user_cover or has_cover) else None)
            notes.append(f"EPUB बन्यो: books/{key}.epub")
            einfo = epub_info(epub)
        rec["epub_from"] = src_key
    if not epub.exists():
        raise FileNotFoundError("EPUB बनेन")
    # धेरै ठूला चित्र सानो बनाउने (EPUB र PDF दुवै हलुका हुन्छन्)
    b0, b1 = optimize_epub_images(epub)
    if b1 < b0 * 0.9:
        notes.append(f"books/{key}.epub: चित्रहरू {b0 / 1e6:.1f} MB बाट {b1 / 1e6:.1f} MB बनाइयो")
    # पहुँचयोग्यता सुधार (Ace जाँच) — पहिले नै ठीक भए फाइल छुँदैन
    alt_map = odt_alt_texts(src) if src and src.suffix.lower() == ".odt" else {}
    no_alt = fix_epub_a11y(epub, m["lang_tag"], alt_map)
    if no_alt:
        notes.append(f"books/{key}: {ne(no_alt)} वटा चित्रमा वर्णन (Alt Text) छैन — सजावटी मानियो। "
                     f"चित्रले अर्थ बोक्छ भने Word/LibreOffice मा चित्रमा right-click → Alt Text लेख्नुहोस्")
    m["epub_cover_name"] = einfo.get("cover_name")
    if not m["toc_from_epub"]:
        m["toc"] = einfo.get("toc", [])
    if src and not m["toc"]:
        notes.append(f"books/{key}: विषयसूची खाली छ — Word मा अध्यायका शीर्षकलाई 'Heading 1' शैली दिनुहोस्")

    # ३. PDF
    want_pdf = as_bool(y.get("pdf"), True)
    epub_hash = sha(epub)
    pdf_key = sha(BUILD_VERSION, epub_hash, ASSETS / "pdf.css", TEMPLATES / "pdf.html", cover_for_book or "",
                  m["title"], m["subtitle"], m["title_en"], m["author"], m["publisher"], m["year"], m["edition"],
                  m["isbn"], m["license"], m["page_abs"], m["doi"], ",".join(m["prelim"]), m["main_start"])
    # ODT/Word भएको पुस्तकको PDF सधैँ त्यही फाइलबाट A4 मा (EPUB बाट होइन)
    from_source = (src is not None and src.suffix.lower() in (".odt", ".docx")
                   and bool(shutil.which("soffice") or shutil.which("libreoffice")))
    if from_source:
        pdf_key = sha(BUILD_VERSION, "a4-source-2", src, cover_for_book or "")
    pdf_is_ours = pdf.exists() and rec_old.get("pdf") == sha(pdf)
    if pdf.exists() and not pdf_is_ours:
        rec["pdf_user"] = True               # आफैँले राखेको PDF — नछुने
    elif want_pdf:
        if not pdf.exists() or rec_old.get("pdf_from") != pdf_key:
            print(f"  PDF बनाउँदै:  books/{key}.pdf" + ("  (ODT/Word बाट A4)" if from_source else ""), flush=True)
            if from_source:
                make_pdf_from_source(src, pdf, cover_for_book)
            else:
                make_pdf(epub, pdf, m, cover_for_book, key)
            notes.append(f"PDF बन्यो: books/{key}.pdf")
        rec["pdf_from"] = pdf_key
        rec["pdf"] = sha(pdf)
    elif pdf_is_ours:
        pdf.unlink()
        notes.append(f"हटाइयो: books/{key}.pdf ('PDF: होइन' लेखिएकाले)")
    if pdf.exists():
        rec.setdefault("pages", rec_old.get("pages") if rec_old.get("pdf") == sha(pdf) else None)
        if not rec.get("pages"):
            rec["pages"] = page_count(pdf)
    new_manifest[key] = rec

    # ४. पृष्ठका लागि डाटा
    m.update(
        slug=stem, category=cat["folder"], cat_name=cat["name"], cat_en=cat["en"], color=cat["color"],
        cover=has_cover, cover_v=(rec.get("cover") or "0")[:8],
        read_url=f"reader.html?book={cat['folder']}/{stem}.epub",
        epub_url=f"books/{cat['folder']}/{stem}.epub", epub_size=human_size(epub.stat().st_size),
        pdf_url=f"books/{cat['folder']}/{stem}.pdf" if pdf.exists() else "",
        pdf_size=human_size(pdf.stat().st_size) if pdf.exists() else "",
        pages=rec.get("pages") or 0,
    )
    m["metaline"] = " · ".join(x for x in (m["publisher"], m["year"]) if x)
    m["search"] = " ".join([m["title"], m["subtitle"], m["title_en"], m["about"], m["year"], m["publisher"],
                            m["keywords"], cat["name"], cat["en"], stem])
    m["citation"] = citation(m)
    lic = escape(m["license"])
    m["license_html"] = Markup(re.sub(r"(https?://[^\s<]+[^\s<.,;)])", r'<a href="\1" rel="license">\1</a>', str(lic)))
    m["jsonld"] = Markup(jsonld(m, site))
    return m


def make_og(env, m, cat, site, host, cover, out):
    page = env.get_template("og.html").render(
        fonts=FONTS.as_uri(), color=cat["color"], cover=cover.as_uri() if cover and cover.exists() else "",
        cat=cat["en"], title=m["title"], tsize=title_px(m["title"], 62, 40, 16), subtitle=m["subtitle"] or m["title_en"],
        author=m["author"], site=site["title_en"], host=host + urlparse(site["url"]).path.rstrip("/"))
    screenshot(page, 1200, 630, out)


def book_text_lang(path):
    """पुस्तककै पाठ (.odt/.docx/.epub) पढेर भाषा चिन्ने — 'ne', 'en' वा स्पष्ट नभए None।"""
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            ext = path.suffix.lower()
            if ext == ".odt":
                parts = ["content.xml"]
            elif ext == ".docx":
                parts = ["word/document.xml"]
            else:
                parts = [n for n in names if n.lower().endswith((".xhtml", ".html", ".htm"))]
            out, size = [], 0
            for n in parts:
                if n not in names or size > 200000:  # भाषा चिन्न यति पाठ पुग्छ
                    continue
                root = etree.fromstring(z.read(n), etree.XMLParser(recover=True, huge_tree=True, resolve_entities=False))
                if root is None:
                    continue
                for el in root.iter():
                    if not isinstance(el.tag, str) or etree.QName(el).localname in ("style", "script", "binary-data"):
                        continue
                    for t in (el.text, el.tail):
                        if t and t.strip():
                            out.append(t)
                            size += len(t)
            text = " ".join(out)
        return detect_lang(re.sub(r"https?://\S+", " ", text))
    except Exception:  # पाठ पढ्न नमिले शीर्षक र विवरणबाट अनुमान गरिन्छ
        return None


def merge_meta(cat, stem, y, einfo, site, book_file=None):
    title = clean(y.get("title")) or clean(einfo.get("title")) or stem.replace("-", " ")
    author = clean(y.get("author")) or clean(einfo.get("author"))
    year = clean(y.get("year"))
    if not year and einfo.get("date"):
        mt = re.match(r"\d{4}", einfo["date"].translate(EN_DIGITS))
        year = ne(mt.group(0)) if mt else ""
    language = clean(y.get("language"))
    if not language:
        el = (einfo.get("language") or "").split("-")[0].lower()
        head = (clean(y.get("title")) + " " + clean(y.get("subtitle"))).strip() or clean(einfo.get("title"))
        # शीर्षक देवनागरीमा मात्र भए नेपाली; रोमनमा मात्र भए परिचय पनि हेर्ने (परिचय गल्तीले अर्को पुस्तकको हुन सक्छ)
        by_text = book_text_lang(book_file) if book_file else None
        if by_text and el not in ("lif", "hi"):
            guess = by_text  # पुस्तकको पाठ नै सबैभन्दा भरपर्दो
        elif el in LANG_EN:
            guess = el
        elif DEVA.search(head) and not LATIN.search(head):
            guess = "ne"
        else:
            guess = detect_lang(head + " " + " ".join(clean(y.get(k)) for k in ("about",))
                                + " " + clean(einfo.get("description")))
        language = {"en": "English"}.get(guess, LANG_EN.get(guess) if guess and guess != "ne" else "नेपाली")
    lang_code = LANG_CODES.get(language.lower(), "ne")
    # लेखकको नाम नलेखिए: नेपाली पुस्तकमा नेपाली नाम, अरू भाषाका पुस्तकमा अङ्ग्रेजी नाम (site.yml)
    if not author:
        author = site["author"] if lang_code == "ne" else (site.get("author_en") or site["author"])
    elif lang_code != "ne" and DEVA.search(author) and not LATIN.search(author) and author == site["author"]:
        author = site.get("author_en") or author
    about_full = clean(y.get("about")) or clean(einfo.get("description"))
    about_one = re.sub(r"\s+", " ", about_full)
    # अर्को पुस्तकको परिचय कपी भएको छ कि? (फारम पुरानै मानले भरिँदा हुने गल्ती)
    if about_one:
        other = SEEN_ABOUT.setdefault(about_one, stem)
        if other != stem:
            notes.append(f"{stem}: परिचय '{other}' पुस्तकको परिचयसँग ठ्याक्कै उस्तै छ — "
                         f"विवरण फाइल ({stem}.yml) मा यस पुस्तकको आफ्नै परिचय लेख्नुहोस्।")
    isbn = clean(y.get("isbn"))
    order = y.get("order")
    try:
        order = int(str(order).translate(EN_DIGITS)) if order not in (None, "") else None
    except ValueError:
        order = None
    m = {
        "title": title, "subtitle": clean(y.get("subtitle")),
        # अङ्ग्रेजी शीर्षक नेपाली पुस्तकका लागि मात्र (अङ्ग्रेजी पुस्तकमा दोहोरो देखिन्छ)
        "title_en": clean(y.get("title_en")) if lang_code == "ne" else "",
        "author": author, "year": year, "publisher": clean(y.get("publisher")) or clean(einfo.get("publisher")),
        "edition": clean(y.get("edition")), "isbn": isbn,
        "doi": re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", clean(y.get("doi")), flags=re.I), "language": language, "lang_code": lang_code,
        "lang_tag": "ne-NP" if lang_code == "ne" else lang_code,
        "language_en": LANG_EN.get(lang_code, language),
        "keywords": clean(y.get("keywords")), "about": about_one, "about_full": about_full,
        "license": clean(y.get("license")) or site["license"], "order": order,
        "draft": as_bool(y.get("draft"), False), "toc": [], "toc_from_epub": False,
        "prelim": [t.strip() for t in re.split(r"[,،;\n]", clean(y.get("prelim"))) if t.strip()],
        "main_start": clean(y.get("main_start")),
        "page_abs": f"{site['url']}book/{stem}/",
    }
    m["desc"] = (about_one[:155] + "…") if len(about_one) > 160 else (about_one or f"A book by {author} — {cat['en'] or cat['name']}")
    ys = re.sub(r"\D", "", year.translate(EN_DIGITS))
    if ys:
        yi = int(ys[:4])
        m["year_iso"] = str(yi - 57 if yi > date.today().year + 1 else yi)   # वि.सं. भए ई.सं. मा
    else:
        m["year_iso"] = ""
    return m


def citation(m):
    """APA-जस्तो उद्धरण, अङ्ग्रेजी विराम र शब्दसहित। अङ्ग्रेजी (रोमन) नाममा APA अनुसार नामका प्रथम अक्षर।"""
    a = re.sub(r"^(डा\.?|प्रा\.?|dr\.?|prof\.?)\s*", "", m["author"], flags=re.I).strip()
    parts = a.split()
    if len(parts) > 1 and "," not in a and LATIN.search(a) and not DEVA.search(a):
        inv = f"{parts[-1]}, " + " ".join(p[0].upper() + "." for p in parts[:-1])
    else:
        inv = f"{parts[-1]}, {' '.join(parts[:-1])}" if len(parts) > 1 and "," not in a else a
    en = m.get("lang_code") != "ne"
    t = m["title"]
    # उपशीर्षक: वाक्य (पूर्णविरामले टुङ्गिएको टिप्पणी) भए उद्धरणमा नराख्ने
    if m["subtitle"] and not m["subtitle"].rstrip().endswith((".", "।")):
        t += f": {m['subtitle']}"
    s = escape(inv) + escape(f" ({m['year']}). " if m["year"] else " (n.d.). ")
    s += Markup("<i>") + escape(t) + Markup("</i>")
    if m["edition"]:
        ed = m["edition"].translate(EN_DIGITS).strip()
        if en and ed.isdigit():
            n = int(ed)
            suf = "th" if 10 <= n % 100 <= 20 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
            ed = f"{n}{suf} ed."
        s += escape(f" ({ed if en else m['edition']})")
    if m["title_en"] and not en:
        s += escape(f" [{m['title_en']}]")
    s += escape(". ")
    if m["publisher"]:
        s += escape(f"{m['publisher']}. ")
    s += escape(f"https://doi.org/{m['doi']}" if m["doi"] else m["page_abs"])
    return Markup(s)


def jsonld(m, site):
    d = {"@context": "https://schema.org", "@type": "Book", "name": m["title"], "url": m["page_abs"],
         "author": {"@type": "Person", "name": m["author"]}, "inLanguage": m["lang_code"], "bookFormat": "https://schema.org/EBook",
         "isAccessibleForFree": True}
    if m["subtitle"]:
        d["alternativeHeadline"] = m["subtitle"]
    if m["year_iso"]:
        d["datePublished"] = m["year_iso"]
    if m["publisher"]:
        d["publisher"] = {"@type": "Organization", "name": m["publisher"]}
    if m["isbn"]:
        d["isbn"] = m["isbn"]
    if m["doi"]:
        d["sameAs"] = f"https://doi.org/{m['doi']}"
        d["identifier"] = {"@type": "PropertyValue", "propertyID": "DOI", "value": m["doi"]}
    if m["about"]:
        d["description"] = m["about"]
    if m["cover"]:
        d["image"] = m["page_abs"] + "cover.jpg"
    d["encoding"] = [{"@type": "MediaObject", "encodingFormat": "application/epub+zip", "contentUrl": site["url"] + m["epub_url"]}]
    if m["pdf_url"]:
        d["encoding"].append({"@type": "MediaObject", "encodingFormat": "application/pdf", "contentUrl": site["url"] + m["pdf_url"]})
    return json.dumps(d, ensure_ascii=False).replace("</", "<\\/")


def lang_rank(b):
    return {"ne": 0, "en": 1}.get(b["lang_code"], 2)


LANG_GROUPS = (("नेपाली पुस्तकहरू", "Nepali", "ne"), ("English Books", "English", "en"), ("Other Languages", "Other", "en"))


def lang_groups(books):
    """एउटा विधाका पुस्तकलाई भाषाअनुसार समूह बनाउने — नेपाली पहिले, अङ्ग्रेजी त्यसपछि।"""
    out = []
    for i, (label, en, tag) in enumerate(LANG_GROUPS):
        items = [b for b in books if lang_rank(b) == i]
        if items:
            out.append({"label": label, "en": en, "lang": tag, "books": items, "count": len(items)})
    return out


def write_readme(site, cats):
    L = [f"# {site['title']} | {site['title_en']}", "",
         f"📚 Read all books here → {site['url']}", "",
         f"📤 **[Add or update a book (पुस्तक थप्नुहोस्)]({site['url'].rstrip('/')}/upload.html)**", "",
         "> How to add books (in Nepali): [GUIDE.md](GUIDE.md). This README is generated automatically.", "",
         "## Books", ""]
    for c in cats:
        if not c["books"]:
            continue
        L.append(f"### {c['en']} ({c['name']})")
        L.append("")
        for g in c["groups"]:
            L += [f"#### {g['label']}", ""]
            for b in g["books"]:
                en = f" ({b['title_en']})" if b["title_en"] else ""
                line = (f"- **{b['title']}**{en}  \n  [📖 Read]({site['url']}{b['read_url']}) · "
                        f"[ℹ Details]({b['page_abs']}) · [⬇ EPUB]({site['url']}{b['epub_url']})")
                if b["pdf_url"]:
                    line += f" · [⬇ PDF]({site['url']}{b['pdf_url']})"
                L.append(line)
            L.append("")
    (ROOT / "README.md").write_text("\n".join(L), encoding="utf-8")


def write_sitemap(site, books):
    urls = [site["url"]] + [b["page_abs"] for b in books]
    body = "".join(f"  <url><loc>{html.escape(u)}</loc></url>\n" for u in urls)
    (ROOT / "sitemap.xml").write_text(
        f'<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n{body}</urlset>\n',
        encoding="utf-8")
    (ROOT / "robots.txt").write_text(f"User-agent: *\nAllow: /\nSitemap: {site['url']}sitemap.xml\n", encoding="utf-8")


def report(n_listed, n_draft):
    lines = [f"## लाइब्रेरी निर्माण", "", f"सूचीमा {n_listed} पुस्तक" + (f", {n_draft} ड्राफ्ट" if n_draft else "") + "।", ""]
    if not CHROME:
        lines.append("- ⚠ Chrome भेटिएन — आवरण र सेयर चित्र बनेनन्।")
    if errors:
        lines += ["### ❌ सच्याउनुपर्ने कुरा", ""] + [f"- {e}" for e in errors] + [""]
    if notes:
        lines += ["### ℹ जानकारी", ""] + [f"- {n}" for n in notes] + [""]
    text = "\n".join(lines)
    print(text)
    if os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as f:
            f.write(text + "\n")


if __name__ == "__main__":
    main()
    sys.exit(1 if errors else 0)
