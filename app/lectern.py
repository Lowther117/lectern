"""Lectern - core: open a Word document, PDF, EPUB, HTML, Markdown or text
file as one stream of words with structure (headings, paragraphs, pages and,
for PDFs, the box every word sits in on the page).

    doc = load_document(path)      -> Document
    doc.text                        the whole document as plain text, one
                                    paragraph per line
    doc.blocks                      [(start, end, style)] over doc.text
    doc.toc                         [(level, title, char offset)]
    doc.pages                       PDF only: Page objects with word boxes
    doc.scan_pages                  PDF only: pages that are pictures of text
                                    and have not been read yet (ocr_pdf reads
                                    them; ocr.py is the engines)

The reading itself (voices, highlighting, RSVP) is readaloud.py, a module
shared between my apps. Settings live in lectern.json beside the app; anything you
save goes to Downloads unless you pick another default folder.

    python lectern.py selftest [--no-gui]
"""
from __future__ import annotations

import html
import json
import os
import re
import shutil
import sys
import tempfile
import threading
import time
import urllib.parse
import zipfile
from html.parser import HTMLParser
from xml.etree import ElementTree as ET

APP_NAME = "Lectern"
VERSION = "1.2.0"
SETTINGS_FILE = "lectern.json"
LOG_FILE = "lectern.log"
SUPPORTED = (".pdf", ".docx", ".docm", ".dotx", ".doc", ".rtf", ".odt", ".fodt", ".epub", ".mobi", ".azw", ".azw3", ".fb2",
             ".pptx", ".ppt", ".odp", ".xlsx", ".xls", ".ods", ".csv", ".tsv", ".eml", ".msg", ".srt", ".vtt",
             ".txt", ".md", ".markdown", ".html", ".htm", ".xhtml", ".json", ".xml", ".log")


# ------------------------------------------------------------------ folders
def writable(d):
    try:
        os.makedirs(d, exist_ok=True)
        p = os.path.join(d, ".write-test")
        with open(p, "w") as fh:
            fh.write("x")
        os.remove(p)
        return True
    except OSError:
        return False


def _user_data_dir():
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    elif sys.platform == "darwin":
        base = os.path.expanduser("~/Library/Application Support")
    else:
        base = os.environ.get("XDG_DATA_HOME") or os.path.expanduser("~/.local/share")
    return os.path.join(base, APP_NAME)


def _app_dir():
    """Settings and the log live beside the scripts / the exe; on macOS in the
    folder containing the .app. Per-user data folder if that is read-only."""
    if not getattr(sys, "frozen", False):
        return os.path.dirname(os.path.realpath(__file__))
    exe_dir = os.path.dirname(os.path.realpath(sys.executable))
    parts = exe_dir.split(os.sep)
    if (sys.platform == "darwin" and len(parts) >= 3 and parts[-1] == "MacOS"
            and parts[-2] == "Contents" and parts[-3].endswith(".app")):
        exe_dir = os.path.dirname(os.path.dirname(os.path.dirname(exe_dir)))
    if writable(exe_dir):
        return exe_dir
    fallback = _user_data_dir()
    return fallback if writable(fallback) else exe_dir


HERE = _app_dir()


def downloads_dir():
    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes
            buf = ctypes.c_wchar_p()

            class GUID(ctypes.Structure):
                _fields_ = [("Data1", wintypes.DWORD), ("Data2", wintypes.WORD), ("Data3", wintypes.WORD),
                            ("Data4", wintypes.BYTE * 8)]
            g = GUID(0x374DE290, 0x123F, 0x4565, (wintypes.BYTE * 8)(0x91, 0x64, 0x39, 0xC4, 0x92, 0x5E, 0x46, 0x7B))
            if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(g), 0, None, ctypes.byref(buf)) == 0:
                p = buf.value
                ctypes.windll.ole32.CoTaskMemFree(buf)
                if p and os.path.isdir(p):
                    return p
        except Exception:
            pass
    p = os.path.join(os.path.expanduser("~"), "Downloads")
    return p if os.path.isdir(p) else os.path.expanduser("~")


DEFAULTS = {
    "save_dir": "",
    "theme": "glass",
    "dark": True,
    "font_size": 14,
    "page_zoom": 1.0,
    "view": "auto",            # auto = page view for PDFs, text view for the rest
    "window": "",
    "recent": [],              # [{"path", "title", "word", "when"}]
    # read aloud / RSVP (shared keys with readaloud.py)
    "tts_voice": "",
    "tts_speed": 1.0,
    "tts_audio": True,
    "rsvp_wpm": 350,
    "rsvp_show": False,
    "read_autoadvance": True,
    "rsvp_font": 30,
}


def settings_path():
    return os.path.join(HERE, SETTINGS_FILE)


def load_settings():
    s = dict(DEFAULTS)
    try:
        with open(settings_path(), encoding="utf-8") as fh:
            data = json.load(fh)
        if isinstance(data, dict):
            s.update(data)
    except (OSError, ValueError):
        pass
    if not isinstance(s.get("recent"), list):
        s["recent"] = []
    return s


def save_settings(s):
    tmp = settings_path() + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(s, fh, indent=2)
    os.replace(tmp, settings_path())


def default_save_dir(s):
    d = s.get("save_dir") or ""
    return d if d and os.path.isdir(d) else downloads_dir()


def log_line(text):
    try:
        with open(os.path.join(HERE, LOG_FILE), "a", encoding="utf-8") as fh:
            fh.write(time.strftime("%Y-%m-%d %H:%M:%S  ") + text + "\n")
    except OSError:
        pass


def remember_recent(s, path, title, word):
    rec = [r for r in s.get("recent", []) if isinstance(r, dict) and r.get("path") != path]
    rec.insert(0, {"path": path, "title": title, "word": int(word or 0), "when": int(time.time())})
    s["recent"] = rec[:20]


def recent_entry(s, path):
    for r in s.get("recent", []):
        if isinstance(r, dict) and r.get("path") == path:
            return r
    return None


# ---------------------------------------------------------------- document
class Page:
    """One PDF page: size in points and every word's box, tied to doc.text."""
    __slots__ = ("number", "width", "height", "words", "start", "end")

    def __init__(self, number, width, height):
        self.number = number
        self.width = width
        self.height = height
        self.words = []         # [(rects [(x0, y0, x1, y1), ...], char start, char end)]
        self.start = 0          # char range of this page in doc.text
        self.end = 0

    def word_at(self, x, y):
        """Char offset of the word under a point in page coordinates."""
        for rects, a, b in self.words:
            for x0, y0, x1, y1 in rects:
                if x0 - 1 <= x <= x1 + 1 and y0 - 1 <= y <= y1 + 1:
                    return a
        return None

    def rects_for(self, start, end):
        """Boxes of the page words overlapping a char range."""
        out = []
        for rects, a, b in self.words:
            if a < end and b > start:
                out.extend(rects)
        return out


class Document:
    def __init__(self, path, kind):
        self.path = path
        self.kind = kind
        self.title = os.path.splitext(os.path.basename(path))[0] if path else ""
        self._parts = []        # the text is built as pieces and joined on demand - a 30,000-paragraph
        self._len = 0           # book must not copy a growing string on every paragraph
        self._text = ""
        self.blocks = []        # [(start, end, style)]
        self.toc = []           # [(level, title, char offset)]
        self.pages = []         # PDF only
        self.notes = []         # things worth telling the user
        self.scan_pages = []    # PDF only: page numbers with no text layer, still to be read by OCR
        self.ocr_pages = 0      # PDF only: pages whose words came from OCR

    # building
    @property
    def text(self):
        if len(self._parts) > 1:
            self._parts = ["".join(self._parts)]
        return self._parts[0] if self._parts else ""

    @text.setter
    def text(self, value):
        self._parts = [value] if value else []
        self._len = len(value)

    def add_block(self, text, style="p"):
        text = re.sub(r"[ \t\r\f\v]+", " ", text.replace("\n", " ")).strip()
        if not text:
            return None
        if self._len:
            self._parts.append("\n")
            self._len += 1
        start = self._len
        self._parts.append(text)
        self._len += len(text)
        self.blocks.append((start, self._len, style))
        return start

    def __len__(self):
        return self._len

    def add_heading(self, text, level):
        start = self.add_block(text, f"h{min(3, max(1, level))}")
        if start is not None:
            self.toc.append((level, text.strip()[:120], start))
        return start

    # queries
    def page_of_char(self, off):
        if not self.pages:
            return None
        lo, hi = 0, len(self.pages)
        while lo < hi:
            mid = (lo + hi) // 2
            if self.pages[mid].end <= off:
                lo = mid + 1
            else:
                hi = mid
        return self.pages[min(lo, len(self.pages) - 1)]

    def block_style_at(self, off):
        for a, b, st in self.blocks:
            if a <= off < b:
                return st
        return "p"

    @property
    def word_count(self):
        return len(re.findall(r"\S+", self.text))


def load_document(path):
    """Open anything: formats.open_any sniffs the first bytes, then falls back
    to the extension, and calls the loaders here or in formats.py."""
    import formats
    return formats.open_any(path)


# ---------------------------------------------------------------- text / md
def _read_text(path):
    with open(path, "rb") as fh:
        raw = fh.read()
    for enc in ("utf-8-sig", "utf-16", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def load_text(path):
    d = Document(path, "txt")
    for para in re.split(r"\n\s*\n", _read_text(path)):
        d.add_block(para)
    return d


def load_markdown(path):
    d = Document(path, "md")
    src = _read_text(path)
    in_code = False
    code = []
    for para in re.split(r"\n\s*\n", src):
        lines = para.split("\n")
        if in_code or para.lstrip().startswith("```"):
            for ln in lines:
                if ln.strip().startswith("```"):
                    if in_code:
                        d.add_block(" ".join(code), "mono")
                        code = []
                    in_code = not in_code
                else:
                    code.append(ln.strip())
            continue
        first = lines[0].lstrip()
        m = re.match(r"^(#{1,6})\s+(.*)$", first)
        if m and len(lines) == 1:
            d.add_heading(_md_inline(m.group(2)), len(m.group(1)))
            continue
        if len(lines) >= 2 and re.fullmatch(r"=+\s*", lines[1]):
            d.add_heading(_md_inline(first), 1)
            continue
        if len(lines) >= 2 and re.fullmatch(r"-+\s*", lines[1]):
            d.add_heading(_md_inline(first), 2)
            continue
        if all(re.match(r"^\s*([-*+]|\d+[.)])\s+", ln) for ln in lines if ln.strip()):
            for ln in lines:
                if ln.strip():
                    d.add_block(_md_inline(re.sub(r"^\s*([-*+]|\d+[.)])\s+", "", ln)), "li")
            continue
        if first.startswith(">"):
            d.add_block(_md_inline(" ".join(ln.lstrip().lstrip(">").strip() for ln in lines)), "quote")
            continue
        d.add_block(_md_inline(" ".join(ln.strip() for ln in lines)))
    if code:
        d.add_block(" ".join(code), "mono")
    return d


def _md_inline(t):
    t = re.sub(r"!\[([^\]]*)\]\([^)]*\)", r"\1", t)
    t = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", t)
    t = re.sub(r"(\*\*|__)(.+?)\1", r"\2", t)
    t = re.sub(r"(\*|_)(.+?)\1", r"\2", t)
    t = re.sub(r"`([^`]*)`", r"\1", t)
    return t.strip()


# ------------------------------------------------------------------- html
class _HtmlBlocks(HTMLParser):
    BLOCK = {"p", "div", "li", "blockquote", "pre", "h1", "h2", "h3", "h4", "h5", "h6", "tr", "td", "th", "dt", "dd",
             "section", "article", "header", "footer", "figcaption", "br", "hr", "table", "ul", "ol", "aside", "nav"}
    SKIP = {"script", "style", "head", "title", "noscript", "svg", "template"}

    def __init__(self, doc):
        super().__init__(convert_charrefs=True)
        self.doc = doc
        self.buf = []
        self.style = "p"
        self.skip = 0
        self.cell = []

    def _flush(self):
        text = "".join(self.buf)
        self.buf = []
        if not text.strip():
            return
        st = self.style
        if st.startswith("h"):
            self.doc.add_heading(text, int(st[1]))
        else:
            self.doc.add_block(text, st)

    def handle_starttag(self, tag, attrs):
        if tag in self.SKIP:
            self.skip += 1
            return
        if self.skip:
            return
        if tag in self.BLOCK:
            if tag == "td" or tag == "th":
                self.buf.append("  ")
                return
            if tag == "br":
                self.buf.append(" ")
                return
            self._flush()
            if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
                self.style = tag
            elif tag == "blockquote":
                self.style = "quote"
            elif tag == "pre":
                self.style = "mono"
            elif tag == "li":
                self.style = "li"
            elif tag in ("p", "div", "section", "article", "tr"):
                self.style = "p"

    def handle_endtag(self, tag):
        if tag in self.SKIP:
            self.skip = max(0, self.skip - 1)
            return
        if self.skip:
            return
        if tag in self.BLOCK and tag not in ("td", "th", "br"):
            self._flush()
            self.style = "p"

    def handle_data(self, data):
        if not self.skip:
            self.buf.append(data)

    def close(self):
        super().close()
        self._flush()


def _html_into(doc, src):
    p = _HtmlBlocks(doc)
    p.feed(src)
    p.close()


def load_html(path):
    d = Document(path, "html")
    src = _read_text(path)
    m = re.search(r"<title[^>]*>(.*?)</title>", src, re.S | re.I)
    if m:
        d.title = html.unescape(re.sub(r"\s+", " ", m.group(1))).strip() or d.title
    _html_into(d, src)
    return d


# ------------------------------------------------------------------- epub
def load_epub(path):
    d = Document(path, "epub")
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        opf_path = None
        try:
            root = ET.fromstring(z.read("META-INF/container.xml"))
            for el in root.iter():
                if el.tag.endswith("rootfile"):
                    opf_path = el.get("full-path")
                    break
        except Exception:
            pass
        if not opf_path:
            opf_path = next((n for n in names if n.lower().endswith(".opf")), None)
        if not opf_path:
            raise ValueError("not an EPUB (no .opf)")
        opf = ET.fromstring(z.read(opf_path))
        base = os.path.dirname(opf_path)
        ns = {"o": "http://www.idpf.org/2007/opf", "dc": "http://purl.org/dc/elements/1.1/"}
        t = opf.find(".//dc:title", ns)
        if t is not None and (t.text or "").strip():
            d.title = t.text.strip()
        items = {}
        for it in opf.iter():
            if it.tag.endswith("item") and it.get("id"):
                items[it.get("id")] = (it.get("href") or "", it.get("media-type") or "")
        spine = [it.get("idref") for it in opf.iter() if it.tag.endswith("itemref")]
        for idref in spine:
            href, mt = items.get(idref, ("", ""))
            if not href:
                continue
            full = (base + "/" + href if base else href).split("#")[0]
            full = os.path.normpath(full).replace("\\", "/")
            if full not in names:
                full = urllib.parse.unquote(full)      # hrefs are URLs: "Chapter%201.xhtml" is the file "Chapter 1.xhtml"
                if full not in names:
                    continue
            if "html" not in mt and not full.lower().endswith((".xhtml", ".html", ".htm")):
                continue
            try:
                src = z.read(full).decode("utf-8", errors="replace")
            except KeyError:
                continue
            _html_into(d, src)
    return d


# ------------------------------------------------------------------- docx
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _docx_para_text(p):
    """Text of a paragraph, honouring tabs/breaks, skipping deleted runs."""
    out = []

    def walk(el):
        tag = el.tag
        if tag == _W + "del" or tag == _W + "moveFrom":
            return
        if tag == _W + "t":
            out.append(el.text or "")
        elif tag == _W + "tab":
            out.append("\t")
        elif tag in (_W + "br", _W + "cr"):
            out.append(" ")
        elif tag == _W + "sym":
            out.append(" ")
        elif tag == _W + "footnoteReference" or tag == _W + "endnoteReference":
            return
        for ch in el:
            walk(ch)
    walk(p)
    return "".join(out)


def _docx_style(p):
    ppr = p.find(_W + "pPr")
    if ppr is None:
        return "p", 0
    ps = ppr.find(_W + "pStyle")
    name = (ps.get(_W + "val") if ps is not None else "") or ""
    low = name.lower().replace(" ", "")
    m = re.match(r"^(heading|berschrift|titre|titolo)(\d)$", low)
    if m:
        return "h", int(m.group(2))
    if low in ("title", "subtitle"):
        return "h", 1 if low == "title" else 2
    if "quote" in low:
        return "quote", 0
    if ppr.find(_W + "numPr") is not None or "list" in low:
        return "li", 0
    if low in ("code", "sourcecode", "htmlpreformatted", "plaintext"):
        return "mono", 0
    return "p", 0


def load_docx(path):
    d = Document(path, "docx")
    with zipfile.ZipFile(path) as z:
        try:
            core = ET.fromstring(z.read("docProps/core.xml"))
            for el in core.iter():
                if el.tag.endswith("}title") and (el.text or "").strip():
                    d.title = el.text.strip()
        except Exception:
            pass
        try:
            root = ET.fromstring(z.read("word/document.xml"))
        except KeyError:
            raise ValueError("not a Word .docx (word/document.xml missing)")
    body = root.find(_W + "body")
    if body is None:
        return d

    def do_para(p):
        text = _docx_para_text(p)
        style, lvl = _docx_style(p)
        if style == "h":
            d.add_heading(text, lvl)
        else:
            d.add_block(text, style)

    def under(el, tag):
        # el.iter(tag) without going into nested tables (those are read on their own)
        for ch in el:
            if ch.tag == _W + "tbl":
                continue
            if ch.tag == tag:
                yield ch
            yield from under(ch, tag)

    def nested_tables(el):
        for ch in el:
            if ch.tag == _W + "tbl":
                yield ch
            else:
                yield from nested_tables(ch)

    def do_table(tbl):
        for tr in under(tbl, _W + "tr"):
            cells = []
            for tc in tr.findall(_W + "tc"):
                ct = " ".join(_docx_para_text(p) for p in under(tc, _W + "p"))
                ct = re.sub(r"\s+", " ", ct).strip()
                if ct:
                    cells.append(ct)
            if cells:
                d.add_block(" | ".join(cells), "p")
            for sub in nested_tables(tr):      # a table inside a cell: its rows follow, once
                do_table(sub)

    def do_sdt(el):
        # every paragraph / table at any depth, but not again inside one already read
        for sub in el:
            if sub.tag == _W + "p":
                do_para(sub)
            elif sub.tag == _W + "tbl":
                do_table(sub)
            else:
                do_sdt(sub)

    for el in body:
        if el.tag == _W + "p":
            do_para(el)
        elif el.tag == _W + "tbl":
            do_table(el)
        elif el.tag == _W + "sdt":          # content controls wrap paragraphs
            do_sdt(el)
    return d


# -------------------------------------------------------------------- pdf
def have_pdf():
    try:
        import pymupdf  # noqa: F401
        return True
    except Exception:
        try:
            import fitz  # noqa: F401
            return True
        except Exception:
            return False


def _fitz():
    try:
        import pymupdf
        return pymupdf
    except Exception:
        import fitz
        return fitz


PDF_LOCK = threading.RLock()    # MuPDF is not thread-safe: opening, rendering and text extraction take turns
OCR_DPI = 200                   # scanned pages are rendered at this for reading...
OCR_MAX_SIDE = 3400             # ...but never bigger than this many pixels on the long side


def ocr_cache_dir():
    return os.path.join(HERE, "ocr-cache")


def _page_has_ink(page):
    """Is there anything on a page with no text layer? A picture counts at once;
    otherwise a thumbnail says whether the page is one flat colour."""
    try:
        if page.get_images():
            return True
        return not page.get_pixmap(dpi=24, alpha=False).is_unicolor
    except Exception:
        return True


def load_pdf(path):
    """Pages with a text layer are read from it. Pages without one (scans) take
    their words from what OCR read earlier, when that is in the cache; the rest
    are listed in doc.scan_pages for ocr_pdf() to read."""
    if not have_pdf():
        raise RuntimeError("PyMuPDF is not installed, so PDFs cannot be opened (the run/build scripts install it)")
    fitz = _fitz()
    d = Document(path, "pdf")
    try:
        import ocr
        cached = ocr.cache_load(ocr_cache_dir(), path)
    except Exception:
        cached = {}
    with PDF_LOCK:
        pdf = fitz.open(path)
        try:
            meta = pdf.metadata or {}
            if (meta.get("title") or "").strip():
                d.title = meta["title"].strip()
            toc_pages = {}
            try:
                for lvl, title, pno in pdf.get_toc():
                    if pno >= 1:
                        toc_pages.setdefault(pno - 1, []).append((lvl, title))
            except Exception:
                pass
            for pno in range(len(pdf)):
                page = pdf[pno]
                rect = page.rect
                pg = Page(pno, rect.width, rect.height)
                rot = page.rotation_matrix if getattr(page, "rotation", 0) else None
                pg.start = len(d) + (1 if len(d) else 0)
                for lvl, title in toc_pages.get(pno, []):
                    d.toc.append((lvl, title.strip()[:120], pg.start))
                words = page.get_text("words")      # x0, y0, x1, y1, word, block, line, wordno
                if not words:
                    if pno in cached:
                        # read by OCR before: same shape, boxes already as the page is shown
                        rot = None
                        d.ocr_pages += 1
                        try:
                            words = [(w[1], w[2], w[3], w[4], str(w[0]), bi, li, wi)
                                     for bi, block in enumerate(cached[pno])
                                     for li, line in enumerate(block) for wi, w in enumerate(line)]
                        except Exception:
                            words = []
                    elif _page_has_ink(page):
                        d.scan_pages.append(pno)
                # group into blocks and lines, in reading order
                words.sort(key=lambda w: (w[5], w[6], w[7]))
                cur_block = None
                cur_line = None
                para = []           # tokens of the current block
                pending = []        # per-token rects for the block

                def flush_block():
                    if not para:
                        return
                    start = d.add_block(" ".join(para), "p")
                    if start is None:
                        return
                    # tie every token back to its char range inside the block
                    off = start
                    for tok, rects in zip(para, pending):
                        pg.words.append((rects, off, off + len(tok)))
                        off += len(tok) + 1
                    para.clear()
                    pending.clear()

                for x0, y0, x1, y1, w, b, ln, wn in words:
                    w = w.strip()
                    if not w:
                        continue
                    new_line = (ln != cur_line) or (b != cur_block)
                    if rot is not None:           # word boxes come unrotated; the picture is rotated
                        rr = fitz.Rect(x0, y0, x1, y1) * rot
                        x0, y0, x1, y1 = rr.x0, rr.y0, rr.x1, rr.y1
                    r = (float(x0), float(y0), float(x1), float(y1))
                    if new_line and para and para[-1].endswith("-") and len(para[-1]) > 2 and w[:1].islower():
                        # hyphenated across lines: "exam-" + "ple" -> "example", two boxes
                        para[-1] = para[-1][:-1] + w
                        pending[-1] = pending[-1] + [r]
                        cur_block, cur_line = b, ln
                        continue
                    if cur_block is not None and b != cur_block:
                        flush_block()
                    cur_block, cur_line = b, ln
                    para.append(w)
                    pending.append([r])
                flush_block()
                pg.end = len(d)
                d.pages.append(pg)
        finally:
            pdf.close()
    return d


def ocr_pdf(path, pages, progress=None, cancel=None):
    """Read scanned pages with this computer's OCR engine and keep what it finds
    in the cache, where load_pdf() picks it up. Returns (pages read, pages that
    could not be read, engine name). Meant for a thread of its own:
    progress(done, total) and cancel() are called from it."""
    import ocr
    from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
    eng = ocr.engine()
    if not eng or not pages:
        return 0, 0, eng[1] if eng else ""
    name, at_once = eng[1], eng[3]
    fitz = _fitz()
    folder = ocr_cache_dir()
    found, failed, since_save = {}, 0, 0
    todo = list(pages)
    total = len(todo)

    def save():
        merged = ocr.cache_load(folder, path)
        merged.update(found)
        ocr.cache_save(folder, path, merged)

    def render(pdf, pno):
        with PDF_LOCK:
            page = pdf[pno]
            long_side = max(page.rect.width, page.rect.height) or 1.0
            scale = min(OCR_DPI / 72.0, OCR_MAX_SIDE / long_side)
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            return pix.tobytes("png"), scale

    with PDF_LOCK:
        pdf = fitz.open(path)
    try:
        with ThreadPoolExecutor(max_workers=at_once) as pool:
            running = {}
            while todo or running:
                stop = bool(cancel and cancel())
                while todo and len(running) < at_once and not stop:
                    pno = todo.pop(0)
                    try:
                        png, scale = render(pdf, pno)
                    except Exception:
                        failed += 1
                        continue
                    running[pool.submit(ocr.read_png, png)] = (pno, scale)
                if not running:
                    break
                done, _ = wait(list(running), return_when=FIRST_COMPLETED)
                for fut in done:
                    pno, scale = running.pop(fut)
                    try:
                        blocks = fut.result()
                    except Exception:
                        blocks = None
                    if blocks is None:
                        failed += 1
                    else:
                        found[pno] = ocr.to_points(blocks, scale)
                        since_save += 1
                    if progress:
                        progress(len(found) + failed, total)
                if since_save >= 25:        # a long book survives a crash or a power cut
                    save()
                    since_save = 0
                if stop and not running:
                    break
    finally:
        with PDF_LOCK:
            pdf.close()
        if found:
            save()
    return len(found), failed, name


def scan_notes(doc):
    """What to tell the user about scanned pages that still have no words."""
    left = len(getattr(doc, "scan_pages", ()) or ())
    if not left:
        return []
    import ocr
    every = left == len(doc.pages)
    what = ("This PDF has no text layer (scanned pages)" if every
            else f"{left:,} of {len(doc.pages):,} pages have no text layer (scanned)")
    if not ocr.engine():
        return [f"{what}, and no OCR engine was found on this computer to read "
                f"{'it' if every else 'them'}.\n\n{ocr.missing_hint()}"]
    return [f"{what} and {'was' if every else 'were'} not read. Open the file again to read "
            f"{'it' if every else 'them'}."]


def render_pdf_page(path, pno, zoom, cache=None):
    """PPM bytes for tk.PhotoImage (no Pillow needed) and the pixel size."""
    fitz = _fitz()
    key = (path, pno, round(zoom, 3))
    if cache is not None and key in cache:
        return cache[key]
    with PDF_LOCK:
        pdf = fitz.open(path)
        try:
            page = pdf[pno]
            mat = fitz.Matrix(zoom, zoom)
            pix = page.get_pixmap(matrix=mat, alpha=False)
            data = pix.tobytes("ppm")
            out = (data, pix.width, pix.height)
        finally:
            pdf.close()
    if cache is not None:
        if len(cache) > 12:
            cache.pop(next(iter(cache)))
        cache[key] = out
    return out


# --------------------------------------------------------------- self-test
def _sample_docx(path):
    doc_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
               '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Sample Report</w:t></w:r></w:p>'
               '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Introduction</w:t></w:r></w:p>'
               '<w:p><w:r><w:t xml:space="preserve">This is the first </w:t></w:r><w:r><w:rPr><w:b/></w:rPr>'
               '<w:t>paragraph.</w:t></w:r><w:r><w:t xml:space="preserve"> It has two sentences.</w:t></w:r></w:p>'
               '<w:p><w:r><w:t>Deleted text follows: </w:t></w:r><w:del><w:r><w:delText>gone</w:delText></w:r></w:del>'
               '<w:ins><w:r><w:t>kept</w:t></w:r></w:ins></w:p>'
               '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Bullet one</w:t></w:r></w:p>'
               '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Cell B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
               '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Conclusion</w:t></w:r></w:p>'
               '<w:p><w:r><w:t>The end.</w:t></w:r></w:p>'
               '</w:body></w:document>')
    ct = ('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", doc_xml)


def _sample_epub(path):
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/epub+zip")
        z.writestr("META-INF/container.xml", '<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
                   '<rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>')
        z.writestr("OEBPS/content.opf", '<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="2.0" unique-identifier="id">'
                   '<metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Tiny Book</dc:title></metadata>'
                   '<manifest><item id="c1" href="c1.xhtml" media-type="application/xhtml+xml"/><item id="c2" href="c2.xhtml" media-type="application/xhtml+xml"/></manifest>'
                   '<spine><itemref idref="c1"/><itemref idref="c2"/></spine></package>')
        z.writestr("OEBPS/c1.xhtml", "<html><head><style>p{}</style></head><body><h1>Chapter One</h1><p>Hello <b>bold</b> world.</p></body></html>")
        z.writestr("OEBPS/c2.xhtml", "<html><body><h2>Two</h2><p>Second chapter here.</p><ul><li>item</li></ul></body></html>")


def selftest(with_gui=True):
    lines = [f"{APP_NAME} {VERSION} self-test", f"python {sys.version.split()[0]} on {sys.platform}",
             f"app folder: {HERE}"]
    problems = []

    def check(name, cond, detail=""):
        lines.append(f"  [{'ok' if cond else 'FAIL'}] {name}" + (f" - {detail}" if detail and not cond else ""))
        if not cond:
            problems.append(name)

    tmp = tempfile.mkdtemp(prefix="lectern-selftest-")
    try:
        s = dict(DEFAULTS)
        remember_recent(s, "/a.pdf", "A", 12)
        remember_recent(s, "/b.docx", "B", 0)
        remember_recent(s, "/a.pdf", "A", 30)
        check("recent list: dedupe, newest first", [r["path"] for r in s["recent"]] == ["/a.pdf", "/b.docx"] and s["recent"][0]["word"] == 30)

        # docx
        dp = os.path.join(tmp, "s.docx")
        _sample_docx(dp)
        d = load_docx(dp)
        check("docx: title/headings in toc", [t for _, t, _ in d.toc] == ["Sample Report", "Introduction", "Conclusion"], str(d.toc))
        check("docx: runs joined, tracked deletion dropped, insertion kept",
              "This is the first paragraph. It has two sentences." in d.text and "Deleted text follows: kept" in d.text and "gone" not in d.text, repr(d.text))
        check("docx: list + table rows", any(st == "li" for _, _, st in d.blocks) and "Cell A | Cell B" in d.text, repr(d.text))
        check("docx: one paragraph per line", d.text.count("\n") == 7, str(d.text.count("\n")))
        check("docx: generic loader dispatch", load_document(dp).text == d.text)

        # text + markdown
        tp = os.path.join(tmp, "t.md")
        with open(tp, "w", encoding="utf-8") as fh:
            fh.write("# Heading\n\nSome *emphasis* and a [link](http://x).\n\n- one\n- two\n\n> quoted\n\n```\ncode here\n```\n")
        d = load_document(tp)
        check("markdown: heading, inline stripped, list, quote, code",
              d.toc and d.toc[0][1] == "Heading" and "Some emphasis and a link." in d.text and
              [st for _, _, st in d.blocks] == ["h1", "p", "li", "li", "quote", "mono"], str(d.blocks) + repr(d.text))
        tp2 = os.path.join(tmp, "t.txt")
        with open(tp2, "wb") as fh:
            fh.write(b"Para one\nstill one.\n\nPara two \x93quoted\x94.")
        d = load_document(tp2)
        check("text: paragraphs by blank line, cp1252 fallback", d.text == "Para one still one.\nPara two “quoted”.", repr(d.text))

        # epub + html
        ep = os.path.join(tmp, "b.epub")
        _sample_epub(ep)
        d = load_document(ep)
        check("epub: title, spine order, headings, style skipped",
              d.title == "Tiny Book" and d.text == "Chapter One\nHello bold world.\nTwo\nSecond chapter here.\nitem"
              and [t for _, t, _ in d.toc] == ["Chapter One", "Two"], repr(d.text))
        hp = os.path.join(tmp, "p.html")
        with open(hp, "w", encoding="utf-8") as fh:
            fh.write("<html><head><title>Page &amp; Title</title><script>var x=1;</script></head><body><h2>H</h2><p>One<br>two</p><div>Three</div></body></html>")
        d = load_document(hp)
        check("html: title unescaped, script skipped, blocks", d.title == "Page & Title" and d.text == "H\nOne two\nThree", repr(d.text))

        # pdf
        if have_pdf():
            fitz = _fitz()
            pp = os.path.join(tmp, "p.pdf")
            pdf = fitz.open()
            page = pdf.new_page()
            page.insert_text((72, 100), "Hello wonderful world of PDF read-", fontsize=14)
            page.insert_text((72, 120), "ing. Second sentence here.", fontsize=14)
            page2 = pdf.new_page()
            page2.insert_text((72, 100), "Page two text.", fontsize=14)
            pdf.set_toc([[1, "Start", 1], [1, "Second page", 2]])
            pdf.save(pp)
            pdf.close()
            d = load_document(pp)
            check("pdf: two pages, text in order", len(d.pages) == 2 and d.text.startswith("Hello wonderful world of PDF") and "Page two text." in d.text, repr(d.text))
            check("pdf: hyphen across lines joined with two boxes",
                  "reading." in d.text and any(len(r) == 2 and d.text[a:b] == "reading." for r, a, b in d.pages[0].words), repr(d.text))
            check("pdf: outline -> toc with page offsets", [t for _, t, _ in d.toc] == ["Start", "Second page"] and d.toc[1][2] == d.pages[1].start, str(d.toc))
            off = d.text.index("wonderful")
            pg = d.page_of_char(off)
            rects = pg.rects_for(off, off + 9)
            check("pdf: word box lookup both ways", pg.number == 0 and len(rects) == 1 and pg.word_at((rects[0][0] + rects[0][2]) / 2, (rects[0][1] + rects[0][3]) / 2) == off, str(rects))
            data, w, h = render_pdf_page(pp, 0, 1.0, {})
            check("pdf: page renders to PPM", data.startswith(b"P6") and w > 500 and h > 700, f"{w}x{h}")

            # scanned pages: page one again as a picture only, a page of real text, a blank page
            import ocr
            ocr.selftest_checks(check)
            true_words = {d.text[a:b]: r[0] for r, a, b in d.pages[0].words if len(r) == 1}
            sp = os.path.join(tmp, "scan.pdf")
            src = fitz.open(pp)
            png = src[0].get_pixmap(dpi=150, alpha=False).tobytes("png")
            src.close()
            pdf = fitz.open()
            page = pdf.new_page()
            page.insert_image(page.rect, stream=png)
            pdf.new_page().insert_text((72, 100), "Typed page here.", fontsize=14)
            pdf.new_page()
            pdf.save(sp)
            pdf.close()
            real_here, real_engines = HERE, list(ocr.ENGINES)
            globals()["HERE"] = tmp            # the OCR cache goes beside the settings
            try:
                d = load_pdf(sp)
                check("scan: picture page found, typed and blank pages left alone",
                      d.scan_pages == [0] and "Typed page here." in d.text and d.ocr_pages == 0, str(d.scan_pages))
                check("scan: unread pages are reported", len(scan_notes(d)) == 1 and not scan_notes(load_pdf(pp)))
                eng = ocr.engine()
                if eng:
                    # the real engine of this computer, on a clean page it must get right
                    n_read, n_failed, _ = ocr_pdf(sp, d.scan_pages)
                    d2 = load_pdf(sp)
                    want = ["Hello", "wonderful", "world", "Second", "sentence", "here."]
                    got = [w for w in want if w in d2.text.split()]
                    check(f"scan: {eng[1]} reads the page", n_read == 1 and not n_failed and len(got) >= 5
                          and not d2.scan_pages and d2.ocr_pages == 1, f"{n_read} {n_failed} {d2.text[:200]!r}")
                    hits = 0
                    for word in got:
                        off = d2.text.index(word)
                        rr = d2.pages[0].rects_for(off, off + len(word))
                        tx0, ty0, tx1, ty1 = true_words[word]
                        if rr and tx0 - 8 <= (rr[0][0] + rr[0][2]) / 2 <= tx1 + 8 and ty0 - 8 <= (rr[0][1] + rr[0][3]) / 2 <= ty1 + 8:
                            hits += 1
                    check(f"scan: {eng[1]} puts each word's box on the word", got and hits >= len(got) - 1,
                          f"{hits} of {len(got)}")
                    shutil.rmtree(ocr_cache_dir(), ignore_errors=True)
                else:
                    lines.append("  [info] no OCR engine on this computer - scanned PDFs get a warning instead")
                # the plumbing, with a stand-in engine that needs nothing installed
                calls = []

                def stand_in(png_bytes):
                    calls.append(len(png_bytes))
                    return [[[("Scanned", 150, 200, 300, 240), ("exam-", 320, 200, 420, 240)],
                             [("ple", 150, 250, 210, 290), ("text.", 230, 250, 330, 290)]],
                            [[("Second", 150, 400, 290, 440), ("block.", 310, 400, 430, 440)]]]
                ocr.ENGINES[:] = [("test", "Stand-in", lambda: True, stand_in, 2)]
                seen = []
                res = ocr_pdf(sp, [0], progress=lambda a, b: seen.append((a, b)))
                d3 = load_pdf(sp)
                check("scan: words, paragraphs and the hyphen join come through OCR",
                      res == (1, 0, "Stand-in") and seen == [(1, 1)] and d3.text == "Scanned example text.\nSecond block.\nTyped page here."
                      and d3.ocr_pages == 1 and not d3.scan_pages and not scan_notes(d3), repr((res, seen, d3.text)))
                off = d3.text.index("Scanned")
                rr = d3.pages[0].rects_for(off, off + 7)
                k = 72 / OCR_DPI
                check("scan: boxes scaled from the picture to the page", len(rr) == 1 and abs(rr[0][0] - 150 * k) < 0.2
                      and abs(rr[0][3] - 240 * k) < 0.2 and d3.pages[0].word_at(200 * k, 220 * k) == off, str(rr))
                load_pdf(sp)
                check("scan: read once, then from the cache", len(calls) == 1 and ocr_pdf(sp, d3.scan_pages)[0] == 0, str(calls))
                shutil.rmtree(ocr_cache_dir(), ignore_errors=True)
                check("scan: cancel reads nothing more", ocr_pdf(sp, [0], cancel=lambda: True)[0] == 0 and load_pdf(sp).scan_pages == [0])
                ocr.ENGINES[:] = []
                check("scan: no engine - says so, opens anyway", ocr_pdf(sp, [0]) == (0, 0, "")
                      and "no OCR engine" in scan_notes(load_pdf(sp))[0])
            finally:
                ocr.ENGINES[:] = real_engines
                globals()["HERE"] = real_here
        else:
            lines.append("  [info] PyMuPDF not installed - PDF checks skipped")

        # the long tail of formats
        import formats
        formats.selftest_checks(check, tmp)

        # the shared reading module
        import readaloud
        for k, (okk, why) in readaloud.selftest_checks(check).items():
            lines.append(f"  [info] voice engine {k}: {'available' if okk else 'not available - ' + why}")

        # save as audiobook (a stand-in voice; real ffmpeg when there is one)
        import audiobook
        audiobook.selftest_checks(check)

        if with_gui:
            real_here = HERE
            globals()["HERE"] = tmp
            try:
                import tkinter as tk
            except Exception as ex:
                lines.append(f"  [skip] GUI not tested: tkinter missing ({ex})")
                with_gui = False
        if with_gui:
            try:
                import theme
                root = tk.Tk()
                root.withdraw()
                import lectern_gui
                app = lectern_gui.App(root, settings=dict(DEFAULTS), autostart=False)
                for name in theme.ORDER:
                    app.set_theme(name)
                app.open_path(dp)
                def _count(parent=""):
                    return sum(1 + _count(c) for c in app.toc_tree.get_children(parent))
                check("gui: docx opens, text view, toc rows (Heading 2 nested)", app.doc is not None and app.view == "text"
                      and len(app.toc_tree.get_children()) == 2 and _count() == 3, f"{app.view} {_count()}")
                app.readbar.var_audio.set(False)
                app.readbar.var_rsvp.set(True)
                app.readbar._rsvp_toggled()
                app.readbar.play(2)
                root.update()
                check("gui: timer mode highlights word 3", app.hl is not None and app.hl.cur == 2, str(app.hl.cur if app.hl else None))
                app.readbar.stop()
                if have_pdf():
                    app.open_path(pp)
                    root.update()
                    check("gui: pdf opens in page view", app.view == "page" and app.page_no == 0, app.view)
                    app.readbar.play(0)
                    root.update()
                    app.readbar.stop()
                    app.set_view("text")
                    check("gui: pdf text view", app.view == "text")
                    # a scanned PDF: read on opening (stand-in engine), progress window, then the words
                    import ocr
                    from tkinter import messagebox as _mb
                    real_engines, real_warn, warned = list(ocr.ENGINES), _mb.showwarning, []
                    ocr.ENGINES[:] = [("test", "Stand-in", lambda: True,
                                       lambda png_bytes: [[[("Scanned", 150, 200, 300, 240), ("words", 320, 200, 420, 240)]]], 1)]
                    _mb.showwarning = lambda *a, **k: warned.append(a)
                    core_here = lectern_gui.core.HERE       # run from source, the window has its own copy of this module
                    lectern_gui.core.HERE = tmp
                    try:
                        app.open_path(sp)
                        started = app._scan is not None
                        end = time.time() + 30
                        while app._scan and time.time() < end:
                            root.update()
                            time.sleep(0.02)
                        check("gui: scanned pdf is read on opening and shown with its words",
                              started and not app._scan and not warned and app.doc.path == sp and app.doc.text.startswith("Scanned words")
                              and "read with Stand-in" in app.lbl_status.cget("text"),
                              f"{started} {warned} {app.lbl_status.cget('text')!r}")
                        app.open_path(sp)
                        check("gui: second opening needs no OCR", app._scan is None and app.doc.ocr_pages == 1)
                    finally:
                        ocr.ENGINES[:] = real_engines
                        _mb.showwarning = real_warn
                        lectern_gui.core.HERE = core_here
                # File > Save as audiobook, end to end, with a stand-in voice and the dialogs answered
                import audiobook
                if audiobook.find_ffmpeg():
                    import array
                    from tkinter import filedialog, messagebox

                    class _Tone(readaloud.Engine):
                        id, label = "edge", "Test tone"

                        @classmethod
                        def available(cls):
                            return True, ""

                        def voices(self):
                            return [("tone", "Tone")]

                        def synth(self, words, text, voice, speed):
                            return readaloud.Clip(array.array("h", [3000, -3000] * 2400).tobytes(), [])

                    app.open_path(dp)
                    root.update()
                    out = os.path.join(tmp, "book.m4b")
                    saved = (messagebox.askokcancel, messagebox.showerror, filedialog.asksaveasfilename)
                    errors = []
                    messagebox.askokcancel = lambda *a, **k: True
                    messagebox.showerror = lambda *a, **k: errors.append(a)
                    filedialog.asksaveasfilename = lambda *a, **k: out
                    rd = app.readbar.reader
                    rd.engines, rd.engine_order = {"edge": _Tone}, ("edge",)
                    try:
                        app.save_audiobook()
                        end = time.time() + 60
                        while app._book and time.time() < end:
                            root.update()
                            time.sleep(0.02)
                    finally:
                        messagebox.askokcancel, messagebox.showerror, filedialog.asksaveasfilename = saved
                    check("gui: Save as audiobook writes the file and says so", not app._book and not errors
                          and os.path.isfile(out) and os.path.getsize(out) > 1000
                          and "chapter" in app.lbl_status.cget("text"), f"{errors} {app.lbl_status.cget('text')!r}")
                app.destroy_for_test()
                root.destroy()
                check("gui: builds in all four themes", True)
            except tk.TclError as ex:
                lines.append(f"  [skip] GUI not tested: no display ({ex})")
            except Exception:
                import traceback
                check("gui: builds and opens documents", False, traceback.format_exc()[-800:])
            finally:
                globals()["HERE"] = real_here
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    ok = not problems
    lines.append("RESULT: OK" if ok else "RESULT: PROBLEMS FOUND - " + ", ".join(problems))
    return ok, "\n".join(lines)


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "selftest":
        ok, text = selftest(with_gui="--no-gui" not in sys.argv)
        print(text)
        sys.exit(0 if ok else 1)
    print(__doc__)
