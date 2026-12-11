"""ocr.py - read the words on a picture of a page, with the box each one sits in.

Lectern uses it for scanned PDFs: a page with no text layer is rendered to a
picture and handed to whichever engine this computer has -

    macOS      Apple's Vision, part of the operating system
    Windows    the OCR engine built into Windows 10 / 11
    anywhere   the tesseract program, when it is installed

Nothing leaves the computer. Every engine answers the same way:

    read_png(png) -> None                  no engine could run here
                     []                    it looked and the page is blank
                     [[line, ...], ...]    blocks (paragraphs) of lines, a line
                                           being [(word, x0, y0, x1, y1), ...]
                                           in pixels of the picture, top-left
                                           origin, in reading order

Results are kept in a small cache (one gzipped JSON file per document) so a
scanned book is only read once.
"""
from __future__ import annotations

import gzip
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys

CACHE_VERSION = 1
CACHE_KEEP = 40             # documents remembered; the oldest are dropped
MIN_CONF = 30               # tesseract: words it is less sure of than this are specks and smudges


# ------------------------------------------------------------------ layout
def _line_box(words):
    return (min(w[1] for w in words), min(w[2] for w in words),
            max(w[3] for w in words), max(w[4] for w in words))


def group_lines(lines):
    """Lines in reading order -> blocks (paragraphs). A new block starts where
    the gap above a line is clearly more than ordinary line spacing, or where
    the text jumps back up the page (the next column)."""
    lines = [ln for ln in lines if ln]
    if not lines:
        return []
    boxes = [_line_box(ln) for ln in lines]
    heights = sorted(b[3] - b[1] for b in boxes)
    h = max(1.0, heights[len(heights) // 2])
    blocks = [[lines[0]]]
    for i in range(1, len(lines)):
        prev, cur = boxes[i - 1], boxes[i]
        gap = cur[1] - prev[3]
        if gap > 0.75 * h or cur[1] < prev[1] - 0.5 * h:
            blocks.append([])
        blocks[-1].append(lines[i])
    return blocks


def split_line(text, x0, y0, x1, y1):
    """A line and only its own box: share the width out by character count.
    Used when an engine cannot say where each word is."""
    toks = text.split()
    if not toks:
        return []
    total = sum(len(t) for t in toks) + len(toks) - 1
    unit = (x1 - x0) / max(1, total)
    out, pos = [], 0
    for t in toks:
        out.append((t, x0 + pos * unit, y0, x0 + (pos + len(t)) * unit, y1))
        pos += len(t) + 1
    return out


def _png_size(png):
    if len(png) >= 24 and png[:8] == b"\x89PNG\r\n\x1a\n":
        return int.from_bytes(png[16:20], "big"), int.from_bytes(png[20:24], "big")
    return 0, 0


# ------------------------------------------------------------------- macOS
def _vision_available():
    if sys.platform != "darwin":
        return False
    try:
        import Vision  # noqa: F401
        from Foundation import NSData  # noqa: F401
        return True
    except Exception:
        return False


def _vision(png):
    if not _vision_available():
        return None
    import objc
    import Vision
    from Foundation import NSData
    width, height = _png_size(png)
    if not width or not height:
        return None
    lines = []
    with objc.autorelease_pool():
        data = NSData.dataWithBytes_length_(png, len(png))
        handler = Vision.VNImageRequestHandler.alloc().initWithData_options_(data, None)
        request = Vision.VNRecognizeTextRequest.alloc().init()
        try:
            request.setRecognitionLevel_(Vision.VNRequestTextRecognitionLevelAccurate)
            request.setUsesLanguageCorrection_(True)
        except Exception:
            pass
        ok = handler.performRequests_error_([request], None)
        if isinstance(ok, tuple):
            ok = ok[0]
        if not ok:
            return None

        def px(r):
            # Vision boxes are fractions of the picture, measured from the bottom-left
            x, y, w, h = float(r.origin.x), float(r.origin.y), float(r.size.width), float(r.size.height)
            return x * width, (1.0 - y - h) * height, (x + w) * width, (1.0 - y) * height

        for obs in (request.results() or []):
            cands = obs.topCandidates_(1)
            if not cands or not len(cands):
                continue
            cand = cands[0]
            text = str(cand.string())
            if not text.strip():
                continue
            lx0, ly0, lx1, ly1 = px(obs.boundingBox())
            words = []
            try:
                for m in re.finditer(r"\S+", text):
                    # NSString counts in UTF-16 units, Python in characters
                    loc = len(text[:m.start()].encode("utf-16-le")) // 2
                    length = len(m.group().encode("utf-16-le")) // 2
                    res = cand.boundingBoxForRange_error_((loc, length), None)
                    box = res[0] if isinstance(res, tuple) else res
                    if box is None:
                        raise ValueError("no box")
                    x0, y0, x1, y1 = px(box.boundingBox())
                    if x1 - x0 <= 0 or y1 - y0 <= 0:
                        raise ValueError("empty box")
                    words.append((m.group(), x0, y0, x1, y1))
                # an answer that puts every word of a line on the whole line is no answer
                if len(words) > 1 and all(w[3] - w[1] >= 0.95 * (lx1 - lx0) for w in words):
                    raise ValueError("line boxes only")
            except Exception:
                words = split_line(text, lx0, ly0, lx1, ly1)
            if words:
                lines.append(words)
    return group_lines(lines)


# ----------------------------------------------------------------- Windows
def _winrt():
    if os.name != "nt":
        return None
    try:
        from winrt.windows.graphics.imaging import BitmapDecoder
        from winrt.windows.media.ocr import OcrEngine
        from winrt.windows.storage.streams import DataWriter, InMemoryRandomAccessStream
    except Exception:
        try:
            from winsdk.windows.graphics.imaging import BitmapDecoder
            from winsdk.windows.media.ocr import OcrEngine
            from winsdk.windows.storage.streams import DataWriter, InMemoryRandomAccessStream
        except Exception:
            return None
    return BitmapDecoder, OcrEngine, DataWriter, InMemoryRandomAccessStream


def _windows_available():
    mods = _winrt()
    if not mods:
        return False
    try:
        return mods[1].try_create_from_user_profile_languages() is not None
    except Exception:
        return False


def _windows(png):
    mods = _winrt()
    if not mods:
        return None
    BitmapDecoder, OcrEngine, DataWriter, InMemoryRandomAccessStream = mods
    import asyncio

    async def run():
        stream = InMemoryRandomAccessStream()
        writer = DataWriter(stream.get_output_stream_at(0))
        writer.write_bytes(png)
        await writer.store_async()
        await writer.flush_async()
        stream.seek(0)
        decoder = await BitmapDecoder.create_async(stream)
        bitmap = await decoder.get_software_bitmap_async()
        engine = OcrEngine.try_create_from_user_profile_languages()
        if engine is None:
            return None                 # no OCR language pack installed
        result = await engine.recognize_async(bitmap)
        lines = []
        for line in result.lines:
            words = []
            for w in line.words:
                t = str(w.text).strip()
                r = w.bounding_rect
                if t:
                    words.append((t, float(r.x), float(r.y), float(r.x + r.width), float(r.y + r.height)))
            if words:
                lines.append(words)
        return lines

    try:
        lines = asyncio.run(run())
    except Exception:
        return None
    return None if lines is None else group_lines(lines)


# --------------------------------------------------------------- tesseract
_TESS_BROKEN = ""       # once tesseract has failed to run, why


def tesseract_bin():
    """Apps started from Finder get a bare PATH, so the usual places are tried too."""
    found = shutil.which("tesseract")
    if found:
        return found
    for cand in ("/opt/homebrew/bin/tesseract", "/usr/local/bin/tesseract",
                 r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                 r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"):
        if os.path.exists(cand):
            return cand
    return ""


def parse_tsv(tsv):
    """tesseract's TSV -> blocks of lines of words. Its own block / paragraph /
    line numbers are the layout."""
    blocks, key_block, key_line = [], None, None
    for row in tsv.splitlines()[1:]:
        f = row.split("\t")
        if len(f) < 12 or f[0] != "5":
            continue
        text = f[11].strip()
        try:
            conf = float(f[10])
            x, y, w, h = int(f[6]), int(f[7]), int(f[8]), int(f[9])
        except ValueError:
            continue
        if not text or conf < MIN_CONF or w <= 0 or h <= 0:
            continue
        kb, kl = (f[2], f[3]), (f[2], f[3], f[4])
        if kb != key_block:
            blocks.append([])
            key_block, key_line = kb, None
        if kl != key_line:
            blocks[-1].append([])
            key_line = kl
        blocks[-1][-1].append((text, float(x), float(y), float(x + w), float(y + h)))
    return blocks


def _tesseract(png):
    global _TESS_BROKEN
    if _TESS_BROKEN:
        return None
    tess = tesseract_bin()
    if not tess:
        return None
    # Several pages are read at once, one tesseract each. Left alone each one
    # also starts a thread per core, and they spend their time fighting.
    kw = {"env": dict(os.environ, OMP_THREAD_LIMIT="1")}
    if os.name == "nt":
        kw["creationflags"] = 0x08000000        # no console window flashing up per page
    try:
        r = subprocess.run([tess, "stdin", "stdout", "--psm", "3", "tsv"], input=png,
                           capture_output=True, timeout=180, **kw)
    except subprocess.TimeoutExpired:
        return None                             # one slow page; the engine is fine
    except Exception as ex:
        _TESS_BROKEN = f"could not run it: {ex}"
        return None
    if r.returncode != 0:
        err = r.stderr.decode("utf-8", "ignore").strip().splitlines()
        _TESS_BROKEN = f"exit {r.returncode} - {err[-1] if err else 'no message'}"
        return None
    return parse_tsv(r.stdout.decode("utf-8", "ignore"))


# ----------------------------------------------------------------- engines
# (id, name shown to the user, can it run here, read one picture, pages at once)
ENGINES = [
    ("vision", "Apple Vision", _vision_available, _vision, 1),
    ("windows", "Windows OCR", _windows_available, _windows, 1),
    ("tesseract", "Tesseract", lambda: bool(tesseract_bin()) and not _TESS_BROKEN, _tesseract,
     max(1, min(4, (os.cpu_count() or 2) - 1))),
]


def engine():
    """The first engine that can run on this computer: (id, name, read, pages at once) or None."""
    for eid, name, available, read, par in ENGINES:
        try:
            if available():
                return eid, name, read, par
        except Exception:
            pass
    return None


def read_png(png):
    """See the top of the file. Tries each engine that can run until one answers."""
    for _eid, _name, available, read, _par in ENGINES:
        try:
            if not available():
                continue
            out = read(png)
        except Exception:
            out = None
        if out is not None:
            return out
    return None


def missing_hint():
    """What to tell someone whose computer has no engine."""
    if sys.platform == "darwin":
        return ("The built app carries Apple's own OCR. From source, delete the .venv-mac folder in app and "
                "start Lectern again so it is fetched, or install Tesseract (brew install tesseract).")
    if os.name == "nt":
        return ("Windows reads scans with its own OCR, which needs a language with OCR support installed "
                "(Settings > Time & language > Language & region). Or install Tesseract.")
    return "Install Tesseract (the tesseract-ocr package) and open the file again."


# ------------------------------------------------------------------- cache
def _cache_file(folder, path):
    st = os.stat(path)
    key = f"{os.path.abspath(path)}|{st.st_size}|{st.st_mtime_ns}".encode("utf-8", "surrogatepass")
    return os.path.join(folder, hashlib.sha1(key).hexdigest()[:24] + ".json.gz")


def cache_load(folder, path):
    """{page number: blocks in page points} read earlier for this exact file, or {}."""
    try:
        with gzip.open(_cache_file(folder, path), "rt", encoding="utf-8") as fh:
            data = json.load(fh)
        if data.get("v") != CACHE_VERSION:
            return {}
        return {int(k): v for k, v in data.get("pages", {}).items()}
    except Exception:
        return {}


def cache_save(folder, path, pages):
    """Write the lot (callers merge with cache_load first). Quietly does nothing
    if the folder cannot be written - the document is simply read again next time."""
    try:
        os.makedirs(folder, exist_ok=True)
        target = _cache_file(folder, path)
        tmp = target + ".part"
        with gzip.open(tmp, "wt", encoding="utf-8") as fh:
            json.dump({"v": CACHE_VERSION, "pages": {str(k): v for k, v in pages.items()}}, fh,
                      ensure_ascii=False, separators=(",", ":"))
        os.replace(tmp, target)
        old = sorted((os.path.join(folder, n) for n in os.listdir(folder) if n.endswith(".json.gz")),
                     key=os.path.getmtime, reverse=True)
        for p in old[CACHE_KEEP:]:
            try:
                os.remove(p)
            except OSError:
                pass
        return True
    except Exception:
        return False


def to_points(blocks, scale):
    """Pixel boxes -> page points (scale = pixels per point), rounded for the cache."""
    return [[[[w[0], round(w[1] / scale, 1), round(w[2] / scale, 1), round(w[3] / scale, 1), round(w[4] / scale, 1)]
              for w in line] for line in block] for block in blocks]


# --------------------------------------------------------------- self-test
def selftest_checks(check):
    """Adds this module's checks to the app's self-test (the engine-free parts;
    the app tests the real engine on a page of its own)."""
    a = [("One", 10, 10, 40, 22), ("line", 45, 10, 80, 22)]
    b = [("two.", 10, 26, 40, 38)]
    c = [("New", 10, 70, 40, 82), ("paragraph.", 45, 70, 120, 82)]
    col = [("Next", 200, 10, 240, 22), ("column.", 245, 10, 300, 22)]
    check("ocr: lines grouped into paragraphs and columns", group_lines([a, b, c, col]) == [[a, b], [c], [col]])
    sp = split_line("ab cde f", 0, 0, 80, 10)
    check("ocr: a line shared out between its words", [w[0] for w in sp] == ["ab", "cde", "f"]
          and sp[0][1] == 0 and abs(sp[1][1] - 30) < 1e-6 and abs(sp[2][3] - 80) < 1e-6, str(sp))
    tsv = ("level\tpage_num\tblock_num\tpar_num\tline_num\tword_num\tleft\ttop\twidth\theight\tconf\ttext\n"
           "1\t1\t0\t0\t0\t0\t0\t0\t800\t900\t-1\t\n"
           "5\t1\t1\t1\t1\t1\t10\t10\t30\t12\t96.1\tOne\n"
           "5\t1\t1\t1\t1\t2\t45\t10\t35\t12\t12.0\t~~\n"
           "5\t1\t1\t1\t2\t1\t10\t26\t30\t12\t91\ttwo.\n"
           "5\t1\t2\t1\t1\t1\t10\t70\t30\t12\t88\tNew\n")
    check("ocr: tesseract output parsed, smudges dropped", parse_tsv(tsv) ==
          [[[("One", 10.0, 10.0, 40.0, 22.0)], [("two.", 10.0, 26.0, 40.0, 38.0)]], [[("New", 10.0, 70.0, 40.0, 82.0)]]],
          str(parse_tsv(tsv)))
    check("ocr: pixels to page points", to_points([[[("x", 100, 200, 300, 400)]]], 2.0) == [[[["x", 50.0, 100.0, 150.0, 200.0]]]])
