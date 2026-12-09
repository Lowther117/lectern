"""audiobook - save a whole document as an audiobook file with chapters.

The same voices that read aloud are used: each sentence is synthesised by the
engine the read bar is set to (readaloud.py), the sound goes straight into
ffmpeg as it is made, and the result is one .m4b (AAC) whose chapters are the
document's own headings - the format Apple Books, VLC and most audiobook
players open, with a chapter list and a remembered position.

Nothing here touches the window: export() runs on a worker thread and reports
through a callback. No Tk, so the self-test can drive it.

    chapters = chapter_plan(toc, rdoc, title)      # [(title, first sentence)]
    export(rdoc, chapters, out_path, synth, title=..., progress=..., cancel=...)

ffmpeg comes from imageio-ffmpeg (baked into the built app), or from the PATH
or Homebrew when running from source.
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import time

import readaloud

RATE = readaloud.SAMPLE_RATE
PARAGRAPH_GAP = 0.35        # seconds of quiet after a paragraph
CHAPTER_GAP = 0.9           # ...and before a new chapter's heading
SENTENCE_GAP = 0.12
BITRATE = "64k"             # mono speech: clean at this, about 29 MB an hour
TRIES = 4                   # a sentence that fails is tried again this many times
SPOKEN_WPM = 165            # for the estimate only


class Cancelled(Exception):
    pass


class ExportError(Exception):
    pass


# ---------------------------------------------------------------- ffmpeg
def find_ffmpeg():
    """Path of an ffmpeg that can be run, or ''."""
    try:
        import imageio_ffmpeg
        exe = imageio_ffmpeg.get_ffmpeg_exe()
        if exe and os.path.isfile(exe):
            return exe
    except Exception:
        pass
    exe = shutil.which("ffmpeg")
    if exe:
        return exe
    for p in ("/opt/homebrew/bin/ffmpeg", "/usr/local/bin/ffmpeg"):
        if os.path.isfile(p):
            return p
    return ""


def _popen_kwargs():
    """No console window flashing up on Windows."""
    if os.name == "nt":
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        return {"startupinfo": si, "creationflags": 0x08000000}
    return {}


# -------------------------------------------------------------- chapters
def chapter_plan(toc, rdoc, title=""):
    """[(chapter title, index of its first sentence)] from a document's
    headings ([(level, title, char offset)]). Headings that land on the same
    sentence are merged (the deepest name wins, as it is the one read next);
    text before the first heading becomes a chapter named after the document.
    A document with no headings is one chapter."""
    if not rdoc or not rdoc.sentences:
        return []
    marks = {}
    for _lvl, name, off in toc or []:
        name = re.sub(r"\s+", " ", str(name or "")).strip()
        if not name:
            continue
        s = rdoc.words[rdoc.word_at_char(max(0, int(off)))].sent
        marks[s] = name
    plan = sorted((s, name) for s, name in marks.items())
    if not plan or plan[0][0] > 0:
        plan.insert(0, (0, (title or "Beginning").strip() or "Beginning"))
    return [(name, s) for s, name in plan]


def estimate_seconds(rdoc, speed=1.0):
    """Roughly how long the finished audiobook will run."""
    try:
        speed = max(0.5, min(2.0, float(speed)))
    except (TypeError, ValueError):
        speed = 1.0
    return len(rdoc.words) / (SPOKEN_WPM * speed) * 60 if rdoc else 0.0


def hms(seconds):
    seconds = int(max(0, seconds))
    h, m = seconds // 3600, seconds % 3600 // 60
    return f"{h} h {m:02d} min" if h else f"{m} min" if m else f"{seconds} s"


def _meta_escape(s):
    return re.sub(r"([=;#\\\n])", r"\\\1", str(s))


def _metadata(title, author, chapters_ms, total_ms):
    """An FFMETADATA file: the title and one [CHAPTER] per (name, start ms)."""
    lines = [";FFMETADATA1", "title=" + _meta_escape(title), "album=" + _meta_escape(title),
             "genre=Audiobook"]
    if author:
        lines += ["artist=" + _meta_escape(author), "album_artist=" + _meta_escape(author)]
    for i, (name, start) in enumerate(chapters_ms):
        end = chapters_ms[i + 1][1] if i + 1 < len(chapters_ms) else total_ms
        lines += ["[CHAPTER]", "TIMEBASE=1/1000", f"START={int(start)}", f"END={int(max(end, start + 1))}",
                  "title=" + _meta_escape(name)]
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------- export
def export(rdoc, chapters, out_path, synth, title="", author="", progress=None, cancel=None,
           ffmpeg=None, sleep=time.sleep):
    """Write rdoc to out_path as an audiobook. Returns (seconds of audio, chapters written).

    synth(words, text) -> readaloud.Clip (mono 16-bit PCM at readaloud.SAMPLE_RATE);
    the caller binds the engine, voice and speed. progress(done sentences, total,
    seconds of audio so far) is called after every sentence. cancel() returning
    true stops the run: Cancelled is raised and nothing is left behind.
    Raises ExportError with a message fit to show."""
    ffmpeg = ffmpeg or find_ffmpeg()
    if not ffmpeg:
        raise ExportError("ffmpeg was not found, and it is what writes the audiobook file. The built app "
                          "carries its own; from source, install it (Mac: brew install ffmpeg) or "
                          "pip install imageio-ffmpeg.")
    if not rdoc or not rdoc.sentences:
        raise ExportError("There is nothing to read in this document.")
    progress = progress or (lambda *a: None)
    cancel = cancel or (lambda: False)
    starts = {s: name for name, s in chapters}
    out_dir = os.path.dirname(os.path.abspath(out_path)) or "."
    # beside the result, so the last step is a rename on one disk and never a half-copied file
    work = tempfile.mkdtemp(prefix=".lectern-audiobook-", dir=out_dir)
    raw = os.path.join(work, "audio.m4a")
    done_path = os.path.join(work, "book" + (os.path.splitext(out_path)[1] or ".m4b"))
    proc = None
    try:
        errlog = open(os.path.join(work, "ffmpeg.log"), "w+", encoding="utf-8", errors="replace")
        proc = subprocess.Popen(
            [ffmpeg, "-hide_banner", "-loglevel", "error", "-y", "-f", "s16le", "-ar", str(RATE), "-ac", "1",
             "-i", "pipe:0", "-c:a", "aac", "-b:a", BITRATE, raw],
            stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=errlog, **_popen_kwargs())
        frames = 0                      # samples written so far
        marks = []                      # [(chapter name, start ms)]

        def write(pcm):
            nonlocal frames
            try:
                proc.stdin.write(pcm)
            except (BrokenPipeError, OSError):
                errlog.seek(0)
                raise ExportError("ffmpeg stopped while writing the audio: "
                                  + (errlog.read().strip()[-300:] or "no reason given")) from None
            frames += len(pcm) // 2

        def quiet(seconds):
            write(b"\x00\x00" * int(RATE * seconds))

        total = len(rdoc.sentences)
        for n, sent in enumerate(rdoc.sentences):
            if cancel():
                raise Cancelled()
            if n in starts:
                if n:
                    quiet(CHAPTER_GAP)
                marks.append((starts[n], frames * 1000 // RATE))
            words = rdoc.words[sent.first:sent.last + 1]
            text = rdoc.speech_text(sent)
            if words and re.search(r"\w", text):
                clip, err = None, None
                for attempt in range(TRIES):
                    try:
                        clip = synth(words, text)
                        break
                    except Exception as e:      # an engine can fail in any way it likes
                        err = e
                        if cancel():
                            raise Cancelled() from None
                        if attempt + 1 < TRIES:
                            sleep(1.5 * (attempt + 1) ** 2)     # the online voices drop the odd request
                if clip is None:
                    raise ExportError(f"The voice failed on sentence {n + 1:,} of {total:,} and "
                                      f"{TRIES} tries did not get past it: {err}")
                pcm = clip.pcm[:len(clip.pcm) // 2 * 2]
                if pcm:
                    write(pcm)
                    quiet(PARAGRAPH_GAP if words[-1].pause == "paragraph" else SENTENCE_GAP)
            progress(n + 1, total, frames / RATE)

        proc.stdin.close()
        if proc.wait() != 0 or not os.path.isfile(raw) or not os.path.getsize(raw):
            errlog.seek(0)
            raise ExportError("ffmpeg could not write the audio: " + (errlog.read().strip()[-300:] or "no reason given"))
        proc = None
        if not frames:
            raise ExportError("The voice produced no sound for this document.")

        meta = os.path.join(work, "chapters.txt")
        with open(meta, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(_metadata(title or "Audiobook", author, marks, frames * 1000 // RATE))
        r = subprocess.run(
            [ffmpeg, "-hide_banner", "-loglevel", "error", "-y", "-i", raw, "-f", "ffmetadata", "-i", meta,
             "-map", "0:a", "-map_metadata", "1", "-map_chapters", "1", "-c", "copy",
             "-movflags", "+faststart", "-f", "ipod", done_path],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE, **_popen_kwargs())
        if r.returncode != 0 or not os.path.isfile(done_path):
            raise ExportError("ffmpeg could not add the chapters: "
                              + (r.stderr.decode("utf-8", "replace").strip()[-300:] or "no reason given"))
        os.replace(done_path, out_path)
        return frames / RATE, len(marks)
    finally:
        if proc is not None:
            try:
                proc.stdin.close()
            except Exception:
                pass
            try:
                proc.kill()
                proc.wait(timeout=10)
            except Exception:
                pass
        try:
            errlog.close()
        except Exception:
            pass
        shutil.rmtree(work, ignore_errors=True)


def synth_with(reader):
    """synth(words, text) bound to the voice and speed the read bar is set to, on an engine
    of its own - so a sentence being played and one being saved never share a model call.
    Returns (synth, engine label, voice id, speed, close)."""
    eid, vid = reader.voice()
    speed = reader.speed()
    engine = reader.engines[eid](reader.log)

    def synth(words, text):
        return engine.synth(words, text, vid, speed)
    return synth, reader.engines[eid].label, vid, speed, engine.close


# -------------------------------------------------------------- self-test
def selftest_checks(check):
    """Adds this module's checks to the app's self-test. Uses a stand-in voice (a tone
    per sentence), so it needs ffmpeg but no voice model."""
    import array
    import math
    text = ("The Title\nFirst part\nOne sentence here. And a second one.\n"
            "Second part\nA paragraph in part two.\nAnother paragraph; it = odd # title text.")
    rdoc = readaloud.tokenize(text)
    toc = [(1, "The Title", 0), (2, "First part", text.index("First part")),
           (2, "Second; part = #2", text.index("Second part"))]
    plan = chapter_plan(toc, rdoc, "Doc")
    check("audiobook: chapters from headings", [n for n, _ in plan] == ["The Title", "First part", "Second; part = #2"]
          and plan[0][1] == 0 and plan[1][1] < plan[2][1], repr(plan))
    check("audiobook: no headings -> one chapter named after the document",
          chapter_plan([], rdoc, "Doc") == [("Doc", 0)])
    late = chapter_plan([(1, "Later", text.index("Second part"))], rdoc, "Doc")
    check("audiobook: text before the first heading gets a chapter", [n for n, _ in late] == ["Doc", "Later"], repr(late))

    ff = find_ffmpeg()
    if not ff:
        check("audiobook: ffmpeg (skipped - none on this machine)", True)
        return
    tone = array.array("h", (int(8000 * math.sin(i * 0.2)) for i in range(RATE // 2))).tobytes()
    fails = {"n": 0}

    def synth(words, text):
        if "second one" in text and fails["n"] < 2:
            fails["n"] += 1
            raise RuntimeError("dropped")
        return readaloud.Clip(tone, [])

    tmp = tempfile.mkdtemp(prefix="lectern-ab-")
    try:
        out = os.path.join(tmp, "book.m4b")
        seen = []
        secs, nch = export(rdoc, plan, out, synth, title="Doc = test", author="Sam",
                           progress=lambda d, t, s: seen.append((d, t)), ffmpeg=ff, sleep=lambda s: None)
        probe = subprocess.run([ff, "-hide_banner", "-i", out], capture_output=True, text=True, errors="replace").stderr
        chap = re.findall(r"Chapter #0:\d+: start ([\d.]+), end ([\d.]+)", probe)
        names = re.findall(r"^\s+title\s+: (.+)$", probe, re.M)
        check("audiobook: file written, a failed sentence retried", os.path.getsize(out) > 2000 and fails["n"] == 2
              and seen and seen[-1] == (len(rdoc.sentences), len(rdoc.sentences)), f"{secs:.1f}s {seen[-1:]}")
        check("audiobook: three chapters with their names, in order", nch == 3 and len(chap) == 3
              and [float(a) for a, _ in chap] == sorted(float(a) for a, _ in chap) and float(chap[0][0]) == 0.0
              and "Second; part = #2" in names and "Doc = test" in names, f"{chap} {names}")
        m = re.search(r"Duration: (\d+):(\d+):([\d.]+)", probe)
        length = int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3)) if m else -1
        check("audiobook: length matches what was synthesised", abs(length - secs) < 0.5
              and abs(float(chap[-1][1]) - secs) < 0.5, f"{length} vs {secs:.2f}")

        stop = {"at": 0}

        def cancel():
            stop["at"] += 1
            return stop["at"] > 3
        out2 = os.path.join(tmp, "stopped.m4b")
        try:
            export(rdoc, plan, out2, synth, ffmpeg=ff, cancel=cancel)
            cancelled = False
        except Cancelled:
            cancelled = True
        check("audiobook: cancel leaves nothing behind", cancelled and not os.path.exists(out2)
              and os.listdir(tmp) == ["book.m4b"], str(os.listdir(tmp)))

        def broken(words, text):
            raise RuntimeError("no voice")
        try:
            export(rdoc, plan, out2, broken, ffmpeg=ff, sleep=lambda s: None)
            msg = ""
        except ExportError as e:
            msg = str(e)
        check("audiobook: a voice that never works stops with a reason, no file", "no voice" in msg
              and os.listdir(tmp) == ["book.m4b"], msg)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
