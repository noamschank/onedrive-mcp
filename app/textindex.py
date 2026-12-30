"""Full-text search: the extracted text of the app folder's documents, cached on the encrypted volume.

Text is extracted once per file version (keyed by the item id and its content tag) and kept in a small
SQLite file (mode 0600) next to the activity log, so later searches need no download. Scanned PDF pages
are read with OCR by one background worker, a few pages at a time, and saved as they are done, so a long
scan becomes searchable step by step even if the server sleeps in between.

Matching ignores case, accents and line breaks, and joins words hyphenated at a line end
("Werk-\\nvertrag" is found as "Werkvertrag").
"""

from __future__ import annotations

import io
import json
import os
import queue
import re
import sqlite3
import threading
import time
import unicodedata
import zlib
from typing import Any, Callable, Dict, List, Optional, Tuple

import office
import wordedit

WORD_FORMAT = 1  # raise it when the text or the locations of Word files change
SEARCHABLE = (".pdf", ".docx", ".docm", ".pptx", ".pptm", ".xlsx", ".xlsm") + office.TEXT_EXT
OCR_DPI = 200
SAVE_EVERY = 5  # OCR pages between saves
SLICE = 20  # seconds of background OCR on one file before others get a turn

_COMBINING = re.compile(r"[\u0300-\u036f\u1ab0-\u1aff\u1dc0-\u1dff\u20d0-\u20ff\ufe20-\ufe2f]")
_HYPHEN_BREAK = re.compile(r"(?<=\w)[-\u00ad][ \t]*\n\s*(?=[a-zäöüßàâçéèêëîïôûùÿœæ])")
_SPACE = re.compile(r"\s+")

Unit = List[Any]  # [location, text or None (scanned page not read yet)]


def fold(s: str) -> str:
    """Lower case, no accents, single spaces: what matching compares."""
    return _SPACE.sub(" ", _COMBINING.sub("", unicodedata.normalize("NFKD", s.casefold())))


def clean(raw: str) -> str:
    """Display text of a unit: line-end hyphenation joined, whitespace collapsed."""
    return _SPACE.sub(" ", _HYPHEN_BREAK.sub("", raw.replace("\u00ad\n", "\n"))).strip()


def ext_of(path: str) -> str:
    return os.path.splitext(path)[1].lower()


# =========================================================================== extraction

def extract(ext: str, data: bytes) -> Tuple[List[Unit], List[int]]:
    """Units [location, text] of a document, and the PDF pages (1-based) that still need OCR."""
    if ext == ".pdf":
        return _pdf_units(data)
    if ext in (".docx", ".docm"):
        return _word_units(data), []
    if ext in (".pptx", ".pptm"):
        return _pptx_units(data), []
    if ext in (".xlsx", ".xlsm"):
        return _xlsx_units(data), []
    if ext in office.TEXT_EXT:
        lines = data.decode("utf-8", "replace").splitlines()
        return [["line %d" % (i + 1), clean(t)] for i, t in enumerate(lines) if t.strip()], []
    raise ValueError("Can't search %s files." % (ext or "these"))


def pdf_location(page: Any, n: int) -> str:
    try:
        label = (page.get_label() or "").strip()
    except Exception:
        label = ""
    if label and label != str(n):
        return "page %d (printed %s)" % (n, label)
    return "page %d" % n


def _pdf_units(data: bytes) -> Tuple[List[Unit], List[int]]:
    import pymupdf
    doc = pymupdf.open(stream=data, filetype="pdf")
    units: List[Unit] = []
    pending: List[int] = []
    for i in range(doc.page_count):
        page = doc[i]
        raw = page.get_text("text")
        loc = pdf_location(page, i + 1)
        if len(raw.strip()) < 25 and page.get_images():
            units.append([loc, None])
            pending.append(i + 1)
        else:
            units.append([loc, clean(raw)])
    return units, pending


def ocr_page(data: bytes, n: int) -> str:
    import pymupdf
    doc = pymupdf.open(stream=data, filetype="pdf")
    return clean(office._ocr(doc[n - 1].get_pixmap(dpi=OCR_DPI).tobytes("png")))


def _word_units(data: bytes) -> List[Unit]:
    doc = office._open_docx(data)
    units: List[Unit] = []
    labels = wordedit.labels(doc)
    for i, p in enumerate(office._word_paragraphs(doc)):
        t = office._para_text(p, labels)
        if t.strip():
            units.append(["¶%d" % i, clean(t)])
    for note in office._footnotes(doc):
        ref, _, text = note.partition(" ")
        if text.strip():
            units.append(["footnote %s" % ref.strip("[^]"), clean(text)])
    return units


def _pptx_units(data: bytes) -> List[Unit]:
    from pptx import Presentation
    prs = Presentation(io.BytesIO(data))
    units: List[Unit] = []
    for n, slide in enumerate(prs.slides, 1):
        lines = ["".join(t.text or "" for t in p.iter(office.A + "t")) for p in slide._element.iter(office.A + "p")]
        text = clean("\n".join(x for x in lines if x.strip()))
        if text:
            units.append(["slide %d" % n, text])
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = clean(slide.notes_slide.notes_text_frame.text)
            if notes:
                units.append(["slide %d, speaker notes" % n, notes])
    return units


def _xlsx_units(data: bytes) -> List[Unit]:
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    units: List[Unit] = []
    for ws in wb.worksheets:
        for r, row in enumerate(ws.iter_rows(values_only=True), 1):
            vals = [str(v) for v in row if v is not None and str(v).strip()]
            if vals:
                units.append(["%s row %d" % (ws.title, r), clean(" | ".join(vals))])
            if r >= 20000:
                break
    return units


# =========================================================================== matching

def _fold_map(s: str) -> Tuple[str, List[int]]:
    """Folded text plus, for each folded character, its index in s (to cut snippets from the original)."""
    out, idx = [], []
    for i, ch in enumerate(s):
        f = _COMBINING.sub("", unicodedata.normalize("NFKD", ch.casefold()))
        if ch.isspace():
            f = " "
        out.append(f)
        idx.extend([i] * len(f))
    return "".join(out), idx


def find(units: List[Unit], query: str, match: str = "phrase", limit: int = 40,
         width: int = 90) -> Tuple[List[dict], int]:
    """Hits as {location, snippet}; at most `limit`, plus the total number of matching units/occurrences."""
    q = fold(query).strip()
    words = [w for w in q.split(" ") if w]
    if not words:
        raise ValueError("Empty search")
    hits: List[dict] = []
    total = 0
    for loc, text in units:
        if not text:
            continue
        ft = fold(text)
        if match == "all_words":
            if not all(w in ft for w in words):
                continue
            total += 1
            if len(hits) < limit:
                hits.append({"location": loc, "snippet": _snippet(text, [words[0]], width)})
            continue
        start = ft.find(q)
        while start != -1:
            total += 1
            if len(hits) < limit:
                hits.append({"location": loc, "snippet": _snippet(text, [q], width, nth=_count_before(ft, q, start))})
            start = ft.find(q, start + len(q))
    return hits, total


def _count_before(ft: str, q: str, pos: int) -> int:
    n, i = 0, ft.find(q)
    while i != -1 and i < pos:
        n += 1
        i = ft.find(q, i + len(q))
    return n


def _snippet(text: str, needles: List[str], width: int, nth: int = 0) -> str:
    folded, idx = _fold_map(text)
    q = needles[0]
    pos = -1
    for _ in range(nth + 1):
        pos = folded.find(q, pos + 1)
        if pos == -1:
            break
    if pos == -1 or not idx:
        return text[:2 * width] + ("…" if len(text) > 2 * width else "")
    a = idx[pos]
    b = idx[min(pos + len(q), len(idx)) - 1] + 1
    lo, hi = max(0, a - width), min(len(text), b + width)
    if lo > 0:
        sp = text.find(" ", lo)
        lo = sp + 1 if 0 <= sp < a else lo
    if hi < len(text):
        sp = text.rfind(" ", b, hi)
        hi = sp if sp > b else hi
    return ("…" if lo > 0 else "") + text[lo:a] + "»" + text[a:b] + "«" + text[b:hi] + ("…" if hi < len(text) else "")


# =========================================================================== the cache

def version_of(meta: dict) -> str:
    return meta.get("cTag") or meta.get("eTag") or ""


class TextIndex:
    """id -> (version, path, units, pending OCR pages, error). One SQLite file, mode 0600."""

    def __init__(self, path: str = ":memory:"):
        self.lock = threading.Lock()
        if path != ":memory:" and not os.path.exists(path):
            os.close(os.open(path, os.O_WRONLY | os.O_CREAT, 0o600))
        self.db = sqlite3.connect(path, check_same_thread=False)
        self.db.execute("CREATE TABLE IF NOT EXISTS docs (id TEXT PRIMARY KEY, version TEXT, path TEXT, "
                        "units BLOB, pending TEXT, error TEXT, updated REAL)")
        if self.db.execute("PRAGMA user_version").fetchone()[0] < WORD_FORMAT:
            # Word files were indexed with the internal footnote ids before: read them again (PDF/OCR text stays)
            self.db.execute("DELETE FROM docs WHERE lower(path) LIKE '%.docx' OR lower(path) LIKE '%.docm'")
            self.db.execute("PRAGMA user_version = %d" % WORD_FORMAT)
        self.db.commit()

    def get(self, item_id: str, version: str) -> Optional[dict]:
        with self.lock:
            row = self.db.execute("SELECT version, path, units, pending, error FROM docs WHERE id=?",
                                  (item_id,)).fetchone()
        if not row or row[0] != version:
            return None
        return {"version": row[0], "path": row[1], "units": json.loads(zlib.decompress(row[2])) if row[2] else [],
                "pending": json.loads(row[3] or "[]"), "error": row[4] or ""}

    def put(self, item_id: str, version: str, path: str, units: List[Unit], pending: List[int],
            error: str = "") -> None:
        blob = zlib.compress(json.dumps(units, ensure_ascii=False).encode("utf-8"), 6)
        with self.lock:
            self.db.execute("INSERT OR REPLACE INTO docs VALUES (?,?,?,?,?,?,?)",
                            (item_id, version, path, blob, json.dumps(pending), error, time.time()))
            self.db.commit()

    def prune(self, keep_ids: set) -> int:
        """Forget files that are no longer in the app folder (only after a complete walk)."""
        with self.lock:
            ids = [r[0] for r in self.db.execute("SELECT id FROM docs")]
            gone = [i for i in ids if i not in keep_ids]
            self.db.executemany("DELETE FROM docs WHERE id=?", [(i,) for i in gone])
            self.db.commit()
        return len(gone)


class Indexer:
    """One background worker: extracts text for files nobody has searched yet and OCRs scanned pages.

    `download(path, meta) -> bytes` is given by the tools (so the activity log sees every download)."""

    def __init__(self, index: TextIndex, download: Callable[[str, dict], bytes], log: Callable[[str], None]):
        self.index, self.download, self.log = index, download, log
        # (priority, n, path, meta): 0 = text layer (quick), 1 = OCR slices (slow), so every file's
        # ordinary text is read before any scan is OCR'd
        self.q: "queue.PriorityQueue[Tuple[int, int, str, dict]]" = queue.PriorityQueue()
        self.n = 0
        self.queued: set = set()
        self.qlock = threading.Lock()
        self.file_locks: Dict[str, threading.Lock] = {}
        self.done = threading.Condition()
        self.thread: Optional[threading.Thread] = None
        self.last: Tuple[Tuple[str, str], bytes] = (("", ""), b"")  # the file being OCR'd, so slices reuse it

    def _bytes(self, path: str, meta: dict) -> bytes:
        key = (meta.get("id", ""), version_of(meta))
        if self.last[0] == key:
            return self.last[1]
        data = self.download(path, meta)
        self.last = (key, data)
        return data

    def _file_lock(self, item_id: str) -> threading.Lock:
        with self.qlock:
            return self.file_locks.setdefault(item_id, threading.Lock())

    def enqueue(self, path: str, meta: dict, ocr: bool = False) -> None:
        key = (meta.get("id", ""), version_of(meta))
        with self.qlock:
            if key in self.queued:
                return
            self.queued.add(key)
            self.n += 1
            self.q.put((1 if ocr else 0, self.n, path, meta))
            if self.thread is None or not self.thread.is_alive():
                self.thread = threading.Thread(target=self._run, name="indexer", daemon=True)
                self.thread.start()

    def _run(self) -> None:
        while True:
            try:
                prio, _, path, meta = self.q.get(timeout=300)
            except queue.Empty:
                with self.qlock:
                    if self.q.empty():
                        self.thread = None
                        return
                continue
            key = (meta.get("id", ""), version_of(meta))
            again = False
            try:
                # OCR in slices, so a search of the same file never waits long for the lock
                entry = self.process(path, meta, ocr=prio == 1, deadline=time.time() + SLICE)
                again = bool(entry and entry["pending"] and not entry["error"])
            except Exception as e:  # never let one bad file stop the worker
                self.log("indexer: %s failed: %r" % (path, e))
            finally:
                with self.qlock:
                    self.queued.discard(key)
                with self.done:
                    self.done.notify_all()
            if again:
                self.enqueue(path, meta, ocr=True)
            elif self.last[0] == key:
                self.last = (("", ""), b"")

    def process(self, path: str, meta: dict, ocr: bool = True, deadline: Optional[float] = None,
                data: Optional[bytes] = None) -> Optional[dict]:
        """Make sure the file's text is in the index; OCR pending pages until the deadline.
        Returns None only if another thread holds the file past the deadline."""
        item_id, version = meta.get("id", ""), version_of(meta)
        lock = self._file_lock(item_id)
        if not lock.acquire(timeout=max(0.1, deadline - time.time()) if deadline else -1):
            return self.index.get(item_id, version)
        try:
            entry = self.index.get(item_id, version)
            if entry is None:
                try:
                    data = data if data is not None else self._bytes(path, meta)
                except ValueError as e:  # e.g. too large: lasting for this version, so remember it
                    data, err = None, str(e)[:200]
                # other download errors (network, OneDrive busy) propagate: nothing is stored, so a later
                # search tries again
                units, pending = [], []
                if data is not None:
                    try:
                        units, pending = extract(ext_of(path), data)
                        err = ""
                    except Exception as e:  # a broken or unusual file
                        err = str(e)[:200] or e.__class__.__name__
                self.index.put(item_id, version, path, units, pending, err)
                entry = {"version": version, "path": path, "units": units, "pending": pending, "error": err}
            if ocr and entry["pending"] and not entry["error"] and (deadline is None or time.time() < deadline):
                data = data if data is not None else self._bytes(path, meta)
                units, pending = entry["units"], list(entry["pending"])
                since_save = 0
                while pending and (deadline is None or time.time() < deadline):
                    n = pending.pop(0)
                    units[n - 1][1] = ocr_page(data, n)
                    since_save += 1
                    if since_save >= SAVE_EVERY:
                        self.index.put(item_id, version, path, units, pending)
                        since_save = 0
                if since_save:
                    self.index.put(item_id, version, path, units, pending)
                entry["units"], entry["pending"] = units, pending
            return entry
        finally:
            lock.release()

    def wait_for_text(self, metas: List[dict], deadline: float) -> None:
        """Wait until these files' text is in the index (OCR may still be going on), or the deadline."""
        with self.done:
            while time.time() < deadline:
                if all(self.index.get(m.get("id", ""), version_of(m)) is not None for m in metas):
                    return
                self.done.wait(timeout=max(0.05, min(1.0, deadline - time.time())))
