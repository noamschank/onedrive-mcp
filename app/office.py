"""Reading and editing documents in memory (bytes in, bytes out). No network access here.

Word edits work on the document's XML, so everything the edit does not touch (footnotes, fields,
citations, images, styles) stays as it was. Text that crosses a footnote mark, a field, a link or an
existing tracked change cannot be replaced; the error says so instead of guessing.
"""

from __future__ import annotations

import base64
import datetime as dt
import io
import re
import subprocess
import zipfile
from copy import deepcopy
from typing import Any, Dict, List, Optional, Tuple

MAX_TEXT = 40000
OCR_LANGS = "deu+fra+eng"
BARRIER = "\uFFFC"

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


class EditError(ValueError):
    pass


def _now() -> str:
    return dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def _clip(parts: List[str], budget: int = MAX_TEXT) -> Tuple[List[str], bool]:
    out, used = [], 0
    for p in parts:
        if used + len(p) > budget and out:
            return out, True
        out.append(p)
        used += len(p) + 1
    return out, False


# =========================================================================== shared run splitting
# A paragraph is a list of runs. A "plain" run has only formatting plus one text element; anything else
# (footnote mark, tab, field, link, tracked change) is a barrier that a replacement may not cross.

class _Tags:
    def __init__(self, ns: str, ignorable: Tuple[str, ...]):
        self.r, self.t, self.rpr = ns + "r", ns + "t", ns + "rPr"
        self.ignorable = tuple(ns + x for x in ignorable)
        self.preserve = ns == W


WT = _Tags(W, ("pPr", "bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart", "commentRangeEnd",
               "permStart", "permEnd"))
AT = _Tags(A, ("pPr", "endParaRPr"))


def _segments(p: Any, tg: _Tags) -> List[Tuple[Any, Optional[str]]]:
    segs: List[Tuple[Any, Optional[str]]] = []
    for child in p:
        if child.tag == tg.r:
            kids = [k for k in child if k.tag != tg.rpr]
            if not kids:
                continue
            if len(kids) == 1 and kids[0].tag == tg.t:
                segs.append((child, kids[0].text or ""))
            else:
                segs.append((child, None))
        elif child.tag in tg.ignorable or not isinstance(child.tag, str):
            continue
        else:
            segs.append((child, None))
    return segs


def _flat(segs: List[Tuple[Any, Optional[str]]]) -> str:
    return "".join(BARRIER if t is None else t for _, t in segs)


def _set_text(run: Any, tg: _Tags, text: str) -> None:
    t = run.find(tg.t)
    t.text = text
    if tg.preserve:
        t.set(XML_SPACE, "preserve")


def _split_at(p: Any, tg: _Tags, pos: int) -> None:
    off = 0
    for run, text in _segments(p, tg):
        n = 1 if text is None else len(text)
        if text is not None and off < pos < off + n:
            right = deepcopy(run)
            _set_text(run, tg, text[:pos - off])
            _set_text(right, tg, text[pos - off:])
            run.addnext(right)
            return
        off += n


def _isolate(p: Any, tg: _Tags, find: str) -> List[Any]:
    """Split runs so that `find` (which must occur exactly once) is covered by whole runs; return them."""
    if not find:
        raise EditError("The text to find is empty.")
    flat = _flat(_segments(p, tg))
    n = flat.count(find)
    visible = flat.replace(BARRIER, "")
    if n == 0:
        if find in visible:
            raise EditError("This text crosses a footnote mark, field, link or tracked change, so it cannot be "
                            "replaced in one piece. Choose text that lies entirely before or after it.")
        raise EditError("Text not found in this paragraph. The paragraph reads: %r" % visible[:600])
    if n > 1:
        raise EditError("This text occurs %d times in the paragraph; include more surrounding words." % n)
    start = flat.index(find)
    end = start + len(find)
    _split_at(p, tg, end)
    _split_at(p, tg, start)
    runs, off = [], 0
    for run, text in _segments(p, tg):
        n = 1 if text is None else len(text)
        if start <= off and off + n <= end:
            runs.append(run)
        off += n
    return runs


# =========================================================================== PDF

def pdf_text(data: bytes, start_page: int = 1, ocr: str = "auto") -> Dict[str, Any]:
    import pymupdf
    doc = pymupdf.open(stream=data, filetype="pdf")
    total = doc.page_count
    start = max(1, start_page)
    parts: List[str] = []
    ocr_pages: List[int] = []
    last = start - 1
    ocr_budget = 6  # OCR takes a few seconds per page; Claude can continue with start_page
    for i in range(start - 1, total):
        page = doc[i]
        text = page.get_text("text").strip() if ocr != "always" else ""
        if ocr != "never" and len(text) < 25 and (ocr == "always" or not text or _mostly_image(page)):
            if ocr_budget == 0:
                break
            ocr_budget -= 1
            text = _ocr(page.get_pixmap(dpi=300).tobytes("png"))
            ocr_pages.append(i + 1)
        chunk = "--- page %d ---\n%s" % (i + 1, text)
        clipped, cut = _clip(parts + [chunk])
        if cut:
            break
        parts = clipped
        last = i + 1
    res: Dict[str, Any] = {"pages": total, "shown": "%d-%d" % (start, last) if last >= start else "none",
                           "text": "\n".join(parts)}
    if ocr_pages:
        res["ocr_pages"] = ocr_pages
        res["note"] = "Pages %s were scanned images and were read with OCR; check unusual words." % ocr_pages
    if last < total:
        res["more"] = "Continue with start_page=%d." % (last + 1)
    return res


def _mostly_image(page: Any) -> bool:
    try:
        return bool(page.get_images()) and len(page.get_text("text").strip()) < 25
    except Exception:
        return False


def _ocr(png: bytes) -> str:
    try:
        out = subprocess.run(["tesseract", "stdin", "stdout", "-l", OCR_LANGS, "--psm", "3"],
                             input=png, capture_output=True, timeout=90, check=False)
    except FileNotFoundError:
        return "[OCR not available on this server]"
    return out.stdout.decode("utf-8", "replace").strip()


def pdf_images(data: bytes, pages: List[int], dpi: int = 110) -> Tuple[List[dict], int]:
    import pymupdf
    doc = pymupdf.open(stream=data, filetype="pdf")
    blocks = []
    for n in pages[:4]:
        if not 1 <= n <= doc.page_count:
            raise EditError("Page %d does not exist (the PDF has %d pages)." % (n, doc.page_count))
        pix = doc[n - 1].get_pixmap(dpi=dpi)
        blocks.append({"type": "image", "mimeType": "image/png", "data": base64.b64encode(pix.tobytes("png")).decode()})
    return blocks, doc.page_count


PDF_COLORS = {"yellow": (1, 0.92, 0.23), "green": (0.55, 0.9, 0.45), "blue": (0.5, 0.75, 1), "pink": (1, 0.6, 0.8)}


def pdf_annotate(data: bytes, annotations: List[dict], author: str) -> Tuple[bytes, List[str]]:
    """Highlights (on a quoted passage, with an optional note) and margin notes. All or nothing.
    Existing annotations and the rest of the PDF stay as they are."""
    import pymupdf
    doc = pymupdf.open(stream=data, filetype="pdf")
    if doc.needs_pass or doc.is_encrypted:
        raise EditError("This PDF is password-protected; it can't be annotated here.")
    done = []
    for n, a in enumerate(annotations, 1):
        page_no = int(a.get("page") or 0)
        if not 1 <= page_no <= doc.page_count:
            raise EditError("Annotation %d: page %d does not exist (the PDF has %d pages). Nothing was saved."
                            % (n, page_no, doc.page_count))
        page = doc[page_no - 1]
        quote = (a.get("quote") or "").strip()
        note = (a.get("note") or "").strip()
        color = PDF_COLORS.get(a.get("color") or "yellow")
        if color is None:
            raise EditError("Annotation %d: color must be one of %s." % (n, ", ".join(PDF_COLORS)))
        if not quote and not note:
            raise EditError("Annotation %d: give a quote to highlight, a note, or both. Nothing was saved." % n)
        if quote:
            quads = _find_quote(page, quote)
            if not quads:
                hint = (" The page has no text layer (a scan): add a note without a quote instead."
                        if len(page.get_text("text").strip()) < 25 else
                        " Copy the words exactly as read_file shows them, or use a shorter quote.")
                raise EditError("Annotation %d: the quote was not found on page %d.%s Nothing was saved."
                                % (n, page_no, hint))
            if len(quads) > 1:
                raise EditError("Annotation %d: the quote occurs %d times on page %d; quote more words. Nothing "
                                "was saved." % (n, len(quads), page_no))
            annot = page.add_highlight_annot([pymupdf.Rect(r) for r in quads[0]])
            annot.set_colors(stroke=color)
            annot.set_info(title=author, content=note)
            annot.update()
            done.append("page %d: highlighted %r%s" % (page_no, quote[:60], " with note %r" % note[:60] if note else ""))
        else:
            r = page.rect
            annot = page.add_text_annot(pymupdf.Point(r.x1 - 30, r.y0 + 30 + 24 * (len(page.annot_xrefs()) % 20)),
                                        note, icon="Comment")
            annot.set_colors(stroke=color)
            annot.set_info(title=author, content=note)
            annot.update()
            done.append("page %d: note %r" % (page_no, note[:60]))
    return doc.tobytes(garbage=1, deflate=True), done


_EDGE_PUNCT = ".,;:!?»«\"'„“”‚‘’()[]{}"


def _norm_word(w: str) -> str:
    return w.strip(_EDGE_PUNCT).casefold()


def _find_quote(page: Any, quote: str) -> List[List[Any]]:
    """Each occurrence of quote on the page, as the list of word rectangles to highlight. Compares word
    by word (case and edge punctuation ignored) and joins words hyphenated at a line end, so
    "Kausal-|zusammenhangs" is found as "Kausalzusammenhangs"."""
    raw = page.get_text("words", sort=True)  # (x0, y0, x1, y1, word, block, line, word_no)
    words: List[Tuple[str, List[Any]]] = []
    i = 0
    while i < len(raw):
        x0, y0, x1, y1, w, blk, ln, _ = raw[i]
        rects = [(x0, y0, x1, y1)]
        # a word ending in a hyphen at the end of its line continues on the next line
        while (w.endswith(("-", "\u00ad")) and i + 1 < len(raw) and (raw[i + 1][5], raw[i + 1][6]) != (blk, ln)
               and raw[i + 1][4][:1].islower()):
            i += 1
            w = w[:-1] + raw[i][4]
            rects.append(tuple(raw[i][:4]))
            blk, ln = raw[i][5], raw[i][6]
        words.append((_norm_word(w), rects))
        i += 1
    want = [_norm_word(w) for w in quote.split()]
    want = [w for w in want if w] or [quote.casefold()]
    hits: List[List[Any]] = []
    for start in range(len(words) - len(want) + 1):
        if all(words[start + k][0] == want[k] for k in range(len(want))):
            hits.append([r for _, rects in words[start:start + len(want)] for r in rects])
    return hits


# =========================================================================== Word

def _open_docx(data: bytes) -> Any:
    import docx
    return docx.Document(io.BytesIO(data))


def _save(doc: Any) -> bytes:
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _word_paragraphs(doc: Any) -> List[Any]:
    """Every paragraph of the main text in reading order, table cells included, text boxes excluded."""
    body = doc.element.body
    out = []
    for p in body.iter(W + "p"):
        anc, skip = p.getparent(), False
        while anc is not None and anc is not body:
            if anc.tag in (W + "txbxContent", W + "del"):
                skip = True
                break
            anc = anc.getparent()
        if not skip:
            out.append(p)
    return out


def _para_text(p: Any) -> str:
    parts = []
    for el in p.iter():
        tag = el.tag
        if tag == W + "t":
            parts.append(el.text or "")
        elif tag == W + "tab":
            parts.append("\t")
        elif tag in (W + "br", W + "cr"):
            parts.append("\n")
        elif tag == W + "footnoteReference":
            parts.append("[^%s]" % el.get(W + "id"))
        elif tag == W + "endnoteReference":
            parts.append("[^e%s]" % el.get(W + "id"))
    return "".join(parts)


def _style_name(doc: Any, p: Any) -> str:
    ppr = p.find(W + "pPr")
    sid = ppr.find(W + "pStyle").get(W + "val") if ppr is not None and ppr.find(W + "pStyle") is not None else None
    if not sid:
        return ""
    try:
        for s in doc.styles:
            if s.style_id == sid:
                return s.name
    except Exception:
        pass
    return sid


def _footnotes(doc: Any) -> List[str]:
    from lxml import etree
    out = []
    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/footnotes") and not rel.is_external:
            root = etree.fromstring(rel.target_part.blob)
            for fn in root.iter(W + "footnote"):
                if fn.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
                    continue
                text = " ".join(_para_text(p).strip() for p in fn.iter(W + "p")).strip()
                out.append("[^%s] %s" % (fn.get(W + "id"), text))
    return out


def word_read(data: bytes, start: int = 0) -> Dict[str, Any]:
    doc = _open_docx(data)
    paras = _word_paragraphs(doc)
    lines = []
    for i, p in enumerate(paras):
        if i < start:
            continue
        text = _para_text(p)
        if not text.strip():
            continue
        style = _style_name(doc, p)
        tags = []
        if style and style.lower() not in ("normal", "standard", "body text", "textkörper"):
            tags.append(style)
        if p.getparent().tag == W + "tc":
            tags.append("table")
        if p.find(".//" + W + "ins") is not None or p.find(".//" + W + "del") is not None:
            tags.append("has tracked changes")
        lines.append("¶%d%s %s" % (i, " (%s)" % ", ".join(tags) if tags else "", text))
    shown, cut = _clip(lines)
    res: Dict[str, Any] = {"paragraphs": len(paras), "text": "\n".join(shown)}
    if cut:
        last = int(shown[-1].split(" ", 1)[0][1:]) if shown else start
        res["more"] = "Continue with start=%d." % (last + 1)
    else:
        notes = _footnotes(doc)
        if notes:
            fn, fcut = _clip(notes, MAX_TEXT // 2)
            res["footnotes"] = "\n".join(fn) + ("\n[more footnotes not shown]" if fcut else "")
    try:
        comments = [{"author": c.author, "text": c.text} for c in doc.comments]
        if comments:
            res["comments"] = comments[:100]
    except Exception:
        pass
    return res


def _el(tag: str, **attrs: str) -> Any:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), v)
    return e


class _Rev:
    """Revision marks (w:ins / w:del) with unique ids."""

    def __init__(self, doc: Any, author: str):
        ids = [int(x) for x in doc.element.xpath("//w:ins/@w:id | //w:del/@w:id") if str(x).isdigit()]
        self.next = max(ids + [9000]) + 1
        self.author, self.date = author, _now()

    def mark(self, tag: str) -> Any:
        e = _el(tag, id=str(self.next), author=self.author, date=self.date)
        self.next += 1
        return e


def _to_deleted(run: Any) -> None:
    for t in run.iter(W + "t"):
        t.tag = W + "delText"
        t.set(XML_SPACE, "preserve")
    for t in run.iter(W + "instrText"):
        t.tag = W + "delInstrText"


def _wrap(run: Any, wrapper: Any) -> Any:
    run.addprevious(wrapper)
    wrapper.append(run)
    return wrapper


def _new_run(rpr_from: Optional[Any], text: str) -> Any:
    r = _el("w:r")
    if rpr_from is not None and rpr_from.find(W + "rPr") is not None:
        r.append(deepcopy(rpr_from.find(W + "rPr")))
    t = _el("w:t")
    t.text = text
    t.set(XML_SPACE, "preserve")
    r.append(t)
    return r


def _mark_paragraph(p: Any, mark: Any) -> None:
    ppr = p.find(W + "pPr")
    if ppr is None:
        ppr = _el("w:pPr")
        p.insert(0, ppr)
    rpr = ppr.find(W + "rPr")
    if rpr is None:
        rpr = _el("w:rPr")
        anchor = ppr.find(W + "sectPr")
        if anchor is None:
            anchor = ppr.find(W + "pPrChange")
        if anchor is not None:
            anchor.addprevious(rpr)
        else:
            ppr.append(rpr)
    rpr.insert(0, mark)


def _first_plain_run(p: Any) -> Optional[Any]:
    for run, text in _segments(p, WT):
        if text is not None:
            return run
    return None


def _style_id(doc: Any, name: str) -> str:
    for s in doc.styles:
        if s.name.lower() == name.lower() or s.style_id.lower() == name.lower():
            return s.style_id
    raise EditError("Unknown style %r. Use a style name that appears in word_read, e.g. 'Heading 1'." % name)


def word_edit(data: bytes, edits: List[dict], mode: str, author: str) -> Tuple[bytes, List[str]]:
    if mode not in ("direct", "tracked"):
        raise EditError("mode must be 'direct' or 'tracked' (ask the user which one).")
    if not edits:
        raise EditError("No edits given.")
    doc = _open_docx(data)
    paras = _word_paragraphs(doc)
    rev = _Rev(doc, author)
    tracked = mode == "tracked"
    done = []

    def para(e: dict) -> Any:
        i = e.get("paragraph")
        if not isinstance(i, int) or not 0 <= i < len(paras):
            raise EditError("Paragraph %r does not exist (0-%d)." % (i, len(paras) - 1))
        return paras[i]

    for n, e in enumerate(edits, 1):
        op = e.get("op")
        try:
            p = para(e)
            if op == "replace":
                runs = _isolate(p, WT, e.get("find") or "")
                new = e.get("replace", "")
                if tracked:
                    last = None
                    for r in runs:
                        _to_deleted(r)
                        last = _wrap(r, rev.mark("w:del"))
                    if new:
                        ins = rev.mark("w:ins")
                        ins.append(_new_run(runs[0], new))
                        last.addnext(ins)
                else:
                    if new:
                        _set_text(runs[0], WT, new)
                        for r in runs[1:]:
                            r.getparent().remove(r)
                    else:
                        for r in runs:
                            r.getparent().remove(r)
                done.append("¶%d: replaced %r with %r" % (e["paragraph"], e.get("find"), new))
            elif op in ("insert_after", "insert_before"):
                text = e.get("text") or ""
                if not text:
                    raise EditError("insert needs text")
                newp = _el("w:p")
                ppr = p.find(W + "pPr")
                if ppr is not None:
                    ppr = deepcopy(ppr)
                    for bad in ppr.findall(W + "sectPr") + ppr.findall(W + "rPr") + ppr.findall(W + "pPrChange"):
                        ppr.remove(bad)
                    newp.append(ppr)
                if e.get("style"):
                    ppr = newp.find(W + "pPr")
                    if ppr is None:
                        ppr = _el("w:pPr")
                        newp.insert(0, ppr)
                    ps = ppr.find(W + "pStyle")
                    if ps is None:
                        ps = _el("w:pStyle")
                        ppr.insert(0, ps)
                    ps.set(W + "val", _style_id(doc, e["style"]))
                    num = ppr.find(W + "numPr")
                    if num is not None:
                        ppr.remove(num)
                run = _new_run(_first_plain_run(p), text)
                if tracked:
                    ins = rev.mark("w:ins")
                    ins.append(run)
                    newp.append(ins)
                    _mark_paragraph(newp, rev.mark("w:ins"))
                else:
                    newp.append(run)
                if op == "insert_after":
                    p.addnext(newp)
                else:
                    p.addprevious(newp)
                done.append("¶%d: inserted a paragraph %s" % (e["paragraph"], op.split("_")[1]))
            elif op == "delete_paragraph":
                ppr = p.find(W + "pPr")
                if ppr is not None and ppr.find(W + "sectPr") is not None:
                    raise EditError("This paragraph ends a section (page layout); delete it in Word instead.")
                if tracked:
                    for r in list(p.iter(W + "r")):
                        anc = r.getparent()
                        if anc.tag == W + "del":
                            continue
                        _to_deleted(r)
                        _wrap(r, rev.mark("w:del"))
                    _mark_paragraph(p, rev.mark("w:del"))
                else:
                    if p.find(".//" + W + "footnoteReference") is not None:
                        raise EditError("This paragraph has footnotes; delete it with mode 'tracked' or in Word, "
                                        "so the footnotes are not lost by accident.")
                    if p.getparent().tag == W + "tc" and len(p.getparent().findall(W + "p")) == 1:
                        raise EditError("This is the only paragraph of a table cell; replace its text instead.")
                    p.getparent().remove(p)
                done.append("¶%d: deleted the paragraph" % e["paragraph"])
            else:
                raise EditError("Unknown op %r (use replace, insert_after, insert_before, delete_paragraph)." % op)
        except EditError as err:
            raise EditError("Edit %d (%s): %s Nothing was saved." % (n, op, err))
    return _save(doc), done


def word_comment(data: bytes, comments: List[dict], author: str, initials: str) -> Tuple[bytes, List[str]]:
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    doc = _open_docx(data)
    paras = _word_paragraphs(doc)
    done = []
    for n, c in enumerate(comments, 1):
        i = c.get("paragraph")
        if not isinstance(i, int) or not 0 <= i < len(paras):
            raise EditError("Comment %d: paragraph %r does not exist. Nothing was saved." % (n, i))
        if not (c.get("text") or "").strip():
            raise EditError("Comment %d: empty comment text. Nothing was saved." % n)
        p = paras[i]
        try:
            if c.get("anchor"):
                runs = _isolate(p, WT, c["anchor"])
            else:
                runs = [r for r, t in _segments(p, WT) if r.tag == W + "r"]
        except EditError as err:
            raise EditError("Comment %d: %s Nothing was saved." % (n, err))
        if not runs:
            raise EditError("Comment %d: paragraph %d has no text to attach a comment to. Nothing was saved." % (n, i))
        par = Paragraph(p, doc._body)
        doc.add_comment((Run(runs[0], par), Run(runs[-1], par)), text=c["text"], author=author, initials=initials)
        done.append("¶%d: comment on %r" % (i, c.get("anchor") or "the whole paragraph"))
    return _save(doc), done


def word_new(lines: str) -> bytes:
    import docx
    doc = docx.Document()
    for line in lines.splitlines():
        s = line.rstrip()
        m = re.match(r"^(#{1,3}) (.*)$", s)
        if m:
            doc.add_heading(m.group(2), level=len(m.group(1)))
        elif re.match(r"^[-*] ", s):
            doc.add_paragraph(s[2:], style="List Bullet")
        elif re.match(r"^\d+[.)] ", s):
            doc.add_paragraph(re.sub(r"^\d+[.)] ", "", s), style="List Number")
        else:
            doc.add_paragraph(s)
    return _save(doc)


# =========================================================================== PowerPoint

def pptx_read(data: bytes, start_slide: int = 1) -> Dict[str, Any]:
    from pptx import Presentation
    prs = Presentation(io.BytesIO(data))
    parts = []
    for n, slide in enumerate(prs.slides, 1):
        if n < start_slide:
            continue
        lines = ["--- slide %d ---" % n]
        for p in slide._element.iter(A + "p"):
            text = "".join(t.text or "" for t in p.iter(A + "t")).strip()
            if text:
                lines.append(text)
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip() if slide.notes_slide.notes_text_frame else ""
            if notes:
                lines.append("[speaker notes] " + notes)
        parts.append("\n".join(lines))
    shown, cut = _clip(parts)
    res: Dict[str, Any] = {"slides": len(prs.slides), "text": "\n".join(shown)}
    if cut:
        res["more"] = "Continue with start=%d." % (start_slide + len(shown))
    return res


def pptx_edit(data: bytes, edits: List[dict]) -> Tuple[bytes, List[str]]:
    from pptx import Presentation
    prs = Presentation(io.BytesIO(data))
    slides = list(prs.slides)
    done = []
    for n, e in enumerate(edits, 1):
        s = e.get("slide")
        if not isinstance(s, int) or not 1 <= s <= len(slides):
            raise EditError("Edit %d: slide %r does not exist (1-%d). Nothing was saved." % (n, s, len(slides)))
        find, new = e.get("find") or "", e.get("replace", "")
        hits = [p for p in slides[s - 1]._element.iter(A + "p") if find and find in _flat(_segments(p, AT))]
        if len(hits) != 1:
            raise EditError("Edit %d: text %s on slide %d. Nothing was saved." % (
                n, "not found (or it crosses a line break)" if not hits else "found %d times" % len(hits), s))
        runs = _isolate(hits[0], AT, find)
        if new:
            _set_text(runs[0], AT, new)
            runs = runs[1:]
        for r in runs:
            r.getparent().remove(r)
        done.append("slide %d: replaced %r with %r" % (s, find, new))
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue(), done


# =========================================================================== Excel

def _xlsx_guard(data: bytes) -> None:
    names = zipfile.ZipFile(io.BytesIO(data)).namelist()
    risky = [label for label, pref in (("charts", "xl/charts/"), ("pictures or shapes", "xl/drawings/"),
                                       ("pivot tables", "xl/pivot"), ("macros", "xl/vbaProject"),
                                       ("slicers", "xl/slicers/")) if any(n.startswith(pref) for n in names)]
    if risky:
        raise EditError("This workbook contains %s, which the editing library would drop. Edit it in Excel "
                        "instead (reading works)." % ", ".join(risky))


def xlsx_read(data: bytes, sheet: Optional[str] = None, cell_range: Optional[str] = None,
              formulas: bool = False) -> Dict[str, Any]:
    import openpyxl
    from openpyxl.utils import get_column_letter
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=not formulas)
    names = wb.sheetnames
    if sheet and sheet not in names:
        raise EditError("Sheet %r not found; sheets: %s" % (sheet, names))
    ws = wb[sheet or names[0]]
    if not cell_range:
        max_r = min(ws.max_row or 1, 200)
        max_c = min(ws.max_column or 1, 30)
        cell_range = "A1:%s%d" % (get_column_letter(max_c), max_r)
    rows = []
    for row in ws[cell_range]:
        if not isinstance(row, tuple):
            row = (row,)
        vals = [("" if c.value is None else c.value) for c in row]
        rows.append([v if isinstance(v, (int, float, str, bool)) else str(v) for v in vals])
    while rows and all(v == "" for v in rows[-1]):
        rows.pop()
    text = "\n".join("%d: %s" % (i, " | ".join(str(v) for v in r)) for i, r in
                     enumerate(rows, int(re.search(r"\d+", cell_range).group())))
    shown, cut = _clip(text.splitlines())
    res = {"sheets": names, "sheet": ws.title, "range": cell_range, "size": "%d rows x %d columns" % (
        ws.max_row or 0, ws.max_column or 0), "rows": "\n".join(shown)}
    if cut:
        res["more"] = "Ask for a smaller cell_range."
    return res


def xlsx_edit(data: bytes, cells: List[dict]) -> Tuple[bytes, List[str]]:
    import openpyxl
    _xlsx_guard(data)
    wb = openpyxl.load_workbook(io.BytesIO(data))
    done = []
    for n, c in enumerate(cells, 1):
        sheet = c.get("sheet") or wb.sheetnames[0]
        if sheet not in wb.sheetnames:
            raise EditError("Cell %d: sheet %r not found. Nothing was saved." % (n, sheet))
        ref = str(c.get("cell") or "").upper()
        if not re.fullmatch(r"[A-Z]{1,3}[1-9]\d{0,6}", ref):
            raise EditError("Cell %d: %r is not a cell like B3. Nothing was saved." % (n, ref))
        ws = wb[sheet]
        old = ws[ref].value
        ws[ref].value = c.get("value")
        done.append("%s!%s: %r -> %r" % (sheet, ref, old, c.get("value")))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), done


def xlsx_new(rows: List[List[Any]]) -> bytes:
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# =========================================================================== plain text

TEXT_EXT = (".txt", ".md", ".csv", ".json", ".tex", ".bib", ".html", ".xml", ".rtf")


def text_read(data: bytes, start: int = 0) -> Dict[str, Any]:
    text = data.decode("utf-8", "replace")
    chunk = text[start:start + MAX_TEXT]
    res: Dict[str, Any] = {"characters": len(text), "text": chunk}
    if start + MAX_TEXT < len(text):
        res["more"] = "Continue with start=%d." % (start + MAX_TEXT)
    return res
